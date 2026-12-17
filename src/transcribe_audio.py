import os
import sys
import json
import time
import datetime
from pathlib import Path
from dotenv import load_dotenv
from llm_provider import transcribe_audio_unified
# [20261216] 新增原因：改由 storage_config 動態讀取 NAS/本機逐字稿路徑，並於轉錄成功後自動將音檔上雲 Google Drive 與清理本機檔
from storage_config import BASE_DIR, get_recordings_dir, get_transcripts_dir
from gdrive_storage import offload_audio_to_gdrive
from prompt_loader import load_prompt

load_dotenv()

PROJECTS_CONFIG_PATH = BASE_DIR / "config" / "projects.json"
WATCH_DIR = get_recordings_dir()
TRANSCRIPT_BASE_DIR = get_transcripts_dir()

WATCH_DIR.mkdir(parents=True, exist_ok=True)
TRANSCRIPT_BASE_DIR.mkdir(parents=True, exist_ok=True)

DEFAULT_TRANSCRIBE_PROMPT = """
你是一位專業的台灣軟體開發與系統分析會議紀錄員。請將這段會議錄音完整、逐字轉錄為「台灣繁體中文」逐字稿。

### 轉錄規範：
1. **區分說話者與時間戳記：** 請依據聲線變化區分不同發言人（例如：`[00:01:23] 說話者 A：`），若對話中有明確稱呼對方姓名或職稱，可直接替換為該姓名。
2. **保留技術專有名詞：** 軟體開發、資料庫與系統名詞（如 API、Schema、Table、Stored Procedure、BPM、FSe7en、JSON、Webhook、GitHub 等）請保留原文英文或業界慣用寫法，切勿強行音譯成奇怪的中文。
3. **忠實還原不擅自刪減：** 僅需適度移除無意義的口頭禪（如「呃、那個、就是說」），保留所有討論細節、數據條件、例外狀況與決議內容。
4. **純粹輸出逐字稿：** 不要加上開場白或結語，直接從第一句對話開始輸出。
"""


def get_transcribe_prompt() -> str:
    """動態由 prompts/transcribe_gemini.md 讀取語音轉錄 Prompt"""
    return load_prompt("transcribe_gemini.md", fallback=DEFAULT_TRANSCRIBE_PROMPT)


TRANSCRIBE_PROMPT = get_transcribe_prompt()


def get_project_provider(project_code: str):
    """從 config/projects.json 讀取該專案指定的 llm_provider（若未設定則回傳 None 使用預設值）"""
    if PROJECTS_CONFIG_PATH.exists():
        cfg = json.loads(PROJECTS_CONFIG_PATH.read_text(encoding="utf-8")).get(project_code, {})
        return cfg.get("llm_provider")
    return None


def wait_until_file_ready(filepath: str, timeout: int = 60) -> bool:
    """等待錄音檔完全寫入並釋放檔案鎖定"""
    start_time = time.time()
    last_size = -1
    while time.time() - start_time < timeout:
        try:
            current_size = os.path.getsize(filepath)
            if current_size > 0 and current_size == last_size:
                with open(filepath, "rb"):
                    return True
            last_size = current_size
        except (OSError, PermissionError):
            pass
        time.sleep(2)
    return False


def parse_audio_hierarchy(audio_path: Path):
    """
    [20261217] 新增原因：同時解析「專案/YYYYMMDD/場次」三層多場次結構與舊版「專案/YYYYMMDD」兩層結構，
    避免多場次下誤判 project_code 與 date_folder。
    """
    parent_name = audio_path.parent.name
    grandparent_name = audio_path.parent.parent.name
    great_grandparent_name = audio_path.parent.parent.parent.name
    watch_root_name = get_recordings_dir().name

    if len(grandparent_name) == 8 and grandparent_name.isdigit():
        session_id = parent_name
        date_folder = grandparent_name
        project_code = (
            great_grandparent_name
            if (great_grandparent_name and great_grandparent_name != watch_root_name)
            else "DEFAULT"
        )
        return project_code, date_folder, session_id

    if len(parent_name) == 8 and parent_name.isdigit():
        date_folder = parent_name
        project_code = (
            grandparent_name
            if (grandparent_name and grandparent_name != watch_root_name)
            else "DEFAULT"
        )
        return project_code, date_folder, ""

    return "DEFAULT", datetime.datetime.now().strftime("%Y%m%d"), ""


def get_target_transcript_dir(audio_path: Path) -> Path:
    """鏡像音檔的 '專案名稱/YYYYMMDD(/場次)' 路徑結構建立逐字稿輸出資料夾
    [20261216] 修正原因：動態呼叫 get_transcripts_dir() / get_recordings_dir()，使網頁切換 NAS 路徑後無須重啟即刻生效
    [20261217] 修正原因：支援三層多場次目錄鏡像，同日多場會議逐字稿彼此隔離
    """
    project_code, date_folder, session_id = parse_audio_hierarchy(audio_path)
    transcript_base = get_transcripts_dir()
    target_dir = (
        transcript_base / project_code / date_folder / session_id
        if session_id
        else transcript_base / project_code / date_folder
    )
    target_dir.mkdir(parents=True, exist_ok=True)
    return target_dir


def transcribe_audio_file(audio_path: str, provider: str = None) -> str:
    """呼叫統一轉接器 (Gemini 或 OpenAI) 進行逐字稿轉錄，並存入對應 專案/日期(/場次) 資料夾
    [20261216] 修正原因：新增 provider 參數，讓網頁端切換 AI 供應商時轉錄步驟也能同步套用
    [20261217] 修正原因：改由 parse_audio_hierarchy 精準取得 project_code / date_folder / session_id
    """
    audio_file_obj = Path(audio_path).resolve()
    project_code, date_folder, session_id = parse_audio_hierarchy(audio_file_obj)
    target_dir = get_target_transcript_dir(audio_file_obj)
    output_txt_path = target_dir / f"{audio_file_obj.stem}.txt"

    active_provider = provider or get_project_provider(project_code)
    display_scope = f"{project_code}/{date_folder}/{session_id}" if session_id else f"{project_code}/{date_folder}"

    if output_txt_path.exists():
        print(f"[略過] 逐字稿已存在：{display_scope}/{output_txt_path.name}")
        return str(output_txt_path)

    print(f"\n⏳ [開始處理] 偵測到音檔：{display_scope}/{audio_file_obj.name}")
    if not wait_until_file_ready(audio_path):
        print(f"[錯誤] 檔案似乎仍在錄製中或無法讀取：{audio_path}")
        return ""

    try:
        transcript_text = transcribe_audio_unified(audio_path, get_transcribe_prompt(), provider=active_provider)
        if not transcript_text or not transcript_text.strip():
            raise RuntimeError("AI 回傳空白逐字稿，為保護資料已中止寫入與上雲刪除")
        output_txt_path.write_text(transcript_text, encoding="utf-8")
        print(f"✅ [轉錄完成] 已儲存至：{output_txt_path}")

        # [20261216] 新增原因：確認逐字稿已成功寫入本機/NAS 後，若已啟用 Google Drive 則上傳音檔並於驗證成功後刪除本機檔
        # [20261217] 修正原因：傳遞正確的 date_folder 與 session_id 至 Google Drive，使雲端音檔亦依場次分類
        offload_audio_to_gdrive(audio_file_obj, project_code, date_folder, session_id=session_id)
        return str(output_txt_path)

    except Exception as e:
        print(f"❌ [轉錄失敗] {audio_file_obj.name} 發生錯誤：{e}")
        return ""


def batch_transcribe_all():
    """單次批次模式：遞迴掃描所有專案與日期子資料夾內尚未轉錄的音檔"""
    watch_dir = get_recordings_dir()
    transcript_dir = get_transcripts_dir()
    print("=== 多專案批次逐字稿轉錄開始 ===")
    print(f"• 掃描根目錄：{watch_dir}")
    print(f"• 輸出根目錄：{transcript_dir}\n")

    audio_files = []
    # [20261216] 修正原因：補上 .webm 與 .ogg，避免瀏覽器錄音與外部上傳的格式在批次掃描時被略過
    for ext in ("*.wav", "*.mp3", "*.m4a", "*.webm", "*.ogg"):
        audio_files.extend(watch_dir.rglob(ext))

    if not audio_files:
        print("資料夾內目前沒有任何音訊檔。")
        return

    for file_path in sorted(audio_files):
        result = transcribe_audio_file(str(file_path))
        if result:
            time.sleep(4)

    print("\n🎉 所有新音檔已處理完畢，程式自動結束！")


if __name__ == "__main__":
    if len(sys.argv) > 1:
        target_file = sys.argv[1]
        if os.path.exists(target_file):
            transcribe_audio_file(target_file)
        else:
            print(f"找不到指定檔案：{target_file}")
    else:
        batch_transcribe_all()