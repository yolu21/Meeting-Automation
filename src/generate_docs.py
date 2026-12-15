import os
import json
import sys
import time
import datetime
from pathlib import Path
from typing import List, Optional
from pydantic import BaseModel, Field
from dotenv import load_dotenv
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
import gspread
from google.oauth2.service_account import Credentials
from llm_provider import generate_structured_unified

load_dotenv()

CREDENTIALS_FILE = os.getenv("GOOGLE_CREDENTIALS_FILE", "google_credentials.json").strip()
GOOGLE_SHEET_ID = os.getenv("GOOGLE_SHEET_ID", "").strip()
DEFAULT_SHEET_TAB = os.getenv("GOOGLE_SHEET_TAB_NAME", "Tasks").strip()

BASE_DIR = Path(__file__).resolve().parent.parent
PROJECTS_CONFIG_PATH = BASE_DIR / "config" / "projects.json"
TRANSCRIPT_BASE = BASE_DIR / "transcripts"
NOTES_BASE = BASE_DIR / "notes"
OUTPUT_BASE = BASE_DIR / "outputs"
FALLBACK_MEETING_TEMPLATE = BASE_DIR / "templates" / "gen_meeting_template.docx"


# ================= 1. 定義結構化輸出資料模型 =================
class SubSection(BaseModel):
    sub_title: str = Field(description="次標題名稱（不含編號，程式會自動加上 (一)、(二)）")
    items: List[str] = Field(description="具體討論重點與決議事項（不含編號，程式會自動加上 1. 2.）")


class MainSection(BaseModel):
    main_title: str = Field(description="大主題名稱（不含編號，程式會自動加上 一、二、三）")
    sub_sections: List[SubSection]


class EngineerTask(BaseModel):
    module_tag: str = Field(description="系統模組或類型標籤，如 DB變更、後端API、BPM流程、前端介面")
    title: str = Field(description="動詞開頭的明確任務標題")
    assignee: str = Field(description="負責工程師姓名，未提及則填 '待指派'")
    priority: str = Field(description="High | Medium | Low")
    due_date: Optional[str] = Field(description="YYYY-MM-DD 格式，未提及填 null")
    technical_details: str = Field(description="具體技術修改細節與受影響的程式/資料表")
    acceptance_criteria: str = Field(description="明確的完成定義與驗收條件")


class MeetingOutput(BaseModel):
    meeting_subject: str = Field(description="會議主旨")
    meeting_datetime: str = Field(description="會議日期與時間，格式如 2026/12/14 14:00 - 15:30")
    attendees: List[str] = Field(description="出席人員名單")
    chairperson: str = Field(description="會議主席姓名（若未提及請填 '待確認'）")
    recorder: str = Field(description="會議記錄人姓名（若未提及請填 '待確認'）")
    sections: List[MainSection] = Field(description="會議內容核心章節")
    engineer_tasks: List[EngineerTask] = Field(description="萃取出給工程師執行的具體研發待辦事項")


class ChunkDigest(BaseModel):
    period_topic: str = Field(description="本時段討論的核心主題")
    key_decisions: List[str] = Field(description="具體討論重點、技術限制與決議事項")
    tasks: List[EngineerTask] = Field(description="本時段提及的工程師待辦事項")


# ================= 2. 專案設定與檔案讀取 =================
CN_DIGITS = ["", "一", "二", "三", "四", "五", "六", "七", "八", "九"]


def int_to_chinese(num: int) -> str:
    """將阿拉伯數字轉為中文數字（支援 1~99）"""
    if num <= 0:
        return str(num)
    if num < 10:
        return CN_DIGITS[num]
    if num == 10:
        return "十"
    if num < 20:
        return f"十{CN_DIGITS[num % 10]}"
    tens, ones = divmod(num, 10)
    return f"{CN_DIGITS[tens]}十{CN_DIGITS[ones]}"


def get_project_config(project_code: str) -> dict:
    """讀取指定專案的設定，若未定義則回傳 DEFAULT 設定"""
    all_configs = {}
    if PROJECTS_CONFIG_PATH.exists():
        all_configs = json.loads(PROJECTS_CONFIG_PATH.read_text(encoding="utf-8"))

    default_cfg = all_configs.get("DEFAULT", {
        "project_name": "一般專案",
        "meeting_template": str(FALLBACK_MEETING_TEMPLATE),
        "sa_template": None,
        "sheet_tab": DEFAULT_SHEET_TAB,
        "custom_prompt": "請整理為一般技術會議紀錄。"
    })
    return all_configs.get(project_code, default_cfg)


def collect_project_daily_inputs(project_code: str, date_str: str):
    """讀取指定專案與日期的逐字稿分段與手打筆記"""
    transcript_dir = TRANSCRIPT_BASE / project_code / date_str
    notes_dir = NOTES_BASE / project_code / date_str

    transcripts = []
    if transcript_dir.exists():
        for txt_file in sorted(transcript_dir.glob("*.txt")):
            transcripts.append(f"--- 逐字稿分段：{txt_file.name} ---\n{txt_file.read_text(encoding='utf-8')}")

    notes = []
    if notes_dir.exists():
        for note_file in sorted(notes_dir.glob("*.txt")):
            notes.append(f"--- 手打筆記：{note_file.name} ---\n{note_file.read_text(encoding='utf-8')}")

    return "\n\n".join(transcripts), "\n\n".join(notes)


# ================= 3. 呼叫 llm_provider 進行結構化融合 =================
def summarize_long_transcript_in_chunks(project_cfg: dict, transcript_text: str, chunk_char_limit: int = 12000) -> str:
    """當逐字稿超過 12,000 字時，先分塊提煉重點"""
    if len(transcript_text) <= chunk_char_limit:
        return transcript_text

    print(f"   📚 偵測到長會議逐字稿（共 {len(transcript_text)} 字），啟動分段高密度提煉模式...")
    lines = transcript_text.splitlines()
    chunks = []
    current_chunk = []
    current_len = 0

    for line in lines:
        current_chunk.append(line)
        current_len += len(line) + 1
        if current_len >= chunk_char_limit:
            chunks.append("\n".join(current_chunk))
            current_chunk = []
            current_len = 0
    if current_chunk:
        chunks.append("\n".join(current_chunk))

    custom_instruction = project_cfg.get("custom_prompt", "")
    provider = project_cfg.get("llm_provider")
    digests = []

    for idx, chunk_text in enumerate(chunks, start=1):
        print(f"   ⏳ 正在提煉第 {idx}/{len(chunks)} 階段逐字稿重點...")
        prompt = f"""
請從以下會議逐字稿片段中，完整保留所有技術決議、資料表/程式名稱、例外邏輯與工程師待辦事項，切勿遺漏任何細節。

### 專案規範：
{custom_instruction}

【逐字稿片段】：
{chunk_text}
"""
        digest = generate_structured_unified(
            prompt=prompt,
            response_schema=ChunkDigest,
            temperature=0.1,
            provider=provider
        )
        digests.append(
            f"【階段 {idx}：{digest.period_topic}】\n"
            + json.dumps(digest.model_dump(), ensure_ascii=False, indent=2)
        )
        time.sleep(3)

    return "\n\n".join(digests)


def analyze_meeting_content(project_cfg: dict, transcript_text: str, notes_text: str) -> MeetingOutput:
    custom_instruction = project_cfg.get("custom_prompt", "")
    project_name = project_cfg.get("project_name", "專案會議")
    provider = project_cfg.get("llm_provider")

    processed_transcript = summarize_long_transcript_in_chunks(project_cfg, transcript_text)

    prompt = f"""
你是一位資深的企業軟體系統分析師（SA）與技術專案經理。目前正在處理【{project_name}】的會議紀錄。
請根據以下【手打會議筆記】與【語音逐字稿重點】，整合出一份專業、精準的「會議紀錄」與「工程師執行待辦清單」。

### 專案專屬規範：
{custom_instruction}

### 融合原則：
1. **手打筆記為骨幹：** 若手打筆記中有明確記錄的決議、欄位名稱或結論，必須優先採用並保留原意。
2. **逐字稿補完細節：** 從逐字稿中提取手打筆記未寫全的「技術限制、例外條件、討論脈絡與負責人」。
3. **保留專業術語：** 資料庫 Table 名稱、預存程序（Stored Procedure）、BPM 流程節點與程式參數請保留完整原文。

【手打會議筆記】：
{notes_text if notes_text else "（本次無提供手打筆記，請完全依據逐字稿整理）"}

【完整語音逐字稿 / 階段提煉重點】：
{processed_transcript}
"""
    print(f"⏳ 正在融合【{project_name}】逐字稿與筆記並萃取結構化資料...")
    return generate_structured_unified(
        prompt=prompt,
        response_schema=MeetingOutput,
        temperature=0.2,
        provider=provider
    )


# ================= 4. 套用專案專屬 Word 表格範本 =================
def set_run_font(run, font_name="標楷體", size_pt=11, bold=False):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold


def replace_cell_placeholders(cell, replacements: dict):
    """替換儲存格內的佔位符，並保留原本段落的對齊方式"""
    for p in cell.paragraphs:
        original_text = p.text
        new_text = original_text
        for key, val in replacements.items():
            if key in new_text:
                new_text = new_text.replace(key, val)
        if new_text != original_text:
            original_alignment = p.alignment
            p.text = ""
            run = p.add_run(new_text)
            set_run_font(run, size_pt=11)
            p.alignment = original_alignment


def export_meeting_from_template(project_code: str, project_cfg: dict, data: MeetingOutput, date_str: str) -> Path:
    configured_tpl = Path(project_cfg.get("meeting_template", str(FALLBACK_MEETING_TEMPLATE)))
    if not configured_tpl.is_absolute():
        configured_tpl = BASE_DIR / configured_tpl
    template_to_use = configured_tpl if configured_tpl.exists() else FALLBACK_MEETING_TEMPLATE

    if not template_to_use.exists():
        raise FileNotFoundError(f"找不到任何可用的會議紀錄範本（已檢查 {configured_tpl} 與 {FALLBACK_MEETING_TEMPLATE}）")

    print(f"   📄 套用範本：{template_to_use}")
    out_dir = OUTPUT_BASE / project_code / date_str
    out_dir.mkdir(parents=True, exist_ok=True)

    safe_title = "".join([c for c in data.meeting_subject if c.isalnum() or c in (' ', '_', '-')]).strip() or "會議紀錄"
    out_path = out_dir / f"{date_str}_{safe_title}_會議紀錄.docx"

    doc = Document(template_to_use)

    replacements = {
        "{{MEETING_SUBJECT}}": data.meeting_subject,
        "{{MEETING_DATETIME}}": data.meeting_datetime,
        "{{ATTENDEES}}": "、".join(data.attendees) if data.attendees else "",
        "{{CHAIRPERSON}}": data.chairperson,
        "{{RECORDER}}": data.recorder,
    }

    visited_cells = set()
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell._tc in visited_cells:
                    continue
                visited_cells.add(cell._tc)

                if "{{大主題名稱}}" in cell.text:
                    cell.text = ""
                    first_paragraph = True

                    for m_idx, sec in enumerate(data.sections, start=1):
                        main_cn = int_to_chinese(m_idx)
                        p_main = cell.paragraphs[0] if first_paragraph else cell.add_paragraph()
                        first_paragraph = False
                        p_main.paragraph_format.space_before = Pt(6)
                        p_main.paragraph_format.space_after = Pt(2)
                        run_main = p_main.add_run(f"{main_cn}、{sec.main_title}")
                        set_run_font(run_main, size_pt=11, bold=True)

                        for s_idx, sub in enumerate(sec.sub_sections, start=1):
                            sub_cn = int_to_chinese(s_idx)
                            p_sub = cell.add_paragraph()
                            p_sub.paragraph_format.left_indent = Pt(12)
                            p_sub.paragraph_format.space_after = Pt(2)
                            run_sub = p_sub.add_run(f"({sub_cn}) {sub.sub_title}")
                            set_run_font(run_sub, size_pt=11, bold=True)

                            for i_idx, item_text in enumerate(sub.items, start=1):
                                p_item = cell.add_paragraph()
                                p_item.paragraph_format.left_indent = Pt(24)
                                p_item.paragraph_format.space_after = Pt(2)
                                run_item = p_item.add_run(f"{i_idx}. {item_text}")
                                set_run_font(run_item, size_pt=11, bold=False)
                else:
                    replace_cell_placeholders(cell, replacements)

    doc.save(out_path)
    print(f"✅ [會議紀錄完成] {out_path}")
    return out_path


# ================= 5. 寫入對應專案的 Google Sheets 分頁（含防重複檢查） =================
def push_tasks_to_google_sheets(project_cfg: dict, data: MeetingOutput):
    if not GOOGLE_SHEET_ID:
        print("   [略過 Google Sheets] 尚未在 .env 設定 GOOGLE_SHEET_ID")
        return

    cred_path = Path(CREDENTIALS_FILE) if Path(CREDENTIALS_FILE).is_absolute() else BASE_DIR / CREDENTIALS_FILE
    if not cred_path.exists():
        print(f"   ❌ [Google Sheets 錯誤] 找不到憑證檔案：{cred_path}")
        return

    if not data.engineer_tasks:
        print("   [略過 Google Sheets] 本次會議沒有萃取出工程師待辦事項。")
        return

    target_tab = project_cfg.get("sheet_tab", DEFAULT_SHEET_TAB)
    print(f"⏳ 正在檢查並寫入工程師待辦至 Google Sheets 分頁「{target_tab}」...")

    try:
        scopes = ["https://www.googleapis.com/auth/spreadsheets"]
        creds = Credentials.from_service_account_file(str(cred_path), scopes=scopes)
        gc = gspread.authorize(creds)

        spreadsheet = gc.open_by_key(GOOGLE_SHEET_ID)
        try:
            worksheet = spreadsheet.worksheet(target_tab)
        except gspread.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet(title=target_tab, rows=1000, cols=15)

        existing_records = worksheet.get_all_values()
        if not existing_records:
            headers = [
                "建立日期", "會議主旨", "模組/類型", "任務標題", "負責工程師",
                "優先級", "預計完成日", "技術執行細節", "驗收標準", "目前狀態", "備註"
            ]
            worksheet.append_row(headers, value_input_option="USER_ENTERED")
            existing_keys = set()
        else:
            existing_keys = {(row[1], row[3]) for row in existing_records[1:] if len(row) >= 4}

        rows_to_append = []
        skipped_count = 0
        for task in data.engineer_tasks:
            if (data.meeting_subject, task.title) in existing_keys:
                skipped_count += 1
                continue
            rows_to_append.append([
                data.meeting_datetime,
                data.meeting_subject,
                task.module_tag,
                task.title,
                task.assignee,
                task.priority,
                task.due_date or "",
                task.technical_details,
                task.acceptance_criteria,
                "待確認",
                ""
            ])

        if rows_to_append:
            worksheet.append_rows(rows_to_append, value_input_option="USER_ENTERED")
            print(f"✅ [Google Sheets 寫入完成] 新增 {len(rows_to_append)} 筆待辦（略過 {skipped_count} 筆已存在項目）！")
        else:
            print(f"ℹ️ [Google Sheets] 所有 {skipped_count} 筆待辦皆已存在於「{target_tab}」，未重複新增。")

    except Exception as e:
        print(f"❌ [Google Sheets 寫入異常] {e}")


# ================= 6. 主程式：自動巡檢當日所有專案資料夾 =================
def run_daily_generation(target_date: str):
    print(f"=== 開始處理 {target_date} 所有專案會議紀錄 ===")
    if not TRANSCRIPT_BASE.exists():
        print("找不到 transcripts 資料夾。")
        return

    found_any = False
    for project_dir in sorted(TRANSCRIPT_BASE.iterdir()):
        if not project_dir.is_dir():
            continue

        project_code = project_dir.name
        daily_dir = project_dir / target_date
        if not daily_dir.exists():
            continue

        transcript_text, notes_text = collect_project_daily_inputs(project_code, target_date)
        if not transcript_text:
            continue

        found_any = True
        print(f"\n==================== 專案：{project_code} ====================")
        project_cfg = get_project_config(project_code)
        structured_data = analyze_meeting_content(project_cfg, transcript_text, notes_text)
        export_meeting_from_template(project_code, project_cfg, structured_data, target_date)
        push_tasks_to_google_sheets(project_cfg, structured_data)

    if not found_any:
        print(f"在 transcripts/*/{target_date}/ 底下找不到任何逐字稿檔案。")


def check_if_sa_requested(target_date: str) -> bool:
    """檢查是否透過指令參數 '--sa' 或在當日手打筆記中包含 '#SA' 標記"""
    if "--sa" in sys.argv:
        return True

    if NOTES_BASE.exists():
        for note_file in NOTES_BASE.rglob(f"{target_date}/*.txt"):
            content = note_file.read_text(encoding="utf-8")
            if "#SA" in content.upper():
                return True
    return False


if __name__ == "__main__":
    today_str = datetime.datetime.now().strftime("%Y%m%d")

    # 1. 每次必跑：產出會議紀錄 Word 與同步 Google Sheets 工程師待辦
    run_daily_generation(today_str)

    # 2. 條件觸發：僅在加上 --sa 參數或筆記中有寫 #SA 時，才產出/更新 SA 文件
    if check_if_sa_requested(today_str):
        print("\n🚀 偵測到 SA 產出需求，開始執行 Step 4（SA 規格書生成/更新）...")
        from generate_sa import run_daily_sa_generation
        run_daily_sa_generation(today_str)
    else:
        print("\nℹ️ 本次未指定產出 SA（若需生成 SA，請執行 python src/generate_docs.py --sa 或在筆記中加入 #SA）。")