import os
import sys
import time
import wave
import queue
import ctypes
import threading
import datetime
import requests
import numpy as np
import sounddevice as sd
from plyer import notification
import icalendar
import recurring_ical_events
import keyboard
from dotenv import load_dotenv
import re
import json
from pathlib import Path


# 確保能正確匯入同目錄下的 Step 2 ~ Step 4 與通知模組
CURRENT_DIR = Path(__file__).resolve().parent
if str(CURRENT_DIR) not in sys.path:
    sys.path.insert(0, str(CURRENT_DIR))

from notifier import notify_pipeline_result
# [20261217] 新增原因：引入 build_session_id，讓行事曆自動錄音的每場會議擁有獨立場次資料夾，支援同日多場與連續會議切換
from storage_config import build_session_id

# 載入 .env 環境變數
load_dotenv()

# ================= 設定區 =================
GOOGLE_ICS_URLS = [u.strip() for u in os.getenv("GOOGLE_ICS_URL", "").split(",") if u.strip()]
SAVE_DIR = os.getenv("DEFAULT_SAVE_DIR", r".\recordings\cloud_gemini")

SAMPLE_RATE = 16000                  # 16kHz 最適合語音辨識
CHANNELS = 1                         # 單聲道
CHUNK_MINUTES = 15                   # 每 15 分鐘自動切分存檔防毀損

SILENCE_THRESHOLD = 0.002            # 靜音音量門檻 (底噪大可調高至 0.005)
WARN_SILENCE_SECONDS = 20            # 連續無聲 20 秒：跳警告提醒
AUTO_END_SILENCE_SECONDS = 900       # 連續無聲 900 秒 (15分鐘)：判定提早散會並停錄，避免中場休息斷錄
EARLY_STOP_HOTKEY = "ctrl+alt+e"     # 手動提早結束會議快捷鍵

# ==========================================

if not GOOGLE_ICS_URLS:
    raise ValueError("找不到 GOOGLE_ICS_URL，請確認 .env 檔案已正確設定！")

os.makedirs(SAVE_DIR, exist_ok=True)
audio_queue = queue.Queue()
is_recording = False
manual_stop_requested = False
last_sound_time = time.time()
completed_meeting_ids = set()

ES_CONTINUOUS = 0x80000000
ES_SYSTEM_REQUIRED = 0x00000001
BASE_DIR = CURRENT_DIR.parent
PROJECTS_CONFIG_PATH = BASE_DIR / "config" / "projects.json"
MANUAL_LOCK_FILE = BASE_DIR / ".manual_recording.lock" #啟動手動錄音，recorder.py 若正在自動錄音會立刻停止

def is_manual_recording_active() -> bool:
    """檢查目前是否有手動網頁錄音正在進行（若鎖定檔超過 4 小時視為過期自動清除）"""
    if not MANUAL_LOCK_FILE.exists():
        return False
    try:
        age = time.time() - MANUAL_LOCK_FILE.stat().st_mtime
        if age > 14400:
            MANUAL_LOCK_FILE.unlink(missing_ok=True)
            return False
        return True
    except Exception:
        return False
def set_prevent_sleep(prevent: bool):
    """錄音期間阻止 Windows 自動睡眠"""
    try:
        if prevent:
            ctypes.windll.kernel32.SetThreadExecutionState(ES_CONTINUOUS | ES_SYSTEM_REQUIRED)
        else:
            ctypes.windll.kernel32.SetThreadExecutionState(ES_CONTINUOUS)
    except Exception:
        pass


def trigger_alert(title, message, beep=True):
    """錄音開始/結束與無聲警告的本機桌面通知"""
    print(f"\n[通知] {title}: {message}")
    if beep:
        try:
            import winsound
            winsound.Beep(1000, 350)
            winsound.Beep(1200, 350)
        except Exception:
            print("\a")
    notification.notify(
        title=title,
        message=message,
        app_name="會議自動錄音助手",
        timeout=8
    )


def on_early_stop_hotkey():
    """按下快捷鍵提早結束會議"""
    global manual_stop_requested
    if is_recording and not manual_stop_requested:
        manual_stop_requested = True
        print("\n[快捷鍵觸發] 正在安全結束本次會議錄音...")


keyboard.add_hotkey(EARLY_STOP_HOTKEY, on_early_stop_hotkey)


def load_projects_config() -> dict:
    """讀取專案設定檔，若檔案不存在則回傳預設設定"""
    if PROJECTS_CONFIG_PATH.exists():
        return json.loads(PROJECTS_CONFIG_PATH.read_text(encoding="utf-8"))
    return {}


def parse_project_and_title(summary: str):
    """根據日曆標題自動比對專案（支援 [標籤] 精準匹配與標題關鍵字模糊比對）"""
    projects = load_projects_config()
    clean_summary = summary.strip()
    matched_project = "DEFAULT"

    # 1. 檢查是否有 [標籤] 前綴
    match = re.match(r"^\[([^\]]+)\]\s*(.+)$", clean_summary)
    if match:
        tag = match.group(1).strip()
        clean_title = match.group(2).strip()
        for proj_key, cfg in projects.items():
            if proj_key == "DEFAULT":
                continue
            aliases = [proj_key] + cfg.get("keywords", [])
            if any(tag.lower() == alias.lower() for alias in aliases):
                matched_project = proj_key
                break
        else:
            matched_project = "".join([c for c in tag if c.isalnum() or c in ('_', '-')]).strip() or "DEFAULT"
    else:
        # 2. 沒寫中括號時，掃描整個會議標題是否包含任一專案的 keywords
        clean_title = clean_summary
        for proj_key, cfg in projects.items():
            if proj_key == "DEFAULT":
                continue
            for kw in cfg.get("keywords", []):
                if kw.lower() in clean_summary.lower():
                    matched_project = proj_key
                    break
            if matched_project != "DEFAULT":
                break

    safe_title = "".join([c for c in clean_title if c.isalnum() or c in (' ', '_', '-')]).strip() or "Meeting"
    return matched_project, safe_title


def get_current_google_meeting():
    """讀取 Google 日曆 .ics（支援多組網址）當下進行中的會議，並解析專案代碼"""
    now = datetime.datetime.now(datetime.timezone.utc)

    for ics_url in GOOGLE_ICS_URLS:
        try:
            resp = requests.get(ics_url, timeout=10)
            resp.raise_for_status()
            cal = icalendar.Calendar.from_ical(resp.content)

            events = recurring_ical_events.of(cal).between(
                now - datetime.timedelta(days=1),
                now + datetime.timedelta(days=1)
            )

            for event in events:
                if str(event.get('STATUS', '')).upper() == 'CANCELLED':
                    continue

                # [20261217] 修正原因：防呆處理缺少 DTEND（僅有 DURATION 或全天事件）的日曆項目，避免整份 .ics 讀取中斷
                dtstart_prop = event.get('DTSTART')
                dtend_prop = event.get('DTEND')
                duration_prop = event.get('DURATION')
                if not dtstart_prop:
                    continue
                dtstart = dtstart_prop.dt
                if dtend_prop:
                    dtend = dtend_prop.dt
                elif duration_prop and isinstance(dtstart, datetime.datetime):
                    dtend = dtstart + duration_prop.dt
                else:
                    continue

                if isinstance(dtstart, datetime.datetime) and isinstance(dtend, datetime.datetime):
                    if dtstart.tzinfo is None:
                        dtstart = dtstart.replace(tzinfo=datetime.timezone.utc)
                    if dtend.tzinfo is None:
                        dtend = dtend.replace(tzinfo=datetime.timezone.utc)

                    if dtstart <= now <= dtend:
                        uid = str(event.get('UID', ''))
                        meeting_uid = f"{uid}_{dtstart.strftime('%Y%m%d%H%M')}"
                        if meeting_uid in completed_meeting_ids:
                            continue

                        summary = str(event.get('SUMMARY', '未命名會議'))
                        project_code, safe_title = parse_project_and_title(summary)
                        return meeting_uid, project_code, safe_title

        except Exception as e:
            print(f"[Google 行事曆讀取異常] {e}")

    return None, None, None


def audio_callback(indata, frames, time_info, status):
    """麥克風即時收音"""
    global last_sound_time
    float_data = indata.astype(np.float32) / 32768.0
    volume = np.sqrt(np.mean(float_data**2))
    if volume > SILENCE_THRESHOLD:
        last_sound_time = time.time()
    audio_queue.put(indata.copy())


def _auto_run_after_meeting(proj_code: str, date_s: str, recorded_files: list, session_id: str = ""):
    """會後背景自動執行：精準轉錄本次錄音 -> 產會議紀錄 & 寫入 Google Sheets -> 視需求產出 SA -> 發送桌面與 LINE 通知
    [20261217] 修正原因：傳遞獨立 session_id 貫穿轉錄、會議紀錄與 SA，同日多場會議互不覆蓋
    """
    print(f"\n🚀 [會後自動流水線啟動] 專案：{proj_code} | 日期：{date_s} | 場次：{session_id or '預設'}")
    try:
        from transcribe_audio import transcribe_audio_file
        from generate_docs import (
            collect_project_daily_inputs,
            get_project_config,
            analyze_meeting_content,
            export_meeting_from_template,
            push_tasks_to_google_sheets,
            check_if_sa_requested,
        )

        # 1. Step 2：只轉錄本次剛錄製的音檔（不重掃其他歷史資料夾）
        for wav_path in recorded_files:
            transcribe_audio_file(wav_path)

        # 2. Step 3：融合逐字稿與筆記，產出會議紀錄 Word 並同步 Google Sheets
        t_text, n_text = collect_project_daily_inputs(proj_code, date_s, session_id=session_id)
        if t_text:
            cfg = get_project_config(proj_code)
            data = analyze_meeting_content(cfg, t_text, n_text)
            export_meeting_from_template(proj_code, cfg, data, date_s, session_id=session_id)
            push_tasks_to_google_sheets(cfg, data)

            # 3. Step 4：若筆記中有寫 #SA，自動接續產出/更新 SA 規格書
            # [20261216] 修正原因：限定只檢查與產出本次會議所屬 proj_code 的 SA，避免誤跑當天其他專案
            # [20261217] 修正原因：進一步限縮至本次 session_id 場次，避免早午場互相觸發
            run_sa = check_if_sa_requested(date_s, project_code=proj_code, session_id=session_id)
            if run_sa:
                print("\n📐 偵測到 #SA 標記，自動接續產出 SA 規格書...")
                from generate_sa import run_daily_sa_generation
                run_daily_sa_generation(date_s, project_code=proj_code, session_id=session_id)

            # 4. 發送 Windows 桌面通知 ＋ LINE 好友推播通知
            notify_pipeline_result(
                project_code=proj_code,
                date_str=f"{date_s} ({session_id})" if session_id else date_s,
                task_count=len(data.engineer_tasks),
                sa_generated=run_sa,
                success=True,
            )

    except Exception as e:
        print(f"❌ [會後自動產出異常] {e}")
        notify_pipeline_result(
            project_code=proj_code,
            date_str=f"{date_s} ({session_id})" if session_id else date_s,
            success=False,
            error_msg=str(e),
        )


def record_worker(meeting_uid, project_code, meeting_name):
    """背景錄音執行緒（自動存入 專案代碼/YYYYMMDD/場次代碼 子資料夾）
    [20261217] 修正原因：每場行事曆會議自動建立獨立場次子資料夾，並於手動優先讓位時避免觸發無效殘片流水線
    """
    global is_recording, manual_stop_requested, last_sound_time
    part = 1
    stop_reason = "行事曆會議時間結束"
    yielded_to_manual = False
    recorded_files = []
    set_prevent_sleep(True)

    today_str = datetime.datetime.now().strftime("%Y%m%d")
    date_root_dir = Path(SAVE_DIR) / project_code / today_str
    existing_sessions = [d.name for d in date_root_dir.iterdir() if d.is_dir()] if date_root_dir.exists() else []
    session_id = build_session_id(meeting_name, existing_ids=existing_sessions)
    daily_save_dir = str(date_root_dir / session_id)
    os.makedirs(daily_save_dir, exist_ok=True)

    try:
        while is_recording and not manual_stop_requested:
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            filename = os.path.join(daily_save_dir, f"{timestamp}_{meeting_name}_Part{part}.wav")

            try:
                while not audio_queue.empty():
                    audio_queue.get()

                last_sound_time = time.time()
                warned_silence = False

                with sd.InputStream(samplerate=SAMPLE_RATE, channels=CHANNELS, dtype='int16', callback=audio_callback):
                    with wave.open(filename, 'wb') as wf:
                        wf.setnchannels(CHANNELS)
                        wf.setsampwidth(2)
                        wf.setframerate(SAMPLE_RATE)

                        recorded_files.append(filename)
                        print(f"🔴 [錄音中] [{session_id}] {os.path.basename(filename)} (按 {EARLY_STOP_HOTKEY} 可提早結束)")
                        start_chunk_time = time.time()

                        while is_recording and not manual_stop_requested and (time.time() - start_chunk_time < CHUNK_MINUTES * 60):
                            try:
                                data = audio_queue.get(timeout=2.0)
                                wf.writeframes(data.tobytes())

                                silence_duration = time.time() - last_sound_time
                                # 手動錄音優先：一旦偵測到網頁手動錄音啟動，立刻停掉自動錄音
                                if is_manual_recording_active():
                                    stop_reason = "偵測到網頁手動錄音啟動（手動優先），自動錄音已禮讓停止"
                                    yielded_to_manual = True
                                    manual_stop_requested = True
                                    break
                                if silence_duration > WARN_SILENCE_SECONDS and not warned_silence:
                                    trigger_alert(
                                        "錄音無聲提醒",
                                        f"已連續 {WARN_SILENCE_SECONDS} 秒無聲音，請確認麥克風未靜音。"
                                    )
                                    warned_silence = True
                                elif silence_duration <= WARN_SILENCE_SECONDS:
                                    warned_silence = False

                                if silence_duration >= AUTO_END_SILENCE_SECONDS:
                                    stop_reason = f"連續 {AUTO_END_SILENCE_SECONDS} 秒無聲，系統判定提早散會"
                                    manual_stop_requested = True
                                    break

                            except queue.Empty:
                                raise RuntimeError("麥克風音訊串流中斷")

                part += 1

            except Exception as e:
                trigger_alert("錄音意外中斷！", f"異常 ({e})，3 秒後自動重連...")
                time.sleep(3)

    finally:
        set_prevent_sleep(False)
        if manual_stop_requested:
            if stop_reason == "行事曆會議時間結束":
                stop_reason = f"已透過快捷鍵 ({EARLY_STOP_HOTKEY}) 提早結束會議"
            completed_meeting_ids.add(meeting_uid)
            is_recording = False
            manual_stop_requested = False

        if yielded_to_manual:
            trigger_alert("自動錄音已禮讓手動錄音", f"原因：{stop_reason}\n本次片段不自動產出，改由網頁手動錄音接手。")
        else:
            trigger_alert("會議錄音已結束", f"原因：{stop_reason}\n場次：{session_id}\n檔案已儲存至 {daily_save_dir}，即將在背景自動轉檔...")
            # 啟動背景執行緒接續跑 Step 2 ~ Step 4 並發送通知
            threading.Thread(
                target=_auto_run_after_meeting,
                args=(project_code, today_str, recorded_files, session_id),
                daemon=True
            ).start()


def main():
    global is_recording, manual_stop_requested
    print("=== Google 行事曆自動錄音監控已啟動 ===")
    print(f"• 存檔根目錄：{SAVE_DIR}")
    print(f"• 提早結束快捷鍵：{EARLY_STOP_HOTKEY}")
    print(f"• 自動散會判定：連續無聲 {AUTO_END_SILENCE_SECONDS} 秒\n")

    current_thread = None
    current_meeting_uid = None
    while True:
        if is_manual_recording_active():
            if is_recording:
                is_recording = False
                current_meeting_uid = None
            time.sleep(5)
            continue
        meeting_uid, project_code, meeting_name = get_current_google_meeting()

        # [20261217] 修正原因：偵測連續會議（Back-to-Back）時，若 meeting_uid 切換則先安全結束前一場再立即開錄新場次
        if meeting_name and is_recording and meeting_uid != current_meeting_uid:
            print(f"\n🔄 [偵測到下一場連續會議] 先結束前一場 ({current_meeting_uid})，準備切換至 [{project_code}] {meeting_name}...")
            is_recording = False
            if current_thread:
                current_thread.join(timeout=8)
            current_meeting_uid = None

        if meeting_name and not is_recording:
            is_recording = True
            manual_stop_requested = False
            current_meeting_uid = meeting_uid
            trigger_alert("會議開始，自動開啟錄音", f"[{project_code}] {meeting_name}")
            current_thread = threading.Thread(
                target=record_worker,
                args=(meeting_uid, project_code, meeting_name),
                daemon=True
            )
            current_thread.start()

        elif not meeting_name and is_recording:
            is_recording = False
            current_meeting_uid = None
            if current_thread:
                current_thread.join(timeout=8)

        time.sleep(30)


if __name__ == "__main__":
    main()