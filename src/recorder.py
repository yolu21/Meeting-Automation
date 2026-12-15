import os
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
# 載入 .env 環境變數
load_dotenv()

# ================= 設定區 =================
GOOGLE_ICS_URL = os.getenv("GOOGLE_ICS_URL")
SAVE_DIR = os.getenv("DEFAULT_SAVE_DIR", r".\recordings\local_ollama")

SAMPLE_RATE = 16000                  # 16kHz 最適合 Whisper 語音辨識
CHANNELS = 1                         # 單聲道
CHUNK_MINUTES = 15                   # 每 15 分鐘自動切分存檔防毀損

SILENCE_THRESHOLD = 0.002            # 靜音音量門檻 (底噪大可調高至 0.005)
WARN_SILENCE_SECONDS = 20            # 連續無聲 20 秒：跳警告提醒
AUTO_END_SILENCE_SECONDS = 180       # 連續無聲 180 秒：判定提早散會並停錄
EARLY_STOP_HOTKEY = "ctrl+alt+e"     # 手動提早結束會議快捷鍵
# ==========================================

if not GOOGLE_ICS_URL:
    raise ValueError("找不到 GOOGLE_ICS_URL，請確認 .env 檔案已正確設定！")

os.makedirs(SAVE_DIR, exist_ok=True)
audio_queue = queue.Queue()
is_recording = False
manual_stop_requested = False
last_sound_time = time.time()
completed_meeting_ids = set()

ES_CONTINUOUS = 0x80000000
ES_SYSTEM_REQUIRED = 0x00000001
BASE_DIR = Path(__file__).resolve().parent.parent
PROJECTS_CONFIG_PATH = BASE_DIR / "config" / "projects.json"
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
    """桌面通知與提示音"""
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
        # 比對專案 Key 或關鍵字別名（不分大小寫）
        for proj_key, cfg in projects.items():
            if proj_key == "DEFAULT":
                continue
            aliases = [proj_key] + cfg.get("keywords", [])
            if any(tag.lower() == alias.lower() for alias in aliases):
                matched_project = proj_key
                break
        else:
            # 若寫了新的 [新專案] 且不在設定檔中，仍直接以該名稱建資料夾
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
    """讀取 Google 日曆 .ics 當下進行中的會議，並解析專案代碼"""
    try:
        resp = requests.get(GOOGLE_ICS_URL, timeout=10)
        resp.raise_for_status()
        cal = icalendar.Calendar.from_ical(resp.content)
        
        now = datetime.datetime.now(datetime.timezone.utc)
        events = recurring_ical_events.of(cal).between(
            now - datetime.timedelta(days=1),
            now + datetime.timedelta(days=1)
        )
        
        for event in events:
            if str(event.get('STATUS', '')).upper() == 'CANCELLED':
                continue
                
            dtstart = event.get('DTSTART').dt
            dtend = event.get('DTEND').dt
            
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
    # 先轉為 float32 再平方，避免 int16 整數溢位變成負數導致 sqrt 報錯
    float_data = indata.astype(np.float32) / 32768.0
    volume = np.sqrt(np.mean(float_data**2))
    if volume > SILENCE_THRESHOLD:
        last_sound_time = time.time()
    audio_queue.put(indata.copy())

def record_worker(meeting_uid, project_code, meeting_name):
    """背景錄音執行緒（自動存入 專案代碼/YYYYMMDD 子資料夾）"""
    global is_recording, manual_stop_requested, last_sound_time
    part = 1
    stop_reason = "行事曆會議時間結束"
    set_prevent_sleep(True)

    # 建立專案與當天日期資料夾 (例如：.\recordings\cloud_gemini\BPM\20261214)
    today_str = datetime.datetime.now().strftime("%Y%m%d")
    daily_save_dir = os.path.join(SAVE_DIR, project_code, today_str)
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

                        print(f"🔴 [錄音中] {os.path.basename(filename)} (按 {EARLY_STOP_HOTKEY} 可提早結束)")
                        start_chunk_time = time.time()

                        while is_recording and not manual_stop_requested and (time.time() - start_chunk_time < CHUNK_MINUTES * 60):
                            try:
                                data = audio_queue.get(timeout=2.0)
                                wf.writeframes(data.tobytes())

                                silence_duration = time.time() - last_sound_time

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

        trigger_alert("會議錄音已結束", f"原因：{stop_reason}\n檔案已儲存至 {daily_save_dir}")

def main():
    global is_recording, manual_stop_requested
    print("=== Google 行事曆自動錄音監控已啟動 ===")
    print(f"• 存檔根目錄：{SAVE_DIR}")
    print(f"• 提早結束快捷鍵：{EARLY_STOP_HOTKEY}")
    print(f"• 自動散會判定：連續無聲 {AUTO_END_SILENCE_SECONDS} 秒\n")
    
    current_thread = None
    
    while True:
        meeting_uid, project_code, meeting_name = get_current_google_meeting()
        
        if meeting_name and not is_recording:
            is_recording = True
            manual_stop_requested = False
            trigger_alert("會議開始，自動開啟錄音", f"[{project_code}] {meeting_name}")
            current_thread = threading.Thread(
                target=record_worker,
                args=(meeting_uid, project_code, meeting_name),
                daemon=True
            )
            current_thread.start()
            
        elif not meeting_name and is_recording:
            is_recording = False
            if current_thread:
                current_thread.join(timeout=5)
                
        time.sleep(30)
if __name__ == "__main__":
    main()