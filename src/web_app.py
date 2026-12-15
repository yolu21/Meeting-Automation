import os
import sys
import json
import wave
import time
import shutil
import socket
import datetime
import threading
from pathlib import Path
from typing import List
from dotenv import load_dotenv
from notifier import notify_pipeline_result
from fastapi import Request

CURRENT_DIR = Path(__file__).resolve().parent
if str(CURRENT_DIR) not in sys.path:
    sys.path.insert(0, str(CURRENT_DIR))

BASE_DIR = CURRENT_DIR.parent
PROJECTS_CONFIG_PATH = BASE_DIR / "config" / "projects.json"

# 1. 若剛 clone 下來尚未建立 .env 或 projects.json，自動從 .example 初始化
for target, example in [
    (BASE_DIR / ".env", BASE_DIR / ".env.example"),
    (PROJECTS_CONFIG_PATH, BASE_DIR / "config" / "projects.example.json"),
]:
    if not target.exists() and example.exists():
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(example, target)

# 2. 確保 .env 已存在後再載入環境變數
load_dotenv(BASE_DIR / ".env")

RECORDINGS_BASE = Path(os.getenv("DEFAULT_SAVE_DIR", str(BASE_DIR / "recordings" / "cloud_gemini")))
TRANSCRIPT_BASE = BASE_DIR / "transcripts"
NOTES_BASE = BASE_DIR / "notes"
OUTPUT_BASE = BASE_DIR / "outputs"
SA_WORKSPACE_BASE = BASE_DIR / "sa_workspace"
GOOGLE_ICS_URLS = [u.strip() for u in os.getenv("GOOGLE_ICS_URL", "").split(",") if u.strip()]

app = FastAPI(title="BPM 會議紀錄與 SA 自動化工作台")

TASK_HISTORY = []

WEB_REC_STATE = {
    "is_recording": False,
    "stop_flag": False,
    "project_code": "DEFAULT",
    "meeting_title": "",
    "date_str": "",
    "started_at": "",
    "auto_generate_sa": False,
}


def get_project_list():
    if PROJECTS_CONFIG_PATH.exists():
        cfg = json.loads(PROJECTS_CONFIG_PATH.read_text(encoding="utf-8"))
        keys = list(cfg.keys())
        return keys if keys else ["DEFAULT"]
    return ["DEFAULT"]


def resolve_project_for_upload(selected_project: str, date_str: str, hint_text: str) -> str:
    """
    當同事上傳打字稿或筆記時，若選擇 AUTO，自動判斷屬於哪一場會議：
    1. 先用檔名或筆記開頭文字比對專案關鍵字（如「驊宏」、「和橋」）
    2. 若無關鍵字，則尋找該日期 (YYYYMMDD) 在 transcripts/ 或 recordings/ 中最新建立的專案資料夾
    3. 都沒有則歸入 DEFAULT
    """
    if selected_project and selected_project != "AUTO":
        return selected_project

    if hint_text.strip():
        matched_proj, _ = parse_project_and_title(hint_text.strip()[:200])
        if matched_proj != "DEFAULT":
            return matched_proj

    latest_mtime = 0.0
    latest_proj = None
    for base_dir in (TRANSCRIPT_BASE, RECORDINGS_BASE):
        if not base_dir.exists():
            continue
        for proj_dir in base_dir.iterdir():
            if not proj_dir.is_dir():
                continue
            target_day = proj_dir / date_str
            if target_day.exists():
                files = [f for f in target_day.iterdir() if f.is_file()]
                if files:
                    newest = max(f.stat().st_mtime for f in files)
                    if newest > latest_mtime:
                        latest_mtime = newest
                        latest_proj = proj_dir.name

    return latest_proj if latest_proj else "DEFAULT"


def detect_nearby_calendar_meeting(buffer_minutes: int = 30):
    """比對目前時間前後 buffer_minutes 分鐘內的 Google 行事曆會議，判斷所屬專案與會議名稱"""
    if not GOOGLE_ICS_URLS:
        return None, None

    now = datetime.datetime.now(datetime.timezone.utc)
    buf = datetime.timedelta(minutes=buffer_minutes)

    for ics_url in GOOGLE_ICS_URLS:
        try:
            resp = requests.get(ics_url, timeout=8)
            resp.raise_for_status()
            cal = icalendar.Calendar.from_ical(resp.content)
            events = recurring_ical_events.of(cal).between(
                now - datetime.timedelta(days=1),
                now + datetime.timedelta(days=1)
            )
            for event in events:
                if str(event.get("STATUS", "")).upper() == "CANCELLED":
                    continue
                dtstart = event.get("DTSTART").dt
                dtend = event.get("DTEND").dt
                if isinstance(dtstart, datetime.datetime) and isinstance(dtend, datetime.datetime):
                    if dtstart.tzinfo is None:
                        dtstart = dtstart.replace(tzinfo=datetime.timezone.utc)
                    if dtend.tzinfo is None:
                        dtend = dtend.replace(tzinfo=datetime.timezone.utc)

                    if (dtstart - buf) <= now <= (dtend + buf):
                        summary = str(event.get("SUMMARY", "臨時會議"))
                        return parse_project_and_title(summary)
        except Exception as e:
            print(f"[網頁比對行事曆異常] {e}")

    return None, None


def web_recording_worker(project_code: str, meeting_title: str, date_str: str, auto_sa: bool):
    """網頁手動錄音背景執行緒"""
    sample_rate = 16000
    channels = 1
    chunk_seconds = 15 * 60
    part = 1

    daily_save_dir = RECORDINGS_BASE / project_code / date_str
    daily_save_dir.mkdir(parents=True, exist_ok=True)

    try:
        while WEB_REC_STATE["is_recording"] and not WEB_REC_STATE["stop_flag"]:
            ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            safe_name = "".join([c for c in meeting_title if c.isalnum() or c in (" ", "_", "-")]).strip() or "ManualMeeting"
            wav_path = daily_save_dir / f"{ts}_{safe_name}_Part{part}.wav"

            with sd.InputStream(samplerate=sample_rate, channels=channels, dtype="int16") as stream:
                with wave.open(str(wav_path), "wb") as wf:
                    wf.setnchannels(channels)
                    wf.setsampwidth(2)
                    wf.setframerate(sample_rate)

                    print(f"🔴 [網頁手動錄音中] {wav_path}")
                    start_t = time.time()
                    while (
                        WEB_REC_STATE["is_recording"]
                        and not WEB_REC_STATE["stop_flag"]
                        and (time.time() - start_t < chunk_seconds)
                    ):
                        data, _ = stream.read(sample_rate)
                        wf.writeframes(data.tobytes())
            part += 1

    except Exception as e:
        print(f"❌ [網頁錄音異常] {e}")

    finally:
        WEB_REC_STATE["is_recording"] = False
        WEB_REC_STATE["stop_flag"] = False
        print(f"⏹️ [網頁錄音結束] 檔案已存於 {daily_save_dir}，開始背景轉錄與生成文件...")

        task_id = f"REC_{project_code}_{date_str}_{int(time.time())}"
        TASK_HISTORY.append({
            "id": task_id,
            "created_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "project": project_code,
            "date": date_str,
            "sa": auto_sa,
            "status": "🕒 錄音結束，排隊轉錄中",
        })
        recorded_wavs = [str(p) for p in sorted(daily_save_dir.glob("*.wav"))]
        execute_full_pipeline(task_id, project_code, date_str, auto_sa, target_audio_paths=recorded_wavs)


def execute_full_pipeline(
    task_id: str,
    project_code: str,
    date_str: str,
    generate_sa: bool,
    target_audio_paths: List[str] = None,
):
    """背景執行精準流水線：僅轉錄本次指定音檔 -> 融合同場會議逐字稿與筆記 -> 產會議紀錄 & SA -> 發送完成通知"""
    for item in TASK_HISTORY:
        if item["id"] == task_id:
            item["status"] = "⏳ 執行中（正在處理與生成文件...）"
            break

    try:
        if target_audio_paths:
            for audio_p in target_audio_paths:
                transcribe_audio_file(audio_p)

        transcript_text, notes_text = collect_project_daily_inputs(project_code, date_str)
        if not transcript_text and not notes_text:
            raise ValueError(f"找不到 {project_code}/{date_str} 的逐字稿或筆記內容。")

        project_cfg = get_project_config(project_code)
        structured_data = analyze_meeting_content(project_cfg, transcript_text, notes_text)
        export_meeting_from_template(project_code, project_cfg, structured_data, date_str)
        push_tasks_to_google_sheets(project_cfg, structured_data)

        run_sa = generate_sa or ("#SA" in notes_text.upper())
        if run_sa:
            run_daily_sa_generation(date_str)

        for item in TASK_HISTORY:
            if item["id"] == task_id:
                item["status"] = "✅ 已完成"
                item["finished_at"] = datetime.datetime.now().strftime("%H:%M:%S")
                break

        # 發送桌面通知與 LINE 通知
        notify_pipeline_result(
            project_code=project_code,
            date_str=date_str,
            task_count=len(structured_data.engineer_tasks),
            sa_generated=run_sa,
            success=True,
        )

    except Exception as e:
        for item in TASK_HISTORY:
            if item["id"] == task_id:
                item["status"] = f"❌ 失敗：{e}"
                item["finished_at"] = datetime.datetime.now().strftime("%H:%M:%S")
                break

        notify_pipeline_result(
            project_code=project_code,
            date_str=date_str,
            success=False,
            error_msg=str(e),
        )
def save_uploaded_files(files: List[UploadFile], target_dir: Path) -> List[str]:
    """批次儲存多選上傳的檔案至指定資料夾，回傳實際儲存的檔案路徑清單"""
    saved_paths = []
    if not files:
        return saved_paths
    target_dir.mkdir(parents=True, exist_ok=True)
    for up_file in files:
        if up_file and up_file.filename:
            safe_filename = Path(up_file.filename).name
            dest = target_dir / safe_filename
            with dest.open("wb") as f:
                shutil.copyfileobj(up_file.file, f)
            saved_paths.append(str(dest))
    return saved_paths


def build_recent_meetings_html(max_meetings: int = 3) -> str:
    """掃描最近 max_meetings 場會議，產生可縮合 (<details>) 的分類下載區塊"""
    meetings_map = {}

    def ensure_group(proj: str, date_str: str):
        key = (proj, date_str)
        if key not in meetings_map:
            meetings_map[key] = {
                "project": proj,
                "date": date_str,
                "latest_mtime": 0.0,
                "meeting_docs": [],
                "transcripts": [],
                "sa_docs": [],
            }
        return meetings_map[key]

    if OUTPUT_BASE.exists():
        for f in OUTPUT_BASE.rglob("*.docx"):
            if f.name.startswith("~$") or not f.is_file():
                continue
            date_folder = f.parent.name
            proj_folder = f.parent.parent.name
            if len(date_folder) == 8 and date_folder.isdigit():
                grp = ensure_group(proj_folder, date_folder)
                mtime = f.stat().st_mtime
                grp["latest_mtime"] = max(grp["latest_mtime"], mtime)
                rel_path = f.relative_to(BASE_DIR).as_posix()
                link_html = f'<li><a href="/download?path={rel_path}">{f.name}</a></li>'
                if "_SA_" in f.name:
                    grp["sa_docs"].append((mtime, link_html))
                else:
                    grp["meeting_docs"].append((mtime, link_html))

    if TRANSCRIPT_BASE.exists():
        for f in TRANSCRIPT_BASE.rglob("*.txt"):
            if not f.is_file():
                continue
            date_folder = f.parent.name
            proj_folder = f.parent.parent.name
            if len(date_folder) == 8 and date_folder.isdigit():
                grp = ensure_group(proj_folder, date_folder)
                mtime = f.stat().st_mtime
                grp["latest_mtime"] = max(grp["latest_mtime"], mtime)
                rel_path = f.relative_to(BASE_DIR).as_posix()
                link_html = f'<li><a href="/download?path={rel_path}">{f.name}</a></li>'
                grp["transcripts"].append((mtime, link_html))

    if not meetings_map:
        return '<p style="color:#888;">目前尚無任何產出檔案或逐字稿。</p>'

    sorted_groups = sorted(
        meetings_map.values(),
        key=lambda g: (g["latest_mtime"], g["date"]),
        reverse=True
    )[:max_meetings]

    blocks_html = []
    for idx, grp in enumerate(sorted_groups):
        open_attr = " open" if idx == 0 else ""
        m_list = "".join(x[1] for x in sorted(grp["meeting_docs"], reverse=True)) or "<li style='color:#999;'>尚無會議紀錄</li>"
        t_list = "".join(x[1] for x in sorted(grp["transcripts"], reverse=True)) or "<li style='color:#999;'>尚無逐字稿</li>"
        sa_list = "".join(x[1] for x in sorted(grp["sa_docs"], reverse=True)) or "<li style='color:#999;'>本場無產出 SA</li>"

        total_count = len(grp["meeting_docs"]) + len(grp["transcripts"]) + len(grp["sa_docs"])

        blocks_html.append(f"""
        <details class="meeting-accordion"{open_attr}>
            <summary>
                <span>📁 <b>{grp['project']}</b> / {grp['date']}</span>
                <span class="summary-meta">會議紀錄 {len(grp['meeting_docs'])} 份 ｜ 逐字稿 {len(grp['transcripts'])} 份 ｜ SA {len(grp['sa_docs'])} 份（共 {total_count} 檔，點擊展開/收合）</span>
            </summary>
            <div class="accordion-body">
                <div class="cat-box">
                    <h4>📝 會議紀錄</h4>
                    <ul>{m_list}</ul>
                </div>
                <div class="cat-box">
                    <h4>🎙️ 逐字稿</h4>
                    <ul>{t_list}</ul>
                </div>
                <div class="cat-box">
                    <h4>📐 SA 規格書</h4>
                    <ul>{sa_list}</ul>
                </div>
            </div>
        </details>
        """)

    return "\n".join(blocks_html)
    
@app.post("/line/webhook")
async def line_webhook_capture(request: Request):
    body = await request.json()
    for event in body.get("events", []):
        user_id = event.get("source", {}).get("userId")
        event_type = event.get("type")
        msg_text = event.get("message", {}).get("text", "")
        if user_id:
            print(f"\n🔔 [捕獲 LINE 互動] 類型：{event_type} ｜ 訊息：{msg_text} ｜ User ID：{user_id}\n")
    return {"status": "ok"}

@app.get("/", response_class=HTMLResponse)
async def index():
    today_str = datetime.datetime.now().strftime("%Y%m%d")
    projects = get_project_list()
    options_html = "".join([f'<option value="{p}">{p}</option>' for p in projects])

    if WEB_REC_STATE["is_recording"]:
        rec_panel_html = f"""
        <div style="background:#fff1f0; border:1px solid #ffa39e; padding:16px; border-radius:6px;">
            <div style="color:#cf1322; font-weight:bold; font-size:16px;">
                🔴 正在錄音中 — 專案：【{WEB_REC_STATE['project_code']}】｜會議：{WEB_REC_STATE['meeting_title']}
            </div>
            <div style="font-size:13px; color:#555; margin-top:4px;">
                開始時間：{WEB_REC_STATE['started_at']} ｜ 存檔資料夾：<code>recordings/.../{WEB_REC_STATE['project_code']}/{WEB_REC_STATE['date_str']}/</code>
            </div>
            <form action="/record/stop" method="post" style="margin-top:12px;">
                <button type="submit" style="background:#cf1322; margin-top:0;">⏹️ 停止錄音並自動產出文件</button>
            </form>
        </div>
        """
    else:
        rec_panel_html = f"""
        <form action="/record/start" method="post">
            <div class="grid-2">
                <div>
                    <label>錄音歸類專案：</label>
                    <select name="project_choice">
                        <option value="AUTO">✨ 自動偵測（比對前後 30 分鐘行事曆，無則存 DEFAULT/YYYYMMDD）</option>
                        {options_html}
                    </select>
                </div>
                <div>
                    <label>自訂會議名稱（選填，留白則帶入行事曆標題或「臨時會議」）：</label>
                    <input type="text" name="custom_title" placeholder="例如：採購單需求臨時討論">
                </div>
            </div>
            <div class="checkbox-box" style="margin-top:12px;">
                <label style="margin:0; cursor:pointer;">
                    <input type="checkbox" name="auto_sa" value="true"> 錄音結束後自動產出 / 更新 BPM SA 規格書
                </label>
            </div>
            <button type="submit" style="background:#1e7e34;">🎙️ 立即開始錄音</button>
        </form>
        """

    status_rows = ""
    for t in reversed(TASK_HISTORY[-8:]):
        status_rows += f"""
        <tr>
            <td>{t['created_at']}</td>
            <td><b>{t['project']}</b></td>
            <td>{t['date']}</td>
            <td>{'是' if t['sa'] else '否'}</td>
            <td>{t['status']}</td>
        </tr>
        """

    recent_meetings_html = build_recent_meetings_html(max_meetings=3)

    return f"""
    <!DOCTYPE html>
    <html lang="zh-TW">
    <head>
        <meta charset="utf-8">
        <title>BPM 會議紀錄與 SA 自動化工作台</title>
        <style>
            body {{ font-family: "Microsoft JhengHei", sans-serif; max-width: 1020px; margin: 28px auto; padding: 0 20px; line-height: 1.6; color: #222; background: #f5f7fa; }}
            h2 {{ color: #1f3c70; border-bottom: 2px solid #2F5597; padding-bottom: 8px; }}
            .card {{ border: 1px solid #dce1e8; border-radius: 8px; padding: 20px; margin-bottom: 22px; background: #ffffff; box-shadow: 0 1px 3px rgba(0,0,0,0.05); }}
            .grid-2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }}
            label {{ display: block; font-weight: bold; margin-top: 12px; font-size: 14px; }}
            input[type="text"], select, textarea {{ width: 100%; padding: 8px 10px; margin-top: 4px; box-sizing: border-box; border: 1px solid #ccc; border-radius: 4px; font-family: inherit; }}
            input[type="file"] {{ margin-top: 6px; }}
            .checkbox-box {{ margin-top: 16px; padding: 10px 12px; background: #f0f4fa; border-left: 4px solid #2F5597; border-radius: 4px; }}
            button {{ margin-top: 16px; padding: 10px 22px; background: #2F5597; color: white; border: none; border-radius: 5px; cursor: pointer; font-size: 15px; font-weight: bold; }}
            button:hover {{ opacity: 0.92; }}
            table {{ width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 14px; }}
            th, td {{ border: 1px solid #e0e0e0; padding: 8px 10px; text-align: left; }}
            th {{ background: #f2f4f8; }}
            ul {{ padding-left: 18px; margin: 6px 0; }}
            li {{ margin-bottom: 5px; font-size: 13.5px; word-break: break-all; }}
            a {{ color: #1a56db; text-decoration: none; font-weight: 500; }}
            a:hover {{ text-decoration: underline; }}
            .hint {{ font-size: 12.5px; color: #666; margin-top: 2px; }}

            details.meeting-accordion {{ border: 1px solid #cfd8e3; border-radius: 6px; margin-bottom: 12px; background: #fafbfd; overflow: hidden; }}
            details.meeting-accordion summary {{ padding: 12px 16px; background: #eef3fa; cursor: pointer; font-size: 15px; color: #1f3c70; display: flex; justify-content: space-between; align-items: center; user-select: none; }}
            details.meeting-accordion summary:hover {{ background: #e2ebf7; }}
            .summary-meta {{ font-size: 12.5px; color: #556; font-weight: normal; }}
            .accordion-body {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 14px; padding: 14px 16px; background: #fff; border-top: 1px solid #dce3ec; }}
            .cat-box {{ background: #f9fafc; border: 1px solid #e6ebf1; border-radius: 6px; padding: 10px 12px; }}
            .cat-box h4 {{ margin: 0 0 8px 0; font-size: 14px; color: #2F5597; border-bottom: 1px solid #e0e6ed; padding-bottom: 4px; }}
        </style>
    </head>
    <body>
        <h2>📋 會議紀錄與 BPM SA 自動化工作台</h2>

        <div class="card">
            <h3>0. 現場即時錄音控制（臨時會議 / 提早開會用）</h3>
            {rec_panel_html}
        </div>

        <div class="card">
            <h3>1. 上傳打字稿 / 紙本表單並生成文件（自動與同日錄音合併）</h3>
            <form action="/process" method="post" enctype="multipart/form-data">
                <div class="grid-2">
                    <div>
                        <label>選擇歸屬專案：</label>
                        <select name="project_code">
                            <option value="AUTO">✨ 自動對齊（依關鍵字或當日最新錄音專案自動合併）</option>
                            {options_html}
                        </select>
                    </div>
                    <div>
                        <label>會議日期 (YYYYMMDD)：</label>
                        <input type="text" name="date_str" value="{today_str}" required>
                    </div>
                </div>

                <label>直接貼上手打會議筆記（選填，將自動與語音逐字稿融合）：</label>
                <textarea name="note_text" rows="5" placeholder="在此貼上會議決議、欄位規則或修改重點..."></textarea>

                <div class="grid-2">
                    <div>
                        <label>上傳手打筆記檔 (.txt，可多選)：</label>
                        <input type="file" name="note_files" accept=".txt" multiple>
                    </div>
                    <div>
                        <label>上傳錄音檔 (.wav / .mp3 / .m4a，可多選)：</label>
                        <input type="file" name="audio_files" accept=".wav,.mp3,.m4a" multiple>
                        <div class="hint">僅轉錄本次上傳的音檔，不重掃歷史資料夾</div>
                    </div>
                </div>

                <div class="grid-2">
                    <div>
                        <label>上傳「原始紙本 Word 表單」(.docx，可多選)：</label>
                        <input type="file" name="paper_form_files" accept=".docx" multiple>
                        <div class="hint">檔名請包含表單名稱，系統會自動對應各張表單建立初版 SA</div>
                    </div>
                    <div>
                        <label>上傳「既有最新版 SA」(.docx，可多選)：</label>
                        <input type="file" name="existing_sa_files" accept=".docx" multiple>
                        <div class="hint">可一次上傳多份舊版 SA 作為本次改版基準</div>
                    </div>
                </div>

                <div class="checkbox-box">
                    <label style="margin: 0; cursor: pointer;">
                        <input type="checkbox" name="generate_sa" value="true"> 同時產出 / 更新 BPM SA 規格書（支援單次多表單自動拆分）
                    </label>
                </div>

                <button type="submit">🚀 送出並開始生成</button>
            </form>
        </div>

        <div class="card">
            <h3>2. 近期執行任務進度（<a href="/">點此重新整理狀態</a>）</h3>
            <table>
                <thead>
                    <tr><th>送出時間</th><th>專案</th><th>會議日期</th><th>產出 SA</th><th>目前狀態</th></tr>
                </thead>
                <tbody>
                    {status_rows if status_rows else '<tr><td colspan="5" style="text-align:center;color:#888;">尚無執行紀錄</td></tr>'}
                </tbody>
            </table>
        </div>

        <div class="card">
            <h3>3. 最新產出文件與逐字稿下載（僅顯示最近 3 次會議，點擊標題可展開 / 收合）</h3>
            {recent_meetings_html}
        </div>
    </body>
    </html>
    """


@app.post("/record/start")
async def start_web_recording(
    project_choice: str = Form("AUTO"),
    custom_title: str = Form(""),
    auto_sa: bool = Form(False),
):
    if not WEB_REC_STATE["is_recording"]:
        today_str = datetime.datetime.now().strftime("%Y%m%d")
        cal_proj, cal_title = detect_nearby_calendar_meeting(buffer_minutes=30)

        if project_choice == "AUTO":
            resolved_proj = cal_proj if cal_proj else "DEFAULT"
        else:
            resolved_proj = project_choice

        resolved_title = custom_title.strip() or cal_title or "臨時會議"

        WEB_REC_STATE.update({
            "is_recording": True,
            "stop_flag": False,
            "project_code": resolved_proj,
            "meeting_title": resolved_title,
            "date_str": today_str,
            "started_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "auto_generate_sa": auto_sa,
        })

        threading.Thread(
            target=web_recording_worker,
            args=(resolved_proj, resolved_title, today_str, auto_sa),
            daemon=True,
        ).start()

    return RedirectResponse(url="/", status_code=303)


@app.post("/record/stop")
async def stop_web_recording():
    if WEB_REC_STATE["is_recording"]:
        WEB_REC_STATE["stop_flag"] = True
    return RedirectResponse(url="/", status_code=303)


@app.post("/process", response_class=HTMLResponse)
async def process_submission(
    background_tasks: BackgroundTasks,
    project_code: str = Form("AUTO"),
    date_str: str = Form(...),
    note_text: str = Form(""),
    note_files: List[UploadFile] = File(default=[]),
    audio_files: List[UploadFile] = File(default=[]),
    paper_form_files: List[UploadFile] = File(default=[]),
    existing_sa_files: List[UploadFile] = File(default=[]),
    generate_sa: bool = Form(False),
):
    # 組合線索文字，若專案選 AUTO 則自動對齊到該日期對應的會議專案
    uploaded_filenames = " ".join([f.filename for f in (note_files + audio_files + paper_form_files) if f and f.filename])
    hint_text = f"{uploaded_filenames} {note_text[:150]}"
    resolved_project = resolve_project_for_upload(project_code, date_str, hint_text)

    notes_dir = NOTES_BASE / resolved_project / date_str
    notes_dir.mkdir(parents=True, exist_ok=True)

    # 1. 儲存網頁貼上的手打筆記
    if note_text.strip():
        ts = datetime.datetime.now().strftime("%H%M%S")
        (notes_dir / f"web_note_{ts}.txt").write_text(note_text.strip(), encoding="utf-8")

    # 2. 批次儲存多份手打筆記檔 (.txt)
    save_uploaded_files(note_files, notes_dir)

    # 3. 批次儲存多段錄音檔，並取得本次上傳的檔案路徑清單
    uploaded_audio_paths = save_uploaded_files(audio_files, RECORDINGS_BASE / resolved_project / date_str)

    # 4. 批次儲存多份原始紙本 Word (.docx)
    save_uploaded_files(paper_form_files, SA_WORKSPACE_BASE / resolved_project / "raw_paper_forms")

    # 5. 批次儲存多份既有最新版 SA (.docx)
    save_uploaded_files(existing_sa_files, SA_WORKSPACE_BASE / resolved_project / "active_sa")

    task_id = f"{resolved_project}_{date_str}_{int(datetime.datetime.now().timestamp())}"
    TASK_HISTORY.append({
        "id": task_id,
        "created_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "project": resolved_project,
        "date": date_str,
        "sa": generate_sa,
        "status": "🕒 排隊中",
    })

    background_tasks.add_task(
        execute_full_pipeline,
        task_id,
        resolved_project,
        date_str,
        generate_sa,
        uploaded_audio_paths
    )

    return f"""
    <!DOCTYPE html>
    <html lang="zh-TW">
    <head><meta charset="utf-8"><meta http-equiv="refresh" content="3;url=/"></head>
    <body style="font-family: Microsoft JhengHei; padding: 40px; line-height: 1.8;">
        <h3>✅ 已收到您的資料，並自動歸類至【{resolved_project} / {date_str}】！</h3>
        <p>頁面將於 3 秒後自動返回工作台首頁，您可在首頁「近期執行任務進度」查看完成狀態並下載檔案。</p>
        <a href="/">立即返回工作台首頁 →</a>
    </body>
    </html>
    """


@app.get("/download")
async def download_file(path: str):
    target = (BASE_DIR / path).resolve()
    if BASE_DIR in target.parents and target.exists() and target.is_file():
        return FileResponse(path=target, filename=target.name)
    return {"error": "檔案不存在或無權限存取"}


if __name__ == "__main__":
    import uvicorn
    hostname = socket.gethostname()
    print(f"=== 會議紀錄與 SA 自動化工作台已啟動 ===")
    print(f"• 本機開啟：http://localhost:8000")
    print(f"• 同事內網免記 IP 開啟：http://{hostname}:8000 或 http://{hostname}.local:8000\n")
    uvicorn.run(app, host="0.0.0.0", port=8000)