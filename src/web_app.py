import os
import sys
import json
import time
import shutil
import socket
import datetime
import threading
from pathlib import Path
from typing import List
from dotenv import load_dotenv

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

load_dotenv(BASE_DIR / ".env")

from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Request
from fastapi.responses import HTMLResponse, FileResponse
import uvicorn
import requests
import icalendar
import recurring_ical_events

from transcribe_audio import transcribe_audio_file
from generate_docs import (
    collect_project_daily_inputs,
    get_project_config,
    analyze_meeting_content,
    export_meeting_from_template,
    push_tasks_to_google_sheets,
)
from generate_sa import run_daily_sa_generation
from notifier import notify_pipeline_result

RECORDINGS_BASE = Path(os.getenv("DEFAULT_SAVE_DIR", str(BASE_DIR / "recordings" / "cloud_gemini")))
TRANSCRIPT_BASE = BASE_DIR / "transcripts"
NOTES_BASE = BASE_DIR / "notes"
OUTPUT_BASE = BASE_DIR / "outputs"
SA_WORKSPACE_BASE = BASE_DIR / "sa_workspace"
LOGS_DIR = BASE_DIR / "logs"
TASK_HISTORY_FILE = LOGS_DIR / "task_history.json"
MANUAL_LOCK_FILE = BASE_DIR / ".manual_recording.lock"

LOGS_DIR.mkdir(parents=True, exist_ok=True)
GOOGLE_ICS_URLS = [u.strip() for u in os.getenv("GOOGLE_ICS_URL", "").split(",") if u.strip()]

app = FastAPI(title="BPM & 會議自動化團隊工作台")


# ================= 持久化 Log 與任務紀錄管理 =================
def load_task_history() -> list:
    if TASK_HISTORY_FILE.exists():
        try:
            return json.loads(TASK_HISTORY_FILE.read_text(encoding="utf-8"))
        except Exception:
            return []
    return []


def save_task_history(history: list):
    try:
        TASK_HISTORY_FILE.write_text(json.dumps(history[:40], ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


def append_system_log(message: str):
    """寫入每日系統執行 Log 檔（logs/web_app_YYYYMMDD.log）"""
    today_s = datetime.datetime.now().strftime("%Y%m%d")
    ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    log_path = LOGS_DIR / f"web_app_{today_s}.log"
    line = f"[{ts}] {message}"
    print(line)
    try:
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except Exception:
        pass


TASK_HISTORY = load_task_history()


def load_projects() -> dict:
    if PROJECTS_CONFIG_PATH.exists():
        return json.loads(PROJECTS_CONFIG_PATH.read_text(encoding="utf-8"))
    return {"DEFAULT": {"project_name": "一般專案"}}


def match_project_by_text(text: str, projects: dict) -> str:
    clean_text = text.strip()
    if not clean_text:
        return "DEFAULT"
    for proj_key, cfg in projects.items():
        if proj_key == "DEFAULT":
            continue
        aliases = [proj_key, cfg.get("project_name", "")] + cfg.get("keywords", [])
        for alias in aliases:
            if alias and alias.lower() in clean_text.lower():
                return proj_key
    return "DEFAULT"


def detect_calendar_project_around_now(projects: dict) -> str:
    if not GOOGLE_ICS_URLS:
        return "DEFAULT"
    now = datetime.datetime.now(datetime.timezone.utc)
    window_start = now - datetime.timedelta(minutes=30)
    window_end = now + datetime.timedelta(minutes=30)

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
                    if dtstart <= window_end and dtend >= window_start:
                        summary = str(event.get("SUMMARY", ""))
                        matched = match_project_by_text(summary, projects)
                        if matched != "DEFAULT":
                            return matched
        except Exception as e:
            append_system_log(f"[日曆專案比對略過] {e}")
    return "DEFAULT"


def resolve_project_for_upload(selected_project: str, date_str: str, hint_text: str) -> str:
    if selected_project and selected_project != "AUTO":
        return selected_project

    projects = load_projects()
    matched = match_project_by_text(hint_text, projects)
    if matched != "DEFAULT":
        return matched

    cal_matched = detect_calendar_project_around_now(projects)
    if cal_matched != "DEFAULT":
        return cal_matched

    latest_proj = "DEFAULT"
    latest_mtime = 0.0
    for base_dir in (TRANSCRIPT_BASE, RECORDINGS_BASE, OUTPUT_BASE):
        if not base_dir.exists():
            continue
        for proj_dir in base_dir.iterdir():
            if not proj_dir.is_dir() or proj_dir.name == "DEFAULT":
                continue
            date_dir = proj_dir / date_str
            if date_dir.exists():
                for f in date_dir.iterdir():
                    if f.is_file() and f.stat().st_mtime > latest_mtime:
                        latest_mtime = f.stat().st_mtime
                        latest_proj = proj_dir.name
    return latest_proj


def update_task_status(task_id: str, status: str, finished: bool = False):
    for item in TASK_HISTORY:
        if item["id"] == task_id:
            item["status"] = status
            if finished:
                item["finished_at"] = datetime.datetime.now().strftime("%H:%M:%S")
            break
    save_task_history(TASK_HISTORY)


def execute_full_pipeline(
    task_id: str,
    project_code: str,
    date_str: str,
    generate_sa: bool,
    target_audio_paths: List[str] = None,
):
    """背景執行精準流水線：僅轉錄本次指定音檔 -> 融合同場會議所有逐字稿與筆記 -> 產會議紀錄 & SA -> 發送通知"""
    update_task_status(task_id, "⏳ 執行中（正在轉錄與生成文件...）")
    append_system_log(f"[{task_id}] 開始執行流水線 | 專案={project_code} | 日期={date_str} | 音檔數={len(target_audio_paths or [])}")

    try:
        if target_audio_paths:
            for audio_p in target_audio_paths:
                append_system_log(f"[{task_id}] 轉錄音檔：{Path(audio_p).name}")
                transcribe_audio_file(audio_p)

        transcript_text, notes_text = collect_project_daily_inputs(project_code, date_str)
        if not transcript_text and not notes_text:
            raise ValueError(f"找不到 {project_code}/{date_str} 的任何逐字稿或筆記內容。")

        project_cfg = get_project_config(project_code)
        append_system_log(f"[{task_id}] 呼叫 AI 結構化分析會議內容...")
        structured_data = analyze_meeting_content(project_cfg, transcript_text, notes_text)

        out_doc = export_meeting_from_template(project_code, project_cfg, structured_data, date_str)
        append_system_log(f"[{task_id}] 會議紀錄產出完成：{out_doc.name}")

        push_tasks_to_google_sheets(project_cfg, structured_data)
        append_system_log(f"[{task_id}] Google Sheets 待辦同步完成（{len(structured_data.engineer_tasks)} 筆）")

        run_sa = generate_sa or ("#SA" in notes_text.upper())
        if run_sa:
            append_system_log(f"[{task_id}] 開始執行 SA 規格書生成...")
            run_daily_sa_generation(date_str)
            append_system_log(f"[{task_id}] SA 規格書產出完成")

        update_task_status(task_id, "✅ 已完成", finished=True)
        append_system_log(f"[{task_id}] 全部任務圓滿完成！")

        notify_pipeline_result(
            project_code=project_code,
            date_str=date_str,
            task_count=len(structured_data.engineer_tasks),
            sa_generated=run_sa,
            success=True,
        )

    except Exception as e:
        err_str = str(e)
        update_task_status(task_id, f"❌ 失敗：{err_str}", finished=True)
        append_system_log(f"[{task_id}] ❌ 執行失敗：{err_str}")

        notify_pipeline_result(
            project_code=project_code,
            date_str=date_str,
            success=False,
            error_msg=err_str,
        )


# ================= API 端點區 =================

@app.post("/line/webhook")
async def line_webhook_capture(request: Request):
    """初期收集加好友同事 User ID 用"""
    body = await request.json()
    for event in body.get("events", []):
        user_id = event.get("source", {}).get("userId")
        event_type = event.get("type")
        msg_text = event.get("message", {}).get("text", "")
        if user_id:
            append_system_log(f"🔔 [捕獲 LINE 互動] 類型：{event_type} ｜ 訊息：{msg_text} ｜ User ID：{user_id}")
    return {"status": "ok"}


@app.post("/api/manual-lock")
def set_manual_recording_lock(active: bool = Form(...), project_code: str = Form("AUTO"), user_label: str = Form("同事")):
    """手動錄音優先鎖：任一瀏覽器啟動錄音時寫入鎖定檔，通知背景 recorder.py 立刻讓出權限"""
    if active:
        MANUAL_LOCK_FILE.write_text(f"{user_label}|{project_code}|{datetime.datetime.now().isoformat()}", encoding="utf-8")
        append_system_log(f"🎙️ [手動錄音優先鎖啟動] 操作人：{user_label} | 專案：{project_code}（已通知背景自動錄音讓位）")
    else:
        MANUAL_LOCK_FILE.unlink(missing_ok=True)
        append_system_log(f"⏹️ [手動錄音優先鎖解除] 操作人：{user_label}")
    return {"status": "ok", "locked": active}


@app.get("/api/session-materials")
def get_session_materials(project_code: str, date_str: str):
    """查詢指定專案與日期目前已收集的所有素材（錄音、逐字稿、筆記、SA 原料）與共編筆記內容"""
    target_proj = project_code if project_code != "AUTO" else resolve_project_for_upload("AUTO", date_str, "")

    rec_dir = RECORDINGS_BASE / target_proj / date_str
    trans_dir = TRANSCRIPT_BASE / target_proj / date_str
    notes_dir = NOTES_BASE / target_proj / date_str
    raw_sa_dir = SA_WORKSPACE_BASE / target_proj / "raw_paper_forms"
    act_sa_dir = SA_WORKSPACE_BASE / target_proj / "active_sa"

    recordings = sorted([f.name for f in rec_dir.iterdir() if f.is_file()]) if rec_dir.exists() else []
    transcripts = sorted([f.name for f in trans_dir.iterdir() if f.is_file()]) if trans_dir.exists() else []
    note_files = sorted([f.name for f in notes_dir.iterdir() if f.is_file()]) if notes_dir.exists() else []
    raw_forms = sorted([f.name for f in raw_sa_dir.iterdir() if f.is_file()]) if raw_sa_dir.exists() else []
    active_sas = sorted([f.name for f in act_sa_dir.iterdir() if f.is_file()]) if act_sa_dir.exists() else []

    # 讀取或彙整現有筆記內容供線上共編預覽
    shared_note_path = notes_dir / "shared_collab_notes.txt"
    shared_note_content = shared_note_path.read_text(encoding="utf-8") if shared_note_path.exists() else ""

    return {
        "resolved_project": target_proj,
        "date_str": date_str,
        "recordings": recordings,
        "transcripts": transcripts,
        "note_files": note_files,
        "raw_forms": raw_forms,
        "active_sas": active_sas,
        "shared_note_content": shared_note_content,
    }


@app.post("/api/save-collab-note")
def save_collab_note(
    project_code: str = Form(...),
    date_str: str = Form(...),
    author_name: str = Form("匿名同事"),
    note_content: str = Form(...),
    mode: str = Form("append"),  # append=追加在後方, overwrite=覆寫整份共編筆記
):
    """線上多人共同編輯筆記：支援追加段落或整份更新儲存"""
    target_proj = resolve_project_for_upload(project_code, date_str, note_content)
    notes_dir = NOTES_BASE / target_proj / date_str
    notes_dir.mkdir(parents=True, exist_ok=True)
    shared_note_path = notes_dir / "shared_collab_notes.txt"

    ts = datetime.datetime.now().strftime("%H:%M")
    clean_author = author_name.strip() or "同事"
    clean_text = note_content.strip()

    if mode == "overwrite":
        shared_note_path.write_text(clean_text, encoding="utf-8")
    else:
        if not clean_text:
            raise HTTPException(status_code=400, detail="筆記內容不可為空")
        existing = shared_note_path.read_text(encoding="utf-8").strip() if shared_note_path.exists() else ""
        block = f"【{clean_author} @ {ts}】\n{clean_text}"
        new_full = f"{existing}\n\n{block}".strip() if existing else block
        shared_note_path.write_text(new_full, encoding="utf-8")

    append_system_log(f"📝 [線上共編筆記儲存] 專案={target_proj} | 日期={date_str} | 編輯者={clean_author} | 模式={mode}")
    return {
        "status": "ok",
        "resolved_project": target_proj,
        "full_text": shared_note_path.read_text(encoding="utf-8"),
    }


@app.post("/api/rerun-pipeline")
def rerun_existing_pipeline(
    project_code: str = Form(...),
    date_str: str = Form(...),
    generate_sa: bool = Form(False),
):
    """一鍵重新融合該專案/日期的所有逐字稿與筆記，重新產出會議紀錄與 SA"""
    target_proj = resolve_project_for_upload(project_code, date_str, "")
    task_id = datetime.datetime.now().strftime("%H%M%S")
    TASK_HISTORY.insert(0, {
        "id": task_id,
        "project": target_proj,
        "date": date_str,
        "status": "🕒 排隊中（一鍵重新融合產出）",
        "created_at": datetime.datetime.now().strftime("%H:%M:%S"),
        "finished_at": "-",
    })
    save_task_history(TASK_HISTORY)

    threading.Thread(
        target=execute_full_pipeline,
        args=(task_id, target_proj, date_str, generate_sa, []),
        daemon=True,
    ).start()

    return {"status": "started", "task_id": task_id, "resolved_project": target_proj}


@app.post("/submit")
async def process_submission(
    project_code: str = Form(...),
    date_str: str = Form(...),
    note_text: str = Form(""),
    generate_sa: bool = Form(False),
    note_files: List[UploadFile] = File(default=[]),
    audio_files: List[UploadFile] = File(default=[]),
    raw_form_files: List[UploadFile] = File(default=[]),
    active_sa_file: UploadFile = File(default=None),
):
    """接收網頁端錄音檔、筆記、表單與既有 SA，儲存至對應專案資料夾並啟動背景流水線"""
    uploaded_filenames = " ".join([f.filename for f in (note_files + audio_files + raw_form_files) if f and f.filename])
    hint_text = f"{uploaded_filenames} {note_text}"
    resolved_project = resolve_project_for_upload(project_code, date_str, hint_text)

    saved_items = []
    saved_audio_paths = []
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    # 1. 儲存手打文字筆記（若從網頁送出表單也一併寫入共編筆記檔，方便統一檢視與編輯）
    if note_text.strip():
        notes_dir = NOTES_BASE / resolved_project / date_str
        notes_dir.mkdir(parents=True, exist_ok=True)
        shared_note_path = notes_dir / "shared_collab_notes.txt"
        existing = shared_note_path.read_text(encoding="utf-8").strip() if shared_note_path.exists() else ""
        block = f"【網頁送出 @ {datetime.datetime.now().strftime('%H:%M')}】\n{note_text.strip()}"
        shared_note_path.write_text(f"{existing}\n\n{block}".strip() if existing else block, encoding="utf-8")
        saved_items.append("網頁文字筆記")

    # 2. 儲存上傳的 .txt 筆記檔
    for nf in note_files:
        if nf and nf.filename:
            notes_dir = NOTES_BASE / resolved_project / date_str
            notes_dir.mkdir(parents=True, exist_ok=True)
            n_path = notes_dir / f"{ts}_{Path(nf.filename).name}"
            n_path.write_bytes(await nf.read())
            saved_items.append(f"筆記檔 ({nf.filename})")

    # 3. 儲存錄音檔（包含瀏覽器直接錄製的 .webm/.ogg 與手動上傳的 .wav/.mp3/.m4a）
    for af in audio_files:
        if af and af.filename:
            rec_dir = RECORDINGS_BASE / resolved_project / date_str
            rec_dir.mkdir(parents=True, exist_ok=True)
            a_path = rec_dir / f"{ts}_{Path(af.filename).name}"
            a_path.write_bytes(await af.read())
            saved_audio_paths.append(str(a_path))
            saved_items.append(f"錄音檔 ({af.filename})")

    # 4. 儲存原始紙本表單
    for rf in raw_form_files:
        if rf and rf.filename:
            raw_dir = SA_WORKSPACE_BASE / resolved_project / "raw_paper_forms"
            raw_dir.mkdir(parents=True, exist_ok=True)
            r_path = raw_dir / Path(rf.filename).name
            r_path.write_bytes(await rf.read())
            saved_items.append(f"紙本表單 ({rf.filename})")

    # 5. 儲存既有最新版 SA
    if active_sa_file and active_sa_file.filename:
        act_dir = SA_WORKSPACE_BASE / resolved_project / "active_sa"
        act_dir.mkdir(parents=True, exist_ok=True)
        for old_f in act_dir.glob("*.docx"):
            old_f.unlink()
        s_path = act_dir / Path(active_sa_file.filename).name
        s_path.write_bytes(await active_sa_file.read())
        saved_items.append(f"既有SA ({active_sa_file.filename})")

    if not saved_items:
        raise HTTPException(status_code=400, detail="請至少輸入筆記或上傳一個檔案再送出！")

    task_id = datetime.datetime.now().strftime("%H%M%S")
    TASK_HISTORY.insert(0, {
        "id": task_id,
        "project": resolved_project,
        "date": date_str,
        "status": f"🕒 排隊中（已收：{', '.join(saved_items)}）",
        "created_at": datetime.datetime.now().strftime("%H:%M:%S"),
        "finished_at": "-",
    })
    save_task_history(TASK_HISTORY)

    threading.Thread(
        target=execute_full_pipeline,
        args=(task_id, resolved_project, date_str, generate_sa, saved_audio_paths),
        daemon=True,
    ).start()

    return {"status": "started", "task_id": task_id, "resolved_project": resolved_project, "saved_items": saved_items}


@app.get("/api/status")
def get_status():
    today_s = datetime.datetime.now().strftime("%Y%m%d")
    log_path = LOGS_DIR / f"web_app_{today_s}.log"
    recent_logs = ""
    if log_path.exists():
        lines = log_path.read_text(encoding="utf-8").splitlines()
        recent_logs = "\n".join(lines[-35:])

    return {
        "manual_locked": MANUAL_LOCK_FILE.exists(),
        "tasks": TASK_HISTORY[:12],
        "recent_logs": recent_logs,
    }


@app.get("/api/outputs")
def list_outputs():
    """依『專案名稱 / 日期』分組回傳產出的 Word 檔案，每個專案最多保留最近 3 場會議"""
    grouped = {}
    if OUTPUT_BASE.exists():
        for proj_dir in sorted(OUTPUT_BASE.iterdir()):
            if not proj_dir.is_dir():
                continue
            dates_dict = {}
            for date_dir in sorted(proj_dir.iterdir(), reverse=True):
                if not date_dir.is_dir():
                    continue
                files_list = []
                for docx_file in sorted(date_dir.glob("*.docx"), key=lambda x: x.stat().st_mtime, reverse=True):
                    files_list.append({
                        "name": docx_file.name,
                        "rel_path": f"{proj_dir.name}/{date_dir.name}/{docx_file.name}",
                        "mtime": datetime.datetime.fromtimestamp(docx_file.stat().st_mtime).strftime("%Y-%m-%d %H:%M"),
                    })
                if files_list:
                    dates_dict[date_dir.name] = files_list
                    if len(dates_dict) >= 3:
                        break
            if dates_dict:
                grouped[proj_dir.name] = dates_dict
    return grouped


@app.get("/download")
def download_file(path: str):
    target_file = (OUTPUT_BASE / path).resolve()
    if not str(target_file).startswith(str(OUTPUT_BASE.resolve())) or not target_file.exists():
        raise HTTPException(status_code=404, detail="找不到指定檔案")
    return FileResponse(path=str(target_file), filename=target_file.name)


@app.get("/", response_class=HTMLResponse)
def index_page():
    projects = load_projects()
    today_str = datetime.datetime.now().strftime("%Y%m%d")
    options_html = '<option value="AUTO" selected>✨ 自動對齊（依關鍵字 / 行事曆 / 當日進度自動歸類）</option>\n'
    for code, cfg in projects.items():
        label = f"{code} — {cfg.get('project_name', code)}"
        options_html += f'<option value="{code}">{label}</option>\n'

    return f"""<!DOCTYPE html>
<html lang="zh-Hant">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>BPM & 會議自動化團隊協作工作台</title>
<style>
  body {{ font-family: "Microsoft JhengHei", sans-serif; background: #f4f6f9; margin: 0; padding: 20px; color: #222; }}
  .container {{ max-width: 1040px; margin: 0 auto; }}
  .card {{ background: #fff; border-radius: 10px; padding: 20px 24px; margin-bottom: 18px; box-shadow: 0 2px 8px rgba(0,0,0,0.06); }}
  h1 {{ margin-top: 0; font-size: 22px; color: #1a3b5c; }}
  h2 {{ margin-top: 0; font-size: 17px; color: #2c5282; border-bottom: 2px solid #edf2f7; padding-bottom: 8px; }}
  .grid-2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }}
  @media (max-width: 768px) {{ .grid-2 {{ grid-template-columns: 1fr; }} }}
  label {{ display: block; font-weight: bold; margin: 10px 0 5px; font-size: 14px; }}
  select, input[type="text"], textarea {{ width: 100%; padding: 9px 11px; border: 1px solid #cbd5e0; border-radius: 6px; font-size: 14px; box-sizing: border-box; font-family: inherit; }}
  textarea {{ min-height: 110px; resize: vertical; }}
  .btn {{ display: inline-block; padding: 9px 16px; border: none; border-radius: 6px; font-size: 14px; font-weight: bold; cursor: pointer; transition: 0.2s; }}
  .btn-primary {{ background: #2b6cb0; color: #fff; }}
  .btn-primary:hover {{ background: #2c5282; }}
  .btn-teal {{ background: #2c7a7b; color: #fff; }}
  .btn-teal:hover {{ background: #285e61; }}
  .btn-record {{ background: #c53030; color: #fff; }}
  .btn-record:hover {{ background: #9b2c2c; }}
  .btn-stop {{ background: #2d3748; color: #fff; }}
  .badge {{ display: inline-block; padding: 3px 9px; border-radius: 12px; font-size: 12px; font-weight: bold; }}
  .badge-rec {{ background: #fed7d7; color: #9b2c2c; }}
  .badge-idle {{ background: #c6f6d5; color: #22543d; }}
  .mat-box {{ background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 6px; padding: 10px 12px; font-size: 13px; line-height: 1.6; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th, td {{ text-align: left; padding: 8px 10px; border-bottom: 1px solid #edf2f7; }}
  th {{ background: #f7fafc; color: #4a5568; }}
  .hint {{ font-size: 12.5px; color: #666; margin-top: 4px; }}
  .log-box {{ background: #1a202c; color: #e2e8f0; padding: 12px; border-radius: 6px; font-family: Consolas, monospace; font-size: 12px; max-height: 220px; overflow-y: auto; white-space: pre-wrap; }}
  details.proj-group {{ border: 1px solid #e2e8f0; border-radius: 8px; margin-bottom: 10px; background: #fafbfc; }}
  details.proj-group > summary {{ padding: 11px 15px; font-weight: bold; font-size: 15px; color: #1a3b5c; cursor: pointer; background: #edf2f7; border-radius: 8px; }}
  details.date-group {{ margin: 8px 14px; border-left: 3px solid #3182ce; padding-left: 12px; }}
  details.date-group > summary {{ padding: 5px 0; font-weight: bold; font-size: 14px; color: #2b6cb0; cursor: pointer; }}
  .file-row {{ display: flex; justify-content: space-between; align-items: center; padding: 6px 8px; border-bottom: 1px dashed #e2e8f0; font-size: 13px; }}
</style>
</head>
<body>
<div class="container">
  <div class="card">
    <h1>🤖 BPM & 會議自動化團隊協作工作台</h1>
    <div class="hint">支援任何同事透過瀏覽器使用本機麥克風錄音（手動錄音自動優先，背景排程自動禮讓）、多人共編同一場會議筆記、一鍵融合產出文件。</div>
  </div>

  <!-- 頂部：全域專案與日期選擇器 -->
  <div class="card">
    <div class="grid-2">
      <div>
        <label>1. 選擇目前專案（預設自動對齊）</label>
        <select id="global_project" onchange="refreshSessionMaterials()">
          {options_html}
        </select>
      </div>
      <div>
        <label>2. 會議日期 (YYYYMMDD)</label>
        <input type="text" id="global_date" value="{today_str}" onchange="refreshSessionMaterials()">
      </div>
    </div>
  </div>

  <!-- 第 1 區：瀏覽器本機麥克風即時錄音（手動優先） -->
  <div class="card">
    <h2>🎙️ 一、本機瀏覽器即時錄音（使用你目前這台電腦的麥克風）</h2>
    <div style="display:flex; gap:12px; align-items:center; flex-wrap:wrap; margin-top:8px;">
      <span id="rec_badge" class="badge badge-idle">🟢 待命中</span>
      <span id="rec_timer" style="font-weight:bold; font-family:monospace; font-size:15px;">00:00:00</span>
      <input type="text" id="rec_author" placeholder="你的名字（選填，方便標記錄音檔）" style="width:200px;">
      <button type="button" id="btn_start_rec" class="btn btn-record" onclick="startBrowserRecording()">● 開始錄音（自動暫停背景排程）</button>
      <button type="button" id="btn_stop_rec" class="btn btn-stop" onclick="stopBrowserRecording()" style="display:none;">■ 停止錄音並自動上傳轉錄</button>
    </div>
    <div class="hint">按下「開始錄音」會直接調用你目前電腦的麥克風收音，並自動通知主機暫停背景行事曆自動錄音；散會按下「停止錄音」即自動上傳並轉成會議紀錄。</div>
  </div>

  <!-- 第 2 區：線上共同會議筆記 ＋ 已收集素材即時看板 ＋ 一鍵重跑 -->
  <div class="card">
    <h2>🤝 二、團隊共編會議筆記 ＆ 已收集素材看板</h2>
    <div class="grid-2">
      <div>
        <label>本場會議目前已收齊的素材（即時同步）</label>
        <div id="materials_panel" class="mat-box">載入中...</div>
        <div style="margin-top:12px; display:flex; gap:10px; flex-wrap:wrap; align-items:center;">
          <label style="margin:0; font-weight:normal; cursor:pointer;">
            <input type="checkbox" id="rerun_sa_chk"> 融合時一併產出 / 升版 SA 規格書
          </label>
          <button type="button" class="btn btn-primary" onclick="triggerRerunPipeline()">🔄 立即融合所有素材產出文件</button>
        </div>
        <div class="hint">當多位同事分別上傳錄音或儲存筆記後，任一人按「立即融合所有素材產出文件」即可重新產出最新版 Word 與 Google Sheets 待辦。</div>
      </div>

      <div>
        <label>線上共同會議筆記（多人可隨時追加或直接修改儲存）</label>
        <textarea id="collab_note_box" placeholder="開會中可直接在這裡打筆記（支援 #SA 標記），按下儲存會安全保留所有人的內容..."></textarea>
        <div style="margin-top:8px; display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
          <input type="text" id="note_author" placeholder="你的名字" style="width:130px;">
          <button type="button" class="btn btn-teal" onclick="saveCollabNote('overwrite')">💾 儲存更新整份共編筆記</button>
          <button type="button" class="btn" style="background:#edf2f7;" onclick="refreshSessionMaterials()">↻ 重新載入最新筆記</button>
        </div>
      </div>
    </div>
  </div>

  <!-- 第 3 區：補傳外部錄音檔、.txt 筆記、紙本表單與既有 SA -->
  <div class="card">
    <h2>📤 三、補傳外部檔案（錄音檔 / .txt 筆記 / 紙本表單 / 既有 SA）</h2>
    <form id="uploadForm">
      <div class="grid-2">
        <div>
          <label>補傳筆記檔（可多選 .txt）</label>
          <input type="file" name="note_files" accept=".txt" multiple>
        </div>
        <div>
          <label>補傳錄音檔（可多選 .wav / .mp3 / .m4a / .webm）</label>
          <input type="file" name="audio_files" accept=".wav,.mp3,.m4a,.ogg,.webm" multiple>
        </div>
        <div>
          <label>【SA 專用】原始紙本 Word 表單（可多選 .docx）</label>
          <input type="file" name="raw_form_files" accept=".docx" multiple>
        </div>
        <div>
          <label>【SA 專用】既有最新版 SA（選填 .docx）</label>
          <input type="file" name="active_sa_file" accept=".docx">
        </div>
      </div>

      <div style="margin-top: 12px;">
        <label style="display:inline-flex; align-items:center; gap:8px; cursor:pointer;">
          <input type="checkbox" name="generate_sa" value="true">
          <span>上傳後一併生成 / 升版 SA 規格書</span>
        </label>
      </div>

      <button type="submit" class="btn btn-primary" style="margin-top: 12px;">🚀 上傳檔案並開始融合生成</button>
    </form>
  </div>

  <!-- 第 4 區：成品下載區（依專案/日期分類折疊） -->
  <div class="card">
    <h2>📥 四、產出文件下載區（依專案與日期分類，各專案顯示最近 3 場會議）</h2>
    <div id="outputs_area">載入中...</div>
  </div>

  <!-- 第 5 區：即時任務狀態與系統執行 Log -->
  <div class="card">
    <h2>📊 五、執行任務狀態 ＆ 系統即時 Log</h2>
    <table>
      <thead><tr><th>任務編號</th><th>專案</th><th>日期</th><th>開始</th><th>完成</th><th>目前狀態</th></tr></thead>
      <tbody id="task_tbody"><tr><td colspan="6">尚無任務</td></tr></tbody>
    </table>
    <label style="margin-top:14px;">今日系統執行日誌（logs/web_app_YYYYMMDD.log）</label>
    <div id="system_log_box" class="log-box">載入中...</div>
  </div>
</div>

<script>
// ================= 1. 瀏覽器端 WebRTC 麥克風錄音（支援所有同事本機電腦） =================
let mediaRecorder = null;
let audioChunks = [];
let recStartTime = null;
let recTimerInterval = null;

function formatDuration(sec) {{
  const h = String(Math.floor(sec / 3600)).padStart(2, '0');
  const m = String(Math.floor((sec % 3600) / 60)).padStart(2, '0');
  const s = String(sec % 60).padStart(2, '0');
  return `${{h}}:${{m}}:${{s}}`;
}}

async function startBrowserRecording() {{
  if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {{
    alert("⚠️ 目前瀏覽器不支援網頁直接錄音（若透過非 localhost 的 HTTP 連線，Chrome 可能會基於安全限制封鎖麥克風）。\\n建議使用 localhost、HTTPS/Tailscale 連線，或改用第 3 區上傳錄音檔。");
    return;
  }}
  try {{
    const stream = await navigator.mediaDevices.getUserMedia({{ audio: true }});
    const proj = document.getElementById('global_project').value;
    const author = document.getElementById('rec_author').value || '網頁使用者';

    // 通知後端啟動手動錄音優先鎖，立刻停掉背景 recorder.py
    const lockFd = new FormData();
    lockFd.append('active', 'true');
    lockFd.append('project_code', proj);
    lockFd.append('user_label', author);
    await fetch('/api/manual-lock', {{ method: 'POST', body: lockFd }});

    audioChunks = [];
    mediaRecorder = new MediaRecorder(stream);
    mediaRecorder.ondataavailable = e => {{ if (e.data.size > 0) audioChunks.push(e.data); }};
    mediaRecorder.onstop = async () => {{
      stream.getTracks().forEach(t => t.stop());
      // 解除手動鎖
      const unlockFd = new FormData();
      unlockFd.append('active', 'false');
      unlockFd.append('user_label', author);
      await fetch('/api/manual-lock', {{ method: 'POST', body: unlockFd }});

      const blob = new Blob(audioChunks, {{ type: 'audio/webm' }});
      const cleanAuthor = author.replace(/[^a-zA-Z0-9\\u4e00-\\u9fa5_-]/g, '') || 'BrowserRec';
      const file = new File([blob], `${{cleanAuthor}}_BrowserRec.webm`, {{ type: 'audio/webm' }});

      const uploadFd = new FormData();
      uploadFd.append('project_code', document.getElementById('global_project').value);
      uploadFd.append('date_str', document.getElementById('global_date').value);
      uploadFd.append('generate_sa', document.getElementById('rerun_sa_chk').checked ? 'true' : 'false');
      uploadFd.append('audio_files', file);

      alert('🎙️ 錄音已停止，正在背景自動上傳並轉成逐字稿與會議紀錄！');
      await fetch('/submit', {{ method: 'POST', body: uploadFd }});
      refreshStatus();
      refreshSessionMaterials();
    }};

    mediaRecorder.start(1000);
    recStartTime = Date.now();
    document.getElementById('btn_start_rec').style.display = 'none';
    document.getElementById('btn_stop_rec').style.display = 'inline-block';
    document.getElementById('rec_badge').className = 'badge badge-rec';
    document.getElementById('rec_badge').innerText = '🔴 本機錄音中（手動優先）';

    recTimerInterval = setInterval(() => {{
      const elapsed = Math.floor((Date.now() - recStartTime) / 1000);
      document.getElementById('rec_timer').innerText = formatDuration(elapsed);
    }}, 1000);
  }} catch (err) {{
    alert('❌ 無法開啟麥克風：' + err.message);
  }}
}}

function stopBrowserRecording() {{
  if (mediaRecorder && mediaRecorder.state !== 'inactive') {{
    clearInterval(recTimerInterval);
    document.getElementById('btn_start_rec').style.display = 'inline-block';
    document.getElementById('btn_stop_rec').style.display = 'none';
    document.getElementById('rec_badge').className = 'badge badge-idle';
    document.getElementById('rec_badge').innerText = '⏳ 正在上傳處理...';
    document.getElementById('rec_timer').innerText = '00:00:00';
    mediaRecorder.stop();
  }}
}}

// ================= 2. 線上共編筆記 ＆ 素材看板 ＆ 一鍵重跑 =================
async function refreshSessionMaterials() {{
  const proj = document.getElementById('global_project').value;
  const dateStr = document.getElementById('global_date').value.trim();
  if (!dateStr) return;

  const res = await fetch(`/api/session-materials?project_code=${{encodeURIComponent(proj)}}&date_str=${{encodeURIComponent(dateStr)}}`);
  const data = await res.json();

  const panel = document.getElementById('materials_panel');
  panel.innerHTML = `
    <div><b>目前歸屬專案：</b><span style="color:#2b6cb0;font-weight:bold;">${{data.resolved_project}}</span>（${{data.date_str}}）</div>
    <div>🎙️ <b>錄音檔 (${{data.recordings.length}})：</b>${{data.recordings.join('、') || '<span style="color:#999;">尚無</span>'}}</div>
    <div>📝 <b>逐字稿 (${{data.transcripts.length}})：</b>${{data.transcripts.join('、') || '<span style="color:#999;">尚無</span>'}}</div>
    <div>🗒️ <b>筆記檔 (${{data.note_files.length}})：</b>${{data.note_files.join('、') || '<span style="color:#999;">尚無</span>'}}</div>
    <div>📐 <b>SA 原料：</b>紙本表單 ${{data.raw_forms.length}} 份 ｜ 既有 SA ${{data.active_sas.length}} 份</div>
  `;

  // 若使用者目前沒在編輯框輸入中，同步載入最新共編筆記
  const box = document.getElementById('collab_note_box');
  if (document.activeElement !== box) {{
    box.value = data.shared_note_content || '';
  }}
}}

async function saveCollabNote(mode) {{
  const proj = document.getElementById('global_project').value;
  const dateStr = document.getElementById('global_date').value.trim();
  const author = document.getElementById('note_author').value.trim() || '同事';
  const content = document.getElementById('collab_note_box').value;

  const fd = new FormData();
  fd.append('project_code', proj);
  fd.append('date_str', dateStr);
  fd.append('author_name', author);
  fd.append('note_content', content);
  fd.append('mode', mode);

  const res = await fetch('/api/save-collab-note', {{ method: 'POST', body: fd }});
  if (res.ok) {{
    const data = await res.json();
    document.getElementById('collab_note_box').value = data.full_text;
    alert(`✅ 共編筆記已儲存至 [${{data.resolved_project}} / ${{dateStr}}]！`);
    refreshSessionMaterials();
  }} else {{
    const err = await res.json();
    alert('❌ 儲存失敗：' + (err.detail || '未知錯誤'));
  }}
}}

async function triggerRerunPipeline() {{
  const proj = document.getElementById('global_project').value;
  const dateStr = document.getElementById('global_date').value.trim();
  const genSa = document.getElementById('rerun_sa_chk').checked;

  const fd = new FormData();
  fd.append('project_code', proj);
  fd.append('date_str', dateStr);
  fd.append('generate_sa', genSa ? 'true' : 'false');

  const res = await fetch('/api/rerun-pipeline', {{ method: 'POST', body: fd }});
  const data = await res.json();
  if (res.ok) {{
    alert(`🚀 已啟動重新融合產出！專案：[${{data.resolved_project}}]，請在下方查看進度。`);
    refreshStatus();
  }}
}}

// ================= 3. 補傳檔案表單 =================
document.getElementById('uploadForm').addEventListener('submit', async (e) => {{
  e.preventDefault();
  const fd = new FormData(e.target);
  fd.append('project_code', document.getElementById('global_project').value);
  fd.append('date_str', document.getElementById('global_date').value.trim());

  const res = await fetch('/submit', {{ method: 'POST', body: fd }});
  const data = await res.json();
  if (res.ok) {{
    alert(`✅ 已歸類至專案 [${{data.resolved_project}}] 並啟動背景生成！`);
    e.target.reset();
    refreshStatus();
    refreshSessionMaterials();
  }} else {{
    alert('❌ ' + (data.detail || '送出失敗'));
  }}
}});

// ================= 4. 狀態、下載區與即時 Log 輪詢 =================
async function refreshStatus() {{
  const res = await fetch('/api/status');
  const data = await res.json();

  if (!mediaRecorder || mediaRecorder.state === 'inactive') {{
    const badge = document.getElementById('rec_badge');
    if (data.manual_locked) {{
      badge.className = 'badge badge-rec';
      badge.innerText = '🔴 其他同事正在手動錄音中（排程已暫停）';
    }} else {{
      badge.className = 'badge badge-idle';
      badge.innerText = '🟢 待命中';
    }}
  }}

  const tbody = document.getElementById('task_tbody');
  if (data.tasks.length > 0) {{
    tbody.innerHTML = data.tasks.map(t =>
      `<tr><td>${{t.id}}</td><td><b>${{t.project}}</b></td><td>${{t.date}}</td><td>${{t.created_at}}</td><td>${{t.finished_at}}</td><td>${{t.status}}</td></tr>`
    ).join('');
  }}

  const logBox = document.getElementById('system_log_box');
  if (data.recent_logs) {{
    logBox.innerText = data.recent_logs;
    logBox.scrollTop = logBox.scrollHeight;
  }}
}}

async function refreshOutputs() {{
  const res = await fetch('/api/outputs');
  const grouped = await res.json();
  const area = document.getElementById('outputs_area');
  const projKeys = Object.keys(grouped);
  if (projKeys.length === 0) {{
    area.innerHTML = '<div class="hint">尚無產出文件</div>';
    return;
  }}
  area.innerHTML = projKeys.map((proj, pIdx) => {{
    const datesObj = grouped[proj];
    const dateKeys = Object.keys(datesObj);
    const datesHtml = dateKeys.map((dKey, dIdx) => {{
      const files = datesObj[dKey];
      const filesHtml = files.map(f =>
        `<div class="file-row"><span>📄 <b>${{f.name}}</b> <span class="hint">(${{f.mtime}})</span></span><a class="btn btn-primary" style="padding:4px 10px;font-size:12px;text-decoration:none;" href="/download?path=${{encodeURIComponent(f.rel_path)}}">下載 Word</a></div>`
      ).join('');
      return `<details class="date-group" ${{dIdx === 0 ? 'open' : ''}}><summary>📅 會議日期：${{dKey}}（${{files.length}} 份文件）</summary>${{filesHtml}}</details>`;
    }}).join('');
    return `<details class="proj-group" ${{pIdx === 0 ? 'open' : ''}}><summary>📁 專案：${{proj}}（最近 ${{dateKeys.length}} 場會議）</summary><div style="padding:8px 0;">${{datesHtml}}</div></details>`;
  }}).join('');
}}

refreshSessionMaterials();
refreshStatus();
refreshOutputs();
setInterval(() => {{ refreshStatus(); refreshOutputs(); }}, 5000);
</script>
</body>
</html>"""


if __name__ == "__main__":
    hostname = socket.gethostname()
    print(f"=== 團隊協作工作台已啟動 ===")
    print(f"• 本機開啟：http://localhost:8000")
    print(f"• 內網同事連線：http://{hostname}:8000")
    uvicorn.run(app, host="0.0.0.0", port=8000)