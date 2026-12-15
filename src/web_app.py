import os
import sys
import json
import shutil
import socket
import datetime
import threading
import time
from pathlib import Path
from typing import List
from dotenv import load_dotenv
import secrets
import base64
from fastapi.responses import FileResponse, Response

CURRENT_DIR = Path(__file__).resolve().parent
if str(CURRENT_DIR) not in sys.path:
    sys.path.insert(0, str(CURRENT_DIR))

BASE_DIR = CURRENT_DIR.parent
STATIC_DIR = CURRENT_DIR / "static"
PROJECTS_CONFIG_PATH = BASE_DIR / "config" / "projects.json"

ACTIVE_TRANSCRIBES = 0
TRANSCRIBE_LOCK = threading.Lock()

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
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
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
STATIC_DIR.mkdir(parents=True, exist_ok=True)
GOOGLE_ICS_URLS = [u.strip() for u in os.getenv("GOOGLE_ICS_URL", "").split(",") if u.strip()]

app = FastAPI(title="團隊工作流程自動化平台")

WEB_AUTH_USER = os.getenv("WEB_AUTH_USER", "").strip()
WEB_AUTH_PASS = os.getenv("WEB_AUTH_PASS", "").strip()

@app.middleware("http")
async def basic_auth_middleware(request: Request, call_next):
    # 若未設定帳密，或請求來自 LINE Webhook，則直接放行
    if not WEB_AUTH_USER or not WEB_AUTH_PASS or request.url.path == "/line/webhook":
        return await call_next(request)

    auth_header = request.headers.get("Authorization")
    if auth_header and auth_header.startswith("Basic "):
        try:
            decoded = base64.b64decode(auth_header[6:]).decode("utf-8")
            username, password = decoded.split(":", 1)
            if secrets.compare_digest(username, WEB_AUTH_USER) and secrets.compare_digest(password, WEB_AUTH_PASS):
                return await call_next(request)
        except Exception:
            pass

    return Response(
        content="請輸入團隊工作台帳號與密碼",
        status_code=401,
        headers={"WWW-Authenticate": 'Basic realm="Team Workflow Platform"'},
    )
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


def resolve_project_for_upload(selected_project: str, date_str: str, hint_text: str, skip_calendar: bool = False) -> str:
    if selected_project and selected_project != "AUTO":
        return selected_project

    projects = load_projects()
    matched = match_project_by_text(hint_text, projects)
    if matched != "DEFAULT":
        return matched

    if not skip_calendar:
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
    model_spec: str = "gemini:gemini-3.8-flash",
):
    update_task_status(task_id, f"執行中（模型：{model_spec}）")
    append_system_log(f"[{task_id}] 開始執行流水線 | 專案={project_code} | 日期={date_str} | 模型={model_spec} | 音檔數={len(target_audio_paths or [])}")

    try:
        if target_audio_paths:
            for audio_p in target_audio_paths:
                append_system_log(f"[{task_id}] 轉錄音檔：{Path(audio_p).name}")
                transcribe_audio_file(audio_p)

        wait_sec = 0
        while ACTIVE_TRANSCRIBES > 0 and wait_sec < 180:
            time.sleep(2)
            wait_sec += 2

        transcript_text, notes_text = collect_project_daily_inputs(project_code, date_str)
        if not transcript_text and not notes_text:
            raise ValueError(f"找不到 {project_code}/{date_str} 的任何逐字稿或筆記內容。")

        project_cfg = get_project_config(project_code)
        append_system_log(f"[{task_id}] 呼叫 AI 結構化分析會議內容（{model_spec}）...")
        structured_data = analyze_meeting_content(project_cfg, transcript_text, notes_text, model_spec=model_spec)

        out_doc = export_meeting_from_template(project_code, project_cfg, structured_data, date_str)
        append_system_log(f"[{task_id}] 會議紀錄產出完成：{out_doc.name}")

        push_tasks_to_google_sheets(project_cfg, structured_data)
        append_system_log(f"[{task_id}] Google Sheets 待辦同步完成（{len(structured_data.engineer_tasks)} 筆）")

        run_sa = generate_sa or ("#SA" in notes_text.upper())
        if run_sa:
            append_system_log(f"[{task_id}] 開始執行 SA 規格書生成（{model_spec}）...")
            run_daily_sa_generation(date_str, model_spec=model_spec)
            append_system_log(f"[{task_id}] SA 規格書產出完成")

        update_task_status(task_id, "已完成", finished=True)
        append_system_log(f"[{task_id}] 全部任務完成")

        notify_pipeline_result(
            project_code=project_code,
            date_str=date_str,
            task_count=len(structured_data.engineer_tasks),
            sa_generated=run_sa,
            success=True,
        )

    except Exception as e:
        err_str = str(e)
        update_task_status(task_id, f"失敗：{err_str}", finished=True)
        append_system_log(f"[{task_id}] 執行失敗：{err_str}")

        notify_pipeline_result(
            project_code=project_code,
            date_str=date_str,
            success=False,
            error_msg=err_str,
        )

# ================= API 端點區 =================

@app.get("/api/init-meta")
def get_init_meta():
    """回傳專案清單、今日日期與主機名稱供前端初始化"""
    projects = load_projects()
    proj_list = [{"code": k, "name": v.get("project_name", k)} for k, v in projects.items()]
    return {
        "today": datetime.datetime.now().strftime("%Y%m%d"),
        "hostname": socket.gethostname(),
        "projects": proj_list,
    }


@app.post("/line/webhook")
async def line_webhook_capture(request: Request):
    body = await request.json()
    for event in body.get("events", []):
        user_id = event.get("source", {}).get("userId")
        event_type = event.get("type")
        msg_text = event.get("message", {}).get("text", "")
        if user_id:
            append_system_log(f"[捕獲 LINE 互動] 類型：{event_type} ｜ 訊息：{msg_text} ｜ User ID：{user_id}")
    return {"status": "ok"}


@app.post("/api/manual-lock")
def set_manual_recording_lock(active: bool = Form(...), project_code: str = Form("AUTO"), user_label: str = Form("同事")):
    if active:
        MANUAL_LOCK_FILE.write_text(f"{user_label}|{project_code}|{datetime.datetime.now().isoformat()}", encoding="utf-8")
        append_system_log(f"[手動錄音優先鎖啟動] 操作人：{user_label} | 專案：{project_code}（已通知背景自動錄音讓位）")
    else:
        MANUAL_LOCK_FILE.unlink(missing_ok=True)
        append_system_log(f"[手動錄音優先鎖解除] 操作人：{user_label}")
    return {"status": "ok", "locked": active}


@app.get("/api/session-materials")
def get_session_materials(project_code: str, date_str: str):
    target_proj = project_code if project_code != "AUTO" else resolve_project_for_upload("AUTO", date_str, "", skip_calendar=True)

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
    mode: str = Form("overwrite"),
):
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

    append_system_log(f"[線上共編筆記儲存] 專案={target_proj} | 日期={date_str} | 編輯者={clean_author} | 模式={mode}")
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
    model_spec: str = Form("gemini:gemini-3.8-flash")
):
    target_proj = resolve_project_for_upload(project_code, date_str, "")
    task_id = datetime.datetime.now().strftime("%H%M%S")
    TASK_HISTORY.insert(0, {
        "id": task_id,
        "project": target_proj,
        "date": date_str,
        "status": "排隊中（一鍵重新融合產出）",
        "created_at": datetime.datetime.now().strftime("%H:%M:%S"),
        "finished_at": "-",
        
    })
    save_task_history(TASK_HISTORY)

    threading.Thread(
        target=execute_full_pipeline,
        args=(task_id, target_proj, date_str, generate_sa, [], model_spec),
        daemon=True,
    ).start()
    
    return {"status": "started", "task_id": task_id, "resolved_project": target_proj}


@app.post("/submit")
async def process_submission(
    project_code: str = Form(...),
    date_str: str = Form(...),
    note_text: str = Form(""),
    generate_sa: bool = Form(False),
    trigger_pipeline: bool = Form(True),
    note_files: List[UploadFile] = File(default=[]),
    audio_files: List[UploadFile] = File(default=[]),
    raw_form_files: List[UploadFile] = File(default=[]),
    active_sa_file: UploadFile = File(default=None),
    model_spec: str = Form("gemini:gemini-3.8-flash"),
):
    uploaded_filenames = " ".join([f.filename for f in (note_files + audio_files + raw_form_files) if f and f.filename])
    hint_text = f"{uploaded_filenames} {note_text}"
    resolved_project = resolve_project_for_upload(project_code, date_str, hint_text)

    saved_items = []
    saved_audio_paths = []
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    if note_text.strip():
        notes_dir = NOTES_BASE / resolved_project / date_str
        notes_dir.mkdir(parents=True, exist_ok=True)
        shared_note_path = notes_dir / "shared_collab_notes.txt"
        existing = shared_note_path.read_text(encoding="utf-8").strip() if shared_note_path.exists() else ""
        block = f"【網頁送出 @ {datetime.datetime.now().strftime('%H:%M')}】\n{note_text.strip()}"
        shared_note_path.write_text(f"{existing}\n\n{block}".strip() if existing else block, encoding="utf-8")
        saved_items.append("網頁文字筆記")

    for nf in note_files:
        if nf and nf.filename:
            notes_dir = NOTES_BASE / resolved_project / date_str
            notes_dir.mkdir(parents=True, exist_ok=True)
            n_path = notes_dir / f"{ts}_{Path(nf.filename).name}"
            n_path.write_bytes(await nf.read())
            saved_items.append(f"筆記檔 ({nf.filename})")

    for af in audio_files:
        if af and af.filename:
            rec_dir = RECORDINGS_BASE / resolved_project / date_str
            rec_dir.mkdir(parents=True, exist_ok=True)
            a_path = rec_dir / f"{ts}_{Path(af.filename).name}"
            a_path.write_bytes(await af.read())
            saved_audio_paths.append(str(a_path))
            saved_items.append(f"錄音檔 ({af.filename})")

    for rf in raw_form_files:
        if rf and rf.filename:
            raw_dir = SA_WORKSPACE_BASE / resolved_project / "raw_paper_forms"
            raw_dir.mkdir(parents=True, exist_ok=True)
            r_path = raw_dir / Path(rf.filename).name
            r_path.write_bytes(await rf.read())
            saved_items.append(f"紙本表單 ({rf.filename})")

    if active_sa_file and active_sa_file.filename:
        act_dir = SA_WORKSPACE_BASE / resolved_project / "active_sa"
        act_dir.mkdir(parents=True, exist_ok=True)
        for old_f in act_dir.glob("*.docx"):
            old_f.unlink()
        s_path = act_dir / Path(active_sa_file.filename).name
        s_path.write_bytes(await active_sa_file.read())
        saved_items.append(f"既有SA ({active_sa_file.filename})")

    if not saved_items:
        raise HTTPException(status_code=400, detail="請至少輸入筆記或上傳一個檔案再送出")

    task_id = datetime.datetime.now().strftime("%H%M%S")
    if trigger_pipeline:
        TASK_HISTORY.insert(0, {
            "id": task_id,
            "project": resolved_project,
            "date": date_str,
            "status": f"排隊中（已收：{', '.join(saved_items)}）",
            "created_at": datetime.datetime.now().strftime("%H:%M:%S"),
            "finished_at": "-",
        })
        save_task_history(TASK_HISTORY)

        threading.Thread(
            target=execute_full_pipeline,
            args=(task_id, resolved_project, date_str, generate_sa, saved_audio_paths, model_spec),
            daemon=True,
        ).start()
    else:
        # 15 分鐘自動備份分段：先背景轉成逐字稿存檔，等整場錄音結束按停止後再統一融合產文件
        append_system_log(f"[{task_id}] 收到自動分段備份（{', '.join(saved_items)}），已背景進行逐字稿預處理")
        def transcribe_only(paths):
         global ACTIVE_TRANSCRIBES
         with TRANSCRIBE_LOCK:
             ACTIVE_TRANSCRIBES += 1
         try:
             for ap in paths:
                 transcribe_audio_file(ap)
         except Exception as ex:
             append_system_log(f"[分段轉錄異常] {ex}")
         finally:
             with TRANSCRIBE_LOCK:
                 ACTIVE_TRANSCRIBES = max(0, ACTIVE_TRANSCRIBES - 1)
        threading.Thread(target=transcribe_only, args=(saved_audio_paths,), daemon=True).start()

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


@app.get("/")
def serve_index():
    return FileResponse(str(STATIC_DIR / "index.html"))


app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

if __name__ == "__main__":
    hostname = socket.gethostname()
    print("=== 團隊工作流程自動化平台已啟動 ===")
    print("• 本機開啟：http://localhost:8000")
    print(f"• 內網同事連線：http://{hostname}:8000")
    uvicorn.run(app, host="0.0.0.0", port=8000)