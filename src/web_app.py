import os
import re
import sys
import hmac
import json
import shutil
import socket
import hashlib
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
# [20261216] 修正原因：原本寫成 projects.example.json（多了一個 s），與實際檔案 config/project_example.json 不符，導致新環境不會自動初始化
project_example_file = BASE_DIR / "config" / "project_example.json"
if not project_example_file.exists():
    project_example_file = BASE_DIR / "config" / "projects.example.json"

for target, example in [
    (BASE_DIR / ".env", BASE_DIR / ".env.example"),
    (PROJECTS_CONFIG_PATH, project_example_file),
]:
    if not target.exists() and example.exists():
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(example, target)

load_dotenv(BASE_DIR / ".env")

from contextlib import asynccontextmanager
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Request
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
import uvicorn
import requests
import icalendar
import recurring_ical_events

from transcribe_audio import transcribe_audio_file
from llm_provider import parse_model_spec
from generate_docs import (
    collect_project_daily_inputs,
    get_project_config,
    analyze_meeting_content,
    export_meeting_from_template,
    push_tasks_to_google_sheets,
)
from generate_sa import (
    run_daily_sa_generation,
    find_matching_workspace_file,
    archive_existing_sa_file,
)
from notifier import notify_pipeline_result
# [20261216] 新增原因：串接統一儲存路徑管理（NAS \\IP\資料夾 / 本機路徑）與 Google Drive 音檔定期清理服務
from storage_config import (
    get_docs_root,
    get_recordings_dir,
    get_transcripts_dir,
    get_notes_dir,
    get_outputs_dir,
    get_sa_workspace_dir,
    get_allowed_storage_roots,
    is_unc_path,
    is_subpath_safe,
    load_storage_settings,
    save_storage_settings,
    test_storage_root_writable,
    normalize_session_id,
    build_session_id,
    list_sessions_for_project_date,
)
from gdrive_storage import (
    get_gdrive_auth_status,
    test_gdrive_connection,
    cleanup_expired_gdrive_audio,
)

# [20261216] 修正原因：預設設為 None 並透過動態 helper 即時讀取 storage_config，確保網頁切換 NAS 路徑免重啟立即生效（亦保留測試覆寫相容性）
RECORDINGS_BASE = None
TRANSCRIPT_BASE = None
NOTES_BASE = None
OUTPUT_BASE = None
SA_WORKSPACE_BASE = None
LOGS_DIR = BASE_DIR / "logs"
TASK_HISTORY_FILE = LOGS_DIR / "task_history.json"
MANUAL_LOCK_FILE = BASE_DIR / ".manual_recording.lock"

LOGS_DIR.mkdir(parents=True, exist_ok=True)
STATIC_DIR.mkdir(parents=True, exist_ok=True)
GOOGLE_ICS_URLS = [u.strip() for u in os.getenv("GOOGLE_ICS_URL", "").split(",") if u.strip()]

_CLEANUP_THREAD_STARTED = False


def _rec_base() -> Path:
    return RECORDINGS_BASE or get_recordings_dir()


def _trans_base() -> Path:
    return TRANSCRIPT_BASE or get_transcripts_dir()


def _notes_base() -> Path:
    return NOTES_BASE or get_notes_dir()


def _out_base() -> Path:
    return OUTPUT_BASE or get_outputs_dir()


def _sa_base() -> Path:
    return SA_WORKSPACE_BASE or get_sa_workspace_dir()


def _gdrive_cleanup_loop():
    """[20261216] 新增原因：背景排程每 24 小時自動清理 Google Drive 超過保留天數（預設 90 天）的雲端音檔"""
    time.sleep(30)
    while True:
        try:
            settings = load_storage_settings()
            if settings.get("gdrive_enabled") and settings.get("gdrive_folder_id"):
                result = cleanup_expired_gdrive_audio()
                append_system_log(f"[Google Drive 定期清理] {result.get('message', '')}")
        except Exception as ex:
            append_system_log(f"[Google Drive 定期清理異常] {ex}")
        time.sleep(86400)


@asynccontextmanager
async def lifespan(application: FastAPI):
    global _CLEANUP_THREAD_STARTED
    if not _CLEANUP_THREAD_STARTED:
        _CLEANUP_THREAD_STARTED = True
        threading.Thread(target=_gdrive_cleanup_loop, daemon=True).start()
    yield


app = FastAPI(title="團隊工作流程自動化平台", lifespan=lifespan)

WEB_AUTH_USER = os.getenv("WEB_AUTH_USER", "").strip()
WEB_AUTH_PASS = os.getenv("WEB_AUTH_PASS", "").strip()
# [20261216] 修正原因：補上 LINE_CHANNEL_SECRET 供 /line/webhook 驗證 X-Line-Signature，防止外部偽造請求
LINE_CHANNEL_SECRET = os.getenv("LINE_CHANNEL_SECRET", "").strip()

# [20261216] 修正原因：定義路徑安全驗證規則與串流上傳大小/副檔名白名單，防範路徑遍歷與 OOM/任意檔上傳
SAFE_PROJECT_CODE_RE = re.compile(r"^[A-Za-z0-9_\-\u4e00-\u9fff]+$")
SAFE_DATE_STR_RE = re.compile(r"^\d{8}$")
ALLOWED_NOTE_EXTS = {".txt", ".md"}
ALLOWED_AUDIO_EXTS = {".wav", ".mp3", ".m4a", ".ogg", ".webm"}
ALLOWED_DOCX_EXTS = {".docx"}
MAX_NOTE_BYTES = 10 * 1024 * 1024
MAX_DOCX_BYTES = 30 * 1024 * 1024
MAX_AUDIO_BYTES = int(os.getenv("MAX_AUDIO_UPLOAD_MB", "200")) * 1024 * 1024
UPLOAD_CHUNK_SIZE = 1024 * 1024  # 1 MB


def validate_date_str(date_str: str) -> str:
    """[20261216] 修正原因：嚴格檢核日期為合法 YYYYMMDD，防止透過 date_str 進行路徑遍歷"""
    clean = (date_str or "").strip()
    if not SAFE_DATE_STR_RE.match(clean):
        raise HTTPException(status_code=400, detail="無效的日期格式，請使用 8 碼 YYYYMMDD")
    try:
        datetime.datetime.strptime(clean, "%Y%m%d")
    except ValueError:
        raise HTTPException(status_code=400, detail="日期不存在，請確認 YYYYMMDD 是否正確")
    return clean


def validate_project_code(project_code: str, allow_auto: bool = True) -> str:
    """[20261216] 修正原因：驗證專案代碼僅含安全字元，阻擋 ../ 或斜線造成的路徑遍歷"""
    clean = (project_code or "").strip()
    if allow_auto and clean == "AUTO":
        return "AUTO"
    if not clean or ".." in clean or not SAFE_PROJECT_CODE_RE.match(clean):
        raise HTTPException(status_code=400, detail="無效的專案代碼格式")
    return clean


def validate_session_id(session_id: str = "") -> str:
    """[20261217] 新增原因：驗證同日多場會議的 session_id 格式，阻擋非法字元與路徑遍歷"""
    try:
        return normalize_session_id(session_id)
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))


def safe_join_session_dir(base_dir: Path, project_code: str, date_str: str, session_id: str = "") -> Path:
    """[20261217] 新增原因：安全組合專案/日期(/場次)路徑，支援同日多場會議隔離"""
    clean_sid = validate_session_id(session_id)
    if clean_sid:
        return safe_join_under(base_dir, project_code, date_str, clean_sid)
    return safe_join_under(base_dir, project_code, date_str)


def safe_join_under(base_dir: Path, *parts: str) -> Path:
    """[20261216] 修正原因：確保組合後的目標路徑嚴格位於 base_dir 之下（相容本機與 Windows NAS \\\\IP\\Share 路徑），防止逃逸出工作目錄"""
    target = base_dir.joinpath(*parts)
    if not is_subpath_safe(base_dir, target):
        raise HTTPException(status_code=400, detail="非法的檔案路徑")
    return target if is_unc_path(str(base_dir)) else target.resolve()


def sanitize_upload_filename(filename: str) -> str:
    """[20261216] 修正原因：剝離目錄路徑並移除不安全檔名字元，防止上傳檔名夾帶路徑遍歷"""
    base_name = Path(filename or "").name.strip()
    safe_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", base_name)
    if not safe_name or safe_name in (".", ".."):
        raise HTTPException(status_code=400, detail="無效的上傳檔名")
    return safe_name


async def save_upload_file_safely(
    upload_file: UploadFile,
    dest_path: Path,
    allowed_exts: set,
    max_bytes: int,
):
    """[20261216] 修正原因：檢查副檔名白名單並改採 1MB 分塊串流寫入，避免大檔一次載入記憶體造成 OOM"""
    ext = dest_path.suffix.lower()
    if ext not in allowed_exts:
        raise HTTPException(
            status_code=400,
            detail=f"不支援的檔案格式 ({ext or '無副檔名'})，僅允許：{', '.join(sorted(allowed_exts))}",
        )
    dest_path.parent.mkdir(parents=True, exist_ok=True)
    total_bytes = 0
    try:
        with open(dest_path, "wb") as out_f:
            while True:
                chunk = await upload_file.read(UPLOAD_CHUNK_SIZE)
                if not chunk:
                    break
                total_bytes += len(chunk)
                if total_bytes > max_bytes:
                    raise HTTPException(
                        status_code=413,
                        detail=f"檔案 {dest_path.name} 超過大小上限（{max_bytes // (1024 * 1024)} MB）",
                    )
                out_f.write(chunk)
    except Exception:
        dest_path.unlink(missing_ok=True)
        raise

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
    # [20261216] 修正原因：改用動態儲存目錄 helper，使 NAS 路徑下的當日專案能正確被自動對齊
    for base_dir in (_trans_base(), _rec_base(), _out_base()):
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
    session_id: str = "",
):
    clean_sid = validate_session_id(session_id)
    scope_desc = f"{project_code}/{date_str}/{clean_sid}" if clean_sid else f"{project_code}/{date_str}"
    update_task_status(task_id, f"執行中（模型：{model_spec}）")
    append_system_log(
        f"[{task_id}] 開始執行流水線 | 專案={project_code} | 日期={date_str} | 場次={clean_sid or '預設'} | 模型={model_spec} | 音檔數={len(target_audio_paths or [])}"
    )

    try:
        # [20261216] 修正原因：解析前端 model_spec 取得對應供應商，使語音轉錄與 SA 生成皆尊重使用者選定的 AI 供應商
        active_provider, _ = parse_model_spec(model_spec)

        if target_audio_paths:
            for audio_p in target_audio_paths:
                append_system_log(f"[{task_id}] 轉錄音檔：{Path(audio_p).name}（供應商：{active_provider}）")
                transcribe_audio_file(audio_p, provider=active_provider)

        wait_sec = 0
        while ACTIVE_TRANSCRIBES > 0 and wait_sec < 180:
            time.sleep(2)
            wait_sec += 2

        # [20261217] 修正原因：依 session_id 隔離讀取逐字稿、筆記與寫出會議紀錄/SA，同日多場會議互不覆蓋
        transcript_text, notes_text = collect_project_daily_inputs(project_code, date_str, session_id=clean_sid)
        if not transcript_text and not notes_text:
            raise ValueError(f"找不到 {scope_desc} 的任何逐字稿或筆記內容。")

        project_cfg = get_project_config(project_code)
        append_system_log(f"[{task_id}] 呼叫 AI 結構化分析會議內容（{model_spec}）...")
        structured_data = analyze_meeting_content(project_cfg, transcript_text, notes_text, model_spec=model_spec)

        out_doc = export_meeting_from_template(project_code, project_cfg, structured_data, date_str, session_id=clean_sid)
        append_system_log(f"[{task_id}] 會議紀錄產出完成：{out_doc.name}")

        push_tasks_to_google_sheets(project_cfg, structured_data)
        append_system_log(f"[{task_id}] Google Sheets 待辦同步完成（{len(structured_data.engineer_tasks)} 筆）")

        run_sa = generate_sa or ("#SA" in notes_text.upper())
        if run_sa:
            append_system_log(f"[{task_id}] 開始執行 SA 規格書生成（範圍：{scope_desc}｜模型：{model_spec}）...")
            # [20261216] 修正原因：傳入 project_code 與 provider，避免誤跑當天其他專案的 SA 造成重複升版
            # [20261217] 修正原因：傳入 session_id 僅處理本場次逐字稿與筆記
            run_daily_sa_generation(
                date_str,
                provider=active_provider,
                model_spec=model_spec,
                project_code=project_code,
                session_id=clean_sid,
            )
            append_system_log(f"[{task_id}] SA 規格書產出完成")

        update_task_status(task_id, "已完成", finished=True)
        append_system_log(f"[{task_id}] 全部任務完成")

        notify_pipeline_result(
            project_code=project_code,
            date_str=f"{date_str} ({clean_sid})" if clean_sid else date_str,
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
            date_str=f"{date_str} ({clean_sid})" if clean_sid else date_str,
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
    # [20261216] 修正原因：此端點跳過 Basic Auth，必須驗證 LINE X-Line-Signature (HMAC-SHA256) 與 body 大小，防止偽造事件灌爆 Log
    raw_body = await request.body()
    if len(raw_body) > 1024 * 1024:
        raise HTTPException(status_code=413, detail="Webhook payload 過大")

    if not LINE_CHANNEL_SECRET:
        append_system_log("[LINE Webhook 拒絕] 尚未在 .env 設定 LINE_CHANNEL_SECRET")
        raise HTTPException(status_code=403, detail="Webhook 未啟用：請先於 .env 設定 LINE_CHANNEL_SECRET")

    signature = request.headers.get("X-Line-Signature", "").strip()
    expected_sig = base64.b64encode(
        hmac.new(LINE_CHANNEL_SECRET.encode("utf-8"), raw_body, hashlib.sha256).digest()
    ).decode("utf-8")
    if not signature or not secrets.compare_digest(signature, expected_sig):
        append_system_log("[LINE Webhook 拒絕] X-Line-Signature 簽章驗證失敗")
        raise HTTPException(status_code=403, detail="Invalid LINE signature")

    try:
        body = json.loads(raw_body.decode("utf-8"))
    except ValueError:
        raise HTTPException(status_code=400, detail="無效的 JSON 內容")

    for event in body.get("events", []):
        user_id = event.get("source", {}).get("userId")
        event_type = event.get("type")
        msg_text = event.get("message", {}).get("text", "")
        if user_id:
            append_system_log(f"[捕獲 LINE 互動] 類型：{event_type} ｜ 訊息：{msg_text} ｜ User ID：{user_id}")
    return {"status": "ok"}


@app.post("/api/manual-lock")
def set_manual_recording_lock(active: bool = Form(...), project_code: str = Form("AUTO"), user_label: str = Form("同事")):
    # [20261216] 修正原因：驗證 project_code 並限制 user_label 長度避免注入異常控制字元
    safe_proj = validate_project_code(project_code, allow_auto=True)
    safe_user = re.sub(r"[\r\n|]+", " ", (user_label or "同事").strip())[:40] or "同事"
    if active:
        MANUAL_LOCK_FILE.write_text(f"{safe_user}|{safe_proj}|{datetime.datetime.now().isoformat()}", encoding="utf-8")
        append_system_log(f"[手動錄音優先鎖啟動] 操作人：{safe_user} | 專案：{safe_proj}（已通知背景自動錄音讓位）")
    else:
        MANUAL_LOCK_FILE.unlink(missing_ok=True)
        append_system_log(f"[手動錄音優先鎖解除] 操作人：{safe_user}")
    return {"status": "ok", "locked": active}


@app.get("/api/sessions")
def api_list_sessions(project_code: str, date_str: str):
    """[20261217] 新增原因：列出同專案當日所有會議場次（含舊版平鋪資料），供網頁下拉切換不同場次"""
    clean_proj = validate_project_code(project_code, allow_auto=True)
    clean_date = validate_date_str(date_str)
    target_proj = clean_proj if clean_proj != "AUTO" else resolve_project_for_upload("AUTO", clean_date, "", skip_calendar=True)
    target_proj = validate_project_code(target_proj, allow_auto=False)

    sessions = list_sessions_for_project_date(
        target_proj,
        clean_date,
        recordings_root=_rec_base(),
        transcripts_root=_trans_base(),
        notes_root=_notes_base(),
        outputs_root=_out_base(),
    )
    return {
        "resolved_project": target_proj,
        "date_str": clean_date,
        "sessions": sessions,
    }


@app.post("/api/sessions")
def api_create_session(
    project_code: str = Form(...),
    date_str: str = Form(...),
    session_title: str = Form(""),
):
    """[20261217] 新增原因：於同日同專案下建立全新獨立會議場次（如 1430_下午檢討），避免與前一場會議素材混在一起"""
    clean_proj = validate_project_code(project_code, allow_auto=True)
    clean_date = validate_date_str(date_str)
    target_proj = validate_project_code(
        resolve_project_for_upload(clean_proj, clean_date, session_title),
        allow_auto=False,
    )
    existing = list_sessions_for_project_date(
        target_proj,
        clean_date,
        recordings_root=_rec_base(),
        transcripts_root=_trans_base(),
        notes_root=_notes_base(),
        outputs_root=_out_base(),
    )
    existing_ids = [s["id"] for s in existing if s["id"]]
    new_sid = validate_session_id(build_session_id(session_title, existing_ids=existing_ids))

    # 預先建立該場次的筆記資料夾，讓清單刷新與多人協作能立即看見此場次
    notes_dir = safe_join_session_dir(_notes_base(), target_proj, clean_date, new_sid)
    notes_dir.mkdir(parents=True, exist_ok=True)
    append_system_log(f"[建立新會議場次] 專案={target_proj} | 日期={clean_date} | 場次={new_sid}")
    return {
        "status": "ok",
        "resolved_project": target_proj,
        "date_str": clean_date,
        "session_id": new_sid,
    }


@app.get("/api/session-materials")
def get_session_materials(project_code: str, date_str: str, session_id: str = ""):
    # [20261216] 修正原因：驗證 project_code 與 date_str 並透過 safe_join_under 防止路徑遍歷
    # [20261217] 修正原因：支援依 session_id 隔離讀取該場次素材，並同時回傳當日所有場次清單供前端同步下拉選單
    clean_proj = validate_project_code(project_code, allow_auto=True)
    clean_date = validate_date_str(date_str)
    clean_sid = validate_session_id(session_id)
    target_proj = clean_proj if clean_proj != "AUTO" else resolve_project_for_upload("AUTO", clean_date, "", skip_calendar=True)
    target_proj = validate_project_code(target_proj, allow_auto=False)

    rec_dir = safe_join_session_dir(_rec_base(), target_proj, clean_date, clean_sid)
    trans_dir = safe_join_session_dir(_trans_base(), target_proj, clean_date, clean_sid)
    notes_dir = safe_join_session_dir(_notes_base(), target_proj, clean_date, clean_sid)
    raw_sa_dir = safe_join_under(_sa_base(), target_proj, "raw_paper_forms")
    act_sa_dir = safe_join_under(_sa_base(), target_proj, "active_sa")

    recordings = sorted([f.name for f in rec_dir.iterdir() if f.is_file()]) if rec_dir.exists() else []
    transcripts = sorted([f.name for f in trans_dir.iterdir() if f.is_file()]) if trans_dir.exists() else []
    note_files = sorted([f.name for f in notes_dir.iterdir() if f.is_file()]) if notes_dir.exists() else []
    raw_forms = sorted([f.name for f in raw_sa_dir.iterdir() if f.is_file()]) if raw_sa_dir.exists() else []
    active_sas = sorted([f.name for f in act_sa_dir.iterdir() if f.is_file()]) if act_sa_dir.exists() else []

    shared_note_path = notes_dir / "shared_collab_notes.txt"
    shared_note_content = shared_note_path.read_text(encoding="utf-8") if shared_note_path.exists() else ""

    sessions = list_sessions_for_project_date(
        target_proj,
        clean_date,
        recordings_root=_rec_base(),
        transcripts_root=_trans_base(),
        notes_root=_notes_base(),
        outputs_root=_out_base(),
    )

    return {
        "resolved_project": target_proj,
        "date_str": clean_date,
        "session_id": clean_sid,
        "sessions": sessions,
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
    session_id: str = Form(""),
):
    # [20261216] 修正原因：驗證 project_code 與 date_str 防止透過表單參數寫入工作目錄外之任意檔案
    # [20261217] 修正原因：依 session_id 將共編筆記存至獨立場次資料夾，同日不同會議筆記互不覆蓋
    clean_proj = validate_project_code(project_code, allow_auto=True)
    clean_date = validate_date_str(date_str)
    clean_sid = validate_session_id(session_id)
    target_proj = validate_project_code(
        resolve_project_for_upload(clean_proj, clean_date, note_content),
        allow_auto=False,
    )
    notes_dir = safe_join_session_dir(_notes_base(), target_proj, clean_date, clean_sid)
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

    append_system_log(
        f"[線上共編筆記儲存] 專案={target_proj} | 日期={clean_date} | 場次={clean_sid or '預設'} | 編輯者={clean_author} | 模式={mode}"
    )
    return {
        "status": "ok",
        "resolved_project": target_proj,
        "session_id": clean_sid,
        "full_text": shared_note_path.read_text(encoding="utf-8"),
    }


@app.post("/api/rerun-pipeline")
def rerun_existing_pipeline(
    project_code: str = Form(...),
    date_str: str = Form(...),
    generate_sa: bool = Form(False),
    model_spec: str = Form("gemini:gemini-3.8-flash"),
    session_id: str = Form(""),
):
    # [20261216] 修正原因：驗證 project_code 與 date_str 防止非法路徑進入流水線
    # [20261217] 修正原因：支援指定 session_id 重新融合單一場次素材，不影響同日其他場次
    clean_proj = validate_project_code(project_code, allow_auto=True)
    clean_date = validate_date_str(date_str)
    clean_sid = validate_session_id(session_id)
    target_proj = validate_project_code(
        resolve_project_for_upload(clean_proj, clean_date, ""),
        allow_auto=False,
    )
    task_id = datetime.datetime.now().strftime("%H%M%S")
    TASK_HISTORY.insert(0, {
        "id": task_id,
        "project": target_proj,
        "date": clean_date,
        "session": clean_sid,
        # [20261217] 新增原因：記錄任務建立日期，供網頁狀態區僅篩選顯示今日任務與今日日誌
        "created_date": datetime.datetime.now().strftime("%Y%m%d"),
        "status": "排隊中（一鍵重新融合產出）",
        "created_at": datetime.datetime.now().strftime("%H:%M:%S"),
        "finished_at": "-",
    })
    save_task_history(TASK_HISTORY)

    threading.Thread(
        target=execute_full_pipeline,
        args=(task_id, target_proj, clean_date, generate_sa, [], model_spec, clean_sid),
        daemon=True,
    ).start()
    
    return {"status": "started", "task_id": task_id, "resolved_project": target_proj, "session_id": clean_sid}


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
    session_id: str = Form(""),
):
    # [20261216] 修正原因：嚴格驗證 project_code 與 date_str 並使用安全路徑組合與串流上傳限制
    # [20261217] 修正原因：支援 session_id 將上傳之錄音/筆記與後續流水線嚴格隔離於該會議場次
    clean_proj = validate_project_code(project_code, allow_auto=True)
    clean_date = validate_date_str(date_str)
    clean_sid = validate_session_id(session_id)

    uploaded_filenames = " ".join([f.filename for f in (note_files + audio_files + raw_form_files) if f and f.filename])
    hint_text = f"{uploaded_filenames} {note_text}"
    resolved_project = validate_project_code(
        resolve_project_for_upload(clean_proj, clean_date, hint_text),
        allow_auto=False,
    )

    saved_items = []
    saved_audio_paths = []
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    if note_text.strip():
        notes_dir = safe_join_session_dir(_notes_base(), resolved_project, clean_date, clean_sid)
        notes_dir.mkdir(parents=True, exist_ok=True)
        shared_note_path = notes_dir / "shared_collab_notes.txt"
        existing = shared_note_path.read_text(encoding="utf-8").strip() if shared_note_path.exists() else ""
        block = f"【網頁送出 @ {datetime.datetime.now().strftime('%H:%M')}】\n{note_text.strip()}"
        shared_note_path.write_text(f"{existing}\n\n{block}".strip() if existing else block, encoding="utf-8")
        saved_items.append("網頁文字筆記")

    for nf in note_files:
        if nf and nf.filename:
            clean_name = sanitize_upload_filename(nf.filename)
            notes_dir = safe_join_session_dir(_notes_base(), resolved_project, clean_date, clean_sid)
            n_path = safe_join_under(notes_dir, f"{ts}_{clean_name}")
            await save_upload_file_safely(nf, n_path, ALLOWED_NOTE_EXTS, MAX_NOTE_BYTES)
            saved_items.append(f"筆記檔 ({clean_name})")

    for af in audio_files:
        if af and af.filename:
            clean_name = sanitize_upload_filename(af.filename)
            rec_dir = safe_join_session_dir(_rec_base(), resolved_project, clean_date, clean_sid)
            a_path = safe_join_under(rec_dir, f"{ts}_{clean_name}")
            await save_upload_file_safely(af, a_path, ALLOWED_AUDIO_EXTS, MAX_AUDIO_BYTES)
            saved_audio_paths.append(str(a_path))
            saved_items.append(f"錄音檔 ({clean_name})")

    for rf in raw_form_files:
        if rf and rf.filename:
            clean_name = sanitize_upload_filename(rf.filename)
            raw_dir = safe_join_under(_sa_base(), resolved_project, "raw_paper_forms")
            r_path = safe_join_under(raw_dir, clean_name)
            await save_upload_file_safely(rf, r_path, ALLOWED_DOCX_EXTS, MAX_DOCX_BYTES)
            saved_items.append(f"紙本表單 ({clean_name})")

    if active_sa_file and active_sa_file.filename:
        clean_name = sanitize_upload_filename(active_sa_file.filename)
        act_dir = safe_join_under(_sa_base(), resolved_project, "active_sa")
        s_path = safe_join_under(act_dir, clean_name)
        # [20261216] 修正原因：不再清空整個 active_sa 目錄（避免誤刪同專案其他表單 SA），改為先安全寫入暫存檔，僅將同名或同表單的舊版 SA 歸檔備份至 archive/
        tmp_path = safe_join_under(act_dir, f".tmp_{ts}_{clean_name}")
        await save_upload_file_safely(active_sa_file, tmp_path, ALLOWED_DOCX_EXTS, MAX_DOCX_BYTES)
        form_hint = re.sub(r"(_SA.*|\.docx)$", "", clean_name, flags=re.IGNORECASE).strip()
        if form_hint:
            matched_old = find_matching_workspace_file(act_dir, form_hint)
            if matched_old and matched_old.resolve() != tmp_path.resolve() and matched_old.resolve() != s_path.resolve():
                archive_existing_sa_file(matched_old, act_dir)
        if s_path.exists():
            archive_existing_sa_file(s_path, act_dir)
        tmp_path.replace(s_path)
        saved_items.append(f"既有SA ({clean_name})")

    if not saved_items:
        raise HTTPException(status_code=400, detail="請至少輸入筆記或上傳一個檔案再送出")

    task_id = datetime.datetime.now().strftime("%H%M%S")
    if trigger_pipeline:
        TASK_HISTORY.insert(0, {
            "id": task_id,
            "project": resolved_project,
            "date": clean_date,
            "session": clean_sid,
            # [20261217] 新增原因：記錄任務建立日期，供網頁狀態區僅篩選顯示今日任務
            "created_date": datetime.datetime.now().strftime("%Y%m%d"),
            "status": f"排隊中（已收：{', '.join(saved_items)}）",
            "created_at": datetime.datetime.now().strftime("%H:%M:%S"),
            "finished_at": "-",
        })
        save_task_history(TASK_HISTORY)

        threading.Thread(
            target=execute_full_pipeline,
            args=(task_id, resolved_project, clean_date, generate_sa, saved_audio_paths, model_spec, clean_sid),
            daemon=True,
        ).start()
    else:
        # 15 分鐘自動備份分段：先背景轉成逐字稿存檔，等整場錄音結束按停止後再統一融合產文件
        # [20261216] 修正原因：分段預處理轉錄一併套用前端所選 model_spec 的供應商
        active_provider, _ = parse_model_spec(model_spec)
        append_system_log(
            f"[{task_id}] 收到自動分段備份（場次：{clean_sid or '預設'}｜{', '.join(saved_items)}），已背景進行逐字稿預處理（供應商：{active_provider}）"
        )
        def transcribe_only(paths, prov):
            global ACTIVE_TRANSCRIBES
            with TRANSCRIBE_LOCK:
                ACTIVE_TRANSCRIBES += 1
            try:
                for ap in paths:
                    transcribe_audio_file(ap, provider=prov)
            except Exception as ex:
                append_system_log(f"[分段轉錄異常] {ex}")
            finally:
                with TRANSCRIBE_LOCK:
                    ACTIVE_TRANSCRIBES = max(0, ACTIVE_TRANSCRIBES - 1)
        threading.Thread(target=transcribe_only, args=(saved_audio_paths, active_provider), daemon=True).start()

    return {
        "status": "started",
        "task_id": task_id,
        "resolved_project": resolved_project,
        "session_id": clean_sid,
        "saved_items": saved_items,
    }


@app.get("/api/status")
def get_status():
    # [20261217] 修正原因：網頁任務清單與系統 Log 皆嚴格僅回傳「今日」資料，避免跨日後殘留昨日任務或舊日誌
    now_dt = datetime.datetime.now()
    today_s = now_dt.strftime("%Y%m%d")
    today_prefix = f"[{now_dt.strftime('%Y-%m-%d')}"
    log_path = LOGS_DIR / f"web_app_{today_s}.log"
    recent_logs = ""
    if log_path.exists():
        lines = [
            ln for ln in log_path.read_text(encoding="utf-8").splitlines()
            if ln.strip() and (ln.startswith(today_prefix) or not ln.startswith("[20"))
        ]
        recent_logs = "\n".join(lines[-35:])

    today_tasks = [
        t for t in TASK_HISTORY
        if (t.get("created_date") or t.get("date")) == today_s
    ][:12]

    return {
        "today": today_s,
        "manual_locked": MANUAL_LOCK_FILE.exists(),
        "tasks": today_tasks,
        "recent_logs": recent_logs,
    }


@app.get("/api/storage-config")
def api_get_storage_config():
    """[20261216] 新增原因：回傳目前生效的 NAS/本機文件路徑與 Google Drive 音檔設定供網頁顯示與修改"""
    settings = load_storage_settings()
    effective_root = get_docs_root()
    return {
        "docs_root": settings.get("docs_root", ""),
        "effective_docs_root": str(effective_root),
        "is_nas": is_unc_path(str(effective_root)),
        "allowed_roots": get_allowed_storage_roots(),
        "recordings_dir": str(_rec_base()),
        "gdrive_enabled": settings.get("gdrive_enabled", False),
        "gdrive_folder_id": settings.get("gdrive_folder_id", ""),
        "gdrive_retention_days": settings.get("gdrive_retention_days", 90),
        "delete_local_audio_after_upload": settings.get("delete_local_audio_after_upload", True),
        "gdrive_auth": get_gdrive_auth_status(),
        "updated_at": settings.get("updated_at", ""),
    }


@app.post("/api/storage-test")
def api_test_storage_root(docs_root: str = Form("")):
    r"""[20261216] 新增原因：在正式切換路徑前先實測 NAS (\\IP\資料夾) 或本機路徑連線與寫入權限"""
    ok, msg, resolved = test_storage_root_writable(docs_root)
    return {"ok": ok, "message": msg, "resolved_path": str(resolved) if resolved else ""}


@app.post("/api/storage-config")
def api_save_storage_config(
    docs_root: str = Form(""),
    gdrive_enabled: bool = Form(False),
    gdrive_folder_id: str = Form(""),
    gdrive_retention_days: int = Form(90),
    delete_local_audio_after_upload: bool = Form(True),
):
    """[20261216] 新增原因：讓使用者於網頁設定 NAS/本機文件路徑與 Google Drive 音檔上雲策略並即時套用"""
    try:
        saved = save_storage_settings(
            docs_root=docs_root,
            gdrive_enabled=gdrive_enabled,
            gdrive_folder_id=gdrive_folder_id,
            gdrive_retention_days=gdrive_retention_days,
            delete_local_audio_after_upload=delete_local_audio_after_upload,
        )
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))

    effective_root = str(get_docs_root())
    append_system_log(
        f"[儲存設定更新] 文件路徑={effective_root} | GoogleDrive上雲={saved['gdrive_enabled']} | "
        f"保留天數={saved['gdrive_retention_days']}天 | 上傳後刪本機={saved['delete_local_audio_after_upload']}"
    )
    return {"status": "ok", "settings": saved, "effective_docs_root": effective_root}


@app.post("/api/gdrive/test")
def api_test_gdrive(gdrive_folder_id: str = Form("")):
    """[20261216] 新增原因：提供網頁端測試 Google Drive 憑證與目標資料夾寫入權限"""
    ok, msg = test_gdrive_connection(folder_id=gdrive_folder_id)
    return {"ok": ok, "message": msg}


@app.post("/api/gdrive/cleanup")
def api_trigger_gdrive_cleanup(retention_days: int = Form(None)):
    """[20261216] 新增原因：提供網頁端手動立即觸發清理超過保留天數的 Google Drive 音檔"""
    try:
        result = cleanup_expired_gdrive_audio(retention_days=retention_days)
        append_system_log(f"[手動觸發雲端音檔清理] {result.get('message', '')}")
        return {"status": "ok", **result}
    except Exception as e:
        append_system_log(f"[手動觸發雲端音檔清理失敗] {e}")
        raise HTTPException(status_code=500, detail=f"清理失敗：{e}")


def _classify_output_docx(filename: str) -> tuple:
    """[20261217] 新增原因：區分產出檔屬於「會議紀錄 (meeting)」或「SA 規格書 (sa)」，並解析版號供前端置頂排序與徽章顯示"""
    m_sa = re.search(r"_SA_V(\d+)(?:\.(\d+))?(?:_v(\d+))?\.docx$", filename, flags=re.IGNORECASE)
    if m_sa:
        major = int(m_sa.group(1))
        minor = int(m_sa.group(2) or 0)
        sub = int(m_sa.group(3) or 1)
        label = f"V{major}.{minor}" + (f"_v{sub}" if m_sa.group(3) else "")
        return "sa", major * 10000 + minor * 100 + sub, label
    if "_SA_" in filename.upper() or filename.upper().endswith("_SA.DOCX"):
        return "sa", 0, "SA"

    m_ver = re.search(r"_v(\d+)\.docx$", filename, flags=re.IGNORECASE)
    if m_ver:
        ver_num = int(m_ver.group(1))
        return "meeting", ver_num, f"v{ver_num}"
    return "meeting", 0, ""


@app.get("/api/outputs")
def list_outputs(date_query: str = "", keyword: str = ""):
    # [20261217] 修正原因：
    # 1. 支援依會議日期（date_query）與場次／檔名關鍵字（keyword）跨全歷史搜尋，不限最近 3 個日期。
    # 2. 回傳 doc_type (meeting/sa)、version_num 與 version_label，讓前端於各日期內分出「會議紀錄（依場次、最新版置頂）」與「SA 規格書」區塊。
    clean_date_q = re.sub(r"[^0-9]", "", (date_query or "").strip())
    clean_kw = (keyword or "").strip().lower()
    is_searching = bool(clean_date_q or clean_kw)

    project_entries = []
    out_root = _out_base()
    if out_root.exists():
        for proj_dir in out_root.iterdir():
            if not proj_dir.is_dir():
                continue
            dates_dict = {}
            proj_latest_ts = 0.0
            for date_dir in sorted(proj_dir.iterdir(), key=lambda d: d.name, reverse=True):
                if not date_dir.is_dir():
                    continue
                if clean_date_q:
                    if len(clean_date_q) == 8 and date_dir.name != clean_date_q:
                        continue
                    if len(clean_date_q) != 8 and clean_date_q not in date_dir.name:
                        continue

                files_list = []

                def _collect_docx(docx_file: Path, session_name: str):
                    nonlocal proj_latest_ts
                    if docx_file.name.startswith(("~$", ".")):
                        return
                    if clean_kw:
                        # 僅比對場次名稱與檔案名稱，避免命中專案名導致無關檔案全部出現
                        haystack = f"{session_name} {docx_file.name}".lower()
                        if clean_kw not in haystack:
                            return
                    mtime_ts = docx_file.stat().st_mtime
                    if mtime_ts > proj_latest_ts:
                        proj_latest_ts = mtime_ts
                    doc_type, ver_num, ver_label = _classify_output_docx(docx_file.name)
                    rel_path = (
                        f"{proj_dir.name}/{date_dir.name}/{session_name}/{docx_file.name}"
                        if session_name
                        else f"{proj_dir.name}/{date_dir.name}/{docx_file.name}"
                    )
                    files_list.append({
                        "name": docx_file.name,
                        "session": session_name,
                        "doc_type": doc_type,
                        "version_num": ver_num,
                        "version_label": ver_label,
                        "rel_path": rel_path,
                        "mtime": datetime.datetime.fromtimestamp(mtime_ts).strftime("%Y-%m-%d %H:%M"),
                        "mtime_ts": mtime_ts,
                    })

                # 1. 掃描舊版直接放在 YYYYMMDD 根目錄的 .docx
                for docx_file in date_dir.glob("*.docx"):
                    _collect_docx(docx_file, "")
                # 2. 掃描同日多場次子資料夾 YYYYMMDD/<session_id>/*.docx
                for session_dir in date_dir.iterdir():
                    if not session_dir.is_dir() or session_dir.name.startswith("."):
                        continue
                    for docx_file in session_dir.glob("*.docx"):
                        _collect_docx(docx_file, session_dir.name)

                files_list.sort(key=lambda x: (x["version_num"], x["mtime_ts"]), reverse=True)
                if files_list:
                    dates_dict[date_dir.name] = files_list
                    if not is_searching and len(dates_dict) >= 3:
                        break
            if dates_dict:
                project_entries.append((proj_latest_ts, proj_dir.name, dates_dict))

    project_entries.sort(key=lambda item: item[0], reverse=True)
    return {proj_name: dates_dict for _, proj_name, dates_dict in project_entries}


@app.get("/download")
def download_file(path: str):
    # [20261216] 修正原因：改用動態 _out_base() 與 is_subpath_safe()，同時支援本機與 Windows NAS UNC 路徑並防範路徑遍歷
    output_root = _out_base()
    target_file = output_root / path
    if not is_subpath_safe(output_root, target_file) or not target_file.is_file():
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