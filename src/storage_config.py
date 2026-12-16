import os
import re
import json
import ntpath
import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from dotenv import load_dotenv

load_dotenv()

# [20261216] 新增原因：抽離統一的儲存路徑管理模組，支援將逐字稿/筆記/會議紀錄/SA 改存至 Windows NAS (\\IP\資料夾) 或本機指定路徑，並允許於網頁動態切換與即時套用
BASE_DIR = Path(__file__).resolve().parent.parent
STORAGE_CONFIG_PATH = BASE_DIR / "config" / "storage.json"

# 禁止被設為文件根目錄的敏感系統路徑（防呆保護）
BLOCKED_SYSTEM_PREFIXES = (
    r"c:\windows",
    r"c:\program files",
    r"c:\program files (x86)",
    r"c:\programdata",
    r"c:\system volume information",
    r"c:\$recycle.bin",
)

UNC_PATH_RE = re.compile(r"^\\\\[^\\/:*?\"<>|\s]+\\[^\\/:*?\"<>|]+(\\.*)?$")
WIN_DRIVE_PATH_RE = re.compile(r"^[A-Za-z]:\\.+")


def _parse_bool(val, default: bool = False) -> bool:
    if isinstance(val, bool):
        return val
    if val is None:
        return default
    return str(val).strip().lower() in ("1", "true", "yes", "on")


def _parse_int(val, default: int, min_val: int = 1, max_val: int = 3650) -> int:
    try:
        parsed = int(val)
        return max(min_val, min(max_val, parsed))
    except Exception:
        return default


def get_allowed_storage_roots() -> List[str]:
    """讀取 .env 設定的允許儲存根目錄白名單（以半形逗號分隔，留空則允許非系統敏感目錄之本機/NAS 路徑）"""
    raw = os.getenv("ALLOWED_STORAGE_ROOTS", "").strip()
    if not raw:
        return []
    return [ntpath.normpath(p.strip()) for p in raw.split(",") if p.strip()]


def normalize_storage_path(path_str: str) -> str:
    """正規化 Windows 本機路徑與 NAS UNC 路徑（保留開頭 \\\\IP\\Share）"""
    cleaned = (path_str or "").strip().strip('"').strip("'")
    if not cleaned:
        return ""
    if cleaned.startswith("\\\\") or cleaned.startswith("//"):
        cleaned = "\\\\" + cleaned.lstrip("\\/").replace("/", "\\")
        return ntpath.normpath(cleaned)
    return os.path.normpath(cleaned)


def is_unc_path(path_str: str) -> bool:
    r"""判斷是否為 Windows 網路芳鄰 NAS UNC 路徑（\\IP\資料夾）"""
    return bool(UNC_PATH_RE.match(normalize_storage_path(path_str)))


def validate_storage_root(path_str: str) -> Tuple[bool, str, Optional[Path]]:
    """
    [20261216] 新增原因：檢核網頁輸入的 NAS 或本機路徑格式與安全邊界，
    阻擋相對路徑、.. 遍歷與系統敏感目錄，並依 ALLOWED_STORAGE_ROOTS 白名單把關。
    """
    raw = (path_str or "").strip()
    if not raw:
        # 留空代表退回專案預設本機根目錄
        return True, "使用專案預設本機目錄", BASE_DIR

    if "\x00" in raw or "\n" in raw or "\r" in raw:
        return False, "路徑包含非法控制字元", None

    # 拒絕未正規化前就夾帶 .. 的路徑遍歷嘗試
    parts = re.split(r"[\\/]+", raw)
    if ".." in parts:
        return False, "路徑不可包含 '..' 上層目錄跳轉", None

    norm = normalize_storage_path(raw)
    is_unc = bool(UNC_PATH_RE.match(norm))
    is_win_abs = bool(WIN_DRIVE_PATH_RE.match(norm))
    is_posix_abs = norm.startswith("/") and len(norm) > 1

    if not (is_unc or is_win_abs or is_posix_abs):
        return False, "請輸入完整絕對路徑（例如 NAS：\\\\192.168.1.10\\Shared\\Meetings，或本機：D:\\MeetingDocs）", None

    # 阻擋直接指向磁碟機根目錄（如 C:\）或系統目錄
    lower_norm = norm.lower().rstrip("\\")
    if re.match(r"^[a-z]:$", lower_norm):
        return False, "為避免資料混雜，請指定磁碟機下的子資料夾（例如 D:\\MeetingDocs），不可直接使用磁碟根目錄", None

    for blocked in BLOCKED_SYSTEM_PREFIXES:
        if lower_norm == blocked or lower_norm.startswith(blocked + "\\"):
            return False, f"基於安全考量，禁止將系統目錄 ({norm}) 設為文件儲存區", None

    # 若管理員有設定 ALLOWED_STORAGE_ROOTS 白名單，強制檢查路徑必須位於白名單之內
    allowed_roots = get_allowed_storage_roots()
    if allowed_roots:
        matched_allow = False
        for allowed in allowed_roots:
            allowed_low = allowed.lower().rstrip("\\")
            if lower_norm == allowed_low or lower_norm.startswith(allowed_low + "\\"):
                matched_allow = True
                break
        if not matched_allow:
            return False, f"此路徑不在管理員允許的儲存根目錄白名單內（允許清單：{', '.join(allowed_roots)}）", None

    return True, "路徑格式驗證通過", Path(norm)


def test_storage_root_writable(path_str: str) -> Tuple[bool, str, Optional[Path]]:
    """
    [20261216] 新增原因：儲存前實測 NAS / 本機路徑是否可連線並具備建立資料夾與寫入檔案權限，
    避免使用者填錯 IP 或未認證 SMB 導致會後流水線寫檔失敗。
    """
    ok, msg, target_path = validate_storage_root(path_str)
    if not ok or target_path is None:
        return False, msg, None

    try:
        target_path.mkdir(parents=True, exist_ok=True)
        probe = target_path / f".flowmate_write_test_{os.getpid()}.tmp"
        probe.write_text(f"ok {datetime.datetime.now().isoformat()}", encoding="utf-8")
        probe.unlink(missing_ok=True)
        mode_tag = "NAS 網路磁碟" if is_unc_path(str(target_path)) else "本機路徑"
        return True, f"連線與寫入測試成功（{mode_tag}：{target_path}）", target_path
    except PermissionError:
        return False, f"沒有寫入權限（請確認 Windows 已登入該 NAS 共享資料夾帳號密碼）：{target_path}", None
    except OSError as e:
        return False, f"無法連線或建立路徑（請確認 NAS IP、共享資料夾名稱與網路連線）：{target_path}｜細節：{e}", None


def _default_settings_from_env() -> Dict:
    return {
        "docs_root": normalize_storage_path(os.getenv("DOCS_STORAGE_ROOT", "")),
        "gdrive_enabled": _parse_bool(os.getenv("GDRIVE_AUDIO_ENABLED", "false"), default=False),
        "gdrive_folder_id": os.getenv("GDRIVE_AUDIO_FOLDER_ID", "").strip(),
        "gdrive_retention_days": _parse_int(os.getenv("GDRIVE_RETENTION_DAYS", "90"), default=90),
        "delete_local_audio_after_upload": _parse_bool(
            os.getenv("GDRIVE_DELETE_LOCAL_AFTER_UPLOAD", "true"), default=True
        ),
        "updated_at": "",
    }


def load_storage_settings() -> Dict:
    """讀取目前有效的儲存與雲端音檔設定（以 .env 為預設值，config/storage.json 覆寫）"""
    settings = _default_settings_from_env()
    if STORAGE_CONFIG_PATH.exists():
        try:
            saved = json.loads(STORAGE_CONFIG_PATH.read_text(encoding="utf-8"))
            if isinstance(saved, dict):
                for key in (
                    "docs_root",
                    "gdrive_enabled",
                    "gdrive_folder_id",
                    "gdrive_retention_days",
                    "delete_local_audio_after_upload",
                    "updated_at",
                ):
                    if key in saved:
                        settings[key] = saved[key]
        except Exception:
            pass

    settings["docs_root"] = normalize_storage_path(settings.get("docs_root", ""))
    settings["gdrive_enabled"] = _parse_bool(settings.get("gdrive_enabled"), default=False)
    settings["gdrive_folder_id"] = str(settings.get("gdrive_folder_id", "")).strip()
    settings["gdrive_retention_days"] = _parse_int(settings.get("gdrive_retention_days"), default=90)
    settings["delete_local_audio_after_upload"] = _parse_bool(
        settings.get("delete_local_audio_after_upload"), default=True
    )
    return settings


def save_storage_settings(
    docs_root: str,
    gdrive_enabled: bool,
    gdrive_folder_id: str,
    gdrive_retention_days: int,
    delete_local_audio_after_upload: bool,
) -> Dict:
    """驗證並持久化儲存與 Google Drive 設定至 config/storage.json"""
    ok, msg, resolved_root = test_storage_root_writable(docs_root)
    if not ok:
        raise ValueError(msg)

    clean_docs_root = normalize_storage_path(docs_root) if (docs_root or "").strip() else ""
    payload = {
        "docs_root": clean_docs_root,
        "gdrive_enabled": bool(gdrive_enabled),
        "gdrive_folder_id": (gdrive_folder_id or "").strip(),
        "gdrive_retention_days": _parse_int(gdrive_retention_days, default=90),
        "delete_local_audio_after_upload": bool(delete_local_audio_after_upload),
        "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    STORAGE_CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    STORAGE_CONFIG_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    # 預先建立標準子資料夾，確保立即切換後各模組可順利讀寫
    for sub in ("transcripts", "notes", "outputs", "sa_workspace"):
        (resolved_root / sub).mkdir(parents=True, exist_ok=True)

    return payload


def get_docs_root() -> Path:
    """取得目前生效的文件根目錄（若設定為 NAS 路徑且驗證合法則回傳 NAS 路徑，否則回傳本機 BASE_DIR）"""
    settings = load_storage_settings()
    raw_root = settings.get("docs_root", "")
    if raw_root:
        ok, _, path_obj = validate_storage_root(raw_root)
        if ok and path_obj is not None:
            return path_obj
    return BASE_DIR


def get_recordings_dir() -> Path:
    """音檔本機暫存目錄（錄音與轉錄期間使用，上傳 Google Drive 成功後可自動刪除）"""
    raw = os.getenv("DEFAULT_SAVE_DIR", str(BASE_DIR / "recordings" / "cloud_gemini")).strip()
    p = Path(raw)
    if not p.is_absolute():
        p = (BASE_DIR / p).resolve()
    return p


def get_transcripts_dir() -> Path:
    return get_docs_root() / "transcripts"


def get_notes_dir() -> Path:
    return get_docs_root() / "notes"


def get_outputs_dir() -> Path:
    return get_docs_root() / "outputs"


def get_sa_workspace_dir() -> Path:
    return get_docs_root() / "sa_workspace"


def is_subpath_safe(base_dir: Path, target_path: Path) -> bool:
    r"""
    [20261216] 新增原因：同時相容本機磁碟與 Windows NAS UNC 路徑 (\\IP\Share) 的安全子路徑檢核，
    防止路徑遍歷逃逸出文件根目錄。
    """
    try:
        base_norm = normalize_storage_path(str(base_dir))
        target_norm = normalize_storage_path(str(target_path))
        if not is_unc_path(base_norm):
            base_norm = str(Path(base_norm).resolve())
        if not is_unc_path(target_norm):
            target_norm = str(Path(target_norm).resolve())
        return Path(target_norm).is_relative_to(Path(base_norm))
    except Exception:
        return False


# [20261217] 新增原因：支援同一專案同一天有多場會議（Session 隔離），避免逐字稿、共編筆記與會議紀錄互相覆蓋混合
SAFE_SESSION_ID_RE = re.compile(r"^[A-Za-z0-9_\-\u4e00-\u9fff]{1,60}$")


def normalize_session_id(session_id: Optional[str]) -> str:
    """驗證並正規化會議場次代碼（空字串或 DEFAULT 代表相容舊版平鋪於 YYYYMMDD 根目錄）"""
    clean = (session_id or "").strip()
    if not clean or clean.upper() in ("DEFAULT", "LEGACY"):
        return ""
    if ".." in clean or not SAFE_SESSION_ID_RE.match(clean):
        raise ValueError("無效的會議場次名稱（僅允許中英文、數字、底線與連字號，最長 60 字）")
    return clean


def build_session_id(title: str = "", existing_ids: Optional[List[str]] = None) -> str:
    """依目前時間（HHMM）與自訂名稱建立不重複的會議場次代碼，例如 1430_測試檢討"""
    hhmm = datetime.datetime.now().strftime("%H%M")
    safe_part = re.sub(r"[^A-Za-z0-9_\-\u4e00-\u9fff]+", "_", (title or "").strip()).strip("_")
    safe_part = safe_part[:32] if safe_part else "會議"
    # 若使用者輸入已自帶四碼時間前綴（如 1430_需求），不重複加前綴
    if re.match(r"^\d{4}_", safe_part):
        base_id = safe_part
    else:
        base_id = f"{hhmm}_{safe_part}"

    used = set(existing_ids or [])
    candidate = base_id
    suffix = 2
    while candidate in used:
        candidate = f"{base_id}_{suffix}"
        suffix += 1
    return candidate


def resolve_session_dir(
    base_dir: Path,
    project_code: str,
    date_str: str,
    session_id: Optional[str] = None,
) -> Path:
    """依 session_id 決定檔案目錄：<base>/<project>/<date>/ 或 <base>/<project>/<date>/<session_id>/"""
    clean_session = normalize_session_id(session_id)
    date_dir = base_dir / project_code / date_str
    return (date_dir / clean_session) if clean_session else date_dir


def list_sessions_for_project_date(
    project_code: str,
    date_str: str,
    recordings_root: Optional[Path] = None,
    transcripts_root: Optional[Path] = None,
    notes_root: Optional[Path] = None,
    outputs_root: Optional[Path] = None,
) -> List[Dict]:
    """
    [20261217] 新增原因：掃描當日同專案下所有會議場次子資料夾（並相容舊版根目錄散落檔案），
    回傳依最新修改時間降冪排列的場次清單供網頁切換與防誤混判斷。
    """
    roots = {
        "recordings": recordings_root or get_recordings_dir(),
        "transcripts": transcripts_root or get_transcripts_dir(),
        "notes": notes_root or get_notes_dir(),
        "outputs": outputs_root or get_outputs_dir(),
    }
    sessions_map: Dict[str, Dict] = {}

    def _ensure_entry(sid: str) -> Dict:
        if sid not in sessions_map:
            sessions_map[sid] = {
                "id": sid,
                "label": sid if sid else "預設場次（單場/舊版相容）",
                "recordings": 0,
                "transcripts": 0,
                "notes": 0,
                "outputs": 0,
                "latest_ts": 0.0,
            }
        return sessions_map[sid]

    for kind, root_dir in roots.items():
        date_dir = root_dir / project_code / date_str
        if not date_dir.exists():
            continue
        for item in date_dir.iterdir():
            if item.is_file():
                entry = _ensure_entry("")
                entry[kind] += 1
                mtime = item.stat().st_mtime
                if mtime > entry["latest_ts"]:
                    entry["latest_ts"] = mtime
            elif item.is_dir() and not item.name.startswith("."):
                sid = item.name
                entry = _ensure_entry(sid)
                dir_mtime = item.stat().st_mtime
                if dir_mtime > entry["latest_ts"]:
                    entry["latest_ts"] = dir_mtime
                for sub_f in item.iterdir():
                    if sub_f.is_file():
                        entry[kind] += 1
                        f_mtime = sub_f.stat().st_mtime
                        if f_mtime > entry["latest_ts"]:
                            entry["latest_ts"] = f_mtime

    result = sorted(
        sessions_map.values(),
        key=lambda x: (x["latest_ts"], x["id"]),
        reverse=True,
    )
    return result
