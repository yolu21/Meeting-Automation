import os
import sys
import json
import time
import base64
import hashlib
import secrets
import mimetypes
import datetime
import webbrowser
from http.server import BaseHTTPRequestHandler, HTTPServer
from urllib.parse import urlencode, urlparse, parse_qs
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import requests
from dotenv import load_dotenv
from google.auth.transport.requests import Request as GoogleAuthRequest
from google.oauth2 import service_account
from google.oauth2.credentials import Credentials as OAuthUserCredentials

from storage_config import BASE_DIR, load_storage_settings

load_dotenv()

# [20261216] 新增原因：新增 Google Drive 音檔自動上傳、驗證後刪除本機檔與定期清理（預設 90 天）模組
# 直接基於既有 google-auth + requests 呼叫 Drive REST API v3（支援大型音檔分塊續傳，無需安裝額外套件）
DRIVE_SCOPES = ["https://www.googleapis.com/auth/drive"]
DRIVE_API_BASE = "https://www.googleapis.com/drive/v3"
DRIVE_UPLOAD_BASE = "https://www.googleapis.com/upload/drive/v3"
RESUMABLE_CHUNK_SIZE = 5 * 1024 * 1024  # 5 MB（必須為 256 KB 的整數倍）


def _resolve_cred_path(env_var: str, fallback_rel: str) -> Path:
    raw = os.getenv(env_var, "").strip() or fallback_rel
    p = Path(raw)
    return p if p.is_absolute() else (BASE_DIR / p)


def get_gdrive_auth_status() -> Dict:
    """回傳目前偵測到的 Google Drive 憑證類型與就緒狀態（不洩漏金鑰內容）"""
    oauth_token_path = _resolve_cred_path("GDRIVE_OAUTH_TOKEN_FILE", "gdrive_token.json")
    if oauth_token_path.exists():
        return {
            "ready": True,
            "auth_mode": "oauth_user",
            "label": f"OAuth 個人帳號憑證 ({oauth_token_path.name})",
        }

    sa_path = _resolve_cred_path(
        "GDRIVE_CREDENTIALS_FILE",
        os.getenv("GOOGLE_CREDENTIALS_FILE", "google_credentials.json").strip() or "google_credentials.json",
    )
    if sa_path.exists():
        return {
            "ready": True,
            "auth_mode": "service_account",
            "label": f"Service Account ({sa_path.name}，建議搭配共用雲端硬碟)",
        }

    return {
        "ready": False,
        "auth_mode": "none",
        "label": "找不到憑證（請放置 google_credentials.json 或 gdrive_token.json）",
    }


def _get_access_token() -> Tuple[str, str]:
    """取得有效的 Google Drive OAuth2 Access Token，支援 OAuth 個人憑證與 Service Account 兩種模式"""
    oauth_token_path = _resolve_cred_path("GDRIVE_OAUTH_TOKEN_FILE", "gdrive_token.json")
    if oauth_token_path.exists():
        creds = OAuthUserCredentials.from_authorized_user_file(str(oauth_token_path), scopes=DRIVE_SCOPES)
        if not creds.valid:
            if creds.expired and creds.refresh_token:
                creds.refresh(GoogleAuthRequest())
                try:
                    oauth_token_path.write_text(creds.to_json(), encoding="utf-8")
                except Exception:
                    pass
            else:
                raise RuntimeError(f"OAuth 憑證已過期且無 refresh_token，請重新產生 {oauth_token_path.name}")
        return creds.token, "oauth_user"

    sa_path = _resolve_cred_path(
        "GDRIVE_CREDENTIALS_FILE",
        os.getenv("GOOGLE_CREDENTIALS_FILE", "google_credentials.json").strip() or "google_credentials.json",
    )
    if not sa_path.exists():
        raise FileNotFoundError(
            f"找不到 Google Drive 憑證檔案（已檢查 {oauth_token_path} 與 {sa_path}）"
        )

    creds = service_account.Credentials.from_service_account_file(str(sa_path), scopes=DRIVE_SCOPES)
    creds.refresh(GoogleAuthRequest())
    return creds.token, "service_account"


def _auth_headers(token: str, extra: Optional[Dict[str, str]] = None) -> Dict[str, str]:
    headers = {"Authorization": f"Bearer {token}"}
    if extra:
        headers.update(extra)
    return headers


def _escape_drive_query(val: str) -> str:
    return val.replace("\\", "\\\\").replace("'", "\\'")


def _find_or_create_folder(token: str, folder_name: str, parent_id: str) -> str:
    """在指定 Google Drive 父資料夾下查找或建立子資料夾（相容共用雲端硬碟 Shared Drives）"""
    safe_name = _escape_drive_query(folder_name)
    safe_parent = _escape_drive_query(parent_id)
    query = (
        f"name = '{safe_name}' and '{safe_parent}' in parents "
        f"and mimeType = 'application/vnd.google-apps.folder' and trashed = false"
    )
    resp = requests.get(
        f"{DRIVE_API_BASE}/files",
        headers=_auth_headers(token),
        params={
            "q": query,
            "fields": "files(id, name)",
            "pageSize": 1,
            "supportsAllDrives": "true",
            "includeItemsFromAllDrives": "true",
        },
        timeout=15,
    )
    resp.raise_for_status()
    files = resp.json().get("files", [])
    if files:
        return files[0]["id"]

    create_resp = requests.post(
        f"{DRIVE_API_BASE}/files",
        headers=_auth_headers(token, {"Content-Type": "application/json; charset=UTF-8"}),
        params={"supportsAllDrives": "true", "fields": "id"},
        json={
            "name": folder_name,
            "mimeType": "application/vnd.google-apps.folder",
            "parents": [parent_id],
        },
        timeout=15,
    )
    create_resp.raise_for_status()
    return create_resp.json()["id"]


def test_gdrive_connection(folder_id: Optional[str] = None) -> Tuple[bool, str]:
    """[20261216] 新增原因：提供網頁端測試 Google Drive 憑證與目標資料夾寫入權限"""
    settings = load_storage_settings()
    target_folder = (folder_id if folder_id is not None else settings.get("gdrive_folder_id", "")).strip()
    if not target_folder:
        return False, "請先填入 Google Drive 目標資料夾 ID（網址 folders/ 後面的字串）"

    try:
        token, auth_mode = _get_access_token()
        resp = requests.get(
            f"{DRIVE_API_BASE}/files/{target_folder}",
            headers=_auth_headers(token),
            params={
                "supportsAllDrives": "true",
                "fields": "id, name, mimeType, capabilities(canAddChildren)",
            },
            timeout=15,
        )
        if resp.status_code == 404:
            return False, "找不到該 Google Drive 資料夾（請確認資料夾 ID 正確，且已將該資料夾共用給服務帳號或登入帳號）"
        if resp.status_code == 403:
            return False, f"沒有權限存取該 Google Drive 資料夾：{resp.text[:200]}"
        resp.raise_for_status()
        info = resp.json()
        if info.get("mimeType") != "application/vnd.google-apps.folder":
            return False, f"指定的 ID 不是資料夾（類型：{info.get('mimeType')}）"
        can_add = info.get("capabilities", {}).get("canAddChildren", True)
        if not can_add:
            return False, f"資料夾「{info.get('name')}」僅具檢視權限，請調整為「編輯者」權限"
        mode_hint = "OAuth 個人帳號" if auth_mode == "oauth_user" else "Service Account"
        return True, f"Google Drive 連線成功（{mode_hint}｜資料夾：{info.get('name')}）"
    except Exception as e:
        return False, f"Google Drive 連線測試失敗：{e}"


def upload_audio_file(
    local_audio_path: Path,
    project_code: str,
    date_str: str,
    root_folder_id: str,
    session_id: str = "",
) -> Dict:
    """
    [20261216] 新增原因：採用 Google Drive v3 Resumable 分塊續傳上傳音檔，
    並寫入 appProperties 標記供後續 90 天定期清理精準識別，上傳後驗證檔案大小一致才算成功。
    [20261217] 修正原因：支援同日多場次 session_id 子資料夾歸檔，避免同日多場音檔混在一起
    """
    audio_path = Path(local_audio_path)
    if not audio_path.is_file():
        raise FileNotFoundError(f"找不到要上傳的本機音檔：{audio_path}")

    total_size = audio_path.stat().st_size
    if total_size <= 0:
        raise ValueError(f"音檔大小為 0 bytes，略過上傳：{audio_path.name}")

    token, _ = _get_access_token()
    project_folder_id = _find_or_create_folder(token, project_code, root_folder_id)
    date_folder_id = _find_or_create_folder(token, date_str, project_folder_id)
    target_parent_id = (
        _find_or_create_folder(token, session_id, date_folder_id)
        if session_id
        else date_folder_id
    )

    mime_type, _ = mimetypes.guess_type(audio_path.name)
    mime_type = mime_type or "application/octet-stream"

    app_props = {
        "flowmate_audio": "true",
        "project_code": project_code,
        "meeting_date": date_str,
    }
    if session_id:
        app_props["session_id"] = session_id

    metadata = {
        "name": audio_path.name,
        "parents": [target_parent_id],
        "appProperties": app_props,
    }

    init_resp = requests.post(
        f"{DRIVE_UPLOAD_BASE}/files",
        headers=_auth_headers(
            token,
            {
                "Content-Type": "application/json; charset=UTF-8",
                "X-Upload-Content-Type": mime_type,
                "X-Upload-Content-Length": str(total_size),
            },
        ),
        params={
            "uploadType": "resumable",
            "supportsAllDrives": "true",
            "fields": "id, name, size, webViewLink",
        },
        json=metadata,
        timeout=20,
    )
    if init_resp.status_code == 403 and "storageQuotaExceeded" in init_resp.text:
        raise RuntimeError(
            "Google Drive 回報 Service Account 無個人儲存配額（storageQuotaExceeded）。"
            "請改用 Google Workspace 共用雲端硬碟（Shared Drive），或改以個人帳號 OAuth 憑證 (gdrive_token.json) 上傳。"
        )
    init_resp.raise_for_status()

    upload_url = init_resp.headers.get("Location")
    if not upload_url:
        raise RuntimeError("Google Drive 未回傳 Resumable Upload Location")

    uploaded_meta = None
    with open(audio_path, "rb") as f:
        offset = 0
        while offset < total_size:
            chunk = f.read(RESUMABLE_CHUNK_SIZE)
            if not chunk:
                break
            chunk_end = offset + len(chunk) - 1
            content_range = f"bytes {offset}-{chunk_end}/{total_size}"

            last_err = None
            for attempt in range(1, 4):
                try:
                    put_resp = requests.put(
                        upload_url,
                        headers={
                            "Content-Type": mime_type,
                            "Content-Length": str(len(chunk)),
                            "Content-Range": content_range,
                        },
                        data=chunk,
                        timeout=120,
                    )
                    if put_resp.status_code in (200, 201):
                        uploaded_meta = put_resp.json()
                        last_err = None
                        break
                    if put_resp.status_code == 308:
                        last_err = None
                        break
                    if put_resp.status_code in (429, 500, 502, 503, 504):
                        last_err = RuntimeError(f"HTTP {put_resp.status_code}: {put_resp.text[:200]}")
                        time.sleep(2 * attempt)
                        continue
                    if put_resp.status_code == 403 and "storageQuotaExceeded" in put_resp.text:
                        raise RuntimeError(
                            "Google Drive 回報 Service Account 無儲存配額（storageQuotaExceeded），"
                            "請改用共用雲端硬碟（Shared Drive）或個人 OAuth 憑證 (gdrive_token.json)。"
                        )
                    put_resp.raise_for_status()
                except requests.RequestException as ex:
                    last_err = ex
                    time.sleep(2 * attempt)
            if last_err is not None:
                raise last_err
            offset += len(chunk)

    if not uploaded_meta or not uploaded_meta.get("id"):
        raise RuntimeError("Google Drive 分塊上傳結束，但未收到完整的檔案中繼資料")

    remote_size = int(uploaded_meta.get("size", -1))
    if remote_size != total_size:
        raise RuntimeError(f"Google Drive 檔案大小驗證不一致（本機 {total_size} bytes vs 雲端 {remote_size} bytes）")

    return {
        "file_id": uploaded_meta["id"],
        "name": uploaded_meta.get("name", audio_path.name),
        "size": remote_size,
        "web_view_link": uploaded_meta.get("webViewLink", ""),
    }


def offload_audio_to_gdrive(
    local_audio_path: Path,
    project_code: str,
    date_str: str,
    session_id: str = "",
) -> Dict:
    """
    [20261216] 新增原因：轉錄完成後將音檔自動上傳至 Google Drive，
    唯有在確認上傳成功且檔案大小一致後，才依設定安全刪除本機音檔，避免任何情況下遺失錄音。
    [20261217] 修正原因：支援同日多場次 session_id 子資料夾上傳
    """
    settings = load_storage_settings()
    if not settings.get("gdrive_enabled") or not settings.get("gdrive_folder_id"):
        return {
            "uploaded": False,
            "deleted_local": False,
            "skipped": True,
            "message": "未啟用 Google Drive 音檔上雲或未填寫目標資料夾 ID，保留本機音檔",
        }

    audio_path = Path(local_audio_path)
    try:
        info = upload_audio_file(
            local_audio_path=audio_path,
            project_code=project_code,
            date_str=date_str,
            root_folder_id=settings["gdrive_folder_id"],
            session_id=session_id,
        )
        deleted_local = False
        if settings.get("delete_local_audio_after_upload", True):
            try:
                audio_path.unlink()
                deleted_local = True
                # 若該日期暫存資料夾已空，一併清掉空資料夾
                try:
                    if audio_path.parent.exists() and not any(audio_path.parent.iterdir()):
                        audio_path.parent.rmdir()
                except Exception:
                    pass
            except Exception as del_err:
                print(f"⚠️ [Google Drive] 已上傳成功但刪除本機檔失敗：{del_err}")

        status_msg = (
            f"已上傳至 Google Drive（ID: {info['file_id']}）並刪除本機音檔"
            if deleted_local
            else f"已上傳至 Google Drive（ID: {info['file_id']}，保留本機檔）"
        )
        print(f"☁️ [Google Drive] {audio_path.name}：{status_msg}")
        return {
            "uploaded": True,
            "deleted_local": deleted_local,
            "skipped": False,
            "file_id": info["file_id"],
            "web_view_link": info.get("web_view_link", ""),
            "message": status_msg,
        }
    except Exception as e:
        err_msg = f"Google Drive 上傳失敗（已安全保留本機音檔）：{e}"
        print(f"⚠️ [Google Drive] {audio_path.name}：{err_msg}")
        return {
            "uploaded": False,
            "deleted_local": False,
            "skipped": False,
            "message": err_msg,
        }


def cleanup_expired_gdrive_audio(retention_days: Optional[int] = None, dry_run: bool = False) -> Dict:
    """
    [20261216] 新增原因：定期清理 Google Drive 上超過保留天數（預設 90 天）的 Flowmate 音檔，
    僅針對帶有 appProperties.flowmate_audio='true' 的音檔執行刪除，避免誤刪資料夾內其他人工檔案。
    """
    settings = load_storage_settings()
    days = retention_days if retention_days is not None else settings.get("gdrive_retention_days", 90)
    days = max(1, int(days))

    if not settings.get("gdrive_enabled") and retention_days is None:
        return {
            "skipped": True,
            "deleted_count": 0,
            "freed_bytes": 0,
            "retention_days": days,
            "message": "Google Drive 音檔上雲未啟用，略過定期清理",
            "errors": [],
        }

    cutoff_dt = datetime.datetime.now(datetime.timezone.utc) - datetime.timedelta(days=days)
    cutoff_iso = cutoff_dt.strftime("%Y-%m-%dT%H:%M:%SZ")

    token, _ = _get_access_token()
    query = (
        f"appProperties has {{ key='flowmate_audio' and value='true' }} "
        f"and mimeType != 'application/vnd.google-apps.folder' "
        f"and trashed = false and createdTime < '{cutoff_iso}'"
    )

    expired_files: List[Dict] = []
    page_token = None
    while True:
        params = {
            "q": query,
            "fields": "nextPageToken, files(id, name, size, createdTime)",
            "pageSize": 100,
            "supportsAllDrives": "true",
            "includeItemsFromAllDrives": "true",
        }
        if page_token:
            params["pageToken"] = page_token
        resp = requests.get(
            f"{DRIVE_API_BASE}/files",
            headers=_auth_headers(token),
            params=params,
            timeout=20,
        )
        resp.raise_for_status()
        data = resp.json()
        expired_files.extend(data.get("files", []))
        page_token = data.get("nextPageToken")
        if not page_token:
            break

    deleted_count = 0
    freed_bytes = 0
    errors: List[str] = []

    for item in expired_files:
        fid = item["id"]
        fname = item.get("name", fid)
        fsize = int(item.get("size") or 0)
        if dry_run:
            deleted_count += 1
            freed_bytes += fsize
            continue
        try:
            del_resp = requests.delete(
                f"{DRIVE_API_BASE}/files/{fid}",
                headers=_auth_headers(token),
                params={"supportsAllDrives": "true"},
                timeout=15,
            )
            if del_resp.status_code in (200, 204, 404):
                deleted_count += 1
                freed_bytes += fsize
            else:
                errors.append(f"{fname}: HTTP {del_resp.status_code}")
        except Exception as e:
            errors.append(f"{fname}: {e}")

    freed_mb = round(freed_bytes / (1024 * 1024), 2)
    action_txt = "（模擬試跑）預計清理" if dry_run else "已清理"
    msg = f"{action_txt} {deleted_count} 個超過 {days} 天之雲端音檔（釋放 {freed_mb} MB）"
    return {
        "skipped": False,
        "deleted_count": deleted_count,
        "freed_bytes": freed_bytes,
        "freed_mb": freed_mb,
        "retention_days": days,
        "cutoff": cutoff_iso,
        "message": msg,
        "errors": errors,
    }


def run_oauth_authorization(client_secret_file: Optional[str] = None) -> Path:
    """
    [20261217] 新增原因：為個人 Gmail Google Drive 使用者提供零額外套件的一鍵 OAuth2 (PKCE) 授權流程，
    執行後自動開啟瀏覽器登入 Google 同意授權，並將含 refresh_token 的憑證寫入 gdrive_token.json。
    """
    secret_path = (
        Path(client_secret_file)
        if client_secret_file
        else _resolve_cred_path("GDRIVE_CLIENT_SECRET_FILE", "gdrive_client_secret.json")
    )
    if not secret_path.is_absolute():
        secret_path = BASE_DIR / secret_path

    if not secret_path.exists():
        raise FileNotFoundError(
            f"找不到 OAuth 用戶端機密檔：{secret_path}\n"
            "請至 Google Cloud Console → 憑證 → 建立「OAuth 用戶端 ID（電腦版應用程式）」→ 下載 JSON 並存為 gdrive_client_secret.json"
        )

    raw_cfg = json.loads(secret_path.read_text(encoding="utf-8"))
    client_cfg = raw_cfg.get("installed") or raw_cfg.get("web")
    if not client_cfg or not client_cfg.get("client_id") or not client_cfg.get("client_secret"):
        raise ValueError("gdrive_client_secret.json 格式不正確，請確認下載的是「電腦版應用程式 (Desktop app)」OAuth 用戶端憑證")

    client_id = client_cfg["client_id"]
    client_secret = client_cfg["client_secret"]
    auth_uri = client_cfg.get("auth_uri", "https://accounts.google.com/o/oauth2/auth")
    token_uri = client_cfg.get("token_uri", "https://oauth2.googleapis.com/token")

    # PKCE 保護與防 CSRF state
    state = secrets.token_urlsafe(24)
    code_verifier = secrets.token_urlsafe(64)
    code_challenge = (
        base64.urlsafe_b64encode(hashlib.sha256(code_verifier.encode("ascii")).digest())
        .decode("ascii")
        .rstrip("=")
    )

    auth_result: Dict[str, Optional[str]] = {"code": None, "error": None}

    class _CallbackHandler(BaseHTTPRequestHandler):
        def do_GET(self):
            parsed = urlparse(self.path)
            if parsed.path != "/callback":
                self.send_response(404)
                self.end_headers()
                return
            qs = parse_qs(parsed.query)
            returned_state = (qs.get("state") or [""])[0]
            if returned_state != state:
                auth_result["error"] = "State 驗證失敗，請重新執行授權"
                html = "<h3>授權失敗：State 驗證不符，請關閉視窗並重試。</h3>"
            elif "error" in qs:
                auth_result["error"] = qs["error"][0]
                html = f"<h3>授權已取消或失敗：{auth_result['error']}</h3>"
            elif "code" in qs:
                auth_result["code"] = qs["code"][0]
                html = "<h2>✅ Google Drive 授權成功！</h2><p>您可以關閉此瀏覽器分頁，回到終端機查看結果。</p>"
            else:
                auth_result["error"] = "未收到授權碼"
                html = "<h3>未收到授權碼，請重試。</h3>"

            body = html.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def log_message(self, format, *args):
            return

    server = HTTPServer(("127.0.0.1", 0), _CallbackHandler)
    port = server.server_address[1]
    redirect_uri = f"http://127.0.0.1:{port}/callback"

    params = {
        "client_id": client_id,
        "redirect_uri": redirect_uri,
        "response_type": "code",
        "scope": " ".join(DRIVE_SCOPES),
        "access_type": "offline",
        "prompt": "consent",
        "state": state,
        "code_challenge": code_challenge,
        "code_challenge_method": "S256",
    }
    auth_url = f"{auth_uri}?{urlencode(params)}"

    print("\n🔐 即將開啟瀏覽器進行 Google Drive 個人帳號授權...")
    print(f"若瀏覽器未自動開啟，請手動複製以下網址貼到瀏覽器：\n{auth_url}\n")
    try:
        webbrowser.open(auth_url)
    except Exception:
        pass

    deadline = time.time() + 180
    while auth_result["code"] is None and auth_result["error"] is None:
        remaining = deadline - time.time()
        if remaining <= 0:
            auth_result["error"] = "等待瀏覽器授權逾時（180 秒），請重新執行"
            break
        server.timeout = remaining
        server.handle_request()
    server.server_close()

    if auth_result["error"]:
        raise RuntimeError(f"Google OAuth 授權失敗：{auth_result['error']}")

    token_resp = requests.post(
        token_uri,
        data={
            "client_id": client_id,
            "client_secret": client_secret,
            "code": auth_result["code"],
            "code_verifier": code_verifier,
            "grant_type": "authorization_code",
            "redirect_uri": redirect_uri,
        },
        timeout=20,
    )
    token_resp.raise_for_status()
    token_data = token_resp.json()

    if not token_data.get("refresh_token"):
        print("⚠️ 注意：Google 未回傳 refresh_token（可能先前已授權過）。若日後過期無法自動續期，請至 Google 帳號權限移除此應用後重新授權。")

    expires_in = int(token_data.get("expires_in", 3600))
    expiry_iso = (
        datetime.datetime.now(datetime.timezone.utc) + datetime.timedelta(seconds=expires_in)
    ).strftime("%Y-%m-%dT%H:%M:%SZ")

    output_token_path = _resolve_cred_path("GDRIVE_OAUTH_TOKEN_FILE", "gdrive_token.json")
    authorized_user_json = {
        "token": token_data.get("access_token", ""),
        "refresh_token": token_data.get("refresh_token", ""),
        "token_uri": token_uri,
        "client_id": client_id,
        "client_secret": client_secret,
        "scopes": DRIVE_SCOPES,
        "expiry": expiry_iso,
    }
    output_token_path.write_text(json.dumps(authorized_user_json, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"✅ 授權完成！憑證已儲存至：{output_token_path}")
    print("👉 現在可以執行 python src/gdrive_storage.py --test 或在網頁第 7 區按「測試 Google Drive 連線」驗證。")
    return output_token_path


if __name__ == "__main__":
    if "--auth" in sys.argv:
        # [20261217] 新增原因：支援個人 Gmail 一鍵執行瀏覽器授權並產生 gdrive_token.json
        secret_arg = None
        if "--secret" in sys.argv:
            idx = sys.argv.index("--secret")
            if idx + 1 < len(sys.argv):
                secret_arg = sys.argv[idx + 1]
        run_oauth_authorization(client_secret_file=secret_arg)
    elif "--test" in sys.argv:
        ok, message = test_gdrive_connection()
        print(("✅ " if ok else "❌ ") + message)
        sys.exit(0 if ok else 1)
    elif "--cleanup" in sys.argv:
        dry = "--dry-run" in sys.argv
        days_arg = None
        if "--days" in sys.argv:
            idx = sys.argv.index("--days")
            if idx + 1 < len(sys.argv):
                days_arg = int(sys.argv[idx + 1])
        res = cleanup_expired_gdrive_audio(retention_days=days_arg, dry_run=dry)
        print(res["message"])
        if res.get("errors"):
            print("錯誤清單：", res["errors"])
    else:
        print("用法：")
        print("  python src/gdrive_storage.py --auth                  # 個人 Gmail 瀏覽器登入授權並產生 gdrive_token.json")
        print("  python src/gdrive_storage.py --test                  # 測試 Google Drive 連線與寫入權限")
        print("  python src/gdrive_storage.py --cleanup [--dry-run]   # 清理超過保留天數的雲端音檔")
