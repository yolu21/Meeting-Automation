import os
import socket
import requests
from dotenv import load_dotenv
from plyer import notification

load_dotenv()


def get_local_web_url() -> str:
    """自動取得目前主機的內網網頁工作台網址"""
    custom_url = os.getenv("WEB_BASE_URL", "").strip()
    if custom_url:
        return custom_url
    hostname = socket.gethostname()
    return f"http://{hostname}:8000"


def notify_pipeline_result(
    project_code: str,
    date_str: str,
    task_count: int = 0,
    sa_generated: bool = False,
    success: bool = True,
    error_msg: str = "",
):
    """在會議紀錄與 SA 流水線完成（或失敗）時，發送 Windows 桌面通知與 LINE 單向推播"""
    web_url = get_local_web_url()

    if success:
        title = f"✅ [{project_code}] 會議文件已產出"
        sa_text = "｜含 SA 規格書" if sa_generated else ""
        body = (
            f"會議日期：{date_str}{sa_text}\n"
            f"工程師待辦：新增 {task_count} 筆\n"
            f"下載工作台：{web_url}"
        )
    else:
        title = f"❌ [{project_code}] 會議處理失敗"
        body = f"會議日期：{date_str}\n錯誤原因：{error_msg[:120]}"

    # 1. Windows 桌面通知 + 提示音
    try:
        import winsound
        winsound.MessageBeep(winsound.MB_ICONASTERISK if success else winsound.MB_ICONHAND)
    except Exception:
        pass

    try:
        notification.notify(
            title=title,
            message=body,
            app_name="BPM 會議自動化工作台",
            timeout=10,
        )
    except Exception as e:
        print(f"[桌面通知異常] {e}")

    # 2. LINE Messaging API 單向推播（支援單一或逗號分隔的多位好友 User ID）
    token = os.getenv("LINE_CHANNEL_ACCESS_TOKEN", "").strip()
    raw_targets = os.getenv("LINE_TARGET_ID", "").strip()
    target_ids = [t.strip() for t in raw_targets.split(",") if t.strip()]

    if token and target_ids:
        try:
            # 全部都是 U 開頭的個人好友 ID 時，使用 multicast 一次群發給指定同事（省額度又快速）
            if all(tid.startswith("U") for tid in target_ids):
                url = "https://api.line.me/v2/bot/message/multicast"
                payload = {
                    "to": target_ids,
                    "messages": [{"type": "text", "text": f"{title}\n{body}"}],
                }
            else:
                url = "https://api.line.me/v2/bot/message/push"
                payload = {
                    "to": target_ids[0],
                    "messages": [{"type": "text", "text": f"{title}\n{body}"}],
                }

            resp = requests.post(
                url,
                headers={
                    "Authorization": f"Bearer {token}",
                    "Content-Type": "application/json",
                },
                json=payload,
                timeout=8,
            )
            if resp.status_code != 200:
                print(f"[LINE 推播失敗] HTTP {resp.status_code}: {resp.text}")
        except Exception as e:
            print(f"[LINE 推播異常] {e}")