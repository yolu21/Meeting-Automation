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
        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        }
        messages = [{"type": "text", "text": f"{title}\n{body}"}]

        # [20261216] 修正原因：拆開個人好友 ID (U 開頭走 multicast) 與群組/聊天室 ID (C/R 開頭逐筆走 push)，避免混填時只送到第一筆而靜默漏發其餘對象
        user_ids = [tid for tid in target_ids if tid.startswith("U")]
        other_ids = [tid for tid in target_ids if not tid.startswith("U")]

        # LINE multicast 單次上限 500 人，分批送出
        for i in range(0, len(user_ids), 500):
            batch = user_ids[i:i + 500]
            try:
                resp = requests.post(
                    "https://api.line.me/v2/bot/message/multicast",
                    headers=headers,
                    json={"to": batch, "messages": messages},
                    timeout=8,
                )
                if resp.status_code != 200:
                    print(f"[LINE Multicast 推播失敗] HTTP {resp.status_code}: {resp.text}")
            except Exception as e:
                print(f"[LINE Multicast 推播異常] {e}")

        for tid in other_ids:
            try:
                resp = requests.post(
                    "https://api.line.me/v2/bot/message/push",
                    headers=headers,
                    json={"to": tid, "messages": messages},
                    timeout=8,
                )
                if resp.status_code != 200:
                    print(f"[LINE Push 推播失敗 ({tid})] HTTP {resp.status_code}: {resp.text}")
            except Exception as e:
                print(f"[LINE Push 推播異常 ({tid})] {e}")