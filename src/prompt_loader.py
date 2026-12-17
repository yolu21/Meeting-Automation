import os
from pathlib import Path
from typing import Dict, Optional

BASE_DIR = Path(__file__).resolve().parent.parent


def get_prompts_dir() -> Path:
    """取得外部 Prompt 檔案資料夾路徑（支援以環境變數 PROMPTS_DIR 覆寫，預設為專案根目錄 prompts/）"""
    custom = os.getenv("PROMPTS_DIR", "").strip()
    if custom:
        p = Path(custom)
        return p if p.is_absolute() else (BASE_DIR / p)
    return BASE_DIR / "prompts"


def load_prompt(filename: str, fallback: str = "") -> str:
    """動態讀取外部 Prompt 檔案（UTF-8 / UTF-8 BOM 皆相容；修改存檔後免重啟即時生效）"""
    path = get_prompts_dir() / filename
    if path.exists() and path.is_file():
        try:
            content = path.read_text(encoding="utf-8-sig").strip()
            if content:
                return content
        except Exception as e:
            print(f"   ⚠️ [Prompt 載入警告] 無法讀取 {path}（{e}），改用內建預設 Prompt。")
    else:
        print(f"   ⚠️ [Prompt 載入警告] 找不到外部 Prompt 檔案 {path}，改用內建預設 Prompt。")
    return (fallback or "").strip()


def render_prompt(
    filename: str,
    variables: Optional[Dict[str, object]] = None,
    fallback: str = "",
) -> str:
    """讀取外部 Prompt 並以精確字面替換 {{key}} 佔位符（不使用 str.format，避免單大括號 JSON/程式碼誤報 KeyError）"""
    template = load_prompt(filename, fallback=fallback)
    if not variables:
        return template

    rendered = template
    for key, val in variables.items():
        placeholder = "{{" + str(key) + "}}"
        rendered = rendered.replace(placeholder, "" if val is None else str(val))
    return rendered
