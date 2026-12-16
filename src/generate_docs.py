import os
import re
import json
import sys
import time
import datetime
from pathlib import Path
from typing import List, Optional
from pydantic import BaseModel, Field
from dotenv import load_dotenv
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
import gspread
from google.oauth2.service_account import Credentials
from llm_provider import generate_structured_unified
# [20261216] 新增原因：改由 storage_config 動態取得文件根目錄，支援即時切換 NAS (\\IP\資料夾) 或本機路徑
from storage_config import (
    BASE_DIR,
    get_transcripts_dir,
    get_notes_dir,
    get_outputs_dir,
    normalize_session_id,
    resolve_session_dir,
)


load_dotenv()

CREDENTIALS_FILE = os.getenv("GOOGLE_CREDENTIALS_FILE", "google_credentials.json").strip()
GOOGLE_SHEET_ID = os.getenv("GOOGLE_SHEET_ID", "").strip()
DEFAULT_SHEET_TAB = os.getenv("GOOGLE_SHEET_TAB_NAME", "Tasks").strip()

PROJECTS_CONFIG_PATH = BASE_DIR / "config" / "projects.json"
TRANSCRIPT_BASE = None
NOTES_BASE = None
OUTPUT_BASE = None
FALLBACK_MEETING_TEMPLATE = BASE_DIR / "templates" / "gen_meeting_template.docx"
# [20261216] 修正原因：補上開箱範例範本作為最後備援，避免新環境缺少 gen_meeting_template.docx 直接拋出 FileNotFoundError
EXAMPLE_MEETING_TEMPLATE = BASE_DIR / "templates" / "meeting_template_example.docx"


# ================= 1. 定義結構化輸出資料模型 =================
class SubSection(BaseModel):
    sub_title: str = Field(description="次標題名稱（不含編號，程式會自動加上 (一)、(二)）")
    items: List[str] = Field(description="具體討論重點與決議事項（不含編號，程式會自動加上 1. 2.）")


class MainSection(BaseModel):
    main_title: str = Field(description="大主題名稱（不含編號，程式會自動加上 一、二、三）")
    sub_sections: List[SubSection]


class EngineerTask(BaseModel):
    module_tag: str = Field(description="系統模組或類型標籤，如 DB變更、後端API、BPM流程、前端介面")
    title: str = Field(description="動詞開頭的明確任務標題")
    assignee: str = Field(description="負責工程師姓名，未提及則填 '待指派'")
    priority: str = Field(description="High | Medium | Low")
    due_date: Optional[str] = Field(description="YYYY-MM-DD 格式，未提及填 null")
    technical_details: str = Field(description="具體技術修改細節與受影響的程式/資料表")
    acceptance_criteria: str = Field(description="明確的完成定義與驗收條件")


class MeetingOutput(BaseModel):
    meeting_subject: str = Field(description="會議主旨")
    meeting_datetime: str = Field(description="會議日期與時間，格式如 2026/12/15 14:00 - 15:30")
    location: str = Field(description="會議地點或線上會議室名稱，未提及則填 '線上會議 / 待確認'")
    attendees: List[str] = Field(description="出席人員名單")
    chairperson: str = Field(description="會議主席姓名（若未提及請填 '待確認'）")
    recorder: str = Field(description="會議記錄人姓名（若未提及請填 '待確認'）")
    sections: List[MainSection] = Field(description="會議內容核心章節（大主題 一、二、三 與次標題 (一)、(二)）")
    pending_items: List[str] = Field(description="會後仍待確認、待客戶回覆或下次追蹤的事項清單（不含編號）")
    next_meeting_time: str = Field(description="下次會議預計日期與時間，未提及則填 '待定'")
    engineer_tasks: List[EngineerTask] = Field(description="萃取出給工程師執行的具體研發待辦事項")

class ChunkDigest(BaseModel):
    period_topic: str = Field(description="本時段討論的核心主題")
    key_decisions: List[str] = Field(description="具體討論重點、技術限制與決議事項")
    tasks: List[EngineerTask] = Field(description="本時段提及的工程師待辦事項")


# ================= 2. 專案設定與檔案讀取 =================
CN_DIGITS = ["", "一", "二", "三", "四", "五", "六", "七", "八", "九"]


def int_to_chinese(num: int) -> str:
    """將阿拉伯數字轉為中文數字（支援 1~99）"""
    if num <= 0:
        return str(num)
    if num < 10:
        return CN_DIGITS[num]
    if num == 10:
        return "十"
    if num < 20:
        return f"十{CN_DIGITS[num % 10]}"
    tens, ones = divmod(num, 10)
    return f"{CN_DIGITS[tens]}十{CN_DIGITS[ones]}"


def get_project_config(project_code: str) -> dict:
    """讀取指定專案的設定，若未定義則回傳 DEFAULT 設定"""
    all_configs = {}
    if PROJECTS_CONFIG_PATH.exists():
        all_configs = json.loads(PROJECTS_CONFIG_PATH.read_text(encoding="utf-8"))

    default_cfg = all_configs.get("DEFAULT", {
        "project_name": "一般專案",
        "meeting_template": str(FALLBACK_MEETING_TEMPLATE),
        "sa_template": None,
        "sheet_tab": DEFAULT_SHEET_TAB,
        "custom_prompt": "請整理為一般技術會議紀錄。"
    })
    return all_configs.get(project_code, default_cfg)


def collect_project_daily_inputs(project_code: str, date_str: str, session_id: str = ""):
    """讀取指定專案、日期與場次 (session_id) 的逐字稿分段與手打筆記
    [20261217] 修正原因：新增 session_id 隔離同日多場會議的逐字稿與筆記（session_id 為空時相容舊版根目錄）
    """
    # [20261216] 修正原因：動態取得儲存根目錄（支援 NAS 路徑即時切換，並保留測試時覆寫模組常數的相容性）
    transcript_root = TRANSCRIPT_BASE or get_transcripts_dir()
    notes_root = NOTES_BASE or get_notes_dir()
    transcript_dir = resolve_session_dir(transcript_root, project_code, date_str, session_id)
    notes_dir = resolve_session_dir(notes_root, project_code, date_str, session_id)

    transcripts = []
    if transcript_dir.exists():
        for txt_file in sorted(transcript_dir.glob("*.txt")):
            transcripts.append(f"--- 逐字稿分段：{txt_file.name} ---\n{txt_file.read_text(encoding='utf-8')}")

    notes = []
    if notes_dir.exists():
        for note_file in sorted(notes_dir.glob("*.txt")):
            notes.append(f"--- 手打筆記：{note_file.name} ---\n{note_file.read_text(encoding='utf-8')}")

    return "\n\n".join(transcripts), "\n\n".join(notes)


# ================= 3. 呼叫 llm_provider 進行結構化融合 =================
def summarize_long_transcript_in_chunks(project_cfg: dict, transcript_text: str, chunk_char_limit: int = 12000,model_spec: str = None,) -> str:
    """當逐字稿超過 12,000 字時，先分塊提煉重點"""
    if len(transcript_text) <= chunk_char_limit:
        return transcript_text

    print(f"   📚 偵測到長會議逐字稿（共 {len(transcript_text)} 字），啟動分段高密度提煉模式...")
    lines = transcript_text.splitlines()
    chunks = []
    current_chunk = []
    current_len = 0

    for line in lines:
        current_chunk.append(line)
        current_len += len(line) + 1
        if current_len >= chunk_char_limit:
            chunks.append("\n".join(current_chunk))
            current_chunk = []
            current_len = 0
    if current_chunk:
        chunks.append("\n".join(current_chunk))

    custom_instruction = project_cfg.get("custom_prompt", "")
    provider = project_cfg.get("llm_provider")
    digests = []

    for idx, chunk_text in enumerate(chunks, start=1):
        print(f"   ⏳ 正在提煉第 {idx}/{len(chunks)} 階段逐字稿重點...")
        prompt = f"""
請從以下會議逐字稿片段中，完整保留所有技術決議、資料表/程式名稱、例外邏輯與工程師待辦事項，切勿遺漏任何細節。

### 專案規範：
{custom_instruction}

【逐字稿片段】：
{chunk_text}
"""
        digest = generate_structured_unified(
            prompt=prompt,
            response_schema=ChunkDigest,
            temperature=0.1,
            provider=provider,
            model_spec=model_spec
        )
        digests.append(
            f"【階段 {idx}：{digest.period_topic}】\n"
            + json.dumps(digest.model_dump(), ensure_ascii=False, indent=2)
        )
        time.sleep(3)

    return "\n\n".join(digests)


def analyze_meeting_content(project_cfg: dict, transcript_text: str, notes_text: str, model_spec: str = None) -> MeetingOutput:
    custom_instruction = project_cfg.get("custom_prompt", "")
    project_name = project_cfg.get("project_name", "專案會議")
    provider = project_cfg.get("llm_provider")

    processed_transcript = summarize_long_transcript_in_chunks(project_cfg, transcript_text, model_spec=model_spec)

    prompt = f"""
你是一位資深的企業軟體系統分析師（SA）與技術專案經理。目前正在處理【{project_name}】的會議紀錄。
請根據以下【手打會議筆記】與【語音逐字稿重點】，整合出一份專業、精準的「會議紀錄」與「工程師執行待辦清單」。

### 專案專屬規範：
{custom_instruction}

### 融合原則：
1. **手打筆記為骨幹：** 若手打筆記中有明確記錄的決議、欄位名稱或結論，必須優先採用並保留原意。
2. **逐字稿補完細節：** 從逐字稿中提取手打筆記未寫全的「技術限制、例外條件、討論脈絡與負責人」。
3. **保留專業術語：** 資料庫 Table 名稱、預存程序（Stored Procedure）、BPM 流程節點與程式參數請保留完整原文。

【手打會議筆記】：
{notes_text if notes_text else "（本次無提供手打筆記，請完全依據逐字稿整理）"}

【完整語音逐字稿 / 階段提煉重點】：
{processed_transcript}
"""
    print(f"⏳ 正在融合【{project_name}】逐字稿與筆記並萃取結構化資料...")
    return generate_structured_unified(
        prompt=prompt,
        response_schema=MeetingOutput,
        temperature=0.2,
        provider=provider,
        model_spec=model_spec
    )


# ================= 4. 套用專案專屬 Word 表格範本 =================
def set_run_font(run, font_name="標楷體", size_pt=11, bold=False):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold


def replace_cell_placeholders(cell, replacements: dict):
    """替換儲存格內的佔位符，並保留原本段落的對齊方式"""
    for p in cell.paragraphs:
        original_text = p.text
        new_text = original_text
        for key, val in replacements.items():
            if key in new_text:
                new_text = new_text.replace(key, val)
        if new_text != original_text:
            original_alignment = p.alignment
            p.text = ""
            run = p.add_run(new_text)
            set_run_font(run, size_pt=11)
            p.alignment = original_alignment

def _insert_paragraph_after(
    anchor_elm,
    doc: Document,
    text: str,
    left_indent_pt: int = 0,
    bold: bool = False,
    size_pt: int = 11,
    style=None,
):
    # [20261217] 修正原因：支援指定段落 style（如範本的 Heading 1），讓大標自動套用 Word 階層編號與樣式
    p = doc.add_paragraph(style=style) if style is not None else doc.add_paragraph()
    if style is None:
        if left_indent_pt > 0:
            p.paragraph_format.left_indent = Pt(left_indent_pt)
        p.paragraph_format.space_before = Pt(3 if bold else 1)
        p.paragraph_format.space_after = Pt(2)
    run = p.add_run(text)
    set_run_font(run, size_pt=size_pt, bold=bold)
    anchor_elm.addnext(p._p)
    return p._p


def _has_auto_numbering(paragraph) -> bool:
    """[20261217] 新增原因：檢查範本段落或其套用的 Style（如 Heading 1）是否已啟用 Word 自動編號 (w:numPr)"""
    if paragraph is None:
        return False
    pPr = paragraph._p.pPr
    if pPr is not None and pPr.find(qn("w:numPr")) is not None:
        return True
    style = getattr(paragraph, "style", None)
    visited = set()
    while style is not None and style.style_id not in visited:
        visited.add(style.style_id)
        s_pPr = style.element.find(qn("w:pPr"))
        if s_pPr is not None and s_pPr.find(qn("w:numPr")) is not None:
            return True
        style = getattr(style, "base_style", None)
    return False


def _strip_leading_cn_heading_num(title: str) -> str:
    """[20261217] 新增原因：防呆移除 AI 可能重複帶出的中文大標編號（如 '一、'），避免與自動編號疊加"""
    return re.sub(r"^[一二三四五六七八九十百]+[、.．]\s*", "", (title or "").strip())


def export_meeting_from_template(
    project_code: str,
    project_cfg: dict,
    data: MeetingOutput,
    date_str: str,
    session_id: str = "",
) -> Path:
    configured_tpl = Path(project_cfg.get("meeting_template", str(FALLBACK_MEETING_TEMPLATE)))
    if not configured_tpl.is_absolute():
        configured_tpl = BASE_DIR / configured_tpl
    if configured_tpl.exists():
        template_to_use = configured_tpl
    elif FALLBACK_MEETING_TEMPLATE.exists():
        template_to_use = FALLBACK_MEETING_TEMPLATE
    else:
        # [20261216] 修正原因：前兩者皆不存在時，自動退回 repo 內附的 meeting_template_example.docx
        template_to_use = EXAMPLE_MEETING_TEMPLATE

    if not template_to_use.exists():
        raise FileNotFoundError(
            f"找不到任何可用的會議紀錄範本（已檢查 {configured_tpl}、{FALLBACK_MEETING_TEMPLATE} 與 {EXAMPLE_MEETING_TEMPLATE}）"
        )

    print(f"   📄 套用範本：{template_to_use}")
    # [20261216] 修正原因：動態取得輸出目錄，使會議紀錄可直接寫入 NAS 路徑
    # [20261217] 修正原因：改依 session_id 分層儲存並於檔名帶入場次識別，避免同日多場會議紀錄互相覆蓋刪除
    clean_session = normalize_session_id(session_id)
    out_dir = resolve_session_dir(OUTPUT_BASE or get_outputs_dir(), project_code, date_str, clean_session)
    out_dir.mkdir(parents=True, exist_ok=True)

    safe_title = "".join([c for c in data.meeting_subject if c.isalnum() or c in (' ', '_', '-')]).strip() or "會議紀錄"
    file_prefix = f"{date_str}_{clean_session}" if clean_session else date_str
    out_path = out_dir / f"{file_prefix}_{safe_title}_會議紀錄.docx"

    # 僅清理「同一場次資料夾」底下重跑產生的舊版會議紀錄，不影響同日其他場次
    for old_doc in out_dir.glob(f"{file_prefix}_*_會議紀錄.docx"):
        if old_doc != out_path:
            try:
                old_doc.unlink()
            except Exception:
                pass

    doc = Document(template_to_use)

    replacements = {
        "{{MEETING_SUBJECT}}": data.meeting_subject,
        "{{MEETING_DATETIME}}": data.meeting_datetime,
        "{{LOCATION}}": data.location,
        "{{ATTENDEES}}": "、".join(data.attendees) if data.attendees else "",
        "{{CHAIRPERSON}}": data.chairperson,
        "{{RECORDER}}": data.recorder,
        "{{NEXT_MEETING}}": data.next_meeting_time,
    }

    # 檢查範本是否為「佔位符模式」或「範例樣板模式 (gen_meeting_template.docx)」
    full_doc_text = "\n".join([p.text for p in doc.paragraphs] + [c.text for t in doc.tables for r in t.rows for c in r.cells])
    has_placeholders = ("{{" in full_doc_text and "}}" in full_doc_text)

    if not has_placeholders:
        # ===== 模式 A：直接適配目前無佔位符的 gen_meeting_template.docx / meeting_template_example.docx =====
        attendees_str = "、".join(data.attendees) if data.attendees else "待確認"
        paragraphs = list(doc.paragraphs)

        summary_anchor_p = None
        pending_anchor_p = None
        next_meeting_p = None

        for p in paragraphs:
            txt = p.text.strip()
            if txt.startswith("會議主旨："):
                p.text = ""
                set_run_font(p.add_run(f"會議主旨：{data.meeting_subject}"), size_pt=12, bold=True)
            elif txt.startswith("日期時間："):
                p.text = ""
                set_run_font(p.add_run(f"日期時間：{data.meeting_datetime}"), size_pt=11)
            elif txt.startswith("地點："):
                p.text = ""
                set_run_font(p.add_run(f"地點：{data.location}"), size_pt=11)
            elif txt.startswith("出席人員："):
                p.text = ""
                set_run_font(p.add_run(f"出席人員：{attendees_str}"), size_pt=11)
            elif txt.startswith("主席："):
                p.text = ""
                set_run_font(p.add_run(f"主席：{data.chairperson}"), size_pt=11)
            elif txt.startswith("記錄："):
                p.text = ""
                set_run_font(p.add_run(f"記錄：{data.recorder}"), size_pt=11)
            elif txt.startswith("時間："):
                p.text = ""
                set_run_font(p.add_run(f"時間：{data.next_meeting_time}"), size_pt=11)
            elif "會議記錄摘要" in txt or "會議紀錄摘要" in txt:
                # [20261217] 修正原因：記錄「會議記錄摘要」範例大標位置與樣式，後續直接以各討論大主題取代並移除此範例標題，避免出現兩個「一、」
                summary_anchor_p = p
            elif "後續待確認事項" in txt:
                p.text = ""
                set_run_font(p.add_run("後續待確認事項"), size_pt=12, bold=True)
                pending_anchor_p = p
            elif "下次會議" in txt:
                p.text = ""
                set_run_font(p.add_run("下次會議"), size_pt=12, bold=True)
                next_meeting_p = p
            elif txt in ("標題2", "內文(編號)", "待確認事項"):
                # 移除範本原本的範例佔位段落
                p._p.getparent().remove(p._p)

        # [20261217] 修正原因：直接用討論大主題取代「會議記錄摘要」佔位大標，套用範本 Heading 1 自動編號，
        # 讓第一個討論主題即為「一、」、接續為「二、...」、「後續待確認事項」為倒數第二、「下次會議」為最後一個大標
        if summary_anchor_p is not None:
            heading_style = summary_anchor_p.style
            uses_auto_num = _has_auto_numbering(summary_anchor_p)
            curr = summary_anchor_p._p

            for m_idx, sec in enumerate(data.sections, start=1):
                clean_main_title = _strip_leading_cn_heading_num(sec.main_title)
                if uses_auto_num:
                    heading_text = clean_main_title
                    curr = _insert_paragraph_after(
                        curr, doc, heading_text, bold=True, size_pt=12, style=heading_style
                    )
                else:
                    main_cn = int_to_chinese(m_idx)
                    curr = _insert_paragraph_after(
                        curr, doc, f"{main_cn}、{clean_main_title}", left_indent_pt=0, bold=True, size_pt=12
                    )

                for s_idx, sub in enumerate(sec.sub_sections, start=1):
                    sub_cn = int_to_chinese(s_idx)
                    curr = _insert_paragraph_after(curr, doc, f"({sub_cn}) {sub.sub_title}", left_indent_pt=12, bold=True, size_pt=11)
                    for i_idx, item_text in enumerate(sub.items, start=1):
                        curr = _insert_paragraph_after(curr, doc, f"{i_idx}. {item_text}", left_indent_pt=24, bold=False, size_pt=11)

            # 移除原本不需要的「會議記錄摘要」佔位大標段落
            summary_anchor_p._p.getparent().remove(summary_anchor_p._p)

            # 若自訂範本未使用 Word 自動編號，則手動替「後續待確認事項」與「下次會議」接續補上中文大標編號
            if not uses_auto_num:
                next_idx = len(data.sections) + 1
                if pending_anchor_p is not None:
                    pending_anchor_p.text = ""
                    set_run_font(
                        pending_anchor_p.add_run(f"{int_to_chinese(next_idx)}、後續待確認事項"),
                        size_pt=12,
                        bold=True,
                    )
                    next_idx += 1
                if next_meeting_p is not None:
                    next_meeting_p.text = ""
                    set_run_font(
                        next_meeting_p.add_run(f"{int_to_chinese(next_idx)}、下次會議"),
                        size_pt=12,
                        bold=True,
                    )

        # 插入後續待確認事項
        if pending_anchor_p is not None:
            curr = pending_anchor_p._p
            pendings = data.pending_items if data.pending_items else ["無額外待確認事項。"]
            for idx, item_txt in enumerate(pendings, start=1):
                curr = _insert_paragraph_after(curr, doc, f"{idx}. {item_txt}", left_indent_pt=12, bold=False, size_pt=11)

    else:
        # ===== 模式 B：專案專屬表格/段落佔位符模式 =====
        for p in list(doc.paragraphs):
            if "{{大主題名稱}}" in p.text:
                p.text = ""
                curr = p._p
                for m_idx, sec in enumerate(data.sections, start=1):
                    main_cn = int_to_chinese(m_idx)
                    curr = _insert_paragraph_after(curr, doc, f"{main_cn}、{sec.main_title}", left_indent_pt=0, bold=True, size_pt=11)
                    for s_idx, sub in enumerate(sec.sub_sections, start=1):
                        sub_cn = int_to_chinese(s_idx)
                        curr = _insert_paragraph_after(curr, doc, f"({sub_cn}) {sub.sub_title}", left_indent_pt=12, bold=True, size_pt=11)
                        for i_idx, item_text in enumerate(sub.items, start=1):
                            curr = _insert_paragraph_after(curr, doc, f"{i_idx}. {item_text}", left_indent_pt=24, bold=False, size_pt=11)
            else:
                orig = p.text
                new_t = orig
                for k, v in replacements.items():
                    if k in new_t:
                        new_t = new_t.replace(k, v)
                if new_t != orig:
                    p.text = ""
                    set_run_font(p.add_run(new_t), size_pt=11)

        visited_cells = set()
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    if cell._tc in visited_cells:
                        continue
                    visited_cells.add(cell._tc)

                    if "{{大主題名稱}}" in cell.text:
                        cell.text = ""
                        first_paragraph = True
                        for m_idx, sec in enumerate(data.sections, start=1):
                            main_cn = int_to_chinese(m_idx)
                            p_main = cell.paragraphs[0] if first_paragraph else cell.add_paragraph()
                            first_paragraph = False
                            p_main.paragraph_format.space_before = Pt(6)
                            p_main.paragraph_format.space_after = Pt(2)
                            set_run_font(p_main.add_run(f"{main_cn}、{sec.main_title}"), size_pt=11, bold=True)

                            for s_idx, sub in enumerate(sec.sub_sections, start=1):
                                sub_cn = int_to_chinese(s_idx)
                                p_sub = cell.add_paragraph()
                                p_sub.paragraph_format.left_indent = Pt(12)
                                p_sub.paragraph_format.space_after = Pt(2)
                                set_run_font(p_sub.add_run(f"({sub_cn}) {sub.sub_title}"), size_pt=11, bold=True)

                                for i_idx, item_text in enumerate(sub.items, start=1):
                                    p_item = cell.add_paragraph()
                                    p_item.paragraph_format.left_indent = Pt(24)
                                    p_item.paragraph_format.space_after = Pt(2)
                                    set_run_font(p_item.add_run(f"{i_idx}. {item_text}"), size_pt=11, bold=False)
                    else:
                        replace_cell_placeholders(cell, replacements)

    doc.save(out_path)
    print(f"✅ [會議紀錄完成] {out_path}")
    return out_path
    
# ================= 5. 寫入對應專案的 Google Sheets 分頁（含防重複檢查） =================
def push_tasks_to_google_sheets(project_cfg: dict, data: MeetingOutput):
    if not GOOGLE_SHEET_ID:
        print("   [略過 Google Sheets] 尚未在 .env 設定 GOOGLE_SHEET_ID")
        return

    cred_path = Path(CREDENTIALS_FILE) if Path(CREDENTIALS_FILE).is_absolute() else BASE_DIR / CREDENTIALS_FILE
    if not cred_path.exists():
        print(f"   ❌ [Google Sheets 錯誤] 找不到憑證檔案：{cred_path}")
        return

    if not data.engineer_tasks:
        print("   [略過 Google Sheets] 本次會議沒有萃取出工程師待辦事項。")
        return

    target_tab = project_cfg.get("sheet_tab", DEFAULT_SHEET_TAB)
    print(f"⏳ 正在檢查並寫入工程師待辦至 Google Sheets 分頁「{target_tab}」...")

    try:
        scopes = ["https://www.googleapis.com/auth/spreadsheets"]
        creds = Credentials.from_service_account_file(str(cred_path), scopes=scopes)
        gc = gspread.authorize(creds)

        spreadsheet = gc.open_by_key(GOOGLE_SHEET_ID)
        try:
            worksheet = spreadsheet.worksheet(target_tab)
        except gspread.WorksheetNotFound:
            worksheet = spreadsheet.add_worksheet(title=target_tab, rows=1000, cols=15)

        # 讀取現有所有列，並過濾掉尾端全空的殘留空白列，確保緊接在最後一筆資料下方
        existing_records = worksheet.get_all_values()
        while existing_records and not any(cell.strip() for cell in existing_records[-1]):
            existing_records.pop()

        if not existing_records:
            headers = [
                "建立日期", "會議主旨", "模組/類型", "任務標題", "負責工程師",
                "優先級", "預計完成日", "技術執行細節", "驗收標準", "目前狀態", "備註"
            ]
            worksheet.update(range_name="A1:K1", values=[headers], value_input_option="USER_ENTERED")
            existing_records = [headers]
            existing_keys = set()
        else:
            existing_keys = {(row[1], row[3]) for row in existing_records[1:] if len(row) >= 4}

        rows_to_append = []
        skipped_count = 0
        for task in data.engineer_tasks:
            if (data.meeting_subject, task.title) in existing_keys:
                skipped_count += 1
                continue
            rows_to_append.append([
                data.meeting_datetime,
                data.meeting_subject,
                task.module_tag,
                task.title,
                task.assignee,
                task.priority,
                task.due_date or "",
                task.technical_details,
                task.acceptance_criteria,
                "待確認",
                ""
            ])

        if rows_to_append:
            start_row = len(existing_records) + 1
            end_row = start_row + len(rows_to_append) - 1
            target_range = f"A{start_row}:K{end_row}"

            # 1. 緊接在最後一筆資料正下方寫入新列
            worksheet.update(range_name=target_range, values=rows_to_append, value_input_option="USER_ENTERED")

            # 2. 將本次新增的列範圍標註為黃色底色
            worksheet.format(
                target_range,
                {
                    "backgroundColor": {
                        "red": 1.0,
                        "green": 0.96,
                        "blue": 0.6
                    }
                }
            )
            print(f"✅ [Google Sheets 寫入完成] 已於第 {start_row}~{end_row} 列新增 {len(rows_to_append)} 筆待辦並標註黃色（略過 {skipped_count} 筆已存在項目）！")
        else:
            print(f"ℹ️ [Google Sheets] 所有 {skipped_count} 筆待辦皆已存在於「{target_tab}」，未重複新增。")

    except Exception as e:
        print(f"❌ [Google Sheets 寫入異常] {e}")

# ================= 6. 主程式：自動巡檢當日所有專案資料夾 =================
def run_daily_generation(target_date: str):
    print(f"=== 開始處理 {target_date} 所有專案會議紀錄 ===")
    transcript_root = TRANSCRIPT_BASE or get_transcripts_dir()
    if not transcript_root.exists():
        print(f"找不到 transcripts 資料夾：{transcript_root}")
        return

    found_any = False
    for project_dir in sorted(transcript_root.iterdir()):
        if not project_dir.is_dir():
            continue

        project_code = project_dir.name
        daily_dir = project_dir / target_date
        if not daily_dir.exists():
            continue

        # [20261217] 修正原因：巡檢舊版根目錄逐字稿與當日所有場次子資料夾，確保每場會議各別產出一份獨立會議紀錄
        session_ids = []
        if any(daily_dir.glob("*.txt")):
            session_ids.append("")
        for sub_dir in sorted(daily_dir.iterdir()):
            if sub_dir.is_dir() and not sub_dir.name.startswith(".") and any(sub_dir.glob("*.txt")):
                session_ids.append(sub_dir.name)

        project_cfg = get_project_config(project_code)
        for sid in session_ids:
            transcript_text, notes_text = collect_project_daily_inputs(project_code, target_date, session_id=sid)
            if not transcript_text:
                continue

            found_any = True
            label = f"{project_code} / {sid}" if sid else project_code
            print(f"\n==================== 專案場次：{label} ====================")
            structured_data = analyze_meeting_content(project_cfg, transcript_text, notes_text)
            export_meeting_from_template(project_code, project_cfg, structured_data, target_date, session_id=sid)
            push_tasks_to_google_sheets(project_cfg, structured_data)

    if not found_any:
        print(f"在 transcripts/*/{target_date}/ 底下找不到任何逐字稿檔案。")


def check_if_sa_requested(target_date: str, project_code: str = None, session_id: str = None) -> bool:
    """檢查是否透過指令參數 '--sa' 或在當日手打筆記中包含 '#SA' 標記
    [20261216] 修正原因：支援依 project_code 限縮檢查範圍，避免其他專案的 #SA 誤觸發本專案 SA 生成
    [20261217] 修正原因：支援依 session_id 限縮至該場次筆記，避免同日早午場互相誤觸發
    """
    if "--sa" in sys.argv:
        return True

    notes_root = NOTES_BASE or get_notes_dir()
    if notes_root.exists():
        if project_code:
            if session_id is not None:
                target_notes_dir = resolve_session_dir(notes_root, project_code, target_date, session_id)
                note_files = list(target_notes_dir.glob("*.txt")) if target_notes_dir.exists() else []
            else:
                daily_notes_dir = notes_root / project_code / target_date
                note_files = list(daily_notes_dir.rglob("*.txt")) if daily_notes_dir.exists() else []
        else:
            note_files = list(notes_root.rglob(f"{target_date}/*.txt")) + list(notes_root.rglob(f"{target_date}/*/*.txt"))
        for note_file in note_files:
            content = note_file.read_text(encoding="utf-8")
            if "#SA" in content.upper():
                return True
    return False


if __name__ == "__main__":
    today_str = datetime.datetime.now().strftime("%Y%m%d")

    # 1. 每次必跑：產出會議紀錄 Word 與同步 Google Sheets 工程師待辦
    run_daily_generation(today_str)

    # 2. 條件觸發：僅在加上 --sa 參數或筆記中有寫 #SA 時，才產出/更新 SA 文件
    if check_if_sa_requested(today_str):
        print("\n🚀 偵測到 SA 產出需求，開始執行 Step 4（SA 規格書生成/更新）...")
        from generate_sa import run_daily_sa_generation
        run_daily_sa_generation(today_str)
    else:
        print("\nℹ️ 本次未指定產出 SA（若需生成 SA，請執行 python src/generate_docs.py --sa 或在筆記中加入 #SA）。")