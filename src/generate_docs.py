import os
import re
import json
import sys
import time
import difflib
import datetime
from pathlib import Path
from typing import List, Optional
from pydantic import BaseModel, Field
from dotenv import load_dotenv
from docx import Document
from docx.shared import Pt
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
import gspread
from google.oauth2.service_account import Credentials
from llm_provider import generate_structured_unified
from prompt_loader import render_prompt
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
    sub_title: str = Field(description="精簡的次標題名稱（不含任何編號如 (一)，Word 會自動套用編號）")
    items: List[str] = Field(
        description=(
            "經潤飾後的正式決議條文與實務作業流程（不含任何編號如 1.）："
            "必須完整涵蓋手打筆記中對應主題的每一項重點，並融入逐字稿補充的遺漏細節；"
            "直接寫結論、修改規格、簽核流程與注意事項，不寫討論過程與發言人，也禁止出現「依據手打筆記／逐字稿」等來源字眼"
        )
    )


class MainSection(BaseModel):
    main_title: str = Field(description="精簡的大主題名稱，例如表單名稱或議題分類（不含任何編號如 一、，Word 會自動套用編號；請勿建立空白章節）")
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
    meeting_subject: str = Field(description="精簡明確的會議主旨（若手打筆記已有寫明主旨請優先沿用並適度潤飾）")
    meeting_datetime: str = Field(description="會議日期與時間，格式如 2026/12/15 14:00 - 15:30")
    location: str = Field(description="會議地點或線上會議室名稱，未提及則填 '線上會議 / 待確認'")
    attendees: List[str] = Field(description="出席人員名單")
    chairperson: str = Field(description="會議主席姓名（若未提及請填 '待確認'）")
    recorder: str = Field(description="會議記錄人姓名（若未提及請填 '待確認'）")
    sections: List[MainSection] = Field(
        description="會議決議與實務流程核心章節（完整保留潤飾後的手打筆記要點，並以逐字稿補齊遺漏決議與流程細節，不含冗長討論過程）"
    )
    pending_items: List[str] = Field(
        description=(
            "會後仍待確認、待客戶／業務端提供（如範本、原始紙本單據、下拉清單、組織與核決權限等）或需會後發信確認的完整追蹤清單"
            "（不含編號，不需寫發言人或資料來源；即使散落在各表單段落中，也必須統一彙整於此）"
        )
    )
    next_meeting_time: str = Field(description="下次會議預計日期與時間，未提及則填 '待定'")
    engineer_tasks: List[EngineerTask] = Field(description="萃取出給工程師執行的具體研發待辦事項")

class ChunkDigest(BaseModel):
    period_topic: str = Field(description="本時段討論的核心主題或表單名稱")
    key_decisions: List[str] = Field(
        description="僅保留最終決議（工程師修改結論）、簽核規則、實務流程與例外注意事項；去除寒暄、來回討論過程、發言人歸屬與資料來源描述"
    )
    pending_items: List[str] = Field(
        description="本時段提及需待客戶確認、提供範本／單據／清單或會後發信追蹤的事項"
    )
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
        prompt = render_prompt(
            "meeting_chunk_digest.md",
            variables={
                "custom_instruction": custom_instruction,
                "chunk_text": chunk_text,
            },
            fallback=(
                "請從以下會議逐字稿片段精簡萃取技術修改決議、實務作業流程、待確認事項與工程師待辦。\n\n"
                "### 專案規範：\n{{custom_instruction}}\n\n【逐字稿片段】：\n{{chunk_text}}"
            ),
        )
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

    meeting_prompt_file = project_cfg.get("meeting_prompt_file") or "meeting_minutes.md"
    prompt = render_prompt(
        meeting_prompt_file,
        variables={
            "project_name": project_name,
            "custom_instruction": custom_instruction,
            "notes_text": notes_text if notes_text else "（本次無提供筆記，請完全依據參考資料 B 整理決議與實務流程）",
            "processed_transcript": processed_transcript,
        },
        fallback=(
            "請整理【{{project_name}}】的正式會議紀錄與工程師待辦清單。\n\n"
            "### 專案專屬規範：\n{{custom_instruction}}\n\n"
            "【內部參考資料 A（筆記）】：\n{{notes_text}}\n\n"
            "【內部參考資料 B（語音逐字稿 / 提煉重點）】：\n{{processed_transcript}}"
        ),
    )
    print(f"⏳ 正在融合【{project_name}】逐字稿與筆記並萃取結構化資料...")
    return generate_structured_unified(
        prompt=prompt,
        response_schema=MeetingOutput,
        temperature=0.2,
        provider=provider,
        model_spec=model_spec
    )


# ================= 4. 套用專案專屬 Word 表格範本 =================
UNIFIED_FONT_SIZE_PT = 12
UNIFIED_FONT_SIZE_HALF_PT = UNIFIED_FONT_SIZE_PT * 2  # 24 half-points = 12pt


def set_run_font(run, font_name="標楷體", size_pt=UNIFIED_FONT_SIZE_PT, bold=False):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    run.font.size = Pt(size_pt)
    run.bold = bold


def _set_paragraph_mark_font(paragraph, font_name="標楷體", size_pt=UNIFIED_FONT_SIZE_PT, bold: Optional[bool] = None):
    """[20261217] 新增原因：設定段落標記 (w:pPr/w:rPr) 的字型與 12pt 字體大小，確保 Word 自動編號前綴（一、(一)、1.）與內文同為 12pt"""
    pPr = paragraph._p.get_or_add_pPr()
    rPr = pPr.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        pPr.append(rPr)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    half_pt = str(int(size_pt * 2))
    for tag in ("w:sz", "w:szCs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set(qn("w:val"), half_pt)
    if bold is not None:
        b_el = rPr.find(qn("w:b"))
        if b_el is None:
            b_el = OxmlElement("w:b")
            rPr.append(b_el)
        b_el.set(qn("w:val"), "1" if bold else "0")


def _normalize_doc_styles_font_12(doc: Document):
    """[20261217] 新增原因：將文件內既有樣式（Normal / Heading 1 / List Paragraph）與所有既有文字統一調整為 12pt 標楷體"""
    for style_name in ("Normal", "Heading 1", "List Paragraph"):
        try:
            st = doc.styles[style_name]
            st.font.size = Pt(UNIFIED_FONT_SIZE_PT)
            st.font.name = "標楷體"
            rPr = st.element.get_or_add_rPr()
            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is None:
                rFonts = OxmlElement("w:rFonts")
                rPr.append(rFonts)
            rFonts.set(qn("w:ascii"), "標楷體")
            rFonts.set(qn("w:eastAsia"), "標楷體")
            rFonts.set(qn("w:hAnsi"), "標楷體")
        except Exception:
            pass


def _enforce_all_runs_font_12(doc: Document):
    """[20261217] 新增原因：儲存前確保整份文件（含範本靜態段落與表格標籤）所有文字皆為 12pt"""
    for p in doc.paragraphs:
        for run in p.runs:
            run.font.size = Pt(UNIFIED_FONT_SIZE_PT)
    visited = set()
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell._tc in visited:
                    continue
                visited.add(cell._tc)
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(UNIFIED_FONT_SIZE_PT)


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
            set_run_font(run, size_pt=UNIFIED_FONT_SIZE_PT)
            p.alignment = original_alignment


def _insert_blank_paragraph_after(anchor_elm, doc: Document):
    """[20261217] 新增原因：於兩個大主題之間插入一個空白行段落（無編號、12pt 行高）"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    _set_paragraph_mark_font(p, size_pt=UNIFIED_FONT_SIZE_PT)
    anchor_elm.addnext(p._p)
    return p._p


def _insert_paragraph_after(
    anchor_elm,
    doc: Document,
    text: str,
    left_indent_pt: int = 0,
    bold: bool = False,
    size_pt: int = UNIFIED_FONT_SIZE_PT,
    style=None,
    num_id: Optional[int] = None,
    ilvl: int = 0,
):
    # [20261217] 修正原因：支援指定段落 style（如範本 Heading 1）與 Word 原生多層編號 (w:numPr)，並統一字體 12pt
    p = doc.add_paragraph(style=style) if style is not None else doc.add_paragraph()
    if num_id is not None:
        _apply_num_pr(p, num_id, ilvl)
        p.paragraph_format.space_before = Pt(2 if bold else 1)
        p.paragraph_format.space_after = Pt(2)
    elif style is None:
        if left_indent_pt > 0:
            p.paragraph_format.left_indent = Pt(left_indent_pt)
        p.paragraph_format.space_before = Pt(2 if bold else 1)
        p.paragraph_format.space_after = Pt(2)
    _set_paragraph_mark_font(p, size_pt=size_pt, bold=bold)
    run = p.add_run(text)
    set_run_font(run, size_pt=size_pt, bold=bold)
    anchor_elm.addnext(p._p)
    return p._p


def _get_numbering_root(doc: Document):
    """[20261217] 新增原因：取得文件的 word/numbering.xml 根節點，供注入標準多層次編號與懸掛縮排"""
    try:
        return doc.part.numbering_part.element
    except Exception:
        return None


def _next_numbering_ids(numbering_elm):
    max_abs = -1
    for an in numbering_elm.findall(qn("w:abstractNum")):
        try:
            max_abs = max(max_abs, int(an.get(qn("w:abstractNumId"), "-1")))
        except ValueError:
            pass
    max_num = 0
    for num in numbering_elm.findall(qn("w:num")):
        try:
            max_num = max(max_num, int(num.get(qn("w:numId"), "0")))
        except ValueError:
            pass
    return max_abs + 1, max_num + 1


def _insert_abstract_num_element(numbering_elm, abstract_num_elm):
    """依 OOXML 規範將所有 w:abstractNum 插入於第一個 w:num 之前，避免 Word 開啟時出現修復提示"""
    first_num = numbering_elm.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(abstract_num_elm)
    else:
        numbering_elm.append(abstract_num_elm)


def _build_lvl_xml(
    ilvl: int,
    num_fmt: str,
    lvl_text: str,
    left_twips: int,
    hanging_twips: int,
    bold: bool = False,
    size_half_pt: int = UNIFIED_FONT_SIZE_HALF_PT,
) -> str:
    bold_xml = "<w:b/>" if bold else '<w:b w:val="0"/>'
    return (
        f'<w:lvl w:ilvl="{ilvl}">'
        f'  <w:start w:val="1"/>'
        f'  <w:numFmt w:val="{num_fmt}"/>'
        f'  <w:lvlText w:val="{lvl_text}"/>'
        f'  <w:lvlJc w:val="left"/>'
        f'  <w:pPr>'
        f'    <w:tabs><w:tab w:val="num" w:pos="{left_twips}"/></w:tabs>'
        f'    <w:ind w:left="{left_twips}" w:hanging="{hanging_twips}"/>'
        f'  </w:pPr>'
        f'  <w:rPr>'
        f'    <w:rFonts w:ascii="標楷體" w:eastAsia="標楷體" w:hAnsi="標楷體" w:hint="eastAsia"/>'
        f'    {bold_xml}'
        f'    <w:sz w:val="{size_half_pt}"/><w:szCs w:val="{size_half_pt}"/>'
        f'  </w:rPr>'
        f'</w:lvl>'
    )


def _register_abstract_numbering(doc: Document, levels_spec: list) -> Optional[int]:
    """[20261217] 新增原因：於文件建立標準 Word 多層次編號定義 (w:abstractNum)，回傳 abstractNumId"""
    numbering_elm = _get_numbering_root(doc)
    if numbering_elm is None:
        return None
    next_abs_id, _ = _next_numbering_ids(numbering_elm)
    lvls_xml = "".join(_build_lvl_xml(*spec) for spec in levels_spec)
    abstract_xml = (
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{next_abs_id}">'
        f'  <w:multiLevelType w:val="multilevel"/>'
        f'  {lvls_xml}'
        f'</w:abstractNum>'
    )
    abstract_elm = parse_xml(abstract_xml)
    _insert_abstract_num_element(numbering_elm, abstract_elm)
    return next_abs_id


def _create_num_instance(doc: Document, abstract_num_id: Optional[int], restart_levels=(0,)) -> Optional[int]:
    """[20261217] 新增原因：從指定 abstractNumId 建立獨立 w:num 實例並重設起始編號，確保各大主題下 (一) 與 1. 正確歸零"""
    if abstract_num_id is None:
        return None
    numbering_elm = _get_numbering_root(doc)
    if numbering_elm is None:
        return None
    _, next_num_id = _next_numbering_ids(numbering_elm)
    overrides_xml = "".join(
        f'<w:lvlOverride w:ilvl="{lvl}"><w:startOverride w:val="1"/></w:lvlOverride>'
        for lvl in restart_levels
    )
    num_xml = (
        f'<w:num {nsdecls("w")} w:numId="{next_num_id}">'
        f'  <w:abstractNumId w:val="{abstract_num_id}"/>'
        f'  {overrides_xml}'
        f'</w:num>'
    )
    numbering_elm.append(parse_xml(num_xml))
    return next_num_id


def _apply_num_pr(paragraph, num_id: int, ilvl: int):
    """[20261217] 新增原因：套用 Word 原生編號與懸掛縮排，並清除可能衝突的段落手動縮排"""
    pPr = paragraph._p.get_or_add_pPr()
    old_numPr = pPr.find(qn("w:numPr"))
    if old_numPr is not None:
        pPr.remove(old_numPr)
    old_ind = pPr.find(qn("w:ind"))
    if old_ind is not None:
        pPr.remove(old_ind)
    numPr = OxmlElement("w:numPr")
    ilvl_elm = OxmlElement("w:ilvl")
    ilvl_elm.set(qn("w:val"), str(ilvl))
    numId_elm = OxmlElement("w:numId")
    numId_elm.set(qn("w:val"), str(num_id))
    numPr.append(ilvl_elm)
    numPr.append(numId_elm)
    pPr.append(numPr)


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
    """[20261217] 新增原因：防呆移除 AI 可能重複帶出的中文大標編號（如 '一、' 或 '1.'），避免與自動編號疊加"""
    cleaned = re.sub(r"^[一二三四五六七八九十百]+[、.．]\s*", "", (title or "").strip())
    cleaned = re.sub(r"^\d+[、.．)\）]\s*", "", cleaned)
    return cleaned.strip()


def _strip_leading_sub_num(title: str) -> str:
    """[20261217] 新增原因：防呆移除次標題前綴（如 '(一)'、'（一）'、'(1)'），避免與 Word 自動編號重複"""
    cleaned = re.sub(r"^[（(]\s*[一二三四五六七八九十百\d]+\s*[）)]\s*", "", (title or "").strip())
    cleaned = re.sub(r"^[一二三四五六七八九十百\d]+[、.．]\s*", "", cleaned)
    return cleaned.strip()


def _strip_leading_item_num(text: str) -> str:
    """[20261217] 新增原因：防呆移除條目前綴（如 '1.'、'1、'、'• '、'- '），避免與 Word 自動編號重複"""
    cleaned = re.sub(r"^\d+[.．、)）]\s*", "", (text or "").strip())
    cleaned = re.sub(r"^[•●▪\-–—]\s+", "", cleaned)
    return cleaned.strip()


def _sanitize_filename_part(text: str, fallback: str = "會議記錄", max_len: int = 60) -> str:
    """移除檔名不合法字元並限制長度"""
    cleaned = "".join(c for c in (text or "") if c.isalnum() or c in (" ", "_", "-")).strip()
    cleaned = re.sub(r"\s+", " ", cleaned)[:max_len].strip()
    return cleaned or fallback


def _is_meeting_minutes_file(path: Path) -> bool:
    """判斷是否為會議紀錄 .docx（排除 Word 暫存檔與 SA 規格書檔案）"""
    name = path.name
    if not path.is_file() or path.suffix.lower() != ".docx":
        return False
    if name.startswith("~$") or name.startswith("."):
        return False
    if re.search(r"_SA_V\d", name, flags=re.IGNORECASE) or "_SA_" in name.upper():
        return False
    return True


def _extract_docx_subject(docx_path: Path) -> str:
    """[20261217] 新增原因：讀取既有 v1 Word 檔內的「會議主旨」，供 v2 命名比對是否與 v1 差異過大"""
    try:
        doc = Document(docx_path)
        for p in doc.paragraphs:
            txt = p.text.strip()
            m = re.match(r"^會議主旨[：:]\s*(.+)$", txt)
            if m:
                return m.group(1).strip()
        for table in doc.tables:
            for row in table.rows:
                seen_tc = set()
                cells = []
                for c in row.cells:
                    if c._tc in seen_tc:
                        continue
                    seen_tc.add(c._tc)
                    cells.append(c.text.strip())
                for idx, val in enumerate(cells):
                    if "會議主旨" in val and idx + 1 < len(cells) and cells[idx + 1]:
                        return cells[idx + 1].strip()
    except Exception:
        pass
    return ""


def _extract_subject_from_filename_stem(base_stem: str) -> str:
    """從檔名主幹擷取主旨片段供相似度比對"""
    m = re.search(r"會議[記紀]錄[_\-\s]*(.+)$", base_stem)
    if m and m.group(1).strip():
        return m.group(1).strip()
    m_legacy = re.search(r"^\d{8}_(?:[^_]+_)?(.+?)_會議[記紀]錄$", base_stem)
    if m_legacy and m_legacy.group(1).strip():
        return m_legacy.group(1).strip()
    # DEFAULT 場次名稱可能帶 HHMM_ 前綴
    return re.sub(r"^\d{4}_", "", base_stem).strip()


def _normalize_subject_for_compare(text: str) -> str:
    s = (text or "").lower()
    for token in ("會議紀錄", "會議記錄", "會議", "討論", "紀錄", "記錄"):
        s = s.replace(token, "")
    s = re.sub(r"[\s_\-—–:：,，.。()（）【】\[\]「」『』/\\]+", "", s)
    return s


def _subject_similarity(a: str, b: str) -> float:
    na = _normalize_subject_for_compare(a)
    nb = _normalize_subject_for_compare(b)
    if not na or not nb:
        return 0.0
    if na in nb or nb in na:
        return 1.0
    seq_ratio = difflib.SequenceMatcher(None, na, nb).ratio()
    set_a, set_b = set(na), set(nb)
    jaccard = len(set_a & set_b) / len(set_a | set_b) if (set_a | set_b) else 0.0
    return max(seq_ratio, 0.5 * seq_ratio + 0.5 * jaccard)


def _resolve_next_meeting_version_path(
    out_dir: Path,
    project_code: str,
    date_str: str,
    clean_session: str,
    meeting_subject: str,
    similarity_threshold: float = 0.35,
) -> Path:
    """
    [20261217] 新增原因：
    1. DEFAULT 專案不再使用「預設/DEFAULT」命名，改以 `{會議場次}` 命名（無場次時退回 `{yyyymmdd}_{主旨}`）。
    2. 其他專案改用 `yyyymmdd{歸屬專案}會議記錄{會議主旨}` 命名。
    3. 全皆採 `_v1`, `_v2`, ... 遞增版本不覆蓋；若同資料夾已有 v1，先檢視 v1 檔名與檔內主旨，
       若新主旨與 v1 差異不大（相似度 >= 0.35）則沿用 v1 檔名僅升版號，差異過大才換新檔名。
    """
    is_default_proj = (project_code or "").strip().upper() == "DEFAULT"
    safe_title = _sanitize_filename_part(meeting_subject, fallback="會議記錄")
    safe_proj = _sanitize_filename_part(project_code, fallback="專案")

    if is_default_proj:
        new_base_stem = clean_session if clean_session else f"{date_str}_{safe_title}"
    else:
        new_base_stem = f"{date_str}{safe_proj}會議記錄{safe_title}"

    # 掃描同資料夾內既有會議紀錄檔案（排除 SA 與暫存檔）
    existing_docs = [f for f in out_dir.iterdir() if _is_meeting_minutes_file(f)]
    if not existing_docs:
        return out_dir / f"{new_base_stem}_v1.docx"

    max_ver = 0
    v1_file = None
    for f in sorted(existing_docs, key=lambda p: p.stat().st_mtime):
        m = re.search(r"_v(\d+)\.docx$", f.name, flags=re.IGNORECASE)
        if m:
            ver = int(m.group(1))
            max_ver = max(max_ver, ver)
            if ver == 1 and v1_file is None:
                v1_file = f
        else:
            # 舊版未帶 _vN 的檔案視為 v1
            max_ver = max(max_ver, 1)
            if v1_file is None:
                v1_file = f

    if v1_file is None:
        v1_file = sorted(existing_docs, key=lambda p: p.stat().st_mtime)[0]

    v1_base_stem = re.sub(r"_v\d+$", "", v1_file.stem, flags=re.IGNORECASE)
    v1_filename_subject = _extract_subject_from_filename_stem(v1_base_stem)
    v1_doc_subject = _extract_docx_subject(v1_file)

    sim_doc = _subject_similarity(meeting_subject, v1_doc_subject) if v1_doc_subject else 0.0
    sim_name = _subject_similarity(meeting_subject, v1_filename_subject) if v1_filename_subject else 0.0
    best_sim = max(sim_doc, sim_name)

    if is_default_proj and clean_session:
        # DEFAULT 專案以 {會議場次} 為主；僅當 v1 檔內主旨與新主旨差異過大時才改掛新主旨
        if v1_doc_subject and sim_doc < similarity_threshold:
            chosen_base_stem = f"{clean_session}_{safe_title}"
            print(
                f"   📝 [v1 主旨差異過大，更新檔名] 相似度={sim_doc:.2f}（v1 主旨「{v1_doc_subject}」→ 新主旨「{meeting_subject}」）"
            )
        else:
            chosen_base_stem = v1_base_stem
            print(f"   📌 [沿用 v1 檔名升版] 相似度={best_sim:.2f}，沿用「{chosen_base_stem}」")
    else:
        if best_sim >= similarity_threshold:
            chosen_base_stem = v1_base_stem
            print(f"   📌 [沿用 v1 檔名升版] 相似度={best_sim:.2f}（v1 主旨「{v1_doc_subject or v1_filename_subject}」），沿用「{chosen_base_stem}」")
        else:
            chosen_base_stem = new_base_stem
            print(
                f"   📝 [v1 主旨差異過大，更換檔名] 相似度={best_sim:.2f}（v1 主旨「{v1_doc_subject or v1_filename_subject}」→ 新主旨「{meeting_subject}」）"
            )

    next_ver = max_ver + 1
    candidate = out_dir / f"{chosen_base_stem}_v{next_ver}.docx"
    while candidate.exists():
        next_ver += 1
        candidate = out_dir / f"{chosen_base_stem}_v{next_ver}.docx"
    return candidate


# 標準三層編號定義（統一 12pt = 24 half-pt）：一、 (480/480) -> (一) (960/480) -> 1. (1320/360)
_THREE_LEVEL_SPEC = [
    (0, "taiwaneseCountingThousand", "%1、", 480, 480, True, UNIFIED_FONT_SIZE_HALF_PT),
    (1, "taiwaneseCountingThousand", "(%2)", 960, 480, True, UNIFIED_FONT_SIZE_HALF_PT),
    (2, "decimal", "%3.", 1320, 360, False, UNIFIED_FONT_SIZE_HALF_PT),
]

# 標準二層編號定義（掛在範本既有 Heading 1「一、」之下，統一 12pt）：(一) (960/480) -> 1. (1320/360)
_SUB_AND_ITEM_SPEC = [
    (0, "taiwaneseCountingThousand", "(%1)", 960, 480, True, UNIFIED_FONT_SIZE_HALF_PT),
    (1, "decimal", "%2.", 1320, 360, False, UNIFIED_FONT_SIZE_HALF_PT),
]

# 後續待確認事項單層編號定義（統一 12pt，對齊 Heading 1 內文起點 480 twips）：1. (840/360)
_PENDING_LIST_SPEC = [
    (0, "decimal", "%1.", 840, 360, False, UNIFIED_FONT_SIZE_HALF_PT),
]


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

    # [20261217] 修正原因：DEFAULT 用 {會議場次}、其他用 yyyymmdd{歸屬專案}會議記錄{會議主旨}；若已有 v1 先比對主旨差異，未大幅變動則沿用 v1 檔名升版
    out_path = _resolve_next_meeting_version_path(
        out_dir=out_dir,
        project_code=project_code,
        date_str=date_str,
        clean_session=clean_session,
        meeting_subject=data.meeting_subject,
    )

    doc = Document(template_to_use)
    # [20261217] 修正原因：統一文件內建樣式字體大小為 12pt（避免 Heading 1 編號殘留 16pt）
    _normalize_doc_styles_font_12(doc)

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
                _set_paragraph_mark_font(p, size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                set_run_font(p.add_run(f"會議主旨：{data.meeting_subject}"), size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
            elif txt.startswith("日期時間："):
                p.text = ""
                _set_paragraph_mark_font(p, size_pt=UNIFIED_FONT_SIZE_PT, bold=False)
                set_run_font(p.add_run(f"日期時間：{data.meeting_datetime}"), size_pt=UNIFIED_FONT_SIZE_PT)
            elif txt.startswith("地點："):
                p.text = ""
                _set_paragraph_mark_font(p, size_pt=UNIFIED_FONT_SIZE_PT, bold=False)
                set_run_font(p.add_run(f"地點：{data.location}"), size_pt=UNIFIED_FONT_SIZE_PT)
            elif txt.startswith("出席人員："):
                p.text = ""
                _set_paragraph_mark_font(p, size_pt=UNIFIED_FONT_SIZE_PT, bold=False)
                set_run_font(p.add_run(f"出席人員：{attendees_str}"), size_pt=UNIFIED_FONT_SIZE_PT)
            elif txt.startswith("主席："):
                p.text = ""
                _set_paragraph_mark_font(p, size_pt=UNIFIED_FONT_SIZE_PT, bold=False)
                set_run_font(p.add_run(f"主席：{data.chairperson}"), size_pt=UNIFIED_FONT_SIZE_PT)
            elif txt.startswith("記錄："):
                p.text = ""
                _set_paragraph_mark_font(p, size_pt=UNIFIED_FONT_SIZE_PT, bold=False)
                set_run_font(p.add_run(f"記錄：{data.recorder}"), size_pt=UNIFIED_FONT_SIZE_PT)
            elif txt.startswith("時間："):
                p.text = ""
                _set_paragraph_mark_font(p, size_pt=UNIFIED_FONT_SIZE_PT, bold=False)
                set_run_font(p.add_run(f"時間：{data.next_meeting_time}"), size_pt=UNIFIED_FONT_SIZE_PT)
            elif "會議記錄摘要" in txt or "會議紀錄摘要" in txt:
                # [20261217] 修正原因：記錄「會議記錄摘要」範例大標位置與樣式，後續直接以各討論大主題取代並移除此範例標題，避免出現兩個「一、」
                summary_anchor_p = p
            elif "後續待確認事項" in txt:
                p.text = ""
                _set_paragraph_mark_font(p, size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                set_run_font(p.add_run("後續待確認事項"), size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                pending_anchor_p = p
            elif "下次會議" in txt:
                p.text = ""
                _set_paragraph_mark_font(p, size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                set_run_font(p.add_run("下次會議"), size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                next_meeting_p = p
            elif txt in ("標題2", "內文(編號)", "待確認事項"):
                # 移除範本原本的範例佔位段落
                p._p.getparent().remove(p._p)

        # [20261217] 修正原因：大標、次標題與條目全面使用 Word 原生多層次編號 (w:numPr)、統一 12pt，且每個大主題之間空一行
        if summary_anchor_p is not None:
            heading_style = summary_anchor_p.style
            uses_auto_num = _has_auto_numbering(summary_anchor_p)
            curr = summary_anchor_p._p

            if uses_auto_num:
                # 範本大標（Heading 1）已有 Word 自動編號「一、」，底下掛載標準二層編號「(一) -> 1.」
                sub_abs_id = _register_abstract_numbering(doc, _SUB_AND_ITEM_SPEC)
                for m_idx, sec in enumerate(data.sections, start=1):
                    if m_idx > 1:
                        curr = _insert_blank_paragraph_after(curr, doc)
                    clean_main_title = _strip_leading_cn_heading_num(sec.main_title)
                    curr = _insert_paragraph_after(
                        curr, doc, clean_main_title, bold=True, size_pt=UNIFIED_FONT_SIZE_PT, style=heading_style
                    )
                    # 每個大主題建立獨立 w:num 實例，保證該主題下的次標題一定從 (一) 重新起算
                    sec_num_id = _create_num_instance(doc, sub_abs_id, restart_levels=(0, 1))
                    for s_idx, sub in enumerate(sec.sub_sections, start=1):
                        clean_sub_title = _strip_leading_sub_num(sub.sub_title)
                        if sec_num_id is not None:
                            curr = _insert_paragraph_after(
                                curr, doc, clean_sub_title, bold=True, size_pt=UNIFIED_FONT_SIZE_PT, num_id=sec_num_id, ilvl=0
                            )
                        else:
                            curr = _insert_paragraph_after(
                                curr, doc, f"({int_to_chinese(s_idx)}) {clean_sub_title}", left_indent_pt=24, bold=True, size_pt=UNIFIED_FONT_SIZE_PT
                            )
                        for i_idx, item_text in enumerate(sub.items, start=1):
                            clean_item = _strip_leading_item_num(item_text)
                            if sec_num_id is not None:
                                curr = _insert_paragraph_after(
                                    curr, doc, clean_item, bold=False, size_pt=UNIFIED_FONT_SIZE_PT, num_id=sec_num_id, ilvl=1
                                )
                            else:
                                curr = _insert_paragraph_after(
                                    curr, doc, f"{i_idx}. {clean_item}", left_indent_pt=48, bold=False, size_pt=UNIFIED_FONT_SIZE_PT
                                )
            else:
                # 範本大標未啟用自動編號時，整份共用標準三層編號「一、 -> (一) -> 1.」
                three_abs_id = _register_abstract_numbering(doc, _THREE_LEVEL_SPEC)
                main_num_id = _create_num_instance(doc, three_abs_id, restart_levels=(0, 1, 2))
                for m_idx, sec in enumerate(data.sections, start=1):
                    if m_idx > 1:
                        curr = _insert_blank_paragraph_after(curr, doc)
                    clean_main_title = _strip_leading_cn_heading_num(sec.main_title)
                    if main_num_id is not None:
                        curr = _insert_paragraph_after(
                            curr, doc, clean_main_title, bold=True, size_pt=UNIFIED_FONT_SIZE_PT, num_id=main_num_id, ilvl=0
                        )
                    else:
                        curr = _insert_paragraph_after(
                            curr, doc, f"{int_to_chinese(m_idx)}、{clean_main_title}", left_indent_pt=0, bold=True, size_pt=UNIFIED_FONT_SIZE_PT
                        )
                    for s_idx, sub in enumerate(sec.sub_sections, start=1):
                        clean_sub_title = _strip_leading_sub_num(sub.sub_title)
                        if main_num_id is not None:
                            curr = _insert_paragraph_after(
                                curr, doc, clean_sub_title, bold=True, size_pt=UNIFIED_FONT_SIZE_PT, num_id=main_num_id, ilvl=1
                            )
                        else:
                            curr = _insert_paragraph_after(
                                curr, doc, f"({int_to_chinese(s_idx)}) {clean_sub_title}", left_indent_pt=24, bold=True, size_pt=UNIFIED_FONT_SIZE_PT
                            )
                        for i_idx, item_text in enumerate(sub.items, start=1):
                            clean_item = _strip_leading_item_num(item_text)
                            if main_num_id is not None:
                                curr = _insert_paragraph_after(
                                    curr, doc, clean_item, bold=False, size_pt=UNIFIED_FONT_SIZE_PT, num_id=main_num_id, ilvl=2
                                )
                            else:
                                curr = _insert_paragraph_after(
                                    curr, doc, f"{i_idx}. {clean_item}", left_indent_pt=48, bold=False, size_pt=UNIFIED_FONT_SIZE_PT
                                )

                # 將「後續待確認事項」與「下次會議」納入同一個三層編號序列的 ilvl=0，自動延續大標編號
                next_idx = len(data.sections) + 1
                if pending_anchor_p is not None:
                    pending_anchor_p.text = ""
                    _set_paragraph_mark_font(pending_anchor_p, size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                    if main_num_id is not None:
                        _apply_num_pr(pending_anchor_p, main_num_id, 0)
                        set_run_font(pending_anchor_p.add_run("後續待確認事項"), size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                    else:
                        set_run_font(
                            pending_anchor_p.add_run(f"{int_to_chinese(next_idx)}、後續待確認事項"),
                            size_pt=UNIFIED_FONT_SIZE_PT,
                            bold=True,
                        )
                    next_idx += 1
                if next_meeting_p is not None:
                    next_meeting_p.text = ""
                    _set_paragraph_mark_font(next_meeting_p, size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                    if main_num_id is not None:
                        _apply_num_pr(next_meeting_p, main_num_id, 0)
                        set_run_font(next_meeting_p.add_run("下次會議"), size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                    else:
                        set_run_font(
                            next_meeting_p.add_run(f"{int_to_chinese(next_idx)}、下次會議"),
                            size_pt=UNIFIED_FONT_SIZE_PT,
                            bold=True,
                        )

            # 最後一個討論大主題與「後續待確認事項」之間空一行
            if data.sections and (pending_anchor_p is not None or next_meeting_p is not None):
                curr = _insert_blank_paragraph_after(curr, doc)

            # 移除原本不需要的「會議記錄摘要」佔位大標段落
            summary_anchor_p._p.getparent().remove(summary_anchor_p._p)

        # 插入後續待確認事項（使用 Word 原生編號 1. 2. 3. 並對齊大標內文起點，統一 12pt）
        if pending_anchor_p is not None:
            curr = pending_anchor_p._p
            if data.pending_items:
                pending_abs_id = _register_abstract_numbering(doc, _PENDING_LIST_SPEC)
                pending_num_id = _create_num_instance(doc, pending_abs_id, restart_levels=(0,))
                for idx, item_txt in enumerate(data.pending_items, start=1):
                    clean_item = _strip_leading_item_num(item_txt)
                    if pending_num_id is not None:
                        curr = _insert_paragraph_after(
                            curr, doc, clean_item, bold=False, size_pt=UNIFIED_FONT_SIZE_PT, num_id=pending_num_id, ilvl=0
                        )
                    else:
                        curr = _insert_paragraph_after(
                            curr, doc, f"{idx}. {clean_item}", left_indent_pt=24, bold=False, size_pt=UNIFIED_FONT_SIZE_PT
                        )
            else:
                curr = _insert_paragraph_after(
                    curr, doc, "無額外待確認事項。", left_indent_pt=24, bold=False, size_pt=UNIFIED_FONT_SIZE_PT
                )
            # 「後續待確認事項」與「下次會議」之間空一行
            if next_meeting_p is not None:
                curr = _insert_blank_paragraph_after(curr, doc)

    else:
        # ===== 模式 B：專案專屬表格/段落佔位符模式（同步改用 Word 原生三層編號、12pt 字體與大主題空行） =====
        mode_b_abs_id = _register_abstract_numbering(doc, _THREE_LEVEL_SPEC)
        mode_b_pending_abs_id = _register_abstract_numbering(doc, _PENDING_LIST_SPEC)

        for p in list(doc.paragraphs):
            if "{{大主題名稱}}" in p.text:
                block_num_id = _create_num_instance(doc, mode_b_abs_id, restart_levels=(0, 1, 2))
                curr = p._p
                for m_idx, sec in enumerate(data.sections, start=1):
                    if m_idx > 1:
                        curr = _insert_blank_paragraph_after(curr, doc)
                    clean_main = _strip_leading_cn_heading_num(sec.main_title)
                    if block_num_id is not None:
                        curr = _insert_paragraph_after(curr, doc, clean_main, bold=True, size_pt=UNIFIED_FONT_SIZE_PT, num_id=block_num_id, ilvl=0)
                    else:
                        curr = _insert_paragraph_after(curr, doc, f"{int_to_chinese(m_idx)}、{clean_main}", left_indent_pt=0, bold=True, size_pt=UNIFIED_FONT_SIZE_PT)
                    for s_idx, sub in enumerate(sec.sub_sections, start=1):
                        clean_sub = _strip_leading_sub_num(sub.sub_title)
                        if block_num_id is not None:
                            curr = _insert_paragraph_after(curr, doc, clean_sub, bold=True, size_pt=UNIFIED_FONT_SIZE_PT, num_id=block_num_id, ilvl=1)
                        else:
                            curr = _insert_paragraph_after(curr, doc, f"({int_to_chinese(s_idx)}) {clean_sub}", left_indent_pt=24, bold=True, size_pt=UNIFIED_FONT_SIZE_PT)
                        for i_idx, item_text in enumerate(sub.items, start=1):
                            clean_item = _strip_leading_item_num(item_text)
                            if block_num_id is not None:
                                curr = _insert_paragraph_after(curr, doc, clean_item, bold=False, size_pt=UNIFIED_FONT_SIZE_PT, num_id=block_num_id, ilvl=2)
                            else:
                                curr = _insert_paragraph_after(curr, doc, f"{i_idx}. {clean_item}", left_indent_pt=48, bold=False, size_pt=UNIFIED_FONT_SIZE_PT)
                # 移除原本空白的佔位段落，避免上方留下多餘空行
                p._p.getparent().remove(p._p)
            else:
                orig = p.text
                new_t = orig
                for k, v in replacements.items():
                    if k in new_t:
                        new_t = new_t.replace(k, v)
                if new_t != orig:
                    p.text = ""
                    _set_paragraph_mark_font(p, size_pt=UNIFIED_FONT_SIZE_PT)
                    set_run_font(p.add_run(new_t), size_pt=UNIFIED_FONT_SIZE_PT)

        visited_cells = set()
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    if cell._tc in visited_cells:
                        continue
                    visited_cells.add(cell._tc)

                    if "{{大主題名稱}}" in cell.text:
                        cell.text = ""
                        cell_num_id = _create_num_instance(doc, mode_b_abs_id, restart_levels=(0, 1, 2))
                        first_paragraph = True
                        for m_idx, sec in enumerate(data.sections, start=1):
                            if m_idx > 1:
                                p_blank = cell.add_paragraph()
                                p_blank.paragraph_format.space_before = Pt(0)
                                p_blank.paragraph_format.space_after = Pt(0)
                                _set_paragraph_mark_font(p_blank, size_pt=UNIFIED_FONT_SIZE_PT)
                            clean_main = _strip_leading_cn_heading_num(sec.main_title)
                            p_main = cell.paragraphs[0] if first_paragraph else cell.add_paragraph()
                            first_paragraph = False
                            p_main.paragraph_format.space_before = Pt(2)
                            p_main.paragraph_format.space_after = Pt(2)
                            _set_paragraph_mark_font(p_main, size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                            if cell_num_id is not None:
                                _apply_num_pr(p_main, cell_num_id, 0)
                                set_run_font(p_main.add_run(clean_main), size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                            else:
                                set_run_font(p_main.add_run(f"{int_to_chinese(m_idx)}、{clean_main}"), size_pt=UNIFIED_FONT_SIZE_PT, bold=True)

                            for s_idx, sub in enumerate(sec.sub_sections, start=1):
                                clean_sub = _strip_leading_sub_num(sub.sub_title)
                                p_sub = cell.add_paragraph()
                                p_sub.paragraph_format.space_before = Pt(2)
                                p_sub.paragraph_format.space_after = Pt(2)
                                _set_paragraph_mark_font(p_sub, size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                                if cell_num_id is not None:
                                    _apply_num_pr(p_sub, cell_num_id, 1)
                                    set_run_font(p_sub.add_run(clean_sub), size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                                else:
                                    p_sub.paragraph_format.left_indent = Pt(24)
                                    set_run_font(p_sub.add_run(f"({int_to_chinese(s_idx)}) {clean_sub}"), size_pt=UNIFIED_FONT_SIZE_PT, bold=True)

                                for i_idx, item_text in enumerate(sub.items, start=1):
                                    clean_item = _strip_leading_item_num(item_text)
                                    p_item = cell.add_paragraph()
                                    p_item.paragraph_format.space_before = Pt(1)
                                    p_item.paragraph_format.space_after = Pt(2)
                                    _set_paragraph_mark_font(p_item, size_pt=UNIFIED_FONT_SIZE_PT, bold=False)
                                    if cell_num_id is not None:
                                        _apply_num_pr(p_item, cell_num_id, 2)
                                        set_run_font(p_item.add_run(clean_item), size_pt=UNIFIED_FONT_SIZE_PT, bold=False)
                                    else:
                                        p_item.paragraph_format.left_indent = Pt(48)
                                        set_run_font(p_item.add_run(f"{i_idx}. {clean_item}"), size_pt=UNIFIED_FONT_SIZE_PT, bold=False)

                        # 模式 B 儲存格內同步補上「後續待確認事項」大主題（與前一大主題空一行）
                        if data.pending_items:
                            if not first_paragraph:
                                p_blank = cell.add_paragraph()
                                p_blank.paragraph_format.space_before = Pt(0)
                                p_blank.paragraph_format.space_after = Pt(0)
                                _set_paragraph_mark_font(p_blank, size_pt=UNIFIED_FONT_SIZE_PT)
                            p_pend_hdr = cell.paragraphs[0] if first_paragraph else cell.add_paragraph()
                            first_paragraph = False
                            p_pend_hdr.paragraph_format.space_before = Pt(2)
                            p_pend_hdr.paragraph_format.space_after = Pt(2)
                            _set_paragraph_mark_font(p_pend_hdr, size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                            if cell_num_id is not None:
                                _apply_num_pr(p_pend_hdr, cell_num_id, 0)
                                set_run_font(p_pend_hdr.add_run("後續待確認事項"), size_pt=UNIFIED_FONT_SIZE_PT, bold=True)
                            else:
                                set_run_font(
                                    p_pend_hdr.add_run(f"{int_to_chinese(len(data.sections) + 1)}、後續待確認事項"),
                                    size_pt=UNIFIED_FONT_SIZE_PT,
                                    bold=True,
                                )
                            cell_pend_num_id = _create_num_instance(doc, mode_b_pending_abs_id, restart_levels=(0,))
                            for idx, item_txt in enumerate(data.pending_items, start=1):
                                clean_item = _strip_leading_item_num(item_txt)
                                p_pi = cell.add_paragraph()
                                p_pi.paragraph_format.space_before = Pt(1)
                                p_pi.paragraph_format.space_after = Pt(2)
                                _set_paragraph_mark_font(p_pi, size_pt=UNIFIED_FONT_SIZE_PT, bold=False)
                                if cell_pend_num_id is not None:
                                    _apply_num_pr(p_pi, cell_pend_num_id, 0)
                                    set_run_font(p_pi.add_run(clean_item), size_pt=UNIFIED_FONT_SIZE_PT, bold=False)
                                else:
                                    p_pi.paragraph_format.left_indent = Pt(24)
                                    set_run_font(p_pi.add_run(f"{idx}. {clean_item}"), size_pt=UNIFIED_FONT_SIZE_PT, bold=False)
                    else:
                        replace_cell_placeholders(cell, replacements)

    _enforce_all_runs_font_12(doc)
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