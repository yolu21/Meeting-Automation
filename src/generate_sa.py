import os
import re
import json
import shutil
import datetime
from pathlib import Path
from typing import List, Optional
from pydantic import BaseModel, Field
from dotenv import load_dotenv
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from llm_provider import generate_structured_unified
from prompt_loader import render_prompt
# [20261216] 新增原因：改由 storage_config 動態取得文件根目錄，使 SA 規格書與 sa_workspace 支援即時存至 NAS 路徑
from storage_config import (
    BASE_DIR,
    get_transcripts_dir,
    get_notes_dir,
    get_outputs_dir,
    get_sa_workspace_dir,
    normalize_session_id,
    resolve_session_dir,
)

load_dotenv()

PROJECTS_CONFIG_PATH = BASE_DIR / "config" / "projects.json"
TRANSCRIPT_BASE = None
NOTES_BASE = None
OUTPUT_BASE = None
SA_WORKSPACE_BASE = None
DEFAULT_SA_TEMPLATE = BASE_DIR / "templates" / "bpm_sa_template.docx"
# [20261216] 修正原因：補上開箱範例範本作為備援，避免新環境缺少自訂範本時直接略過 SA 生成
EXAMPLE_SA_TEMPLATE = BASE_DIR / "templates" / "sa_template_example.docx"
# [20261216] 修正原因：移除寫死於 Schema 的特定客戶公司名稱，改由環境變數或專案設定提供
DEFAULT_COMPANY_NAME = os.getenv("DEFAULT_COMPANY_NAME", "待確認").strip() or "待確認"


# ================= 1. 定義 SA 結構化輸出資料模型 =================
class VersionLog(BaseModel):
    version: str = Field(description="版號，例如 V0.1、V0.2、V1.0")
    date: str = Field(description="修訂日期，格式 YYYY/MM/DD")
    author: str = Field(description="作者或系統分析師姓名，未提及填 'SA'")
    description: str = Field(description="明確列出初版建立或本次新增、修改、刪除之欄位與邏輯項目")


class SchemaField(BaseModel):
    field_name: str = Field(description="英文資料庫欄位名稱（CamelCase，如 PurchaseType, TotalAmount）")
    description: str = Field(description="欄位中文說明名稱")
    control_type: str = Field(description="前端控制項型態：文字 | 下拉 | 開窗 | 日期 | 數字 | 勾選 | 隱藏 | 唯讀")
    data_type: str = Field(description="標準 SQL Server 型別，如 Nvarchar(50)、Int、Decimal(18,2)、Datetime")
    required: str = Field(description="是否必填：必填填 'V'，非必填填 ''")
    default_value: str = Field(description="預設值，無則填 ''")
    data_source: str = Field(description="資料來源：使用者輸入 | BPM | 系統 | DPS | 計算")
    remark: str = Field(description="控制邏輯、DPS名稱、關聯開窗或連動計算規則")


class DetailTableSchema(BaseModel):
    table_suffix: str = Field(description="明細表代碼後綴，第一張明細表填 'D'，第二張填 'D_Sub' 或具體英文代號")
    table_title: str = Field(description="明細表中文名稱，例如：採購品項明細表")
    fields: List[SchemaField] = Field(description="該明細表的完整欄位清單")


class ApprovalStep(BaseModel):
    step_name: str = Field(description="簽核步驟名稱，如 P1. 申請人、P2. 直屬主管、P3. 會簽部門、P4. 核決主管")
    routing_action: str = Field(description="功能與同意/駁回路由流向")
    approver_logic: str = Field(description="簽核人取得邏輯（直屬主管、特定人路線、職級條件）與備註")


class ScriptItem(BaseModel):
    category: str = Field(description="類別：DPS資料來源SQL | DPS傳入參數 | 前端JS事件 | 流程路由腳本")
    title: str = Field(description="腳本或規則名稱")
    code_or_rule: str = Field(description="SQL語法、JS程式碼或條件邏輯說明")


class FormSASpec(BaseModel):
    # [20261216] 修正原因：避免硬編碼特定客戶公司名稱造成跨專案或外洩風險
    company_name: str = Field(description="公司名稱，未提及則依專案設定預設值或填 '待確認'")
    form_name: str = Field(description="表單中文名稱，例如：採購申請單")
    form_code: str = Field(description="3~4碼大寫英文表單代碼，例如：PUR、BTE")
    version: str = Field(description="本次產出的最新文件版號，初版為 'V0.1'，舊版更新則遞增如 'V0.2'")
    doc_date: str = Field(description="文件日期，格式 YYYY/MM/DD")
    doc_number_rule: str = Field(description="表單編號邏輯，例如：[代碼]- + 公司別代碼 + YY + MM + XXX(三碼流水號，每月歸零)")
    dept_permission: str = Field(description="使用單位部門權限，預設 '全公司'")
    form_folder: str = Field(description="所屬表單夾，預設 'General'")
    related_forms: str = Field(description="關聯前置/子表單，無則填 '無'")
    version_history: List[VersionLog] = Field(description="完整版本演進歷程（若是舊版更新，必須保留舊版紀錄並新增最新一筆）")
    ui_operations: List[str] = Field(description="起單畫面與開窗互動操作說明條列（不含編號，程式會自動編號）")
    m_custom_fields: List[SchemaField] = Field(
        description="M表（主表）的自訂業務欄位（請排除系統固定的 ApplicationDocNo, FillerID, FillerName, ApplicantDateTime, ApplicantID, ApplicantName, ApplicantDept, ApplicantDeptName, CompanyCode, CompanyName）"
    )
    d_tables: List[DetailTableSchema] = Field(description="D表（明細表）清單，若無明細表則為空陣列 []")
    mermaid_flowchart: str = Field(description="標準 Mermaid flowchart TD 語法描述簽核流程")
    approval_steps: List[ApprovalStep] = Field(description="簽核步驟說明表")
    custom_scripts: List[ScriptItem] = Field(description="本表單涉及的 DPS SQL、前端 JS 與流程條件腳本")


class DetectedFormsList(BaseModel):
    forms: List[str] = Field(description="本次會議討論到的所有 BPM 表單中文名稱清單，例如 ['採購申請單', '請款單']")


# ================= 2. 既有 Word 解析與 AI 呼叫 =================
def extract_docx_structured_text(docx_path: Path) -> str:
    """將 Word 檔（原始紙本表單或既有 SA）的段落與表格完整轉換為結構化純文字供 AI 解析"""
    doc = Document(docx_path)
    output_lines = [f"=== 檔案來源：{docx_path.name} ==="]

    from docx.oxml.text.paragraph import CT_P
    from docx.oxml.table import CT_Tbl
    from docx.text.paragraph import Paragraph
    from docx.table import Table

    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            p = Paragraph(child, doc)
            text = p.text.strip()
            if text:
                output_lines.append(text)
        elif isinstance(child, CT_Tbl):
            tbl = Table(child, doc)
            output_lines.append("\n[表格區塊開始]")
            for row in tbl.rows:
                row_cells = []
                prev_tc = None
                for cell in row.cells:
                    if cell._tc is prev_tc:
                        continue
                    prev_tc = cell._tc
                    cell_text = " / ".join([line.strip() for line in cell.text.splitlines() if line.strip()])
                    row_cells.append(cell_text if cell_text else "(空白填寫格)")
                output_lines.append(" | ".join(row_cells))
            output_lines.append("[表格區塊結束]\n")

    return "\n".join(output_lines)


def find_matching_workspace_file(folder: Path, form_name: str) -> Optional[Path]:
    """在指定資料夾中模糊尋找與表單名稱最吻合的 .docx 檔案"""
    if not folder.exists():
        return None

    # [20261216] 修正原因：排除 Word 鎖定暫存檔 (~$) 與本系統寫入中暫存檔 (.tmp_)，避免比對到尚未完成置換的暫存檔
    docx_files = [f for f in folder.glob("*.docx") if not f.name.startswith(("~$", ".tmp_"))]
    if not docx_files:
        return None

    core_name = re.sub(r"(申請單|單|表單|表)$", "", form_name).strip() or form_name

    exact_matches = [f for f in docx_files if form_name in f.stem]
    if exact_matches:
        return sorted(exact_matches, key=lambda x: x.stat().st_mtime, reverse=True)[0]

    fuzzy_matches = [f for f in docx_files if core_name in f.stem]
    if fuzzy_matches:
        return sorted(fuzzy_matches, key=lambda x: x.stat().st_mtime, reverse=True)[0]

    return None


def detect_discussed_forms(transcript_text: str, notes_text: str, provider: str = None, model_spec: str = None) -> List[str]:
    """第一步：先識別本次會議討論了哪幾張 BPM 表單"""
    prompt = render_prompt(
        "sa_detect_forms.md",
        variables={
            "notes_text": notes_text if notes_text else "無",
            "transcript_text": transcript_text[:80000],
        },
        fallback=(
            "請閱讀以下筆記與逐字稿，列出本次會議中有明確討論規格的 BPM 電子表單名稱清單。\n\n"
            "【手打筆記】：\n{{notes_text}}\n\n【會議逐字稿】：\n{{transcript_text}}"
        ),
    )
    result = generate_structured_unified(
        prompt=prompt,
        response_schema=DetectedFormsList,
        temperature=0.1,
        provider=provider,
        model_spec=model_spec
    )
    return result.forms


def generate_or_update_form_sa(
    form_name: str,
    transcript_text: str,
    notes_text: str,
    existing_sa_text: Optional[str],
    raw_paper_text: Optional[str],
    date_str: str,
    provider: str = None,
    model_spec: str = None,
    default_company_name: str = None,
) -> FormSASpec:
    """第二步：針對單一表單產生初版 SA（結合紙本 Word）或更新既有最新版 SA"""
    formatted_date = f"{date_str[:4]}/{date_str[4:6]}/{date_str[6:8]}"
    # [20261216] 修正原因：由專案設定或環境變數動態注入預設公司名稱，取代原本寫死的公司名
    fallback_company = (default_company_name or DEFAULT_COMPANY_NAME).strip() or "待確認"

    if existing_sa_text:
        mode_instruction = render_prompt(
            "sa_mode_update.md",
            variables={
                "formatted_date": formatted_date,
                "existing_sa_text": existing_sa_text,
            },
            fallback="### 執行模式：【既有 SA 增量更新模式】（日期：{{formatted_date}}）\n\n{{existing_sa_text}}",
        )
    elif raw_paper_text:
        mode_instruction = render_prompt(
            "sa_mode_raw_paper.md",
            variables={
                "formatted_date": formatted_date,
                "raw_paper_text": raw_paper_text,
            },
            fallback="### 執行模式：【初版建立模式（融合原始紙本 Word）】（日期：{{formatted_date}}）\n\n{{raw_paper_text}}",
        )
    else:
        mode_instruction = render_prompt(
            "sa_mode_from_scratch.md",
            variables={
                "form_name": form_name,
                "formatted_date": formatted_date,
            },
            fallback="### 執行模式：【初版建立模式（純依會議紀錄與手打筆記）】\n為【{{form_name}}】建立 V0.1 初版 SA（日期：{{formatted_date}}）。",
        )

    prompt = render_prompt(
        "sa_spec_main.md",
        variables={
            "form_name": form_name,
            "mode_instruction": mode_instruction,
            "fallback_company": fallback_company,
            "notes_text": notes_text if notes_text else "（無手打筆記）",
            "transcript_text": transcript_text,
        },
        fallback=(
            "請為表單【{{form_name}}】產出完整結構化 SA 規格資料（預設公司：{{fallback_company}}）。\n\n"
            "{{mode_instruction}}\n\n【本次手打會議筆記】：\n{{notes_text}}\n\n【本次會議逐字稿】：\n{{transcript_text}}"
        ),
    )

    print(f"   ⏳ 正在為【{form_name}】生成結構化 SA 規格...")
    return generate_structured_unified(
        prompt=prompt,
        response_schema=FormSASpec,
        temperature=0.15,
        provider=provider,
        model_spec=model_spec
    )


# ================= 3. 套用 bpm_sa_template.docx 並渲染標楷體表格 =================
def set_cell_shading(cell, fill_hex: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=60, bottom=60, left=90, right=90):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="808080", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_kaishu_run(p, text: str, size_pt=11, bold=False, color_rgb=None):
    run = p.add_run(text)
    run.font.name = "標楷體"
    run._element.rPr.rFonts.set(qn('w:eastAsia'), "標楷體")
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color_rgb:
        run.font.color.rgb = RGBColor(*color_rgb)
    return run


def fill_row_cells(row, texts: List[str], widths=None, bold=False, bg_hex=None, text_color=None, size_pt=9.5, aligns=None):
    for idx, val in enumerate(texts):
        cell = row.cells[idx]
        if widths and idx < len(widths):
            cell.width = Inches(widths[idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cell)
        if bg_hex:
            set_cell_shading(cell, bg_hex)
        p = cell.paragraphs[0]
        p.text = ""
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        if aligns and idx < len(aligns):
            p.alignment = aligns[idx]
        add_kaishu_run(p, val, size_pt=size_pt, bold=bold, color_rgb=text_color)


def export_sa_docx(spec: FormSASpec, template_path: Path, output_path: Path):
    """將 FormSASpec 填入 bpm_sa_template.docx，自動清除所有 AI 指引框與 AI 字樣，全份維持標楷體"""
    doc = Document(template_path)

    # 1. 先自動移除範本中所有的「【AI 填寫與解析指引】」提示框表格
    for table in list(doc.tables):
        table_full_text = "".join(
            cell.text for row in table.rows for cell in row.cells
        )
        if "AI 填寫與解析指引" in table_full_text or "【AI" in table_full_text:
            tbl_elm = table._tbl
            # 若提示框緊接著一個用來撐間距的空段落，也一併移除避免留下大片空白
            next_elm = tbl_elm.getnext()
            if next_elm is not None and next_elm.tag.endswith("p") and not "".join(next_elm.itertext()).strip():
                next_elm.getparent().remove(next_elm)
            tbl_elm.getparent().remove(tbl_elm)

    simple_replacements = {
        "{{COMPANY_NAME}}": spec.company_name,
        "{{FORM_NAME}}": spec.form_name,
        "{{FORM_CODE}}": spec.form_code,
        "{{VERSION}}": spec.version,
        "{{DOC_DATE}}": spec.doc_date,
        "{{DOC_NUMBER_RULE}}": spec.doc_number_rule,
        "{{DEPT_PERMISSION}}": spec.dept_permission,
        "{{FORM_FOLDER}}": spec.form_folder,
        "{{RELATED_FORMS}}": spec.related_forms,
        "{{MERMAID_FLOWCHART}}": spec.mermaid_flowchart,
        # 順手將文件用途裡的「與 AI 助手」字樣清乾淨
        "、開發工程師與 AI 助手進行規格對齊與自動化開發": "與開發工程師進行系統規格對齊與程式開發",
        "與 AI 助手": "",
    }

    # 2. 替換段落中的佔位符與動態區塊
    for p in list(doc.paragraphs):
        raw_text = p.text

        # 若段落內殘留任何 AI 指引文字則直接刪除該段落
        if "AI 填寫與解析指引" in raw_text or "【AI" in raw_text:
            p._p.getparent().remove(p._p)
            continue

        if "{{UI_OPERATIONS_BLOCK}}" in raw_text:
            p.text = ""
            ops = spec.ui_operations if spec.ui_operations else ["申請人起單時預設帶入登入者基本資料。"]
            for idx, op_text in enumerate(ops, start=1):
                prefix = "\n" if idx > 1 else ""
                add_kaishu_run(p, f"{prefix}{idx}. {op_text}", size_pt=11.5)
            continue

        if "{{D_TABLES_BLOCK}}" in raw_text:
            p.text = ""
            if not spec.d_tables:
                continue

            anchor_elm = p._p
            col_widths = [1.05, 0.85, 0.55, 0.75, 0.4, 0.7, 0.55, 2.05]
            aligns = [
                WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER,
                WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT,
                WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT
            ]
            headers = ["欄位名稱", "說明", "型態", "型別", "必填", "預設值", "資料來源", "備註（控制邏輯 / DPS / 連動規則）"]

            for d_idx, d_tbl_spec in enumerate(spec.d_tables, start=2):
                cn_num = ["", "一", "二", "三", "四", "五", "六"][d_idx] if d_idx <= 6 else str(d_idx)
                title_p = doc.add_paragraph()
                title_p.paragraph_format.space_before = Pt(8)
                title_p.paragraph_format.space_after = Pt(4)
                add_kaishu_run(
                    title_p,
                    f"({cn_num}) {d_tbl_spec.table_suffix}表-Schema（{d_tbl_spec.table_title}：FM7T_{spec.form_code}_{d_tbl_spec.table_suffix}）",
                    size_pt=12,
                    bold=True
                )
                anchor_elm.addnext(title_p._p)
                anchor_elm = title_p._p

                tbl = doc.add_table(rows=1 + len(d_tbl_spec.fields), cols=8)
                tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                set_table_borders(tbl)
                fill_row_cells(
                    tbl.rows[0], headers, widths=col_widths, bold=True,
                    bg_hex="2F5597", text_color=(255, 255, 255), size_pt=9.5, aligns=aligns
                )
                for f_idx, fld in enumerate(d_tbl_spec.fields, start=1):
                    bg = "F9FAFC" if f_idx % 2 == 0 else None
                    fill_row_cells(
                        tbl.rows[f_idx],
                        [
                            fld.field_name, fld.description, fld.control_type, fld.data_type,
                            fld.required, fld.default_value, fld.data_source, fld.remark
                        ],
                        widths=col_widths, bold=False, bg_hex=bg, size_pt=9.5, aligns=aligns
                    )
                anchor_elm.addnext(tbl._tbl)
                anchor_elm = tbl._tbl
            continue

        if "{{CUSTOM_SCRIPTS_BLOCK}}" in raw_text:
            p.text = ""
            if not spec.custom_scripts:
                add_kaishu_run(p, "無額外客製化腳本。", size_pt=11)
            else:
                for idx, sc in enumerate(spec.custom_scripts, start=1):
                    if idx > 1:
                        add_kaishu_run(p, "\n\n", size_pt=11)
                    add_kaishu_run(p, f"{idx}. [{sc.category}] {sc.title}\n", size_pt=11.5, bold=True)
                    add_kaishu_run(p, sc.code_or_rule, size_pt=10.5, bold=False)
            continue

        new_text = raw_text
        for k, v in simple_replacements.items():
            if k in new_text:
                new_text = new_text.replace(k, v)
        if new_text != raw_text:
            orig_align = p.alignment
            orig_bold = p.runs[0].bold if p.runs else False
            orig_size = p.runs[0].font.size.pt if (p.runs and p.runs[0].font.size) else 12
            orig_color = p.runs[0].font.color.rgb if (p.runs and p.runs[0].font.color) else None
            p.text = ""
            run = add_kaishu_run(p, new_text, size_pt=orig_size, bold=orig_bold)
            if orig_color:
                run.font.color.rgb = orig_color
            p.alignment = orig_align

    # 3. 處理表格內的佔位符與動態新增列
    for table in doc.tables:
        if len(table.rows) >= 2 and "{{VERSION_ROW}}" in table.rows[1].cells[0].text:
            template_row = table.rows[1]
            logs = spec.version_history if spec.version_history else [
                VersionLog(version=spec.version, date=spec.doc_date, author="SA", description="初版建立")
            ]
            v_widths = [0.9, 1.3, 1.1, 3.6]
            v_aligns = [
                WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER,
                WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT
            ]
            for idx, log in enumerate(logs):
                row = template_row if idx == 0 else table.add_row()
                fill_row_cells(
                    row, [log.version, log.date, log.author, log.description],
                    widths=v_widths, size_pt=10.5, aligns=v_aligns
                )
            continue

        if len(table.rows) >= 2 and "{{M_CUSTOM_FIELD_ROW}}" in table.rows[-1].cells[0].text:
            placeholder_row = table.rows[-1]
            col_widths = [1.05, 0.85, 0.55, 0.75, 0.4, 0.7, 0.55, 2.05]
            aligns = [
                WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER,
                WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT,
                WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT
            ]
            if not spec.m_custom_fields:
                table._tbl.remove(placeholder_row._tr)
            else:
                for idx, fld in enumerate(spec.m_custom_fields):
                    row = placeholder_row if idx == 0 else table.add_row()
                    bg = "F9FAFC" if (idx + 11) % 2 == 0 else None
                    fill_row_cells(
                        row,
                        [
                            fld.field_name, fld.description, fld.control_type, fld.data_type,
                            fld.required, fld.default_value, fld.data_source, fld.remark
                        ],
                        widths=col_widths, bg_hex=bg, size_pt=9.5, aligns=aligns
                    )
            for row in table.rows:
                for cell in row.cells:
                    if "{{FORM_CODE}}" in cell.text:
                        txt = cell.text.replace("{{FORM_CODE}}", spec.form_code)
                        cell.text = ""
                        add_kaishu_run(cell.paragraphs[0], txt, size_pt=9.5)
            continue

        if len(table.rows) >= 2 and "{{FLOW_STEP_ROW}}" in table.rows[1].cells[0].text:
            placeholder_row = table.rows[1]
            f_widths = [1.6, 2.0, 3.3]
            steps = spec.approval_steps if spec.approval_steps else [
                ApprovalStep(step_name="P1. 申請人", routing_action="送出表單", approver_logic="起單人發起申請")
            ]
            for idx, st in enumerate(steps):
                row = placeholder_row if idx == 0 else table.add_row()
                fill_row_cells(
                    row, [st.step_name, st.routing_action, st.approver_logic],
                    widths=f_widths, size_pt=10.5
                )
            continue

        visited = set()
        for row in table.rows:
            for cell in row.cells:
                if cell._tc in visited:
                    continue
                visited.add(cell._tc)
                for p in cell.paragraphs:
                    raw = p.text
                    new = raw
                    for k, v in simple_replacements.items():
                        if k in new:
                            new = new.replace(k, v)
                    if new != raw:
                        orig_bold = p.runs[0].bold if p.runs else False
                        orig_size = p.runs[0].font.size.pt if (p.runs and p.runs[0].font.size) else 11
                        p.text = ""
                        add_kaishu_run(p, new, size_pt=orig_size, bold=orig_bold)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(output_path)
    
# ================= 4. 主控流程：自動巡檢當日專案並批次產出/更新 SA =================
def get_project_config(project_code: str) -> dict:
    if PROJECTS_CONFIG_PATH.exists():
        return json.loads(PROJECTS_CONFIG_PATH.read_text(encoding="utf-8")).get(project_code, {})
    return {}


def get_sa_template_for_project(project_cfg: dict) -> Optional[Path]:
    tpl_rel = project_cfg.get("sa_template")
    if tpl_rel:
        tpl_path = Path(tpl_rel) if Path(tpl_rel).is_absolute() else BASE_DIR / tpl_rel
        if tpl_path.exists():
            return tpl_path
    if DEFAULT_SA_TEMPLATE.exists():
        return DEFAULT_SA_TEMPLATE
    # [20261216] 修正原因：若未建立自訂 bpm_sa_template.docx，自動退回專案內建範例檔
    return EXAMPLE_SA_TEMPLATE if EXAMPLE_SA_TEMPLATE.exists() else None


def archive_existing_sa_file(file_path: Path, active_sa_dir: Path) -> Optional[Path]:
    """[20261216] 修正原因：將舊版 SA 移至 archive/ 備份，避免直接 unlink 造成改版失敗或覆蓋時資料遺失"""
    if not file_path or not file_path.exists():
        return None
    archive_dir = active_sa_dir / "archive"
    archive_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = archive_dir / f"{file_path.stem}_{ts}{file_path.suffix}"
    shutil.move(str(file_path), str(dest))
    return dest


def run_daily_sa_generation(
    target_date: str,
    provider: str = None,
    model_spec: str = None,
    project_code: str = None,
    session_id: str = None,
):
    # [20261216] 修正原因：新增 project_code 過濾參數，避免網頁或自動錄音觸發單一專案時誤跑當天所有專案的 SA 造成重複升版
    # [20261217] 修正原因：新增 session_id 支援，同日多場會議可各自獨立讀取該場次逐字稿並產出對應場次 SA
    scope_label = f"專案 {project_code}" if project_code else "所有專案"
    if session_id:
        scope_label += f" / 場次 {session_id}"
    print(f"=== 開始執行 {target_date}（{scope_label}）BPM 表單 SA 規格書自動生成/更新 ===")
    # [20261216] 修正原因：動態取得 transcripts / notes / outputs / sa_workspace 根目錄，支援 NAS 路徑即時生效
    transcript_root = TRANSCRIPT_BASE or get_transcripts_dir()
    notes_root = NOTES_BASE or get_notes_dir()
    output_root = OUTPUT_BASE or get_outputs_dir()
    sa_workspace_root = SA_WORKSPACE_BASE or get_sa_workspace_dir()

    if not transcript_root.exists():
        print(f"找不到 transcripts 資料夾：{transcript_root}")
        return

    if project_code:
        candidate_dirs = [transcript_root / project_code] if (transcript_root / project_code).is_dir() else []
    else:
        candidate_dirs = [p for p in sorted(transcript_root.iterdir()) if p.is_dir()]

    for project_dir in candidate_dirs:
        curr_project_code = project_dir.name
        daily_dir = project_dir / target_date
        if not daily_dir.exists():
            continue

        project_cfg = get_project_config(curr_project_code)
        sa_template_path = get_sa_template_for_project(project_cfg)
        if not sa_template_path:
            print(f"[略過專案 {curr_project_code}] 未設定或找不到 SA 範本檔。")
            continue

        # [20261216] 修正原因：保留呼叫端明確傳入的 provider，不再被 project_cfg 無條件覆蓋
        effective_provider = provider or project_cfg.get("llm_provider")
        company_name_default = project_cfg.get("company_name") or DEFAULT_COMPANY_NAME

        # [20261217] 修正原因：若指定 session_id 則僅處理該場次；否則依序處理舊版根目錄與各場次子資料夾
        if session_id is not None:
            target_sessions = [normalize_session_id(session_id)]
        else:
            target_sessions = []
            if any(daily_dir.glob("*.txt")):
                target_sessions.append("")
            for sub in sorted(daily_dir.iterdir()):
                if sub.is_dir() and not sub.name.startswith(".") and any(sub.glob("*.txt")):
                    target_sessions.append(sub.name)

        for sid in target_sessions:
            session_transcript_dir = resolve_session_dir(transcript_root, curr_project_code, target_date, sid)
            if not session_transcript_dir.exists():
                continue
            transcripts = [f.read_text(encoding="utf-8") for f in sorted(session_transcript_dir.glob("*.txt"))]
            if not transcripts:
                continue
            transcript_text = "\n\n".join(transcripts)

            notes_dir = resolve_session_dir(notes_root, curr_project_code, target_date, sid)
            notes_text = ""
            if notes_dir.exists():
                notes_text = "\n\n".join([f.read_text(encoding="utf-8") for f in sorted(notes_dir.glob("*.txt"))])

            session_tag = f"{curr_project_code} / {sid}" if sid else curr_project_code
            print(f"\n==================== 專案場次：{session_tag} ====================")
            discussed_forms = detect_discussed_forms(
                transcript_text, notes_text, provider=effective_provider, model_spec=model_spec
            )

            if not discussed_forms:
                print("   ℹ️ 本次會議未偵測到需要產出或修改的具體表單規格。")
                continue

            print(f"   📋 本次會議共偵測到 {len(discussed_forms)} 張討論表單：{discussed_forms}")

            raw_paper_dir = sa_workspace_root / curr_project_code / "raw_paper_forms"
            active_sa_dir = sa_workspace_root / curr_project_code / "active_sa"
            raw_paper_dir.mkdir(parents=True, exist_ok=True)
            active_sa_dir.mkdir(parents=True, exist_ok=True)

            session_out_dir = resolve_session_dir(output_root, curr_project_code, target_date, sid)
            file_prefix = f"{target_date}_{sid}" if sid else target_date

            for form_name in discussed_forms:
                print(f"\n   ▶ 正在處理表單：【{form_name}】")
                existing_sa_file = find_matching_workspace_file(active_sa_dir, form_name)
                raw_paper_file = find_matching_workspace_file(raw_paper_dir, form_name)

                existing_sa_text = None
                raw_paper_text = None

                if existing_sa_file:
                    print(f"     • 偵測到既有最新版 SA：{existing_sa_file.name}（將執行增量改版更新）")
                    existing_sa_text = extract_docx_structured_text(existing_sa_file)
                elif raw_paper_file:
                    print(f"     • 偵測到原始紙本 Word：{raw_paper_file.name}（將解析紙本表格建立初版 V0.1）")
                    raw_paper_text = extract_docx_structured_text(raw_paper_file)
                else:
                    print("     • 未找到既有 SA 與紙本表單，將純依會議紀錄建立初版 V0.1")

                sa_spec = generate_or_update_form_sa(
                    form_name=form_name,
                    transcript_text=transcript_text,
                    notes_text=notes_text,
                    existing_sa_text=existing_sa_text,
                    raw_paper_text=raw_paper_text,
                    date_str=target_date,
                    provider=effective_provider,
                    model_spec=model_spec,
                    default_company_name=company_name_default,
                )

                safe_form_name = "".join([c for c in sa_spec.form_name if c.isalnum() or c in ('_', '-')]).strip() or form_name

                # [20261217] 修正原因：若同場次已存在同版號 SA 輸出檔，改以 _v2、_v3... 遞增保留，不覆蓋既有檔案
                base_out_stem = f"{file_prefix}_{safe_form_name}_SA_{sa_spec.version}"
                out_file = session_out_dir / f"{base_out_stem}.docx"
                if out_file.exists():
                    ver_idx = 2
                    while (session_out_dir / f"{base_out_stem}_v{ver_idx}.docx").exists():
                        ver_idx += 1
                    out_file = session_out_dir / f"{base_out_stem}_v{ver_idx}.docx"
                export_sa_docx(sa_spec, sa_template_path, out_file)
                print(f"     ✅ [當日產出完成] {out_file}")

                # [20261216] 修正原因：先寫入暫存檔再歸檔舊版並原子置換，避免寫檔中斷導致 active_sa 基準遺失
                active_out_file = active_sa_dir / f"{safe_form_name}_SA_{sa_spec.version}.docx"
                temp_active_file = active_sa_dir / f".tmp_{safe_form_name}_{datetime.datetime.now().strftime('%H%M%S%f')}.docx"
                export_sa_docx(sa_spec, sa_template_path, temp_active_file)
                if existing_sa_file and existing_sa_file.exists():
                    archived = archive_existing_sa_file(existing_sa_file, active_sa_dir)
                    if archived:
                        print(f"     📦 [舊版已備份] {archived.name}")
                if active_out_file.exists():
                    archive_existing_sa_file(active_out_file, active_sa_dir)
                temp_active_file.replace(active_out_file)
                print(f"     🔄 [最新版基準已同步] {active_out_file}")


if __name__ == "__main__":
    today_str = datetime.datetime.now().strftime("%Y%m%d")
    run_daily_sa_generation(today_str)