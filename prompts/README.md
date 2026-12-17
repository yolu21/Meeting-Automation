# Prompt 集中管理說明（`prompts/`）

本資料夾集中管理系統內所有 AI Prompt。**修改任何 `.md` 檔並存檔後，下一次執行任務就會立即生效，無須重啟程式。**

> ⚠️ 修改時請保留雙大括號變數（例如 `{{notes_text}}`、`{{processed_transcript}}`），程式在執行時會自動將實際會議內容填入這些位置。單大括號 `{...}` 可自由書寫，不會造成程式錯誤。

---

## 檔案清單與用途

| 檔案名稱 | 使用模組 | 用途說明 | 可用佔位符變數 |
| :--- | :--- | :--- | :--- |
| `meeting_minutes.md` | `generate_docs.py` | **會議紀錄與工程師待辦主 Prompt**（已內建手打筆記 100% 潤飾保留、逐字稿補漏、待客戶提供彙整、去發言人與去來源、禁止手打編號等所有限制） | `{{project_name}}`, `{{custom_instruction}}`, `{{notes_text}}`, `{{processed_transcript}}` |
| `meeting_chunk_digest.md` | `generate_docs.py` | 長會議逐字稿分段提煉 Prompt | `{{custom_instruction}}`, `{{chunk_text}}` |
| `transcribe_gemini.md` | `transcribe_audio.py` | Gemini 語音轉繁體中文逐字稿規範 | （無） |
| `transcribe_openai.md` | `llm_provider.py` | OpenAI Whisper 語音轉錄提示詞 | （無） |
| `llm_structured_system.md` | `llm_provider.py` | OpenAI 結構化 JSON 解析 System Prompt | （無） |
| `sa_detect_forms.md` | `generate_sa.py` | SA 階段一：辨識本次會議討論的 BPM 表單清單 | `{{notes_text}}`, `{{transcript_text}}` |
| `sa_spec_main.md` | `generate_sa.py` | SA 階段二：表單 SA 規格書生成主 Prompt | `{{form_name}}`, `{{mode_instruction}}`, `{{fallback_company}}`, `{{notes_text}}`, `{{transcript_text}}` |
| `sa_mode_update.md` | `generate_sa.py` | SA 執行模式片段：既有最新版 SA 增量改版 | `{{formatted_date}}`, `{{existing_sa_text}}` |
| `sa_mode_raw_paper.md` | `generate_sa.py` | SA 執行模式片段：原始紙本 Word 建立初版 V0.1 | `{{formatted_date}}`, `{{raw_paper_text}}` |
| `sa_mode_from_scratch.md` | `generate_sa.py` | SA 執行模式片段：純依會議紀錄與筆記建立初版 V0.1 | `{{form_name}}`, `{{formatted_date}}` |

---

## 進階用法（選用）

- 可於 `.env` 設定 `PROMPTS_DIR` 指向公司 NAS 或其他集中目錄，讓多台電腦共用同一套 Prompt。
- 可於 `config/projects.json` 針對特定專案設定 `"meeting_prompt_file": "你的專屬prompt.md"`（放於 `prompts/` 目錄下），覆寫預設的 `meeting_minutes.md`。
