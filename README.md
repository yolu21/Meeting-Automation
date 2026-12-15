# Meeting-Automation（會議錄音與文件自動化流水線）

整合 Google 行事曆自動防斷線錄音、Gemini 多模態逐字稿轉錄、標準範本會議紀錄生成，以及 Google Sheets 工程師待辦自動派發的工作流工具。

## 專案目錄結構

```text
Meeting-Automation/
├── .env.example                    # 環境變數設定範本（請複製為 .env 並填入真實金鑰）
├── .gitignore                      # Git 忽略規則（已排除憑證、音檔、逐字稿與產出文件）
├── requirements.txt                # Python 套件清單
├── templates/                      # 標準 Word 文件範本區
│   └── meeting_template.docx       # 會議紀錄表格範本
├── src/
│   ├── step1_recorder.py           # Step 1：Google 行事曆連動自動錄音（含無聲警告與提早散會快捷鍵）
│   ├── step2_gemini_transcriber.py # Step 2：Gemini API 批次轉錄繁體中文逐字稿（按日期分資料夾）
│   └── step3_generate_docs.py      # Step 3：融合逐字稿與手打筆記，套版產出 .docx 並寫入 Google Sheets
├── recordings/                     # [本機忽略] 錄音檔存放區（YYYYMMDD）
├── transcripts/                    # [本機忽略] 語音逐字稿存放區（YYYYMMDD）
├── notes/                          # [本機忽略] 開會手打筆記存放區（YYYYMMDD）
└── outputs/                        # [本機忽略] 最終產出的會議紀錄與 SA 文件（YYYYMMDD）
```

# 快速安裝

```
python -m venv venv
.\venv\Scripts\activate
python -m pip install -r requirements.txt
```
