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

## 快速安裝與啟動（3 步驟）

### 1. 下載專案並安裝套件
git clone <你的Repo網址>
cd <專案資料夾名稱>
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt

### 2. 填入 API Key（無須手動建立任何資料夾）
複製 `.env.example` 為 `.env`（或直接啟動後編輯自動產生的 `.env`），填入以下必要資訊：
- `GEMINI_API_KEY`（或 `OPENAI_API_KEY`）
- `GOOGLE_ICS_URL`（若需自動監控日曆錄音）
- `GOOGLE_SHEET_ID`（若需同步待辦至 Google Sheets，並將憑證檔存為 `google_credentials.json`）

### 3. 啟動服務（系統會自動建立 recordings / transcripts / notes / outputs / sa_workspace）
- **啟動網頁工作台（同事上傳筆記、手動錄音、下載成品）：**
  python src/web_app.py
  啟動後開啟瀏覽器前往 `http://localhost:8000`（內網同事可連 `http://<主機電腦名稱>:8000`）。

- **啟動行事曆背景自動錄音（選用）：**
  python src/recorder.py

### 補充說明
- python-dateutil 與 pytz： 這兩個是 recurring-ical-events 解析 Google 日曆重複週期與時區（UTC / Asia/Taipei）時的關鍵相依套件，明確列出來可確保各種 Python 環境下都能順利安裝。

- Windows 專用套件備註： keyboard（全局快捷鍵）與 plyer（Windows 桌面通知）在 Windows 上可直接 pip install 使用；如果未來有人在 Linux 伺服器（純主機不插螢幕、不接麥克風）部署 web_app.py，sounddevice 需要系統層有 libportaudio2 套件，否則安裝時會報錯（Windows 則內建支援，完全不用額外處理）。