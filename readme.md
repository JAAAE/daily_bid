# Daily Bid (每日標案自動爬取與視覺化系統)

[![Python](https://img.shields.io/badge/Python-3.11%2B-blue.svg)](https://www.python.org/)
[![Streamlit](https://img.shields.io/badge/Streamlit-1.28%2B-FF4B4B.svg)](https://streamlit.io/)
[![Plotly](https://img.shields.io/badge/Plotly-Interactive%20Charts-3F4F75.svg)](https://plotly.com/python/)
[![GitHub Actions](https://img.shields.io/badge/Automation-GitHub%20Actions-blueviolet.svg)](https://github.com/features/actions)

**Daily Bid** 是一套針對測繪、空間資訊與地理資訊領域打造的政府電子採購網「決標公告」自動爬取與視覺化儀表板系統。系統透過 GitHub Actions 定期抓取最新決標標案、清洗並彙整至 Excel，再由 **Streamlit + Plotly** 提供檢索、匯出與互動式圖表分析介面。

---

## 系統架構與功能亮點

- **自動化標案爬蟲 (`crawler.py`)**：
  - 透過開放資料 API（`pcc-api.openfun.app`）自動抓取政府電子採購網決標公告。
  - 自動依據既有檔案最後更新日期補齊工作日資料，並進行關鍵字標記（測繪、空間資訊、測量、製圖、圖資、地圖、地形、測製、地理資訊、監審、光達、點雲、模型、建模）與縣市分區整理。
- **Streamlit 視覺化儀表板 (`app.py`)**：
  - **KPI 統計指標**：即時呈現篩選後標案數量、總決標預算規模與資料最後更新日期。
  - **多條件篩選與匯出**：支援區域篩選、主要關鍵字篩選、標案名稱／機關自由文字搜尋、分頁瀏覽，並可一鍵下載篩選結果為 Excel（`.xlsx`）。
  - **Plotly 互動式圖表分析**：
    - 每月決標件數與總預算趨勢圖
    - 各區域決標預算分佈（甜甜圈圖）
    - 關鍵字出現頻率排行
    - 招標機關 Top 10 排行（可切換依總預算或依標案數）
- **GitHub Actions 排程自動化 (`.github/workflows/daily_crawl.yml`)**：
  - 每週一至週五台灣時間晚上 20:17（`17 12 * * 1-5` UTC，避開整點排程尖峰與週末）自動執行爬蟲，並將更新後的 Excel 自動 commit 與 push 回儲存庫。
- **數據儲存 (`data/`)**：
  - 將彙整資料以「全部彙整」及各區域分頁儲存於 `data/採購網_決標彙整.xlsx`。
- **DevContainer 支援 (`.devcontainer/`)**：
  - 內建開發環境設定，支援 VS Code / GitHub Codespaces 快速啟動。

---

## 專案結構

```text
daily_bid/
├── .devcontainer/
│   └── devcontainer.json          # VS Code DevContainer 開發環境設定
├── .github/
│   └── workflows/
│       └── daily_crawl.yml        # GitHub Actions 平日排程自動爬取
├── data/
│   └── 採購網_決標彙整.xlsx        # 標案數據儲存檔 (Excel 格式)
├── app.py                         # Streamlit + Plotly 視覺化 Web 介面
├── crawler.py                     # 決標標案爬蟲與清洗邏輯
├── requirements.txt               # Python 依賴套件清單
└── readme.md                      # 專案說明文件
```

---

## 本機執行方式

1. 安裝相依套件：

   ```bash
   pip install -r requirements.txt
   ```

2. （選用）手動執行爬蟲更新資料：

   ```bash
   python crawler.py
   ```

3. 啟動 Streamlit 儀表板：

   ```bash
   streamlit run app.py
   ```
