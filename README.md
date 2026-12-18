# 本院藥品交互作用比對查詢系統 (Hospital DDI Clinical Checker)

🌐 **線上版網址**：https://ad123654741-design.github.io/hospital-ddi-checker/

專為臨床藥師與處方評估打造的**單頁式 RWD 網頁應用**，整合本院完整品項表（北榮玉里分院 YL 現役 1,387 品項／含歷史停用共 5,614 品項）、Micromedex 分級標準交互作用知識庫（177 條核心規則，涵蓋西藥–西藥、中西藥與中藥十八反）及 **Google Sheets 後端資料庫**。

## 核心功能
- **本院品項即時模糊檢索**：支援依本院藥碼、健保碼、商品名、MDP 名、學名及中藥名搜尋，並可篩選現役／西藥／中藥／含停用(S)品項。
- **批次貼上醫囑解析**：直接貼上多筆 HIS 藥碼或品名（支援換行、逗號、分號、Tab），自動優先比對現役品項並預覽匯入。
- **Micromedex 分級標準呈現**：完整標示嚴重度（`Contraindicated` / `Major` / `Moderate` / `Minor`）、證據等級（`Excellent` / `Good` / `Fair`）、發作時間（`Rapid` / `Delayed`）、作用機轉、臨床處置建議與監測指標。
- **複方拆解與多重處方風險偵測**：自動辨識複方隱藏重複成分（如 `Traceton + Depyretin` 同含 Acetaminophen、`Jardiance DUO + Glucophage` 同含 Metformin），並主動警示 **Triple Whammy（三重腎擊）**、多重 QT 延長負荷、多重血清素與多重出血風險。
- **藥師評估專用複製工具**：支援單筆一鍵複製、勾選特定項目批次複製、複製全部與預覽微調，內建「HIS 照會精簡版」、「完整臨床評估版」、「條列摘要版」三種格式。
- **電腦／手機雙端零裁切與減捲動體驗**：
  - 電腦版採用雙欄獨立捲動工作台（`100dvh`）；
  - 手機版採用底部分頁 App Shell（`開立處方` / `比對結果` / `規則品項`），搭配精簡卡片模式大幅減少頁面滾動。

## Google Sheets 後端資料庫
- **試算表連結**：[本院藥品交互作用比對資料庫 (Hospital DDI DB)](https://docs.google.com/spreadsheets/d/1fJljVzv50TYyGkFrpDHQcI10soR3nn_CvfXHOLNgv_E/edit)
- **分頁結構**：
  1. `系統設定與版本` (`gid=0`)
  2. `交互作用規則庫` (`gid=244868625`)
  3. `本院現役品項表` (`gid=1132673221`)
  4. `成分分類對照表` (`gid=1430471811`)
- **雲端即時同步設定**：若需跨裝置即時抓取 Google Sheet 上修訂的新規則或新品項，請開啟上述試算表 → 點選右上角「共用」→ 設為「知道連結的任何人皆可檢視」，之後在網頁右上角點選「資料庫」→「立即從 Google Sheet 同步」即可（未公開或離線時仍會自動使用內建完整離線資料庫運作）。

## 檔案說明
- `index.html`：獨立完整網頁程式（可直接於瀏覽器開啟或部署至 GitHub Pages / 院內靜態主機）。
- `app_template.html`：前端原始碼樣板。
- `build_data.ps1` / `build_html.ps1`：品項與規則庫建置及網頁封裝腳本。
- `hospital_formulary.csv` & `data/`：由原始本院品項表轉出之結構化 CSV 與 JSON 資料。
