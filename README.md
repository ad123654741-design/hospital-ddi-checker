# 本院處方安全檢核系統｜北榮玉里分院

🌐 **線上版網址**：https://ad123654741-design.github.io/hospital-ddi-checker/

專為臨床藥師處方評估打造的單頁式 RWD 網頁應用，整合北榮玉里分院完整品項表、Micromedex 分級交互作用檢核、**腎功能劑量調整檢核**及 **Google Sheets 後端資料庫**。

## 核心功能
- **藥品交互作用比對（265 條規則）**：涵蓋 265 條 Micromedex／NIH／Liverpool 分級規則（含完整 Paxlovid/強效 CYP3A4 抑制劑、CYP2D6/1A2/2C19 抑制劑、身心神經專科、西藥–西藥、中西藥交互與中藥十八反），自動拆解複方隱藏重複成分並偵測 Triple Whammy、多重 QT / 血清素 / 出血風險負荷。
- **腎功能劑量調整檢核（155 條規則）**：逐一清查全院現役品項（涵蓋 328 項現役品項），完整呈現需依腎功能調量、設有劑量上限、具腎衰禁忌或特殊警訊之藥品（含 DOAC、抗感染、抗病毒、降血糖、降壓／ARB／利尿劑、泌尿科如 Silodosin/Alfuzosin/Mirabegron、清腸劑如 Bowklean/Evac、骨鬆如 Denosumab 2024 黑框警訊／雙磷酸鹽、身心／神經科如 Lithium/Phenytoin Free 濃度/Valproate/Sulpiride/Amisulpride/Paliperidone/Brexpiprazole/Lurasidone/Acamprosate/Gabapentinoids 等），完整列出正常基準、分級區間（`50–89` / `30–49` / `15–29` / `<15`）與血液透析（HD）調整建議，並支援輸入病人 `CrCl / eGFR` 數值即時標亮對應區間。
- **藥師評估一鍵複製**：交互作用與腎功能調整皆支援單筆複製、勾選批次複製、複製全部與預覽微調（HIS 照會精簡版／完整評估版）。
- **電腦／手機專屬介面優化**：電腦版雙欄獨立捲動工作台（`100dvh`）；手機版三頁式底部分頁 App Shell（`處方醫囑` / `交互作用` / `腎功調整`），大幅減少捲動並確保零框線裁切。

## Google Sheets 後端資料庫
- **試算表連結**：[本院藥品交互作用比對資料庫 (Hospital DDI DB)](https://docs.google.com/spreadsheets/d/1fJljVzv50TYyGkFrpDHQcI10soR3nn_CvfXHOLNgv_E/edit)
- **分頁結構**：`系統設定與版本` (`gid=0`)、`交互作用規則庫` (`gid=244868625`)、`本院現役品項表` (`gid=1132673221`)、`成分分類對照表` (`gid=1430471811`)、`腎功能調整規則庫` (`gid=854451865`)。
