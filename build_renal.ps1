# ==============================================================================
# Renal Dose Adjustment Knowledge Base Builder (北榮玉里分院完整品項對應)
# Generates data/renal_rules.csv and merges renal rules into embedded_bundle.json
# ==============================================================================
$ErrorActionPreference = "Stop"

$workDir = "c:\Users\Administrator\.gemini\antigravity\scratch\hospital-ddi-checker"
$dataDir = Join-Path $workDir "data"
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

function New-RenalRule(
  $id, $name, $re, $cat, $metric, $risk, $badge,
  $normal, $t50, $t30, $t15, $tlt15, $hd, $notes, $ref
) {
  [PSCustomObject]@{
    renal_id        = $id
    drug_name       = $name
    match_re        = $re
    category        = $cat
    metric          = $metric
    risk_level      = $risk
    avoid_threshold = $badge
    normal_dose     = $normal
    tier_50_89      = $t50
    tier_30_49      = $t30
    tier_15_29      = $t15
    tier_lt15       = $tlt15
    hd_dose         = $hd
    clinical_notes  = $notes
    reference       = $ref
  }
}

$renalRules = @(
  # ======================== 抗凝血劑 (Anticoagulants) ========================
  (New-RenalRule 'REN-001' 'Apixaban (Eliquis 艾必克凝)' '\bapixaban\b|\beliquis\b' '抗凝血' 'CrCl' 'High' 'SCr≥1.5 併雙條件減半' `
    'NVAF: 5 mg BID；VTE 治療: 10 mg BID×7天後 5 mg BID' `
    '依常規劑量（符合以下任 2 項則降為 2.5 mg BID：年齡 ≥80 歲、體重 ≤60 kg、SCr ≥1.5 mg/dL）' `
    'NVAF: 5 mg BID（若符合上述任 2 項條件或單獨 SCr ≥1.5 且併年齡≥80/體重≤60 則改 2.5 mg BID）' `
    'CrCl 15–29: 臨床實務多採 2.5 mg BID（台灣/FDA 仿單仍依 ABC 條件評估，但出血風險顯著升高須審慎）' `
    'CrCl <15 (未透析): 缺乏充分臨床證據，建議避免使用或改 Warfarin' `
    'HD 穩定透析 NVAF：FDA 仿單可考慮 5 mg BID（若年齡 ≥80 或體重 ≤60 kg 則 2.5 mg BID）；臨床實務多偏向 2.5 mg BID 並嚴密觀察出血（不可透析清除）' `
    '腎臟排除比例約 27%（DOAC 中最低）；使用前須確認血紅素、腎功能及出血風險。' 'FDA Label / EHRA NOAC Guide / Lexicomp'),

  (New-RenalRule 'REN-002' 'Rivaroxaban (Xarelto 拜瑞妥)' '\brivaroxaban\b|\bxarelto\b' '抗凝血' 'CrCl' 'High' 'CrCl ≤50 需減量／<15 禁用' `
    'NVAF (CrCl >50): 20 mg QD 隨餐服用；VTE 初始: 15 mg BID×21天後 20 mg QD' `
    'CrCl >50: 維持標準劑量（15–20 mg 務必隨餐服用以確保吸收）' `
    'NVAF (CrCl 15–50): 減量為 15 mg QD 隨餐服用；VTE (CrCl 30–49): 維持常規但慎用（CrCl 15–29 視出血風險可考慮維持期減至 15 mg QD）' `
    'NVAF (CrCl 15–29): 15 mg QD 隨餐，並密集監測出血與腎功能；VTE 建議避免使用' `
    'CrCl <15: 禁止使用（避免使用）' `
    '不建議用於血液透析患者（蛋白結合率高，無法透析清除）。' `
    '15 mg 與 20 mg 錠劑必須隨餐服用；每年至少追蹤 CrCl 1 次（CrCl <60 者每 3–6 個月追蹤）。' 'TFDA 仿單 / EHRA NOAC Guide'),

  (New-RenalRule 'REN-003' 'Edoxaban (Lixiana 里先安)' '\bedoxaban\b|\blixiana\b' '抗凝血' 'CrCl' 'High' 'CrCl 15–50 減半／<15 或 >95 避免' `
    'NVAF / VTE (CrCl 51–95): 60 mg QD（若體重 ≤60 kg 或併用強效 P-gp 抑制劑亦減為 30 mg QD）' `
    'NVAF 注意：CrCl >95 mL/min 療效顯著下降，FDA 仿單不建議使用！CrCl 51–95 使用 60 mg QD' `
    'CrCl 15–50: 減半為 30 mg QD' `
    'CrCl 15–29: 30 mg QD（須嚴密評估出血風險）' `
    'CrCl <15: 禁止／避免使用' `
    '不建議用於血液透析患者（透析幾乎不清除）。' `
    '同時留意「高腎功能警訊」(NVAF 若 CrCl >95 血栓保護力較差) 與低體重 (≤60 kg) 減量條件。' 'FDA Label / EHRA NOAC Guide'),

  (New-RenalRule 'REN-004' 'Dabigatran (Pradaxa 普栓達)' '\bdabigatran\b|\bpradaxa\b' '抗凝血' 'CrCl' 'High' 'CrCl <30 禁用' `
    'NVAF (CrCl >50): 150 mg BID（≥80 歲或高出血風險/併用 Verapamil 改 110 mg BID）' `
    'CrCl >50: 150 mg BID 或 110 mg BID（依年齡與出血風險）' `
    'CrCl 30–50: 建議 110 mg BID（高出血風險或併用 P-gp 抑制劑如 Dronedarone/Ketoconazole 應避免或減量）' `
    'CrCl <30: 禁止使用！（約 80% 經腎排除，蓄積極易引發致命大出血）' `
    'CrCl <15: 絕對禁止使用' `
    '禁忌用於血液透析患者（若發生過量出血，可給予解毒劑 Idarucizumab 或緊急血液透析約可移除 50–60%）。' `
    'DOAC 中腎臟依賴度最高 (80%)；切勿打開膠囊以免生體可用率暴增 75%。' 'TFDA 仿單 / EHRA NOAC Guide'),

  (New-RenalRule 'REN-005' 'Enoxaparin (Clexane 克立生)' '\benoxaparin\b|\bclexane\b' '抗凝血' 'CrCl' 'High' 'CrCl <30 減量為 QD' `
    '治療劑量 (CrCl ≥30): 1 mg/kg SC Q12H；預防血栓: 40 mg SC QD' `
    'CrCl ≥50: 無須調整' `
    'CrCl 30–49: 無須常規減量，但蓄積出血風險上升，建議密切觀察出血徵象' `
    'CrCl 15–29: 治療劑量減為 1 mg/kg SC Q24H (每日一次)；預防劑量減為 20–30 mg SC QD' `
    'CrCl <15: 建議避免使用，優先改用普通肝素 (UFH)；若必用須減量並監測 Anti-Xa 活性' `
    '血液透析患者建議改用 UFH（不被透析清除，極易蓄積造成嚴重出血）。' `
    '使用超過 3–5 天或腎功能波動時，建議追蹤血紅素、血小板及 Anti-Xa 濃度（給藥後 4 小時峰值）。' 'FDA Label / CHEST Guidelines'),

  # ======================== 內分泌 / 糖尿病 (Endocrine & Diabetes) ========================
  (New-RenalRule 'REN-006' 'Metformin (庫魯化 / 含 Metformin 複方)' '\bmetformin\b|\bglucophage\b|\bc\.t\.l\.|\btrajenta duo\b|\bjardiance duo\b|\bsita-x\b|\bjanumet\b|\bamamet\b|\bglimet\b|\bamaryl m\b|\blodiglit\b|\bactosmet\b|\bxigduo\b' '內分泌/代謝' 'eGFR' 'High' 'eGFR <30 禁用／30–44 減半' `
    'eGFR ≥60: 500–850 mg BID–TID（一般劑型每日最高劑量 3000 mg；XR 緩釋劑型最大 2000 mg/日）' `
    'eGFR 45–59: 可維持原劑量（建議每日 ≤2000 mg），每 3–6 個月追蹤 eGFR' `
    'eGFR 30–44: 不建議新起始使用！若原本已使用，應將劑量減半（最大上限 1000 mg/日），並每 3 個月監測腎功能' `
    'eGFR <30: 絕對禁止使用！（高風險引發致命性乳酸中毒）' `
    'eGFR <15: 絕對禁止使用' `
    '禁忌用於血液透析患者。' `
    '含 Metformin 複方錠（Jardiance DUO、Trajenta DUO、Sita-X、Amamet、Glimet、Lodiglit）均須同步遵守此規範！急性脫水、敗血症、缺氧或顯影劑檢查時應暫停。' 'TFDA 台灣仿單 / KDIGO 2024 / ADA 2025'),

  (New-RenalRule 'REN-007' 'Sitagliptin (Januvia / Sita-X)' '\bsitagliptin\b|\bjanuvia\b|\bsita-x\b|\bjanumet\b' '內分泌/代謝' 'eGFR' 'Standard' 'eGFR <45 需減量' `
    'eGFR ≥45: 100 mg QD' `
    'eGFR 45–89: 無須調整 (100 mg QD)' `
    'eGFR 30–44: 減半為 50 mg QD（注意複方 Sita-X 50/500 每日限 1 顆，並確認 Metformin 門檻）' `
    'eGFR 15–29: 減量為 25 mg QD' `
    'eGFR <15: 25 mg QD' `
    'HD: 25 mg QD（與透析時間無關，透析清除量極低）。' `
    '若患者腎功能持續波動，可考慮改用不須依腎功能調量之 Linagliptin (Trajenta 5 mg QD)。' 'FDA Label / KDIGO 2024'),

  (New-RenalRule 'REN-008' 'Alogliptin (Nesina 奈西拿)' '\balogliptin\b|\bnesina\b' '內分泌/代謝' 'CrCl' 'Standard' 'CrCl <60 需減量' `
    'CrCl ≥60: 25 mg QD' `
    'CrCl 50–59: 12.5 mg QD' `
    'CrCl 30–49: 12.5 mg QD' `
    'CrCl 15–29: 6.25 mg QD' `
    'CrCl <15: 6.25 mg QD' `
    'HD: 6.25 mg QD（與透析時間無關）。' `
    '本院品項為 25 mg 錠劑，若需減量至 12.5/6.25 mg 請評估剝半可行性或改換 Linagliptin。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-009' 'Empagliflozin (Jardiance / Glyxambi / Jardiance DUO)' '\bempagliflozin\b|\bjardiance\b|\bglyxambi\b' '內分泌/代謝' 'eGFR' 'Standard' 'eGFR <20 不建議起始' `
    '控糖 / 心腎保護: 10 mg QD（控糖可增至 25 mg QD）' `
    'eGFR ≥45: 10–25 mg QD（控糖與心腎保護皆具完整療效）' `
    'eGFR 30–44: 控糖療效減弱但仍具強力心腎保護，建議 10 mg QD（複方 Jardiance DUO 須同時注意 Metformin 上限！）' `
    'eGFR 20–29: 可起始或續用 10 mg QD 作為 CKD/心衰竭心腎保護（控糖效果有限；eGFR <20 不建議新起始，若已使用可續用至進入透析）' `
    'eGFR <20: 不建議新起始使用；若原已服用可續用至開始透析' `
    '進入常規透析 (HD/PD) 後應停用。' `
    '起始用藥後 2–4 週內 eGFR 短暫微降 ≤30% 屬正常血流動力學反應，非急性腎傷害；衛教防脫水與生殖泌尿道感染。' 'KDIGO 2024 / FDA Label'),

  (New-RenalRule 'REN-010' 'Dapagliflozin (Forxiga 福適佳)' '\bdapagliflozin\b|\bforxiga\b|\bxigduo\b' '內分泌/代謝' 'eGFR' 'Standard' 'eGFR <25 不建議起始' `
    '控糖 / 心衰竭 / CKD 保護: 10 mg QD' `
    'eGFR ≥45: 10 mg QD' `
    'eGFR 30–44: 10 mg QD（控糖效果減弱，但 CKD 與心衰竭保護證據明確）' `
    'eGFR 25–29: 可起始 10 mg QD 供心腎保護；eGFR <25 不建議新起始（原已服用者可續用至透析）' `
    'eGFR <25: 不建議新起始使用；進入透析時停用' `
    '禁忌用於血液透析患者。' `
    '急性感染、手術前 3 天、禁食脫水或疑似正常血糖酮酸中毒 (euDKA) 時應暫停。' 'KDIGO 2024 / FDA Label'),

  (New-RenalRule 'REN-011' 'Glimepiride / Gliclazide (磺醯脲類)' '\bglimepiride\b|\bamaryl\b|\bamamet\b|\bglimet\b|\bgliclazide\b|\bdiamicron\b|\bkludone\b' '內分泌/代謝' 'eGFR' 'High' 'eGFR <30 避免／防嚴重低血糖' `
    'Glimepiride: 1–4 mg QD (Max 8 mg)；Gliclazide MR: 30–120 mg QD' `
    'eGFR 45–59: 維持低起始劑量並監測血糖' `
    'eGFR 30–44: Glimepiride 由 1 mg QD 起始並緩慢調量；Gliclazide MR 須謹慎減量（活性代謝物蓄積風險）' `
    'eGFR <30: 建議避免使用！改選 Glipizide、Repaglinide、Linagliptin 或調整劑量之胰島素' `
    'eGFR <15: 禁止／避免使用（極高風險引發遷延性嚴重低血糖）' `
    '血液透析患者應避免使用。' `
    '若腎功能不佳且須使用磺醯脲類，Glipizide (Minidiab) 無活性腎排泄代謝物，相對較安全。' 'KDIGO 2024 / Lexicomp'),

  (New-RenalRule 'REN-012' 'Acarbose / Miglitol (α-葡萄糖苷酶抑制劑)' '\bacarbose\b|\bglucobay\b|\bdeglu\b|\bmiglitol\b|\bmigbose\b' '內分泌/代謝' 'eGFR' 'High' 'CrCl <25 或 SCr >2 避免' `
    'Acarbose: 50–100 mg TID 隨餐第一口服用' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整（留意 SCr 是否 >2.0 mg/dL）' `
    'CrCl <25 或 SCr >2.0 mg/dL: 仿單不建議使用（原藥與代謝物血中濃度顯著累積）' `
    'CrCl <15: 避免使用' `
    '不建議用於血液透析患者。' `
    '併用其他降血糖藥若發生低血糖，須補充純葡萄糖而非蔗糖。' 'FDA Label / Lexicomp'),

  # ======================== 抗菌 / 抗黴菌 (Antibiotics & Antifungals) ========================
  (New-RenalRule 'REN-013' 'Vancomycin (萬古黴素)' '\bvancomycin\b|\bu-vanco\b|\bvanco\b|\bvancocin\b' '抗菌/抗黴菌' 'CrCl' 'High' 'CrCl <50 延長間隔／須 TDM' `
    'CrCl >50: 15–20 mg/kg IV Q8–12H（重症負荷劑量 25–30 mg/kg，不受腎功能限制）' `
    'CrCl 50–89: 15–20 mg/kg IV Q12H（依 AUC/MIC 400–600 或谷濃度 10–20 mcg/mL 調整）' `
    'CrCl 30–49: 15 mg/kg IV Q24H（給完負荷劑量後依 TDM 調整）' `
    'CrCl 15–29: 15 mg/kg IV Q24–48H（強烈建議抽血確認谷濃度 <15–20 後再給次劑）' `
    'CrCl <15 (未透析): 負荷劑量 15–25 mg/kg×1，之後依血中濃度 (Random/Trough) 決定再給藥時機' `
    'HD (高通量透析器): 負荷 20–25 mg/kg，之後每次透析後給予維持劑量 500–750 mg (或 7.5–10 mg/kg)，透析前監測谷濃度目標 15–20 mcg/mL。' `
    '靜脈輸注速率不可超過 10–15 mg/min（每 1g 至少滴注 60 分鐘）；避免併用 Piperacillin/Tazobactam、NSAIDs 或 Aminoglycosides。' 'IDSA/ASHP 2020 Vancomycin Guidelines / Sanford'),

  (New-RenalRule 'REN-014' 'Teicoplanin (太古黴素)' '\bteicoplanin\b|\bteiyu\b|\btargocid\b|\bteicod\b' '抗菌/抗黴菌' 'CrCl' 'Standard' '第 4 天起依 CrCl 減量' `
    '負荷劑量 (前 3 劑 Q12H): 6–12 mg/kg（不受腎功能影響）；維持劑量: 6–12 mg/kg QD' `
    'CrCl ≥80: 無須調整' `
    'CrCl 30–80: 前 3 天負荷劑量照常；第 4 天起維持劑量減半（改為 50% 劑量 QD 或原劑量 Q48H）' `
    'CrCl <30: 前 3 天負荷劑量照常；第 4 天起維持劑量降為原劑量之 1/3（改為 1/3 劑量 QD 或原劑量 Q72H）' `
    'CrCl <15: 同 CrCl <30，第 4 天起改原劑量 Q72H' `
    'HD: 第 4 天起改為原劑量 Q72H（Teicoplanin 不被血液透析移除，不須透析後補打）。' `
    '半衰期極長，腎衰竭調整從「療程第 4 天」開始，切勿調降前 3 劑負荷劑量！' 'TFDA 仿單 / Sanford Guide'),

  (New-RenalRule 'REN-015' 'Meropenem (美平 / Meroxin)' '\bmeropenem\b|\bmeroxin\b|\bmepenem\b|\bmepem\b|\bmeropem\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl ≤50 需減量／延長間隔' `
    'CrCl >50: 1 g IV Q8H（腦膜炎/重症綠膿桿菌 2 g IV Q8H；一般感染 500 mg Q8H）' `
    'CrCl >50: 無須調整' `
    'CrCl 26–50: 維持單次劑量，間隔延長為 Q12H（例：1 g IV Q12H；腦膜炎 2 g Q12H）' `
    'CrCl 10–25: 單次劑量減半且間隔延長為 Q12H（例：500 mg IV Q12H；腦膜炎 1 g Q12H）' `
    'CrCl <10: 單次劑量減半且間隔延長為 Q24H（例：500 mg IV Q24H）' `
    'HD: 500 mg IV Q24H（重症可 1 g Q24H），透析日務必安排於「血液透析結束後」給藥（透析約移除 50%）。' `
    '中樞神經蓄積風險較 Imipenem 低，但嚴重腎衰竭未調量仍可能誘發癲癇；禁止併用 Valproate！' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-016' 'Ertapenem (Invanz 益滿治)' '\bertapenem\b|\binvanz\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl ≤30 減半為 500mg QD' `
    'CrCl >30: 1 g IV/IM Q24H' `
    'CrCl >30: 無須調整' `
    'CrCl 31–49: 無須調整 (1 g Q24H)' `
    'CrCl ≤30: 減半為 500 mg IV/IM Q24H' `
    'CrCl <15: 500 mg IV/IM Q24H' `
    'HD: 500 mg IV Q24H；若於血液透析前 6 小時內給藥，須於透析後追加補充 150 mg（建議排在透析後給藥即可免補打）。' `
    '腎功能不全患者未減量易引發中樞神經毒性（譫妄、幻覺、抽搐）；不具抗綠膿桿菌活性。' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-017' 'Imipenem/Cilastatin (±Relebactam / Recarbrio)' '\bimipenem\b|\bimipemen\b|\brecarbrio\b|\btienam\b' '抗菌/抗黴菌' 'CrCl' 'High' 'CrCl <60 需調量／防癲癇' `
    'CrCl ≥90: 500 mg IV Q6H（Recarbrio: 1.25 g IV Q6H）' `
    'CrCl 60–89: 400–500 mg IV Q6–8H（Recarbrio: 1 g IV Q6H）' `
    'CrCl 30–59: 250–500 mg IV Q8H（Recarbrio: 0.75 g IV Q6H）' `
    'CrCl 15–29: 250 mg IV Q12H（Recarbrio: 0.5 g IV Q6H）' `
    'CrCl <15: 除非 48 小時內進入血液透析，否則不建議使用（癲癇風險極高）' `
    'HD: 250 mg IV Q12H（重症 500 mg Q12H），透析後給藥（Recarbrio: 0.5 g Q6H，透析後給藥）。' `
    'Carbapenem 類中誘發癲癇風險最高，務必嚴格依實際體重與 CrCl 調量；禁止併用 Valproate！' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-018' 'Cefepime (Cefemax / Antifect 西菲平)' '\bcefepime\b|\bcefemax\b|\bantifect\b|\bcefim\b' '抗菌/抗黴菌' 'CrCl' 'High' 'CrCl ≤60 需減量／防腦病變' `
    'CrCl >60: 一般 1–2 g IV Q12H；嗜中性白血球低下發燒/重症綠膿桿菌 2 g IV Q8H' `
    'CrCl 50–60: 2 g Q8H → 2 g Q12H；2 g Q12H → 2 g Q24H' `
    'CrCl 30–60: 重症 2 g IV Q12H；中度感染 1–2 g IV Q24H' `
    'CrCl 11–29: 重症 1–2 g IV Q24H；中度感染 500 mg–1 g IV Q24H' `
    'CrCl ≤10: 重症 1 g IV Q24H（首劑負荷 1–2 g）；一般感染 500 mg IV Q24H' `
    'HD: 首劑 1 g，之後 500 mg–1 g IV Q24H（重症/嗜中性白血球低下發燒 1 g Q24H），務必於透析後給藥（或每週三次透析後給 2 g）。' `
    '高警訊：未依腎功能調量極易引發「Cefepime 相關神經毒性/非痙攣性癲癇重積」(意識模糊、肌陣攣、昏迷)！' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-019' 'Ceftazidime (±Avibactam / Zavicefta)' '\bceftazidime\b|\bsintum\b|\bzavicefta\b|\btatumcef\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl ≤50 需調整' `
    'CrCl >50: Ceftazidime 1–2 g IV Q8H；Zavicefta 2.5 g IV Q8H (輸注 2 小時)' `
    'CrCl >50: 無須調整' `
    'CrCl 31–50: Ceftazidime 1–2 g IV Q12H；Zavicefta 1.25 g IV Q8H' `
    'CrCl 16–30: Ceftazidime 1–2 g IV Q24H；Zavicefta 0.94 g IV Q12H' `
    'CrCl ≤15: Ceftazidime 500 mg–1 g IV Q24–48H；Zavicefta (CrCl 6–15) 0.94 g Q24H，(CrCl ≤5) 0.94 g Q48H' `
    'HD: Ceftazidime 負荷 1 g，之後每次透析後 1 g（或 1 g Q48H）；Zavicefta 0.94 g Q24–48H 透析後給藥。' `
    '腎功能恢復初期（尤於敗血症 AKI）須每日追蹤 CrCl 並及時調回全量，避免劑量不足導致治療失敗。' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-020' 'Cefazolin (Veterin 頭孢唑林)' '\bcefazolin\b|\bveterin\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl <35 延長間隔' `
    'CrCl ≥35: 1–2 g IV Q8H' `
    'CrCl ≥50: 無須調整' `
    'CrCl 35–49: 維持 1–2 g IV Q8H（CrCl 11–34 則減為 1 g IV Q12H）' `
    'CrCl 11–34: 1 g IV Q12H（重症 2 g Q12H）' `
    'CrCl ≤10: 500 mg–1 g IV Q24H' `
    'HD: 每次血液透析後給予 2 g IV（週一/三 2 g、週五 3 g，可維持整週有效血中濃度！）。' `
    '血液透析患者三週次透析後 2g-2g-3g 方案實務極為便利且具良好臨床療效。' 'Sanford Guide / Lexicomp'),

  (New-RenalRule 'REN-021' 'Cefuroxime (注射劑 750mg)' '\bcefuroxime\b|\bfuroxime\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl ≤20 延長間隔' `
    'CrCl >20: 750 mg–1.5 g IV Q8H' `
    'CrCl >20: 無須調整' `
    'CrCl 30–49: 無須調整 (750 mg–1.5 g Q8H)' `
    'CrCl 10–20: 750 mg IV Q12H' `
    'CrCl <10: 750 mg IV Q24H' `
    'HD: 750 mg IV Q24H，於每次血液透析結束後給藥。' `
    '口服 Cefuroxime axetil 於 CrCl ≥30 無須調量，CrCl <30 改 Q24H。' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-022' 'Cefmetazole (Cefe 世伏)' '\bcefmetazole\b|\bcefe\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl <50 延長間隔' `
    'CrCl ≥50: 1–2 g IV Q8–12H' `
    'CrCl 50–89: 1–2 g IV Q12H' `
    'CrCl 30–49: 1–2 g IV Q16H' `
    'CrCl 10–29: 1–2 g IV Q24H' `
    'CrCl <10: 1–2 g IV Q48H' `
    'HD: 1–2 g IV Q48H，於血液透析結束後給藥。' `
    '含 NMTT 側鏈，腎功能不全併營養不良者易致維生素 K 缺乏與凝血延長 (INR 上升)。' 'Sanford Guide / Lexicomp'),

  (New-RenalRule 'REN-023' 'Cefadroxil / Cephalexin / Cefixime (口服頭孢菌素)' '\bcefadroxil\b|\bcephalexin\b|\bcefalexin\b|\bulexin\b|\bcefixime\b|\bcexime\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl <50 延長間隔' `
    'Cephalexin: 500 mg Q6H；Cefadroxil: 500 mg–1 g Q12H；Cefixime: 200 mg Q12H 或 400 mg QD' `
    'CrCl ≥50: 無須調整' `
    'CrCl 25–50: Cefadroxil 500 mg Q12H；Cephalexin 500 mg Q8–12H；Cefixime (CrCl 21–59) 減至 260–300 mg/日' `
    'CrCl 10–25: Cefadroxil 500 mg Q24H；Cephalexin 250–500 mg Q12H；Cefixime (CrCl ≤20) 200 mg QD' `
    'CrCl <10: Cefadroxil 500 mg Q36H；Cephalexin 250–500 mg Q24H；Cefixime 200 mg QD' `
    'HD: 透析日於透析後給藥（Cephalexin 250–500 mg Q12–24H；Cefadroxil 500 mg–1 g 透析後；Cefixime 200 mg QD）。' `
    '口服第一/三代頭孢菌素多經腎原型排泄，重度 CKD 須拉長給藥間隔以防蓄積。' 'Sanford Guide / Lexicomp'),

  (New-RenalRule 'REN-024' 'Ceftaroline (Zinforo) / Cefiderocol (Fetroja)' '\bceftaroline\b|\bzinforo\b|\bcefiderocol\b|\bfetroja\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl ≤50–60 需調整' `
    'Zinforo: 600 mg IV Q12H；Fetroja: 2 g IV Q8H (輸注 3 小時；CrCl ≥120 需增至 2 g Q6H！)' `
    'CrCl >50 (Zinforo) / CrCl 60–119 (Fetroja): 標準劑量（Fetroja 若 CrCl ≥120 須增量為 2 g Q6H）' `
    'CrCl 30–50 (Zinforo): 400 mg Q12H；CrCl 30–59 (Fetroja): 1.5 g Q8H' `
    'CrCl 15–29: Zinforo 300 mg Q12H；Fetroja 1 g Q8H' `
    'CrCl <15: Zinforo 200 mg Q12H；Fetroja 0.75 g Q12H' `
    'HD: Zinforo 200 mg IV Q12H（透析後給藥）；Fetroja 0.75 g IV Q12H（透析後給藥）。' `
    'Fetroja (Cefiderocol) 為少數高腎絲球過濾 (ARC, CrCl ≥120) 須「加量至 Q6H」之抗生素！' 'FDA Label / Sanford Guide'),

  (New-RenalRule 'REN-025' 'Piperacillin/Tazobactam (Tazocin / Betamycin)' '\bpiperacillin\b|\btazocin\b|\btapimycin\b|\bbetamycin\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl ≤40 需減量' `
    'CrCl >40: 一般感染 3.375 g Q6H 或 4.5 g Q8H；院內肺炎/綠膿桿菌 4.5 g IV Q6H' `
    'CrCl >40: 無須調整' `
    'CrCl 20–40: 一般感染 2.25 g IV Q6H；院內肺炎/綠膿桿菌 3.375 g IV Q6H（或 4.5 g Q8H）' `
    'CrCl <20: 一般感染 2.25 g IV Q8H；院內肺炎/綠膿桿菌 2.25 g IV Q6H' `
    'CrCl <15: 2.25 g IV Q8H（院內肺炎 2.25 g Q6H）' `
    'HD: 2.25 g IV Q12H（院內肺炎 2.25 g Q8H），另於每次透析後追加 0.75 g。' `
    '合併 Vancomycin 會顯著增加急性腎損傷風險；注意每 4.5 g 含鈉約 216–256 mg（心衰竭/水腫須留意）。' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-026' 'Ampicillin/Sulbactam (Unasyn / Sulampi) & Ampicillin' '\bampicillin\b|\bunasyn\b|\bsulampi\b|\bampolin\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl <30 延長間隔' `
    'CrCl ≥30: Unasyn 1.5–3 g IV Q6H；Ampicillin 1–2 g IV Q4–6H' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 維持標準間隔 (Q6H)' `
    'CrCl 15–29: Unasyn 1.5–3 g IV Q12H；Ampicillin 1–2 g IV Q8–12H' `
    'CrCl <15: Unasyn 1.5–3 g IV Q24H；Ampicillin 1–2 g IV Q12–24H' `
    'HD: Unasyn 1.5–3 g IV Q24H（於血液透析結束後給藥）。' `
    '治療 CRAB 重症高劑量 Sulbactam 方案須另依感染科指示權衡療效與癲癇風險。' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-027' 'Amoxicillin (±Clavulanate / Augmentin / Curam)' '\bamoxicillin\b|\bamoxil\b|\baugmentin\b|\bcuram\b|\bsoonmelt\b|\bsupercillin\b|\bamolin\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl <30 禁用 875mg 高劑量錠' `
    'CrCl ≥30: 500 mg Q8H 或 875/125 mg Q12H（注射 1.2 g IV Q8H）' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整' `
    'CrCl 10–29: 避免使用 875/125 mg 錠劑！改用 250–500 mg PO Q12H（注射首劑 1.2 g，之後 600 mg IV Q12H）' `
    'CrCl <10: 250–500 mg PO Q24H（注射 600 mg IV Q24H）' `
    'HD: 250–500 mg PO Q24H，透析日於透析結束後額外給予 1 劑。' `
    'CrCl <30 不可使用 875 mg 緩釋或高劑量複方錠，以免 Clavulanate/Amoxicillin 蓄積。' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-028' 'Penicillin G Sodium (水劑注射)' '\bpenicillin g\b|\bbenzylpenicillin\b|\bpcn g\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl <50 減量防神經毒性' `
    'CrCl ≥50: 2–4 MU IV Q4H（或總量 12–24 MU/日）' `
    'CrCl ≥50: 無須調整' `
    'CrCl 10–50: 減至原日劑量之 75%（例：2–3 MU IV Q4–6H）' `
    'CrCl 10–29: 減至原日劑量之 50–75%（間隔拉長至 Q6–8H）' `
    'CrCl <10: 減至原日劑量之 20–50%（例：1–2 MU IV Q6–8H；神經梅毒須特別謹慎調量）' `
    'HD: 依 CrCl <10 劑量給予，透析後補打 1 劑（註：IM 長效 Benzathine Penicillin G 不須腎調）。' `
    '每 1 MU Penicillin G Sodium 含鈉約 2 mEq；高劑量於腎衰竭蓄積會誘發抽搐與腦病變。' 'Sanford Guide / Lexicomp'),

  (New-RenalRule 'REN-029' 'Levofloxacin (Cravit / Vorotal 可樂必妥)' '\blevofloxacin\b|\bcravit\b|\bvorotal\b|\bleflodal\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl <50 需減量／延長間隔' `
    'CrCl ≥50: 高劑量 (肺炎/泌尿/綠膿桿菌) 750 mg Q24H；一般 500 mg Q24H' `
    'CrCl ≥50: 無須調整' `
    'CrCl 20–49: 750 mg 方案改「750 mg Q48H」；500 mg 方案改「首劑 500 mg，之後 250 mg Q24H」' `
    'CrCl 10–19: 750 mg 方案改「首劑 750 mg，之後 500 mg Q48H」；500 mg 方案改「首劑 500 mg，之後 250 mg Q48H」' `
    'CrCl <10: 同 CrCl 10–19 劑量（首劑 750 mg 後 500 mg Q48H，或首劑 500 mg 後 250 mg Q48H）' `
    'HD / CAPD: 首劑 750 mg 後 500 mg Q48H（一般感染首劑 500 mg 後 250 mg Q48H），透析後無須補打。' `
    '切記：CrCl 20–49 使用 750 mg 方案是拉長間隔為 Q48H，保留高尖峰濃度 (Cmax/MIC) 殺菌力！' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-030' 'Ciprofloxacin (Ciproxin 速博新)' '\bciprofloxacin\b|\bciproxin\b|\bciprocin\b|\bcinolone\b|\bsuperocin\b|\bseforce\b|\bciprogen\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl <30–50 需減量' `
    'CrCl ≥50: 口服 500–750 mg Q12H；注射 400 mg IV Q8–12H' `
    'CrCl ≥50: 無須調整' `
    'CrCl 30–50: 口服 250–500 mg Q12H（重症綠膿桿菌可 500 mg Q12H）；注射 400 mg IV Q12H' `
    'CrCl 15–29: 口服 250–500 mg Q18–24H；注射 400 mg IV Q24H' `
    'CrCl <15: 口服 250–500 mg Q24H；注射 200–400 mg IV Q24H' `
    'HD / PD: 口服 250–500 mg Q24H 或注射 200–400 mg IV Q24H，於透析後給藥。' `
    '腎功能不佳併用 Theophylline、Clozapine 或糖尿病藥時須加強監測中毒與低血糖。' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-031' 'TMP-SMX (Baktar / Bacide 撲菌特)' '\bco-trimoxazol|\bsulfamethoxazole|\btrimethoprim|\bbaktar\b|\bbacide\b|\bsevatrim\b|\bsulfacotrim\b' '抗菌/抗黴菌' 'CrCl' 'High' 'CrCl ≤30 減半／<15 避免' `
    'CrCl >30: 一般感染 1–2 顆 (SS 400/80mg) Q12H；PJP 治療 15–20 mg/kg/日 (TMP) 分 Q6–8H' `
    'CrCl >30: 無須調整' `
    'CrCl 30–49: 維持原劑量，但須於 3–5 天內追蹤血清鉀 (高血鉀風險極高！)' `
    'CrCl 15–29: 劑量減半（50% 標準劑量，例：1 顆 Q12H 或 2 顆 Q24H；PJP 前 48h 全量後減半）' `
    'CrCl <15: 仿單不建議使用（除非 PJP/Stenotrophomonas 別無選擇，須減量 50–75% 並嚴密監測血鉀與骨髓）' `
    'HD: 盡量避免；若必用為 5–10 mg/kg (TMP) Q24H，透析日於透析後給藥。' `
    'Trimethoprim 會抑制腎小管分泌肌酸酐使 SCr 偽性上升 10–20%，且會強烈引起高血鉀（尤併用 ACEI/ARB 時）！' 'Sanford Guide / Lexicomp'),

  (New-RenalRule 'REN-032' 'Aminoglycosides (Gentamicin / Amikacin / Kanamycin)' '\bgentamicin\b|\bv-genta\b|\bamikacin\b|\baminfec\b|\bkanamycin\b' '抗菌/抗黴菌' 'CrCl' 'High' 'CrCl <60 延長間隔／須 TDM' `
    'CrCl ≥60: Gentamicin 5–7 mg/kg Q24H (延長間隔) 或 1–1.7 mg/kg Q8H；Amikacin 15 mg/kg Q24H' `
    'CrCl 60–89: 標準延長間隔給藥 (Q24H) 並監測血中濃度' `
    'CrCl 40–59: 延長間隔至 Q36H（或改傳統分次並依 TDM 調量）' `
    'CrCl 20–39: 延長間隔至 Q48H；CrCl <20 改負荷劑量後依血中濃度決定次劑' `
    'CrCl <15: 給予單次負荷劑量（Gentamicin 1.5–2 mg/kg；Amikacin 5–7.5 mg/kg），之後完全依隨機血中濃度 (<1–2 或 <5 mcg/mL) 再給藥' `
    'HD: 每次血液透析後給予（Gentamicin 1–2 mg/kg；Amikacin 5–7.5 mg/kg），並於下次透析前抽血確認谷濃度。' `
    '具高度腎毒性與不可逆耳毒性；每日監測 SCr、尿量與血中濃度，避免併用 Vancomycin、Colistin 或高劑量 Furosemide。' 'Sanford Guide / Hartford Nomogram'),

  (New-RenalRule 'REN-033' 'Colistin (Colimycin / Locolin 克痢黴素)' '\bcolistin\b|\bcolistimethate\b|\bcolimycin\b|\blocolin\b' '抗菌/抗黴菌' 'CrCl' 'High' '依 CrCl 精準減量（國際指引）' `
    '負荷劑量: 9 MU (300 mg CBA) IV×1（不受腎功能影響！）；CrCl ≥80 維持: 9–10.9 MU/日 分 Q12H' `
    'CrCl 50–79: 維持劑量 6.6–9 MU/日 (220–300 mg CBA/日) 分 Q12H' `
    'CrCl 30–49: 維持劑量 5.8–6.6 MU/日 (195–220 mg CBA/日) 分 Q12H' `
    'CrCl 10–29: 維持劑量 4.4–5.3 MU/日 (145–175 mg CBA/日) 分 Q12H' `
    'CrCl <10: 維持劑量 3.9 MU/日 (130 mg CBA/日) 分 Q12H' `
    'HD: 負荷 9 MU，維持 3.9 MU/日 (130 mg CBA/日) 分 Q12H，另於每次透析日追加補充 1.2–1.5 MU (40–50 mg CBA)。' `
    '注意本院針劑單位換算（2 MU CMS ≈ 66.8 mg CBA）；高度腎毒性，務必核對負荷劑量並每日監測 SCr。' 'International Colistin Consensus Guidelines 2019'),

  (New-RenalRule 'REN-034' 'Daptomycin (Cubicin 救必辛)' '\bdaptomycin\b|\bcubicin\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl <30 改為 Q48H' `
    'CrCl ≥30: 皮膚軟組織 4–6 mg/kg IV Q24H；菌血症/心內膜炎 6–10 mg/kg IV Q24H' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整 (Q24H)' `
    'CrCl <30: 維持單次劑量 (4–10 mg/kg)，給藥間隔延長為 Q48H' `
    'CrCl <15: 單次劑量不變，間隔延長為 Q48H' `
    'HD: 4–10 mg/kg IV Q48H，於透析結束後給藥（若為週一/三/五透析後給藥，週五跨 72 小時間隔可將該劑量提高 50% 以維持療效）。' `
    '不可用於肺炎（會被肺泡表面張力素去活化）；至少每週監測血清 CK 值並暫停 Statins。' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-035' 'Clarithromycin (Klaricid 開羅理黴素)' '\bclarithromycin\b|\bklaricid\b|\bk-mycin\b|\bklarith\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl <30 劑量減半' `
    'CrCl ≥30: 250–500 mg Q12H' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整（惟併用強效 CYP3A4 抑制劑 Ritonavir/Atazanavir 時 CrCl 30–60 亦須減半！）' `
    'CrCl <30: 劑量減半（例：500 mg 改 250 mg Q12H，或 500 mg QD）' `
    'CrCl <15: 劑量減半（250 mg Q12H 或 250–500 mg QD）' `
    'HD: 250 mg Q12H 或 250–500 mg QD，透析後給藥。' `
    '強效 CYP3A4/P-gp 抑制劑且延長 QT；腎功能不全併用 Colchicine 屬絕對禁忌！' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-036' 'Fluconazole (Diflucan 泰復肯)' '\bfluconazole\b|\bdiflucan\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl ≤50 維持劑量減半' `
    'CrCl >50: 依適應症 100–400 mg (重症 800 mg) Q24H（陰道念珠菌單次 150 mg 不須調整）' `
    'CrCl >50: 無須調整' `
    'CrCl ≤50: 第 1 天給予完整負荷劑量 (100%)，第 2 天起維持劑量減半 (50%) Q24H' `
    'CrCl 15–29: 第 1 天完整負荷劑量，之後 50% 劑量 Q24H' `
    'CrCl <15: 第 1 天完整負荷劑量，之後 50% 劑量 Q24H' `
    'HD: 每次血液透析結束後給予「100% 完整單次劑量」（透析清除約 50%）；非透析日不須給藥（或 50% 劑量 Q24H）。' `
    '注意單次 150 mg 治療陰道念珠菌無須腎調整；多日療程才須於第 2 天減半。' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-037' 'Voriconazole (Vfend 黴飛 IV/PO)' '\bvoriconazole\b|\bvfend\b' '抗菌/抗黴菌' 'CrCl' 'High' 'CrCl <50 避免靜脈針劑(賦形劑蓄積)' `
    'IV: 負荷 6 mg/kg Q12H×2 後 4 mg/kg Q12H；口服: 負荷 400 mg Q12H×2 後 200 mg Q12H' `
    'CrCl ≥50: 口服與注射皆無須調整' `
    'CrCl <50: 【靜脈注射劑應避免！】因賦形劑 SBECD 環糊精蓄積於腎臟；請改用口服劑型（口服生體可用率 >96% 且完全無須腎調整！）' `
    'CrCl 15–29: 優先使用口服劑型（原劑量無須調整）；若絕對必用 IV 須密切監測 SCr' `
    'CrCl <15: 優先改口服劑型（無須調整劑量）' `
    'HD: 口服劑型維持原劑量無須調整（透析幾乎不清除 Voriconazole）。' `
    '重點是「注射劑型賦形劑 SBECD」，口服錠劑幾乎全由肝代謝不受腎功能影響！' 'FDA Label / IDSA Aspergillosis Guidelines'),

  (New-RenalRule 'REN-038' 'Ethambutol (EMB) & Pyrazinamide (PZA) 抗結核藥' '\bethambutol\b|\be-butol\b|\bemb\b|\bpyrazinamide\b|\bpza\b|\bakurit\b' '抗菌/抗黴菌' 'CrCl' 'High' 'CrCl <30 改每週 3 次給藥' `
    'CrCl ≥30: Ethambutol 15–20 mg/kg QD；Pyrazinamide 20–25 mg/kg QD' `
    'CrCl ≥30: 維持每日給藥' `
    'CrCl 30–49: 維持每日給藥（密切監測視力色覺與尿酸）' `
    'CrCl <30: 不可每日給藥！改為「維持單次劑量，每週 3 次 (TIW)」— EMB 15–25 mg/kg TIW；PZA 25–35 mg/kg TIW（注意複方 Akurit-4 不適用，須拆開單方開立！）' `
    'CrCl <15: 改單方每週 3 次給藥 (TIW)' `
    'HD: 維持單次劑量，每週 3 次於血液透析「結束後」給藥（EMB 15–25 mg/kg TIW；PZA 25–35 mg/kg TIW）。' `
    'Ethambutol 腎蓄積極易引發不可逆視神經炎！CrCl <30 請務必將四合一複方 (Akurit) 拆方並改為 TIW。' 'CDC/ATS/IDSA TB Guidelines / 疾管署結核病診治指引'),

  # ======================== 抗病毒藥 (Antivirals) ========================
  (New-RenalRule 'REN-039' 'Paxlovid (Nirmatrelvir/Ritonavir)' '\bpaxlovid\b|\bnirmatrelvir\b' '抗病毒' 'eGFR' 'High' 'eGFR 30–59 減半／<30 避免' `
    'eGFR ≥60: Nirmatrelvir 300 mg (2錠) + Ritonavir 100 mg (1錠) Q12H × 5 天' `
    'eGFR ≥60: 標準全量包裝' `
    'eGFR 30–59: 必須減半！改為 Nirmatrelvir 150 mg (1錠) + Ritonavir 100 mg (1錠) Q12H × 5 天（發藥時請取出多餘 1 錠粉紅錠並衛教病人！）' `
    'eGFR <30: 台灣仿單不建議使用（改選 Molnupiravir 或 Remdesivir；若特殊情況經專科評估，2025 FDA 核准極低劑量方案：Day 1 300/100×1，Day 2–5 150/100 QD）' `
    'eGFR <15: 建議改選 Molnupiravir（完全不須腎調）或 Remdesivir' `
    'HD: 優先改選 Molnupiravir；若專科使用減量方案為 Day 1 300/100×1，Day 2–5 150/100 QD 透析後給藥。' `
    '領藥務必核對最近期 eGFR 及完整併用藥清單（強效 CYP3A4 抑制交互作用極多）！' 'FDA Label / 台灣疾管署 COVID-19 指引'),

  (New-RenalRule 'REN-040' 'Acyclovir (Zovirax / Acylete 靜脈與口服)' '\bacyclovir\b|\bzovirax\b|\bacylete\b' '抗病毒' 'CrCl' 'High' 'CrCl <50 延長間隔／防結晶腎病' `
    'CrCl >50: IV 5–10 mg/kg Q8H；口服帶狀疱疹 800 mg 5次/日；單純疱疹 400 mg TID' `
    'CrCl >50: 無須調整（IV 需足量輸液水分以防腎小管結晶沉澱）' `
    'CrCl 25–50: IV 5–10 mg/kg Q12H；口服帶狀疱疹 800 mg Q4H×5次（CrCl 10–25 改 800 mg Q8H）' `
    'CrCl 10–25: IV 5–10 mg/kg Q24H；口服帶狀疱疹 800 mg Q8H；單純疱疹 200–400 mg Q12H' `
    'CrCl <10: IV 2.5–5 mg/kg Q24H；口服帶狀疱疹 800 mg Q12H；單純疱疹 200 mg Q12H' `
    'HD: IV 2.5–5 mg/kg Q24H（透析後給藥，透析可移除約 60%）；口服 200–800 mg Q12H 透析後給藥。' `
    '高劑量 IV 輸注時間須 ≥1 小時並維持足夠尿量；未調量易致急性結晶性腎損傷及神經毒性（譫妄、幻覺、抽搐）！' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-041' 'Valaciclovir (Valtrex 祛疹易)' '\bvalaciclovir\b|\bvalacyclovir\b|\bvaltrex\b' '抗病毒' 'CrCl' 'High' 'CrCl <50 需減量／防神經毒性' `
    'CrCl ≥50: 帶狀疱疹 1 g TID × 7 天；生殖器疱疹初發 1 g BID；復發 500 mg BID' `
    'CrCl ≥50: 無須調整' `
    'CrCl 30–49: 帶狀疱疹 1 g Q12H；生殖器疱疹初發 1 g Q12H；復發 500 mg Q12H' `
    'CrCl 10–29: 帶狀疱疹 1 g Q24H；生殖器疱疹初發 1 g Q24H；復發 500 mg Q24H' `
    'CrCl <10: 帶狀疱疹 500 mg Q24H；生殖器疱疹 500 mg Q24H' `
    'HD: 500 mg Q24H，透析日於血液透析「結束後」給藥。' `
    '高齡或腎功能不全患者未減量服用 Valaciclovir 為門診常見「急性意識混亂／幻覺」原因！務必核對 CrCl。' 'Sanford Guide / FDA Label'),

  (New-RenalRule 'REN-042' 'Oseltamivir (Tamiflu / Eraflu 克流感)' '\boseltamivir\b|\btamiflu\b|\beraflu\b' '抗病毒' 'CrCl' 'Standard' 'CrCl ≤60 需減量' `
    'CrCl >60: 治療 75 mg BID × 5 天；預防 75 mg QD × 10 天' `
    'CrCl >60: 無須調整（CrCl 31–60 即須減半！）' `
    'CrCl 31–60: 治療減為 30 mg BID（實務成人若無 30mg 劑型常以 75 mg QD 替代，但仿單標準為 30 mg BID）；預防 30 mg QD' `
    'CrCl 11–30: 治療 30 mg QD（或 75 mg Q48H）；預防 30 mg Q48H' `
    'CrCl ≤10 (未透析): 缺乏建議，臨床評估 30 mg 單次或參考透析劑量' `
    'HD: 治療「首劑 30 mg，之後每次透析後 30 mg」（總療程 5 天）；CAPD: 單次 30 mg×1 即可維持 5 天有效濃度！' `
    '注意：CrCl 31–60 即達減量門檻！本院備有 75 mg 膠囊時請協助衛教或評估分包/替代劑型。' 'FDA Label / CDC Flu Guidelines'),

  (New-RenalRule 'REN-043' 'Peramivir (Rapiacta 瑞貝塔靜脈流感針)' '\bperamivir\b|\brapiacta\b' '抗病毒' 'CrCl' 'Standard' 'CrCl <50 需減量' `
    'CrCl ≥50: 一般 300 mg（重症/美國仿單 600 mg）IV 單次輸注 ≥15–30 分鐘' `
    'CrCl ≥50: 無須調整' `
    'CrCl 30–49: 300 mg 方案改「100 mg IV 單次」（600 mg 方案改 200 mg）' `
    'CrCl 10–29: 300 mg 方案改「50 mg IV 單次」（600 mg 方案改 100 mg）' `
    'CrCl <10: 50–100 mg IV 單次' `
    'HD: 於血液透析結束後給予 100 mg IV（透析清除約 70–80%）。' `
    '單次靜脈給藥方便但極度依賴腎絲球過濾清除，給藥前必查 CrCl。' 'TFDA 仿單 / FDA Label'),

  (New-RenalRule 'REN-044' 'Entecavir (Baraclude / Hepuri 貝樂克)' '\bentecavir\b|\bbaraclude\b|\bhepuri\b' '抗病毒' 'CrCl' 'Standard' 'CrCl <50 延長間隔' `
    'CrCl ≥50: 0.5 mg QD（Lamivudine 抗藥或失代償肝硬化 1 mg QD）' `
    'CrCl ≥50: 無須調整' `
    'CrCl 30–49: 0.5 mg Q48H（抗藥/失代償者 1 mg Q48H）' `
    'CrCl 10–29: 0.5 mg Q72H（抗藥/失代償者 1 mg Q72H）' `
    'CrCl <10: 0.5 mg Q7D（每週一次；抗藥/失代償者 1 mg Q7D）' `
    'HD / CAPD: 0.5 mg Q7D（每週一次，於血液透析結束後給藥）。' `
    '須空腹服用（飯前或飯後至少 2 小時）；切勿驟停以免引發致命性 B 肝急性發作！' 'FDA Label / AASLD HBV Guidelines'),

  (New-RenalRule 'REN-045' 'Tenofovir TDF (Viread / Truvada / Delstrigo)' '\bviread\b|\btruvada\b|\bdelstrigo\b|\btdf\b|tenofovir.*300' '抗病毒' 'CrCl' 'High' 'CrCl <50 需延長間隔／改 TAF' `
    'CrCl ≥50: TDF 300 mg QD（Truvada / Delstrigo 1 錠 QD）' `
    'CrCl ≥50: 無須調整（定期追蹤 SCr、血磷與尿蛋白）' `
    'CrCl 30–49: Viread 單方改 300 mg Q48H；Truvada 改 Q48H（HIV 治療，PrEP CrCl <60 禁用）；Delstrigo 建議避免並更換處方' `
    'CrCl 10–29: Viread 300 mg 每週 2 次 (Q72–96H)；Truvada/Delstrigo 不建議使用！' `
    'CrCl <10 (未透析): 缺乏安全劑量，建議換藥（如改 Entecavir 或 TAF）' `
    'HD: Viread 300 mg 每週 1 次 (Q7D) 於透析後給藥。' `
    'TDF 具近端腎小管毒性 (Fanconi syndrome) 與骨密度下降；CKD 患者優先評估轉換為 TAF (Vemlidy/Biktarvy) 或 Entecavir。' 'DHHS HIV Guidelines / FDA Label'),

  (New-RenalRule 'REN-046' 'Tenofovir TAF (Vemlidy / Biktarvy / Odefsey / Symtuza)' '\bvemlidy\b|\bbiktarvy\b|\bodefsey\b|\bsymtuza\b|\btaf\b|tenofovir.*25' '抗病毒' 'CrCl' 'Standard' 'CrCl <15(Vemlidy) / <30(HIV複方) 注意' `
    'CrCl ≥30: 維持 1 錠 QD 無須調整（對腎與骨毒性遠低於 TDF）' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整（1 錠 QD）' `
    'CrCl 15–29: Vemlidy (HBV) 無須調整 (25 mg QD)；Biktarvy/Odefsey/Symtuza 因含 FTC 仿單建議 CrCl <30 避免（除非進入 HD）' `
    'CrCl <15 (未透析): 不建議使用' `
    'HD: Vemlidy 25 mg QD 透析後給藥；Biktarvy/Symtuza 穩定 HD 患者仿單核准維持 1 錠 QD（透析後給藥）。' `
    'TAF 對腎功能安全性大幅優於 TDF，但 HIV 複方仍須留意合併成分 FTC (Emtricitabine) 之 CrCl 門檻。' 'FDA Label / DHHS Guidelines'),

  (New-RenalRule 'REN-047' 'Lamivudine 3TC (Triumeq / Dovato / Zeffix)' '\blamivudine\b|\b3tc\b|\btriumeq\b|\bdovato\b|\bzeffix\b' '抗病毒' 'CrCl' 'Standard' 'CrCl <30 複方需拆方減量' `
    'CrCl ≥30: HIV 300 mg QD（Triumeq / Dovato 1 錠 QD）；HBV 100 mg QD' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 現行指引與仿單允許維持 300 mg QD（Triumeq/Dovato 可續用，並追蹤血球與腎功能）' `
    'CrCl 15–29: 複方 Triumeq/Dovato 不適用！須拆為單方，3TC 改首劑 150 mg 後 100 mg QD' `
    'CrCl <15: 拆方，3TC 改首劑 150 mg 後 50 mg QD（CrCl <5 改首劑 50 mg 後 25 mg QD）' `
    'HD: 單方 3TC 25–50 mg QD，透析後給藥。' `
    '注意 Triumeq 與 Dovato 為固定劑量複方，CrCl <30 時須拆方調整 Lamivudine 劑量。' 'DHHS HIV Guidelines / FDA Label'),

  # ======================== 心血管 / 利尿劑 / 血脂 (CV & Lipids) ========================
  (New-RenalRule 'REN-048' 'Digoxin (Lanoxin 毛地黃)' '\bdigoxin\b|\blanoxin\b|\bcardiacin\b|\bdigosin\b' '心血管/利尿劑' 'CrCl' 'High' 'CrCl <50 需減量／須 TDM' `
    'CrCl ≥50: 維持劑量 0.125–0.25 mg QD（目標血中谷濃度 0.5–0.9 ng/mL）' `
    'CrCl 50–89: 0.125–0.25 mg QD（高齡或低體重多用 0.125 mg QD）' `
    'CrCl 30–49: 減量為 0.125 mg QD（或 0.0625–0.125 mg QD）並追蹤血中濃度' `
    'CrCl 10–29: 0.0625–0.125 mg Q24–48H（常見 0.125 mg QOD，即半顆 QOD 或 1 顆 QOD 視本院 0.25mg 錠劑規格：本院為 0.25 mg 錠，故半顆 = 0.125 mg！）' `
    'CrCl <10: 0.0625 mg QD 或 0.125 mg 每週 2–3 次（並監測谷濃度）' `
    'HD: 0.0625–0.125 mg Q48H（或每週 3 次），不被血液透析清除！透析後低血鉀極易誘發中毒。' `
    '窄治療區間高警訊藥！本院口服規格為 0.25 mg 錠；務必定期抽測 Digoxin 濃度、血清鉀與血鎂。' 'Lexicomp / ACC-AHA HF Guidelines'),

  (New-RenalRule 'REN-049' 'Atenolol (Mirobect 50mg)' '\batenolol\b|\bmirobect\b|\btenormin\b' '心血管/利尿劑' 'CrCl' 'Standard' 'CrCl ≤35 需減量' `
    'CrCl >35: 25–100 mg QD' `
    'CrCl >35: 無須調整' `
    'CrCl 35–49: 無須調整（CrCl 15–35 即達減量門檻）' `
    'CrCl 15–35: 最大劑量限制 ≤50 mg QD（起始 25 mg QD）' `
    'CrCl <15: 最大劑量限制 ≤25 mg QD（或 50 mg QOD）' `
    'HD: 25–50 mg 於每次血液透析結束後給藥（具明顯透析清除，須防透析後心跳過快或血壓反彈）。' `
    'Atenolol 主要經腎原型排除；重度 CKD 患者可考慮換用肝臟代謝之 Carvedilol 或低劑量 Bisoprolol。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-050' 'Bisoprolol (Concor 康肯)' '\bbisoprolol\b|\bconcor\b|\bbiso\b' '心血管/利尿劑' 'CrCl' 'Standard' 'CrCl <40 低劑量起始 (Max 10mg)' `
    'CrCl ≥40: 1.25–10 mg QD（高血壓最高 20 mg QD）' `
    'CrCl ≥40: 無須調整' `
    'CrCl 20–39: 由 1.25–2.5 mg QD 緩慢起始，謹慎上調（一般不超過 10 mg QD）' `
    'CrCl <20: 起始 1.25–2.5 mg QD，最大日劑量不超過 10 mg QD' `
    'CrCl <15: 最大日劑量 ≤10 mg QD' `
    'HD: 維持低起始劑量（幾乎不被透析清除，無須透析後補服）。' `
    '肝腎雙途徑排除各約 50%，相較 Atenolol 安全，但重度腎衰竭仍應限制上限 10 mg/日。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-051' 'ACEI (Perindopril / Captopril / Benazepril)' '\bperindopril\b|\bperdopril\b|\bcaptopril\b|\bceporin\b|\bbenazepril\b|\bamtrel\b' '心血管/利尿劑' 'CrCl' 'Standard' 'CrCl <30–60 減半起始／監測 K+' `
    'Perindopril: 4–8 mg QD；Captopril: 12.5–50 mg BID–TID；Benazepril: 10–40 mg QD' `
    'CrCl 30–60: Perindopril 起始減半為 2 mg QD（Max 4 mg）；Benazepril 與 Captopril 無須大幅調整' `
    'CrCl 30–49: Perindopril 2 mg QD；Benazepril 10 mg QD；Captopril 維持或減至 75%' `
    'CrCl 15–29: Perindopril 2 mg QOD；Benazepril 起始 5 mg QD (Max 20 mg)；Captopril 起始 6.25–12.5 mg BID–TID' `
    'CrCl <15: 須低劑量起始並嚴密監測血鉀與血壓' `
    'HD: Perindopril 2 mg 透析日於透析後給藥；Captopril 透析後補服或分次調整（易被透析清除）。' `
    '起始或增量後 1–2 週追蹤 SCr 與 K+；若 SCr 上升 >30% 或 K+ >5.5 mEq/L 應檢討減量或停藥。' 'FDA Label / KDIGO 2024'),

  (New-RenalRule 'REN-052' 'Sacubitril/Valsartan (Entresto 健安心)' '\bsacubitril\b|\bentresto\b' '心血管/利尿劑' 'eGFR' 'Standard' 'eGFR <30 減半起始' `
    'eGFR ≥30: 起始 49/51 mg BID（未用過足量 ACEI/ARB 者 24/26 mg BID），目標 97/103 mg BID' `
    'eGFR ≥30: 無須調整起始劑量' `
    'eGFR 30–49: 無須調整，但須密集監測血壓、SCr 與血鉀' `
    'eGFR <30: 起始劑量必須減半為 24/26 mg BID，每 2–4 週依耐受度倍增滴定' `
    'eGFR <15: 謹慎以 24/26 mg QD–BID 起始並嚴密追蹤血壓與血鉀' `
    'HD: 缺乏大型指引，臨床若使用由 24/26 mg QD–BID 謹慎起始並防透析低血壓。' `
    '禁止與 ACEI 併用（轉換須間隔 ≥36 小時洗脫期）；追蹤血壓、K+ 與腎功能。' 'FDA Label / ESC HF Guidelines'),

  (New-RenalRule 'REN-053' 'Spironolactone (Spirotone 保鉀利尿劑)' '\bspironolactone\b|\bspirotone\b' '心血管/利尿劑' 'eGFR' 'High' 'eGFR <30 避免／防高血鉀' `
    'eGFR ≥50: 心衰竭 12.5–25 mg QD（最大 50 mg）；肝硬化腹水 50–100 mg QD' `
    'eGFR ≥50: 標準劑量並追蹤 K+' `
    'eGFR 30–49: 心衰竭起始減為 12.5 mg QD 或 QOD，維持上限 25 mg QD，1 週內複驗血鉀' `
    'eGFR <30: 建議避免使用！（極高風險引發致命性高血鉀與急性腎功能惡化）' `
    'eGFR <15 / 無尿: 絕對禁止使用' `
    '透析患者多數避免（除非專科嚴密控鉀監護下極低劑量）。' `
    '基準 K+ >5.0 mEq/L 不得啟用；併用 ACEI/ARB/TMP-SMX 時高血鉀風險急遽倍增！' 'ACC-AHA HF Guidelines / FDA Label'),

  (New-RenalRule 'REN-054' 'Finerenone (Kerendia 可申達)' '\bfinerenone\b|\bkerendia\b' '心血管/利尿劑' 'eGFR' 'High' 'eGFR 25–59 減半起始／<25 不啟用' `
    'eGFR ≥60: 起始 20 mg QD（確認基準 K+ ≤4.8 mEq/L）' `
    'eGFR ≥60: 20 mg QD' `
    'eGFR 25–59: 起始劑量減半為 10 mg QD（4 週後若 K+ ≤4.8 且 eGFR 降幅 ≤30% 可調升至 20 mg QD）' `
    'eGFR <25: 不建議新起始使用！（已穩定使用者若 K+ 正常可審慎評估續用至接近透析）' `
    'eGFR <15: 應停用' `
    '不建議用於血液透析患者。' `
    '啟用或調量後 4 週必測 K+ 與 eGFR：K+ >5.5 立即暫停，待 ≤5.0 後以 10 mg QD 重啟。' 'FDA Label / KDIGO 2024'),

  (New-RenalRule 'REN-055' 'Thiazide 類利尿劑 (HCTZ / Indapamide / 含 HCT 複方)' '\bhydrochlorothiazide\b|\bhctz\b|\bdithiazide\b|\bcoaprovel\b|\bsevikar hct\b|\bhyzaar\b|\bco-diovan\b|\bamizide\b|\bindapamide\b|\bnatrilix\b' '心血管/利尿劑' 'CrCl' 'Standard' 'CrCl <30 利尿療效顯著下降' `
    'CrCl ≥30: HCTZ 12.5–25 mg QD；Indapamide SR 1.5 mg QD' `
    'CrCl ≥30: 維持標準劑量' `
    'CrCl 30–49: 有效，監測血鉀、血鈉與尿酸' `
    'CrCl <30: 傳統 HCTZ 利尿效果顯著減弱（惟降壓仍有部分效果），水腫控制建議改用環利尿劑 (Furosemide/Bumetanide)；Indapamide 嚴重腎衰竭仿單禁用' `
    'CrCl <15 / 無尿: 禁用（無尿患者無效且易致電解質異常）' `
    '血液透析患者不建議使用。' `
    'Amizide 含保鉀成分 Amiloride，CrCl <30 絕對禁忌以防嚴重高血鉀！' 'KDIGO / FDA Label'),

  (New-RenalRule 'REN-056' 'Fenofibrate (Fenolip / Pravafen 降三酸甘油酯)' '\bfenofibrate\b|\bfenolip\b|\bpravafen\b|\blipanthyl\b' '心血管/利尿劑' 'eGFR' 'High' 'eGFR 30–59 減量／<30 禁用' `
    'eGFR ≥60: 標準劑量（例：160–200 mg QD 依微粒化劑型）' `
    'eGFR ≥60: 無須調整' `
    'eGFR 30–59: 必須減量至最低劑量（約標準量之 1/3–1/2，並密集監測 SCr 與 CK）' `
    'eGFR <30: 絕對禁止使用！（高風險橫紋肌溶解與腎功能惡化）' `
    'eGFR <15: 絕對禁止使用' `
    '禁忌用於血液透析患者（不被透析清除）。' `
    'Fenofibrate 常使 SCr 可逆性上升約 15–20%（不一定代表真實 GFR 下降），但若 eGFR 落入 <30 須停藥！' 'FDA Label / KDIGO Lipid Guidelines'),

  (New-RenalRule 'REN-057' 'Rosuvastatin (Crestor / Cretrol / Roty 冠脂妥)' '\brosuvastatin\b|\bcrestor\b|\bcretrol\b|\broty\b|\brozinin\b|\bzyrova\b|\brobestar\b' '心血管/利尿劑' 'CrCl' 'Standard' 'CrCl <30 上限 10 mg/日' `
    'CrCl ≥30: 5–20 mg QD（亞洲人建議 5 mg 起始，最大 20–40 mg）' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整（留意肌痛與 CK）' `
    'CrCl <30 (未透析): 起始 5 mg QD，每日最大劑量嚴格限制 ≤10 mg/日！（重度腎衰使暴露量增至 3 倍）' `
    'CrCl <15 (未透析): 起始 5 mg QD，最大 ≤10 mg/日' `
    'HD: 每日上限 ≤10 mg（或考慮改用完全不須腎調之 Atorvastatin）。' `
    'Statin 中僅 Rosuvastatin、Lovastatin 與 Pravastatin 需注意重度 CKD 劑量限制；Atorvastatin 與 Pitavastatin 對腎功能影響較小。' 'FDA Label / KDIGO Lipid Guidelines'),

  # ======================== 精神 / 神經科 (Psychiatry & Neurology — 北榮玉里重點！) ========================
  (New-RenalRule 'REN-058' 'Lithium (Lilitin 鋰鹽)' '\blithium\b|\blilitin\b|\bligilin\b|\blidin\b' '精神/神經' 'CrCl' 'High' 'CrCl <50 減量／<10 避免／須 TDM' `
    'CrCl ≥50: 300–1200 mg/日 分次給予（依血清鋰濃度目標 0.6–1.2 mEq/L 調整）' `
    'CrCl 50–89: 維持標準並每 3–6 個月監測血清鋰濃度與 eGFR' `
    'CrCl 30–49: 減量 25–50%，並密集追蹤血清鋰濃度（幾乎 100% 經腎原型排除！）' `
    'CrCl 10–29: 減量 50–75%（高風險中毒，建議精神科評估替代情緒穩定劑如 Valproate）' `
    'CrCl <10: 避免使用！若必用須極低劑量並頻密監測血中濃度' `
    'HD: 高度可透析清除！若精神科絕對必用，改於每次透析「結束後」給予單次 300–600 mg 並於下次透析前監測血中鋰濃度。' `
    '窄治療區間高警訊！脫水、發燒、限鈉或併用 NSAID/Thiazide/ACEI 會使鋰濃度急遽飆升中毒。' 'Lexicomp / NICE / FDA Label'),

  (New-RenalRule 'REN-059' 'Levetiracetam (Keppra / Levetir / Ufree 優閒)' '\blevetiracetam\b|\bkeppra\b|\blevetir\b|\blevim\b|\bpharacetam\b|\bufree\b|\bnobelin\b' '精神/神經' 'CrCl' 'Standard' 'CrCl <80 即須階梯調量' `
    'CrCl ≥80: 500–1500 mg Q12H（Max 3000 mg/日）' `
    'CrCl 50–79: 500–1000 mg Q12H' `
    'CrCl 30–49: 250–750 mg Q12H' `
    'CrCl 15–29: 250–500 mg Q12H' `
    'CrCl <15 (未透析): 250–500 mg Q12H（或 500–1000 mg Q24H）' `
    'HD: 500–1000 mg Q24H，另於「每次血液透析結束後追加補充 250–500 mg」（透析移除約 50%！）。' `
    '約 66% 經腎原型排泄，重度 CKD 未減量易致嚴重嗜睡、激躁與步態不穩；透析後務必記得補服！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-060' 'Gabapentin (Neurontin 鎮頑癲)' '\bgabapentin\b|\bneurontin\b|\bgapatin\b' '精神/神經' 'CrCl' 'High' 'CrCl <60 顯著減量／防嗜睡中毒' `
    'CrCl ≥60: 300–1200 mg TID（900–3600 mg/日）' `
    'CrCl 60–89: 無須調整' `
    'CrCl 30–59: 200–700 mg BID（總日劑量 400–1400 mg/日）' `
    'CrCl 15–29: 200–700 mg QD（總日劑量 200–700 mg/日）' `
    'CrCl <15: 100–300 mg QD（總日劑量依 CrCl 比例下調至 ≤300 mg/日）' `
    'HD: 維持 100–300 mg QD（或僅透析日給藥），於「每次透析結束後追加 125–350 mg」（高度被透析清除，未調量極易中毒！）。' `
    '100% 經腎原型排泄！CKD 長者未減量極易出現深度嗜睡、頭暈跌倒、肌陣攣甚至意識昏迷。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-061' 'Pregabalin (Lyrica 利瑞卡)' '\bpregabalin\b|\blyrica\b' '精神/神經' 'CrCl' 'High' 'CrCl <60 減半階梯調量' `
    'CrCl ≥60: 起始 75 mg BID，維持 150–600 mg/日 分 BID–TID' `
    'CrCl ≥60: 無須調整' `
    'CrCl 30–59: 起始 75 mg/日，最大劑量 300 mg/日（分 BID–TID）' `
    'CrCl 15–29: 起始 25–50 mg/日，最大劑量 150 mg/日（QD 或分 BID）' `
    'CrCl <15: 起始 25 mg QD，最大劑量 75 mg QD' `
    'HD: 維持 25–75 mg QD，另於「每次血液透析結束後追加補充 25–100 mg」（透析移除約 50%）。' `
    '約 90–98% 經腎原型排泄！腎功能不全者務必調降劑量，避免過度鎮靜與周邊水腫。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-062' 'Topiramate (Topamax / Topaless 妥泰)' '\btopiramate\b|\btopamax\b|\btopaless\b' '精神/神經' 'CrCl' 'Standard' 'CrCl <70 劑量減半' `
    'CrCl ≥70: 100–200 mg BID（偏頭痛預防 50 mg BID）' `
    'CrCl 50–69: 起始與維持劑量皆減半 (50%)，且滴定間隔加倍' `
    'CrCl 30–49: 劑量減半 (50%)' `
    'CrCl 15–29: 劑量減半 (50%)' `
    'CrCl <15: 劑量減半 (50%)' `
    'HD: 劑量減半；因血液透析清除率高 (為正常腎清除之 4–6 倍)，建議於透析前後補充半量以防癲癇復發。' `
    '具碳酸酐酶抑制作用，易引發代謝性酸中毒與腎結石，須補充足夠水分並追蹤 HCO3-。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-063' 'Oxcarbazepine (Trileptal 除癲達)' '\boxcarbazepine\b|\btrileptal\b' '精神/神經' 'CrCl' 'Standard' 'CrCl <30 起始減半' `
    'CrCl ≥30: 起始 300 mg BID，維持 600–1200 mg BID' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整（定期追蹤血鈉 Na+）' `
    'CrCl <30: 起始劑量減半（150 mg BID 或 300 mg QD），每週緩慢增加至達臨床療效' `
    'CrCl <15: 同 CrCl <30，減半起始並緩慢滴定' `
    'HD: 缺乏確切數據，建議依 CrCl <30 減半起始並監測臨床反應。' `
    '活性代謝物 MHD 經腎排泄；高齡與 CKD 患者須密切追蹤低血鈉 (Hyponatremia)。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-064' 'Lacosamide (Vimpat 維帕特)' '\blacosamide\b|\bvimpat\b' '精神/神經' 'CrCl' 'Standard' 'CrCl ≤30 上限 300 mg/日' `
    'CrCl >30: 起始 50–100 mg BID，最大 200 mg BID (400 mg/日)' `
    'CrCl >30: 無須調整' `
    'CrCl 31–49: 無須調整' `
    'CrCl ≤30: 每日最大劑量限制 ≤300 mg/日（150 mg BID）' `
    'CrCl <15: 最大劑量 ≤300 mg/日' `
    'HD: 最大 ≤300 mg/日；因 4 小時透析移除約 50%，建議於透析後追加補充原單次劑量之 50%。' `
    '具 PR 間隔延長風險，併用 Beta-blocker 或 Non-DHP CCB 時須留意心電圖傳導阻滯。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-065' 'Sulpiride (Calm-up) / Amisulpride (Solian / Cospirit)' '\bsulpiride\b|\bcalm-up\b|\bsurin\b|\bamisulpride\b|\bsolian\b|\bcospirit\b' '精神/神經' 'CrCl' 'High' 'CrCl <60 減半／<30 減至 1/3' `
    'CrCl ≥60: Amisulpride 200–800 mg/日；Sulpiride 150–600 mg/日' `
    'CrCl ≥60: 無須調整' `
    'CrCl 30–59: 劑量減半 (50%)' `
    'CrCl 10–29: 劑量減至原量之 1/3 (33%)（避免高劑量以防 QT 延長與嚴重 EPS）' `
    'CrCl <10: 缺乏安全資料，極度慎用（減至 1/3 以下或換用肝代謝抗精神病藥如 Quetiapine/Olanzapine）' `
    'HD: 透析清除極微，建議換用非腎臟排除之抗精神病藥。' `
    '北榮玉里身心科重點注意！Sulpiride 與 Amisulpride 幾乎全由腎原型排泄，CKD 未減量易引發 QTc 延長與嚴重錐體外症候群 (EPS)！' 'EMA SmPC / Maudsley Prescribing Guidelines'),

  (New-RenalRule 'REN-066' 'Paliperidone (Invega / Berydone 思維佳口服與長效針)' '\bpaliperidone\b|\binvega\b|\bberydone\b|\bpardone\b' '精神/神經' 'CrCl' 'High' 'CrCl <80 減量／<50 禁用長效針' `
    'CrCl ≥80: 口服 3–12 mg QD；1個月長效針依標準負荷與維持' `
    'CrCl 50–79: 口服起始 3 mg QD，上限 6 mg QD；1 個月長效針負荷改 150 mg (D1)→100 mg (D8)，維持多為 75 mg/月' `
    'CrCl 10–49: 口服起始 1.5 mg QD，上限 3 mg QD；【長效針劑 (Invega Sustenna/Trinza) CrCl <50 仿單不建議使用！】' `
    'CrCl 15–29: 口服上限 3 mg QD；避免長效針劑' `
    'CrCl <10: 不建議使用（約 60% 經腎原型排除）' `
    'HD: 不建議使用（建議改換肝代謝抗精神病藥）。' `
    '施打 Invega 長效針劑前務必確認 CrCl ≥50！CrCl 50–79 亦須依腎功能下調負荷與維持針劑劑量。' 'FDA Label / Maudsley Guidelines'),

  (New-RenalRule 'REN-067' 'Risperidone (Risperdal 理思必妥)' '\brisperidone\b|\brisperdal\b|\brisdone\b|\bperisdone\b|\bseridol\b' '精神/神經' 'CrCl' 'Standard' 'CrCl <30 起始減半 (0.5mg BID)' `
    'CrCl ≥30: 口服 2–6 mg/日' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須強制調整，但高齡建議低劑量起始' `
    'CrCl <30: 口服起始減為 0.5 mg BID，每次增量不超過 0.5 mg BID（目標劑量通常減半，活性代謝物 Paliperidone 經腎排泄）' `
    'CrCl <15: 同 CrCl <30，低起始並緩慢調整' `
    'HD: 低起始 0.5 mg BID 緩慢調整（透析清除率低）。' `
    'Risperidone 代謝產物即為 9-OH-Risperidone (Paliperidone)，故重度腎衰會顯著蓄積。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-068' 'Duloxetine (Cymbalta / Duxetine 千憂解)' '\bduloxetine\b|\bduxetine\b|\bdurotine\b|\bcymbalta\b|\blexinping\b' '精神/神經' 'CrCl' 'High' 'CrCl <30 避免使用' `
    'CrCl ≥30: 30–60 mg QD（Max 120 mg/日）' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整（留意血壓與低血鈉）' `
    'CrCl <30: 仿單建議避免使用！（代謝物與原藥暴露量倍增，易致嚴重噁心、姿勢性低血壓與出血）' `
    'CrCl <15: 避免使用' `
    '不建議用於血液透析患者（無法透析清除）。' `
    '重度 CKD 患者若有憂鬱或神經痛需求，建議改選 Sertraline、Escitalopram 或調量之低劑量 Gabapentinoid。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-069' 'Venlafaxine (Effexor / Valosine 速悅)' '\bvenlafaxine\b|\beffexor\b|\befexor\b|\bvalosine\b' '精神/神經' 'CrCl' 'Standard' 'CrCl <30 減量 50%' `
    'CrCl ≥30: 75–225 mg QD (XR)' `
    'CrCl 30–89: 輕中度腎衰可依耐受度減量 25%（通常維持常規起始 37.5–75 mg）' `
    'CrCl 30–49: 建議減量 25%（密切監測血壓）' `
    'CrCl 10–29: 總日劑量減少 50%！' `
    'CrCl <10: 總日劑量減少 50%' `
    'HD: 總日劑量減少 50%，透析日於血液透析結束後給藥（透析幾乎不清除）。' `
    '高劑量易致血壓升高，停藥時須漸進減量以防戒斷症候群。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-070' 'Memantine (Witgen 威智失智症藥)' '\bmemantine\b|\bwitgen\b' '精神/神經' 'CrCl' 'Standard' 'CrCl <30 上限減半 (10mg/日)' `
    'CrCl ≥30: 起始 5 mg QD，每週增 5 mg 至目標 10 mg BID (20 mg/日)' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整（目標 10 mg BID）' `
    'CrCl 5–29: 目標最大劑量減半為 5 mg BID (10 mg/日)！' `
    'CrCl <15: 最大劑量 5 mg BID (10 mg/日)' `
    'HD: 最大劑量 5 mg BID（尿液鹼化會進一步顯著減少 Memantine 排除）。' `
    '約 50–80% 原型經腎排泄，併用碳酸氫鈉或碳酸酐酶抑制劑（尿液 pH 鹼化）會使清除率驟降 80%。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-071' 'Amantadine (Amanda 金剛胺)' '\bamantadine\b|\bamanda\b' '精神/神經' 'CrCl' 'High' 'CrCl ≤50 大幅延長間隔' `
    'CrCl >50: 100 mg BID' `
    'CrCl >50: 無須調整' `
    'CrCl 30–50: 第 1 天 200 mg，之後減為 100 mg QD' `
    'CrCl 15–29: 第 1 天 200 mg，之後減為 100 mg QOD (每兩天一次)' `
    'CrCl <15: 200 mg 每 7 天一次 (Q7D)！' `
    'HD: 200 mg 每 7 天一次（幾乎不被透析清除！蓄積極易導致嚴重幻覺、譫妄與心律不整）。' `
    '幾乎 100% 經腎原型排除；腎功能退化長者服用未調量之 Amantadine 非常容易出現急性精神錯亂與幻視！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-072' 'Pramipexole (Mirapex PR 樂伯克緩釋錠)' '\bpramipexole\b|\bmirapex\b' '精神/神經' 'CrCl' 'Standard' 'CrCl 30–50 隔日起始／<30 禁用 PR' `
    'CrCl >50: PR 緩釋錠起始 0.375 mg QD，逐步增至 1.5–4.5 mg QD' `
    'CrCl >50: 無須調整' `
    'CrCl 30–50: PR 緩釋錠起始減為 0.375 mg QOD (隔日一次)，上限 2.25 mg QD' `
    'CrCl <30: 【PR 緩釋錠不建議使用！】（若必用須改速釋錠 IR 0.125 mg QD 起始，上限 1.5 mg QD；或改用不經腎排除之 Rotigotine 貼片）' `
    'CrCl <15: 避免使用 PR 緩釋錠' `
    'HD: 避免使用（改用 Rotigotine Neupro 貼片或 Ropinirole）。' `
    '約 90% 原型經腎排泄；本院品項為 PR 緩釋錠，CrCl <30 建議更換其他多巴胺促效劑。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-073' 'Baclofen (Befon / Baclon 貝可芬)' '\bbaclofen\b|\bbefon\b|\bbaclon\b' '精神/神經' 'eGFR' 'High' 'eGFR <30 避免／防腦病變昏迷' `
    'eGFR ≥60: 5–20 mg TID' `
    'eGFR 60–89: 無須調整' `
    'eGFR 30–59: 由極低劑量 5 mg QD–BID 起始並審慎調量' `
    'eGFR <30: 【強烈建議避免使用！】極高風險誘發急性 Baclofen 腦病變（昏迷、呼吸抑制、抽搐），建議改選肝代謝肌鬆劑' `
    'eGFR <15: 絕對避免使用' `
    '透析患者應避免使用（若意外中毒，緊急血液透析可有效移除 Baclofen 改善意識）。' `
    '臨床常見高齡 CKD 病人只吃數顆 Baclofen 即陷入昏迷送急診，屬重要腎功能警訊藥！' 'JAMA Internal Medicine / Lexicomp'),

  (New-RenalRule 'REN-074' 'Acamprosate (酒癮戒治 333mg)' '\bacamprosate\b|\balg02\b' '精神/神經' 'CrCl' 'High' 'CrCl 30–50 減半／<30 禁用' `
    'CrCl >50: 666 mg (2 錠) TID' `
    'CrCl >50: 無須調整' `
    'CrCl 30–50: 減半為 333 mg (1 錠) TID' `
    'CrCl ≤30: 禁止使用！（幾乎 100% 經腎原型排泄）' `
    'CrCl <15: 禁止使用' `
    '禁忌用於血液透析患者。' `
    '北榮玉里酒癮門診重點藥品：開立前必查 CrCl，CrCl 30–50 減半，≤30 禁用！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-075' 'Piracetam (Noopol / Syntam 腦循環藥)' '\bpiracetam\b|\bnoopol\b|\bsyntam\b' '精神/神經' 'CrCl' 'High' 'CrCl <80 階梯減量／<20 禁用' `
    'CrCl ≥80: 標準劑量（通常 2.4–4.8 g/日 分次）' `
    'CrCl 50–79: 減至標準劑量之 2/3（分 2–3 次）' `
    'CrCl 30–49: 減至標準劑量之 1/3（分 2 次）' `
    'CrCl 20–29: 減至標準劑量之 1/6（單次 QD）' `
    'CrCl <20: 禁止使用！（幾乎 100% 經腎原型排泄）' `
    '禁忌用於血液透析患者。' `
    '高齡失智/中風長者常開立 Noopol/Syntam 1200mg，務必檢核 CrCl 避免腎衰蓄積！' 'TFDA 仿單 / EMA SmPC'),

  # ======================== 止痛 / 痛風 / 免疫 (Pain, Gout & Immuno) ========================
  (New-RenalRule 'REN-076' 'Allopurinol (Tonsaric 異嘌呤醇)' '\ballopurinol\b|\btonsaric\b' '止痛/痛風/免疫' 'CrCl' 'High' 'CrCl <60 低劑量 50mg 起始防 SCARs' `
    'CrCl ≥60: 起始 100 mg QD，每 2–4 週依尿酸值漸增（通常 100–300 mg/日）' `
    'CrCl ≥60: 起始 100 mg QD' `
    'CrCl 30–59: 起始劑量必降至 50 mg QD（或 100 mg QOD），緩慢滴定至尿酸達標（傳統維持參考上限約 150–200 mg，ACR 指引允許密切監測下謹慎上調）' `
    'CrCl 15–29: 起始 50 mg QD 或 QOD，緩慢滴定並嚴密監測皮膚紅疹（傳統維持參考 ≤100 mg/日）' `
    'CrCl <15: 起始 50 mg QOD（或每週 2–3 次），優先考慮改用不須大幅腎調之 Febuxostat' `
    'HD: 50–100 mg 每週 3 次於血液透析結束後給藥。' `
    '台灣族群強烈建議開立前檢驗 HLA-B*5801 基因！腎功能不全為致命性 SJS/TEN/DRESS 最強危險因子，務必「低起始、慢滴定」！' 'ACR 2020 Gout Guidelines / TFDA'),

  (New-RenalRule 'REN-077' 'Febuxostat (Feburic / Feuri 福避痛)' '\bfebuxostat\b|\bfeburic\b|\bfeuri\b|\bfebuton\b' '止痛/痛風/免疫' 'CrCl' 'Standard' 'CrCl <30 上限 40 mg/日' `
    'CrCl ≥30: 40–80 mg QD（輕中度腎衰 CrCl 30–89 無須調整）' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整 (40–80 mg QD)' `
    'CrCl 15–29: 建議上限 40 mg QD（輕中度暴露上升但仍較 Allopurinol 安全）' `
    'CrCl <15: 臨床實務可用 20–40 mg QD（監測肝功能與心血管風險）' `
    'HD: 20–40 mg QD（不需透析後補服）。' `
    '禁止與 Azathioprine / 6-MP 併用！具心血管死亡風險警訊，冠心病史患者須權衡利弊。' 'FDA Label / ACR 2020 Gout Guidelines'),

  (New-RenalRule 'REN-078' 'Benzbromarone (Euricon 優力康)' '\bbenzbromarone\b|\beuricon\b' '止痛/痛風/免疫' 'eGFR' 'High' 'eGFR <30 效果差且建議避免' `
    'eGFR ≥50: 50–100 mg QD（須大量飲水並留意尿路結石）' `
    'eGFR ≥50: 無須調整' `
    'eGFR 30–49: 排尿酸療效減弱，謹慎使用 50 mg QD 並監測肝功能 (ALT/AST)' `
    'eGFR <30: 禁止／不建議使用（促尿酸排泄機轉於重度腎衰竭無效且增加結石與肝毒性風險）' `
    'eGFR <15: 禁止使用' `
    '不建議用於血液透析患者。' `
    '用藥前 6 個月定期追蹤肝功能；重度 CKD 降尿酸請改選 Febuxostat 或低起始 Allopurinol。' '台灣痛風診治指引 / TFDA 仿單'),

  (New-RenalRule 'REN-079' 'Colchicine (秋水仙素)' '\bcolchicine\b' '止痛/痛風/免疫' 'CrCl' 'High' 'CrCl <30 減量／併 3A4 抑制劑禁忌' `
    'CrCl ≥30: 急性發作首劑 1 mg(2錠) 1 小時後 0.5 mg；預防 0.5 mg QD–BID' `
    'CrCl ≥30: 無須調整（惟併用 CYP3A4/P-gp 抑制劑須減量）' `
    'CrCl 30–49: 密切留意腹瀉、肌痛與血球；若併用 Clarithromycin/Paxlovid/Cyclosporine 屬絕對禁忌！' `
    'CrCl <30: 預防劑量降至 0.5 mg QOD（隔日半錠或 0.3 mg QD）；急性發作療程不得於 2 週內重複，且優先改用短期類固醇！' `
    'CrCl <15: 避免重複療程；預防上限 0.5 mg 每週 2–3 次' `
    'HD: 急性發作單次上限 0.5 mg×1（2 週內不可重複）；預防 0.5 mg 每週 2 次（不被血液透析移除！）。' `
    '腎衰患者蓄積極易引發致命性全血球低下與神經肌病變；任何程度腎不全皆嚴禁併用強效 CYP3A4/P-gp 抑制劑！' 'FDA Label / ACR 2020'),

  (New-RenalRule 'REN-080' 'Methotrexate (MTX 滅殺除炎)' '\bmethotrexate\b|\bm\.t\.x\.|\bm t x\b' '止痛/痛風/免疫' 'CrCl' 'High' 'CrCl <50 減半／<30 禁用' `
    'CrCl ≥50: 風濕免疫低劑量 7.5–25 mg「每週一次」＋ 補充葉酸' `
    'CrCl ≥50: 依常規每週劑量' `
    'CrCl 30–49: 劑量減半 (50%) 並密集追蹤全血球 (CBC)、肝腎功能與口腔潰瘍' `
    'CrCl <30: 禁止使用！（腎排除受阻極易引發致命性全血球低下與黏膜潰瘍）' `
    'CrCl <15: 絕對禁止使用' `
    '禁忌用於血液透析患者（不被常規透析有效清除）。' `
    '高警訊：風濕免疫處方為「每週一次」切勿誤開每日！嚴禁併用 TMP-SMX (Baktar) 及腎衰竭併用 NSAIDs！' 'ACR Guidelines / Lexicomp'),

  (New-RenalRule 'REN-081' 'NSAIDs / COX-2 抑制劑 (Ketorolac / Diclofenac / Ibuprofen / Naproxen / Meloxicam / Celecoxib / Etoricoxib)' '\bketorolac\b|\blaston\b|\bdiclofenac\b|\bvoren\b|\bmeitifen\b|\baceclofenac\b|\bacemetacin\b|\bibuprofen\b|\bnaproxen\b|\bmeloxicam\b|\bmopik\b|\bcelecoxib\b|\bcelebrex\b|\brelecox\b|\betoricoxib\b|\barcox|\bparecoxib\b|\bdynastat\b|\bindomethacin\b|\bpiroxicam\b|\betodolac\b|\bmefenamic\b' '止痛/痛風/免疫' 'eGFR' 'High' 'eGFR <30 避免／Ketorolac 腎衰禁用' `
    'eGFR ≥60: 最低有效劑量、最短療程使用（Ketorolac 總療程 ≤5 天）' `
    'eGFR 45–59: 盡量短期使用並監測 SCr、血鉀與血壓（避免與 ACEI/ARB + 利尿劑構成三重腎擊）' `
    'eGFR 30–44: 強烈建議避免長期使用（Ketorolac / Parecoxib 須減半且限短期）；優先改用 Acetaminophen 或外用凝膠' `
    'eGFR <30: 禁止／避免使用所有全身性 NSAIDs 與 COX-2 抑制劑！（極易誘發急性腎衰竭、高血鉀與心衰竭惡化）' `
    'eGFR <15: 避免使用（尚存殘餘腎功能者絕對避免）' `
    'HD: 盡量避免；無殘餘腎功能之透析患者若短期必用須注意消化道出血與血鉀上升。' `
    'Ketorolac 腎毒性最高，中重度腎不全屬絕對禁忌；COX-2 抑制劑 (Celecoxib/Etoricoxib) 對腎臟血流之傷害與傳統 NSAID 相同！' 'KDIGO 2024 / FDA Label'),

  (New-RenalRule 'REN-082' 'Tramadol (Tramal / Traceton / Wontran 妥美亭)' '\btramadol\b|\btramal\b|\btraceton\b|\bultracet\b|\bwontran\b' '止痛/痛風/免疫' 'CrCl' 'High' 'CrCl <30 延長至 Q12H／禁用 ER' `
    'CrCl ≥30: 速釋 50–100 mg Q4–6H (Max 400 mg/日)；複方 Traceton 1–2 錠 Q4–6H (Max 8 錠/日)' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須強制調整，但高齡建議低劑量起始' `
    'CrCl <30: 速釋間隔拉長至「Q12H」，每日最大上限 200 mg/日（Traceton 上限 2 錠 Q12H）；【Wontran ER 緩釋錠於 CrCl <30 禁止使用！】' `
    'CrCl <15: 上限 ≤200 mg/日 (Q12H)，避免 ER 緩釋劑型' `
    'HD: 透析清除率 <7%，維持 Q12H 上限 200 mg/日，不須透析後補服。' `
    '腎衰蓄積會顯著增加呼吸抑制、低血糖與癲癇發作風險；Wontran ER 緩釋劑型 CrCl <30 禁用！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-083' 'Morphine / Codeine / Meperidine (鴉片類止痛藥)' '\bmorphine\b|\bcodeine\b|\bmeperidine\b|\bpethidine\b' '止痛/痛風/免疫' 'CrCl' 'High' 'CrCl <30 避免／改用 Fentanyl' `
    'CrCl ≥50: 依疼痛程度滴定（Meperidine 僅限極短期使用）' `
    'CrCl 50–89: 標準起始並監測鎮靜程度' `
    'CrCl 30–49: Morphine 減量 25%（活性代謝物 M6G 蓄積）；Meperidine 應避免使用（Normeperidine 致抽搐！）' `
    'CrCl <30: 【強烈建議避免 Morphine、Codeine 與 Meperidine！】活性代謝物嚴重蓄積致延遲性呼吸抑制與肌陣攣；請改用 Fentanyl 或 Buprenorphine！' `
    'CrCl <15: 禁用 Meperidine，避免 Morphine/Codeine，改用 Fentanyl 或 Hydromorphone(謹慎減量)' `
    'HD: 避免 Morphine/Codeine/Meperidine；疼痛控制首選 Fentanyl（肝臟代謝無活性腎排泄代謝物）。' `
    'Morphine 代謝物 M3G/M6G 與 Meperidine 代謝物 Normeperidine 均由腎排除，CKD 患者極易中毒！' 'NCCN Pain Guidelines / KDIGO'),

  # ======================== 腸胃 / 泌尿 / 骨鬆 / 過敏 / 其他 ========================
  (New-RenalRule 'REN-084' 'Famotidine (Ulstop / Famo 悅潰止)' '\bfamotidine\b|\bulstop\b|\bfamo\b|\bfadin\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'Standard' 'CrCl <50 劑量減半或改 QOD' `
    'CrCl ≥50: 20 mg BID 或 40 mg HS（IV 20 mg Q12H）' `
    'CrCl ≥50: 無須調整' `
    'CrCl 30–49: 劑量減半（改 20 mg QD；或 20 mg Q24H IV）' `
    'CrCl <30: 20 mg Q24–48H（高齡建議 20 mg QOD 以防中樞譫妄！）' `
    'CrCl <15: 20 mg Q48H' `
    'HD: 20 mg Q24–48H（透析清除極微，無須補服）。' `
    '約 70% 經腎原型排泄；高齡住院 CKD 病人未減量 Famotidine 為常見可逆性「院內譫妄」原因之一！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-085' 'Cimetidine (Gastrodin / Funwihu)' '\bcimetidine\b|\bgastrodin\b|\bfunwihu\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'Standard' 'CrCl <50 減量／優先換 PPI 或減量 Famotidine' `
    'CrCl ≥50: 200–400 mg BID–QID' `
    'CrCl ≥50: 無須調整' `
    'CrCl 30–49: 300 mg Q12H（或日總量減半）' `
    'CrCl <30: 300 mg Q12H（嚴重腎衰減為 300 mg Q24H；譫妄風險高）' `
    'CrCl <15: 300 mg Q24H' `
    'HD: 300 mg Q24H 透析後給藥。' `
    '會抑制腎小管分泌肌酸酐使 SCr 偽性上升，且多重 CYP 交互作用多，臨床建議改換其他制酸藥。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-086' 'Metoclopramide (Primperan / Promeran 腹寧朗)' '\bmetoclopramide\b|\bprimperan\b|\bpromeran\b|\bdimotil\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'Standard' 'CrCl <40–60 劑量減半' `
    'CrCl ≥60: 5–10 mg TID–QID（每日上限 30 mg，療程盡量 ≤12 週）' `
    'CrCl ≥60: 無須調整' `
    'CrCl 40–59: 減量 25%（CrCl ≤40 即減半！）' `
    'CrCl 10–39: 劑量減半 (50%，例：5 mg BID–TID)' `
    'CrCl <10: 減至原劑量 25–50%（例：5 mg QD–BID）' `
    'HD: 減至原量 25–50%（透析幾乎不清除，不須補服）。' `
    '腎衰蓄積顯著增加錐體外症候群 (EPS) 與遲發性運動障礙風險；巴金森氏症患者應避免。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-087' 'Cetirizine (Hiros) / Levocetirizine (Xyzal 驅異樂)' '\bcetirizine\b|\bcetimin\b|\bhiros\b|\blevocetirizine\b|\bxyzal\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'Standard' 'CrCl <50 減半／<10 禁用 Xyzal' `
    'CrCl ≥50: Cetirizine 10 mg QD；Levocetirizine (Xyzal) 5 mg QD' `
    'CrCl ≥50: 無須調整（Xyzal 於 CrCl 50–79 可 2.5 mg QD，臨床多 CrCl <50 起減半）' `
    'CrCl 30–49: Cetirizine 5 mg QD；Levocetirizine 2.5 mg QD（半錠 QD 或 5 mg QOD）' `
    'CrCl 10–29: Cetirizine 5 mg QOD；Levocetirizine 2.5 mg QOD（每週 2 次）' `
    'CrCl <10: Levocetirizine (Xyzal) 仿單禁用！Cetirizine 減至 5 mg 每週 2–3 次' `
    'HD: Xyzal 禁用；過敏治療可改用 Fexofenadine 60 mg QD（較少中樞鎮靜）。' `
    'Hiros 含 Pseudoephedrine，腎衰竭亦易蓄積引起高血壓與心悸失眠。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-088' '膀胱過動症用藥 (Solifenacin / Tolterodine / Trospium / Mirabegron)' '\bsolifenacin\b|\bvesicare\b|\btolterodine\b|\bdetrusitol\b|\buridin\b|\btrospium\b|\buracare\b|\bmirabegron\b|\bbetmiga\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'Standard' 'CrCl <30 減半或限制上限' `
    'CrCl ≥30: Solifenacin 5–10 mg QD；Tolterodine 2 mg BID (ER 4 mg QD)；Mirabegron 25–50 mg QD' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整（監測尿滯留與血壓）' `
    'CrCl 15–29: Solifenacin 上限 5 mg QD；Tolterodine 減半 (1 mg BID 或 ER 2 mg QD)；Trospium 20 mg QD；Mirabegron 上限 25 mg QD' `
    'CrCl <15: Solifenacin 上限 5 mg QD；Mirabegron (eGFR <15) 不建議使用' `
    'HD: Mirabegron 不建議使用；抗膽鹼藥依 CrCl <30 減量使用。' `
    '本院 Betmiga (Mirabegron) 為 25/50 mg 緩釋錠，eGFR 15–29 上限為 25 mg QD，切勿剝半或磨粉！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-089' '雙磷酸鹽骨鬆藥 (Alendronate / Zoledronic / Ibandronic)' '\balendronate\b|\bfosamax\b|\bzoledronic\b|\bzobonic\b|\bibandronic\b|\bkeybone\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'High' 'CrCl <30–35 禁用／改 Denosumab' `
    'CrCl ≥35: Alendronate 70 mg QW；Zoledronic 4–5 mg IV；Ibandronic 3 mg IV Q3M' `
    'CrCl 35–60: 維持標準（Zoledronic 腫瘤骨轉移 4 mg 方案於 CrCl 50–60 減至 3.5 mg、CrCl 40–49 改 3.3 mg、CrCl 30–39 改 3 mg）' `
    'CrCl 35–49: Alendronate 與 Ibandronic 維持標準；Zoledronic 骨鬆 (5 mg) 可用，腫瘤 (4 mg) 須減量' `
    'CrCl <30–35: 【禁止／不建議使用！】（Alendronate/Zoledronic 門檻 CrCl <35；Ibandronic 門檻 CrCl <30）' `
    'CrCl <15: 絕對避免使用；骨鬆治療請改用不經腎排除之 Denosumab (Prolia)（惟須嚴密防低血鈣！）' `
    'HD: 避免雙磷酸鹽（若改用 Denosumab 務必預先確認維生素 D 與血鈣正常，以防嚴重致命低血鈣）。' `
    '重度腎衰使用雙磷酸鹽易致無動力性骨病變與急性腎小管壞死！' 'FDA Label / AACE Osteoporosis Guidelines'),

  (New-RenalRule 'REN-090' 'Tranexamic Acid (Transamin 斷血炎)' '\btranexamic\b|\btransamin\b|\btrand\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'Standard' 'SCr >1.4 / CrCl <50 需減量防血栓與抽搐' `
    '正常腎功能 (SCr <1.4): IV 10 mg/kg Q6–8H；口服 500–1000 mg TID' `
    'CrCl 50–89 (SCr 1.4–2.8): 改為 10 mg/kg IV Q12H（或口服減至原量 50–66%）' `
    'CrCl 30–49 (SCr 1.4–2.8): 10 mg/kg IV Q12H；口服 500 mg BID' `
    'CrCl 15–29 (SCr 2.8–5.7): 10 mg/kg IV Q24H；口服 250–500 mg QD–BID' `
    'CrCl <15 (SCr >5.7): 5 mg/kg IV Q24H 或 10 mg/kg Q48H' `
    'HD: 5–10 mg/kg IV Q24–48H，透析後給藥。' `
    '約 95% 經腎原型排泄！腎衰竭未減量會大幅提高靜脈栓塞與高劑量誘發癲癇風險。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-091' 'Phenazopyridine (Uroprin 泌尿道止痛)' '\bphenazopyridine\b|\buroprin\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'High' 'CrCl <50 禁用' `
    'CrCl ≥50: 100–200 mg TID 飯後，療程最多 2 天' `
    'CrCl ≥50: 短期 ≤2 天使用（尿液呈橘紅色屬正常）' `
    'CrCl <50: 【禁止使用！】（幾乎全經腎排泄，蓄積易致急性腎衰竭、溶血性貧血、高鐵血紅素血症與黃疸！）' `
    'CrCl 15–29: 絕對禁止使用' `
    'CrCl <15: 絕對禁止使用' `
    '絕對禁忌用於血液透析患者。' `
    '本院品項 URO06 (Uroprin 100mg)：CrCl <50 即為禁忌，且腎功能正常者療程亦勿超過 2 天！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-092' 'Hydroxyurea (Hydrea 愛治膠囊)' '\bhydroxyurea\b|\bhydrea\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'High' 'CrCl <60 起始劑量減半 (50%)' `
    'CrCl ≥60: 依血液科適應症標準劑量' `
    'CrCl ≥60: 無須調整' `
    'CrCl 30–59: 起始劑量減少 50%，並嚴密每週追蹤全血球計數 (CBC/DC)！' `
    'CrCl 15–29: 起始劑量減少 50%，密集追蹤骨髓抑制' `
    'CrCl <15: 起始劑量減少 50%（依血球耐受度調整）' `
    'HD: 減量 50%，於血液透析結束後給藥。' `
    '具顯著骨髓抑制毒性，腎功能不全大幅增加白血球與血小板低下風險。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-093' 'Desmopressin (Minirin 迷你寧)' '\bdesmopressin\b|\bminirin\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'High' 'CrCl <50 禁用(夜尿/抗利尿用途)' `
    'CrCl ≥50: 依尿崩症或夜間多尿標準劑量（晚間限水）' `
    'CrCl ≥50: 標準劑量，追蹤血鈉 Na+' `
    'CrCl <50: 【禁止使用！】（抗利尿用途於中重度腎衰極易誘發嚴重低血鈉水中毒與意識昏迷）' `
    'CrCl 15–29: 禁止使用' `
    'CrCl <15: 禁止使用' `
    '尿崩症/夜尿禁忌（僅血友病/vWD 止血用途於血液科嚴密監控下評估）。' `
    '65 歲以上長者開立 Minirin 治夜尿前必測基準血鈉與 CrCl，並於給藥後 3 天內複驗 Na+！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-094' 'Sugammadex (Bridion 布瑞亭)' '\bsugammadex\b|\bbridion\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'High' 'CrCl <30 仿單不建議使用' `
    'CrCl ≥30: 依神經肌肉阻斷深度 2–4 mg/kg（緊急 16 mg/kg）IV' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整' `
    'CrCl <30: 仿單不建議使用（Sugammadex-Rocuronium 複合物高度依賴腎排除，半衰期由 2 小時延長至 >19–48 小時）' `
    'CrCl <15: 仿單不建議使用（惟實務緊急難插管搶救時麻醉科可能權衡使用並延長術後監護）' `
    'HD: 高通量透析器可移除部分複合物，一般麻醉仍優先改用 Cisatracurium + Neostigmine。' `
    '重度腎衰患者麻醉肌鬆建議優先改用經 Hofmann 降解、不依賴腎臟之 Cisatracurium (Nimbex)！' 'FDA Label / Anesthesiology Guidelines'),

  (New-RenalRule 'REN-095' 'Potassium Supplements (鉀離子補充劑 KCl / K-Glu / U-Citra)' '\bkcl\b|\bpotassium chloride\b|\bconst-k\b|\bpotassium gluconate\b|\bk-glu\b|\bu-citra\b|\bpot\. citrate\b|\bpot\. phosphate\b' '腸胃/泌尿/骨鬆/其他' 'eGFR' 'High' 'eGFR <30 慎用／無尿或高血鉀禁用' `
    'eGFR ≥60: 依低血鉀程度補充（口服 20–40 mEq/日；IV 濃度與速率受限）' `
    'eGFR ≥60: 依血鉀數值補充' `
    'eGFR 30–59: 減量補充並密集追蹤血清鉀（尤併用 ACEI/ARB 或 MRA 時）' `
    'eGFR <30: 除非抽血證實明確低血鉀，否則避免補充！（極高風險引發致命性高血鉀與心室顫動）' `
    'eGFR <15 / 無尿: 禁止常規補充（僅於證實低血鉀時採低劑量並在心電圖監護下補充）' `
    'HD: 除非抽血明確低血鉀，否則禁止補鉀。' `
    '高警訊電解質！補鉀前務必核對最新血清鉀離子 (K+) 與尿量。' 'ISMP High-Alert / KDIGO'),

  (New-RenalRule 'REN-096' 'Iodinated Contrast (含碘顯影劑 Iopamiro / Ultravist / Omnipaque)' '\biopamidol\b|\biopamiro\b|\biopromide\b|\bultravist\b|\biohexol\b|\bomnipaque\b|\biobitridol\b|\biodixanol\b' '腸胃/泌尿/骨鬆/其他' 'eGFR' 'High' 'eGFR <30 須預防性水化／停 Metformin' `
    'eGFR ≥45: 無須特殊水化（仍建議檢查前後適當補充水分）' `
    'eGFR ≥45: 常規使用（最低診斷所需劑量）' `
    'eGFR 30–44: 若合併動脈注射或急重症 AKI 風險，評估預防性 0.9% NS 靜脈水化；暫停腎毒性藥與 Metformin 48 小時' `
    'eGFR <30: 高風險顯影劑腎病變 (CI-AKI)！強烈建議檢查前後給予等張生理食鹽水靜脈水化 (1 mL/kg/hr×6–12h)、停用 NSAIDs/Metformin，並於 48–72 小時複驗 SCr' `
    'eGFR <15 (未透析): 嚴格評估替代無顯影檢查（如 MRI/超音波）；若必做須充分水化與腎臟科會診' `
    'HD: 無須為移除顯影劑而額外緊急加洗透析（按原定排程透析即可），但尚存殘餘腎功能者仍須留意保護。' `
    '依 ACR 指引：靜脈注射低滲/等滲顯影劑於 eGFR <30 風險顯著升高，請一併核對 Metformin 停藥 48 小時規範！' 'ACR Manual on Contrast Media 2024 / KDIGO'),

  # ======================== 全面品項清查補齊 (REN-097 ~ REN-148) ========================
  (New-RenalRule 'REN-097' 'Silodosin (Urief 優列扶 4mg)' '\bsilodosin\b|\burief\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'High' 'CrCl 30–50 減半／<30 禁忌' `
    'CrCl ≥50: 4 mg BID 隨餐服用（台灣仿單；美 FDA 8 mg QD 隨餐）' `
    'CrCl ≥50: 無須調整 (4 mg BID 隨餐)' `
    'CrCl 30–50: 劑量減半為 4 mg QD（或 2 mg BID）隨餐服用，留意姿勢性低血壓與頭暈' `
    'CrCl <30: 【絕對禁忌使用 (Contraindicated)！】腎功能重度不全使血中暴露量上升逾 3 倍，極易引發嚴重姿勢性低血壓與暈厥' `
    'CrCl <15: 絕對禁止使用' `
    '禁忌用於血液透析患者。' `
    'CrCl <30 之攝護腺肥大 (BPH) 患者請改選無須依腎功能調整之 Tamsulosin (Tamso / Alfatam)！' 'TFDA 台灣仿單 / FDA Label / Lexicomp'),

  (New-RenalRule 'REN-098' 'Alfuzosin (Xatral XL 10mg 扎特)' '\balfuzosin\b|\bxatral\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'Standard' 'CrCl <30 慎用／部分指引避免' `
    'CrCl ≥30: 10 mg QD 飯後整粒吞服（不可磨粉或咬碎）' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 10 mg QD（留意血壓變化）' `
    'CrCl <30: 血中濃度上升約 50%，台灣/歐盟仿單建議「不建議使用」或極度慎用（FDA 標示慎用），BPH 治療建議優先改選 Tamsulosin' `
    'CrCl <15: 避免使用' `
    '不建議用於血液透析患者。' `
    '同時留意重度肝功能不全 (Child-Pugh B/C) 與併用強效 CYP3A4 抑制劑屬絕對禁忌。' 'TFDA 仿單 / EMA SmPC / FDA Label'),

  (New-RenalRule 'REN-099' 'Lercanidipine (Zanidip 10mg 利壓)' '\blercanidipine\b|\bzanidip\b' '心血管/利尿劑' 'CrCl' 'High' 'CrCl <30 仿單禁忌使用' `
    'CrCl ≥30: 10 mg QD 飯前至少 15 分鐘服用（可增至 20 mg QD）' `
    'CrCl ≥30: 無須調整（輕中度腎衰增量至 20 mg 時須謹慎）' `
    'CrCl 30–49: 維持 10 mg QD，若須增量至 20 mg 應嚴密監測血壓與下肢水腫' `
    'CrCl <30: 【TFDA / EMA 仿單列為禁忌使用！】建議改用不須腎調之 Amlodipine 或 Nifedipine SR' `
    'CrCl <15: 禁止使用' `
    '禁忌用於血液透析患者。' `
    '為少數於重度腎功能不全 (CrCl <30) 被仿單列為「禁忌」之 DHP-CCB 降壓藥！' 'TFDA 台灣仿單 / EMA SmPC / Lexicomp'),

  (New-RenalRule 'REN-100' 'Bowklean (Picosulfate/MgO/Citric acid 清腸粉)' '\bbowklean\b|\bpicosulfate\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'High' 'CrCl <30 絕對禁忌使用' `
    'CrCl ≥30: 依大腸鏡清腸衛教時間分 2 包沖泡服用，並補充足量水分與電解質' `
    'CrCl ≥30: 可使用（須充分補水以防脫水與低血鈉）' `
    'CrCl 30–49: 慎用並加強補水與電解質監測（高齡長者優先考慮改用等滲 PEG 清腸劑）' `
    'CrCl <30: 【絕對禁忌使用！】含高量氧化鎂 (MgO) 與滲透利尿風險，極易引發致命性高血鎂、嚴重低血鈉抽搐及急性腎衰竭！' `
    'CrCl <15: 絕對禁止使用' `
    '絕對禁忌用於血液透析患者！大腸鏡清腸請改用 Polyethylene Glycol (PEG) 類製劑。' `
    '高齡、心衰竭或併用 ACEI/ARB/利尿劑/NSAID 者清腸期間務必監測電解質與腎功能！' 'TFDA 台灣仿單 / FDA Label / ASGE Guidelines'),

  (New-RenalRule 'REN-101' 'Sodium Phosphate Enema (Evac enema 磷酸鈉灌腸液)' '\bevac enema\b|\bsod biphosphate\b|\bsod phosphate\b' '腸胃/泌尿/骨鬆/其他' 'eGFR' 'High' 'eGFR <30–60 避免／防致命高血磷' `
    '正常腎功能: 單次直腸灌腸（24 小時內勿超過 1 劑）' `
    'eGFR ≥60: 限單次短期使用' `
    'eGFR 30–59: 慎用並避免重複給藥（高齡患者建議改用甘油球或口服滲透瀉劑）' `
    'eGFR <30: 【禁止／強烈建議避免！】直腸吸收磷酸鹽可引發致命性高血磷、嚴重低血鈣抽搐、QT 延長及急性磷酸鹽腎病變！' `
    'eGFR <15: 禁止使用' `
    '禁忌用於血液透析患者！便秘處置請改用甘油灌腸 (Glycerin) 或 Lactulose / PEG。' `
    'FDA 曾針對含磷酸鈉灌腸液發布嚴重腎與電解質死亡警訊，高齡與 CKD 患者務必避開！' 'FDA Drug Safety Communication / Lexicomp'),

  (New-RenalRule 'REN-102' 'Magnesium Oxide (MgO 250mg) / MgSO4 注射劑' '\bmag oxide\b|\bmgo\b|\bmgso4\b|\bmagnesium sulfate\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'High' 'CrCl <30 避免長期或高劑量／防高血鎂' `
    'CrCl ≥30: 制酸/軟便 250–500 mg TID–QID；靜脈 MgSO4 依低血鎂或子癲前症規範' `
    'CrCl ≥30: 可常規使用' `
    'CrCl 30–49: 短期低劑量可用；長期每日服用軟便建議定期追蹤血鎂 (Mg2+)' `
    'CrCl <30: 【避免長期或高劑量使用！】腎臟排鎂嚴重受阻，極易蓄積引發高血鎂症（肌無力、深肌腱反射消失、低血壓、心搏過緩、呼吸抑制）；IV MgSO4 須減半劑量並頻測血鎂！' `
    'CrCl <15: 避免口服 MgO（軟便改用 Lactulose / Sennoside / PEG）；IV MgSO4 須減量 50% 並每 4–6 小時監測血鎂' `
    'HD: 避免常規口服 MgO 軟便（透析患者常見慢性高血鎂）。' `
    '台灣臨床極常長期開立 MgO 軟便，CKD Stage 4–5 長者出現不明嗜睡、低血壓或心搏過緩時務必立即檢驗血鎂並停用 MgO！' 'KDIGO / Lexicomp / TFDA 警訊'),

  (New-RenalRule 'REN-103' '含鋁制酸劑 / Sucralfate (Algitab / SUCA / Aluzaine / Nolidin / Strocain)' '\balgitab\b|\bsuca\b|\bsucralfate\b|\baluzaine\b|\bnolidin\b|\bstrocain\b|\bal\(oh\)3|\baluminum\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'High' 'CrCl <30 避免長期使用／防鋁中毒' `
    'CrCl ≥30: 依胃潰瘍/胃食道逆流常規劑量（注意與其他藥間隔 2 小時）' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 短期使用安全，避免同時併用檸檬酸鹽類（如 U-Citra/鈣檸檬酸鹽會大幅增加鋁吸收！）' `
    'CrCl <30: 【避免長期使用！】微量吸收之鋁無法由腎排除，蓄積易致透析腦病變、抗紅血球生成素性貧血與骨軟化症；潰瘍治療優先改選 PPI' `
    'CrCl <15: 禁止長期使用（尤其嚴禁併用含 Citrate 製劑！）' `
    'HD: 避免使用含鋁制酸劑與 Sucralfate（鋁高度蛋白結合無法由常規透析清除）。' `
    '特別注意：鋁製劑與含檸檬酸鹽 (Citrate) 藥品併用可使腸道鋁吸收暴增 5–10 倍，CKD 患者務必避開！' 'KDIGO CKD-MBD Guidelines / Lexicomp'),

  (New-RenalRule 'REN-104' 'Denosumab (Prolia 60mg 保骼麗 / Xgeva 120mg 癌骨瓦)' '\bdenosumab\b|\bprolia\b|\bxgeva\b' '腸胃/泌尿/骨鬆/其他' 'eGFR' 'High' 'eGFR <30 黑框警訊：致命性嚴重低血鈣！' `
    '全範圍腎功能: 均無須調整劑量（Prolia 60 mg SC Q6M；Xgeva 120 mg SC Q4W）' `
    'eGFR ≥30: 維持標準劑量，常規補充鈣與維生素 D' `
    'eGFR 30–49: 維持標準劑量，施打前確認校正血鈣與 25(OH)D 正常' `
    'eGFR <30: 【2024 FDA 黑框警訊 (Boxed Warning)！】不須減量，但 CKD Stage 4–5 施打後發生「致命性嚴重低血鈣、抽搐與心律不整」風險極高！施打前必測 Ca2+/P/PTH/25(OH)D 排除 CKD-MBD，並預先補充足量鈣與活性維生素 D (Calcitriol)！' `
    'eGFR <15: 同 eGFR <30，須與腎臟科共同評估 CKD-MBD；施打後第 1–4 週密集追蹤血鈣（常於第 7–14 天降至最低點！）' `
    'HD: 不須調整劑量，但低血鈣風險最高！施打前須確保 25(OH)D、PTH 與血鈣達標，並於給藥後每週追蹤血清鈣至少 1 個月。' `
    '雖是 CKD 骨鬆替代雙磷酸鹽的重要選項，但 2024 FDA 已新增黑框警訊，切勿未查血鈣與維生素 D 即施打！' 'FDA Boxed Warning 2024 / KDIGO'),

  (New-RenalRule 'REN-105' 'Acetazolamide (Diamox 丹木斯 250mg)' '\bacetazolamide\b|\bdiamox\b' '心血管/利尿劑' 'CrCl' 'High' 'CrCl 10–50 限 ≥Q12H／<10 禁用' `
    'CrCl >50: 250 mg Q6–12H（高山症 125–250 mg Q12H）' `
    'CrCl >50: 無須調整' `
    'CrCl 10–50: 給藥間隔不可短於 Q12H（上限 250 mg Q12H，密切監測 HCO3- 與血鉀）' `
    'CrCl 10–29: 間隔 ≥Q12H，且利尿效果顯著下降，易引發嚴重代謝性酸中毒與中樞嗜睡/感覺異常' `
    'CrCl <10: 【禁止／避免使用！】（幾乎 100% 經腎原型排除，無效且具嚴重中樞與酸中毒毒性）' `
    'HD: 禁止使用（若青光眼絕對必用，須眼科與腎臟科共同評估極低劑量）。' `
    '同時注意低血鈉、低血鉀、高氯性代謝性酸中毒與磺胺過敏風險；併用 Metformin 須追蹤酸鹼平衡。' 'Lexicomp / FDA Label'),

  (New-RenalRule 'REN-106' 'Dorzolamide/Timolol (Cosopt 舒露瞳眼藥水)' '\bdorzolamide\b|\bcosopt\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'High' 'CrCl <30 仿單不建議使用' `
    'CrCl ≥30: 患眼每次 1 滴 BID' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 可常規使用（點眼後壓迫鼻淚管 1–2 分鐘減少全身吸收）' `
    'CrCl <30: 【FDA / TFDA 仿單不建議使用！】Dorzolamide 為碳酸酐酶抑制劑且主要經腎原型排泄，重度腎衰易全身蓄積' `
    'CrCl <15: 不建議使用（建議眼科評估改用其他非 CAI 類降眼壓藥水）' `
    'HD: 不建議使用。' `
    '少數具明確「CrCl <30 不建議」之眼用複方製劑！同時含 Timolol 須留意支氣管痙攣與心搏過緩。' 'FDA Label / TFDA 仿單'),

  (New-RenalRule 'REN-107' 'Cefoperazone/Sulbactam (Brosym / Zefotam 博益欣)' '\bcefoperazone\b|\bbrosym\b|\bzefotam\b' '抗菌/抗黴菌' 'CrCl' 'High' 'CrCl ≤30 依 Sulbactam 上限減量' `
    'CrCl >30: 2 g (1+1 g) 至 4 g (2+2 g) IV Q12H（重症 Sulbactam 每日上限 4 g）' `
    'CrCl >30: 無須調整（Cefoperazone 主要經膽汁排泄，但 Sulbactam 高度經腎排泄！）' `
    'CrCl 31–49: 無須調整（惟合併肝硬化時 Cefoperazone 每日上限 4 g）' `
    'CrCl 15–30: 【依 Sulbactam 成分限額！】Sulbactam 最高 1 g Q12H（即 Brosym/Zefotam 1+1 g IV Q12H 為上限，每日總量不超過 4 g 複方！）' `
    'CrCl <15: 【Sulbactam 最高 500 mg Q12H（每日總量 1 g）！】即 Brosym/Zefotam 1+1 g 最多 Q24H（或 0.5+0.5 g Q12H）' `
    'HD: 同 CrCl <15（1+1 g IV Q24H），務必於「血液透析結束後」給藥（Sulbactam 可被透析清除）。' `
    '臨床極易忽略的陷阱：雖 Cefoperazone 走肝膽排泄，但複方中的 Sulbactam 75–85% 經腎排除，CrCl ≤30 務必依 Sulbactam 限額調降！' 'TFDA 台灣仿單 / Sanford Guide'),

  (New-RenalRule 'REN-108' 'Linezolid (Zyvox / Prezolid 采福適 600mg)' '\blinezolid\b|\bzyvox\b|\bprezolid\b' '抗菌/抗黴菌' 'eGFR' 'High' 'eGFR <60 血小板低下風險暴增／HD 後給藥' `
    '全範圍腎功能: 仿單標準劑量 600 mg PO/IV Q12H（無強制起始減量）' `
    'eGFR ≥60: 600 mg Q12H（使用 >14 天須每週監測 CBC）' `
    'eGFR 30–59: 維持 600 mg Q12H，但腎功能減退顯著增加藥物與代謝物蓄積及血小板低下風險，建議每週追蹤 CBC 2 次！' `
    'eGFR <30: 維持標準劑量須極度警覺「血小板低下 (發生率可達 40–60%) 與乳酸中毒」！療程 >7 天密集追蹤 CBC（部分 2024 TDM 實證顯示谷濃度過高時可由感染科評估改 600 mg QD 或 300 mg Q12H）' `
    'eGFR <15: 同 eGFR <30，密集監測 CBC、血紅素與乳酸，或考慮改用 Daptomycin / Teicoplanin' `
    'HD: 600 mg Q12H，透析日務必安排於「血液透析結束後」給藥（透析約移除 30% 原藥與代謝物）。' `
    '近年多項臨床實證指出 CKD 是 Linezolid 致嚴重血小板低下最強危險因子；同時留意其 MAOI 交互作用！' 'IDSA / Therapeutic Drug Monitoring 2024 / FDA Label'),

  (New-RenalRule 'REN-109' 'Metronidazole (Flagyl / Fuliclin / Sabs 服立治兒)' '\bmetronidazole\b|\bflagyl\b|\bfuliclin\b|\bfrotin\b|\bsabs\b' '抗菌/抗黴菌' 'CrCl' 'Standard' 'CrCl <10 慎用減量／HD 後給藥' `
    'CrCl ≥10: 500 mg PO/IV Q8H（困難梭狀桿菌 500 mg PO Q8H）' `
    'CrCl ≥10: 無須調整' `
    'CrCl 30–49: 無須調整' `
    'CrCl 10–29: 無須調整（監測周邊神經病變與中樞毒性）' `
    'CrCl <10 (未透析): 活性羥基代謝物蓄積風險升高；部分指引 (Sanford/Lexicomp) 建議維持常規或減半為 500 mg Q12H（重症感染仍優先維持足量並縮短療程）' `
    'HD: 維持標準 500 mg Q8H（或 Q12H），透析日於「血液透析結束後」給藥（透析可清除 40–65%）。' `
    '長期或高累積劑量 (>2 週) 於重度腎衰竭易誘發可逆性小腦共濟失調與周邊神經麻木。' 'Sanford Guide 2024 / Lexicomp'),

  (New-RenalRule 'REN-110' 'Nemonoxacin (Taigexyn 太捷信 250mg / 500mg)' '\bnemonoxacin\b|\btaigexyn\b' '抗菌/抗黴菌' 'CrCl' 'High' 'CrCl <50 慎用／CrCl <30 不建議使用' `
    'CrCl ≥50: 500 mg PO/IV Q24H（口服須空腹：飯前 1 小時或飯後 2 小時）' `
    'CrCl ≥50: 無須調整' `
    'CrCl 30–49: 台灣仿單顯示 AUC 上升約 40–60%，須謹慎使用並密切監測肝酵素、心電圖 QTc 與低血糖（部分專家評估可追蹤臨床反應或減量）' `
    'CrCl <30: 【台灣 TFDA 仿單不建議使用！】（約 60–70% 經腎原型排泄，重度腎衰半衰期與暴露量顯著倍增）' `
    'CrCl <15: 不建議使用' `
    '不建議用於血液透析患者。' `
    '國產新型無氟喹諾酮抗生素，主要經腎原型清除，開立前務必核對 CrCl ≥30！' 'TFDA 台灣仿單 / Clinical PK Studies'),

  (New-RenalRule 'REN-111' 'Minocycline (Minoline / Menocik 100mg)' '\bminocycline\b|\bminoline\b|\bmenocik\b' '抗菌/抗黴菌' 'CrCl' 'Standard' '腎功能不全上限 200 mg/日／防氮血症惡化' `
    'CrCl ≥80: 負荷 200 mg，之後 100 mg Q12H' `
    'CrCl 50–79: 維持每日總量 ≤200 mg，監測 BUN 與 SCr' `
    'CrCl 30–49: 每日最大總劑量嚴格不超過 200 mg/日；四環黴素抗合成代謝作用可能使 BUN 上升惡化氮血症' `
    'CrCl <30: 每日總量不超過 200 mg/日，建議優先改用對腎功能最安全之 Doxycycline！' `
    'CrCl <15: 建議改用 Doxycycline（完全不經腎蓄積且不加重氮血症）' `
    'HD: 優先改用 Doxycycline（Minocycline 不被透析清除）。' `
    '注意區分：Doxycycline 於 CKD 最安全不需調量；Minocycline 於腎衰竭會加重氮血症 (Azotemia) 且限制 ≤200 mg/日。' 'FDA Label / Sanford Guide'),

  (New-RenalRule 'REN-112' 'Telbivudine (Sebivo 600mg 喜必福)' '\btelbivudine\b|\bsebivo\b' '抗病毒' 'CrCl' 'High' 'CrCl <50 必須拉長給藥間隔' `
    'CrCl ≥50: 600 mg PO Q24H' `
    'CrCl ≥50: 無須調整' `
    'CrCl 30–49: 延長間隔為 600 mg Q48H（每 2 天一次）！' `
    'CrCl <30 (未透析): 延長間隔為 600 mg Q72H（每 3 天一次）！' `
    'CrCl <15 (未透析): 600 mg Q72H' `
    'HD: 延長間隔為 600 mg Q96H（每 4 天一次），且於血液透析「結束後」給藥（透析可清除約 23%）。' `
    '幾乎全經腎絲球過濾原型排除！未拉長間隔極易引發嚴重肌病變 (CK 飆升)、橫紋肌溶解與周邊神經病變！' 'FDA Label / TFDA 仿單'),

  (New-RenalRule 'REN-113' 'Remdesivir (Veklury 瑞德西韋 100mg)' '\bremdesivir\b|\bveklury\b' '抗病毒' 'eGFR' 'Standard' '2024 最新實證：全腎功能與 HD 均免調量' `
    '全範圍腎功能 (含 eGFR <30 與 HD): Day 1 負荷 200 mg IV，Day 2 起 100 mg IV Q24H（療程 3–5 天）' `
    'eGFR ≥30: 維持標準劑量，定期追蹤 ALT/AST 與 eGFR' `
    'eGFR 30–49: 維持標準劑量（免調量）' `
    'eGFR 15–29: 【2023–2025 FDA & 台灣疾管署最新核准】REDPINE 試驗證實安全有效，無須調整劑量！（不再因 SBECD 賦形劑列為禁忌）' `
    'eGFR <15: 維持標準劑量（免調量），監測肝功能 ALT/AST 與腎功能' `
    'HD: 維持標準劑量（Day 1 200 mg，Day 2–5 100 mg QD），可於透析前或透析後給藥，無須調整劑量。' `
    '最新實證更新重點：Remdesivir 已成為 eGFR <30 / 透析 COVID-19 住院患者之重要免調量首選抗病毒藥；若 ALT >10 倍上限須停藥。' 'FDA Label 2024 / 台灣疾管署 COVID-19 診治指引'),

  (New-RenalRule 'REN-114' 'Epclusa (Sofosbuvir/Velpatasvir C 肝口服藥)' '\bepclusa\b|\bsofosbuvir\b|\bvelpatasvir\b' '抗病毒' 'eGFR' 'Standard' '最新實證：含 eGFR <30 與 HD 均免調量' `
    '全範圍腎功能 (含 eGFR <30 與 HD): 400/100 mg 1 錠 PO QD × 12 週' `
    'eGFR ≥30: 維持 1 錠 QD' `
    'eGFR 30–49: 維持 1 錠 QD' `
    'eGFR 15–29: 【FDA / AASLD 最新指引核准】維持 1 錠 QD 無須調整（雖代謝物 GS-331007 濃度上升，多項試驗證實安全性良好）' `
    'eGFR <15: 維持 1 錠 QD 無須調整（追蹤腎功能與肌酸酐）' `
    'HD: 維持 1 錠 QD（與透析時間無關；若為基因型 1–6 無失代償肝硬化亦可選用完全肝代謝之 Maviret）。' `
    '提醒：禁止併用強效誘導劑，避免併用 PPI（若必用須隨餐服 Epclusa 隔 4 小時才吃低劑量 PPI）！' 'AASLD-IDSA HCV Guidelines 2024 / FDA Label'),

  (New-RenalRule 'REN-115' 'Brexpiprazole (Rexulti 銳思定 1mg / 4mg)' '\bbrexpiprazole\b|\brexulti\b' '精神/神經' 'CrCl' 'High' 'CrCl <60 每日最大劑量下修！' `
    'CrCl ≥60: 憂鬱輔助上限 3 mg QD；思覺失調症上限 4 mg QD' `
    'CrCl ≥60: 無須調整' `
    'CrCl 30–59 (中度腎衰): 【FDA / TFDA 強制劑量上限】憂鬱症輔助上限降至 2 mg QD；思覺失調症上限降至 3 mg QD！' `
    'CrCl 15–29 (重度腎衰): 憂鬱症輔助上限 2 mg QD；思覺失調症上限 3 mg QD' `
    'CrCl <15: 憂鬱症輔助上限 2 mg QD；思覺失調症上限 3 mg QD' `
    'HD: 憂鬱症輔助上限 2 mg QD；思覺失調症上限 3 mg QD（高蛋白結合不易透析清除）。' `
    '北榮玉里身心科重點！CrCl <60 時切勿開立至 4 mg QD（本院備有 1 mg 與 4 mg 規格，中重度 CKD 請勿直接使用 4 mg 整錠！）。' 'FDA Label / TFDA 仿單'),

  (New-RenalRule 'REN-116' 'Lurasidone (Latuda 樂途達 40mg / 80mg)' '\blurasidone\b|\blatuda\b' '精神/神經' 'CrCl' 'High' 'CrCl <50 起始減為 20mg／上限減半至 80mg' `
    'CrCl ≥50: 思覺失調 40–160 mg QD（雙極性憂鬱 20–120 mg QD），必須隨餐（≥350 大卡）服用' `
    'CrCl ≥50: 無須調整' `
    'CrCl 30–49 (中度腎衰): 【FDA / TFDA 強制調量】起始劑量降至 20 mg QD，每日最大上限減半為 80 mg/日！' `
    'CrCl 15–29 (重度腎衰): 起始 20 mg QD，每日最大上限 80 mg/日' `
    'CrCl <15: 起始 20 mg QD，每日最大上限 80 mg/日' `
    'HD: 起始 20 mg QD，最大上限 80 mg/日。' `
    '北榮玉里身心科重點！必須與 ≥350 kcal 食物併服吸收才足；CrCl <50 嚴禁開立超過 80 mg/日！' 'FDA Label / TFDA 仿單'),

  (New-RenalRule 'REN-117' 'Bupropion (Buprotrin SR 威克倦 150mg)' '\bbupropion\b|\bbuprotrin\b|\bwellbutrin\b' '精神/神經' 'CrCl' 'High' 'GFR <90 減量減頻／防代謝物蓄積誘發癲癇' `
    '正常腎功能: SR 150 mg QD × 3 天後增至 150 mg BID（最大 300–400 mg/日）' `
    'GFR 50–89: 活性代謝物 (Hydroxybupropion 等) 主要經腎排除，建議評估減少頻次或劑量並監測神經毒性' `
    'CrCl 30–49: 建議減量為 150 mg SR QD（上限 ≤150 mg/日），密切留意失眠、震顫與抽搐風險' `
    'CrCl 15–29: 150 mg SR QD（或 QOD），上限 ≤150 mg/日；避免高劑量' `
    'CrCl <15: 150 mg SR QOD（每兩天一次）或更換其他抗鬱劑' `
    'HD: 150 mg SR QOD（活性代謝物不易被血液透析有效移除，癲癇風險高）。' `
    'Bupropion 活性代謝物經腎排除比例達 87%，腎功能不全者切勿開立至 300 mg/日以免誘發癲癇！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-118' 'Paroxetine (Setine 克憂果 20mg)' '\bparoxetine\b|\bsetine\b|\bseroxat\b' '精神/神經' 'CrCl' 'Standard' 'CrCl <30 起始減半 (10mg)／上限 40mg' `
    'CrCl ≥30: 起始 20 mg QD，最大 50–60 mg/日' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須強制調整，但高齡建議由 10 mg 起始' `
    'CrCl <30: 【FDA / TFDA 明確調量】起始劑量減為 10 mg QD，每日最大劑量限制 ≤40 mg/日！（血漿濃度上升約 4 倍）' `
    'CrCl <15: 起始 10 mg QD，上限 ≤40 mg/日' `
    'HD: 起始 10 mg QD，上限 ≤40 mg/日（不被透析清除）。' `
    '具較強抗膽鹼作用與 CYP2D6 強效抑制，CKD 高齡長者亦可考量改用 Sertraline 或 Escitalopram。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-119' 'Mirtazapine (Smilon / Mirzapine 樂活憂 15/30mg)' '\bmirtazapine\b|\bmirzapine\b|\bsmilon\b' '精神/神經' 'CrCl' 'Standard' 'CrCl <40 清除率降 30–50% 須減量慎用' `
    'CrCl ≥40: 起始 15 mg HS，維持 15–45 mg HS' `
    'CrCl ≥40: 無須調整' `
    'CrCl 11–39 (中重度腎衰): 清除率下降約 30–50%！建議由 7.5–15 mg HS 低劑量起始並審慎上調（多數維持 ≤30 mg HS）' `
    'CrCl 15–29: 低劑量起始 (7.5–15 mg HS)，密切監測白天嗜睡、體重增加與姿勢性低血壓' `
    'CrCl ≤10: 清除率下降約 50%，採低劑量 7.5–15 mg HS 謹慎滴定' `
    'HD: 低劑量起始並視鎮靜反應調整（透析清除率極低）。' `
    '中重度腎衰者清除減慢，建議以較低維持劑量並避免突然調高至 45 mg。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-120' 'Zonisamide (Zonegran 100mg 佐尼沙胺)' '\bzonisamide\b|\bzonegran\b' '精神/神經' 'CrCl' 'High' 'CrCl <50 仿單不建議使用' `
    'CrCl ≥50: 起始 100 mg QD，維持 200–400 mg/日' `
    'CrCl ≥50: 無須調整（監測腎結石與碳酸氫根）' `
    'CrCl 30–49: 【FDA / TFDA 仿單不建議使用！】腎清除顯著下降且易誘發腎結石與代謝性酸中毒；若必用須大幅拉長滴定間隔並密切追蹤 SCr' `
    'CrCl 15–29: 不建議使用' `
    'CrCl <15: 避免使用' `
    'HD: 不建議使用（透析可移除約 50%）。' `
    '含磺胺結構具碳酸酐酶抑制活性，會引起 SCr 微幅上升、代謝性酸中毒及腎結石！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-121' 'Perampanel (Fycompa 2mg 衛克泰)' '\bperampanel\b|\bfycompa\b' '精神/神經' 'CrCl' 'High' 'CrCl <30 或 HD 仿單不建議使用' `
    'CrCl ≥50: 起始 2 mg HS，維持 4–12 mg HS' `
    'CrCl ≥50: 無須調整' `
    'CrCl 30–49 (中度腎衰): 可謹慎使用，建議放慢滴定速度（每 2 週以上調整一次）並監測頭暈與行為改變' `
    'CrCl <30 (重度腎衰): 【FDA / TFDA 仿單不建議使用！】（缺乏重度腎不全之藥動與安全資料）' `
    'CrCl <15: 不建議使用' `
    '不建議用於血液透析患者。' `
    '半衰期長達 ~105 小時，中度腎衰務必緩慢調量並衛教防跌倒與情緒暴躁警訊。' 'FDA Label / TFDA 仿單'),

  (New-RenalRule 'REN-122' 'Zopiclone (Imovane 7.5mg 宜眠安)' '\bzopiclone\b|\bimovane\b|\bgenclone\b' '精神/神經' 'CrCl' 'Standard' '重度腎衰起始減半為 3.75mg HS' `
    '正常腎功能: 7.5 mg HS（高齡建議 3.75 mg HS）' `
    'CrCl ≥30: 成人 7.5 mg HS（高齡 3.75 mg HS）' `
    'CrCl 30–49: 建議由 3.75 mg (半錠) HS 起始' `
    'CrCl <30: 【TFDA / EMA 仿單建議】起始減半為 3.75 mg (半錠) HS，避免日間宿醉嗜睡與跌倒！' `
    'CrCl <15: 3.75 mg HS（上限 3.75 mg）' `
    'HD: 3.75 mg HS。' `
    '活性代謝物 N-oxide-zopiclone 經腎排泄，重度 CKD 易延長鎮靜時間並增加夜間跌倒骨折風險。' 'EMA SmPC / TFDA 仿單'),

  (New-RenalRule 'REN-123' 'Lorazepam IV 針劑 (Anxicam inj 2mg/ml)' '\banxicam inj\b|lorazepam.*inj' '精神/神經' 'CrCl' 'High' '靜脈針劑含丙二醇：腎衰連續高劑量防乳酸中毒！' `
    '單次/短期 IV: 1–2 mg IV（不須調整）；口服錠劑無丙二醇風險！' `
    'CrCl ≥30: 短期推注無須調整' `
    'CrCl 30–49: 短期推注可用；若 ICU 連續輸注須監測滲透壓間隙 (Osmolar gap)' `
    'CrCl <30: 【靜脈針劑含 Propylene Glycol (丙二醇) 賦形劑！】高劑量或連續輸注超過 24–48 小時極易引發嚴重丙二醇中毒（高陰離子間隙乳酸中毒、急性腎小管壞死、高滲透壓昏迷）！' `
    'CrCl <15: 避免連續或高劑量 IV 輸注，儘早改回口服劑型或替代鎮靜藥' `
    'HD: 單次低劑量推注安全，避免重複高劑量 IV 輸注（丙二醇可由血液透析移除）。' `
    '註：本警訊僅針對靜脈針劑 (Anxicam inj) 之丙二醇溶劑；口服 Lorazepam 錠劑對腎功能相對安全！' 'SCCM ICU PADIS Guidelines / Lexicomp'),

  (New-RenalRule 'REN-124' 'Nebivolol (Nebilet 5mg 耐比洛)' '\bnebivolol\b|\bnebilet\b' '心血管/利尿劑' 'CrCl' 'Standard' 'CrCl <30 起始減半為 2.5mg QD' `
    'CrCl ≥30: 起始 5 mg QD（高齡或心衰竭由 1.25–2.5 mg 起始），最大 40 mg QD' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 5 mg QD（留意心率與血壓）' `
    'CrCl <30 (重度腎衰): 【FDA / TFDA 明確調量】起始劑量減半為 2.5 mg QD（半錠），視反應緩慢上調！（清除率下降逾 50%）' `
    'CrCl <15: 起始 2.5 mg QD 謹慎調升（缺乏透析研究資料）' `
    'HD: 缺乏透析研究，建議由 2.5 mg QD 謹慎起始並監測心率與血壓。' `
    '高 β1 選擇性且具 NO 擴張血管作用，惟重度腎不全仍須減半起始。' 'FDA Label / TFDA 仿單'),

  (New-RenalRule 'REN-125' 'Methyldopa (250mg 甲基多巴)' '\bmethyldopa\b' '心血管/利尿劑' 'CrCl' 'Standard' 'CrCl <50 延長給藥間隔至 Q8–24H' `
    'CrCl >50: 250 mg BID–TID（間隔 Q8H，最大 3 g/日）' `
    'CrCl >50: 無須調整 (Q8H)' `
    'CrCl 10–50: 給藥間隔延長為 Q8–12H（活性代謝物經腎排除，防過度鎮靜與低血壓）' `
    'CrCl 10–29: 給藥間隔延長為 Q12H' `
    'CrCl <10: 給藥間隔延長為 Q12–24H' `
    'HD: 給藥間隔 Q12–24H；因血液透析約移除 60%，透析後若血壓偏高可追加 250 mg。' `
    '懷孕高血壓常用藥，於腎功能不全會因活性代謝物蓄積而產生較強降壓與嗜睡效應。' 'Lexicomp / FDA Label'),

  (New-RenalRule 'REN-126' 'Midodrine (Midorine 2.5mg 邁多林)' '\bmidodrine\b|\bmidorine\b' '心血管/利尿劑' 'CrCl' 'High' '腎衰由 2.5mg TID 起始／急性腎衰禁用' `
    '正常腎功能: 10 mg TID（最後一劑勿晚於睡前 4 小時，防臥姿高血壓！）' `
    'CrCl 50–89: 視血壓反應由 2.5–5 mg TID 起始' `
    'CrCl 30–49: 活性代謝物 Desglymidodrine 主要經腎排泄，建議由 2.5 mg TID 起始並謹慎滴定' `
    'CrCl <30: 【由最低劑量 2.5 mg TID 起始並嚴密監測臥姿血壓！】急性腎衰竭患者禁用！' `
    'CrCl <15: 2.5 mg TID 謹慎調整（急性腎衰禁用）' `
    'HD: 血液透析中低血壓常用！透析前 30 分鐘給予 2.5–10 mg（活性代謝物可被透析清除，半衰期縮短至 ~1.4 小時）。' `
    '務必衛教病人「最後一劑至少在就寢躺平前 4 小時服用」，以防嚴重夜間臥姿高血壓！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-127' 'Cilostazol (Pletaal 50/100mg 普達)' '\bcilostazol\b|\bpletaal\b|\bplestar\b|\bcitazol\b' '抗凝血' 'CrCl' 'Standard' 'CrCl ≤25 仿單建議慎用或減半／心衰禁用' `
    'CrCl >25: 100 mg BID（飯前 30 分鐘或飯後 2 小時）' `
    'CrCl >25: 無須調整' `
    'CrCl 30–49: 無須調整（留意心悸、頭痛與出血）' `
    'CrCl ≤25: 活性代謝物濃度上升且抗血小板作用增強，歐盟/部分仿單不建議使用，臨床若必用建議減半至 50 mg BID 並嚴密觀察出血！' `
    'CrCl <15: 避免使用或限 50 mg BID 嚴密監測' `
    'HD: 不易被透析清除（蛋白結合 >95%），建議避免或採 50 mg BID 謹慎評估。' `
    '注意：任何程度之心衰竭 (CHF) 均為 Cilostazol 絕對禁忌！' 'EMA SmPC / FDA Label / Lexicomp'),

  (New-RenalRule 'REN-128' 'Simvastatin (Vytorin) / Lovastatin (Linicor)' '\bsimvastatin\b|\bvytorin\b|\blovastatin\b|\blinicor\b' '心血管/利尿劑' 'CrCl' 'Standard' 'CrCl <30 低劑量起始防肌病變' `
    'CrCl ≥30: Simvastatin 10–40 mg HS；Lovastatin 20–40 mg HS' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整（留意肌痛與 CK）' `
    'CrCl <30: 【FDA 明確警訊】Simvastatin 應由 5 mg QD 起始並嚴密監測肌病變（Vytorin 10/20 須評估換藥）；Lovastatin 每日超過 20 mg 須高度謹慎（Linicor 另含 Niacin 於重度 CKD 易致高尿酸）！' `
    'CrCl <15: 建議優先改用完全不須腎調之 Atorvastatin（或低劑量 Simvastatin 5–10 mg 嚴密監測）' `
    'HD: 優先改用 Atorvastatin（Simvastatin 20 mg + Ezetimibe 10 mg 於 SHARP 試驗對 CKD/HD 具實證，惟須密切追蹤 CK 與肌痛）。' `
    'CKD 患者降脂併用強效 CYP3A4 抑制劑（如 Paxlovid/Clarithromycin）屬絕對禁忌！' 'FDA Label / KDIGO Lipid Guidelines'),

  (New-RenalRule 'REN-129' 'Pravastatin (Mevalotin 40mg 美百樂鎮)' '\bpravastatin\b|\bmevalotin\b' '心血管/利尿劑' 'CrCl' 'Standard' '中重度腎不全建議 10 mg QD 起始' `
    '正常腎功能: 10–40 mg QD（最大 80 mg）' `
    'CrCl 50–89: 輕度腎衰無須調整' `
    'CrCl 30–49: 【FDA 仿單建議】中重度腎功能不全應由 10 mg QD 起始並依血脂與肌痛反應緩慢調整（本院規格為 40 mg 錠須特別留意！）' `
    'CrCl <30: 由 10 mg QD 起始，謹慎上調（一般維持 ≤20–40 mg）' `
    'CrCl <15: 10 mg QD 起始並追蹤 CK' `
    'HD: 10–20 mg QD 起始（透析幾乎不清除）。' `
    '本院品項 BP160 為 40 mg 規格，中重度腎不全若需低起始劑量請評估分劑或改用 Atorvastatin 10 mg！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-130' 'Pentoxifylline (Ceretal / Fylin 400mg 循妥斯)' '\bpentoxifylline\b|\bceretal\b|\bfylin\b|\btrental\b' '心血管/利尿劑' 'CrCl' 'Standard' 'CrCl <50 減為 BID／<30 減為 QD' `
    'CrCl ≥50: 400 mg TID 隨餐整粒吞服' `
    'CrCl ≥50: 無須調整' `
    'CrCl 30–49: 減量為 400 mg BID（活性代謝物經腎排除）' `
    'CrCl <30: 減量為 400 mg QD！（未減量易致嚴重噁心嘔吐、頭暈低血壓與出血）' `
    'CrCl <15: 400 mg QD（或避免使用）' `
    'HD: 400 mg QD。' `
    '緩釋錠不可剝半或磨粉；CrCl <30 務必由 TID 調降為 QD！' 'Lexicomp / UpToDate'),

  (New-RenalRule 'REN-131' 'Furosemide (Rosis) / Bumetanide (Busix 環利尿劑)' '\bfurosemide\b|\brosis\b|\bbumetanide\b|\bbusix\b' '心血管/利尿劑' 'CrCl' 'Standard' '無尿禁用／CKD 須較高單次門檻劑量' `
    '正常腎功能: Furosemide 20–40 mg QD–BID；Bumetanide 0.5–1 mg QD–BID' `
    'CrCl ≥50: 標準劑量' `
    'CrCl 30–49: 腎小管分泌減少，往往須提高單次劑量（如 Furosemide 40–80 mg）方能達利尿門檻；密切監測 K+/Mg2+/SCr' `
    'CrCl 15–29: 為重度 CKD 首選利尿劑（較 Thiazide 有效），常須較高劑量 (Furosemide 80–160 mg) 並防高劑量靜脈推注引發耳毒性！' `
    'CrCl <15 / 無尿 (Anuria): 【無尿患者絕對禁忌！】（對無尿無效且大幅增加耳毒性與腎前性惡化）' `
    'HD: 僅對「仍有殘餘尿量」之透析患者有效（高劑量 Furosemide 可協助控水），無尿者應停用。' `
    '靜脈高劑量 Furosemide 推注速率不可超過 4 mg/min 以防耳毒性；併用 NSAIDs 會顯著削弱利尿效果！' 'KDIGO 2024 / FDA Label'),

  (New-RenalRule 'REN-132' 'Insulin (各類胰島素製劑)' '\binsulin\b|\bnovorapid\b|\bryzodeg\b|\btresiba\b|\bhumalog\b|\bhumulin\b|\bactrapid\b' '內分泌/代謝' 'eGFR' 'High' 'eGFR <50 須減量 25–50% 防嚴重低血糖！' `
    'eGFR ≥50: 依體重與血糖目標常規滴定（100% 劑量）' `
    'eGFR ≥50: 無須因腎功能減量' `
    'eGFR 30–49: 腎臟對胰島素之代謝分解與糖質新生雙雙下降，建議密切監測血糖並視低血糖趨勢減量約 10–25%' `
    'eGFR 15–29: 【KDIGO 2024 明確建議】主動調降胰島素劑量 25–50%！強烈建議密集指尖血糖監測以防致命夜間低血糖' `
    'eGFR <15: 劑量調降約 50%（隨腎衰惡化需求量顯著下降，俗稱 Zubrod 現象）' `
    'HD: 透析日因透析液含糖量與胰島素敏感度波動，常須較非透析日下調基礎／餐前胰島素 10–25% 並加強透析前後測血糖。' `
    '臨床極常見 CKD 惡化卻未減量胰島素導致嚴重低血糖昏迷送急診！務必主動檢視血糖紀錄並衛教低血糖處置。' 'KDIGO 2024 Diabetes in CKD / ADA 2025'),

  (New-RenalRule 'REN-133' 'Repaglinide (諾和隆 1mg) & Glipizide (Minidiab 5mg)' '\brepaglinide\b|\bnovonorm\b|\bglipizide\b|\bminidiab\b' '內分泌/代謝' 'CrCl' 'Standard' 'CrCl <40 由最低劑量起始防低血糖' `
    'CrCl ≥40: Repaglinide 0.5–2 mg 隨餐服用；Glipizide 2.5–10 mg 飯前' `
    'CrCl ≥40: 無須調整' `
    'CrCl 30–39: 【FDA 明確規範】Repaglinide 應由最低劑量 0.5 mg 隨餐起始並緩慢調升；Glipizide 由 2.5 mg QD 起始' `
    'CrCl 20–29: Repaglinide 由 0.5 mg 隨餐起始（上限謹慎調升）；Glipizide 維持低劑量 2.5–5 mg（為磺醯脲類中相對最安全者）' `
    'CrCl <20: Repaglinide 0.5 mg 隨餐起始謹慎使用（主要經肝膽排泄）；加強血糖監測' `
    'HD: Repaglinide 0.5 mg 隨餐起始謹慎滴定（無須透析後補服）；Glipizide 2.5 mg QD 起始並嚴防低血糖。' `
    '雖兩者皆主要經肝臟代謝（較 Glimepiride 安全），重度 CKD 仍因腎臟糖質新生減弱而易發生低血糖，務必低起始！' 'FDA Label / KDIGO 2024'),

  (New-RenalRule 'REN-134' 'Azathioprine (Imuran 50mg 移護寧)' '\bazathioprine\b|\bimuran\b' '止痛/痛風/免疫' 'CrCl' 'High' 'CrCl ≤50 減量至 75%／<10 減半' `
    'CrCl >50: 1–2.5 mg/kg/日（定期追蹤 CBC/DC 與肝功能）' `
    'CrCl >50: 無須調整' `
    'CrCl 10–50: 減量至原劑量之 75%（腎衰使 6-MP 代謝物蓄積，增加嚴重骨髓抑制與感染風險）' `
    'CrCl 10–29: 減量至原劑量之 75% 並每 1–2 週密切追蹤全血球計數' `
    'CrCl <10: 減量至原劑量之 50%！' `
    'HD: 減量至原劑量之 50%（血液透析可移除約 45% 代謝物，安排於透析後給藥）。' `
    '高警訊：絕對禁止併用 Febuxostat；併用 Allopurinol 須立即將 Azathioprine 減量 67–75%！' 'Lexicomp / KDIGO Glomerular Disease'),

  (New-RenalRule 'REN-135' 'Cyclosporine (Sandimmun 25mg 環孢靈)' '\bcyclosporin|\bsandimmun\b|\bneoral\b' '止痛/痛風/免疫' 'eGFR' 'High' '具高度腎毒性：SCr 升 >25–30% 必須減量！' `
    '起始劑量不依 CrCl 減量，但須依血中谷濃度 (C0/C2) 與腎功能動態調整！' `
    'eGFR 50–89: 追蹤基準 SCr 與血壓（避免併用 NSAIDs 與腎毒性抗生素）' `
    'eGFR 30–49: 若 SCr 較用藥前基準上升 >25–30%（連續兩次確認），須立即調降 Cyclosporine 劑量 25–50%！' `
    'eGFR <30: 若非器官移植絕對必要，應減量或停藥（慢性不可逆間質纖維化腎毒性風險極高）' `
    'eGFR <15: 僅於移植專科嚴密 TDM 監控下使用' `
    'HD: 不被血液透析移除，依血中濃度 (C0) 調整。' `
    '非移植自體免疫用途若減量 1 個月後 SCr 仍高於基準 >30%，仿單建議停藥！' 'FDA Label / KDIGO'),

  (New-RenalRule 'REN-136' 'Hydroxychloroquine (Plaquenil 200mg 必賴克廔)' '\bhydroxychloroquin|\bplaquenil\b|\bgeniquin\b' '止痛/痛風/免疫' 'eGFR' 'Standard' 'eGFR <30 視網膜病變風險倍增／建議減量' `
    'eGFR ≥60: 200–400 mg/日（依真實體重嚴格控制在 ≤5 mg/kg/日！）' `
    'eGFR ≥60: ≤5 mg/kg/日' `
    'eGFR 30–59: 維持 ≤5 mg/kg/日（留意長期累積劑量與定期眼科篩檢）' `
    'eGFR <30: 【2024 AAO / KDIGO 警訊】腎排泄受阻大幅提高「不可逆黃斑部視網膜病變」風險！建議劑量減低 25–50%（例：200 mg QD 或減至 ≤2.5–3.5 mg/kg/日）並提早年度眼科 OCT/視野檢查！' `
    'eGFR <15: 減量 25–50%（例：200 mg QD 或 200 mg QOD）並加強眼科追蹤' `
    'HD: 減量至 200 mg QD 或 QOD（幾乎不被透析清除）。' `
    'CKD Stage 3b–5 是 Hydroxychloroquine 視網膜毒性最重要可修正危險因子之一！' 'AAO Retinopathy Guidelines / KDIGO 2024'),

  (New-RenalRule 'REN-137' 'Leflunomide (Arheuma 20mg 艾炎寧)' '\bleflunomide\b|\barheuma\b|\barava\b' '止痛/痛風/免疫' 'CrCl' 'Standard' '重度腎不全缺乏安全實證／慎用或避免' `
    'CrCl ≥30: 10–20 mg QD' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 謹慎使用（追蹤 ALT/AST 與 CBC）' `
    'CrCl <30: 仿單標示缺乏單劑/多劑重度腎不全安全資料，建議謹慎評估減量至 10 mg QD 或改用其他 DMARD（歐盟仿單中重度腎不全列為慎用/禁忌考量）' `
    'CrCl <15: 避免使用（若必用須專科監護）' `
    'HD: 活性代謝物蛋白結合率 >99%，不被血液透析移除。' `
    '半衰期極長（約 2 週），若發生嚴重毒性須以 Cholestyramine 執行加速廓清程序。' 'FDA Label / EMA SmPC'),

  (New-RenalRule 'REN-138' 'Sulfasalazine (Salazine 500mg 撒樂)' '\bsulfasalazine\b|\bsalazine\b|\bsalazopyrin\b' '止痛/痛風/免疫' 'CrCl' 'Standard' 'CrCl <30 慎用並足量飲水防結晶尿／<10 避免' `
    'CrCl ≥30: 500–1000 mg BID–TID（服藥期間須充分飲水）' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 維持足量飲水，定期監測尿液分析與 SCr' `
    'CrCl 10–29: 慎用並考慮減量（高風險引發磺胺結晶尿、尿路結石與急性間質性腎炎），確保每日充足飲水' `
    'CrCl <10: 建議避免使用（或大幅減量並嚴密追蹤腎功能與全血球）' `
    'HD: 盡量避免。' `
    '磺胺類代謝物於酸性尿液易析出結晶傷害腎小管；同時留意 G6PD 蠶豆症溶血風險。' 'Lexicomp / BNF'),

  (New-RenalRule 'REN-139' 'Sulfinpyrazone (Sulfin 100mg 痛風藥)' '\bsulfinpyrazone\b|\bsulfin\b' '止痛/痛風/免疫' 'CrCl' 'High' 'CrCl <50 無效且傷腎／避免使用' `
    'CrCl ≥50: 100–200 mg BID 隨餐並大量飲水' `
    'CrCl ≥50: 無須調整（維持高尿量防尿酸結石）' `
    'CrCl <50: 【建議避免使用！】促尿酸排泄機轉於腎功能退化時失去療效，反而大幅增加尿酸結晶腎病變與急性腎損傷風險' `
    'CrCl 15–29: 禁止／避免使用' `
    'CrCl <15: 禁止使用' `
    '不建議用於血液透析患者（改選 Febuxostat 或低起始 Allopurinol）。' `
    '強烈抑制 CYP2C9，與 Warfarin 併用具重度出血交互作用！' 'Lexicomp / BNF'),

  (New-RenalRule 'REN-140' 'UFUR (Tegafur/Uracil 100/224mg 口服化療)' '\btegafur\b|\bufur\b' '止痛/痛風/免疫' 'CrCl' 'High' 'CrCl <50 增 5-FU 骨髓與黏膜毒性／<30 慎用' `
    'CrCl ≥50: 依腫瘤科體表面積計算劑量（通常 300–400 mg/日 分 2–3 次）' `
    'CrCl ≥50: 標準劑量' `
    'CrCl 30–49: 腎功能減退會延緩 Uracil 排除而提高 5-FU 暴露量，建議由腫瘤科評估減量 20–25% 並密集追蹤 CBC 與腹瀉' `
    'CrCl <30: 【高度謹慎或避免使用！】嚴重骨髓抑制、口腔潰瘍與水瀉風險大增，務必由腫瘤科重新評估劑量或替代方案' `
    'CrCl <15: 避免使用' `
    'HD: 缺乏安全標準方案，須腫瘤科專科評估。' `
    '高警訊口服化療藥！嚴禁併用 Warfarin（極易致 INR >10 致命出血）！' 'TFDA 台灣仿單 / Oncology Pharmacy Reference'),

  (New-RenalRule 'REN-141' 'Fexofenadine (Allegra 60mg 艾來)' '\bfexofenadine\b|\ballegra\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'Standard' 'CrCl <80 起始減為 60mg QD' `
    'CrCl ≥80: 60 mg BID 或 180 mg QD（切勿以葡萄柚汁/柳橙汁/蘋果汁吞服！）' `
    'CrCl <80 (腎功能減退): 【FDA / TFDA 明確調量】成人起始劑量改為 60 mg QD（每日一次）！' `
    'CrCl 30–49: 60 mg QD' `
    'CrCl 15–29: 60 mg QD' `
    'CrCl <15: 60 mg QD' `
    'HD: 60 mg QD（透析清除率極微，為透析患者較不易嗜睡之安全抗組織胺選擇）。' `
    '雖屬 CKD 較安全之第二代抗組織胺（優於 Xyzal），但仿單明確規定腎功能減退須由 60 mg BID 降為 60 mg QD！' 'FDA Label / TFDA 仿單'),

  (New-RenalRule 'REN-142' 'Dapoxetine (Priligy 30mg 必利勁)' '\bdapoxetine\b|\bpriligy\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'High' 'CrCl <30 仿單不建議使用' `
    'CrCl ≥30: 30 mg PRN（性行為前 1–3 小時服用，24 小時內限 1 次）' `
    'CrCl ≥30: 輕中度腎衰 (CrCl 30–89) 須慎用並監測姿勢性低血壓與暈厥' `
    'CrCl 30–49: 慎用，維持 30 mg 上限勿增量至 60 mg' `
    'CrCl <30: 【TFDA / EMA 仿單不建議使用！】（重度腎衰缺乏安全資料且代謝物蓄積）' `
    'CrCl <15: 避免使用' `
    '不建議用於血液透析患者。' `
    '屬短效 SSRI，禁止與 MAOI、其他 SSRI/SNRI、Tramadol 或強效 CYP3A4 抑制劑併用！' 'TFDA 台灣仿單 / EMA SmPC'),

  (New-RenalRule 'REN-143' 'Sildenafil (Viagra 100mg 威而鋼)' '\bsildenafil\b|\bviagra\b' '心血管/利尿劑' 'CrCl' 'Standard' 'CrCl <30 ED 起始劑量降至 25mg' `
    'CrCl ≥30: ED 常用 50 mg PRN（範圍 25–100 mg，24 小時內限 1 次）' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整' `
    'CrCl <30: 【FDA / TFDA 明確調量】腎重度不全使 Sildenafil AUC 倍增！ED 起始劑量必須調降至 25 mg（本院為 100 mg 錠須特別注意分劑或衛教！）' `
    'CrCl <15: 起始 25 mg（慎防嚴重低血壓）' `
    'HD: 起始 25 mg（不被血液透析清除，且避免於透析當日血壓偏低時服用）。' `
    '絕對禁止與任何硝酸鹽類 (NTG/Isosorbide/Nicorandil) 於 24 小時內併用！' 'FDA Label / TFDA 仿單'),

  (New-RenalRule 'REN-144' 'Propiverine (Urotrol 15mg 優得寧)' '\bpropiverine\b|\burotrol\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'Standard' 'CrCl <30 上限 30 mg/日／慎防尿滯留' `
    'CrCl ≥30: 15 mg BID–TID（最大 45 mg/日）' `
    'CrCl ≥30: 無須調整' `
    'CrCl 30–49: 無須調整（留意排尿困難與口乾便秘）' `
    'CrCl <30: 每日最大總劑量不超過 30 mg/日（建議由 15 mg QD 起始並監測殘尿量）' `
    'CrCl <15: 慎用，上限 ≤30 mg/日（歐盟部分仿單於重度腎衰建議慎用或避免）' `
    'HD: 慎用，由 15 mg QD 起始。' `
    '高齡 CKD 合併攝護腺肥大者須嚴防急性尿滯留與抗膽鹼譫妄。' 'EMA SmPC / TFDA 仿單'),

  (New-RenalRule 'REN-145' 'Pyridostigmine (Mestinon 60mg 大力丸)' '\bpyridostigmine\b|\bmestinon\b' '精神/神經' 'CrCl' 'High' '約 75% 經腎排除：腎衰須減量防膽鹼危象！' `
    '正常腎功能: 依重症肌無力症狀分次給藥（通常 30–60 mg Q4–6H）' `
    'CrCl 50–89: 依症狀調整並留意腹絞痛、流涎與心搏過緩' `
    'CrCl 30–49: 清除率顯著降低！須調降單次劑量或拉長間隔，並密切區分「肌無力危象」與「過量膽鹼性危象」' `
    'CrCl 15–29: 劑量明顯下調（半衰期可延長逾 3 倍），由神經科精準依肌力滴定' `
    'CrCl <15: 大幅減量（參考約原量 25–50% 起依臨床滴定）' `
    'HD: 明顯減量，依臨床肌無力症狀滴定（無明確透析後常規補服）。' `
    '75% 原型由腎小管分泌排除，腎衰未減量極易引發流涎、瞳孔縮小、支氣管分泌暴增與呼吸肌無力（膽鹼危象）！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-146' 'Tiotropium 吸入劑 (Spiriva / Spiolto Respimat)' '\btiotropium\b|\bspiriva\b|\bspiolto\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'Standard' 'CrCl ≤50–60 全身暴露增加／監測抗膽鹼反應' `
    'CrCl >60: Respimat 2.5 mcg 每次 2 吸 QD' `
    'CrCl 50–60: 【FDA / TFDA 仿單警訊】主要經腎原型排泄，CrCl ≤60 即應留意抗膽鹼副作用' `
    'CrCl 30–50: 雖不須強制調降吸數，但全身暴露量上升約 50–80%，須密切監測尿滯留、口乾、便秘與眼壓上升' `
    'CrCl <30: 僅於預期益處大於風險時使用，並嚴密監測抗膽鹼不良反應（或考慮改用非腎臟主排泄之 Umeclidinium / Anoro）' `
    'CrCl <15: 嚴密監測抗膽鹼副作用（必要時換用 Umeclidinium 類 LAMA）' `
    'HD: 嚴密監測口乾與尿滯留（若有殘餘尿量）。' `
    'Respimat 雖為吸入劑，但吸收至體循環之 Tiotropium 約 74% 經腎排泄，為少數具明確腎功能警訊之吸入劑！' 'FDA Label / TFDA 仿單'),

  (New-RenalRule 'REN-147' 'Pseudoephedrine (Pseu sol 鼻塞藥水)' '\bpseudoephedrine\b|\bpseu sol\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'Standard' 'CrCl <30 避免／蓄積致嚴重高血壓與心悸' `
    'CrCl ≥30: 成人 30–60 mg Q4–6H（最大 240 mg/日）' `
    'CrCl ≥30: 無須調整（高血壓與甲狀腺亢進者慎用）' `
    'CrCl 30–49: 採最低有效劑量短期使用並監測血壓與心率' `
    'CrCl <30: 【建議避免使用！】約 70–90% 經腎原型排除，腎衰蓄積極易誘發血壓飆升、心悸、心律不整與失眠躁動' `
    'CrCl <15: 避免使用（鼻塞改用生理食鹽水洗鼻或短期局部鼻噴劑）' `
    'HD: 避免使用（不易被透析有效清除）。' `
    '注意本院複方 Hiros (Cetirizine/Pseudoephedrine) 亦含 Pseudoephedrine，CKD 患者請留意血壓與尿滯留！' 'Lexicomp / FDA Label'),

  (New-RenalRule 'REN-148' 'Mannitol 20% 注射液 (甘露醇)' '\bmannitol\b' '心血管/利尿劑' 'eGFR' 'High' '無尿／嚴重腎衰竭絕對禁忌' `
    '正常腎功能: 降腦壓 0.25–1 g/kg IV（輸注前確認血漿滲透壓 <320 mOsm/kg）' `
    'eGFR ≥50: 常規使用並監測尿量、血鈉與血漿滲透壓' `
    'eGFR 30–49: 給藥前須先給予測試劑量確認尿量反應，密切監測 SCr 與電解質' `
    'eGFR 15–29: 極高風險誘發滲透性腎病變 (Osmotic nephrosis)、高血鉀與肺水腫，慎用並嚴測滲透壓間隙' `
    'eGFR <15 / 無尿 (Anuria): 【絕對禁忌使用！】（無法排泄將致致命性肺水腫與高滲透壓休克）' `
    'HD: 絕對禁忌使用（若意外中毒可由血液透析清除 Mannitol）。' `
    '輸注過快或未評估無尿狀態極易引發急性肺水腫與高血鉀！' 'FDA Label / Neurocritical Care Guidelines'),

  (New-RenalRule 'REN-149' 'Vadadustat (Vafseo 300mg 腎性貧血 HIF-PHI)' '\bvadadustat\b|\bvafseo\b' '內分泌/代謝' 'eGFR' 'High' '僅核准用於穩定透析 ≥3 個月 CKD 患者！' `
    '穩定透析 (HD/PD ≥3 個月): 起始 300 mg PO QD（範圍 150–600 mg QD），每 4 週依血紅素 (Hb) 調整' `
    '未透析 CKD (NDD-CKD): 【FDA 尚未核准用於未透析 CKD！】（大型試驗 PRO2TECT 顯示非透析患者 MACE 心血管血栓事件風險上升）' `
    '未透析 CKD (eGFR 30–49): 不建議使用（非核准適應症，心血管風險較高）' `
    '未透析 CKD (eGFR 15–29): 不建議使用（僅限已穩定透析 ≥3 個月患者）' `
    '未透析 CKD (eGFR <15): 進入常規透析滿 3 個月後方核准使用' `
    'HD / PD (已透析 ≥3 個月): 起始 300 mg QD，【與透析時間無關】；目標維持 Hb 10–11 g/dL（若 Hb >11 g/dL 或 2 週升 >1 g/dL 須減量或暫停，以防中風與動靜脈瘻管栓塞！）。' `
    '與含鐵劑、鈣片、降磷劑 (Calowlin/Mg/Al) 至少錯開 1 小時服用以免螯合吸收下降！' 'FDA Label 2024 / KDIGO Anemia'),

  (New-RenalRule 'REN-150' 'Mexiletine (Meletin 100mg 脈律循)' '\bmexiletine\b|\bmeletin\b' '心血管/利尿劑' 'CrCl' 'Standard' 'CrCl <10 劑量調降 25–50%' `
    'CrCl ≥10: 100–200 mg Q8H 隨餐服用（最大 1200 mg/日）' `
    'CrCl ≥10: 無須調整' `
    'CrCl 30–49: 無須調整（留意尿液 pH 極端鹼化會減少排除）' `
    'CrCl 10–29: 維持常規但須密切觀察頭暈、震顫、口齒不清與心律變化' `
    'CrCl <10: 建議調降維持劑量 25–50%（清除率降低且半衰期延長）' `
    'HD: 調降劑量 25–50%（幾乎不被血液透析清除，不須透析後補服）。' `
    '窄治療區間抗心律不整藥；避免併用會使尿液過度鹼化之高劑量 NaHCO3 或 Acetazolamide。' 'Lexicomp / FDA Label'),

  (New-RenalRule 'REN-151' 'Pralidoxime (Pampara 500mg 有機磷解毒劑)' '\bpralidoxime\b|\bpampara\b' '腸胃/泌尿/骨鬆/其他' 'CrCl' 'Standard' '約 80–90% 經腎排除：腎衰調降維持輸注速率' `
    '正常腎功能: 負荷 1–2 g IV，之後維持 500 mg/hr 連續輸注或 1–2 g Q6–12H' `
    'CrCl 50–89: 負荷劑量照常，維持期視腎功能與膽鹼症狀微調' `
    'CrCl 30–49: 負荷劑量照常，維持輸注劑量應適度調降以防高血壓與肌無力毒性' `
    'CrCl <30: 負荷劑量照常，維持劑量須顯著減量（約減 50%）並嚴密監測血壓、心率與神經肌肉功能' `
    'CrCl <15: 負荷劑量後減量維持並密切監測' `
    'HD: 負荷劑量照常，維持減量並視臨床症狀調整。' `
    '急救負荷劑量不可延誤或減量，僅調整後續維持劑量。' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-152' 'Naltrexone (Notholic 50mg 酒癮戒治)' '\bnaltrexone\b|\bnotholic\b' '精神/神經' 'CrCl' 'Standard' '急性腎衰避免／中重度腎不全慎用' `
    '正常腎功能: 50 mg PO QD（確認已完全停用鴉片類 7–10 天以上！）' `
    'CrCl 50–89: 維持 50 mg QD，監測肝功能與噁心反應' `
    'CrCl 30–49: 活性代謝物 6-β-naltrexol 經腎排除，中重度腎不全應謹慎使用並留意噁心、頭暈與肝酵素上升' `
    'CrCl <30: 缺乏安全實證，建議慎用（急性腎衰竭應避免使用）' `
    'CrCl <15: 慎用或評估替代酒癮治療策略' `
    'HD: 缺乏透析藥動數據，慎用。' `
    '酒癮門診比較：Acamprosate 於 CrCl <30 絕對禁用；Naltrexone 主要肝代謝故 CKD 相對較可考量，但須確認肝功能良好且無併用鴉片止痛藥！' 'FDA Label / ASAM Guidelines'),

  (New-RenalRule 'REN-153' 'Phenytoin (Dilantin / Aleviatin 癲能停)' '\bphenytoin\b|\bdilantin\b|\baleviatin\b' '精神/神經' 'CrCl' 'High' 'CrCl <15 / 尿毒症必測 Free Phenytoin 防誤加量中毒！' `
    'CrCl ≥15: 標準維持劑量（目標 Total 10–20 mcg/mL；Free 1–2 mcg/mL）' `
    'CrCl 50–89: 標準劑量（若白蛋白 <3.5 g/dL 須校正 Total Phenytoin）' `
    'CrCl 30–49: 標準劑量，併低白蛋白時以 Sheiner-Tozer 公式校正濃度' `
    'CrCl 15–29: 尿毒代謝物開始置換白蛋白結合使游離態上升，建議監測 Free Phenytoin 並依臨床中毒徵象調量' `
    'CrCl <15 (尿毒症/ESRD): 【臨床重大陷阱！】Total Phenytoin 檢驗值會呈「偽性偏低」，但具活性之 Free Phenytoin 比例倍增！切勿僅憑 Total 偏低就加量，必須檢測 Free Phenytoin（或採用 ESRD 校正係數 0.1：Corrected = Measured / [0.1×Alb + 0.1]）！' `
    'HD: 維持常規劑量（僅約 2–4% 被透析移除，無須補服），務必以 Free Phenytoin (目標 1–2 mcg/mL) 及眼球震顫/步態不穩評估！' `
    '窄治療區間高警訊！CKD Stage 5 / HD 患者依 Total 濃度盲目加量是院內常見 Phenytoin 中毒主因。' 'Lexicomp / Winter-Tozer Clinical PK'),

  (New-RenalRule 'REN-154' 'Valproate (Depakine 帝拔癲)' '\bvalproate\b|\bvalproic\b|\bdepakine\b|\bdepatec\b|\bdepavent\b' '精神/神經' 'CrCl' 'Standard' '重度腎衰／低白蛋白游離態上升，留意臨床毒性' `
    '正常腎功能: 依癲癇或躁鬱症滴定（Total 目標 50–100 mcg/mL）' `
    'CrCl ≥30: 無須常規減量' `
    'CrCl 30–49: 無須常規減量' `
    'CrCl 15–29: 蛋白結合率下降使游離態 Valproate 比例升高，即使 Total 濃度正常仍可能出現嗜睡、震顫或血小板低下！' `
    'CrCl <15 (ESRD): 蛋白結合顯著下降 (游離分率可由 10% 升至 >20%)，解讀血中濃度務必搭配臨床症狀（必要時測 Free Valproate）並審慎調整' `
    'HD: 高度蛋白結合，常規透析移除 <20%，無須常規補服（惟急性過量中毒時高通量透析可協助清除游離藥物）。' `
    '嚴禁併用 Carbapenem 類抗生素 (Meropenem/Ertapenem/Imipenem)！' 'FDA Label / Lexicomp'),

  (New-RenalRule 'REN-155' 'ARB 血管張力素受體阻斷劑 (Candesartan / Olmesartan / Valsartan / Losartan / Irbesartan / Telmisartan / Azilsartan)' '\bcandesartan\b|\bblopress\b|\bolmesartan\b|\bolsaa\b|\bsevikar\b|\bvalsartan\b|\bdiovan\b|\bexnortan\b|\blosartan\b|\bcozaar\b|\birbesartan\b|\baprovel\b|\btelmisartan\b|\bmicardis\b|\btwynsta\b|\bazilsartan\b|\bedarbi\b' '心血管/利尿劑' 'CrCl' 'Standard' 'CrCl <20–30 低起始／追蹤 SCr (+30%) 與 K+' `
    'CrCl ≥30: 依高血壓／蛋白尿／心衰竭常規劑量（為糖尿病腎病變與蛋白尿 CKD 首選保護藥！）' `
    'CrCl ≥30: 標準劑量，啟用或加量後 1–2 週追蹤 SCr 與 K+' `
    'CrCl 30–49: 具明確心腎保護，維持標準並追蹤血鉀與腎功能（SCr 微升 ≤30% 屬預期效應勿驟停！）' `
    'CrCl <30: 【Olmesartan CrCl <20 上限 20 mg QD；Candesartan 重度腎衰建議低劑量 4 mg QD 起始】；其餘 ARB 雖不強制減量，但須低劑量起始並密切監測高血鉀與血壓！' `
    'CrCl <15 (未透析): 依 KDIGO 2024 不必僅因 eGFR <15 就主動停藥，但若出現無法控制之高血鉀 (K+ >5.5) 或嚴重低血壓須減量或停藥' `
    'HD: 不被血液透析移除，注意透析中低血壓與透析前血鉀 (K+)。' `
    'KDIGO 2024 重點：啟用 ARB 後 SCr 較基準上升 ≤30% 且無高血鉀時應續用保護腎臟；避免與 ACEI 雙重阻斷或併用 NSAIDs！' 'KDIGO 2024 CKD Guidelines / FDA Label')
)

# Export renal_rules.csv (UTF-8 without BOM for clean Google Sheet import)
$csvPath = Join-Path $dataDir "renal_rules.csv"
$renalRules | Export-Csv $csvPath -NoTypeInformation -Encoding UTF8
$rawCsv = [System.IO.File]::ReadAllText($csvPath, [System.Text.Encoding]::UTF8)
[System.IO.File]::WriteAllText($csvPath, $rawCsv, $utf8NoBom)

# Validate coverage against active formulary & merge into embedded_bundle.json
$bundlePath = Join-Path $dataDir "embedded_bundle.json"
$bundle = [System.IO.File]::ReadAllText($bundlePath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json

$matchedRuleCount = 0
$totalMatchedActiveItems = 0
$zeroMatches = @()

# Tag each active and inactive item (compact array index 12 = renal_ids semicolon-separated)
# Compact item format: [0:code, 1:nhi, 2:brand, 3:mdp, 4:generic, 5:unit, 6:status_code, 7:cat, 8:route, 9:ingredients, 10:classes, 11:flags, 12:renal_ids]
function Tag-RenalItems($itemsList) {
  $out = New-Object System.Collections.Generic.List[object]
  foreach ($arr in $itemsList) {
    $cat = $arr[7]
    $route = $arr[8]
    $rIds = New-Object System.Collections.Generic.List[string]
    if ($cat -ne '中藥品項' -and $route -ne 'topical_local' -and $route -ne 'fluid_or_external') {
      $hay = ("$($arr[2]) $($arr[4]) $($arr[3])").ToLower()
      foreach ($rr in $renalRules) {
        if ($hay -match $rr.match_re) {
          if (-not $rIds.Contains($rr.renal_id)) { $rIds.Add($rr.renal_id) }
        }
      }
    }
    $newArr = @($arr[0],$arr[1],$arr[2],$arr[3],$arr[4],$arr[5],$arr[6],$arr[7],$arr[8],$arr[9],$arr[10],$arr[11],($rIds -join ';'))
    $out.Add($newArr)
  }
  return ,$out.ToArray()
}

$taggedActive   = Tag-RenalItems $bundle.active
$taggedInactive = Tag-RenalItems $bundle.inactive

foreach ($rr in $renalRules) {
  $hits = 0
  foreach ($arr in $taggedActive) {
    if (($arr[12] -split ';') -contains $rr.renal_id) { $hits++ }
  }
  if ($hits -gt 0) { $matchedRuleCount++ } else { $zeroMatches += "$($rr.renal_id): $($rr.drug_name)" }
}
foreach ($arr in $taggedActive) {
  if ($arr[12]) { $totalMatchedActiveItems++ }
}

$newBundle = @{
  meta = @{
    version     = 'v2.5.0'
    lastUpdated = '2026-12-22'
    activeCount = $taggedActive.Count
    totalCount  = $taggedActive.Count + $taggedInactive.Count
    ruleCount   = $bundle.rules.Count
    renalCount  = $renalRules.Count
  }
  ingNames   = $bundle.ingNames
  rules      = $bundle.rules
  renalRules = $renalRules
  active     = $taggedActive
  inactive   = $taggedInactive
}

$jsonStr = $newBundle | ConvertTo-Json -Depth 6 -Compress
[System.IO.File]::WriteAllText($bundlePath, $jsonStr, $utf8NoBom)

Write-Output "Renal Knowledge Base Built!"
Write-Output "Total renal rules: $($renalRules.Count) | Active-formulary matched rules: $matchedRuleCount"
Write-Output "Active hospital items with renal dosing guidance: $totalMatchedActiveItems / $($taggedActive.Count)"
Write-Output "Updated embedded_bundle.json size: $([math]::Round($jsonStr.Length / 1024, 1)) KB"
if ($zeroMatches.Count -gt 0) {
  Write-Output "Rules matching historical/S items only ($($zeroMatches.Count)): $($zeroMatches -join ', ')"
}
