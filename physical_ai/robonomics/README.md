# Robonomics｜實體 AI 三層對帳

**命題：** AI 走進實體世界（Robotaxi、FSD 與同類功能、人形機器人）時，終端的部署量、每台用量與零組件廠的營收，三層之間必須對得起來。本層把各線模型與各個股模型的假設放在一起，檢查它們能不能同時成立。
**位置：** AI實體應用 專案的對帳層，對應 AI供應鏈 的 Tokenomics ↔ Wattonomics ↔ Siliconomics ↔ 個股模型。只量測、不改任何模型；發現的不一致回到各線與各個股模型去改。
**網站：** https://yinchenchang.github.io/company-models/physical_ai/robonomics/

## 檔案

| 檔案 | 內容 |
|---|---|
| `dist/<日期>_Robonomics_<版本>.xlsx` | **唯一事實基礎。** 藍字＝從模型讀出的原值；黑字＝公式，經 LibreOffice 重算。工作表：說明、層級與恆等式、基準規格、人形_各家加總、人形_單一廠用量、人形_零組件份額、Robotaxi_美國份額、誰讀線、Robotaxi與FSD盤點、決定與待決、Checks。 |
| `dist/<同名>.html` | 展示頁。只呈現 xlsx 重算後的值，不做任何計算。發布為站上 `physical_ai/robonomics/index.html`。 |
| `build_robonomics.py` | 讀 `physical_ai/` 各線與個股模型的現行成品，產生 xlsx 並重算。 |
| `build_html.py` | 讀 xlsx 產生展示頁。 |
| `check_robonomics.py` | 核對：錯誤值、防空轉、由來源模型獨立重算關鍵輸出、展示頁與活頁簿同名、公開檔字樣。 |
| `publish_robonomics.sh` | 發布到 gh-pages `physical_ai/robonomics/`（預設 dry run；`--push` 才發布）。 |

## 更新流程（任何線或個股模型升版後）

```
python3 physical_ai/robonomics/build_robonomics.py
python3 physical_ai/robonomics/build_html.py
python3 physical_ai/robonomics/check_robonomics.py
bash physical_ai/robonomics/publish_robonomics.sh --push
```

升版時改 `build_robonomics.py` 的 `VERSION` 與 `DATE`；`dist/` 只留現行版一份 xlsx 與一份 html。

## 固定規格

1. **三層 × 三個終端。** 層：0 單位經濟、1 部署量、2 零部件，加個股。終端：Robotaxi、FSD 與同類功能、人形機器人。工業機器人只納入零組件層的工業需求（供應商營收與產能的分母），整機層暫緩；機器人智能暫緩。暫緩不是排除。
2. **恆等式，不是準確度排名。** 各層之間檢查的是「必須同時成立的等式或不等式」：Σ 各家 ≤ 全市場；部署量 × 每台用量 × 份額 ≈ 供應商營收；Σ 份額 ≤ 100%；單一整機廠用量 ≤ 全球需求；個股讀線、不自設。「未超過」只表示假設之間不矛盾，不表示假設正確。
3. **基準規格先行（專案負責人 2026-12-02）。** 絲杠的「支」、諧波的「顆」要像 Tokenomics 的 token 一樣，有一個作為衡量單位的基準規格。凡跨公司或跨線加總支數、顆數，或以支數 × 單價推市場，先換成基準規格當量；沒有換算的數字一律標「未校準」。當量係數以價格比為主基礎，並列額定推力（或扭矩）比作另一種基礎。提議的基準規格與缺的輸入在「基準規格」頁。
4. **分母不同不相加。** 份額依（零組件、分母口徑）分組加總；支數份額與金額份額、不同線算出的市場，不合併成一個數。
5. **情境對應。** 個股情境 A／B／C 對線的 高／基準／低；恆等式只在對應情境內檢查。
6. **FAIL 是量測結果。** Checks 頁的 FAIL 表示兩個模型不能同時成立，要回模型去改；`check_robonomics.py` 只在活頁簿本身有錯時失敗。
7. **只讀。** 本層不持有任何假設；所有藍字都來自各模型成品，改數字要改來源模型。
8. **公開檔。** 不寫人名（決策者寫「專案負責人」）、不寫個人情境；`check_robonomics.py` 檢查。
9. 本工作適用高不確定性預估工作原則（`docs/plan/高不確定性預估工作原則.md`）。

## 已知限制（v0.1）

- 完成量測的只有人形（各家加總、單一整機廠用量、零組件份額）與 Robotaxi 美國營運商份額。Robotaxi 中國與海外、FSD 與同類功能、零組件層的工業需求、對供應商營收實績的檢驗都還沒量測。
- 所有支數與顆數未校準（基準規格未定、當量係數的輸入未取得）。
- 下游個股模型仍讀線 2b v0.1；本層讀線 2b v0.2。個股改讀後份額頁與個股營收會變。
- 「誰讀線」以建置程式是否引用該線成品檔判定，不代表每個相關數字都取自線。
- 份額頁有 8 組的分母口徑只依模型內的說明文字歸類，沒有追到計算式。
- Robotaxi 與 FSD 盤點頁沿用第一次量測的內容，獨立核對只抽查過其中 9 項。
