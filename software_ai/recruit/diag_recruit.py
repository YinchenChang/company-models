"""G3 第 3 條診斷文字（build_recruit.py 讀入 README!A42）。數值為 v0.1 建置結果，改版須重寫。"""
DIAG = (
    "診斷：觸發項只有「投資建議為強力放空」；DCF 目標價 ÷ 現價約 0.66（DCF 單獨約 −34%）、EV 為正、FY2026E 營收、EBITDA+S、營業利益對公司指引差距皆在 ±1% 內，"
    "故不是營收或利潤基準錯置。落差來自 Comparable 腿：同業中位 P/S 乘 rel_mult 後的加權 P/S 約 1.08 倍，本公司現行 P/S 約 5.8 倍，Comparable 目標價比現價低約 79%，"
    "加權目標價因此被拉到現價下 56%。原因有三：(1) P/S 只看營收，忽略本公司 HR Technology EBITDA+S 率約 47% 與營業利益率約 24% 的結構優勢，同業（SEEK、ZIP、Kanzhun、Info Edge 等）利潤率較低，"
    "P/S 與利潤率差無法分離；(2) rel_mult 的歷史序列是 Recruit 全公司對自身同業，套到分部時等於讓分部倍數依該歷史相對值向同業回歸（HR Technology 讀數 0.32）；Staffing 的 JSON 讀數不可用，取 1.00（Assumed，範圍 0.7 至 1.5）；(3) 同業 P/S 價格日多數逾期。"
    "這是經濟判斷與口徑限制，不是建模錯誤：反推現價隱含 FY2028–FY2032 營業利益率約 44%（模型基準約 26%），或美國 ARPJ 年增整體平移約 +20 個百分點（Recon 反解）才能支撐現價。"
    "發布時以 DCF 讀數（約 −34%）與 Comparable 讀數並列，不單看加權結果；Comparable 腿在 HR Technology 的可信度低，已列為最大不確定項。"
)
