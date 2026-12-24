# 台積電 v0.6（2026-12-25）：2027 年營收錨定公司第四季指引、AI 拆分改依平台占比、同業改未來 12 個月 EPS（README.md v0.6）。
# 本檔只在 Recon 頁最後加檢查區塊、補 README 版本文字；驅動因子與同業倍數的改值在 build_tsmc.py 與 data/inputs/in.csv。
import os, sys
from openpyxl.styles import Font, PatternFill
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import ver_note as _vn

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); HDR = PatternFill("solid", fgColor="DDEBF7")
VER, PREV, BUILT = "v0.6", "v0.5.7", "2026-12-25"
NOTE = ("五項修正：(1) 2027 年營收由 212（等於今年第四季乘四、一整年零成長）改為約 233 十億美元，做法是全年＝第四季指引年化 × 1.095（2020 年以來六個成長年的最低比值）；AI 由下而上算完後，剩下的就是非 AI，換算成長 20.5%，這是由第四季指引反推的結果，不是獨立預估；"
        "(2) 其他 AI 加成 0.2 → 1.1，原值等於假設高效能運算扣掉 AI 後一年增 68%；(3) 其他 AI 裡的伺服器 CPU（加速器內容的 0.3 倍）不再乘 GPU 顆數係數，2028 年起照 CPU 市場年增 30.6%；(4) 同業本益比改為收盤 ÷ 未來 12 個月共識 EPS（第三季財報後），中位數落在格芯；"
        "(5) 本公司每股盈餘的期間改為股價日 12 個月後起算的未來 12 個月，由股價日自動算。上游換 Siliconomics v0.25（保守情境 2029 年顆數係數 0.60 → 0.512）。每顆內容、CoWoS、資本支出、毛利率、匯率、折現率、權重與相對倍數算法都沒有改；下游讀取的名稱與數值不變。以上數字與目標價對照見 tsmc/README.md v0.6")
# 台積電美元營收（十億美元）。已對公司原文（2026-12-24）：1Q20 10.31、2Q20 10.38（investor.tsmc.com 季報頁）；4Q20 12.68、年增 22.0%、季增 4.4%（news/2781，回推 4Q19 10.39、3Q20 12.15）；
# 4Q22 19.93、年增 26.7%（news/2992，回推 4Q21 15.73）；4Q23 19.62（news/3101）；4Q25 33.73、年增 25.5%（news/3281，回推 4Q24 26.88）。2021、2022、2024 年全年合計未對到原文
OK = "第四季已對公司新聞稿；全年合計未對到原文，比值高於最低值，不影響基準"
HIST = [
    (2020, 45.51, 10.39, "四季皆已對公司原文（3Q20、4Q19 由公布的季增、年增率回推）；最低值落在這一年"), (2021, 56.82, 12.68, OK), (2022, 75.88, 15.74, OK),
    (2024, 90.08, 19.62, OK), (2025, 122.43, 26.88, "4Q24 由公司新聞稿年增率回推；2025 年＝In 頁 rev25")]   # 2023 年（−9%，比值 0.87）是衰退年，不列


def apply(wb):
    RC = wb["Recon"]
    r = RC.max_row + 3
    RC.cell(r, 1, "2027 年營收錨點檢查（v0.6）：全年美元營收 ÷（前一年第四季 × 4）；樣本只取 2020 年以來的成長年").font = BOLD; r += 1
    for j, h in enumerate(["年度", "全年營收（十億美元）", "前一年第四季營收（十億美元）", "比值", "說明"], 1):
        c = RC.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1; r0 = r
    for y, fy, q4, note in HIST:
        RC.cell(r, 1, y); a = RC.cell(r, 2, fy); b = RC.cell(r, 3, q4); a.font = b.font = BLUE
        RC.cell(r, 4, f"=B{r}/(C{r}*4)").number_format = "0.000"; RC.cell(r, 5, note); r += 1
    RC.cell(r, 1, 2026); RC.cell(r, 2, "=rev26").number_format = "0.00"; RC.cell(r, 3, 33.73).font = BLUE
    RC.cell(r, 4, f"=B{r}/(C{r}*4)").number_format = "0.000"; RC.cell(r, 5, "前三季實績＋第四季指引中點；4Q25 為公司新聞稿"); r1 = r; r += 1
    RC.cell(r, 1, "2020 年以來成長年最低值（基準取這個）"); RC.cell(r, 4, f"=MIN(D{r0}:D{r1})").number_format = "0.000"; rm = r; r += 1
    RC.cell(r, 1, "2020 年以來成長年中位數（高案）"); RC.cell(r, 4, f"=MEDIAN(D{r0}:D{r1})").number_format = "0.000"; r += 1
    RC.cell(r, 1, "模型 2027 年"); RC.cell(r, 2, "=PL!F7").number_format = "0.0"; RC.cell(r, 3, "=rev26_4q").number_format = "0.0"
    RC.cell(r, 4, f"=B{r}/(C{r}*4)").number_format = "0.000"
    RC.cell(r, 5, f'=IF(ABS(D{r}-D{rm})<0.005,"與最低值一致","模型 2027 年與最低值差超過 0.005：第四季指引或 AI 輸入改了，na27 要重算")'); r += 2
    RC.cell(r, 1, "公司自己的數據對照（v0.6）").font = BOLD; r += 1
    for j, h in enumerate(["項目", "本模型", "對照值", "差距", "對照來源"], 1):
        c = RC.cell(r, j, h); c.font = BOLD; c.fill = HDR
    r += 1
    for nm, a, b, src in (
            ("2026 年 AI 相關營收（寬口徑）vs 公司狹義 AI 加速器", "=PL!B5", "=rev25*ai25_share*(1+ai_cagr)", "寬口徑含伺服器 CPU、網通、HBM 基底晶粒，占營收約 34%；公司狹義口徑約占 20%。兩者不能當成同一個數字"),
            ("2026 年 10、11 月營收 ÷ 第四季指引（新台幣十億元）", "=586.89+561.9", "=ntd26_4q*2/3", "公司月營收 6-K（10 月 586.89、11 月 561.9）；對照值＝指引中點的三分之二。略高於進度，指引可信"),
            ("2029 年營收，三情境加權 vs 公司長期目標", "=tp_wA*PL!E7+tp_wB*PL!H7+tp_wC*PL!K7", "=90.08*1.25^5", "公司 2026 年 1 月法說：2024–2029 年美元營收年複合成長接近 25%（公司說法）；2024 年 90.08 十億美元"),
            ("2029 年 AI 相關營收，三情境加權 vs 公司狹義 AI 加速器", "=tp_wA*PL!E5+tp_wB*PL!H5+tp_wC*PL!K5", "=rev25*ai25_share*(1+ai_cagr)^4", "公司狹義定義（GPU、ASIC、HBM 控制器）2024–2029 年複合 50% 中後段，10 月法說稱可能更高；模型是寬口徑（含伺服器 CPU、網通），公司是窄口徑，接近不代表相符"),
            ("2026 年高效能運算扣 AI 後的年增", "=PL!B29", "=PL!B38-rev25*ai25_share", "2025 年＝平台占比 58% − AI 加速器 18%；舊的其他 AI 加成 0.2 會算出 +68%")):
        RC.cell(r, 1, nm); RC.cell(r, 2, a).number_format = "#,##0.0"; RC.cell(r, 3, b).number_format = "#,##0.0"
        RC.cell(r, 4, f"=B{r}/C{r}-1").number_format = "0.0%"; RC.cell(r, 5, src); r += 1
    return _vn.apply(wb, prev=PREV, ver=VER, built=BUILT, note=NOTE, short="2027 年營收錨定第四季指引、AI 拆分依平台占比、伺服器 CPU 不乘 GPU 係數、同業改未來 12 個月 EPS")
