# 聯電 v0.3（2026-12-25）：基準情境 2027 年售價改用公司說法、同業前瞻本益比改未來 12 個月 EPS（README.md v0.3）。
# 售價改值在 build_umc.py C["asp"]；本檔改 Val 頁同業倍數（格內仍寫 11-20 錨點收盤，每週換價 hook 換成最新收盤，EPS 不變）、補 README 版本文字。
import os, sys
from openpyxl.styles import Font
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tools"))
import ver_note as _vn

VER, PREV, BUILT = "v0.3", "v0.2.7", "2026-12-25"
NOTE = ("兩項修正：(1) 基準情境 2027 年平均售價年增 5% → 9%，公司 10 月法說稱全公司混合平均售價約漲一成，扣掉已另列的 AI 相關與產品組合約 1 個百分點；"
        "(2) 同業本益比改為收盤 ÷ 未來 12 個月共識 EPS（第三季財報後），不再把 9、10 月的倍數只滾股價。稼動率、匯率 32、資本支出、折舊、折現率、權重與相對倍數係數 0.50 的算法都沒有改。目標價前後對照見 umc/README.md v0.3")
NT = lambda a, b: f"(0.26/12*{a}+11.74/12*{b})"
YS = "Yahoo Finance 共識 2026-11-17 快照（各家第三季財報後；與 gfs 模型同一來源）；未來 12 個月自 2026-12-23 起算＝FY2026 剩 0.26 個月＋FY2027 11.74 個月"
VIS_EPS = ("(0.26/12*6.19+11.74/12*7.47)", "收盤 106.5 元 ÷ 未來 12 個月 EPS 約 7.44 元；stockanalysis 預測頁共識（2026-12-24 讀取，第三季財報後）：FY2026 6.19、FY2027 7.47 元。舊值用 9 月的 6.73 元")
PEERS = {"台積電": (f"=2000/({NT(17.5, 23.39)}/5*33.0779)", f"收盤 2,000 元 ÷ 未來 12 個月 EPS；{YS}：ADR 每單位 17.50、23.39 美元，1 ADR＝5 股，匯率 33.078（2026-12-23）"),
         "格芯": (f"=35.56/{NT(1.988, 2.6)}", f"收盤 35.56 美元 ÷ 未來 12 個月 EPS；{YS}：1.988、2.600 美元（非 IFRS）"),
         "中芯國際": (f"=49.12/7.83384/{NT(0.188, 0.241)}", f"收盤 49.12 港元 ÷ 7.8338（2026-12-23）÷ 未來 12 個月 EPS；{YS}：0.188、0.241 美元"),
         "高塔半導體": (f"=115.56/{NT(4.067, 7.004)}", f"收盤 115.56 美元 ÷ 未來 12 個月 EPS；{YS}：4.067、7.004 美元"),
         "世界先進": (f"=106.5/{VIS_EPS[0]}", VIS_EPS[1])}


def apply(wb):
    V = wb["Val"]; n = 0
    for r in range(28, 33):
        for k, (f, s) in PEERS.items():
            if str(V.cell(r, 1).value or "").startswith(k):
                c = V.cell(r, 3); c.value = f; c.font = Font(color="0000FF"); V.cell(r, 5).value = s; n += 1
                assert str(V.cell(r, 4).value).startswith("2026-1"), (r, V.cell(r, 4).value)
    assert n == 5, n
    A = wb["README"]["A24"]; assert "2026-11-04" in str(A.value); A.value = A.value.replace("（2026-11-04）", "")      # 舊的寫死日期；價格日見 In 頁
    # Recon：補第三季財報後的外部預估與法說售價（只作事後對照，不進目標價）
    RC = wb["Recon"]; r = RC.max_row + 2
    RC.cell(r, 1, "C. 第三季財報後的外部預估（v0.3；只作對照）").font = Font(bold=True)
    for c, h in zip(range(2, 6), ("本模型（基準）", "對照值", "差距", "來源")): RC.cell(r, c, h).font = Font(bold=True)
    q = next(x[0].row for x in wb["Q"].iter_rows(max_col=1) if str(x[0].value or "").startswith("FY2026 EPS 不含 2Q26 一次性業外"))
    b27 = next(x[0].row for x in RC.iter_rows(max_col=1) if str(x[0].value or "").startswith("FY2027 EPS vs 本土投顧"))
    for nm, a, b, f, src in (("FY2027 EPS vs Yahoo 共識", f"=E{b27}", "=0.9/5*33.0779", "0.00", "Yahoo Finance 2026-11-17：ADR 0.90 美元 ÷ 5 股 × 33.078（Interested-party）"),
                          ("FY2027 EPS vs 高盛", f"=E{b27}", 8.09, "0.00", "高盛 2026-12-14（媒體轉述 finance.technews.tw；2027 年毛利率 39.4%、目標價 99 元、中立；Interested-party）"),
                          ("加權目標價 vs 高盛目標價", None, 99, "0.0", "同上；10-08 的共識目標價 140.69 元早於財報與股價回落"),
                          ("FY2027 EPS vs FY2026 扣除一次性業外", f"=E{b27}", f"=Q!B{q}", "0.00", "2026 年 7.4 元含 2Q26 一次性業外；扣除後約 5.4 元，本業獲利 2027 年是成長")):
        r += 1
        if a is None: a = "=Val!B" + str(next(x[0].row for x in V.iter_rows(max_col=1) if str(x[0].value or "").startswith("目標價（DCF 與 Comparable 加權）")))
        RC.cell(r, 1, nm); RC.cell(r, 2, a).number_format = f; c = RC.cell(r, 3, b); c.number_format = f
        if not isinstance(b, str): c.font = Font(color="0000FF")
        RC.cell(r, 4, f"=B{r}/C{r}-1").number_format = "0.0%"; RC.cell(r, 5, src)
    return _vn.apply(wb, prev=PREV, ver=VER, built=BUILT, note=NOTE, short="基準 2027 年售價改用公司說法、同業改未來 12 個月 EPS")
