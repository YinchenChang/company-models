# Oracle 2026–2028 年新增 IT GW：由資本支出推得的數字，逐步換成個股模型容量路徑，拆出差額來自哪裡。
# 用法：python3 wattonomics/tools/oracle_gap.py <版本，例 v0.5.1>  → wattonomics/data/oracle_gap_<版本>.csv
# 只讀現行活頁簿（CapexGW 頁 Oracle 區塊、TK_In 每 GW 成本）；換版時與 gw_sensitivity.py 一起重跑。
import csv, os, sys
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
# Oracle 個股模型 v0.7.0（oracle/dist/20261225_Oracle個股模型_v0.7.0.xlsx）的假設，不在 Wattonomics 輸入表內
BYO28 = 0.204545   # FY2028 客戶自備硬體占比（自資本支出扣除）
GWYR = 3.4         # FY2028 起每財年新增 IT GW
PREPAY = 0.35      # 設備款提前一個財年付的比例
IT25 = 25.8        # FY2025 每 IT GW 設備成本（十億美元；H100 與 GB200 之間，只影響 2026 年的時差項）
FYM = 5 / 12       # 財年 5 月底結束：曆年＝本財年 5/12 ＋ 下一財年 7/12


def main():
    ver = sys.argv[1]
    wb = openpyxl.load_workbook(os.path.join(ROOT, "wattonomics/model", open(os.path.join(ROOT, "wattonomics/model/CURRENT")).read().strip()), data_only=True)
    if ver not in wb["README"]["A1"].value + open(os.path.join(ROOT, "wattonomics/model/CURRENT")).read(): sys.exit(f"停止：現行活頁簿不是 {ver}")
    cx = wb["CapexGW"]; row = {cx.cell(r, 2).value: r for r in range(1, cx.max_row + 1) if cx.cell(r, 2).value}
    g = lambda k, y: cx.cell(row["orcl_" + k], y - 2023 + 4).value
    tk = {str(r[2].value): r[4].value for r in wb["TK_In"].iter_rows(min_row=5)}
    gb2, gb3, vr = (tk[f"TK_CapexIT_{k}"] for k in ("GB200", "GB300", "VR200"))
    W = [cx[c].value for c in ("D4", "E4", "F4")]   # 廠房提前權重
    In = {r[0].value: r for r in wb["In"].iter_rows(min_row=1)}
    Y = (2025, 2026, 2027, 2028); FY0 = {y: g("fyai", y) for y in range(2025, 2030)}
    pit0, pfo0 = {y: g("pit", y) for y in Y}, {y: g("pfo", y) for y in Y}; zero = dict.fromkeys(Y, 0)

    def add(FY, pit, pfo, lag, inv):
        cy = {y: FY[y] * FYM + FY[y + 1] * (1 - FYM) for y in Y}; gw = {}
        for y in Y:
            a1 = cy.get(y - 1, cy[y]); a2 = cy.get(y - 2, a1)   # 缺值代入同 CapexGW
            k = pit[y] + pfo[y]
            gw[y] = (pit[y] / k * cy[y] + pfo[y] / k * (W[0] * cy[y] + W[1] * a1 + W[2] * a2)) / k
        return sum((1 - lag) * gw[y] + lag * gw[y - 1] - inv * (gw[y] - gw[y - 1]) for y in Y[1:])

    def chain(u26, lag, inv):
        u = {2025: IT25, 2026: u26, 2027: gb3, 2028: (gb3 + vr) / 2, 2029: vr}
        P = lambda F: {y: (F[y] * FYM + F[y + 1] * (1 - FYM)) / (F[y] * FYM / u[y] + F[y + 1] * (1 - FYM) / u[y + 1]) for y in Y}
        gross = GWYR * PREPAY * u[2028]   # FY2028 設備中應提前到 FY2027 付的部分（自備占比同樣適用；個股模型 Thesis!F58）
        F1 = dict(FY0); F1[2028] += FY0[2028] / (1 - BYO28) * BYO28; F1[2027] += gross * BYO28
        F2 = dict(F1); F2[2027] += gross * (1 - BYO28)
        s = [add(FY0, pit0, pfo0, lag, inv), add(FY0, pit0, zero, lag, inv), add(FY0, P(FY0), zero, lag, inv), add(F1, P(F1), zero, lag, inv), add(F2, P(F2), zero, lag, inv)]
        return s, F1[2028] - FY0[2028] + F1[2027] - FY0[2027], F2[2027] - F1[2027]

    lag, inv = In["lag_on"][8].value / 12, In["inv_on"][8].value
    s, byo, pre = chain((gb2 + gb3) / 2, lag, inv)
    capex = sum(g("on", y) for y in Y[1:]); own = g("ye", 2028) - g("ye", 2025)
    if abs(s[0] - capex) > 0.03: sys.exit(f"停止：重算 {s[0]:.3f} 與 CapexGW {capex:.3f} 不符")
    mix = [c[2] - c[1] for c in (chain(gb3, lag, inv)[0], chain(gb2, lag, inv)[0])]
    tim = [own - chain(u, In["lag_on"][c].value / 12, In["inv_on"][c].value)[0][4] for c in (7, 8, 9) for u in (gb2, gb3)]   # 合計固定，機種組合變動由本項吸收
    rows = [("capex", "由資本支出推得的年新增合計", s[0], "", ""), ("facility", "租來的廠房成本不由 Oracle 付", s[1] - s[0], "", ""),
            ("mix", "Oracle 自己的機種組合較便宜", s[2] - s[1], min(mix), max(mix)), ("byo", "FY2028 客戶自備硬體", s[3] - s[2], "", ""),
            ("prepay", "FY2028 設備預付款可能沒有入帳（上限）", s[4] - s[3], "", ""), ("timing", "其餘（主要是付款到上線的時點）", own - s[4], min(tim), max(tim)),
            ("own", "個股模型容量路徑的年新增合計", own, "", ""), ("byo_usd", "FY2028 客戶自備硬體（十億美元）", byo, "", ""), ("prepay_usd", "FY2028 設備預付款（十億美元）", pre, "", "")]
    out = os.path.join(ROOT, "wattonomics", "data", f"oracle_gap_{ver}.csv")
    with open(out, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f, lineterminator="\n"); w.writerow(["key", "label_zh", "base", "low", "high"])
        for r in rows: w.writerow([x if isinstance(x, str) else round(x, 4) for x in r])
    print(open(out, encoding="utf-8").read())


if __name__ == "__main__":
    main()
