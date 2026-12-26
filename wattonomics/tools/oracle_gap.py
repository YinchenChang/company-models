# Oracle 2026–2028 年新增 IT GW：由資本支出推得的數字，逐步換成個股模型容量路徑，拆出差額來自哪裡。
# 用法：python3 wattonomics/tools/oracle_gap.py <版本，例 v0.5.2>  → wattonomics/data/oracle_gap_<版本>.csv
# 讀現行活頁簿（CapexGW 頁 Oracle 區塊、TK_In 每 GW 成本）與它所引用的 Oracle 個股模型（Thesis 頁尾設備總帳、情境 B）；換版時與 gw_sensitivity.py 一起重跑。
import csv, json, os, sys
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
SEED = os.path.join(ROOT, "wattonomics/builder/seed/gap_models_v0.5.2.json")   # 與活頁簿 In Y9 同一次取數
IT25 = 25.8        # FY2025 每 IT GW 設備成本（十億美元；H100 與 GB200 之間，只影響 2026 年的時差項）
FYM = 5 / 12       # 財年 5 月底結束：曆年＝本財年 5/12 ＋ 下一財年 7/12


def ledger(fyai28):
    """Oracle 設備總帳（情境 B，十億美元）→ FY27 下半年與 FY2028 新增設備、客戶自備比例（低／基準／高）、已入帳未連網設備（低／基準／高）、新算法比舊算法多記的 FY2028 AI 資本支出。"""
    path = os.path.join(ROOT, json.load(open(SEED, encoding="utf-8"))["players"]["orcl"]["file"])
    wb = openpyxl.load_workbook(path, data_only=True)
    lab = {str(r[0]): r[3] for r in wb["Thesis"].iter_rows(min_row=150, values_only=True)}   # D 欄＝情境 B
    inp = {str(r[0]): r[3:6] for r in wb["In"].iter_rows(values_only=True)}
    h2, f28 = lab["FY27 下半年新增產能的設備"], lab["FY2028 新增產能的設備"]
    if abs(lab["FY2028 AI 資本支出（總帳；負值結轉到 FY2029）"] - fyai28) > 1e-3: sys.exit("停止：Oracle 模型的 FY2028 AI 資本支出與 Wattonomics 讀入值不同，先更新 In Y9")
    if abs(inp["byo_r"][1] * (h2 + f28) + lab["減：客戶自備硬體"]) > 1e-3: sys.exit("停止：Oracle 設備總帳的客戶自備硬體算法變了")
    r = list(inp["byo_r"]); tot = inp["fd_hw"][1]   # 公司說的客戶自備總額：高值不得超過它（個股模型的高值 41% 換算會超過）
    r[2] = min(r[2], tot / (h2 + f28))
    return h2, f28, r, inp["pre_open"], lab["差額（新 − 舊）"]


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

    h2, f28, byo_r, pre, fix = ledger(FY0[2028])

    def chain(u26, lag, inv, k=byo_r[1], onhand=pre[1]):
        """依序換掉四個假設；自備比例 k、已入帳未連網設備 onhand 改變時，Oracle 的 FY2028 資本支出跟著變（同個股模型設備總帳）。"""
        u = {2025: IT25, 2026: u26, 2027: gb3, 2028: (gb3 + vr) / 2, 2029: vr}
        P = lambda F: {y: (F[y] * FYM + F[y + 1] * (1 - FYM)) / (F[y] * FYM / u[y] + F[y + 1] * (1 - FYM) / u[y + 1]) for y in Y}
        F0 = dict(FY0); F0[2028] += (byo_r[1] - k) * (h2 + f28) + pre[1] - onhand
        F1 = dict(F0); F1[2027] += k * h2; F1[2028] += k * f28
        return [add(F0, pit0, pfo0, lag, inv), add(F0, pit0, zero, lag, inv), add(F0, P(F0), zero, lag, inv), add(F1, P(F1), zero, lag, inv)]

    lag, inv = In["lag_on"][8].value / 12, In["inv_on"][8].value
    mid = (gb2 + gb3) / 2; s = chain(mid, lag, inv)
    capex = sum(g("on", y) for y in Y[1:]); own = g("ye", 2028) - g("ye", 2025)
    if abs(s[0] - capex) > 0.03: sys.exit(f"停止：重算 {s[0]:.3f} 與 CapexGW {capex:.3f} 不符")
    mix = [c[2] - c[1] for c in (chain(gb3, lag, inv), chain(gb2, lag, inv))]
    byo = [c[3] - c[2] for c in (chain(mid, lag, inv, k=byo_r[0]), chain(mid, lag, inv, k=byo_r[2]))]
    cxr = [chain(mid, lag, inv, k=byo_r[i], onhand=pre[j])[0] for i in (0, 2) for j in (0, 2)]   # 自備比例與已買未連網設備同時取高或低
    tim = [own - chain(u, In["lag_on"][c].value / 12, In["inv_on"][c].value, onhand=h)[3] for c in (7, 8, 9) for u in (gb2, gb3) for h in pre]   # 合計固定，機種組合與已買未連網設備的變動由本項吸收
    snap = [json.load(open(os.path.join(ROOT, f"wattonomics/data/wattonomics_snapshot_{v}.json"), encoding="utf-8"))["names"]["WIF_Gap_Player_orcl_2027_Gap"] for v in ("v0.5.1", ver)]
    k27 = (snap[1] - snap[0]) / fix   # 每多記 1 元 FY2028 設備款，Oracle 2027 年缺口增加多少（v0.5.1 → v0.5.2 實際變動；按比例粗估區間）
    rows = [("capex", "由資本支出推得的年新增合計", s[0], min(cxr), max(cxr)), ("facility", "租來的廠房成本不由 Oracle 付", s[1] - s[0], "", ""),
            ("mix", "Oracle 自己的機種組合較便宜", s[2] - s[1], min(mix), max(mix)), ("byo", "FY27 下半年與 FY2028 的客戶自備硬體", s[3] - s[2], byo[0], byo[1]),
            ("timing", "其餘（拆不開）", own - s[3], min(tim), max(tim)),
            ("own", "個股模型容量路徑的年新增合計", own, "", ""), ("byo_usd", "客戶自備硬體（十億美元）", byo_r[1] * (h2 + f28), byo_r[0] * (h2 + f28), byo_r[2] * (h2 + f28)),
            ("byo_total", "公司說的客戶自備硬體總額（十億美元）", byo_r[2] * (h2 + f28), "", ""),
            ("fix_usd", "Oracle 個股模型補上的 FY2028 設備款（十億美元）", fix, fix + pre[1] - pre[2], fix + pre[1] - pre[0]),
            ("gap27", "Oracle 2027 年資金缺口（十億美元；區間按比例粗估）", snap[1], snap[1] - k27 * (pre[2] - pre[1]), snap[1] + k27 * (pre[1] - pre[0]))]
    out = os.path.join(ROOT, "wattonomics", "data", f"oracle_gap_{ver}.csv")
    with open(out, "w", encoding="utf-8", newline="") as f:
        w = csv.writer(f, lineterminator="\n"); w.writerow(["key", "label_zh", "base", "low", "high"])
        for r in rows: w.writerow([x if isinstance(x, str) else round(x, 4) for x in r])
    print(open(out, encoding="utf-8").read())


if __name__ == "__main__":
    main()
