# 合理讀法並列（第二輪，2026-12-25）：在成品活頁簿上換掉指定輸入、用 tools/textdb/engine.py 整本重算，結果寫 <資料夾>/readings.json；
# 正式建置（build_<資料夾>.py 的 _round2）讀入 Sens 頁末「合理讀法並列」表，閱讀頁再讀那張表。kyec、amkr、alchip 共用。
# 用法：python3 kyec/readings.py <資料夾> <重算後的 xlsx>；模型改動後重跑，再正式建置（否則該表快照狀態顯示 STALE）。
#   現價改動由每週換價自動重跑（tools/weekly_px/run.sh 的快照步驟）。計算失敗時結束碼 1，不寫檔。
import csv, json, os, re, sys, threading

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "tools", "textdb"))
import engine  # noqa: E402

NN = {"um28_B": 0.95, "um29_B": 0.80, "um28_C": "=um28_C*0.95/um28_B", "um29_C": "=um29_C*0.80/um29_B"}   # 非 NVIDIA 平台係數（跨檔裁定 3）；保守情境同比例
PX = os.environ.get("WEEKLY_PX_FILE", os.path.join(ROOT, "markets", "prices", "closes_latest.csv"))
SIG = {r["symbol"]: float(r["close"]) for r in csv.DictReader(open(PX, encoding="utf-8"))}["6257.TW"] / 14.6   # 矽格最新收盤 ÷ 單一投顧 2026-10-07 估計換算的未來 12 個月每股盈餘
CASES = {
    "kyec": [("2027 年非 AI 成長 20%（營收約 560 億，只算自有資本支出依過去比例能支撐的量）", {"g_nai27": 0.20}), ("2027 年非 AI 成長 37.5%（約等於高盛：第一季季增 15%，之後持平）", {"g_nai27": 0.375}),
             ("2027 年非 AI 成長 60%（營收約等於大摩估的 683 億）", {"g_nai27": 0.60}), ("2027 年資本支出用 341 億（預算的 87%，過去的現金付款比率）", {"capex_27": 34.1}),
             ("Rubin 每顆測試時間係數 1.8（基準 1.5）", {"tt_rb": 1.8}), ("2028–29 年 AI 晶片顆數不下修", {"um28_B": 1, "um29_B": 1}),
             ("矽格改用單一投顧的獲利估計（11.8 → 8.9 倍）", {"Val!C31": SIG}), ("資本支出 341 億，而且矽格 8.9 倍", {"capex_27": 34.1, "Val!C31": SIG})],
    "amkr": [("矽格改用單一投顧的獲利估計（11.8 → 8.9 倍）", {"Val!C31": SIG}), ("新增營收的現金毛利率 40%（原假設）", {"ft": 0.40}), ("新增營收的現金毛利率 52%", {"ft": 0.52}),
             ("新增營收的現金毛利率 58%（2026 年實測）", {"ft": 0.58}), ("2027–29 年 AI 封裝份額都多一成（接近公司說的運算成長）", {"sh_27": "*1.1", "sh_28": "*1.1", "sh_29": "*1.1"}),
             ("AI 晶片顆數改用非輝達平台的係數（只當上緣）", {"um28_B": 0.95, "um29_B": 0.80})],
    "alchip": [("AI 晶片顆數改用非輝達平台的係數（2028 年 0.95、2029 年 0.80；保守情境同比例）", NN), ("上一列，再加新客戶照公司說法全額", {**NN, "new27_B": 1.0, "new27_C": 1.0}),
               ("2028–29 年顆數完全不下修（基準情境）", {"um28_B": 1, "um29_B": 1}), ("沒有新客戶", {"new27_A": 0, "new27_B": 0, "new27_C": 0}),
               ("同業拿掉智原（財報前舊值）", {"Val!C29": "=MEDIAN(C28,C30,C31,C32)"}), ("同業拿掉聯發科", {"Val!C30": "=MEDIAN(C28,C29,C31,C32)"}),
               ("歷史倍數係數用最近一年 0.73（基準是十年平均）", {"Val!B154": 0.73}), ("營運資金用 9 月底實績（營收的 21%）", {"fc_wc": 0.21})],
}


def cell(bk, n):
    s, c = n.split("!") if "!" in n else bk.names[n.lower() if n.lower() in bk.names else n].replace("$", "").replace("'", "").lstrip("=").split("!")
    m = re.match(r"([A-Z]+)(\d+)", c); k = 0
    for ch in m[1]: k = k * 26 + ord(ch) - 64
    return s, k, int(m[2])


def main():
    f, x = sys.argv[1], sys.argv[2]
    bk = engine.Book(x, cached=False); base = dict(bk.cells); out = []
    for lab, ch in [("模型採用", {})] + CASES[f]:
        bk.cells = dict(base); bk.val = {}; new = {}
        for n, v in ch.items():
            k = cell(bk, n)
            if isinstance(v, str) and v.startswith("*"): v = bk.get(*k) * float(v[1:])
            elif isinstance(v, str) and not v.startswith("=MEDIAN"): a, b = re.fullmatch(r"=(\w+)\*([\d.]+/\w+)", v).groups(); p, q = b.split("/"); v = bk.get(*cell(bk, a)) * float(p) / bk.get(*cell(bk, q))
            new[k] = ("f", v) if isinstance(v, str) else float(v)
        bk.cells.update(new); bk.val = {}
        assert str(bk.cells[('Val', 1, 39)]).count('目標價（DCF 與 Comparable 加權'), bk.cells[('Val', 1, 39)]
        g = lambda n: float(bk.get(*cell(bk, n)))
        out.append({"label": lab, "tp": g("Val!B39"), "px": g("px")})
        print(f"{lab}: {out[-1]['tp']:.2f} {out[-1]['tp'] / out[-1]['px'] - 1:+.1%}", flush=True)
    json.dump(out, open(os.path.join(ROOT, f, "readings.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)


sys.setrecursionlimit(10 ** 6); threading.stack_size(512 << 20); done = []; t = threading.Thread(target=lambda: done.append(main())); t.start(); t.join(); sys.exit(0 if done else 1)
