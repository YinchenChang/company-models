#!/usr/bin/env python3
"""Oracle v0.6.2 目標價變動拆解（逐步替換法；每一步整本重算：build_oracle.py ＋ soffice）。
v0.6.1（提交 23c19f2c3，用 git worktree 取出）→ 新程式把本版改動全部倒回 v0.6.1 值（應與 v0.6.1 相同，驗證倒回完整）
→ 依序放回：(1) 利息收入（H1 實績、現金收益率改 Q2）→ (2) 營業租賃費用 Q2（只進槓桿分母）→ (3) 融資租賃負債 Q2（淨借款、WACC）
→ (4) 營業租賃負債 Q2（只進槓桿）→ (5) 未起租 288 → 263、排程起點 FY27Q3、Q2 已起租 25 另列 ＝ v0.6.2。
另列備忘：L1 另一做法（Q2 已起租部分不另列租金：lease_c2＝0）、只換餘額不重排（v0.6.1 判斷 K4 所說的重複計入）。
用法：git worktree add /tmp/old061 23c19f2c3；python3 oracle/scripts/decomp_v062.py /tmp/old061 → oracle/data/decomp_v062.json
"""
import json, os, subprocess, sys, tempfile, shutil, datetime
from concurrent.futures import ThreadPoolExecutor
import openpyxl

NEW = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
OLD = sys.argv[1]


def run(root, ovr, tag, tmp):
    d = os.path.join(tmp, tag); os.makedirs(d, exist_ok=True)
    raw = os.path.join(d, "raw.xlsx"); rm = os.path.join(d, "rowmap.json")
    env = dict(os.environ, SENS_OVR=json.dumps(ovr), ORCL_ROWMAP=rm)
    subprocess.run([sys.executable, os.path.join(root, "oracle", "build_oracle.py"), raw], check=True, env=env, cwd=root, stdout=subprocess.DEVNULL)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{d}/lo", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", os.path.join(d, "out"), raw],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=600)
    R = json.load(open(rm, encoding="utf-8")); V = openpyxl.load_workbook(os.path.join(d, "out", "raw.xlsx"), data_only=True)["Val"]
    C = R["VAL"]["CON"]
    return {k: V[f"C{C[k]}"].value for k in ("dcf", "comp", "tp", "up")}


B_II = {"ii_q2": 0.306, "r_cash": "=ii_q1*4/cashonly_q1"}                      # v0.6.1：H1＝Q1 × 2、收益率用 Q1
B_OPC = {"oplcost_q1": 1.101}
B_FIN = {"finlease_q1": 9.185}
B_OPL = {"oplease_q1": 34.621}
B_SCH = {"lease_unc": 288.0, "lease_unc_q1": 288.0, "lease_q": 11, "lease_qh1": 1, "lease_q0": 3}   # lease_c2＝0、FY27Q2 起 11 季
ALL = {**B_II, **B_OPC, **B_FIN, **B_OPL, **B_SCH}
drop = lambda *ds: {k: v for k, v in ALL.items() if not any(k in d for d in ds)}
STEPS = [("v0.6.1（基準，舊程式）", OLD, {}),
         ("0 新程式、全部倒回 v0.6.1 值（驗證，Δ 應為 0）", NEW, ALL),
         ("1 利息收入：FY27 H1 改實績 0.594、現金收益率改 Q2（0.288 × 4 ÷ 33.884）", NEW, drop(B_II)),
         ("2 營業租賃費用 1.101 → 1.318（在帳年租金，只進槓桿分母）", NEW, drop(B_II, B_OPC)),
         ("3 融資租賃負債 9.185 → 10.515（淨借款、WACC 負債權重、槓桿）", NEW, drop(B_II, B_OPC, B_FIN)),
         ("4 營業租賃負債 34.621 → 42.488（只進槓桿與投資級債額度）", NEW, drop(B_II, B_OPC, B_FIN, B_OPL)),
         ("5 未起租 288 → 263、起租排程改 FY27Q3 起 10 季、Q2 已起租 25 另列（＝v0.6.2）", NEW, {})]
MEMO = [("備忘 a（判斷題 L1 另一做法）：Q2 已起租部分不另列租金（lease_c2＝0，視為已含在分部成本）", NEW, {"lease_unc_q1": 263.0}),
        ("備忘 b（v0.6.1 K4 的錯誤做法）：只換 263 與在帳餘額、不重排（FY27Q2 起 11 季、不另列 Q2 已起租）", NEW, {"lease_unc_q1": 263.0, "lease_q": 11, "lease_qh1": 1, "lease_q0": 3}),
        ("備忘 c：Q2 已起租額取 288 ÷ 11（v0.6.1 排程的一季批量 26.2）", NEW, {"lease_unc_q1": 263.0 + 288.0 / 11}),
        ("備忘 d：現金收益率改用 Q1、Q2 末平均現金（0.288 × 4 ÷ 35.13）", NEW, {"r_cash": "=ii_q2*4/((cashonly_q1+cashonly_q2)/2)"})]


def main():
    tmp = tempfile.mkdtemp(prefix="orcl_dec62_")
    try:
        jobs = [(f"s{i}", root, ovr) for i, (_, root, ovr) in enumerate(STEPS)] + [(f"m{i}", root, ovr) for i, (_, root, ovr) in enumerate(MEMO)]
        with ThreadPoolExecutor(int(os.environ.get("JOBS", "4"))) as ex:
            res = dict(zip([j[0] for j in jobs], ex.map(lambda j: run(j[1], j[2], j[0], tmp), jobs)))
        out = {"date": datetime.date.today().isoformat(), "old": "23c19f2c3", "steps": [], "memo": []}
        prev = None
        for i, (lab, root, ovr) in enumerate(STEPS):
            r = res[f"s{i}"]; r.update(label=lab, ovr=ovr, delta=None if prev is None else r["tp"] - prev["tp"],
                                       d_dcf=None if prev is None else r["dcf"] - prev["dcf"], d_comp=None if prev is None else r["comp"] - prev["comp"])
            out["steps"].append(r); prev = r
            print(f"{lab}: TP {r['tp']:.4f}（DCF {r['dcf']:.4f}、Comparable {r['comp']:.4f}、上檔 {r['up']:.4f}）" + ("" if r["delta"] is None else f"；Δ {r['delta']:+.4f}"))
        base = out["steps"][-1]["tp"]
        for i, (lab, root, ovr) in enumerate(MEMO):
            r = res[f"m{i}"]; r.update(label=lab, ovr=ovr, delta=r["tp"] - base); out["memo"].append(r)
            print(f"{lab}: TP {r['tp']:.4f}（DCF {r['dcf']:.4f}、Comparable {r['comp']:.4f}、上檔 {r['up']:.4f}）；相對 v0.6.2 {r['delta']:+.4f}")
        json.dump(out, open(os.path.join(NEW, "oracle", "data", "decomp_v062.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
