#!/usr/bin/env python3
"""Oracle v0.6.0 目標價變動拆解（逐步替換法；工作單 20261215 第 3 節第 10 點）。
v0.5.6（main a7145de，用 git worktree 取出）→ 換現價 → 換同業倍數 → 錨點季（v0.6.0 程式，把本版另改的輸入與 RPO 倒回 v0.5.6 值）
→ 其他改值（opt_dil、etr、amort）→ RPO → v0.6.0。另列備忘：增資若重複計入（ex_pf＝1）、在建工程改沿用 Q1 值（cip_q2＝cip_q1）。
用法：git worktree add /tmp/old056 a7145de；python3 oracle/scripts/decomp_v060.py /tmp/old056 → oracle/data/decomp_v060.json
每一步都是整本重算（build_oracle.py ＋ soffice），一次只加一組改動。
"""
import json, os, subprocess, sys, tempfile, shutil, datetime
import openpyxl

NEW = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
OLD = sys.argv[1]


def run(root, ovr, tag, tmp):
    d = os.path.join(tmp, tag); os.makedirs(d, exist_ok=True)
    raw = os.path.join(d, "raw.xlsx"); rm = os.path.join(d, "rowmap.json")
    env = dict(os.environ, SENS_OVR=json.dumps(ovr), ORCL_ROWMAP=rm)
    subprocess.run([sys.executable, os.path.join(root, "oracle", "build_oracle.py"), raw], check=True, env=env, cwd=root, stdout=subprocess.DEVNULL)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{d}/lo", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", os.path.join(d, "out"), raw],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
    R = json.load(open(rm, encoding="utf-8")); V = openpyxl.load_workbook(os.path.join(d, "out", "raw.xlsx"), data_only=True)["Val"]
    C = R["VAL"]["CON"]
    return {k: V[f"C{C[k]}"].value for k in ("dcf", "comp", "tp", "up")}


PX = {"px": 98.6, "px_date": "=DATE(2026,12,14)"}
P14 = json.load(open(os.path.join(NEW, "oracle", "data", "peers_sw_20261214.json"), encoding="utf-8"))
PEERS = {f"pm_{t.lower()}": v["new"] for t, v in P14["peers"].items()}
BACK_OTHER = {"opt_dil": 0.034, "etr": 0.151, "amort": 0.632}       # v0.5.6 值
BACK_RPO = {"rpo": 664, "rpo_1336": 0.37}
STEPS = [("v0.5.6（基準）", OLD, {}),
         ("1 現價 101.19 → 98.60（12-14 收盤）", OLD, PX),
         ("2 同業倍數換價（11-20 → 12-11 收盤）", OLD, {**PX, **PEERS}),
         ("3 錨點季 FY27Q1 → FY27Q2（結構、H1 實績、11-30 資產負債表〔含增資已入帳〕、Q2 MW、在建工程推估、同業 EV）", NEW, {**BACK_OTHER, **BACK_RPO}),
         ("4 其他改值（opt_dil 0.034 → 0.020、etr 15.1% → 17.9%、amort 0.632 → 0.70）", NEW, BACK_RPO),
         ("5 RPO 664 → 638、13–36 個月 37% → 39%（只進對照列）", NEW, {})]
MEMO = [("備忘 a：若 2026-11 增資重複計入（ex_pf＝1）", NEW, {"ex_pf": 1}),
        ("備忘 b：在建工程改直接沿用 Q1 值 48.546（cip_q2＝cip_q1，不做守恆推估）", NEW, {"cip_q2": 48.546}),
        ("備忘 c：Q2 交付 MW 取高（每季約 1 GW ÷ 1.2）", NEW, {"mw_q2": 2543 + 1000 / 1.2}),
        ("備忘 d：Q2 交付 MW 取低（Q1 速度一半）", NEW, {"mw_q2": 2543 + 425 / 1.2})]


def main():
    tmp = tempfile.mkdtemp(prefix="orcl_dec6_")
    try:
        out = {"date": datetime.date.today().isoformat(), "old": OLD, "steps": [], "memo": []}
        prev = None
        for i, (lab, root, ovr) in enumerate(STEPS):
            r = run(root, ovr, f"s{i}", tmp)
            r.update(label=lab, ovr=ovr, delta=None if prev is None else r["tp"] - prev["tp"]); out["steps"].append(r); prev = r
            print(f"{lab}: TP {r['tp']:.2f}（DCF {r['dcf']:.2f}、Comparable {r['comp']:.2f}）" + ("" if r["delta"] is None else f"；Δ {r['delta']:+.2f}"))
        base = out["steps"][-1]["tp"]
        for i, (lab, root, ovr) in enumerate(MEMO):
            r = run(root, ovr, f"m{i}", tmp); r.update(label=lab, ovr=ovr, delta=r["tp"] - base); out["memo"].append(r)
            print(f"{lab}: TP {r['tp']:.2f}；相對 v0.6.0 {r['delta']:+.2f}")
        json.dump(out, open(os.path.join(NEW, "oracle", "data", "decomp_v060.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
