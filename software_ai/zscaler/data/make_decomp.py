#!/usr/bin/env python3
"""影響拆解與量測（工作單 G14 第 3 節）：以環境變數切換前一版輸入／慣例，逐步整本重算（LibreOffice），結果寫 data/decomp_v03.json。
步驟（皆只算基準檔，不寫 dist）：prev＝前一版全部輸入與慣例（應重現 v0.2：加權 188.42、DCF 49.93）；tv＝只改終值折現年底；sbc＝再改股票薪酬口徑為現金流量表口徑；
mkt＝再把現價／rf／同業 P/S 換到 2026-12-02（另拆 px、rf、ps 各自單獨、px+rf）；final＝再滾入 FY2027 Q1（＝成品）；pt＝量測：雇主薪資稅占營收（FY2026 0.59%）若視為持續現金費用的近似影響（nm_0 下調同幅）。
用法：python3 software_ai/zscaler/data/make_decomp.py（約 1 分鐘；ZS_SCRATCH、SWAI_LO_PROFILE 同建置程式）"""
import json, os, subprocess, sys
HERE = os.path.dirname(os.path.abspath(__file__)); B = os.path.join(os.path.dirname(HERE), "build_zscaler.py")
H = {"ngebit": 767.109, "rev": 3352.523, "sbc": 841.648, "sbcnc": 821.923}
PT = (H["sbc"] - H["sbcnc"]) / H["rev"]
CFG = {
 "prev":  dict(ZS_MKT="old", ZS_TV="mid", ZS_SBC="recon", ZS_Q1="0"),
 "tv":    dict(ZS_MKT="old", ZS_TV="end", ZS_SBC="recon", ZS_Q1="0"),
 "sbc0":  dict(ZS_MKT="old", ZS_TV="end", ZS_SBC="cfs", ZS_Q1="0", ZS_OV=json.dumps({"ptax": 0.0})),   # 現金流量表口徑、不扣雇主薪資稅（前一版 v0.3 草稿讀數）
 "sbc":   dict(ZS_MKT="old", ZS_TV="end", ZS_SBC="cfs", ZS_Q1="0"),   # 現金流量表口徑＋ptax（單獨列）
 "mkt_px": dict(ZS_MKT="px", ZS_TV="end", ZS_SBC="cfs", ZS_Q1="0"),
 "mkt_rf": dict(ZS_MKT="rf", ZS_TV="end", ZS_SBC="cfs", ZS_Q1="0"),
 "mkt_ps": dict(ZS_MKT="ps", ZS_TV="end", ZS_SBC="cfs", ZS_Q1="0"),
 "mkt_pxrf": dict(ZS_MKT="px+rf", ZS_TV="end", ZS_SBC="cfs", ZS_Q1="0"),
 "mkt":   dict(ZS_MKT="new", ZS_TV="end", ZS_SBC="cfs", ZS_Q1="0"),
 "final": dict(ZS_MKT="new", ZS_TV="end", ZS_SBC="cfs", ZS_Q1="1"),
 "tvmid_cfs_new": dict(ZS_MKT="new", ZS_TV="mid", ZS_SBC="cfs", ZS_Q1="1"),
}
out = {}
for k, env in CFG.items():
    e = dict(os.environ, ZS_STEP="1", **env)
    p = subprocess.run([sys.executable, B], env=e, capture_output=True, text=True)
    line = [l for l in p.stdout.splitlines() if l.startswith("STEP ")]
    if not line: sys.exit(f"{k} 失敗：{p.stderr[-600:]}")
    out[k] = json.loads(line[0][5:]); print(k, {a: (round(b, 4) if isinstance(b, float) else b) for a, b in out[k].items() if a in ("tp", "dcf", "cmp", "up", "rating", "px")})
out["_pt_ratio"] = PT
json.dump(out, open(os.path.join(HERE, "decomp_v03.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
