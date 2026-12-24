#!/usr/bin/env python3
"""敏感度與反解：In 頁有區間（D 或 F 與 E 不同）的鍵，一次動一個、整本 LibreOffice 重算；另列聯動案與模型路由案；
再對主導變數做整本重算反解（支持現價所需值）。
用法：python3 sens_teleperformance.py <raw.xlsx（未含敏感度）> <rowmap.json> <sens.json> <rev.json> [JOBS]"""
import json, os, shutil, subprocess, sys, tempfile
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor
import openpyxl

RAW, RM, OUT, REVOUT = sys.argv[1:5]
JOBS = int(sys.argv[5]) if len(sys.argv) > 5 else 4
SLUG = os.environ.get("SLUG", "teleperformance")
rm = json.load(open(RM, encoding="utf-8"))
IR, VR = rm["IR"], rm["VR"]
wbf = openpyxl.load_workbook(RAW)
ws = wbf["In"]
base = {k: ws.cell(r, 5).value for k, r in IR.items()}
cases = []
for k, r in IR.items():
    e, d, f = ws.cell(r, 5).value, ws.cell(r, 4).value, ws.cell(r, 6).value
    for side, v in (("低", d), ("高", f)):
        if isinstance(v, (int, float)) and isinstance(e, (int, float)) and v != e:
            lab = ws.cell(r, 2).value + ("（上界：只動成本一邊）" if k == "cps" and side == "高" else "")
            cases.append(dict(key=k, side=side, label=lab, setting=f"{k}＝{v:g}（基準 {e:g}）", sets=[(k, v)]))
# G5 第 1 條：歷史相對倍數的 ps_only／psg_only 兩案（sens.low／sens.high 已是 cm_adj 的低高端）
_rm = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data", "relmult_hist", "out", "teleperformance.json"), encoding="utf-8"))
for _k, _lab in (("ps_only", "只用 PS 讀數"), ("psg_only", "只用 PSG 讀數")):
    if _rm["sens"].get(_k) is not None:
        cases.append(dict(key=f"cm_adj:{_k}", side="相對倍數", label=f"歷史相對倍數：{_lab}（Comparable 倍數調整係數 cm_adj）", setting=f"cm_adj＝{_rm['sens'][_k]:g}（基準 {base['cm_adj']:g}）", sets=[("cm_adj", _rm["sens"][_k])]))
if "ps_use_db" in IR:
    cases.append(dict(key="ps_use_db:db_quarter", side="同業 P/S", label="同業 P/S＝資料庫最近一季中位（對照：v0.2／v0.2.1 的值）", setting="ps_use_db＝1（ps_med_db＝%g）" % base["ps_med_db"], sets=[("ps_use_db", 1)]))
# 聯動與模型路由（原則第 44 條）
a_keys = [k for k in IR if k.startswith("a32_")]
if "cps" in IR:
    cps_hi, cps_lo = ws.cell(IR["cps"], 6).value, ws.cell(IR["cps"], 4).value
    cases.append(dict(key="joint:cps_hi+a_lo", side="聯動", label="價格與用量聯動：token 價格取高端（Astra 層級）且自動化比例減半（貴則少用）", setting=f"cps＝{cps_hi:g}；a26、a32_A/B/C 各乘 0.5",
                      sets=[("cps", cps_hi), ("a26", base["a26"] * 0.5)] + [(k, base[k] * 0.5) for k in a_keys]))
    cases.append(dict(key="joint:route_terra", side="模型組合", label="模型路由：多數任務路由到便宜模型（Terra 層級成本）且自動化比例乘 1.25（便宜則多用）", setting=f"cps＝{cps_lo:g}；a26、a32_A/B/C 各乘 1.25",
                      sets=[("cps", cps_lo), ("a26", base["a26"] * 1.25)] + [(k, base[k] * 1.25) for k in a_keys]))
# 相對倍數＝1.00 與本公司現行相對值（同業中位 P/S × 本公司現行 P/S 對同業中位之比）
import importlib.util as _iu
_D = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data")
_s = _iu.spec_from_file_location("swai_px", os.path.join(_D, "tools", "px.py")); _PX = _iu.module_from_spec(_s); _s.loader.exec_module(_PX)
_pp = json.load(open(os.path.join(_D, "relmult_hist", "out", f"peer_ps_{_PX.DATE}_{SLUG}.json"), encoding="utf-8"))
_c = _pp["companies"]["teleperformance"]; _own = _c["own_ps"] / _c["groups"]["all"]["peer_median_ps"]
cases.append(dict(key="cm_adj:rel_one", side="相對倍數", label="相對倍數＝1.00（與同業中位同價）", setting=f"cm_adj＝1（基準 {base['cm_adj']:g}）", sets=[("cm_adj", 1.0)]))
cases.append(dict(key="cm_adj:own_now", side="相對倍數", label="相對倍數＝本公司現行相對值（現行 P/S ÷ 同業中位）", setting=f"cm_adj＝{_own:.4g}（基準 {base['cm_adj']:g}）", sets=[("cm_adj", _own)]))
# AI 侵蝕照 FY2026 實測速度線性延伸到 FY2032（a26 × 7），三情境同值
cases.append(dict(key="a32:linear26", side="命題", label="AI 自動化照 FY2026 實測速度線性延伸（FY2032＝a26×7，三情境同值）", setting=f"a32_A/B/C＝{base['a26']*7:g}",
                  sets=[(k, base["a26"] * 7) for k in a_keys]))
# 2026-12-19 依獨立核對（專案預設）：評等的脆弱性組合讀數與折現率對照讀數（組合案鍵以 joint: 開頭）
_own_r = round(_own, 4)
for key, lab, sets in (
    ("joint:v01_wacc", "折現率照 v0.1 建置原設定：β 不重新加槓桿且信用利差 1%", [("beta_relev", 0), ("kd_sp", 0.01)]),
    ("joint:cs082+eff", "成本彈性 0.82 且加回效率計畫節省（2026 年內約 80、FY2027 起每年 160）", [("cs", 0.82), ("eff_on", 1)]),
    ("joint:cs067+eff", "成本彈性 0.67 且加回效率計畫節省（2026 年內全額 160）", [("cs", 0.67), ("eff_on", 1), ("eff_ph26", 1.0)]),
    ("joint:cs08+kai08", "成本彈性 0.8 且 AI 保留營收交付成本 0.8", [("cs", 0.8), ("k_ai", 0.8)]),
    ("joint:cs08+kai08+own", "成本彈性 0.8、AI 保留營收交付成本 0.8 且相對倍數維持現行值", [("cs", 0.8), ("k_ai", 0.8), ("cm_adj", _own_r)]),
    ("joint:cs067+eff+own", "成本彈性 0.67 加回效率節省且相對倍數維持現行值", [("cs", 0.67), ("eff_on", 1), ("eff_ph26", 1.0), ("cm_adj", _own_r)]),
    ("joint:kai08+own", "AI 保留營收交付成本 0.8 且相對倍數維持現行值", [("k_ai", 0.8), ("cm_adj", _own_r)])):
    cases.append(dict(key=key, side="組合", label=lab, setting="；".join(f"{k}＝{v:g}" for k, v in sets), sets=sets))
os.makedirs(os.path.join(tempfile.gettempdir(), "scratch", SLUG), exist_ok=True)
WD = tempfile.mkdtemp(prefix=f"{SLUG}sens_", dir=os.path.join(tempfile.gettempdir(), "scratch", SLUG))


EXTRA = {}


def recalc(path, prof):
    out = os.path.join(os.path.dirname(path), "out"); os.makedirs(out, exist_ok=True)
    for attempt in range(4):
        rc = subprocess.run(["soffice", f"-env:UserInstallation=file://{prof}", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", out, path],
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=dict(os.environ, LC_ALL="C.UTF-8")).returncode
        if rc == 0 and os.path.exists(os.path.join(out, os.path.basename(path))): break
        import time; time.sleep(3)
    else:
        raise RuntimeError("soffice 重算失敗：" + path)
    wb = openpyxl.load_workbook(os.path.join(out, os.path.basename(path)), data_only=True)
    V = wb["Val"]
    EXTRA[path] = (V.cell(VR["wacc"], 2).value, wb["RevDCF"].cell(rm["RV"]["m_imp"], 2).value)
    return V.cell(VR["tp"], 2).value, V.cell(VR["dcf_tp"], 2).value, V.cell(VR["rec"], 2).value


def run(tag, sets, prof):
    d = os.path.join(WD, tag); os.makedirs(d, exist_ok=True)
    wb = openpyxl.load_workbook(RAW)
    for k, v in sets: wb["In"].cell(IR[k], 5).value = v
    p = os.path.join(d, "case.xlsx"); wb.save(p)
    return recalc(p, prof)


b = os.path.join(WD, "base"); os.makedirs(b); shutil.copy(RAW, os.path.join(b, "case.xlsx"))
base_tp, base_dcf, base_rec = recalc(os.path.join(b, "case.xlsx"), os.path.join(WD, "lo0"))
groups = defaultdict(list)
for i in range(len(cases)): groups[i % JOBS].append(i)
res = {}


def worker(g):
    for i in groups[g]:
        tp, dcf, rec = run(f"c{i}", cases[i]["sets"], os.path.join(WD, f"lo{g}"))
        res[i] = (tp, dcf, rec) + EXTRA[os.path.join(WD, f"c{i}", "case.xlsx")]


if os.environ.get("REV_ONLY") == "1":   # 只重跑反解：沿用已寫出的敏感度結果（輸入與公式未變時）
    _old = json.load(open(OUT, encoding="utf-8"))
    assert _old["fingerprint"] == rm["FP"], "敏感度檔與建置指紋不符，須整套重跑"
    for i, c in enumerate(_old["cases"]): res[i] = (c["tp"], c["dcf"], c["rec"], c.get("wacc"), c.get("m_imp"))
else:
    with ThreadPoolExecutor(JOBS) as ex: list(ex.map(worker, range(JOBS)))
out_cases = []
for i, c in enumerate(cases):
    tp, dcf, rec, wacc, mimp = res[i]
    out_cases.append({"key": c["key"], "side": c["side"], "label": c["label"], "setting": c["setting"], "tp": tp, "dcf": dcf, "rec": rec, "wacc": wacc, "m_imp": mimp})
json.dump({"fingerprint": rm["FP"], "build_id": rm["BUILD_ID"], "base_tp": base_tp, "base_dcf": base_dcf, "base_rec": base_rec, "cases": out_cases}, open(OUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
# ---- 反解：三情境 FY2032 自動化工時占比同加 δ（只動 a32_B 到不了現價：情境 A、C 已各自貢獻固定權重）
px = openpyxl.load_workbook(RAW, data_only=False)["In"].cell(IR["px"], 5).value
A_MAX = float(os.environ.get("REV_AMAX", "0.95"))


def sets_d(d):
    return [(k, min(A_MAX, base[k] + d)) for k in a_keys]


d0, y0 = 0.0, base_tp
d1 = 0.15; y1 = run("rev_s", sets_d(d1), os.path.join(WD, "lo0"))[0]
hist = [(d1, y1)]
d = d1
for it in range(8):
    if abs(y1 - px) < 0.05: break
    slope = (y1 - y0) / (d1 - d0) if d1 != d0 else -1
    d = d1 + (px - y1) / slope
    d = max(-0.2, min(d, A_MAX))
    y = run(f"rev{it}", sets_d(d), os.path.join(WD, "lo0"))[0]
    d0, y0, d1, y1 = d1, y1, d, y
    hist.append((d, y))
ok_a = abs(hist[-1][1] - px) < 0.5
dfin = hist[-1][0]
solved_a = {k: min(A_MAX, base[k] + dfin) for k in a_keys}
auto = {"delta": dfin, "solved_all": solved_a, "tp_at_solved": hist[-1][1], "converged": ok_a, "history": hist,
        "tp_range": [min(y for _, y in hist + [(0, base_tp)]), max(y for _, y in hist + [(0, base_tp)])]}
# 自動化單獨到不了現價時（成本隨被替代工時下降，自動化對利潤近乎中性），改解 Sens 中影響最大的營運參數（樣板做法）
CAND = os.environ.get("REV_CAND", "hg,rg,cs,c0_dr,k_ai,a26,n26,r26").split(",")
span = {}
for i, c in enumerate(cases):
    if c["key"] in CAND: span.setdefault(c["key"], []).append(res[i][0])
dom = max(span, key=lambda k: max(span[k]) - min(span[k]))
e = base[dom]
vals = sorted([(c["sets"][0][1], res[i][0]) for i, c in enumerate(cases) if c["key"] == dom] + [(e, base_tp)])
slope = (vals[-1][1] - vals[0][1]) / (vals[-1][0] - vals[0][0])
x = e + (px - base_tp) / slope
h2 = []
for it in range(8):
    tp, _, _ = run(f"revd{it}", [(dom, x)], os.path.join(WD, "lo0"))
    h2.append((x, tp))
    if abs(tp - px) < 0.05: break
    if len(h2) >= 2 and h2[-1][0] != h2[-2][0]:
        s2 = (h2[-1][1] - h2[-2][1]) / (h2[-1][0] - h2[-2][0])
    else:
        s2 = (tp - base_tp) / (x - e) if x != e else slope
    x = x + (px - tp) / s2
ok = abs(h2[-1][1] - px) < 0.5
In0 = openpyxl.load_workbook(RAW)["In"]
label = In0.cell(IR[dom], 2).value
rng = [v for v in (In0.cell(IR[dom], 4).value, In0.cell(IR[dom], 6).value) if v is not None]
outside = "" if (not rng or min(rng) <= h2[-1][0] <= max(rng)) else f"；解落在敏感度區間 {min(rng):g}～{max(rng):g} 之外（區間內無解）"
a_txt = (f"只動 FY2032 自動化工時占比（a32_A/B/C 同加 δ，上限 {A_MAX:g}）：δ 由 −0.2 到 +{A_MAX:g}，加權目標價只在 {auto['tp_range'][0]:.0f}～{auto['tp_range'][1]:.0f} 歐元之間，"
         f"{'可' if ok_a else '到不了'}現價 {px:.2f}——本模型中被替代的工時連同交付成本一起消失（cs），自動化加快仍會拖低利潤，但三情境區間內的影響小於 cs。")
json.dump({"key": dom, "label": f"{dom}：{label}", "base": e, "solved": h2[-1][0], "tp_at_solved": h2[-1][1], "px": px, "converged": ok,
           "note": f"整本重算割線法：將 {dom} 由基準 {e:g} 改為 {h2[-1][0]:.4g}，加權目標價 {h2[-1][1]:.2f} 對現價 {px:.2f}（{'收斂' if ok else '未收斂，值僅供參考'}）{outside}；其他輸入維持基準；{dom} 為 Sens 頁營運參數中影響最大者。",
           "auto_note": a_txt, "auto": auto, "history": h2}, open(REVOUT, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
shutil.rmtree(WD, ignore_errors=True)
print("cases", len(cases), "base", base_tp, "auto", auto["tp_range"], "dominant", dom, h2[-1])
