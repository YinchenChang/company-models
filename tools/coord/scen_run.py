# 情境重算（2026-12-18）：同一個建檔程式建置兩次——現行（COORD_RUN＝1）與情境（另加 SIL_SCEN_RATIO＝"r27,r28,r29"），
# 重算後讀 Val 頁加權目標價、DCF、Comparable、上檔空間與五級評等。情境走三層協調 C4 的兩讀數掛鉤（siliconomics/reader.py）：
# 情境 B、C 於 CY2027 起產業量 × 比值（情境 ÷ 現行基準）；情境 A＝供給側讀數，不縮放；已實現與錨點期間不受影響。
# 只輸出 JSON 供報告使用，不改任何模型、不寫 coord_alt.json。
# 用法：python3 tools/coord/scen_run.py <資料夾> <r27,r28,r29> <輸出.json> [暫存資料夾]
#   NVIDIA 另走 nvidia/build_nvidia.py 的 NV_OVERRIDE="_coord=1"（同一掛鉤的 NVIDIA 專用寫法），本工具自動處理。
# 重算用 PATH 上的 soffice（建議 tools/textdb/bin 的替身：export PATH="$PWD/tools/textdb/bin:$PATH"）。
import glob, json, os, re, shutil, subprocess, sys
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import coord as CO  # noqa: E402

folder, ratio, out_path = sys.argv[1].rstrip("/"), sys.argv[2], sys.argv[3]
TMP = sys.argv[4] if len(sys.argv) > 4 else f"/tmp/work_scen/{folder}"
r = [float(x) for x in ratio.split(",")]
assert len(r) == 3
wf = open(os.path.join(ROOT, ".github", "workflows", "ai-semis-build.yml"), encoding="utf-8").read()
m = re.search(r'"' + re.escape(folder) + r'\|(python3 [^|"]+)\|', wf)
assert m, f"workflow targets 找不到 {folder}"
cmd = m.group(1).split()
shutil.rmtree(TMP, ignore_errors=True); os.makedirs(os.path.join(TMP, "raw")); os.makedirs(os.path.join(TMP, "rc"))
env0 = {k: v for k, v in os.environ.items() if k not in ("SIL_COORD_ALT", "SIL_SCEN_RATIO", "NV_OVERRIDE")}
env0["COORD_RUN"] = "1"; env0["PYTHONDONTWRITEBYTECODE"] = "1"
JOBS = (("base", {}), ("scen", {"SIL_SCEN_RATIO": ratio}))
if folder == "nvidia":   # NVIDIA 的兩讀數建置以 NV_OVERRIDE 啟動（nvidia/coord_alt.py 同法）
    JOBS = (("base", {"NV_OVERRIDE": "_noop=1"}), ("scen", {"SIL_SCEN_RATIO": ratio, "NV_OVERRIDE": "_coord=1"}))
for nm, extra in JOBS:
    subprocess.run(cmd + [os.path.join(TMP, "raw", f"{nm}.xlsx")], check=True, cwd=ROOT, env={**env0, **extra}, stdout=subprocess.DEVNULL)
subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", os.path.join(TMP, "rc")]
               + sorted(glob.glob(os.path.join(TMP, "raw", "*.xlsx"))), check=True, cwd=ROOT, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
ERR = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:502")


def nm_val(wb, name):
    d = wb.defined_names.get(name)
    if not d:
        return None
    s, c = next(iter(d.destinations))
    return wb[s][c.replace("$", "")].value


def read(nm):
    wb = openpyxl.load_workbook(os.path.join(TMP, "rc", f"{nm}.xlsx"), data_only=True)
    if folder == "nvidia":
        sys.path.insert(0, os.path.join(ROOT, "nvidia"))
        import coord_post as NCO  # noqa: E402
        L = NCO.locate(wb)
        out = {k: wb[s][c].value for k, (s, c) in L.items() if k in CO.KEYS}
        mul = {str(y): nm_val(wb, f"co_r_{y % 100}") for y in (2027, 2028, 2029)}
    else:
        V = CO.val_rows(wb["Val"])
        out = {k: wb["Val"].cell(V[k], 2).value for k in CO.KEYS}
        mul = {str(y): nm_val(wb, f"wta_{y % 100}") for y in (2027, 2028, 2029)}
    out["rec"] = CO.rec(out["up"])
    out["mult"] = mul
    out["errors"] = sum(1 for ws in wb if ws.title != "README" for row in ws.iter_rows() for x in row if isinstance(x.value, str) and x.value in ERR)
    return out


B, S = read("base"), read("scen")
assert B["errors"] == 0 and S["errors"] == 0, (B["errors"], S["errors"])
exp = dict(zip(("2027", "2028", "2029"), r))
NO_HOOK = ("kaori", "vis")   # 沒有 wta 列：kaori 在建檔程式內直接縮放產業量（三情境同乘）；vis 的模型不讀 AI 產業量（只讀匯率），情境不影響
if folder not in NO_HOOK:
    assert all(S["mult"][y] is not None and abs(S["mult"][y] - exp[y]) < 1e-12 for y in exp), (S["mult"], exp)   # 情境建置確實讀到情境比值
sys.path.insert(0, os.path.join(ROOT, "siliconomics"))
import reader as SIL  # noqa: E402
json.dump({"folder": folder, "snapshot": f"Siliconomics {SIL.VERSION}", "ratio": exp, "base": B, "scen": S},
          open(out_path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(f"{folder}: 現行 {B['tp']:.4g}（{B['up']:+.1%} {B['rec']}）→ 情境 {S['tp']:.4g}（{S['up']:+.1%} {S['rec']}）")
