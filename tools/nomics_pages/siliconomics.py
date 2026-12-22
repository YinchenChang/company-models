"""Siliconomics 閱讀頁：每年出多少顆晶片、各環節市場多大、哪裡是瓶頸。
資料：company-models siliconomics/data/siliconomics_snapshot_v0.24.json 與 baseline_status.json（模型計算後匯出）。"""
import os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # repo 根目錄
import json, re, sys
from lib import *

P = "Siliconomics"
B = os.path.join(ROOT, "siliconomics/data/")
D = json.load(open(B + "siliconomics_snapshot_v0.24.json"))
ST = json.load(open(B + "baseline_status.json"))
N = D["names"]
ROWS = {r["id"]: r for r in D["rows"] if "id" in r}
VER = D["source"]["version"]
SN = f"Siliconomics {VER} 快照"
Y4 = [2026, 2027, 2028, 2029]


def V(fig, label, name, i=None, scale=1):
    v = N[name]
    if i is not None:
        v = v[i]
    if v is None:
        return None
    return reg(P, fig, label, v * scale, name + (f"［第{i + 1}格］" if i is not None else "") + (f" ×{scale:g}" if scale != 1 else ""))


def V4(fig, label, name):
    """四格序列＝2026–2029。"""
    assert len(N[name]) == 4, name
    return [V(fig, f"{label} {y}", name, i) for i, y in enumerate(Y4)]


def V5(fig, label, name, years=(2025, 2026, 2027, 2028, 2029)):
    assert len(N[name]) == 5, name
    return [V(fig, f"{label} {y}", name, i) for i, y in enumerate(years)]


cards = []

# ---------- 圖1 加速器顆數（平台別）
PLAT = [("bw", "NVIDIA Blackwell"), ("rb", "NVIDIA Rubin"), ("ru", "NVIDIA Rubin Ultra"), ("hp", "NVIDIA Hopper"), ("amd", "AMD"), ("tpu", "Google TPU"), ("trn", "AWS Trainium"), ("oth", "其他 ASIC")]
raw = {k: V5("圖1", f"{lab} 顆數（原始，百萬）", f"SIF_UnitsPlat_{k}")[1:] for k, lab in PLAT}
tot_raw = V5("圖1", "顆數合計（原始）", "SIF_UnitsPlat_Total")[1:]
tot_base = V5("圖1", "顆數合計（基準）", "SIF_UnitsPlat_Total_Base")[1:]
coef = [b / r for b, r in zip(tot_base, tot_raw)]
base = {k: [x * c for x, c in zip(raw[k], coef)] for k in raw}
grp = {"NVIDIA": [sum(base[k][i] for k in ("bw", "rb", "ru", "hp")) for i in range(4)], "AMD": base["amd"], "Google TPU": base["tpu"], "AWS Trainium": base["trn"], "其他 ASIC": base["oth"]}
for g, arr in grp.items():
    for y, v in zip(Y4, arr):
        reg(P, "圖1", f"{g} 基準顆數（百萬）{y}", v, "平台原始顆數 ×（SIF_UnitsPlat_Total_Base ÷ SIF_UnitsPlat_Total）")
nvsh = [grp["NVIDIA"][i] / tot_base[i] for i in range(4)]
for y, v in zip(Y4, nvsh):
    reg(P, "圖1", f"NVIDIA 顆數占比 {y}", v, "NVIDIA 基準顆數 ÷ SIF_UnitsPlat_Total_Base")
cards.append(card("c1", "圖 1｜晶片數量與份額", "每年出貨多少顆 AI 加速器？NVIDIA 還占多少？",
    f"基準出貨量 2026 年 <b>{fmt(tot_base[0], 1)} 百萬顆</b>、2027 年 {fmt(tot_base[1], 1)} 百萬顆，2028–2029 年回落到約 {fmt(tot_base[2], 0)} 百萬顆。以顆數計，NVIDIA 占比從 2026 年的 <b>{pct(nvsh[0])}</b> 降到 2027 年的 <b>{pct(nvsh[1])}</b>：自研晶片（TPU、Trainium、其他 ASIC）顆數成長比 NVIDIA 快。注意這是顆數，NVIDIA 單顆價值高得多，金額占比仍遠高於此。",
    bar_chart([str(y) for y in Y4], [{"name": g, "y": arr} for g, arr in grp.items()], "百萬顆／年", stacked=True, split=1),
    "顆數＝封裝數。2026–2027 年取各平台的估計值（2027 年 NVIDIA 顆數是本層自建估計，區間很寬，所以占比的降幅不確定性大）；2028–2029 年各平台原始顆數等比例縮放到本層基準總量（基準 GW 跟著上游 Wattonomics 的路徑走：2028 年基準 GW 仍比 2027 年多 " + pct(reg(P, "圖1", "基準部署GW 2028÷2027−1", N["SIF_DeployGW_Base"][2] / N["SIF_DeployGW_Base"][1] - 1, "SIF_DeployGW_Base［第3格÷第2格−1］")) + "，但每顆晶片對應的 GW 上升得更多，所以顆數低於 2027 年。Wattonomics 的 2029、2030 年新增 GW 含一項「政治與融資折減」的模型假設，本層 2028、2029 年的基準跟著它下修）。平台之間的比例在 2028 年以後是假設。",
    f"{SN}：SIF_UnitsPlat_&lt;平台&gt;、SIF_UnitsPlat_Total、SIF_UnitsPlat_Total_Base（五格＝2025–2029，2025 空白）。平台別基準顆數為本頁換算（Derived）。"))

# ---------- 圖1b 加速器金額（平台別）：與圖1 的顆數占比對照
n1 = lambda k, lab: reg(P, "圖1b", lab, N[k], k)
it_gb, it_vr, it_ru, it_hp = n1("SIF_it_GB", "每顆 IT 資本支出 GB（千美元）"), n1("SIF_it_VR", "每顆 IT 資本支出 VR（千美元）"), n1("SIF_it_RU", "每顆 IT 資本支出 RU（千美元）"), n1("SIF_it_HP", "每顆 IT 資本支出 Hopper（千美元）")
ppr_rb = n1("SIF_ppr_rb", "Rubin 每封裝 NVIDIA 營收（千美元）")
PRICE = {"bw": it_gb * n1("SIF_nvr_GB300", "NVIDIA 營收 ÷ IT 資本支出（GB300）"), "rb": ppr_rb, "ru": ppr_rb * it_ru / it_vr, "hp": it_hp * n1("SIF_nvr_H100", "NVIDIA 營收 ÷ IT 資本支出（Hopper）"),
         "amd": n1("SIF_pa_amd", "AMD 每顆金額（千美元）"), "tpu": n1("SIF_pa_tpu", "TPU 每顆金額（千美元）"), "trn": n1("SIF_pa_trn", "Trainium 每顆金額（千美元）"), "oth": n1("SIF_pa_oth", "其他 ASIC 每顆金額（千美元）")}
for k, lab in PLAT:
    reg(P, "圖1b", f"{lab} 每顆金額（千美元）", PRICE[k], "見圖 1b 說明的每顆金額算式")
val = {k: [u * PRICE[k] for u in base[k]] for k in base}      # 百萬顆 × 千美元＝十億美元
vtot = [sum(val[k][i] for k in val) for i in range(4)]
chipmk = V4("圖1b", "GPU／ASIC 晶片金額（十億美元）", "SIF_GpuAsicMkt_Base")
for a, b in zip(vtot, chipmk):
    assert abs(a / b - 1) < 0.005, (a, b)                      # 本頁重算的合計必須等於模型的晶片金額
vgrp = {"NVIDIA": [sum(val[k][i] for k in ("bw", "rb", "ru", "hp")) for i in range(4)], "AMD": val["amd"], "Google TPU": val["tpu"], "AWS Trainium": val["trn"], "其他 ASIC": val["oth"]}
for g_, arr in vgrp.items():
    for y, v in zip(Y4, arr):
        reg(P, "圖1b", f"{g_} 晶片金額（十億美元）{y}", v, "平台基準顆數 × 每顆金額，同廠商加總")
nvvs = [vgrp["NVIDIA"][i] / vtot[i] for i in range(4)]
for y, v in zip(Y4, nvvs):
    reg(P, "圖1b", f"NVIDIA 金額占比 {y}", v, "NVIDIA 晶片金額 ÷ SIF_GpuAsicMkt_Base")
asic_u = [(grp["Google TPU"][i] + grp["AWS Trainium"][i] + grp["其他 ASIC"][i]) / tot_base[i] for i in range(4)]
asic_v = [(vgrp["Google TPU"][i] + vgrp["AWS Trainium"][i] + vgrp["其他 ASIC"][i]) / vtot[i] for i in range(4)]
for y, a, b in zip(Y4, asic_u, asic_v):
    reg(P, "圖1b", f"自研晶片顆數占比 {y}", a, "（TPU＋Trainium＋其他 ASIC）基準顆數 ÷ 合計"); reg(P, "圖1b", f"自研晶片金額占比 {y}", b, "（TPU＋Trainium＋其他 ASIC）金額 ÷ 合計")
cmp_rows = []
for g_ in grp:
    cmp_rows.append([g_] + [f"{pct(grp[g_][i] / tot_base[i])}／{pct(vgrp[g_][i] / vtot[i])}" for i in range(4)])
nv_px = [vgrp["NVIDIA"][i] / grp["NVIDIA"][i] for i in range(4)]
as_px = [(vgrp["Google TPU"][i] + vgrp["AWS Trainium"][i] + vgrp["其他 ASIC"][i]) / (grp["Google TPU"][i] + grp["AWS Trainium"][i] + grp["其他 ASIC"][i]) for i in range(4)]
for y, a, b in zip(Y4, nv_px, as_px):
    reg(P, "圖1b", f"NVIDIA 平均每顆金額（千美元）{y}", a, "NVIDIA 晶片金額 ÷ NVIDIA 基準顆數"); reg(P, "圖1b", f"自研晶片平均每顆金額（千美元）{y}", b, "自研晶片金額 ÷ 自研晶片基準顆數")
def _nvshare(sfx):
    alt = sum(base[k][1] * N[f"SIF_pa_{k}{sfx}"] for k in ("amd", "tpu", "trn", "oth"))
    return vgrp["NVIDIA"][1] / (vgrp["NVIDIA"][1] + alt)
_cnv = V4("圖1b", "NVIDIA 整櫃 Grace／Vera 金額（十億美元）", "SIF_CpuMktNV_Base")
nvvs_x = [reg(P, "圖1b", f"NVIDIA 金額占比（扣除整櫃 CPU）{y}", (vgrp["NVIDIA"][i] - _cnv[i]) / (vtot[i] - _cnv[i]), "（NVIDIA 晶片金額 − SIF_CpuMktNV_Base）÷（SIF_GpuAsicMkt_Base − SIF_CpuMktNV_Base）") for i, y in enumerate(Y4)]
_cshr = [reg(P, "圖1b", f"整櫃 CPU 占 NVIDIA 金額 {y}", _cnv[i] / vgrp["NVIDIA"][i], "SIF_CpuMktNV_Base ÷ NVIDIA 晶片金額") for i, y in enumerate(Y4)]
assert all(0 < a - b < 0.01 for a, b in zip(nvvs, nvvs_x)), (nvvs, nvvs_x)   # 扣除 CPU 後占比只小幅下降；不成立要改下面的說明
nv_lo, nv_hi = reg(P, "圖1b", "NVIDIA 金額占比 2027（其他廠商每顆金額全取高值）", _nvshare("_hi"), "NVIDIA 金額 ÷（NVIDIA 金額＋其他四類基準顆數 × SIF_pa_*_hi）"), reg(P, "圖1b", "NVIDIA 金額占比 2027（其他廠商每顆金額全取低值）", _nvshare("_lo"), "同上，取 SIF_pa_*_lo")
cards.append(card("c1b", "圖 1b｜晶片金額與份額", "換成金額來看，NVIDIA 還占多少？",
    f"以金額計，NVIDIA 占 GPU／ASIC 晶片市場 2026 年 <b>{pct(nvvs[0])}</b>、2027 年 <b>{pct(nvvs[1])}</b>、2029 年 {pct(nvvs[3])}；同期顆數占比是 {pct(nvsh[0])}、{pct(nvsh[1])}、{pct(nvsh[3])}。<b>顆數上 NVIDIA 只占 {pct(min(nvsh))}–{pct(max(nvsh))}，金額上仍占 {pct(min(nvvs))}–{pct(max(nvvs))}</b>，因為 NVIDIA 平均每顆約 ${fmt(nv_px[1], 0)}K（2027 年），自研晶片平均約 ${fmt(as_px[1], 0)}K，2027 年差約 {fmt(nv_px[1] / as_px[1], 0)} 倍（2026 年約 {fmt(nv_px[0] / as_px[0], 0)} 倍）。自研晶片 2027 年顆數占 {pct(asic_u[1])}，金額只占 {pct(asic_v[1])}。2028 年占比回升到 {pct(nvvs[2])} 不是證據、是假設的結果：模型假設 Rubin Ultra 從 {fmt(base['ru'][1], 1)} 增到 {fmt(base['ru'][2], 1)} 百萬顆（每顆約 ${fmt(PRICE['ru'], 0)}K，單這一項多出約 ${fmt(val['ru'][2] - val['ru'][1], 0)}B），而自研晶片的單價四年固定不變；有證據支撐的是 2026 到 2027 年的下滑。要注意兩點：(1) 自研晶片的每顆金額全是假設值（沒有公開售價）；把其他廠商的每顆金額全取高值或低值，2027 年 NVIDIA 金額占比會落在 {pct(nv_lo)}–{pct(nv_hi)}。(2) 兩邊口徑不對等：NVIDIA 的金額含機櫃中歸它的系統與網通內容，自研晶片只算晶片本身，所以 NVIDIA 的占比偏高估。其中 NVIDIA 整櫃內的 Grace／Vera CPU（2026 年約 ${fmt(_cnv[0], 0)}B、2027 年 ${fmt(_cnv[1], 0)}B，見圖 2 的 CPU 環節）扣掉以後，NVIDIA 金額占比 2026 年 {pct(nvvs_x[0])}、2027 年 {pct(nvvs_x[1])}，只低不到 1 個百分點：CPU 占 NVIDIA 金額很小（2026 年 {pct(_cshr[0])}、2027 年 {pct(_cshr[1])}）。",
    bar_chart([str(y) for y in Y4], [{"name": g_, "y": arr} for g_, arr in vgrp.items()], "十億美元／年", stacked=True, split=1)
    + '<p class="how" style="margin:10px 0 4px"><b>顆數占比／金額占比對照</b></p>' + table(["廠商", "2026", "2027", "2028", "2029"], cmp_rows),
    f"金額＝各平台基準顆數 × 每顆金額，合計等於模型的 GPU／ASIC 晶片金額（本頁重算後核對一致）。每顆金額（千美元）：Blackwell {fmt(PRICE['bw'], 0)}（每顆 IT 資本支出 × NVIDIA 營收占比）、Rubin {fmt(PRICE['rb'], 0)}（每封裝 NVIDIA 資料中心營收，含整機櫃中歸 NVIDIA 的內容，不只是晶片本身）、Rubin Ultra {fmt(PRICE['ru'], 0)}（Rubin 依每顆 IT 資本支出比例放大，假設）、Hopper {fmt(PRICE['hp'], 0)}；AMD {fmt(PRICE['amd'], 0)}（區間 {fmt(N['SIF_pa_amd_lo'], 0)}–{fmt(N['SIF_pa_amd_hi'], 0)}，依券商與報導估計）、TPU {fmt(PRICE['tpu'], 0)}（{fmt(N['SIF_pa_tpu_lo'], 0)}–{fmt(N['SIF_pa_tpu_hi'], 0)}，假設）、Trainium {fmt(PRICE['trn'], 0)}（{fmt(N['SIF_pa_trn_lo'], 0)}–{fmt(N['SIF_pa_trn_hi'], 0)}，假設）、其他 ASIC {fmt(PRICE['oth'], 0)}（{fmt(N['SIF_pa_oth_lo'], 0)}–{fmt(N['SIF_pa_oth_hi'], 0)}，假設）。NVIDIA 各世代的每顆金額是模型推導值（Hopper 以 GB300 類比），不是公開售價；Rubin 的區間是 {fmt(N['SIF_ppr_rb_lo'], 0)}–{fmt(N['SIF_ppr_rb_hi'], 0)}。每顆金額各年固定不變。2026 年也是估計值，不是實績。兩邊口徑不完全對等：NVIDIA 是含系統內容的認列營收，自研晶片是晶片本身的金額，所以 NVIDIA 的金額占比偏高估。2028 年以後的平台比例是假設。",
    f"{SN}：SIF_GpuAsicMkt_Base、SIF_UnitsPlat_*、SIF_it_GB／VR／RU／HP、SIF_nvr_GB300、SIF_nvr_H100、SIF_ppr_rb、SIF_pa_amd／tpu／trn／oth。算式依 Siliconomics 計算程式的 GPU／ASIC 晶片金額定義。"))

# ---------- 圖2 各環節市場 2029 ÷ 2026
SEG = [("GPU／ASIC 晶片", "SIF_GpuAsicMktExCpu_Base"), ("AI 伺服器 CPU", "SIF_CpuMkt_Base"), ("AI 伺服器組裝", "SIF_AsmMkt_Base"), ("AI 電源", "SIF_PwrMkt_Base"), ("液冷", "SIF_LiqMkt_Base"), ("AI 高速 PCB", "SIF_PCBMkt_Base"), ("AI 銅箔基板 CCL", "SIF_CCLMkt_Base")]
mk = {lab: V4("圖2", f"{lab} 市場（十億美元）", nm) for lab, nm in SEG}
hbm_mkt = V5("圖2", "HBM 市場（十億美元）", "SIF_HBM_Mkt_Base")
mk["HBM"] = hbm_mkt[1:]
gw = V4("圖2", "基準部署GW", "SIF_DeployGW_Base")
mk["（對照）部署 GW"] = gw
mult = sorted(((lab, arr[3] / arr[0]) for lab, arr in mk.items()), key=lambda x: -x[1])
for lab, v in mult:
    reg(P, "圖2", f"{lab} 2029÷2026", v, "該序列的 2029 年值 ÷ 2026 年值（四格序列為第 4 ÷ 第 1 格；五格序列為第 5 ÷ 第 2 格）")
gwm = gw[3] / gw[0]
fast = [l for l, v in mult if v > gwm * 1.3 and "對照" not in l]
mid = [l for l, v in mult if gwm * 1.1 < v <= gwm * 1.3 and "對照" not in l]
near = [l for l, v in mult if v <= gwm * 1.1 and "對照" not in l]
MD = dict(mult)
assert set(mid) == {"GPU／ASIC 晶片", "AI 伺服器 CPU"} and near == ["AI 伺服器組裝"], (mid, near)   # 換資料後分組改變就要改說明
cpu_u = V4("圖2", "AI 相關 CPU 顆數（百萬）", "SIF_CpuUnits_Base")
cpu_r = V4("圖2", "每顆加速器配的 CPU", "SIF_CpuPerAccel_Base")
cpu_x = V4("圖2", "AI 叢集另配的 CPU 金額（十億美元）", "SIF_CpuMktX_Base")
_ux = N["SIF_CpuUnitsX_Base"]
_c29 = lambda s: reg(P, "圖2", f"AI 伺服器 CPU 2029÷2026（cpx_29 取{'低' if s == '_lo' else '高'}值）", (mk["AI 伺服器 CPU"][3] - cpu_x[3] + _ux[3] / N["SIF_cpx_29"] * N["SIF_cpx_29" + s] * N["SIF_cpp_x"]) / mk["AI 伺服器 CPU"][0],
    "（SIF_CpuMkt_Base 2029 − SIF_CpuMktX_Base 2029 ＋ 另配顆數 ÷ cpx_29 × cpx_29 低／高 × cpp_x）÷ SIF_CpuMkt_Base 2026")
c29lo, c29hi = _c29("_lo"), _c29("_hi")
assert c29lo < gwm < c29hi
_x86r = N["SIF_scpu_rev_amd27"] + N["SIF_scpu_rev_intc27"]
rv3 = [reg(P, "圖2", "AMD＋Intel＋NVIDIA 伺服器 CPU 營收 2027（低：NVIDIA 用本庫上限）", _x86r + N["SIF_CpuMktNV_Base"][1] + N["SIF_CpuMktX_Base"][1], "SIF_scpu_rev_amd27 ＋ SIF_scpu_rev_intc27 ＋ SIF_CpuMktNV_Base 2027 ＋ SIF_CpuMktX_Base 2027（另配全算 Vera）"),
       reg(P, "圖2", "AMD＋Intel＋NVIDIA 伺服器 CPU 營收 2027（高：NVIDIA 用公司說法）", _x86r + 2 * N["SIF_scpu_rev_nv27"], "SIF_scpu_rev_amd27 ＋ SIF_scpu_rev_intc27 ＋ 2 × SIF_scpu_rev_nv27（FY2028 至少倍增）")]
dg_tot27 = reg(P, "圖2", "DIGITIMES 2027 全部伺服器 CPU（百萬顆）", N["SIF_scpu_tot_27b"], "SIF_scpu_tot_27b")
assert 0.75 <= 1 - cpu_u[1] / dg_tot27 < 0.85, cpu_u[1] / dg_tot27   # 「約八成不在本環節」
cards.append(card("c2", "圖 2｜哪個環節長得最快", "2026 到 2029 年，各硬體環節的市場各放大幾倍？",
    f"同期部署 GW 放大 {fmt(gwm, 2)} 倍。成長明顯快過 GW 的是 <b>{'、'.join(fast)}</b>：這些環節除了跟著 GW 走，每 GW 的內容價值也在上升。組裝接近 GW，是量的故事。GPU／ASIC 晶片（{fmt(MD['GPU／ASIC 晶片'], 2)} 倍）與 <b>AI 伺服器 CPU（{fmt(MD['AI 伺服器 CPU'], 2)} 倍）</b>略快於 GW。CPU 環節 2026 年約 ${fmt(mk['AI 伺服器 CPU'][0], 0)}B、2027 年 ${fmt(mk['AI 伺服器 CPU'][1], 0)}B、2029 年 ${fmt(mk['AI 伺服器 CPU'][3], 0)}B，約是晶片金額的 {pct(mk['AI 伺服器 CPU'][1] / mk['GPU／ASIC 晶片'][1], 0)}（2027 年）。它比 GW 長得快，是因為模型假設每顆加速器配的 CPU 從 {fmt(cpu_r[0], 2)} 顆升到 {fmt(cpu_r[3], 2)} 顆，增加的部分是 AI 叢集另配的 CPU（Agent 編排、沙箱、獨立 CPU 機櫃；2026 年依分析師估計、2027 年對齊 DIGITIMES、2028 年以後是假設）。這項取低值時 2029 年只有 {fmt(c29lo, 2)} 倍、低於 GW，取高值是 {fmt(c29hi, 2)} 倍。<b>全部伺服器 CPU 以顆數計約八成不在本環節；其中多少來自 Agent 需求，沒有資料</b>：DIGITIMES（10 月版）估 2027 年全部伺服器 CPU {fmt(dg_tot27, 1)} 百萬顆，本環節計 {fmt(cpu_u[1], 1)} 百萬顆（對齊其 7 月版）；其餘是一般企業與雲端伺服器，Agent 用的獨立 CPU 機櫃有一部分也算在那裡（DIGITIMES 未拆分）。以金額看，本環節 2027 年 ${fmt(mk['AI 伺服器 CPU'][1], 0)}B，約是 AMD、Intel、NVIDIA 三家 2027 年伺服器 CPU 營收合計（約 ${fmt(rv3[0], 0)}–{fmt(rv3[1], 0)}B）的 {pct(mk['AI 伺服器 CPU'][1] / rv3[1], 0)}–{pct(mk['AI 伺服器 CPU'][1] / rv3[0], 0)}（只是規模對照，不是占比：本環節另含雲端業者自研的主機 CPU，不在三家營收內）。",
    hbar_chart(mult, "倍（2029 年 ÷ 2026 年）", colors=[GRAY if "對照" in l else C[0] for l, _ in mult], ref=(gwm, f"部署 GW {fmt(gwm, 2)} 倍")),
    "各環節市場＝基準部署 GW × 每 GW 內容金額（或顆數 × 每顆內容）。全部是本層基準值；每 GW 內容的逐年路徑見表 2。CPU 環節＝AI 相關 CPU 顆數 × 每顆金額：顆數＝各平台基準顆數 × 每顆加速器配的 CPU（NVIDIA 整櫃 0.5 顆、HGX 與 AMD 0.25 顆，依機櫃規格；自研 ASIC 0.25 顆，假設）＋AI 叢集另配的 CPU（2026 年依分析師估的約 130 萬顆 NVIDIA 獨立 Vera；2027 年使合計等於 DIGITIMES 的 AI 伺服器 CPU 984.5 萬顆——DIGITIMES 定義的是伺服器內主機 CPU，所以這是將就，差額也可能來自自研晶片主機配比偏低；2028、2029 年每顆加速器 0.25、0.30 顆，假設）；每顆金額 Grace 4、Vera 5、x86 與自研主機 4、另配 5 千美元（主機與另配為假設）。NVIDIA 整櫃的 Grace／Vera 原本算在 NVIDIA 的每顆金額裡，本圖的 GPU／ASIC 晶片已扣除整櫃 CPU。Rubin 每封裝金額取自 NVIDIA 資料中心營收，未確認是否已含獨立銷售的 Vera；若已含，另配 CPU 會有部分重複。一般企業伺服器 CPU 不算在本環節。",
    f"{SN}：SIF_GpuAsicMktExCpu_Base、SIF_CpuMkt_Base、SIF_CpuUnits_Base、SIF_CpuPerAccel_Base、SIF_CpuMktX_Base、SIF_CpuUnitsX_Base、SIF_cpx_29（低／高）、SIF_cpp_x、SIF_scpu_tot_27b、SIF_AsmMkt_Base、SIF_PwrMkt_Base、SIF_LiqMkt_Base、SIF_PCBMkt_Base、SIF_CCLMkt_Base（四格＝2026–2029）、SIF_HBM_Mkt_Base（五格＝2025–2029）、SIF_DeployGW_Base。"))

# ---------- 圖3 瓶頸鬆緊
cw = V4("圖3", "CoWoS 需求÷產能", "SIF_CoWoSUtil_Base")
hb = V4("圖3", "HBM 需求÷供給", "SIF_HBMUtil_Base")
_sh5, _su5 = N["SIF_HBM_ShipEB_Base"], N["SIF_HBM_SupplyEB"]   # 五格＝2025–2029
_hg = [reg(P, "圖3", f"HBM 基準出貨年增 {y}", _sh5[i] / _sh5[i - 1] - 1, f"SIF_HBM_ShipEB_Base［第{i + 1}格÷第{i}格−1］") for i, y in ((3, 2028), (4, 2029))]
_sg = [reg(P, "圖3", f"HBM 供給年增 {y}", _su5[i] / _su5[i - 1] - 1, f"SIF_HBM_SupplyEB［第{i + 1}格÷第{i}格−1］") for i, y in ((3, 2028), (4, 2029))]
cards.append(card("c3", "圖 3｜瓶頸鬆緊（主指標）", "先進封裝與 HBM 還缺不缺？",
    f"以基準需求計，CoWoS 的需求占產能從 2026 年 <b>{pct(cw[0])}</b> 降到 2028 年 {pct(cw[2])}；HBM 從 2026 年的 <b>{pct(hb[0])}</b>（模型把 2026 年供給設成等於需求，所以是 100%）降到 2028 年 {pct(hb[2])}。<b>兩個最受關注的瓶頸，依模型在 2027 年後都轉鬆</b>：基準顆數 2028、2029 年低於 2027 年，需求成長放慢（HBM 基準出貨 2028 年增 {pct(_hg[0])}、2029 年增 {pct(_hg[1])}），供給擴產更快（同兩年增 {pct(_sg[0])}、{pct(_sg[1])}）。這個結論高度依賴基準採用了較低的出貨量：若改用本層未縮放的原始顆數（2028 年占最大量的 NVIDIA 各平台沒有外部顆數預測，是本層自己的假設），HBM 需求 2028 年是 {fmt(N['SIF_HBM_DemandGrossEB'][3], 1)} EB，高於供給 {fmt(N['SIF_HBM_SupplyEB'][3], 1)} EB，仍然吃緊（見圖 5 的對帳）。",
    line_chart([str(y) for y in Y4], [{"name": "CoWoS 需求 ÷ 產能", "y": [x * 100 for x in cw], "label_pts": [0, 1, 2, 3]}, {"name": "HBM 需求 ÷ 供給", "y": [x * 100 for x in hb], "label_pts": [0, 1, 2, 3]}], "%", ref=(100, "100%＝供給剛好用完"), ymin=0, split=1),
    "比值＝本層基準加速器顆數所需的 CoWoS 晶圓（或 HBM 位元）÷ 當年產能（或供給）。高於 100% 代表供給不足、是硬瓶頸；低於 100% 代表有餘裕、議價力轉弱。供給上限是本層自己由擴產計畫推得，只作檢查用。",
    f"{SN}：SIF_CoWoSUtil_Base、SIF_HBMUtil_Base（四格＝2026–2029）。"))

# ---------- 圖4 HBM 供需
sup = V5("圖4", "HBM 供給 EB", "SIF_HBM_SupplyEB")
ship = V5("圖4", "HBM 基準出貨 EB", "SIF_HBM_ShipEB_Base")
price = V5("圖4", "HBM 價格 $/GB", "SIF_HBM_Price_Base")
cards.append(card("c4", "圖 4｜HBM 供需與價格", "HBM 的供給與出貨各是多少？價格往哪走？",
    f"HBM 出貨從 2025 年 {fmt(ship[0], 1)} EB 增加到 2027 年 <b>{fmt(ship[2], 1)} EB</b>、2029 年 {fmt(ship[4], 1)} EB；同期供給能力到 2029 年達 {fmt(sup[4], 1)} EB，比出貨多出 {fmt(sup[4] - ship[4], 1)} EB。模型的每 GB 價格在 2027 年跳到 <b>${fmt(price[2], 1)}</b> 後回落到 ${fmt(price[3], 1)}，HBM 市場金額 2027 年 ${fmt(hbm_mkt[2], 0)}B 是 2026 年的 {fmt(hbm_mkt[2] / hbm_mkt[1], 1)} 倍。<b>價格在 2027 年見高點；之後出貨量仍增加，要看供給過剩會不會繼續壓價。</b>",
    line_chart(["2025", "2026", "2027", "2028", "2029"], [{"name": "供給能力", "y": sup, "dash": True}, {"name": "基準出貨", "y": ship, "label_pts": [0, 2, 4]}], "EB（10¹⁸ 位元組）／年", split=2),
    f"出貨＝基準加速器顆數 × 每顆 HBM 容量 × {N['SIF_hbm_gross']}（毛需求係數，假設值）；供給：2026 年因三家記憶體廠都稱售罄，模型直接設成等於當年需求，2027 年起用成長率推算。1 EB＝10 億 GB。價格與市場金額見表 4。",
    f"{SN}：SIF_HBM_SupplyEB、SIF_HBM_ShipEB_Base、SIF_HBM_Price_Base、SIF_HBM_Mkt_Base（五格＝2025–2029）。"))

# ---------- 圖5 兩層對帳
sil = [reg(P, "圖5", f"Siliconomics 基準新增GW {y}", ST["years"][str(y)]["sil_base"], f"baseline_status.json years.{y}.sil_base") for y in Y4]
conv = [reg(P, "圖5", f"Wattonomics 換算值 {y}", ST["years"][str(y)]["converted"], f"baseline_status.json years.{y}.converted") for y in Y4]
diff = [s / c - 1 for s, c in zip(sil, conv)]
for y, v in zip(Y4, diff):
    reg(P, "圖5", f"兩層差距 {y}", v, "sil_base ÷ converted − 1")
raw = [reg(P, "圖5", f"由晶片出貨直接推得的新增GW {y}", ST["years"][str(y)]["supply_side"], f"baseline_status.json years.{y}.supply_side") for y in Y4]
rawd = [r / c - 1 for r, c in zip(raw, conv)]
for y, v in zip(Y4, rawd):
    reg(P, "圖5", f"晶片直接推得對換算值差距 {y}", v, "supply_side ÷ converted − 1")
# 換算值（years.<年>.converted）是 Siliconomics 建置當時依某一版 Wattonomics 算出、存在 Siliconomics 活頁簿裡的值；
# 狀態檔的 wattonomics_version 只是「現行 Wattonomics 版本」。兩者不同時（Wattonomics 先升版、Siliconomics 還沒跟進）頁上要說清楚。
WAT_CONV_VER = "v0.4.1"   # baseline_status.json 的換算值所取的 Wattonomics 版本；Siliconomics 跟進新版後改這裡
_wv = ST.get("wattonomics_version", "")
WAT_CONV_LABEL = WAT_CONV_VER if _wv == WAT_CONV_VER else f"{WAT_CONV_VER}；現行 Wattonomics 已是 {_wv}，新版的換算值要等 Siliconomics 跟進後才會更新"
cont = [y for y in Y4 if ST["years"][str(y)].get("pending_continuity") or ST["years"][str(y)].get("continuity")]
sev = {y: reg(P, "圖5", f"晶片層證據比例 {y}", ST["years"][str(y)]["siliconomics"]["evidence_share"]["base"], f"baseline_status.json years.{y}.siliconomics.evidence_share.base") for y in (2028, 2029)}
reg(P, "圖5", "由晶片出貨推得GW 2028÷2027−1", raw[2] / raw[1] - 1, "supply_side 2028 ÷ 2027 − 1")
_tags = {r["id"]: r.get("tag", "") for r in D["rows"] if r.get("id")}
assert all(_tags[k] == "Assumed" for k in ("u_bw_28", "u_rb_28", "u_ru_28", "u_trn_28")) and all(t == "Assumed" for k, t in _tags.items() if k.startswith("g29_")), "圖5：2028–2029 年顆數不再全是 Assumed，說明要改"
cards.append(card("c5", "圖 5｜上下兩層對不對得上", "從晶片出貨推的 GW，和從資料中心推的 GW 一樣嗎？",
    f"不一樣。直接從晶片出貨推，2028 年是 <b>{fmt(raw[2], 0)} GW</b>，比資料中心那一層的 {fmt(conv[2], 0)} GW 高 <b>{pct(rawd[2])}</b>（2026 年高 {pct(rawd[0])}、2027 年 {pct(rawd[1])}、2029 年 {pct(rawd[3])}）。（推論）意思是：<b>本層原始顆數推得的晶片出貨，比資料中心層的基準路徑多，而且越遠差越多</b>。但原始顆數的性質逐年不同：2026 年多數是券商與研調估計，2027 年 NVIDIA 是本層自建估計，2028 年占最大量的 NVIDIA 各平台沒有外部顆數預測、是本層自己的假設，2029 年各平台都是本層假設的成長率（晶片層有證據的比例 2028 年 {pct(sev[2028])}、2029 年 {pct(sev[2029])}）。所以 2028–2029 年的差距是兩組假設之間的差距，不是已觀察到的事實；由晶片出貨推得的 GW 2027→2028 年一年增加 {pct(raw[2] / raw[1] - 1)}，部分是因為 2027 年已改採較低的自建估計、2028 年的原始假設還沿用舊的出貨水準。另外，資料中心層換算值的 2028–2029 年已受 Wattonomics 對 2029、2030 年上線量的折減假設影響，2029 年有證據的比例只有約兩成（見表 5），差距有一部分來自該假設。因為還沒對上，晶片層目前對 {cont[0]}–{cont[-1]} 年採用折衷的基準（2028 年 {fmt(sil[2], 1)} GW、2029 年 {fmt(sil[3], 1)} GW，比資料中心層高 {pct(diff[2])}）。硬體個股模型讀的是這個基準；如果最後是資料中心那一層對，硬體個股的營收預期還要下修。",
    bar_chart([str(y) for y in Y4], [{"name": "由晶片出貨直接推得", "y": raw, "color": "#c9d3df"}, {"name": "晶片層現行基準", "y": sil, "color": C[0]}, {"name": "資料中心層換算", "y": conv, "color": C[1]}], "年新增 IT GW", split=1),
    f"三根柱子：(1) 由晶片出貨直接推得＝本層未縮放的原始加速器顆數與每顆功耗推得的年新增上線 GW（2028 年 NVIDIA 各平台與 Trainium 在輸入登錄標為 Assumed、來源寫明無外部顆數預測，其餘平台標為公司說法或混合標記；2029 年各平台都標為 Assumed）；(2) 晶片層現行基準＝2026–2027 年等於 (1)，{cont[0]}–{cont[-1]} 年因兩層還沒對上，改用「連續法」（前一年基準 × 資料中心層的成長率），所以這幾年與資料中心層的差距百分比固定相同，是算法的結果，不是獨立證據；(3) 資料中心層換算＝Wattonomics（{WAT_CONV_LABEL}）的年新增 GW 調整成與晶片層相同口徑後的值。差距一律是「晶片層 ÷ 資料中心層 − 1」。",
    "siliconomics/data/baseline_status.json：years.&lt;年&gt;.supply_side、sil_base、converted、label。"))

# ---------- 圖6 記憶體合約價指數
def price_index(prefix):
    ids = sorted((int(re.sub(r"\D", "", k.split("_")[1])), k) for k in ROWS if re.match(prefix + r"B?_\d+$", k))
    labs, idx, cur = [], [], 100.0
    for n_, k in ids:
        r = ROWS[k]
        q = re.search(r"(20\d\dQ\d)", r["label"]).group(1)
        cur *= 1 + reg(P, "圖6", r["label"], r["base"], f"快照 rows {k}.base")
        labs.append(q[2:]); idx.append(cur)
    return labs, idx
ql, dram = price_index("cq")
ql2, nand = price_index("nq")
_ya = lambda xs, yy: sum(x for q_, x in zip(ql, xs) if q_.startswith(yy)) / sum(1 for q_ in ql if q_.startswith(yy))   # 該年四季平均
assert ql == ql2
last_act = ql.index("26Q4")
cards.append(card("c6", "圖 6｜記憶體價格", "一般 DRAM 與 NAND 的合約價，漲到哪裡了？之後怎麼假設？",
    f"以 2025 年第一季＝100，一般 DRAM 合約價到 2026 年底累計漲到（2026 年第四季是預估值，尚未實現） <b>{fmt(dram[last_act], 0)}</b>（約 {fmt(dram[last_act] / 100, 1)} 倍），NAND 漲到 {fmt(nand[last_act], 0)}。2027 年以後是本層的假設路徑：DRAM 在 {ql[dram.index(max(dram))]} 見高點 {fmt(max(dram), 0)} 後回落，{(f"{ql[dram.index(min(dram[dram.index(max(dram)):]))]} 落到谷底 {fmt(min(dram[dram.index(max(dram)):]), 0)}（比高點低 {pct(1 - min(dram[dram.index(max(dram)):]) / max(dram))}），2029 年底回升到 {fmt(dram[-1], 0)}" if dram[-1] > min(dram[dram.index(max(dram)):]) else f"一路下跌到 2029 年底的 {fmt(dram[-1], 0)}（比高點低 {pct(1 - dram[-1] / max(dram))}；2028 年均比 2027 年均低 {pct(1 - _ya(dram, "28") / _ya(dram, "27"))}，仍比 2026 年均高 {pct(_ya(dram, "28") / _ya(dram, "26") - 1)}）")}；NAND 到 2029 年底為 {fmt(nand[-1], 0)}。<b>記憶體個股的獲利對這條假設路徑最敏感</b>，每季要拿實際合約價來對。",
    line_chart(ql, [{"name": "一般 DRAM", "y": dram, "label_pts": [last_act]}, {"name": "NAND", "y": nand, "label_pts": [last_act]}], "指數（2025Q1＝100）", split=last_act + 1),
    "把每季合約價季增率連乘成指數。2026 年第四季以前是研調機構公布的合約價變動（部分為實際值、部分為預估區間的中點）；2027 年起是本層基準假設。",
    f"{SN} rows：cq_1–cq_7、cqB_8–cqB_19（DRAM）；nq_1–nq_7、nqB_8–nqB_19（NAND）的 base 欄。"))

# ---------- 表1 平台別顆數
UG = {g["key"]: g for g in D["unit_groups"]}
rows = []
for k, lab in PLAT:
    rows.append([lab] + [fmt(base[k][i], 2) for i in range(4)] + [tag(UG[k]["tag"].split("／")[0])])
rows.append(["合計（基準）"] + [fmt(v, 2) for v in tot_base] + [""])
rows.append(["NVIDIA 顆數占比"] + [pct(v) for v in nvsh] + [""])
gbu = V5("表1", "每顆HBM GB", "SIF_HBM_GBperUnit")
rows.append(["平均每顆 HBM 容量（GB）"] + [fmt(v, 0) if v else "—" for v in gbu[1:]] + [""])
cards.append(card("t1", "表 1｜加速器顆數", "圖 1 的數字：各平台每年出貨幾百萬顆",
    f"數量最大的單一平台 2027 年是 {max(((base[k][1], lab) for k, lab in PLAT))[1]}（{fmt(max(base[k][1] for k, _ in PLAT), 1)} 百萬顆）。平均每顆搭載的 HBM 從 2026 年 {fmt(gbu[1], 0)} GB 增到 2028 年 {fmt(gbu[3], 0)} GB，這是 HBM 需求成長快過顆數的原因。來源多數是券商與研調估計，不是公司公布值。",
    table(["平台", "2026", "2027", "2028", "2029", "來源性質"], rows),
    "單位：百萬顆（封裝）。2028 年 NVIDIA 各平台沒有外部顆數預測、2029 年各平台都是假設成長率，原始值多數是本層假設，再等比例縮放到基準總量。來源性質取自模型的輸入登錄。",
    f"{SN}：SIF_UnitsPlat_*、SIF_UnitsPlat_Total_Base、SIF_HBM_GBperUnit、unit_groups。"))

# ---------- 表2 各環節市場規模與每 GW 內容
rows = []
for lab, arr in mk.items():
    rows.append([lab] + [fmt(v, 1) for v in arr] + [fmt(arr[3] / arr[0], 2) + " 倍"])
pg = [("每 GW IT 資本支出（十億美元）", "SIF_ITCapexPerGW", 1), ("每 GW AI 伺服器 CPU（百萬美元）", "SIF_CpuPerGW", 0), ("每 GW 伺服器組裝價值（十億美元）", "SIF_ODMValPerGW", 1), ("每 GW 高速 PCB（百萬美元）", "SIF_PCBperGW", 0), ("每 GW 液冷（百萬美元，已導入者）", "SIF_LiqPerGW", 0)]
for lab, nm, d_ in pg:
    arr = V4("表2", lab, nm)
    rows.append([lab] + [fmt(v, d_) for v in arr] + [fmt(arr[3] / arr[0], 2) + " 倍"])
liq = V4("表2", "液冷滲透率", "SIF_LiqPen_Base")
rows.append(["液冷滲透率"] + [pct(v) for v in liq] + ["—"])
rows.append(["每顆加速器配的 CPU（顆）"] + [fmt(v, 2) for v in cpu_r] + [fmt(cpu_r[3] / cpu_r[0], 2) + " 倍"])
cards.append(card("t2", "表 2｜各環節市場規模", "圖 2 的數字：各環節每年多少錢、每 GW 內容多少",
    f"2027 年最大的兩個環節是 AI 伺服器組裝 ${fmt(mk['AI 伺服器組裝'][1], 0)}B（營收含轉手的晶片金額）與 GPU／ASIC 晶片 <b>${fmt(mk['GPU／ASIC 晶片'][1], 0)}B</b>；電源、液冷、PCB 的金額小一到兩個數量級，但每 GW 內容在上升（高速 PCB 每 GW 從 {fmt(N['SIF_PCBperGW'][0], 0)} 增到 {fmt(N['SIF_PCBperGW'][3], 0)} 百萬美元，液冷滲透率從 {pct(liq[0])} 到 {pct(liq[3])}）。",
    table(["項目", "2026", "2027", "2028", "2029", "2029 ÷ 2026"], rows),
    "市場金額單位：十億美元／年（部署 GW 為 GW）。AI 伺服器組裝含晶片與 CPU 的轉手金額，所以與晶片、CPU 市場重疊，不能相加。GPU／ASIC 晶片已扣除 NVIDIA 整櫃 Grace／Vera（算在 AI 伺服器 CPU），兩者可以相加。",
    f"{SN}：同圖 2，另 SIF_ITCapexPerGW、SIF_CpuPerGW、SIF_CpuPerAccel_Base、SIF_ODMValPerGW、SIF_PCBperGW、SIF_LiqPerGW、SIF_LiqPen_Base。"))

# ---------- 表3 瓶頸
head = V4("表3", "供給上限留餘", "SIF_CapHead_Base")
abf = V4("表3", "ABF 供需缺口", "SIF_ABFGap_Base")
ccw = V4("表3", "只受CoWoS限制的可支撐GW", "SIF_CapGW_CoWoS_Base")
chb = V4("表3", "只受HBM限制的可支撐GW", "SIF_CapGW_HBM_Base")
hyb = V5("表3", "混合鍵合占HBM工序", "SIF_HBMHybrid_Base")
cpo = [V("表3", f"CPO 滲透率 {y}", f"SIF_cpo_Base_{y % 100}") for y in Y4]
cpo = [c if not isinstance(c, list) else c[1] for c in cpo]
rows = [["CoWoS 需求 ÷ 產能"] + [pct(v) for v in cw] + ["低於 100%＝有餘裕"],
        ["HBM 需求 ÷ 供給"] + [pct(v) for v in hb] + ["低於 100%＝有餘裕"],
        ["產能可支撐量相對基準需求的餘裕"] + [pct(v) for v in head] + ["越大越鬆"],
        ["ABF 載板供需缺口"] + [f'<span class="{"bad" if v > 0 else "good"}">{pct(v, 1)}</span>' for v in abf] + ["正＝缺貨，負＝過剩"],
        ["只受 CoWoS 限制時可支撐的部署 GW"] + [fmt(v, 0) for v in ccw] + [f"基準需求 {fmt(gw[0], 0)}→{fmt(gw[3], 0)} GW"],
        ["只受 HBM 限制時可支撐的部署 GW"] + [fmt(v, 0) for v in chb] + ["同上"],
        ["CPO（共同封裝光學）滲透率"] + [pct(v) for v in cpo] + ["技術轉換進度"],
        ["混合鍵合占 HBM 堆疊工序"] + [pct(v) for v in hyb[1:]] + ["技術轉換進度"]]
cards.append(card("t3", "表 3｜瓶頸與技術轉換", "各個可能卡關的環節，逐年是緊還是鬆？",
    f"2026 年真正卡住的是 HBM（{pct(hb[0])}）與 ABF 載板（缺 {pct(abf[0], 0)}）；到 2028 年 ABF 轉為過剩 {pct(-abf[2], 0)}，產能可支撐量比基準需求多 <b>{pct(head[2])}</b>。<b>模型的讀法是：2026 年是供給最緊的一年。</b>HBM 的 100% 與餘裕 0% 是模型把 2026 年供給設成等於需求的結果（因三家廠都稱售罄），不是算出來的。",
    table(["項目", "2026", "2027", "2028", "2029", "怎麼讀"], rows),
    "全部以本層基準需求計算。CPO 與混合鍵合是影響設備與光通訊個股的技術轉換假設，不是瓶頸。",
    f"{SN}：SIF_CoWoSUtil_Base、SIF_HBMUtil_Base、SIF_CapHead_Base、SIF_ABFGap_Base、SIF_CapGW_CoWoS_Base、SIF_CapGW_HBM_Base、SIF_cpo_Base_&lt;年&gt;、SIF_HBMHybrid_Base。"))

# ---------- 表4 HBM
ys5 = [2025, 2026, 2027, 2028, 2029]
rows = [[str(y), fmt(sup[i], 2), fmt(ship[i], 2), fmt(sup[i] - ship[i], 2), fmt(price[i], 1), fmt(hbm_mkt[i], 0)] for i, y in enumerate(ys5)]
cards.append(card("t4", "表 4｜HBM 逐年", "圖 4 的數字，加上價格與市場金額",
    f"HBM 市場金額＝出貨 × 價格：2026 年 ${fmt(hbm_mkt[1], 0)}B、2027 年 ${fmt(hbm_mkt[2], 0)}B、2029 年 ${fmt(hbm_mkt[4], 0)}B。2027 年的價格跳升是市場金額暴增的主因，這個價格假設要特別盯。",
    table(["年", "供給能力（EB）", "基準出貨（EB）", "供給多出（EB）", "價格（美元／GB）", "市場金額（十億美元）"], rows),
    "供給多出＝供給能力 − 基準出貨。價格為本層基準路徑。",
    f"{SN}：SIF_HBM_SupplyEB、SIF_HBM_ShipEB_Base、SIF_HBM_Price_Base、SIF_HBM_Mkt_Base。"))

# ---------- 表5 對帳狀態
rows = []
for i, y in enumerate(Y4):
    s = ST["years"][str(y)]
    we, se = s["wattonomics"]["evidence_share"], s["siliconomics"]["evidence_share"]
    for nm, e in (("W", we), ("S", se)):
        reg(P, "表5", f"{nm} 證據比例 {y}", e["base"], f"baseline_status.json years.{y}.{'wattonomics' if nm == 'W' else 'siliconomics'}.evidence_share.base")
    rows.append([str(y), fmt(sil[i], 1), fmt(conv[i], 1), pct(diff[i]), pct(we["base"]), pct(se["base"]), esc(reg(P, "表5", f"狀態 {y}", s["label"], f"baseline_status.json years.{y}.label").split("；")[0]), s.get("deadline") or s.get("c0_deadline") or "—"])
c0 = ST["c0_actuals"]["2025"]
reg(P, "表5", "2025 NVIDIA 對帳比值", c0["ratio"], "baseline_status.json c0_actuals.2025.ratio")
nh = len(ST["hardware_companies"])
import re as _re
_pt = ST["years"]["2026"]["c0_point"]; _n = _re.search(r"([\d.]+) vs 層級同期間 ([\d.]+)", _pt)
nv_act, nv_lay = float(_n.group(1)), float(_n.group(2))
nv26 = reg(P, "表5", "2026 NVIDIA 上半年實績 ÷ 層級同期間 − 1", nv_act / nv_lay - 1, "baseline_status.json years.2026.c0_point 文字中的兩個數字相除")
wlow = [y for y in Y4 if ST["years"][str(y)]["wattonomics"]["evidence_share"]["base"] < 0.5]
slow = [y for y in Y4 if ST["years"][str(y)]["siliconomics"]["evidence_share"]["base"] < 0.5]
cards.append(card("t5", "表 5｜對帳狀態", "圖 5 的數字，加上每一年的證據比例與狀態",
    f"有公司實績可對的有兩點。2025 年：資料中心層推得的 NVIDIA 營收是實績的 <b>{fmt(c0['ratio'], 2)} 倍</b>，檢查通過。2026 年：NVIDIA 上半年資料中心營收實績 ${fmt(nv_act, 0)}B，比模型同期間的 ${fmt(nv_lay, 0)}B 低 <b>{pct(-nv26)}</b>，<b>檢查沒過</b>，已裁定暫時維持現行、{ST['years']['2026']['c0_deadline']} 前（NVIDIA 年度財報後）重判。證據比例不到一半的年份：晶片層是 {'、'.join(map(str, slow))}，資料中心層是 {'、'.join(map(str, wlow))}。目前有 <b>{nh} 檔</b>硬體個股模型的產業量讀自晶片層基準，都受這個判定影響。",
    table(["年", "晶片層基準（GW）", "資料中心層換算（GW）", "差距", "資料中心層證據比例", "晶片層證據比例", "狀態", "重判期限"], rows),
    "證據比例＝該年數字中有公司公布、合約或站點支撐的部分。狀態由三層基準協調規則判定（證據比例門檻為一半）。2028–2029 年的晶片層基準是連續法的值，見圖 5 說明。",
    "siliconomics/data/baseline_status.json：years、c0_actuals、hardware_companies。"))

lead = [f"<b>量</b>：加速器基準出貨 2026 年 {fmt(tot_base[0], 0)} 百萬顆、2027 年 {fmt(tot_base[1], 0)} 百萬顆，之後回落到約 {fmt(tot_base[2], 0)} 百萬顆；NVIDIA 顆數占比 2026 年 {pct(nvsh[0])}、2027 年 {pct(nvsh[1])}、2029 年 {pct(nvsh[3])}（2028 年以後的平台比例是假設），自研晶片在搶量。",
        f"<b>瓶頸</b>：2026 年最緊（HBM 售罄、ABF 缺 {pct(abf[0], 0)}），依模型 2027 年後 CoWoS 與 HBM 都轉鬆。成長快過 GW 的環節是 {'、'.join(fast[:3])}。",
        f"<b>最該追蹤</b>：本層原始顆數推得的 GW 比資料中心層高 {pct(rawd[0])}（2026）到 {pct(rawd[3])}（2029；2028–2029 年的顆數多數是本層假設，不是外部預測），還沒對上；2026 年 NVIDIA 上半年實績也比模型低 {pct(-nv26)}。這決定 {nh} 檔硬體個股的營收預期是否偏高；另外每季對記憶體合約價。"]
tiles = [("2027 加速器出貨", fmt(tot_base[1], 1), "百萬顆", "基準"), ("NVIDIA 顆數占比 2027", pct(nvsh[1]), "", f"2026 年 {pct(nvsh[0])}"), ("HBM 需求÷供給 2027", pct(hb[1]), "", f"2026 年 {pct(hb[0])}"), ("兩層差距 2027", pct(diff[1]), "", "晶片層高於資料中心層")]
navs = [("c1", "圖1 顆數"), ("c1b", "圖1b 金額"), ("c2", "圖2 環節成長"), ("c3", "圖3 瓶頸"), ("c4", "圖4 HBM"), ("c5", "圖5 對帳"), ("c6", "圖6 記憶體價格"), ("t1", "表1 顆數"), ("t2", "表2 市場"), ("t3", "表3 瓶頸"), ("t4", "表4 HBM"), ("t5", "表5 對帳")]
foot = f"資料：Siliconomics {VER} 快照（{D['source']['file']}）與 baseline_status.json（產生日 {ST['generated']}）。圖 5 與表 5 的資料中心層數字出自 Wattonomics {WAT_CONV_LABEL}。本頁所有數字由程式自快照讀出或換算，未手寫。只呈現基準值。圖上灰底的「預估」區從 2027 年起；2026 年的值多數也是估計而不是全年實績。"
out = page("Siliconomics｜晶片與硬體供應鏈的量、價、瓶頸", "第 2 層：把全市場 GW 拆成晶片與零組件。這一層多加一張圖（記憶體價格）。讀法：先看圖，再看表；每張下方可展開看算法與來源。", lead, tiles, cards, foot, navs, meta_line(P, [("Siliconomics", D["source"]["file"])]))
open(sys.argv[1], "w").write(out)
write_ledger(sys.argv[2])
print("ok", len(LEDGER))
