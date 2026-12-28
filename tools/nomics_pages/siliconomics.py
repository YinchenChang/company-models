"""Siliconomics 閱讀頁：每蓋 1 GW 錢分給誰、哪個環節成長快、缺不缺、兩層需求對不對得上。
資料：company-models siliconomics/data/CURRENT_SNAPSHOT 所指快照與 baseline_status.json（模型計算後匯出）。"""
import os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # repo 根目錄
import json, re, sys
from lib import *

P = "Siliconomics"
B = os.path.join(ROOT, "siliconomics/data/")
D = json.load(open(B + open(B + "CURRENT_SNAPSHOT").read().split()[0]))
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



PLAT = [("bw", "NVIDIA Blackwell"), ("rb", "NVIDIA Rubin"), ("ru", "NVIDIA Rubin Ultra"), ("hp", "NVIDIA Hopper"), ("amd", "AMD"), ("tpu", "Google TPU"), ("trn", "AWS Trainium"), ("oth", "其他 ASIC")]
raw = {k: V5("圖3", f"{lab} 顆數（原始，百萬）", f"SIF_UnitsShip_{k}")[1:] for k, lab in PLAT}
tot_raw = V5("圖3", "顆數合計（原始）", "SIF_UnitsShip_Total")[1:]
tot_base = V5("圖3", "顆數合計（基準）", "SIF_UnitsShip_Total_Base")[1:]
coef = [b / r for b, r in zip(tot_base, tot_raw)]
base = {k: [x * c for x, c in zip(raw[k], coef)] for k in raw}
grp = {"NVIDIA": [sum(base[k][i] for k in ("bw", "rb", "ru", "hp")) for i in range(4)], "AMD": base["amd"], "Google TPU": base["tpu"], "AWS Trainium": base["trn"], "其他 ASIC": base["oth"]}
for g, arr in grp.items():
    for y, v in zip(Y4, arr):
        reg(P, "圖3", f"{g} 基準顆數（百萬）{y}", v, "平台原始顆數 ×（SIF_UnitsShip_Total_Base ÷ SIF_UnitsShip_Total）")
nvsh = [grp["NVIDIA"][i] / tot_base[i] for i in range(4)]
for y, v in zip(Y4, nvsh):
    reg(P, "圖3", f"NVIDIA 顆數占比 {y}", v, "NVIDIA 基準顆數 ÷ SIF_UnitsShip_Total_Base")

n1 = lambda k, lab: reg(P, "圖3", lab, N[k], k)
it_gb, it_vr, it_ru, it_hp = n1("SIF_it_GB", "每顆 IT 資本支出 GB（千美元）"), n1("SIF_it_VR", "每顆 IT 資本支出 VR（千美元）"), n1("SIF_it_RU", "每顆 IT 資本支出 RU（千美元）"), n1("SIF_it_HP", "每顆 IT 資本支出 Hopper（千美元）")
ppr_rb = n1("SIF_ppr_rb", "Rubin 每封裝 NVIDIA 營收（千美元）")
PRICE = {"bw": it_gb * n1("SIF_nvr_GB300", "NVIDIA 營收 ÷ IT 資本支出（GB300）"), "rb": ppr_rb, "ru": ppr_rb * it_ru / it_vr, "hp": it_hp * n1("SIF_nvr_H100", "NVIDIA 營收 ÷ IT 資本支出（Hopper）"),
         "amd": n1("SIF_pa_amd", "AMD 每顆金額（千美元）"), "tpu": n1("SIF_pa_tpu", "TPU 每顆金額（千美元）"), "trn": n1("SIF_pa_trn", "Trainium 每顆金額（千美元）"), "oth": n1("SIF_pa_oth", "其他 ASIC 每顆金額（千美元）")}
for k, lab in PLAT:
    reg(P, "圖3", f"{lab} 每顆金額（千美元）", PRICE[k], "見圖 1b 說明的每顆金額算式")
_pass = n1("SIF_pa_hbm_pass", "HBM 成本轉嫁比例")
_hp = N["SIF_HBM_Price_Base"][1:]
_gb = {k: [N[f"SIF_g_{k}_{y % 100}"] for y in (2026, 2027, 2028)] for k in ("amd", "tpu", "trn", "oth")}
PRICE_Y = {k: ([PRICE[k] + _pass * (_gb[k][min(i, 2)] * _hp[i] - _gb[k][0] * _hp[0]) / 1000 for i in range(4)] if k in _gb else [PRICE[k]] * 4) for k in PRICE}
val = {k: [u * p for u, p in zip(base[k], PRICE_Y[k])] for k in base}      # 百萬顆 × 千美元＝十億美元
vtot = [sum(val[k][i] for k in val) for i in range(4)]
chipmk = V4("圖3", "GPU／ASIC 晶片金額（十億美元）", "SIF_GpuAsicMkt_Base")
for a, b in zip(vtot, chipmk):
    assert abs(a / b - 1) < 0.005, (a, b)                      # 本頁重算的合計必須等於模型的晶片金額
vgrp = {"NVIDIA": [sum(val[k][i] for k in ("bw", "rb", "ru", "hp")) for i in range(4)], "AMD": val["amd"], "Google TPU": val["tpu"], "AWS Trainium": val["trn"], "其他 ASIC": val["oth"]}
for g_, arr in vgrp.items():
    for y, v in zip(Y4, arr):
        reg(P, "圖3", f"{g_} 晶片金額（十億美元）{y}", v, "平台基準顆數 × 每顆金額，同廠商加總")
nvvs = [vgrp["NVIDIA"][i] / vtot[i] for i in range(4)]
for y, v in zip(Y4, nvvs):
    reg(P, "圖3", f"NVIDIA 金額占比 {y}", v, "NVIDIA 晶片金額 ÷ SIF_GpuAsicMkt_Base")
asic_u = [(grp["Google TPU"][i] + grp["AWS Trainium"][i] + grp["其他 ASIC"][i]) / tot_base[i] for i in range(4)]
asic_v = [(vgrp["Google TPU"][i] + vgrp["AWS Trainium"][i] + vgrp["其他 ASIC"][i]) / vtot[i] for i in range(4)]
for y, a, b in zip(Y4, asic_u, asic_v):
    reg(P, "圖3", f"自研晶片顆數占比 {y}", a, "（TPU＋Trainium＋其他 ASIC）基準顆數 ÷ 合計"); reg(P, "圖3", f"自研晶片金額占比 {y}", b, "（TPU＋Trainium＋其他 ASIC）金額 ÷ 合計")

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


cards = []

# ---------- 圖1 每 GW 分配（橋接表 VR200、2027 年 HBM 價、NVIDIA 吸收）
import csv, glob, openpyxl
_cb = glob.glob(os.path.join(ROOT, "markets/chip_bridge/dist/*.xlsx"))[0]
_B = {str(r[0]).strip(" │├└─"): r[3] for r in openpyxl.load_workbook(_cb, data_only=True)["Bridge"].iter_rows(values_only=True) if r[0] and isinstance(r[3], (int, float))}
def B1(lab, key):
    return reg(P, "圖1", lab + "（十億美元／GW）", _B[key], f"橋接表 Bridge「{key}」D 欄（VR200、2027 年 HBM 價、NVIDIA 吸收）")
it = B1("每 GW IT 設備", "IT 設備")
nand_all = B1("機架內 NAND（假設值）", "NAND／SSD（機架內）")
racks = nand_all / 1.0          # 每 GW 機架數（千架）＝每 GW NAND 金額 ÷ 每架 100 萬美元
nand_ok = reg(P, "圖1", "機架內 NAND：用規格核對得到的部分", racks * 0.37, "每 GW 機架數 × 每架 0.37 百萬美元（587.5 TB × $0.503/GB × 1.25；NVIDIA 參考架構、Lenovo 規格、企業級 SSD 現價）")
nand_gap = reg(P, "圖1", "機架內 NAND：對不上的部分", nand_all - nand_ok, "假設值 − 核對得到的部分")
SPLIT = [("NVIDIA GPU 毛利", B1("NVIDIA GPU 毛利", "GPU 晶片：NVIDIA 毛利（設計）"), C[0]),
         ("匣級加價（分不清是誰）", B1("匣級加價殘差", "殘差：匣級電路板、供電、NVIDIA／ODM 匣級加價"), GRAY),
         ("機架外網通", B1("scale-out", "scale-out：機架外（交換器、光模組、線纜；步驟 3 拆分）"), C[2]),
         ("HBM", B1("HBM", "HBM"), C[1]),
         ("NAND：對不上規格的部分", nand_gap, GRAY),
         ("電源、液冷、機構、整合", B1("非 NVIDIA 機架內容", "非 NVIDIA 機架內容（電源、冷卻、機構、整合）"), C[3]),
         ("網卡與 DPU", B1("SuperNIC＋DPU", "SuperNIC＋DPU（scale-out 端點，機架內）"), C[0]),
         ("NVLink 交換晶片與背板", B1("NVLink 交換晶片", "scale-up：NVLink 交換晶片") + B1("NVLink 背板", "scale-up：交換匣其他（含銅纜背板）"), C[0]),
         ("NAND：核對得到的部分", nand_ok, C[1]),
         ("LPDDR 記憶體", B1("LPDDR5X", "非 HBM DRAM（LPDDR5X）"), C[1]),
         ("台積電（晶片＋封裝）", B1("台積電", "GPU 晶片＋CoWoS：台積電"), C[4]),
         ("CPU", B1("CPU", "CPU（Grace／Vera）"), C[0]),
         ("基板、測試、儲存等其他", B1("其他製造", "其他製造（基板、測試、良率損失）") + B1("儲存與管理", "儲存與管理"), C[4])]
assert abs(sum(v for _, v, _ in SPLIT) / it - 1) < 0.002, sum(v for _, v, _ in SPLIT)
SPLIT.sort(key=lambda x: -x[1])
_s = {k: v for k, v, _ in SPLIT}
nv_known = reg(P, "圖1", "NVIDIA 能確認的份額", (_s["NVIDIA GPU 毛利"] + _s["網卡與 DPU"] + _s["NVLink 交換晶片與背板"] + _s["CPU"]) / it, "（GPU 毛利＋網卡與 DPU＋NVLink＋CPU）÷ 每 GW IT 設備")
nv_max = reg(P, "圖1", "NVIDIA 份額（殘差全歸 NVIDIA）", nv_known + _s["匣級加價（分不清是誰）"] / it, "上列＋匣級加價殘差 ÷ 每 GW IT 設備")
mem_ok = reg(P, "圖1", "記憶體份額（只算核對得到的）", (_s["HBM"] + _s["LPDDR 記憶體"] + nand_ok) / it, "（HBM＋LPDDR＋核對得到的 NAND）÷ 每 GW IT 設備")
mem_all = reg(P, "圖1", "記憶體份額（NAND 用假設值）", mem_ok + nand_gap / it, "上列＋對不上規格的 NAND ÷ 每 GW IT 設備")
cards.append(card("c1", "圖 1｜每 GW 的錢分給誰", "每蓋 1 GW 的 AI 機房，IT 設備的錢最後進了誰的口袋？",
    f"以 2027 年主力機種 Vera Rubin NVL72 計，每 GW 的 IT 設備約 <b>${fmt(it, 1)}B</b>。NVIDIA 能確認拿走 <b>{pct(nv_known)}</b>（GPU 毛利加上網通、CPU 等產品，不含付給記憶體廠與台積電的錢，所以比圖 3 的營收占比低）；如果分不清歸屬的匣級加價全算它的，是 {pct(nv_max)}。記憶體拿走 <b>{pct(mem_ok)}</b>，若採用每架 100 萬美元 NAND 的假設則是 {pct(mem_all)}。台積電只拿 {pct(_s['台積電（晶片＋封裝）'] / it)}，雖然少了它一顆晶片都做不出來。灰色兩項是目前講不清楚的錢，合計 {pct((_s['匣級加價（分不清是誰）'] + nand_gap) / it)}，不能拿來推薦任何一家公司。",
    hbar_chart([(k, v) for k, v, _ in SPLIT], "十億美元／GW IT", colors=[c for _, _, c in SPLIT]),
    "每架金額 × 每 GW 機架數。假設 2027 年 HBM 漲價由 NVIDIA 吸收、機架售價不變；若全額轉嫁，每 GW 約多 14 億美元。機架售價 840 萬美元來自券商 2026 年 5 月的物料成本估計，不是成交價。NAND 每架 100 萬美元是媒體轉述券商的說法；用公開規格（每匣 4 顆資料碟加 1 顆開機碟、單碟最大 7.68 TB）乘企業級 SSD 價格只得到約 30–37 萬美元，差額原因未知。GPU 毛利是「模組售價 − HBM − 台積電 − 其他製造」，未扣研發。",
    "晶片內容橋接表 v0.2.4 r1（markets/chip_bridge）Bridge 頁 D 欄。"))

# ---------- 圖2 環節成長
MD = dict(mult)
rel = {k: v / gwm for k, v in mult if "對照" not in k}
fast = [k for k, v in sorted(rel.items(), key=lambda t: -t[1]) if v >= 1.2]
slow = [k for k, v in rel.items() if v < 1.1]
hbm27 = reg(P, "圖2", "HBM 2027÷2026", hbm_mkt[2] / hbm_mkt[1], "SIF_HBM_Mkt_Base 第3格÷第2格")
hbm_px = reg(P, "圖2", "HBM 單價 2027÷2026", N["SIF_HBM_Price_Base"][2] / N["SIF_HBM_Price_Base"][1], "SIF_HBM_Price_Base 第3格÷第2格")
cards.append(card("c2", "圖 2｜哪個環節長得最快", "2026 到 2029 年，哪些環節長得比機房本身快？",
    f"同期每年新增部署量放大 {fmt(gwm, 2)} 倍，這是所有環節的共同底盤。<b>{'、'.join(fast)}</b>快過底盤兩成以上，代表每 GW 用得更多或賣得更貴。HBM 的成長集中在 2027 年一年（{fmt(hbm27, 1)} 倍），其中單價就占 {fmt(hbm_px, 1)} 倍；之後金額大致持平，所以它是<b>漲價故事，不是連續三年的成長故事</b>。底盤本身還沒定案（見圖 4）：底盤若改用機房側讀數，各環節的金額都會變小。",
    hbar_chart(mult, "倍（2029 年 ÷ 2026 年）", colors=[GRAY if "對照" in l else C[0] for l, _ in mult], ref=(gwm, f"部署量 {fmt(gwm, 2)} 倍")),
    "各環節市場＝基準部署 GW × 每 GW 內容金額，或顆數 × 每顆內容。AI 伺服器組裝含晶片的轉手金額，不能和晶片相加。HBM 2026 年用生產顆數（760 萬）、部署量用認列出貨顆數（681 萬），兩個倍數的基期略有不同。液冷滲透率以 GW 計 2027 年 75%；TrendForce 以晶片顆數計接近 60%，口徑不同，若以後者計，液冷成長較慢。2028 年以後每 GW 內容多為假設。CPU 只算 AI 機房內的 CPU，其中 2028、2029 年「另外配的 CPU」是假設，取低值時 CPU 會長得比底盤慢。",
    f"{SN}：各 SIF_*Mkt_Base、SIF_HBM_Mkt_Base、SIF_HBM_Price_Base、SIF_DeployGW_Base。"))

# ---------- 圖3 金額與顆數份額
rows = [[g_] + [f"{pct(grp[g_][i] / tot_base[i])}／{pct(vgrp[g_][i] / vtot[i])}" for i in range(4)] for g_ in grp]
def _nvshare(sfx):
    alt = sum(base[k][1] * (N[f"SIF_pa_{k}{sfx}"] + PRICE_Y[k][1] - N[f"SIF_pa_{k}"]) for k in ("amd", "tpu", "trn", "oth"))
    return vgrp["NVIDIA"][1] / (vgrp["NVIDIA"][1] + alt)
_np = sum(base[k][1] * PRICE[k] for k in ("amd", "tpu", "trn", "oth"))
nv_np = reg(P, "圖3", "NVIDIA 金額占比 2027（HBM 漲價不轉嫁給自研晶片客戶）", vgrp["NVIDIA"][1] / (vgrp["NVIDIA"][1] + _np), "同上，其他四類用未加 HBM 成本變動的單價")
nv_lo = reg(P, "圖3", "NVIDIA 金額占比 2027（其他廠商每顆金額取高值）", _nvshare("_hi"), "NVIDIA 金額 ÷（NVIDIA＋其他四類顆數 × 高值單價）")
nv_hi = reg(P, "圖3", "NVIDIA 金額占比 2027（其他廠商每顆金額取低值）", _nvshare("_lo"), "同上，取低值")
cards.append(card("c3", "圖 3｜晶片金額與份額", "自研晶片搶走 NVIDIA 多少生意？",
    f"顆數上已經搶走一大半：自研晶片（TPU、Trainium 與其他）2027 年占 <b>{pct(asic_u[1])}</b> 的顆數。金額上還沒有：NVIDIA 仍占 <b>{pct(nvvs[1])}</b>（2026 年 {pct(nvvs[0])}）。這個占比最弱的一環是自研晶片的單價，它沒有公開售價、全是假設；單價取高值或低值，2027 年 NVIDIA 占比會落在 <b>{pct(nv_lo)}–{pct(nv_hi)}</b>。若 HBM 漲價不轉嫁給自研晶片的客戶，占比是 {pct(nv_np)}。另外 NVIDIA 的金額包含系統與網通、自研晶片只算晶片，所以 NVIDIA 的占比偏高估。能放心說的是「顆數掉得快、金額掉得慢」，不能說「占比就是 {pct(nvvs[1])}」。",
    bar_chart([str(y) for y in Y4], [{"name": g_, "y": arr} for g_, arr in vgrp.items()], "十億美元／年", stacked=True, split=1)
    + '<p class="how" style="margin:10px 0 4px"><b>顆數占比／金額占比</b></p>' + table(["廠商", "2026", "2027", "2028", "2029"], rows),
    "金額＝出貨顆數 × 每顆金額，合計與模型一致（本頁重算後核對）。NVIDIA 2026 年顆數由公司營收推算，每顆金額為模型推導值。AMD 與自研晶片的每顆金額在 2026 年基準上，加上 HBM 成本變動的全額轉嫁（假設）。2028 年起的平台比例是假設。Rubin Ultra 沿用 NVIDIA 展示過的四晶粒規格；多家報導稱量產版改為兩晶粒，NVIDIA 未證實，若成立，2028 年由晶片推得的部署量約少 15%（這裡固定顆數，每顆耗電變少）。Wattonomics 頁說同一件事會讓 2028 年新增變多，是因為那邊固定資本支出、每 GW 變便宜；兩個方向相反，但不衝突。",
    f"{SN}：SIF_UnitsShip_*、SIF_GpuAsicMkt_Base、SIF_it_*、SIF_nvr_*、SIF_ppr_rb、SIF_pa_*、SIF_HBM_GBperUnit、SIF_HBM_Price_Base。"))

_s1 = lambda v: v[0] if isinstance(v, list) else v
# ---------- 圖4 供給側與需求側
yrs = ST["years"]
sup_ = [reg(P, "圖4", f"由晶片出貨推得的部署 GW {y}", yrs[str(y)]["supply_side"], f"baseline_status.json years.{y}.supply_side") for y in Y4]
sil = [reg(P, "圖4", f"本層基準 GW {y}", yrs[str(y)]["sil_base"], f"baseline_status.json years.{y}.sil_base") for y in Y4]
conv = [reg(P, "圖4", f"由機房推得（不含中國）GW {y}", yrs[str(y)]["converted"], f"baseline_status.json years.{y}.converted") for y in Y4]
dif = [reg(P, "圖4", f"基準對機房差距 {y}", a / b - 1, "sil_base ÷ converted − 1") for y, a, b in zip(Y4, sil, conv)]
RD = [r for r in csv.DictReader(open(os.path.join(ROOT, "tools/nomics_pages/data/siliconomics_nv_readings.csv"), encoding="utf-8"))]
for r in RD:
    reg(P, "表1", r["label"], float(r["value"]), "tools/nomics_pages/data/siliconomics_nv_readings.csv " + r["key"])
nv27 = reg(P, "表1", "NVIDIA 2027 年基準顆數", grp["NVIDIA"][1], "SIF_UnitsShip_bw＋rb＋ru＋hp（2027）")
prod26 = reg(P, "表1", "NVIDIA 2026 年生產顆數", sum(N[f"SIF_UnitsPlat_{k}"][1] for k in ("bw", "rb", "hp")), "SIF_UnitsPlat_bw＋rb＋hp（2026）")
ship26 = reg(P, "表1", "NVIDIA 2026 年認列出貨顆數", grp["NVIDIA"][0], "SIF_UnitsShip_bw＋rb＋hp（2026）")
r_d = float([r for r in RD if r["key"] == "d27"][0]["value"])
_dq = {str(r[0]): r for r in openpyxl.load_workbook(os.path.join(ROOT, "siliconomics/model", open(os.path.join(ROOT, "siliconomics/model/CURRENT")).read().strip()), data_only=True, read_only=True)["Deploy"].iter_rows(values_only=True) if r[0]}
_dp = [r for r in openpyxl.load_workbook(os.path.join(ROOT, "siliconomics/model", open(os.path.join(ROOT, "siliconomics/model/CURRENT")).read().strip()), data_only=True, read_only=True)["Deploy"].iter_rows(values_only=True) if str(r[0]).startswith("實體部署 GW：NVIDIA")][0]
nvg27 = reg(P, "圖4", "NVIDIA 占 2027 年實體部署 GW（本層）", _dp[3] / N["SIF_DeployGWPhys_Base"][1], "Deploy 頁「實體部署 GW：NVIDIA」2027 ÷ SIF_DeployGWPhys_Base（2027）")
_br = {str(r[0]): r for r in openpyxl.load_workbook(os.path.join(ROOT, "siliconomics/docs/reports", ST["bridge"]["file"]), data_only=True)["Bridge"].iter_rows(values_only=True) if r[0]}
on26 = reg(P, "圖4", "機房推得 GW 2026：未計時差與庫存", _br["x0c"][4], "協調橋接 Bridge 頁 x0c")
tm26 = reg(P, "圖4", "時差與庫存 GW 2026", _br["g2c"][4], "協調橋接 Bridge 頁 g2c")
tm27 = reg(P, "圖4", "時差與庫存 GW 2027（單年）", _br["g2"][5], "協調橋接 Bridge 頁 g2")
sgp = lambda u: "" if u is None else ("+" if u >= 0 else "−") + f"{abs(u) * 100:.1f}%"
RT = json.load(open(os.path.join(ROOT, "tools/nomics_pages/data/siliconomics_ratings_3way.json"), encoding="utf-8"))
for _r in RT["change"]:
    for _l, _u in zip(("晶片側", "基準", "機房側"), _r["u"]):
        if _u is not None:
            reg(P, "表5", f"{_r['n']} 上檔（{_l}）", _u, "siliconomics_ratings_3way.json")
_ws = json.load(open(os.path.join(ROOT, "wattonomics/data", open(os.path.join(ROOT, "wattonomics/data/CURRENT_SNAPSHOT")).read().split()[0])))["names"]
wadd = [reg(P, "圖4", f"Wattonomics 不含中國年新增上線 IT GW {y}", _ws[f"WIF_MktGW_AddExCN_{y}"], f"Wattonomics 快照 WIF_MktGW_AddExCN_{y}") for i, y in enumerate((2026, 2027, 2028, 2029))]
raw26 = reg(P, "圖4", "未計時差與庫存的差距 2026", sil[0] / on26 - 1, "sil_base ÷ x0c − 1")
cap26 = reg(P, "圖4", "時差與庫存只計到 15% 時的差距 2026", sil[0] / (on26 + 0.15 * sil[0]) - 1, "sil_base ÷（x0c ＋ 15% × sil_base）− 1")
r_c = float([r for r in RD if r["key"] == "a27"][0]["value"])
assert abs(nv27 / ((r_d + r_c) / 2) - 1) < 0.005                      # 採用值＝公司說法與買方預算各半
_rd = lambda f: list(csv.DictReader(open(os.path.join(ROOT, "tools/nomics_pages/data", f), encoding="utf-8")))
GAP, CPX = _rd("siliconomics_gap27.csv"), _rd("siliconomics_capex27.csv")
for r in GAP:
    for c_ in ("low", "mid", "high"):
        reg(P, "表4", f"{r['item']}（{c_}）", float(r[c_]), "tools/nomics_pages/data/siliconomics_gap27.csv " + r["key"])
chip0 = reg(P, "表4", "晶片側原讀數 GW 2027（NVIDIA 638 萬、AMD 每顆 10 萬美元）", 30.93, "Siliconomics v0.26 決策 S68 前的 SIF_DeployGW_Supply_2027；見建置報告第 3 節")
conv0 = reg(P, "表4", "機房側原讀數 GW 2027（未含 Anthropic 直接採購）", 22.611, "Wattonomics v0.5.0 換算值；見建置報告第 3 節")
gap0 = reg(P, "表4", "原差距 GW", chip0 - conv0, "晶片側原讀數 − 機房側原讀數")
g_mid = reg(P, "表4", "可量化項目中值合計", sum(float(r["mid"]) for r in GAP), "各項 mid 加總")
g_hi = reg(P, "表4", "可量化項目高值合計", sum(float(r["high"]) for r in GAP), "各項 high 加總")
g_lo = reg(P, "表4", "可量化項目低值合計", sum(float(r["low"]) for r in GAP), "各項 low 加總")
nvhi = 6.38
per_nv = reg(P, "表4", "每百萬顆 NVIDIA 封裝對應 GW（2027）", (chip0 - 0.8 - sil[1]) / (nvhi - nv27), "（原晶片側 − AMD 更正 0.8 − 基準）÷（638 萬 − 採用顆數）")
nv_gap = reg(P, "表4", "NVIDIA 顆數：公司說法對買方預算 GW", (r_c - r_d) * per_nv, "（公司說法 − 買方預算）× 每百萬顆 GW")
chip_d = reg(P, "表4", "晶片側若用買方預算顆數 GW", sil[1] - (nv27 - r_d) * per_nv, "基準 −（採用 − 買方預算）× 每百萬顆 GW")
chip_c = reg(P, "表4", "晶片側若用公司說法顆數 GW", sil[1] + (r_c - nv27) * per_nv, "基準 ＋（公司說法 − 採用）× 每百萬顆 GW")
g_res = reg(P, "表4", "中值下仍無法解釋", gap0 - g_mid, "原差距 − 中值合計")
room = reg(P, "表4", "機房側加回中值更正後 GW", conv0 + sum(float(r["mid"]) for r in GAP if r["key"] in ("buyer", "capex", "retire", "power", "timing")), "機房側原讀數 ＋ 機房側五項中值")
over_room = reg(P, "表4", "基準高於更正後的機房側", sil[1] / room - 1, "sil_base ÷ 更正後機房側 − 1")
it26, pg27 = _dq["AI IT 資本支出 × 情境顆數係數"][2], _dq["每 GW IT 資本支出（$B／GW）"][3]
cpx = [reg(P, "表4", f"資本支出成長法 GW 2027：{r['label']}", it26 * (1 + float(r["growth"])) / pg27, "2026 年 AI IT 資本支出（Deploy 頁）×（1＋成長率）÷ 2027 年每 GW IT 資本支出；成長率見 siliconomics_capex27.csv " + r["key"]) for r in CPX]
assert conv[1] < sil[1] < chip0 and 0 < dif[1] < 0.3
t1rows = [["2026 年｜封裝產出（生產）", fmt(prod26, 2), "券商估計", "上游（台積電、HBM、測試）用這個"], ["2026 年｜NVIDIA 認列出貨", fmt(ship26, 2), "公司營收推算", "下游（伺服器、電源、散熱）用這個"]]
t1rows += [[f"2027 年｜{esc(r['label'])}", fmt(float(r["value"]), 2), esc(r["kind"]), esc(r["method"])] for r in RD]
t1rows += [["2027 年｜<b>本層採用</b>", f"<b>{fmt(nv27, 2)}</b>", "Derived，不是已證實", "公司說法與買方預算各半；2027 年 2 月 NVIDIA 年報後重估"]]
sg = lambda v: ("+" if v > 0 else "−" if v < 0 else "") + fmt(abs(v), 1)
t4rows = [[esc(r["item"]), sg(float(r["low"])), f"<b>{sg(float(r['mid']))}</b>", sg(float(r["high"])), esc(r["side"]), esc(r["tag"]), esc(r["basis"])] for r in GAP]
t4rows += [["<b>合計</b>", sg(g_lo), f"<b>{sg(g_mid)}</b>", sg(g_hi), "", "", f"原差距 {fmt(gap0, 1)} GW；中值下還有 {fmt(g_res, 1)} GW 要由下面兩項解釋"],
    ["未列入合計：NVIDIA 顆數", "", "", "", "晶片側", "Derived", f"公司說法 {fmt(r_c, 2)} 與買方預算 {fmt(r_d, 2)} 百萬顆，相差 {fmt(nv_gap, 1)} GW。若信買方預算，晶片側是 {fmt(chip_d, 1)} GW，和更正後的機房側（{fmt(room, 1)}）只差 {fmt(chip_d - room, 1)}；但那個顆數本身就來自買方預算，所以不算驗證"],
    ["未列入合計：每 GW 成本", "−2.6", "", "+3.0", "兩側都受影響", "Assumed", "Wattonomics 差距表的每 GW 成本高低值，換成成本等值"]]
cards.append(card("c4", "圖 4｜兩條路對不對得上", "從晶片出貨算的部署量，和從機房算的一樣嗎？",
    f"<b>2027 年對不上，所以本頁不再採用較高的晶片那一側。</b>原本晶片這邊算出 {fmt(chip0, 1)} GW，機房那邊只有 {fmt(conv0, 1)} GW。把能量化的原因逐項加總，中值只解釋 {fmt(g_mid, 1)} GW（表 4）。<b>剩下的 {fmt(g_res, 1)} GW 主要看 NVIDIA 顆數該信誰</b>：信公司說法和信買方預算，差 {fmt(nv_gap, 1)} GW；每 GW 要花多少錢也可以移動約 −2.6 到 +3.0 GW。兩個顆數都沒有獨立證實，不能說哪一邊一定錯。基準改用 <b>{fmt(sil[1], 1)} GW</b>：NVIDIA 顆數取「公司說法」與「買方預算」各半，再更正 AMD 的成本。機房那邊補上漏算的 Anthropic TPU 後是 {fmt(conv[1], 1)} GW，基準仍高 {pct(dif[1])}；把其他原因的中值也加回去（{fmt(room, 1)} GW），還高 {pct(over_room)}，<b>是合理的預設，不是已證實的數字</b>（標籤 Derived）。"
    f"另一個輔助檢查是拿本層估的 2026 年 AI 設備支出，乘上四家機構對 2027 年資本支出的成長預測，得到 {fmt(min(cpx), 1)}–{fmt(max(cpx), 1)} GW，基準落在上緣（水準來自晶片這邊、成長率來自買方，所以不是獨立證據，只檢查成長是否合理）。"
    f"<b>2026 年是有條件的一致</b>：晶片這邊 {fmt(sil[0], 1)} GW；機房那邊上線 {fmt(on26, 1)} GW，要加上 {fmt(tm26, 1)} GW「已出貨、還沒上線」的假設才到 {fmt(conv[0], 1)} GW；不加，差 {pct(raw26)}。",
    bar_chart([str(y) for y in Y4], [{"name": "本層基準", "y": sil, "color": C[0]}, {"name": "機房推得（不含中國）", "y": conv, "color": C[1]}], "年新增部署 GW", split=1)
    + '<p class="how" style="margin:10px 0 4px"><b>表 1｜NVIDIA 顆數的各種讀數（百萬封裝）</b></p>' + table(["讀數", "百萬顆", "性質", "怎麼來"], t1rows, text_cols=(2, 3))
    + '<p class="how" style="margin:14px 0 4px"><b>表 4｜2027 年的差距拆成哪些原因（GW，成本等值；正值＝能解釋的差距）</b></p>' + table(["原因", "低", "中", "高", "哪一側", "標籤", "依據"], t4rows, text_cols=(4, 5, 6)),
    f"<b>為什麼這裡寫 {fmt(on26, 1)} 和 {fmt(conv[1], 1)}，Wattonomics 頁寫 {fmt(wadd[0], 1)} 和 {fmt(wadd[1], 1)}？</b>同一份資料、兩種單位：Wattonomics 是機房上線當年的實體電力；這裡先換成晶片出貨的時點（2026 年的 {fmt(on26, 1)} 是還沒換時點、只換算成本的值），再把較便宜的自研晶片折算成 NVIDIA 機房的成本。兩邊都不含中國本土機房。2028、2029 年也是同樣的換算，再加上基準本來就比機房側高約兩成，所以這裡是 " + fmt(gw[2], 1) + "、" + fmt(gw[3], 1) + f" GW，Wattonomics 頁不含中國是 {fmt(wadd[2], 1)}、{fmt(wadd[3], 1)} GW。台積電封裝產能（642 萬顆）與 HBM（664 萬顆）只證明做得出來，不證明有人買，所以不列入平均；NVIDIA 3,900 億美元的採購承諾也一樣，它說的是供應商會交貨。本層 2028、2029 年基準＝前一年基準 × 機房那邊的成長率，不是新證據；若直接用晶片顆數的假設推，會是 " + fmt(sup_[2], 0) + "、" + fmt(sup_[3], 0) + " GW，因為沒有外部預測，不採用。2026 年生產比認列多 " + fmt(prod26 - ship26, 2) + " 百萬顆：NVIDIA 2026 年前三季在製品存貨增加約 90 億美元，換算約 0.4–1.45 百萬顆，足以解釋這個差距，但不能證明。",
    "siliconomics/data/baseline_status.json；siliconomics_nv_readings.csv、siliconomics_gap27.csv、siliconomics_capex27.csv（算法見 Siliconomics v0.26 建置報告第 3 節）；Wattonomics 2027 年差距表；NVIDIA 10-K、10-Q。"))

# ---------- 圖5 瓶頸
hb = V4("圖5", "HBM 需求÷供給（基準）", "SIF_HBMUtil_Base"); cw = V4("圖5", "CoWoS 需求÷產能（基準）", "SIF_CoWoSUtil_Base"); abf = V4("圖5", "ABF 供需缺口（基準）", "SIF_ABFGap_Base")
_g, _s5 = N["SIF_HBM_DemandGrossEB"][1:], N["SIF_HBM_SupplyEB"][1:]
hbr = [reg(P, "圖5", f"HBM 需求÷供給（用未縮放的晶片顆數）{y}", a / b, "SIF_HBM_DemandGrossEB ÷ SIF_HBM_SupplyEB") for y, a, b in zip(Y4, _g, _s5)]
assert hb[1] > 0.95 and hb[2] < 0.9 and hbr[2] > 1
cards.append(card("c5", "圖 5｜瓶頸", "HBM 與先進封裝會缺到什麼時候？",
    f"三家記憶體廠都說 2027 年已接近售罄；本模型算出 2027 年需求占供給 {pct(hb[1])}，偏緊但不到全滿。<b>2028 年會不會鬆，本模型不能下定論</b>：用本層較低的基準部署量，HBM 降到 {pct(hb[2])}；用未縮放的晶片顆數，則是 {pct(hbr[2])}、仍然缺。先進封裝（CoWoS）在模型裡一直有餘裕（2027 年 {pct(cw[1])}），但摩根大通估 2027–2028 年缺約兩成；ABF 載板本模型 2028 年轉為過剩 {pct(-abf[2])}，券商則估缺三成以上。三個分歧原因不同：HBM 主要看 2028 年出貨多少顆；CoWoS 就算用未縮放的顆數也不缺（{pct(cw[2] / coef[2])}），分歧在產能與每顆用量；ABF 看 AI 以外的需求。",
    line_chart([str(y) for y in Y4], [{"name": "HBM：未縮放顆數", "y": [x * 100 for x in hbr], "dash": True, "color": C[1], "label_pts": [2, 3]}, {"name": "HBM：基準", "y": [x * 100 for x in hb], "color": C[1], "label_pts": [1, 2, 3]}, {"name": "CoWoS：基準", "y": [x * 100 for x in cw], "color": C[0], "label_pts": [0, 1, 2]}], "%", ref=(100, "100%＝剛好用完"), ymin=0, split=1)
    + table(["環節", "本模型 2028", "較緊的外部看法", "什麼情況下本模型是錯的"], [
        ["HBM", pct(hb[2]), "高盛：2028 年缺約 2%；摩根大通：2028 年價格再漲約 15%", "2028 年部署量接近晶片出貨推得的水準"],
        ["CoWoS", pct(cw[2]), "摩根大通：2027–2028 年缺約 20%", "擴產落後，或每顆用的封裝面積更大"],
        ["ABF 載板", "過剩 " + pct(-abf[2]), "券商：2027 年缺約 24–25%、2028 年約 37%", "AI 以外的需求（CPU、交換器）比模型高"]], text_cols=(1, 2, 3)),
    f"比值＝需求 ÷ 供給。2026 年 HBM 供給被設成等於需求（三家都稱售罄），所以 100% 是設定，不是算出來的。2027 年供給年增 55%，算法本身就用了 TrendForce 的 HBM 晶圓占比，所以和 TrendForce 出貨年增五到六成接近，不算獨立佐證；若用 53%，需求占供給也只升到 {pct(hb[1] * 1.55 / 1.53)}。供給是本層由擴產計畫推得。Rubin Ultra 若改成兩晶粒、每封裝 192 GB，2028 年未縮放的 HBM 需求約少兩成，會降到約 {pct(hbr[2] * 0.8)}、由缺轉鬆。外部看法多為二手轉述。",
    f"{SN}：SIF_HBMUtil_Base、SIF_CoWoSUtil_Base、SIF_ABFGap_Base、SIF_HBM_DemandGrossEB、SIF_HBM_SupplyEB。"))

# ---------- 圖6 記憶體價格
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
_nf = glob.glob(os.path.join(ROOT, "markets/nand/dist/*.xlsx"))[0]
_nr = [r for r in openpyxl.load_workbook(_nf, data_only=True)["Ann"].iter_rows(values_only=True)]
_i = [i for i, r in enumerate(_nr) if r[0] == "位元需求合計"][1]          # 第二組＝情境 B（基準）
_dem, _sup = _nr[_i], [r for r in _nr[_i:] if r[0] == "位元供給"][0]
over = {y: reg(P, "圖6", f"NAND 供需平衡所需減產幅度 {y}", 1 - _dem[c] / _sup[c], "NAND 市場模型 Ann 頁情境 B：1 − 位元需求 ÷ 位元供給") for y, c in ((2027, 5), (2028, 6), (2029, 7))}
dy = lambda xs, a, b: _ya(xs, b) / _ya(xs, a) - 1
d28, n28 = reg(P, "圖6", "DRAM 2028 年均價年增", dy(dram, "27", "28"), "四季平均比"), reg(P, "圖6", "NAND 2028 年均價年增", dy(nand, "27", "28"), "四季平均比")
assert over[2028] > 0.1 and n28 < -0.2
cards.append(card("c6", "圖 6｜記憶體價格", "記憶體價格什麼時候轉弱？",
    f"以 2025 年第一季為 100，2026 年底一般 DRAM 約 <b>{fmt(dram[last_act], 0)}</b>、NAND 約 {fmt(nand[last_act], 0)}。基準假設 DRAM 在 2027 年高檔持平、2028 年均價跌 {pct(-d28)}；NAND 從 2027 年初開始跌、2028 年均價跌 {pct(-n28)}。<b>最脆弱的是 NAND</b>：照現在的擴產計畫，2028、2029 年廠商要比計畫<b>少產 {pct(over[2028])}、{pct(over[2029])}</b>，供需才會平衡，基準的緩跌才說得通；保守情境（需求再低約 6%）是 2028 年跌約 66%；基準需求下不減產會跌多少，模型沒有算。",
    line_chart(ql, [{"name": "一般 DRAM", "y": dram, "label_pts": [last_act]}, {"name": "NAND", "y": nand, "label_pts": [last_act]}], "指數（2025Q1＝100）", split=last_act),
    "每季合約價季增率連乘。2026 年第四季：DRAM 是研調預估，NAND 是用研調預估扣掉公司已實現的漲幅。2027 年起是本層假設。DRAM 2028 年跌幅參考高盛（−19%）與 Omdia（−12%），比伯恩斯坦與廣發（約 −50%）樂觀；前者假設的 AI 晶片顆數比本層基準高，所以 DRAM 路徑也偏樂觀。",
    f"{SN} rows：cq_*、cqB_*、nq_*、nqB_*；markets/nand NAND 市場模型 Ann 頁。"))

# ---------- 表2 各環節金額
rows = [[lab] + [fmt(v, 1) for v in arr] + [fmt(arr[3] / arr[0], 2) + " 倍"] for lab, arr in mk.items()]
cards.append(card("t2", "表 2｜各環節一年多少錢", "圖 2 背後的金額（十億美元）",
    f"2027 年晶片 ${fmt(mk['GPU／ASIC 晶片'][1], 0)}B、HBM ${fmt(mk['HBM'][1], 0)}B；電源、液冷、PCB 各約 ${fmt(min(mk['AI 電源'][1], mk['液冷'][1], mk['AI 高速 PCB'][1]), 0)}–{fmt(max(mk['AI 電源'][1], mk['液冷'][1], mk['AI 高速 PCB'][1]), 0)}B，金額小、對單一公司卻可能很大。AI 電源的口徑分歧最大：瑞銀估 2026、2027 年 $17.7B、$38.2B，約是本模型的兩倍，原因是否為範圍不同尚未釐清。",
    table(["環節", "2026", "2027", "2028", "2029", "2029 ÷ 2026"], rows),
    "都用本層基準部署量。這裡的晶片金額已扣掉 NVIDIA 整櫃內的 CPU，所以比圖 3 的合計低約 2–3%。晶片金額含 NVIDIA 的網通與系統，組裝只算系統廠經手的部分，兩者範圍不同，組裝可能小於晶片。組裝含晶片與 CPU 的轉手金額，HBM 已含在晶片金額內，所以不能把各列相加。", f"{SN}：同圖 2。"))

# ---------- 表3 最容易被推翻的地方
cards.append(card("t3", "表 3｜最容易被推翻的五個地方", "這一層的哪些說法最不牢靠？錯了會怎樣？",
    "引用本頁之前先看這張表。第一項影響多數硬體個股（各檔見表 5）；第二項主要影響 NVIDIA 與 HBM，因為 2028 年的基準部署量由機房那邊的成長率決定；後三項影響單一環節。",
    table(["說法", "靠什麼撐著", "最強的反證", "如果錯了"], [
        [f"2027 年部署 {fmt(sil[1], 1)} GW", "NVIDIA 說法與買方預算各半；AMD 成本用二手機架報價", f"機房那邊是 {fmt(conv[1], 1)} GW；公司說法則撐得起約 {fmt(chip_c, 0)} GW", f"72 檔硬體個股中有 {RT['n_change']} 檔的評等會跟著改變（表 5）"],
        ["2028 年後各平台顆數（Rubin 412 萬顆）", "假設：沿用 2027 年數量，沒有外部顆數預測", "合理範圍 320–700 萬顆（700 萬會讓模型的情境順序顛倒，算不出結果）；下一代若改兩晶粒，晶片推得的部署量少約 15%", f"HBM 鬆緊結論翻轉；NVIDIA 目標價會在 {RT['rubin'][0]:.0f}–{RT['rubin'][1]:.0f} 美元之間（採用值 {RT['nv'][1]['tp']:.0f}；320 與 550 萬顆兩端，由 2026-12-26 的試算按新本益比換算），高端會變成買進。評等也看本益比：與同業相同（模型採用）是{RT['nv_mult'][0]['r'][1]}，回到過去十年的 {RT['K_hist']:.2f} 倍才是{RT['nv_mult'][1]['r'][1]}，只看現金流是{RT['nv_mult'][3]['r'][1]}"],
        ["NAND 只會緩跌", "TrendForce 2027 年季價；2028 年為假設", f"模型自己的供需：2028 年要比計畫少產 {pct(over[2028])} 才平衡", "NAND 廠 2028 年獲利大幅低於預期"],
        [f"NVIDIA 金額占比 {pct(nvvs[1])}", "自研晶片單價（假設）", f"單價取高低值會落在 {pct(nv_lo)}–{pct(nv_hi)}", "「金額掉得慢」仍成立，數字不成立"],
        ["HBM 2027 年單價翻倍", "TrendForce 漲 121%、高盛漲逾一倍", "瑞銀估漲 79%", f"HBM 市場金額約少一成，仍是 2026 年的 {fmt(hbm27 * 1.79 / 2, 1)} 倍"]], text_cols=(1, 2, 3)),
    "逐條的原句、參數與反證另存於論述檢查表。", f"{SN}；baseline_status.json；NAND 市場模型。"))

# ---------- 表5 個股評等依哪一側而定
def _nvrow(lab, i):
    return [lab] + [f"{x['v'][i]:,.0f} 美元，{x['r'][i]}" for x in RT["nv_mult"]]
cards.append(card("t5", "表 5｜哪些個股評等要看部署量", "如果機房那邊才對，哪些個股的評等會變？",
    f"72 檔硬體個股中，<b>{RT['n_same']} 檔的評等在三種部署量下都一樣</b>，{RT['n_change']} 檔要看讀哪一側（下表），另有 {RT['n_na']} 檔沒有完整試算，不能說不受影響。<b>NVIDIA 在本層基準是{RT['nv_mult'][0]['r'][1]}，但離買進不到 2 個百分點；換成晶片側就是{RT['nv_mult'][0]['r'][0]}</b>。12 月 28 日起模型讓它的本益比和同業一樣，不再假設回到過去十年的 {RT['K_hist']:.2f} 倍；現在實際只有 {RT['CUR']:.2f} 倍，固定在這個倍數是{RT['nv_mult'][2]['r'][1]}。模型採用的倍數要到同業的 {RT['need'][1][0]:.2f} 倍才是強力買進。",
    table(["公司", "晶片側（高情境）", "本層基準", "機房側", "判定"], [[esc(r["n"])] + [f"{esc(a)} {sgp(u)}" for a, u in zip(r["r"], r["u"])] + [esc(r["dep"].replace("新基準", "本層基準"))] for r in RT["change"]], text_cols=(1, 2, 3, 4))
    + '<p class="how" style="margin:14px 0 4px"><b>NVIDIA：不同本益比下的目標價與評等</b></p>' + table(["部署量", "與同業相同（模型採用）", "十年溢價（對照）", "固定 0.58 倍（現況）", "只看現金流折現"], [_nvrow(f"晶片側 {fmt(chip0, 1)} GW", 0), _nvrow(f"本層基準 {fmt(sil[1], 1)} GW", 1), _nvrow(f"機房側 {fmt(conv[1], 1)} GW", 2)], text_cols=(1, 2, 3, 4)),
    f"百分比是目標價相對現價的空間。評等門檻是 ±25% 與 ±50%，三欄用同一個收盤價（2026-12-24 或 12-25；格芯 12-18）。機房側只調整基準與保守情境，順利情境不變，所以跌幅偏小。離門檻不到 3 個百分點的，換一週股價就可能變。沒有完整試算的是{"、".join(RT["na"])}。評等是模型計算結果，不是投資建議。",
    "tools/nomics_pages/data/siliconomics_ratings_3way.json（由 72 檔個股模型三次整批重建得到，2026-12-26；NVIDIA 於 2026-12-28 改用與同業相同的本益比）。"))

lead = [f"<b>錢</b>：每 GW 約 ${fmt(it, 0)}B 的 IT 設備，NVIDIA 能確認拿 {pct(nv_known)}、記憶體約 {pct(mem_ok)}、台積電約 {pct(_s['台積電（晶片＋封裝）'] / it)}；另有 {pct((_s['匣級加價（分不清是誰）'] + nand_gap) / it)} 目前說不清歸誰。",
        f"<b>成長</b>：快過機房本身的是 {'、'.join(fast)}。HBM 主要靠 2027 年漲價，不是連續成長。",
        f"<b>最大的不確定</b>：2027 年部署量，晶片這邊原本算出 {fmt(chip0, 1)} GW、機房那邊 {fmt(conv[1], 1)} GW，差別主要在 NVIDIA 顆數該信公司說法還是買方預算。本頁改用介於兩者之間的 {fmt(sil[1], 1)} GW，是合理預設、不是已證實。72 檔硬體個股中有 {RT['n_change']} 檔的評等會隨這個選擇改變。",
        f"<b>瓶頸</b>：HBM 到 2027 年都偏緊；2028 年是否轉鬆取決於出貨量，本模型不下定論。"]
tiles = [("每 GW IT 設備", f"${fmt(it, 1)}B", "", "2027 年主力機種"), ("NVIDIA 能確認的份額", pct(nv_known), "", f"加上不明加價 {pct(nv_max)}"), ("HBM 需求÷供給 2027", pct(hb[1]), "", f"2028 年基準 {pct(hb[2])}"), ("2027 年部署量", f"{fmt(sil[1], 1)} GW", "", f"機房側 {fmt(conv[1], 1)}、晶片側 {fmt(chip0, 1)}")]
navs = [("c1", "圖1 錢分給誰"), ("c2", "圖2 成長"), ("c3", "圖3 份額"), ("c4", "圖4 兩邊對帳"), ("c5", "圖5 瓶頸"), ("c6", "圖6 記憶體價格"), ("t2", "表2 金額"), ("t3", "表3 弱點"), ("t5", "表5 個股評等")]
foot = f"資料：Siliconomics {VER} 快照（{D['source']['file']}）與 baseline_status.json（產生日 {ST['generated']}）。數字由程式讀出或換算；外部看法為文字引用。只呈現基準值，完整情境在 CSV 與計算程式。"
out = page("Siliconomics｜晶片與硬體供應鏈的錢、成長、瓶頸", "第 2 層：每蓋 1 GW 的錢分給誰、哪個環節長得快、哪裡會卡住。每張圖下方可展開看算法與來源。", lead, tiles, cards, foot, navs, meta_line(P, [("Siliconomics", D["source"]["file"])]))
open(sys.argv[1], "w").write(out)
write_ledger(sys.argv[2])
print("ok", len(LEDGER))
