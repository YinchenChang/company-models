#!/usr/bin/env python3
"""Oracle v0.4 敏感度：一次動一個輸入（低／高），以完整模型重算（build_oracle.py ＋ LibreOffice headless），
結果寫入 oracle/data/sens_v04.json；之後重跑 build_oracle.py 時寫進 Sens 頁。

用法：python3 oracle/scripts/sens_v04.py [--jobs 4]
（需要 soffice；每個案例一個獨立的 LibreOffice 使用者設定檔，可平行）
"""
import json, os, subprocess, sys, tempfile, shutil, datetime
from concurrent.futures import ThreadPoolExecutor
import openpyxl

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BUILD = os.path.join(HERE, "build_oracle.py")
import csv as _csv
PX = float(next(r["value"] for r in _csv.DictReader(open(os.path.join(HERE, "data", "inputs", "in.csv"), encoding="utf-8")) if r["name"] == "px"))   # 現價讀 in.csv，不寫死
_PXS = json.load(open(os.path.join(HERE, "data", "peers_sw_latest.json"), encoding="utf-8"))   # 固定檔名（px_peers.py）：軟體同業 Sens 低／高
TK = json.load(open(os.path.join(HERE, "data", "tokenomics_snapshot_v22.0.json"), encoding="utf-8"))["items"]   # 外部稽核優化 W3-5（2026-11-23）：原讀 v19.0，改讀與 build_oracle.py 同一份 v22.0（IF_OpexGW 四世代基準值相同）
GN = {"h100": "Hopper H100", "gb200": "GB200 NVL72", "gb300": "GB300 NVL72", "vr200": "VR200 NVL72"}
OX = {g: round(TK["IF_OpexGW"]["values"][n]["基準"], 4) for g, n in GN.items()}

Q2UN = 4.166   # v0.6.1：Q2 未分攤費用＝10-Q 分部利潤合計 11.596 − Q2 營業利益 7.430（Q!I20；v0.6.0 推估值 3.514）
# (標籤, 設定說明, 低覆寫, 高覆寫)
CASES = [
    ("新增產能每 MW 年收入（×係數）", "×0.9／×1.2（只乘評價日之後）", {"k_adj": 0.9}, {"k_adj": 1.2}),
    ("併網速度（三情境）", "×0.8／×1.2", {"pace_A": 4000 * 0.8, "pace_B": 3400 * 0.8, "pace_C": 1200 * 0.8}, {"pace_A": 4000 * 1.2, "pace_B": 3400 * 1.2, "pace_C": 1200 * 1.2}),
    ("合約容量上限（三情境）", "×0.9／×1.1", {"cap_A": 9017 * 0.9, "cap_B": 9017 * 0.9, "cap_C": 6564 * 0.9}, {"cap_A": 9017 * 1.1, "cap_B": 9017 * 1.1, "cap_C": 6564 * 1.1}),
    ("建設延誤（三情境）", "全部 0 月／各加 6 月", {"delay_A": 0, "delay_B": 0, "delay_C": 0}, {"delay_A": 6, "delay_B": 9, "delay_C": 12}),
    ("AI 折舊年限", "5／7 年", {"life_ai": 5}, {"life_ai": 7}),
    ("AI 每 MW 營運費用", "×0.8／×1.2", {f"ox_{g}": v * 0.8 for g, v in OX.items()}, {f"ox_{g}": v * 1.2 for g, v in OX.items()}),
    ("未起租租約期限", "15／19 年", {"lease_term": 15}, {"lease_term": 19}),
    ("OCI 其他（非 AI）FY2027 年增", "20%／63%（基準約 41%＝公司核心運算年增 63% 只套在 CPU 那一塊）", {"gna0": 0.20}, {"gna0": 0.63}),
    ("SaaS 長期年增", "5%／10%", {"gLT_saas": 0.05}, {"gLT_saas": 0.10}),
    ("Software support 長期年增", "−3%／+1%", {"gLT_sup": -0.03}, {"gLT_sup": 0.01}),
    ("「OCI AI 以外」利潤率 m_sw", "−3pt／+3pt", {"m_adj": -0.03}, {"m_adj": 0.03}),
    ("未分攤費用年增", "2%／6%", {"un_g": 0.02}, {"un_g": 0.06}),
    ("客戶出資覆蓋比", "22.2%／37%", {"prepay_cov": 0.222}, {"prepay_cov": 0.37}),
    ("Beta（Blume 調整後）", "1.2／2.0", {"beta": 1.2}, {"beta": 2.0}),
    ("WACC", "−1pt／+1pt", {"wacc_adj": -0.01}, {"wacc_adj": 0.01}),
    ("股權風險溢酬 ERP", "4%／6%", {"erp": 0.04}, {"erp": 0.06}),
    ("稅前債務成本 kd", "7.00%／8.65%（2026-11 新債：2029／2046 票息；v0.4.7）", {"kd": 0.07}, {"kd": 0.0865}),
    ("永續期 RONIC", "＝WACC／WACC＋5pt", {"ronic_adj": 0.0}, {"ronic_adj": 0.05}),
    ("未分攤費用 FY27 Q3–Q4 水準", "Q1 實績 ×1.00（v0.4 原預設）／×1.35", {"un_rr": 1.0}, {"un_rr": 1.35}),
    ("傳統業務倍數", "7.5x／10.5x", {"mult_leg": 7.5}, {"mult_leg": 10.5}),
    ("其餘業務 EBITDA 拆法", "基準（同利潤率）／授權＋支援 85%、成長型由 Q1 推得", {}, {"split_mode": 1}),
    ("未分攤費用 FY2027＝FY2026 × 1.04", "基準（FY26 季均）／FY27＝17.412 × 1.04", {}, {"un_rr": (17.412 * 1.04 - 3.527 - Q2UN) / (2 * 3.527)}),   # v0.6.0：FY27＝Q1 實績 3.527＋Q2 推估 Q2UN＋Q1 × 2 × un_rr
    ("OCI AI 企業價值下限 0（情境 C）", "基準（保留負值）／截為 0", {}, {"ai_floor": 1}),
    ("永續成長率 g", "2%／4%", {"tp_g": 0.02}, {"tp_g": 0.04}),
    ("分部倍數（OCI 與其餘業務）", "×0.8／×1.2", {"mult_adj": 0.8}, {"mult_adj": 1.2}),
    ("DCF 權重", "30%／70%", {"w_dcf": 0.3}, {"w_dcf": 0.7}),
    ("非 AI 資本支出 ÷ 營收", "8%／15%（基準 13%＝FY2024 實績）", {"nonai_cx": 0.08}, {"nonai_cx": 0.15}),
    ("FY2027 資本支出（指引）", "90／95", {"capex_g27": 90}, {"capex_g27": 95}),
    ("稀釋股數加項改另一算法（FY26 10-K 未歸屬 RSU 推估＋選擇權庫藏股法；待 Andy 決定）", "—／0.0785（基準 0.020＝Q2 稀釋 − 基本加權；v0.6.0 J5；Gemini G-A01 第 19 批 A01-orcl-02）", {}, {"opt_dil": 0.076 + 0.005 * (1 - 49.37 / PX)}, "opt_dil"),
]
# v0.4.2：敏感度覆蓋（個股模型原則第 9 節）——In 頁每個有低／高的鍵都要有案例；IF_HoldEcon 四世代同時一案（鍵 he_all）。
# 第 5 欄（可省略）＝Sens 頁「鍵」欄文字；省略時取低／高覆寫的全部鍵。
TKV = "v22.0"   # 外部稽核優化 W3-5（2026-11-23）：與 build_oracle.py 同檔（v22.0；IF_HoldEcon 值與 v21.10 相同）。v0.4.3：IF_HoldEcon 低／高改讀 v21.9 快照；v0.4.5：v21.10（與 build_oracle.py 同檔）
_TK21 = json.load(open(os.path.join(HERE, "data", f"tokenomics_snapshot_{TKV}.json"), encoding="utf-8"))["items"]["IF_HoldEcon"]["values"]
HE = {g: (round(_TK21[n]["低成本"], 4), round(_TK21[n]["高成本"], 4)) for g, n in GN.items()}
CASES += [
    ("IF_HoldEcon 四世代同時（每 MW 年持有成本）", f"Tokenomics {TKV} 低成本／高成本欄（四世代同時；v0.7.0 起只影響 2% 的現貨部分）",
     {f"he_{g}": v[0] for g, v in HE.items()}, {f"he_{g}": v[1] for g, v in HE.items()}, "he_all"),
    ("新增產能每 MW 年收入（公司 RPO 推得）", "11.9／16.0（低＝新舊同價，高＝媒體報導的 OpenAI 合約以設施電力換算）", {"p_new": "=p_rpo_lo"}, {"p_new": "=p_oai_hi"}),
    ("新增產能改用媒體報導的 OpenAI 合約", "—／13.33（約 3,000 億美元、5 年、4.5 GW；未經兩家公司證實）", {}, {"p_new": "=p_oai"}, "p_new"),
    ("新增產能只用 37–60 個月的 RPO 推算", "12.93／—（基準用 13–60 個月兩桶合看）", {"p_new": "=p_rpo"}, {}, "p_new"),
    ("RPO 中非 AI 合約的扣除額", "13–36 個月 27.2／40.7（基準 34.0；十億美元）", {"rpo_na2": 67.9 * 0.4}, {"rpo_na2": 67.9 * 0.6}),
    ("RPO 中非 AI 合約的扣除額加倍（兩桶都加倍）", "—／81.5（基準 40.7；十億美元）", {}, {"rpo_na2": 67.9, "rpo_na": 67.9 * 0.2}, "rpo_na2 rpo_na"),
    ("FY27 下半年與 FY2028 新增產能的設備由客戶自備的比例", "0%／25.9%（基準 20%；高＝公司說的 45 全部落在這段期間）", {"byo_r": 0.0}, {"byo_r": 0.259}),
    ("FY27Q2 末已入帳、還沒連網的 AI 設備（v0.7.1）", "0／48.8（基準 24.6；十億美元；公司沒有拆在建工程對應哪些 MW）", {"pre_open": 0}, {"pre_open": 48.796}),
    ("FY2028 資本支出改回 v0.7.0 舊法", "舊法（FY2028 新增設備的 35% 當作 FY2027 已付，沒有核對指引）／—", {"cx_src": 0}, {}, "cx_src"),
    ("新增產能的設備單價改用公司投資人日的每 GW 370 億美元", "—／37.0（基準 Tokenomics：GB300 32.2、VR200 37.6）", {}, {"cx_gb300": 37.0, "cx_vr200": 37.0}, "cx_gb300 cx_vr200"),
    ("CPU 與 GPU 營收中 AI 的占比", "78%／95%（基準 87%，公司未拆分）", {"ai_shr": 0.78}, {"ai_shr": 0.95}),
    ("舊法對照：全部 MW 借 IREN–Microsoft 合約 9.70", "v0.6.2 的定價法，其他輸入用本版", {"p_src": 0}, {}, "p_src"),
    ("隨需（現貨）占計費產能比例", "0%／5%（基準 2%）", {"od_share": 0.0}, {"od_share": 0.05}),
    ("Q1 末世代占比：H100（差額由 GB300 吸收，合計 100%）", "H100 10%／30%（GB300 35%／15%）", {"om_h100": 0.10, "om_gb300": 0.35}, {"om_h100": 0.30, "om_gb300": 0.15}),
    ("Q1 末世代占比：GB200（差額由 GB300 吸收，合計 100%）", "GB200 45%／70%（GB300 35%／10%）", {"om_gb200": 0.45, "om_gb300": 0.35}, {"om_gb200": 0.70, "om_gb300": 0.10}),
    ("Q1 末世代占比：GB300（差額由 GB200 吸收，合計 100%）", "GB300 10%／35%（GB200 70%／45%）", {"om_gb300": 0.10, "om_gb200": 0.70}, {"om_gb300": 0.35, "om_gb200": 0.45}),
    ("FY2028 新增產能中 GB300 占比", "0%／100%（基準 50%）", {"nm28_gb300": 0.0}, {"nm28_gb300": 1.0}),
    ("FY2029 起新增產能中 GB300 占比", "基準 0%／50%", {}, {"nm29_gb300": 0.5}),
    ("OCI 其他（非 AI）FY2032 年增", "5%／12%", {"gnaLT": 0.05}, {"gnaLT": 0.12}),
    ("Software license 長期年增", "−5%／0%", {"gLT_lic": -0.05}, {"gLT_lic": 0.0}),
    ("Hardware 長期年增", "−3%／+3%", {"gLT_hw": -0.03}, {"gLT_hw": 0.03}),
    ("Services 長期年增", "0%／5%", {"gLT_svc": 0.0}, {"gLT_svc": 0.05}),
    ("預付認列年數", "3 年／基準 5 年", {"prepay_yrs": 3}, {}),
    ("有效稅率", "12.6%／20.5%（基準 17.9%＝FY27 H1；v0.6.0 J7）", {"etr": 0.126}, {"etr": 0.205}),
    ("FY27 Q2 交付 MW（Assumed；將就：缺本季交付 MW）", "350（法說只保證的下限）／1,000（Q1 預告每季約 1 GW）（mw_q2 3,235／3,885；基準 3,735）", {"mw_q2": 2885 + 350}, {"mw_q2": 2885 + 1000}),
    ("新增投資級債利率 r_new（瀑布補缺口的新債）", "7.00%／8.65%（v0.4.7：kd 與 r_new 分開）", {"r_new": 0.07}, {"r_new": 0.0865}),
    ("成長型資本支出提前比例 λ", "20%／50%（v0.4.7）", {"lam": 0.20}, {"lam": 0.50}),
    ("營運資金增加 ÷ 營收增量 nwc_r", "FY2024–FY2026 各年最小／最大（4.6%／33.8%；v0.4.7）", {"nwc_r": 0.457 / (67.357 - 57.399)}, {"nwc_r": 1.500 / (57.399 - 52.961)}),
    ("AI 設備經濟汰換壓力（低於 Tokenomics 區間；Assumed，待 Tokenomics 登錄）", "4 年／—（v0.4.7）", {"life_ai": 4}, {}, "life_ai"),
    ("投資級槓桿上限", "4.0x／5.0x", {"lev_max": 4.0}, {"lev_max": 5.0}),
    ("其餘業務（軟體等）前瞻 EV/EBITDA", f"{_PXS['lo']}x／{_PXS['hi']}x", {"mult_sw": _PXS["lo"]}, {"mult_sw": _PXS["hi"]}),
]
# mult_oci（OCI AI 同業倍數）不列：2026-10-30 重算 4.81x／7.88x 皆 73.2244；v0.4.4（2026-11-04）重算皆 74.6671（變動 0；只進 Val 對照列），豁免理由寫在 Sens 頁說明列。


def run(ovr, tag, tmp):
    d = os.path.join(tmp, tag); os.makedirs(d, exist_ok=True)
    raw = os.path.join(d, "raw.xlsx"); rm = os.path.join(d, "rowmap.json")
    env = dict(os.environ, SENS_OVR=json.dumps(ovr or {"_": 0}), ORCL_ROWMAP=rm)
    subprocess.run([sys.executable, BUILD, raw], check=True, env=env, cwd=os.path.dirname(HERE))
    prof = "file://" + os.path.join(d, "lo_profile")
    for _ in range(3):                                    # v0.4.2：LibreOffice 偶爾沒有輸出檔 → 重試
        subprocess.run(["soffice", f"-env:UserInstallation={prof}", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", os.path.join(d, "out"), raw],
                       check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
        if os.path.exists(os.path.join(d, "out", "raw.xlsx")): break
    R = json.load(open(rm, encoding="utf-8"))
    wb = openpyxl.load_workbook(os.path.join(d, "out", "raw.xlsx"), data_only=True)
    tp = wb["Val"][f"C{R['VAL']['CON']['tp']}"].value
    om = wb["Thesis"][f"G{R['TR']['B']['om']}"].value
    gate = wb["CF"][f"D{R['GATE']}"].value
    assert all(isinstance(x, (int, float)) for x in (tp, om, gate)), (tag, tp, om, gate)
    return {"tp": tp, "om29": om, "gate": gate}


def main():
    jobs = int(sys.argv[sys.argv.index("--jobs") + 1]) if "--jobs" in sys.argv else 4
    tmp = tempfile.mkdtemp(prefix="orcl_sens_")
    try:
        GRID = [(w, g) for w in (-0.01, 0.0, 0.01) for g in (0.02, 0.03, 0.04)]
        tasks = [("base", {})] + [(f"c{i}_{side}", ov) for i, (_, _, lo, hi, *_k) in enumerate(CASES) for side, ov in (("lo", lo), ("hi", hi))] \
            + [(f"g_{i}", {"wacc_adj": w, "tp_g": g}) for i, (w, g) in enumerate(GRID)]
        with ThreadPoolExecutor(jobs) as ex:
            res = dict(zip([t for t, _ in tasks], ex.map(lambda t: run(t[1], t[0], tmp), tasks)))
        out = {"date": datetime.date.today().isoformat(), "base": res["base"], "cases": []}
        for i, (lab, setting, lo, hi, *_k) in enumerate(CASES):
            out["cases"].append({"label": lab, "setting": setting, "lo": res[f"c{i}_lo"], "hi": res[f"c{i}_hi"], "lo_ovr": lo, "hi_ovr": hi,
                                 "key": CASES[i][4] if len(CASES[i]) > 4 else " ".join(dict.fromkeys(list(lo) + list(hi)))})
        out["grid"] = [{"wacc_adj": w, "tp_g": g, "tp": res[f"g_{i}"]["tp"]} for i, (w, g) in enumerate(GRID)]
        json.dump(out, open(os.path.join(HERE, "data", "sens_v04.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        print("base tp", res["base"]["tp"])
        for c in out["cases"]:
            print(f"{c['label']}: {c['lo']['tp']:.2f} / {c['hi']['tp']:.2f}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
