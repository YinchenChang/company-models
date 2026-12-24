"""G3 第 3 條診斷文字（build_recruit.py 讀入 README!A42）。數值一律由公式（E）或 Sens 重跑結果（sj）組字，不寫死；本版（v0.2）數字隨建置更新。
parts(ctx)：ctx 提供 E、T（TEXT 包裝）、Vb（Val 欄位參照）、I（In 頁參照）、RVR（RevDCF 列號）、sc（Sens 案例讀值：鍵→(加權目標價, 上檔, 評等)）、px、co_med、reverse（Sens 反解 dict 或空）。"""


def parts(c):
    E, T, Vb, I, sc = c["E"], c["T"], c["Vb"], c["I"], c["sc"]
    px = c["px"]
    up_ = lambda k: f"{k[1] * 100:+.1f}%"
    fmt = lambda key: ("（Sens 待重算）" if sc(key) is None else f"{sc(key)[0]:,.0f}（{up_(sc(key))}，{sc(key)[2]}）")
    # 越過 −50%（強力放空）的整體 rel_mult：加權目標價對三分部同步改 rel_mult 為線性，用基準（1.00）與低案（0.7）兩點內插
    cross = ""
    b, lo = sc("@base"), sc("@rel_low|聯動")
    if b and lo:
        slope = (b[0] - lo[0]) / 0.3
        m = 1.0 - (b[0] - 0.5 * px) / slope
        cross = f"；三分部 rel_mult 同步由 1.00 降到約 {m:.2f}，加權目標價即越過 −50%（強力放空邊界，約 {0.5 * px:,.0f} 日圓）"
    NM = {"beta|高": "β 高案（1.2）", "beta|低": "β 低案（0.8）", "erp|高": "ERP 高案（6%）", "erp|低": "ERP 低案（4%）", "@cost_prop|聯動": "HR Technology 成本隨營收成長",
          "@rel_low|聯動": "三分部 rel_mult 取 0.7", "@rel_high|聯動": "三分部 rel_mult 取 1.5", "@ps_db|聯動": "同業 P/S 取資料庫最近一季", "fx_fwd|低": "匯率 140", "arpj_shift|低": "ARPJ 年增整體 −5 個百分點"}
    crs = [n for k, n in NM.items() if sc(k) and sc(k)[2] == "強力放空"]
    stay = [n for k, n in NM.items() if sc(k) and sc(k)[2] != "強力放空"]
    rob = ("Sens 中" + "、".join(crs) + "跨進強力放空" if crs else "Sens 所列案例皆未跨進強力放空") + ("；" + "、".join(stay) + "則維持放空。" if stay else "。")
    rv = c.get("reverse") or {}
    rvtxt = f"，或美國 ARPJ 年增整體平移約 {rv['x'] * 100:+.1f} 個百分點（Recon 反解）" if rv else ""
    return [
        "診斷：v0.1 同版修正（2026-11-30 獨立核對必修）已把 HR Technology 與 MMT 的 rel_mult 由 Recruit 全公司歷史相對值改為三分部皆 1.00（全公司被低利潤 Staffing 稀釋，套到高利潤的 HR Technology 等於重複扣一次，違反 README 複製規則 (4)；G3 第 4 條退路，Assumed，區間 0.7–1.5），v0.2 沿用。",
        "本版關卡未觸發（見上列指標，不是營收或利潤基準錯置）。兩個讀數並列：DCF 單獨 ", E(T(f"{Vb('tpdcf')}/{I('px')}-1", "+0.0%;-0.0%")), "（目標價 ", E(T(Vb("tpdcf"), "#,##0")), " 日圓）；Comparable ",
        E(T(Vb("tpcomp"), "#,##0")), " 日圓（", E(T(Vb("upc"), "+0.0%;-0.0%")), "）；加權目標價 ", E(T(Vb("tp"), "#,##0")), " 日圓，上檔 ", E(T(Vb("up"), "+0.0%;-0.0%")), "，評等 ", E(Vb("rec")), "。",
        "Comparable 腿仍遠低於 DCF 的原因：同業中位 P/S 依分部營收加權約 ", E(T(Vb("c_psp"), "0.00")), " 倍（HR Technology ", E(T(I("psm_hrt"), "0.00")), "、Staffing ", E(T(I("psm_stf"), "0.00")), "、MMT ", E(T(I("psm_mmt"), "0.00")),
        "），本公司現行 P/S 約 ", E(T(Vb("c_ps"), "0.00")), " 倍，隱含重估 ", E(T(Vb("c_rr"), "+0%;-0%")),
        "；P/S 只看營收，忽略本公司 HR Technology EBITDA+S 率約 47%（H1 FY2026 47.5%）的結構優勢，同業（SEEK、ZIP、Kanzhun、Info Edge 等）利潤率較低，P/S 與利潤率差無法分離，Comparable 腿在 HR Technology 的可信度低。",
        "結論強度：「放空」的方向由 DCF 與 Comparable 兩法同向支持；評等距「強力放空」邊界（上檔 −50%）只有 ", E(T(f"({Vb('up')}+0.5)*100", "0.0")), " 個百分點（加權目標價 ", E(T(Vb("tp"), "#,##0")), " 對邊界 ", E(T(f"0.5*{I('px')}", "#,##0")), " 日圓），"
        f"屬邊界附近，不是穩健的單點：{rob}",
        f"Sens 對照：三分部同取 0.7 為 {fmt('@rel_low|聯動')}、全公司對分部加權同業 P/S 的歷史中位 {c['co_med']:.3f} 乘在加總上為 {fmt('@rel_co_med|聯動')}、三分部取工具輸出讀數為 {fmt('@rel_json_all|聯動')}、v0.1 修正前口徑為 {fmt('@rel_v01_old|聯動')}{cross}。",
        "反推現價隱含 FY2028–FY2032 營業利益率約 ", E(T(f"RevDCF!B{c['RVR']['m1']}", "0%")), "（模型基準約 ", E(T(f"RevDCF!B{c['RVR']['m0']}", "0%")), f"）{rvtxt}才能支撐現價。",
        "同業價格 ", E(f'COUNTIF(Peers!$E${c["PS0"]}:$E${c["PS0"] + c["PSN"] - 1},"逾期")'), " 列逾期（共 ", str(c["PSN"]), " 列）。發布時以 DCF 讀數與 Comparable 讀數並列，不單看加權結果；評等距邊界近，現價、同業 P/S 或 β 任一更新都可能跨級（重判觸發點：加權目標價低於現價 50% 時改強力放空）。",
    ]
