"""Anthropic v0.1（A4）：融資頁 Funding 與反向模式頁 Reverse，及 Cost 頁的 A4 補充（工作單 A4；規格 D16 r1、D17、D18、D19、D21、D22）。

結構沿用 OpenAI v0.6 builder/p5.py（同名具名範圍：FND_*、RVS_*），差異：
- 自由現金流＝營收淨額（截頂後）− 算力成本（現金）− 非算力成本（不含股權報酬；股權報酬為非現金，加回）；2025 淨損中約 $34B 非現金費用不計（D21）。
- 來源順序（D16 r1；工作單 A4 預設）：①2025 年底現金 → ②2026 已宣布且已交割的股權（v0.1.7.1 起依正式 S-1 Note 4、9、10：Series G 30.2、Series G-2 15.0〔Amazon 5.0、Google 10.0〕、
  Series H 65.2〔含 Google 10.0、Amazon 5.0〕＝110.4；Microsoft $5B 已在 2025 年底現金內，以開關避免重複；v0.1.7 以前 Google G-2 10 視為 Series H 的一部分而未計）→ ③外部資金（補足至最低現金）。
  條件式（Amazon $15B 里程碑、Google $30B 績效、NVIDIA 最高 $10B、AMD 最高 $5B 認股）與 IPO 約 $100B 只列情境；循環信貸 $15B、Broadcom 租賃融資、表外 TPU 融資只列或有。
- 最低現金（D17）＝次年非算力成本（不含股權報酬）× 月數 ÷ 12。
- 回流對照（D18）：策略投資人的投資額 vs 對同一方的算力合約，只列對照、不沖銷。
- Cost 頁補充（chat 端 A3 審查）：逐家合約總額對招股書（WARN）、「逐家錨定招股書金額」敏感度、機房租約租金敏感度、D22 非算力低估量化。
- Reverse（D19）：管理層營收目標 → 所需倍數與反向資金（同一支出）；只被 Checks 引用（test_reverse_not_fed_back）。
Python 只產生結構；數值一律引用 SRC_ANT／Inputs／REV_／COST_ 具名範圍或同簿儲存格（E6：公式不含常數）。
"""
from __future__ import annotations

from a2 import FMT, YC, YEARS, Sheet
from common import put

FMT.update({"開關": "0", "混合": "#,##0.00"})

# 招股書六家合作方 → 本模型合約鍵（Cost 第十一節 tot_*／pay_*）；SRC 鍵與欄（與 a3.PARTNERS 同）
# v0.1.1 U3：逐家對照改用草擬 S-1（WSJ 轉述）數字；SpaceX、AMD 不在 WSJ 轉述的逐家清單內，沿用 v0.1 的招股書（Reuters 轉述）列；Nscale＋Lambda 合計 86 按 MW 比例分攤到兩約。
# 欄：名稱、合約鍵（Cost 第十一節 tot_*／pay_*）、對照金額樣板（{SRC:key}、{INP:key}、«Cost 列鍵»）
PARTNER_MAP = [("Google", "google", "{SRC:cmp_s1_google_111}"), ("Amazon", "aws", "{SRC:cmp_s1_aws_110}"),
               ("Microsoft", "azure", "{SRC:cmp_s1_msft_31}"), ("Broadcom", "broadcom", "{SRC:cmp_s1_broadcom_160}_Lo"),
               ("xAI／SpaceX", "spacex", "{SRC:cmp_spacex_total_prospectus}_Hi"), ("AMD", "amd", "{SRC:cmp_amd_usd_prospectus}_Lo")]
# Nscale、Lambda 兩約合計 86 按 MW 分攤的對照列：列放在 Cost 第十七節之後（附加在表尾，使既有列編號不變）
PARTNER_X = [("Nscale（兩約合計 86 按 MW 分攤）", "nscale", "{SRC:cmp_s1_nscale_lambda_86}*«u2_share_n@$»"),
             ("Lambda（兩約合計 86 按 MW 分攤）", "lambda", "{SRC:cmp_s1_nscale_lambda_86}*«u2_share_l@$»")]
PARTNER_ALL = PARTNER_MAP + PARTNER_X
NVDA_FAMILY = ("azure", "spacex", "nscale", "lambda", "volta", "akamai")     # 以 NVIDIA 晶片為主的合約（D18 間接對照）
LEASE_RENT = [("terawulf", "TeraWulf Hawesville（KY；20 年 $19B；Anthropic 直接承租）", "cmp_terawulf_ky_usd", "lease_term_terawulf"),
              ("riot", "Riot Rockdale（TX；20 年 $9.1B）", "cmp_riot_rockdale_usd", "lease_term_riot"),
              ("hut8", "Hut 8 River Bend（LA；15 年 $7B；經 Fluidstack，可能已含於自建 $50B）", "cmp_hut8_riverbend_usd", "lease_term_hut8")]


def waterfall(S, tag, zh, fcf, inflow, cash25, minref, names=None, note=""):
    """現金瀑布（同 S7 規則）：補足前＝期初＋自由現金流＋股權流入；外部資金＝補足至最低現金；年底＝補足前＋外部資金；累計。
    fcf：記號字串（例如 «fcf»）；inflow：callable(i, c) → 運算式（不含 =）；names：{'ext':…, 'end':…, 'cum':…, 'pre':…}。"""
    names = names or {}
    if inflow is not None:
        S.add(f"{tag}_in", f"股權流入（{zh}）", "$B", lambda i, c: None if i == 0 else "=" + inflow(i, c), note, name=names.get("in"))
    inn = f"+«{tag}_in»" if inflow is not None else ""
    S.add(f"{tag}_pre", f"補足前年底現金（{zh}）", "$B",
          lambda i, c: None if i == 0 else (f"={cash25}+{fcf}{inn}" if i == 1 else f"=«{tag}_end@p»+{fcf}{inn}"), "", name=names.get("pre"))
    S.add(f"{tag}_ext", f"當年外部資金需求（{zh}）", "$B", lambda i, c: None if i == 0 else f"=({minref}-«{tag}_pre»)*({minref}>«{tag}_pre»)", "",
          name=names.get("ext"))
    S.add(f"{tag}_end", f"年底現金（{zh}）", "$B", lambda i, c: f"={cash25}" if i == 0 else f"=«{tag}_pre»+«{tag}_ext»", "", name=names.get("end"))
    S.add(f"{tag}_cum", f"累計外部資金需求（{zh}）", "$B",
          lambda i, c: None if i == 0 else (f"=«{tag}_ext»" if i == 1 else f"=«{tag}_cum@p»+«{tag}_ext»"), "", name=names.get("cum"))


def build(ctx):
    D, wb = ctx.D, ctx.wb
    S, I = D.S, D.I
    years = [I(f"year_{y}") for y in YEARS]
    Y26, months, qpy, capfix = I("year_2026"), I("months_per_year"), I("quarters_per_year"), I("cap_fixed_year")
    idle, mintr = I("idle_share"), I("train_min_share")
    cash25 = S("cash_2025_12_31")
    C, K = ctx.P["a3"]["C"], ctx.P["a3"]["K"]
    kr = K.rows
    from a3 import CT, FAM, U2  # noqa: E402  （合約族與型別）
    only25 = lambda f: [f] + [None] * 5  # noqa: E731
    only26 = lambda f: [None, f] + [None] * 4  # noqa: E731

    # ═════════════════════ Cost 頁補充（A4；chat 端 A3 審查 1、2、4） ═════════════════════
    K.section("十二、逐家合約總額對帳（U3：模型 ÷ 草擬 S-1〔WSJ 轉述〕逐家 − 1；SpaceX、AMD 沿用 v0.1 的招股書列；任一家 |差距| > 門檻 → Checks WARN）")
    for zh, ck, ex in PARTNER_MAP:
        e = D.fill(ex)
        K.add(f"pg_{ck}", f"模型 ÷ S-1 草稿 − 1：{zh}（模型＝第十一節合約總額）", "比例", only25(f"=(«tot_{ck}@$»-({e}))/({e})"), "")
    K.add("pg_max", "逐家 |差距| 最大值", "比例", only25("=MAX(" + ",".join(f"ABS(«pg_{ck}@$»)" for _z, ck, _e in PARTNER_ALL) + ")"),
          "> 門檻（Inputs 0.25）→ WARN；合計對得上是因為各家誤差互相抵銷", name="COST_PartnerGapMax", name_cols="D")

    K.section("十三、敏感度：逐家合約錨定招股書金額（基準不變：GW × 合約價，D10）。付款按同一時程等比例縮放；金額型、GW 型、月費型合約的 GW 隨付款同比例（D10：GW＝金額 ÷ 合約價），Broadcom（雙揭露）GW 不變")
    u2 = I("u2_switch")
    scaled = [ck for _z, ck, _e in PARTNER_ALL if CT[ck][3] in ("amt", "gw", "monthly") and ck not in U2]
    for zh, ck, ex in PARTNER_MAP:
        K.add(f"an_k_{ck}", f"錨定係數：{zh}＝S-1 草稿（或招股書）金額 ÷ 模型合約總額", "倍", only25(f"=({D.fill(ex)})/«tot_{ck}@$»"), "")
    K.add("an_cc", "算力成本（現金；錨定招股書）", "$B",
          lambda i, c: "=«cc»+" + "+".join(f"«pay_{ck}»*(«an_k_{ck}@$»-«C:vr_unit@$»)" for _z, ck, _e in PARTNER_ALL), "", name="COST_ComputeAnchor")
    K.add("an_dcc", "差：錨定 − 基準（算力成本）", "$B", lambda i, c: "=«an_cc»-«cc»", "")
    K.add("an_sup", "供給 GW（錨定）", "GW", lambda i, c: "=«C:sup»+" + "+".join(f"«C:sup_{ck}»*(«an_k_{ck}@$»-«C:vr_unit@$»)" for ck in scaled)
          + f"+{u2}*(" + "+".join(f"«C:sup_{ck}»*(«an_k_{ck}@$»-«C:vr_unit@$»)" for ck in U2) + ")", "Nscale、Lambda 僅在 U2 開關 1（金額型）時隨付款縮放")
    K.add("an_vr", "供給 VR 等值 GW（錨定）", "GW",
          lambda i, c: "=«C:vr_sup»+" + "+".join(f"«C:sup_{ck}»*(«an_k_{ck}@$»-«C:vr_unit@$»)*«C:vrf_{CT[ck][2]}»" for ck in scaled)
          + f"+{u2}*(" + "+".join(f"«C:sup_{ck}»*(«an_k_{ck}@$»-«C:vr_unit@$»)*«C:vrf_{CT[ck][2]}»" for ck in U2) + ")", "")
    K.add("an_cap", "容量上限係數（錨定）", "倍",
          lambda i, c: f"=IF({c}$6<={capfix},«C:vr_unit@$»,MIN(«an_sup»*(1-{idle})*(1-{mintr}),«C:eff»)/«C:eff»)", "有效推論 GW 不變（η 以 2025 校準，2025 不受影響）")
    K.add("an_rev", "營收淨額（錨定；截頂後）", "$B", lambda i, c: "=«R:net»*«an_cap»", "")
    K.add("an_gap_b", "差額（含股權報酬；錨定）", "$B", lambda i, c: "=«an_rev»-«an_cc»-«ncx»-«sbc»", "")
    K.add("an_gap_vr", "每 VR 等值 GW 差額（含股權報酬；錨定）", "$B/GW/年", lambda i, c: "=«an_gap_b»/«an_vr»", "", name="COST_PropGap_VR_Anchor")
    K.add("an_dgap", "差：錨定 − 基準（每 VR 等值 GW 差額）", "$B/GW/年", lambda i, c: "=«an_gap_vr»-«p_gap_vr»", "")
    K.add("an_fcf", "自由現金流（錨定）＝營收淨額 − 算力 − 非算力（不含股權報酬）", "$B", lambda i, c: "=«an_rev»-«an_cc»-«ncx»", "Funding 情境 S4")

    K.section("十四、敏感度：機房租約租金（基準不計，D10 r1 只規定不另計 GW；租金＝總值 ÷ 期間，自 Inputs 起算年）")
    ls = I("lease_start_year")
    for key, zh, sk, tk in LEASE_RENT:
        K.add(f"rent_{key}", f"年租金：{zh}", "$B", lambda i, c, sk=sk, tk=tk: f"={S(sk)}/{I(tk)}*({c}$6>={ls})", "")
    K.add("rent_nexus", "（未計）Nexus Hubbard（TX；首期 500 MW；Google 擔保）：租金未揭露", "$B", [None] * 6, "只揭露園區融資 $15B（SRC_ANT_239），租金找不到 → 不計（不杜撰）")
    K.add("rent", "機房租約租金合計（敏感度）", "$B", lambda i, c: "=" + "+".join(f"«rent_{k}»" for k, *_ in LEASE_RENT), "", name="COST_LeaseRent")
    K.add("rent_gap_vr", "每 VR 等值 GW 差額（含股權報酬；加計租金）", "$B/GW/年", lambda i, c: "=«p_gap_vr»-«rent»/«p_den»", "", name="COST_PropGap_VR_Rent")
    K.add("rent_dgap", "差：加計租金 − 基準", "$B/GW/年", lambda i, c: "=«rent_gap_vr»-«p_gap_vr»", "")

    K.section("十五、D22 量化：2026 非算力成本低估（報導 2026 Q2 隱含調整後非算力費用年化 − 模型；不校準，只作敏感度）")
    K.add("d22_qnc", "報導：2026 Q2 隱含非算力費用（含平台抽成，不含股權報酬）＝營收預測 ×（1 − 算力占營收）− 營業利益預測", "$B",
          only26(f"={S('proj_rev_2026q2_wsj')}*(1-{S('cost_compute_per_rev_2026_q2')})-{S('proj_opinc_2026q2_wsj')}"),
          "SRC_ANT_347（10.9）、052（0.56）、348（0.559）；Interested-party（WSJ 5 月預測；實際營收 >11.5、調整後營業利益為正）")
    K.add("d22_ann", "年化（× 季數）", "$B", only26(f"=«d22_qnc»*{qpy}"), "")
    K.add("d22_model", "模型 2026：非算力（不含股權報酬）＋平台抽成", "$B", only26("=«ncx»+«R:pshare»"), "說明書把抽成列行銷費用；模型自營收扣除 → 比較時加回")
    K.add("d22_under", "隱含低估＝年化 − 模型", "$B", only26("=«d22_ann»-«d22_model»"), "正＝模型 2026 非算力成本偏低", name="COST_D22Under", name_cols="E")
    K.add("d22_alt", "交叉對照：（模型調整後營業利益率 − 報導）× 2026 營收淨額", "$B", only26("=(«adj_oim»-«adj_rep»)*«R:net»"), "利潤率法（同一差距的另一算法）")
    K.add("d22_k", "低估比例＝低估 ÷ 模型 2026 非算力（不含股權報酬）", "倍", only26("=«d22_under»/«ncx»"), "敏感度：2026 起各年非算力成本 ×（1＋本比例）")
    K.add("d22_dncx", "非算力成本增加（敏感度）", "$B", lambda i, c: None if i == 0 else "=«ncx»*«d22_k@E»", "", name="COST_D22DeltaNC")
    K.add("d22_gap_vr", "每 VR 等值 GW 差額（含股權報酬；D22 低估補足）", "$B/GW/年", lambda i, c: "=«p_gap_vr»" if i == 0 else "=«p_gap_vr»-«d22_dncx»/«p_den»", "",
          name="COST_PropGap_VR_D22")
    K.add("d22_dgap", "差：D22 補足 − 基準", "$B/GW/年", lambda i, c: "=«d22_gap_vr»-«p_gap_vr»", "")

    # ═════════════════════ Cost 頁補充（v0.1.1；工作單 20261021 U3–U6） ═════════════════════
    K.section("十六、U2 Nscale＋Lambda 兩約錨定『最高 $86B』：按既有揭露 MW 比例分攤（開關 u2_switch＝1；金額型：付款＝金額 ÷ 期間，GW＝付款 ÷ 合約價）")
    from a3 import U2, U2_TOTAL  # noqa: E402
    mwn, mwl = D.fill(U2["nscale"]["mw"]), D.fill(U2["lambda"]["mw"])
    K.add("u2_share_n", "U2：Nscale 占兩約合計的比例＝Nscale MW ÷（Nscale MW ＋ Lambda MW）", "比例", only25(f"={mwn}/({mwn}+{mwl})"),
          "依兩約既有揭露 MW 比例分攤『最高 86』（工作單 U2）；MW 為 SRC 觀測值（460、350）")
    K.add("u2_share_l", "U2：Lambda 占兩約合計的比例", "比例", only25("=(1-«u2_share_n@$»)"), "")
    s1c = I("s1f_commit_switch")
    K.add("u2_T_n", "U2：Nscale 錨定總額（v0.1.7 起＝正式 S-1 最高 44.6；s1f_commit_switch＝0＝86 × 比例）", "$B",
          only25(f"={s1c}*{S('cmt_s1f_nscale')}+(1-{s1c})*{D.fill(U2_TOTAL)}*«u2_share_n@$»"),
          "v0.1.7 W1(a)：SRC_ANT_455（正式 S-1；上限型沿用 U2 既有規則＝上限全數計入）；舊：Nscale＋Lambda 合計最高 $86B（草擬 S-1，WSJ 轉述）按 MW 比例")
    K.add("u2_T_l", "U2：Lambda 錨定總額（v0.1.7 起＝正式 S-1 約 41.3；s1f_commit_switch＝0＝86 × 比例）", "$B",
          only25(f"={s1c}*{S('cmt_s1f_lambda')}+(1-{s1c})*{D.fill(U2_TOTAL)}*«u2_share_l@$»"), "v0.1.7 W1(a)：SRC_ANT_456")
    for zh, ck, ex in PARTNER_X:
        e = D.fill(ex)
        K.add(f"pg_{ck}", f"模型 ÷ S-1 草稿 − 1：{zh}（模型＝第十一節合約總額）", "比例", only25(f"=(«tot_{ck}@$»-({e}))/({e})"), "逐家對帳補列（U3）")
        K.add(f"an_k_{ck}", f"錨定係數：{zh}＝S-1 草稿金額 ÷ 模型合約總額", "倍", only25(f"=({e})/«tot_{ck}@$»"), "敏感度（錨定）用")

    K.section("十七、U3 承諾總額三口徑並列（草擬 S-1，WSJ 轉述）：雲端付款義務約 450、已鎖定 >600（含 Broadcom 租賃）、含談判中約 750；|差距| > 門檻 → Checks WARN")
    K.add("u3_cloud", "模型：雲端付款義務口徑＝全部新合約加總 − Broadcom 租賃（Cost 第十一節）", "$B", only25("=«tot_all@$»-«tot_broadcom@$»"),
          "雲端算力合約（Google、AWS、Azure、SpaceX、AMD、Nscale、Lambda、Volta、Akamai）；不含 Broadcom 設備租賃、Fluidstack 自建、機房租約")
    K.add("u3_cloud_rep", "報導：雲端運算付款義務（約；未來 7–10 年，多數不可取消）", "$B", only25(f"={S('cmp_s1_cloud_total_450')}"), "SRC（Interested-party）")
    K.add("u3_cloud_gap", "模型 ÷ 報導 − 1（雲端付款義務口徑）", "比例", only25("=(«u3_cloud@$»-«u3_cloud_rep@$»)/«u3_cloud_rep@$»"), "", name="COST_CommitGapCloud", name_cols="D")
    K.add("u3_locked", "模型：已鎖定口徑＝全部新合約加總（含 Broadcom 租賃）", "$B", only25("=«tot_all@$»"), "")
    K.add("u3_locked_rep", "報導：已鎖定承諾（>600；下限）", "$B", only25(f"={S('cmp_s1_locked_600')}"), "SRC（Interested-party）；已含雲端 450 ＋ Broadcom >160 之類")
    K.add("u3_locked_gap", "模型 ÷ 報導 − 1（已鎖定口徑）", "比例", only25("=(«u3_locked@$»-«u3_locked_rep@$»)/«u3_locked_rep@$»"), "", name="COST_CommitGapLocked", name_cols="D")
    K.add("u3_all", "模型：含談判中口徑＝已鎖定口徑 ＋ 談判中新協議（U6 情境金額）", "$B", only25("=«u3_locked@$»+«n_amt@$»"), "")
    K.add("u3_all_rep", "報導：全數成交後的潛在承諾總額（約）", "$B", only25(f"={S('cmp_s1_total_750')}"), "SRC（Interested-party）")
    K.add("u3_all_gap", "模型 ÷ 報導 − 1（含談判中口徑）", "比例", only25("=(«u3_all@$»-«u3_all_rep@$»)/«u3_all_rep@$»"), "", name="COST_CommitGapAll", name_cols="D")
    K.add("u3_big4", "報導逐家可辨識：Google＋AWS＋Microsoft＋Nscale/Lambda 合計", "$B",
          only25(f"={S('cmp_s1_google_111')}+{S('cmp_s1_aws_110')}+{S('cmp_s1_msft_31')}+{S('cmp_s1_nscale_lambda_86')}"), "111＋110＋31＋86")
    K.add("u3_resid_rep", "報導隱含：雲端義務 450 − 逐家可辨識合計＝其他雲端義務（報導未點名）", "$B", only25("=«u3_cloud_rep@$»-«u3_big4@$»"),
          "Derived 殘差：可能含 SpaceX／xAI、AMD、Volta、Akamai 等（推論，報導未列）")
    K.add("u3_resid_model", "模型：SpaceX＋AMD＋Volta＋Akamai 合約總額", "$B", only25("=«tot_spacex@$»+«tot_amd@$»+«tot_volta@$»+«tot_akamai@$»"), "")
    K.add("u3_resid_gap", "模型 ÷ 報導隱含殘差 − 1", "比例", only25("=(«u3_resid_model@$»-«u3_resid_rep@$»)/«u3_resid_rep@$»"), "只對照")
    K.add("u3_bcm_rep", "報導隱含：已鎖定 − 雲端義務＝Broadcom 及其他非雲端義務", "$B", only25("=«u3_locked_rep@$»-«u3_cloud_rep@$»"), "對照報導 Broadcom >160（SRC）")

    K.section("十八、U4 2026 算力支出對照（報導 vs 模型；不校準）：上半年實際近 9、Q3 隱含＝Q3 營收 ÷ 1.70；差距 > 門檻 → WARN")
    K.add("u4_h1", "報導：2026 上半年算力與基礎設施支出（近 9）", "$B", only26(f"={S('cmp_s1_spend_2026_h1')}"), "SRC（Interested-party；口徑未明）")
    K.add("u4_q3", "報導隱含：2026 Q3＝Q3 營收 ÷ 每 $1 算力支出的營收", "$B", only26(f"={S('cmp_s1_spend_2026_q3_derived')}"), "SRC Derived（公式）")
    K.add("u4_q4", "外推：2026 Q4＝Q3 營收 ×（1＋Q4 成長，Inputs，U1 同一假設）÷ 同一比率（舊對照：Q3 報導值已被 S-1/A 取代——營收 SRC_ANT_488、算力 489、調整後利益率 494；本列只作 v0.1.1 舊對照）", "$B",
          only26(f"={S('rev_2026_q3')}*(1+{I('q4_growth')})/{S('rev_per_compute_2026_q3')}"), "假設算力占營收比持平")
    K.add("u4_fy", "報導口徑外推：2026 全年算力與基礎設施支出＝上半年＋Q3＋Q4（舊對照：Q3 報導值已被 S-1/A 取代——營收 SRC_ANT_488、算力 489、調整後利益率 494；本列只作 v0.1.1 舊對照）", "$B", only26("=«u4_h1»+«u4_q3»+«u4_q4»"), "")
    K.add("u4_pay", "模型：2026 合約實付", "$B", only26("=«pay»"), "COST_ContractPay")
    K.add("u4_cc", "模型：2026 算力成本（含自建資本支出）", "$B", only26("=«cc»"), "COST_Compute")
    K.add("u4_own", "　其中自建資本支出（Fluidstack 均攤）", "$B", only26("=«own»"),
          "是否與報導的『算力與基礎設施支出』同口徑未明：報導像損益費用（對照 1.70 營收比），自建資本支出是現金資本支出，折舊才進損益 → 以合約實付為主對照")
    K.add("u4_gap_pay", "模型合約實付 ÷ 報導外推全年 − 1（|差距| > 門檻 → WARN）", "比例", only26("=(«u4_pay»-«u4_fy»)/«u4_fy»"), "", name="COST_SpendGap2026Pay", name_cols="E")
    K.add("u4_gap_cc", "模型算力成本（含自建）÷ 報導外推全年 − 1（|差距| > 門檻 → WARN）", "比例", only26("=(«u4_cc»-«u4_fy»)/«u4_fy»"), "", name="COST_SpendGap2026Cc", name_cols="E")
    K.add("u4_h1m", "對照：模型 2026 合約實付 × 上半年月數 ÷ 12 ÷ 報導上半年 − 1", "比例", only26(f"=(«pay»*{I('h2_months')}/{months}-«u4_h1»)/«u4_h1»"),
          "年內爬坡，上半年應低於全年一半（同第二節 h1_26m）")

    K.section("十九、U5 D22 對照加 Q3：調整後營業利益率 11%；隱含非算力成本（承 v0.1 A4-17 的 Q2 版）")
    K.add("u5_q3m", "報導：2026 Q3 調整後營業利益率 11%（舊對照：Q3 報導值已被 S-1/A 取代——營收 SRC_ANT_488、算力 489、調整後利益率 494；本列只作 v0.1.1 舊對照）", "比例", only26(f"={S('adj_opmargin_2026_q3')}"), "SRC（Interested-party；第二個獲利季）", name="COST_AdjOIMRep2026Q3", name_cols="E")
    K.add("u5_q2m", "報導：2026 Q2（預測 0.559 ÷ 10.9；v0.1 對照）", "比例", only26("=«adj_rep»"), "")
    K.add("u5_gapm", "模型 2026 全年調整後營業利益率 − Q3 報導（百分點）（舊對照：Q3 報導值已被 S-1/A 取代——營收 SRC_ANT_488、算力 489、調整後利益率 494；本列只作 v0.1.1 舊對照）", "比例", only26("=«adj_oim»-«u5_q3m»"), "全年 vs 單季；只對照、不校準", name="COST_AdjOIMGapQ3", name_cols="E")
    K.add("u5_comp", "報導隱含：Q3 算力占營收＝Q3 隱含算力支出 ÷ Q3 營收", "比例", only26(f"={S('cmp_s1_spend_2026_q3_derived')}/{S('rev_2026_q3')}"), "＝1 ÷ 1.70")
    K.add("u5_nc", "報導隱含：Q3 非算力費用（含平台抽成，不含股權報酬）＝Q3 營收 ×（1 − 算力占比 − 調整後營業利益率）", "$B",
          only26(f"={S('rev_2026_q3')}*(1-«u5_comp»-«u5_q3m»)"), "")
    K.add("u5_ann", "年化（× 季數）", "$B", only26(f"=«u5_nc»*{qpy}"), "Q3 單季年化；2026 上半年營收較低，年化偏高 → 另列營收比例法")
    K.add("u5_under", "隱含低估（Q3 年化法）＝年化 − 模型 2026 非算力（不含股權報酬）＋平台抽成", "$B", only26("=«u5_ann»-«d22_model»"),
          "正＝模型 2026 非算力成本偏低；對照 v0.1 的 Q2 版 COST_D22Under", name="COST_D22UnderQ3", name_cols="E")
    K.add("u5_ratio", "報導隱含 Q3 非算力費用占營收", "比例", only26(f"=«u5_nc»/{S('rev_2026_q3')}"), "")
    K.add("u5_mratio", "模型 2026 非算力（不含股權報酬）＋平台抽成 占營收總額", "比例", only26("=«d22_model»/«R:gross»"), "")
    K.add("u5_under2", "隱含低估（營收比例法）＝（報導比例 − 模型比例）× 模型 2026 營收總額", "$B", only26("=(«u5_ratio»-«u5_mratio»)*«R:gross»"),
          "避免單季年化高估全年（2026 營收逐季上升）；與 Q3 年化法形成區間", name="COST_D22UnderQ3Ratio", name_cols="E")

    K.section("二十、U6 情境：談判中新算力協議（最高約 $150B；基準仍只計已簽合約，D16 精神）。GW＝金額 ÷ 期間 ÷ 合約價（VR200 族），起始年起沿用 A3 爬坡")
    r_, k2 = I("ramp_years"), I("arith_k2")
    K.add("n_amt", "談判中新協議金額（最高約；SRC）", "$B", only25(f"={S('cmp_s1_negotiating_150')}"), "未簽約；全數成交＝已鎖定 >600 ＋ 本列 ≈ 750")
    K.add("n_s", "起始年（Inputs，Assumed）", "年", only25(f"={I('neg_start_year')}"), "")
    K.add("n_t", "付款期間（年；Inputs，Assumed 7，5–10）", "年", only25(f"={I('neg_term_years')}"), "")
    K.add("n_w", "Σ 爬坡權重＝（2n − r ＋ 1）÷ 2", "倍", only25(f"=(({'«n_t@$»'}+{'«n_t@$»'})-{r_}+1)/{k2}"), "需期間 ≥ 爬坡年數（Checks）")
    K.add("n_pay", "新協議付款（情境）", "$B",
          lambda i, c: f"=«n_amt@$»/«n_w@$»*MIN({r_},{c}$6-«n_s@$»+1)/{r_}*({c}$6>=«n_s@$»)*({c}$6<«n_s@$»+«n_t@$»)", "金額 ÷ Σ 權重 × 當年權重（同金額型合約）",
          name="COST_NegPay")
    K.add("n_gw", "新增供給 GW（情境）＝付款 ÷ VR200 族合約價", "GW", lambda i, c: "=«n_pay»/«C:price_vr200»", "D10：GW＝金額 ÷ 合約價；2028 起新簽 → VR200 世代（Decision）", name="CMP_NegGW")
    K.add("n_sup", "供給 GW（含新協議）", "GW", lambda i, c: "=«C:sup»+«n_gw»", "")
    K.add("n_vr", "供給 VR 等值 GW（含新協議）", "GW", lambda i, c: "=«C:vr_sup»+«n_gw»*«C:vrf_vr200»", "")
    K.add("n_cap", "容量上限係數（含新協議）", "倍",
          lambda i, c: f"=IF({c}$6<={capfix},«C:vr_unit@$»,MIN(«n_sup»*(1-{idle})*(1-{mintr}),«C:eff»)/«C:eff»)", "有效推論 GW 不變；基準容量未受限時，新增供給不增加營收")
    K.add("n_rev", "營收淨額（含新協議；截頂後）", "$B", lambda i, c: "=«R:net»*«n_cap»", "")
    K.add("n_cc", "算力成本（含新協議）", "$B", lambda i, c: "=«cc»+«n_pay»", "", name="COST_ComputeNeg")
    K.add("n_gap_b", "差額（含股權報酬；含新協議）", "$B", lambda i, c: "=«n_rev»-«n_cc»-«ncx»-«sbc»", "")
    K.add("n_gap_vr", "每 VR 等值 GW 差額（含股權報酬；含新協議）", "$B/GW/年", lambda i, c: "=«n_gap_b»/«n_vr»", "", name="COST_PropGap_VR_Neg")
    K.add("n_dgap", "差：含新協議 − 基準（每 VR 等值 GW 差額）", "$B/GW/年", lambda i, c: "=«n_gap_vr»-«p_gap_vr»", "")
    K.add("n_cov", "覆蓋率（含新協議）＝營收淨額 ÷ 全成本（含股權報酬）", "倍", lambda i, c: "=«n_rev»/(«n_cc»+«ncx»+«sbc»)", "", name="COST_Coverage_Neg")
    K.add("n_fcf", "自由現金流（含新協議）", "$B", lambda i, c: "=«n_rev»-«n_cc»-«ncx»", "Funding 情境 S8")

    K.section("二十一、v0.1.2 對照：Tokenomics v18.0 的 L1_RevGW_PQ_VR200（VR200 每 GW 營收 P × Q；只對照，不回饋任何計算；列放在本節，使既有列編號不變）")
    K.add("pq_base", "TK：VR200 每 GW 營收 P × Q — 第一年（m＝L1_M，2026 Q2 年化；基準）", "$B/GW/年", only26("=TK_L1_RevGW_PQ_VR200"),
          "TK L1_RevGW_PQ_VR200；Q 取實際利用率、P 取需求面有效單價；契約 v18.0：token 帳未閉合，本列是模型產能推算的 Q × 需求面 P", name="COST_TKPQ", name_cols="E")
    K.add("pq_lo", "TK：同上，低（實際利用率 0.30）", "$B/GW/年", only26("=TK_L1_RevGW_PQ_VR200_Lo"), "")
    K.add("pq_hi", "TK：同上，高（實際利用率 0.65）", "$B/GW/年", only26("=TK_L1_RevGW_PQ_VR200_Hi"), "")
    K.add("pq_fy", "TK：同上，m 改用 FY2026（L1_M_FY2026）", "$B/GW/年", only26("=TK_L1_RevGW_PQ_VR200_FY"), "")
    K.add("pq_life", "TK：壽命期年均（第一年 × L1_LTotalDisc；假設 m 不變）", "$B/GW/年", only26("=TK_L1_RevGW_PQ_VR200_Life"), "")
    K.add("pq_led", "TK：token 帳未閉合倍數（模型付費 token ÷ 需求面付費 token；2026 Q2）", "倍", only26("=TK_L1_TokLedger_2026Q2"),
          "契約 v18.0：若誤差全在模型產能側，實際營收約為 P × Q 列 ÷ 本倍數", name="COST_TKTokLedger", name_cols="E")
    K.add("pq_rev_paid", "本模型：營收總額 ÷ 付費推論 VR 等值 GW（有效推論，截頂後；與 TK P × Q 最接近的口徑）", "$B/GW/年",
          lambda i, c: "=«R:gross»/(«C:eff_paid»*«C:cap»*«C:vrf»)", "分母只含付費 token 的 η 有效 GW × VR 等值係數；免費 token 占的 GW 不計入")
    K.add("pq_rev_inf", "本模型：營收總額 ÷ 推論 VR 等值 GW（付費＋免費）", "$B/GW/年", lambda i, c: "=«R:gross»/«C:vr_inf»", "")
    K.add("pq_rev_sup", "本模型：營收總額 ÷ 供給 VR 等值 GW", "$B/GW/年", lambda i, c: "=«R:gross»/«p_den»", "含閒置與研發 GW")
    K.add("pq_rev_net", "本模型：營收淨額 ÷ 供給 VR 等值 GW（命題 1 的分子口徑；COST_PropRev_VR）", "$B/GW/年", lambda i, c: "=«p_rev_vr»", "")
    K.add("pq_r_paid", "TK P × Q ÷ 本模型每付費推論 VR 等值 GW 營收總額（2026）", "倍", only26("=«pq_base»/«pq_rev_paid»"), "1＝兩邊一致", name="COST_TKPQRatio", name_cols="E")
    K.add("pq_r_net", "TK P × Q ÷ 本模型每供給 VR 等值 GW 營收淨額（2026）", "倍", only26("=«pq_base»/«pq_rev_net»"), "口徑差大：供給含閒置、研發；僅供參考")
    K.add("pq_r_adj", "（TK P × Q ÷ 帳未閉合倍數）÷ 本模型每付費推論 VR 等值 GW 營收總額（2026）", "倍", only26("=«pq_base»/«pq_led»/«pq_rev_paid»"),
          "契約 v18.0 的讀法：實際營收約為 P × Q 列 ÷ 帳未閉合倍數；此列為 1 表示模型與該讀法一致")
    K.add("pq_q_model", "本模型：每付費推論 VR 等值 GW 的付費 token（M tok／年）", "M tok/GW/年", lambda i, c: "=«C:tok_paid»/(«C:eff_paid»*«C:cap»*«C:vrf»)", "Q 的模型端對應（η 校準後的有效 GW）")
    K.add("pq_q_tk", "TK：VR200 每 GW 付費 token 實際產出 Q（M tok／年；L1_TokGW_PaidPQ_VR200）", "M tok/GW/年", only26("=TK_L1_TokGW_PaidPQ_VR200"), "實際利用率見 TK_IF_UtilActual（v0.2.6：0.41；低高見 TK_Link；v0.2.5 以前 0.45）")
    K.add("pq_q_ratio", "本模型 Q ÷ TK Q（2026）", "倍", only26("=«pq_q_model»/«pq_q_tk»"), "對照 TK 的帳未閉合倍數 L1_TokLedger_2026Q2")

    K.section("二十二、v0.1.3 U2 新法（chat 端更正工作單公式）：Nscale、Lambda 年付款＝『最高 86』按 MW 比例分攤 ÷ Σ 爬坡權重 × 當年權重（v0.1.1／v0.1.2 的付款路徑不變）；u2_method＝1 時供給 GW 改取揭露容量；列放在本節，使既有列編號不變")
    r_, k2 = I("ramp_years"), I("arith_k2")
    for key in U2:
        q = U2[key]
        s_, e_ = D.fill(q["s"]), D.fill(q["e"])
        tk_ = "u2_T_n" if key == "nscale" else "u2_T_l"
        K.add(f"u2cap_{key}", f"U2 年付款：{CT[key][1].split('（')[0]}＝錨定總額 ÷ Σ 爬坡權重 × 當年權重", "$B",
              lambda i, c, s_=s_, e_=e_, tk_=tk_: (f"=«{tk_}@$»/((({e_}-{s_}+1)+({e_}-{s_}+1)-{r_}+1)/{k2})*MIN({r_},{c}$6-{s_}+1)/{r_}*({c}$6>={s_})*({c}$6<={e_})"),
              "即合約實付（u2_switch＝1）；新舊法付款相同", name=f"COST_U2Cap_{key.capitalize()}")
    for key, nmz in (("nscale", "Nscale"), ("lambda", "Lambda")):
        K.add(f"u2gw_{key}", f"隱含每 GW 年付款（{nmz}）＝峰值年付款 ÷ 揭露容量 GW（對照；通用合約價 12 × 持有比）", "$B/GW/年",
              only25(f"=MAX(«u2cap_{key}@R»)/MAX(«C:sup_{key}_disc@R»)"), "對照用：高於通用合約價 → 金額 86 含揭露 GW 以外的容量或服務", name=f"COST_U2PayPerGW_{nmz}", name_cols="D")
    K.add("u2gw_both", "隱含每 GW 年付款（兩約合計）＝兩約峰值年付款 ÷ 兩約揭露容量", "$B/GW/年",
          only25("=(MAX(«u2cap_nscale@R»)+MAX(«u2cap_lambda@R»))/(MAX(«C:sup_nscale_disc@R»)+MAX(«C:sup_lambda_disc@R»))"), "", name="COST_U2PayPerGW_Both", name_cols="D")
    K.add("ck_u2", "U2 檢查：合約實付 − 年付款列（u2_switch＝1 時；各年絕對差合計；應為 0）", "$B",
          lambda i, c: "=" + I("u2_switch") + "*(" + "+".join(f"ABS(«pay_{k}»-«u2cap_{k}»)" for k in U2) + ")", "")

    K.section("二十三、v0.1.3 持續擴張情境（外部驗收 Priority 3；只作情境，基準仍只計已簽合約）：2029–2030 每年追加算力，變現比例 3 檔（0 無需求／0.5 部分／1 完全）")
    ex_pct, ex_y1, ex_y2 = I("exp_pct"), I("exp_first_year"), I("exp_last_year")
    yrs = "$D$6:$I$6"
    K.add("x_a", "追加合約滿載年付款＝比例 × 當年基準合約付款（追加年內；Inputs）", "$B",
          lambda i, c: f"={ex_pct}*«pay»*({c}$6>={ex_y1})*({c}$6<={ex_y2})", "Assumed（區間 0–60%）；基準模型不追加", name="COST_ExpAdd")
    K.add("x_pay", "追加合約實付（各批依爬坡年數爬坡後加總）", "$B",
          lambda i, c: (f"=SUMPRODUCT(({yrs}<={c}$6)*«x_a@R»*((({c}$6-{yrs}+1)<{r_})*({c}$6-{yrs}+1)+(({c}$6-{yrs}+1)>={r_})*{r_})/{r_})"),
          "各批付款 × MIN(爬坡年數, 已過年數) ÷ 爬坡年數（同金額型合約）；合約價沿用既有", name="COST_ExpPay")
    K.add("x_gw", "追加供給 GW＝追加實付 ÷ VR200 族合約價", "GW", lambda i, c: "=«x_pay»/«C:price_vr200»", "D10：GW＝金額 ÷ 合約價；新簽 → VR200 世代（同 U6）", name="CMP_ExpGW")
    K.add("x_vr", "供給 VR 等值 GW（含追加）", "GW", lambda i, c: "=«C:vr_sup»+«x_gw»*«C:vrf_vr200»", "")
    K.add("x_cc", "算力成本（含追加）", "$B", lambda i, c: "=«cc»+«x_pay»", "", name="COST_ComputeExp")
    for tg, zh, mi in (("n", "無需求", "exp_mon_none"), ("h", "部分變現", "exp_mon_half"), ("f", "完全變現", "exp_mon_full")):
        nmx = {"n": "None", "h": "Half", "f": "Full"}[tg]
        mon = I(mi)
        K.add(f"x{tg}_rev", f"追加營收（{zh}）＝變現比例 × 追加 VR 等值 GW × 當年基準每 VR 等值 GW 營收淨額", "$B",
              lambda i, c, mon=mon: f"={mon}*«x_gw»*«C:vrf_vr200»*«p_rev_vr»", "完全變現＝新增 GW 的每 GW 營收等於當年基準每 VR 等值 GW 營收淨額（工作單）", name=f"REV_ExpAdd{nmx}")
        K.add(f"x{tg}_gap", f"每 VR 等值 GW 差額（含股權報酬；追加情境：{zh}）", "$B/GW/年",
              lambda i, c, tg=tg: f"=(«gap_b»+«x{tg}_rev»-«x_pay»)/«x_vr»", "＝（基準差額 ＋ 追加營收 − 追加實付）÷（基準＋追加 VR 等值 GW）", name=f"COST_PropGap_VR_Exp{nmx}")
        K.add(f"x{tg}_dgap", f"差：追加情境（{zh}）− 基準（每 VR 等值 GW 差額）", "$B/GW/年", lambda i, c, tg=tg: f"=«x{tg}_gap»-«p_gap_vr»", "")
        K.add(f"x{tg}_cov", f"覆蓋率（追加情境：{zh}）", "倍", lambda i, c, tg=tg: f"=(«p_rev»+«x{tg}_rev»)/(«full»+«x_pay»)", "營收淨額 ÷ 全成本（含股權報酬）", name=f"COST_Coverage_Exp{nmx}")
        K.add(f"x{tg}_fcf", f"自由現金流（追加情境：{zh}）", "$B", lambda i, c, tg=tg: f"=«p_rev»+«x{tg}_rev»-«cc»-«x_pay»-«ncx»", "Funding 第十節", name=f"FND_FCF_Exp{nmx}")

    # ═════════════════════ Funding ═════════════════════
    F = Sheet(wb, "Funding", "F", "F", years,
              "Funding — 融資：自由現金流、已到位融資、最低現金與外部資金需求、條件式與 IPO 情境、敏感度情境、或有負債、回流對照（D18）",
              "規格 D16 r1、D17、D18、D21：自由現金流＝營收淨額（截頂後）− 算力成本（現金）− 非算力成本（不含股權報酬；股權報酬非現金，加回）。來源順序：①2025 年底現金 → ②2026 已宣布且已交割的股權 → "
              "③外部資金（新股權、債務或延後承諾；補足至最低現金）。IPO＋同步私募淨額進基準（v0.2.0 B1，區間中點）；其餘條件式不計入基準（情境）；循環信貸與表外融資只列或有。",
              "D–I＝2025–2030；2025 為實際年：只列年底現金（SRC）與自由現金流對照，現金流自 2026 起。$B＝十億美元。")
    F.section("一、自由現金流（A3 交接：COST_GapCash ＋ 股權報酬加回；D21：2025 非現金費用不計）")
    F.add("rev", "營收淨額（截頂後；扣雲端平台抽成）", "$B", lambda i, c: "=«R:net_c»", "REV_NetCapped")
    F.add("cc", "算力成本（現金）＝合約實付＋自建資本支出", "$B", lambda i, c: "=«K:cc»", "COST_Compute")
    F.add("own", "其中：自建資本支出（Fluidstack）", "$B", lambda i, c: "=«K:own»", "COST_OwnedCapex（2026–2028 每年 16.7）")
    F.add("ncx", "非算力成本（不含股權報酬）", "$B", lambda i, c: "=«K:ncx»", "COST_NonCompExSBC")
    F.add("sbc", "股權報酬（非現金；只列示）", "$B", lambda i, c: "=«K:sbc»", "COST_SBC：不耗用現金")
    F.add("gap", "差額（含股權報酬；命題口徑）", "$B", lambda i, c: "=«K:gap_b»", "COST_GapCash（A3 交接的融資缺口起點）")
    F.add("fcf", "自由現金流＝差額＋股權報酬", "$B", lambda i, c: "=«gap»+«sbc»", "＝營收淨額 − 算力成本 − 非算力成本（Checks 恆等式）；2025 欄只對照", name="FND_FCF")
    F.add("ck_fcf", "檢查：自由現金流 −（營收淨額 − 算力 − 非算力）", "$B", lambda i, c: "=«fcf»-(«rev»-«cc»-«ncx»)", "應為 0")
    F.add("fcf_m", "自由現金流率＝自由現金流 ÷ 營收總額（截頂後）", "比例", lambda i, c: "=«fcf»/«R:gross_c»", "對照：管理層燒錢占營收預測 2026 33%、2027 9%（Reverse 第五節）")
    F.add("d21", "D21：2025 淨損中的非現金會計費用（可轉換融資重估；不進現金流）", "$B", only25(f"={S('cost_netloss_2025_noncash_charge')}"), "SRC_ANT_281（說明書）")
    F.add("burn25", "對照：2025 現金燃燒預測（2025-02 版；2025 實際燃燒未揭露）", "$B", only25(f"={S('burn_2025_proj')}"),
          "SRC_ANT_352（3）；2024 實際燃燒 5.6（SRC_ANT_290）；模型 2025 自由現金流見上列 D 欄")

    F.section("二、已到位融資（來源順序 ②；工作單 A4 預設：2026 已宣布且已完成交割者；避免與期初現金、Series H 的 $15B 重複）")
    yr26 = lambda c: f"({c}$6={Y26})"  # noqa: E731
    rsw = I("s1f_round_switch")          # v0.1.7.1 V2：各輪金額改讀正式 S-1（0＝新聞稿 30／65）
    F.add("in_g", "Series G-1／G-2（2026 Q1，30.2；正式 S-1 Note 10；GIC、Coatue 領投；開關 0＝新聞稿 30）", "$B",
          lambda i, c: f"=({rsw}*{S('fund_s1f_series_g_q1')}+(1-{rsw})*{S('fund_series_g_amount')})*{yr26(c)}",
          "SRC_ANT_473（正式 S-1，Verified）；舊：SRC_ANT_302（30）；含 Microsoft、NVIDIA 先前承諾的一部分（金額未揭露）")
    F.add("in_amzg", "Amazon Series G-2 無投票權特別股（2026 Q2，5.0；S-1 Note 10、Note 4：19.3 百萬股 × 259.1364；開關）", "$B", lambda i, c: f"={S('strat_amzn_2026_series_g')}*{I('amzn_seriesg_switch')}*{yr26(c)}",
          "SRC_ANT_319（Amazon 10-Q，Verified；正式 S-1 SRC_ANT_474、476 同一筆）；晚於 Series G 交割 → 另計（Inputs 開關 1）")
    F.add("in_h", "Series H-1／H-2（2026 Q2，65.2；正式 S-1 Note 10；含 Google 10.0、Amazon 5.0〔Note 9〕；開關 0＝新聞稿 65）", "$B",
          lambda i, c: f"=({rsw}*{S('fund_s1f_series_h_q2')}+(1-{rsw})*{S('fund_series_h_amount')})*{yr26(c)}",
          "SRC_ANT_478（正式 S-1，Verified）；舊：SRC_ANT_298（65）；Series G-2 的 15.0（Google 10、Amazon 5）與本輪分開（Note 10）")
    F.add("in_h15", "　其中：雲端業者投資 Google 10.0＋Amazon 5.0（正式 S-1 Note 9；只列示）", "$B",
          lambda i, c: f"=({rsw}*({S('fund_s1f_googl_series_h')}+{S('fund_s1f_amzn_series_h')})+(1-{rsw})*{S('fund_series_h_hyperscaler_component')})*{yr26(c)}",
          "SRC_ANT_480、481；舊：SRC_ANT_300；不另計")
    F.add("in_msft", "Microsoft $5B（2025-11；開關，基準 0＝已在 2025 年底現金內）", "$B", lambda i, c: f"={S('strat_msft_funded')}*{I('msft_2026_switch')}*{yr26(c)}",
          "SRC_ANT_331；規格 D16 r1 列為已到位 → 以期初現金涵蓋，避免重複")
    F.add("in_googl", "Google Series G-2（2026 Q2，38.6 百萬股 × 259.1364≈10.0；S-1 Note 4、10：與 Series H 分開；開關，基準 1＝計入）", "$B",
          lambda i, c: f"={S('fund_s1f_g2_googl_shares')}*{S('fund_s1f_g_price')}/{I('m_to_b')}*{I('googl_upfront_switch')}*{yr26(c)}",
          "SRC_ANT_475 × 477（正式 S-1，Verified）；v0.1.7 以前開關 0（視為 Series H 的 $15B 之一，SRC_ANT_328）→ 原文否定，少算 10")
    F.add("committed", "已到位融資合計", "$B", lambda i, c: "=«in_g»+«in_amzg»+«in_h»+«in_msft»+«in_googl»",
          "基準 2026＝30.2＋5.0＋65.2＋10.0＝110.4（對 S-1 特別股發行收入 110.432，Funding 第十四節）；v0.1.7＝30＋5＋65＝100", name="FND_Committed")
    F.add("tender", "員工股份出售（2026-02，$5–6B）：不計入（現金不進公司；工作單 A4 預設）", "$B", [None] * 6, "SRC_ANT_335、336")
    F.add("raised", "對照：成立以來私募累計 >$125B（招股書草稿）vs 已知各輪加總（E、F、G、H、Amazon 可轉債、Google、Microsoft、Amazon G）", "$B",
          [f"={S('fund_private_raised_cum_2026')}_Lo",
           f"={S('fund_series_e_amount')}+{S('fund_series_f_amount')}+{S('fund_series_g_amount')}+{S('fund_series_h_amount')}+{S('strat_amzn_notes_cum_2025')}"
           f"+{S('strat_googl_cum_2025_03')}+{S('strat_msft_funded')}+{S('strat_amzn_2026_series_g')}*{I('amzn_seriesg_switch')}"
           f"+«in_googl@E»+({I('s1f_round_switch')})*({S('fund_s1f_series_g_q1')}-{S('fund_series_g_amount')}+{S('fund_s1f_series_h_q2')}-{S('fund_series_h_amount')})"] + [None] * 4,
          "D＝招股書下限；E＝已知各輪（不含 2023 年以前各輪，故應 ≥ 招股書下限附近）；只對照")

    F.section("三、條件式融資與 IPO（D16 r1：條件式不計入基準，列情境；v0.2.0 B1：IPO＋同步私募淨額已由 p_ipo_base_switch 計入基準〔第十六節〕）")
    F.add("c_ipo", "IPO 募資（v0.2.0 B1：p_ipo_base_switch＝1 時＝初步招股說明書淨募資〔IPO＋私募〕− RSU 代扣稅款，依 ipo_px 連動；0＝報導約 $100B）", "$B", lambda i, c: f"=({I('p_ipo_base_switch')}*«p_ipo_net@$»+(1-{I('p_ipo_base_switch')})*{S('ipo_raise_size')})*({c}$6={I('ipo_year')})", "SRC_ANT_534、537（初步招股說明書）；舊：SRC_ANT_341（Interested-party）")
    csw = I("s1f_cond_switch")           # v0.1.7.1 V3：條件式額度改讀正式 S-1（0＝v0.1.7）
    F.add("c_amzn", "Amazon 2026 NPA 剩餘額度（依算力交付里程碑，每次 5.0；15.0）", "$B",
          lambda i, c: f"=({csw}*{S('fund_s1f_amzn_npa_rem')}+(1-{csw})*{S('strat_amzn_facility_remaining')})*({c}$6={I('amzn_cond_year')})",
          "SRC_ANT_484（正式 S-1）；舊：SRC_ANT_322（Amazon 10-Q，同值）；以新可轉債提領（屬債務性質）")
    F.add("c_googl", "Google 2026 NPA 剩餘額度（S-1：20.0，與 IPO 認購選擇權最多 10.0 互抵、不相加；開關 0＝v0.1.7 報導 30）", "$B",
          lambda i, c: f"=({I('p_cond_pp_switch')}*{S('pros_googl_npa_rem')}+(1-{I('p_cond_pp_switch')})*({csw}*{S('fund_s1f_googl_npa_rem')}+(1-{csw})*{S('strat_googl_2026_04_conditional')}))*({c}$6={I('googl_cond_year')})",
          "v0.2.0 B2：p_cond_pp_switch＝1 時＝初步招股說明書 10.0（SRC_ANT_564；另 10.0 轉入私募）；SRC_ANT_482（正式 S-1，20）；舊：SRC_ANT_329（報導 30）")
    F.add("c_nvda", "NVIDIA 最高 $10B（已到位金額未揭露）", "$B",
          lambda i, c: f"=(1-{I('p_cond_pp_switch')})*({S('strat_msft_nvda_announce')}-{S('strat_msft_funded')})*({c}$6={I('nvda_cond_year')})", "SRC_ANT_330 − 331；v0.2.0 B2：p_cond_pp_switch＝1 時歸 0（NVIDIA 10.0 併入同步私募 SRC_ANT_527，避免與 B1 重複）")
    F.add("c_amd", "AMD 認股（v0.1.9 最高 $5B；v0.2.0 B2 剩餘 2.5，另 2.5 在私募）", "$B", lambda i, c: f"=({I('p_cond_pp_switch')}*{S('pros_amd_eq_rem')}+(1-{I('p_cond_pp_switch')})*{S('strat_amd_commit')})*({c}$6={I('amd_equity_year')})", "SRC_ANT_565；舊：SRC_ANT_332")
    F.add("c_inbase", "計入基準的條件式（開關 × IPO＋Amazon＋Google＋AMD）", "$B", lambda i, c: f"={I('cond_in_base_switch')}*((1-{I('p_ipo_base_switch')})*«c_ipo»+«c_amzn»+«c_googl»+«c_amd»)",
          "基準開關 0")
    F.add("eq", "計入基準的股權流入＝已到位＋計入基準的條件式＋（v0.2.0 B1）IPO＋私募淨額", "$B", lambda i, c: "=«committed»+«c_inbase»+«p_ipo_base»", "v0.2.0 B1：第十六節 p_ipo_base", name="FND_EquityIn")

    F.section("四、現金與外部資金需求（基準；D17 最低現金；外部資金需求＝年底現金低於最低現金的差額）")
    mcm = I("min_cash_months")
    F.add("min", "最低現金＝次年非算力成本（不含股權報酬）× 月數 ÷ 12", "$B",
          lambda i, c: (f"=Cost!{YC[i + 1]}{kr['ncx']}*{mcm}/{months}" if i < 5 else f"=«K:ncx»*{mcm}/{months}"),
          "D17：Inputs 6 個月（3–12）；2030 無次年 → 用 2030 本年。v0.1.7.1 V4：模型最低現金（次年非算力成本 × 6 個月，Assumed 3–12）高於 S-1 信用額度契約下限 5.0（自 2026-12-31 季末起，SRC_ANT_486）；A&R 循環額度 15.0 照 D16 只列或有（第六節、第十四節）", name="FND_MinCash")
    F.add("open", "期初現金（來源順序 ①）", "$B", lambda i, c: None if i == 0 else (f"={cash25}" if i == 1 else "=«end@p»"),
          "2026＝2025 年底現金 20.28（SRC_ANT_305）；之後＝前一年年底現金", name="FND_CashOpen")
    F.add("pre", "補足前年底現金＝期初＋自由現金流＋股權流入", "$B", lambda i, c: None if i == 0 else "=«open»+«fcf»+«eq»", "")
    F.add("ext", "當年外部資金需求（來源順序 ③）", "$B", lambda i, c: None if i == 0 else "=(«min»-«pre»)*(«min»>«pre»)",
          "新股權、債務或延後承諾（不分種類）", name="FND_ExtNeed")
    F.add("end", "年底現金", "$B", lambda i, c: f"={cash25}" if i == 0 else "=«pre»+«ext»", "2025＝SRC（實際）", name="FND_CashEnd")
    F.add("cum", "累計外部資金需求（命題 2）", "$B", lambda i, c: None if i == 0 else ("=«ext»" if i == 1 else "=«cum@p»+«ext»"), "", name="FND_ExtNeedCum")
    F.add("ck_cash", "檢查：年底現金 −（期初＋自由現金流＋股權流入＋外部資金）", "$B", lambda i, c: None if i == 0 else "=«end»-(«open»+«fcf»+«eq»+«ext»)", "應為 0")
    F.add("room", "現金餘裕＝年底現金 − 最低現金", "$B", lambda i, c: None if i == 0 else "=«end»-«min»",
          "2030 值＝若額外支出（例如 2029 起新簽算力）不早於 2029，2026–2030 可再承擔而不需外部資金的上限（仍受各年餘裕約束）", name="FND_Headroom")
    F.add("flag", "缺口旗標（1＝當年需要外部資金）", "旗標", lambda i, c: None if i == 0 else "=SIGN(«ext»)", "", name="FND_GapFlag")
    F.add("flag_y", "缺口年度標示", "年", lambda i, c: None if i == 0 else f'=IF(«flag»,{c}$6,"")', "")
    F.add("noext", "只靠已到位融資（不另募）的年底現金", "$B", lambda i, c: None if i == 0 else (f"={cash25}+«fcf»+«eq»" if i == 1 else "=«noext@p»+«fcf»+«eq»"),
          "已到位融資能撐到哪一年（可為負）", name="FND_CashNoExt")
    F.add("noext_y", "只靠已到位融資：低於最低現金的年度標示", "年", lambda i, c: None if i == 0 else f'=IF(«noext»<«min»,{c}$6,"")', "")
    F.add("peak_y", "峰值年度標示（當年外部資金需求＝最大且 > 0）", "年",
          lambda i, c: None if i == 0 else f'=IF(AND(«flag»,«ext»=MAX(«ext@R»)),{c}$6,"")', "")
    F.add("s_first", "首次缺口年（無則「無」）", "年", only25('=IF(COUNT(«flag_y@R»),MIN(«flag_y@R»),"無")'), "", name="FND_FirstGapYear", name_cols="D")
    F.add("s_peak", "單年外部資金需求峰值", "$B", only25("=MAX(«ext@R»)"), "", name="FND_ExtNeedPeak", name_cols="D")
    F.add("s_peak_y", "峰值年", "年", only25('=IF(COUNT(«peak_y@R»),MIN(«peak_y@R»),"無")'), "", name="FND_PeakYear", name_cols="D")
    F.add("s_trough", "只靠已到位融資的現金谷底（2026–2030 最小值）", "$B", only25("=MIN(«noext@R»)"), "負＝需外部資金補到 0 以上的金額（不含最低現金）",
          name="FND_CashNoExtTrough", name_cols="D")
    F.add("s_noext_first", "只靠已到位融資：首次低於最低現金年", "年", only25('=IF(COUNT(«noext_y@R»),MIN(«noext_y@R»),"無")'), "")

    F.section("五、情境（同一規則；基準開關不影響情境列）：S1 IPO、S2 條件式、S3 全部、S4 逐家錨定招股書／S-1 草稿、S5 機房租金、S6 D22 非算力補足、S7 S4＋S5＋S6 合併、S8 談判中新協議（U6）")
    mn = "«min»"
    waterfall(F, "s1", "S1：＋IPO（v0.2.0：IPO＋私募淨額已進基準，本情境與基準只差超額配售淨額，本列不含；開關 0 時為報導約 $100B）", "«fcf»", lambda i, c: "«committed»+«c_ipo»", cash25, mn, dict(cum="FND_ExtNeedCumIPO", end="FND_CashEndIPO"))
    waterfall(F, "s2", "S2：＋條件式（Amazon、Google、NVIDIA、AMD）", "«fcf»", lambda i, c: "«committed»+«p_ipo_base»+«c_amzn»+«c_googl»+«c_nvda»+«c_amd»", cash25, mn,
              dict(cum="FND_ExtNeedCumCond"))
    waterfall(F, "s3", "S3：＋IPO（不含超額配售淨額）＋條件式（NVIDIA 視為 IPO 基石，不另計）", "«fcf»", lambda i, c: "«committed»+«c_ipo»+«c_amzn»+«c_googl»+«c_amd»", cash25, mn,
              dict(cum="FND_ExtNeedCumAll", end="FND_CashEndAll"))
    waterfall(F, "s4", "S4：逐家錨定招股書金額", "«K:an_fcf»", lambda i, c: "«eq»", cash25, mn, dict(cum="FND_ExtNeedCumAnchor"),
              "自由現金流改用 Cost 第十三節（算力成本、容量上限、營收連動）")
    waterfall(F, "s5", "S5：加計機房租約租金", "(«fcf»-«K:rent»)", lambda i, c: "«eq»", cash25, mn, dict(cum="FND_ExtNeedCumRent"), "Cost 第十四節")
    waterfall(F, "s6", "S6：D22 非算力成本補足", "(«fcf»-«K:d22_dncx»)", lambda i, c: "«eq»", cash25, mn, dict(cum="FND_ExtNeedCumD22"), "Cost 第十五節")
    waterfall(F, "s7", "S7：S4＋S5＋S6 合併（不利）", "(«K:an_fcf»-«K:rent»-«K:d22_dncx»)", lambda i, c: "«eq»", cash25, mn, dict(cum="FND_ExtNeedCumAdverse"), "")

    F.section("六、或有負債與承諾（D16 r1：只列示，不作資金來源）")
    F.add("cl_rev", "A&R 循環信用額度（15.0；2026-09 擴額、2031-09 到期；正式 S-1）", "$B", only25(f"={S('debt_s1f_revolver')}"),
          "SRC_ANT_485（正式 S-1）；舊：SRC_ANT_306、344（同值）；最低流動性條款 5.0 見第十四節")
    F.add("cl_bcm", "Broadcom 租賃融資（可轉換票據，最高 $42B；IPO 後）", "$B", only25(f"={S('cmp_broadcom_financing_42b')}_Hi"), "SRC_ANT_251（招股書草稿經 Reuters）")
    F.add("cl_spv", "表外 Google TPU 融資 SPV（>$71B；單一來源，未證實）", "$B", only25(f"={S('debt_spv_tpu_financing')}"), "SRC_ANT_307（只有 ZeroHedge 轉述）")
    F.add("cl", "或有負債合計（只列示）", "$B", only25("=«cl_rev»+«cl_bcm»+«cl_spv»"), "不進現金流與外部資金需求", name="FND_Contingent", name_cols="D")
    from a3 import CONTRACTS  # noqa: E402
    ckeys = [k[0] for k in CONTRACTS]
    F.add("after", "合約剩餘承諾（2030 年後應付）＝各新合約總額 − 2025–2030 實付", "$B",
          only25("=(" + "+".join(f"«K:tot_{k}@$»" for k in ckeys) + "+«K:s1u_tot@$»+«K:gadd_tot@$»)-(" + "+".join(f"SUM(«K:pay_{k}@R»)" for k in ckeys) + "+SUM(«K:pay_s1u@R»)+SUM(«K:pay_gadd@R»))"),
          "Cost 第十一節總額（模型）；v0.1.7 起含 S-1 承諾未歸屬餘額與 Google 額外 TPU 情境（第二十五節）；只列示", name="FND_CommitAfter2030", name_cols="D")
    F.add("noncancel", "對照：招股書承諾中不可取消比例（約）", "比例", only25(f"={S('cmp_prospectus_noncancel_share')}"), "SRC_ANT_246；xAI 部分可 90 天取消")

    F.section("七、回流對照（D18；只列對照、不沖銷）：欄位不是年度——D 已到位投資、E 條件式／最高可達（未到位）、F 算力合約總額（招股書）、G 模型 2026–2030 付款、H 已到位 ÷ 模型付款、I（已到位＋條件式）÷ 合約總額")
    F.add("rt_hdr", "表頭", "混合", ["已到位投資", "條件式（未到位）", "合約總額（招股書）", "模型 2026–30 付款", "已到位÷付款", "（到位＋條件）÷合約"], "")

    def paysum(keys):
        return "+".join(f"SUM(Cost!$E${kr['pay_' + k]}:$I${kr['pay_' + k]})" for k in keys)

    ipw, ppw = I("p_ipo_base_switch"), I("p_cond_pp_switch")      # v0.2.0：已到位加同步私募（B1）、條件式改讀（B2）
    rows = [
        ("amzn", "Amazon（可轉債 8＋Series G 5＋Series H 5）", f"={S('strat_amzn_funded_cum_2026h1')}",
         f"={I('s1f_cond_switch')}*{S('fund_s1f_amzn_npa_rem')}+(1-{I('s1f_cond_switch')})*{S('strat_amzn_facility_remaining')}",
         f"={S('cmp_prospectus_amazon')}", "=" + paysum(["aws"]), "既有雲端（2025 前簽）中付 AWS 的部分未拆分，未計入"),
        ("googl", "Google（2025-03 前 ≥3＋2026 Series G-2 10＋Series H 10；v0.2.0 ＋同步私募 10；條件式剩餘 10）", f"={S('strat_googl_cum_2025_03')}+{S('strat_googl_2026_04_upfront')}+{I('s1f_round_switch')}*{S('fund_s1f_googl_series_h')}+{ipw}*{S('pros_pp_google')}",
         f"={ppw}*{S('pros_googl_npa_rem')}+(1-{ppw})*({I('s1f_cond_switch')}*{S('fund_s1f_googl_npa_rem')}+(1-{I('s1f_cond_switch')})*{S('strat_googl_2026_04_conditional')})",
         f"={S('cmp_prospectus_google')}_Lo", "=" + paysum(["google"]), "v0.1.7.1：正式 S-1 Note 4、9、10：G-2 10（SRC_ANT_328 同額）與 Series H 10（SRC_ANT_480）分開；條件式改 S-1 剩餘 20（開關 0＝v0.1.7：13、30）"),
        ("bcm", "Broadcom（v0.2.0 同步私募 1.0；租賃融資最高 42 屬債務）", f"={ipw}*{S('pros_pp_avgo')}", f"={S('cmp_broadcom_financing_42b')}_Hi", f"={S('cmp_prospectus_broadcom')}", "=" + paysum(["broadcom"]),
         "TPU 設備租賃；融資為可轉換票據"),
        ("msft", "Microsoft（2025-11，$5B；v0.2.0 ＋同步私募 1.0；合約改初步招股說明書 47.2）", f"={S('strat_msft_funded')}+{ipw}*{S('pros_pp_msft')}", None,
         f"={I('p_msft_switch')}*{S('cmt_pros_msft')}+(1-{I('p_msft_switch')})*{S('cmp_msft_azure_prospectus')}", "=" + paysum(["azure"]), ""),
        ("nvda", "NVIDIA（v0.1.9：最高 $10B 條件式；v0.2.0：併入同步私募 10.0，條件式 0）", f"={ipw}*{S('pros_pp_nvda')}", f"=(1-{ppw})*({S('strat_msft_nvda_announce')}-{S('strat_msft_funded')})", None, "=" + paysum(NVDA_FAMILY),
         "無直接合約：G＝以 NVIDIA 晶片為主的合約付款（Azure、SpaceX、Nscale、Lambda、Volta、Akamai；與 Microsoft 列重複 Azure）"),
        ("amd", "AMD（v0.1.9：最高 $5B 認股；v0.2.0：同步私募 2.5＋剩餘 2.5）", f"={ipw}*{S('pros_pp_amd')}", f"={ppw}*{S('pros_amd_eq_rem')}+(1-{ppw})*{S('strat_amd_commit')}", f"={S('cmp_amd_usd_prospectus')}_Lo", "=" + paysum(["amd"]), ""),
    ]
    for key, zh, d_, e_, f_, g_, note in rows:
        h_ = f"=«rt_{key}@D»/«rt_{key}@G»" if d_ else None
        i_ = (f"=(«rt_{key}@D»+«rt_{key}@E»)/«rt_{key}@F»" if d_ and e_ else f"=«rt_{key}@D»/«rt_{key}@F»" if d_ else f"=«rt_{key}@E»/«rt_{key}@F»") if f_ else None
        F.add(f"rt_{key}", zh, "混合", [d_, e_, f_, g_, h_, i_], note)
    tk = [r[0] for r in rows]
    F.add("rt_tot", "合計（G 不含 NVIDIA 間接列）", "混合",
          ["=" + "+".join(f"«rt_{k}@D»" for k in tk), "=" + "+".join(f"«rt_{k}@E»" for k in tk), "=" + "+".join(f"«rt_{k}@F»" for k in tk),
           "=" + "+".join(f"«rt_{k}@G»" for k in tk if k != "nvda"), "=«rt_tot@D»/«rt_tot@G»", "=(«rt_tot@D»+«rt_tot@E»)/«rt_tot@F»"],
          "已到位策略投資 ÷ 對同一方 2026–2030 付款", name="FND_RoundTrip", name_cols="DI")

    F.section("八、v0.1.1：U7 2026 上半年非現金費用列示（列放在本節，使既有列編號不變）")
    F.add("nc26", "U7（v0.1.1）：2026 上半年淨損中約 72 為可轉換票據等融資工具重估的非現金費用（不進現金流；只列示）", "$B", only26(f"={S('fin_noncash_2026_h1_s1')}"),
          "SRC（草擬 S-1，WSJ 轉述；Interested-party）；與 D21 同一處理：Funding 一律用現金口徑")
    F.add("nl26", "對照：2026 上半年淨損（草擬 S-1）", "$B", only26(f"={S('fin_netloss_2026_h1_s1')}"), "SRC")
    F.add("nl26r", "　淨損扣除非現金費用後的餘額（含股權報酬等；現金性約數）", "$B", only26("=«nl26»-«nc26»"), "只列示；模型 2026 全年自由現金流見上列 E 欄")
    F.add("nl26s", "　非現金費用占淨損", "比例", only26("=«nc26»/«nl26»"), "")

    F.section("九、情境 S8：談判中新協議約 $150B 全數成交（U6；列放在本節，使既有列編號不變）。同一規則：基準股權流入、營收不因新增供給增加")
    waterfall(F, "s8", "S8：談判中新協議約 $150B 全數成交（U6）", "«K:n_fcf»", lambda i, c: "«eq»", cash25, "«min»", dict(cum="FND_ExtNeedCumNeg", end="FND_CashEndNeg"),
              "Cost 第二十節（新增付款；營收不因新增供給增加）")


    F.section("十、v0.1.3 資金三層（外部驗收 Priority 4）：①營運自由現金流能否自給（不靠任何融資）②加已到位股權（現行基準）③再加條件式與談判中（v0.2.0 起 IPO＋私募已在基準；剩 Amazon、Google、AMD）。列放在本節，使既有列編號不變")
    F.add("l1_open", "第 1 層起算現金（Inputs：1＝計入 2025 年底現金；基準 0＝純營運現金流）", "$B", only25(f"={cash25}*{I('l1_incl_cash')}"),
          "2025 年底現金是過去融資所得 → 第 1 層預設不計", name="FND_L1_OpenCash", name_cols="D")
    F.add("fcf_cum", "自由現金流累計（2026 起）", "$B", lambda i, c: None if i == 0 else ("=«fcf»" if i == 1 else "=«fcf_cum@p»+«fcf»"),
          "營運現金流本身的累計；轉正前的累計負值＝需靠外部提供的資金", name="FND_FCFCum")

    L_IN = {2: "«eq»", 3: "«committed»+«c_ipo»+«c_amzn»+«c_googl»+«c_nvda»+«c_amd»"}
    L_ZH = {1: "①營運自給（無任何融資）", 2: "②加已到位股權（基準）", 3: "③再加條件式與談判中"}

    def layers(pre, zh, fcf, sfx, first_flag):
        """三層資金結果：每層輸出最低現金缺口年度、累計外部資金需求、現金谷底（補足前路徑最小值）。fcf：自由現金流記號；first_flag：自由現金流轉正的運算式。"""
        F.add(f"{pre}_fy", f"自由現金流轉正年標示（{zh}）", "年", lambda i, c: None if i == 0 else f'=IF({first_flag},{c}$6,"")', "")
        F.add(f"{pre}_first", f"營運自由現金流首次轉正年（{zh}；無則「無」）", "年", only25(f'=IF(COUNT(«{pre}_fy@R»),MIN(«{pre}_fy@R»),"無")'),
              "第一個自給年；不代表其後每年皆為正", name=f"FND_FCFFirstPos{sfx}", name_cols="D")
        for n in (1, 2, 3):
            tag = f"{pre}{n}"
            start = "«l1_open@$»" if n == 1 else cash25
            inflow = None if n == 1 else (lambda i, c, n=n: L_IN[n])
            waterfall(F, tag, f"{zh}：{L_ZH[n]}", fcf, inflow, start, "«min»", dict(cum=f"FND_L{n}_ExtNeedCum{sfx}", end=f"FND_L{n}_CashEnd{sfx}"))
            inn = f"+«{tag}_in»" if n > 1 else ""
            F.add(f"{tag}_path", f"補足前現金路徑（不補外部資金；{zh}：{L_ZH[n]}）", "$B",
                  lambda i, c, tag=tag, start=start, inn=inn: None if i == 0 else (f"={start}+{fcf}{inn}" if i == 1 else f"=«{tag}_path@p»+{fcf}{inn}"), "可為負；谷底＝最小值")
            F.add(f"{tag}_fy", f"缺口年標示（{zh}：{L_ZH[n]}）", "年", lambda i, c, tag=tag: None if i == 0 else f'=IF(SIGN(«{tag}_ext»),{c}$6,"")', "")
            F.add(f"{tag}_gy", f"最低現金缺口首次出現年（{zh}：{L_ZH[n]}；無則「無」）", "年", only25(f'=IF(COUNT(«{tag}_fy@R»),MIN(«{tag}_fy@R»),"無")'), "",
                  name=f"FND_L{n}_GapYear{sfx}", name_cols="D")
            F.add(f"{tag}_cf", f"累計外部資金需求（{zh}：{L_ZH[n]}；2026–2030）", "$B", only25(f"=«{tag}_cum@I»"), "", name=f"FND_L{n}_ExtTotal{sfx}", name_cols="D")
            F.add(f"{tag}_tr", f"現金谷底（{zh}：{L_ZH[n]}；補足前路徑 2026–2030 最小值）", "$B", only25(f"=MIN(«{tag}_path@R»)"), "負＝需外部補足的金額（不含最低現金）",
                  name=f"FND_L{n}_Trough{sfx}", name_cols="D")

    layers("lb", "基準", "«fcf»", "", "«rev»>«cc»+«ncx»")
    F.section("十一、v0.1.3 持續擴張情境的資金三層（與 U6 第八節並列；基準不變）：2029–2030 每年追加算力，變現比例 無需求／部分／完全")
    for tg, zh, nmx in (("n", "擴張・無需求", "ExpNone"), ("h", "擴張・部分變現", "ExpHalf"), ("f", "擴張・完全變現", "ExpFull")):
        layers(f"l{tg}", zh, f"«K:x{tg}_fcf»", "_" + nmx, f"«K:p_rev»+«K:x{tg}_rev»>«K:cc»+«K:x_pay»+«K:ncx»")

    # ═════════════════════ Reverse ═════════════════════
    X = Sheet(wb, "Reverse", "X", "X", years,
              "Reverse — 反向模式（D19）：假設管理層營收目標達成，反解所需倍數與反向資金（同一支出）；只作對照，不回饋基準",
              "目標＝各年最新一版公司預測（Interested-party；The Information 2025-11、2026-01 轉述）；2030 無公開目標 → 取正向值（倍數＝1）。本頁只被 Checks 引用（共同規則第 4 節；test_reverse_not_fed_back）。",
              "注意：這些目標都早於 2026 年的實際成長（2026 上半年實際已超過 2026-01 版全年目標），所以多數年度目標低於本模型正向值——倍數 < 1 代表「管理層舊目標比模型保守」。")
    X.section("一、管理層營收目標（只驅動本頁）")
    tg = [f"={I('s1f_cal25_switch')}*{S('rev_s1f_fy2025')}+(1-{I('s1f_cal25_switch')})*{S('rev_2025_recognized')}", f"={S('proj_rev_2026_2026_01')}", f"={S('proj_rev_2027_2026_01')}", f"={S('proj_rev_2028_2025_11')}",
          f"={S('proj_rev_2029_2026_01')}", "=«fwd»"]
    X.add("tgt", "管理層營收目標（總額口徑）", "$B", tg,
          "2025＝實際（SRC_ANT_001）；2026＝18（2026-01，SRC_ANT_368）；2027＝55（2026-01 樂觀，369）；2028＝最高 70（2025-11，362）；2029＝最高 148（2026-01，370）；2030＝無目標，取正向值",
          name="RVS_Target")
    X.add("tgt_g", "目標年增率", "比例", lambda i, c: None if i == 0 else "=(«tgt»-«tgt@p»)/«tgt@p»", "")
    X.add("tgt_old", "對照：2025-02 版 2027 營收（基準 12／樂觀 34.5）", "$B", [None, None, f"={S('proj_rev_2027_base_2025_02')}", None, None, None], "SRC_ANT_359、360")
    X.add("tgt_arr", "對照：2026 年底年化營收（2025-11 目標 20–26；投資人預期 100–120 為下限）", "$B/年",
          [None, f"={S('proj_arr_2026_target_2025_11')}_Hi", f"={S('proj_arr_2026_end_investors')}_Lo", None, None, None], "E＝2025-11 目標上緣；F＝投資人預期下限（年化，非年度營收）")

    X.section("二、正向對照（本模型基準；截頂後）")
    X.add("fwd", "正向營收總額（截頂後）", "$B", lambda i, c: "=«R:gross_c»", "REV_GrossCapped")
    for k, zh in (("sub", "訂閱"), ("api", "API"), ("other", "其他")):
        X.add(f"f_{k}", f"正向{zh}（截頂後）", "$B", lambda i, c, k=k: f"=«R:{k}»*«R:cap»", "各營收線同比例截頂")
    X.add("gap", "差距（目標 − 正向）", "$B", lambda i, c: "=«tgt»-«fwd»", "負＝目標低於正向", name="RVS_Gap")

    X.section("三、所需倍數（相對正向；1＝正向剛好；< 1＝目標低於正向；廣告＝0，D3）")
    X.add("m_api", "只靠 API：API 營收所需倍數", "倍", lambda i, c: "=(«tgt»-«f_sub»-«f_other»)/«f_api»", "", name="RVS_MultAPI")
    X.add("m_sub", "只靠訂閱：訂閱營收所需倍數", "倍", lambda i, c: "=(«tgt»-«f_api»-«f_other»)/«f_sub»", "", name="RVS_MultSub")
    X.add("m_prop", "兩線等比例：共同倍數", "倍", lambda i, c: "=(«tgt»-«f_other»)/(«f_sub»+«f_api»)", "", name="RVS_MultProp")

    X.section("四、反向資金（目標營收＋同一支出；同 S7 規則；只作對照）")
    X.add("net", "營收淨額（目標；平台抽成占比同正向）", "$B", lambda i, c: "=«tgt»*«R:net_c»/«R:gross_c»", "")
    X.add("cc", "算力成本（現金；同正向）", "$B", lambda i, c: "=«K:cc»", "COST_Compute")
    X.add("ncx", "非算力成本（不含股權報酬；同正向，不隨目標放大）", "$B", lambda i, c: "=«K:ncx»", "同 OpenAI v0.6 S5 預設「同一支出」")
    X.add("fcf", "自由現金流（反向）", "$B", lambda i, c: "=«net»-«cc»-«ncx»", "", name="RVS_FCF")
    waterfall(X, "r", "反向", "«fcf»", lambda i, c: "«F:eq»", cash25, "«F:min»", dict(cum="RVS_ExtNeedCum", end="RVS_CashEnd", ext="RVS_ExtNeed"),
              "FND_EquityIn（同基準）；最低現金＝FND_MinCash")

    X.section("五、與管理層說法對照（現金流轉正年、2028 現金流、燒錢占營收）")
    X.add("pos_f", "正向自由現金流 > 0 的年度標示", "年", lambda i, c: None if i == 0 else f'=IF(«F:fcf»>«F:fcf»-«F:fcf»,{c}$6,"")', "")
    X.add("pos_r", "反向自由現金流 > 0 的年度標示", "年", lambda i, c: None if i == 0 else f'=IF(«fcf»>«fcf»-«fcf»,{c}$6,"")', "")
    X.add("pos_sum", "現金流轉正年：管理層（2026-01 版）／正向首年／反向首年", "年",
          [f"={S('proj_cfpos_year_2026_01')}", '=IF(COUNT(«pos_f@R»),MIN(«pos_f@R»),"無")', '=IF(COUNT(«pos_r@R»),MIN(«pos_r@R»),"無")', None, None, None],
          "D＝SRC_ANT_371（2028）；E＝本模型正向；F＝反向", name="RVS_CFPosYear", name_cols="DF")
    X.add("cf28", "2028 自由現金流：管理層（2025-11 版 17）／正向／反向", "$B",
          [f"={S('proj_cf_2028_2025_11')}", "=«F:fcf@G»", "=«fcf@G»", None, None, None], "D＝SRC_ANT_365")
    X.add("burn", "燒錢占營收：管理層預測（2026 33%、2027 9%）vs 正向（−自由現金流 ÷ 營收總額）", "比例",
          [None, f"={S('burn_2026_ratio_proj')}", f"={S('burn_2027_ratio_proj')}", "=-«F:fcf_m@E»", "=-«F:fcf_m@F»", None],
          "E、F＝管理層（SRC_ANT_353、354）；G、H＝本模型 2026、2027")

    for sh in (F, X):
        sh.resolve()
    K.resolve()
    for sh in (F.ws, X.ws):
        sh.column_dimensions["A"].width = 7
        sh.column_dimensions["B"].width = 66
        sh.column_dimensions["C"].width = 12
        for c in YC:
            sh.column_dimensions[c].width = 13
        sh.column_dimensions["K"].width = 80
        sh.freeze_panes = "D7"
    ctx.P["a4"] = dict(F=F, X=X)


def checks(ctx):
    D = ctx.D
    I, S = D.I, D.S
    F, X, K = ctx.P["a4"]["F"], ctx.P["a4"]["X"], ctx.P["a3"]["K"]
    yr = lambda sh, key, a="D": f"{sh.name}!${a}${sh.rows[key]}:$I${sh.rows[key]}"  # noqa: E731
    mx = lambda sh, key, a="D": f"=MAX(MAX({yr(sh, key, a)}),-MIN({yr(sh, key, a)}))"  # noqa: E731
    d = lambda sh, key, col="D": f"{sh.name}!${col}${sh.rows[key]}"  # noqa: E731
    return [
        ("a4_fcf", "自由現金流 −（營收淨額 − 算力 − 非算力）（各年最大絕對差，$B）", mx(F, "ck_fcf"), 0, "tol", "A3 交接：股權報酬加回"),
        ("a4_cash", "年底現金 −（期初＋自由現金流＋股權流入＋外部資金）（2026–2030 最大絕對差）", mx(F, "ck_cash", "E"), 0, "tol", "來源順序恆等式"),
        ("a4_extneg", "外部資金需求 < 0 的年數", f'=COUNTIF({yr(F, "ext", "E")},"<0")', 0, "eq", ""),
        ("a4_mincash", "最低現金 ≤ 0 的年數", f'=COUNTIF({yr(F, "min")},"<=0")', 0, "eq", "D17：月數或非算力成本為負時轉 ERR"),
        ("a4_cum", "累計外部資金需求 2030 − Σ 當年需求", f"={d(F, 'cum', 'I')}-SUM({yr(F, 'ext', 'E')})", 0, "tol", ""),
        ("a4_rvs_iso", "Reverse 被基準頁引用的公式格數（builder 掃描）", ctx.scan["rvs_refs"], 0, "eq", "D19：只作對照、不回饋；tests 每次重驗（test_reverse_not_fed_back）"),
        ("a4_partner", "逐家合約總額：模型 ÷ 招股書 − 1 的最大 |差距|（WARN）", "=COST_PartnerGapMax", I("partner_warn_threshold"), "warn",
         "U3：逐家改對照草擬 S-1（WSJ 轉述）；AMD 模型 77.8 vs 20、SpaceX 120.5 vs 84.5（v0.3.2 起模型採正式 S-1 上限；84.5 是舊草稿）、Broadcom 125.2 vs 160；基準不改（D10），見 Cost 第十三節錨定敏感度"),
        ("a4_committed", "結果：2026 已到位融資（$B）", f"={d(F, 'committed', 'E')}", None, "info", "v0.1.7.1：Series G 30.2＋G-2（Amazon 5.0＋Google 10.0）＋Series H 65.2＝110.4（v0.1.7：100）"),
        ("a4_first", "結果：首次缺口年", "=FND_FirstGapYear", None, "info", "命題 2"),
        ("a4_peak", "結果：單年外部資金需求峰值（$B）", "=FND_ExtNeedPeak", None, "info", ""),
        ("a4_peak_y", "結果：峰值年", "=FND_PeakYear", None, "info", ""),
        ("a4_cum30", "結果：2030 累計外部資金需求（$B；命題 2）", f"={d(F, 'cum', 'I')}", None, "info", ""),
        ("a4_cash30", "結果：2030 年底現金（$B）", f"={d(F, 'end', 'I')}", None, "info", ""),
        ("a4_trough", "結果：只靠已到位融資的現金谷底（$B）", "=FND_CashNoExtTrough", None, "info", ""),
        ("a4_anchor", "敏感度：逐家錨定招股書的 2030 累計外部資金需求 − 基準（$B）", f"=INDEX(FND_ExtNeedCumAnchor,1,6)-{d(F, 'cum', 'I')}", None, "info", ""),
        ("a4_d22", "D22：2026 非算力成本隱含低估（$B；報導 Q2 年化 − 模型）", "=COST_D22Under", None, "info", "不校準"),
        ("a4_rent", "敏感度：機房租約年租金 2030（$B）", "=INDEX(COST_LeaseRent,1,6)", None, "info", "TeraWulf、Riot、Hut 8；Nexus 未揭露"),
        ("a4_rt", "D18：已到位策略投資 ÷ 對同一方 2026–2030 付款", f"={d(F, 'rt_tot', 'H')}", None, "info", "只對照、不沖銷"),
        ("a4_raised", "對照：已知各輪加總 − 招股書私募累計下限 $125B", f"={d(F, 'raised', 'E')}-{d(F, 'raised')}", None, "info", "不含 2023 年以前各輪"),
        ("a4_rvs_cum30", "Reverse：2030 反向累計外部資金需求（$B）", "=INDEX(RVS_ExtNeedCum,1,6)", None, "info", "管理層目標營收＋同一支出"),
        ("a4_rvs_m29", "Reverse：2029 兩線等比例所需倍數", "=INDEX(RVS_MultProp,1,5)", None, "info", "< 1＝管理層目標低於正向"),
        # ── v0.1.1（工作單 20261021）
        ("b1_u1_target", "U1：2026 營收基準（上半年實際＋Q3 實際＋Q4；開關 0＝v0.1）（$B）", "=INDEX(REV_Target,1,2)", None, "info", "D15 r2；基準 16.3＋16.8＋16.8＝49.9"),
        ("b1_u1_q12", "U1 對照：Q1＋Q2 實際（4.73＋11.6）− 草擬 S-1 上半年 16.3（$B；四捨五入差）",
         f"={S('rev_2026_q1')}+{S('rev_2026_q2_actual')}-{S('rev_2026_h1_s1')}", None, "info", "兩份來源互相核對：差 0.03 屬進位"),
        ("b1_u1_q2diff", "U1 對照：Q2 實際 11.6（Implicator）− Euronews 11.5（$B）", f"={S('rev_2026_q2_actual')}-{S('rev_2026_q2_euronews')}", None, "info", "兩個報導值並列登錄，校準採 11.6"),
        ("b1_u2_sum", "U2：Nscale＋Lambda 模型合約總額 − 錨定總額（草擬 S-1『最高 86』；v0.1.7 承諾開關 1 時＝正式 S-1 44.6＋41.3）（開關 1 時應為 0；$B）",
         f"={I('u2_switch')}*(Cost!$D${K.rows['tot_nscale']}+Cost!$D${K.rows['tot_lambda']}-({I('s1f_commit_switch')}*({S('cmt_s1f_nscale')}+{S('cmt_s1f_lambda')})"
         f"+(1-{I('s1f_commit_switch')})*{S('cmp_s1_nscale_lambda_86')}))",
         0, "tol", "工作單 U2：兩約合計錨定 86；v0.1.7 W1(a)：改讀正式 S-1 逐家"),
        ("b1_u2_gwn", "U2：Nscale 模型峰值 GW ÷ 揭露 460 MW", "=CMP_U2GWRatio_Nscale", None, "info", "D10：GW 由金額回推並與揭露對照（不校準）"),
        ("b1_u2_gwl", "U2：Lambda 模型峰值 GW ÷ 揭露 350 MW", "=CMP_U2GWRatio_Lambda", None, "info", ""),
        ("b1_u3_cloud", "U3：模型 ÷ 報導 − 1：雲端付款義務口徑（約 450；|差距| > 25% → WARN）", "=COST_CommitGapCloud", I("commit_warn_threshold"), "warn", "模型＝全部新合約 − Broadcom 租賃"),
        ("b1_u3_locked", "U3：模型 ÷ 報導 − 1：已鎖定口徑（>600；WARN）", "=COST_CommitGapLocked", I("commit_warn_threshold"), "warn", "模型＝全部新合約（含 Broadcom）"),
        ("b1_u3_all", "U3：模型 ÷ 報導 − 1：含談判中口徑（約 750；WARN）", "=COST_CommitGapAll", I("commit_warn_threshold"), "warn", "模型＝已鎖定口徑 ＋ 談判中 150"),
        ("b1_u4_pay", "U4：2026 模型合約實付 ÷ 報導外推全年算力支出 − 1（|差距| > 25% → WARN；不校準；舊對照：Q3 報導已被 S-1/A 實績取代，SRC_ANT_488／489）", "=COST_SpendGap2026Pay", I("spend_warn_threshold"), "warn",
         "報導：上半年近 9＋Q3 隱含（營收 ÷ 1.70）＋Q4 同 Q3"),
        ("b1_u4_cc", "U4：2026 模型算力成本（含自建資本支出）÷ 報導外推全年 − 1（WARN）", "=COST_SpendGap2026Cc", I("spend_warn_threshold"), "warn",
         "自建資本支出 16.7 是現金資本支出，與報導『算力與基礎設施支出』是否同口徑未明"),
        ("b1_u5_m", "U5：模型 2026 全年調整後營業利益率 − Q3 報導 11%（百分點）", "=COST_AdjOIMGapQ3", None, "info", "D22 對照，不校準"),
        ("b1_u5_under", "U5：2026 非算力成本隱含低估（Q3 年化法，$B；v0.1 Q2 版見 a4_d22）", "=COST_D22UnderQ3", None, "info", "承 v0.1 A4-17"),
        ("b1_u5_under2", "U5：2026 非算力成本隱含低估（營收比例法，$B）", "=COST_D22UnderQ3Ratio", None, "info", "與年化法形成區間"),
        ("b1_u6_term", "U6：談判中協議付款期間 < 爬坡年數（Σ 權重公式需 n ≥ r）", f"=IF({I('neg_term_years')}<{I('ramp_years')},1,0)", 0, "eq", ""),
        ("b1_u6_gap30", "U6：含談判中 $150B 的 2030 每 VR 等值 GW 差額（$B/GW/年）", "=INDEX(COST_PropGap_VR_Neg,1,6)", None, "info", "基準 a3_gap30"),
        ("b1_u6_cum", "U6：含談判中 $150B 的 2030 累計外部資金需求（$B）", f"={d(F, 's8_cum', 'I')}", None, "info", "基準 a4_cum30"),
        ("b1_u7_nc", "U7：2026 上半年淨損中非現金費用（不進現金流；$B）", f"={d(F, 'nc26', 'E')}", None, "info", "D21 同一處理"),
        # ── v0.1.2：Tokenomics v18.0 對照（只對照）
        ("c2_tkpq", "v0.1.2：TK L1_RevGW_PQ_VR200（VR200 每 GW 營收 P × Q，2026 第一年；$B/GW/年）", "=COST_TKPQ", None, "info", "只對照，不回饋計算"),
        ("c2_tkpq_r", "v0.1.2：TK P × Q ÷ 本模型 2026 每付費推論 VR 等值 GW 營收總額", "=COST_TKPQRatio", None, "info", "1＝一致；Cost 第二十一節"),
        ("c2_tkled", "v0.1.2：TK token 帳未閉合倍數（L1_TokLedger_2026Q2）", "=COST_TKTokLedger", None, "info", "數值讀 TK_Link（本列 E 欄），說明不寫死倍數；v21.2 起 TK 計價倍數 AL_SpendBasis 為 1.8，token 帳 v0.2.5 約 3.0、v0.2.6（文字資料庫）約 3.2（v19.1 為約 6.4）"),
        # ── v0.1.3 A 段
        ("d1_u2_ck", "v0.1.3 U2 新法：合約實付與『最高 86』年付款列的差（各年最大；$B）", f"=MAX(MAX(Cost!$D${K.rows['ck_u2']}:$I${K.rows['ck_u2']}),-MIN(Cost!$D${K.rows['ck_u2']}:$I${K.rows['ck_u2']}))", 0, "tol", "Cost 第二十二節"),
        ("d1_u2_pgw_n", "v0.1.3 U2：Nscale 隱含每 GW 年付款（$B/GW/年；對照通用合約價）", "=COST_U2PayPerGW_Nscale", None, "info", "chat 端預期約 15–18"),
        ("d1_u2_pgw_l", "v0.1.3 U2：Lambda 隱含每 GW 年付款（$B/GW/年）", "=COST_U2PayPerGW_Lambda", None, "info", ""),
        ("d1_u2_pgw_b", "v0.1.3 U2：兩約合計隱含每 GW 年付款（$B/GW/年）", "=COST_U2PayPerGW_Both", None, "info", ""),
        ("d1_l2_eq", "v0.1.3 資金第 2 層累計外部資金需求 − 基準 FND_ExtNeedCum（2030；$B）", "=FND_L2_ExtTotal-INDEX(FND_ExtNeedCum,1,6)", 0, "tol", "第 2 層即現行基準；Funding 第十節"),
        ("d1_l_order", "v0.1.3 資金三層累計外部資金需求不遞增的違反數（①≥②≥③）", "=(FND_L1_ExtTotal<FND_L2_ExtTotal)+(FND_L2_ExtTotal<FND_L3_ExtTotal)", 0, "eq", "層越多，需補的外部資金越少"),
        ("d1_l1_first", "v0.1.3 營運自由現金流首次轉正年（基準）", "=FND_FCFFirstPos", None, "info", "報告 ① 句使用"),
        ("d1_l1_ext", "v0.1.3 第 1 層（營運自給）累計外部資金需求 2026–2030（$B）", "=FND_L1_ExtTotal", None, "info", "不靠任何融資（含不計 2025 年底現金）"),
        ("d1_l1_tr", "v0.1.3 第 1 層現金谷底（$B）", "=FND_L1_Trough", None, "info", ""),
        ("d1_l2_tr", "v0.1.3 第 2 層現金谷底（$B）", "=FND_L2_Trough", None, "info", "只靠已到位融資"),
        ("d1_l3_tr", "v0.1.3 第 3 層現金谷底（$B）", "=FND_L3_Trough", None, "info", "含條件式（上緣）"),
        ("d1_x_none", "v0.1.3 持續擴張・無需求：2030 每 VR 等值 GW 差額（$B/GW/年）", "=INDEX(COST_PropGap_VR_ExpNone,1,6)", None, "info", "基準 a3_gap30"),
        ("d1_x_half", "v0.1.3 持續擴張・部分變現：2030 每 VR 等值 GW 差額", "=INDEX(COST_PropGap_VR_ExpHalf,1,6)", None, "info", ""),
        ("d1_x_full", "v0.1.3 持續擴張・完全變現：2030 每 VR 等值 GW 差額", "=INDEX(COST_PropGap_VR_ExpFull,1,6)", None, "info", ""),
        ("d1_x_ext", "v0.1.3 持續擴張・無需求：第 2 層累計外部資金需求（$B）", "=FND_L2_ExtTotal_ExpNone", None, "info", "基準 0"),
        ("a4_oai_cum", "OpenAI 並排：2030 累計外部資金需求 Anthropic − OpenAI（$B）", f"={d(F, 'cum', 'I')}-INDEX(OAI_FND_ExtNeedCum,1,6)", None, "info", "OAI_Link（D20）"),
        ("a4_oai_cash", "OpenAI 並排：2030 年底現金 Anthropic − OpenAI（$B）", f"={d(F, 'end', 'I')}-INDEX(OAI_FND_CashEnd,1,6)", None, "info", ""),
    ]
