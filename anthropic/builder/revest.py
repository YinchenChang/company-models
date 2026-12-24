"""RevEst 頁（v0.3.0；Andy 2026-12-24 同意）：2027–2030 營收總額重新估計，取代「API 任務數成長沿用 OpenAI 模型」的舊做法。

三種互相獨立的方法，每種算低、基準、高三個情境：
  一、每月淨增：2026-12 底年化營收 ＋ 每月固定淨增年化 × 月數；全年＝12 個月平均。
  二、客戶拆解：前五大客戶 ＋ 其他年付 10 萬美元以上客戶（家數 × 每家年化支出）＋ 其餘（個人訂閱與小客戶）。只算 2027、2028。
  三、歷史同類公司：2026 Q3 單季 × 同類公司的次年倍數。只算 2027、2028。
2027、2028 取三種方法的中位數；2029、2030 只有方法一能延伸，取 2028 中位數 × 方法一的年增率。
採用情境＝基準 ＋ re_sw_lo ×（低 − 基準）＋ re_sw_hi ×（高 − 基準）。rev_est_switch＝1 時 Revenue 的 2027 起 API 營收＝本頁總額 − 訂閱 − 其他。
方法與查證：docs/reports/20261224_v0.3.0.md。
"""
from __future__ import annotations

SCN = (("lo", "低", "F"), ("base", "基準", "E"), ("hi", "高", "G"))
Y0 = 2                      # YEARS 的索引：2027 起


def build_sheet(ctx, Sheet, years):
    D = ctx.D
    I = D.I
    V = Sheet(ctx.wb, "RevEst", "V", "V", years,
              "RevEst — 2027–2030 營收總額估計（v0.3.0）：每月淨增、客戶拆解、歷史同類公司三種方法，2027–2028 取中位數",
              "取代舊做法（2027 年起 API 任務數成長率沿用 OpenAI 模型）。輸入在 Inputs（re_ 開頭），優先用公司自己的數據；三種方法彼此不共用成長假設。",
              "營收 $B＝十億美元；低、基準、高取 Inputs 的低、值、高欄。2025、2026 仍由實際值決定，本頁留白。")
    K_ = lambda key, col: I(key) if col == "E" else f"Inputs!${col}${D.inp_row(key)}"  # noqa: E731
    mon, qpy, k2, y27 = I("months_per_year"), I("quarters_per_year"), I("arith_k2"), I("year_2027")
    fwd = lambda f: (lambda i, c: None if i < Y0 else f(i, c))  # noqa: E731
    two = lambda f27, f28: [None, None, f27, f28, None, None]  # noqa: E731

    V.section("一、共同起點")
    V.add("q4a", "2026 Q4 年化營收＝Q4 估計 × 4", "$B/年", [f"={I('re_q4_26')}*{qpy}"] + [None] * 5, "只在 D 欄；Q4 估計由 9–11 月年化營收逐月平均推得")
    V.add("top0", "其中：前五大客戶", "$B/年", [f"=«q4a@$»*{I('re_top5_share')}"] + [None] * 5, "招股書：前五大以外占 79%")
    V.add("rest0", "其中：其餘（個人訂閱與小客戶）", "$B/年", [f"=«q4a@$»*(1-{I('re_ent_share')})"] + [None] * 5, "1 − 年付 10 萬美元以上客戶占比")
    V.add("spend0", "其他大客戶每家年化支出", "$M/家", [f"=(«q4a@$»-«top0@$»-«rest0@$»)/({I('re_cust_sep')}+{I('re_cust_add_act')}/{k2})"] + [None] * 5,
          "十億美元 ÷ 千家＝百萬美元／家；分母＝Q4 平均家數（9 月底 ＋ 半季實際新增）")
    for s, zh, col in SCN:
        X = lambda key, col=col: K_(key, col)  # noqa: E731
        V.section(f"二之{ {'lo': '一', 'base': '二', 'hi': '三'}[s] }、{zh}情境")
        V.add(f"m1_{s}", f"方法一 每月淨增（{zh}）", "$B",
              fwd(lambda i, c, X=X: f"={X('re_rr_dec')}+{X('re_add_m')}*({mon}*({c}$6-{y27})+({mon}+1)/{k2})"), "年底年化 ＋ 每月淨增 ×（距 2027 年初的月數平均）")
        V.add(f"n_{s}", f"其他大客戶年中家數（{zh}）", "千家",
              [None, None] + [f"={X('re_cust_sep')}+{X('re_cust_add_q')}*(1+{qpy}*({c}$6-{y27})+{qpy}/{k2})" for c in "FG"] + [None, None], "9 月底家數 ＋ 每季新增 × 季數")
        V.add(f"m2a_{s}", f"方法二之一 前五大客戶（{zh}）", "$B", two(f"={X('re_top5_27')}", f"={X('re_top5_28')}"), "Inputs")
        V.add(f"m2b_{s}", f"方法二之二 其他大客戶（{zh}）", "$B",
              two(f"=«n_{s}»*«spend0@$»*{X('re_spend_g27')}", f"=«n_{s}»*«spend0@$»*{X('re_spend_g27')}*{X('re_spend_g28')}"), "家數 × 每家年化支出")
        V.add(f"m2c_{s}", f"方法二之三 其餘（{zh}）", "$B", two(f"=«rest0@$»*{X('re_rest_27')}", f"=«m2c_{s}@p»*{X('re_rest_28')}"), "")
        V.add(f"m2_{s}", f"方法二 客戶拆解合計（{zh}）", "$B", two(*[f"=«m2a_{s}»+«m2b_{s}»+«m2c_{s}»"] * 2), "")
        V.add(f"m3_{s}", f"方法三 歷史同類公司（{zh}）", "$B",
              two(f"={D.S('rev_s1a_2026q3')}*{X('re_ref1')}", f"=«m3_{s}@p»*{X('re_ref2')}"), "2026 Q3 單季 × 同類公司次年倍數")
        m = [f"«m{j}_{s}»" for j in (1, 2, 3)]
        med = "=" + "+".join(m) + f"-MAX({','.join(m)})-MIN({','.join(m)})"
        V.add(f"rev_{s}", f"營收總額估計（{zh}）", "$B", [None, None, med, med] + [f"=«rev_{s}@p»*«m1_{s}»/«m1_{s}@p»"] * 2,
              "2027、2028＝三法中位數；2029、2030＝前一年 × 方法一年增率", name={"lo": "REV_Est_Lo", "base": "REV_Est_Base", "hi": "REV_Est_Hi"}[s])

    V.section("三、採用值")
    sl, sh = I("re_sw_lo"), I("re_sw_hi")
    V.add("tot", "採用的營收總額估計", "$B", fwd(lambda i, c: f"=«rev_base»+{sl}*(«rev_lo»-«rev_base»)+{sh}*(«rev_hi»-«rev_base»)"),
          "基準 0／0；估值情境 A 取高、C 取低", name="REV_Est")
    V.add("g", "年增率", "比例", fwd(lambda i, c: "=(«tot»-«R:gross@p»)/«R:gross@p»" if i == Y0 else "=(«tot»-«tot@p»)/«tot@p»"), "")
    V.add("q4x", "檢查用：2027 營收 ÷ 2026 Q4 年化", "倍", [None, None, "=«tot»/«q4a@$»"] + [None] * 3, "低於 1 代表全年平均低於年底水準")
    V.add("oldn", "舊做法的 API 任務數（只在 rev_est_switch＝0 時使用）", "十億任務", [None, None] + [
        f"=«D:api_n@p»*(1+{I(f'api_gn_{y}')})*«D:api_b»^({I('api_elast_n')}*({c}$6>={I('elasticity_start_year')}))" for y, c in zip((2027, 2028, 2029, 2030), "FGHI")],
          "前一年任務數 ×（1＋成長率，沿用 OpenAI 模型）× 價格反應")

    V.section("四、跟著營收放大的成本下限（Cost 引用；cost_scale_switch＝1）")
    csw = I("cost_scale_switch")
    fl = lambda col: K_("comp_floor", col)  # noqa: E731
    V.add("cfl", "算力成本占營收總額的下限", "比例", fwd(lambda i, c: f"={csw}*({fl('E')}+{sl}*({fl('G')}-{fl('E')})+{sh}*({fl('F')}-{fl('E')}))"),
          "營收低的情境用較高比例（合約金額攤不開），營收高的情境用較低比例", name="COST_ComputeFloorPct")
    V.add("ncfl", "非算力營運費用（不含股權報酬）占營收總額的下限", "比例", [None, None] + [f"={csw}*{I(f'nc_ratio_{y}')}" for y in (2027, 2028, 2029, 2030)], "Inputs")
    V.add("sbfl", "股權報酬占營收總額的下限", "比例", [None] * 4 + [f"={csw}*{I(f'sbc_ratio_{y}')}" for y in (2029, 2030)], "Inputs；2027、2028 已有既有獎酬攤銷下限")
    V.add("topup", "未簽約補足算力成本＝MAX(0, 下限 × 營收總額 − 合約實付 − 自建資本支出)", "$B", fwd(lambda i, c: "=MAX(«K:pay»-«K:pay»,«cfl»*«R:gross»-«K:pay»-«K:own»)"),
          "已簽合約不夠支撐營收時補到下限", name="COST_ComputeTopUp")
    V.add("topgw", "未簽約補足的供給 GW＝補足金額 ÷ 每 GW 年合約價（VR200 族）", "GW", lambda i, c: "=«C:year»-«C:year»" if i < Y0 else "=«topup»/«C:price_vr200»",
          "付了錢就有對應的算力，計入 Compute 供給", name="CMP_TopUpGW")
    return V


def checks(ctx):
    V = ctx.P["revest"]
    r = V.rows
    return [
        ("re_order", "RevEst：低 ≤ 基準 ≤ 高 違反年數（2027–2030）",
         f"=SUMPRODUCT(--(RevEst!$F${r['rev_lo']}:$I${r['rev_lo']}>RevEst!$F${r['rev_base']}:$I${r['rev_base']}))+SUMPRODUCT(--(RevEst!$F${r['rev_base']}:$I${r['rev_base']}>RevEst!$F${r['rev_hi']}:$I${r['rev_hi']}))",
         0, "eq", "v0.3.0"),
        ("re_match", "RevEst：2027–2030 模型營收總額 − 採用估計（最大絕對差，$B；開關 0 時不比）",
         f"={ctx.D.I('rev_est_switch')}*SUMPRODUCT(ABS(Revenue!$F${ctx.P['a2']['R'].rows['gross']}:$I${ctx.P['a2']['R'].rows['gross']}-RevEst!$F${r['tot']}:$I${r['tot']}))", 0, "tol", "v0.3.0：API 營收為餘額"),
        ("re_q4x", "RevEst：2027 營收 ÷ 2026 Q4 年化", f"=RevEst!$F${r['q4x']}", None, "info", "v0.3.0 防呆：借用成長率造成的低估，用這個比值就看得出來（舊版 1.06）"),
    ]
