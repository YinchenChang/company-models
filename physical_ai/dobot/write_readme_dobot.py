# 由重算後成品產生 physical_ai/dobot/README.md（數字一律讀自 xlsx，不手寫；原則第 10 節第 13、51 條）。build_dobot.py 呼叫。
import os
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))


def write(path, meta, sens, checks):
    wb = openpyxl.load_workbook(path, data_only=True)
    V, P, RD, I, RE, Hs = wb["Val"], wb["PL"], wb["README"], wb["In"], wb["對帳"], wb["Hist"]
    VR, PR, HROW = meta["VR"], meta["PR"], meta["HROW"]
    g = lambda k, c="B": V[f"{c}{VR[k]}"].value
    IN = {I.cell(r, 1).value: r for r in range(4, meta["LAST_IN"] + 1) if I.cell(r, 1).value}
    e = lambda k: I[f"E{IN[k]}"].value
    lo = lambda k: I[f"D{IN[k]}"].value
    hi = lambda k: I[f"F{IN[k]}"].value
    f0 = lambda x: f"{x:,.0f}"; f1 = lambda x: f"{x:,.1f}"; f2 = lambda x: f"{x:,.2f}"; pc = lambda x: f"{x * 100:+.1f}%"; p0 = lambda x: f"{x * 100:.0f}%"
    p1 = lambda x: f"{x * 100:.1f}%"
    name = os.path.basename(path)
    YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}
    def yr(k, s="B", fmt="{:,.1f}"):
        out = []
        for y in YRS:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    pv = lambda k, y, s="B": P[f"{COL[y]}{PR[s][k]}"].value
    base = sens["base_tp"]
    scn = "\n".join(f"| 情境 {s} | {f2(g('dcfr', c))} | {f2(g('cu', c))} | {f2(g('tps', c))} |" for s, c in zip("ABC", "BCD"))
    top = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / base - 1))[:8]
    stbl = "\n".join(f"| {c['drv']} | `{c['key']}` | {f2(c['tp'])} | {pc(c['tp'] / base - 1)} | {f2(c['dcf'])} | {c['rt']} |" for c in top)
    rts = sorted(set(c["rt"] for c in sens["cases"]))
    flips = [c for c in sens["cases"] if c["rt"] != g("rt")]
    ftbl = "\n".join(f"| {c['drv']} | `{c['key']}` | {f2(c['tp'])} | {pc(c['tp'] / base - 1)} | {c['rt']} |" for c in flips) or "| （無：全部案例的估值評等都與基準相同） | | | | |"
    def rvf(r, x):
        if isinstance(x, str): return x
        return p1(x) if r["key"].startswith(("six_dl", "gop", "gm_lt")) else f"{x:.1f} 倍"
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {rvf(r, r['val'])} | {rvf(r, r['base'])} | {r['note']} |" for r in sens["revs"])
    ctbl = "\n".join(f"| `{n}` | {'通過' if rc == 0 else '未通過'}（結束碼 {rc}） | {s.replace('|', '／')} |" for n, s, rc in checks)
    ra = meta["RE"]
    h126 = lambda k: Hs[f"G{HROW[k]}"].value
    six_sh25 = Hs[f"D{HROW['six']}"].value / Hs[f"D{HROW['rev']}"].value
    VERS = RD["A1"].value.split("個股模型 ")[1].split("｜")[0]
    txt = f"""# physical_ai/dobot — 越疆科技 Dobot（深圳市越疆科技股份有限公司，2432.HK）個股模型 {VERS}

{RD['A2'].value}｜build_id `{sens['build_id']}`｜成品 `dist/{name}`（LibreOffice 重算，錯誤值 0）

港交所主板上市（2024-12）。**幣別：** 公司以人民幣申報（國際財務報告準則，合併；金額百萬元人民幣、EPS 人民幣元）；股價、目標價為港元。每股價值先以人民幣計算，再乘以港元／人民幣（HKD=X ÷ CNY=X，2026-11-20：{e('fx_hc'):.4f}）換成港元。所屬線：線 2a 工業機器人（協作；`physical_ai/lines/industrial_robot/`），另涉及線 2b 人形與具身智能（`physical_ai/lines/humanoid/`）。本 README 的數字由 `build_dobot.py` 從重算後的成品讀出產生，不手寫。

**實體 AI 分部比重（第四批補充第 5 點）：** 純機器人公司，五個產品別（六軸協作、四軸協作、複合機器人、具身智能機器人、其他）全屬實體 AI，占營收與占估值皆為 100%（非多角化）；評等主要由六軸協作機器人（線 2a；占 FY2025 營收 {p0(six_sh25)}）的占比與售價、以及全公司費用能否收斂決定，具身智能（線 2b）是情境 A 的主要上行來源。

**本模型適用《高不確定性預估工作原則》（`docs/plan/高不確定性預估工作原則.md`），沒有做的部分（證據邊界）：**
- 已揭露且取得的：FY2024–FY2025 年度業績公告（產品別營收）、FY2023 與半年度財報（資料商轉錄）、2026 上半年產品別營收（媒體轉述中期業績）、2026-06-30 資產負債表（資料商）。**2026 中期業績公告與中期報告原文未取得**，半年度科目未回原文逐項核對。
- 六軸平均售價只有招股書揭露的 2023、2025 年兩點（經媒體轉述）；具身智能機器人的銷量與單價公司未揭露（未找到）；分產品毛利率未取得。FY2027 起的占比、售價、毛利率、費用路徑全為 Assumed，各給區間。
- 未建：融資模組（A 股創業板發行只作尾端敏感度）、分產品毛利率、季度與地區別頁、累計虧損抵稅。
- 目標價點值不可靠，可靠的是結構（見下方「證據邊界」）；現價只取 2026-11-20 收盤，不追較新的價格。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

**證據邊界：** {RD['A8'].value.split('：', 1)[1]}

**一句話：** 越疆是全球協作機器人出貨量前段的中國廠商，2026 上半年營收 {f1(h126('rev'))} 百萬元人民幣（年增約一倍）、毛利率 {p1(Hs[f"G{HROW['gm']}"].value)}，但費用增速更快、仍虧損；帳上淨現金約 {f0(e('cash_v') + e('sti_v') - e('debt_v'))} 百萬元人民幣，每股 {f2(g('ncps'))} 港元、為現價的 {p0(g('ncpx'))}。模型基準（情境 B）營業利益 {g('be')} 轉正，比公司招股書與單一券商預計的 FY2028 晚；DCF 因此只剩淨現金，同業 EV／營收法則給出高於現價的價值，加權結果落在中立區間。

## 估值（評價日 2026-12-31；目標時點約 12 個月；港元）
| 情境 | DCF（推到 12 個月後） | 同業 EV／營收法 | 情境目標價 |
|---|---|---|---|
{scn}

- 加權目標價 **{f2(g('tp'))} 港元**（DCF {f2(g('dcf'))}、同業 EV／營收法 {f2(g('cmp'))}），現價 {f2(e('px'))} 港元（2026-11-20 收盤），上檔 {pc(g('up'))}，估值評等 **{g('rt')}**；收支關卡 {g('gj')}（情境 B FY2026–30 自由現金流扣股利 {f1(g('gate', 'C'))} 百萬元人民幣，為 2026-06-30 淨現金的 {g('cov'):.2f} 倍；FY2030 年底估計淨現金 {f0(g('liq'))}）→ 投資建議 **{g('rec')}**。
- 收支關卡三情境（Val 頁；公式為 `SUM(PL!F..:J..)`，跨頁範圍只寫一次工作表名，數值等於 PL 頁 FY2026–FY2030 五格相加，見下方核對）：A {f1(g('gate', 'B'))}／B {f1(g('gate', 'C'))}／C {f1(g('gate', 'D'))} 百萬元人民幣。
- 方法：DCF 標準版 FCFF（WACC／ke／g／RONIC＝{g('wk')}；β {e('beta'):.2f} 為 Assumed，上市未滿三年、資料商 5 年 β 無值）50%＋同業 EV／營收法 50%。**方法名稱如實：** Comparable 不是本益比法（公司虧損），而是 FY2027 營收 × 同業 EV／營收中位數＋目標時點淨現金；五個產品別同屬機器人整機，用同一組同業，未做分部加總。相對倍數係數 1.00（未調整：上市未滿兩年，缺歷史相對倍數）。
- **Comparable 取用年度：FY2027**（預設）。同業 EV／FY2027 營收：優必選 {e('evs_9880'):.1f} 倍、達明 {e('evs_4585'):.1f} 倍、埃斯頓 {e('evs_002747'):.1f} 倍（三家分母皆用本專案個股模型情境 B 的 FY2027 營收，出處寫在 In 頁；第四批補充第 4 點）、斗山機器人 {e('evs_454910'):.1f} 倍（賣方共識營收；`physical_ai/doosan_robotics` 尚無成品）、Rainbow Robotics {e('evs_277810'):.1f} 倍（本專案模型）；中位數 {e('ms_all'):.1f} 倍。不含韓國的三家中位數 {e('ms_xkr'):.1f} 倍、韓國兩家平均 {e('ms_kr'):.1f} 倍，各列 Sens 案例。宇樹（688836）不在收盤檔（報價日未取得），節卡、遨博未上市，未納入；極智嘉（倉儲 AMR）{e('evs_2590'):.1f} 倍只作對照。
- 情境 C 的 DCF 每股價值為零（明確期營業利益全為負、終值為負，依有限責任取零）；情境 B 的企業價值約為零，DCF 價值幾乎全是淨現金。
- 現價 EV ÷ 情境 B FY2027 營收 {g('pxs'):.1f} 倍（同業中位數的 {g('self'):.2f} 倍）；÷ 賣方共識 FY2027 營收 {g('pxc'):.1f} 倍。三段歸因：DCF {pc(g('a1'))}、未調整 Comparable {pc(g('a2'))}、相對倍數調整 {pc(g('a3'))}。

## 營收分部（公司年度業績公告按產品別揭露；PL 頁三情境，情境 B 摘要，百萬元人民幣）
| 列 | {" | ".join(f"FY{y}" for y in YRS)} |
|---|{"---|" * len(YRS)}
| 六軸銷量（台） | {yr('u6', fmt='{:,.0f}')} |
| 六軸占線模型全球協作裝機 | {yr('s6', fmt='{:.1%}')} |
| 六軸平均售價（萬元／台） | {yr('p6', fmt='{:.2f}')} |
| 六軸協作機器人 | {yr('six')} |
| 四軸協作機器人 | {yr('four')} |
| 複合機器人 | {yr('cmp')} |
| 具身智能機器人 | {yr('emb')} |
| 其他 | {yr('ot')} |
| 合併營收 | {yr('rev')} |
| 毛利率 | {yr('gm', fmt='{:.1%}')} |
| 營業利益 | {yr('op')} |
| 淨利（母公司） | {yr('ni')} |
| EPS（人民幣元） | {yr('eps', fmt='{:.2f}')} |

- FY2023–FY2025 實績（FY2023 產品別未取得，只有合計）；FY2026＝上半年實績＋下半年假設；FY2027 起為模型。FY2025–FY2026 六軸銷量＝營收 ÷ 平均售價（Derived，不是揭露值）。
- 命題模組一：六軸營收＝線模型全球協作裝機（情境 A 讀線高、B 讀基準、C 讀低）× 越疆占比 × 平均售價。命題模組二：具身智能營收＝FY2026 營收 × 全球人形出貨倍數（線模型）× 全尺寸售價指數（線模型，只借斜率）× 相對份額。四軸、複合、其他以成長率自設（線模型無對應變數）。
- 2026 上半年產品別：六軸 {f1(h126('six'))}、四軸 {f1(h126('four'))}、複合 {f1(h126('cmp'))}、具身智能 {f1(h126('emb'))}、其他（殘差）{f1(h126('ot'))}（媒體轉述中期業績）。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 2026 下半年：六軸營收年增 {p0(e('six_h2g_A'))}／{p0(e('six_h2g_B'))}／{p0(e('six_h2g_C'))}（上半年 +110.4%）；具身智能營收 {f0(e('emb_h2_A'))}／{f0(e('emb_h2_B'))}／{f0(e('emb_h2_C'))} 百萬元；四軸 {pc(e('four_h2g'))}、複合 {pc(e('cmp_h2g'))}、其他 {f1(e('oth_h2'))} 百萬元。
- 六軸占比 FY2027 再升 {e('six_d27_A')*100:+.1f}／{e('six_d27_B')*100:+.1f}／{e('six_d27_C')*100:+.1f} 個百分點，FY2028 起每年 {e('six_dl_A')*100:+.1f}／{e('six_dl_B')*100:+.1f}／{e('six_dl_C')*100:+.1f}；六軸均價 FY2026 {pc(e('six_pg26'))}、FY2027 起每年 {pc(e('six_pg_A'))}／{pc(e('six_pg_B'))}／{pc(e('six_pg_C'))}。
- 具身智能相對份額 FY2027 {e('emb_rs27_A'):.1f}／{e('emb_rs27_B'):.1f}／{e('emb_rs27_C'):.1f}，FY2028 起每年 {pc(e('emb_rsg_A'))}／{pc(e('emb_rsg_B'))}／{pc(e('emb_rsg_C'))}；複合 FY2027 年增 {p0(e('cmp_g27_A'))}／{p0(e('cmp_g27_B'))}／{p0(e('cmp_g27_C'))}、FY2028 起 {p0(e('cmp_gl_A'))}／{p0(e('cmp_gl_B'))}／{p0(e('cmp_gl_C'))}；四軸 FY2027 起 {pc(e('four_g'))}。
- 合併毛利率 FY2026 {p1(e('gm_fy26'))}（上半年 47.4%）→ FY2030 起 {p0(e('gm_lt_A'))}／{p0(e('gm_lt_B'))}／{p0(e('gm_lt_C'))}（公司招股書目標 40%–45%）；銷售、行政與研發費用 FY2026 {f0(e('opex_fy26'))} 百萬元，FY2027 起固定部分年增 {p0(e('gop_A'))}／{p0(e('gop_B'))}／{p0(e('gop_C'))}＋變動 {p0(e('vopx'))} × 營收增量（歷史增量費用率 55%–78%，基準大幅低於歷史＝扭虧的必要條件）；其他經營收益 FY2027 起 {p0(e('ooi_r'))} × 營收。
- 現金流：折舊 {p1(e('fc_da'))}、資本支出 FY2026 {f0(e('capex_fy26'))} 百萬元後 {p1(e('fc_cx'))}、營運資金 {p0(e('fc_wc'))} × 營收增量；稅率 {p0(e('tax_w'))}（只對正稅前，累計虧損抵減未建模）。
- 折現：rf {e('rf')*100:.2f}%（中國 10 年期國債，2026-11-05；**逾期**，與其他中國個股模型同值）、ERP {p0(e('erp'))}、CRP {e('crp')*100:.2f}%、β {e('beta'):.2f}（Assumed，區間 {lo('beta'):.1f}–{hi('beta'):.1f}）、g＝MIN(3%, rf)、RONIC＝WACC。評價日股數 {f2(e('sh_v'))} 百萬股（購股權行使價 37.78 港元高於現價，庫藏股法淨增為 0）。淨現金＝現金 {f1(e('cash_v'))}＋短期投資 {f1(e('sti_v'))} − 有息負債 {f1(e('debt_v'))}（2026-06-30；資料商與本模型差約 153 的其他金融資產基準不計，高案計入）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 六軸占比（six_d27、six_dl） | 年報與中報六軸營收、灼識諮詢或 GGII 份額；線模型全球協作裝機 |
| 六軸平均售價（six_pg26、six_pg） | 創業板招股書更新的均價；同業（節卡、遨博）報價 |
| 合併毛利率（gm_fy26、gm_lt） | 半年報毛利率、存貨減值 |
| 費用（opex_fy26、gop、vopx） | 半年報銷售、研發費用與員工數 |
| 具身智能（emb_h2、emb_rs27、emb_rsg） | 半年報具身智能營收、在手訂單轉化 |
| 同業倍數（ms_all） | 優必選、達明、埃斯頓、斗山機器人、Rainbow 的股價與營收 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 證據等級、獨立路徑與方法取捨（高不確定性預估工作原則）
| 關鍵數字 | 證據等級 | 有效獨立路徑 | 說明 |
|---|---|---|---|
| FY2024–FY2025 營收、產品別、淨利 | Verified | 2 | 年度業績公告＋資料商 |
| 2026 上半年營收、產品別、費用 | Verified（轉述） | 2 | 資料商半年度頁＋媒體轉述中期業績，原文未取得 |
| 六軸平均售價 | Interested-party | 1 | 招股書（媒體轉述），只有兩個年度點 |
| 具身智能單價與銷量 | 未找到 | 0 | 只用相對份額，不用絕對值 |
| FY2027 起占比、售價、毛利率、費用 | Assumed | 0 | 邊界外，只給區間與反解 |
| 同業倍數 | Derived | 1 | 5 家、韓國兩家與其他三家差距達數倍到數十倍 |

- **邊界內可說的：** 營收高成長、毛利率穩在四成五上下、費用增速高於營收、每股淨現金為現價的 {p0(g('ncpx'))}。**邊界外：** 扭虧時點與目標價點值；只給區間（情境 C–A：{f2(g('tps', 'D'))}–{f2(g('tps', 'B'))} 港元）與成立條件（反解）。
- **「分不出來」：** 費用收斂的速度（公司計畫與歷史差距極大，屬未發生事件）。**「沒找到」：** 中期報告原文、具身智能單價與銷量、分產品毛利率、2026-11-20 的中國國債殖利率（沿用 11-05 值）。
- **方法取捨（證據強度 ÷ 成本）：** 首選（已做）＝線模型裝機 × 占比 × 售價＋同業 EV／營收＋整本重算反解；次佳（未做，成本低）＝取得中期報告原文與創業板招股書註冊稿，補分產品毛利率與銷量；第三（未做，成本高）＝自建同業歷史相對倍數，替代 rel_k＝1。
- **停損點：** 基準上檔落在中立區間中段，距級距邊界約 {f0(g('dist'))} 個百分點；不再為點值精算。**重判觸發：** FY2026 年度業績（約 2027-03）、A 股註冊與發行、半年報費用率。

## 敏感度（整本重算；Sens 頁；影響最大的 8 項）
| 驅動 | 鍵 | 加權目標價 | 相對基準 | DCF 目標價 | 估值評等 |
|---|---|---|---|---|---|
{stbl}

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。評等翻轉的案例：

| 驅動 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|
{ftbl}

## 反解（整本重算，格點掃描＋線性內插；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

反解值是「目標價＝現價」或評等邊界的點，不是評等門檻本身；其他輸入不變。

## 對帳（線層級變數；xlsx「對帳」頁）
- 讀自 `physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx`「下游取數」：全球協作機器人裝機 `IR.inst.cobot.2025`（實績）與 `IR.inst.cobot.2026`–`2032`（低／基準／高 → 情境 C／B／A）；`IR.payback.cncobot`、`IR.share.china_domestic.2025` 與「輸入」頁 `BODY_COBOT` 只作對照。
- 讀自 `physical_ai/lines/humanoid/dist/20261116_人形機器人單位經濟_v0.1.xlsx`「下游取數」：全球人形出貨 `SHIP_2026`–`SHIP_2032`（低／基準／高）、全尺寸售價 `HUM_PRICE_2026`／`2028`／`2030`／`2035`（只取指數，年度間幾何內插）。各列的來源檔與儲存格寫在「對帳」頁 G 欄。
- 一致性：六軸平均售價 FY2025 為線模型國產協作本體價基準的 {RE[f"D{ra['asp']}"].value:.2f} 倍；FY2025 六軸銷量占線模型 2025 全球協作裝機 {p1(RE[f"D{ra['sh']}"].value)}；FY2026 六軸營收年增比線模型 2026 全球協作裝機年增高 {RE[f"D{ra['cb']}"].value * 100:.1f} 個百分點（以占比上升吸收）。
- {RE[f"A{ra['note']}"].value}

## 與賣方、公司預測的差距（Recon 頁；皆為有利害關係方，只作對照）
- 賣方共識（資料商，7 位分析師，中期業績後）：FY2026 營收 {f0(e('cons_rev26'))}（區間 {f0(lo('cons_rev26'))}–{f0(hi('cons_rev26'))}）、FY2027 {f0(e('cons_rev27'))}；目標價平均 {f2(e('cons_tp'))} 港元（更新於股價約 21 港元時）。模型情境 B：FY2026 {f1(pv('rev', 2026))}、FY2027 {f1(pv('rev', 2027))}。
- 中信建投（2026-08-31）：營收 FY2027 {f0(e('citic_rev27'))}／FY2028 {f0(e('citic_rev28'))}、FY2028 歸母淨利 {f0(e('citic_ni28'))}；公司招股書（扭虧情形）FY2028 營收 {f0(e('co_rev28'))}、具身智能超 {f0(e('co_emb28'))}。模型情境 B FY2028 營收 {f1(pv('rev', 2028))}、淨利 {f1(pv('ni', 2028))}。

## 限制與未取得資料
- **2026 中期業績公告、中期報告原文未取得**（搜尋到的連結非本公司）；半年度數字取自資料商（stockanalysis.com）與媒體轉述（新浪財經），行政開支、其他收入明細、利息收入、按公平值計入損益的金融資產：未取得。
- 創業板招股說明書原文（銷量、產能、分產品毛利率、募投明細）未取得；均價與扭虧預測取自媒體轉述。
- 同業 5 家、倍數差距大；斗山機器人用賣方共識營收（非本專案模型口徑）；不做迴歸。
- 無風險利率取值日 2026-11-05（逾期，與本專案其他中國模型同值）；β 為 Assumed（上市未滿三年）。
- 現價只取 2026-11-20 收盤 {f2(e('px'))} 港元；之後股價變動未納入。
- 數字尚未經未參與製作的代理獨立核對（待主代理安排）。

## 核對（建置腳本自動執行；結果摘要）
| 核對 | 結果 | 輸出摘要 |
|---|---|---|
{ctbl}

## 檔案
- `build_dobot.py`：建置＋整本重算 Sens／反解＋產生 `sens.json`、`segments.json`、HTML 與本 README，並跑上表核對（`--base-only` 只算基準；`--post` 沿用 sens.json 只重跑展示層、核對與 README）。`write_readme_dobot.py`：本 README 產生器。
- `dist/{name}`：成品（工作表 README、In、Hist、對帳、PL、DCF、Val、Recon、Sens、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{name[:-5]}.html`。

## 版本紀錄
- v0.1（2026-11-29）：初版；現價 {f2(e('px'))} 港元（2026-11-20 收盤）；加權目標價 {f2(g('tp'))} 港元、上檔 {pc(g('up'))}、估值評等 {g('rt')}、投資建議 {g('rec')}。
"""
    open(os.path.join(HERE, "README.md"), "w", encoding="utf-8").write(txt)
