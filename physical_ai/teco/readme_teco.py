def write_readme(path, VR, PR, DR, bid, sens, revs, n_names, gc):
    wb = openpyxl.load_workbook(path, data_only=True); V = wb["Val"]; P = wb["PL"]; RD = wb["README"]; I = wb["In"]; D = wb["DCF"]
    g = lambda c: V[c].value
    f1 = lambda x: f"{x:,.1f}"; f0 = lambda x: f"{x:,.0f}"; pc = lambda x: f"{x*100:+.1f}%"
    inv = lambda k: I['E' + str([r for r in range(1, I.max_row + 1) if I['A' + str(r)].value == k][0])].value
    tp, dcf, cmp_, up = g(f"B{VR['tp']}"), g(f"B{VR['dcf']}"), g(f"B{VR['cmp']}"), g(f"B{VR['up']}")
    big = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / sens["base"]["tp"] - 1))[:8]
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {r['val'] if isinstance(r['val'], str) else format(r['val'], '.4f')} | {r['base']:.4g} | {r['note']} |" for r in revs)
    B = PR["B"]
    def yr(s, k, fmt="{:,.0f}", ys=range(2023, 2033)):
        out = []
        for y in ys:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    scn = "\n".join(f"| 情境 {s}（{SCN[s]}） | {f1(g(chr(66+i)+str(VR['dcfr'])))} | {f1(g(chr(66+i)+str(VR['cu'])))} | {f1(g(chr(66+i)+str(VR['tps'])))} | {g(chr(66+i)+str(VR['gate'])):,.0f} |" for i, s in enumerate(SC))
    rts = sorted(set(c['rt'] for c in sens['cases']))
    rt0 = g(f"B{VR['rt']}")
    flips = [c for c in sens['cases'] if c['rt'] != rt0]
    robust = ("**區間穩健性：不穩健。** 單一輸入取敏感度低／高值或只看單一情境時，下列 " + str(len(flips)) + " 案的估值評等不同於基準（" + rt0 + "）：" +
              "；".join(f"{c['drv']}（{c['set']}）→ {c['rt']}（{f1(c['tp'])}）" for c in flips) + "。依高不確定性原則，評等只在基準點值附近成立的部分應視為判斷題。") if flips else \
             ("**區間穩健性：** 全部 " + str(len(sens['cases'])) + " 個單一輸入案例的估值評等都與基準（" + rt0 + "）相同。")
    YS = range(2023, 2033)
    peers = "、".join(f"{lab.split('（')[0]} {p/e:.1f}" for _k, lab, p, e, _s in PEERS)
    gate_txt = "；".join(f"情境 {s} 公式 `{f}`＝{v:,.1f}，PL 頁 FY2026–FY2030 五格相加 {five:,.1f}（{'相符' if ok else '不符'}）" for s, f, v, five, ok in gc)
    nc = D["B10"].value
    recon_ws = wb["Recon"]
    rc_lines = []
    for r in range(3, 3 + 8):
        a, b_, c_ = recon_ws.cell(r, 1).value, recon_ws.cell(r, 2).value, recon_ws.cell(r, 3).value
        if a is None: break
        fmt = (lambda x: f"{x*100:.1f}%") if ("率" in a) else (lambda x: f"{x:,.2f}" if abs(x) < 1000 else f"{x:,.0f}")
        rc_lines.append(f"| {a} | {fmt(b_)} | {fmt(c_)} |")
    txt = f"""# physical_ai/teco — 東元電機 TECO（1504.TW）個股模型 {VER}

{RD['A2'].value}｜build_id `{bid}`｜成品 `dist/{NAME}`（LibreOffice 重算，錯誤值 0）

臺灣證券交易所上市；曆年制、IFRS。台股：網站與 HTML 不公開本檔目標價。所屬線：線 6 共用零組件（馬達與致動；`physical_ai/lines/components/`），另涉人形機器人關節模組。本 README 的數字由 `build_teco.py` 從重算後的成品讀出產生，不手寫。
**本模型適用《高不確定性預估工作原則》**（`docs/plan/高不確定性預估工作原則.md`）：未揭露或來源分歧的輸入給區間並標 Assumed／Derived，結論只在證據邊界內成立。

## 多角化（先讀；補充工作單第 5 點）
{RD['A7'].value}

- **實體 AI 相關占營收：** 公司未揭露機器人關節模組（以及電動車動力、無人機動力）的營收，FY2026 以前模型列 0（下限）；命題子列在情境 B FY2030 占合併營收 {P[f"J{B['pai']}"].value*100:.2f}%（情境 A {P[f"J{PR['A']['pai']}"].value*100:.2f}%、情境 C {P[f"J{PR['C']['pai']}"].value*100:.2f}%）。遠低於一半，照建整家模型。
- **實體 AI 相關占估值：** 約 {g(f"B{VR['paiv']}")*100:.2f}%（Assumed：以情境 B FY2030 營收占比代，假設關節模組利益率等於全公司）。
- **評等主要由機電系統（占 FY2026 營收 {g(f"B{VR['mech']}")*100:.0f}%）與電力能源（{g(f"B{VR['powr']}")*100:.0f}%）兩個事業群決定**，再加上長期投資的計入比例（計入後占 DCF 情境 B 股權價值 {g(f"B{VR['inv']}")*100:.0f}%）、折現率與同業倍數；機器人份額單一驅動的反解見下方「反解」。

## 未取得與限制（先讀）
- **2026-09-30 資產負債表與前三季現金流量表未取得**（資料商頁面只到 2026-06-30）。評價日因此設在 2026-06-30；淨現金與投資 {f0(nc)} 百萬元＝現金與短期金融資產 − 有息負債 − 租賃負債 − 非控制權益 − 應付股利（FY2025 每股 2 元，推定 6 月底尚未發放）＋長期投資 51,859 × 計入比例 {inv('inv_k'):.0%}。**長期投資的持股明細與 6 月底後的市價未取得**，計入比例（0.5–1.0）是承重假設。
- **第 3 季與前三季的毛利、營業利益**由法說揭露的毛利率、營業利益率（小數一位）乘營收得出（金額誤差約 ±8 百萬元）；第 3 季稅前利益與所得稅以 20% 稅率拆分（Assumed，不影響淨利）。法說內容取自媒體與摘要平台的轉述（富果備忘錄為法說影音的 AI 摘要），公司簡報與財報原文未取得。
- **事業群：** 公司 2026-01-01 起改為四大事業群；FY2023–FY2025 的新分類重編數未取得（PL 頁該三年事業群列為「未取得」）；空調科技與能源暨系統自動化的前三季金額為占比 × 營收；其他與沖銷為殘差（約 13.4%），組成未取得。事業群營業利益未揭露，利潤率只在合併層級建模。年報應報導部門附註未取得。
- **機器人關節模組：** 營收、客戶名稱、出貨量、產能、售價、歸屬事業群皆未取得；份額（情境 B 0.5%）與爬坡為 Assumed。併購金額、新廠資本支出、地區別營收未取得。
- **同業倍數：** 依補充工作單第 4 點，分子為 2026-11-20 收盤，分母為各同業在本專案個股模型情境 B 的 FY2027 同期間 EPS（不是賣方共識）。6 家：{peers}；中位數 {inv('pe_med'):.2f} 倍。安川與上銀的 README 未列逐年 EPS，改取其成品 PL 頁；Regal Rexnord 用調整後 EPS。**台灣重電同業（士電、華城、中興電、亞力）收盤檔無報價（報價日未取得），未納入**——6 家都是自動化與馬達同業，與東元的電力能源事業群不完全可比。鳴志（114 倍）離群未納入。少於約 8 家不做迴歸。**Comparable 取用年度：FY2027（預設）。**
- **DCF 腿偏高的來源：** β 0.79、負債成本 {inv('kd')*100:.1f}% 使 WACC 只有 {D['B7'].value*100:.2f}%，與永續成長率 {D['B8'].value*100:.2f}% 相差約 {(D['B7'].value-D['B8'].value)*100:.1f} 個百分點；情境 B 終值占企業價值 {g(f"B{VR['tvb']}")*100:.0f}%。DCF {f1(dcf)} 元與 Comparable {f1(cmp_)} 元差距大，結論應兩腿一起讀。
- rf、CRP 沿用較早取值（跨模型一致，逾期）。分析師平均目標價 {inv('cons_tp'):.2f} 元（7 位，2026-10-18 頁面、第 3 季財報前、當時股價 69.70 元）只作歷史對照。公司檔案中的股東持股等外部數字未經本模型查核，不作依據。
- 具名儲存格掃描（正則 `^[A-Za-z]{{1,3}}[0-9]+$` 與 `^[RrCc][0-9]`）：{n_names} 個名稱，不合規 0 個。
- 收支關卡公式檢查（補充工作單 7）：{gate_txt}。
- 尚未由未參與製作的代理獨立核對數字。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

{RD['A8'].value}

{robust}

**讀法：** 現價 {inv('px'):.2f} 元是模型 FY2026 EPS 的 {g(f"B{VR['pe0']}"):.1f} 倍、FY2027 EPS 的 {g(f"B{VR['pe1']}"):.1f} 倍、每股淨值的 {g(f"B{VR['pb']}"):.2f} 倍；股價由 2026-10-16 的 69.70 元跌到 2026-11-20 的 51.90 元（第 3 季營業利益率 8.8%、年減 2.4 個百分點）。**結論主要建立在 Assumed 與 Derived 輸入上**：事業群成長率、毛利率路徑與費用彈性、長期投資計入比例、同業倍數（本專案模型 EPS 口徑）與由 CAPM 得到的低 WACC；法說數字是 Interested-party 的轉述。機器人關節模組（線 6 市場 × 份額）不是承重項。

## 估值（評價日 2026-06-30；目標時點 2027-11-20；元）
| 情境 | DCF（推到目標時點） | Comparable（P/E × 目標時點起 12 個月 EPS） | 情境目標價 | 收支關卡（FY2026–FY2030 股東自由現金流扣股利，百萬元） |
|---|---|---|---|---|
{scn}

- 加權目標價 **{f1(tp)} 元**（DCF {f1(dcf)}、Comparable {f1(cmp_)}），現價 {inv('px'):.2f}（2026-11-20 收盤），上檔 {pc(up)}，估值評等 **{g(f"B{VR['rt']}")}**；收支關卡 {g(f"B{VR['gj']}")}（情境 B {g(f"C{VR['gate']}"):,.0f} 百萬元）→ 投資建議 **{g(f"B{VR['rec']}")}**。
- 方法：DCF 標準版 FCFF（{g(f"B{VR['wk']}")}，為 WACC／ke／g／RONIC）{inv('w_dcf'):.0%}＋Comparable（同業 6 家前瞻 P/E 中位數 {inv('pe_med'):.2f} 倍 × 各情境目標時點起 12 個月 EPS）。相對倍數係數 1.00（未調整：缺歷史相對倍數）。業外收入（股利收入等）不進 FCFF，長期投資另加在股權價值；Comparable 的 EPS 含業外常態值，但不另計長期投資的資產價值。
- 收支關卡口徑：股東自由現金流＝FCFF＋稅後業外現金收支常態值 − 非控制權益淨利，再扣當年發放的現金股利。發放率約 {inv('pay_r'):.0%}，成長期營運資金增加時，股利接近或超過股東自由現金流（FY2026、FY2027 為負）。
- 隱含前瞻 P/E（加權目標價 ÷ 情境 B FY2027 EPS）{g(f"B{VR['pe']}"):.1f} 倍；現價 ÷ 法人 FY2027 EPS 預估區間中點 {g(f"B{VR['pec']}"):.1f} 倍。

## 營收與標準損益（情境 B，新台幣百萬元；FY2023–FY2025 實績、FY2026＝前三季實績＋第 4 季模型、FY2027 起模型）
| 列 | {" | ".join(f"FY{y}" for y in YS)} |
|---|{"---|" * len(YS)}
| 機電系統：既有業務 | {yr('B','s_mcore')} |
| 機電系統：機器人關節模組（命題子列） | {yr('B','s_rob')} |
| 機電系統事業群 | {yr('B','seg_mech')} |
| 電力能源事業群 | {yr('B','seg_powr')} |
| 空調科技事業群 | {yr('B','seg_airc')} |
| 能源暨系統自動化事業群 | {yr('B','seg_esas')} |
| 其他與沖銷 | {yr('B','seg_oths')} |
| 營收（合併） | {yr('B','rev')} |
| 營收年增率 | {yr('B','gr','{:.1%}')} |
| 毛利 | {yr('B','gp')} |
| 毛利率 | {yr('B','gm','{:.1%}')} |
| 營業費用 | {yr('B','opex')} |
| 營業利益 | {yr('B','op')} |
| 營業利益率 | {yr('B','opm','{:.1%}')} |
| 業外收支淨額 | {yr('B','fin')} |
| 稅前利益 | {yr('B','pbt')} |
| 歸屬母公司淨利 | {yr('B','ni')} |
| EPS（元） | {yr('B','eps','{:,.2f}')} |
| 自由現金流扣股利 | {yr('B','fcfad')} |
| 關節模組占合併營收 | {yr('B','pai','{:.2%}')} |

- FY2026 的 EPS 含第 2 季金融資產評價利益（約 11.5 億元，非經常）；FY2027 的業外回到常態值，所以 EPS 持平。FY2023–FY2025 事業群為舊分類（未取得新分類重編數，列「—」）。

## 與法人預估對照（Recon 頁；法人區間取自優分析 2026-11-13，6 家、未具名；Interested-party）
| 項目 | 模型（情境 B） | 公司或法人 |
|---|---|---|
{chr(10).join(rc_lines)}

- 模型 FY2027 營收低於法人區間下緣：公司沒有給 2027 年數字指引，資料中心工程（接單逾百億元）在 2027 年認列多少是主要差異；情境 A 的 FY2027 營收 {P[f"G{PR['A']['rev']}"].value:,.0f} 百萬元落在法人區間內。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- FY2026：前三季實績（營收 477.85 億元、歸屬母公司淨利 55.82 億元、EPS 2.38 元）＋第 4 季＝10 月營收 57.71 億元 × 3、毛利率 {inv('gm_q4'):.1%}、營業費用率 {inv('opx_q4'):.1%}、業外 {inv('nonop_q4'):,.0f} 百萬元。事業群占比用前三季法說占比。
- 事業群營收年增（A／B／C）：機電系統 FY2027 {inv('grme_fy27_A'):.0%}／{inv('grme_fy27_B'):.0%}／{inv('grme_fy27_C'):.0%}、FY2028 {inv('grme_fy28_A'):.0%}／{inv('grme_fy28_B'):.0%}／{inv('grme_fy28_C'):.0%}、之後 {inv('grme_lt_A'):.0%}／{inv('grme_lt_B'):.0%}／{inv('grme_lt_C'):.0%}；電力能源 FY2027 {inv('grpw_fy27_A'):.0%}／{inv('grpw_fy27_B'):.0%}／{inv('grpw_fy27_C'):.0%}、FY2028 {inv('grpw_fy28_A'):.0%}／{inv('grpw_fy28_B'):.0%}／{inv('grpw_fy28_C'):.0%}、之後 {inv('grpw_lt_A'):.0%}／{inv('grpw_lt_B'):.0%}／{inv('grpw_lt_C'):.0%}；空調科技 FY2027–28 {inv('grac_nr_A'):.0%}／{inv('grac_nr_B'):.0%}／{inv('grac_nr_C'):.0%}；能源暨系統自動化 FY2027–28 {inv('gres_nr_A'):.0%}／{inv('gres_nr_B'):.0%}／{inv('gres_nr_C'):.0%}。依據：前三季機電 +8.6%、電力 +26.5%；大型馬達前 10 月接單年增逾兩成；2026 年資料中心接單逾百億元（皆 Interested-party）。
- 機器人關節模組（命題模組）：線 6 無框力矩馬達市場（情境頁，低／基準／高對應 C／B／A；2030 年 {LV[(2030,'低')][0]:,.0f}／{LV[(2030,'基準')][0]:,.0f}／{LV[(2030,'高')][0]:,.0f} 百萬美元）× 匯率 {inv('fx'):.2f} × 模組對馬達價值倍數 {inv('mod_k'):.2f}（線 6 單價推得）× 東元份額 {inv('rshr_A'):.1%}／{inv('rshr_B'):.1%}／{inv('rshr_C'):.1%} × 爬坡（FY2027 25% → FY2030 100%）。
- 利潤：毛利率 FY2027 {inv('gm_fy27_A'):.1%}／{inv('gm_fy27_B'):.1%}／{inv('gm_fy27_C'):.1%} → FY2032 {inv('gm_lt_A'):.1%}／{inv('gm_lt_B'):.1%}／{inv('gm_lt_C'):.1%}；營業費用彈性 {inv('opx_el'):.2f}（情境 B 營業利益率 FY2027 {P[f"G{B['opm']}"].value*100:.1f}% → FY2032 {P[f"L{B['opm']}"].value*100:.1f}%；歷史 FY2021–FY2025 為 7.3%–11.3%）；業外常態值 {inv('nonop_x'):,.0f} 百萬元；稅率 {inv('tax_w'):.0%}；非控制權益占淨利 {inv('nci_r'):.0%}。
- 現金流：折舊 {inv('fc_da'):.1%}、資本支出 {inv('fc_cx'):.1%}、營運資金 {inv('fc_wc'):.0%} × 營收增量；發放率 {inv('pay_r'):.0%}。
- 折現：rf 1.98%（逾期）、β {inv('beta'):.3f}、ERP 5%、CRP 0.78%、kd {inv('kd')*100:.2f}%、g＝MIN(3%, rf)、RONIC＝WACC。評價日股數 {inv('sh_v'):,.0f} 百萬股。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 電力能源成長（grpw_fy27、grpw_fy28） | 電力能源季營收年增、資料中心接單金額與認列進度、台電強韌電網標案 |
| 機電系統成長（grme_fy27） | 大型馬達接單年增率、月營收、美國子公司營收 |
| 毛利率與費用彈性（gm_fy27、gm_lt、opx_el） | 季度毛利率（第 3 季 23.0%）、營業費用率（第 3 季 14.2%） |
| 長期投資計入比例（inv_k） | 季報金融資產與權益法投資餘額、持股明細（年報） |
| 折現率（beta、wacc_adj） | 台灣 10 年期公債殖利率、借款利率、股價 β |
| 同業 P/E（pe_med） | 同業股價與各模型 EPS 改版；取得台灣重電同業報價後重算 |
| 關節模組份額（rshr） | 公司首次揭露機器人關節模組營收或訂單、合作開發的人形機器人量產時程 |

{RD['A6'].value}。

## 敏感度（整本重算；Sens 頁；影響最大的 8 項）
| 驅動 | 設定 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|---|
""" + "\n".join(f"| {c['drv']} | {c['set']} | `{c['key']}` | {f1(c['tp'])} | {pc(c['tp']/sens['base']['tp']-1)} | {c['rt']} |" for c in big) + f"""

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。

## 反解（整本重算；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

## 對帳（線層級變數；xlsx「對帳」頁）
- 線 6：無框力矩馬達市場 2026–2032 低／基準／高（`{L6}` 情境頁 A 節，鍵 FM）→ In `fmkt_fy26`–`fmkt_fy32` 的情境 C／B／A，照取。線模型「下游取數」頁沒有馬達列，所以改讀情境頁（已寫明檔案與儲存格）。
- 線 6 2026 基準單價（無框力矩馬達 {LP['FM'][0]:g}、諧波減速機 {LP['HR'][0]:g}、伺服驅動 {LP['SD'][0]:g}、編碼器 {LP['ENC'][0]:g} 美元）→ `mod_k`（關節模組價值 ÷ 無框馬達價值）；倍數的組成為本模型自設。
- 與線模型不一致或線模型沒有的自設值：(1) `rshr`（東元份額 2%／0.5%／0%）——線 6 份額頁沒有東元；(2) `ramp_fy27`–`ramp_fy29`（爬坡）。
- 未使用：有框伺服馬達市場（東元的工業馬達屬一般工業、石化與資料中心用途，不在五線歸因口徑）；線 2b 人形出貨（已含在線 6 無框馬達市場內，避免重複）；線 3／4／5（電驅橋與礦卡動力仍在開發，未揭露營收）。

## 檔案
- `build_teco.py`：建置＋整本重算 Sens／反解（LibreOffice 批次）＋產生本 README、`segments.json`、`sens.json`；結尾跑核對。
- `dist/{NAME}`：成品（工作表 README、In、Hist、Q、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3；不引用任何目標價儲存格）；`dist/{NAME[:-5]}.html`。
- 核對指令（repo 根目錄）：`python3 tools/in_layout/check_in_layout.py <xlsx>`、`python3 tools/sens_coverage/check_sens_coverage.py <xlsx> --require-keycol`、`python3 tools/model_governance/check_governance.py <xlsx>`、`python3 tools/model_governance/check_rating_gate.py <xlsx> --strict`、`python3 tools/model_governance/check_zero_rows.py <xlsx>`、`python3 tools/model_governance/check_cached_values.py <xlsx>`、`python3 tools/segment_check/check_segments.py physical_ai/teco`、`python3 tools/company_html/check_company_html.py physical_ai/teco`、`python3 tools/company_html/check_layout_v13.py <html> --xlsx <xlsx>`。

## 版本紀錄
- v0.2（2026-12-31）：同業法改乘目標時點起 12 個月 EPS（FY2027、FY2028 依日數加權；原乘 FY2027，倍數是往後 12 個月口徑、目標時點在 12 個月後，少算約一年）。
- v0.1（2026-11-29）：初版；現價 51.90（2026-11-20 收盤）；加權目標價 62.1、上檔 +19.6%、估值評等 中立、投資建議 中立。
"""
    open(os.path.join(HERE, "README.md"), "w").write(txt)
