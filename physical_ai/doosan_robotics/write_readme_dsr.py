# 由重算後成品產生 physical_ai/doosan_robotics/README.md（數字一律讀自 xlsx，不手寫；原則第 10 節第 13、51 條）。build_doosan_robotics.py 呼叫。
import os
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))


def write(path, meta, sens, checks):
    wb = openpyxl.load_workbook(path, data_only=True)
    V, P, RD, I, RE, Hs, Dd = wb["Val"], wb["PL"], wb["README"], wb["In"], wb["對帳"], wb["Hist"], wb["DCF"]
    VR, PR, HROW, DR = meta["VR"], meta["PR"], meta["HROW"], meta["DR"]
    g = lambda k, c="B": V[f"{c}{VR[k]}"].value
    IN = {I.cell(r, 1).value: r for r in range(4, meta["LAST_IN"] + 1) if I.cell(r, 1).value}
    e = lambda k: I[f"E{IN[k]}"].value
    lo = lambda k: I[f"D{IN[k]}"].value
    hi = lambda k: I[f"F{IN[k]}"].value
    hv = lambda k, c: Hs[f"{c}{HROW[k]}"].value
    f0 = lambda x: f"{x:,.0f}"; f1 = lambda x: f"{x:,.1f}"; f2 = lambda x: f"{x:,.2f}"; pc = lambda x: f"{x * 100:+.1f}%"; p0 = lambda x: f"{x * 100:.0f}%"; p1 = lambda x: f"{x * 100:.1f}%"
    name = os.path.basename(path)
    YRS = list(range(2023, 2033)); COL = {y: "CDEFGHIJKL"[i] for i, y in enumerate(YRS)}
    def yr(k, s="B", fmt="{:,.1f}"):
        out = []
        for y in YRS:
            v = P[f"{COL[y]}{PR[s][k]}"].value
            out.append(fmt.format(v) if isinstance(v, (int, float)) else "—")
        return " | ".join(out)
    pv = lambda k, y, s="B": P[f"{COL[y]}{PR[s][k]}"].value
    base = sens["base_tp"]; px = e("px")
    eqv = {s: Dd["B" + str(DR[s]["eq"])].value for s in "ABC"}
    scn = "\n".join(f"| 情境 {s} | {f0(g('dcfr', c))} | {f0(g('cu', c))} | {f0(g('tps', c))} | {f1(g('gate', c))} | {f1(eqv[s])} |" for s, c in zip("ABC", "BCD"))
    top = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / base - 1))[:8]
    stbl = "\n".join(f"| {c['drv']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp'] / base - 1)} | {f0(c['dcf'])} | {c['rt']} |" for c in top)
    rts = sorted(set(c["rt"] for c in sens["cases"]))
    flips = [c for c in sens["cases"] if c["rt"] != g("rt")]
    ftbl = "\n".join(f"| {c['drv']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp'] / base - 1)} | {pc(c['tp'] / px - 1)} | {c['rt']} |" for c in flips) or "| （無：全部案例的估值評等都與基準相同） | | | | | |"
    maxc = max(sens["cases"], key=lambda c: c["tp"])
    nonms = [c for c in sens["cases"] if c["key"] != "ms_all"]
    maxn = max(nonms, key=lambda c: c["tp"])
    flip_ms = [c for c in flips if c["key"] == "ms_all"]; flip_other = [c for c in flips if c["key"] != "ms_all"]
    if not flips:
        robust = "估值評等在全部輸入區間兩端同向，穩健；但這是「模型內基本面價值遠低於現價」的穩健，不含籌碼與題材因素（Risk 頁第一列）。"
    elif not flip_other:
        robust = (f"對基本面輸入（分部成長、毛利率、費用、現金流、折現率）穩健：不含同業倍數取法的案例中，目標價最高者「{maxn['drv']}」為 {f0(maxn['tp'])} 韓元，對現價 {pc(maxn['tp'] / px - 1)}，估值評等不變。"
                  f"**對同業倍數的取法不穩健**：{len(flip_ms)} 個同業倍數案例翻轉評等（見上表）。這些案例借用的是韓國機器人股的現行市場倍數（Rainbow Robotics 在本專案的模型以本公司為韓國同業，屬循環參照；本公司自身倍數則等於假設現價合理），不是獨立證據。依原則「只在部分取法成立即標不穩健並維持原判」：維持基準評等，並把「市場是否持續給韓國機器人股現行倍數」列為判斷題與失效條件。")
    else:
        robust = f"不穩健：{len(flips)} 個案例翻轉評等（其中非同業倍數案例 {len(flip_other)} 個，見上表）；維持基準評等並列為判斷題。"
    def rvf(r, x):
        if isinstance(x, str): return x
        return p1(x) if r["key"].startswith(("sol", "gm", "gop")) else f"{x:.1f} 倍"
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {rvf(r, r['val'])} | {rvf(r, r['base'])} | {r['note']} |" for r in sens["revs"])
    ctbl = "\n".join(f"| `{n}` | {'通過' if rc == 0 else '未通過'}（結束碼 {rc}） | {s.replace('|', '／')} |" for n, s, rc in checks)
    ra = meta["RE"]
    r9 = hv("rev", "F"); op9 = hv("op", "F"); ni9 = hv("ni", "F")
    RCs = wb["Recon"]
    rc_rows = {RCs.cell(r, 1).value: (RCs.cell(r, 2).value, RCs.cell(r, 3).value) for r in range(3, RCs.max_row + 1) if isinstance(RCs.cell(r, 2).value, (int, float))}
    onx = rc_rows["FY2030 自動化解決方案營收 vs 公司的 ONExia 2030 年營收目標（₩B）"]
    mcap = px * e("sh_v") / 1000
    txt = f"""# physical_ai/doosan_robotics — Doosan Robotics（두산로보틱스，斗山機器人，454910.KS）個股模型 {VER(RD)}

{RD['A2'].value}｜build_id `{sens['build_id']}`｜成品 `dist/{name}`（LibreOffice 重算，錯誤值 0）

韓國 KOSPI 上市。報表與股價皆為韓元（K-IFRS 合併；金額十億韓元）。所屬線：線 2a 工業機器人的協作機器人（`physical_ai/lines/industrial_robot/`；地圖分組「協作」）。本 README 的數字由 `build_doosan_robotics.py` 從重算後的成品讀出產生，不手寫。

**實體 AI 分部比重：** 純機器人公司，兩個分部（協作機器人本體、自動化解決方案）全屬實體 AI，占營收與占估值皆為 100%（非多角化）；評等主要由「營業費用相對毛利的缺口能否補上」決定，分部中以自動化解決方案（FY2026 情境 B 占營收 {p0(pv('solshr', 2026))}）的成長假設影響較大。

**本模型適用《高不確定性預估工作原則》（`docs/plan/高不確定性預估工作原則.md`），沒有做的部分（證據邊界）：**
- 已揭露且取得的只有：FY2023–FY2025 年度財報與到 2026 第 2 季的季報（資料商轉錄）、2026 第 3 季營收與損益（媒體與二手摘要）、FY2025 與 2026 上半年的方案占比（媒體轉述）、2026 年第三季分期報告書的資產負債表與分部附註（2026-09-30，v0.3 補讀）。年度事業報告原文仍未讀取。
- 協作機器人的出貨台數、單價、分部毛利率、地區別金額：未找到。因此不拆份額與單價，協作機器人本體營收以「全球協作裝機年增（線模型）×（1＋份額與價格年變化）」推導；自動化解決方案在線模型沒有對應變數，以成長路徑自設。FY2027 起的分部成長、毛利率、費用路徑全為 Assumed，各給區間。
- 2026 第 3 季的方案占比 {p1(e('sol_shr_q3'))}（公司第三季分期報告書的分部附註；只影響分部拆分）。未建融資模組、季度分部頁、地區別模型；人形機器人（公司目標 2031 年商用化）在模型期間內不計營收。
- 目標價點值不可靠，可靠的是方向（見下方「證據邊界」），且方向取決於同業倍數的取法；現價為 {str(e('px_date'))[:10]} 收盤。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

**證據邊界：** {RD['A8'].value.split('：', 1)[1]}

**一句話：** Doosan Robotics 是斗山集團持股約半數的協作機器人廠，2025 年併入美國產線末端自動化公司 ONExia 後，2026 前三季營收 {f1(r9)} 十億韓元（為 FY2025 全年的 {r9 / hv('rev', 'D'):.2f} 倍），但營業損失仍有 {f1(-op9)} 十億韓元、淨損 {f1(-ni9)} 十億韓元；FY2026 營業費用約 {f1(e('opex_fy26'))} 十億韓元，高於全年營收。現價市值約 {f0(mcap)} 十億韓元，為情境 B FY2027 營收的 {f1(g('pxs'))} 倍（扣淨現金後）。模型情境 B 的營業利益{g('be')}、情境 A {g('bea')}；最樂觀的情境 A（FY2032 營收 {f0(pv('rev', 2032, 'A'))} 十億韓元、營業利益率 {p1(pv('opm', 2032, 'A'))}）目標價 {f0(g('tps', 'B'))} 韓元，仍比現價低 {p1(1 - g('tps', 'B') / px)}。現價反映的是韓國機器人股的題材倍數與人形、機器人作業系統的選擇權，不是模型內可驗證的現金流。

## 估值（評價日 2026-12-31；目標時點約 12 個月；韓元）
| 情境 | DCF（推到 12 個月後） | 同業 EV／營收法 | 情境目標價 | 收支關卡（FY2026–30 自由現金流扣股利，十億韓元） | DCF 股權價值（取零前，十億韓元） |
|---|---|---|---|---|---|
{scn}

- 加權目標價 **{f0(g('tp'))} 韓元**（DCF {f0(g('dcf'))}、同業 EV／營收法 {f0(g('cmp'))}），現價 {f0(px)}（{str(e('px_date'))[:10]} 收盤），上檔 {pc(g('up'))}，估值評等 **{g('rt')}**；收支關卡 {g('gj')}（情境 B FY2026–30 自由現金流扣股利 {f1(g('gate', 'C'))} 十億韓元，為 2026-09-30 淨現金的 {g('cov'):.2f} 倍；超過淨現金的缺口約為現價市值的 {p1(g('dil'))}）→ 投資建議 **{g('rec')}**。
- 收支關卡公式檢查（第四批補充 7）：三個情境的公式為 `SUM(PL!F列:J列)`（第二個端點不帶工作表名），Val 頁另有逐格相加核對列，差額 {g('gchk', 'B'):.3f}／{g('gchk', 'C'):.3f}／{g('gchk', 'D'):.3f}。
- 方法：DCF 標準版 FCFF（WACC／ke／g／RONIC＝{g('wk')}；β {e('beta'):.2f}＝資料商 5 年 β {e('beta_raw'):.2f} 的 Blume 調整，只有一個來源，且上市未滿 5 年）50%＋同業 EV／營收法 50%。**方法名稱如實：** Comparable 不是本益比法（公司虧損），而是 FY2028 營收 × 同業 EV／營收中位數＋目標時點淨現金；兩個分部用同一組同業，未做分部加總。相對倍數係數 1.00（未調整：缺歷史相對倍數）。
- **Comparable 取用年度：FY2028。** 目標價是 12 個月後的價格，現金流折現也推到 12 個月後，所以同業的前瞻倍數（現價 ÷ FY2027 營收）要乘那時的未來 12 個月營收；若照舊用 FY2027，加權目標價是 {f0(g('y27'))} 韓元、對現價 {pc(g('y27') / e('px') - 1)}，評等不變。同業三家的 EV／FY2027 營收：優必選 {e('evs_9880'):.1f} 倍（`physical_ai/ubtech` 情境 B FY2027 營收 {e('rv_9880'):.2f} 十億元人民幣）、達明機器人 {e('evs_4585'):.1f} 倍（`physical_ai/techman` 情境 B FY2027 營收 {f0(e('rv_4585'))} 百萬元新台幣；分子為市值扣金融資產）、越疆 {e('evs_2432'):.1f} 倍（`physical_ai/dobot` 情境 B FY2027 營收）；中位數 {e('ms_all'):.1f} 倍。Rainbow Robotics {e('evs_277810'):.1f} 倍只作對照：兩家在彼此的模型互為同業，題材溢價會互相佐證。只用韓國同業、只用非韓國同業、只用協作純同業、改用本公司現行倍數各列一個 Sens 案例。Universal Robots（Teradyne 旗下部門）、Neuromeka、ROBOTIS 不在收盤檔（報價日未取得），未納入。
- 情境 B、C 的 DCF 每股價值為零：明確期營業利益全為負、終值為負，股權價值依有限責任取零；情境 A 的企業價值也為負，每股價值來自淨現金扣掉轉盈前的現金消耗。DCF 對加權目標價的貢獻因此很小，目標價主要由 Comparable 決定。
- 隱含 EV／營收（加權目標價 ÷ 情境 B FY2028 營收）{g('evs'):.1f} 倍；現價 {f1(g('pxs'))} 倍，為同業中位數的 {g('self'):.1f} 倍；以賣方共識 FY2027 營收計，現行 EV／營收 {e('ev_self'):.1f} 倍。三段歸因：DCF {pc(g('a1'))}、未調整 Comparable {pc(g('a2'))}、相對倍數調整 {pc(g('a3'))}。
- 反向檢驗（Val 頁公式）：以同業中位數倍數支持現價需要 FY2027 營收 {f0(g('need'))} 十億韓元；以韓國同業 Rainbow Robotics 的倍數只需要 {f1(g('needk'))}；模型情境 B {f1(g('b27'))}、情境 A {f1(g('a27'))}、賣方共識 {f1(g('cs27'))}。

## 營收分部（公司與媒體固定使用的兩個業務類別；PL 頁三情境，情境 B 摘要，十億韓元）
| 列 | {" | ".join(f"FY{y}" for y in YRS)} |
|---|{"---|" * len(YRS)}
| 全球協作機器人裝機（台；線模型） | {yr('cbi', fmt='{:,.0f}')} |
| 協作機器人本體 | {yr('arm')} |
| 自動化解決方案 | {yr('sol')} |
| 合併營收 | {yr('rev')} |
| 自動化解決方案占比 | {yr('solshr', fmt='{:.1%}')} |
| 毛利率 | {yr('gm', fmt='{:.1%}')} |
| 營業費用 | {yr('opx')} |
| 營業利益 | {yr('op')} |
| 淨利 | {yr('ni')} |
| EPS（韓元） | {yr('eps', fmt='{:,.0f}')} |
| 自由現金流扣股利 | {yr('fcfad')} |

- FY2023–FY2025 實績（FY2023、FY2024 分部拆分未取得）；FY2026＝前三季實績＋第 4 季假設；FY2027 起為模型。
- FY2025 與 2026 上半年的分部金額＝媒體轉述的方案占比（18.2%、45%）× 營收，協作機器人本體為殘差（Derived）。
- 命題模組一：自動化解決方案營收＝前一年 ×(1＋年增)，FY2027 年增情境 A／B／C＝{p0(e('sol_g27_A'))}／{p0(e('sol_g27_B'))}／{p0(e('sol_g27_C'))}，FY2028 起 {p0(e('sol_gl_A'))}／{p0(e('sol_gl_B'))}／{p0(e('sol_gl_C'))}。命題模組二：協作機器人本體營收＝前一年 ×(1＋線模型全球協作裝機年增；情境 A 讀線高、B 讀基準、C 讀低)×(1＋份額與價格年變化 {pc(e('darm_A'))}／{pc(e('darm_B'))}／{pc(e('darm_C'))})。
- 情境 B 的 FY2030 自動化解決方案營收 {f1(onx[0])} 十億韓元，低於公司的 ONExia 2030 年營收目標（8,420 萬美元，約 {f1(onx[1])} 十億韓元；口徑不同，模型列含 ONExia 以外的方案）；情境 A 為 {f1(pv('sol', 2030, 'A'))}。公司 2023 年上市時估 2026 年淨利 {f1(e('ipo_ni26'))} 十億韓元，模型 FY2026 淨利 {f1(pv('ni', 2026))}：公司目標的歷史準確度低，不直接採用。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 2026 第 4 季營收（情境 A／B／C）：自動化解決方案 {f1(e('sol_q4_A'))}／{f1(e('sol_q4_B'))}／{f1(e('sol_q4_C'))}、協作機器人本體 {f1(e('arm_q4_A'))}／{f1(e('arm_q4_B'))}／{f1(e('arm_q4_C'))} 十億韓元（第 3 季合併營收 {f1(hv('q3', 'F'))}）。
- 合併毛利率 FY2026 {p1(e('gm_fy26'))}（前三季實績推得 {p1(hv('gm', 'F'))}；區間 {p0(lo('gm_fy26'))}–{p0(hi('gm_fy26'))}）→ FY2030 起 {p0(e('gm_lt_A'))}／{p0(e('gm_lt_B'))}／{p0(e('gm_lt_C'))}（歷史 FY2023 {p1(hv('gm', 'B'))}、FY2024 {p1(hv('gm', 'C'))}、FY2025 {p1(hv('gm', 'D'))}）。
- 營業費用 FY2026 {f1(e('opex_fy26'))} 十億韓元（FY2025 {f1(hv('opx', 'D'))}），之後固定部分年增 {p0(e('gop_A'))}／{p0(e('gop_B'))}／{p0(e('gop_C'))}＋變動 {p0(e('vopx'))} × 營收增量。
- 現金流：折舊攤銷 FY2026 {f1(e('da_fy26'))} 後依 {f0(e('da_life'))} 年向資本支出收斂；資本支出 FY2026 {f1(e('capex_fy26'))} 後為營收的 {p0(e('fc_cx'))}；營運資金增加 FY2026 {f1(e('dwc_fy26'))}、之後 {p0(e('fc_wc'))} × 營收增量；稅率 {p1(e('tax_w'))}（只對正稅前，虧損結轉未建模）。
- 折現：rf {e('rf') * 100:.2f}%（韓國國庫債 10 年期，2026-10-01；**逾期**，2026-11-20 值未找到；與 `physical_ai/rainbow_robotics` 同一取值）、ERP {p1(e('erp'))}、CRP {e('crp') * 100:.2f}%（Assumed，原表未核對）、β {e('beta'):.2f}、g＝MIN(3%, rf)、RONIC＝WACC。評價日股數 {f2(e('sh_v'))} 百萬股（選擇權／RSU 未行使數量未取得）；淨現金與投資 {f1(e('cash_v') + e('sti_v') + e('invs_v') - e('debt_v') - e('mi_v'))} 十億韓元（2026-09-30；加計公司債、股權與關係企業投資，已扣少數股權賣權負債與淨確定給付負債）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| 自動化解決方案成長（sol_q4、sol_g27、sol_gl） | 季報方案占比與北美營收；ONExia 在手訂單（2026-09 底 900 萬美元）；費城新廠稼動 |
| 協作機器人本體份額與價格（arm_q4、darm） | 季報協作機器人營收；IFR 全球協作裝機；新一代機種上市時程 |
| 合併毛利率（gm_fy26、gm_lt） | 季報毛利率（2026 第 3 季公司說法 28.5%） |
| 營業費用（opex_fy26、gop、vopx） | 季報銷管與研發費用、員工數；政府研發補助入帳 |
| 同業倍數（ms_all） | Rainbow Robotics、優必選、越疆、達明的股價與營收 |
| 資本支出與營運資金（capex_fy26、fc_cx、dwc_fy26、fc_wc） | 季報現金流量表、存貨與應收 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 證據等級、獨立路徑與方法取捨（高不確定性預估工作原則）
| 關鍵數字 | 證據等級 | 有效獨立路徑 | 說明 |
|---|---|---|---|
| FY2023–FY2025 年度損益、2026 上半年季報 | Verified | 1 | 資料商轉錄法定財報；法定原文未讀取 |
| 2026 各季營收、營業損失、第 3 季淨損 | Verified | 2 | 資料商近四季推得值與 CEO Score Daily、ZDNet Korea、Digital Daily 報導相符 |
| 2026 前三季毛利 | Verified | 1 | 第三季分期報告書 28.28% |
| 方案占比（FY2025、2026 上半年） | Derived（媒體轉述） | 1 | 金額＝占比 × 營收；第 3 季占比為 Assumed |
| 現金、投資、借款（2026-09-30） | Verified | 1 | 第三季分期報告書 |
| FY2027 起分部成長、毛利率、費用 | Assumed | 0 | 邊界外，只給區間與「要成立需要多少」（反解） |
| 同業倍數 | Derived | 1 | 3 家；韓國同業為循環參照，只作對照 |
| 賣方共識（營收、EPS、目標價） | Interested-party | 1 | 資料商彙整 2–3 位分析師，只作對照 |

- **邊界內可說的：** 前三季營收 {f1(r9)} 十億韓元、營業損失 {f1(-op9)} 十億韓元；FY2026 營業費用高於營收；現價 EV 對 FY2027 營收的倍數為同業中位數的 {g('self'):.1f} 倍（用賣方共識營收也有 {e('ev_self') / e('ms_all'):.1f} 倍）；情境 B 的五年現金缺口超過現有淨現金。**邊界外：** 目標價點值；只給區間（情境 C–A：{f0(g('tps', 'D'))}–{f0(g('tps', 'B'))} 韓元）與成立條件（反解）。
- **「分不出來」：** 韓國機器人股的題材倍數能維持多久、人形與機器人作業系統選擇權值多少（沒有可觀察的現金流，屬資料性質）。**「沒找到」：** 出貨台數與單價、分部毛利率、地區別金額、500 億韓元長期借款條件、2026-11-20 的國庫債殖利率、法定原文（未讀取，工作未完成）。
- **方法取捨（證據強度 ÷ 成本）：** 首選（已做）＝線模型協作裝機 × 份額價格情境＋方案成長路徑＋同業 EV／營收＋整本重算反解；次佳（未做，成本低）＝讀取 DART 事業報告的產品別營收、生產與銷售實績（台數、單價）與地區別營收，把協作機器人本體拆成台數 × 單價並核對方案占比；第三（未做，成本中）＝取得公司 IR 簡報的 ONExia 單獨營收與訂單，另建 ONExia 產能 × 稼動模型。
- **停損點：** 基本面輸入在合理範圍內都翻不了評等（不含同業倍數取法的案例中，目標價最高者對現價仍為 {pc(maxn['tp'] / px - 1)}），不再為目標價點值精算；會翻轉評等的只有同業倍數取法，屬判斷題而非可查證的輸入。**重判觸發：** FY2026 年報（約 2027-03；產品別營收、台數、非控制權益）、ONExia 在手訂單與北美營收、單季毛利率超過 35%、再融資公告、集團重組公告。

## 敏感度（整本重算；Sens 頁；影響最大的 8 項）
| 驅動 | 鍵 | 加權目標價 | 相對基準 | DCF 目標價 | 估值評等 |
|---|---|---|---|---|---|
{stbl}

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。目標價最高的案例為「{maxc['drv']}」{f0(maxc['tp'])} 韓元，對現價 {pc(maxc['tp'] / px - 1)}。評等翻轉的案例：

| 驅動 | 鍵 | 加權目標價 | 相對基準 | 對現價 | 估值評等 |
|---|---|---|---|---|---|
{ftbl}

決策的區間穩健性（高不確定性原則第三節第 3 項）：{robust}

## 反解（整本重算，格點掃描＋線性內插；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

反解值是「目標價＝現價」或評等邊界的點，不是評等門檻本身；其他輸入不變。「無解」表示在掃描格點內達不到。

## 對帳（線層級變數；xlsx「對帳」頁）
- 讀自 `physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx`「下游取數」：全球協作機器人裝機 `IR.inst.cobot.2025`（實績）與 `IR.inst.cobot.2026`–`2032`（低／基準／高 → 情境 C／B／A）；`IR.share.cobot.2030`、`IR.payback.cncobot` 只作對照。各列的來源檔與儲存格寫在「對帳」頁 G 欄。
- 一致性：FY2026 協作機器人本體營收年增（情境 B）{p1(RE[f"B{ra['cb']}"].value)}，線模型 2026 全球協作裝機年增 {p1(RE[f"C{ra['cb']}"].value)}，高 {RE[f"D{ra['cb']}"].value * 100:.1f} 個百分點（2025 年基期低）；協作機器人本體營收 ÷ 全球協作裝機由 FY2025 的 {RE[f"C{ra['pu']}"].value:.3f} 升到 FY2026 的 {RE[f"B{ra['pu']}"].value:.3f} 百萬韓元／台（份額 × 單價的乘積）。
- {RE[f"A{ra['note']}"].value}

## 與賣方共識、公司說法的差距（Recon 頁；皆為有利害關係方，只作對照）
- 賣方共識（資料商彙整，頁面日期 2026-11-06）：營收 FY2026 {f1(e('cons_rev26'))}／FY2027 {f1(e('cons_rev27'))} 十億韓元、EPS FY2026 {f0(e('cons_eps26'))}／FY2027 {f0(e('cons_eps27'))} 韓元、目標價平均 {f0(e('cons_tp'))} 韓元（3 位）。模型情境 B：營收 {f1(pv('rev', 2026))}／{f1(pv('rev', 2027))}、EPS {f0(pv('eps', 2026))}／{f0(pv('eps', 2027))}。
- 模型 FY2027 營收低於共識 {p1(1 - pv('rev', 2027) / e('cons_rev27'))}、虧損大於共識：差在方案成長、毛利率與費用路徑（皆為 Assumed）。即使採用共識營收，現行 EV／營收仍為 {e('ev_self'):.1f} 倍。
- 公司指引（2026-07）：2026 年營收年增逾 {p0(e('guide_g26'))}；模型 FY2026 年增 {p1(pv('gr', 2026))}，高於指引下限（前三季已達 FY2025 全年的 {r9 / hv('rev', 'D'):.2f} 倍）。

## 限制與未取得資料
- **年度事業報告原文未讀取**：台數與單價、借款條件、股份報酬與選擇權沒有回到法定原文（2026 年第三季分期報告書已讀分部、毛利與資產負債表）；年度財報取自資料商（有效獨立路徑 1 條），2026 年各季營收與營業損失另以三家媒體報導核對（2 條）。
- 估值用 2026-09-30 資產負債表，並以 FY2026 自由現金流的約四分之一扣第 4 季消耗。質押給借款銀行的定存 515 億韓元仍計入，因對應借款已扣；也剔除時的結果見 Sens。前三季營業現金流出 {f1(-hv('ocf', 'F'))} 十億韓元。
- 自動化解決方案沒有線模型變數可讀（線 2a 無系統整合市場規模），成長路徑完全自設。
- 同業只有 3 家；Rainbow Robotics 與本公司互為同業（循環），已剔除。越疆的股數、淨現金與營收改讀本專案模型；不做迴歸。
- 無風險利率取值日 2026-10-01（逾期）；國家風險溢酬為 Assumed；β 只有一個來源且樣本期短（原始值 {e('beta_raw'):.2f}）。β 取低值 1.2 的 Sens 案例見 Sens 頁。
- 賣方共識的頁面日期為 2026-11-06，與第 3 季財報公布時點接近，是否已反映第 3 季未能確認。
- 數字尚未經未參與製作的代理獨立核對（待主代理安排）。

## 核對（建置腳本自動執行；結果摘要）
| 核對 | 結果 | 輸出摘要 |
|---|---|---|
{ctbl}

## 檔案
- `build_doosan_robotics.py`：建置＋整本重算 Sens／反解＋產生 `sens.json`、`segments.json`、HTML 與本 README，並跑上表核對。`write_readme_dsr.py`：本 README 產生器。
- `dist/{name}`：成品（工作表 README、In、Hist、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{name[:-5]}.html`。

## 版本紀錄
- v0.3（2026-12-31）：依外部稽核修正，營運假設未改。資產負債表由 6 月底改為 9 月底的公司財報：加計公司債、股權與關係企業投資 539 億韓元，扣除少數股權賣權負債與退休金負債 59 億；第 3 季方案占比 45% → 61.79%、FY2026 毛利率 27.5% → 28.28%，改用財報附註；同業越疆改讀本專案模型；匯率接上每週換價；情境 B、C 的終值為負，依規格標示終值假設不自洽。前版加權目標價 5,232；本版 {f0(g('tp'))}、上檔 {pc(g('up'))}、{g('rt')}。
- v0.2（2026-12-24）：同業剔除互為同業的 Rainbow Robotics（四家改三家），優必選營收同步其模型 v0.2（3.77 → 5.16 十億元）；同業比較由 FY2027 改乘 FY2028 營收，與現金流折現同一時點（舊口徑 4,548）；加權目標價 5,232、上檔 -91.2%、強力放空。
- v0.1（2026-11-29）：初版；以 2026-12-23 收盤計，加權目標價 5,944、上檔 -89.7%、強力放空。
"""
    open(os.path.join(HERE, "README.md"), "w", encoding="utf-8").write(txt)


def VER(RD):
    a1 = RD["A1"].value
    return a1.split("個股模型 ")[1].split("｜")[0]
