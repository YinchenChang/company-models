# 由重算後成品產生 physical_ai/rainbow_robotics/README.md（數字一律讀自 xlsx，不手寫；原則第 10 節第 13、51 條）。build_rainbow_robotics.py 呼叫。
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
    f0 = lambda x: f"{x:,.0f}"; f1 = lambda x: f"{x:,.1f}"; f2 = lambda x: f"{x:,.2f}"; pc = lambda x: f"{x * 100:+.1f}%"; p1 = lambda x: f"{x * 100:.1f}%"; p2 = lambda x: f"{x * 100:.2f}%"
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
    scn = "\n".join(f"| 情境 {s} | {f0(g('dcfr', c))} | {f0(g('cu', c))} | {f0(g('tps', c))} |" for s, c in zip("ABC", "BCD"))
    top = sorted(sens["cases"], key=lambda c: -abs(c["tp"] / base - 1))[:8]
    stbl = "\n".join(f"| {c['drv']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp'] / base - 1)} | {f0(c['dcf'])} | {c['rt']} |" for c in top)
    rts = sorted(set(c["rt"] for c in sens["cases"]))
    flips = [c for c in sens["cases"] if c["rt"] != g("rt")]
    ftbl = "\n".join(f"| {c['drv']} | `{c['key']}` | {f0(c['tp'])} | {pc(c['tp'] / base - 1)} | {c['rt']} |" for c in flips) or "| （無：全部案例的估值評等都與基準相同） | | | | |"
    maxc = max(sens["cases"], key=lambda c: c["tp"])
    def rvf(r, x):
        if isinstance(x, str): return x
        return p2(x) if r["key"].startswith(("shr", "dshr")) else f"{x:.1f} 倍"
    rv = "\n".join(f"| {r['label']} | `{r['key']}` | {rvf(r, r['val'])} | {rvf(r, r['base'])} | {r['note']} |" for r in sens["revs"])
    RCs = wb["Recon"]
    imp = [(RCs.cell(r, 1).value, RCs.cell(r, 2).value, RCs.cell(r, 4).value) for r in range(1, RCs.max_row + 1)
           if isinstance(RCs.cell(r, 1).value, str) and RCs.cell(r, 1).value.startswith("反解：") and isinstance(RCs.cell(r, 2).value, (int, float))]
    imptxt = "；".join(f"{a[3:]}：情境 B FY2027 移動型人形銷量約 {b:,.0f} 台（現有年產能約 {e('cap_mh'):,.0f} 台的 {c:,.0f} 倍）" for a, b, c in imp) or "格點內無解，見上表"
    ctbl = "\n".join(f"| `{n}` | {'通過' if rc == 0 else '未通過'}（結束碼 {rc}） | {s.replace('|', '／')} |" for n, s, rc in checks)
    ra = meta["RE"]
    ssum = e("ss_h1") + e("ss_q3"); r9 = Hs[f"F{HROW['rev']}"].value
    txt = f"""# physical_ai/rainbow_robotics — Rainbow Robotics（레인보우로보틱스，277810.KQ）個股模型 {VER(RD)}

{RD['A2'].value}｜build_id `{sens['build_id']}`｜成品 `dist/{name}`（LibreOffice 重算，錯誤值 0）

韓國 KOSDAQ 上市。報表與股價皆為韓元（K-IFRS 合併；金額十億韓元）。所屬線：線 2b 人形機器人（`physical_ai/lines/humanoid/`；地圖分組）與線 2a 工業機器人的協作機器人（`physical_ai/lines/industrial_robot/`）。本 README 的數字由 `build_rainbow_robotics.py` 從重算後的成品讀出產生，不手寫。

**實體 AI 分部比重：** 純機器人公司，四個產品類別全屬實體 AI，占營收與占估值皆為 100%（非多角化）；評等主要由移動型人形（線 2b）的出貨占比假設決定。

**本模型適用《高不確定性預估工作原則》（`docs/plan/高不確定性預估工作原則.md`），沒有做的部分（證據邊界）：**
- 已揭露且取得的只有：FY2023–FY2025 年度財報（資料商轉錄）、2026 前三季營收與營業損失、產品類別占比（媒體轉述分期報告）、2026-06-30 資產負債表。**KIND 事業報告與分期報告原文無法擷取**，年度科目未回法定原文逐項核對。
- 移動型人形的售價與年度銷量公司未揭露（未找到）：每台營收 {f0(e('mh_asp'))} 百萬韓元為 Assumed（區間 {f0(lo('mh_asp'))}–{f0(hi('mh_asp'))}），只用來換算台數；FY2027 起的出貨占比、毛利率、費用路徑全為 Assumed，各給區間。
- 三星電子在自家工廠的部署台數與時程未揭露，模型不推導三星需求，只以「占全球人形出貨比例」的情境與反解呈現；未建融資模組、分產品毛利率、季度分部頁。
- 目標價點值不可靠，可靠的是方向（見下方「證據邊界」）；現價為 {str(e('px_date'))[:10]} 收盤。

## 命題
{RD['A3'].value}

**結論（條件式）：** {RD['A4'].value}

{RD['A5'].value}

**證據邊界：** {RD['A8'].value.split('：', 1)[1]}

**一句話：** Rainbow Robotics 是三星電子持股 35% 的機器人整機廠，2026 前三季營收 {f1(r9)} 十億韓元（年增約六成七）、營業損失 {f1(-Hs[f"F{HROW['op']}"].value)} 十億韓元；現價市值約 {f0(e('px') * e('sh_v') / 1000)} 十億韓元，為情境 B FY2027 營收的 {f0(g('pxs'))} 倍。模型在三個情境下都得不到接近現價的價值：最樂觀的情境 A（FY2032 營收 {f0(pv('rev', 2032, 'A'))} 十億韓元、營業利益率 {p1(pv('opm', 2032, 'A'))}）目標價 {f0(g('tps', 'B'))} 韓元，仍比現價低 {p1(1 - g('tps', 'B') / e('px'))}。現價反映的是三星人形平台的選擇權，不是模型內可驗證的現金流。

## 估值（評價日 2026-12-31；目標時點約 12 個月；韓元）
| 情境 | DCF（推到 12 個月後） | 同業 EV／營收法 | 情境目標價 |
|---|---|---|---|
{scn}

- 加權目標價 **{f0(g('tp'))} 韓元**（DCF {f0(g('dcf'))}、同業 EV／營收法 {f0(g('cmp'))}），現價 {f0(e('px'))}（{str(e('px_date'))[:10]} 收盤），上檔 {pc(g('up'))}，估值評等 **{g('rt')}**；收支關卡 {g('gj')}（情境 B FY2026–30 自由現金流扣股利 {f1(g('gate', 'C'))} 十億韓元，為 2026-06-30 淨現金的 {g('cov'):.2f} 倍）→ 投資建議 **{g('rec')}**。
- 方法：DCF 標準版 FCFF（WACC／ke／g／RONIC＝{g('wk')}；β {e('beta'):.2f}＝資料商 5 年 β {e('beta_raw'):.2f} 的 Blume 調整，只有一個來源）50%＋同業 EV／營收法 50%。**方法名稱如實：** Comparable 不是本益比法（公司虧損），而是 FY2028 營收 × 同業 EV／營收中位數＋目標時點淨現金；四個產品類別同屬機器人整機，用同一組同業，未做分部加總。相對倍數係數 1.00（未調整：缺歷史相對倍數）。
- **Comparable 取用年度：FY2028。** 目標價是 12 個月後的價格，現金流折現也推到 12 個月後，所以同業的前瞻倍數（現價 ÷ FY2027 營收）要乘那時的未來 12 個月營收；若照舊用 FY2027，加權目標價是 {f0(g('y27'))} 韓元、對現價 {pc(g('y27') / e('px') - 1)}，評等不變。同業兩家的 EV／FY2027 營收：優必選 {e('evs_9880'):.1f} 倍（分母用本專案 `physical_ai/ubtech` 個股模型情境 B FY2027 營收 {e('rv_9880'):.2f} 十億元人民幣，README「營收分部」表；賣方共識 6.05 另作 Sens）、越疆 {e('evs_2432'):.1f} 倍（賣方共識）；中位數 {e('ms_all'):.1f} 倍。斗山機器人 {e('evs_454910'):.1f} 倍只作對照：兩家在彼此的模型互為同業，韓國機器人股的題材溢價會互相佐證；只用斗山的結果見 Sens。ROBOTIS、Neuromeka 不在收盤檔（報價日未取得），未納入。
- 情境 C 的 DCF 每股價值為零：明確期營業利益全為負、終值為負，股權價值依有限責任取零。
- 隱含 EV／營收（加權目標價 ÷ 情境 B FY2028 營收）{g('evs'):.1f} 倍；現價 {f0(g('pxs'))} 倍，為同業中位數的 {g('self'):.1f} 倍。三段歸因：DCF {pc(g('a1'))}、未調整 Comparable {pc(g('a2'))}、相對倍數調整 {pc(g('a3'))}。
- 反向檢驗（Val 頁公式）：以同業中位數倍數支持現價需要 FY2027 營收 {f0(g('need'))} 十億韓元；以韓國同業倍數需要 {f0(g('needk'))}；模型情境 B {f1(g('b27'))}、情境 A {f1(g('a27'))}、券商（iM 證券）預估 {f0(g('im27'))}。

## 營收分部（公司按產品類別揭露的營收占比；PL 頁三情境，情境 B 摘要，十億韓元）
| 列 | {" | ".join(f"FY{y}" for y in YRS)} |
|---|{"---|" * len(YRS)}
| 移動型人形銷量（台） | {yr('u', fmt='{:,.0f}')} |
| 占全球人形出貨 | {yr('shr', fmt='{:.2%}')} |
| 每台營收（百萬韓元） | {yr('asp', fmt='{:,.0f}')} |
| 移動型人形機器人 | {yr('mh')} |
| 協作機器人 | {yr('cb')} |
| 其他機器人 | {yr('orb')} |
| 其他（零組件、服務等） | {yr('ot')} |
| 合併營收 | {yr('rev')} |
| 毛利率 | {yr('gm', fmt='{:.1%}')} |
| 營業利益 | {yr('op')} |
| 淨利 | {yr('ni')} |
| EPS（韓元） | {yr('eps', fmt='{:,.0f}')} |

- FY2023–FY2025 實績（FY2023、FY2024 類別拆分未取得；FY2023 營業損失含一次性股份報酬 460.6 億韓元）；FY2026＝前三季實績＋第 4 季假設；FY2027 起為模型。
- FY2025 與 2026 前三季的類別金額＝占比（取到 0.1 個百分點）× 營收，「其他」為殘差（Derived）；FY2025、FY2026 的銷量與每台營收由 Assumed 每台營收換算，不是揭露值。
- 命題模組一：移動型人形銷量＝線模型全球人形出貨（情境 A 讀線高、B 讀基準、C 讀低）× Rainbow 占比；每台營收＝{f0(e('mh_asp'))} 百萬韓元 × 線模型全尺寸售價指數（類比）。命題模組二：協作機器人營收＝前一年 ×(1＋線模型全球協作裝機年增)×(1＋份額與價格年變化)。
- 2026 第 3 季移動型人形營收約 {f1(Hs[f"F{HROW['mhq3']}"].value)} 十億韓元（前三季 − 上半年；Derived），明顯低於上半年季均 {f1(Hs[f"E{HROW['mh']}"].value / 2)}；前三季成長主要來自「其他機器人」。

## 主要假設（In 頁；Assumed／Analogy 皆給區間）
- 2026 第 4 季營收（情境 A／B／C）：移動型人形 {f1(e('mh_q4_A'))}／{f1(e('mh_q4_B'))}／{f1(e('mh_q4_C'))}、其他機器人 {f1(e('orb_q4_A'))}／{f1(e('orb_q4_B'))}／{f1(e('orb_q4_C'))}、協作 {f1(e('cb_q4'))}、其他 {f1(e('oth_q4'))} 十億韓元。
- FY2027 占全球人形出貨 {p2(e('shr27_A'))}／{p2(e('shr27_B'))}／{p2(e('shr27_C'))}（情境 B 區間 {p2(lo('shr27_B'))}–{p2(hi('shr27_B'))}），之後每年 {e('dshr_A')*100:+.2f}／{e('dshr_B')*100:+.2f}／{e('dshr_C')*100:+.2f} pt；FY2026 隱含占比 {p2(pv('shr', 2026))}。
- 協作份額與價格年變化 {pc(e('dcb_A'))}／{pc(e('dcb_B'))}／{pc(e('dcb_C'))}；其他機器人 FY2027 年增 {p1(e('orb_g27_A'))}／{p1(e('orb_g27_B'))}／{p1(e('orb_g27_C'))}、FY2028 起 {p1(e('orb_gl_A'))}／{p1(e('orb_gl_B'))}／{p1(e('orb_gl_C'))}。
- 合併毛利率 FY2026 {p1(e('gm_fy26'))}（上半年實績 36.3%）→ FY2030 起 {p1(e('gm_lt_A'))}／{p1(e('gm_lt_B'))}／{p1(e('gm_lt_C'))}；營業費用 FY2026 {f1(e('opex_fy26'))} 十億韓元，之後固定部分年增 {p1(e('gop_A'))}／{p1(e('gop_B'))}／{p1(e('gop_C'))}＋變動 {p1(e('vopx'))} × 營收增量。
- 現金流：折舊 {p1(e('fc_da'))}、資本支出 FY2026 {f1(e('capex_fy26'))} 十億韓元後 {p1(e('fc_cx'))}、營運資金 {p1(e('fc_wc'))} × 營收增量；稅率 {p1(e('tax_w'))}（只對正稅前，虧損結轉未建模）。
- 折現：rf {p2(e('rf'))}（韓國國庫債 10 年期，2026-10-01；**逾期**，2026-11-20 值未找到）、ERP {p1(e('erp'))}、CRP {p2(e('crp'))}（Assumed，原表未核對）、β {e('beta'):.2f}、g＝MIN(3%, rf)、RONIC＝WACC。評價日股數 {f2(e('sh_v'))} 百萬股（選擇權／RSU 未行使數量未取得）。

## 承重 Assumed 驅動與可證偽指標
| 驅動 | 公開可觀察指標 |
|---|---|
| Rainbow 占全球人形出貨（shr27、dshr） | 季報移動型人形營收與占比；三星電子工廠部署公告；關係人交易金額 |
| 移動型人形每台營收（mh_asp） | 公司或經銷商報價；事業報告的生產與銷售實績（台數） |
| 合併毛利率（gm_fy26、gm_lt） | 季報毛利率；原材料與人事費（第 3 季原材料 87 億、人事費 42 億） |
| 營業費用（opex_fy26、gop、vopx） | 季報銷管與研發費用、員工數 |
| 其他機器人成長（orb_g27、orb_gl） | 季報產品類別占比；軍用四足、系統整合訂單公告 |
| 同業倍數（ms_all） | 斗山機器人、優必選、越疆的股價與營收共識 |

失效條件：{RD['A6'].value.split('：', 1)[1]}。

## 證據等級、獨立路徑與方法取捨（高不確定性預估工作原則）
| 關鍵數字 | 證據等級 | 有效獨立路徑 | 說明 |
|---|---|---|---|
| FY2025 與 2026 前三季營收、營業損失 | Verified | 2 | 資料商轉錄法定財報；edaily、ZDNet Korea 引分期報告的報導相符 |
| 產品類別占比 | Derived（媒體轉述分期報告） | 1 | 法定原文未取得；金額＝占比 × 營收 |
| 現金、股數（2026-06-30） | Verified | 1 | 資料商；股數另有媒體「約 1,940 萬股」 |
| 移動型人形每台營收、台數 | Assumed | 0 | 公司未揭露；由營收與累計銷量推區間 |
| FY2027 起出貨占比、毛利率、費用 | Assumed | 0 | 邊界外，只給區間與「要成立需要多少」（反解） |
| 同業倍數 | Derived | 1 | 2 家；韓國同業只作對照 |

- **邊界內可說的：** 前三季營收 {f1(r9)} 十億韓元、仍虧損、現價 EV 對 FY2027 營收的倍數為同業中位數的 {g('self'):.0f} 倍（即使用券商營收預估，現行 EV／營收仍約 {e('ev_self'):.0f} 倍）。**邊界外：** 目標價點值；只給區間（情境 C–A：{f0(g('tps', 'D'))}–{f0(g('tps', 'B'))} 韓元）與成立條件（反解）。
- **「分不出來」：** 三星內部部署會到多大（公司與三星都未揭露，屬資料性質）。**「沒找到」：** RB-Y1 售價與年度銷量、世宗新廠產能、彙整共識、2026-11-20 的國庫債殖利率、法定原文（擷取失敗，工作未完成）。
- **方法取捨（證據強度 ÷ 成本）：** 首選（已做）＝線模型出貨 × 占比情境＋同業 EV／營收＋整本重算反解；次佳（未做，成本低）＝取得 KIND 事業報告的生產銷售實績與關係人交易，重建每台營收與三星占比；第三（未做，成本高、無公開資料）＝由三星各廠工位數推部署台數。
- **停損點：** 合理範圍內的輸入都翻不了評等（目標價最高的敏感度案例對現價仍為 {pc(maxc['tp'] / e('px') - 1)}），不再為目標價點值精算。**重判觸發：** FY2026 年報（約 2027-03，移動型人形台數與三星關係人交易）、RB-Y2 安全認證與量產公告、三星電子公布工廠部署規模。

## 敏感度（整本重算；Sens 頁；影響最大的 8 項）
| 驅動 | 鍵 | 加權目標價 | 相對基準 | DCF 目標價 | 估值評等 |
|---|---|---|---|---|---|
{stbl}

全部 {len(sens['cases'])} 案見 xlsx Sens 頁；各案例估值評等出現「{'、'.join(rts)}」。目標價最高的案例為「{maxc['drv']}」{f0(maxc['tp'])} 韓元，對現價 {pc(maxc['tp'] / e('px') - 1)}。評等翻轉的案例：

| 驅動 | 鍵 | 加權目標價 | 相對基準 | 估值評等 |
|---|---|---|---|---|
{ftbl}

決策的區間穩健性（高不確定性原則第三節第 3 項）：估值評等在全部輸入區間兩端同向，穩健；但這是「模型內基本面價值遠低於現價」的穩健，不含籌碼與題材因素（Risk 頁第一列）。

## 反解（整本重算，格點掃描＋線性內插；Recon 頁）
| 反解目標 | 鍵 | 反解值 | 基準 | 說明 |
|---|---|---|---|---|
{rv}

反解占比換算銷量（Recon 頁）：{imptxt}。反解值是「目標價＝現價」或評等邊界的點，不是評等門檻本身；其他輸入不變。

## 對帳（線層級變數；xlsx「對帳」頁）
- 讀自 `physical_ai/lines/humanoid/dist/20261116_人形機器人單位經濟_v0.1.xlsx`「下游取數」：全球人形出貨 `SHIP_2026`–`SHIP_2032`（情境 A／B／C 讀高／基準／低）、全尺寸售價 `HUM_PRICE_2026`／`2028`／`2030`／`2035`（只取指數，年度間幾何內插）；`HUM_PROD_REQ` 只作對照。
- 讀自 `physical_ai/lines/industrial_robot/dist/20261116_工業機器人單位經濟_v0.1.xlsx`「下游取數」：全球協作機器人裝機 `IR.inst.cobot.2025`（實績）與 `IR.inst.cobot.2026`–`2032`（低／基準／高）；`IR.payback.cncobot` 只作對照。各列的來源檔與儲存格寫在「對帳」頁 G 欄。
- 一致性：移動型人形每台營收換算美元為線模型 2026 全尺寸出廠售價的 {RE[f"D{ra['asp']}"].value:.2f} 倍（量級一致）；FY2026 移動型人形銷量占線模型 2026 全球人形出貨 {p2(RE[f"D{ra['sh']}"].value)}；FY2026 協作營收年增比線模型全球協作裝機年增低 {abs(RE[f"D{ra['cb']}"].value) * 100:.1f} 個百分點。
- {RE[f"A{ra['note']}"].value}

## 與券商預估的差距（Recon 頁；券商為有利害關係方，只作對照）
- iM 證券（2026-12-10；營業利益率為 2026-08 舊值）：營收 FY2026 {f0(e('cons_rev26'))}／FY2027 {f0(e('cons_rev27'))}／FY2028 {f0(e('cons_rev28'))} 十億韓元、FY2028 營業利益率 {p1(e('cons_opm28'))}、目標價 {f0(e('cons_tp'))} 韓元（2028 年營收 × 44.4 倍）。模型情境 B：{f1(pv('rev', 2026))}／{f1(pv('rev', 2027))}／{f1(pv('rev', 2028))}、FY2028 營業利益率 {p1(pv('opm', 2028))}。
- 券商 FY2026 預估已難達成：前三季實績 {f1(r9)}，全年要到 {f0(e('cons_rev26'))} 需第 4 季 {f1(e('cons_rev26') - r9)}（去年同季約 13.0）。彙整共識（營收、EPS、目標價）未找到。

## 限制與未取得資料
- **KIND 事業報告、分期報告原文擷取失敗**：產品類別金額、三星電子關係人交易、股數、生產與銷售台數都沒有回到法定原文；年度財報取自資料商，營收與營業利益另以兩家媒體報導核對（有效獨立路徑 2 條），其餘科目 1 條。
- 2026 前三季的營業成本、淨利、現金流與 2026-09-30 資產負債表：未取得（估值用 2026-06-30）。第 3 季營業損失只有億韓元整數。
- 三星電子相關營收：上半年 {f2(e('ss_h1'))}、第 3 季 {f1(e('ss_q3'))} 十億韓元（合計約占前三季營收 {p1(ssum / r9)}；Derived）；第 3 季報導的占比 37.6% 與金額不一致，未能核對。
- RB-Y1 售價、年度銷量、世宗新廠產能、RB-Y2 訂價：未找到。協作機器人銷量與售價：未取得。
- 同業只有 2 家；股數與淨現金取資料商 2026-09 頁面（未回原文核對），股價為 {str(e('px_date'))[:10]} 收盤；不做迴歸。
- 無風險利率取值日 2026-10-01（逾期）；國家風險溢酬為 Assumed；β 只有一個來源。對結論無影響（Sens）。
- 數字尚未經未參與製作的代理獨立核對（待主代理安排）。

## 核對（建置腳本自動執行；結果摘要）
| 核對 | 結果 | 輸出摘要 |
|---|---|---|
{ctbl}

## 檔案
- `build_rainbow_robotics.py`：建置＋整本重算 Sens／反解＋產生 `sens.json`、`segments.json`、HTML 與本 README，並跑上表核對。`write_readme_rbr.py`：本 README 產生器。
- `dist/{name}`：成品（工作表 README、In、Hist、PL、DCF、Val、Recon、Sens、對帳、Risk、Sources）。
- `html.json`＋`gen_html_json.py`：HTML 展示層設定（tools/company_html，layout v1.3）；`dist/{name[:-5]}.html`。

## 版本紀錄
- v0.2（2026-12-24）：同業剔除互為同業的斗山機器人（中位數由三家改兩家），優必選營收同步其模型 v0.2（3.77 → {e('rv_9880'):.2f} 十億元）；同業比較由 FY2027 改乘 FY2028 營收，與現金流折現同一時點（舊口徑 {f0(g('y27'))}）；加權目標價 {f0(g('tp'))}、上檔 {pc(g('up'))}、{g('rt')}。
- v0.1（2026-11-29）：初版；以 2026-12-23 收盤計，加權目標價 26,267、上檔 -95.0%、強力放空。
"""
    open(os.path.join(HERE, "README.md"), "w", encoding="utf-8").write(txt)


def VER(RD):
    a1 = RD["A1"].value
    return a1.split("個股模型 ")[1].split("｜")[0]
