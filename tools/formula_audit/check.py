#!/usr/bin/env python3
"""算式稽核：不執行模型的公式，照規格另算一次，並把每一種算式寫法和「已讀過」的清單比對。

用法：
  python3 tools/formula_audit/check.py            # 檢查；有未登錄的「不符」以 1 結束，「提醒」不擋
  python3 tools/formula_audit/check.py --only abb # 只看路徑含 abb 的模型（可給多個）
  python3 tools/formula_audit/check.py --accept   # 讀過提醒後，把目前的寫法登錄為已讀（只加不刪；先逐條讀過再用）

  python3 tools/formula_audit/check.py --diff origin/main   # 列出和 main 比，哪些列的公式改了（給人讀，不擋）

檢查項目（說明見 README.md）：
  A 重算 DCF：由輸入與損益列另算折現率、FCFF、折現、終值、企業價值、每股價值（規格 docs/plan/個股DCF標準規格.md）。不符會擋。
  A 估值在 Val 頁的模型：另有一檔一筆的口徑表（val_recalc.py），從輸入與營業利益列重算到 DCF 目標價。不符會擋；沒有登錄口徑也會擋。
  A2 所有版型共通：WACC 權重合成、終值基期、企業價值加總、折現年數、模型自帶「應為 0」列、虧損年稅盾。不符會擋。
  B 結論：由加權目標價與現價重算上檔空間與評等；DCF 與 Comparable 的加權。不符會擋。
  C 關鍵列的算式寫法：把儲存格位址換成它指到的列名後，與 reviewed.csv 比對；沒讀過的新寫法列為提醒。
  D 同一列前後年度的公式不一致：與 reviewed.csv 比對；新的列為提醒。
  G 引用錯欄：同一列裡某一年引用到別的年度。不符會擋；單獨一種寫法、比不出來的列為提醒。
  H 同業倍數：重算 Comparable 目標價，反推它乘的是哪幾年的數字，和目標日起算的日曆權重比。差三個月以上會擋，一到三個月提醒。
  F 附表：敏感度每案的上檔、反解表的基準值與升降級界線，和主結論用同一個現價與評等。不符會擋。
  E 公式差異（--diff）：每次改模型時，逐列列出公式怎麼改。
本程式不含任何模型參數，也不改任何模型。
"""
import csv
import json
import math
import os
import re
import subprocess
import sys
from concurrent.futures import ProcessPoolExecutor

import openpyxl
import cols
import peers
import val_recalc
from openpyxl.utils import column_index_from_string as colno

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
REVIEWED = os.path.join(HERE, "reviewed.csv")
KNOWN = os.path.join(HERE, "known.csv")
FSHEETS = ("DCF", "Val", "CF", "PL", "PL_A", "PL_C")
num = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool)
lab = lambda r: r[0].strip().lstrip("＝= ") if r and isinstance(r[0], str) else ""


# ---------- A 重算 DCF（共用算式版型：tools/fcff_dcf.py 產生的 DCF 頁） ----------
def rel(a,b): return abs(a-b)/max(abs(b),1e-9) if num(a) and num(b) else None
def run_shared(d,n):
    v=lambda k,dv=None:(n[k][2] if k in n and num(n[k][2]) else dv); X=d['DCF']; iss=[]; note=[]
    def ck(name,mine,mod,tol=1e-6,abs_=1e-6):
        if not num(mod): iss.append((name,mine,mod,'缺')); return
        if abs(mine-mod)>max(abs_,tol*abs(mod)): iss.append((name,mine,mod,mine/mod-1 if mod else None))
    ke=v('rf')+v('beta')*(v('erp')+(v('crp',0)))
    E=v('px')*v('sh_v'); Db=v('debt_v')+v('lease_v',0)
    W=lambda E:(E*ke+Db*v('kd')*(1-v('tax_w')))/(E+Db)+v('wacc_adj',0)
    w=W(E)
    if v('mi_v',0) and abs(W(E+v('mi_v'))-v('wacc'))<1e-9 and abs(w-v('wacc'))>1e-9: note.append('折現率權重的股權含少數股權'); w=W(E+v('mi_v'))
    g=min(v('g_cap'),v('rf')); ro=w+v('ronic_sp',0)
    nc=v('cash_v')+v('inv_k',1)*v('inv_v',0)-Db-v('mi_v',0)
    ck('ke',ke,v('ke')); ck('WACC',w,v('wacc')); ck('g',g,v('g_tv')); ck('RONIC',ro,v('ronic')); ck('淨現金',nc,v('dcf_nc'))
    # blocks
    H=[i for i,r in enumerate(X) if re.match(r'情境 [ABC]([（：:]|$)',lab(r).strip()) ]
    yrs=None
    fr=next(r for r in X if lab(r).startswith('評價日後占該年度比例')); fr=[x for x in fr[2:] if num(x)]
    tps={}
    for h in H:
        s=lab(X[h]).strip()[3]
        if s in tps: continue
        B={}
        for r in X[h+1:h+27]:
            if lab(r) and lab(r) not in B: B[lab(r)]=r
        def row(p): 
            k=[k for k in B if k.startswith(p)]; return [x if num(x) else 0 for x in B[k[0]][2:2+len(fr)]]
        sc=lambda p: B[[k for k in B if k.startswith(p)][0]][2]
        rev,ebit,tx,da,cx,wc=row('營收'),row('營業利益'),row('稅率'),row('＋折舊'),row('− 資本支出'),row('− 營運資金增加')
        inc=row('營收增量'); mf=row('無槓桿')
        for i in range(1,len(fr)): ck(f'{s} 營收增量{i}',rev[i]-rev[i-1],inc[i])
        fc=[]
        for i in range(len(fr)):
            nop=ebit[i]-max(0,ebit[i])*tx[i]; x=nop+da[i]-cx[i]-wc[i]; fc.append(x); ck(f'{s} FCFF 年{i+1}',x,mf[i],1e-6,1e-6)
            if num(v('fc_wc')): ck(f'{s} 營運資金 年{i+1}',v('fc_wc')*inc[i],wc[i])
        t=0; pv=0
        for i,x in enumerate(fc):
            mid=t+fr[i]/2; t+=fr[i]; pv+=x*fr[i]/(1+w)**mid
        nopL=ebit[-1]-max(0,ebit[-1])*tx[-1]
        tv=nopL*(1+g)*(1-g/ro)/(w-g); ptv=tv/(1+w)**t
        ck(f'{s} 明確期現值',pv,sc('明確期現值合計')); ck(f'{s} 終值',tv,sc('終值（最後')); ck(f'{s} 終值現值',ptv,sc('終值現值')); ck(f'{s} EV',pv+ptv,sc('企業價值 EV'))
        stub=v('stub_frac',0)*fc[0]
        sr=[r for r in d['Val'] if lab(r).startswith('＋Stub')]
        ms=sr[0]['ABC'.index(s)+1] if sr else None
        if num(ms) and abs(ms-stub)>1e-6*max(1,abs(ms)): note.append(f'{s} stub 自訂 {ms:.4g}（預設 {stub:.4g}）'); stub=ms
        stub-=v('stub_div',0)
        if min(ebit)<0: note.append(f'{s} 有虧損年')
        ps=max(0,(pv+ptv+nc+stub)/v('sh_v')); mps=sc('每股價值（評價日'); 
        ck(f'{s} 每股（評價日）',ps,mps); p12=max(0,mps*(1+v('ke'))**v('t_tgt')-v('dps_tgt',0)); ck(f'{s} 每股（12 個月後）',p12,sc('每股價值推到'))
        tps[s]=max(0,ps*(1+ke)**v('t_tgt')-v('dps_tgt',0))
    W={s:v('tp_w'+s) for s in 'ABC'}
    if abs(sum(W.values())-1)>1e-9: iss.append(('權重合計',sum(W.values()),1,''))
    tp=sum(W[s]*tps[s] for s in tps)
    V=d['Val']; fnd=[(r[1],lab(r)) for r in V if lab(r).startswith('DCF 目標價') and num(r[1])]
    ck('DCF 目標價',tp,fnd[0][0] if fnd else None)
    return iss,tp,note


# ---------- A 重算 DCF（各模型自有的 DCF 頁） ----------
def nums(r): return [x for x in r[1:] if num(x)]
def find(rows,*pats,multi=False):
    for p in pats:
        for i,r in rows:
            if re.search(p,lab(r)) and nums(r): return i,r
    return None,None
def rate(d,n,names,pats):
    for k in names:
        if k in n and num(n[k][2]): return n[k][2]
    for s in ('DCF','Val'):
        for r in d.get(s,[]):
            for p in pats:
                if re.match(p,lab(r)) and nums(r): return nums(r)[0]
def run_own(d,n):
    v=lambda k,dv=None:(n[k][2] if k in n and num(n[k][2]) else dv); X=[ [ (c.split('｜',1)[1] if isinstance(c,str) and re.match(r'情境 [ABC]｜',c) else c) if j==0 else c for j,c in enumerate(r)] for r in d['DCF']]
    S=[re.match(r'(情境 ?)?([ABC])',lab(r)) for r in d['DCF']]
    iss=[]; done=set(); note=[]
    def ck(name,mine,mod,tol=1e-6,abs_=1e-6):
        done.add(name.split(' ',1)[-1].split(' 年')[0])
        if mine is None or not num(mod): return
        if abs(mine-mod)>max(abs_,tol*abs(mod)): iss.append((name,mine,mod,mine/mod-1 if mod else None))
    ke=rate(d,n,['ke'],[r'ke（',r'股權成本']); w=rate(d,n,['wacc'],['WACC(＝|$|（)']); g=rate(d,n,['g_tv'],['永續成長率']); ro=rate(d,n,['ronic'],['RONIC','永續期 RONIC'])
    pick=lambda rx: [nums(r)[0] for r in d['DCF'][:14] if re.search(rx,lab(r)) and nums(r) and not re.search('檢查|權重|占',lab(r))]
    WS=[x for x in [w]+pick('WACC|折現率') if x is not None]; RS=[x for x in [ro]+pick('RONIC') if x is not None]; w0,ro0=w,ro   # 多分部模型：各區塊用自己的折現率
    # rates
    if all(v(k) is not None for k in ('rf','beta','erp')):
        k2=v('rf')+v('beta')*(v('erp')+v('crp',0)); 
        if ke is not None: ck('- ke',k2,ke)
    if all(v(k) is not None for k in ('g_cap','rf')) and g is not None: ck('- g',min(v('g_cap'),v('rf')),g)
    if w is not None and ro is not None and v('ronic_sp') is not None: ck('- RONIC',w+v('ronic_sp'),min(RS,key=lambda r:min(abs(r-x-v('ronic_sp')) for x in WS)) if len(WS)>1 and min(abs(r-x-v('ronic_sp')) for r in RS for x in WS)>1e-9 else (ro if len(WS)==1 else w+v('ronic_sp')))
    hs=[i for i,r in enumerate(X) if re.search(r'情境 ?[ABC]',lab(r)[:14]) and not nums(r)]
    out={}; names=set()
    for a,h in enumerate(hs):
        s=re.search(r'情境 ?([ABC])',lab(X[h])).group(1)
        name=re.sub(r'（.*?）','',lab(X[h])); s0=s
        if s in out:
            if name in names or not re.search('[：:]',name): continue
            s=s+'2'
        names.add(name)
        e=hs[a+1] if a+1<len(hs) else min(len(X),h+45)
        rows=[(i,X[i]) for i in range(h+1,e)]
        q=lambda *p: find(rows,*p)[1]
        eb,no,da,cx,wc,fc=q('^EBIT','^營業利益'),q('^NOPAT($|＝EBIT|（)','^稅後營業利益'),q('^＋?折舊'),q('^−? ?資本支出'),q('^−? ?營運資金增加'),q('^FCFF$',' FCFF$','^無槓桿自由現金流','^FCFF(?! ?現值)')
        yr,df,pv=q('^折現年數','^折現期間','折現時點（年'),q('^折現因子'),q('^FCFF 現值','^現值')
        N=len(nums(fc)) if fc else 0; CO=[j for j,x in enumerate(fc) if j and num(x)] if fc else []
        if not N: note.append(s+' 無 FCFF 列'); continue
        hd=[r for i,r in rows if lab(r)=='項目' ]
        if hd: CO=[j for j in CO if not(j<len(hd[0]) and hd[0][j]=='終值')]; N=len(CO)
        L=lambda r: [r[j] if j<len(r) and num(r[j]) else None for j in CO] if r else [None]*N
        eb,no,da,cx,wc,F,yr,df,pv=map(L,(eb,no,da,cx,wc,fc,yr,df,pv))
        if None not in (df[-1],yr[-1]) and yr[-1] and df[-1]>0 and WS:
            wi=df[-1]**(-1/yr[-1])-1; w=min(WS,key=lambda x:abs(x-wi)); sp=v('ronic_sp',0) or 0; ro=min(RS,key=lambda x:abs(x-w-sp)) if RS else None
        def pos(r): return next((i for i,x in rows if x is r),None)
        rn,rf=q('^NOPAT($|＝EBIT|（)','^稅後營業利益'),q('^FCFF$',' FCFF$','^無槓桿自由現金流','^FCFF(?! ?現值)')
        parts=[]
        if rn is not None:
            i0,i1=pos(rn),pos(rf)
            for i,r in rows:
                if i0<i<i1 and nums(r) and re.match('[＋+−－-]',X[i][0].strip()) : parts.append((X[i][0].strip()[0] in '＋+',L(r)))
        taxr=[]
        for i in range(N):
            if parts and no[i] is not None and F[i] is not None:
                c1=no[i]+sum(p[1][i] or 0 for p in parts); c2=no[i]+sum((p[1][i] or 0)*(1 if p[0] else -1) for p in parts)
                x=c1 if abs(c1-F[i])<abs(c2-F[i]) else c2; ck(f'{s} FCFF 年{i+1}',x,F[i])
            if None not in (eb[i],no[i]) and eb[i]:
                t=1-no[i]/eb[i]; taxr.append(t)
                if eb[i]<0 and abs(t)>1e-9: iss.append((f'{s} 虧損年認列稅盾 年{i+1}',eb[i],no[i],t))
            if None not in (df[i],yr[i]) and w: ck(f'{s} 折現因子 年{i+1}',(1+w)**-yr[i],df[i])
        if taxr: note.append(f'{s} 稅率 {min(taxr):.3f}-{max(taxr):.3f}'+(f'/{v("tax_w"):.3f}' if v('tax_w') is not None else ''))
        if None not in yr and N>1:
            st_=[round(yr[i+1]-yr[i],3) for i in range(N-1)]
            if any(abs(x-1)>0.01 for x in st_[1:]) : note.append(f'{s} 年數 {yr}')
            y0=yr
        spv=q('^明確期.*現值'); tv=q('^終值（(?!替代)','^永續價值（','^終值$'); ptv=q('^終值現值','^永續價值現值'); ev=q('^企業價值')
        spv,tv,ptv,ev=[nums(x)[0] if x else None for x in (spv,tv,ptv,ev)]
        rp=q('^FCFF 現值','^現值')
        if None not in pv and spv is not None and abs(sum(pv)-spv)>1e-6*abs(spv) and '終值' in str(X[h+1]): pv=pv
        if None not in pv and spv is not None: ck(f'{s} 明確期現值合計',sum(pv),spv)
        if None not in df+pv:
            fr=[pv[i]/(F[i]*df[i]) if F[i] else 1 for i in range(N)]
            if any(abs(x-1)>1e-6 for x in fr[1:]): iss.append((f'{s} 現值比例異常',str([round(x,3) for x in fr]),1,None))
            if abs(fr[0]-1)>1e-6: note.append(f'{s} 首年計入 {fr[0]:.3f}')
        nx=q('^NOPAT FY20','^FY20.. NOPAT'); nx=nums(nx)[0] if nx else None
        if None not in (w,g,ro,tv) and w!=g and (nx is not None or no[-1] is not None):
            base=no[-1]*(1+g) if no[-1] is not None else nx
            if nx is not None and abs(base-nx)>1e-6*abs(nx): note.append(f'{s} 終值基數自訂 {nx:.4g} 對 {base:.4g}'); base=nx
            m=base*(1-g/ro)/(w-g)
            if tv==0 and m<0: note.append(s+' 終值下限 0')
            else: ck(f'{s} 終值',m,tv)
        if None not in (tv,ptv,w,yr[-1]) and tv:
            T=-math.log(ptv/tv)/math.log(1+w) if ptv/tv>0 else None
            if T is not None and abs(T-(yr[-1]+0.5))>1e-3: iss.append((f'{s} 終值折現年數',yr[-1]+.5,T,None))
            done.add('終值折現年數')
        if None not in (spv,ptv,ev): ck(f'{s} EV',spv+ptv,ev)
        ie,re_=find(rows,'^企業價值'); iq,rq=find(rows,'^股權價值'); 
        ps=q('^每股價值（評價日','^每 ADS 價值','^每股價值'); 
        if rq and re_ and ie<iq:
            mid=[(X[i][0].strip(),nums(r)[0]) for i,r in rows if ie<i<iq and nums(r) and not re.match('終值|永續價值|檢查|隱含|評價日→',X[i][0].strip())]
            ev0=nums(re_)[0]; eq=nums(rq)[0]
            roll=[x for l,x in mid if l.startswith('淨現金') and '滾到' in l]; oth=[(l,x) for l,x in mid if '滾到' not in l]
            c=[ev0+sum(x for l,x in mid), ev0+sum(-x if l[0] in '−－-' else x for l,x in mid)]
            if roll: c+=[ev0+roll[0], ev0+roll[0]+sum(-abs(x) for l,x in oth if l[0] in '−－-')]
            ck(f'{s} 股權價值',min(c,key=lambda y:abs(y-eq)),eq)
            if ps:
                p=nums(ps)[0]
                if p>0: out[s]=(eq/p,)
                elif eq>0: iss.append((f'{s} 每股 0 但股權為正',eq,p,None))
                sh=v('sh_v')
        p12=q('^DCF 情境價值推到','^推到目標時點','^DCF 情境目標價')
        allps=[nums(r)[0] for i,r in rows if re.match('^每(股| ADS )價值（評價日',lab(r)) and nums(r)]
        out.setdefault(s,(None,)); out[s]=out[s]+(allps[-1] if allps else None,nums(p12)[0] if p12 else None)
    r=[x[0] for x in out.values() if x[0]]
    if r:
        if max(r)/min(r)-1>1e-6: iss.append(('股權÷每股 三情境不同',min(r),max(r),max(r)/min(r)-1))
        sh=v('sh_v'); 
        if sh: note.append(f'除數/sh_v={r[0]/sh:.5g}')
    if ke is not None and v('t_tgt') is not None:
        dv={s:(x[1]*(1+ke)**v('t_tgt')-x[2]) for s,x in out.items() if x[1] and x[2]}
        if dv: note.append('期間股利 '+','.join(f'{x:.4g}' for x in dv.values())+f' / dps_tgt {v("dps_tgt")}')
    return iss,out,note,done


# ---------- A2 所有版型共通：WACC、終值、企業價值、折現年數（由頁面上的列反推，不靠特定版型） ----------
def cells(r): return {j: x for j, x in enumerate(r) if j and num(x)}
def run_common(d, n):
    """回傳（不符清單, 已檢查項目）。終值：由終值反推基期 NOPAT，須等於某一情境最後一年的 NOPAT。"""
    iss = []; done = set()
    rows = [(s, i, lab(r).split("｜", 1)[-1] if re.match(r"情境 ?[ABC]", lab(r)) else lab(r), r) for s in ("DCF", "Val", "CF", "PL") if s in d for i, r in enumerate(d[s])]
    pick = lambda rx, no="檢查|對照|敏感|÷ ?現價|隱含|占": [x for s, i, l, r in rows if s in ("DCF", "Val") and re.search(rx, l) and not re.search(no, l) for x in list(cells(r).values())[:3]]
    nm = lambda *k: [n[x][2] for x in k if x in n and num(n[x][2])]
    W = {round(x, 12) for x in nm("wacc", "WACC") + pick(r"^(.{0,8}WACC|.*折現率)") if 0.01 < x < 0.5}
    G = {round(x, 12) for x in nm("g_tv", "g_dcf") + pick(r"^永續(期)?成長率") if 0 <= x < 0.06}
    RO = {round(x, 12) for x in nm("ronic", "RONIC") + pick(r"^(永續期 ?|終值 ?)?RONIC") if 0.01 < x < 0.6} | W
    # WACC＝股權權重 × ke ＋（1 − 股權權重）× 稅後債務成本
    ke = nm("ke") + pick(r"^(股權成本|ke|股東權益成本|權益成本)"); kd = nm("kd_at") + pick(r"^稅後.{0,3}(債|負債|kd)|^稅後 ?kd"); we = nm("w_e") + pick(r"^(股權|權益).{0,2}(權重|占比|比重)", "檢查|對照|敏感")
    if W and ke and kd and we:
        done.add("WACC"); adj = (nm("wacc_adj") or [0])[0]
        if not any(abs(e * a + (1 - e) * b + z - w) < 1e-6 for w in W for e in we for a in ke for b in kd for z in (0, adj)): iss.append(("WACC（權重合成）", we[0] * ke[0] + (1 - we[0]) * kd[0] + adj, sorted(W)[0], None))
    # 終值
    base = [x for s, i, l, r in rows if re.search(r"NOPAT|稅後營業利益|稅後淨營業利益", l) and not re.search("檢查|對照|÷", l) for x in cells(r).values()]
    T = [x for s, i, l, r in rows if re.search(r"(永續價值|終值).{0,4}折現(時點|年數|期間)", l) for x in cells(r).values() if 1 < x < 25]
    TV = [(l, x) for s, i, l, r in rows if s in ("DCF", "Val") and re.search(r"^(終值|永續價值)(（|＝|$)", l) and not re.search("現值|占|替代|對照|檢查", l) for x in cells(r).values() if x > 0]
    if not TV and T: TV = [(l, x * (1 + w) ** t) for s, i, l, r in rows if s in ("DCF", "Val") and re.search(r"^(終值|永續價值)(折)?現值", l) for x in cells(r).values() if x > 0 for w in W for t in T]; multi = True
    else: multi = False
    if TV and W and G and base:
        ok = lambda x: any(abs(b * m - x) <= 1e-6 * abs(x) for w in W for g in G for ro in RO if w > g for m in ((1 + g) * (1 - g / ro) / (w - g), (1 - g / ro) / (w - g)) for b in base)
        # 第二種乘數只給「已乘 (1＋g) 的次年 NOPAT」列；有這種列才准用
        nxt = any(re.search(r"NOPAT.{0,3}(FY20)?\d\d.*(1 ?＋ ?g|1 ?\+ ?g)|^FY20\d\d NOPAT|NOPAT FY20", l) for s, i, l, r in rows)
        if not nxt: ok = lambda x: any(abs(b * (1 + g) * (1 - g / ro) / (w - g) - x) <= 1e-6 * abs(x) for w in W for g in G for ro in RO if w > g for b in base)
        done.add("終值"); hit = [ok(x) for l, x in TV]
        if (multi and sum(hit) < 1) or (not multi and not all(hit)): iss.append(("終值基期對不到 NOPAT", TV[hit.index(False)][1], None, None))
    # 企業價值＝明確期現值＋終值現值（同頁、同欄、由上往下最近的一組）
    pv = tv = None
    for s, i, l, r in rows:
        if s not in ("DCF", "Val"): continue
        if re.search(r"^明確期.*現值", l): pv = (s, i, cells(r))
        elif re.search(r"^延伸期.*FCFF.*現值", l) and pv and pv[0] == s: pv = (s, pv[1], {j: x + cells(r).get(j, 0) for j, x in pv[2].items()})
        elif re.search(r"^(終值|永續價值)(折)?現值", l): tv = (s, i, cells(r))
        elif re.search(r"^(DCF ?)?(企業價值|EV)", l) and not re.search("÷|對照|下限|占|倍|檢查|加權用", l) and pv and tv and pv[0] == tv[0] == s and 0 < i - pv[1] < 14:
            for j, x in cells(r).items():
                if j in pv[2] and j in tv[2]:
                    done.add("企業價值")
                    if abs(pv[2][j] + tv[2][j] - x) > 1e-6 * max(1, abs(x)): iss.append(("企業價值＝明確期＋終值", pv[2][j] + tv[2][j], x, None))
            pv = tv = None
    # 折現年數：相鄰年差 1；第一段不是整年時，第一期＝其長度的一半，第二期＝長度＋0.5
    for s, i, l, r in rows:
        if s == "DCF" and re.search(r"^折現(年數|期間|時點)", l):
            y = list(cells(r).values())
            if len(y) < 4: continue
            if y[-1] > y[-2] + 1.4: y = y[:-1]
            done.add("折現年數"); full = [b - a for a, b in zip(y[1:], y[2:])]
            if any(abs(x - 1) > 0.01 for x in full[:-1]): iss.append(("折現年數間隔", full[0], 1, None))
            if not -1e-9 <= y[0] <= 1.02: iss.append(("第一期折現年數", 0.5, y[0], None))   # 評價日各檔不同，只查範圍；確切日期看算式比對
    # 模型自帶的「應為 0」檢查列（多數含 WACC 由輸入重算）
    for s, i, l, r in rows:
        if re.search(r"應為 ?0", l) and s in ("DCF", "Val"):
            if "WACC" in l: done.add("WACC")
            if any(abs(x) > 1e-4 for x in cells(r).values()): iss.append(("模型自帶檢查列不為 0：" + l[:24], 0, max(map(abs, cells(r).values())), None))
    return iss, done


# ---------- B 結論 ----------
def first(rows,*pats,bad=None,txt=False):
    for p in pats:
        for r in rows:
            l=lab(r)
            if re.search(p,l) and not(bad and re.search(bad,l)):
                xs=[x for x in r[1:6] if (isinstance(x,str) and x!='—' if txt else num(x))]
                if xs: return xs[0],l
    return None,None
def rate5(u): return '強力買進' if u>.5 else '買進' if u>.25 else '中立' if u>=-.25 else '放空' if u>=-.5 else '強力放空'
def conclusion(d,n):
    V=d['Val']; out=[]; v=lambda k:(n[k][2] if k in n and num(n[k][2]) else None)
    B='歸因|貢獻|加回|未調整|÷|上檔|隱含|相對現價|只作對照|各占|差|檢查|讀法|只看'
    dc,_=first(V,r'^DCF 目標價（.*情境加權',r'^DCF.*目標價.*加權',r'^DCF 目標價（(三?情境|推到|單純)',r'^DCF 目標價$',r'^DCF.*目標價.*加權',r'^① ?DCF|^DCF 目標價',bad=B)
    cm,_=first(V,r'^Comparable.*目標價.*進加權',r'^Comparable 目標價（.*調整後',r'^Comparable 目標價（情境加權',r'^Comparable.*目標價.*情境加權',r'^Comparable 目標價.*進加權',r'^Comparable 目標價（相對倍數調整後',r'^② ?Comp',r'^Comparable 目標價',r'^(SOTP|分部加總).*目標價',bad=B+'|不進|A／B／C')
    tp,_=first(V,r'^目標價（DCF 與',r'^加權目標價(（|＝)',r'^③ 加權',r'^加權目標價',r'^目標價（(NT|US|HK|港|元|日|韓|美)',r'^目標價$',bad='歸因|貢獻|加回|÷|上檔|隱含|相對現價|各占|差|檢查|讀法')
    up,_=first(V,r'^上檔空間：加權',r'^上檔空間（相對現價）',r'^上檔空間$',r'^上檔空間（加權',r'^上檔空間',r'^加權目標價上檔空間',bad='級距|歸因|Comparable|：DCF')
    px=v('px_chf') if v('px_chf') is not None else v('px')   # ABB：以美元計算、以瑞士法郎報價
    if px is None: px,_=first(V,r'^現價(（|$)',bad='÷')
    rt,_=first(V,r'^估值評等',r'^投資建議',r'^評等$',txt=True,bad='升|觸發|關卡'); ad,_=first(V,r'^投資建議',txt=True)
    return dict(dc=dc,cm=cm,tp=tp,up=up,px=px,rt=rt,ad=ad)


# 讀不出兩個組成（或結論採另一種寫法）的模型只核對上檔空間與評等
def check_conclusion(d, n):
    if "投資建議" not in str(d["Val"]) and not any(lab(r) == "評等" for r in d["Val"]): return []
    c = conclusion(d, n); bad = []
    if None in (c["tp"], c["px"], c["rt"]): return [("讀不到目標價、現價或評等", c["tp"], c["px"], None)]
    u = c["tp"] / c["px"] - 1
    if c["up"] is None or abs(u - c["up"]) > 1e-6: bad.append(("上檔空間", u, c["up"], None))
    if rate5(u) != c["rt"] and c["rt"] != "—": bad.append(("評等", rate5(u), c["rt"], None))
    if None not in (c["dc"], c["cm"]) and abs(c["dc"] - c["cm"]) > 1e-9:
        w = (c["tp"] - c["cm"]) / (c["dc"] - c["cm"])
        if not -1e-6 <= w <= 1 + 1e-6: bad.append(("加權目標價不在 DCF 與 Comparable 之間", w, c["tp"], None))
    return bad


# ---------- C、D 算式寫法 ----------
ROWS = {  # 名稱：（列名規則, 排除規則, 頁）
    "折現率": (r"^(股權成本|ke|股東權益成本|WACC|集團 WACC|稅後.*債成本|稅後 kd|稅後債務成本|權益占|股權權重|負債權重|債務權重|RONIC|永續成長率|永續期)", r"檢查|對照|敏感|／|利息|改為|±|時的", ("DCF", "Val")),
    "NOPAT": (r"^(NOPAT|稅後營業利益)", r"檢查|÷|加回|對照|隱含|倍", ("DCF", "Val", "CF")),
    "FCFF": (r"^(FCFF|無槓桿自由|UFCF)", r"檢查|÷|加回|對照|隱含|扣股利|收支|占|落差|年增", ("DCF", "Val", "CF", "PL")),
    "折現": (r"^(折現因子|折現年數|折現期間|折現時點|現值|明確期|終值折現)", r"檢查|對照|加回|隱含|扣股利|收支|占|目標|持有", ("DCF", "Val", "CF")),
    "終值": (r"^(終值|永續價值)", r"占|÷ ?EV|替代|倍數|隱含|對照|檢查|自洽|EV／|EV/|假設|方法|一致性", ("DCF", "Val", "CF")),
    "企業價值": (r"^(企業價值|EV( |$|（))", r"÷|/|對照|倍|檢查|加回|隱含", ("DCF", "Val", "CF")),
    "股權價值": (r"^股權價值", r"檢查|對照|加回|隱含", ("DCF", "Val", "CF")),
    "每股與目標價": (r"每股價值|目標價|情境價值|推到.*(目標|12 個月)|^主腿.*(每股|股權)", r"檢查|對照|加回|隱含|÷ ?現價|貢獻|歸因|落差|差|市場共識|方法|各占|支持|界線|邊界", ("DCF", "Val", "CF")),
    "上檔與評等": (r"^(上檔空間|估值評等|投資建議)", r"檢查|對照|貢獻|歸因|級距|觸發", ("Val",)),
    "損益": (r"^(合併|GAAP |歸屬母公司|歸母|稅後|稀釋 ?|基本 ?)?(營業利益|EBIT|經營利潤|淨利|稅前利益|稅前淨利|利潤總額|EPS|毛利)($|（|＝)|^每股盈餘", r"率|年增|檢查|對照|共識|指引|÷|差", ("PL", "PL_A", "PL_C")),
}
REF = re.compile(r"(?:'([^']+)'!|([A-Za-z_\u4e00-\u9fff][A-Za-z0-9_\u4e00-\u9fff]*)!)?(\$?)([A-Z]{1,2})(\$?)(\d+)(?![\d(A-Za-z_])")


# ---------- F 附表（敏感度、反解）與主結論同一基準 ----------
TIERS = (.5, .25, -.25, -.5)
def check_tables(d, n, base):
    """換價後附表仍用舊基準：反解的升降級方向、反解的基準值、敏感度快照每案的上檔。"""
    bad = []; c = conclusion(d, n) if "Val" in d else None
    u = c["up"] if c and num(c["up"]) else None; h = None; seen = set()
    for r in d.get("Recon", []):
        for x in r:
            if u is not None and isinstance(x, str):
                for w, v in re.findall(r"(升一級|降一級)[^（]{0,6}（上檔 ?([+−-]?\d+)%）", x):
                    v = float(v.replace("−", "-")) / 100
                    e = min([q for q in TIERS if q > u], default=None) if w == "升一級" else max([q for q in TIERS if q <= u], default=None)
                    if e != v and w not in seen: seen.add(w); bad.append((f"反解表{w}的界線", e, v, None))
        hd = [x for x in ("基準值", "基準") if x in r]
        if hd: h = r.index(hd[0]); continue
        k = next((x for x in r[:3] if isinstance(x, str) and x in n), None)
        if h is not None and k and k not in seen and num(r[h]) and num(n[k][2]) and abs(r[h] - n[k][2]) > .01 * max(abs(n[k][2]), 1e-9):
            seen.add(k); bad.append((f"反解表基準值 {k}", n[k][2], r[h], None))
    f = os.path.join(base, "sens.json")
    if os.path.exists(f):
        try: s = json.load(open(f, encoding="utf-8")); b = s["base"]; px = b["tp"] / (1 + b["up"]); cs = s["cases"]
        except (KeyError, TypeError, ZeroDivisionError): return bad
        for x in cs:
            if isinstance(x, dict) and num(x.get("tp")) and num(x.get("up")) and abs(x["tp"] / px - 1 - x["up"]) > 1e-3 and x.get("key") != "px":
                bad.append((f"敏感度上檔 {x.get('key')}", x["tp"] / px - 1, x["up"], None))
    return bad


def year_of(rows, i, j):
    for k in range(i, -1, -1):
        r = rows[k]; x = r[j] if j < len(r) else None
        if isinstance(x, str) and len(x) < 22 and re.search(r"20\d\d", x): return int(re.search(r"20\d\d", x)[0]), r
    return None, None


def describe(d, s, x):
    """把公式裡的儲存格換成列名；年份只分「末年」與「其他」。只取每列最後一格（預測期末年或情境 C），實績年多為取數，不比對。"""
    def f(m):
        if m.start() and x[m.start() - 1].isalnum(): return m[0]
        t = m[1] or m[2] or s; rows = d.get(t) or []; i, j = int(m[6]) - 1, colno(m[4]) - 1
        if i >= len(rows): return "[空]"
        l = re.sub(r"情境 ?[ABC]｜?", "", lab(rows[i])); l = re.sub(r"（.*|＝.*|\(.*|20\d\d|FY|CY|[ 　＋+−－]", "", l)[:6]
        y, r = year_of(rows, i, j) if t != "In" else (None, None); e = ""
        if y:
            ys = [int(re.search(r"20\d\d", c)[0]) for c in r if isinstance(c, str) and len(c) < 22 and re.search(r"20\d\d", c)]
            e = "@末" if y == max(ys) and len(ys) > 3 else ""
        v = rows[i][j] if j < len(rows[i]) else None
        return f"[{l}{e}{'!空' if v is None else ''}]"
    y = re.sub(r'"[^"]*"', '"…"', x)
    y = REF.sub(f, y)
    y = re.sub(r"_(A|B|C)\b", "_X", y); y = re.sub(r"(tp_w|w_?|tpw_?|dcf_|ev_|tv_|pvtv_|sumpv_)(A|B|C)\b", r"\1X", y)
    y = re.sub(r"INP_\d+|SRC_[A-Z]+_\d+", "INP", y)
    return re.sub(r"\d{4}(?=\D|$)", "Y", y)[:400]


def relative(x, i, j):
    def f(m):
        a, c, b, r = m[1], m[2], m[3], m[4]
        return ("C" + c if a else f"C[{colno(c) - 1 - j}]") + ("R" + r if b else f"R[{int(r) - 1 - i}]")
    return re.sub(r"(?<![A-Za-z_])(\$?)([A-Z]{1,2})(\$?)(\d+)(?![\d(A-Za-z_])", f, x)


def folder(p):
    q = p.split("/dist/")[0]
    if "/lines/" in q or q.startswith("markets/") or q.endswith(".xlsx"): q = os.path.dirname(p) + "/" + re.sub(r"_?v\d.*|^\d{8}_|\.xlsx", "", os.path.basename(p))
    return q


def one(path):
    """讀一本活頁簿，回傳（模型, 版型, 不符清單, 寫法清單）。"""
    full = os.path.join(ROOT, path); k = folder(path)
    w = openpyxl.load_workbook(full, data_only=True); d = {}; n = {}
    for s in w.worksheets: d[s.title] = [list(r) for r in s.iter_rows(values_only=True)]
    for key, v in w.defined_names.items():
        try:
            (sh, ref), = list(v.destinations); x = w[sh][ref.replace("$", "")]
            n[key] = (sh, ref, None if isinstance(x, tuple) else x.value)
        except Exception: n[key] = (None, None, None)
    fm = openpyxl.load_workbook(full); bad = []; pats = {}; kind = "無估值頁"
    if "DCF" in d:
        shared = any(lab(r).startswith("折現年數（期中，距評價日") for r in d["DCF"])
        kind = "共用版型" if shared else "自有版型"
        try: iss = run_shared(d, n)[0] if shared else run_own(d, n)[0]
        except Exception as e: iss = [("重算失敗", type(e).__name__, str(e)[:80], None)]
        bad += [("重算", re.sub(r" 年\d+$", "", str(a)), b, c, e) for a, b, c, e in iss]
    elif "Val" in d: kind = "估值在 Val 頁"
    done = set()
    if "DCF" in d or "Val" in d:
        try: more, done = run_common(d, n)
        except Exception as e: more = [("共通檢查失敗", type(e).__name__, str(e)[:80], None)]
        bad += [("重算", *x) for x in more]
    if kind == "估值在 Val 頁":
        slug = k.split("/")[-1]
        try:
            q = val_recalc.run(slug, d, n)
            if q is None: bad.append(("重算", "沒有登錄估值口徑（val_recalc.py 的 SPEC）", None, None, None))
            else:
                done |= {"WACC", "終值", "企業價值", "折現年數"}; bad += [("重算", *x) for x in q[0]]
                dc = conclusion(d, n)["dc"]
                if q[1] is not None and (dc is None or abs(q[1] - dc) > 1e-6 * max(1, abs(dc))): bad.append(("重算", "DCF 目標價（情境加權）", q[1], dc, None))
        except Exception as e: bad.append(("重算", "另算失敗", type(e).__name__, str(e)[:80], None))
    if "Val" in d:
        bad += [("結論", *x) for x in check_conclusion(d, n)]
        try:
            more, p, ok = peers.check(full, k.split("/")[-1], d, n, conclusion(d, n)["cm"]); bad += more; pats.update({q: f"{k}:{v}" for q, v in p.items()})
            done |= {"同業年度"} if ok else set()
        except Exception as e: bad.append(("重算", "同業倍數重算失敗", type(e).__name__, str(e)[:80], None))
    bad += [("附表", *x) for x in check_tables(d, n, os.path.join(ROOT, path.split("/dist/")[0]))]
    out, shift, _ = cols.check(d, {s.title: [list(r) for r in s.iter_rows(values_only=True)] for s in fm.worksheets})
    bad += [("引用錯欄", f"{at.split('!')[0]}｜{a}←{b}", f"相差 {t} 年", f"{at} 相差 {o} 年", None) for at, a, b, o, t in out]
    pats.update({("引用錯欄", *q.rsplit("｜", 1)): f"{k}:{at}" for q, at in shift.items()})
    for s in fm.worksheets:
        if s.title in ("README", "Sources") or "Sens" in s.title: continue
        for i, r in enumerate(s.iter_rows(values_only=True)):
            l = lab(r); l = l.split("｜", 1)[1] if re.match(r"情境 ?[ABC]｜", l) else l
            # 虧損年認列稅盾：公式是「某營業利益格 ×(1−稅率)」而沒有 MAX／IF，且那一格是負值（預測年）
            if re.search(r"NOPAT|稅後營業利益", l) and not re.search(r"檢查|對照|÷|隱含|倍|終值|永續", l):
                for j, x in enumerate(r[:24]):
                    m = re.match(r"=\(*([A-Z]{1,2})(\d+)[^+*/]*\)*\*\(1-", x) if isinstance(x, str) else None
                    if m and (year_of(d[s.title], i, j)[0] or 9999) >= 2027:
                        v = d[s.title][int(m[2]) - 1][colno(m[1]) - 1]
                        if num(v) and v < -1e-9: bad.append(("重算", f"虧損年認列稅盾（{s.title}）", None, v, None)); break
            if s.title in FSHEETS:
                for name, (rx, no, sheets) in ROWS.items():
                    if s.title in sheets and re.search(rx, l) and not re.search(no, l):
                        xs = [x for x in r[1:24] if isinstance(x, str) and x.startswith("=")]
                        for x in xs[-1:]: pats[("寫法", name, describe(d, s.title, x))] = f"{k}:{s.title}!{i + 1}"
                        break
            q = [relative(x, i, j) if isinstance(x, str) and x.startswith("=") else ("#" if x is not None else None) for j, x in enumerate(r[:24])]
            for t in range(1, len(q) - 1):
                if q[t - 1] and q[t - 1][0] == "=" and q[t - 1] == q[t + 1] and q[t] not in (None, q[t - 1]):
                    pats[("同列不一致", k, f"{s.title}｜{l[:24]}")] = f"{k}:{s.title}!{i + 1}"
    return k, kind, bad, pats, done


def rows_of(p):
    if not os.path.exists(p): return []
    with open(p, encoding="utf-8-sig", newline="") as f: return list(csv.DictReader(f))


def formula_rows(blob):
    import io
    w = openpyxl.load_workbook(io.BytesIO(blob)); out = {}
    for s in w.worksheets:
        if s.title in ("README", "Sources") or "Sens" in s.title: continue
        for i, r in enumerate(s.iter_rows(values_only=True)):
            for j, x in enumerate(r[:40]):
                if isinstance(x, str) and x.startswith("=") and re.search(r"[A-Za-z(]", x):
                    out.setdefault((s.title, lab(r)[:40]), set()).add(relative(re.sub(r"INP_\d+|SRC_[A-Z]+_\d+", "INP", x), i, j))
    return out


def diff(base):
    """E：和 base（例 origin/main）比，列出計算公式有增減的列；只列出來給人讀，不擋。"""
    git = lambda *a: subprocess.run(["git", "-c", "core.quotepath=false", "-C", ROOT, *a], capture_output=True, check=True).stdout
    ch = [l.split("\t") for l in git("diff", "--name-status", "--no-renames", base, "--").decode().split("\n") if l.endswith(".xlsx") and "/dist/" in l and "_待刪除" not in l]
    now = {folder(p): p for a, p in ch if a != "D"}; old = {folder(p): p for a, p in ch if a != "A"}
    for k, p in sorted(now.items()):
        new = formula_rows(open(os.path.join(ROOT, p), "rb").read())
        if k not in old: print(f"  △ 新檔 {k}：{sum(map(len, new.values()))} 種公式"); continue
        was = formula_rows(git("show", f"{base}:{old[k]}")); rows = [q for q in {**new, **was} if new.get(q) != was.get(q)]
        print(f"  {'△' if rows else '✓'} {k}：公式有變的列 {len(rows)} 列")
        for q in rows[:15]:
            a, b = sorted(was.get(q, set()) - new.get(q, set())), sorted(new.get(q, set()) - was.get(q, set()))
            print(f"      {q[0]}｜{q[1]}：{(a or ['（無）'])[0][:120]}  改成  {(b or ['（無）'])[0][:120]}")
        if len(rows) > 15: print(f"      另有 {len(rows) - 15} 列")
    if not now: print("  沒有模型活頁簿被改動")


def main():
    if "--diff" in sys.argv: return diff(sys.argv[sys.argv.index("--diff") + 1])
    a = sys.argv[1:]; only = a[a.index("--only") + 1:] if "--only" in a else []
    files = subprocess.run([sys.executable, os.path.join(ROOT, "tools/textdb/current_models.py")], capture_output=True, text=True, check=True).stdout.split("\n")
    files = [f for f in files if f and (not only or any(o in f for o in only))]
    with ProcessPoolExecutor(min(8, os.cpu_count() or 2)) as p: res = list(p.map(one, files, chunksize=2))
    known = {(r["模型"], r["檢查"], r["項目"]): r["原因"] for r in rows_of(KNOWN)}
    seen = {(r["檢查"], r["項目"], r["寫法"]) for r in rows_of(REVIEWED)}
    fail = {}; late = {}; peer = []; ok = {}; cov = {}; used = set(); new = {}
    for k, kind, bad, pats, done in res:
        c = ok.setdefault(kind, [0, 0]); c[1] += 1; mine = {}
        if kind != "無估值頁": peer.append((k, "同業年度" in done))
        if kind in ("自有版型", "估值在 Val 頁"):
            for z in ("WACC", "終值", "企業價值", "折現年數"): cov.setdefault(kind, {}).setdefault(z, []).append(z in done)
        for x in bad:
            key = (k, x[0], re.sub(r"^[ABC] ", "", x[1]))
            if key in known: used.add(key)
            elif x[0] == "年度落後": late.setdefault(key, x[2:])
            else: mine.setdefault(key, x[2:])
        fail.update(mine); c[0] += not mine
        for q, at in pats.items():
            if q not in seen: new.setdefault(q, []).append(at)
    print("【算式稽核】" + "；".join(f"{x} {b} 檔，相符 {g}" for x, (g, b) in sorted(ok.items())))
    print("  共用版型整條 DCF 重算；其他版型程式讀得到、另外算過的檔數：" + "；".join(f"{k}：" + "、".join(f"{z} {sum(v)}／{len(v)}" for z, v in c.items()) for k, c in cov.items()) + "（讀不到的靠算式寫法與公式差異把關）")
    print(f"  同業倍數乘的年度：{sum(v for _, v in peer)}／{len(peer)} 檔讀得到；讀不到（靠人讀）：" + "、".join(q for q, v in peer if not v))
    print(f"  已登錄的例外 {len(used)} 項（known.csv）；已讀過的寫法 {len(seen)} 種（reviewed.csv）")
    for (k, c, i), v in fail.items(): print(f"  ✗ 不符 {k}｜{c}｜{i}：另算 {v[0]}，模型 {v[1]}")
    for (k, c, i), v in late.items(): print(f"  △ 年度權重落後一個月以上 {k}｜{i}：現在應為 {v[0]}，模型 {v[1]}（下次改這檔時更新權重）")
    for q, at in list(new.items())[:60]: print(f"  △ 沒讀過 {q[0]}｜{q[1]}｜{q[2][:200]}  （{len(at)} 處，例 {at[0]}）")
    if len(new) > 60: print(f"  △ 另有 {len(new) - 60} 種沒列出")
    if not only:
        for q in sorted(set(known) - used): print(f"  △ known.csv 的例外已不出現，可刪：{'｜'.join(q)}")
    if "--accept" in a:
        old = rows_of(REVIEWED)
        with open(REVIEWED, "w", encoding="utf-8-sig", newline="") as f:
            t = csv.writer(f, lineterminator="\n"); t.writerow(["檢查", "項目", "寫法", "例"])
            t.writerows(sorted([r["檢查"], r["項目"], r["寫法"], r["例"]] for r in old) + sorted([*q, at[0]] for q, at in new.items()))
        print(f"  已登錄 {len(new)} 種寫法")
    print("結果：" + ("有不符" if fail else "全部相符") + (f"，{len(new)} 種寫法待讀" if new and "--accept" not in a else ""))
    return 1 if fail else 0


if __name__ == "__main__":
    sys.exit(main())
