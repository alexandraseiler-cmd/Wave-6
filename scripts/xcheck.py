import pandas as pd
from load import S
L=lambda n: pd.read_pickle(f"/tmp/{n}.pkl")
P,I,EH,EM,GH,GM=[L(n) for n in "P I EH EM GH GM".split()]
z=lambda x: S(x).lstrip("0")
I=I.copy()
for c in ["WARPL","PLNTY","PLNNR","PLNAL","EQUNR","EQUNR_1","TPLNR","IWERK","GEWRK","WSTRA","AUART","WERGW"]: I[c]=I[c].map(S)
I["k"]=I.PLNNR.map(z); I["al"]=I.PLNAL.map(z)
# task list header maps keyed by (plnnr,plnal)
def hmap(H,eq):
    m={}
    for _,r in H.iterrows():
        k=(z(r.T_PLNNR),z(r.T_PLNAL))
        m.setdefault(k,[]).append(dict(src=S(r.S_PLNNR),strat=S(r.T_STRAT),werks=S(r.T_WERKS),arbpl=S(r.T_ARBPL),
            equnr=z(r.T_EQUNR) if eq else "",status=S(r.T_STATU),verwe=S(r.T_VERWE),vagrp=S(r.T_VAGRP),ktext=S(r.T_KTEXT)))
    return m
EHm=hmap(EH,True); GHm=hmap(GH,False)
print("dup keys ETC",sum(len(v)>1 for v in EHm.values()),"GTN",sum(len(v)>1 for v in GHm.values()))
print("ETC/GTN key overlap",len(set(EHm)&set(GHm)))
pk=lambda M: {(z(r.T_PLNNR),z(r.T_PLNAL)):None for _,r in M.iterrows()}
EMk={};GMk={}
for M,d in [(EM,EMk),(GM,GMk)]:
    for _,r in M.iterrows(): d.setdefault((z(r.T_PLNNR),z(r.T_PLNAL)),set()).add((S(r.T_STRAT),S(r.T_PAKET)))
issues=[]
def add(r,chk,detail): issues.append(dict(row=r._row,WARPL=r.WARPL,PLNTY=r.PLNTY,PLNNR=r.PLNNR,PLNAL=r.PLNAL,check=chk,detail=detail))
for _,r in I.iterrows():
    key=(r.k,r.al)
    own,other,pm=(EHm,GHm,EMk) if r.PLNTY=="E" else (GHm,EHm,GMk)
    if key not in own:
        if key in other: add(r,"PLNTY wrong (task list found in other file)","")
        elif any(k[0]==r.k for k in own): add(r,"PLNAL not found for group",str(sorted(k[1] for k in own if k[0]==r.k)))
        else: add(r,"Task list not in post-load","")
        continue
    h=own[key][0]
    if h["strat"]!=r.WSTRA: add(r,"WSTRA != task list strategy",f"{r.WSTRA} vs {h['strat']}")
    if h["werks"]!=r.IWERK: add(r,"IWERK != task list plant",f"{r.IWERK} vs {h['werks']}")
    if h["arbpl"]!=r.GEWRK: add(r,"GEWRK != task list work center",f"{r.GEWRK} vs {h['arbpl']}")
    if r.PLNTY=="E" and h["equnr"]!=z(r.EQUNR): add(r,"EQUNR != task list equipment",f"{r.EQUNR} vs {h['equnr']}")
    if key not in pm: add(r,"No maintenance package for task list","")
    if r.PLNTY=="E" and r.AUART!="YPM4" or r.PLNTY=="A" and r.AUART!="YPM1": add(r,"AUART/PLNTY combo",f"{r.AUART}/{r.PLNTY}")
X=pd.DataFrame(issues)
print(len(X)); print(X.groupby("check").size() if len(X) else "none")
X.to_pickle("/tmp/X.pkl")
if len(X):
 for c,g in X.groupby("check"): print("==",c); print(g.head(5).to_string())
# unused task lists
used=set(zip(I.k,I.al))
print("ETC task lists not referenced:",len(set(EHm)-used)," GTN not referenced:",len(set(GHm)-used))
