"""Usage: python3 run_check.py <DMW_Maintenance_Plan_file.xlsx> [previous_version.xlsx]
Validates a DMW Maintenance Plan against the ETC/GTN task list post-load files and writes a report to output/."""
import sys, re, os, pandas as pd
from load import sheet, S
ROOT="/workspaces/workspaces/"; TODAY=pd.Timestamp.today().normalize()
F=sys.argv[1]; PREV=sys.argv[2] if len(sys.argv)>2 else None
E="POSTLOAD_ASSET_ETC_5780_6205_V1_20261202.xlsx"; G="POSTLOAD_ASSET_GTN_5780_V1_20261130.xlsx"
z=lambda x: S(x).lstrip("0")
def load_plan(f):
    P=sheet(f,"Maintenance Plan",6,11); I=sheet(f,"Maintenance Item",6,10)
    for df in (P,I):
        for c in df.columns:
            if c!="_row": df[c]=df[c].map(S)
    return P,I
P,I=load_plan(F)
# task lists (cache)
def tl(name,f,s):
    p=f"/tmp/{name}.pkl"
    if os.path.exists(p): return pd.read_pickle(p)
    d=sheet(f,s,1,2); d.to_pickle(p); return d
EH,EM,GH,GM,EO=tl("EH",E,"Header"),tl("EM",E,"MPack"),tl("GH",G,"Header"),tl("GM",G,"Maintenance Package"),tl("EO",E,"Operation")
def hmap(H,eq):
    return {(z(r.T_PLNNR),z(r.T_PLNAL)):dict(src=S(r.S_PLNNR),strat=S(r.T_STRAT),werks=S(r.T_WERKS),arbpl=S(r.T_ARBPL),
            equnr=z(r.T_EQUNR) if eq else "",vagrp=S(r.T_VAGRP),ktext=S(r.T_KTEXT)) for _,r in H.iterrows()}
EHm,GHm=hmap(EH,True),hmap(GH,False)
pk=lambda M:{(z(r.T_PLNNR),z(r.T_PLNAL)) for _,r in M.iterrows()}
EMk,GMk=pk(EM),pk(GM)

R=[]  # summary rows
D={}  # detail sheets
def res(sev_fail,area,desc,df,cols=None,sev_pass="PASS"):
    n=len(df); R.append((sev_fail if n else sev_pass,area,desc,n))
    if n: D[area[:31]]=df[cols] if cols else df
icol=["_row","WARPL","WPPOS","PSTXT","TPLNR","TPLNR_1","EQUNR","EQUNR_1","IWERK","AUART","GEWRK","WPGRP","PLNTY","PLNNR","PLNAL","WSTRA"]
pcol=["_row","WARPL","WPTXT","STRAT","FABKL","HORIZ_DAYS","STADT"]

# ---------- structure ----------
Pk=P[P.WARPL!=""]; blankP=P[P.WARPL==""]; blankI=I[I.WARPL==""]
res("HIGH","Plan rows without WARPL","Rows on Maintenance Plan sheet with data but no key",blankP,pcol)
res("HIGH","Item rows without WARPL","Rows on Maintenance Item sheet with data but no key",blankI,icol)
P,I=Pk,I[I.WARPL!=""]
res("HIGH","Duplicate WARPL (plan)","Plan key not unique",P[P.WARPL.duplicated(keep=False)],pcol)
res("HIGH","Duplicate WARPL+WPPOS","Item key not unique",I[I.duplicated(["WARPL","WPPOS"],keep=False)],icol)
res("HIGH","Plan without item","Plan has no maintenance item",P[~P.WARPL.isin(I.WARPL)],pcol)
res("HIGH","Item without plan","Item WARPL not on plan sheet",I[~I.WARPL.isin(P.WARPL)],icol)
res("MEDIUM","WARPL length","WARPL longer than CHAR12",P[P.WARPL.str.len()>12],pcol)
res("MEDIUM","WPPOS format","WPPOS not 4-digit",I[~I.WPPOS.str.fullmatch(r"\d{4}")],icol)
# ---------- plan defaults ----------
bad=[]
rules={"MPTYP":"PM","TOPOS":"0","TONEG":"0","SFAKT":"1","HORIZ":"100","ABRHO":"3","HUNIT":"ANN"}
for c,v in rules.items():
    for _,r in P[P[c]!=v].iterrows(): bad.append(dict(_row=r._row,WARPL=r.WARPL,field=c,value=r[c],expected=v))
hd={"MONATO":"120","WEEK":"90"}
for _,r in P.iterrows():
    if r.STRAT not in hd: bad.append(dict(_row=r._row,WARPL=r.WARPL,field="STRAT",value=r.STRAT,expected="MONATO/WEEK"))
    elif r.HORIZ_DAYS!=hd[r.STRAT]: bad.append(dict(_row=r._row,WARPL=r.WARPL,field="HORIZ_DAYS",value=r.HORIZ_DAYS,expected=hd[r.STRAT]))
    if len(r.WPTXT)>40 or r.WPTXT=="": bad.append(dict(_row=r._row,WARPL=r.WARPL,field="WPTXT",value=r.WPTXT,expected="1-40 chars"))
res("HIGH","Plan default violations","Plan fields not matching template defaults/rules",pd.DataFrame(bad))
d=pd.to_datetime(P.STADT,format="%m/%d/%Y",errors="coerce")
res("HIGH","STADT invalid","Start date missing or not MM/DD/YYYY",P[d.isna()],pcol)
fut=P[d>TODAY].assign(year=d[d>TODAY].dt.year)
res("HIGH","STADT future",f"Start date (rule: date of last order) after {TODAY.date()}; incl. {(P.STADT=='01/01/2045').sum()} with 01/01/2045 placeholder",fut,pcol+["year"])
# ---------- item defaults ----------
bad=[]
plant={"P911","R111"}
for _,r in I.iterrows():
    def b(f,exp): bad.append(dict(_row=r._row,WARPL=r.WARPL,field=f,value=r[f],expected=exp))
    if r.IWERK not in plant: b("IWERK","P911/R111")
    if r.WERGW!=r.IWERK: b("WERGW","=IWERK")
    if r.ILART!="101": b("ILART","101")
    if r.APFKT!="1": b("APFKT","1")
    if r.STATUS!="P": b("STATUS","P")
    if r.PLNTY not in ("A","E"): b("PLNTY","A/E")
    if r.PSTXT=="" or len(r.PSTXT)>40: b("PSTXT","1-40 chars")
    if r.GEWRK=="": b("GEWRK","not blank")
    if r.WPGRP=="": b("WPGRP","not blank")
    if r.AUART not in ("YPM1","YPM4"): b("AUART","YPM1/YPM4")
res("HIGH","Item default violations","Item fields not matching template defaults/rules",pd.DataFrame(bad))
M=I.merge(P[["WARPL","STRAT","WPTXT","FABKL"]],on="WARPL",how="left")
res("MEDIUM","PSTXT != WPTXT","Item text differs from plan text",M[M.PSTXT!=M.WPTXT],icol+["WPTXT"])
res("HIGH","WSTRA != STRAT","Item strategy differs from plan strategy",M[M.WSTRA!=M.STRAT],icol+["STRAT"])
res("HIGH","Missing reference object","No S/4 EQUNR and no TPLNR on item (legacy-only or none)",I[(I.EQUNR=="")&(I.TPLNR=="")],icol)
res("LOW","Legacy equipment blank","Legacy EQUNR helper column empty",I[I.EQUNR_1==""],icol)
# ---------- task list cross-check ----------
iss=[]; vg=[]
for _,r in I.iterrows():
    key=(z(r.PLNNR),z(r.PLNAL)); own,oth,pm=(EHm,GHm,EMk) if r.PLNTY=="E" else (GHm,EHm,GMk)
    def a(c,dt=""): iss.append(dict(_row=r._row,WARPL=r.WARPL,PLNTY=r.PLNTY,PLNNR=r.PLNNR,PLNAL=r.PLNAL,EQUNR=r.EQUNR,check=c,detail=dt))
    if key not in own:
        vg.append(None)
        if key in oth: a("PLNTY wrong (found in other post-load file)")
        elif any(k[0]==key[0] for k in own): a("PLNAL not found",str(sorted(k[1] for k in own if k[0]==key[0])))
        else: a("Task list not in post-load files")
        continue
    h=own[key]; vg.append(h["vagrp"])
    if h["strat"]!=r.WSTRA: a("WSTRA != task list strategy",f"{r.WSTRA} vs {h['strat']}")
    if h["werks"]!=r.IWERK: a("IWERK != task list plant",f"{r.IWERK} vs {h['werks']}")
    if h["arbpl"]!=r.GEWRK: a("GEWRK != task list work center",f"{r.GEWRK} vs {h['arbpl']}")
    if r.PLNTY=="E" and h["equnr"]!=z(r.EQUNR): a("EQUNR != ETC task list equipment",f"{r.EQUNR} vs {h['equnr']}")
    if key not in pm: a("No maintenance package")
    exp="YPM4" if r.PLNTY=="E" else "YPM1"
    if r.AUART!=exp: a("AUART not aligned with PLNTY",f"{r.AUART}/{r.PLNTY}")
X=pd.DataFrame(iss,columns=["_row","WARPL","PLNTY","PLNNR","PLNAL","EQUNR","check","detail"])
res("HIGH","Task list link errors","Item task list not found / inconsistent with ETC/GTN post-load ("+", ".join(f"{k}: {v}" for k,v in X.check.value_counts().items())+")" if len(X) else "Item task list not found / inconsistent with ETC/GTN post-load",X)
I["TL_VAGRP"]=vg
wp=I[(I.TL_VAGRP.notna())&(I.WPGRP!=I.TL_VAGRP)]
res("MEDIUM","Planner group vs task list","WPGRP differs from task list planner group (rule: derived from equipment/FL – confirm)",wp,icol+["TL_VAGRP"])
q=I[I.EQUNR!=""]; g=q.groupby(["EQUNR","PLNTY","PLNNR","PLNAL"]).WARPL.transform("size")
res("MEDIUM","Duplicate plans","Same S/4 equipment + same task list in more than one plan",q[g>1].sort_values(["EQUNR","PLNNR"]),icol)
used={(z(a),z(b)) for a,b in zip(I.PLNNR,I.PLNAL)}
un=pd.DataFrame([dict(T_PLNNR=k[0],T_PLNAL=k[1],**v) for k,v in EHm.items() if k not in used])
res("MEDIUM","ETC task lists without plan","Loaded ETC task lists not referenced by any plan – confirm out of scope",un)
r111=M[(M.IWERK=="R111")&((M.FABKL!="CH")|(M.PRIOK==""))]
fk=", ".join(f"{k}={v}" for k,v in M.groupby("IWERK").FABKL.agg(lambda s:"/".join(sorted(set(s)))).items())
res("MEDIUM","FABKL / PRIOK review",f"Factory calendar per plant: {fk}; R111 rows with FABKL!='CH' or blank PRIOK",r111,icol+["FABKL","PRIOK"])
ctab=pd.crosstab(I.GEWRK,I.AUART)
R.append(("LOW","Order type rule","Template says CAL=YPM4 / NON-CAL=YPM1; actual AUART follows PLNTY (E→YPM4, A→YPM1). Confirm intended",0))
mm=(EO.iloc[:,0].map(S)!="MATCHED").sum()
R.append(("LOW","ETC operation mismatches",f"ETC post-load Operation tab: {mm} of {len(EO)} operations MISMATCHED (ARBEI/ANZZL/DAUNO/MATKL) – task list issue, plans reference these",mm))
R.append(("LOW","Template hygiene","Legacy helper columns (TPLNR/EQUNR 'will be deleted before migration'), row-5 remarks 'VMAP in Progress'/'please check!!!' still present; Version Overview not updated beyond V2; Object List empty",0))
R.insert(0,("INFO","Volumes",f"Plans {len(P)}, items {len(I)} (PLNTY E={sum(I.PLNTY=='E')}, A={sum(I.PLNTY=='A')}); STRAT {P.STRAT.value_counts().to_dict()}; plants {I.IWERK.value_counts().to_dict()}",len(P)))
# ---------- delta vs previous ----------
if PREV:
    P0,I0=load_plan(PREV); P0=P0[P0.WARPL!=""]; I0=I0[I0.WARPL!=""]
    a,b=set(P0.WARPL),set(P.WARPL)
    delta=[dict(change="added plan",WARPL=w) for w in sorted(b-a)]+[dict(change="removed plan",WARPL=w) for w in sorted(a-b)]
    fields=[c for c in I.columns if c in I0.columns and not c.startswith("_")]
    i0=I0.set_index(["WARPL","WPPOS"]); i1=I.set_index(["WARPL","WPPOS"])
    common=i0.index.intersection(i1.index)
    for c in [c for c in fields if c not in ("WARPL","WPPOS")]:
        ch=common[(i0.loc[common,c]!=i1.loc[common,c]).values]
        for k in ch: delta.append(dict(change=f"item field changed",WARPL=k[0],WPPOS=k[1],field=c,old=i0.at[k,c],new=i1.at[k,c]))
    p0=P0.set_index("WARPL"); p1=P.set_index("WARPL"); cp=p0.index.intersection(p1.index)
    for c in [c for c in P.columns if c in P0.columns and not c.startswith("_") and c!="WARPL"]:
        ch=cp[(p0.loc[cp,c]!=p1.loc[cp,c]).values]
        for k in ch: delta.append(dict(change="plan field changed",WARPL=k,field=c,old=p0.at[k,c],new=p1.at[k,c]))
    DL=pd.DataFrame(delta)
    summ=DL.groupby(["change"]+(["field"] if "field" in DL else [])).size().reset_index(name="count") if len(DL) else pd.DataFrame()
    R.insert(1,("INFO","Delta vs "+os.path.basename(PREV),f"plans added {len(b-a)}, removed {len(a-b)}, field changes {len(DL)-len(b-a)-len(a-b)}",len(DL)))
# ---------- write ----------
SUM=pd.DataFrame(R,columns=["Severity","Area","Finding","Records"])
order={"INFO":0,"HIGH":1,"MEDIUM":2,"LOW":3,"PASS":4}; SUM=SUM.sort_values("Severity",key=lambda s:s.map(order),kind="stable")
ver=re.search(r"_(V\d+)_",F).group(1)
out=ROOT+f"output/DMW_Maintenance_Plan_{ver}_Check_{TODAY:%Y%m%d}.xlsx"
with pd.ExcelWriter(out) as w:
    SUM.to_excel(w,"Summary",index=False)
    if PREV and len(DL): summ.to_excel(w,"Delta_Summary",index=False); DL.to_excel(w,"Delta_Detail",index=False)
    for n,df in D.items(): df.rename(columns={"_row":"Excel row","TPLNR_1":"TPLNR (legacy)","EQUNR_1":"EQUNR (legacy)"}).to_excel(w,re.sub(r"[\\/*?:\[\]]","",n)[:31],index=False)
    ctab.to_excel(w,"AUART_by_WorkCenter")
    for ws in w.sheets.values():
        for col in ws.columns: ws.column_dimensions[col[0].column_letter].width=min(90,max(10,max(len(str(c.value or "")) for c in col[:200])+2))
        ws.freeze_panes="A2"
pd.set_option("display.width",250); pd.set_option("display.max_colwidth",160)
print(SUM.to_string(index=False))
if PREV and len(DL): print(summ.to_string(index=False))
print("->",out)
