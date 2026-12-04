import pandas as pd
from load import S
exec(open("/workspaces/workspaces/scripts/xcheck.py").read().split("issues=[]")[0])
P=P.copy()
for c in P.columns:
    if c!="_row": P[c]=P[c].map(S)
I["WPGRP"]=I.WPGRP.map(S); I["PRIOK"]=I.PRIOK.map(S)
d=pd.to_datetime(P.STADT,format="%m/%d/%Y")
cols=["_row","WARPL","WPPOS","PSTXT","TPLNR","TPLNR_1","EQUNR","EQUNR_1","IWERK","GEWRK","WPGRP","PLNTY","PLNNR","PLNAL"]
noref=I[(I.EQUNR=="")&(I.TPLNR=="")][cols]
fut=P.loc[d>"2026-12-03",["_row","WARPL","WPTXT","STRAT","STADT"]].assign(year=d.dt.year)
vg=[(EHm if t=="E" else GHm)[(k,l)][0]["vagrp"] for k,l,t in zip(I.k,I.al,I.PLNTY)]
I["TL_VAGRP"]=vg; wp=I[I.WPGRP!=I.TL_VAGRP][cols+["TL_VAGRP"]]
g=I[I.EQUNR!=""].groupby(["EQUNR","k","al"]).WARPL.transform("size"); dup=I[I.EQUNR!=""][g>1][cols].sort_values(["EQUNR","PLNNR"])
unused=pd.read_pickle("/tmp/unused.pkl")
r111=I[I.IWERK=="R111"].merge(P[["WARPL","FABKL"]],on="WARPL")[["_row","WARPL","PSTXT","IWERK","PRIOK","FABKL"]]
summary=pd.DataFrame([
 ("PASS","Structure","Plan sheet 12,717 rows, Item sheet 12,717 rows; every plan has exactly 1 item (WPPOS 0001), no orphans, WARPL unique, max length 9 (≤ CHAR12)",0),
 ("PASS","Task list link","All 12,717 items resolve to a loaded task list: 5,924 PLNTY=E → ETC post-load, 6,793 PLNTY=A → GTN post-load; PLNNR+PLNAL found, no type swaps",0),
 ("PASS","Task list consistency","Item WSTRA = plan STRAT = task list strategy; IWERK = task list plant; GEWRK = task list work center; ETC equipment = item EQUNR; maintenance package exists for every linked task list",0),
 ("PASS","Defaults","MPTYP=PM, TOPOS/TONEG=0, SFAKT=1, HORIZ=100, ABRHO=3, HUNIT=ANN, ILART=101, APFKT=1, STATUS=P, WERGW=IWERK, HORIZ_DAYS 120 (MONATO) / 90 (WEEK); texts ≤40 and PSTXT=WPTXT",0),
 ("HIGH","Missing reference object","Items with PLNTY=A (general task list) but no S/4 EQUNR and no TPLNR – plan has no technical object (34 have only a legacy equipment no. → S/4 mapping missing; 2 have none)",len(noref)),
 ("HIGH","STADT placeholder/future","Start of cycle (rule: date of last order) after today 2026-12-03; 312 plans use 01/01/2045 (placeholder?) – plans will not schedule until then",len(fut)),
 ("MEDIUM","Duplicate plans","Same S/4 equipment + same task list in more than one plan → duplicate orders (4 combinations)",len(dup)),
 ("MEDIUM","ETC task lists without plan","Loaded ETC task lists not referenced by any plan; their equipment has no plan at all – confirm out of scope",len(unused)),
 ("MEDIUM","Planner group","WPGRP differs from task list planner group (66) or is blank (1, row 8408). Rule says derived from equipment/FL – confirm",len(wp)),
 ("MEDIUM","R111 values","All 1,152 R111 plans: FABKL='2' (P911 uses 'CH'; column header says 'please check!!! old Value added') and PRIOK blank – confirm '2' is a valid S/4 factory calendar and priority intended blank",len(r111)),
 ("LOW","Order type rule","Template rule 'CAL=YPM4 / NON-CAL=YPM1', but AUART is 1:1 with PLNTY (E→YPM4, A→YPM1); e.g. CAL90001 has 796 YPM1, INFR1000 has 618 YPM4. Confirm rule is 'ETC = calibration'",0),
 ("LOW","Task list data","ETC post-load Operation: 3,640 of 6,159 operations MISMATCHED (ARBEI, ANZZL, DAUNO, MATKL); open REVIEW on Inspection GUELTIGAB and 2 truncated long texts (DMIGRATION-22193/22196). Not a plan issue but plans use these task lists",3640),
 ("LOW","Template hygiene","Helper columns Item TPLNR(legacy)/EQUNR(legacy) marked 'will be deleted before migration' still present; remarks 'VMAP in Progress' (STRAT) and 'please check!!!' (FABKL) in row 5; Version Overview only lists up to V2 while file is V14; Object List empty (OK if not used)",0),
],columns=["Severity","Area","Finding","Records"])
with pd.ExcelWriter("/workspaces/workspaces/output/DMW_Maintenance_Plan_V14_Check_20261203.xlsx") as w:
    summary.to_excel(w,"Summary",index=False)
    for n,df in [("No_Ref_Object",noref),("STADT_Future",fut),("Duplicate_Plans",dup),("Unused_ETC_TaskLists",unused),("Planner_Group",wp),("R111_FABKL_PRIOK",r111)]:
        df.rename(columns={"_row":"Excel row","TPLNR_1":"TPLNR (legacy)","EQUNR_1":"EQUNR (legacy)"}).to_excel(w,n,index=False)
    for ws in w.sheets.values():
        for col in ws.columns: ws.column_dimensions[col[0].column_letter].width=min(90,max(10,max(len(str(c.value or "")) for c in col[:200])+2))
        ws.freeze_panes="A2"
print(summary[["Severity","Area","Records"]].to_string())
