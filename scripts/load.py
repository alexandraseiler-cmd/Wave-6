import openpyxl, pandas as pd
IN="/workspaces/workspaces/input/"
def sheet(f,s,hdr_row,data_row,dedupe=True):
    wb=openpyxl.load_workbook(IN+f,read_only=True,data_only=True)
    ws=wb[s]; rows=list(ws.iter_rows(values_only=True))
    hdr=list(rows[hdr_row-1]); seen={}
    cols=[]
    for i,h in enumerate(hdr):
        h=h if h else f"_c{i}"
        if h in seen: seen[h]+=1; h=f"{h}_{seen[h]}"
        else: seen[h]=0
        cols.append(h)
    df=pd.DataFrame([list(r) for r in rows[data_row-1:]],columns=cols)
    df=df.dropna(how="all")
    df["_row"]=df.index+data_row
    return df
def S(x):
    if x is None or (isinstance(x,float) and pd.isna(x)): return ""
    if isinstance(x,float) and x.is_integer(): x=int(x)
    return str(x).strip()
