import numpy as np
import pandas as pd, re
DMW='input/DMW_GTN_MDL2_V6.xlsx'; WB='input/Workbook_ETC_TAL_DRH_RK_V01.xlsx'
WC_SHEETS=['CMBGE','CMCALEXT','CMCALINT','CMPCAS','CMRMDEXT','CMRMDINT','CMSTCEXT','CMSTCINT','CMTECS','IHB-001','VRM-001']
def s(x):
    if pd.isna(x): return ''
    x=str(x).strip()
    return x[:-2] if re.fullmatch(r'\d+\.0',x) else x
def norm_gc(x): x=s(x); return x.zfill(2) if x.isdigit() else x
def norm_op(x): x=s(x); return x.zfill(4) if x.isdigit() else x
def dmw(sheet):
    df=pd.read_excel(DMW,sheet_name=sheet,header=4,dtype=str)
    df=df.iloc[3:].reset_index(drop=True)  # skip type/group/desc rows
    df=df[df['PLNNR'].notna()]
    return df
def wb_sheet(name):
    df=pd.read_excel(WB,sheet_name=name,dtype=str)
    df=df[df['TaskList'].notna() & (df['TaskList'].astype(str).str.strip()!='')].copy()
    df['TaskList']=df['TaskList'].map(s); df['GC']=df['GroupCounter'].map(norm_gc)
    col='Operation' if 'Operation' in df else ('Number' if 'Number' in df else None)
    if col: df['OP']=df[col].map(norm_op)
    return df
