import openpyxl, pandas as pd, glob, os, re
BASE=os.environ.get('COMPARE_BASE', os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
IN=os.path.join(BASE,'input')
def read_sheet(path, sheet, key='PLNNR'):
    wb=openpyxl.load_workbook(path, read_only=True)
    ws=wb[sheet]
    rows=list(ws.iter_rows(values_only=True))
    hi=next(i for i,r in enumerate(rows[:10]) if any(c is not None and str(c).strip() in (key,'S_'+key) for c in r))
    hdr=[str(c).strip() if c is not None else f'_col{j}' for j,c in enumerate(rows[hi])]
    data=[r for r in rows[hi+1:] if any(c is not None and str(c).strip()!='' for c in r)]
    df=pd.DataFrame(data, columns=hdr)
    df=df[[c for c in df.columns if not c.startswith('_col')]]
    df=df.map(lambda v: None if v is None else (v if isinstance(v,str) else str(v)))
    df['_ROW']=range(hi+2, hi+2+len(df))
    return df
def latest(pat):
    # several versions of the same file (e.g. Postload V1, V2): take the highest _V<n>_
    m=glob.glob(os.path.join(IN,pat)); assert m,(pat,'not found')
    return max(m, key=lambda p:(int(re.search(r'_V(\d+)_',os.path.basename(p)).group(1)), os.path.getmtime(p)))
def f(pat):
    m=glob.glob(os.path.join(IN,pat)); assert len(m)==1,(pat,m); return m[0]
FILES={
 'PL':latest('POSTLOAD_*.xlsx'),
 'LRF_PLKO_V3':f('DMW_ASSET_ETC_PLKO_*_V3_*'),'LRF_PLKO_V4':f('DMW_ASSET_ETC_PLKO_*_V4_*'),
 'LRF_PLPO_V7':f('DMW_ASSET_ETC_PLPO_5780_6205_V7_*'),'LRF_PLPO_V8':f('DMW_ASSET_ETC_PLPO_5780_6205_V8_*'),
 'LRF_PLMK_V3':f('DMW_ASSET_ETC_PLMK_*_V3_*'),'LRF_PLMK_V4':f('DMW_ASSET_ETC_PLMK_*_V4_*'),
 'LRF_PLWP_V3':f('DMW_ASSET_ETC_PLWP_*_V3_*'),'LRF_PLWP_V4':f('DMW_ASSET_ETC_PLWP_*_V4_*'),
 'PLPO_LT':f('DMW_ASSET_ETC_PLPO_LT_*'),
 'DMW_PLKO':f('DMW_ETC_PLKO_*'),'DMW_PLPO':f('DMW_ETC_PLPO_*'),'DMW_PLMK':f('DMW_ETC_INSP_PLMK_*'),'DMW_PLWP':f('DMW_ETC_PLWP_*'),
}
def load_all():
    D={}
    for s in ['Header','Operation','Insp','Insp_LT','MPack']: D['PL_'+s]=read_sheet(FILES['PL'],s)
    for k in ['LRF_PLKO_V3','LRF_PLKO_V4','DMW_PLKO']: D[k]=read_sheet(FILES[k],'Source_header')
    for k in ['LRF_PLPO_V7','LRF_PLPO_V8','DMW_PLPO']: D[k]=read_sheet(FILES[k],'operations')
    for k in ['LRF_PLMK_V3','LRF_PLMK_V4','DMW_PLMK']: D[k]=read_sheet(FILES[k],'PLMK')
    for k in ['LRF_PLWP_V3','LRF_PLWP_V4','DMW_PLWP']: D[k]=read_sheet(FILES[k],'MPACK')
    D['PLPO_LT']=read_sheet(FILES['PLPO_LT'],'operations_long_text')
    return D
