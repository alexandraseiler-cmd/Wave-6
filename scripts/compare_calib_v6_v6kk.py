import sys, pandas as pd
V6, KK = sys.argv[1], sys.argv[2]
KEY = ['LEGACY_EQ_ID','LEGACY_TAL_ID','SCENARIO','VARIANT','COUNTER']
def load(f, s):
    df = pd.read_excel(f, sheet_name=s, header=1, dtype=str).dropna(how='all')
    df['_xlrow'] = df.index + 3
    df = df.fillna('')
    df['_occ'] = df.groupby(KEY).cumcount()
    return df
def num(v):
    try: return float(v)
    except: return None
out = {}
for s in ['ESC','BGE','RMD']:
    a, b = load(V6, s), load(KK, s)
    m = a.merge(b, on=KEY+['_occ'], how='outer', suffixes=('_V6','_KK'), indicator=True)
    rows = []
    for _, r in m.iterrows():
        k = {c: r[c] for c in KEY}
        if r['_merge'] != 'both':
            src = 'V6' if r['_merge']=='left_only' else 'KK'
            rows.append({**k, 'Change': f'Row only in {src}', 'Column':'', 'V6':'', 'KK':'',
                         'Row V6': r['_xlrow_V6'] if src=='V6' else '', 'Row KK': r['_xlrow_KK'] if src=='KK' else ''})
            continue
        for c in a.columns:
            if c in KEY or c.startswith('_'): continue
            x, y = r[c+'_V6'], r[c+'_KK']
            if x == y: continue
            nx, ny = num(x), num(y)
            if nx is not None and ny is not None and abs(nx-ny) < 1e-9: continue
            rows.append({**k, 'Change':'Value changed', 'Column':c, 'V6':x, 'KK':y,
                         'Row V6': int(r['_xlrow_V6']), 'Row KK': int(r['_xlrow_KK'])})
    out[s] = pd.DataFrame(rows, columns=KEY+['Change','Column','V6','KK','Row V6','Row KK'])
# where did removed rows go? look them up in KK's Elpro sheet
el = load(KK, 'Elpro')
loc = (el.groupby(['LEGACY_EQ_ID','LEGACY_TAL_ID'])
         .apply(lambda g: ', '.join(sorted(set('Elpro: scen ' + g.SCENARIO + g.VARIANT))) + f' ({len(g)} test pts)')
         .rename('Now in KK'))
for s in out:
    out[s] = out[s].merge(loc, on=['LEGACY_EQ_ID','LEGACY_TAL_ID'], how='left').fillna({'Now in KK':'not found'})
summ = pd.concat([d.assign(Sheet=s) for s, d in out.items()]).groupby(
    ['Sheet','LEGACY_TAL_ID','SCENARIO','VARIANT','Change']
).agg(Records=('LEGACY_EQ_ID','size'), Equipments=('LEGACY_EQ_ID','nunique')).reset_index()
with pd.ExcelWriter(sys.argv[3]) as w:
    summ.to_excel(w, sheet_name='Summary', index=False)
    for s, df in out.items():
        df.to_excel(w, sheet_name=s, index=False)
        print(f'== {s}: {len(df)} differences')
        if len(df):
            print(df.groupby(['SCENARIO','Change','Column']).size().to_string())
