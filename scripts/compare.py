import sys, re, os, glob, shutil, datetime
from decimal import Decimal, InvalidOperation
import pandas as pd
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load import load_all, FILES, BASE

# ----------------------------------------------------------------------------------
# versioning: new file = highest existing version (output + archive) + 1;
# previous output versions are moved to archive after the new file is written
# ----------------------------------------------------------------------------------
OUT_DIR = os.path.join(BASE, 'output')
ARCH_DIR = os.path.join(BASE, 'archive')
PREFIX = 'COMPARISON_ASSET_ETC_POSTLOAD_vs_LRF_DMW_5780_6205'
VER_RE = re.compile(re.escape(PREFIX) + r'_V(\d+)_(\d{8})(?:_\d+)?\.xlsx$')
os.makedirs(OUT_DIR, exist_ok=True)
os.makedirs(ARCH_DIR, exist_ok=True)
existing = {d: [f for f in glob.glob(os.path.join(d, PREFIX + '_V*.xlsx')) if VER_RE.search(os.path.basename(f))] for d in (OUT_DIR, ARCH_DIR)}
versions = [int(VER_RE.search(os.path.basename(f)).group(1)) for fs in existing.values() for f in fs]
PREV = max(versions) if versions else None
VERSION = (PREV or 0) + 1
TODAY = datetime.date.today().strftime('%Y%m%d')
OUT = os.path.join(OUT_DIR, f'{PREFIX}_V{VERSION}_{TODAY}.xlsx')
OUT_TMP = os.path.join(OUT_DIR, f'.~{PREFIX}_V{VERSION}_{TODAY}.tmp.xlsx')

D = load_all()

NUM = re.compile(r'^[+-]?\d*\.?\d+$')


def raw(v):
    return '' if v is None or (isinstance(v, float) and pd.isna(v)) else str(v)


def norm(v):
    s = raw(v).strip()
    if NUM.match(s):
        try:
            d = Decimal(s)
            return format(d.normalize(), 'f') if d != 0 else '0'
        except InvalidOperation:
            pass
    return s


def is_zero(s):
    return NUM.match(s.strip() or 'x') is not None and Decimal(s.strip()) == 0


def keynorm(v):
    s = raw(v).strip()
    return s.lstrip('0') or '0' if s.isdigit() else s


def classify(a, b, la, lb, keyfield=False):
    """a = left value, b = right value; la/lb = labels"""
    ra, rb = raw(a), raw(b)
    if ra == rb:
        return 'EXACT'
    if norm(a) == norm(b):
        return 'FORMAT ONLY'
    if keyfield:
        return 'KEY MAPPING (legacy -> SAP)'
    if ra.strip() == '' and rb.strip().lower() == 'nan':
        return f"{lb} LITERAL 'nan' TEXT / {la} EMPTY"
    if ra.strip() == '':
        return f'{la} EMPTY / {lb} ZERO-DEFAULT' if is_zero(rb) else f'{la} EMPTY / {lb} FILLED'
    if rb.strip() == '':
        return f'{la} FILLED / {lb} EMPTY'
    return 'DIFFERENCE'


OK = {'EXACT', 'FORMAT ONLY'}
# value field -> activation indicator (value only considered by SAP if indicator = X)
IND = {'PLAUSIOBEN': 'PLAUSIOBNI', 'PLAUSIUNTE': 'PLAUSIUNNI', 'SOLLWERT': 'SOLLWNI'}
NR = 'NOT RELEVANT - indicator blank (value not considered)'
# fields agreed as not used in the target system: an empty T_ value is accepted
NOT_USED = {('Insp', 'GUELTIGAB'): 'Decided in MDL2: field not used in target system, no data to be provided (also applies to the Production load)'}
NU = 'NOT RELEVANT - field not used in target (agreed decision)'


def ind_blank(*vals):
    return all(raw(v).strip() == '' for v in vals)

# ----------------------------------------------------------------------------------
# object definitions
# ----------------------------------------------------------------------------------
DMW_PLWP = D['DMW_PLWP'].copy()
DMW_PLWP['PLNNR_ORIG'] = DMW_PLWP['PLNNR']
DMW_PLWP['PLNNR'] = DMW_PLWP['PLNNR'].str.replace(r'-\d{4}$', '', regex=True)

OBJ = {
    'Header':    dict(table='PLKO', keys=['PLNNR', 'PLNAL'], lrf=('LRF_PLKO_V3', 'LRF_PLKO_V4'), dmw=D['DMW_PLKO'], dmwname='DMW_PLKO'),
    'Operation': dict(table='PLPO', keys=['PLNNR', 'PLNAL', 'VORNR'], lrf=('LRF_PLPO_V7', 'LRF_PLPO_V8'), dmw=D['DMW_PLPO'], dmwname='DMW_PLPO (V6)'),
    'Insp':      dict(table='PLMK', keys=['PLNNR', 'PLNAL', 'VORNR', 'MERKNR'], lrf=('LRF_PLMK_V3', 'LRF_PLMK_V4'), dmw=D['DMW_PLMK'], dmwname='DMW_PLMK'),
    'Insp_LT':   dict(table='PLMK (LONG_TEXT)', keys=(['PLNNR', 'PLNAL', 'MERKNR'] if 'S_PLNAL' in D['PL_Insp_LT'].columns else ['PLNNR', 'MERKNR']), lrf=('LRF_PLMK_V3', 'LRF_PLMK_V4'), dmw=D['DMW_PLMK'], dmwname='DMW_PLMK',
                      filt=lambda df: df[df['LTEXTKZ'].fillna('') == 'X'], fieldmap={'SPRAS': 'LTEXTSPR'}),
    'MPack':     dict(table='PLWP', keys=['PLNNR', 'PLNAL', 'VORNR', 'STRAT', 'PAKET'], lrf=('LRF_PLWP_V3', 'LRF_PLWP_V4'), dmw=DMW_PLWP, dmwname='DMW_PLWP'),
}
VFILE = {k: os.path.basename(v) for k, v in FILES.items()}


def addkey(df, cols):
    df = df.copy()
    df['_KEY'] = df[cols].apply(lambda r: '|'.join(keynorm(x) for x in r), axis=1)
    return df


def disp_key(row, cols):
    return '|'.join(raw(row[c]) for c in cols)


# ----------------------------------------------------------------------------------
# 1) Postload S_ vs T_
# ----------------------------------------------------------------------------------
st_field, st_detail = [], []
for obj, o in OBJ.items():
    pl = D['PL_' + obj]
    scols = [c for c in pl.columns if c.startswith('S_')]
    for sc in scols:
        f = sc[2:]
        tc = 'T_' + f
        if tc not in pl:
            st_field.append(dict(Object=obj, Field=f, Records=len(pl), Note='No T_ column in Postload'))
            continue
        cnt = {}
        for _, r in pl.iterrows():
            c = classify(r[sc], r[tc], 'S', 'T', keyfield=(f == 'PLNNR'))
            if c not in OK and f in IND and ind_blank(r.get('S_' + IND[f]), r.get('T_' + IND[f])):
                c = NR
            if c not in OK and (obj, f) in NOT_USED and raw(r[tc]).strip() == '':
                c = NU
            cnt[c] = cnt.get(c, 0) + 1
            if c not in OK and not c.startswith('KEY MAPPING'):
                st_detail.append({'Object': obj, 'Postload row': r['_ROW'], 'S key': disp_key(r, ['S_' + k for k in o['keys']]),
                                  'T_PLNNR': r.get('T_PLNNR'), 'Field': f, 'S value': r[sc], 'T value': r[tc], 'Classification': c,
                                  'Export result (Postload)': r.get('EXPORT_RESULT (not trusted)'),
                                  'Indicator field': IND.get(f), 'S indicator': r.get('S_' + IND[f]) if f in IND else None,
                                  'T indicator': r.get('T_' + IND[f]) if f in IND else None})
        rec = dict(Object=obj, Field=f, Records=len(pl))
        rec.update(cnt)
        st_field.append(rec)
    for tc in [c for c in pl.columns if c.startswith('T_') and 'S_' + c[2:] not in pl]:
        st_field.append(dict(Object=obj, Field=tc[2:], Records=len(pl), Note='T_ column only (no S_ counterpart) - not comparable'))

# S_PLNNR|S_PLNAL -> T_PLNNR|T_PLNAL consistency across tabs
mapping = []
for obj in OBJ:
    pl = D['PL_' + obj]
    for _, r in pl[[c for c in ['S_PLNNR', 'T_PLNNR', 'S_PLNAL', 'T_PLNAL'] if c in pl]].drop_duplicates().iterrows():
        mapping.append(dict(Object=obj, S_PLNNR=r.S_PLNNR, T_PLNNR=r.T_PLNNR, S_PLNAL=r.get('S_PLNAL'), T_PLNAL=r.get('T_PLNAL')))
mp = pd.DataFrame(mapping)
hdr = D['PL_Header']
hdr_map = hdr.set_index('S_PLNNR')['T_PLNNR']
map_issues = []
for _, r in mp.iterrows():
    exp = hdr_map.get(r.S_PLNNR)
    if exp is None:
        map_issues.append(dict(Severity='ERROR', Object=r.Object, S_PLNNR=r.S_PLNNR, T_PLNNR=r.T_PLNNR, Info='S_PLNNR not in Postload Header'))
    elif exp != r.T_PLNNR:
        map_issues.append(dict(Severity='ERROR', Object=r.Object, S_PLNNR=r.S_PLNNR, T_PLNNR=r.T_PLNNR, Info=f'T_PLNNR differs from Header mapping ({exp})'))
for (ob, sk), n in mp.groupby(['Object', 'S_PLNNR']).T_PLNNR.nunique().items():
    if n > 1:
        map_issues.append(dict(Severity='ERROR', Object=ob, S_PLNNR=sk, Info=f'{n} different T_PLNNR for one S_PLNNR'))
for _, r in hdr[hdr.duplicated(['T_PLNNR', 'T_PLNAL'], keep=False)].iterrows():
    map_issues.append(dict(Severity='ERROR', Object='Header', S_PLNNR=r.S_PLNNR, T_PLNNR=r.T_PLNNR, S_PLNAL=r.S_PLNAL, T_PLNAL=r.T_PLNAL, Info='T_PLNNR|T_PLNAL not unique'))
shared = hdr[hdr.duplicated('T_PLNNR', keep=False)].sort_values(['T_PLNNR', 'T_PLNAL'])
for _, r in shared.iterrows():
    map_issues.append(dict(Severity='INFO', Object='Header', S_PLNNR=r.S_PLNNR, T_PLNNR=r.T_PLNNR, S_PLNAL=r.S_PLNAL, T_PLNAL=r.T_PLNAL, S_EQUNR=r.S_EQUNR,
                           Info='Several legacy task lists of the same equipment share one SAP task list group with different group counters (expected)'))
map_err = sum(1 for m in map_issues if m['Severity'] == 'ERROR')
n_shared = shared.T_PLNNR.nunique()


# ----------------------------------------------------------------------------------
# generic Postload S_ vs reference comparison
# ----------------------------------------------------------------------------------
def compare_ref(obj, o, ref, reflabel, srcinfo=None):
    """ref: dataframe with technical field names. srcinfo: Series _KEY -> file-label"""
    pl = addkey(D['PL_' + obj].rename(columns={'S_' + k: k for k in o['keys']}), o['keys'])
    pl = pl.rename(columns={k: 'S_' + k for k in o['keys']})
    ref = addkey(ref, o['keys'])
    fmap = o.get('fieldmap', {})
    keys_rows, field_rows, detail_rows = [], [], []
    dups = ref[ref._KEY.duplicated(keep=False)]
    for _, r in dups.iterrows():
        keys_rows.append(dict(Object=obj, Key=r._KEY, Status=f'DUPLICATE KEY in {reflabel}', **{'Ref row': r['_ROW']}))
    refi = ref.drop_duplicates('_KEY').set_index('_KEY')
    pli = pl.set_index('_KEY')
    only_pl = [k for k in pli.index if k not in refi.index]
    only_ref = [k for k in refi.index if k not in pli.index]
    for k in only_pl:
        keys_rows.append(dict(Object=obj, Key=k, Status=f'In Postload, NOT in {reflabel}', **{'Postload row': pli.at[k, '_ROW'], 'T_PLNNR': pli.at[k, 'T_PLNNR']}))
    for k in only_ref:
        keys_rows.append(dict(Object=obj, Key=k, Status=f'In {reflabel}, NOT in Postload', **{'Ref row': refi.at[k, '_ROW'], 'Ref file': srcinfo.get(k) if srcinfo is not None else None}))
    common = [k for k in pli.index if k in refi.index]
    sfields = [c[2:] for c in pl.columns if c.startswith('S_')]
    for f in sfields:
        rf = fmap.get(f, f)
        if rf not in refi.columns:
            field_rows.append(dict(Object=obj, Field=f, **{'Ref field': None, 'Compared': 0, 'Note': f'Field not in {reflabel}'}))
            continue
        cnt = {}
        for k in common:
            a, b = pli.at[k, 'S_' + f], refi.at[k, rf]
            c = classify(a, b, 'POSTLOAD', 'REF')
            if c not in OK and f in IND:
                ind_vals = (pli.at[k, 'S_' + IND[f]], pli.at[k, 'T_' + IND[f]], refi.at[k, IND[f]] if IND[f] in refi.columns else None)
                if ind_blank(*ind_vals):
                    c = NR
            if c not in OK and (obj, f) in NOT_USED and raw(r[tc]).strip() == '':
                c = NU
            cnt[c] = cnt.get(c, 0) + 1
            if c not in OK:
                d = {'Object': obj, 'Key': k, 'T_PLNNR': pli.at[k, 'T_PLNNR'], 'Field': f, 'Ref field': rf,
                     'Postload S value': a, f'{reflabel} value': b, 'Classification': c,
                     'Postload row': pli.at[k, '_ROW'], 'Ref row': refi.at[k, '_ROW']}
                if f in IND:
                    d.update({'Indicator field': IND[f], 'Postload S indicator': pli.at[k, 'S_' + IND[f]],
                              'Postload T indicator': pli.at[k, 'T_' + IND[f]], 'Postload T value': pli.at[k, 'T_' + f],
                              f'{reflabel} indicator': refi.at[k, IND[f]] if IND[f] in refi.columns else None})
                if srcinfo is not None:
                    d['Ref file'] = srcinfo.get(k)
                detail_rows.append(d)
        rec = {'Object': obj, 'Field': f, 'Ref field': rf, 'Compared': len(common)}
        rec.update(cnt)
        field_rows.append(rec)
    used = {fmap.get(f, f) for f in sfields}
    for c in refi.columns:
        if c not in used and not c.startswith('_') and c not in ('PLNNR_ORIG',):
            nonempty = int((refi[c].fillna('').astype(str).str.strip() != '').sum())
            field_rows.append(dict(Object=obj, Field=None, **{'Ref field': c, 'Compared': 0,
                                                             'Note': f'Only in {reflabel} (not in Postload) - {nonempty} non-empty values'}))
    summ = dict(Object=obj, Table=o['table'], **{'Postload records': len(pli), f'{reflabel} records': len(refi),
                                                'Keys matched': len(common), 'Only in Postload': len(only_pl), f'Only in {reflabel}': len(only_ref),
                                                'Duplicate ref keys': len(dups)})
    return summ, keys_rows, field_rows, detail_rows


# ----------------------------------------------------------------------------------
# 2) Postload S_ vs LRF (V3 full + V4 delta; V4 value wins if a key is re-delivered)
# ----------------------------------------------------------------------------------
lrf_summ, lrf_keys, lrf_fields, lrf_detail, delta_rows = [], [], [], [], []
for obj, o in OBJ.items():
    a, b = o['lrf']
    A, B = D[a].copy(), D[b].copy()
    if 'filt' in o:
        A, B = o['filt'](A), o['filt'](B)
    A, B = addkey(A, o['keys']), addkey(B, o['keys'])
    # delta check V3 vs V4
    if obj != 'Insp_LT':
        Ai = A.drop_duplicates('_KEY').set_index('_KEY')
        cols = [c for c in A.columns if c in B.columns and not c.startswith('_')]
        new_in_delta, changed = 0, 0
        for _, r in B.iterrows():
            if r._KEY not in Ai.index:
                new_in_delta += 1
                delta_rows.append(dict(Table=o['table'], Key=r._KEY, Field=None, Full_value=None, Delta_value=None, Issue='Key only in delta file'))
                continue
            for c in cols:
                if raw(Ai.at[r._KEY, c]) != raw(r[c]):
                    changed += 1
                    delta_rows.append(dict(Table=o['table'], Key=r._KEY, Field=c, Full_value=Ai.at[r._KEY, c], Delta_value=r[c], Issue='Value changed in delta'))
        delta_rows.append(dict(Table=o['table'], Key='SUMMARY', Field=None, Full_value=f'{VFILE[a]}: {len(A)} rows',
                               Delta_value=f'{VFILE[b]}: {len(B)} rows',
                               Issue=f'{int(B._KEY.isin(A._KEY).sum())} delta keys also in full file; {new_in_delta} new keys; {changed} changed values'))
    src = pd.Series({k: VFILE[a] for k in A._KEY})
    for k in B._KEY:
        src[k] = f'{VFILE[a]} + {VFILE[b]} (delta)' if k in src.index else VFILE[b]
    comb = pd.concat([A[~A._KEY.isin(B._KEY)], B]).drop(columns='_KEY')
    s, k_, f_, d_ = compare_ref(obj, o, comb, 'LRF', src)
    s['LRF full file'] = VFILE[a]
    s['LRF delta file'] = VFILE[b]
    s['Delta records'] = len(B)
    lrf_summ.append(s); lrf_keys += k_; lrf_fields += f_; lrf_detail += d_

# ----------------------------------------------------------------------------------
# 3) Postload S_ vs DMW
# ----------------------------------------------------------------------------------
dmw_summ, dmw_keys, dmw_fields, dmw_detail = [], [], [], []
for obj, o in OBJ.items():
    ref = o['dmw']
    if 'filt' in o:
        ref = o['filt'](ref)
    s, k_, f_, d_ = compare_ref(obj, o, ref, 'DMW')
    s['DMW file'] = VFILE[{'Header': 'DMW_PLKO', 'Operation': 'DMW_PLPO', 'Insp': 'DMW_PLMK', 'Insp_LT': 'DMW_PLMK', 'MPack': 'DMW_PLWP'}[obj]]
    dmw_summ.append(s); dmw_keys += k_; dmw_fields += f_; dmw_detail += d_

# ----------------------------------------------------------------------------------
# 4) PLPO_LT vs DMW PLPO V6 (LTXA1) - long text not loaded yet
# ----------------------------------------------------------------------------------
lt = D['PLPO_LT'].copy()
lt['_CNT'] = pd.to_numeric(lt['COUNTER'], errors='coerce')
lt = addkey(lt, ['PLNNR', 'PLNAL', 'VORNR'])
v6 = addkey(D['DMW_PLPO'], ['PLNNR', 'PLNAL', 'VORNR']).drop_duplicates('_KEY').set_index('_KEY')
pl_ops = set(addkey(D['PL_Operation'].rename(columns={'S_PLNNR': 'PLNNR', 'S_PLNAL': 'PLNAL', 'S_VORNR': 'VORNR'}), ['PLNNR', 'PLNAL', 'VORNR'])._KEY)
lt_rows = []
for k, g in lt.groupby('_KEY', sort=False):
    g = g.sort_values('_CNT')
    lines = [raw(x) for x in g.TDLINE]
    cnts = list(g._CNT)
    issues = []
    if cnts != list(range(1, len(cnts) + 1)):
        issues.append('COUNTER not continuous 1..n')
    if g.duplicated('_CNT').any():
        issues.append('Duplicate COUNTER')
    if any(len(x) > 132 for x in lines):
        issues.append('TDLINE > 132 chars')
    if set(g.PLNAL) != set([g.PLNAL.iloc[0]]):
        pass
    first = lines[0] if lines else ''
    rec = {'Key (PLNNR|PLNAL|VORNR)': k, 'LT lines': len(lines), 'LT line 1 (COUNTER 1)': first,
           'LT full text (lines joined)': '\n'.join(lines)[:32000], 'LT first row': int(g._ROW.min())}
    if k in v6.index:
        ltxa1 = raw(v6.at[k, 'LTXA1'])
        rec['DMW V6 LTXA1'] = ltxa1
        rec['DMW V6 row'] = v6.at[k, '_ROW']
        if first == ltxa1:
            st = 'MATCH - LT line 1 = LTXA1'
        elif first.strip() == ltxa1.strip():
            st = 'MATCH - leading/trailing spaces only'
        elif first.strip().lower() == ltxa1.strip().lower():
            st = 'DIFFERENCE - case only'
        elif ltxa1 and first.startswith(ltxa1):
            st = 'DIFFERENCE - LTXA1 is truncated prefix of LT line 1'
        elif first and ltxa1.startswith(first):
            st = 'DIFFERENCE - LT line 1 is truncated prefix of LTXA1'
        else:
            st = 'DIFFERENCE - LT line 1 <> LTXA1'
    else:
        st = 'LT operation NOT in DMW V6'
    rec['Status'] = st
    rec['Operation in Postload'] = 'Yes' if k in pl_ops else 'No'
    rec['Structural issues'] = '; '.join(issues) or None
    lt_rows.append(rec)
lt_keys = set(lt._KEY)
for k, r in v6.iterrows():
    if k not in lt_keys:
        lt_rows.append({'Key (PLNNR|PLNAL|VORNR)': k, 'LT lines': 0, 'DMW V6 LTXA1': r['LTXA1'], 'DMW V6 row': r['_ROW'],
                        'Status': 'DMW V6 operation has NO long text in PLPO_LT', 'Operation in Postload': 'Yes' if k in pl_ops else 'No'})
lt_df = pd.DataFrame(lt_rows)
cols = ['Key (PLNNR|PLNAL|VORNR)', 'Status', 'DMW V6 LTXA1', 'LT line 1 (COUNTER 1)', 'LT lines', 'LT full text (lines joined)',
        'Operation in Postload', 'Structural issues', 'DMW V6 row', 'LT first row']
lt_df = lt_df[cols]

# ----------------------------------------------------------------------------------
# build workbook
# ----------------------------------------------------------------------------------
CLASS_ORDER = ['EXACT', 'FORMAT ONLY', 'KEY MAPPING (legacy -> SAP)', NR, NU]


def field_df(rows, extra_first):
    df = pd.DataFrame(rows)
    fixed = [c for c in extra_first if c in df.columns]
    cls = [c for c in CLASS_ORDER if c in df.columns] + sorted(c for c in df.columns if c not in fixed + CLASS_ORDER + ['Note'])
    df = df[fixed + cls + (['Note'] if 'Note' in df.columns else [])]
    issue_cols = [c for c in cls if c not in OK and c not in (NR, NU) and not c.startswith('KEY MAPPING')]
    def res(r):
        note = r.get('Note')
        if isinstance(note, str) and note:
            return 'n/a'
        bad = [c for c in issue_cols if pd.notna(r.get(c)) and r.get(c) != 0]
        return 'CHECK' if bad else 'OK'
    df.insert(len(fixed), 'Result', df.apply(res, axis=1))
    return df


st_field_df = field_df(st_field, ['Object', 'Field', 'Records'])
lrf_field_df = field_df(lrf_fields, ['Object', 'Field', 'Ref field', 'Compared'])
dmw_field_df = field_df(dmw_fields, ['Object', 'Field', 'Ref field', 'Compared'])


def cls_summary(det, label):
    if not det:
        return pd.DataFrame()
    d = pd.DataFrame(det)
    return d.groupby(['Object', 'Field', 'Classification']).size().reset_index(name='Records').assign(Comparison=label)


st_det = pd.DataFrame(st_detail)
lrf_det = pd.DataFrame(lrf_detail)
dmw_det = pd.DataFrame(dmw_detail)

# overview text
summ_rows = []


def add(section, item, value, comment=''):
    summ_rows.append(dict(Section=section, Item=item, Value=value, Comment=comment))


add('Scope', 'Report version', f'V{VERSION} ({TODAY})', f'Previous version V{PREV} moved to archive' if PREV else 'First version')
add('Scope', 'Postload file', VFILE['PL'])
add('Scope', 'LRF files (ASSET, full + delta per table)', ', '.join(VFILE[x] for o in OBJ.values() for x in o['lrf'] if True) if False else
    '; '.join(f"{o['table']}: {VFILE[o['lrf'][0]]} + {VFILE[o['lrf'][1]]}" for n, o in OBJ.items() if n != 'Insp_LT'))
add('Scope', 'DMW files', '; '.join(VFILE[x] for x in ['DMW_PLKO', 'DMW_PLPO', 'DMW_PLMK', 'DMW_PLWP']))
add('Scope', 'PLPO long text file (not loaded)', VFILE['PLPO_LT'], 'Compared against DMW PLPO V6 (LTXA1 = operation short text / first long-text line)')
add('Method', 'Keys', 'Header: PLNNR|PLNAL; Operation: PLNNR|PLNAL|VORNR; Insp: PLNNR|PLNAL|VORNR|MERKNR; Insp_LT: PLNNR|PLNAL|MERKNR (PLMK rows with LTEXTKZ=X; PLNAL available from Postload V3); MPack: PLNNR|PLNAL|VORNR|STRAT|PAKET',
    'Numeric key parts compared without leading zeros (MERKNR 0010 = 10). DMW PLWP PLNNR suffix "-<VORNR>" removed.')
add('Method', 'LRF handling', 'Full file (V3/V7) + delta file (V4/V8). Where a key is re-delivered in the delta, the delta value is used.', 'See sheet 2c_LRF_Delta_Check: delta vs full consistency')
add('Method', 'Classification EXACT', 'Values identical (empty = empty)')
add('Method', 'Classification FORMAT ONLY', 'Identical after trimming spaces and numeric normalisation (1.100 = 1.1, 1 = 1.00, 0000001001 = 1001)')
add('Method', 'Classification KEY MAPPING', 'S_PLNNR (legacy key) vs T_PLNNR (SAP task list group) - expected, consistency checked in 1c')
add('Method', 'Classification x EMPTY / y ZERO-DEFAULT', 'Left side empty, right side 0 / 0.00 / 0.000 (SAP initial value)')
add('Method', 'Classification x EMPTY / y FILLED', 'Left side empty, right side has a value (e.g. SAP derived)')
add('Method', 'Classification x FILLED / y EMPTY', 'Left side has a value, right side empty')
add('Method', 'Classification NOT RELEVANT', 'PLAUSIOBEN / PLAUSIUNTE / SOLLWERT differ, but activation indicator PLAUSIOBNI / PLAUSIUNNI / SOLLWNI is blank on all sides -> value not considered by SAP')
add('Method', 'Classification NOT RELEVANT - not used', '; '.join(f'{o} {f}: {t}' for (o, f), t in NOT_USED.items()))
add('Method', 'Classification DIFFERENCE', 'Both sides filled with different values')


def issue_total(df):
    cols = [c for c in df.columns if c not in ['Object', 'Field', 'Ref field', 'Records', 'Compared', 'Result', 'Note'] + list(OK) + ['KEY MAPPING (legacy -> SAP)']]
    return int(df[cols].fillna(0).sum().sum()) if cols else 0


for label, df, det in [('1 Postload S_ vs T_', st_field_df, st_det), ('2 Postload S_ vs LRF', lrf_field_df, lrf_det), ('3 Postload S_ vs DMW', dmw_field_df, dmw_det)]:
    if len(det):
        g = det[~det.Classification.isin(OK | {NR, NU})].groupby(['Object', 'Field', 'Classification']).size()
        for (ob, f, c), n in g.items():
            add(label, f'{ob} / {f}', n, c)
    if label.startswith('3') and len(det) and (det.Field == 'MATKL').any():
        add(label, 'Note MATKL', int((det.Field == 'MATKL').sum()), 'DMW V6 MATKL empty for the delta operations; LRF V7/V8 and Postload contain MATKL - DMW V6 not updated with the MATKL correction')
    if len(det) and (det.Classification == NU).any():
        for (ob, fl), n in det[det.Classification == NU].groupby(['Object', 'Field']).size().items():
            add(label, f'Resolved: {ob} / {fl}', int(n), f'Target value empty - {NOT_USED[(ob, fl)]}. No issue.')
    if len(det) and (det.Classification == NR).any():
        g = det[det.Classification == NR].groupby(['Object', 'Field']).size()
        for (ob, fl), n in g.items():
            add(label, f'Resolved: {ob} / {fl}', int(n), f"Indicator {IND[fl]} blank in Postload S_ / T_" + ('' if label.startswith('1') else ' and in source file') +
                (" - source value is the literal text 'nan', " if not label.startswith('1') else ' - ') + 'value is not considered by SAP (SAP shows blank). No issue.')
    if not len(det) or det[~det.Classification.isin(OK | {NR, NU})].empty:
        add(label, 'All fields', 0, 'No content differences (only EXACT / FORMAT ONLY)')
for s in lrf_summ:
    add('2 Postload S_ vs LRF', f"{s['Object']} key coverage",
        f"Postload {s['Postload records']} / LRF {s['LRF records']} / matched {s['Keys matched']}",
        f"only Postload {s['Only in Postload']}, only LRF {s['Only in LRF']}, delta rows {s['Delta records']}")
for s in dmw_summ:
    add('3 Postload S_ vs DMW', f"{s['Object']} key coverage",
        f"Postload {s['Postload records']} / DMW {s['DMW records']} / matched {s['Keys matched']}",
        f"only Postload {s['Only in Postload']}, only DMW {s['Only in DMW']}")
add('1 Postload S_ vs T_', 'PLNNR mapping errors', map_err, 'S_PLNNR -> T_PLNNR consistent across all tabs and T_PLNNR|T_PLNAL unique (0 = OK)')
add('1 Postload S_ vs T_', 'SAP groups shared by several legacy task lists', n_shared, 'INFO: same equipment, different group counters (T_PLNAL) - expected')
LT_COMMENT = {
    'DIFFERENCE - LT line 1 <> LTXA1': 'RISK: in SAP the 1st long-text line becomes the operation short text - loading PLPO_LT as is would overwrite LTXA1 for these operations',
    'DIFFERENCE - LTXA1 is truncated prefix of LT line 1': 'LTXA1 = first 40 chars of LT line 1 - consistent',
    'DMW V6 operation has NO long text in PLPO_LT': 'No long text delivered - LTXA1 stays as is',
    'MATCH - LT line 1 = LTXA1': 'Consistent'}
for st, n in lt_df.Status.value_counts().items():
    add('4 PLPO_LT vs DMW V6', st, int(n), LT_COMMENT.get(st, ''))
add('4 PLPO_LT vs DMW V6', 'LT rows / operations', f"{len(lt)} lines / {lt._KEY.nunique()} operations")
n_struct = int(lt_df['Structural issues'].notna().sum())
add('4 PLPO_LT vs DMW V6', 'Operations with structural issues', n_struct, 'COUNTER gaps/duplicates, TDLINE > 132')

summary = pd.DataFrame(summ_rows)

sheets = [
    ('0_Summary', summary),
    ('1a_PL_S_vs_T_Fields', st_field_df),
    ('1b_PL_S_vs_T_Details', st_det),
    ('1c_PLNNR_Mapping_Check', pd.DataFrame(map_issues) if map_issues else pd.DataFrame([{'Result': 'S_PLNNR -> T_PLNNR mapping consistent in all Postload tabs'}])),
    ('2a_PL_vs_LRF_Keys', pd.DataFrame(lrf_summ)),
    ('2b_PL_vs_LRF_Fields', lrf_field_df),
    ('2c_LRF_Delta_Check', pd.DataFrame(delta_rows)),
    ('2d_PL_vs_LRF_KeyGaps', pd.DataFrame(lrf_keys) if lrf_keys else pd.DataFrame([{'Result': 'All keys matched between Postload and LRF'}])),
    ('2e_PL_vs_LRF_Details', lrf_det if len(lrf_det) else pd.DataFrame([{'Result': 'No value differences'}])),
    ('3a_PL_vs_DMW_Keys', pd.DataFrame(dmw_summ)),
    ('3b_PL_vs_DMW_Fields', dmw_field_df),
    ('3c_PL_vs_DMW_KeyGaps', pd.DataFrame(dmw_keys) if dmw_keys else pd.DataFrame([{'Result': 'All keys matched between Postload and DMW'}])),
    ('3d_PL_vs_DMW_Details', dmw_det if len(dmw_det) else pd.DataFrame([{'Result': 'No value differences'}])),
    ('4_PLPO_LT_vs_DMW_V6', lt_df),
]

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

RED = PatternFill('solid', fgColor='F8CBAD')
GRN = PatternFill('solid', fgColor='C6EFCE')
YEL = PatternFill('solid', fgColor='FFEB9C')
HDR = PatternFill('solid', fgColor='1F4E78')

with pd.ExcelWriter(OUT_TMP, engine='openpyxl') as xw:
    for name, df in sheets:
        df.to_excel(xw, sheet_name=name, index=False)
        ws = xw.sheets[name]
        for c in ws[1]:
            c.font = Font(bold=True, color='FFFFFF')
            c.fill = HDR
            c.alignment = Alignment(wrap_text=True, vertical='top')
        ws.freeze_panes = 'A2'
        ws.auto_filter.ref = ws.dimensions
        for i, col in enumerate(df.columns, 1):
            w = max([len(str(col))] + [len(str(v)) for v in df[col].head(300).tolist() if v is not None]) if len(df) else len(str(col))
            ws.column_dimensions[get_column_letter(i)].width = min(max(10, w + 2), 60)
        # colour result/classification/status columns
        for i, col in enumerate(df.columns, 1):
            if col in ('Result', 'Classification', 'Status'):
                for row in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                    c = row[0]
                    v = str(c.value or '')
                    if v in ('OK', 'EXACT') or v.startswith('MATCH'):
                        c.fill = GRN
                    elif v in ('FORMAT ONLY', 'n/a') or v.startswith('KEY MAPPING') or 'ZERO-DEFAULT' in v:
                        c.fill = YEL
                    elif v:
                        c.fill = RED

# archive previous versions only after the new file was written successfully
for f in existing[OUT_DIR]:
    dst = os.path.join(ARCH_DIR, os.path.basename(f))
    n = 1
    while os.path.exists(dst):
        dst = os.path.join(ARCH_DIR, os.path.basename(f)[:-5] + f'_{n}.xlsx')
        n += 1
    shutil.move(f, dst)
    print('archived', f, '->', dst)
os.replace(OUT_TMP, OUT)
print('written', OUT)
for name, df in sheets:
    print(f'{name:28s} {len(df)} rows')
