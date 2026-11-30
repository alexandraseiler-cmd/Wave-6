"""Compare DMW task list groups with the work-center-split TAL workbook.
Usage: python3 -I scripts/compare_dmw_workbook.py <output.xlsx>"""
import sys, os; sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load import *
out = sys.argv[1]
h = dmw('Task List Header'); o = dmw('Operations and Activities')
for df in (h, o): df['PLNAL'] = df.PLNAL.map(norm_gc)
o['VORNR'] = o.VORNR.map(norm_op)
os_ = wb_sheet('OperationSummary'); os_['sub'] = pd.to_numeric(os_.SuboperationCount, errors='coerce')
tl = wb_sheet('TaskLists')
wc = pd.concat([wb_sheet(w).assign(Sheet=w) for w in WC_SHEETS])
K = ['TaskList', 'GroupCounter']
j = lambda x: ' + '.join(sorted(set(v for v in x if isinstance(v, str) and v)))

# ---- workbook side per TL+GC
w = os_.groupby(['TaskList', 'GC']).agg(WB_Title=('TaskTitle', 'first'), WB_Declaration=('Declaration', j),
        WB_Ops=('OP', 'size'), WB_SubOps=('sub', 'sum'), WB_ControlKeys=('ControlKey', j), WB_ServiceMatch=('ServiceMatch', j))
ws = wc.groupby(['TaskList', 'GC']).agg(WB_WC_Sheets=('Sheet', j), WB_Sheet_Count=('Sheet', 'nunique'),
        WB_NewTitle=('New Tasklist Title', lambda x: j(x.fillna('').astype(str).str.strip())),
        WB_NewShortText_filled=('New ShortText', lambda x: int(x.fillna('').str.strip().ne('').sum())),
        WB_NewLongtext_filled=('New Longtext', lambda x: int(x.fillna('').str.strip().ne('').sum())))
# title column name differs on CMRMDEXT
wc['Title_any'] = wc['TaskTitle'].fillna(wc.get('Tasklist Title'))
w = w.join(ws); w.index.names = K; w['WB_Title'] = w.WB_Title.fillna(wc.groupby(['TaskList','GC']).Title_any.first())
# ---- DMW side
d = h.set_index(['PLNNR', 'PLNAL'])[['KTEXT', 'ARBPL_LEGACY', 'ARBPL', 'VAGRP_LEGACY', 'STRAT']].rename(columns={
    'KTEXT': 'DMW_Title', 'ARBPL_LEGACY': 'DMW_Hdr_WC_Legacy', 'ARBPL': 'DMW_Hdr_WC_Target', 'VAGRP_LEGACY': 'DMW_PlannerGrp', 'STRAT': 'DMW_Strategy'})
do = o.groupby(['PLNNR', 'PLNAL']).agg(DMW_Ops=('VORNR', 'size'), DMW_Op_WC_Legacy=('ARBPL_LEGACY', j), DMW_ControlKeys=('STEUS', j))
d = d.join(do, how='outer'); d.index.names = K
c = w.join(d, how='outer').reset_index()
inW, inD = c.WB_Ops.notna(), c.DMW_Title.notna() | c.DMW_Ops.notna()
c['Presence'] = np.select([inW & inD, inW], ['Both', 'Workbook only'], 'DMW only') if False else ''
c.loc[inW & inD, 'Presence'] = 'Both'; c.loc[inW & ~inD, 'Presence'] = 'Workbook only'; c.loc[~inW & inD, 'Presence'] = 'DMW only'
both = c.Presence == 'Both'
split_tl = wc.groupby('TaskList').Sheet.nunique(); split_tl = set(split_tl[split_tl > 1].index)
c['WC_Split_in_WB'] = np.where(c.TaskList.isin(split_tl), 'X', '')
c['Check_HdrWC_vs_WBSheet'] = ''
c.loc[both, 'Check_HdrWC_vs_WBSheet'] = np.where(c.loc[both].apply(lambda r: r.DMW_Hdr_WC_Legacy in str(r.WB_WC_Sheets).split(' + '), axis=1), 'OK', 'MISMATCH')
c['Check_OpWC_vs_WBSheet'] = ''
c.loc[both, 'Check_OpWC_vs_WBSheet'] = np.where(c.loc[both].DMW_Op_WC_Legacy == c.loc[both].WB_WC_Sheets, 'OK', 'MISMATCH')
def opchk(r):
    if r.Presence != 'Both' or pd.isna(r.DMW_Ops): return ''
    if r.DMW_Ops == r.WB_Ops: return 'OK (= operations)'
    if r.DMW_Ops == r.WB_SubOps: return 'OK (= sub-operations)'
    if r.DMW_Ops == r.WB_SubOps + 1: return 'OK (sub-ops + ext. service op)' if 'PM03' in str(r.DMW_ControlKeys) else 'CHECK (sub-ops + 1, parent op kept?)'
    return 'DIFFERENT'
c['Check_OpCount'] = c.apply(opchk, axis=1)
norm = lambda x: re.sub(r'\s+', ' ', str(x)).strip().lower() if pd.notna(x) else ''
c['Check_Title'] = ''
c.loc[both, 'Check_Title'] = np.where(c.loc[both].WB_Title.map(norm) == c.loc[both].DMW_Title.map(norm), 'OK', 'DIFFERENT')
cols = ['TaskList', 'GroupCounter', 'Presence', 'WB_WC_Sheets', 'WC_Split_in_WB', 'DMW_Hdr_WC_Legacy', 'DMW_Hdr_WC_Target', 'DMW_Op_WC_Legacy',
        'Check_HdrWC_vs_WBSheet', 'Check_OpWC_vs_WBSheet', 'WB_Ops', 'WB_SubOps', 'DMW_Ops', 'Check_OpCount', 'WB_ControlKeys', 'DMW_ControlKeys',
        'WB_Title', 'DMW_Title', 'Check_Title', 'WB_NewTitle', 'WB_NewShortText_filled', 'WB_NewLongtext_filled',
        'WB_Declaration', 'WB_ServiceMatch', 'DMW_PlannerGrp', 'DMW_Strategy']
c = c[cols].sort_values(K)

# ---- per work center matrix
rows = []
for wcn in WC_SHEETS:
    sw = set(wc[wc.Sheet == wcn].TaskList); sd = set(h[h.ARBPL_LEGACY == wcn].PLNNR); alld = set(h.PLNNR)
    tgt = h[h.ARBPL_LEGACY == wcn].ARBPL.dropna().unique()
    rows.append(dict(WorkCenter_Legacy=wcn, WorkCenter_Target=', '.join(tgt), WB_TLs=len(sw), WB_OpRows=int((wc.Sheet == wcn).sum()),
        DMW_TLs_HdrWC=len(sd), DMW_OpRows=int((o.ARBPL_LEGACY == wcn).sum()), Both_same_WC=len(sw & sd),
        WB_TL_in_DMW_other_WC=len((sw - sd) & alld), WB_TL_not_in_DMW=len(sw - alld), DMW_TL_not_in_WB_sheet=len(sd - sw),
        NewTitle_filled=int(wc[wc.Sheet == wcn]['New Tasklist Title'].fillna('').str.strip().ne('').sum()),
        NewShortText_filled=int(wc[wc.Sheet == wcn]['New ShortText'].fillna('').str.strip().ne('').sum()),
        NewLongtext_filled=int(wc[wc.Sheet == wcn]['New Longtext'].fillna('').str.strip().ne('').sum())))
m = pd.DataFrame(rows); m.loc[len(m)] = ['TOTAL', ''] + [m[x].sum() for x in m.columns[2:]]

split = wc[wc.TaskList.isin(c[c.WC_Split_in_WB == 'X'].TaskList)][['TaskList', 'GC', 'OP', 'Sheet', 'ControlKey', 'ShortText', 'Declaration']].sort_values(['TaskList', 'OP'])

vc = lambda col, mask=both: c[mask][col].value_counts().to_dict()
summary = [
 ('Source DMW', 'DMW_GTN_MDL2_V6.xlsx'), ('Source Workbook', 'Workbook_ETC_TAL_DRH_RK_V01.xlsx'), ('', ''),
 ('DMW header rows (PLNNR+PLNAL)', len(h)), ('DMW unique task list groups', h.PLNNR.nunique()), ('DMW operation rows', len(o)),
 ('Workbook unique task lists', tl.TaskList.nunique()), ('Workbook operation rows (all WC sheets)', len(wc)),
 ('Workbook WC sheets vs Operations sheet', 'complete: every operation in exactly one WC sheet, matching its work center'), ('', ''),
 ('TL+GC in both', int(both.sum())), ('TL+GC workbook only', int((c.Presence == 'Workbook only').sum())), ('TL+GC DMW only', int((c.Presence == 'DMW only').sum())),
 ('TLs split over >1 WC sheet', c[c.WC_Split_in_WB == 'X'].TaskList.nunique()), ('', ''),
 ('Header WC vs WB sheet', str(vc('Check_HdrWC_vs_WBSheet'))), ('Operation WCs vs WB sheets', str(vc('Check_OpWC_vs_WBSheet'))),
 ('Operation count', str(vc('Check_OpCount'))), ('Title', str(vc('Check_Title'))),
 ('Workbook-only by Declaration', str(c[c.Presence == 'Workbook only'].WB_Declaration.value_counts().to_dict())),
 ('Control key mapping legacy->target', str(o.groupby(['STEUS_LEGACY', 'STEUS']).size().to_dict())),
]
with pd.ExcelWriter(out, engine='openpyxl') as x:
    pd.DataFrame(summary, columns=['Metric', 'Value']).to_excel(x, 'Summary', index=False)
    m.to_excel(x, 'WC_Matrix', index=False)
    c.to_excel(x, 'TL_Comparison', index=False)
    c[c.Presence != 'Both'].to_excel(x, 'Presence_Gaps', index=False)
    c[both & ((c.Check_HdrWC_vs_WBSheet == 'MISMATCH') | (c.Check_OpWC_vs_WBSheet == 'MISMATCH'))].to_excel(x, 'WC_Mismatches', index=False)
    split.to_excel(x, 'Split_TLs', index=False)
    for ws_ in x.book.worksheets:
        ws_.freeze_panes = 'A2'; ws_.auto_filter.ref = ws_.dimensions
        for col in ws_.columns:
            ws_.column_dimensions[col[0].column_letter].width = min(45, max(10, max(len(str(v.value or '')) for v in col[:200]) + 2))
for k, v in summary: print(f'{k}: {v}')
print(m.to_string(index=False))
