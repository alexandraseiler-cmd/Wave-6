"""GTN comparison: DMW vs Postload (S_ fields) and Postload S_ vs T_ fields.

Usage: python compare_gtn.py <dmw.xlsx> <postload.xlsx> <report.xlsx>
"""
import re
import sys
from datetime import date
from decimal import Decimal, InvalidOperation

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

DMW_FILE, PL_FILE, OUT_FILE = sys.argv[1:4]

# DMW tab -> (Postload tab, key fields, DMW field -> Postload S_ field overrides)
TABS = {
    "Task List Header": ("Header", ["PLNNR", "PLNAL"], {}),
    "Operations and Activities": ("Operation", ["PLNNR", "PLNAL", "VORNR"],
                                  {"EQUNR_OP": "S_EQUNR", "TPLNR_OP": "S_TPLNR"}),
    "Maintenance Package": ("Maintenance Package", ["PLNNR", "PLNAL", "VORNR"], {}),
}
# Postload S_ field -> T_ field overrides
ST_OVERRIDES = {"S_ZZTL_EXTID": "T_TL_EXTID"}
KEY_PAD = {"PLNAL": 2, "VORNR": 4}
DATE_FIELDS = {"DATUV", "ANDAT"}

ST_MATCH, ST_NORM, ST_MISMATCH, ST_DEFAULT, ST_TRUNC = (
    "Match", "Match (after normalization)", "Mismatch", "Target default (source blank)",
    "Mismatch - text truncated")
ST_FMT = "Formatting only (SAP line wrap / escapes)"


def raw(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    return str(v)


def norm_text(v):
    s = re.sub(r"<\(>(.*?)<\)>", r"\1", raw(v))  # SAPscript protected characters, e.g. <(>,<)>
    s = re.sub(r"\s+", " ", s).strip()
    if len(s) > 1 and s[0] == s[-1] == '"':  # quoted export artifact
        s = s[1:-1].strip()
    return s


def norm_date(v):
    s = norm_text(v)
    m = re.fullmatch(r"(\d{2})/(\d{2})/(\d{4})", s)
    if m:
        return m.group(3) + m.group(1) + m.group(2)
    m = re.fullmatch(r"(\d{4})[.\-](\d{2})[.\-](\d{2})(?: 00:00:00)?", s)
    if m:
        return "".join(m.groups())
    return s


def to_dec(s):
    try:
        return Decimal(s)
    except (InvalidOperation, ValueError):
        return None


def compare(a, b, field, target_side=False):
    """Return status for value a (reference) vs b."""
    ra, rb = raw(a), raw(b)
    if ra == rb:
        return ST_MATCH
    if field in DATE_FIELDS:
        na, nb = norm_date(a), norm_date(b)
    else:
        na, nb = norm_text(a), norm_text(b)
    if na == nb:
        return ST_NORM
    da, db = to_dec(na), to_dec(nb)
    if da is not None and db is not None and da == db:
        return ST_NORM
    if target_side and na == "":
        return ST_DEFAULT
    squash = lambda t: re.sub(r"\s+|<\(>|<\)>", "", t)
    if na and squash(na) == squash(nb):
        return ST_FMT
    if nb and len(nb) < len(na) and na.startswith(nb):
        return ST_TRUNC
    return ST_MISMATCH


def key_norm(field, v):
    s = norm_text(v)
    if field in KEY_PAD and s.isdigit():
        return s.zfill(KEY_PAD[field])
    return s


def read_dmw(tab):
    df = pd.read_excel(DMW_FILE, sheet_name=tab, header=None, dtype=str)
    cols = [raw(c).strip() for c in df.iloc[4]]
    data = df.iloc[8:].reset_index(drop=True)
    data.columns = cols
    data = data.dropna(how="all")
    data["_ROW"] = data.index + 9  # Excel row number
    return data


def read_pl(tab):
    df = pd.read_excel(PL_FILE, sheet_name=tab, dtype=str)
    extra = [c for c in df.columns if str(c).startswith("Unnamed")]
    spill = df[extra].notna().any(axis=1) if extra else pd.Series(False, index=df.index)
    df = df.drop(columns=extra)
    df["_ROW"] = df.index + 2
    df["_SPILL"] = spill
    return df


def add_key(df, keys, prefix=""):
    df["_KEY"] = df.apply(lambda r: " | ".join(key_norm(k, r[prefix + k]) for k in keys), axis=1)
    return df


field_rows, dmw_det, st_det, key_issues, overview = [], [], [], [], []
plnnr_map = {}

for dmw_tab, (pl_tab, keys, overrides) in TABS.items():
    dmw = add_key(read_dmw(dmw_tab), keys)
    pl = add_key(read_pl(pl_tab), keys, "S_")

    # ---- structural / key checks
    for _, r in pl[pl["_SPILL"]].iterrows():
        key_issues.append([pl_tab, "Postload", r["_ROW"], r["_KEY"], "Data spilled into unnamed columns",
                           "Long text (TDLINE) split across extra columns - check text delimiter/escaping"])
    for side, df in (("DMW", dmw), ("Postload", pl)):
        for _, r in df[df.duplicated("_KEY", keep=False)].iterrows():
            key_issues.append([dmw_tab if side == "DMW" else pl_tab, side, r["_ROW"], r["_KEY"],
                               "Duplicate key", "Key occurs more than once"])
    dmw_keys, pl_keys = set(dmw["_KEY"]), set(pl["_KEY"])
    for _, r in dmw[~dmw["_KEY"].isin(pl_keys)].iterrows():
        key_issues.append([dmw_tab, "DMW", r["_ROW"], r["_KEY"], "Missing in Postload",
                           "DMW record not found in Postload (S_ key)"])
    for _, r in pl[~pl["_KEY"].isin(dmw_keys)].iterrows():
        key_issues.append([pl_tab, "Postload", r["_ROW"], r["_KEY"], "Not in DMW",
                           "Postload record not found in DMW"])

    if "T_PLNNR" in pl:
        for _, r in pl.iterrows():
            plnnr_map.setdefault(norm_text(r["S_PLNNR"]), {}).setdefault(pl_tab, set()).add(
                key_norm("PLNNR", r["T_PLNNR"]).lstrip("0"))

    # ---- 1) DMW vs Postload S_
    pl_first = pl.drop_duplicates("_KEY").set_index("_KEY")
    fmap, not_in_pl = {}, []
    for c in dmw.columns:
        if c.startswith("_"):
            continue
        s = overrides.get(c, "S_" + c)
        (fmap.__setitem__(c, s) if s in pl.columns else not_in_pl.append(c))
    matched = dmw[dmw["_KEY"].isin(pl_first.index)]
    for c, s in fmap.items():
        cnt = {ST_MATCH: 0, ST_NORM: 0, ST_MISMATCH: 0, ST_TRUNC: 0, ST_FMT: 0}
        for _, r in matched.iterrows():
            p = pl_first.loc[r["_KEY"]]
            st = compare(r[c], p[s], c)
            cnt[st] += 1
            if st in (ST_MISMATCH, ST_TRUNC, ST_FMT):
                note = f"DMW length {len(norm_text(r[c]))}, Postload length {len(norm_text(p[s]))}"
                if p["_SPILL"]:
                    note += "; Postload row has text spilled into extra columns"
                dmw_det.append([dmw_tab, r["_KEY"], r["_ROW"], int(p["_ROW"]), c, s, raw(r[c]), raw(p[s]), st, note])
        field_rows.append(["DMW vs Postload (S_)", dmw_tab, c, s, len(matched), cnt[ST_MATCH], cnt[ST_NORM],
                           0, cnt[ST_MISMATCH] + cnt[ST_TRUNC], "", cnt[ST_FMT]])
    for c in not_in_pl:
        field_rows.append(["DMW vs Postload (S_)", dmw_tab, c, "(not in Postload)", "", "", "", "", ""])

    # ---- 2) Postload S_ vs T_
    st_pairs = []
    for c in pl.columns:
        if c.startswith("S_"):
            t = ST_OVERRIDES.get(c, "T_" + c[2:])
            if t in pl.columns:
                st_pairs.append((c, t))
    st_mism = 0
    for s, t in st_pairs:
        fld = s[2:]
        if fld == "PLNNR":
            field_rows.append(["Postload S_ vs T_", pl_tab, s, t, len(pl), "", "", "", "",
                               "Legacy key -> SAP internal number (expected to differ, see PLNNR Mapping)"])
            continue
        cnt = {ST_MATCH: 0, ST_NORM: 0, ST_MISMATCH: 0, ST_DEFAULT: 0, ST_TRUNC: 0, ST_FMT: 0}
        for _, r in pl.iterrows():
            st = compare(r[s], r[t], fld, target_side=True)
            cnt[st] += 1
            if st in (ST_MISMATCH, ST_DEFAULT, ST_TRUNC, ST_FMT):
                st_det.append([pl_tab, r["_KEY"], raw(r["T_PLNNR"]), r["_ROW"], s, t, raw(r[s]), raw(r[t]), st])
        st_mism += cnt[ST_MISMATCH] + cnt[ST_TRUNC]
        field_rows.append(["Postload S_ vs T_", pl_tab, s, t, len(pl), cnt[ST_MATCH], cnt[ST_NORM],
                           cnt[ST_DEFAULT], cnt[ST_MISMATCH] + cnt[ST_TRUNC], "", cnt[ST_FMT]])

    res = pl["RESULT"].value_counts().to_dict() if "RESULT" in pl else {}
    overview.append([dmw_tab, pl_tab, len(dmw), len(pl), len(matched),
                     int((~dmw["_KEY"].isin(pl_keys)).sum()), int((~pl["_KEY"].isin(dmw_keys)).sum()),
                     int(pl.duplicated("_KEY").sum()), int(pl["_SPILL"].sum()),
                     sum(1 for d in dmw_det if d[0] == dmw_tab), st_mism,
                     ", ".join(f"{k}: {v}" for k, v in res.items())])

# PLNNR mapping consistency across Postload tabs
map_rows = []
for src, tabs in sorted(plnnr_map.items()):
    allv = set().union(*tabs.values())
    issue = "OK" if len(allv) == 1 and all(len(v) == 1 for v in tabs.values()) else "Inconsistent mapping"
    map_rows.append([src] + [", ".join(sorted(tabs.get(t, {"(missing)"}))) for t in
                             ("Header", "Operation", "Maintenance Package")] + [issue])

# ---------------- write report
FINDINGS = [
    ["1", "All tabs", "Info", "Task List Header (4440), Operations (8320) and Maintenance Package (8320): record counts "
     "DMW = Postload; all DMW fields equal Postload S_ fields except the items below. Header and Maintenance Package: "
     "no differences (DMW vs S_ and S_ vs T_).", "-"],
    ["2", "Operation", "High", "Postload contains duplicate operations CM001147/01/0010 (T 00045399) and "
     "CM003509/01/0010 (T 00045634) on S_ and T_ side, while DMW operations CM004010/01/0010 (T 00045782) and "
     "CM004150/01/0010 (T 00045829) are missing. Equal record counts hide this gap.",
     "Check PLPO in SAP for task lists 00045782 / 00045829 (op 0010) and 00045399 / 00045634; correct postload extract."],
    ["3", "Operation", "High", "CM003509/01/0010 (Postload Operation row 304): T_ARBEI/T_DAUNO = 0.5 vs "
     "S_ = 1 and T_TDLINE belongs to the PLNAL 02 operation (Instandhaltung) - target row mapped to wrong source row.",
     "Verify CM003509 group counter 01 operation 0010 values in SAP."],
    ["4", "Operation", "Medium", "CM001217/01/0010: long text contains tab characters and spilled into 20 unnamed "
     "columns in the Postload; S_TDLINE truncated to 78 chars and T_TDLINE blank in the extract.",
     "Re-extract with proper text qualifier; verify long text in SAP."],
    ["5", "Operation", "Medium", "CM002795 and CM003049: long text > 11,000 chars in DMW, Postload S_TDLINE cut at "
     "5,000 chars and T_TDLINE also cut (5,642 / 5,116 incl. SAPscript escapes) - full text cannot be verified.",
     "Verify complete long text directly in SAP (IA06 / long text)."],
    ["6", "Operation", "Info", "220 T_TDLINE values differ only by spaces / SAPscript escape markers from SAP "
     "line wrapping; 8,096 match after normalization (escapes <(>x<)>, whitespace).", "No action."],
    ["7", "Operation", "Info", "Source blank, SAP default in target for BMVRG, PREIS, WAERS (CHF), PEINH, PLIFZ, "
     "EBELP (8,320 records each).", "No action - SAP defaults."],
    ["8", "Operation", "Info", "DMW fields EXECUTION_STAGE and VERTN are not part of the Postload and were not compared.",
     "Confirm if they need post-load validation."],
]

sheets = {
    "Findings": (["#", "Tab", "Severity", "Finding", "Recommended Action"], FINDINGS),
    "Summary": (["DMW Tab", "Postload Tab", "DMW Records", "Postload Records", "Keys Matched",
                 "Missing in Postload", "Not in DMW", "Duplicate Keys (Postload)", "Rows w/ Spilled Columns",
                 "DMW vs S_ Mismatches", "S_ vs T_ Mismatches", "Postload RESULT"], overview),
    "Field Summary": (["Comparison", "Tab", "Field", "Compared With", "Records Compared", "Match",
                       "Match (after normalization)", "Target default (source blank)", "Mismatch", "Note",
                       "Formatting only (SAP line wrap / escapes)"],
                      field_rows),
    "DMW vs Postload": (["DMW Tab", "Key (PLNNR | PLNAL | VORNR)", "DMW Row", "Postload Row", "DMW Field",
                         "Postload Field", "DMW Value", "Postload S_ Value", "Status", "Remark"], dmw_det),
    "Postload S vs T": (["Postload Tab", "Key (S_PLNNR | PLNAL | VORNR)", "T_PLNNR", "Postload Row",
                         "Source Field", "Target Field", "Source Value", "Target Value", "Status"], st_det),
    "Key Issues": (["Tab", "File", "Row", "Key", "Issue", "Details"], key_issues),
    "PLNNR Mapping": (["S_PLNNR (Legacy)", "T_PLNNR Header", "T_PLNNR Operation",
                       "T_PLNNR Maintenance Package", "Status"], map_rows),
    "Version Overview": (["Version", "Built from", "Date", "Author", "Changes"],
                         [["V1", f"{DMW_FILE.split('/')[-1]} / {PL_FILE.split('/')[-1]}",
                           date.today().isoformat(), "Claude Code",
                           "Initial version: DMW vs Postload S_ comparison and Postload S_ vs T_ comparison "
                           "(Task List Header, Operations and Activities, Maintenance Package)"]]),
}
notes = [
    "Normalization rules: whitespace collapsed/trimmed; numbers compared numerically (01 = 1, 0.50 = 0.5); "
    "dates compared as YYYYMMDD (01/01/2024 = 2024.01.01); SAPscript escapes <(>x<)> treated as 'x'; "
    "surrounding double quotes (export artifact) ignored.",
    "'Formatting only' = identical text except spaces/SAPscript escape markers added by SAP long-text line wrapping.",
    "'Mismatch - text truncated' = compared value is a cut-off prefix of the reference value.",
    "Keys matched on PLNNR + PLNAL (+ VORNR) using DMW value vs Postload S_ value; PLNAL/VORNR zero-padded.",
    "'Target default (source blank)' = source empty but SAP filled a value (e.g. PREIS 0, WAERS CHF).",
    "Postload duplicate keys: first occurrence used for DMW comparison; all rows used for S_ vs T_ comparison.",
]

hdr_fill = PatternFill("solid", fgColor="1F4E78")
with pd.ExcelWriter(OUT_FILE, engine="openpyxl") as xw:
    for name, (cols, rows) in sheets.items():
        df = pd.DataFrame([list(r) + [""] * (len(cols) - len(r)) for r in rows], columns=cols)
        start = 2 if name == "Summary" else 0
        df.to_excel(xw, sheet_name=name, index=False, startrow=start)
        ws = xw.sheets[name]
        hr = start + 1
        for cell in ws[hr]:
            cell.font, cell.fill = Font(bold=True, color="FFFFFF"), hdr_fill
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        ws.freeze_panes = ws.cell(row=hr + 1, column=1)
        ws.auto_filter.ref = f"A{hr}:{get_column_letter(len(cols))}{hr + len(df)}"
        for i, c in enumerate(cols, 1):
            w = max([len(str(c))] + [len(str(v)) for v in df[c].head(500)])
            ws.column_dimensions[get_column_letter(i)].width = min(max(w + 2, 10), 60)
        if name == "Findings":
            ws.column_dimensions["D"].width, ws.column_dimensions["E"].width = 100, 60
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
        if name == "Summary":
            ws["A1"] = "GTN Comparison Report V1 - DMW vs Postload and Postload Source vs Target"
            ws["A1"].font = Font(bold=True, size=14)
            r = hr + len(df) + 2
            ws.cell(row=r, column=1, value="Notes").font = Font(bold=True)
            for i, n in enumerate(notes, 1):
                ws.cell(row=r + i, column=1, value=n)
        if name in ("DMW vs Postload", "Postload S vs T", "Key Issues", "PLNNR Mapping") and not rows:
            ws.cell(row=2, column=1, value="No differences found")

print(pd.DataFrame(overview, columns=sheets["Summary"][0]).T.to_string())
fs = pd.DataFrame([r + [""] * (11 - len(r)) for r in field_rows], columns=sheets["Field Summary"][0])
print(fs[fs["Mismatch"].astype(str).ne("0") | fs["Target default (source blank)"].astype(str).ne("0")].to_string())
print("Key issues:", len(key_issues))
for k in key_issues:
    print(k)
print("PLNNR inconsistent:", sum(1 for m in map_rows if m[-1] != "OK"))
