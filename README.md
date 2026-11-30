# Task List Migration P1U → S/4HANA (DMW)

## Folder structure

| Folder     | Purpose |
|------------|---------|
| `input/`   | Source extracts from P1U (PLKO, PLPO, PLAS, EAPL, PLMZ, PLWP, CRHD, long texts), empty DMW templates, mapping files, cleansing rules. Treated as read-only. |
| `output/`  | **Only the latest version** of each deliverable (filled DMW templates, cleansing log, exception report). |
| `archive/` | All superseded versions of output files. Nothing is deleted. |

## Versioning convention

File name pattern:

```
<Deliverable>_v<NN>_<YYYYMMDD>.<ext>
```

Examples:
- `DMW_General_Tasklists_v01_20261105.xlsx`
- `DMW_Equipment_Tasklists_v01_20261105.xlsx`
- `Cleansing_Log_v01_20261105.xlsx`
- `Exception_Report_v01_20261105.xlsx`

Rules:
1. Each new run increments the version (`v01` → `v02` …), with a two-digit number.
2. Before a new version is written to `output/`, the previous version of the same deliverable is **moved** to `archive/` (moved, never overwritten or deleted).
3. `output/` therefore holds exactly one version per deliverable at any time.
4. The version number is shared across a run's deliverables, so the DMW templates, cleansing log and exception report from one run always have the same version number.
