# Violation reporting: Master data sheets → MySQL → Power BI

Checked against your workbook on MySQL 8.0: **10,754 rows loaded, 0 rejected**, and re-importing added none. Power BI, the gateway, Windows scheduling and the refresh call have not been run.

## 1. Fix these in your Excel reporting

| Problem | Effect |
|---|---|
| Severity formula (column G) is one row off: `MATCH` starts at row 1, `INDEX` at row 2 | **1,091 rows have the wrong severity.** Excel: 9,282 low / 1,467 medium. Corrected: 9,981 low / 768 medium / 5 unknown |
| Matrix table-2 G5:G10 count days from the Guwahati sheet | Daily average equals the total for six sites (Navi Mumbai 1,681 instead of 56) |
| Matrix table-2 J8 reads Jaipur | Mumbai unresolved shows 117, actual 33 |
| Matrix table-2 L9 reads Ahmedabad | Navi Mumbai approved shows 0, actual 601 |
| Matrix table-2 I16:L16 read Dholera | Mumbai T2 shows 453 resolved, 3,133 unresolved, 1 rejected; actual 0, 1,404, 0 |
| Matrix table-2 J15 starts at row 4 | Dholera unresolved shows 3,134, actual 3,136 |
| calculatations row 5 (Visakhapatnam) reads Ahmedabad | Shows Ahmedabad's figures |
| calculatations insight text has a fixed "nearly 90%" for behaviour | Unsafe Behavior is 15% of violations; PPE is 71% |

J14, K14 and L11 also read the wrong sheet, though they happen to show the right zero.

To fix column G, make both ranges start on row 2, for example:

```
=IFERROR(INDEX(Combined!$C$2:$Q$75, MATCH(C2,Combined!$B$2:$B$75,0), MATCH(D2,Combined!$C$1:$Q$1,0)),"")
```

**Please confirm**
- `No Rubber Mat` is missing from Combined (5 rows: 4 Dholera, 1 Mangalore). They show as Unknown.
- Ahmedabad has 12 camera names but 10 registered cameras.
- I mapped the `Bhogapuram` sheet to the GVIAL (Visakhapatnam) column, and `Mumbai Airport T1 (2)` to Mumbai Airport T2.
- Combined contains no High severity at all, so High counts are zero.

## 2. What maps to what

| Workbook | Database |
|---|---|
| 15 site sheets, columns A–F | `stg_violation`, then `fact_violations` and dimensions |
| Columns G–M | Recalculated in MySQL; Excel's values kept in staging for comparison |
| Combined (74 sub-categories × 15 sites) | `severity_mapping` |
| Matrix table-2, Total Cameras | `location_camera_count` |
| Matrix table-2 totals | `vw_location_kpi` |
| Matrix table-1, calculatations counts | `vw_violation_details`, category and camera views |
| Sub Categories table, Matrix table-4 | `vw_location_top_subcategory` |
| Matrix table-3, camera insights | `vw_location_top_camera` (the sentences themselves are not generated) |

**Schema changes in this version:** added `location_camera_count`, `full_name`, `week_of_month` / `week_cluster`, the two "top" views, zero rows for quiet sites, a camera-count warning and `05_seed.sql`. Daily average per camera now matches Excel: total ÷ cameras ÷ active days.

## 3. Data flow

```mermaid
flowchart LR
  X[Monthly workbook] -->|site sheets A to F| P[etl.py] --> S[(stg_violation)]
  X -->|Combined and camera counts| Q[05_seed.sql] --> M[(severity and cameras)]
  S --> SP[sp_load_batch] --> F[(fact and dimensions)]
  SP --> E[(error log)]
  F --> V[SQL views]
  M --> V
  V --> B[Power BI]
```

## 2. ER diagram

```mermaid
erDiagram
  dim_location ||--o{ location_alias : "has names"
  dim_location ||--o{ dim_camera : has
  dim_location ||--o{ location_camera_count : "installed by month"
  dim_location ||--o{ severity_mapping : defines
  dim_location ||--o{ fact_violations : records
  dim_camera ||--o{ fact_violations : detects
  dim_category ||--o{ dim_subcategory : contains
  dim_subcategory ||--o{ fact_violations : classifies
  dim_action_status ||--o{ fact_violations : "status of"
  dim_date ||--o{ fact_violations : "dated on"
  etl_import_history ||--o{ fact_violations : "first and last seen"
  etl_import_history ||--o{ stg_violation : stages
  etl_import_history ||--o{ etl_error_log : logs

  dim_location {
    int location_id PK
    varchar location_name UK
    varchar full_name
  }
  location_camera_count {
    int location_id PK, FK
    date effective_from PK
    int registered_cameras
  }
  location_alias {
    varchar alias_name PK
    int location_id FK
  }
  dim_camera {
    int camera_id PK
    int location_id FK
    varchar camera_name
  }
  dim_category {
    int category_id PK
    varchar category_name UK
  }
  dim_subcategory {
    int subcategory_id PK
    int category_id FK
    varchar subcategory_name
  }
  severity_mapping {
    int location_id PK, FK
    varchar subcategory_name PK
    enum severity
  }
  dim_action_status {
    int status_id PK
    varchar status_name UK
    varchar action_status_1
  }
  dim_date {
    date date_key PK
    smallint year_no
    tinyint quarter_no
    tinyint month_no
    varchar month_name
    date month_start
    tinyint week_num
    char year_week
    date week_start
    tinyint week_of_month
  }
  fact_violations {
    bigint violation_id PK
    datetime violation_ts
    date date_key FK
    int location_id FK
    int camera_id FK
    int subcategory_id FK
    int status_id FK
    smallint occurrence_no
    varchar shift_name
    int first_batch_id FK
    int last_batch_id FK
  }
  etl_import_history {
    int batch_id PK
    varchar file_name
    char file_hash
    date period_month
    enum status
    datetime started_at
    datetime finished_at
    int rows_read
    int rows_inserted
    int rows_matched
    int rows_rejected
    text message
  }
  stg_violation {
    bigint stg_id PK
    int batch_id FK
    varchar sheet_name
    int row_num
    varchar ts_raw
    varchar category
    varchar subcategory
    varchar location
    varchar camera
    varchar action_status
    varchar legacy_severity
    varchar legacy_week_num
    varchar legacy_week_cluster
    varchar legacy_shift
    varchar legacy_status1
    bigint violation_id
  }
  etl_error_log {
    bigint error_id PK
    int batch_id FK
    enum level
    varchar error_type
    varchar sheet_name
    int row_num
    varchar detail
  }
```

Every line is one-to-many. A new location or category needs no schema change.

## 4. Calculation rules

| Field | Rule | Compared with Excel on your data |
|---|---|---|
| severity | Location + sub-category from Combined, else Unknown | 1,091 differ (Excel formula error) |
| week_num | Same as `WEEKNUM`, Sunday start | All match |
| Week Cluster | Week of the month, `Week-01` onward | All match |
| Action Status-1 | UNRESOLVED = Open, blank = Blank, else Close | All match |
| Shift | Morning 09–16, Evening 16–24, else Night | 1 differs (23:59:31 is now Evening) |

Severity is looked up when queried, so changing the mapping also changes past months.

## 5. Install (Windows)

1. Install MySQL Server 8.0.14 or later and Python 3.
2. Unzip to `C:\violations`, put your workbook in `C:\violations\data`, and edit the passwords in `sql\04_users.sql`.
3. In Command Prompt:

```bat
cd C:\violations
mysql -u root -p -e "source sql/01_schema.sql"
mysql -u root -p -e "source sql/02_procedures.sql"
mysql -u root -p -e "source sql/03_views.sql"
mysql -u root -p -e "source sql/04_users.sql"
mysql -u root -p --default-character-set=utf8mb4 -e "source sql/05_seed.sql"
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
copy config\.env.example config\.env
mkdir input
```

Set `DB_USER=etl_user` and its password in `config\.env`.

If you already created the earlier version of the database and it holds nothing you need, run `DROP DATABASE violations;` first. That deletes all its data.

## 6. Connect the Excel data

Close the workbook in Excel, then:

```bat
.venv\Scripts\python etl\etl.py load "data\Master data sheets.xlsx" --month 2026-11
```

The loader reads every site sheet, including hidden ones, and skips the summary sheets. Expect `read 10754, inserted 10754, rejected 0`. Verify:

```sql
USE violations;
SELECT COUNT(*) FROM fact_violations;                                   -- 10754
SELECT severity, COUNT(*) FROM vw_violation_details GROUP BY severity;  -- 9981 / 768 / 5
SELECT * FROM vw_location_kpi ORDER BY violation_rank;
SELECT check_name, COUNT(*) FROM vw_reconciliation_legacy GROUP BY check_name;
```

`reports\batch_1.csv` lists warnings. On the first load, "new camera" and "new category" warnings are normal, and four empty sheets are reported.

## 7. Each month

1. Save the workbook as `input\Master_2026-12.xlsx` with only that month's rows on the site sheets. Keep the sheet names and columns A–F unchanged.
2. Run `run.bat`, or let Task Scheduler run it daily:

```bat
schtasks /Create /TN "ViolationETL" /TR "C:\violations\run.bat" /SC DAILY /ST 07:00
```

In Task Scheduler, set it to run whether you are logged on or not. Failures are written to `logs\etl.log`.

- If Combined or camera counts change, run `etl.py seed "<workbook>" YYYY-MM` and then load `sql\05_seed.sql` again. A camera count applies from that month onward.
- A new location column in Combined must first be added to `SITES` in `etl.py`.
- A site with no rows in an imported month shows as zero, so check that every sheet was filled in.
- Re-sending a month updates statuses. Rows you deleted or whose timestamp, location, camera or sub-category you changed stay in the database and are flagged `IN_DB_NOT_IN_FILE`.
- Your sheet formulas stop at about row 5,000 (Dholera has 3,590 rows). MySQL has no such limit.

## 8. Power BI

**Connect**

1. Install Oracle MySQL Connector/NET (required by Power BI's MySQL connector).
2. Get data → MySQL database → server and `violations` → Database sign-in as `pbi_reader`. Choose **Import**.
3. Load `vw_violation_details` (rename to Violations), `vw_dim_location` (Locations) and `vw_dim_date` (Calendar).
4. Relate `Violations[location_id]` → `Locations[location_id]` and `Violations[violation_date]` → `Calendar[date_key]`, both many-to-one. Mark Calendar as a date table.

**Measures.** Business rules stay in MySQL. Totals that must react to slicers need these few DAX measures, because a pre-summarised view cannot be re-filtered by columns it no longer has.

```
Total = COUNTROWS(Violations)
High = CALCULATE([Total], Violations[severity] = "High")
Resolved = CALCULATE([Total], Violations[action_status] = "RESOLVED")
Resolution % = DIVIDE([Resolved], [Total])
MoM % = VAR p = CALCULATE([Total], DATEADD(Calendar[date_key], -1, MONTH)) RETURN DIVIDE([Total] - p, p)
Daily Average = DIVIDE([Total], DISTINCTCOUNT(Violations[violation_date]))
Cameras = SUMX(VALUES(Violations[location_name]), CALCULATE(MAX(Violations[registered_cameras])))
Per Camera Daily = DIVIDE([Daily Average], [Cameras])
```

Other statuses and severities follow the `High` pattern. Show MoM % with one month selected. Use Per Camera Daily by location with one month selected, not under camera or category filters. To show sites with zero violations, import `vw_location_kpi` for a location table.

| Page | Main visuals |
|---|---|
| Executive | Cards for Total, High, Resolved, Resolution %, MoM % |
| Location | Ranked bar, severity stack, Daily Average, Per Camera Daily |
| Category | Category and sub-category bars, Top N filter, monthly line |
| Camera | Top 10 by camera and location (use both fields), severity |
| Action status | Status and Open/Close by location and month |
| Time and shift | Shift columns, daily and weekly trends |

Add slicers for year, month, location, category, sub-category, severity, camera, status and shift, and sync them across pages.

**Publish and refresh**

1. Publish to a shared workspace (check your licence allows it).
2. For a local or office MySQL server, install the on-premises data gateway in **standard mode** (personal mode does not support MySQL), with Connector/NET on that machine. A cloud-reachable MySQL does not need a gateway.
3. In the semantic model settings, map the gateway connection and enter the `pbi_reader` sign-in. Run **Refresh now** once.
4. To refresh only after a successful load: register an app in Microsoft Entra ID, have your tenant admin allow service principals to use Power BI APIs, add the app to the workspace as Member, and fill in the `PBI_*` values in `.env`. Leave the Power BI refresh schedule off.
5. The script confirms only that the refresh was requested. Turn on failure notifications and check **Refresh history** in the model settings.

## 9. Operations

- Back up daily: `mysqldump -u root -p --single-transaction --routines violations -r backup.sql`. Test a restore.
- Keep `.env` out of email and source control.
- If refresh fails, check in order: gateway online, Connector/NET installed, `pbi_reader` password, refresh history message.
