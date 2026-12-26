# Violation reporting: Excel → MySQL → Power BI

**Status:** your workbook was not available. This design follows your written brief and was tested on MySQL 8.0 with made-up rows only. Nothing here has been checked against your data or Excel formulas. Power BI, the gateway, Task Scheduler and the refresh call have not been run.

## 1. Data flow

```mermaid
flowchart LR
  X[Monthly Excel] --> P[etl.py<br/>read only] --> S[(stg_violation)]
  S --> SP[sp_load_batch<br/>validate and load] --> F[(fact_violations<br/>+ dimensions)]
  SP --> E[(etl_error_log)]
  F --> V[SQL views] --> G[Gateway] --> B[Power BI]
  P -. after successful load .-> B
```

## 2. ER diagram

```mermaid
erDiagram
  dim_location ||--o{ location_alias : "has names"
  dim_location ||--o{ dim_camera : has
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

Every line is one-to-many. All locations share one fact table, so a new location or category needs no schema change. Camera counts live in `dim_location.registered_cameras`, in place of a separate camera master table.

## 3. Excel calculations in MySQL

| Excel item | MySQL | Rule used |
|---|---|---|
| severity | `vw_violation_details` | Location + sub-category lookup, otherwise Unknown |
| Date, Time | same view | From the timestamp |
| week_num | `dim_date` | `WEEKNUM(date,1)`: Sunday start. **Confirm** your formula |
| Week Cluster | `dim_date.week_start` | Calendar week. The Excel value is kept in staging |
| Shift | `fact_violations.shift_name` | Morning 09–16, Evening 16–24, else Night |
| Action Status-1 | `dim_action_status` | Unresolved = Open, blank = Blank, else Close |
| Summaries, matrices | `vw_*` views | Recalculated from raw rows |

- Shift deliberately differs from the brief for 23:59:00–23:59:59, which counts as Evening.
- Daily average is given two ways: per active day (days with a record) and per calendar day. For a part month, use active days.
- Per-camera average uses the registered count, and is blank if you have not entered one.
- Resolution % is RESOLVED ÷ total.
- Severity is looked up when queried, so correcting a mapping also changes past months.
- Matrix calculations I have not seen may be missing. Excel's own values are compared in `vw_reconciliation_legacy`.

## 4. Install (Windows)

1. Install MySQL Server 8.0.14 or later and Python 3.
2. In Command Prompt, from the project folder (for example `C:\violations`):

```bat
mysql -u root -p -e "source sql/01_schema.sql"
mysql -u root -p -e "source sql/02_procedures.sql"
mysql -u root -p -e "source sql/03_views.sql"
rem edit the passwords in 04_users.sql first
mysql -u root -p -e "source sql/04_users.sql"
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
copy config\.env.example config\.env
mkdir input
```

`01_schema.sql` is for a new database. Set the password in `config\.env`.

## 5. First load

```bat
.venv\Scripts\python etl\etl.py discover "C:\data\Master_2026-11.xlsx"
```

The loader assumes headers are in row 1, and treats every sheet except Combined, Sub Categories table, calculatations and Matrix tables as a location sheet. Now review the two files in `config`:

- **locations.csv:** set one `location_name` per real location and fill in camera counts. Each unfamiliar label is pre-filled with its sheet's name, so check the Mumbai "T1 (2)" row in particular. Add Visakhapatnam only if it is a real location.
- **severity.csv:** built from the Combined sheet. Fix rows marked CONFLICT. If it is empty, Combined has different headers, so fill it in by hand.

```bat
.venv\Scripts\python etl\etl.py setup
.venv\Scripts\python etl\etl.py load "C:\data\Master_2026-11.xlsx"
```

Then check `reports\batch_1.csv` and:

```sql
SELECT check_name, COUNT(*) FROM vw_reconciliation_legacy GROUP BY check_name;
SELECT location_name, total_violations FROM vw_monthly_location_summary;
```

Compare the totals with your Excel counts. Investigate mismatches before trusting the dashboard.

## 6. Monthly imports

- Put a file named like `Master_2026-12.xlsx`, holding that month's data, into `input`. Rows from another month are rejected and logged.
- Events are matched on timestamp, location, camera, sub-category and occurrence number. Re-sending a month updates statuses instead of adding copies.
- A row whose matching fields were corrected, or that was deleted, stays in the database. The report flags it as `IN_DB_NOT_IN_FILE`.
- After fixing a mapping, run `setup` and then `load <file> --force`.

Schedule a daily check (it does nothing when there is no new file):

```bat
schtasks /Create /TN "ViolationETL" /TR "C:\violations\run.bat" /SC DAILY /ST 07:00
```

In Task Scheduler, set it to run whether you are logged on or not. A failed import makes the task return 1, with details in `logs\etl.log`.

## 7. Power BI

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
Per Camera = DIVIDE([Total], SUM(Locations[registered_cameras]))
```

Other statuses and severities follow the `High` pattern. Show MoM % with one month selected. Per Camera is meaningful by location, not under camera or category filters.

| Page | Main visuals |
|---|---|
| Executive | Cards for Total, High, Resolved, Resolution %, MoM % |
| Location | Ranked bar, severity stack, Daily Average, Per Camera |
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

## 8. Operations

- Back up daily: `mysqldump -u root -p --single-transaction --routines violations -r backup.sql`. Test a restore.
- Keep `.env` out of email and source control.
- If refresh fails, check in order: gateway online, Connector/NET installed, `pbi_reader` password, refresh history message.
