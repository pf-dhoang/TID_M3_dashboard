# M3 / TID Test Dashboard

A Python script that exports an HTML dashboard and an Excel workbook based on `Copy of DashBoard.xlsx`, with **Location** added as the first column. Each row represents one **TID session × matching M3 operation**.

## Reorder test results and split OPN rows — v1.3.1

- Column order: `FIXTURES` → `TEST-PASS` → `TEST FAIL` → `TEST-REPAIRED` → `TEST-REPEAT` → `OPN Description` → `TESTINST` → `OPN Status`.
- If a TID session matches two OPNs, output two independent rows. Each row retains the description, status, and OPN number of its corresponding source operation; do not concatenate descriptions/statuses using `; `. Two OPNs with identical descriptions/statuses still produce two rows.
- Time, fixture, and the four TID test results are retained on every OPN row. These are values from the source session, repeated on the corresponding rows; they are not quantities allocated separately to each OPN. Do not sum them across OPN rows when calculating TID totals.
- The **TID sessions** metric counts each source session once; table row counts, pagination, and Excel reflect all OPN rows. Multiple matching OPNs are expected behavior and are not automatically flagged as join errors.
- Exclude blank descriptions / MARRIAGE / MERGING for each operation individually. Other valid operations from the same session are retained. Do not split the FIXTURES string on `;`.

**Update:** Overwrite all files from the package, preserve `.env` and the cache, and run the main BAT file to regenerate Excel/HTML. The v1.3.0 raw TID/M3 cache remains usable; there is no need to delete the cache or perform a full Refresh. The BAT file still does not automatically open the output.

An older workbook with concatenated descriptions/statuses does not contain enough information to reconstruct the correct OPN pairs. Run the main BAT file once after updating rather than running HTML_From_Excel alone on the old workbook. Excel-only mode will clearly report legacy concatenated data if detected; it will not guess description/status pairs.

31 cases were tested using simulated data/drivers, including correct description/status pairing, two OPNs with identical descriptions, zero/NULL values, and per-operation filtering. HTML and HTML-exported Excel were checked using a simulated DOM. Internal Oracle and actual Windows execution have not been tested.

## TID test results — v1.3.0

Four columns were added to Excel, the HTML table, and Excel exported through **Export Excel** (placed immediately after `FIXTURES` starting with v1.3.1):

| Display column | TID source column |
| --- | --- |
| TEST-PASS | TEST_PASSED |
| TEST FAIL | TEST_FAILED |
| TEST-REPAIRED | TEST_REPAIRED |
| TEST-REPEAT | TEST_REPEATED |

Use the exact values from each TID session; do not aggregate by MO. When splitting multiple OPN rows in v1.3.1, retain the session results on every row. Preserve zero as zero and NULL as a blank cell. The MO Status 60–90 filter, 30-day window, and output paths remain unchanged; description filtering is applied to each operation individually.

**Update:** Overwrite the full package contents in the running directory while preserving `.env` and the cache. Both `m3_tid_dashboard.py` and `incremental_cache.py` must be updated. Run the main BAT file once to add the four fields to Excel; do not use HTML_From_Excel with an older workbook that lacks these columns.

The TID cache uses a new data profile, so the first run after updating will reload TID data for the 30-day window to obtain all four fields; there is no need to delete the cache or force a full M3 Refresh. The M3 profile is unchanged. Subsequent runs check all four result values in the cache index, in addition to the update marker and TS_END: changed results are reloaded even if LASTUPDATE/TS_END did not change. Unchanged data continues to come from the cache. If the source has no reliable update marker, full verification is still performed as before.

HTML remains lightweight and loads its contents from `_data.js` generated from Excel. The main BAT file continues not to open files automatically. The package preview uses simulated data showing two sessions × two OPNs as four rows; it is not an internal Oracle query result.

## Do not open files automatically after execution

By default, `run_M3_TID_Dashboard.bat` only synchronizes the cache, exports Excel, `_data.js`, and HTML, and then exits; it does not open a browser or Excel. The default `--open` option was removed from the BAT file. No `pause` or artificial waiting time is added. The Refresh and HTML_From_Excel BAT files invoke the main BAT file and therefore do not automatically open files either.

If you already have the complete v1.2.2 release, only overwrite `run_M3_TID_Dashboard.bat`; preserve Python files, `.env`, and the cache. To view the report, manually open `M3_TID_Dashboard.html` in the output directory.

## Optimize M3 reads — v1.2.2

The changes focus on the volume of Oracle data transferred and the number of read operations, rather than simply adding log output:

- Set `cursor.arraysize=5000` for M3 cache-check and detail queries. The previous version did not configure arraysize for the cache-check cursor; `fetchmany(5000)` does not automatically increase the driver's internal buffer. Keep normal prefetch behavior for result sets of varying sizes. See [Tuning Fetch Performance](https://python-oracledb.readthedocs.io/en/v3.4.2/user_guide/tuning.html#tuning-fetch-performance).
- Use a separate cursor with a small buffer for metadata inspection to avoid applying a large buffer to `SELECT * ... WHERE 1=0` on wide tables.
- Increase the default MO batch size from 500 to 900, reducing the number of query round trips for large MO lists.
- Reuse one M3 connection for cache checks and detail loading; close it only after M3 synchronization completes.
- Place `TRIM(E.VODOID) IS NOT NULL` in the **ON clause of the LEFT JOIN**, avoiding retrieval of operations without a program code while retaining the MO header. Such operations cannot match TESTINST to produce valid report rows. Do not prematurely remove MARRIAGE/MERGING from raw routing; filter descriptions when exporting individual operation rows.
- TID records without usable MONO/ITNO are still recorded in report analysis, but do not trigger unnecessary M3 queries.

Overwrite the full package, preserve the existing `.env` and cache, then run `run_M3_TID_Dashboard.bat`. MOs with empty routing program codes may be read again once after the update because the comparison index has been narrowed; the TID cache remains usable.

The following optional settings have defaults and do not need to be added to `.env`:

```ini
M3_BATCH_SIZE=900
M3_FETCH_ROWS=5000
```

`M3_BATCH_SIZE` accepts 1–900; `M3_FETCH_ROWS` accepts 100–20000. The log shows the buffer settings and number of batches. Optimal sizes depend on Oracle, network conditions, and available memory. Equivalent report output was verified after excluding operations with empty program codes; ambiguous headers remain available for review, buffers are set before queries, and connections are reused/closed correctly. Performance has not been benchmarked against internal Oracle.

## Diagnose long waits after the TID step — v1.2.1

After `TID sync elapsed`, the program prepares the MO list and proceeds to M3. The previous version had gaps in logging while connecting to Oracle, reading metadata, and checking routing changes, making the window appear frozen even though the M3 task was still running.

This version logs before and after each M3 stage and prints a status reminder every 15 seconds while a call is pending. MO counts, batches, index/detail rows, and stage durations are displayed. The heartbeat only logs status; it does not retry logins or queries.

| Displayed log | Pending stage |
| --- | --- |
| `M3 Oracle client initialization` | Load Oracle Client libraries if Thick mode is configured |
| `M3 Oracle connection` | Log in/connect to EDWH |
| `M3 metadata PFODS...` | Read the structure and update markers of M3 tables |
| `M3 cache-index batch ... execute / fetch` | Check MO/routing/product versions |
| `M3 detail batch ... execute / fetch` | Load details for MOs requiring updates |
| `M3 cache: compare versions and load changed MOs` | Compare and update the local cache |

`ORDER BY` was removed from the cache-version-only query because Python already normalizes ordering for comparison. Detail queries and filters remain unchanged. This reduces sorting work; actual runtime still depends on Oracle and the network.

Extract and overwrite the full package, preserve the existing `.env` and cache, and run `run_M3_TID_Dashboard.bat`. Previous cache profiles remain usable; the cache format is unchanged. `DB_QUERY_TIMEOUT` retains its configured value, defaulting to 600 seconds per M3 call; this is not an overall execution timeout.

Heartbeat behavior, thread cleanup on errors, pre-connection logging, the unsorted index query, cache synchronization, and offline export were tested. The specific slow internal Oracle statement/connection cannot be identified without logs from a new run.

## Lightweight HTML with content loaded from Excel — v1.2.0

HTML contains only the interface and processing logic, approximately **27 KB**, without embedding all data rows or Base64-encoded XLSX files. Export flow: generate Excel → read the `Dashboard` sheet from XLSX → export display data to `_data.js` → load the companion file in HTML. No additional Excel-reading library is required for this flow.

Three files are stored together in the SG network output directory:

- `M3_TID_Dashboard.xlsx`: source Excel workbook, containing all data and `Join review` when applicable.
- `M3_TID_Dashboard_data.js`: display data exported from the Excel Dashboard sheet.
- `M3_TID_Dashboard.html`: lightweight interface for searching, filtering, and exporting filtered data to Excel.

Keep all three files together when copying. HTML loads a local classic script for use via `file://` or a network folder; it does not use Fetch to read XLSX directly in the browser. The HTML/data pair includes a workbook version identifier to detect missing or mismatched files. When hosted over HTTP, a version parameter helps avoid stale cached data.

**How to run:**

1. Extract the entire ZIP package, overwrite the files, and preserve the current `.env`.
2. `run_M3_TID_Dashboard.bat`: synchronize Oracle/cache, export Excel, then generate the data and lightweight HTML.
3. **`run_M3_TID_Dashboard_HTML_From_Excel.bat`**: read the existing Excel workbook in the output directory and regenerate data/HTML without querying Oracle or updating the cache. Save changes in Excel before running this BAT file.

Excel-only mode preserves join information for rows matching the previous display data; new/modified rows may no longer have Oracle join metadata and will be recorded as Excel-source rows. Blank / MARRIAGE / MERGING OPN Description filtering still applies to HTML. The source Excel file is not overwritten in this mode.

**Open source Excel** opens/downloads the XLSX file in the same directory. **Export Excel** still exports currently filtered rows. Opening HTML does not query Oracle or automatically synchronize Excel edits; run the appropriate BAT file to regenerate `_data.js`.

```bat
run_M3_TID_Dashboard_HTML_From_Excel.bat
run_M3_TID_Dashboard_HTML_From_Excel.bat --output-dir "C:\MyDashboard"
```

## Incremental cache — v1.1.0

Each run still checks Oracle for new/changed data. Unchanged rows are loaded from local SQLite. The cache is not a fixed 15-minute/one-hour snapshot and does not retrieve only rows with a new `TS_START`.

- First run: read the full 30-day window and create `m3_tid_cache.sqlite3`.
- Subsequent runs: retrieve a smaller list of TID IDs/MOs and update markers; download details only for new/changed TID IDs or MO groups. Unchanged data comes from the cache.
- IDs no longer present in the source/reporting window are removed from the cache profile. Updates to TS_END in older sessions, late-arriving records within the window, and MO status changes are rechecked.
- TID automatically detects an existing update column (`LASTUPDATE`, `TS_LASTUPDATE`, etc.) together with `TS_END`; otherwise it attempts `ORA_ROWSCN`. The actual column may be specified using `TID_CACHE_UPDATE_COLUMN` in `.env`.
- M3 checks update markers in the MO header (`MWOHED`), operations (`MWOOPE`), and products (`MITMAS`), preferring `CHNO` or the `LMDT/LMTM` pair. `LMDT` alone is not used to conclude that data has not changed during a day.
- If a source has no usable update marker, the script fully reads that source for verification and explicitly logs `Full source verification`. In this case, reduced Oracle read time is not guaranteed. Source-managed update columns must be updated whenever data changes.
- With block-level `ORA_ROWSCN`, Oracle may mark some unchanged rows, causing unnecessary reloads. No database schema changes or Oracle write permissions are required. See [Oracle ORA_ROWSCN](https://docs.oracle.com/en/database/oracle/oracle-database/19/sqlrf/ORA_ROWSCN-Pseudocolumn.html).

**How to run:**

1. Extract the full ZIP and overwrite files in the running folder; preserve the current `.env`. The new `incremental_cache.py` file must be placed alongside `m3_tid_dashboard.py`.
2. Use `run_M3_TID_Dashboard.bat` as before for incremental synchronization and report export.
3. Use `run_M3_TID_Dashboard_Refresh.bat` to reload the entire selected profile when necessary. The existing automatic BAT file also performs incremental synchronization; pass `--refresh` to force a full reload.

The default cache location is `%LOCALAPPDATA%\MX_TID_M3_dashboard\m3_tid_cache.sqlite3`, separated by machine/account and source/filter configuration. Do not place SQLite on an SMB network folder; HTML/Excel are still exported to the v1.0.3 SG network location. Change the cache location with `DASHBOARD_CACHE_DIR` or `--cache-dir`. No additional SQLite library installation is required.

The log reports `TID cache` / `M3 cache` counts for `checked`, `reused`, `downloaded`, and `removed`, plus processing time for each source. M3 counts are MO groups; TID counts are IDs. If a source fails, the script reports an error rather than silently exporting an outdated cache as fresh data. A successfully synchronized source cache may be reused on a retry if the other source fails.

Options:

```bat
run_M3_TID_Dashboard.bat
run_M3_TID_Dashboard_Refresh.bat
run_M3_TID_Dashboard.bat --no-cache
run_M3_TID_Dashboard.bat --cache-dir "C:\MX_Cache\TID_M3"
```

Offline file-reading mode does not use the Oracle cache. Test suite: `python -m unittest discover -s tests -v`. Synchronization was tested with simulated data/drivers; performance and metadata have not been tested against internal Oracle.

## Output directory — v1.0.3

After successful execution, HTML and Excel are exported by default to the following network directory:

```text
\\pfsg-netapp2.ap.p-f.biz\files\87-Manufacturing-Excellence\_Common\04-M+S-SEA-DASH BOARD\Raw_data\TID_M3_dashboard
```

This applies to direct Python execution, manual BAT files, and automatic BAT files. The JSON summary and Python progress log are also written to this output directory; the manual BAT run log remains alongside the BAT file as before. Use `--output-dir "..."` to select another directory for an individual run.

If v1.0.2 has already been fully installed, only `m3_tid_dashboard.py` needs to be replaced. When updating from a ZIP, overwrite the package files, preserve the current `.env`, and rerun the BAT file.

## Changes in v1.0.2

- Exclude rows from the main table when `OPN Description` is blank or contains `MARRIAGE` / `MERGING`, case-insensitively. This is applied after joining TID and M3, so rows with no matching operation and a blank description are also excluded. Starting with v1.3.1, this is applied separately to each operation rather than to a concatenated description.
- This condition applies to HTML, Python-generated Excel, and Excel exported from HTML. Excluded row counts are logged in the summary/log under `excluded_opn_description*` keys.
- Change M3 columns from yellow to light blue (`#DDEBF7` in Excel, with a matching shade in HTML).
- Extract and overwrite the package files in the running folder, then rerun the BAT file. Update `m3_tid_dashboard.py`, `dashboard_template.html`, and `xlsx_styles.xml` to apply all changes.

## Oracle ODBC fix — v1.0.1

The log message `HYC00 ... Optional feature not implemented ... SQLSetConnectAttr` indicates that the driver rejected a connection attribute. Version 1.0.0 supplied additional `readonly=True`, `autocommit=True`, login timeout, and `connection.timeout` settings; these options may not be supported by the Oracle ODBC driver on the machine.

**Update:** Replace only `m3_tid_dashboard.py` with the file from this ZIP, preserve the `.env` containing credentials, and rerun `run_M3_TID_Dashboard.bat`. The template and BAT files remain unchanged.

The fix uses the same approach as `test_adaptor_usages.py`: `pyodbc.connect(connection_string)`, without the extra connection attributes. The TID query remains `SELECT`-only, with time boundaries supplied as bind parameters. `DB_QUERY_TIMEOUT` still applies to M3 connections via `oracledb`; the TID timeout follows DSN/driver configuration.

With the new file, the log shows `Dashboard v1.0.1` and `TID ODBC: plain connection; optional connection attribute overrides disabled`. Login and ODBC attribute errors are reported concisely, with passwords masked and NUL characters removed.

The fix was tested using a simulated driver that rejects optional attributes, along with offline HTML/XLSX export. Authentication against your internal Windows/Oracle environment has not been tested.

## Quick start on Windows

1. Extract the entire ZIP into one folder. Keep Python files, HTML templates, JS, XML, and BAT files together.
2. Copy the `.env` used by the existing M3/TID scripts into this folder. If none exists, copy `.env.example` to `.env` and enter the connection settings.
3. Check `TID_UTC_OFFSET`: set it according to the time zone in which **TS_START / TS_END are stored in TID**. Default: `+07:00` (Vietnam). If TID stores UTC, change it to `+00:00`. This value determines the current-time reference for the 30-day filter.
4. If the selected Python installation is missing dependencies, run `install_requirements.bat` once.
5. Run `run_M3_TID_Dashboard.bat` to retrieve data and export files. Open HTML manually when needed.

The manual BAT file selects Python using the reference BAT logic: first `C:\Program Files\Python313\python.exe`, then `C:\FWTools\WinPython-202103\python-3.9.5.amd64\python.exe`. Another path can be specified:

```bat
set "DASHBOARD_PYTHON=C:\YourFolder\python.exe"
run_M3_TID_Dashboard.bat
```

The manual BAT file shows stdout progress immediately in the console, does not wait for a keypress, and adds no `pause` or artificial delay. Stderr and native-crash diagnostics are written to `m3_tid_dashboard_run.log` alongside the script and printed after Python exits if nonempty. Python runs unbuffered with `faulthandler` enabled; the full progress log `m3_tid_dashboard.log` remains in the output directory. Python's exit code is returned to the BAT caller.

Seeing only `[1/5] TID` is not enough to identify why execution stopped. Rerun with this BAT file to capture the full error and exit code.

`run_M3_TID_Dashboard_Auto.bat` runs without opening a browser or pausing and is suitable for Windows Task Scheduler. It retrieves data only when invoked; the package does not automatically create a schedule.

The execution machine must be able to access EDWH and have the ODBC DSN/driver corresponding to `TID_CONNECTION_STRING`. Use the same working connection configuration as in the accompanying script. Passwords are not written to HTML/Excel.

## Data scope

- Retrieve the **most recent 30 × 24 hours**, ending at script start time.
- Time condition: `start <= TID.TS_START < end`. Do not filter by the M3 MO creation/start date. An MO created before the reporting period is therefore included if it has a TID session starting within the period.
- Filter only **MO Status**: `MWOHED.VHWHST BETWEEN 60 AND 90`, inclusive.
- **Do not filter OPN Status**. Display the actual `MWOOPE.VOWOST` of the matched operation.
- Include all FACI/WHLO locations and companies by default. To restrict them, set `M3_LOCATIONS` / `M3_COMPANY` in `.env`.
- Preserve individual sessions without aggregation; do not split each fixture into a separate row or sum MO Qty across sessions.
- Keep missing TS_END blank in both date and time columns. Do not replace it with the current time.

## Location mapping

Location is derived from M3 FACI/WHLO, prioritizing recognizable FACI names. If no name is mapped, retain the original M3 code rather than dropping the site.

| M3 code | Displayed Location |
| --- | --- |
| BT1, BT | BT1 |
| MF1, SG1, SG | MF1 |
| VN1, VN | VN1 |
| CZ2, CZ | CZ |
| H, HU | H |
| MA1, MHM | MHM |

## Columns and data sources

M3 columns are highlighted in **light blue**. TS_START / TS_END are split into four date/time columns as requested.

| Order | Column | Source / field |
| --- | --- | --- |
| 1 | Location | Map `MWOHED.VHFACI` / `VHWHLO` using the table above |
| 2 | MO Status | M3 `MWOHED.VHWHST` |
| 3 | MONO | M3 `MWOHED.VHMFNO` |
| 4 | ITNO | M3 `MWOHED.VHPRNO` |
| 5 | Product Name | M3 `MITMAS.MMITDS`, joined by company + item |
| 6 | MO Qty | M3 `MWOHED.VHORQA` |
| 7 | TS_START_DAY | Date portion of TID `TS_START` |
| 8 | TS_START_TIME | Time portion of TID `TS_START` |
| 9 | TS_END_DAY | Date portion of TID `TS_END` |
| 10 | TS_END_TIME | Time portion of TID `TS_END` |
| 11 | SYSTEMTYPE | TID `SYSTEMTYPE` |
| 12 | FIXTURES | TID `FIXTURES`, preserved as-is |
| 13 | TEST-PASS | TID `TEST_PASSED` |
| 14 | TEST FAIL | TID `TEST_FAILED` |
| 15 | TEST-REPAIRED | TID `TEST_REPAIRED` |
| 16 | TEST-REPEAT | TID `TEST_REPEATED` |
| 17 | OPN Description | M3 `MWOOPE.VOOPDS` of the operation matching the test program |
| 18 | TESTINST | TID `TESTINST`, original value preserved |
| 19 | OPN Status | M3 `MWOOPE.VOWOST` of the operation matching the test program |

## M3/TID joining rules

1. Read TID records in the reporting window through ODBC, using `TID_TABLE` / `TID_CONNECTION_STRING` as in `test_adaptor_usages.py`.
2. Query M3 using the MONO list, with a default batch size of 900 MOs from v1.2.2 (configurable via `M3_BATCH_SIZE`). Connect to M3 through `ALS_DB_*` as in the accompanying routing script.
3. Join headers on **MONO + ITNO**. M3 retains company/facility/warehouse keys to identify cases where the same MONO/ITNO pair exists at multiple sites.
4. Join operations on **TESTINST ↔ MWOOPE.VODOID**. Prefer exact codes after trimming whitespace. For `908-` codes, support equivalent forms such as `908-A4M0E`, `908-A4M0_E`, and `908-A4M0_E-P`, while preserving the correct `E` index. If both sides have stage suffixes such as `-P` / `-F`, the suffixes must match.
5. If no operation is found, OPN Description is blank, so the session is excluded from the main table by the v1.0.2 filter. Rows with descriptions containing `MARRIAGE` / `MERGING` are also excluded.
6. If multiple operations match, output **one row per operation**, preserving its own description/status. The OPN number appears in the HTML tooltip. Include the case in `Join review` only if there are other data-quality issues; multiple operations alone do not indicate a join error. TID has no OPN number, so the script displays all matching operations rather than arbitrarily choosing one.
7. If no MO/item with the selected status/location is found, or multiple M3 headers match, exclude the row from the main table and record the reason in `Join review`.

Do not apply filters from other reports, such as excluding order types, `MBPUIT`, requiring fixtures, or including only operations whose names contain TEST.

## Output files

In the network output directory specified earlier in this README:

- `M3_TID_Dashboard.html`: lightweight HTML that reads the companion `_data.js`; no CDN, web server, or Excel installation is needed on the viewing machine.
- `M3_TID_Dashboard_data.js`: display data exported from Excel's Dashboard sheet; must remain alongside the HTML file.
- `M3_TID_Dashboard.xlsx`: complete dataset in the `Dashboard` sheet; includes `Join review` when there are rows requiring join review.
- `M3_TID_Dashboard_summary.json`: time boundaries, filters, and row counts.
- `m3_tid_dashboard.log`: M3 lookup stages and progress log.

Each run updates the files listed above. Close the output Excel workbook before rerunning. HTML is a snapshot from the most recent run; reopening it does not automatically query the database.

In HTML:

- Search MONO, ITNO, product name, fixture, and test program.
- Filter by Location, System type, MO Status, join status, and TS_START date.
- Click column headers to sort; the table uses pagination for large datasets.
- **Export Excel**: export all currently filtered rows, including rows on other pages, in the current sort order.
- **Open source Excel**: open/download the source Excel workbook in the same directory, including `Join review` when available; the XLSX is not embedded in HTML.
- Excel preserves MONO/ITNO as text and dates/times as Excel values; it has AutoFilter, a frozen header, and the first four columns frozen.

## Example commands

```bat
python m3_tid_dashboard.py
python m3_tid_dashboard.py --locations VN1,MF1
python m3_tid_dashboard.py --locations CZ,MHM --company 1
python m3_tid_dashboard.py --days 30 --output-dir "H:\0000. Global MX\M3_TID_Dashboard"
python m3_tid_dashboard.py --end 2026-12-01T17:00:00
```

Run offline with two raw export files (no database connection):

```bat
python m3_tid_dashboard.py --tid-file TID.xlsx --m3-file M3_Routing.xlsx --end 2026-12-01T17:00:00
```

Offline mode accepts `.xlsx`, `.csv`, or `.json`. TID input requires `MONO, ITNO, SYSTEMTYPE, FIXTURES, TESTINST, TS_START, TS_END`; `ID` is optional. M3 input requires the fields from the script's query or equivalent routing-export names (`MO_NO, PRODUCT, MO_STATUS, MO_QTY, PRODUCT DESCRIPTION, OP_NAME, DOCS_ID`) and **OPN_STATUS**. FACI/WHLO are required to output Location. Use `--tid-sheet` / `--m3-sheet` to select specific sheets.

`Test_adaptor_usages.zip` was used as a reference for TID connectivity. Its Excel usage files have already aggregated/split fixtures and omit some fields required by this dashboard, so they cannot replace the raw TID table as input.

## Preview and testing

`Preview_from_Excel.html` uses 56 rows from the sample Excel, together with `Preview_from_Excel.xlsx` and `Preview_from_Excel_data.js`. The four date/time columns are split from the two original timestamps. Location is blank in the preview because the sample does not contain FACI/WHLO. This is not live 30-day data.

Python logic was tested for statuses 60/90, time boundaries, midnight rollover, missing TS_END, differences in test-program index/stage, multiple operations, duplicate MOs across sites, and Location mapping. The offline processing path was run using the attached `TID.xlsx` and test M3 data. JavaScript tests verified filtering and Excel export across multiple pages; comparison of 56 rows × 15 columns showed matching results between Python-generated and JavaScript-exported Excel. Direct testing on your Windows environment, internal databases, or actual browser has not been performed.
