# 📊 All Health Medical Group — Performance & PA Dashboard

Internal web application built on **Google Apps Script** designed to centralize, audit, and export operational metrics for phone calls, SMS messaging (**Weave**), independent **Call Logs**, and **Prior Authorizations (PA)**. It integrates dynamic visualizations with **Chart.js** and automated quality audits powered by **Google Gemini AI**.

---

## 🚀 Key Features

### 1. Three Reporting & Visualization Modules

* **🌍 Global & Office:** Analyzes company-wide operations (`All Locations`) or filters by a specific clinic/sector (*Hackensack, Paramus, Paterson, 83 Summit Cardio, Englewood Cliffs, Rutherford, Rutherford Spa, Westwood Spa, Maywood*). Includes inbound call answer rates, busiest days and hours, *Top Agents* by volume, and a comparative daily average table per employee.
* **👥 Teams:** Evaluates the consolidated performance of any team registered in the HR database. Compares inbound/outbound calls, SMS volume, and work *Pace*, and allows managers to **batch-generate and save** both the team summary PDF and individual PDF reports for every team member with a single click.
* **👤 Employee:** Detailed individual audit featuring smart search (by first name, last name, or email address). Includes Weave metrics, independent Call Logs, daily extension usage history, *Schedule & Attendance*, *Inactivity Gaps*, and the Prior Authorization dashboard (if applicable to the role).

### 2. Call Assignment Strategies (`Call Matching Mode`)

Supports two selectable modes directly from the UI for the Weave V2 engine:

1. **📱 Match by Device Name (Extensions):** Assigns calls by matching the `device_name` column in the CSV against the employee's static device (`Data` tab) or their rotating daily device logged in the `Extensions` tab. Also displays the exact daily log of office/role/device used.
2. **👤 Match by User Name (Exact Word Match):** Assigns calls by matching Weave's `office_user` against exact aliases configured in the `Weave Alias` column (supports multiple comma-separated aliases).

### 3. Prior Authorization Integration (PA Metrics)

Automatically activates when querying the **PA / Prior Auth** team or an employee belonging to that department:

* Multi-workbook and multi-sheet reading (supports the main tracker, shared sheets mapped by initials such as *Cardio*, and external exception spreadsheets per specialist).
* Status breakdown (*Complete, Approved, Submitted, In Progress, Denied*, etc.), daily volume, Top 10 medications/procedures, and Top 5 insurance plans.
* **⏳ Overdue PAs (> 2 Weeks):** Detects cases grouped by `Chart + Medication` where all logged statuses remain pending after more than 15 days.
* **⚠️ Uncontacted PA Patients:** Cross-references patients processed in PA during the selected period against actual Weave call and SMS history (by *Chart ID* or patient name) to flag patients with no recorded outreach.

### 4. Schedule, Attendance & Inactivity Tracking

* **Schedule & Attendance:** Cross-checks active days (across Calls, SMS, or PA) against the employee's official shift in Google Sheets (or a temporary manual schedule set in the UI), flagging `Missing Work Days` and `Off-Day Work`.
* **Inactivity Gaps (Virtual Assistants Only):** Calculates idle intervals exceeding **30 minutes** (weekdays) or **120 minutes** (weekends) within the scheduled shift, automatically excluding the 1-hour lunch break and exempt recurring meetings configured in the `Meetings` tab.

### 5. Smart QA Auditing with Gemini AI (`gemini-2.5-flash`)

* Analyzes random samples of up to 40 real SMS patient conversations alongside PA metrics and overdue/uncontacted alerts.
* Generates structured feedback tailored to the selected report mode (Overall Quality, Professional Tone, Clarity & Grammar, First Contact Resolution, Operational Bottlenecks, and PA Alerts).
* **Live Editable Output:** The AI-generated feedback block is directly editable on screen (`contenteditable`) prior to printing or saving as a PDF.

### 6. PDF Export, Google Drive Archiving & Persistent Cache

* **🖨️ Print Report (PDF):** Print-optimized layout (`@media print`) featuring automatic page breaks and resized charts for clean PDF pagination.
* **💾 Save to Drive:** Converts the report (including Chart.js canvases rendered into PNG images) into a PDF file and automatically organizes it into `Month YYYY` subfolders (e.g., `December 2026`, `January 2027`), routing general/VA reports and PA reports to their respective parent folders.
* **🔄 Refresh DB (Persistent Cache):** Two-tier caching system (`GLOBAL_SHEET_CACHE` + `CacheService` for 30 minutes) using literal display values (`getDisplayValues()`) to prevent Google Sheets timeouts and timezone shifts, paired with a manual cache-refresh button in the UI.
* **⛔ Access Control:** Automatic restricted-access screen for users outside the `AUTHORIZED_MANAGERS` whitelist, plus exclusion of administrative/management accounts (`EXCLUDED_AGENTS`) from operational rankings.

---

## 📂 CSV File Naming Conventions (Weave)

The engine filters files inside the Google Drive folders based on **prefix**, **`.csv` extension**, **English month name**, and **year**.

> **⚠️ Golden Rule for Year Detection (2026 vs. 2027+ Compatibility):**
>
> * Any CSV file that **DOES NOT contain a 4-digit year** (`20XX`) in its filename will automatically default to **2026** (keeping all existing historical files intact without renaming).
> * Starting in **2027 onward**, every uploaded file must include the 4-digit year separated by underscores (`_2027_`) in its filename.

### 1. Text Messages (Folder: `SMS_FOLDER_ID`)

* **Required Prefix:** `Weave_SMS_Report`
* **2026 Format (no explicit year $\rightarrow$ defaults to 2026):**
  * `Weave_SMS_Report_October_firstweek.csv`
  * `Weave_SMS_Report_November_lastdays.csv`
* **2027+ Format (recommended: place year before the month):**
  * `Weave_SMS_Report_2027_January_firstweek.csv`
  * `Weave_SMS_Report_2027_January_secondweek.csv`
  * *(Also valid: `Weave_SMS_Report_January_2027_firstweek.csv`)*
* **Expected CSV Columns:** `Date/ Time`, `Sender Name`, `Patient Name`, `Patient ID`, `SMS Type`, `Sms Text`, `Location`.

### 2. Phone Calls — New V2 Format (Folder: `CALLS_FOLDER_ID` | Mode: `weave_v2`)

* **Required Prefix:** `Weave_Call_History`
* *(Note: Partition numbers like `_1_` or `_2_` do not interfere with year detection, as the parser strictly looks for 4-digit years `20XX`).*
* **2026 Format (no explicit year $\rightarrow$ defaults to 2026):**
  * `Weave_Call_History_1_September_fourthweek.csv`
  * `Weave_Call_History_2_October_week1.csv`
* **2027+ Format:**
  * `Weave_Call_History_1_2027_January_firstweek.csv`
  * `Weave_Call_History_2_2027_January_firstweek.csv`
* **Expected CSV Columns:** `call_start_time (utc)`, `office_user`, `location_name`, `contact_name`, `duration_secs`, `call_direction`, `call_status`, `device_name`.

### 3. Phone Calls — Legacy Format (Folder: `CALLS_FOLDER_ID` | Mode: `legacy`)

* **Required Prefix:** `Weave_Phone_Report`
* **2026 Format (no explicit year $\rightarrow$ defaults to 2026):**
  * `Weave_Phone_Report_April_firstweek.csv`
* **2027+ Format:**
  * `Weave_Phone_Report_2027_January_firstweek.csv`
* **Expected CSV Columns:** `Date/Time`, `Office User`, `Location`, `Patient Name`, `Patient ID`, `Duration`, `Call Type`, `Result`.

---

## 🗄️ Google Sheets Database Structure

### 1. Main HR Database (`SPREADSHEET_ID`)

Must contain the following three tabs:

* **`Data` Tab:** Employee directory, teams, static devices, and work schedules.
  * Required columns (in exact order for schedule parsing):
    1. `Team` (Column A) — e.g., `Virtual Assistants`, `PA`, `Front Desk`.
    2. `ID` (Column B) — Official employee email address.
    3. `Name` (Column C) — Full employee name.
    4. `Device Name` (Column D) — Assigned static extension (leave blank if the employee uses rotating clinic extensions).
    5. Columns E through K — Shifts from **Monday to Sunday**. Supported format: `8 AM - 5 PM (1 PM)` or `8:30 AM - 5:00 PM (12:30 PM)`, or `OFF` / blank for days off.
    6. `Weave Alias` (Any additional column with this exact header) — Comma-separated Weave username(s) for *Match by User Name* mode.
* **`Extensions` Tab:** Daily log of rotating clinic extensions.
  * Required headers: `Date` (`M/D/YYYY` or `YYYY-MM-DD`), `Employee`, `Device Name`, `Office`, `Position`.
* **`Meetings` Tab:** Recurring meetings exempt from *Inactivity Gaps* calculations.
  * Columns (read starting from row 2 regardless of header text): Column A = Day of week (`Monday`, `Tuesday`...), Column B = Start time (`9:00 AM`), Column C = End time (`9:30 AM`).

### 2. Call Logs Spreadsheet (`CALL_LOG_SHEET_ID`)

* **Required Tab:** `Phone/Weave Ev`
* **Columns Read:** Column A (`Employee Name`), Column F (`Rolling Avg`), Column G (`Last Week`), Column H (`Performance Change %`), Column L (`Log Time Efficiency`).

### 3. Prior Authorization Spreadsheets (`MAIN_SPREADSHEET_ID` & Exceptions)

* Dynamically detects headers within the first 5 rows by matching keywords: `Start Date`, `Status`, `Medication` / `Procedure`, `Insurance` / `Pharmacy Plan`, alongside `Column D` (Chart #) and `Column E` (Patient Name).

---

## ⚙️ Script Properties Configuration (`Project Settings`)

In the Google Apps Script editor (**Project Settings** $\rightarrow$ **Script Properties**), configure the following keys:

| Property | Description |
| :--- | :--- |
| `CALLS_FOLDER_ID` | Google Drive Folder ID storing call CSV exports. |
| `SMS_FOLDER_ID` | Google Drive Folder ID storing SMS CSV exports. |
| `SPREADSHEET_ID` | Main HR Google Sheet ID (`Data`, `Extensions`, `Meetings`). |
| `CALL_LOG_SHEET_ID` | Google Sheet ID containing the `Phone/Weave Ev` tab. |
| `MAIN_SPREADSHEET_ID` | Main Prior Authorization (PA) Google Sheet ID. |
| `PA_INITIALS` | JSON mapping of initials for shared PA sheets (can be initialized via `inicializarPropiedadesSeguras()`). |
| `PA_EXCEPTIONS` | JSON configuration for external PA spreadsheets and custom sheet names. |
| `REPORTS_PARENT_FOLDER_ID` | Root Google Drive Folder ID where general and VA PDF reports are saved. |
| `PA_REPORTS_PARENT_FOLDER_ID` | Root Google Drive Folder ID where PA team PDF reports are saved. |
| `GEMINI_API_KEY` | Google AI Studio API key for `gemini-2.5-flash`. |
| `CALLS_SOURCE_MODE` | `weave_v2` (default, uses `Weave_Call_History`) or `legacy` (uses `Weave_Phone_Report`). |

---

## 📁 Project File Architecture

* **`appsscript.json`**: Project manifest (`America/New_York` timezone, V8 runtime, domain-level Web App permissions).
* **`Code.gs`**: Main backend controller. Handles authentication, Drive CSV parsing and cross-referencing, *Device* vs. *Alias* identity resolution, *Inactivity Gaps* and attendance evaluation, Gemini AI integration, Drive PDF generation, and persistent caching.
* **`PAMetrics.gs`**: Dedicated module for extracting, grouping, flagging overdue cases (*Overdue > 15 days*), and aggregating Prior Authorization metrics.
* **`Index.html`**: Single-page frontend UI featuring `Flatpickr` date-range selection, `Chart.js` analytics rendering, sequential *Batch Queue* processing for team exports, and print-ready PDF styling (`@media print`).
