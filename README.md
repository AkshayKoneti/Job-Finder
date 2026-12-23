# Job-Finder

Python scripts that search Greenhouse, Ashby, and Lever job boards for new US
software engineering roles and export the results to Excel.

No API keys are required. Each script reads a list of companies, calls the
board's public postings API, filters jobs by title keywords and US location,
and writes a formatted Excel workbook.

## Project layout

```
greenhouse/
  greenhouse_role_job_alert_excel_windows.py
  greenhouse_companies.json
ashby/
  ashby_role_job_alert_excel.py
  ashby_companies.json
lever/
  lever_role_job_alert_excel.py
  lever_companies.json
requirements.txt
```

Each script loads the `*_companies.json` file that sits in the same folder, so
keep the two together.

## Setup

Requires Python 3.9 or newer.

```
pip install -r requirements.txt
```

## Run

```
python greenhouse/greenhouse_role_job_alert_excel_windows.py
python ashby/ashby_role_job_alert_excel.py
python lever/lever_role_job_alert_excel.py
```

## Output

Each script writes its files next to itself. They are regenerated on every run
and are excluded from Git.

| Script     | Excel results                 | Tracking files                                       |
| ---------- | ----------------------------- | ---------------------------------------------------- |
| Greenhouse | `greenhouse_job_results.xlsx` | `seen_jobs.json`, `first_seen_jobs.json`             |
| Ashby      | `ashby_job_results.xlsx`      | `ashby_seen_jobs.json`, `ashby_first_seen_jobs.json` |
| Lever      | `lever_job_results.xlsx`      | `lever_seen_jobs.json`, `lever_first_seen_jobs.json` |

The first run of a board only records the jobs that already exist. Later runs
mark jobs as new when their ID was not seen before. Close the Excel file before
running a script again, otherwise the workbook cannot be overwritten.

## Configuration

Settings are constants near the top of each script:

- `KEYWORDS` and `EXCLUDE_TITLE_KEYWORDS`: title filters.
- `EXCLUDE_COMPANIES`: board tokens to skip.
- `ENABLE_AUTO_RUN` and `RUN_INTERVAL_HOURS`: repeat the scan on a timer.
- `INCLUDE_JOB_DESCRIPTIONS`: include full descriptions in the workbook.

To add a company, add an entry with its `name` and board `token` to the
matching `*_companies.json` file.

A company list can also be loaded from a URL by setting
`GREENHOUSE_COMPANY_LIST_URL`, `ASHBY_COMPANY_LIST_URL`, or
`LEVER_COMPANY_LIST_URL`. The local JSON file is used if the URL fails.
