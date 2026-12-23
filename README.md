# Job-Finder

Job-Finder is a collection of Python scripts that searches public Greenhouse,
Ashby, and Lever job boards for matching US software engineering roles and
exports the results to formatted Excel workbooks.

The project does not require API keys or account credentials. It uses the
public posting APIs provided by the supported job boards.

## Features

- Scans multiple Greenhouse, Ashby, and Lever companies concurrently.
- Filters jobs by title keywords, excluded terms, and US location.
- Tracks previously seen jobs to identify new postings.
- Exports current and newly found roles to Excel.
- Supports optional full job descriptions and scheduled local scans.
- Handles unavailable boards, timeouts, and invalid company entries.
- Stores configuration and company registries locally in readable files.

## Project Structure

```text
greenhouse/
  greenhouse_role_job_alert_excel_windows.py
  greenhouse_companies.json
ashby/
  ashby_role_job_alert_excel.py
  ashby_companies.json
lever/
  lever_role_job_alert_excel.py
  lever_companies.json
.gitignore
README.md
requirements.txt
```

Each script reads the company registry in the same folder. Keep each Python
script paired with its matching `*_companies.json` file.

## Requirements

- Python 3.9 or newer
- `requests` for HTTP requests
- `XlsxWriter` for Excel output
- `tzdata` for reliable Windows time-zone data

No authentication keys are required.

## Installation

Clone the repository:

```bash
git clone <repository-url>
cd Job-Finder
```

Create and activate a virtual environment (recommended):

```bash
python -m venv .venv
```

Windows PowerShell:

```powershell
.\.venv\Scripts\Activate.ps1
```

macOS or Linux:

```bash
source .venv/bin/activate
```

Install dependencies:

```bash
python -m pip install -r requirements.txt
```

## Usage

Run one or more scanners from the repository root:

```bash
python greenhouse/greenhouse_role_job_alert_excel_windows.py
python ashby/ashby_role_job_alert_excel.py
python lever/lever_role_job_alert_excel.py
```

Each script performs one scan and exits by default. To run continuously, set
`ENABLE_AUTO_RUN = True` near the top of the selected script.

Close an existing output workbook before running the script again so it can be
replaced safely.

## How It Works

1. The script loads a local company registry.
2. It requests public job postings for each company board.
3. It filters postings by title, excluded keywords, and US location.
4. It compares job IDs with previously seen IDs.
5. It writes matching current and new jobs to an Excel workbook.
6. It atomically updates local tracking files after a successful scan.

A first run initializes tracking data and does not alert on all existing jobs.
Later runs identify postings whose IDs were not present during the prior scan.

## Configuration

Edit the constants near the top of a script to customize its behavior:

| Setting | Purpose |
| --- | --- |
| `KEYWORDS` | Title terms that identify relevant roles |
| `EXCLUDE_TITLE_KEYWORDS` | Terms that reject a role |
| `EXCLUDE_COMPANIES` | Board tokens to skip |
| `FILTER_BY_KEYWORDS` | Enables or disables keyword filtering |
| `ENABLE_AUTO_RUN` | Repeats scans at a configured interval |
| `RUN_INTERVAL_HOURS` | Delay between automatic scans |
| `INCLUDE_JOB_DESCRIPTIONS` | Adds descriptions to Excel output |
| `SEARCH_DESCRIPTION` | Includes descriptions in keyword matching |
| `EXPORT_TO_EXCEL` | Enables or disables workbook generation |

To add a company, add its public job-board name and token to the matching
registry:

```json
{
  "name": "Example Company",
  "token": "example-company"
}
```

The token must match the slug used by that board's public postings URL.

## Optional Remote Company Lists

A remote JSON registry can be configured with the corresponding environment
variable:

| Script | Environment variable |
| --- | --- |
| Greenhouse | `GREENHOUSE_COMPANY_LIST_URL` |
| Ashby | `ASHBY_COMPANY_LIST_URL` |
| Lever | `LEVER_COMPANY_LIST_URL` |

If the remote list is unavailable, the script falls back to its local JSON
file.

## Generated Files

Generated files are written next to each script and ignored by Git.

| Scanner | Excel output | Tracking data |
| --- | --- | --- |
| Greenhouse | `greenhouse_job_results.xlsx` | `seen_jobs.json`, `first_seen_jobs.json` |
| Ashby | `ashby_job_results.xlsx` | `ashby_seen_jobs.json`, `ashby_first_seen_jobs.json` |
| Lever | `lever_job_results.xlsx` | `lever_seen_jobs.json`, `lever_first_seen_jobs.json` |

Tracking files allow the scripts to distinguish new jobs from jobs seen during
an earlier run. Delete the relevant tracking files if you intentionally want
to reset the local scan history.

## Privacy and Security

- Do not add API keys, passwords, tokens, account data, or personal documents.
- Company registries contain public board identifiers only.
- Generated workbooks and tracking files are excluded from version control.
- Review company lists and generated output before sharing them.
- The scripts collect job-board data but do not submit applications or send
  emails.

## Troubleshooting

### The company registry is missing

Confirm that each `*_companies.json` file is in the same folder as its script.

### A company board returns 404

A company may have disabled or changed its public board. Confirm the board token
or add it to `EXCLUDE_COMPANIES`.

### Excel output cannot be written

Close the workbook if it is open and rerun the script.

### No jobs are reported

Check the keyword, exclusion, and location filters. On a first run, existing
jobs initialize tracking history and are not treated as new unless
`ALERT_ON_FIRST_RUN` is enabled.

## Contributing

Contributions that improve reliability, tests, filtering, documentation, or
support for additional job boards are welcome. Before submitting a change:

1. Create a focused branch.
2. Keep configuration and generated output separate.
3. Test both valid and unavailable company boards.
4. Do not include credentials, personal information, generated workbooks, or
   tracking files.
5. Describe the behavior changed and how it was verified.

## Disclaimer

Job-Finder depends on public APIs and board URLs that can change without
notice. It is not affiliated with Greenhouse, Ashby, or Lever. Users are
responsible for reviewing the terms and acceptable-use policies of each data
source.
