"""
Role-Based Lever Job Alert
--------------------------

Loads a predefined registry of Lever site names and searches all valid
boards for newly posted USA roles matching your keywords.

No API key is required.

Files:
    lever_role_job_alert_excel.py
    lever_companies.json

Run:
    pip install requests XlsxWriter
    python lever_role_job_alert_excel.py

Lever's public postings API: GET https://api.lever.co/v0/postings/{site}?mode=json
Lever exposes a reliable "createdAt" epoch-millisecond timestamp, used here
directly instead of relying only on first-seen tracking.

NOTE: Many Lever customers disable their public postings endpoint or use
vanity URLs, so some slugs in the registry may 404 -- that is expected and
handled the same way Greenhouse/Ashby 404s are handled (skip and report).
"""

from __future__ import annotations

import html
import json
import os
import re
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone, tzinfo
from html.parser import HTMLParser
from pathlib import Path
from typing import Any
from urllib.parse import urlparse
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

import requests


# ---------------- CONFIG ----------------

BASE_DIR = Path(__file__).resolve().parent
COMPANY_LIST_FILE = BASE_DIR / "lever_companies.json"
COMPANY_LIST_URL = os.getenv("LEVER_COMPANY_LIST_URL", "").strip()

EXCLUDE_COMPANIES: set[str] = {
    # "some-site-name",
}

KEYWORDS = [
    "software engineer",
    "software development engineer",
    "software developer",
    "backend engineer",
    "backend developer",
    "back end engineer",
    "full stack engineer",
    "full stack developer",
    "java engineer",
    "java developer",
    "platform engineer",
    "application engineer",
    "cloud engineer",
    "sde",
    "swe",
]

EXCLUDE_TITLE_KEYWORDS = [
    "manager",
    "director",
    "vice president",
    "vp ",
    "intern",
    "internship",
    "new grad",
    "university graduate",
    "machine learning",
    "data scientist",
    "site reliability",
    "security engineer",
    "sales engineer",
    "solutions engineer",
]

FILTER_BY_KEYWORDS = True
ALERT_ON_FIRST_RUN = False

# ---------------- LOCAL AUTO-RUN SETTINGS ----------------
ENABLE_AUTO_RUN = False
RUN_INTERVAL_HOURS = 72
RUN_FIRST_SCAN_IMMEDIATELY = True

INCLUDE_JOB_DESCRIPTIONS = True
SEARCH_DESCRIPTION = False

# ---------------- EXCEL EXPORT SETTINGS ----------------
EXPORT_TO_EXCEL = True
EXCEL_OUTPUT_FILE = BASE_DIR / "lever_job_results.xlsx"
SEEN_FILE = BASE_DIR / "lever_seen_jobs.json"
FIRST_SEEN_FILE = BASE_DIR / "lever_first_seen_jobs.json"

ZERO = timedelta(0)
ONE_HOUR = timedelta(hours=1)


def _first_sunday_on_or_after(value: datetime) -> datetime:
    days_to_sunday = (6 - value.weekday()) % 7
    return value + timedelta(days=days_to_sunday)


def _us_dst_range(year: int) -> tuple[datetime, datetime]:
    if year >= 2007:
        start = _first_sunday_on_or_after(datetime(year, 3, 8, 2))
        end = _first_sunday_on_or_after(datetime(year, 11, 1, 2))
        return start, end
    return datetime(year, 1, 1), datetime(year, 1, 1)


class USCentralTimeZone(tzinfo):
    standard_offset = timedelta(hours=-6)

    def tzname(self, value: datetime | None) -> str | None:
        if value is None:
            return "CST"
        return "CDT" if self.dst(value) == ONE_HOUR else "CST"

    def utcoffset(self, value: datetime | None) -> timedelta | None:
        if value is None:
            return self.standard_offset
        return self.standard_offset + self.dst(value)

    def dst(self, value: datetime | None) -> timedelta:
        if value is None:
            return ZERO
        start, end = _us_dst_range(value.year)
        start = start.replace(tzinfo=self)
        end = end.replace(tzinfo=self)
        if start + ONE_HOUR <= value < end - ONE_HOUR:
            return ONE_HOUR
        if end - ONE_HOUR <= value < end:
            return ZERO if value.fold else ONE_HOUR
        if start <= value < start + ONE_HOUR:
            return ONE_HOUR if value.fold else ZERO
        return ZERO

    def fromutc(self, value: datetime) -> datetime:
        if value.tzinfo is not self:
            raise ValueError("fromutc requires a datetime using this timezone")
        start, end = _us_dst_range(value.year)
        start = start.replace(tzinfo=self)
        end = end.replace(tzinfo=self)
        standard_time = value + self.standard_offset
        daylight_time = standard_time + ONE_HOUR
        if end <= daylight_time < end + ONE_HOUR:
            return standard_time.replace(fold=1)
        if standard_time < start or daylight_time >= end:
            return standard_time
        if start <= standard_time < end - ONE_HOUR:
            return daylight_time
        return standard_time


def load_central_timezone() -> tzinfo:
    try:
        return ZoneInfo("America/Chicago")
    except ZoneInfoNotFoundError:
        print("[WARN] Windows timezone database not found. Using CST/CDT fallback.")
        return USCentralTimeZone()


CENTRAL_TIME_ZONE = load_central_timezone()
MAX_DESCRIPTION_CHARACTERS = 32_000
REQUEST_TIMEOUT_SECONDS = 15
MAX_WORKERS = 12

LEVER_API_TEMPLATE = "https://api.lever.co/v0/postings/{site}?mode=json"


# ---------------- LOCATION DATA ----------------

US_STATE_NAMES = {
    "alabama", "alaska", "arizona", "arkansas", "california", "colorado",
    "connecticut", "delaware", "florida", "georgia", "hawaii", "idaho",
    "illinois", "indiana", "iowa", "kansas", "kentucky", "louisiana",
    "maine", "maryland", "massachusetts", "michigan", "minnesota",
    "mississippi", "missouri", "montana", "nebraska", "nevada",
    "new hampshire", "new jersey", "new mexico", "new york",
    "north carolina", "north dakota", "ohio", "oklahoma", "oregon",
    "pennsylvania", "rhode island", "south carolina", "south dakota",
    "tennessee", "texas", "utah", "vermont", "virginia", "washington",
    "west virginia", "wisconsin", "wyoming", "district of columbia",
}

US_STATE_CODES = {
    "AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "FL", "GA",
    "HI", "ID", "IL", "IN", "IA", "KS", "KY", "LA", "ME", "MD",
    "MA", "MI", "MN", "MS", "MO", "MT", "NE", "NV", "NH", "NJ",
    "NM", "NY", "NC", "ND", "OH", "OK", "OR", "PA", "RI", "SC",
    "SD", "TN", "TX", "UT", "VT", "VA", "WA", "WV", "WI", "WY",
    "DC",
}

MAJOR_US_CITY_HINTS = {
    "atlanta", "austin", "baltimore", "boston", "charlotte", "chicago",
    "dallas", "denver", "detroit", "houston", "los angeles", "mclean",
    "miami", "minneapolis", "nashville", "new york", "orlando",
    "philadelphia", "phoenix", "pittsburgh", "portland", "raleigh",
    "salt lake city", "san antonio", "san diego", "san francisco",
    "san jose", "seattle", "tampa", "washington, dc", "washington d.c.",
}

US_REMOTE_HINTS = {
    "remote - us", "remote, us", "remote us", "remote - usa",
    "remote, usa", "remote usa", "remote - united states",
    "remote, united states", "united states - remote", "us remote",
    "u.s. remote",
}


# ---------------- COMPANY REGISTRY ----------------

def normalize_company_registry(data: Any) -> list[dict[str, str]]:
    if not isinstance(data, list):
        raise ValueError("Company registry must be a JSON list.")

    normalized: list[dict[str, str]] = []
    seen_tokens: set[str] = set()

    for item in data:
        if isinstance(item, str):
            token = item.strip().lower()
            name = item.strip()
        elif isinstance(item, dict):
            token = str(item.get("token", "")).strip().lower()
            name = str(item.get("name") or token).strip()
        else:
            continue

        if not token or token in seen_tokens or token in EXCLUDE_COMPANIES:
            continue

        if not re.fullmatch(r"[a-z0-9_-]+", token):
            print(f"[WARN] Ignoring invalid Lever site name: {token!r}")
            continue

        seen_tokens.add(token)
        normalized.append({"name": name, "token": token})

    return normalized


def load_remote_company_registry(url: str) -> list[dict[str, str]]:
    parsed = urlparse(url)
    if parsed.scheme != "https":
        raise ValueError("Remote company registry URL must use HTTPS.")

    response = requests.get(
        url, timeout=REQUEST_TIMEOUT_SECONDS,
        headers={"User-Agent": "LeverRoleJobAlert/1.0"},
    )
    response.raise_for_status()
    return normalize_company_registry(response.json())


def load_local_company_registry(path: Path) -> list[dict[str, str]]:
    with path.open("r", encoding="utf-8") as file:
        return normalize_company_registry(json.load(file))


def load_company_registry() -> list[dict[str, str]]:
    if COMPANY_LIST_URL:
        try:
            companies = load_remote_company_registry(COMPANY_LIST_URL)
            if companies:
                print(f"Loaded {len(companies)} companies from remote registry.")
                return companies
        except (requests.RequestException, ValueError, json.JSONDecodeError) as error:
            print(f"[WARN] Remote company registry failed: {error}")
            print("[WARN] Falling back to the bundled company registry.")

    try:
        companies = load_local_company_registry(COMPANY_LIST_FILE)
    except FileNotFoundError as error:
        raise RuntimeError(f"Missing company registry: {COMPANY_LIST_FILE}") from error
    except (OSError, ValueError, json.JSONDecodeError) as error:
        raise RuntimeError(f"Could not read company registry: {error}") from error

    if not companies:
        raise RuntimeError("The company registry contains no usable entries.")

    print(f"Loaded {len(companies)} companies from bundled registry.")
    return companies


# ---------------- LEVER API ----------------

def fetch_jobs(company: dict[str, str]) -> dict[str, Any]:
    site = company["token"]
    url = LEVER_API_TEMPLATE.format(site=site)

    try:
        response = requests.get(
            url, timeout=REQUEST_TIMEOUT_SECONDS,
            headers={"User-Agent": "LeverRoleJobAlert/1.0"},
        )

        if response.status_code == 404:
            return {"company": company, "jobs": [], "status": "invalid_board", "error": None}

        response.raise_for_status()
        jobs = response.json()  # Lever returns a raw JSON array, not wrapped in {"jobs": [...]}

        if not isinstance(jobs, list):
            raise ValueError("Lever response did not contain a jobs list.")

        return {"company": company, "jobs": jobs, "status": "ok", "error": None}

    except (requests.RequestException, ValueError, json.JSONDecodeError) as error:
        return {"company": company, "jobs": [], "status": "error", "error": str(error)}


def fetch_all_boards(companies: list[dict[str, str]]) -> list[dict[str, Any]]:
    results: list[dict[str, Any]] = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        future_to_company = {executor.submit(fetch_jobs, c): c for c in companies}
        for future in as_completed(future_to_company):
            results.append(future.result())
    return results


# ---------------- SEEN-JOB STORAGE ----------------

def load_seen() -> dict[str, list[str]]:
    if not SEEN_FILE.exists():
        return {}
    try:
        with SEEN_FILE.open("r", encoding="utf-8") as file:
            data = json.load(file)
    except (OSError, json.JSONDecodeError) as error:
        print(f"[WARN] Could not read {SEEN_FILE.name}: {error}")
        return {}
    if not isinstance(data, dict):
        return {}
    return {
        str(token): [str(job_id) for job_id in ids]
        for token, ids in data.items() if isinstance(ids, list)
    }


def save_seen(seen: dict[str, list[str]]) -> None:
    temp_file = SEEN_FILE.with_suffix(".tmp")
    with temp_file.open("w", encoding="utf-8") as file:
        json.dump(seen, file, indent=2, sort_keys=True)
    os.replace(temp_file, SEEN_FILE)


def load_first_seen() -> dict[str, str]:
    if not FIRST_SEEN_FILE.exists():
        return {}
    try:
        with FIRST_SEEN_FILE.open("r", encoding="utf-8") as file:
            data = json.load(file)
    except (OSError, json.JSONDecodeError) as error:
        print(f"[WARN] Could not read {FIRST_SEEN_FILE.name}: {error}")
        return {}
    if not isinstance(data, dict):
        return {}
    return {str(k): str(v) for k, v in data.items() if isinstance(v, str)}


def save_first_seen(first_seen: dict[str, str]) -> None:
    temp_file = FIRST_SEEN_FILE.with_suffix(".tmp")
    with temp_file.open("w", encoding="utf-8") as file:
        json.dump(first_seen, file, indent=2, sort_keys=True)
    os.replace(temp_file, FIRST_SEEN_FILE)


# ---------------- FILTERING ----------------

def normalize_text(value: str) -> str:
    value = html.unescape(value)
    value = re.sub(r"<[^>]+>", " ", value)
    value = value.lower()
    value = re.sub(r"[-_/|]+", " ", value)
    return " ".join(value.split())


def matches_role(job: dict[str, Any]) -> bool:
    title = normalize_text(str(job.get("text", "")))  # Lever calls the title "text"

    if any(keyword in title for keyword in EXCLUDE_TITLE_KEYWORDS):
        return False

    if not FILTER_BY_KEYWORDS:
        return True

    searchable_text = title
    if SEARCH_DESCRIPTION:
        searchable_text += " " + normalize_text(str(job.get("descriptionPlain", "")))

    for keyword in KEYWORDS:
        normalized_keyword = normalize_text(keyword)
        if normalized_keyword in {"sde", "swe"}:
            if re.search(rf"\b{re.escape(normalized_keyword)}\b", searchable_text):
                return True
        elif normalized_keyword in searchable_text:
            return True

    return False


def is_usa_location(location_name: str, commitment: str) -> bool:
    normalized = normalize_text(location_name)
    combined = normalized + " " + normalize_text(commitment)

    if not normalized:
        return False

    if any(hint in combined for hint in US_REMOTE_HINTS):
        return True
    if any(phrase in combined for phrase in ("united states", "usa", "u.s.")):
        return True
    if any(state in combined for state in US_STATE_NAMES):
        return True
    if any(city in combined for city in MAJOR_US_CITY_HINTS):
        return True

    upper_location = location_name.upper()
    for state_code in US_STATE_CODES:
        patterns = (
            rf",\s*{state_code}\b",
            rf"\bUS[-\s]{state_code}\b",
            rf"\({state_code}\)",
        )
        if any(re.search(pattern, upper_location) for pattern in patterns):
            return True

    return False


def parse_epoch_millis(value: Any) -> datetime | None:
    if value is None:
        return None
    try:
        millis = float(value)
    except (TypeError, ValueError):
        return None
    try:
        return datetime.fromtimestamp(millis / 1000.0, tz=timezone.utc)
    except (OverflowError, OSError, ValueError):
        return None


def parse_iso_datetime(value: str) -> datetime | None:
    if not value:
        return None
    normalized = value.strip().replace("Z", "+00:00")
    try:
        parsed = datetime.fromisoformat(normalized)
    except ValueError:
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc)


# ---------------- EXCEL HELPERS ----------------

class JobDescriptionTextExtractor(HTMLParser):
    BLOCK_TAGS = {
        "p", "div", "section", "article", "h1", "h2", "h3", "h4",
        "h5", "h6", "ul", "ol", "table", "tr",
    }

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.parts: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        del attrs
        if tag == "br":
            self.parts.append("\n")
        elif tag == "li":
            self.parts.append("\n• ")
        elif tag in self.BLOCK_TAGS:
            self.parts.append("\n")

    def handle_endtag(self, tag: str) -> None:
        if tag in self.BLOCK_TAGS or tag == "li":
            self.parts.append("\n")

    def handle_data(self, data: str) -> None:
        if data:
            self.parts.append(data)

    def get_text(self) -> str:
        text = html.unescape("".join(self.parts))
        text = text.replace("\r\n", "\n").replace("\r", "\n")
        text = re.sub(r"[ \t]+", " ", text)
        text = re.sub(r" *\n *", "\n", text)
        text = re.sub(r"\n{3,}", "\n\n", text)
        return text.strip()


def description_to_text(value: Any) -> str:
    if not value:
        return ""
    parser = JobDescriptionTextExtractor()
    try:
        parser.feed(str(value))
        parser.close()
        text = parser.get_text()
    except Exception:
        text = normalize_text(str(value))
    if len(text) > MAX_DESCRIPTION_CHARACTERS:
        return text[:MAX_DESCRIPTION_CHARACTERS] + "\n\n[Description truncated]"
    return text


def format_central_datetime_iso(value: Any) -> str:
    """For fields stored as ISO strings (e.g. first_seen)."""
    if value is None:
        return ""
    parsed = value if isinstance(value, datetime) else parse_iso_datetime(str(value))
    if parsed is None:
        return ""
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(CENTRAL_TIME_ZONE).strftime("%Y-%m-%d %I:%M:%S %p %Z")


def format_central_datetime_epoch(value: Any) -> str:
    """For fields stored as epoch milliseconds (e.g. Lever's createdAt)."""
    if value is None:
        return ""
    parsed = value if isinstance(value, datetime) else parse_epoch_millis(value)
    if parsed is None:
        return ""
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(CENTRAL_TIME_ZONE).strftime("%Y-%m-%d %I:%M:%S %p %Z")


def format_salary_range(salary_range: dict[str, Any] | None) -> str:
    if not salary_range:
        return ""
    currency = salary_range.get("currency", "")
    min_val = salary_range.get("min")
    max_val = salary_range.get("max")
    if min_val is None and max_val is None:
        return ""
    if min_val is not None and max_val is not None:
        return f"{currency} {min_val:,.0f} - {max_val:,.0f}".strip()
    return f"{currency} {(min_val or max_val):,.0f}".strip()


def build_excel_job_row(
    job: dict[str, Any],
    company: dict[str, str],
    first_seen_utc: str,
    is_new: bool,
) -> dict[str, str]:
    categories = job.get("categories") or {}

    return {
        "status": "NEW" if is_new else "Existing",
        "company": company["name"],
        "title": str(job.get("text", "")).strip(),
        "location": str(categories.get("location", "")).strip(),
        "commitment": str(categories.get("commitment", "")).strip(),
        "team": str(categories.get("team", "")).strip(),
        "department": str(categories.get("department", "")).strip(),
        "salary": format_salary_range(job.get("salaryRange")),
        "job_id": str(job.get("id", "")).strip(),
        "board_site": company["token"],
        "first_seen_central": format_central_datetime_iso(first_seen_utc),
        "lever_created_central": format_central_datetime_epoch(job.get("createdAt")),
        "lever_created_raw": str(job.get("createdAt", "")).strip(),
        "url": str(job.get("hostedUrl", "")).strip(),
        "apply_url": str(job.get("applyUrl", "")).strip(),
        "description": description_to_text(
            job.get("descriptionPlain") or job.get("description", "")
        ),
    }


def export_jobs_to_excel(
    all_jobs: list[dict[str, str]],
    new_jobs: list[dict[str, str]],
    scan_summary: dict[str, Any],
) -> None:
    if not EXPORT_TO_EXCEL:
        return

    try:
        import xlsxwriter
    except ImportError as error:
        raise RuntimeError(
            "Excel export requires XlsxWriter. Install it with: pip install XlsxWriter"
        ) from error

    workbook = xlsxwriter.Workbook(str(EXCEL_OUTPUT_FILE))
    workbook.set_properties({
        "title": "Lever Job Alert Results",
        "subject": "Role-filtered Lever job scan",
        "author": "Lever Job Alert Script",
    })

    title_format = workbook.add_format({
        "bold": True, "font_size": 16, "font_color": "#FFFFFF",
        "bg_color": "#17365D", "align": "left", "valign": "vcenter",
    })
    subtitle_format = workbook.add_format({
        "font_color": "#404040", "italic": True, "text_wrap": True, "valign": "top",
    })
    header_format = workbook.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": "#2F75B5",
        "border": 1, "align": "center", "valign": "vcenter", "text_wrap": True,
    })
    body_format = workbook.add_format({
        "border": 1, "border_color": "#D9E2F3", "valign": "top",
    })
    wrap_format = workbook.add_format({
        "border": 1, "border_color": "#D9E2F3", "valign": "top", "text_wrap": True,
    })
    link_format = workbook.add_format({
        "font_color": "#0563C1", "underline": True, "border": 1,
        "border_color": "#D9E2F3", "valign": "top", "text_wrap": True,
    })
    new_format = workbook.add_format({
        "bold": True, "font_color": "#006100", "bg_color": "#C6EFCE",
        "border": 1, "border_color": "#A9D18E", "align": "center", "valign": "top",
    })
    existing_format = workbook.add_format({
        "font_color": "#595959", "bg_color": "#F2F2F2", "border": 1,
        "border_color": "#D9E2F3", "align": "center", "valign": "top",
    })
    label_format = workbook.add_format({
        "bold": True, "font_color": "#FFFFFF", "bg_color": "#4472C4", "border": 1,
    })
    value_format = workbook.add_format({
        "border": 1, "border_color": "#D9E2F3", "text_wrap": True,
    })

    columns = [
        ("Status", "status", 11),
        ("Company", "company", 22),
        ("Job Title", "title", 42),
        ("Location", "location", 28),
        ("Commitment", "commitment", 18),
        ("Team", "team", 20),
        ("Department", "department", 22),
        ("Salary", "salary", 24),
        ("Job ID", "job_id", 26),
        ("Board Site", "board_site", 18),
        ("First Seen (Central)", "first_seen_central", 25),
        ("Lever Created (Central)", "lever_created_central", 25),
        ("Lever Created (Raw)", "lever_created_raw", 20),
        ("Job Link", "url", 48),
        ("Apply Link", "apply_url", 48),
        ("Job Description", "description", 80),
    ]

    def add_jobs_sheet(sheet_name: str, jobs: list[dict[str, str]]) -> None:
        worksheet = workbook.add_worksheet(sheet_name)
        last_column = len(columns) - 1

        worksheet.merge_range(0, 0, 0, last_column, sheet_name, title_format)
        worksheet.set_row(0, 26)
        worksheet.merge_range(
            1, 0, 1, last_column,
            "Lever Created reflects Lever's own createdAt timestamp. "
            "First Seen records when this monitor first detected the job.",
            subtitle_format,
        )
        worksheet.set_row(1, 30)

        header_row = 3
        for column_index, (header, _, width) in enumerate(columns):
            worksheet.write(header_row, column_index, header, header_format)
            worksheet.set_column(column_index, column_index, width)

        for row_index, job in enumerate(jobs, start=header_row + 1):
            for column_index, (_, key, _) in enumerate(columns):
                value = job.get(key, "")
                if key == "status":
                    cell_format = new_format if value == "NEW" else existing_format
                    worksheet.write(row_index, column_index, value, cell_format)
                elif key in {"url", "apply_url"} and value:
                    worksheet.write_url(row_index, column_index, value, link_format, string=value)
                elif key in {"title", "location", "team", "department", "salary", "description"}:
                    worksheet.write(row_index, column_index, value, wrap_format)
                else:
                    worksheet.write(row_index, column_index, value, body_format)
            worksheet.set_row(row_index, 60)

        worksheet.freeze_panes(header_row + 1, 0)
        worksheet.autofilter(header_row, 0, max(header_row, header_row + len(jobs)), last_column)
        worksheet.hide_gridlines(2)
        worksheet.set_landscape()
        worksheet.fit_to_pages(1, 0)
        worksheet.repeat_rows(header_row, header_row)

        if jobs:
            worksheet.conditional_format(
                header_row + 1, 0, header_row + len(jobs), last_column,
                {
                    "type": "formula",
                    "criteria": f'=$A{header_row + 2}="NEW"',
                    "format": workbook.add_format({"bg_color": "#E2F0D9"}),
                },
            )
        else:
            worksheet.merge_range(
                header_row + 1, 0, header_row + 2, last_column,
                "No jobs matched this sheet during the latest scan.",
                subtitle_format,
            )

    add_jobs_sheet("All Matching Jobs", all_jobs)
    add_jobs_sheet("New This Scan", new_jobs)

    summary = workbook.add_worksheet("Scan Summary")
    summary.set_column("A:A", 32)
    summary.set_column("B:B", 75)
    summary.merge_range("A1:B1", "Lever Job Scan Summary", title_format)
    summary.set_row(0, 26)

    summary_rows = [
        ("Scan completed (Central)", scan_summary.get("scan_completed_central", "")),
        ("Companies configured", scan_summary.get("companies_configured", 0)),
        ("Valid Lever boards", scan_summary.get("valid_boards", 0)),
        ("Invalid/stale board slugs", scan_summary.get("invalid_boards", 0)),
        ("Temporarily failed boards", scan_summary.get("failed_boards", 0)),
        ("All current matching jobs", len(all_jobs)),
        ("New jobs alerted this scan", len(new_jobs)),
        ("Auto-run enabled", str(ENABLE_AUTO_RUN)),
        ("Run interval hours", RUN_INTERVAL_HOURS),
        ("Excel output", str(EXCEL_OUTPUT_FILE)),
    ]

    for row_index, (label, value) in enumerate(summary_rows, start=2):
        summary.write(row_index, 0, label, label_format)
        summary.write(row_index, 1, value, value_format)

    summary.freeze_panes(2, 0)
    summary.hide_gridlines(2)

    workbook.close()
    print(f"Excel report written to: {EXCEL_OUTPUT_FILE}")


# ---------------- RESULT PROCESSING ----------------

def process_board(
    result: dict[str, Any],
    seen: dict[str, list[str]],
    first_seen: dict[str, str],
    scan_time_utc: datetime,
) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    company = result["company"]
    token = company["token"]
    jobs = result["jobs"]

    first_successful_scan = token not in seen
    suppress_alerts = first_successful_scan and not ALERT_ON_FIRST_RUN
    previously_seen = set(seen.get(token, []))

    all_matching: list[dict[str, str]] = []
    new_matching: list[dict[str, str]] = []

    for job in jobs:
        job_id = str(job.get("id", "")).strip()
        if not job_id:
            continue

        categories = job.get("categories") or {}
        location_name = str(categories.get("location", "")).strip()
        commitment = str(categories.get("commitment", "")).strip()

        if not matches_role(job):
            continue
        if not is_usa_location(location_name, commitment):
            continue

        job_key = f"{token}:{job_id}"
        if job_key not in first_seen:
            first_seen[job_key] = scan_time_utc.isoformat()

        is_unseen_id = job_id not in previously_seen
        should_alert = is_unseen_id and not suppress_alerts

        excel_row = build_excel_job_row(
            job=job, company=company,
            first_seen_utc=first_seen[job_key], is_new=should_alert,
        )
        all_matching.append(excel_row)
        if should_alert:
            new_matching.append(excel_row)

    seen[token] = [str(job.get("id")) for job in jobs if job.get("id") is not None]

    return all_matching, new_matching


def run_scan() -> None:
    scan_time_utc = datetime.now(timezone.utc)

    try:
        companies = load_company_registry()
    except RuntimeError as error:
        print(f"[ERROR] {error}")
        return

    seen = load_seen()
    first_seen = load_first_seen()
    board_results = fetch_all_boards(companies)

    valid_boards = 0
    invalid_boards = 0
    failed_boards: list[dict[str, Any]] = []
    all_matches: list[dict[str, str]] = []
    new_matches: list[dict[str, str]] = []

    for result in board_results:
        if result["status"] == "ok":
            valid_boards += 1
            board_all, board_new = process_board(
                result=result, seen=seen, first_seen=first_seen, scan_time_utc=scan_time_utc,
            )
            all_matches.extend(board_all)
            new_matches.extend(board_new)
        elif result["status"] == "invalid_board":
            invalid_boards += 1
        else:
            failed_boards.append(result)

    try:
        save_seen(seen)
        save_first_seen(first_seen)
    except OSError as error:
        print(f"[WARN] Could not save job state: {error}")

    sort_key = lambda job: (
        parse_epoch_millis(job["lever_created_raw"]) or datetime.min.replace(tzinfo=timezone.utc)
    )
    all_matches.sort(key=sort_key, reverse=True)
    new_matches.sort(key=sort_key, reverse=True)

    scan_summary = {
        "scan_completed_central": format_central_datetime_iso(datetime.now(timezone.utc)),
        "companies_configured": len(companies),
        "valid_boards": valid_boards,
        "invalid_boards": invalid_boards,
        "failed_boards": len(failed_boards),
    }

    try:
        export_jobs_to_excel(all_matches, new_matches, scan_summary)
    except (OSError, RuntimeError) as error:
        print(f"[WARN] Excel export failed: {error}")

    print(
        f"\nScanned {valid_boards} valid Lever boards from {len(companies)} predefined companies."
    )
    if invalid_boards:
        print(f"Skipped {invalid_boards} stale, private, or non-Lever board slugs.")
    if failed_boards:
        print(f"{len(failed_boards)} board request(s) failed temporarily.")
        for result in failed_boards[:5]:
            company = result["company"]
            print(f"  - {company['name']} ({company['token']}): {result['error']}")

    print(f"Current matching jobs exported: {len(all_matches)}")

    if not new_matches:
        print("No newly discovered matching USA job IDs were found.")
        return

    print(f"\n🔔 {len(new_matches)} new matching Lever job(s) found:\n")
    current_company = None
    for match in new_matches:
        if match["company"] != current_company:
            current_company = match["company"]
            print(f"=== {current_company} ===")
        print(f"- {match['title']}")
        print(f"  Location: {match['location']}")
        print(f"  Created: {match['lever_created_central']}")
        print(f"  Apply: {match['apply_url'] or match['url']}")
        print()


def format_local_time(timestamp: datetime) -> str:
    return timestamp.astimezone().strftime("%Y-%m-%d %I:%M:%S %p %Z")


def validate_interval() -> float:
    try:
        interval_hours = float(RUN_INTERVAL_HOURS)
    except (TypeError, ValueError) as error:
        raise RuntimeError("RUN_INTERVAL_HOURS must be a positive number.") from error
    if interval_hours <= 0:
        raise RuntimeError("RUN_INTERVAL_HOURS must be greater than zero.")
    return interval_hours * 60 * 60


def main() -> None:
    if not ENABLE_AUTO_RUN:
        print(f"Starting one-time scan at {format_local_time(datetime.now().astimezone())}")
        run_scan()
        return

    try:
        interval_seconds = validate_interval()
    except RuntimeError as error:
        print(f"[ERROR] {error}")
        return

    interval_hours = interval_seconds / 3600
    print(f"Continuous mode enabled. The script will scan every {interval_hours:g} hour(s).")
    print("Keep this terminal open. Press Ctrl+C to stop.")

    if not RUN_FIRST_SCAN_IMMEDIATELY:
        first_run_at = datetime.now().astimezone() + timedelta(seconds=interval_seconds)
        print(f"First scan scheduled for {format_local_time(first_run_at)}.")
        time.sleep(interval_seconds)

    while True:
        scan_started = datetime.now().astimezone()
        print("\n" + "=" * 72 + f"\nScan started: {format_local_time(scan_started)}\n" + "=" * 72)
        try:
            run_scan()
        except Exception as error:
            print(f"[ERROR] Scan failed unexpectedly: {error}")
        scan_finished = datetime.now().astimezone()
        next_run_at = scan_finished + timedelta(seconds=interval_seconds)
        print(f"\nScan finished: {format_local_time(scan_finished)}")
        print(f"Next scan:     {format_local_time(next_run_at)}")
        time.sleep(interval_seconds)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nJob alert stopped by user.")
