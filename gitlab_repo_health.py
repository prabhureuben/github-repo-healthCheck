"""GitLab Repo Health - a single tool that produces one consolidated report.

This consolidates what used to be two separate scripts (a group-repository
lister and a branch-drift reporter) into one program that makes a single pass
over a GitLab group and writes ONE workbook: ``repo_health_report.xlsx``.

The workbook has these tabs:
    * Overview          - run metadata and headline counts.
    * Branch Drift      - feature branches the default branch is behind on,
                          after the recency + author filters below.
    * By Repo           - per-repository drift summary.
    * By Person         - per-person drift summary.

Branch-drift scope and filters:
    * Only projects whose name starts with "pb_" (case-insensitive) are analyzed
      for drift. (The Overview still reports the total repository count.)
    * For each analyzed project the default branch is compared against every
      other branch; a feature branch is reported only when it has commits NOT
      present in the default branch (i.e. default is behind it).
    * RECENCY FILTER: the branch's latest commit must be within the recency
      window (default ~6 months; override with RECENCY_DAYS).
    * AUTHOR FILTER: the latest commit author must match the configured team
      allowlist; a configured exclude list overrides the allowlist.

Dependencies: Python standard library only. The .xlsx is built directly with
zipfile + XML, so no third-party packages are required.

Configuration (environment, .env file, or interactive prompt):
    GITLAB_TOKEN  - Personal access token with the read_api scope.
    GITLAB_GROUP  - Group full path or display name.
    GITLAB_URL    - Base URL of the GitLab instance. Defaults to https://gitlab.com.
    RECENCY_DAYS  - Optional recency window in days (default 182).

Email delivery (all via environment, e.g. GitLab CI/CD variables). After the
report is generated it is emailed using these settings:
    SMTP_HOST     - SMTP relay hostname (required).
    SMTP_PORT     - SMTP port. Defaults to 25.
    SMTP_USER     - SMTP username, if the relay requires authentication.
    SMTP_PASSWORD - SMTP password, if the relay requires authentication.
    SMTP_USE_TLS  - "true" forces STARTTLS, "auto" uses it when the relay
                    advertises it, anything else stays plaintext. Default false.
    SMTP_EHLO_HOSTNAME - Optional EHLO/HELO hostname. Defaults to the domain of
                    EMAIL_FROM. Some relays drop connections that EHLO with a
                    blank/container hostname.
    SMTP_DEBUG    - "true" to log the full SMTP conversation (diagnostics).
    EMAIL_FROM    - From address (required). For this relay it must be an
                    approved sender that passes DMARC, e.g.
                    noreply@example.com.
    EMAIL_TO      - Comma/semicolon-separated recipient list (required).
    EMAIL_CC      - Optional comma/semicolon-separated Cc list.
    EMAIL_SUBJECT - Optional subject override.
"""

from __future__ import annotations

import getpass
import json
import logging
import os
import smtplib
import socket
import ssl
import sys
import zipfile
from datetime import datetime, timedelta, timezone
from email.message import EmailMessage
from email.utils import formatdate, make_msgid
from urllib.error import HTTPError, URLError
from urllib.parse import quote, urlencode
from urllib.request import Request, urlopen
from xml.sax.saxutils import escape

# --------------------------------------------------------------------------- #
# Configuration constants
# --------------------------------------------------------------------------- #

DEFAULT_GITLAB_URL = "https://gitlab.com"
PER_PAGE = 100
REQUEST_TIMEOUT = 30  # seconds
REPO_PREFIX = "pb_"  # matched case-insensitively
DEFAULT_RECENCY_DAYS = 182  # ~6 months
REPORT_FILE = "repo_health_report.xlsx"
DEFAULT_SMTP_PORT = 25
DEFAULT_EMAIL_SUBJECT = "GitLab Repo Health Report"

# Author aliases to INCLUDE. Each entry maps a label to its matching fragments
# and a human-friendly "Firstname Lastname" display name. Matching is
# case-insensitive substring matching against both author_name and author_email.
AUTHOR_ALLOWLIST = {
    # Example entries - replace with your own team members.
    "Doe, Jane": {
        "display": "Jane Doe",
        "aliases": ["jane doe", "jane.doe"],
    },
    "Smith, John": {
        "display": "John Smith",
        "aliases": ["john smith", "john.smith"],
    },
    "Lee, Alex": {
        "display": "Alex Lee",
        "aliases": ["alex lee", "alex.lee"],
    },
}

# Fragments to EXCLUDE even if they would otherwise match (takes precedence).
AUTHOR_EXCLUDE = ["bot"]

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-7s  %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("gitlab_repo_health")


# --------------------------------------------------------------------------- #
# Environment / configuration loading
# --------------------------------------------------------------------------- #

def load_dotenv(path: str = ".env") -> None:
    """Load KEY=VALUE pairs from a .env file into os.environ if not already set."""
    if not os.path.isfile(path):
        return
    try:
        with open(path, "r", encoding="utf-8") as env_file:
            for raw_line in env_file:
                line = raw_line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, _, value = line.partition("=")
                os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))
    except OSError as exc:
        logger.warning("Could not read %s: %s", path, exc)


# --------------------------------------------------------------------------- #
# GitLab API client
# --------------------------------------------------------------------------- #

class GitLabClient:
    """Thin GitLab REST client using only the standard library."""

    def __init__(self, base_url: str, token: str) -> None:
        self.base_url = base_url.rstrip("/")
        self.token = token

    def _headers(self) -> dict:
        return {"PRIVATE-TOKEN": self.token}

    def get(self, path: str, params: dict | None = None):
        """GET a single resource and return parsed JSON."""
        url = f"{self.base_url}/api/v4/{path.lstrip('/')}"
        if params:
            url = f"{url}?{urlencode(params)}"
        request = Request(url, headers=self._headers())
        try:
            with urlopen(request, timeout=REQUEST_TIMEOUT) as response:
                return json.loads(response.read().decode("utf-8"))
        except HTTPError as exc:
            if exc.code == 401:
                raise SystemExit("Authentication failed: check your GitLab token.")
            if exc.code == 403:
                raise SystemExit("Access forbidden: token lacks the required scope.")
            if exc.code == 404:
                raise SystemExit(f"Resource not found: {url}")
            raise SystemExit(f"HTTP error {exc.code} calling GitLab: {exc.reason}")
        except URLError as exc:
            raise SystemExit(f"Network error contacting GitLab: {exc.reason}")
        except json.JSONDecodeError as exc:
            raise SystemExit(f"Unexpected (non-JSON) response from GitLab: {exc}")

    def paginate(self, path: str, params: dict) -> list:
        """Collect every page of a list endpoint, following Link headers."""
        items: list = []
        url = f"{self.base_url}/api/v4/{path.lstrip('/')}?{urlencode(params)}"
        page = 0
        while url:
            page += 1
            request = Request(url, headers=self._headers())
            try:
                with urlopen(request, timeout=REQUEST_TIMEOUT) as response:
                    items.extend(json.loads(response.read().decode("utf-8")))
                    link_value = next(
                        (v for k, v in response.headers.items() if k.lower() == "link"),
                        "",
                    )
                    url = _parse_next_link(link_value)
            except HTTPError as exc:
                if exc.code in (401, 403):
                    raise SystemExit("Authentication failed/forbidden: check token & scope.")
                raise SystemExit(f"HTTP error {exc.code} while paginating: {exc.reason}")
            except URLError as exc:
                raise SystemExit(f"Network error contacting GitLab: {exc.reason}")
        return items

    # -- Domain helpers ----------------------------------------------------- #

    def resolve_group(self, group: str) -> str:
        """Return a usable group identifier (URL-encoded path or numeric id)."""
        encoded = quote(group, safe="")
        try:
            request = Request(
                f"{self.base_url}/api/v4/groups/{encoded}", headers=self._headers()
            )
            with urlopen(request, timeout=REQUEST_TIMEOUT) as response:
                if response.status == 200:
                    logger.info("Group resolved directly as '%s'.", group)
                    return encoded
        except HTTPError as exc:
            if exc.code in (401, 403):
                raise SystemExit("Authentication failed: check your GitLab token.")
            logger.debug("Direct group lookup failed (%s); searching by name.", exc.code)
        except URLError as exc:
            raise SystemExit(f"Network error contacting GitLab: {exc.reason}")

        results = self.get("groups", {"search": group, "per_page": PER_PAGE})
        if not results:
            raise SystemExit(f"No GitLab group found matching '{group}'.")
        for item in results:
            candidates = (item.get("name", "").lower(), item.get("full_path", "").lower())
            if group.lower() in candidates:
                logger.info("Matched group '%s' (id %s).", item.get("full_path"), item.get("id"))
                return str(item["id"])
        first = results[0]
        logger.warning("No exact match; using '%s' (id %s).", first.get("full_path"), first.get("id"))
        return str(first["id"])

    def get_group_projects(self, group_id: str) -> list[dict]:
        """Return every project in the group, including subgroups, sorted by name."""
        projects = self.paginate(
            f"groups/{group_id}/projects",
            {
                "per_page": PER_PAGE,
                "include_subgroups": "true",
                "order_by": "name",
                "sort": "asc",
            },
        )
        logger.info("Fetched %d project(s) from the group.", len(projects))
        return projects

    def get_branches(self, project_id: int) -> list[dict]:
        """Return all branches for a project."""
        return self.paginate(
            f"projects/{project_id}/repository/branches", {"per_page": PER_PAGE}
        )

    def compare(self, project_id: int, from_ref: str, to_ref: str) -> list[dict]:
        """Return commits present on to_ref but not on from_ref (straight compare)."""
        data = self.get(
            f"projects/{project_id}/repository/compare",
            {"from": from_ref, "to": to_ref, "straight": "true"},
        )
        return data.get("commits", []) if isinstance(data, dict) else []


def _parse_next_link(link_header: str) -> str | None:
    """Return the 'next' page URL from a Link header, if present."""
    if not link_header:
        return None
    for part in link_header.split(","):
        section = part.split(";")
        if len(section) < 2:
            continue
        url_part = section[0].strip().strip("<>").strip()
        rel_tokens = " ".join(s.strip() for s in section[1:])
        if 'rel="next"' in rel_tokens or "rel=next" in rel_tokens:
            return url_part
    return None


# --------------------------------------------------------------------------- #
# Filtering helpers
# --------------------------------------------------------------------------- #

def match_author(name: str, email: str) -> tuple[str, str] | None:
    """Return (label, display_name) if the author matches, else None.

    Exclusions take precedence over inclusions.
    """
    haystack = f"{name} {email}".lower()
    for fragment in AUTHOR_EXCLUDE:
        if fragment in haystack:
            return None
    for label, info in AUTHOR_ALLOWLIST.items():
        if any(fragment in haystack for fragment in info["aliases"]):
            return label, info["display"]
    return None


def _format_date(dt: datetime | None) -> str:
    """Format a datetime as DD-Mon-YY (e.g. 30-Sep-26)."""
    if dt is None:
        return ""
    return dt.strftime("%d-%b-%y")


def _parse_iso(dt_str: str) -> datetime | None:
    """Parse a GitLab ISO-8601 timestamp into an aware datetime."""
    if not dt_str:
        return None
    try:
        return datetime.fromisoformat(dt_str)
    except ValueError:
        try:
            return datetime.strptime(dt_str[:19], "%Y-%m-%dT%H:%M:%S").replace(
                tzinfo=timezone.utc
            )
        except ValueError:
            return None


# --------------------------------------------------------------------------- #
# Branch-drift analysis
# --------------------------------------------------------------------------- #

def project_label(project: dict, duplicate_names: set[str]) -> str:
    """Return a display label for a project that is unique within the group.

    Repository names are not unique across subgroups (e.g. two projects both
    called ``PB_Payments_TestSuite``). When a name is shared, the parent
    folder is appended so the two can be told apart: ``Name (parent)``.
    """
    name = project.get("name", "")
    if name.lower() not in duplicate_names:
        return name
    segments = project.get("path_with_namespace", "").split("/")
    parent = segments[-2] if len(segments) >= 2 else ""
    return f"{name} ({parent})" if parent else name


def find_duplicate_names(projects: list[dict]) -> set[str]:
    """Return the lower-cased project names that occur more than once."""
    seen: set[str] = set()
    duplicates: set[str] = set()
    for project in projects:
        key = project.get("name", "").lower()
        if key in seen:
            duplicates.add(key)
        seen.add(key)
    return duplicates


def analyze_project(
    client: GitLabClient,
    project: dict,
    cutoff: datetime,
    now: datetime,
    duplicate_names: set[str] | None = None,
) -> list[dict]:
    """Return 'behind' findings for a project after recency + author filters."""
    name = project.get("name", "")
    display_label = project_label(project, duplicate_names or set())
    project_id = project.get("id")
    default_branch = project.get("default_branch")

    if not default_branch:
        logger.warning("Skipping '%s': no default branch (empty repo?).", name)
        return []

    branches = client.get_branches(project_id)

    default_entry = next((b for b in branches if b.get("name") == default_branch), None)
    default_commit_dt = (
        _parse_iso(default_entry.get("commit", {}).get("committed_date", ""))
        if default_entry
        else None
    )
    default_commit_display = _format_date(default_commit_dt)
    # Whole CALENDAR days (UTC). Subtracting datetimes instead counts 24-hour
    # periods, so the number flips depending on the time of day the report runs.
    days_since_default = (
        (now.astimezone(timezone.utc).date() - default_commit_dt.astimezone(timezone.utc).date()).days
        if default_commit_dt
        else ""
    )

    default_sha = default_entry.get("commit", {}).get("id") if default_entry else None
    feature_branches = [b for b in branches if b.get("name") != default_branch]

    findings: list[dict] = []
    skipped_stale = 0
    # Set LOG_SKIPPED_BRANCHES=true to list every skipped branch by name, which
    # shows exactly which branches the recency window left out of the report.
    log_skipped = _env_flag("LOG_SKIPPED_BRANCHES", default=False)
    for branch in feature_branches:
        branch_name = branch.get("name")
        tip = branch.get("commit", {})

        # The branch tip is the newest commit that could be "ahead" of the
        # default branch, so the recency filter below can be applied to it
        # BEFORE paying for a compare call. Branches whose tip is older than
        # the cutoff can never qualify; same for a tip identical to the
        # default branch's. Skipping them is what keeps repos with hundreds of
        # branches fast. (If the tip date is unknown we fall through to the
        # normal compare path, so nothing is dropped by mistake.)
        tip_dt = _parse_iso(tip.get("committed_date", ""))
        if tip_dt is not None and tip_dt < cutoff:
            skipped_stale += 1
            if log_skipped:
                logger.info(
                    "    skipped stale branch '%s' (last commit %s)",
                    branch_name,
                    _format_date(tip_dt),
                )
            continue
        if default_sha and tip.get("id") == default_sha:
            continue

        commits = client.compare(project_id, default_branch, branch_name)
        if not commits:
            continue  # default not behind this branch

        latest = commits[-1]  # compare returns oldest -> newest
        committed = _parse_iso(latest.get("committed_date", ""))

        # RECENCY FILTER.
        if committed is None or committed < cutoff:
            continue

        # AUTHOR FILTER.
        matched = match_author(latest.get("author_name", ""), latest.get("author_email", ""))
        if matched is None:
            continue
        label, contributor = matched

        findings.append(
            {
                "project": display_label,
                "project_path": project.get("path_with_namespace", ""),
                "default_branch": default_branch,
                "last_commit_on_default": default_commit_display,
                "days_since_commit": days_since_default,
                "branch_ahead": branch_name,
                "commits_ahead": len(commits),
                "contributor": contributor,
                "matched_person": label,
                "latest_author": latest.get("author_name", ""),
                "latest_author_email": latest.get("author_email", ""),
                "latest_committed_date": latest.get("committed_date", ""),
                "latest_title": latest.get("title", ""),
                "web_url": project.get("web_url", ""),
            }
        )

    stale_note = f" ({skipped_stale} stale branch(es) skipped)" if skipped_stale else ""
    if findings:
        logger.info(
            "'%s': %d qualifying feature branch(es).%s",
            display_label,
            len(findings),
            stale_note,
        )
    else:
        logger.info(
            "'%s': no branches pass recency + author filters.%s", display_label, stale_note
        )
    return findings


# --------------------------------------------------------------------------- #
# Report row builders (one per worksheet tab)
# --------------------------------------------------------------------------- #

DETAIL_COLUMNS = [
    ("project", "Project"),
    ("default_branch", "Default Branch"),
    ("last_commit_on_default", "Last Commit On Default Branch"),
    ("days_since_commit", "Days Since Commit"),
    ("branch_ahead", "Branch Ahead"),
    ("commits_ahead", "Commits Ahead"),
    ("contributor", "Contributor"),
    ("project_path", "Repository Path"),
]


def _overview_rows(
    base_url: str,
    group: str,
    recency_days: int,
    cutoff: datetime,
    generated: datetime,
    projects: list[dict],
    pb_count: int,
    findings: list[dict],
) -> list[list]:
    """Build the Overview sheet: run metadata and headline counts."""
    repos_with_drift = len({f["project_path"] for f in findings})
    people_with_drift = len({f["matched_person"] for f in findings})
    total_commits_behind = sum(f["commits_ahead"] for f in findings)
    return [
        ["GitLab Repo Health Report"],
        [],
        ["Generated (UTC)", generated.strftime("%Y-%m-%d %H:%M:%S")],
        ["GitLab instance", base_url],
        ["Group", group],
        ["Repository prefix analyzed for drift", REPO_PREFIX],
        ["Recency window (days)", recency_days],
        ["Commits considered on/after", cutoff.date().isoformat()],
        [],
        ["Total repositories in group", len(projects)],
        ["Repositories matching prefix", pb_count],
        ["Repositories with drift", repos_with_drift],
        ["Feature branches behind (rows)", len(findings)],
        ["People with drift", people_with_drift],
        ["Total commits behind", total_commits_behind],
    ]


def _detail_rows(findings: list[dict]) -> list[list]:
    """Build the Branch Drift sheet rows (header + data), grouped by repo."""
    rows = [[header for _, header in DETAIL_COLUMNS]]
    ordered = sorted(findings, key=lambda x: (x["project"].lower(), -x["commits_ahead"]))
    for f in ordered:
        rows.append([f.get(key, "") for key, _ in DETAIL_COLUMNS])
    return rows


def _repo_summary_rows(findings: list[dict]) -> list[list]:
    """Build the By Repo sheet rows.

    Grouped by repository PATH, not name: names are not unique across
    subgroups, so two different repos sharing a name must stay separate.
    """
    summary: dict[str, dict] = {}
    for f in findings:
        entry = summary.setdefault(
            f["project_path"],
            {
                "project": f["project"],
                "project_path": f["project_path"],
                "default_branch": f["default_branch"],
                "count": 0,
                "commits": 0,
                "people": set(),
            },
        )
        entry["count"] += 1
        entry["commits"] += f["commits_ahead"]
        entry["people"].add(f["matched_person"])
    rows = [
        [
            "Project",
            "Path",
            "Default Branch",
            "Behind Branch Count",
            "Total Commits Behind",
            "People",
        ]
    ]
    for _path, e in sorted(
        summary.items(), key=lambda kv: (-kv[1]["count"], kv[1]["project"].lower())
    ):
        rows.append(
            [
                e["project"],
                e["project_path"],
                e["default_branch"],
                e["count"],
                e["commits"],
                "; ".join(sorted(e["people"])),
            ]
        )
    return rows


def _person_summary_rows(findings: list[dict]) -> list[list]:
    """Build the By Person sheet rows."""
    # repos maps path -> display label so the count is by repository (path) while
    # the listed names stay readable (and unambiguous for duplicate names).
    summary: dict[str, dict] = {}
    for f in findings:
        entry = summary.setdefault(
            f["matched_person"], {"count": 0, "commits": 0, "repos": {}}
        )
        entry["count"] += 1
        entry["commits"] += f["commits_ahead"]
        entry["repos"][f["project_path"]] = f["project"]
    rows = [
        [
            "Person",
            "Behind Branch Count",
            "Repo Count",
            "Total Commits Behind",
            "Repos",
        ]
    ]
    for person, e in sorted(summary.items(), key=lambda kv: (-kv[1]["count"], kv[0])):
        rows.append(
            [
                person,
                e["count"],
                len(e["repos"]),
                e["commits"],
                "; ".join(sorted(e["repos"].values(), key=str.lower)),
            ]
        )
    return rows


# --------------------------------------------------------------------------- #
# XLSX writer (standard library only)
# --------------------------------------------------------------------------- #

def _col_ref(col_index: int, row_index: int) -> str:
    """Return an A1-style cell reference for 0-based col and 1-based row."""
    letters = ""
    n = col_index + 1
    while n > 0:
        n, remainder = divmod(n - 1, 26)
        letters = chr(65 + remainder) + letters
    return f"{letters}{row_index}"


# Cell style ids; they index <cellXfs> in STYLES_XML below.
STYLE_DEFAULT = 0
STYLE_HEADER = 1  # white bold text on a dark-blue fill (table header row)
STYLE_TITLE = 2  # large bold text (sheet title)
STYLE_LABEL = 3  # bold text (row labels on the Overview sheet)
STYLE_WRAP = 4  # wrapped, top-aligned text (cells longer than the column cap)

MAX_COLUMN_WIDTH = 80  # characters; longer cells are wrapped (see STYLE_WRAP)

STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<fonts count="4">'
    '<font><sz val="11"/><name val="Calibri"/></font>'
    '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
    '<font><b/><sz val="14"/><name val="Calibri"/></font>'
    '<font><b/><sz val="11"/><name val="Calibri"/></font>'
    "</fonts>"
    '<fills count="3">'
    '<fill><patternFill patternType="none"/></fill>'
    '<fill><patternFill patternType="gray125"/></fill>'
    '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/>'
    '<bgColor indexed="64"/></patternFill></fill>'
    "</fills>"
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="5">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
    '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">'
    '<alignment vertical="top" wrapText="1"/></xf>'
    "</cellXfs>"
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    "</styleSheet>"
)


def _column_widths(rows: list[list], n_cols: int, skip_first_row: bool) -> list[float]:
    """Estimate a width (in characters) for each column from its content."""
    widths = [8.0] * n_cols
    for r_idx, row in enumerate(rows):
        if skip_first_row and r_idx == 0:
            continue  # a title in A1 should not stretch column A
        for c_idx, value in enumerate(row):
            length = len("" if value is None else str(value))
            widths[c_idx] = max(widths[c_idx], length * 1.1 + 2)
    return [min(w, MAX_COLUMN_WIDTH) for w in widths]


def _sheet_xml(
    rows: list[list],
    header: bool = True,
    freeze: bool = True,
    autofilter: bool = True,
) -> str:
    """Build one worksheet.

    ``header=True`` treats row 1 as a table header: styled, frozen in place and
    given filter buttons. ``header=False`` is used for the Overview sheet, whose
    first row is a title and whose first column holds bold labels.
    """
    n_cols = max((len(r) for r in rows), default=0)
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>']
    out.append(
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    )

    if header and freeze and rows:
        out.append(
            '<sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            "</sheetView></sheetViews>"
        )

    widths = _column_widths(rows, n_cols, not header) if n_cols else []
    if n_cols:
        out.append("<cols>")
        for c_idx, width in enumerate(widths, start=1):
            out.append(
                f'<col min="{c_idx}" max="{c_idx}" width="{width:.1f}" customWidth="1"/>'
            )
        out.append("</cols>")

    out.append("<sheetData>")
    for r_idx, row in enumerate(rows, start=1):
        out.append(f'<row r="{r_idx}">')
        for c_idx, value in enumerate(row):
            ref = _col_ref(c_idx, r_idx)
            if header:
                style = STYLE_HEADER if r_idx == 1 else STYLE_DEFAULT
                # A data cell that would be clipped at the width cap is wrapped
                # instead, so long repository paths stay fully readable.
                if (
                    style == STYLE_DEFAULT
                    and isinstance(value, str)
                    and len(value) * 1.1 + 2 > widths[c_idx]
                ):
                    style = STYLE_WRAP
            elif r_idx == 1:
                style = STYLE_TITLE
            else:
                style = STYLE_LABEL if c_idx == 0 and value not in (None, "") else STYLE_DEFAULT
            if isinstance(value, bool):
                value = str(value)
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                out.append(f'<c r="{ref}" s="{style}" t="n"><v>{value}</v></c>')
            else:
                text = escape("" if value is None else str(value))
                out.append(
                    f'<c r="{ref}" s="{style}" t="inlineStr">'
                    f'<is><t xml:space="preserve">{text}</t></is></c>'
                )
        out.append("</row>")
    out.append("</sheetData>")

    if header and autofilter and rows and n_cols:
        out.append(f'<autoFilter ref="A1:{_col_ref(n_cols - 1, len(rows))}"/>')

    out.append("</worksheet>")
    return "".join(out)


def write_xlsx(sheets: list[tuple], filename: str) -> None:
    """Write a multi-sheet .xlsx using only the standard library.

    ``sheets`` is a list of ``(sheet_name, rows)`` or
    ``(sheet_name, rows, options)`` where ``rows`` is a list of row lists and
    ``options`` may set ``header`` (default True: style/freeze/filter row 1).
    """
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    )
    for i in range(len(sheets)):
        content_types += (
            f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
    content_types += "</Types>"

    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    sheets_xml = ""
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    )
    for i, sheet in enumerate(sheets, start=1):
        safe_name = escape(sheet[0])[:31]  # Excel sheet-name limit is 31 chars
        sheets_xml += f'<sheet name="{safe_name}" sheetId="{i}" r:id="rId{i}"/>'
        wb_rels += (
            f'<Relationship Id="rId{i}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{i}.xml"/>'
        )
    # The styles part gets the next free relationship id after the sheets.
    wb_rels += (
        f'<Relationship Id="rId{len(sheets) + 1}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )
    wb_rels += "</Relationships>"

    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{sheets_xml}</sheets></workbook>"
    )

    try:
        with zipfile.ZipFile(filename, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types)
            zf.writestr("_rels/.rels", root_rels)
            zf.writestr("xl/workbook.xml", workbook)
            zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
            zf.writestr("xl/styles.xml", STYLES_XML)
            for i, sheet in enumerate(sheets, start=1):
                rows = sheet[1]
                options = sheet[2] if len(sheet) > 2 else {}
                zf.writestr(
                    f"xl/worksheets/sheet{i}.xml",
                    _sheet_xml(rows, header=options.get("header", True)),
                )
    except OSError as exc:
        raise SystemExit(f"Could not write workbook '{filename}': {exc}")


# --------------------------------------------------------------------------- #
# Console summary
# --------------------------------------------------------------------------- #

def print_console_summary(findings: list[dict]) -> None:
    """Print a short, human-readable drift summary to stdout."""
    print("\n=== Default branch BEHIND feature branches (recent, team only) ===")
    if not findings:
        print("None. No qualifying branches after recency + author filters.")
        return
    header = f"{'Project':<44}  {'Branch Ahead':<24}  Ahead  Contributor"
    print(header)
    print("-" * len(header))
    for f in sorted(findings, key=lambda x: (x["project"].lower(), -x["commits_ahead"])):
        print(
            f"{f['project'][:44]:<44}  {f['branch_ahead'][:24]:<24}  "
            f"{f['commits_ahead']:>5}  {f['contributor']}"
        )


# --------------------------------------------------------------------------- #
# Entry point
# --------------------------------------------------------------------------- #

# --------------------------------------------------------------------------- #
# Email delivery
# --------------------------------------------------------------------------- #

def _env_flag(name: str, default: bool = False) -> bool:
    """Return the boolean value of an environment flag."""
    raw = os.getenv(name)
    if raw is None:
        return default
    return raw.strip().lower() in {"1", "true", "yes", "y", "on"}


def _split_addresses(raw: str | None) -> list[str]:
    """Split a comma/semicolon-separated address list into clean entries."""
    if not raw:
        return []
    parts = raw.replace(";", ",").split(",")
    return [p.strip() for p in parts if p.strip()]


def _build_email_body(
    base_url: str,
    group: str,
    recency_days: int,
    cutoff: datetime,
    generated: datetime,
    projects: list[dict],
    pb_count: int,
    findings: list[dict],
) -> str:
    """Build a plain-text summary email body from the run results."""
    repos_with_drift = sorted({f["project_path"] for f in findings})
    people_with_drift = sorted({f["matched_person"] for f in findings})
    total_commits_behind = sum(f["commits_ahead"] for f in findings)

    lines = [
        "GitLab Repo Health Report",
        "=" * 40,
        f"Generated (UTC):           {generated.strftime('%Y-%m-%d %H:%M:%S')}",
        f"GitLab instance:           {base_url}",
        f"Group:                     {group}",
        f"Recency window:            {recency_days} days "
        f"(commits on/after {cutoff.date().isoformat()})",
        "",
        "Headline",
        "-" * 40,
        f"Total repositories:        {len(projects)}",
        f"Repositories (pb_ prefix): {pb_count}",
        f"Repositories with drift:   {len(repos_with_drift)}",
        f"Feature branches behind:   {len(findings)}",
        f"People with drift:         {len(people_with_drift)}",
        f"Total commits behind:      {total_commits_behind}",
    ]

    if findings:
        lines += ["", "Top drift (most commits behind)", "-" * 40]
        top = sorted(findings, key=lambda x: -x["commits_ahead"])[:10]
        for f in top:
            lines.append(
                f"  {f['commits_ahead']:>4} behind  |  {f['project']}  ->  "
                f"{f['branch_ahead']}  ({f['contributor']})"
            )
        if len(findings) > len(top):
            lines.append(f"  ... and {len(findings) - len(top)} more (see attachment).")
    else:
        lines += ["", "No qualifying branch drift after recency + author filters."]

    lines += [
        "",
        "The full report is attached as repo_health_report.xlsx",
        "(tabs: Overview, Branch Drift, By Repo, By Person).",
        "",
        "-- This is an automated message.",
    ]
    return "\n".join(lines)


def send_report_email(subject: str, body: str, attachment_path: str) -> None:
    """Send the report as an email attachment via SMTP.

    Reads SMTP_HOST/SMTP_PORT/SMTP_USER/SMTP_PASSWORD/SMTP_USE_TLS and
    EMAIL_FROM/EMAIL_TO/EMAIL_CC from the environment. Raises SystemExit with a
    clear message on misconfiguration or send failure.
    """
    smtp_host = os.getenv("SMTP_HOST", "").strip()
    smtp_user = os.getenv("SMTP_USER", "").strip()
    smtp_password = os.getenv("SMTP_PASSWORD", "")
    use_tls = _env_flag("SMTP_USE_TLS", default=False)
    email_from = os.getenv("EMAIL_FROM", "").strip()
    to_addrs = _split_addresses(os.getenv("EMAIL_TO"))
    cc_addrs = _split_addresses(os.getenv("EMAIL_CC"))

    try:
        smtp_port = int(os.getenv("SMTP_PORT", str(DEFAULT_SMTP_PORT)))
    except ValueError:
        logger.warning("Invalid SMTP_PORT; falling back to %d.", DEFAULT_SMTP_PORT)
        smtp_port = DEFAULT_SMTP_PORT

    missing = []
    if not smtp_host:
        missing.append("SMTP_HOST")
    if not email_from:
        missing.append("EMAIL_FROM")
    if not to_addrs:
        missing.append("EMAIL_TO")
    if missing:
        raise SystemExit(
            "Cannot send the report email; these variables are missing: "
            + ", ".join(missing)
        )

    recipients = to_addrs + cc_addrs

    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = email_from
    message["To"] = ", ".join(to_addrs)
    if cc_addrs:
        message["Cc"] = ", ".join(cc_addrs)
    message["Date"] = formatdate(localtime=True)
    message["Message-ID"] = make_msgid()
    message.set_content(body)

    try:
        with open(attachment_path, "rb") as handle:
            data = handle.read()
    except OSError as exc:
        raise SystemExit(f"Could not read attachment '{attachment_path}': {exc}")

    message.add_attachment(
        data,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=os.path.basename(attachment_path),
    )

    # Many corporate relays reject a blank/container EHLO hostname and drop the
    # connection ("Connection unexpectedly closed"). Send a real FQDN derived
    # from the From address domain unless one is given explicitly.
    ehlo_hostname = os.getenv("SMTP_EHLO_HOSTNAME", "").strip()
    if not ehlo_hostname:
        ehlo_hostname = email_from.split("@")[-1] or socket.getfqdn()

    tls_mode = os.getenv("SMTP_USE_TLS", "false").strip().lower()
    debug = _env_flag("SMTP_DEBUG", default=False)

    logger.info(
        "Sending report to %s%s via %s:%d (EHLO as %s) ...",
        ", ".join(to_addrs),
        f" (cc {', '.join(cc_addrs)})" if cc_addrs else "",
        smtp_host,
        smtp_port,
        ehlo_hostname,
    )

    # Track the SMTP stage so a dropped connection says WHERE it was dropped:
    #   connect/banner -> relay closed the socket before greeting us. For an
    #                     IP-whitelisted relay this is the signature of an
    #                     un-whitelisted source IP.
    #   EHLO / MAIL FROM / RCPT TO / DATA -> relay greeted us, then rejected a
    #                     specific step (policy, DMARC, DLP, sender/recipient).
    #   QUIT           -> the message was already accepted; the relay merely
    #                     hung up without a clean goodbye.
    stage = "connect/banner"

    # Build the client WITHOUT a host so debug can be enabled before the
    # connection (and banner read) happens, then connect explicitly.
    server = smtplib.SMTP(local_hostname=ehlo_hostname, timeout=REQUEST_TIMEOUT)
    try:
        if debug:
            server.set_debuglevel(1)

        code, banner = server.connect(smtp_host, smtp_port)
        banner_text = banner.decode(errors="replace") if isinstance(banner, bytes) else banner
        logger.info("Relay banner received: %s %s", code, banner_text)

        stage = "EHLO"
        code, _ = server.ehlo(ehlo_hostname)
        if code >= 400:
            # Some relays only speak HELO.
            server.helo(ehlo_hostname)

        # STARTTLS: "true" forces it; "auto" uses it when advertised;
        # anything else (default) stays plaintext.
        wants_tls = tls_mode in {"1", "true", "yes", "y", "on"}
        can_tls = server.has_extn("starttls")
        if wants_tls or (tls_mode == "auto" and can_tls):
            if not can_tls and wants_tls:
                raise SystemExit(
                    "SMTP_USE_TLS is set but the relay does not advertise STARTTLS."
                )
            stage = "STARTTLS"
            server.starttls(context=ssl.create_default_context())
            server.ehlo(ehlo_hostname)

        if smtp_user:
            stage = "AUTH"
            server.login(smtp_user, smtp_password)

        stage = "MAIL FROM / RCPT TO / DATA"
        refused = server.send_message(
            message, from_addr=email_from, to_addrs=recipients
        )
        if refused:
            raise SystemExit(f"Relay refused some recipients: {refused}")

        # The message has been accepted. A failure to say goodbye is harmless.
        stage = "QUIT"
        try:
            server.quit()
        except (smtplib.SMTPException, OSError):
            pass
    except smtplib.SMTPServerDisconnected as exc:
        if stage == "QUIT":
            logger.info("Report email sent successfully (relay closed on QUIT).")
            return
        if stage == "connect/banner":
            hint = (
                "The relay closed the connection BEFORE sending its greeting "
                "banner. For an IP-whitelisted relay this means this runner's "
                "egress IP is not whitelisted."
            )
        else:
            hint = (
                f"The relay greeted us but dropped the connection during "
                f"'{stage}'. That points at a relay policy (sender/recipient, "
                f"DMARC, DLP) rather than the IP whitelist."
            )
        # Warn rather than fail so the job stays green and the report artifact
        # is still uploaded. No email has been delivered in this case.
        logger.warning(
            "Report email NOT delivered: relay disconnected at stage '%s' (%s). %s",
            stage,
            exc,
            hint,
        )
        return
    except smtplib.SMTPResponseException as exc:
        raise SystemExit(
            f"Failed to send report email at stage '{stage}': "
            f"{exc.smtp_code} {exc.smtp_error!r}"
        )
    except (smtplib.SMTPException, OSError) as exc:
        raise SystemExit(f"Failed to send report email at stage '{stage}': {exc}")
    finally:
        try:
            server.close()
        except Exception:  # noqa: BLE001 - best-effort socket cleanup
            pass

    logger.info("Report email sent successfully.")


def _group_display_name(client: GitLabClient, group_id: str, fallback: str) -> str:
    """Return the group's full path for the report (best effort).

    The user may have supplied a display name such as "My Team";
    the full path is unambiguous. Falls back to what was supplied.
    """
    try:
        info = client.get(f"groups/{group_id}")
    except SystemExit:
        return fallback
    full_path = info.get("full_path") if isinstance(info, dict) else None
    return full_path or fallback


def resolve_config() -> tuple[str, str, str, int]:
    """Return (base_url, token, group, recency_days) from env / prompt."""
    load_dotenv()

    token = os.getenv("GITLAB_TOKEN")
    group = os.getenv("GITLAB_GROUP")
    base_url = os.getenv("GITLAB_URL", DEFAULT_GITLAB_URL).rstrip("/")

    if not token:
        token = getpass.getpass("Enter your GitLab token (input hidden): ").strip()
    if not group:
        group = input("Enter your GitLab group (path or name): ").strip()
    if not token:
        sys.exit("A GitLab token is required.")
    if not group:
        sys.exit("A GitLab group is required.")

    try:
        recency_days = int(os.getenv("RECENCY_DAYS", str(DEFAULT_RECENCY_DAYS)))
        if recency_days <= 0:
            raise ValueError
    except ValueError:
        logger.warning(
            "Invalid RECENCY_DAYS value; falling back to %d days.", DEFAULT_RECENCY_DAYS
        )
        recency_days = DEFAULT_RECENCY_DAYS

    return base_url, token, group, recency_days


def main() -> None:
    base_url, token, group, recency_days = resolve_config()

    now = datetime.now(timezone.utc)
    cutoff = now - timedelta(days=recency_days)

    logger.info("Using GitLab instance: %s", base_url)
    logger.info(
        "Recency window: %d days (commits on/after %s)",
        recency_days,
        cutoff.date().isoformat(),
    )
    logger.info(
        "Author allowlist: %d people (excluding: %s)",
        len(AUTHOR_ALLOWLIST),
        ", ".join(AUTHOR_EXCLUDE),
    )

    client = GitLabClient(base_url, token)
    group_id = client.resolve_group(group)
    group_display = _group_display_name(client, group_id, group)

    # One pass over the group: every project is counted in the Overview;
    # pb_-prefixed projects are additionally analyzed for branch drift.
    projects = client.get_group_projects(group_id)
    if not projects:
        logger.info("No projects found in the group.")
        return

    pb_projects = [
        p for p in projects if p.get("name", "").lower().startswith(REPO_PREFIX)
    ]
    logger.info(
        "%d project(s) match prefix '%s' and will be analyzed for drift.",
        len(pb_projects),
        REPO_PREFIX,
    )

    # Names are not unique across subgroups; remember which ones repeat so they
    # can be labelled with their parent folder in the report.
    duplicate_names = find_duplicate_names(projects)
    if duplicate_names:
        logger.info(
            "%d repository name(s) occur more than once and will be labelled "
            "with their parent folder.",
            len(duplicate_names),
        )

    all_findings: list[dict] = []
    for index, project in enumerate(pb_projects, start=1):
        logger.info(
            "[%d/%d] Analyzing '%s' ...",
            index,
            len(pb_projects),
            project_label(project, duplicate_names),
        )
        all_findings.extend(analyze_project(client, project, cutoff, now, duplicate_names))

    print_console_summary(all_findings)

    write_xlsx(
        [
            (
                "Overview",
                _overview_rows(
                    base_url,
                    group_display,
                    recency_days,
                    cutoff,
                    now,
                    projects,
                    len(pb_projects),
                    all_findings,
                ),
                {"header": False},  # title + label/value rows, not a table
            ),
            ("Branch Drift", _detail_rows(all_findings)),
            ("By Repo", _repo_summary_rows(all_findings)),
            ("By Person", _person_summary_rows(all_findings)),
        ],
        REPORT_FILE,
    )

    logger.info(
        "Wrote consolidated report to %s (tabs: Overview, Branch Drift, "
        "By Repo, By Person).",
        REPORT_FILE,
    )
    logger.info(
        "Report covers %d repo(s); %d drift row(s) across %d repo(s) and %d person(s).",
        len(projects),
        len(all_findings),
        len({f["project_path"] for f in all_findings}),
        len({f["matched_person"] for f in all_findings}),
    )

    # ------------------------------------------------------------------ #
    # EMAIL DELIVERY - TEMPORARILY DISABLED
    #
    # Disabled until working SMTP details are provided by the relay owners
    # (the current relay rejects this runner's connection). The report is
    # still generated and uploaded as a CI artifact. To re-enable, uncomment
    # the block below; _build_email_body() and send_report_email() are kept
    # intact above.
    # ------------------------------------------------------------------ #
    # subject = os.getenv("EMAIL_SUBJECT", "").strip() or (
    #     f"{DEFAULT_EMAIL_SUBJECT} - {now.strftime('%Y-%m-%d')}"
    # )
    # body = _build_email_body(
    #     base_url,
    #     group,
    #     recency_days,
    #     cutoff,
    #     now,
    #     projects,
    #     len(pb_projects),
    #     all_findings,
    # )
    # send_report_email(subject, body, REPORT_FILE)
    logger.info("Email delivery is disabled; report saved to %s.", REPORT_FILE)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        logger.error("Interrupted by user.")
        sys.exit(130)
