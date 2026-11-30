# GitLab Repo Health

A single, dependency-free Python tool that scans a GitLab group, reports
repositories whose default branch has fallen **behind** active feature
branches, and produces one consolidated Excel workbook. It runs manually from
GitLab CI and publishes the workbook as a job artifact. (Emailing the report is
built in but currently disabled; see [Email delivery](#email-delivery).)

Everything runs on the Python 3 **standard library only** — there are no
third-party packages to install. The `.xlsx` is built directly with `zipfile`
and XML.

## What it produces

A single workbook, `repo_health_report.xlsx`, with these tabs. Table tabs have
a styled header row that stays in view, filter buttons and sized columns; cells
too long for their column (such as repository paths) wrap instead of being cut
off.

| Tab | Contents |
| --- | --- |
| Overview | Run metadata (instance, group full path, recency window) and headline counts. |
| Branch Drift | Feature branches the default branch is behind on (after filters), with the repository path. |
| By Repo | Per-repository drift summary. |
| By Person | Per-person drift summary. |

Repository names are not unique across subgroups. When two repositories share
a name, the report labels them with their parent folder, for example
`PB_Payments_TestSuite (payments)`, and the By Repo / By Person tabs count
them separately (they are grouped by repository **path**, not name).

## How drift is determined

For each analyzed project the default branch is compared against every other
branch. A feature branch is reported only when it has commits **not** present
in the default branch (i.e. the default is behind it). Three filters apply:

- **Repository scope** — only projects whose name starts with `pb_`
  (case-insensitive) are analyzed for drift. The Overview still reports the
  total number of repositories in the group.
- **Recency** — the branch's latest commit must fall within the recency window
  (default 182 days / ~6 months; override with `RECENCY_DAYS`). Branches whose
  tip commit is already older than the window are skipped before any compare
  request is made, which keeps repositories with many branches fast.
- **Author** — the latest commit author must match the team allowlist defined
  in `gitlab_repo_health.py` (`AUTHOR_ALLOWLIST` / `AUTHOR_EXCLUDE`).

## Configuration

All configuration is read from the environment. A local `.env` file (see
`.env.example`) is loaded automatically; in CI the values come from GitLab
CI/CD variables. Missing `GITLAB_TOKEN` / `GITLAB_GROUP` are prompted for
interactively when running locally.

### GitLab access

| Variable | Required | Default | Purpose |
| --- | --- | --- | --- |
| `GITLAB_TOKEN` | yes | — | Personal access token with the `read_api` scope. |
| `GITLAB_GROUP` | yes | — | Group full path or display name to scan. |
| `GITLAB_URL` | no | `https://gitlab.com` | Base URL of the GitLab instance. |
| `RECENCY_DAYS` | no | `182` | Recency window in days for drift analysis. |
| `LOG_SKIPPED_BRANCHES` | no | `false` | `true` logs each branch skipped as stale, with its last commit date. |

> Secrets (`GITLAB_TOKEN`, and `SMTP_PASSWORD` if ever needed) belong in
> GitLab CI/CD variables marked **Masked**/**Protected**, never committed to
> the repo. `.env` is git-ignored.

### Email delivery

**Currently disabled.** The send call in `main()` is commented out until
working SMTP details are available (the previous relay rejected the runner's
connection). `_build_email_body()` and `send_report_email()` are kept intact. To
re-enable, uncomment the marked block at the end of `main()` and set the
variables below (in `.gitlab-ci.yml` or as CI/CD variables). The send step needs
at least `SMTP_HOST`, `EMAIL_FROM` and `EMAIL_TO`.

| Variable | Required | Default | Purpose |
| --- | --- | --- | --- |
| `SMTP_HOST` | yes (to send) | — | SMTP relay hostname. |
| `SMTP_PORT` | no | `25` | SMTP port. |
| `SMTP_USER` | no | — | SMTP username, if the relay requires auth. |
| `SMTP_PASSWORD` | no | — | SMTP password, if the relay requires auth. |
| `SMTP_USE_TLS` | no | `false` | `true` forces STARTTLS, `auto` uses it when offered. |
| `SMTP_EHLO_HOSTNAME` | no | domain of `EMAIL_FROM` | Hostname announced in EHLO. |
| `SMTP_DEBUG` | no | `false` | `true` logs the full SMTP conversation. |
| `EMAIL_FROM` | yes (to send) | — | From address. |
| `EMAIL_TO` | yes (to send) | — | Recipient list (comma/semicolon separated). |
| `EMAIL_CC` | no | — | Cc list (comma/semicolon separated). |
| `EMAIL_SUBJECT` | no | `GitLab Repo Health Report - <date>` | Subject override. |

If the relay drops the connection, the log states the SMTP stage where it
happened (before the greeting, during `EHLO`, `MAIL FROM`/`RCPT TO`/`DATA`, or
on `QUIT`), which distinguishes an IP-whitelist rejection from a policy
rejection. If your relay authorizes senders by IP whitelist, the runner's
egress IP has to be whitelisted before mail can be delivered from CI. Note that
an HTTP proxy cannot route SMTP; the runner needs direct egress to the relay
host and port.

## Running locally

```bash
cp .env.example .env     # fill in GITLAB_TOKEN and GITLAB_GROUP
python gitlab_repo_health.py
```

The workbook `repo_health_report.xlsx` is written to the working directory.

## Running in GitLab CI

The pipeline is defined in `.gitlab-ci.yml`. It does **not** run automatically
on commits, pushes or merge requests. Start it manually from
**Build → Pipelines → Run pipeline** (choose `main`); pipeline schedules and
API triggers are also allowed. The `test:python` job:

1. runs in the `python:3.11-slim` image (the job log prints the actual
   Python version in use);
2. compile- and import-checks the module;
3. fails fast if `GITLAB_TOKEN` / `GITLAB_GROUP` are not set;
4. runs `gitlab_repo_health.py`, which generates the report;
5. uploads `repo_health_report.xlsx` as a job artifact (kept 1 week).

There is no dependency-install step and no cache block: the tool uses only the
standard library.

Non-secret settings (GitLab URL, recency window, SMTP defaults) are declared as
defaults in `.gitlab-ci.yml`. Define the secret and environment-specific values
in **Settings → CI/CD → Variables**:

- `GITLAB_TOKEN` — mark Masked + Protected
- `GITLAB_GROUP`

### Scheduling

To run the report on a cadence, create a schedule under
**Settings → CI/CD → Pipeline schedules** (e.g. weekly, Monday 09:00) targeting
the default branch. Each scheduled run generates the report and uploads it as an
artifact.

## Project layout

```
gitlab_repo_health.py   The tool (scan + report; email send is disabled).
.gitlab-ci.yml          CI job: compile-check, run, artifact (manual trigger).
.env.example            Documented template for local configuration.
requirements.txt        Intentionally empty (standard library only).
```
