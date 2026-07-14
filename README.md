# Job-Match Agent

Automatically matches a resume against an Excel sheet of open job seats and produces a ranked HTML report.

---

## Files

| File | Purpose |
|---|---|
| `job_matcher.py` | The core agent — parses resume, scores every job, writes the HTML report |
| `watch_jobs.py` | File-system watcher — re-runs the matcher automatically when a new `.xlsx` is dropped into the folder |
| `sample_resume.pdf` | Input: candidate resume |
| `jobs.xlsx` | Input: open seats spreadsheet |
| `job_match_report.html` | Output: ranked match report (opens in any browser) |

---

## Prerequisites

Python 3.9+ with three packages:

```
pip install pypdf openpyxl watchdog
```

---

## One-shot run

Generate a report right now against the current files:

```
py job_matcher.py
```

Optional arguments:

```
py job_matcher.py --resume my_resume.pdf --jobs new_jobs.xlsx --output report.html
```

---

## Auto-trigger on new spreadsheets

Start the file watcher once and leave it running:

```
py watch_jobs.py
```

Drop any `.xlsx` file into the folder. The watcher detects it, runs `job_matcher.py`, and writes a new timestamped report (`job_match_report_YYYYMMDD_HHMMSS.html`).

To point at a different resume:

```
py watch_jobs.py --resume my_resume.pdf
```

Press `Ctrl+C` to stop the watcher.

---

## How scoring works

Each job is scored out of **100 points**:

| Category | Max pts | Method |
|---|---|---|
| Required skills match | 60 | `(candidate_tokens ∩ required_tokens) / required_tokens × 60` |
| Nice-to-have match | 25 | same ratio against nice-to-have text |
| Certification bonus | 10 | +3 pts per cert keyword that appears in job description |
| Job title match | 5 | flat bonus if any experience title token matches the seat title |

The report renders all jobs ranked from highest to lowest score, with match badges, score bars, a skill breakdown, and expandable required/nice-to-have excerpts.

---

## Excel spreadsheet format

The agent expects the following columns (matching the current `jobs.xlsx`):

- `Open seat title`
- `Required skills`
- `Nice to have skills`
- `Job role & specialty`
- `Client name`, `Project name`
- `Work location city`, `Work location state/province`, `Work remotely`
- `Start date`, `Security clearance`, `Candidate tracking status`

Extra columns are ignored. Any `.xlsx` with at least `Open seat title` + `Required skills` will work.
