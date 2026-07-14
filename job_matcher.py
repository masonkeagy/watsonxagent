"""
job_matcher.py
==============
Agentic job-matching tool.

Flow:
  1. Parse the resume PDF → extract skills, experience, certifications.
  2. Load the jobs Excel spreadsheet.
  3. Score every job against the candidate profile.
  4. Emit a ranked HTML report into the playground folder.

Usage:
    python job_matcher.py [--resume <pdf>] [--jobs <xlsx>] [--output <html>]

Defaults:
    --resume  sample_resume.pdf
    --jobs    jobs.xlsx
    --output  job_match_report.html
"""

import argparse
import html
import os
import re
import sys
from datetime import datetime
from pathlib import Path

# ---------------------------------------------------------------------------
# Optional dependency: pypdf (pure-Python PDF reader)
# Install: pip install pypdf
# If unavailable we fall back to a plain-text read attempt.
# ---------------------------------------------------------------------------
try:
    from pypdf import PdfReader  # pypdf >= 3.x
    _PYPDF = True
except ImportError:
    _PYPDF = False

# ---------------------------------------------------------------------------
# Optional dependency: openpyxl (Excel reader)
# Install: pip install openpyxl
# ---------------------------------------------------------------------------
try:
    import openpyxl
    _OPENPYXL = True
except ImportError:
    _OPENPYXL = False


# ── Resume parsing ──────────────────────────────────────────────────────────

def extract_resume_text(pdf_path: str) -> str:
    """Return the full text of the PDF."""
    if _PYPDF:
        reader = PdfReader(pdf_path)
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    # Fallback: try to read as plain text (works for text-based PDFs saved as txt)
    try:
        return Path(pdf_path).read_text(encoding="utf-8", errors="ignore")
    except Exception as exc:
        sys.exit(f"[ERROR] Cannot read resume '{pdf_path}': {exc}\n"
                 "Install pypdf:  pip install pypdf")


def parse_candidate(text: str) -> dict:
    """
    Extract structured candidate data from raw resume text.
    Returns a dict with:
        name, skills (set), certifications (list), experience_titles (list),
        raw_text
    """
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

    # --- name: first non-empty line ---
    name = lines[0] if lines else "Unknown"

    # --- key skills section ---
    skills: set[str] = set()
    in_skills = False
    for ln in lines:
        lower = ln.lower()
        if "key skills" in lower:
            in_skills = True
            continue
        if in_skills:
            if any(h in lower for h in ("key courses", "work experience",
                                         "education", "languages", "profile")):
                in_skills = False
                continue
            # Skills are pipe-separated or comma-separated
            for chunk in re.split(r"[|,]", ln):
                sk = chunk.strip(" ‑-–•\r\n")
                if sk and len(sk) > 1:
                    skills.add(sk.lower())

    # Always include programming languages detected anywhere in the text
    prog_langs = [
        "python", "java", "sql", "html", "css", "c\\+\\+", "c programming",
        "haskell", "assembly", "javascript", "typescript", "bash",
    ]
    for lang in prog_langs:
        if re.search(lang, text, re.IGNORECASE):
            skills.add(re.sub(r"\\\\", "", lang).lower())

    # Azure / cloud keywords
    cloud_kw = ["azure", "cloud", "aws", "ibm cloud", "kubernetes",
                 "docker", "devops", "ci/cd", "agile"]
    for kw in cloud_kw:
        if kw in text.lower():
            skills.add(kw)

    # --- certifications ---
    cert_pattern = re.compile(
        r"(microsoft certified[^\n]*|ibm [^\n]*certified[^\n]*|"
        r"enterprise design[^\n]*|ibm garage[^\n]*|ibm generative[^\n]*|"
        r"ibm transformation[^\n]*|sec\+[^\n]*|comptia[^\n]*)",
        re.IGNORECASE,
    )
    certifications = list({m.group(0).strip() for m in cert_pattern.finditer(text)})

    # --- job titles / experience ---
    title_pattern = re.compile(
        r"^(federal associate developer|software engineer|junior developer|"
        r"web developer|seo specialist|developer|engineer|consultant)[^\n]*",
        re.IGNORECASE | re.MULTILINE,
    )
    experience_titles = list({m.group(0).strip() for m in title_pattern.finditer(text)})

    return {
        "name": name,
        "skills": skills,
        "certifications": certifications,
        "experience_titles": experience_titles,
        "raw_text": text,
    }


# ── Excel / jobs loading ────────────────────────────────────────────────────

def load_jobs(xlsx_path: str) -> list[dict]:
    """Load every row from the first sheet into a list of dicts."""
    if not _OPENPYXL:
        sys.exit("[ERROR] openpyxl is not installed.\n"
                 "Install it:  pip install openpyxl")

    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    headers = [str(h).strip() if h is not None else f"col_{i}"
               for i, h in enumerate(rows[0])]
    jobs = []
    for row in rows[1:]:
        record = {headers[i]: (row[i] if i < len(row) else None)
                  for i in range(len(headers))}
        # Skip rows with no title
        if not record.get("Open seat title"):
            continue
        jobs.append(record)
    wb.close()
    return jobs


# ── Scoring engine ──────────────────────────────────────────────────────────

def tokenise(text: str) -> set[str]:
    """Lowercase word-tokens from a block of text."""
    if not text:
        return set()
    return set(re.findall(r"[a-z0-9+#./]+", text.lower()))


def score_job(job: dict, candidate: dict) -> dict:
    """
    Return a scoring result for one job against the candidate profile.

    Scoring rubric
    --------------
    Required skills match  : up to 60 pts  (each matched keyword = 60/total)
    Nice-to-have match     : up to 25 pts
    Certification bonus    : up to 10 pts
    Experience title match : up to  5 pts
    ─────────────────────────────────────
    Max                    :      100 pts
    """
    req_text  = str(job.get("Required skills") or "")
    nice_text = str(job.get("Nice to have skills") or "")

    req_tokens  = tokenise(req_text)
    nice_tokens = tokenise(nice_text)
    cand_tokens = candidate["skills"] | tokenise(" ".join(candidate["experience_titles"]))

    # --- required matches ---
    req_matches  = req_tokens & cand_tokens
    req_score    = (len(req_matches) / max(len(req_tokens), 1)) * 60

    # --- nice-to-have matches ---
    nice_matches = nice_tokens & cand_tokens
    nice_score   = (len(nice_matches) / max(len(nice_tokens), 1)) * 25

    # --- cert bonus ---
    cert_score = 0.0
    cert_lower = " ".join(candidate["certifications"]).lower()
    for kw in ("azure", "power platform", "ai fundamentals", "security+",
               "comptia", "aws", "salesforce"):
        if kw in cert_lower and kw in (req_text + nice_text).lower():
            cert_score = min(cert_score + 3.0, 10.0)

    # --- experience title match ---
    exp_score = 0.0
    job_title_tokens = tokenise(str(job.get("Open seat title") or ""))
    exp_title_tokens = tokenise(" ".join(candidate["experience_titles"]))
    if job_title_tokens & exp_title_tokens:
        exp_score = 5.0

    total = round(req_score + nice_score + cert_score + exp_score, 1)

    # Human-readable matched keywords (top 10 only to keep report tidy)
    matched_kw = sorted(
        (req_matches | nice_matches) & cand_tokens,
        key=lambda x: -len(x)
    )[:10]

    return {
        "id":          job.get("Open Seat ID", ""),
        "title":       job.get("Open seat title", ""),
        "client":      job.get("Client name", ""),
        "project":     job.get("Project name", ""),
        "role":        job.get("Job role & specialty", ""),
        "location":    f"{job.get('Work location city','') or ''}, "
                       f"{job.get('Work location state/province','') or ''}".strip(", "),
        "remote":      job.get("Work remotely", ""),
        "start_date":  str(job.get("Start date") or ""),
        "clearance":   job.get("Security clearance", ""),
        "status":      job.get("Candidate tracking status", ""),
        "req_text":    req_text,
        "nice_text":   nice_text,
        "matched_kw":  matched_kw,
        "req_score":   round(req_score, 1),
        "nice_score":  round(nice_score, 1),
        "cert_score":  round(cert_score, 1),
        "exp_score":   round(exp_score, 1),
        "total_score": total,
    }


# ── HTML report generation ──────────────────────────────────────────────────

_SCORE_COLORS = [
    (75, "#1a7340", "Excellent match"),
    (50, "#3b82d4", "Good match"),
    (30, "#b45309", "Partial match"),
    (0,  "#6b7280", "Low match"),
]


def _color_for(score: float) -> tuple[str, str]:
    for threshold, color, label in _SCORE_COLORS:
        if score >= threshold:
            return color, label
    return "#6b7280", "Low match"


def build_report(candidate: dict, results: list[dict], output_path: str) -> None:
    """Write the HTML report file."""
    top = sorted(results, key=lambda r: -r["total_score"])
    now = datetime.now().strftime("%B %d, %Y at %I:%M %p")

    # ── Skills list ──
    skills_html = " ".join(
        f'<span style="background:#e8f0fe;color:#1a56a4;padding:2px 8px;'
        f'border-radius:3px;font-size:12px;margin:2px;display:inline-block;">'
        f'{html.escape(s)}</span>'
        for s in sorted(candidate["skills"])
    )

    # ── Job cards ──
    cards_html = ""
    for rank, r in enumerate(top, 1):
        color, label = _color_for(r["total_score"])
        kw_badges = " ".join(
            f'<span style="background:#d1fae5;color:#065f46;padding:1px 6px;'
            f'border-radius:3px;font-size:11px;margin:1px;display:inline-block;">'
            f'{html.escape(k)}</span>'
            for k in r["matched_kw"]
        ) or '<span style="color:#9ca3af;font-size:11px;">No direct keyword matches</span>'

        score_bar = (
            f'<div style="background:#e5e7eb;border-radius:4px;height:8px;margin:4px 0;">'
            f'<div style="background:{color};width:{min(r["total_score"],100)}%;'
            f'height:8px;border-radius:4px;"></div></div>'
        )

        clearance_note = ""
        if r["clearance"] and r["clearance"].strip():
            clearance_note = (
                f'<div style="background:#fef3c7;border:1px solid #fbbf24;'
                f'border-radius:4px;padding:4px 8px;font-size:11px;margin-top:6px;">'
                f'⚠ Clearance required: {html.escape(str(r["clearance"]))}</div>'
            )

        req_snip = html.escape(r["req_text"][:350]) + ("…" if len(r["req_text"]) > 350 else "")
        nice_snip = html.escape(r["nice_text"][:250]) + ("…" if len(r["nice_text"]) > 250 else "")

        cards_html += f"""
        <div style="border:1px solid #e5e7eb;border-radius:6px;padding:16px;
                    margin-bottom:14px;background:#fff;">
          <div style="display:flex;justify-content:space-between;align-items:flex-start;">
            <div>
              <span style="color:#9ca3af;font-size:12px;">#{rank}</span>
              <span style="font-weight:600;font-size:15px;margin-left:6px;">
                {html.escape(str(r['title']))}
              </span>
              <span style="color:#57606a;font-size:12px;margin-left:8px;">
                {html.escape(str(r['client']))} — {html.escape(str(r['project']))}
              </span>
            </div>
            <div style="text-align:right;min-width:90px;">
              <span style="font-size:22px;font-weight:700;color:{color};">
                {r['total_score']}
              </span>
              <span style="font-size:11px;color:{color};display:block;">{label}</span>
            </div>
          </div>
          {score_bar}
          <div style="font-size:12px;color:#57606a;margin:4px 0 8px;">
            Location: {html.escape(str(r['location']))} &nbsp;|&nbsp;
            Role: {html.escape(str(r['role']))} &nbsp;|&nbsp;
            Start: {html.escape(str(r['start_date'])[:10])} &nbsp;|&nbsp;
            Remote: {html.escape(str(r['remote']))}
          </div>
          <div style="margin-bottom:8px;">{kw_badges}</div>
          <details style="margin-top:8px;">
            <summary style="cursor:pointer;font-size:12px;color:#3b82d4;
                            user-select:none;">Required skills (excerpt)</summary>
            <div style="font-size:12px;color:#374151;margin-top:4px;
                        background:#f7f8fa;padding:8px;border-radius:4px;
                        white-space:pre-wrap;">{req_snip}</div>
          </details>
          {"<details style='margin-top:4px;'><summary style='cursor:pointer;font-size:12px;color:#7c5cd8;user-select:none;'>Nice-to-have skills</summary><div style='font-size:12px;color:#374151;margin-top:4px;background:#faf5ff;padding:8px;border-radius:4px;white-space:pre-wrap;'>" + nice_snip + "</div></details>" if r["nice_text"].strip() else ""}
          {clearance_note}
          <div style="font-size:11px;color:#9ca3af;margin-top:8px;">
            Score breakdown — Required: {r['req_score']}/60 &nbsp;|&nbsp;
            Nice-to-have: {r['nice_score']}/25 &nbsp;|&nbsp;
            Certs: {r['cert_score']}/10 &nbsp;|&nbsp;
            Title: {r['exp_score']}/5
          </div>
        </div>
        """

    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Job Match Report — {html.escape(candidate['name'])}</title>
<style>
  *, *::before, *::after {{ box-sizing: border-box; }}
  body {{ font-family: -apple-system,"Segoe UI",system-ui,sans-serif;
          font-size:14px;line-height:1.6;color:#1f2328;
          background:#f7f8fa;margin:0;padding:20px; }}
  .wrap {{ max-width:780px;margin:0 auto; }}
  h1 {{ font-size:20px;margin:0 0 4px; }}
  h2 {{ font-size:15px;margin:18px 0 8px;border-bottom:1px solid #e5e7eb;
        padding-bottom:4px; }}
  .muted {{ color:#57606a;font-size:12px; }}
  .card {{ background:#fff;border:1px solid #e5e7eb;border-radius:6px;
           padding:16px;margin-bottom:14px; }}
  details summary::-webkit-details-marker {{ display:none; }}
  footer {{ margin-top:32px;padding-top:12px;border-top:1px solid #e5e7eb;
            text-align:center;font-size:11px;color:#9ca3af; }}
</style>
</head>
<body>
<div class="wrap">
  <div class="card">
    <h1>Job Match Report</h1>
    <p class="muted">Candidate: <strong>{html.escape(candidate['name'])}</strong>
       &nbsp;|&nbsp; Generated: {now}
       &nbsp;|&nbsp; {len(results)} jobs analysed</p>
  </div>

  <div class="card">
    <h2>Candidate Skills Profile</h2>
    <div style="margin-bottom:10px;">{skills_html}</div>
    <p class="muted" style="margin:0;">
      Certifications: {html.escape(", ".join(candidate["certifications"]) or "None detected")}
    </p>
  </div>

  <h2>Ranked Job Matches</h2>
  {cards_html}

  <footer>Made with IBM Bob</footer>
</div>
</body>
</html>
"""
    Path(output_path).write_text(html_doc, encoding="utf-8")
    print(f"[OK] Report written -> {output_path}")


# ── Main ─────────────────────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(description="Resume ↔ Job matcher")
    parser.add_argument("--resume", default="sample_resume.pdf",
                        help="Path to the resume PDF")
    parser.add_argument("--jobs",   default="jobs.xlsx",
                        help="Path to the jobs spreadsheet")
    parser.add_argument("--output", default="job_match_report.html",
                        help="Output HTML report path")
    args = parser.parse_args()

    print(f"[1/4] Reading resume: {args.resume}")
    resume_text = extract_resume_text(args.resume)

    print("[2/4] Parsing candidate profile...")
    candidate = parse_candidate(resume_text)
    print(f"      Name   : {candidate['name']}")
    print(f"      Skills : {len(candidate['skills'])} detected")
    print(f"      Certs  : {len(candidate['certifications'])} detected")

    print(f"[3/4] Loading jobs: {args.jobs}")
    jobs = load_jobs(args.jobs)
    print(f"      {len(jobs)} open seats loaded")

    print("[4/4] Scoring and generating report...")
    results = [score_job(j, candidate) for j in jobs]
    build_report(candidate, results, args.output)


if __name__ == "__main__":
    main()
