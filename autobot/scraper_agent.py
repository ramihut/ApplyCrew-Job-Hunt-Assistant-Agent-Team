"""Sub-agent 1: reads Duunitori and LinkedIn job-alert emails from Gmail,
pulls out each job, checks whether Finnish is required, and adds new jobs to
the Excel tracker."""

import json
import re
from typing import Literal
from urllib.parse import urlparse, urlunparse

import requests
from bs4 import BeautifulSoup
from pydantic import BaseModel, Field

from . import config, job_store
from .llm import ask_structured

STATE_FILE = config.DATA_DIR / "processed_emails.json"
DESC_DIR = config.DATA_DIR / "job_descriptions"
DESC_DIR.mkdir(parents=True, exist_ok=True)

FinnishLevel = Literal["Yes", "Nice to have", "No", "Unknown"]


# ---------- schemas Claude fills in ----------

class AlertJob(BaseModel):
    title: str
    company: str
    location: str = Field(description="City / region / 'Remote'. Empty if not shown.")
    link: str = Field(description="The job's URL exactly as it appears in the email. Empty if none.")
    deadline: str = Field(description="Application deadline as YYYY-MM-DD if shown, else empty.")
    field: str = Field(description="Short job field/category, e.g. 'Software development', 'Logistics'.")
    finnish_required: FinnishLevel
    finnish_evidence: str = Field(description="Short reason, e.g. 'Posting written in Finnish' or 'Not stated in alert'.")


class AlertJobs(BaseModel):
    jobs: list[AlertJob]


class PostingCheck(BaseModel):
    finnish_required: FinnishLevel
    finnish_evidence: str = Field(description="Quote or paraphrase the sentence that decides it, max ~25 words.")
    deadline: str = Field(description="YYYY-MM-DD if the posting states a deadline, else empty.")
    field: str
    location: str


FINNISH_RULES = """How to decide "finnish_required":
- "Yes": Finnish is required, mandatory, "fluent Finnish", "excellent Finnish", "native Finnish",
  "sujuva suomen kielen taito", "erinomainen suomen kielen taito", "edellytämme suomen kieltä",
  OR the posting is written only in Finnish and never says English is enough.
- "Nice to have": Finnish is listed as an advantage/plus/"eduksi"/"katsotaan eduksi"/"is a bonus".
- "No": the posting is in English and does not ask for Finnish, or says English is the working language.
- "Unknown": there is not enough text to tell (for example only a title in an alert email)."""


# ---------- helpers ----------

def _load_state() -> set[str]:
    if STATE_FILE.exists():
        return set(json.loads(STATE_FILE.read_text()))
    return set()


def _save_state(ids: set[str]) -> None:
    STATE_FILE.write_text(json.dumps(sorted(ids)))


def clean_link(url: str) -> str:
    """Drop tracking parameters so the same job always has the same link."""
    if not url:
        return ""
    m = re.search(r"linkedin\.com/(?:comm/)?jobs/view/(\d+)", url)
    if m:
        return f"https://www.linkedin.com/jobs/view/{m.group(1)}/"
    u = urlparse(url)
    if "duunitori.fi" in u.netloc:
        return urlunparse((u.scheme or "https", u.netloc, u.path, "", "", ""))
    return url


def email_to_text(html: str, text: str) -> str:
    """Turn alert HTML into compact text, keeping each link next to its words."""
    if not html:
        return text[:30000]
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["style", "script", "head"]):
        tag.decompose()
    for a in soup.find_all("a"):
        href = a.get("href", "")
        label = a.get_text(" ", strip=True)
        if href.startswith("http") and label:
            a.replace_with(f"{label} [{clean_link(href)}]")
    out = soup.get_text("\n", strip=True)
    out = re.sub(r"\n{2,}", "\n", out)
    return out[:30000]


def source_of(sender: str) -> str:
    s = sender.lower()
    if "linkedin" in s:
        return "LinkedIn"
    if "duunitori" in s:
        return "Duunitori"
    return "Other"


def fetch_posting_text(url: str) -> str:
    """Best effort: download the job page and return its readable text."""
    if not url:
        return ""
    try:
        r = requests.get(
            url,
            timeout=20,
            headers={"User-Agent": "Mozilla/5.0 (job-alert-tracker)", "Accept-Language": "en,fi;q=0.8"},
        )
        if r.status_code != 200:
            return ""
    except requests.RequestException:
        return ""
    soup = BeautifulSoup(r.text, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "header", "noscript"]):
        tag.decompose()
    main = (
        soup.select_one(".description__text")  # LinkedIn public job page
        or soup.select_one(".description")
        or soup.select_one("main")
        or soup.body
        or soup
    )
    text = re.sub(r"\n{2,}", "\n", main.get_text("\n", strip=True))
    return text[:20000]


# ---------- LinkedIn application emails ----------
# jobs-noreply@linkedin.com also sends "your application was sent / viewed" mail. Those are not
# job alerts: they tell us the user already applied, so they update the tracker instead.

_APPLICATION_SUBJECTS = [
    ("applied", re.compile(r"your application was sent to (?P<company>.+)$", re.I)),
    ("viewed", re.compile(r"your application was viewed by (?P<company>.+)$", re.I)),
    ("update", re.compile(r"^your application to (?P<title>.+) at (?P<company>.+)$", re.I)),
]
_JOB_ID_RE = re.compile(r"linkedin\.com/(?:comm/)?jobs/view/(\d+)")


def application_event(email: dict) -> dict | None:
    """Return {"kind", "company", "title"?} if this is a LinkedIn application email, else None."""
    if "linkedin" not in email.get("from", "").lower():
        return None
    subject = (email.get("subject") or "").strip()
    for kind, rx in _APPLICATION_SUBJECTS:
        m = rx.search(subject)
        if m:
            return {"kind": kind, **{k: v.strip() for k, v in m.groupdict().items()}}
    return None


def _first_job(email: dict) -> tuple[str, str]:
    """(LinkedIn job link, title) of the first job in an application email; title may be empty."""
    text = email.get("text") or ""
    m = _JOB_ID_RE.search(text) or _JOB_ID_RE.search(email.get("html") or "")
    if not m:
        return "", ""
    link = f"https://www.linkedin.com/jobs/view/{m.group(1)}/"
    title = ""
    head = text[: m.start()].splitlines() if text else []
    lines = [l.strip() for l in head if l.strip() and not l.strip().startswith(("View job", "Your application"))]
    if len(lines) >= 3:
        title = lines[-3]  # plain text order: title, company, location, "View job: <link>"
    return link, title


def _add_note(job: dict, note: str) -> str:
    old = str(job.get("Notes") or "").strip()
    return note if not old else (old if note in old else f"{old}; {note}")


def handle_application_email(email: dict, event: dict) -> str:
    """Update the tracker from one application email. Returns a one-line log message."""
    company, day = event["company"], str(email.get("date", ""))[:10]
    if event["kind"] == "applied":
        link, title = _first_job(email)
        if not link:
            return f"applied at {company}, but no job link found"
        job_id = job_store.make_job_id(link, title, company)
        note = f"LinkedIn: applied {day}"
        job = job_store.get_job(job_id)
        if job:
            job_store.update_job(job_id, **{"Apply status": "Applied", "Notes": _add_note(job, note)})
        else:
            job_store.add_jobs([{
                "Job ID": job_id, "Job title": title or "(see link)", "Company": company,
                "Source": "LinkedIn", "Link": link, "Email date": email.get("date", ""),
                "Apply status": "Applied", "Notes": note,
            }])
        return f"marked Applied: {title or link} at {company}"
    # viewed / update: find the matching application by company (and title when given)
    note = f"LinkedIn: application viewed {day}" if event["kind"] == "viewed" \
        else f"LinkedIn: application update {day}, read the email"
    want_title = event.get("title", "").lower()
    matches = [j for j in job_store.load_jobs()
               if str(j["Company"]).strip().lower() == company.lower()
               and (not want_title or str(j["Job title"]).strip().lower() == want_title)]
    for j in matches:
        job_store.update_job(j["Job ID"], **{"Notes": _add_note(j, note)})
    return f"{event['kind']} at {company}: {len(matches)} tracker row(s) noted"


# ---------- the agent's steps ----------

def extract_jobs_from_email(email: dict) -> list[AlertJob]:
    body = email_to_text(email["html"], email["text"])
    result = ask_structured(
        model=config.SCRAPER_MODEL,
        system=(
            "You extract job listings from job-alert emails (Duunitori, LinkedIn). "
            "Return every distinct job in the email. Ignore ads, 'jobs you may like' "
            "settings links, unsubscribe links and footer text. Never invent jobs or links.\n\n"
            + FINNISH_RULES
        ),
        prompt=f"From: {email['from']}\nSubject: {email['subject']}\n\n{body}",
        schema=AlertJobs,
        effort="low",
    )
    return result.jobs


def check_posting(job: AlertJob, posting: str) -> PostingCheck:
    return ask_structured(
        model=config.SCRAPER_MODEL,
        system="You read one job posting and report the facts asked for. " + FINNISH_RULES,
        prompt=(
            f"Job: {job.title} at {job.company} ({job.location})\n\n"
            f"Posting text:\n{posting}"
        ),
        schema=PostingCheck,
        effort="low",
    )


def run(days: int = None, max_emails: int = 100, log=print) -> dict:
    """Scan Gmail and add new jobs to the tracker. Returns a summary dict."""
    from . import gmail_client  # imported here so offline tests don't need Google libs

    days = days or config.LOOKBACK_DAYS
    query = f"{config.GMAIL_QUERY} newer_than:{days}d"
    processed = _load_state()
    emails = [m for m in gmail_client.search_messages(query, max_emails) if m["id"] not in processed]
    log(f"Found {len(emails)} unread-by-bot alert emails from the last {days} days.")

    new_rows, errors, applications = [], [], []
    for email in emails:
        event = application_event(email)
        if event:
            try:
                applications.append(handle_application_email(email, event))
            except Exception as e:
                errors.append(f"{email['subject']}: {e}")
                continue
            log(f"  {email['subject'][:70]!r}: {applications[-1]}")
            processed.add(email["id"])
            continue
        try:
            jobs = extract_jobs_from_email(email)
        except Exception as e:  # keep going if one email fails
            errors.append(f"{email['subject']}: {e}")
            continue
        log(f"  {email['subject'][:70]!r}: {len(jobs)} jobs")
        known = job_store.known_ids() | {r["Job ID"] for r in new_rows}
        for job in jobs:
            link = clean_link(job.link)
            job_id = job_store.make_job_id(link, job.title, job.company)
            if job_id in known:
                continue
            known.add(job_id)
            row = {
                "Job ID": job_id,
                "Job title": job.title,
                "Company": job.company,
                "Location": job.location,
                "Deadline": job.deadline,
                "Field": job.field,
                "Finnish required": job.finnish_required,
                "Finnish evidence": job.finnish_evidence,
                "Source": source_of(email["from"]),
                "Link": link,
                "Email date": email["date"],
            }
            if config.FETCH_JOB_PAGES and link:
                posting = fetch_posting_text(link)
                if len(posting) > 300:
                    (DESC_DIR / f"{job_id}.txt").write_text(posting, encoding="utf-8")
                    try:
                        chk = check_posting(job, posting)
                        row["Finnish required"] = chk.finnish_required
                        row["Finnish evidence"] = chk.finnish_evidence
                        row["Deadline"] = chk.deadline or row["Deadline"]
                        row["Field"] = chk.field or row["Field"]
                        row["Location"] = row["Location"] or chk.location
                    except Exception as e:
                        errors.append(f"{job.title}: {e}")
            new_rows.append(row)
        processed.add(email["id"])

    added = job_store.add_jobs(new_rows)
    _save_state(processed)
    counts = {v: sum(1 for r in added if r["Finnish required"] == v) for v in job_store.FINNISH_VALUES}
    summary = {
        "emails_read": len(emails),
        "new_jobs": len(added),
        "finnish_breakdown": counts,
        "new_job_list": [
            {k: r[k] for k in ("Job ID", "Job title", "Company", "Location", "Finnish required", "Deadline")}
            for r in added
        ],
        "applications": applications,
        "errors": errors,
        "tracker": str(config.JOBS_XLSX),
    }
    log(f"Added {len(added)} new jobs to {config.JOBS_XLSX}. Finnish: {counts}")
    return summary
