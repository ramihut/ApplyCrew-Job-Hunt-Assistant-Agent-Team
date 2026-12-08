"""Sub-agent 1: reads Duunitori and LinkedIn job-alert emails from Gmail,
pulls out each job, checks whether Finnish is required, and adds new jobs to
the Excel tracker."""

import json
import re
from dataclasses import dataclass
from typing import Literal
from urllib.parse import parse_qs, urlparse, urlunparse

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
    level: str = Field(description="Seniority: Internship, Entry level, Associate, Mid-Senior level, Director, "
                       "Executive, or empty if the posting does not make it clear.")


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


HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
                  "Chrome/120 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9,fi;q=0.8",
}
LINKEDIN_GUEST = "https://www.linkedin.com/jobs-guest/jobs/api/jobPosting/{}"


@dataclass
class Posting:
    """What one job page tells us. Empty strings when the page did not say."""
    text: str = ""
    level: str = ""          # LinkedIn "Seniority level", e.g. "Entry level"
    apply_link: str = ""     # company's own job page when known, else the posting link
    how_to_apply: str = ""   # "Company site", "Easy Apply", "Via LinkedIn Apply button", ...


def linkedin_job_id(url: str) -> str:
    m = re.search(r"linkedin\.com/(?:comm/)?jobs(?:-guest/jobs/api/jobPosting|/view)/(\d+)", url or "")
    return m.group(1) if m else ""


def _get(url: str) -> str:
    try:
        r = requests.get(url, timeout=20, headers=HEADERS)
    except requests.RequestException:
        return ""
    return r.text if r.status_code == 200 else ""


def _text_of(node) -> str:
    return re.sub(r"\n{2,}", "\n", node.get_text("\n", strip=True))[:20000]


def _external_apply_url(soup, html: str) -> str:
    """LinkedIn hides the company's apply URL in <code id="applyUrl"><!--"..."--></code>."""
    raw = ""
    code = soup.select_one("code#applyUrl")
    if code is not None:
        raw = code.decode_contents()
    else:
        m = re.search(r'"(https://www\.linkedin\.com/jobs/view/externalApply/[^"]+)"', html)
        raw = m.group(1) if m else ""
    m = re.search(r'https?://[^"\s<>]+', raw.replace("&amp;", "&"))
    if not m:
        return ""
    url = m.group(0)
    target = parse_qs(urlparse(url).query).get("url")
    return target[0] if target else url


def parse_linkedin_posting(html: str, link: str = "") -> Posting:
    soup = BeautifulSoup(html, "html.parser")
    desc = soup.select_one(".show-more-less-html__markup") or soup.select_one(".description__text")
    if desc is None:
        return Posting()
    level = ""
    for item in soup.select(".description__job-criteria-item"):
        head = item.select_one(".description__job-criteria-subheader")
        val = item.select_one(".description__job-criteria-text")
        if head and val and "seniority" in head.get_text().lower():
            level = val.get_text(" ", strip=True)
    external = _external_apply_url(soup, html)
    if external:
        apply_link, how = external, "Company site"
    else:
        apply_link = link
        how = "Easy Apply" if "easy apply" in html.lower() else "Via LinkedIn Apply button"
    return Posting(text=_text_of(desc), level=level, apply_link=apply_link, how_to_apply=how)


APPLY_WORDS = ("apply", "hae ", "hakemaan", "jätä hakemus", "siirry hakemaan", "ansök")


def parse_generic_posting(html: str, link: str) -> Posting:
    soup = BeautifulSoup(html, "html.parser")
    apply_link = ""
    for a in soup.find_all("a", href=True):
        label = (a.get_text(" ", strip=True) + " ").lower()
        href = a["href"]
        if href.startswith("http") and any(w in label for w in APPLY_WORDS):
            apply_link = href
            break
    for tag in soup(["script", "style", "nav", "footer", "header", "noscript"]):
        tag.decompose()
    main = soup.select_one(".description") or soup.select_one("main") or soup.body or soup
    if apply_link and urlparse(apply_link).netloc != urlparse(link).netloc:
        how = "Company site"
    else:
        apply_link = apply_link or link
        how = "Via Duunitori" if "duunitori.fi" in link else "See posting"
    return Posting(text=_text_of(main), apply_link=apply_link, how_to_apply=how)


def fetch_posting(url: str) -> Posting:
    """Best effort: download the job page. LinkedIn jobs are read through the public guest
    endpoint (no login wall), with the normal job page as a fallback."""
    if not url:
        return Posting()
    job_id = linkedin_job_id(url)
    if job_id:
        link = f"https://www.linkedin.com/jobs/view/{job_id}/"
        for page in (LINKEDIN_GUEST.format(job_id), link):
            html = _get(page)
            if html:
                posting = parse_linkedin_posting(html, link)
                if posting.text:
                    return posting
        return Posting()
    html = _get(url)
    return parse_generic_posting(html, url) if html else Posting()


def fetch_posting_text(url: str) -> str:
    return fetch_posting(url).text


LEVEL_KEEP = {"internship", "entry level", "associate"}
LEVEL_DROP = {"mid-senior level", "director", "executive"}
JUNIOR_TITLE = re.compile(r"trainee|intern|harjoittelij|junior|graduate|summer job|kesätyö", re.I)
SENIOR_TITLE = re.compile(r"\b(senior|sr\.?|lead|manager|head|principal|director|chief|vp)\b|päällikkö|johtaja", re.I)
YEARS = re.compile(r"(\d{1,2})\s*\+?\s*(?:[-–]\s*\d{1,2}\s*)?\+?\s*(?:years?|yrs|vuo(?:si|tta|den))", re.I)


def years_required(text: str) -> int:
    """Largest 'N years ... experience' figure in the posting (0 if none)."""
    best = 0
    for m in YEARS.finditer(text or ""):
        # look only inside the same sentence
        tail = re.split(r"[.!?\n]", text[m.end():m.end() + 60])[0].lower()
        head = re.split(r"[.!?\n]", text[max(0, m.start() - 40):m.start()])[-1].lower()
        if "experience" in tail or "kokemus" in tail or "experience" in head or "kokemus" in head:
            best = max(best, int(m.group(1)))
    return best


def level_allowed(title: str, level: str = "", text: str = "", rule: str = None) -> bool:
    """Runbook step 3c. True when the job passes the level filter."""
    rule = (rule or config.LEVEL_FILTER).lower()
    if rule in ("", "off", "none", "all"):
        return True
    if JUNIOR_TITLE.search(title or ""):
        return True
    lvl = (level or "").strip().lower()
    if lvl in LEVEL_DROP or SENIOR_TITLE.search(title or ""):
        return False
    if years_required(text) >= 3:
        return False
    return True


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


def _default_how(link: str) -> str:
    if "linkedin.com" in link:
        return "Via LinkedIn Apply button"
    if "duunitori.fi" in link:
        return "Via Duunitori"
    return "See posting" if link else ""


def run(days: int = None, max_emails: int = 100, log=print) -> dict:
    """Scan Gmail and add new jobs to the tracker. Returns a summary dict."""
    from . import gmail_client  # imported here so offline tests don't need Google libs

    days = days or config.LOOKBACK_DAYS
    query = f"{config.GMAIL_QUERY} newer_than:{days}d"
    processed = _load_state()
    emails = [m for m in gmail_client.search_messages(query, max_emails) if m["id"] not in processed]
    log(f"Found {len(emails)} unread-by-bot alert emails from the last {days} days.")

    known = job_store.known_ids()
    new_rows, errors, skipped_level = [], [], []
    for email in emails:
        try:
            jobs = extract_jobs_from_email(email)
        except Exception as e:  # keep going if one email fails
            errors.append(f"{email['subject']}: {e}")
            continue
        log(f"  {email['subject'][:70]!r}: {len(jobs)} jobs")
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
            row["Apply link"] = link
            row["How to apply"] = _default_how(link)
            posting = fetch_posting(link) if config.FETCH_JOB_PAGES and link else Posting()
            if posting.apply_link:
                row["Apply link"] = posting.apply_link
                row["How to apply"] = posting.how_to_apply
            row["Level"] = posting.level
            if len(posting.text) > 300:
                (DESC_DIR / f"{job_id}.txt").write_text(posting.text, encoding="utf-8")
                try:
                    chk = check_posting(job, posting.text)
                    row["Finnish required"] = chk.finnish_required
                    row["Finnish evidence"] = chk.finnish_evidence
                    row["Deadline"] = chk.deadline or row["Deadline"]
                    row["Field"] = chk.field or row["Field"]
                    row["Location"] = row["Location"] or chk.location
                    row["Level"] = row["Level"] or chk.level
                except Exception as e:
                    errors.append(f"{job.title}: {e}")
            if not level_allowed(job.title, row["Level"], posting.text):
                skipped_level.append(f"{job.title} - {job.company} ({row['Level'] or 'title'})")
                continue
            new_rows.append(row)
        processed.add(email["id"])

    added = job_store.add_jobs(new_rows)
    _save_state(processed)
    counts = {v: sum(1 for r in added if r["Finnish required"] == v) for v in job_store.FINNISH_VALUES}
    summary = {
        "emails_read": len(emails),
        "new_jobs": len(added),
        "finnish_breakdown": counts,
        "skipped_for_level": len(skipped_level),
        "skipped_for_level_list": skipped_level[:30],
        "new_job_list": [
            {k: r[k] for k in ("Job ID", "Job title", "Company", "Location", "Finnish required", "Deadline")}
            for r in added
        ],
        "errors": errors,
        "tracker": str(config.JOBS_XLSX),
    }
    log(f"Added {len(added)} new jobs to {config.JOBS_XLSX}. Finnish: {counts}. "
        f"Skipped for level: {len(skipped_level)}")
    return summary
