"""Settings for the job-hunt bot. Values come from a .env file next to main.py
(copy .env.example to .env) or from real environment variables."""

import os
from pathlib import Path

from dotenv import load_dotenv

ROOT = Path(__file__).resolve().parent.parent
load_dotenv(ROOT / ".env")


def _path(name: str, default: str) -> Path:
    p = Path(os.getenv(name, default)).expanduser()
    return p if p.is_absolute() else ROOT / p


# Claude models. The orchestrator plans; the sub-agents do extraction and writing.
MODEL = os.getenv("AUTOBOT_MODEL", "claude-opus-5-5")
SCRAPER_MODEL = os.getenv("AUTOBOT_SCRAPER_MODEL", MODEL)
TAILOR_MODEL = os.getenv("AUTOBOT_TAILOR_MODEL", MODEL)

# Files
JOBS_XLSX = _path("AUTOBOT_JOBS_XLSX", "data/jobs.xlsx")
DATA_DIR = _path("AUTOBOT_DATA_DIR", "data")
CV_DIR = _path("AUTOBOT_CV_DIR", "cv")
OUTPUT_DIR = _path("AUTOBOT_OUTPUT_DIR", "output")
GMAIL_CREDENTIALS = _path("AUTOBOT_GMAIL_CREDENTIALS", "credentials.json")
GMAIL_TOKEN = _path("AUTOBOT_GMAIL_TOKEN", "token.json")

# Your CV library: a folder of past CVs and cover letters, ideally sorted into
# category subfolders (e.g. CV/Data, CV/Marketing). The tailor agent reads
# the most recent ones from the matching category as its source material.
CV_LIBRARY_DIR = _path("AUTOBOT_CV_LIBRARY", os.getenv("AUTOBOT_CV_DIR", "cv"))
# Where each job's application folder is created. Set it to the same folder as
# the library to keep the layout <library>\<Category>\2026 Company Role dd.mm.yyyy
APPLICATIONS_DIR = _path("AUTOBOT_APPLICATIONS_DIR", os.getenv("AUTOBOT_OUTPUT_DIR", "output"))
# Optional file with your own tailoring rules (e.g. copied from your "Tailor CV" project).
TAILOR_INSTRUCTIONS = _path("AUTOBOT_TAILOR_INSTRUCTIONS", "cv/tailor_instructions.md")
CANDIDATE_NAME = os.getenv("AUTOBOT_CANDIDATE_NAME", "").strip()
# Library subfolders that never hold CVs.
CV_LIBRARY_SKIP = {s.strip().lower() for s in os.getenv(
    "AUTOBOT_CV_LIBRARY_SKIP", "Auto-Apply,Certificates,Portfolio-Website,Certificate").split(",")}

# Gmail account the bot reads (you sign in to it once in the browser).
GMAIL_ACCOUNT = os.getenv("AUTOBOT_GMAIL_ACCOUNT", "").strip().lower()

# Gmail search
LOOKBACK_DAYS = int(os.getenv("AUTOBOT_LOOKBACK_DAYS", "7"))
GMAIL_QUERY = os.getenv(
    "AUTOBOT_GMAIL_QUERY",
    "(from:duunitori.fi OR from:jobalerts-noreply@linkedin.com "
    "OR from:jobs-noreply@linkedin.com OR from:jobs-listings@linkedin.com)",
)

# Fetch each job's own page to read the full description (better Finnish detection).
FETCH_JOB_PAGES = os.getenv("AUTOBOT_FETCH_JOB_PAGES", "true").lower() == "true"

# Level filter (runbook step 3c). "junior" keeps internship / entry level / associate roles and
# titles with trainee, intern, junior, graduate; it drops Mid-Senior, Senior, Lead, Manager, Head,
# Principal and postings asking for 3+ years. Dropped jobs are counted, not added. "off" keeps all.
LEVEL_FILTER = os.getenv("AUTOBOT_LEVEL_FILTER", "junior").strip().lower()

# After Rosie drafts a CV, Steve reviews it like an HR screener (runbook step 5b).
REVIEW_CVS = os.getenv("AUTOBOT_REVIEW_CVS", "true").lower() == "true"
# LibreOffice is used to check the CV fits one page. Found on PATH or in the usual install
# folders; set AUTOBOT_SOFFICE to its full path if it lives elsewhere.
SOFFICE = os.getenv("AUTOBOT_SOFFICE", "").strip()
# How many times Rosie may shorten a CV that runs past one page.
MAX_SHORTEN_ATTEMPTS = int(os.getenv("AUTOBOT_MAX_SHORTEN_ATTEMPTS", "2"))

# Language for the tailored CV and cover letter: "auto" follows the job posting.
APPLICATION_LANGUAGE = os.getenv("AUTOBOT_APPLICATION_LANGUAGE", "English")

for d in (DATA_DIR, CV_DIR, APPLICATIONS_DIR, JOBS_XLSX.parent):
    d.mkdir(parents=True, exist_ok=True)
