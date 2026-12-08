# ApplyCrew: a job-hunt assistant agent

A small multi-agent job-hunt assistant built on the Claude API. It reads your **Duunitori** and
**LinkedIn** job-alert emails from Gmail, writes every job into an Excel tracker, flags **whether the
job requires Finnish**, and tailors an ATS-friendly CV and cover letter for each job you can apply to.

🇻🇳 Hướng dẫn tiếng Việt: [HUONG-DAN.md](HUONG-DAN.md)

Two ways to run it:
- **[Option B: no code, no API fee](#option-b-no-code-no-api-fee-run-it-inside-claude)**: Claude runs it for you with the Gmail connector. Best for most people.
- **Option A: Python app**: `python main.py run` on your own computer with your own Claude API key (pay per use). See [Setup](#setup-about-15-minutes-once).

## Option B: no code, no API fee (run it inside Claude)

Claude does all the work for you: it reads your alert emails through the Gmail connector, follows
[`claude-runbook/RUNBOOK.md`](claude-runbook/RUNBOOK.md), and writes the tracker and the CVs. Nothing to
install, no API key. Runs count toward your normal Claude plan usage, with no extra fee.

**What you need:** a paid Claude plan (Pro or higher), a Gmail account, a free GitHub account.

1. **Get job alerts into Gmail.** On LinkedIn, search for the jobs you want and switch on *Job alert*. On
   Duunitori, save a search and turn on *Hakuvahti* (email alerts). Use the same Gmail for both.
2. **Copy this repo.** Sign in to GitHub, open https://github.com/steveho996/ApplyCrew-Job-Hunt-Assistant-Agent-Team and click **Fork** (top right) → **Create fork**.
   You now have your own copy.
3. **Connect Claude to Gmail and GitHub.** On claude.ai open **Settings → Connectors**, connect **Gmail**
   (the account with the alerts). Then connect GitHub at https://claude.ai/connect-github.
4. **Start a project.** Go to https://claude.ai/code, create a new project and add your fork as its
   repository.
5. **Upload your CVs.** Drop 2–5 of your recent CVs and cover letters (.docx or .pdf) into the project
   files. More detail = better tailored CVs. The bot never invents anything that is not in them.
6. **Let Claude set it up.** Paste this message into the project chat:

   > Set up this job bot for me. Read claude-runbook/RUNBOOK.md. Use my uploaded CVs to create
   > cv/cv_fixed_blocks.md and cv/personal_traits.md (show me both to check), and ask me for anything else
   > you need: my Gmail, which jobs I want (titles, junior or senior, cities) and my Finnish level.
   > Keep my personal files in the project files only, never commit them to GitHub. Then do a first run.

7. **Check the first run.** Claude replies with the jobs it found, which ones need Finnish, and a folder
   per job with a tailored CV, cover letter and notes.md. Download them from the project files. Tell Claude
   what to change in plain words ("shorter summary", "only Helsinki jobs").
8. **Put it on a schedule.** Send: *"Run RUNBOOK.md every 2 days at 8:00 and report here."* From then on
   new jobs and CVs appear on their own.
9. **Apply.** Read each CV once (notes.md lists what to verify), open the apply link from the tracker and
   send it yourself.

Tip: if you use the Claude desktop app, you can let Claude save the tracker and CV folders straight into a
folder on your computer.

## Agents

One main agent runs your job search plan and directs two sub-agents:

```
Steve, main agent (orchestrator.py)  ── owns the master plan, decides what to do next
 ├── An, scraper (scraper_agent.py)   ── Gmail alerts (Duunitori, LinkedIn) → data/jobs.xlsx
 │                                       + checks whether each job requires Finnish
 └── Rosie, tailor (tailor_agent.py)  ── your CV library + your rules + the job posting
                                         → one folder per job, e.g. Auto-Apply/Jobs/2026 Acme Data Analyst 15.12.2026/
                                              Your Name - Data Analyst - CV.docx
                                              Your Name - Data Analyst - Cover letter.docx
                                              notes.md
```

## What ends up in the Excel file (`data/jobs.xlsx`)

| Column | Filled by | Notes |
|---|---|---|
| Job ID | bot | Short id you use in commands |
| Job title, Company, Location, Deadline, Field | bot | From the alert email, improved from the job page when it can be read |
| **Finnish required** | bot | `Yes` (red), `Nice to have` (amber), `No` (green), `Unknown` |
| Finnish evidence | bot | The sentence or reason behind the decision |
| Level | bot | LinkedIn's seniority level (Internship, Entry level, Associate, Mid-Senior level...) when the page shows it |
| Apply link, How to apply | bot | The company's own job page when the posting links to it (`Company site`), otherwise the LinkedIn or Duunitori link (`Easy Apply`, `Via LinkedIn Apply button`, `Via Duunitori`) |
| Apply status | you / bot | Dropdown: Not applied, To apply, Applied, Skipped |
| Response status | you | Dropdown: No response, Interview, Offer, Rejected, Ghosted |
| Source, Link, Email date, Added on | bot | |
| Tailored files | bot | Folder with the tailored CV and letter |
| Notes | you | |

A later scrape only adds new rows. It never overwrites the status columns or notes you typed.
Close the file in Excel while the bot runs, or it cannot save.

## The master plan (what `python main.py run` does)

1. Scrape new alert emails into the tracker. Jobs above your level are skipped and counted (see the level filter below).
2. List open jobs.
3. Rank them: Finnish `No` first, then `Nice to have`, `Unknown`, and `Yes` last; sooner deadlines first; expired jobs skipped.
4. Tailor a CV and cover letter for every job that doesn't need Finnish and has no files yet. Steve then reviews each CV like an HR screener (title line, first summary sentence, filler words, JD keywords, action verbs), and the CV is converted to PDF with LibreOffice to check it fits one page. If it doesn't, Rosie shortens it (up to `AUTOBOT_MAX_SHORTEN_ATTEMPTS`, default 2 rounds).
5. Print a short report with Job IDs, apply links and deadlines in the next 3 days.

**Level filter.** `AUTOBOT_LEVEL_FILTER=junior` (the default) keeps Internship, Entry level and Associate roles and titles with trainee, intern, harjoittelija, junior or graduate, and drops Mid-Senior, Senior, Lead, Manager, Head, Principal and postings asking for 3+ years of experience. Set `AUTOBOT_LEVEL_FILTER=off` to keep every level.

**One-page check.** Needs [LibreOffice](https://www.libreoffice.org/) installed. It is found on PATH or in the usual install folder; set `AUTOBOT_SOFFICE` to the full path of `soffice` otherwise. Without it the CV is still written, and `notes.md` says the page count was not checked. Set `AUTOBOT_REVIEW_CVS=false` to skip Steve's review.

`notes.md` in each job folder holds the fit score, top-15 keywords, gaps, change log, ATS audit, page check, Steve's review edits, items to verify and 3 interview questions with answers.

You can change the plan in plain words: `python main.py run "only scrape, don't tailor anything"`, or edit `MASTER_PLAN` in `autobot/orchestrator.py`.

## Setup (about 15 minutes, once)

This is Option A (Python, needs an API key). For the no-code way see Option B above.

You need Python 3.10 or newer.

**1. Install**

```bash
git clone https://github.com/steveho996/ApplyCrew-Job-Hunt-Assistant-Agent-Team.git
cd ApplyCrew-Job-Hunt-Assistant-Agent-Team
python -m venv .venv
# Windows: .venv\Scripts\activate      macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
```

**2. Claude API key**

Create a key at https://platform.claude.com/ (Settings → API keys). Copy `.env.example` to `.env` and paste the key after `ANTHROPIC_API_KEY=`.

**3. Gmail access (read-only)**

1. Go to https://console.cloud.google.com/, create a project (any name).
2. *APIs & Services → Library*: enable **Gmail API**.
3. *APIs & Services → OAuth consent screen*: choose **External**, fill in the app name and your email, and add **your Gmail address** under **Test users** (without this, Google blocks the sign-in).
4. *APIs & Services → Credentials → Create credentials → OAuth client ID*, type **Desktop app**. Download the JSON and save it as `credentials.json` in this folder.
5. Make sure `.env` has `AUTOBOT_GMAIL_ACCOUNT=your.name@gmail.com`. The first `scrape` or `run` opens your browser: pick that account and allow read-only access. Google may warn that the app isn't verified; click *Continue*, since it's your own app. A `token.json` is saved so you don't have to sign in again.
6. If you sign in with a different account by mistake, the bot says so, deletes the token, and asks you to run again. To switch accounts later, delete `token.json`.

The bot only asks for `gmail.readonly`: it cannot send, delete or change mail.

**4. Your CVs and tailoring rules**

The tailor agent learns about you from the CVs and cover letters you already have. In `.env`:

- `AUTOBOT_CV_LIBRARY` points at your CV folder. It expects category subfolders (e.g. Data, Marketing, Other) and picks the one that matches each job's title and field. From that folder it reads your most recent files whose names contain "CV" or "cover letter" (.docx, .pdf). Folders named in `AUTOBOT_CV_LIBRARY_SKIP` are ignored.
- `AUTOBOT_APPLICATIONS_DIR` is where every new job's folder goes, named like `2026 Acme Data Analyst 15.12.2026` (the date is the deadline, or today if none).
- `AUTOBOT_CANDIDATE_NAME` sets the file names (`Your Name - Data Analyst - CV.docx`) and the letter header; `AUTOBOT_CONTACT_LINES` sets the contact block in the letter.
- In `cv/`, copy `cv_fixed_blocks.example.md` → `cv_fixed_blocks.md` and `personal_traits.example.md` → `personal_traits.md`, and fill in your own details. Edit `cv/tailor_instructions.md` to your taste.
- Optional: a master CV at `cv/base_cv.docx` is always read first.

Everything personal (`.env`, `credentials.json`, `token.json`, `cv/*` except the examples, `data/`, `output/`, `.xlsx`, `.docx`, `.pdf`) is in `.gitignore`, so it stays on your computer if you fork this repo.

The agent only reorders and rewords what is in your documents, never invents experience, and lists gaps and the source files it used in `notes.md`.

**5. Check it works (no API calls)**

```bash
python -m pytest -q tests
```

## Daily use

```bash
python main.py run                      # main agent runs the whole plan
python main.py chat                     # talk to it: "show jobs without Finnish", "tailor 3fa9c01b2e"
python main.py scrape --days 14         # only the scraper sub-agent
python main.py list --no-finnish --open # jobs you can apply to without Finnish
python main.py tailor 3fa9c01b2e --extra "stress my warehouse experience"
python main.py status 3fa9c01b2e --apply Applied
python main.py status 3fa9c01b2e --response Interview
```

### Run it automatically every morning

- **Windows**: Task Scheduler → Create Basic Task → Daily → Action "Start a program":
  Program `C:\path\to\ApplyCrew-Job-Hunt-Assistant-Agent-Team\.venv\Scripts\python.exe`, arguments `main.py run`, "Start in" `C:\path\to\ApplyCrew-Job-Hunt-Assistant-Agent-Team`.
- **macOS / Linux**: `crontab -e` and add
  `0 8 * * * cd /path/to/ApplyCrew-Job-Hunt-Assistant-Agent-Team && .venv/bin/python main.py run >> data/run.log 2>&1`

## How the Finnish check works

1. The scraper reads each alert email and lists the jobs in it.
2. For each new job it downloads the public job page (Duunitori pages, and for LinkedIn the guest address `https://www.linkedin.com/jobs-guest/jobs/api/jobPosting/<ID>`, which needs no login, with the normal job page as a fallback) and asks Claude to decide, using rules such as "sujuva suomen kielen taito" → `Yes`, "katsotaan eduksi" → `Nice to have`, English posting with no Finnish requirement → `No`.
3. If the page can't be downloaded (LinkedIn sometimes blocks it), the decision is based on the email alone and is often `Unknown`. Check those by hand.

Set `AUTOBOT_FETCH_JOB_PAGES=false` in `.env` to skip page downloads.

## Cost and privacy

- Uses Claude Opus 5.5 (`claude-opus-5-5`) for all three agents. A typical daily run (a few alert emails, 10 to 30 new jobs, 3 tailored applications) costs roughly $0.50 to $2 in API usage, mostly from reading job pages. You can set a cheaper model for the scraper with `AUTOBOT_SCRAPER_MODEL=claude-haiku-5-5` in `.env`.
- Email text and your CV are sent to the Claude API to be processed; nothing else leaves your computer. Your Excel file, CV and outputs stay local.
- If Claude declines a request on safety grounds, the request is retried automatically on a fallback model (server-side fallbacks are switched on in `autobot/llm.py`).

## Files

```
main.py                    command line
autobot/config.py          settings (.env)
autobot/orchestrator.py    main agent + master plan
autobot/scraper_agent.py   sub-agent 1: Gmail → Excel + Finnish check
autobot/tailor_agent.py    sub-agent 2: CV + cover letter, one folder per job
autobot/gmail_client.py    Gmail API (read-only OAuth)
autobot/job_store.py       Excel tracker
autobot/llm.py             Claude client
autobot/ats_docx.py        one-page ATS-friendly CV / letter .docx renderer
cv/tailor_instructions.md  tailoring rules (generic; edit them)
cv/*.example.md            templates for your fixed CV blocks and personal traits
claude-runbook/            run the same plan inside Claude with the Gmail connector
tests/test_offline.py      tests with Gmail and Claude faked
```

## License

MIT, see [LICENSE](LICENSE).
