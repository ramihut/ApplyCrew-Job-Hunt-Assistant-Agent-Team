# Runbook: run the job bot inside Claude (no Python setup)

Instead of running `main.py` on your computer, you can let Claude run the same plan with the
**Gmail connector** (signed in to the account that gets your job alerts) and a scheduled task.
Paste this file into a Claude project (or keep it in the project files) and schedule a prompt like
"Follow RUNBOOK.md" every 2 days.

Agents: **Steve** = lead agent (runs this plan, reviews, reports), **An** = job crawler (steps 2-4),
**Rosie** = CV / cover letter tailor (step 5). Rename them if you like.

## Fill in first (if anything is missing, ask the user in the chat and save the answer)
- Gmail account with the alerts: `<your.name@gmail.com>`
- CV library (read only): `<path to your CV folder, with category subfolders such as Data, Marketing>`
- Tracker: `<path>/jobs.xlsx` (columns as in `autobot/job_store.py`)
- Application folders: `<path>/Auto-Apply/Jobs`
- Your files: `cv/cv_fixed_blocks.md`, `cv/personal_traits.md`, `cv/tailor_instructions.md` (on first setup, build the first two from the uploaded CVs and show them to the user). Keep personal files out of git.
- Do you speak Finnish? `<yes/no>`. If yes, Finnish-required jobs are added and tailored like any
  other job, and the Finnish column is information only.
- State files kept next to this runbook: `state/last_run.txt`, `state/processed_emails.txt`,
  `state/removed_jobs.txt` (jobs you deleted; never re-add them)

## Steps

1. **Sync the tracker.** Use the latest copy of jobs.xlsx (the one you edit by hand wins).
2. **An: scrape.** Gmail search:
   `(from:duunitori.fi OR from:jobalerts-noreply@linkedin.com OR from:jobs-noreply@linkedin.com) after:<date in last_run.txt, YYYY/MM/DD>`
   Only new mail since the last run. Skip thread IDs in processed_emails.txt. Extract each job: title,
   company, location, LinkedIn job ID from `jobs/view/<ID>` (or the Duunitori link). Skip jobs already in
   the tracker or in removed_jobs.txt. Append the thread IDs to processed_emails.txt and write the
   current UTC time to last_run.txt at the end.
2b. **Application emails are not alerts.** LinkedIn also sends "<Name>, your application was sent to
   <Company>", "Your application was viewed by <Company>" and "Your application to <Title> at <Company>"
   from jobs-noreply. Don't extract jobs from them. For "sent to": take the first `jobs/view/<ID>` job,
   add it if missing and set Apply status to "Applied" with a note "LinkedIn: applied <date>". For
   "viewed" and "application to": add a dated note to that company's row (read the "application to"
   email yourself; it may be a rejection, but only change Response status when it clearly says so).
3. **Finnish check.** Fetch each posting (see `fetch_postings.py`: LinkedIn guest endpoint
   `https://www.linkedin.com/jobs-guest/jobs/api/jobPosting/<ID>`, or the Duunitori page). Decide:
   - Yes: Finnish required/fluent/native, or the posting is written only in Finnish.
   - Nice to have: Finnish (or "a Nordic language") is an advantage.
   - No: English posting with no Finnish requirement, or "Finnish or English" accepted.
   - Unknown: the posting could not be read.
   Quote the deciding sentence in "Finnish evidence". Also fill Deadline (YYYY-MM-DD) and Field.
3b. **Apply link.** Fill "Apply link" and "How to apply". Prefer the company's own job page
   (careers site, Greenhouse, Workday, Teamtailor...); otherwise the LinkedIn link ("Easy Apply" or
   "Via LinkedIn Apply button").
3c. **Level filter (optional).** Example rule: keep Internship / Entry level / Associate and titles with
   trainee, intern, harjoittelija, junior, graduate; drop Mid-Senior, Senior, Lead, Manager, Head,
   Principal or 3+ years required. Count dropped jobs in the report; don't add them.
4. **Add rows** with `job_store.add_jobs` (never overwrite Apply status, Response status or Notes).
   Only add jobs where Finnish is No or Nice to have; report Finnish-required ones as a count.
   If the user speaks Finnish, add every job instead.
5. **Rosie: tailor.** For every new job with Finnish = No or Nice to have (any Finnish value if the
   user speaks Finnish), "Tailored files" empty and
   the deadline not passed:
   - Source material: the newest CVs and cover letters in the matching CV library category folder.
     Never invent facts; only reorder, reword and emphasise.
   - Format: one-page, ATS-friendly (one column, no tables/images/text boxes, standard headings).
     Write the CV as markdown using `cv/cv_fixed_blocks.md`, render with
     `autobot.ats_docx.cv_markdown_to_docx(md, path)` and `letter_to_docx(text, path, role=<job title>)`.
     Check one page with `soffice --headless --convert-to pdf` + `pdfinfo`.
   - Follow `cv/tailor_instructions.md` for content and add ONE personal-trait sentence to the summary,
     using only `cv/personal_traits.md`.
   - Write `<Name> - <Role> - CV.docx`, `<Name> - <Role> - Cover letter.docx` and `notes.md` (fit score,
     gaps, top-15 keywords, change log, ATS audit, items to verify, 3 interview Q&As) into
     `<applications dir>/<year> <Company> <Role> <deadline dd.mm.yyyy>`.
   - Set "Tailored files" to that folder and Apply status to "To apply".
5b. **Steve: review every CV** like an HR screener (6-second scan): title line and first summary
   sentence name the role and 2-3 strongest matches; no filler words; JD keywords in the JD's own
   wording where true; strong action verbs with numbers; still one page. Log edits in notes.md.
6. **Save** the tracker and the tailored files.
7. **Steve: report** in the chat: new jobs found (and how many were skipped for level), how many need
   Finnish, what Rosie tailored and where, deadlines in the next 3 days.
8. **Optional Telegram:** `python telegram_notify.py "report text"` with `TELEGRAM_BOT_TOKEN` set.
