"""Sub-agent 2: writes a CV and cover letter tailored to one job.

Source material:
  - your CV library (AUTOBOT_CV_LIBRARY, e.g. C:\\Users\\you\\CV): the most recent CVs and cover
    letters from the category folder that fits the job (Data, Marketing, Restaurant, ...),
  - cv/base_cv.* if you keep a master CV there,
  - cv/tailor_instructions.md: your own tailoring rules (e.g. from your "Tailor CV" project).

Output: one folder per job, e.g.
  <applications dir>\\2026 Acme Data Analyst 15.12.2026\\
      Your Name - Data Analyst - CV.docx
      Your Name - Data Analyst - Cover letter.docx
      notes.md

It only rearranges, rewords and emphasises facts already in your documents. It never
adds experience, skills or degrees you do not have; gaps are listed in notes.md.
"""

import re
from difflib import SequenceMatcher
from datetime import date, datetime
from pathlib import Path

from docx import Document
from docx.shared import Pt
from pydantic import BaseModel, Field

from . import config, job_store
from .llm import ask_structured
from .scraper_agent import DESC_DIR, fetch_posting_text


class InterviewQA(BaseModel):
    question: str
    answer: str = Field(description="Short model answer using only facts from the candidate's documents.")


class TailoredApplication(BaseModel):
    candidate_name: str = Field(description="Candidate's name exactly as on the CVs.")
    cv_markdown: str = Field(
        description="Full tailored one-page CV in simple Markdown: '# Name', '## Section', '- bullet', **bold**."
    )
    cover_letter: str = Field(description="Cover letter as plain paragraphs separated by blank lines.")
    match_summary: str = Field(description="2-4 sentences: how well the candidate fits this job.")
    matched_keywords: list[str]
    top_keywords: list[str] = Field(description="The posting's 15 most important keywords, in its own wording.")
    gaps: list[str] = Field(description="Requirements in the posting the CV does not show.")
    match_score: int = Field(description="0-100 honest fit estimate.")
    change_log: list[str] = Field(description="What was reordered, reworded or cut compared with the source CVs.")
    ats_audit: list[str] = Field(description="ATS checks done: headings, date format, one column, keywords present.")
    items_to_verify: list[str] = Field(description="Claims the candidate should double-check before sending.")
    interview_qa: list[InterviewQA] = Field(description="3 likely interview questions with short answers.")


class CVReview(BaseModel):
    cv_markdown: str = Field(description="The CV after your edits, same Markdown format. Unchanged if it was fine.")
    edits: list[str] = Field(description="Each edit you made and why, one line each. Empty if none.")
    verdict: str = Field(description="One sentence: would this CV pass a 6-second HR scan for this job?")


class ShorterCV(BaseModel):
    cv_markdown: str = Field(description="The shortened CV, same Markdown format.")
    cuts: list[str] = Field(description="What you removed or compressed, one line each.")


SYSTEM = """You are Rosie, a careful career coach who tailors a candidate's CV and cover letter to one job.

You get several of the candidate's earlier CVs and cover letters. Together they are the
source of truth about the candidate. Take the strongest, most relevant material from them.

Rules:
- Use ONLY facts found in the candidate's documents. Never invent employers, dates, titles,
  degrees, skills, certificates, numbers or language levels. You may reorder, shorten,
  regroup and reword. If two documents disagree, use the most recent one.
- Put the experience and skills most relevant to this job first, and mirror the posting's
  key terms where the documents truthfully support them (helps ATS screening).
- Follow the layout and section order of the candidate's most recent CV.
- The CV must fit on ONE page: one column, no tables, images or text boxes, standard
  headings. Keep the contact details from the most recent CV.
- Cover letter: 250-350 words, addressed to the company, specific to the role, no clichés,
  no claims beyond the documents. Match the tone of the candidate's earlier letters.
  Sign with the candidate's name.
- Be honest about the candidate's Finnish level exactly as the documents state it.
- List real gaps in "gaps" instead of hiding them."""

REVIEW_SYSTEM = """You are Steve, the lead agent, reviewing a CV that Rosie tailored for one job.
Read it like an HR screener doing a 6-second scan, then fix what fails:
- The title line and the first summary sentence name the role and the candidate's 2-3 strongest
  matches for this job.
- No filler words ("hard-working", "passionate", "dynamic", "results-driven", "team player").
- The posting's keywords appear in the posting's own wording, but only where the candidate's
  documents back them up.
- Bullets start with strong action verbs and keep their numbers.
- It still fits on one page: never make it longer.
Never add facts that are not in the candidate's documents. Keep the Markdown format and any
fixed blocks exactly. If the CV already passes, return it unchanged with no edits."""

SHORTEN_SYSTEM = """You shorten a tailored CV so it fits on one printed page. Keep the header, the
contact line, the title line and every employer, title and date. Cut or merge the bullets and skills
least relevant to the job first, then shorten long sentences. Never add anything new. Keep the
Markdown format and any fixed blocks exactly."""

DOC_SUFFIXES = (".docx", ".pdf", ".md", ".txt")
CATEGORY_KEYWORDS = {
    "data": ["data", "analyst", "analytics", "bi ", "business intelligence", "sql", "power bi",
             "insight", "reporting", "controller", "pricing", "financ", "cost analyst"],
    "marketing": ["marketing", "social media", "content", "brand", "media", "seo", "growth",
                  "communication", "campaign", "ad ", "advertising"],
    "restaurant": ["restaurant", "kitchen", "cook", "chef", "burger", "food", "ravintola", "kokki"],
    "waiter": ["waiter", "waitress", "server", "front house", "front of house", "tarjoilija", "barista"],
}


# ---------- reading documents ----------

def read_document(p: Path) -> str:
    if p.suffix.lower() == ".docx":
        doc = Document(p)
        parts = [para.text for para in doc.paragraphs]
        for table in doc.tables:
            for row in table.rows:
                parts.append(" | ".join(c.text for c in row.cells))
        return "\n".join(parts)
    if p.suffix.lower() == ".pdf":
        from pypdf import PdfReader

        return "\n".join(page.extract_text() or "" for page in PdfReader(p).pages)
    return p.read_text(encoding="utf-8", errors="replace")


def _kind(p: Path) -> str | None:
    n = p.stem.lower().replace("_", " ").replace("-", " ")
    if "cover" in n or "letter" in n or "hakemus" in n:
        return "cover"
    if re.search(r"\b(cv|resume|ansioluettelo)\b", n) or "cv" in n:
        return "cv"
    return None


def library_categories() -> list[Path]:
    lib = config.CV_LIBRARY_DIR
    if not lib.exists():
        return []
    return [d for d in lib.iterdir() if d.is_dir() and d.name.lower() not in config.CV_LIBRARY_SKIP
            and not d.name.startswith(".")]


def pick_category(job: dict) -> Path | None:
    """Choose the library subfolder that fits the job (Data, Marketing, ...)."""
    cats = library_categories()
    if not cats:
        return None
    text = f" {job.get('Job title', '')} {job.get('Field', '')} ".lower()
    best, best_score = None, 0
    for d in cats:
        words = CATEGORY_KEYWORDS.get(d.name.lower(), [d.name.lower()])
        score = sum(text.count(w) for w in words)
        if score > best_score:
            best, best_score = d, score
    if best:
        return best
    other = [d for d in cats if d.name.lower() == "other"]
    return other[0] if other else None


def _docs_in(folder: Path) -> list[Path]:
    out = []
    for p in folder.rglob("*"):
        if p.is_file() and p.suffix.lower() in DOC_SUFFIXES and not p.name.startswith(("~$", ".")):
            if _kind(p):
                out.append(p)
    return sorted(out, key=lambda p: p.stat().st_mtime, reverse=True)


def _skipped(p: Path) -> bool:
    """True for files inside library folders that never hold CVs (Certificates, ...)."""
    try:
        rel = p.relative_to(config.CV_LIBRARY_DIR)
    except ValueError:
        return False
    return any(part.lower() in config.CV_LIBRARY_SKIP for part in rel.parts[:-1])


def gather_source_documents(category: Path | None, max_cvs: int = 4, max_letters: int = 2,
                            max_chars: int = 60000) -> list[tuple[Path, str]]:
    """Most recent CVs and cover letters: base CV first, then the job's category, then the rest."""
    chosen: list[Path] = []
    for name in ("base_cv.md", "base_cv.txt", "base_cv.docx", "base_cv.pdf"):
        if (config.CV_DIR / name).exists():
            chosen.append(config.CV_DIR / name)
            break
    pools = []
    if category:
        pools.append(_docs_in(category))
    pools.append(_docs_in(config.CV_LIBRARY_DIR) if config.CV_LIBRARY_DIR.exists() else [])
    seen_text, cvs, letters, out, total = set(), 0, 0, [], 0
    for pool in pools:
        for p in pool:
            if _skipped(p):
                continue
            k = _kind(p)
            if (k == "cv" and cvs >= max_cvs) or (k == "cover" and letters >= max_letters):
                continue
            if p not in chosen:
                chosen.append(p)
                cvs += k == "cv"
                letters += k == "cover"
    for p in chosen:
        try:
            text = read_document(p).strip()
        except Exception:
            continue
        key = re.sub(r"[^a-z0-9]", "", text.lower())[:3000]
        # skip near-duplicates, such as the PDF export of a .docx
        if not text or any(SequenceMatcher(None, key, k).quick_ratio() > 0.97
                           and SequenceMatcher(None, key, k).ratio() > 0.9 for k in seen_text):
            continue
        seen_text.add(key)
        if total + len(text) > max_chars:
            break
        total += len(text)
        out.append((p, text))
    if not out:
        raise FileNotFoundError(
            f"No CVs found. Put CVs/cover letters in {config.CV_LIBRARY_DIR} "
            f"(file names containing 'CV' or 'cover letter'), or a cv/base_cv.docx."
        )
    return out


def load_instructions() -> str:
    p = config.TAILOR_INSTRUCTIONS
    if not p.exists():
        return ""
    return re.sub(r"<!--.*?-->", "", p.read_text(encoding="utf-8"), flags=re.S).strip()


# ---------- writing .docx ----------

def _add_runs(paragraph, text: str) -> None:
    for i, chunk in enumerate(re.split(r"\*\*", text)):
        run = paragraph.add_run(chunk)
        run.bold = i % 2 == 1


def markdown_to_docx(md: str, path: Path) -> None:
    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)
    for line in md.splitlines():
        s = line.strip()
        if not s:
            continue
        if s.startswith("### "):
            doc.add_heading(s[4:], level=3)
        elif s.startswith("## "):
            doc.add_heading(s[3:], level=2)
        elif s.startswith("# "):
            doc.add_heading(s[2:], level=1)
        elif s.startswith(("- ", "* ", "• ")):
            _add_runs(doc.add_paragraph(style="List Bullet"), s[2:])
        else:
            _add_runs(doc.add_paragraph(), s)
    doc.save(path)


def text_to_docx(text: str, path: Path) -> None:
    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)
    for para in re.split(r"\n\s*\n", text.strip()):
        doc.add_paragraph(para.strip())
    doc.save(path)


def _safe(s: str, limit: int = 60) -> str:
    """Make text safe for a Windows file or folder name."""
    s = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', " ", str(s))
    return re.sub(r"\s+", " ", s).strip(" .")[:limit] or "job"


def _folder_date(job: dict) -> str:
    for fmt in ("%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(str(job.get("Deadline", ""))[:10], fmt).strftime("%d.%m.%Y")
        except ValueError:
            pass
    return date.today().strftime("%d.%m.%Y")


def application_folder(job: dict, category: Path | None) -> Path:
    """<applications>/<year> <Company> <Job title> <dd.mm.yyyy> (one flat folder, AUTOBOT_APPLICATIONS_DIR)."""
    d = _folder_date(job)
    return config.APPLICATIONS_DIR / _safe(f"{d[-4:]} {job['Company']} {job['Job title']} {d}", 120)


# ---------- the agent's main step ----------

def job_description(job: dict) -> str:
    cached = DESC_DIR / f"{job['Job ID']}.txt"
    if cached.exists():
        return cached.read_text(encoding="utf-8")
    text = fetch_posting_text(job.get("Link", ""))
    if text:
        cached.write_text(text, encoding="utf-8")
    return text


def run(job_id: str, extra_instructions: str = "", log=print) -> dict:
    job = job_store.get_job(job_id)
    if not job:
        raise KeyError(f"No job with id {job_id} in the tracker.")
    category = pick_category(job)
    sources = gather_source_documents(category)
    posting = job_description(job)
    if not posting:
        log("Could not download the job posting; tailoring from the title and tracker fields only.")

    language = config.APPLICATION_LANGUAGE
    lang_rule = (
        "Write in the same language as the job posting."
        if language.lower() == "auto"
        else f"Write the CV and cover letter in {language}."
    )
    docs = "\n\n".join(
        f'<document name="{p.name}" folder="{p.parent.name}" modified="{date.fromtimestamp(p.stat().st_mtime)}">\n{t}\n</document>'
        for p, t in sources
    )
    own_rules = load_instructions()
    system = SYSTEM + (f"\n\nThe candidate's own tailoring rules (follow them):\n{own_rules}" if own_rules else "")
    prompt = f"""<job>
Title: {job['Job title']}
Company: {job['Company']}
Location: {job['Location']}
Field: {job['Field']}
Finnish required: {job['Finnish required']}
Posting:
{posting or '(not available)'}
</job>

<candidate_documents>
{docs}
</candidate_documents>

{lang_rule}
{extra_instructions}"""

    log(f"Tailoring CV and cover letter for {job['Job title']} at {job['Company']} "
        f"using {len(sources)} of your documents{f' from {category.name}' if category else ''}...")
    fixed = config.CV_DIR / "cv_fixed_blocks.md"
    if fixed.exists():
        system += ("\n\nFORMAT: write cv_markdown in the user's ATS template. Follow these rules and copy the "
                   "fixed blocks exactly:\n" + fixed.read_text(encoding="utf-8") +
                   "\nThe cover letter is plain paragraphs: salutation, 3-4 paragraphs, then 'Best regards,' and the name. "
                   "No header, date or contact lines (they are added automatically).")
    traits = config.CV_DIR / "personal_traits.md"
    if traits.exists():
        system += ("\n\nPERSONAL TRAITS: the Professional Summary has ONE sentence on the candidate's personal "
                   "characteristics that fit this job and company, using only traits from this list:\n"
                   + traits.read_text(encoding="utf-8"))
    app = ask_structured(
        model=config.TAILOR_MODEL, system=system, prompt=prompt, schema=TailoredApplication, effort="high"
    )

    cv_md = app.cv_markdown
    review = None
    if config.REVIEW_CVS:
        log("Steve is reviewing the CV like an HR screener...")
        review = review_cv(job, posting, cv_md, docs)
        cv_md = review.cv_markdown or cv_md

    folder = application_folder(job, category)
    folder.mkdir(parents=True, exist_ok=True)
    name = _safe(config.CANDIDATE_NAME or app.candidate_name or "CV", 40)
    role = _safe(job["Job title"], 50)
    cv_path = folder / f"{name} - {role} - CV.docx"
    letter_path = folder / f"{name} - {role} - Cover letter.docx"
    from .ats_docx import letter_to_docx
    cv_md, pages, cuts = fit_one_page(cv_md, cv_path, job, log=log)
    letter_to_docx(app.cover_letter, letter_path, role=job["Job title"])
    (folder / "notes.md").write_text(
        render_notes(job, app, review, pages, cuts, sources), encoding="utf-8")
    status = job["Apply status"] if job["Apply status"] not in ("", "Not applied") else "To apply"
    job_store.update_job(job_id, **{"Tailored files": str(folder), "Apply status": status})
    log(f"Saved to {folder}")
    return {
        "job_id": job_id,
        "folder": str(folder),
        "cv": cv_path.name,
        "cover_letter": letter_path.name,
        "match_score": app.match_score,
        "match_summary": app.match_summary,
        "gaps": app.gaps,
        "cv_pages": pages,
        "review_edits": review.edits if review else [],
        "sources": [str(p) for p, _ in sources],
    }


# ---------- review and one-page check ----------

def review_cv(job: dict, posting: str, cv_markdown: str, docs: str) -> CVReview:
    """Runbook step 5b: Steve checks the CV as an HR screener would and fixes what fails."""
    system = REVIEW_SYSTEM
    fixed = config.CV_DIR / "cv_fixed_blocks.md"
    if fixed.exists():
        system += "\n\nFixed blocks and format rules to keep:\n" + fixed.read_text(encoding="utf-8")
    return ask_structured(
        model=config.MODEL,
        system=system,
        prompt=(f"<job>\nTitle: {job['Job title']}\nCompany: {job['Company']}\nPosting:\n"
                f"{posting or '(not available)'}\n</job>\n\n<candidate_documents>\n{docs}\n"
                f"</candidate_documents>\n\n<cv_to_review>\n{cv_markdown}\n</cv_to_review>"),
        schema=CVReview,
        effort="medium",
    )


def fit_one_page(cv_markdown: str, cv_path: Path, job: dict, log=print) -> tuple[str, int | None, list[str]]:
    """Render the CV and, while it runs past one page, ask Rosie to shorten it.
    Returns the final Markdown, its page count (None if it could not be measured) and the cuts made."""
    from .ats_docx import cv_markdown_to_docx, page_count

    cuts: list[str] = []
    for attempt in range(config.MAX_SHORTEN_ATTEMPTS + 1):
        cv_markdown_to_docx(cv_markdown, cv_path)
        pages = page_count(cv_path)
        if pages is None:
            log("Could not check the page count (LibreOffice not found); check the CV by eye.")
            return cv_markdown, None, cuts
        if pages <= 1 or attempt == config.MAX_SHORTEN_ATTEMPTS:
            if pages > 1:
                log(f"The CV is still {pages} pages after {attempt} shortening rounds; trim it by hand.")
            return cv_markdown, pages, cuts
        log(f"The CV runs to {pages} pages; shortening it...")
        short = ask_structured(
            model=config.TAILOR_MODEL,
            system=SHORTEN_SYSTEM,
            prompt=(f"Job: {job['Job title']} at {job['Company']}\n"
                    f"The CV below prints on {pages} pages. Make it fit on one.\n\n{cv_markdown}"),
            schema=ShorterCV,
            effort="medium",
        )
        cv_markdown = short.cv_markdown
        cuts += short.cuts
    return cv_markdown, pages, cuts


def _bullets(items) -> str:
    return "".join(f"- {i}\n" for i in items) or "- (none)\n"


def render_notes(job: dict, app: TailoredApplication, review: CVReview | None, pages: int | None,
                 cuts: list[str], sources: list[tuple[Path, str]]) -> str:
    if pages is None:
        page_line = "Not checked (LibreOffice not found). Open the CV and make sure it fits one page."
    elif pages <= 1:
        page_line = "Fits on one page."
    else:
        page_line = f"WARNING: still {pages} pages. Trim it by hand before sending."
    review_part = (
        f"Verdict: {review.verdict}\n\n" + _bullets(review.edits) if review else "Review step turned off.\n"
    )
    qa = "".join(f"**Q: {q.question}**\n\n{q.answer}\n\n" for q in app.interview_qa) or "(none)\n"
    return (
        f"# {job['Job title']} at {job['Company']}\n\n"
        f"Link: {job['Link']}\n\n"
        f"Apply: {job.get('Apply link') or job['Link']} ({job.get('How to apply') or 'see posting'})\n\n"
        f"Level: {job.get('Level') or 'not stated'}\n\n"
        f"Finnish required: {job['Finnish required']} ({job['Finnish evidence']})\n\n"
        f"Match score: {app.match_score}/100\n\n{app.match_summary}\n\n"
        f"## Top keywords\n" + _bullets(app.top_keywords)
        + "\n## Matched keywords\n" + _bullets(app.matched_keywords)
        + "\n## Gaps to prepare for\n" + _bullets(app.gaps)
        + "\n## Change log\n" + _bullets(app.change_log)
        + "\n## ATS audit\n" + _bullets(app.ats_audit)
        + f"\nPage check: {page_line}\n"
        + ("\n## Cut to fit one page\n" + _bullets(cuts) if cuts else "")
        + "\n## Steve's review\n" + review_part
        + "\n## Items to verify\n" + _bullets(app.items_to_verify)
        + "\n## Interview questions\n\n" + qa
        + "## Source documents used\n" + _bullets(p for p, _ in sources)
    )
