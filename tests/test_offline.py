"""Offline tests: no Gmail or Claude calls (both are faked). Run: python -m pytest -q"""
import os, shutil, sys, tempfile

import pytest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
os.environ.setdefault("ANTHROPIC_API_KEY", "test")
tmp = Path(tempfile.mkdtemp())
os.environ["AUTOBOT_JOBS_XLSX"] = str(tmp / "jobs.xlsx")
os.environ["AUTOBOT_DATA_DIR"] = str(tmp / "data")
os.environ["AUTOBOT_OUTPUT_DIR"] = str(tmp / "out")
os.environ["AUTOBOT_CV_DIR"] = str(tmp / "cv")
os.environ["AUTOBOT_FETCH_JOB_PAGES"] = "false"

from autobot import job_store, scraper_agent, tailor_agent, orchestrator, config  # noqa: E402

LINKEDIN_HTML = """<html><body><table>
<tr><td><a href="https://www.linkedin.com/comm/jobs/view/4012345678/?trackingId=abc&refId=x">Data Analyst</a></td></tr>
<tr><td>Wolt · Helsinki, Uusimaa, Finland</td></tr>
<tr><td><a href="https://www.linkedin.com/comm/jobs/alerts?x=1">Manage alerts</a></td></tr>
</table></body></html>"""


def test_clean_link_and_email_text():
    assert scraper_agent.clean_link("https://www.linkedin.com/comm/jobs/view/4012345678/?trk=a") == \
        "https://www.linkedin.com/jobs/view/4012345678/"
    assert scraper_agent.clean_link("https://duunitori.fi/tyopaikat/tyo/abc-123?utm_source=x") == \
        "https://duunitori.fi/tyopaikat/tyo/abc-123"
    text = scraper_agent.email_to_text(LINKEDIN_HTML, "")
    assert "Data Analyst [https://www.linkedin.com/jobs/view/4012345678/]" in text


def test_scrape_end_to_end(monkeypatch):
    import types
    fake_gmail = types.SimpleNamespace(search_messages=lambda q, n: [
        {"id": "m1", "from": "LinkedIn Job Alerts <jobalerts-noreply@linkedin.com>",
         "subject": "Data Analyst: Wolt", "date": "2026-11-28", "html": LINKEDIN_HTML, "text": ""},
        {"id": "m2", "from": "Duunitori <noreply@duunitori.fi>", "subject": "Uudet työpaikat",
         "date": "2026-11-28", "html": "", "text": "Myyjä, K-Market, Tampere https://duunitori.fi/tyopaikat/tyo/myyja-1"},
    ])
    monkeypatch.setitem(sys.modules, "autobot.gmail_client", fake_gmail)
    import autobot
    monkeypatch.setattr(autobot, "gmail_client", fake_gmail, raising=False)

    def fake_ask(model, system, prompt, schema, **kw):
        if "Wolt" in prompt:
            jobs = [scraper_agent.AlertJob(title="Data Analyst", company="Wolt", location="Helsinki",
                    link="https://www.linkedin.com/comm/jobs/view/4012345678/?trackingId=abc", deadline="",
                    field="Data", finnish_required="Unknown", finnish_evidence="Not stated in alert")] * 2
        else:
            jobs = [scraper_agent.AlertJob(title="Myyjä", company="K-Market", location="Tampere",
                    link="https://duunitori.fi/tyopaikat/tyo/myyja-1", deadline="2026-12-15",
                    field="Retail", finnish_required="Yes", finnish_evidence="Posting written in Finnish")]
        return scraper_agent.AlertJobs(jobs=jobs)
    monkeypatch.setattr(scraper_agent, "ask_structured", fake_ask)

    s = scraper_agent.run(days=7, log=lambda *a: None)
    assert s["new_jobs"] == 2  # duplicate in same email collapsed
    assert s["finnish_breakdown"]["Yes"] == 1
    # second run: emails already processed, nothing new
    assert scraper_agent.run(days=7, log=lambda *a: None)["new_jobs"] == 0
    jobs = job_store.load_jobs()
    assert {j["Source"] for j in jobs} == {"LinkedIn", "Duunitori"}
    assert all(j["Apply status"] == "Not applied" for j in jobs)


def test_status_update_and_list_tool():
    jid = job_store.load_jobs()[0]["Job ID"]
    orchestrator.run_tool("update_job_status", {"job_id": jid, "apply_status": "Applied"}, log=lambda *a: None)
    assert job_store.get_job(jid)["Apply status"] == "Applied"
    out = orchestrator._list_jobs(finnish_required="Yes")
    assert out["count"] == 1


def test_tailor(monkeypatch):
    from docx import Document
    lib = tmp / "library"
    (lib / "Data" / "2026 Rovio DA 12.11.2026").mkdir(parents=True)
    (lib / "Marketing").mkdir()
    (lib / "Certificates").mkdir()
    def mk(path, text):
        d = Document(); d.add_paragraph(text); d.save(path)
    mk(lib / "Data" / "2026 Rovio DA 12.11.2026" / "Jane Doe - Data Analyst - CV.docx", "Jane Doe. Skills: Python, SQL, Power BI")
    mk(lib / "Data" / "2026 Rovio DA 12.11.2026" / "Jane Doe - coverletter.docx", "Dear Rovio team")
    mk(lib / "Marketing" / "Jane Doe - Marketing CV.docx", "Jane Doe. Marketing: SEO")
    mk(lib / "Certificates" / "CV scan.docx", "should be ignored")
    monkeypatch.setattr(config, "CV_LIBRARY_DIR", lib)
    monkeypatch.setattr(config, "APPLICATIONS_DIR", lib / "Auto-Apply" / "Jobs")
    monkeypatch.setattr(config, "CANDIDATE_NAME", "")

    calls = []

    def fake_ask(model, system, prompt, schema, **kw):
        calls.append(schema.__name__)
        if schema is tailor_agent.CVReview:
            assert "HR screener" in system and "<cv_to_review>" in prompt and "Power BI" in prompt
            return tailor_agent.CVReview(cv_markdown="# Jane Doe\n### Data Analyst\n## Skills\n- **Python**\n- SQL\n- extra line",
                                         edits=["Added the JD title line"], verdict="Passes.")
        if schema is tailor_agent.ShorterCV:
            assert "Data Analyst" in prompt and "2 pages" in prompt
            return tailor_agent.ShorterCV(cv_markdown="# Jane Doe\n### Data Analyst\n## Skills\n- **Python**",
                                          cuts=["Dropped SQL line"])
        assert "Power BI" in prompt and "Dear Rovio team" in prompt and "should be ignored" not in prompt
        assert prompt.index("Power BI") < prompt.index("SEO")  # job's category comes first
        assert "ONE page" in system
        return tailor_agent.TailoredApplication(candidate_name="Jane Doe",
            cv_markdown="# Jane Doe\n## Skills\n- **Python**\n- SQL", cover_letter="Dear Wolt,\n\nHello.\n\nJane Doe",
            match_summary="Good fit.", matched_keywords=["Python"], top_keywords=["Python", "SQL"], gaps=["Tableau"],
            match_score=70, change_log=["Moved Python first"], ats_audit=["Standard headings"],
            items_to_verify=["Power BI level"],
            interview_qa=[tailor_agent.InterviewQA(question="Why Wolt?", answer="Data culture.")])
    monkeypatch.setattr(tailor_agent, "ask_structured", fake_ask)
    # first render is 2 pages, the shortened one fits
    from autobot import ats_docx
    from docx import Document as D
    monkeypatch.setattr(ats_docx, "page_count",
                        lambda p: 2 if "extra line" in "\n".join(x.text for x in D(p).paragraphs) else 1)
    jid = next(j["Job ID"] for j in job_store.load_jobs() if j["Company"] == "Wolt")
    r = tailor_agent.run(jid, log=lambda *a: None)
    assert calls == ["TailoredApplication", "CVReview", "ShorterCV"]
    assert r["cv_pages"] == 1 and r["review_edits"] == ["Added the JD title line"]
    folder = Path(r["folder"])
    assert folder.parent == lib / "Auto-Apply" / "Jobs"
    assert folder.name.startswith("20") and "Wolt Data Analyst" in folder.name
    assert (folder / "Jane Doe - Data Analyst - CV.docx").exists()
    assert (folder / "Jane Doe - Data Analyst - Cover letter.docx").exists()
    assert job_store.get_job(jid)["Tailored files"] == str(folder)
    cv_text = "\n".join(p.text for p in Document(folder / "Jane Doe - Data Analyst - CV.docx").paragraphs)
    assert "extra line" not in cv_text and "Data Analyst" in cv_text  # reviewed, then shortened
    notes = (folder / "notes.md").read_text(encoding="utf-8")
    for part in ("## Top keywords", "## Change log", "## ATS audit", "Page check: Fits on one page",
                 "Dropped SQL line", "## Steve's review", "Added the JD title line", "## Items to verify",
                 "Why Wolt?"):
        assert part in notes, part


def test_request_shape(monkeypatch):
    """The orchestrator's request is accepted by the installed SDK (stops before the network)."""
    import httpx2 as httpx
    seen = {}
    def handler(request):
        import json
        seen.update(json.loads(request.content))
        seen["beta"] = request.headers.get("anthropic-beta")
        return httpx.Response(200, json={"id": "msg_1", "type": "message", "role": "assistant",
            "model": "claude-opus-5-5", "content": [{"type": "text", "text": "Done."}],
            "stop_reason": "end_turn", "stop_sequence": None,
            "usage": {"input_tokens": 1, "output_tokens": 1}})
    import anthropic
    fake = anthropic.Anthropic(api_key="x", http_client=httpx.Client(transport=httpx.MockTransport(handler)))
    monkeypatch.setattr(orchestrator, "client", fake)
    assert orchestrator.run_plan("hi", log=lambda *a: None) == "Done."
    assert seen["fallbacks"] == "default" and "server-side-fallback" in seen["beta"]
    assert seen["thinking"] == {"type": "adaptive"} and len(seen["tools"]) == 4


# ---------- runbook behaviours: guest endpoint, apply link, level, one-page check ----------

GUEST_HTML = """<html><body>
<section class="description"><div class="show-more-less-html__markup">
We are looking for a Junior Data Analyst. English is our working language. %s
</div></section>
<ul class="description__job-criteria-list">
 <li class="description__job-criteria-item"><h3 class="description__job-criteria-subheader">Seniority level</h3>
  <span class="description__job-criteria-text">%s</span></li>
 <li class="description__job-criteria-item"><h3 class="description__job-criteria-subheader">Employment type</h3>
  <span class="description__job-criteria-text">Full-time</span></li>
</ul>
%s
</body></html>"""
APPLY_CODE = ('<code id="applyUrl" style="display: none"><!--"https://www.linkedin.com/jobs/view/externalApply/'
              '4012345678?url=https%3A%2F%2Fwolt%2Eteamtailor%2Ecom%2Fjobs%2F123&amp;urlHash=x"--></code>')


class FakeResp:
    def __init__(self, status, text=""):
        self.status_code, self.text = status, text


def test_linkedin_uses_guest_endpoint(monkeypatch):
    seen = []

    def fake_get(url, **kw):
        seen.append(url)
        return FakeResp(200, GUEST_HTML % ("x" * 400, "Entry level", APPLY_CODE))
    monkeypatch.setattr(scraper_agent.requests, "get", fake_get)
    p = scraper_agent.fetch_posting("https://www.linkedin.com/comm/jobs/view/4012345678/?trk=abc")
    assert seen == ["https://www.linkedin.com/jobs-guest/jobs/api/jobPosting/4012345678"]
    assert "Junior Data Analyst" in p.text and "Full-time" not in p.text
    assert p.level == "Entry level"
    assert p.apply_link == "https://wolt.teamtailor.com/jobs/123" and p.how_to_apply == "Company site"


def test_linkedin_falls_back_to_view_page_and_linkedin_apply(monkeypatch):
    seen = []

    def fake_get(url, **kw):
        seen.append(url)
        if "jobs-guest" in url:
            return FakeResp(429)
        return FakeResp(200, GUEST_HTML % ("", "Associate", "<button>Easy Apply</button>"))
    monkeypatch.setattr(scraper_agent.requests, "get", fake_get)
    p = scraper_agent.fetch_posting("https://www.linkedin.com/jobs/view/4012345678/")
    assert seen[1] == "https://www.linkedin.com/jobs/view/4012345678/"
    assert p.apply_link == "https://www.linkedin.com/jobs/view/4012345678/" and p.how_to_apply == "Easy Apply"
    assert p.level == "Associate"


def test_duunitori_apply_link(monkeypatch):
    html = ('<html><body><main><h1>Myyjä</h1><p>Hae paikkaa.</p>'
            '<a href="https://k-ryhma.rekrytointi.com/job/55">Siirry hakemaan</a></main></body></html>')
    monkeypatch.setattr(scraper_agent.requests, "get", lambda url, **kw: FakeResp(200, html))
    p = scraper_agent.fetch_posting("https://duunitori.fi/tyopaikat/tyo/myyja-1")
    assert p.apply_link == "https://k-ryhma.rekrytointi.com/job/55" and p.how_to_apply == "Company site"
    monkeypatch.setattr(scraper_agent.requests, "get",
                        lambda url, **kw: FakeResp(200, "<main><p>Myyjä</p></main>"))
    p = scraper_agent.fetch_posting("https://duunitori.fi/tyopaikat/tyo/myyja-1")
    assert p.apply_link == "https://duunitori.fi/tyopaikat/tyo/myyja-1" and p.how_to_apply == "Via Duunitori"


def test_level_filter():
    ok = scraper_agent.level_allowed
    assert ok("Data Analyst", "Entry level", rule="junior")
    assert ok("Junior Developer", "Mid-Senior level", rule="junior")  # junior title wins
    assert ok("Harjoittelija, talous", "", rule="junior")
    assert not ok("Senior Data Analyst", "", rule="junior")
    assert not ok("Marketing Manager", "", rule="junior")
    assert not ok("Data Analyst", "Mid-Senior level", rule="junior")
    assert not ok("Data Analyst", "", "You have 3+ years of experience with SQL.", rule="junior")
    assert not ok("Analyytikko", "", "Edellytämme vähintään 5 vuoden kokemusta.", rule="junior")
    assert ok("Data Analyst", "", "Founded 10 years ago. 1-2 years of experience is a plus.", rule="junior")
    assert ok("Senior Data Analyst", "Director", rule="off")


def test_scrape_fills_apply_link_level_and_skips_senior(monkeypatch):
    import types
    jobs_html = {"4000000001": ("Junior Data Analyst", "Entry level", APPLY_CODE),
                 "4000000002": ("Senior Data Engineer", "Mid-Senior level", "")}
    fake_gmail = types.SimpleNamespace(search_messages=lambda q, n: [
        {"id": "m9", "from": "jobalerts-noreply@linkedin.com", "subject": "New jobs: Nokia",
         "date": "2026-12-01", "html": "", "text": "jobs"}])
    monkeypatch.setitem(sys.modules, "autobot.gmail_client", fake_gmail)
    import autobot
    monkeypatch.setattr(autobot, "gmail_client", fake_gmail, raising=False)
    monkeypatch.setattr(config, "FETCH_JOB_PAGES", True)
    monkeypatch.setattr(config, "LEVEL_FILTER", "junior")

    def fake_get(url, **kw):
        assert "jobs-guest" in url
        title, level, extra = jobs_html[url.rsplit("/", 1)[1]]
        return FakeResp(200, GUEST_HTML % (title + " " + "y" * 400, level, extra))
    monkeypatch.setattr(scraper_agent.requests, "get", fake_get)

    def fake_ask(model, system, prompt, schema, **kw):
        if schema is scraper_agent.AlertJobs:
            return scraper_agent.AlertJobs(jobs=[
                scraper_agent.AlertJob(title=t, company="Nokia", location="Espoo",
                    link=f"https://www.linkedin.com/comm/jobs/view/{i}/", deadline="", field="Data",
                    finnish_required="Unknown", finnish_evidence="Not stated")
                for i, (t, _, _) in jobs_html.items()])
        return scraper_agent.PostingCheck(finnish_required="No", finnish_evidence="English is our working language",
                                          deadline="2026-12-20", field="Data", location="Espoo", level="")
    monkeypatch.setattr(scraper_agent, "ask_structured", fake_ask)

    s = scraper_agent.run(days=7, log=lambda *a: None)
    assert s["new_jobs"] == 1 and s["skipped_for_level"] == 1
    row = next(j for j in job_store.load_jobs() if j["Company"] == "Nokia")
    assert row["Job title"] == "Junior Data Analyst" and row["Level"] == "Entry level"
    assert row["Apply link"] == "https://wolt.teamtailor.com/jobs/123" and row["How to apply"] == "Company site"
    assert row["Finnish required"] == "No" and row["Deadline"] == "2026-12-20"


def test_master_plan_follows_level_setting(monkeypatch):
    monkeypatch.setattr(config, "LEVEL_FILTER", "junior")
    assert "above junior" in orchestrator.master_plan()
    monkeypatch.setattr(config, "LEVEL_FILTER", "off")
    assert "junior" not in orchestrator.master_plan() and "{level_rule}" not in orchestrator.master_plan()


def test_page_count_without_libreoffice(monkeypatch, tmp_path):
    from autobot import ats_docx
    monkeypatch.setattr(ats_docx, "find_soffice", lambda: None)
    assert ats_docx.page_count(tmp_path / "x.docx") is None


@pytest.mark.skipif(not (shutil.which("soffice") or shutil.which("libreoffice")), reason="LibreOffice not installed")
def test_page_count_real(tmp_path):
    from autobot import ats_docx
    short = tmp_path / "short.docx"
    ats_docx.cv_markdown_to_docx("# Jane Doe\n## Skills\n- Python", short)
    long = tmp_path / "long.docx"
    ats_docx.cv_markdown_to_docx("# Jane Doe\n## Experience\n" + "\n".join(f"- Bullet {i} " + "word " * 40
                                                                               for i in range(80)), long)
    assert ats_docx.page_count(short) == 1
    assert ats_docx.page_count(long) > 1
