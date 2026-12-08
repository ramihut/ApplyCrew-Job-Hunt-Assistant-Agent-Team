"""Offline tests: no Gmail or Claude calls (both are faked). Run: python -m pytest -q"""
import os, sys, tempfile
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

    def fake_ask(model, system, prompt, schema, **kw):
        assert "Power BI" in prompt and "Dear Rovio team" in prompt and "should be ignored" not in prompt
        assert prompt.index("Power BI") < prompt.index("SEO")  # job's category comes first
        return tailor_agent.TailoredApplication(candidate_name="Jane Doe",
            cv_markdown="# Jane Doe\n## Skills\n- **Python**\n- SQL", cover_letter="Dear Wolt,\n\nHello.\n\nJane Doe",
            match_summary="Good fit.", matched_keywords=["Python"], gaps=["Tableau"], match_score=70)
    monkeypatch.setattr(tailor_agent, "ask_structured", fake_ask)
    jid = next(j["Job ID"] for j in job_store.load_jobs() if j["Company"] == "Wolt")
    r = tailor_agent.run(jid, log=lambda *a: None)
    folder = Path(r["folder"])
    assert folder.parent == lib / "Auto-Apply" / "Jobs"
    assert folder.name.startswith("20") and "Wolt Data Analyst" in folder.name
    assert (folder / "Jane Doe - Data Analyst - CV.docx").exists()
    assert (folder / "Jane Doe - Data Analyst - Cover letter.docx").exists()
    assert job_store.get_job(jid)["Tailored files"] == str(folder)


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


APPLIED_TEXT = """Your application was sent to White Marketing

Graphic AND Motion Designer for Digital Advertising
White Marketing
Spain
View job: https://www.linkedin.com/comm/jobs/view/4494480884/?trackingId=x

Applied on November 26, 2026
View similar jobs you may be interested in

Brand Designer
Zero
Helsinki
View job: https://www.linkedin.com/comm/jobs/view/4489973411/?trackingId=y
"""


def test_application_emails_mark_applied(monkeypatch):
    import types
    tracker = tmp / "applied.xlsx"
    monkeypatch.setattr(config, "JOBS_XLSX", tracker)
    monkeypatch.setattr(scraper_agent, "STATE_FILE", tmp / "applied_state.json")
    li = "LinkedIn <jobs-noreply@linkedin.com>"
    fake_gmail = types.SimpleNamespace(search_messages=lambda q, n: [
        {"id": "a1", "from": li, "subject": "Rami, your application was sent to White Marketing",
         "date": "2026-11-26", "html": "", "text": APPLIED_TEXT},
        {"id": "a2", "from": li, "subject": "Your application was viewed by White Marketing",
         "date": "2026-11-30", "html": "", "text": "footer only"},
    ])
    monkeypatch.setitem(sys.modules, "autobot.gmail_client", fake_gmail)
    import autobot
    monkeypatch.setattr(autobot, "gmail_client", fake_gmail, raising=False)
    monkeypatch.setattr(scraper_agent, "ask_structured",
                        lambda *a, **k: (_ for _ in ()).throw(AssertionError("no LLM for these")))

    assert scraper_agent.application_event({"from": li, "subject": "Data Analyst: Wolt"}) is None
    s = scraper_agent.run(days=7, log=lambda *a: None)
    assert not s["errors"], s["errors"]
    assert len(s["applications"]) == 2
    jobs = job_store.load_jobs()
    assert len(jobs) == 1  # the "similar jobs" in a confirmation are not added
    j = jobs[0]
    assert j["Job title"] == "Graphic AND Motion Designer for Digital Advertising"
    assert j["Apply status"] == "Applied"
    assert "applied 2026-11-26" in j["Notes"] and "viewed 2026-11-30" in j["Notes"]
