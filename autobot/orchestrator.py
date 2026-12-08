"""Main agent: owns the master plan and directs the two sub-agents.

  Orchestrator (Claude)
    ├── Scraper agent  -> Gmail alerts -> data/jobs.xlsx (+ Finnish check)
    └── Tailor agent   -> base CV + job posting -> output/<job>/CV.docx, Cover_letter.docx

Claude decides which tool to call next; each tool runs one sub-agent or reads/updates
the tracker.
"""

import json
from datetime import date

from . import config, job_store, scraper_agent, tailor_agent
from .llm import FALLBACK_BETA, client

MASTER_PLAN = """You are Steve, the lead agent of a personal job-hunt assistant. Your sub-agents are An (scrapes job alerts) and Rosie (tailors CVs and cover letters); call them by name in reports. You run a personal job-hunt assistant for a job seeker in Finland.
You manage two sub-agents through tools and keep the Excel tracker accurate.

MASTER PLAN (the default run, when the user just says "run" or "daily run"):
1. Call scrape_new_jobs to read new Duunitori and LinkedIn alert emails into the tracker.
2. Call list_jobs to see what is open (Apply status "Not applied" or "To apply").
3. {level_rule}Rank the open jobs for the user. Put jobs where Finnish is "No" first, then "Nice to have",
   then "Unknown"; "Yes" last unless the user says they speak Finnish. Within a group, sooner
   deadlines first. Skip jobs whose deadline has passed.
4. Tailor applications (tailor_application) only for jobs the user picked, or, on a default run,
   for every open job where Finnish is "No" or "Nice to have", no files exist yet
   ("Tailored files" empty) and the deadline has not passed. The tool also runs your own HR-screener
   review of each CV and checks it fits one page; mention any CV that is still over one page.
5. Finish with a short report: new jobs found (and how many were skipped for level), how many need
   Finnish, what you tailored and where the files are (with the apply link and how to apply),
   deadlines in the next 3 days, and which jobs to look at next.

Other requests: follow the user's instruction using the same tools, e.g. "mark job X as applied",
"show me jobs without Finnish", "tailor job X and stress my Python experience".

Rules:
- Never claim a job needs or does not need Finnish unless the tracker says so.
- Never mark a job Applied unless the user says they applied.
- Keep the final report short and plain, with Job IDs so the user can refer to them."""

LEVEL_RULES = {
    "junior": ("The scraper already drops jobs above junior level. If an older row is clearly above "
               "junior (Mid-Senior, Senior, Lead, Manager, Head, Principal or 3+ years), skip it too. "),
}


def master_plan() -> str:
    return MASTER_PLAN.replace("{level_rule}", LEVEL_RULES.get(config.LEVEL_FILTER, ""))

TOOLS = [
    {
        "name": "scrape_new_jobs",
        "description": "Run the Gmail scraper sub-agent: read new Duunitori/LinkedIn job-alert emails, "
        "extract jobs, decide whether Finnish is required, and add new jobs to the Excel tracker. "
        "Returns counts and the list of new jobs.",
        "input_schema": {
            "type": "object",
            "properties": {"days": {"type": "integer", "description": "How many days back to search. Default 7."}},
            "required": [],
            "additionalProperties": False,
        },
    },
    {
        "name": "list_jobs",
        "description": "Read jobs from the Excel tracker, optionally filtered.",
        "input_schema": {
            "type": "object",
            "properties": {
                "apply_status": {"type": "string", "description": "Filter, e.g. 'Not applied', 'Applied'. Empty = all."},
                "finnish_required": {"type": "string", "description": "Filter: Yes, Nice to have, No, Unknown. Empty = all."},
                "limit": {"type": "integer", "description": "Max rows, default 40."},
            },
            "required": [],
            "additionalProperties": False,
        },
    },
    {
        "name": "tailor_application",
        "description": "Run the CV/cover-letter sub-agent for one job. Rosie drafts, you (Steve) review the "
        "CV as an HR screener, and the CV is shortened until it fits one page. Writes the CV, cover letter "
        "and notes.md into a new folder for that job and records the folder in the tracker. Returns "
        "cv_pages (null if it could not be measured) and your review edits.",
        "input_schema": {
            "type": "object",
            "properties": {
                "job_id": {"type": "string"},
                "extra_instructions": {"type": "string", "description": "Optional wishes from the user, e.g. 'stress Python'."},
            },
            "required": ["job_id"],
            "additionalProperties": False,
        },
    },
    {
        "name": "update_job_status",
        "description": "Update a job's Apply status, Response status and/or Notes in the tracker.",
        "input_schema": {
            "type": "object",
            "properties": {
                "job_id": {"type": "string"},
                "apply_status": {"type": "string", "enum": [""] + job_store.APPLY_VALUES},
                "response_status": {"type": "string", "enum": [""] + job_store.RESPONSE_VALUES},
                "notes": {"type": "string"},
            },
            "required": ["job_id"],
            "additionalProperties": False,
        },
    },
]


def _list_jobs(apply_status: str = "", finnish_required: str = "", limit: int = 40) -> dict:
    jobs = job_store.load_jobs()
    if apply_status:
        jobs = [j for j in jobs if str(j["Apply status"]).lower() == apply_status.lower()]
    if finnish_required:
        jobs = [j for j in jobs if str(j["Finnish required"]).lower() == finnish_required.lower()]
    keep = ("Job ID", "Job title", "Company", "Location", "Deadline", "Field", "Level",
            "Finnish required", "Apply status", "Response status", "Apply link", "How to apply",
            "Tailored files")
    return {"today": date.today().isoformat(), "count": len(jobs),
            "jobs": [{k: str(j[k]) for k in keep} for j in jobs[:limit]]}


def _update(job_id: str, apply_status: str = "", response_status: str = "", notes: str = "") -> dict:
    fields = {}
    if apply_status:
        fields["Apply status"] = apply_status
    if response_status:
        fields["Response status"] = response_status
    if notes:
        fields["Notes"] = notes
    row = job_store.update_job(job_id, **fields)
    return {"updated": job_id, **{k: str(v) for k, v in row.items() if k in fields or k == "Job title"}}


def run_tool(name: str, args: dict, log=print) -> str:
    log(f"[orchestrator] -> {name} {json.dumps(args, ensure_ascii=False)}")
    if name == "scrape_new_jobs":
        result = scraper_agent.run(days=args.get("days"), log=log)
    elif name == "list_jobs":
        result = _list_jobs(**args)
    elif name == "tailor_application":
        result = tailor_agent.run(args["job_id"], args.get("extra_instructions", ""), log=log)
    elif name == "update_job_status":
        result = _update(**args)
    else:
        raise ValueError(f"Unknown tool {name}")
    return json.dumps(result, ensure_ascii=False, default=str)


def chat_turn(messages: list, log=print, max_steps: int = 30) -> str:
    """Run the agent loop until Claude answers without calling a tool."""
    for _ in range(max_steps):
        response = client.beta.messages.create(
            model=config.MODEL,
            max_tokens=16000,
            system=master_plan(),
            tools=TOOLS,
            messages=messages,
            thinking={"type": "adaptive"},
            output_config={"effort": "high"},
            betas=[FALLBACK_BETA],
            fallbacks="default",
        )
        messages.append({"role": "assistant", "content": response.content})

        if response.stop_reason == "refusal":
            return "Claude declined this request."
        if response.stop_reason == "pause_turn":
            continue
        tool_uses = [b for b in response.content if b.type == "tool_use"]
        if response.stop_reason != "tool_use" or not tool_uses:
            return "\n".join(b.text for b in response.content if b.type == "text").strip()

        results = []
        for tu in tool_uses:
            try:
                content, is_error = run_tool(tu.name, tu.input, log), False
            except Exception as e:  # report the failure to Claude so it can adapt
                content, is_error = f"{type(e).__name__}: {e}", True
                log(f"[orchestrator] {tu.name} failed: {content}")
            results.append({"type": "tool_result", "tool_use_id": tu.id, "content": content, "is_error": is_error})
        messages.append({"role": "user", "content": results})
    return "Stopped: too many steps in one turn."


def run_plan(instruction: str = "Run the daily master plan.", log=print) -> str:
    return chat_turn([{"role": "user", "content": instruction}], log=log)


def interactive(log=print) -> None:
    print("Job-hunt assistant. Type a request (or 'run' for the daily plan, 'quit' to exit).")
    messages: list = []
    while True:
        try:
            text = input("\nyou> ").strip()
        except (EOFError, KeyboardInterrupt):
            break
        if text.lower() in ("quit", "exit", "q"):
            break
        if not text:
            continue
        if text.lower() == "run":
            text = "Run the daily master plan."
        messages.append({"role": "user", "content": text})
        print("\nassistant> " + chat_turn(messages, log=log))
