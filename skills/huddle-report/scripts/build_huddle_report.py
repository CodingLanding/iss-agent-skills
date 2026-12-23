#!/usr/bin/env python3
"""Weekly huddle report: reads the ISS pipeline (API v1, read only) and writes
the full report as markdown for the ISS Word builder, plus a snapshot of the
data it was built from so next week's report can say what changed.

Everything the team entered is listed word for word. Nothing is summarised,
reworded or left out; every list carries its count. Standard library only.

    python3 build_huddle_report.py --out-dir <folder> [--state-dir <folder>]
        [--as-of 2026-12-24T12:00] [--meeting-date 2026-12-25]
        [--since 2026-12-17T12:00] [--previous <snapshot.json>]

The pipeline key is the agent's own, read from the environment (ISS_PIPELINE_KEY,
MCP_ISS_PIPELINE_API_KEY, or the name given with --key-env). It is never printed
or written to any file.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from zoneinfo import ZoneInfo

ET = ZoneInfo("America/New_York")
BASE = os.environ.get("ISS_PIPELINE_URL", "https://iss-pipeline.vercel.app").rstrip("/") + "/api/v1"
CUTOFF_WEEKDAY = 3          # Thursday
CUTOFF_HOUR = 12            # midday Eastern
HEALTH_ORDER = ["At risk", "Watch", "On track", "Early stage", "Paused"]
CATEGORY_ORDER = ["Core deal", "Sourcing", "Paused site"]
PRIORITY_LABEL = {"critical": "Critical", "high": "High", "normal": "Normal", "low": "Low"}
STATUS_LABEL = {"todo": "To do", "in_progress": "In progress", "done": "Done"}


# ---------------------------------------------------------------- fetching
def api(path: str, key: str, **params) -> dict:
    q = {k: v for k, v in params.items() if v is not None}
    url = f"{BASE}{path}" + ("?" + urllib.parse.urlencode(q) if q else "")
    req = urllib.request.Request(url, headers={"authorization": f"Bearer {key}", "accept": "application/json"})
    for attempt in range(8):
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                return json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            # The pipeline limits how fast a key may read. Wait as long as it asks, then go on.
            if e.code == 429 and attempt < 7:
                wait = e.headers.get("Retry-After")
                time.sleep(min(max(float(wait) if wait and wait.replace(".", "", 1).isdigit() else 15.0, 1.0), 120.0))
                continue
            raise SystemExit(f"The pipeline answered {e.code} for {path}. Nothing was written.") from None
        except urllib.error.URLError as e:
            raise SystemExit(f"Could not reach the pipeline ({e.reason}). Nothing was written.") from None
    raise SystemExit(f"The pipeline kept refusing {path}. Nothing was written.")


def fetch_all(key: str, since: datetime, today: str) -> dict:
    me = api("/me", key)
    projects = api("/projects", key, today=today)["projects"]
    data = {
        "me": {"name": (me.get("me") or me).get("name"), "role": (me.get("me") or me).get("role")},
        "projects": projects,
        "tasksOpen": api("/tasks", key, status="open", today=today)["tasks"],
        "tasksDone": api("/tasks", key, status="done", today=today)["tasks"],
        "timeline": api("/timeline", key, today=today)["timeline"],
        "pending": api("/pending", key, status="all", today=today)["pending"],
        "decisions": api("/decisions", key, today=today)["decisions"],
        "people": api("/people", key)["people"],
        "notes": {},
        "changes": [],
    }
    for p in projects:
        if not p.get("paused"):
            notes = api(f"/projects/{urllib.parse.quote(p['id'])}/notes", key)["notes"]
            if notes:
                data["notes"][p["id"]] = notes
    # When each active project's status text last changed (its own change history, newest first).
    data["statusChanged"] = {}
    for p in projects:
        if p.get("paused"):
            continue
        before, pages = None, 0
        while pages < 10:
            page = api("/changes", key, project=p["id"], limit=200, before=before)
            pages += 1
            hit = next((c for c in page["changes"] if c.get("entityType") == "project" and (
                c.get("action") == "created" or any((ln or "").startswith("Current status") for ln in (c.get("lines") or [])))), None)
            if hit:
                data["statusChanged"][p["id"]] = {"at": hit["at"], "byName": hit.get("byName") or "", "created": hit.get("action") == "created"}
                break
            before = page.get("nextBefore")
            if not before or not page["changes"]:
                break
    before = None
    since_iso = since.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    while True:
        page = api("/changes", key, since=since_iso, limit=200, before=before)
        data["changes"].extend(page["changes"])
        before = page.get("nextBefore")
        if not before or not page["changes"]:
            break
        if len(data["changes"]) > 20000:
            raise SystemExit("More than 20,000 changes in the window; refusing to continue.")
    return data


# ---------------------------------------------------------------- helpers
def esc(text) -> str:
    """Text the team typed, made safe for the builder: shown exactly as written."""
    s = "" if text is None else str(text)
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    s = re.sub(r"([\\`*_\[\]#|>])", r"\\\1", s)
    return s


def cell(text) -> str:
    s = esc(text).strip()
    s = re.sub(r"\s*\n\s*", " / ", s)
    return s if s else "—"


def para(text) -> list[str]:
    """Free text as paragraphs, one per line the author wrote."""
    out = []
    for line in esc(text).split("\n"):
        line = line.strip()
        if not line:
            continue
        if re.match(r"^(\d+[.)]|[-+])\s", line):
            line = "\\" + line if line[0] in "-+" else re.sub(r"^(\d+)([.)])", r"\1\\\2", line)
        out.append(line)
        out.append("")
    return out


def table(headers: list[str], rows: list[list[str]]) -> list[str]:
    out = ["| " + " | ".join(headers) + " |", "|" + "|".join(["---"] * len(headers)) + "|"]
    out += ["| " + " | ".join(r) + " |" for r in rows]
    out.append("")
    return out


def parse_iso(s: str | None) -> datetime | None:
    if not s:
        return None
    return datetime.fromisoformat(s.replace("Z", "+00:00"))


def fmt_dt(s: str | None) -> str:
    d = parse_iso(s)
    if not d:
        return "—"
    d = d.astimezone(ET)
    return d.strftime("%a %b ") + str(d.day) + d.strftime(", %-I:%M %p")


def fmt_day(d: date | str | None) -> str:
    if not d:
        return "—"
    if isinstance(d, str):
        try:
            d = date.fromisoformat(d[:10])
        except ValueError:
            return d
    return d.strftime("%b ") + str(d.day) + d.strftime(", %Y")


def name_of(x) -> str:
    if not x:
        return ""
    if isinstance(x, dict):
        return x.get("name") or ""
    return str(x)


def money(n) -> str:
    return "—" if n is None else "${:,.0f}".format(n)


def previous_cutoff(as_of: datetime) -> datetime:
    """The most recent Thursday midday (Eastern) at least six hours before as_of."""
    d = as_of.astimezone(ET)
    probe = d - timedelta(hours=6)
    day = probe.date()
    while True:
        c = datetime(day.year, day.month, day.day, CUTOFF_HOUR, 0, tzinfo=ET)
        if day.weekday() == CUTOFF_WEEKDAY and c <= probe:
            return c
        day -= timedelta(days=1)


def next_cutoff(as_of: datetime) -> datetime:
    d = as_of.astimezone(ET)
    day = d.date()
    while True:
        c = datetime(day.year, day.month, day.day, CUTOFF_HOUR, 0, tzinfo=ET)
        if day.weekday() == CUTOFF_WEEKDAY and c > d + timedelta(hours=6):
            return c
        day += timedelta(days=1)


def in_window(iso: str | None, since: datetime, as_of: datetime) -> bool:
    d = parse_iso(iso)
    return bool(d and since <= d <= as_of)


def project_sort_key(p: dict):
    cat = CATEGORY_ORDER.index(p["category"]) if p["category"] in CATEGORY_ORDER else len(CATEGORY_ORDER)
    health = HEALTH_ORDER.index(p["health"]) if p["health"] in HEALTH_ORDER else len(HEALTH_ORDER)
    return (cat, health, p["name"].lower())


def due_text(t: dict) -> str:
    label = t.get("dateLabel") or ""
    if t.get("dueTime") and "·" not in label:
        label += f" {t['dueTime']}"
    if not label:
        return "No date"
    return label + (" (PAST DUE)" if t.get("overdue") else "")


def tl_date(e: dict) -> str:
    label = e.get("dateLabel") or e.get("dateText") or "No date"
    if e.get("time") and "·" not in label:
        label += f" {e['time']}"
    return label + (" (PAST DUE)" if e.get("overdue") else "")


def flags(item: dict) -> str:
    bits = []
    pr = item.get("priority")
    if pr in ("critical", "high"):
        bits.append(PRIORITY_LABEL[pr])
    if item.get("decision"):
        bits.append("Decision")
    return ", ".join(bits)


# ---------------------------------------------------------------- report
def build(data: dict, since: datetime, as_of: datetime, meeting: date, prev: dict | None, keep_main: set[str] | None = None) -> tuple[str, str, dict]:
    today = as_of.astimezone(ET).date()
    horizon = next_cutoff(as_of).date()
    projects = sorted(data["projects"], key=project_sort_key)
    by_id = {p["id"]: p for p in projects}
    active = [p for p in projects if not p.get("paused")]
    paused = [p for p in projects if p.get("paused")]

    def group(items, key="projectId"):
        g: dict[str, list] = {}
        for it in items:
            g.setdefault(it.get(key) or "", []).append(it)
        return g

    tasks_open = group(data["tasksOpen"])
    tasks_done_week = group([t for t in data["tasksDone"] if in_window(t.get("completedAt"), since, as_of)])
    pend_open = group([x for x in data["pending"] if x.get("status") == "open"])
    pend_recv_week = group([x for x in data["pending"] if x.get("status") != "open" and in_window(x.get("receivedAt"), since, as_of)])
    changes = group(data["changes"])
    since_day = since.astimezone(ET).date().isoformat()

    def tl_relevant(e: dict) -> bool:
        if e.get("doneAt"):
            return in_window(e.get("doneAt"), since, as_of)
        d = e.get("date")
        if e.get("type") == "note":
            return bool(d and d >= since_day)
        return True  # every open dated or undated entry: upcoming and past due alike
    timeline = group([e for e in data["timeline"] if tl_relevant(e)])
    tl_done_week = [e for e in data["timeline"] if e.get("doneAt") and in_window(e.get("doneAt"), since, as_of)]

    new_projects = []
    for c in data["changes"]:
        if c.get("entityType") == "project" and c.get("action") == "created" and c.get("projectId") in by_id:
            new_projects.append((c, by_id[c["projectId"]]))
    new_ids = {p["id"] for _, p in new_projects}
    # New sites are gone through at the end of the meeting: active projects added in the period,
    # except any named to stay in the main group (--keep-in-main).
    keep = {k.strip().lower() for k in (keep_main or set()) if k.strip()}
    new_site_ids = {p["id"] for _, p in new_projects if not p.get("paused") and not any(k in p["name"].lower() for k in keep)}
    detail: dict[str, list[str]] = {}

    def status_line(p: dict) -> tuple[bool, str]:
        """(changed in this period, sentence) for a project's status text."""
        sc = data.get("statusChanged", {}).get(p["id"])
        if not sc:
            return False, "STATUS NOT UPDATED in this period. The pipeline's history holds no change to this status."
        how = "written when the project was added" if sc.get("created") else "last changed"
        if in_window(sc["at"], since, as_of):
            return True, f"Status updated in this period: {how} {fmt_dt(sc['at'])} by {esc(sc['byName'])}."
        return False, f"STATUS NOT UPDATED in this period: {how} {fmt_dt(sc['at'])} by {esc(sc['byName'])}."

    def status_short(p: dict) -> str:
        sc = data.get("statusChanged", {}).get(p["id"])
        changed, _ = status_line(p)
        if not sc:
            return "NOT UPDATED (no record)"
        d = parse_iso(sc["at"]).astimezone(ET)
        day = d.strftime("%b ") + str(d.day)
        return day if changed else f"NOT UPDATED (last {day})"

    def updated_this_week(p: dict) -> bool:
        return in_window((p.get("lastUpdated") or {}).get("at"), since, as_of)

    def has_content(p: dict) -> bool:
        pid = p["id"]
        return bool(tasks_open.get(pid) or pend_open.get(pid) or timeline.get(pid)
                    or tasks_done_week.get(pid) or pend_recv_week.get(pid) or (p.get("decisionNeeded") or "").strip()
                    or data["notes"].get(pid))

    full = [p for p in active if has_content(p)]
    quiet = [p for p in active if not has_content(p)]

    all_open_tasks = data["tasksOpen"]
    past_due_tasks = [t for t in all_open_tasks if t.get("overdue")]
    past_due_tl = [e for e in data["timeline"] if e.get("overdue") and not e.get("doneAt")]
    past_due_pend = [x for x in data["pending"] if x.get("status") == "open" and x.get("followUpOverdue")]

    def due_soon(d: str | None) -> bool:
        return bool(d and today.isoformat() <= d[:10] <= horizon.isoformat())
    soon_tasks = [t for t in all_open_tasks if not t.get("overdue") and due_soon(t.get("dueDate"))]
    soon_tl = [e for e in data["timeline"] if not e.get("doneAt") and not e.get("overdue") and e.get("type") != "note" and due_soon(e.get("date"))]
    soon_pend = [x for x in data["pending"] if x.get("status") == "open" and not x.get("followUpOverdue") and due_soon(x.get("followUpDate"))]

    decision_items = data["decisions"]
    decision_projects = [p for p in active if (p.get("decisionNeeded") or "").strip()]

    L: list[str] = []
    w = L.append
    window_text = f"{fmt_dt(since.isoformat())} to {fmt_dt(as_of.isoformat())} Eastern"

    # ---- front matter
    w("---")
    w("title: Weekly Huddle Report")
    w(f"subtitle: Every project, task, date and open item in the pipeline, as the team entered it. Meeting of {fmt_day(meeting)}.")
    w("eyebrow: WEEKLY HUDDLE")
    w(f"date: {fmt_day(today)}")
    w(f"version: Data as of {fmt_dt(as_of.isoformat())} ET")
    w("prepared_for: ISS Mining team")
    w("classification: CONFIDENTIAL - INTERNAL")
    w("---")
    w("")

    # ---- 1. at a glance
    w("# At a glance")
    w("")
    w(f"This report covers changes from {window_text}. It lists what is in the pipeline word for word; nothing is summarised or left out. "
      f"Counts beside each heading show how many items the pipeline holds, so a missing line can be spotted.")
    w("")
    upd = [p for p in active if updated_this_week(p)]
    rows = [
        ["Active projects", str(len(active))],
        ["Status updated in this period", f"{sum(1 for p in active if status_line(p)[0])} of {len(active)}"],
        ["Any update in this period (status, task, date or note)", f"{len(upd)} of {len(active)}"],
        ["New projects in this period", str(len(new_projects))],
        ["Paused projects", str(len(paused))],
        ["Open tasks", str(len(all_open_tasks))],
        ["Past due (tasks, dates and follow-ups)", str(len(past_due_tasks) + len(past_due_tl) + len(past_due_pend))],
        [f"Due by the next cutoff ({fmt_day(horizon)})", str(len(soon_tasks) + len(soon_tl) + len(soon_pend))],
        ["Open waiting-on items", str(sum(len(v) for v in pend_open.values()))],
        ["Decisions needed", str(len(decision_projects) + len(decision_items))],
        ["Completed in this period (listed under each project)", str(sum(len(v) for v in tasks_done_week.values()) + len(tl_done_week) + sum(len(v) for v in pend_recv_week.values()))],
        ["Changes recorded in this period (in the detail file)", str(len(data["changes"]))],
    ]
    L += table(["Measure", "Count"], rows)

    w(f"## Every active project / {len(active)}")
    w("")
    rows = []
    for p in active:
        c = p.get("counts") or {}
        lu = p.get("lastUpdated") or {}
        last = f"{fmt_dt(lu.get('at'))} by {esc(lu.get('byName') or '')}" if lu.get("at") else "No update recorded"
        lu_at = parse_iso(lu.get("at"))
        open_bits = f"{c.get('openTasks', 0)} tasks, {c.get('waitingOn', 0)} waiting" + (f", {c.get('openDecisions')} decision" if c.get("openDecisions") else "") + (f", {c.get('overdueTasks')} PAST DUE" if c.get("overdueTasks") else "")
        rows.append([
            cell(p["name"]) + (" (NEW)" if p["id"] in new_ids else ""),
            cell(name_of(p.get("dealLead")) or p.get("owner") or "Not set"),
            cell(p["health"]) + (f" / {esc(p['dealStage'])}" if p.get("dealStage") else ""),
            open_bits,
            status_short(p),
        ])
    L += table(["Project", "Lead / owner", "Health / stage", "Open", "Status updated"], rows)

    i_roll = len(L)
    # ---- 2. decisions
    w(f"# Decisions needed / {len(decision_projects) + len(decision_items)}")
    w("")
    if not decision_projects and not decision_items:
        w("No decision is recorded as needed.")
        w("")
    if decision_projects:
        w(f"## Written on the project / {len(decision_projects)}")
        w("")
        L += table(["Project", "Decision needed", "Lead / owner"],
                   [[cell(p["name"]), cell(p["decisionNeeded"]), cell(name_of(p.get("dealLead")) or p.get("owner") or "Not set")] for p in decision_projects])
    if decision_items:
        w(f"## Items tagged as a decision / {len(decision_items)}")
        w("")
        L += table(["Date", "Project", "Type", "Decision", "Who"],
                   [[cell((d.get("dateText") or "No date") + (" (PAST DUE)" if d.get("overdue") else "")), cell(d.get("projectName")), cell(d.get("type")), cell(d.get("what")), cell(d.get("who") or "Not set")] for d in decision_items])

    # ---- 3. past due
    n_pd = len(past_due_tasks) + len(past_due_tl) + len(past_due_pend)
    w(f"# Past due / {n_pd}")
    w("")
    if not n_pd:
        w("Nothing in the pipeline is past due.")
        w("")
    else:
        rows = [[cell(t.get("dateLabel")), "Task", cell(t.get("projectName")), cell(t["title"]), cell(name_of(t.get("assignee")) or "Unassigned")] for t in past_due_tasks]
        rows += [[cell(e.get("dateLabel") or e.get("dateText")), cell(e.get("typeLabel") or "Milestone"), cell(e.get("projectName")), cell(e["what"]), cell(name_of(e.get("assignee")) or e.get("owner") or "Not set")] for e in past_due_tl]
        rows += [[cell(fmt_day(x.get("followUpDate"))), "Waiting on", cell(x.get("projectName")), cell(f"{x['what']} (from {x.get('waitingOn') or 'not stated'})"), cell(name_of(x.get("owner")) or "Not set")] for x in past_due_pend]
        L += table(["Date", "Type", "Project", "What", "Who"], rows)

    # ---- 4. due before next cutoff
    n_soon = len(soon_tasks) + len(soon_tl) + len(soon_pend)
    w(f"# Due by {fmt_day(horizon)} / {n_soon}")
    w("")
    if not n_soon:
        w("Nothing is dated between today and the next cutoff.")
        w("")
    else:
        rows = [(t.get("dueDate") or "", [cell(t.get("dateLabel")), "Task", cell(t.get("projectName")), cell(t["title"]) + (f" [{flags(t)}]" if flags(t) else ""), cell(name_of(t.get("assignee")) or "Unassigned")]) for t in soon_tasks]
        rows += [(e.get("date") or "", [cell(e.get("dateLabel")), cell(e.get("typeLabel") or "Milestone"), cell(e.get("projectName")), cell(e["what"]) + (f" [{flags(e)}]" if flags(e) else ""), cell(name_of(e.get("assignee")) or e.get("owner") or "Not set")]) for e in soon_tl]
        rows += [(x.get("followUpDate") or "", [cell(fmt_day(x.get("followUpDate"))), "Waiting on (follow up)", cell(x.get("projectName")), cell(f"{x['what']} (from {x.get('waitingOn') or 'not stated'})"), cell(name_of(x.get("owner")) or "Not set")]) for x in soon_pend]
        L += table(["Date", "Type", "Project", "What", "Who"], [r for _, r in sorted(rows, key=lambda z: z[0])])

    # ---- 5. new and completed
    w(f"# New projects in this period / {len(new_projects)}")
    w("")
    if not new_projects:
        w("No project was added in this period.")
        w("")
    else:
        by_cat: dict[str, list[str]] = {}
        for c, p in sorted(new_projects, key=lambda z: z[1]["name"].lower()):
            by_cat.setdefault(p["category"], []).append(esc(p["name"]))
        for cat, names in by_cat.items():
            w(f"**{esc(cat)} ({len(names)}):** " + "; ".join(names) + ".")
            w("")

    done_tasks = [t for v in tasks_done_week.values() for t in v]
    recv = [x for v in pend_recv_week.values() for x in v]
    n_done = len(done_tasks) + len(tl_done_week) + len(recv)
    i_proj = len(L)
    # ---- 6. project by project
    def project_section(p: dict):
        pid = p["id"]
        w(f"## {esc(p['name'])}" + (" (NEW)" if pid in new_ids else ""))
        w("")
        lu = p.get("lastUpdated") or {}
        d = p.get("details") or {}
        head = [cell(p["category"]), cell(p.get("location") or "Location not set"), "Health: " + cell(p["health"]),
                "Stage: " + cell(p.get("dealStage") or "not set"), "Priority: " + cell(p.get("priority") or "not set")]
        w("**" + " · ".join(head) + "**")
        w("")
        w("Deal lead: " + cell(name_of(p.get("dealLead")) or "not set") + " · Owner: " + cell(p.get("owner") or "not set") + " · Last update: "
          + (f"{fmt_dt(lu.get('at'))} by {esc(lu.get('byName') or '')}" if lu.get("at") else "none recorded")
          + ("" if updated_this_week(p) else " (not updated in this period)"))
        w("")
        facts = []
        for label, k, f in [("Power", "powerMw", lambda v: f"{v:,g} MW"), ("Purchase price", "purchasePriceUsd", money), ("Deposits at risk", "depositsAtRiskUsd", money),
                            ("Capital required", "capitalRequiredUsd", money), ("Capital committed", "capitalCommittedUsd", money), ("Target exit value", "targetExitUsd", money),
                            ("Utility", "utility", cell), ("Interconnection", "interconnectionStatus", cell)]:
            v = d.get(k)
            if v not in (None, ""):
                facts.append([label, f(v)])
        also = []
        if facts:
            d_l = detail.setdefault(pid, [])
            d_l.append(f"#### Deal facts / {len(facts)}")
            d_l.append("")
            d_l.extend(table(["Field", "As recorded"], facts))
            also.append(f"{len(facts)} deal fact{'' if len(facts) == 1 else 's'}")

        w("#### Status")
        w("")
        L.extend(para(p.get("status")) or ["No status is written on this project.", ""])
        w(status_line(p)[1])
        w("")
        na = p.get("nextAction") or {}
        if (na.get("text") or "").strip():
            w("#### Next action")
            w("")
            L.extend(para(na["text"] + (f" (due {na['due']})" if na.get("due") else "")))
        if (p.get("decisionNeeded") or "").strip():
            w("#### Decision needed")
            w("")
            L.extend(para(p["decisionNeeded"]))
        if (p.get("topRisk") or "").strip():
            w("#### Top risk")
            w("")
            L.extend(para(p["topRisk"]))

        ts = tasks_open.get(pid, [])
        nothing = []
        if not ts:
            nothing.append("open tasks")
        else:
            w(f"#### Open tasks / {len(ts)}")
            w("")
            rows = []
            for t in ts:
                what = cell(t["title"])
                if (t.get("notes") or "").strip():
                    what += f" / Notes: {cell(t['notes'])}"
                extra = ", ".join(x for x in [STATUS_LABEL.get(t.get("status"), ""), flags(t)] if x and x != "To do")
                rows.append([what, cell(name_of(t.get("assignee")) or "Unassigned"), cell(due_text(t)), cell(extra or "To do")])
            L.extend(table(["Task", "Assignee", "Due", "Status"], rows))

        ps = pend_open.get(pid, [])
        if not ps:
            nothing.append("waiting-on items")
        else:
            w(f"#### Waiting on / {len(ps)}")
            w("")
            rows = []
            for x in ps:
                what = cell(x["what"]) + (f" [{flags(x)}]" if flags(x) else "")
                if (x.get("notes") or "").strip():
                    what += f" / Notes: {cell(x['notes'])}"
                fu = fmt_day(x.get("followUpDate")) if x.get("followUpDate") else "No date"
                rows.append([what, cell(x.get("waitingOn") or "Not stated"), cell(fmt_day(x.get("sinceDate"))), fu + (" (PAST DUE)" if x.get("followUpOverdue") else ""), cell(name_of(x.get("owner")) or "Not set")])
            L.extend(table(["What", "Waiting on", "Since", "Follow up", "Owner"], rows))

        es = timeline.get(pid, [])
        if not es:
            nothing.append("open dates or entries dated in this period")
        else:
            w(f"#### Timeline and key dates / {len(es)}")
            w("")
            rows = []
            for e in es:
                what = cell(e["what"]) + (f" [{flags(e)}]" if flags(e) else "")
                if (e.get("ifMissed") or "").strip():
                    what += f" / If missed: {cell(e['ifMissed'])}"
                who = name_of(e.get("assignee")) or e.get("owner") or ""
                rows.append([cell(tl_date(e)), cell(e.get("typeLabel") or "Milestone"), what, cell(who or "—"), "Done " + fmt_dt(e["doneAt"]) if e.get("doneAt") else "Open"])
            L.extend(table(["Date", "Type", "What", "Who", "State"], rows))

        ns = data["notes"].get(pid, [])
        if ns:
            d_l = detail.setdefault(pid, [])
            d_l.append(f"#### Notes / {len(ns)}")
            d_l.append("")
            for n in ns:
                who = name_of(n.get("author")) or n.get("authorName") or n.get("createdBy") or ""
                when = fmt_dt(n.get("createdAt") or n.get("at"))
                d_l.append(f"**{esc(who) or 'Note'}, {when}**" + (" (pinned)" if n.get("pinned") else ""))
                d_l.append("")
                d_l.extend(para(n.get("text") or n.get("body") or n.get("content") or ""))
            also.append(f"{len(ns)} note{'' if len(ns) == 1 else 's'}")

        dn = tasks_done_week.get(pid, [])
        rc = pend_recv_week.get(pid, [])
        if dn or rc:
            w(f"#### Completed in this period / {len(dn) + len(rc)}")
            w("")
            rows = [[fmt_dt(t.get("completedAt")), "Task", cell(t["title"]), cell(name_of(t.get("completedBy")) or name_of(t.get("assignee")))] for t in dn]
            rows += [[fmt_dt(x.get("receivedAt")), "Received", cell(f"{x['what']} (from {x.get('waitingOn') or 'not stated'})"), cell(name_of(x.get("receivedBy")))] for x in rc]
            L.extend(table(["When", "Type", "What", "By"], rows))

        cs = changes.get(pid, [])
        if not cs:
            nothing.append("changes in this period")
        else:
            also.append(f"{len(cs)} change{'' if len(cs) == 1 else 's'} in this period")
        if also:
            w("In the detail file: " + ", ".join(also) + ".")
            w("")
        if nothing:
            w("None recorded (count 0): " + "; ".join(nothing) + ".")
            w("")

    main_full = [p for p in full if p["id"] not in new_site_ids]
    for cat in CATEGORY_ORDER + sorted({p["category"] for p in main_full} - set(CATEGORY_ORDER)):
        group_p = [p for p in main_full if p["category"] == cat]
        if not group_p:
            continue
        w(f"# {esc(cat)} projects / {len(group_p)}")
        w("")
        for p in group_p:
            project_section(p)

    new_sites = [p for p in active if p["id"] in new_site_ids]
    w(f"# New sites / {len(new_sites)}")
    w("")
    if not new_sites:
        w("No new site was added in this period.")
        w("")
    else:
        w("Added to the pipeline in this period. These are gone through at the end of the meeting.")
        w("")
        for p in new_sites:
            if has_content(p):
                project_section(p)
        bare = [p for p in new_sites if not has_content(p)]
        if bare:
            w(f"## New sites with nothing open yet / {len(bare)}")
            w("")
            L.extend(table(["Site", "Location", "Lead / owner", "Status as written"],
                           [[cell(p["name"]), cell(p.get("location")), cell(name_of(p.get("dealLead")) or p.get("owner") or "Not set"), cell(p.get("status") or "No status written")] for p in bare]))
    quiet = [p for p in quiet if p["id"] not in new_site_ids]

    # ---- 7. quiet and paused
    w(f"# Active projects with nothing open / {len(quiet)}")
    w("")
    if not quiet:
        w("Every active project has an open item.")
        w("")
    else:
        w("These projects have no open task, waiting-on item, open date, decision or note. Their status is shown as written; any change recorded on them is in the detail file.")
        w("")
        rows = []
        for p in quiet:
            lu_at = parse_iso((p.get("lastUpdated") or {}).get("at"))
            rows.append([cell(p["name"]), cell(name_of(p.get("dealLead")) or p.get("owner") or "Not set"), cell(p["health"]), cell(p.get("status") or "No status written"), status_short(p)])
        L += table(["Project", "Lead / owner", "Health", "Status as written", "Status updated"], rows)

    w(f"# Paused projects / {len(paused)}")
    w("")
    if not paused:
        w("No project is paused.")
        w("")
    else:
        w("Paused, in the pipeline's words for each: " + "; ".join(f"{esc(p['name'])} ({cell(p.get('status') or 'no status written')})" for p in paused) + ".")
        w("")
        touched = [p for p in paused if changes.get(p["id"])]
        if touched:
            w(f"Changed in this period ({len(touched)}): " + "; ".join(f"{esc(p['name'])} ({len(changes[p['id']])})" for p in touched) + ". The changes are in the detail file.")
            w("")

    i_gaps = len(L)
    # ---- 8. gaps in the record
    gap_groups: dict[str, list[str]] = {}
    def gap(kind, text):
        gap_groups.setdefault(kind, []).append(text)
    for p in active:
        if not name_of(p.get("dealLead")):
            gap("Active project with no deal lead", esc(p["name"]))
        if not updated_this_week(p):
            lu = (p.get("lastUpdated") or {}).get("at")
            gap("Active project with no update of any kind in this period", esc(p["name"]) + (f" (last update {fmt_dt(lu)})" if lu else " (no update recorded)"))
        if not status_line(p)[0]:
            gap("Active project whose status was not updated in this period", esc(p["name"]))
        if not (p.get("status") or "").strip():
            gap("Active project with no status written", esc(p["name"]))
    for t in all_open_tasks:
        if not name_of(t.get("assignee")):
            gap("Open task with no assignee", f"{esc(t.get('projectName'))}: {cell(t['title'])}")
        if not t.get("dueDate"):
            gap("Open task with no due date", f"{esc(t.get('projectName'))}: {cell(t['title'])}")
    for x in data["pending"]:
        if x.get("status") == "open" and not x.get("followUpDate"):
            gap("Waiting-on item with no follow-up date", f"{esc(x.get('projectName'))}: {cell(x['what'])}")
    gaps = [g for v in gap_groups.values() for g in v]
    w(f"# Gaps in the record / {len(gaps)}")
    w("")
    w("Found by fixed rules, not judgement.")
    w("")
    if not gaps:
        w("None found.")
        w("")
    for kind, items in gap_groups.items():
        w(f"**{kind} ({len(items)}):** " + "; ".join(items) + ".")
        w("")

    i_cmp = len(L)
    # ---- 9. compared with last report
    w("# Compared with the last report")
    w("")
    snap_projects = {p["id"]: {"name": p["name"], "health": p["health"], "dealStage": p.get("dealStage"), "paused": bool(p.get("paused")), "status": p.get("status") or "",
                                "openTasks": (p.get("counts") or {}).get("openTasks", 0), "waitingOn": (p.get("counts") or {}).get("waitingOn", 0)} for p in projects}
    snap_tasks = {t["id"]: {"projectName": t.get("projectName"), "title": t["title"], "dueDate": t.get("dueDate"), "dateLabel": t.get("dateLabel"), "assignee": name_of(t.get("assignee"))} for t in all_open_tasks}
    snap_tl = {e["id"]: {"projectName": e.get("projectName"), "what": e["what"], "date": e.get("date"), "dateLabel": e.get("dateLabel") or e.get("dateText")} for e in data["timeline"] if not e.get("doneAt") and e.get("type") != "note"}
    if not prev:
        w("This is the first report built this way, so there is no earlier report to compare with. The changes listed under each project come from the pipeline's own change history. From the next report on, this section lists what moved between the two reports: health, stage, tasks opened and closed, and dates that slipped.")
        w("")
    else:
        w(f"Compared with the report built from data as of {fmt_dt(prev.get('asOf'))} ET.")
        w("")
        pp, pt, ptl = prev.get("projects", {}), prev.get("openTasks", {}), prev.get("openDates", {})
        rows = []
        for pid, cur in snap_projects.items():
            old = pp.get(pid)
            if not old:
                rows.append([cell(cur["name"]), "New project", "—", cell(cur["health"])])
                continue
            for label, k in [("Health", "health"), ("Deal stage", "dealStage"), ("Paused", "paused")]:
                if old.get(k) != cur.get(k):
                    rows.append([cell(cur["name"]), label, cell(old.get(k) if old.get(k) not in (None, "") else "Not set"), cell(cur.get(k) if cur.get(k) not in (None, "") else "Not set")])
            if old.get("status", "") != cur["status"]:
                rows.append([cell(cur["name"]), "Status text", "Changed", "See the project's Status"])
        for pid, old in pp.items():
            if pid not in snap_projects:
                rows.append([cell(old["name"]), "No longer listed", "Listed", "Archived or removed"])
        w(f"## Projects / {len(rows)}")
        w("")
        L += table(["Project", "What", "Last report", "Now"], rows) if rows else ["No project changed health, stage, paused state or status text.", ""]
        opened = [v for k, v in snap_tasks.items() if k not in pt]
        closed = [v for k, v in pt.items() if k not in snap_tasks]
        moved = [(pt[k], v) for k, v in snap_tasks.items() if k in pt and pt[k].get("dueDate") != v.get("dueDate")]
        w(f"## Tasks opened since the last report / {len(opened)}")
        w("")
        L += table(["Project", "Task", "Assignee", "Due"], [[cell(v["projectName"]), cell(v["title"]), cell(v["assignee"] or "Unassigned"), cell(v["dateLabel"] or "No date")] for v in opened]) if opened else ["None.", ""]
        w(f"## Tasks no longer open (done or removed) / {len(closed)}")
        w("")
        L += table(["Project", "Task", "Assignee"], [[cell(v["projectName"]), cell(v["title"]), cell(v.get("assignee") or "Unassigned")] for v in closed]) if closed else ["None.", ""]
        tl_moved = [(ptl[k], v) for k, v in snap_tl.items() if k in ptl and ptl[k].get("date") != v.get("date")]
        w(f"## Dates that moved / {len(moved) + len(tl_moved)}")
        w("")
        rows = [[cell(n["projectName"]), "Task", cell(n["title"]), cell(o.get("dateLabel") or "No date"), cell(n.get("dateLabel") or "No date")] for o, n in moved]
        rows += [[cell(n["projectName"]), "Date", cell(n["what"]), cell(o.get("dateLabel") or "No date"), cell(n.get("dateLabel") or "No date")] for o, n in tl_moved]
        L += table(["Project", "Type", "What", "Was", "Now"], rows) if rows else ["No due date or key date moved.", ""]

    i_how = len(L)
    # ---- 10. how built
    w("# How this report is built")
    w("")
    w(f"Read from the ISS pipeline through its API by {esc(data['me'].get('name') or 'the report key')} at {fmt_dt(as_of.isoformat())} Eastern. Updates are due by midday Eastern on Thursday; what is entered after the cutoff appears in the next report.")
    w("")
    w("- Text is shown exactly as the team typed it. Nothing is reworded.")
    w("- Past due follows the pipeline's own rule: not marked done and the date has passed.")
    w("- Times are US Eastern.")
    w("- Deal facts, notes, the lists across projects (decisions, past due, due by the next cutoff), gaps in the record and the full change history are in the companion detail file.")
    w("- Projects come first, one by one, in the main group; sites added in the period come after them. Each decision, past-due item and date appears once, under its project.")
    w("")

    # ---- reorder: projects first, then new sites, then the lists across projects
    gaps_block = L[i_gaps:i_cmp]
    lists_block = L[i_roll:i_proj]   # decisions, past due, due soon, added: already under each project, so kept out of the meeting report
    L = L[:i_roll] + L[i_proj:i_gaps] + L[i_cmp:]
    # ---- the detail file: deal facts, notes, gaps, every change
    main_L = L
    L = []
    w = L.append
    w("---")
    w("title: Weekly Huddle Detail")
    w(f"subtitle: Deal facts, notes, gaps in the record and every change recorded from {window_text}. Companion to the Weekly Huddle Report.")
    w("eyebrow: WEEKLY HUDDLE")
    w(f"date: {fmt_day(today)}")
    w(f"version: Data as of {fmt_dt(as_of.isoformat())} ET")
    w("prepared_for: ISS Mining team")
    w("classification: CONFIDENTIAL - INTERNAL")
    w("---")
    w("")
    with_detail = [p for p in projects if detail.get(p["id"])]
    w(f"# Deal facts and notes by project / {len(with_detail)}")
    w("")
    for p in with_detail:
        w(f"## {esc(p['name'])}")
        w("")
        L.extend(detail[p["id"]])
    L.extend(lists_block)
    L.extend(gaps_block)
    w(f"# Every change recorded in this period / {len(data['changes'])}")
    w("")
    w("From the pipeline's change history, newest first within each project.")
    w("")
    for p in projects:
        cs = changes.get(p["id"], [])
        if not cs:
            continue
        w(f"#### {esc(p['name'])} / {len(cs)}")
        w("")
        rows = []
        for c in cs:
            what = cell(c.get("sentence"))
            lines = [ln for ln in (c.get("lines") or []) if (ln or "").strip()]
            if lines:
                what += " / " + " / ".join(cell(ln) for ln in lines)
            via = (c.get("viaApiKey") or c.get("viaApp") or {}).get("name") if (c.get("viaApiKey") or c.get("viaApp")) else None
            rows.append([fmt_dt(c.get("at")), cell(c.get("byName")) + (f" (via {esc(via)})" if via else ""), what])
        L.extend(table(["When", "Who", "What changed"], rows))
    orphan = [c for c in data["changes"] if c.get("projectId") not in by_id]
    if orphan:
        w(f"#### Not tied to a listed project / {len(orphan)}")
        w("")
        L.extend(table(["When", "Who", "What changed"], [[fmt_dt(c.get("at")), cell(c.get("byName")), cell((c.get("projectName") or "") + ": " + (c.get("sentence") or ""))] for c in orphan]))

    log_L = L
    L = main_L
    w = L.append

    # ---- checks: the report against the data it was built from
    report_text = "\n".join(main_L)
    detail_text = "\n".join(log_L)
    checks: list[tuple[str, bool, str]] = []

    def check(name: str, ok: bool, detail_msg: str = ""):
        checks.append((name, bool(ok), detail_msg))

    def missing(items, text):
        return [i for i in items if i and i not in text]

    heads = re.findall(r"^## (.+?)(?: \(NEW\))?$", report_text, re.M)
    once = [p["name"] for p in active if (heads.count(esc(p["name"])) + report_text.count("| " + cell(p["name"]) + " |")) < 1]
    check("Every active project is in the report", not once, "; ".join(once))
    twice = [p["name"] for p in active if heads.count(esc(p["name"])) > 1]
    check("No project has two sections", not twice, "; ".join(twice))
    check("Every paused project is named", not missing([esc(p["name"]) for p in paused], report_text), "; ".join(missing([esc(p["name"]) for p in paused], report_text)))
    st_missing = [p["name"] for p in active if (p.get("status") or "").strip() and cell((p["status"].strip().split("\n")[0])) not in report_text and esc(p["status"].strip().split("\n")[0].strip()) not in report_text]
    check("Every active project's status text is shown as written", not st_missing, "; ".join(st_missing))
    check("Every active project says whether its status was updated", all(status_short(p) in report_text for p in active))
    m = missing([cell(t["title"]) for t in all_open_tasks], report_text)
    check(f"Every open task is listed ({len(all_open_tasks)})", not m, "; ".join(m[:5]))
    listed = sum(int(x) for x in re.findall(r"^#### Open tasks / (\d+)", report_text, re.M))
    by_counts = sum((p.get("counts") or {}).get("openTasks", 0) for p in active)
    check("Open tasks listed = open tasks read = the pipeline's own per-project counts", listed == len(all_open_tasks) == by_counts, f"listed {listed}, read {len(all_open_tasks)}, pipeline counts {by_counts}")
    open_pend = [x for x in data["pending"] if x.get("status") == "open"]
    m = missing([cell(x["what"]) for x in open_pend], report_text)
    check(f"Every open waiting-on item is listed ({len(open_pend)})", not m, "; ".join(m[:5]))
    listed = sum(int(x) for x in re.findall(r"^#### Waiting on / (\d+)", report_text, re.M))
    by_counts = sum((p.get("counts") or {}).get("waitingOn", 0) for p in active)
    check("Waiting-on listed = read = the pipeline's own per-project counts", listed == len(open_pend) == by_counts, f"listed {listed}, read {len(open_pend)}, pipeline counts {by_counts}")
    open_dates = [e for e in data["timeline"] if not e.get("doneAt") and e.get("type") != "note" and e.get("projectId") in by_id and not by_id[e["projectId"]].get("paused")]
    m = missing([cell(e["what"]) for e in open_dates], report_text)
    check(f"Every open date is listed ({len(open_dates)})", not m, "; ".join(m[:5]))
    m = missing([esc(p["decisionNeeded"].strip().split("\n")[0].strip()) for p in decision_projects], report_text) + [cell(d.get("what")) for d in decision_items if cell(d.get("what")) not in report_text and cell((d.get("what") or "").split(" (from ")[0]) not in report_text]
    check(f"Every decision needed is shown ({len(decision_projects) + len(decision_items)})", not m, "; ".join(m[:5]))
    pd_marks = report_text.count("PAST DUE")
    check(f"Every past-due item is marked ({n_pd})", pd_marks >= n_pd, f"marks {pd_marks}, past due {n_pd}")
    rows_in_log = sum(int(x) for x in re.findall(r"^#### .+ / (\d+)$", detail_text.split("# Every change recorded in this period")[-1], re.M))
    check(f"Every change in the period is in the detail file ({len(data['changes'])})", rows_in_log == len(data["changes"]), f"rows {rows_in_log}")
    note_count = sum(len(v) for v in data["notes"].values())
    notes_listed = sum(int(x) for x in re.findall(r"^#### Notes / (\d+)", detail_text, re.M))
    check(f"Every note is in the detail file ({note_count})", notes_listed == note_count, f"listed {notes_listed}")
    check("Projects added in the period are either in New sites or kept in the main group by name", all(p["id"] in new_site_ids or p.get("paused") or any(k in p["name"].lower() for k in keep) for _, p in new_projects))

    snapshot = {"asOf": as_of.astimezone(timezone.utc).isoformat(), "since": since.astimezone(timezone.utc).isoformat(), "meetingDate": meeting.isoformat(),
                "projects": snap_projects, "openTasks": snap_tasks, "openDates": snap_tl,
                "checks": [{"check": n, "passed": ok, "detail": d} for n, ok, d in checks],
                "counts": {"active": len(active), "paused": len(paused), "openTasks": len(all_open_tasks), "pastDue": n_pd, "changes": len(data["changes"]), "gaps": len(gaps), "fullSections": len(full)}}
    return "\n".join(L) + "\n", "\n".join(log_L) + "\n", snapshot


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Build the weekly huddle report from the ISS pipeline.")
    ap.add_argument("--out-dir", type=Path, required=True)
    ap.add_argument("--state-dir", type=Path, help="where snapshots are kept between weeks (default: <out-dir>/../_snapshots)")
    ap.add_argument("--as-of", help="Eastern time, e.g. 2026-12-24T12:00 (default: now)")
    ap.add_argument("--since", help="Eastern time the period starts (default: the previous Thursday midday)")
    ap.add_argument("--meeting-date", help="YYYY-MM-DD (default: the day after as-of)")
    ap.add_argument("--keep-in-main", default="", help="names (or parts of names), separated by semicolons, of projects added in the period that stay in the main group instead of New sites")
    ap.add_argument("--key-env", default="", help="name of the environment variable that holds the pipeline key, if it is not one of the usual two")
    ap.add_argument("--previous", type=Path, help="snapshot to compare with (default: the newest older one in the state folder)")
    a = ap.parse_args(argv)

    # The agent's own pipeline key, wherever its setup keeps it: the name given with --key-env,
    # else ISS_PIPELINE_KEY, else the name Hermes gives a key saved by `hermes mcp add iss-pipeline`.
    names = ([a.key_env] if a.key_env else []) + ["ISS_PIPELINE_KEY", "MCP_ISS_PIPELINE_API_KEY"]
    key = next((os.environ[n].strip() for n in names if os.environ.get(n, "").strip()), "")
    if not key:
        print("No pipeline key found in the environment (looked for: " + ", ".join(names) + "). Nothing was written.", file=sys.stderr)
        return 2
    as_of = datetime.fromisoformat(a.as_of).replace(tzinfo=ET) if a.as_of else datetime.now(ET)
    since = datetime.fromisoformat(a.since).replace(tzinfo=ET) if a.since else previous_cutoff(as_of)
    meeting = date.fromisoformat(a.meeting_date) if a.meeting_date else (as_of + timedelta(days=1)).date()
    state = a.state_dir or (a.out_dir.parent / "_snapshots")
    a.out_dir.mkdir(parents=True, exist_ok=True)
    state.mkdir(parents=True, exist_ok=True)

    prev = None
    if a.previous:
        prev = json.loads(a.previous.read_text())
    else:
        older = sorted(f for f in state.glob("*.json") if f.stem < as_of.astimezone(ET).strftime("%Y-%m-%dT%H%M"))
        if older:
            prev = json.loads(older[-1].read_text())

    data = fetch_all(key, since, as_of.astimezone(ET).date().isoformat())
    md, log_md, snap = build(data, since, as_of, meeting, prev, set(a.keep_in_main.split(";")))
    stem = f"{meeting.isoformat()}-weekly-huddle-report"
    (a.out_dir / f"{stem}.md").write_text(md, encoding="utf-8")
    (a.out_dir / f"{meeting.isoformat()}-weekly-huddle-detail.md").write_text(log_md, encoding="utf-8")
    # Did the pipeline change while the report was being built?
    since_iso = since.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    newest = api("/changes", key, since=since_iso, limit=1)["changes"]
    moved = bool(newest) and (not data["changes"] or newest[0]["id"] != data["changes"][0]["id"])
    snap["checks"].append({"check": "The pipeline did not change while the report was being built", "passed": not moved, "detail": "A change arrived during the build; build again." if moved else ""})
    failed = [c for c in snap["checks"] if not c["passed"]]
    lines = [f"Weekly huddle report checks, data as of {fmt_dt(snap['asOf'])} ET", ""]
    lines += [("PASS  " if c["passed"] else "FAIL  ") + c["check"] + (f"  [{c['detail']}]" if c["detail"] and not c["passed"] else "") for c in snap["checks"]]
    lines += ["", f"{len(snap['checks']) - len(failed)} of {len(snap['checks'])} passed." + ("" if not failed else " DO NOT SEND this report.")]
    (a.out_dir / f"{meeting.isoformat()}-weekly-huddle-checks.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    (state / (as_of.astimezone(ET).strftime("%Y-%m-%dT%H%M") + ".json")).write_text(json.dumps(snap, indent=1), encoding="utf-8")
    print(json.dumps({"markdown": str(a.out_dir / f"{stem}.md"), "detail": str(a.out_dir / f"{meeting.isoformat()}-weekly-huddle-detail.md"), "snapshot": str(state), "comparedWith": prev.get("asOf") if prev else None, "checksPassed": len(snap["checks"]) - len(failed), "checksFailed": [c["check"] for c in failed], **snap["counts"]}))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
