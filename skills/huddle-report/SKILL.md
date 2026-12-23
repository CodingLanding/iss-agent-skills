---
name: huddle-report
description: Build and send the weekly huddle report from the ISS pipeline.
version: 0.2.0
author: ISS Mining, LLC
metadata:
  hermes:
    tags: [report, weekly, huddle, pipeline, docx, slack, iss-mining]
    category: iss-mining
---

# Weekly huddle report

The document the ISS team goes through, project by project, in the weekly huddle. It lists everything the pipeline holds: every project's status, every open task, every waiting-on item, every open date, every decision, what was completed and every change recorded since the last cutoff. It is built by a script, not written. Your part is to run it at the cutoff, check it, and send it.

## When to Use

- Every Thursday at 12:00 midday US Eastern: the cutoff. Updates entered after it belong to the next report.
- When someone asks for "the huddle report", "the weekly report" or "the meeting document" at another time. Build it for that moment and say in your message that it is off-cycle and what time the data was read.

Do not use it for a question about one project or one person's work. Answer those from the pipeline directly.

## Quick Reference

| Thing | Value |
|---|---|
| Cutoff | Thursday 12:00 midday US Eastern |
| Period covered | The previous Thursday midday to the moment the script runs |
| Builder | `python3 ${HERMES_SKILL_DIR}/scripts/build_huddle_report.py --out-dir <folder> --state-dir <folder>` |
| Pipeline key | Your own pipeline key, the one you already use. The builder looks for it in `ISS_PIPELINE_KEY`, then `MCP_ISS_PIPELINE_API_KEY`; if yours is saved under another name, pass `--key-env NAME`. No new key is needed. Never print it |
| Branding | The `iss-brand` skill's `scripts/build_docx.py` turns the markdown into the Word file |
| Output | `<meeting date>-weekly-huddle-report` and `<meeting date>-weekly-huddle-detail`, each as `.md`, `.docx` and `.pdf` |
| Memory between weeks | One small JSON file per run in the state folder. Keep the folder; never edit the files |
| Where it goes | The Slack channel recorded in your operating notes for the huddle |

## Procedure

1. **Build the markdown.** The script reads the pipeline and writes the report and a snapshot. It prints one line of JSON with the file path and the counts.

   ```bash
   python3 ${HERMES_SKILL_DIR}/scripts/build_huddle_report.py \
     --out-dir "$HUDDLE_DIR/$(date +%F)" --state-dir "$HUDDLE_DIR/_snapshots"
   ```

   `--meeting-date YYYY-MM-DD` sets the meeting day when it is not the day after the cutoff. `--as-of` and `--since` (Eastern time) rebuild a past or off-cycle report.

2. **Brand it.** Load the `iss-brand` skill and run its builder on both markdown files (the report and the detail file), then make the PDFs:

   ```bash
   BRAND="${HERMES_SKILL_DIR}/../iss-brand/scripts/build_docx.py"   # the iss-brand skill, installed beside this one
   for f in report detail; do
     python3 "$BRAND" "$DIR/$DATE-weekly-huddle-$f.md" "$DIR/$DATE-weekly-huddle-$f.docx"
     soffice --headless --convert-to pdf --outdir "$DIR" "$DIR/$DATE-weekly-huddle-$f.docx"
   done
   ```

3. **Check it.** Two sets of checks run; both must pass before anything is sent.

   - The builder checks the report against the data it read and writes `<meeting date>-weekly-huddle-checks.txt`. It exits with status 1 if any check fails.
   - After the Word and PDF files are built, check the files themselves:

     ```bash
     python3 ${HERMES_SKILL_DIR}/scripts/check_huddle_files.py <report folder> <the snapshot written by this run>
     ```

   If either says `DO NOT SEND`, do not send. Read the failed line, fix the cause (usually: build again), and rerun from step 1. Never edit the markdown or the Word file by hand to make a check pass. If it still fails after two attempts, post the failed lines in the huddle channel and tell Rob.

4. **Send it.** Post one message in the huddle channel with the report (Word and PDF) and the detail file (PDF) attached. The message is yours to write, in your own voice, and short: the meeting date, the time the data was read, and the counts from the script's JSON line (active projects, how many had their status updated in the period, open tasks, past due, decisions needed). Name each project whose status was not updated in the period and its lead, so they know before the meeting. Say that all checks passed. Nothing else.

5. **Keep the snapshot.** The state folder is how next week's report knows what changed. If it is lost, the next report says it has nothing to compare with; that is honest and acceptable, but avoid it.

## What the report contains

The report follows the order of the meeting, which goes project by project. Nothing is listed twice: a decision, a past-due item or a date appears once, under its project (Rob, 2026-12-22).

1. At a glance: the counts, and one line per active project.
2. The main group, one project at a time, by category then health: status as written, with a line under it saying when that status last changed and by whom, or `STATUS NOT UPDATED in this period` when it was not; next action, decision needed, top risk, open tasks, waiting on, timeline and key dates, and what was completed in the period.
3. New sites: active projects added to the pipeline in the period. They are gone through at the end of the meeting, so they come after the main group. A project added in the period that the team treats as part of the main group (the Army solicitations, for example) is kept there with `--keep-in-main "name; name"`. Your operating notes hold the current list.
4. Active projects with nothing open, and paused projects, each with its status as written.
5. Compared with the last report: health, stage and status changes, tasks opened and closed, dates that moved.

The detail file is a separate companion: each project's deal facts and notes, the lists that cut across projects (decisions needed, past due, due by the next cutoff, projects added in the period), the gaps in the record found by fixed rules, and every change recorded in the period.

## What the machine needs

- Python 3.9 or later (the builder uses only the standard library).
- The `iss-brand` skill installed in the same skills folder, with what it needs (`python-docx`, `Pillow`, LibreOffice, the Inter and JetBrains Mono fonts).
- `pypdf` or the `pdftotext` command, for the file checks.
- Your existing pipeline key in the environment (see Quick Reference for the names the builder looks for).
- A folder that survives between runs for the reports and the snapshots (`$HUDDLE_DIR`).

## Pitfalls

- **Rewriting.** The whole point of this document is that it shows what the team entered, word for word. Do not summarise, tidy, correct or reorder anything in it. If an entry is wrong, the fix is made in the pipeline by its owner and appears in the next build.
- **Adding commentary to the document.** Your observations go in the Slack message or a separate note, labelled as yours. The document holds the record only.
- **Sending a stale or partial report.** If the script exits with an error, nothing was written. Say so in the channel and try again; do not send last week's file or an older build.
- **Running it over and over.** The pipeline limits how fast a key may read. The builder waits and retries by itself; do not start a second build while one is running.
- **Building early.** People update until the cutoff. A report built at 11:00 misses the last hour.
- **The key.** It is your own, read from the environment. Never put it in a command line, a message, a file or a log.
- **Naming outside the company.** The report names counterparties and sites freely because it is internal. It never leaves ISS channels.

## Verification

What the checks cover, so you can explain a failure:

**Data checks (builder), every one must pass:**

1. Every active project is in the report, and none has two sections. Every paused project is named.
2. Every active project's status is shown as written, and each says whether that status was updated in the period.
3. Every open task, open waiting-on item and open date read from the pipeline is listed. The number listed equals the number read, and both equal the pipeline's own per-project counts (two separate readings of the same thing).
4. Every decision needed is shown and every past-due item is marked.
5. Every change and every note in the period is in the detail file.
6. A project added in the period is either in New sites or kept in the main group by name.
7. The pipeline did not change while the report was being built. If it did, build again.

**File checks (`check_huddle_files.py`):** the Word and PDF files exist and are newer than the markdown; no blank or nearly empty page; the header and classification are present; every project and every open task appears in the PDF text.

**By eye, before sending:** the cover shows the right meeting date and a data time within a few minutes of the cutoff; `comparedWith` in the builder's JSON line names last week's run (from the second week on).
