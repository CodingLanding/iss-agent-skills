#!/usr/bin/env python3
"""Checks the built Word and PDF files of the weekly huddle report before they are sent.

    python3 check_huddle_files.py <folder with the report files> <snapshot.json>

Exit 0 when every check passes; 1 otherwise. Prints one line per check.
Reads PDF text with pypdf when it is installed, else with the `pdftotext` command.
"""
from __future__ import annotations

import json
import re
import shutil
import subprocess
import sys
from pathlib import Path


def pdf_pages(path: Path) -> list[str] | None:
    try:
        import pypdf  # type: ignore
        return [(p.extract_text() or "") for p in pypdf.PdfReader(str(path)).pages]
    except ImportError:
        pass
    if shutil.which("pdftotext"):
        out = subprocess.run(["pdftotext", "-layout", str(path), "-"], capture_output=True, text=True, check=True).stdout
        return out.split("\f")[:-1] if out.endswith("\f") else out.split("\f")
    return None


def squash(s: str) -> str:
    return re.sub(r"\s+", "", s).lower()


def main(argv=None) -> int:
    argv = argv or sys.argv[1:]
    if len(argv) != 2:
        print(__doc__)
        return 2
    folder, snap = Path(argv[0]), json.loads(Path(argv[1]).read_text())
    results: list[tuple[str, bool, str]] = []

    def check(name, ok, detail=""):
        results.append((name, bool(ok), detail))

    failed_data = [c["check"] for c in snap.get("checks", []) if not c["passed"]]
    check("The data checks all passed when the report was built", not failed_data, "; ".join(failed_data))
    for kind in ("report", "detail"):
        md = next(iter(folder.glob(f"*-weekly-huddle-{kind}.md")), None)
        docx = next(iter(folder.glob(f"*-weekly-huddle-{kind}.docx")), None)
        pdf = next(iter(folder.glob(f"*-weekly-huddle-{kind}.pdf")), None)
        check(f"{kind}: markdown, Word and PDF files all exist", bool(md and docx and pdf))
        if not (md and docx and pdf):
            continue
        check(f"{kind}: Word and PDF are newer than the markdown", docx.stat().st_mtime >= md.stat().st_mtime and pdf.stat().st_mtime >= md.stat().st_mtime)
        pages = pdf_pages(pdf)
        if pages is None:
            check(f"{kind}: PDF text could be read", False, "install pypdf or pdftotext")
            continue
        check(f"{kind}: PDF has pages", len(pages) > 1, str(len(pages)))
        thin = [i + 1 for i, t in enumerate(pages) if i > 0 and len(t.strip()) < 300]
        check(f"{kind}: no blank or nearly empty page", not thin, "pages " + ", ".join(map(str, thin)))
        text = squash("".join(pages))
        check(f"{kind}: header and classification are present", "issmining" in text and "confidential-internal" in text)
        if kind == "report":
            names = [p["name"] for p in snap["projects"].values()]
            gone = [n for n in names if squash(n) not in text]
            check(f"report: every project in the pipeline is named in the PDF ({len(names)})", not gone, "; ".join(gone[:6]))
            titles = [t["title"] for t in snap["openTasks"].values()]
            gone = [t for t in titles if squash(t) not in text]
            check(f"report: every open task is in the PDF ({len(titles)})", not gone, "; ".join(gone[:4]))
    bad = [r for r in results if not r[1]]
    for name, ok, detail in results:
        print(("PASS  " if ok else "FAIL  ") + name + (f"  [{detail}]" if detail and not ok else ""))
    print(f"\n{len(results) - len(bad)} of {len(results)} passed." + ("" if not bad else " DO NOT SEND."))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
