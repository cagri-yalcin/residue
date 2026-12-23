"""Compares Residue with openpyxl, python-docx and python-pptx on files that others made.

    git clone --depth 1 https://github.com/apache/poi
    python scripts/compare.py poi/test-data

Each library is asked in its own way whether a file has hidden sheets, hidden
rows, comments, notes, hidden slides or deleted text. Files that a library
cannot open are counted and left out.
"""

from __future__ import annotations

import json
import re
import subprocess
import sys
import warnings
from collections import defaultdict
from pathlib import Path

import openpyxl
from docx import Document
from pptx import Presentation

RESIDUE = Path(__file__).resolve().parents[1] / "bin/residue.js"
warnings.simplefilter("ignore")


def ask(files: list[Path]) -> list[dict]:
    done = subprocess.run(["node", RESIDUE, "--json", *files], capture_output=True, text=True, check=False)
    return json.loads(done.stdout)


def filled(cells: object) -> bool:
    return any(c.value is not None for c in cells)


def others(path: Path) -> dict[str, bool]:
    if path.suffix == ".xlsx":
        sheets = openpyxl.load_workbook(path).worksheets
        shown = [s for s in sheets if s.sheet_state == "visible"]
        return {
            "A hidden sheet": any(filled(c for row in s.iter_rows() for c in row) for s in sheets if s not in shown),
            "Hidden rows": any(s.row_dimensions[i].hidden and filled(s[i]) for s in shown for i in list(s.row_dimensions)),
            "Comments": any(c.comment for s in sheets for row in s.iter_rows() for c in row),
        }
    if path.suffix == ".pptx":
        slides = Presentation(path).slides
        notes = [s.notes_slide.notes_text_frame for s in slides if s.has_notes_slide]
        return {
            "Notes of the speaker": any(n is not None and n.text.strip() for n in notes),
            "A hidden slide": any(s._element.get("show") in ("0", "false") for s in slides),
        }
    doc = Document(path)
    return {
        "Deleted text": bool(re.search(r"<w:delText[^>]*>[^<]*\S", doc.element.xml)),
        "Comments": len(list(doc.comments)) > 0,
    }


def main() -> int:
    files = sorted(p for p in Path(sys.argv[1]).rglob("*") if p.suffix in (".docx", ".xlsx", ".pptx"))
    reports = [r for i in range(0, len(files), 20) for r in ask(files[i : i + 20])]
    table: dict[str, list[int]] = defaultdict(lambda: [0, 0])
    refused = 0
    for path, report in zip(files, reports, strict=True):
        try:
            answers = others(path)
        except Exception:  # noqa: BLE001 - many of these files are broken on purpose
            refused += 1
            continue
        for what, theirs in answers.items():
            ours = any(f["title"].startswith(what) for f in report["findings"])
            if ours or theirs:
                table[f"{path.suffix} {what}"][0] += 1
                table[f"{path.suffix} {what}"][1] += ours == theirs
                if ours != theirs:
                    print("different:", path.name, what, "Residue" if ours else "the library")
    for what, (all_, same) in sorted(table.items()):
        print(f"{what:32} {same} of {all_}")
    crashed = sum("did not expect" in u for r in reports for u in r["unread"])
    print(f"{len(files)} files, {refused} not opened by the library, {crashed} surprised Residue")
    total = [sum(v[i] for v in table.values()) for i in (0, 1)]
    return 0 if total[0] == total[1] and not crashed else 1


if __name__ == "__main__":
    raise SystemExit(main())
