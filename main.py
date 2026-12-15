"""Write one spreadsheet-formula guide to the competition output file.

The guide gives a single Excel 365 formula that reconciles two lists
in one cell: it spills every ID found in only one of the two lists,
sorted and deduplicated, or "All match" when the lists agree. The
text carries the four required parts — the copy-paste formula, a tiny
example table, a when-to-use line, and an error checklist — inside
the competition's 1-1000 character gate.
"""

import os

ENTRY = '''Reconcile two lists in one cell (Excel 365). Paste in D2 — spills every ID in only ONE list, no helper columns/dragging:
=IFERROR(SORT(UNIQUE(TOCOL(VSTACK(IFERROR(FILTER(A2:A1000,COUNTIF(B2:B1000,A2:A1000)=0),""),IFERROR(FILTER(B2:B1000,COUNTIF(A2:A1000,B2:B1000)=0),"")),1))),"All match")

Example (A=ledger, B=bank; spills from D2):
A | B | Result
INV-101 INV-102 INV-101
INV-102 INV-103 INV-104
INV-103 INV-104

When: bank vs ledger, stock vs system, roster vs badges — lists that should match. An hour of Ctrl+F becomes seconds; match = "All match".

Checklist:
- Ranges: extend A2:A1000/B2:B1000 past the last row or tails go unchecked; clear cells below D2 or #SPILL!.
- Text vs numbers: 00101 (text) ≠ 101 (number); "INV-101 " ≠ "INV-101". Format/TRIM both alike first.
- Duplicates: presence only, not counts — twice in A, once in B won't flag.
- Blanks ignored; keep headers out (start row 2) or they flag as mismatches.
- Excel 365 only (VSTACK/TOCOL); older Excel: #NAME?.'''

MIN_LENGTH = 1
MAX_LENGTH = 1000


def validate_entry(entry: str) -> str:
    """Return ``entry`` unchanged if it passes the competition gate.

    The gate is checked before any file is touched, so a bad edit to
    ``ENTRY`` fails loudly instead of writing a rejected entry:

    * length between ``MIN_LENGTH`` and ``MAX_LENGTH`` characters
      (inclusive), matching the stated 1-1000 character limit;
    * not blank or whitespace-only;
    * encodable as UTF-8, the encoding the output file is written in.

    Returning the validated string (rather than ``None``) lets callers
    write ``validate_entry(ENTRY)`` and makes it impossible to write a
    value that skipped the checks by accident.
    """
    if not MIN_LENGTH <= len(entry) <= MAX_LENGTH:
        raise ValueError(
            f"entry must be {MIN_LENGTH}-{MAX_LENGTH} characters, "
            f"got {len(entry)}"
        )
    if not entry.strip():
        raise ValueError("entry must not be blank")
    entry.encode("utf-8")
    return entry


def output_path() -> str:
    """Prefer the grader's /output directory, else use a local fallback."""
    if os.path.isdir("/output") and os.access("/output", os.W_OK):
        return "/output/entry.txt"
    return os.path.join("output", "entry.txt")


def main() -> None:
    """Validate the entry, then write it to the output file."""
    entry = validate_entry(ENTRY)

    path = output_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as handle:
        handle.write(entry)


if __name__ == "__main__":
    main()
