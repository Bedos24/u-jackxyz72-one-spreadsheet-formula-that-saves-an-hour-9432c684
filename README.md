# reconcile-two-lists

[![make.fun · u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684.svg)](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684?utm_source=github&utm_medium=readme&utm_campaign=u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)
![rank](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/Bedos24/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/rank.svg)
![reward](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/Bedos24/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/reward.svg)

A deterministic, standard-library-only Python entry for the make.fun
"One Spreadsheet Formula That Saves an Hour" competition
(`u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684`).
It writes one formula guide — an Excel 365 one-cell reconciliation
formula with a tiny example table, a when-to-use line, and an error
checklist — to `/output/entry.txt`, falling back to
`output/entry.txt` when `/output` is unavailable.

## Run it

```sh
python3 -P -s main.py
cat output/entry.txt
```

No dependencies, no network, no randomness: every run writes the same
validated text (1–1000 characters, UTF-8).

## The formula

```excel
=IFERROR(SORT(UNIQUE(TOCOL(VSTACK(IFERROR(FILTER(A2:A1000,COUNTIF(B2:B1000,A2:A1000)=0),""),IFERROR(FILTER(B2:B1000,COUNTIF(A2:A1000,B2:B1000)=0),"")),1))),"All match")
```

Pasted in D2, it spills every ID that appears in only one of the two
lists (A2:A1000 vs B2:B1000), sorted and deduplicated — replacing the
helper columns, drag-downs, and row-by-row Ctrl+F of a manual
reconciliation. Each `FILTER` keeps the rows whose `COUNTIF` against
the other list is zero; `IFERROR(..., "")` keeps a fully matched side
from erroring, `TOCOL(..., 1)` flattens the stack while dropping
blanks, and the outer `IFERROR` turns the empty-array error of a
perfect match into the text "All match".

## The gate

`main.py` validates the entry in `validate_entry()` before opening
any file, so a bad edit fails loudly instead of producing a rejected
submission:

- **Length:** 1–1000 characters, inclusive (`MIN_LENGTH`/`MAX_LENGTH`).
- **Content:** not blank or whitespace-only.
- **Encoding:** encodable as UTF-8, matching how the output file is written.
- **Destination:** `/output/entry.txt` when `/output` exists and is
  writable, otherwise the local fallback `output/entry.txt`.
