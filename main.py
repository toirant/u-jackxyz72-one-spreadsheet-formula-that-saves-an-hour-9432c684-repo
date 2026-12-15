#!/usr/bin/env python3
"""Write the spreadsheet-formula entry text to /output/entry.txt.

One reusable formula, identical syntax in Excel 365 and Google Sheets:
SORT over FILTER keeps rows whose due date is set, before today, and
whose Paid cell is empty, oldest due date first. The gate allows 1 to
1000 UTF-8 characters, so the text below is kept tight and asserted.
"""

import os

ENTRY = """Overdue-invoice chase list (Excel 365 + Sheets)
Paste in G2 (keep below/right empty to spill):
=SORT(FILTER(A2:E100,(A2:A100<>"")*(A2:A100<TODAY())*(E2:E100="")))
When: weekly, instead of hand-scanning hundreds of invoices for who to chase; it refreshes as payments land.
Example, today 15 Jan 2026: A Due|B Invoice|C Customer|D Amount|E Paid
5 Jan|INV-101|Ada|400|
20 Jan|INV-102|Ben|250|
2 Jan|INV-103|Cleo|900|3 Jan
10 Jan|INV-104|Dan|150|
15 Jan|INV-105|Eve|300|
Result (oldest due first):
5 Jan|INV-101|Ada|400|
10 Jan|INV-104|Dan|150|
Ben not due, Cleo paid, Eve due today (not overdue: <, not <=).
Checklist:
- Real dates only: text dates compare wrong; ISNUMBER(A2)=TRUE.
- Unpaid = Paid truly empty: space, "No" or 0 counts as paid, hiding it.
- Blank due date excluded (A<>""): fill it or never chased.
- All ranges rows 2:100; extend together or sizes mismatch.
- Blocked spill: #SPILL! (Excel) / #REF! (Sheets); clear those cells.
- None overdue: #CALC! / #N/A means none, not broken.
"""


def main() -> None:
    text = ENTRY.strip() + "\n"
    assert 1 <= len(text) <= 1000, f"entry is {len(text)} characters"
    assert text.strip(), "entry must not be only whitespace"
    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8", newline="\n") as fh:
        fh.write(text)


if __name__ == "__main__":
    main()
