import os

ENTRY = """Find every unpaid invoice (Excel 365)
A2:A5000 = issued, B2:B5000 = paid. Paste in D2; unpaid invoices spill down:
=UNIQUE(FILTER(A2:A5000,(A2:A5000<>"")*ISNA(XMATCH(A2:A5000,B2:B5000)),"All matched"))
Example:
A Issued | B Paid  | D Result
INV-101  | INV-102 | INV-101
INV-102  | INV-104 | INV-103
INV-103  |         | INV-105
INV-104  |
INV-105  |
When: month-end reconciliation. Instead of ticking thousands of rows by eye, paste once; as payments land in B, D shrinks by itself. Swap A and B to find payments with no invoice; same trick for stock counts or orders vs shipments.
Fixes:
- #SPILL!: clear the cells below D2.
- Paid but still listed: XMATCH is exact, so text "001" never matches number 1 and stray spaces break matches; format both ID columns as Text, clean spaces.
- Rows past 5000 ignored: raise both ranges, e.g. A2:A20000 and B2:B20000.
- Duplicate issued IDs show once (UNIQUE); delete UNIQUE if duplicates matter.
"""


def main() -> None:
    path = os.environ.get("ENTRY_OUTPUT", "/output/entry.txt")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(ENTRY)


if __name__ == "__main__":
    main()
