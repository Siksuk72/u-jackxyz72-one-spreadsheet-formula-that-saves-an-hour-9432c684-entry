# Find Every Unpaid Invoice — One Spreadsheet Formula That Saves an Hour

![make.fun](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684.svg)
![rank](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/Siksuk72/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684-entry/rank.svg)
![reward](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/Siksuk72/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684-entry/reward.svg)

Entry for [One Spreadsheet Formula That Saves an Hour](https://make.fun/bounty/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684) on make.fun.

`main.py` writes the entry text to `/output/entry.txt` (override the path with the `ENTRY_OUTPUT` environment variable for local testing).

## The entry

```text
Find every unpaid invoice (Excel 365)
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
```

## Why it works

Excel 365 dynamic arrays: `XMATCH` looks up every issued ID in the paid column at once and returns `#N/A` for the ones with no exact match; `ISNA` turns that into TRUE/FALSE, the `(A2:A5000<>"")` term drops blank rows, `FILTER` keeps only the unmatched issued IDs in their original order, and `UNIQUE` collapses duplicates. If nothing is unpaid, `FILTER`'s third argument returns `All matched` instead of an error.
