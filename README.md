# One Spreadsheet Formula That Saves an Hour: Totals by Category in One Cell

[![make.fun bounty](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684.svg)](https://make.fun/competitions/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)
[![rank](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/israeladewumi/spreadsheet-formula-makefun/rank.svg)](https://make.fun/competitions/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)
[![reward](https://make.fun/badge/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684/israeladewumi/spreadsheet-formula-makefun/reward.svg)](https://make.fun/competitions/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684)

Bounty: https://make.fun/competitions/u-jackxyz72-one-spreadsheet-formula-that-saves-an-hour-9432c684

## Why it works

The entry is a one-cell pivot table that pastes into both Google Sheets and Excel 365 with identical syntax. `LET` names the sorted list of distinct non-blank categories once (`SORT(UNIQUE(FILTER(...)))`), `MAP` runs a `SUMIF` for each category, and `HSTACK` spills the names and totals side by side, so new rows inside the range update the summary with no pivot refresh, no per-category formulas to drag, and no re-sorting. `IFERROR` turns the empty-data case into a plain "No data" instead of `#CALC!` (Excel) or `#N/A` (Sheets). The example keeps Food twice so the aggregation is visible at a glance, and the result is alphabetical because `SORT` orders the categories. The checklist covers the traps that actually bite: rows past the range, text amounts that `SUMIF` silently ignores, blank categories whose amount is dropped, trailing-space names, `*`/`?` wildcards in a category name, a blocked spill (`#SPILL!` / `#REF!`), and semicolon-separator locales.

## Revision rationale

The first draft was the bare `LET`/`MAP`/`SUMIF` spill with a four-line checklist. It was revised after simulating edge cases in Python: an all-blank category column made `FILTER` error, so the `IFERROR(...,"No data")` guard was added; the example gained explicit column labels (A Category, B Amount, out to D:E) so a novice knows where to paste and what each column holds; and the checklist gained the row-1001 range limit, the trailing-space and SUMIF-wildcard name traps, the exact spill error names for each sheet, and the semicolon-locale separator swap. A Sheets-only `QUERY ... group by` version was shorter but locked out Excel readers, and a reconciliation (`FILTER`/`MATCH`) version saved similar work but only in Excel 365, so the both-sheets pivot won on the works-exactly-as-written criterion.

## Run

```sh
python3 -P -s main.py
cat /output/entry.txt
```

`main.py` validates the entry against the kit gate (UTF-8 text, 1–1000 characters, not only white space) plus completeness checks for the formula, the exact example result, the when-to-use line and the checklist traps, then writes it to `/output/entry.txt`. The entry text is 977 characters.

## Licence

MIT — see [LICENSE](LICENSE).
