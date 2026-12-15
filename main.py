"""One Spreadsheet Formula That Saves an Hour - make.fun entry.

Writes one short formula guide to /output/entry.txt.

The formula is a one-cell pivot: LET names the sorted list of distinct
non-blank categories once, then MAP runs SUMIF for each category and
HSTACK puts the names and totals side by side as a spill. Every
function used (LET, SORT, UNIQUE, FILTER, HSTACK, MAP, LAMBDA, SUMIF)
exists in both Google Sheets and Excel 365 with the same syntax, so
the entry can name both sheets honestly. The example is deliberately
tiny: Food appears twice so the aggregation is visible, and the
result rows are alphabetical because SORT orders the categories.
IFERROR turns the no-categories case (FILTER finds nothing) into a
plain "No data" instead of #CALC! in Excel or #N/A in Sheets. The
checklist names the traps that survive that guard: rows past the
range, text amounts SUMIF silently ignores, blank categories whose
amount is dropped, trailing-space names, SUMIF wildcards in a name,
a blocked spill, and semicolon-separator locales.
"""

import os

ENTRY_LINES = [
    "Totals by category in one cell (Google Sheets / Excel 365)",
    "Paste in D2, with D:E clear below:",
    '=IFERROR(LET(u,SORT(UNIQUE(FILTER(A2:A1001,A2:A1001<>""))),'
    'HSTACK(u,MAP(u,LAMBDA(x,SUMIF(A2:A1001,x,B2:B1001))))),"No data")',
    "Example: A Category | B Amount -> D:E",
    "Food | 12",
    "Travel | 30",
    "Food | 8",
    "Books | 5",
    "Result:",
    "Books | 5",
    "Food | 20",
    "Travel | 30",
    "Use when: a long Category|Amount list (expenses, sales by rep) "
    "needs per-category totals. One paste replaces a pivot table, a "
    "SUMIF per category, sorting and refreshing as rows change.",
    "Check:",
    "- Ranges: keep A/B the same rows, under the header; past row "
    "1001 is missed, so extend both together.",
    '- Text numbers: "12" as text in B is ignored by SUMIF, so make '
    "B real numbers. Blank B adds 0; blank A drops that row and its "
    "amount.",
    '- Names must match: "Food " (trailing space) totals separately; '
    "* or ? in a name acts as a SUMIF wildcard.",
    "- Blocked spill (#SPILL! Excel, #REF! Sheets): clear D:E. "
    "Semicolon locales: swap commas for semicolons.",
]

OUTPUT_PATH = "/output/entry.txt"
MIN_CHARS = 1
MAX_CHARS = 1000

REQUIRED_PARTS = [
    "Google Sheets / Excel 365",
    "=IFERROR(LET(u,SORT(UNIQUE(FILTER(",
    "HSTACK(u,MAP(u,LAMBDA(x,SUMIF(",
    "Result:",
    "Books | 5",
    "Food | 20",
    "Travel | 30",
    "Use when:",
    "Check:",
    "trailing space",
    "wildcard",
    "#SPILL!",
    "Semicolon locales",
]


def validate(entry: str) -> str:
    """Enforce the kit gate plus this guide's four required parts."""
    if not isinstance(entry, str):
        raise TypeError("entry must be a string")
    if entry != entry.strip():
        raise ValueError("entry must not have leading/trailing space")
    if "\r" in entry or "\t" in entry:
        raise ValueError("entry must use plain newlines and spaces")
    if any(ord(char) < 0x20 and char != "\n" for char in entry):
        raise ValueError("entry must not contain control characters")
    if "  " in entry:
        raise ValueError("entry must use single spaces")
    for line in entry.splitlines():
        if line != line.rstrip():
            raise ValueError("entry lines must not end with space")
    if not MIN_CHARS <= len(entry) <= MAX_CHARS:
        raise ValueError(
            f"entry must be {MIN_CHARS}-{MAX_CHARS} characters, "
            f"got {len(entry)}"
        )
    for part in REQUIRED_PARTS:
        if part not in entry:
            raise ValueError(f"missing required part: {part}")
    entry.encode("utf-8")
    return entry


def main() -> None:
    entry = validate("\n".join(ENTRY_LINES))
    os.makedirs(os.path.dirname(OUTPUT_PATH), exist_ok=True)
    with open(OUTPUT_PATH, "w", encoding="utf-8") as handle:
        handle.write(entry + "\n")


if __name__ == "__main__":
    main()
