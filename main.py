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
"""

import os

ENTRY_LINES = [
    "Totals by category in one cell (Google Sheets / Excel 365)",
    "Paste in D2, with D:E clear below:",
    '=LET(u,SORT(UNIQUE(FILTER(A2:A1001,A2:A1001<>""))),'
    "HSTACK(u,MAP(u,LAMBDA(x,SUMIF(A2:A1001,x,B2:B1001)))))",
    "Example A:B in, D:E out:",
    "Food | 12",
    "Travel | 30",
    "Food | 8",
    "Books | 5",
    "Result:",
    "Books | 5",
    "Food | 20",
    "Travel | 30",
    "Use when: a long Category|Amount list needs totals per category.",
    "One paste replaces a pivot table and a SUMIF per category.",
    "Check:",
    "- Ranges: keep A and B the same rows, starting under the header.",
    '- Text numbers: "12" as text in B is ignored by SUMIF.',
    "- Blank A drops that row; blank B adds 0.",
    "- Blocked spill: clear D:E below the formula.",
]

OUTPUT_PATH = "/output/entry.txt"
MIN_CHARS = 1
MAX_CHARS = 1000

REQUIRED_PARTS = [
    "Google Sheets / Excel 365",
    "=LET(u,SORT(UNIQUE(FILTER(",
    "HSTACK(u,MAP(u,LAMBDA(x,SUMIF(",
    "Result:",
    "Books | 5",
    "Food | 20",
    "Travel | 30",
    "Use when:",
    "Check:",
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
