"""Write the spreadsheet-formula entry to /output/entry.txt.

The entry is a single copy-paste Excel 365 formula that lists every
invoice ID present in column A but missing from column B, so a month-end
reconciliation that used to mean sorting, highlighting and eyeballing
two lists collapses into one cell.
"""

from pathlib import Path

ENTRY = """\
THE MISSING-INVOICE FINDER (Excel 365, paste into any empty cell)
=IFERROR(TEXTJOIN(", ",TRUE,UNIQUE(FILTER(A2:A100,(A2:A100<>"")*(COUNTIF(B2:B100,A2:A100)=0)))),"All matched")

Example
A (sent)  B (paid)
INV-101   INV-102
INV-102   INV-101
INV-103   INV-105
INV-105   (blank)
INV-107   (blank)
Result: INV-103, INV-107

When to use it: month-end, to find which of hundreds of sent invoices
were never paid - no helper column, sorting or eyeballing. Swap A and
B to find payments that match no invoice.

Error checklist:
- Missing IDs at the bottom? Widen both ranges past your last row.
- An ID looks present yet is listed? A trailing space ("INV-103 ") or
  a number stored as text never matches; TRIM both columns first.
- Blanks are skipped and duplicates listed once, by design.
- "All matched" means FILTER found nothing missing - good news.
"""


def output_path() -> Path:
    """Prefer the grader's /output, fall back to ./output locally."""
    root = Path("/output")
    try:
        root.mkdir(parents=True, exist_ok=True)
        probe = root / ".write-probe"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink()
        return root / "entry.txt"
    except OSError:
        local = Path("output")
        local.mkdir(parents=True, exist_ok=True)
        return local / "entry.txt"


def main() -> None:
    text = ENTRY.strip() + "\n"
    assert 1 <= len(text) <= 1000, len(text)
    path = output_path()
    path.write_text(text, encoding="utf-8")
    print(f"wrote {len(text)} chars to {path}")


if __name__ == "__main__":
    main()
