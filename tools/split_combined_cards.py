#!/usr/bin/env python3
"""Split the combined model-card text file into one file per model card.

The combined file separates cards with "DOCUMENT n OF N: <title>" banners and marks
PDF pages with "----- [Page k] -----" lines. Each output card is written with
section markers of the form "<<SECTION: Pages a-b>>" so that code_model_cards.py treats every
group of consecutive pages as one section. Grouping keeps related text together while
the page labels let a coder trace every coding back to the original PDF page.

Usage:
  python tools/split_combined_cards.py data/raw/Combined_Model_and_System_Cards.txt data/model_cards
      [--target-chars 4500]
"""
import argparse
import re
from pathlib import Path

DOC_RE = re.compile(r"^DOCUMENT (\d+) OF (\d+): (.+?)\s*$", re.M)
MARKER = "<<SECTION: {}>>"  # read by code_model_cards.py; cannot collide with card text
PAGE_RE = re.compile(r"^-{3,} \[Page (\d+)\] -{3,}\s*$", re.M)
END_RE = re.compile(r"^\[END OF DOCUMENT \d+\]\s*$", re.M)
BANNER_RE = re.compile(r"^={20,}\s*$", re.M)
ORIG_RE = re.compile(r"^Original file: .*$", re.M)


def slug(title: str) -> str:
    title = re.sub(r":\s*Extracted Text$", "", title)
    return re.sub(r"[^A-Za-z0-9]+", "_", title).strip("_")


def group_pages(pages: list[tuple[int, str]], target: int) -> list[tuple[int, int, str]]:
    """Merge consecutive pages (or paragraphs) until a group reaches roughly `target` characters."""
    groups, cur = [], []
    for num, text in pages:
        size = sum(len(t) for _, t in cur)
        if cur and size + len(text) > target:
            groups.append(cur)
            cur = []
        cur.append((num, text))
    if cur:
        groups.append(cur)
    return [(g[0][0], g[-1][0], "\n\n".join(t for _, t in g)) for g in groups]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("combined", type=Path)
    ap.add_argument("out_dir", type=Path)
    ap.add_argument("--target-chars", type=int, default=4500)
    args = ap.parse_args()

    raw = args.combined.read_text(encoding="utf-8", errors="replace").replace("\r\n", "\n")
    heads = list(DOC_RE.finditer(raw))
    if not heads:
        raise SystemExit("No 'DOCUMENT n OF N' banners found.")
    args.out_dir.mkdir(parents=True, exist_ok=True)

    total_pages = 0
    for i, h in enumerate(heads):
        body = raw[h.end(): heads[i + 1].start() if i + 1 < len(heads) else len(raw)]
        body = END_RE.split(body)[0]
        body = ORIG_RE.sub("", BANNER_RE.sub("", body), count=1)
        num, title = int(h.group(1)), h.group(3)

        marks = list(PAGE_RE.finditer(body))
        if marks:
            # Text before the first page marker is the extraction note (source file name,
            # table rendering), not model-card content, so it is not coded.
            pages = []
            for j, m in enumerate(marks):
                end = marks[j + 1].start() if j + 1 < len(marks) else len(body)
                text = body[m.end(): end].strip()
                if text:
                    pages.append((int(m.group(1)), text))
            parts = []
            for a, b, text in group_pages(pages, args.target_chars):
                label = f"Page {a}" if a == b else f"Pages {a}-{b}"
                parts.append(MARKER.format(label) + f"\n\n{text}")
            n_pages = len(marks)
        else:  # no page markers (the OpenAI cards): group whole paragraphs instead
            paras = [(k + 1, p.strip()) for k, p in enumerate(re.split(r"\n\s*\n", body)) if p.strip()]
            parts = [MARKER.format(f"Part {k + 1}") + f"\n\n{text}"
                     for k, (_, _, text) in enumerate(group_pages(paras, args.target_chars))]
            n_pages = 0
        total_pages += n_pages

        out = args.out_dir / f"{num:02d}_{slug(title)}.txt"
        out.write_text("\n\n".join(parts) + "\n", encoding="utf-8")
        print(f"{out.name}: {n_pages} pages, {len(parts)} sections, {sum(len(p) for p in parts):,} chars")
    print(f"{len(heads)} cards, {total_pages} pages written to {args.out_dir}")


if __name__ == "__main__":
    main()
