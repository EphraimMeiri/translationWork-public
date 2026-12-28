# Reusing a work or passage

Use the [Hebrew table](markdown/he/README.md) to open a single edition, its records and the corresponding OCR. The [source table](markdown/ocr/README.md) includes alternative scans and works without a translation. Large Markdown files may exceed GitHub’s preview limit. Use **Raw** or download the release.

## Pick a format

- **Markdown** follows the Word export, including headings, footnotes and tables. Some complex tables contain HTML. Keep adjacent image folders with illustrated files. For smaller sections, use the original drafts and review files linked in the catalog.
- **JSONL** contains one UTF-8 JSON object per line. Paragraphs come first, followed by footnotes. Load just the work you need. This is a text extraction, so typography and merged table layout may differ from Word.
- **Source OCR** is uncorrected. The Markdown copies preserve line layout inside fenced blocks. Each form feed starts a new numbered segment. These numbers are local to the file. Use the raw TXT paths for exact bytes.
- **Bilingual data** in [Krauss excerpts](mishnah-panel/out2/) already connects German and Hebrew to Mishnah references. Elsewhere the catalog maps works to source files. It does not imply paragraph alignment.

## Import an edition

Run from the repository root or an extracted records bundle with Python 3.

```python
import json
from pathlib import Path

catalog = json.loads(Path("catalog.json").read_text(encoding="utf-8"))
work = next(w for w in catalog["works"] if w["id"] == "berliner")
sources = {s["id"]: s for s in catalog["ocr"]}
print(work["citation"], [sources[i]["raw"] for i in work["ocr_ids"]])

with open(work["jsonl"], encoding="utf-8") as f:
    rows = [json.loads(line) for line in f]
notes = {r["id"]: r["text"] for r in rows if r["kind"] == "footnote"}
for row in rows:
    if row["kind"] == "paragraph" and row["refs"]:
        print(row["id"], row["text"])
        for ref in row["refs"]:
            if "note" in ref:
                print(ref["offset"], notes[ref["note"]])
        break
```

## Fields and identifiers

[Catalog](catalog.json) schema version 1 uses repository-relative paths. Each work lists its citation, formats, counts, related drafts and OCR identifiers. Join `works[].ocr_ids` to `ocr[].id`. Empty lists indicate no matching text in this release. Bacher’s Ibn Janāḥ studies have OCR for the first three only. The draft collections include material beyond the Word exports. The sample overlaps other Krauss files. Count each passage once when building a corpus.

| JSONL field | Meaning |
|---|---|
| `id` | Work ID followed by `:p` and Word paragraph position or `:n` and Word note ID. Empty body paragraphs may be skipped. Pin a release or commit when citing an ID. |
| `kind`, `text` | Paragraph or footnote and its plain text, including printed page markers where present. Footnote paragraph breaks are newlines. |
| `refs` | Ordered insertion points for notes and images. Each offset counts Unicode code points from zero in the original text. Insert before the character at that offset. An offset equal to the text length means append. |
| `refs[].note` | Target footnote ID in the same JSONL. Markdown renderers may renumber notes independently. |
| `refs[].image` | Path to a PNG in the repository. Syriac examples often appear as images. |
| `style`, `cell` | Word paragraph style where recorded. Optional cell coordinates give one-based table, row and physical cell numbers. |

## Attribution and verification

Credit **תיקון טבת / Ephraim Meiri and contributors**, name the original author and work, link to [this repository](https://github.com/EphraimMeiri/translationWork-public) and [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/), and describe changes. The license covers project contributions only. It does not cover works whose catalog entry has a `license` field, such as the two Poznański translations contributed by David Yosef: ask before reusing those. Check AI-assisted drafts and OCR against print before quoting.

The full checkout contains all paths. A format-specific ZIP includes the catalog for discovery and only its selected files. To regenerate from a full checkout, run `python3 tools/markdown_editions.py`, `python3 tools/records.py`, then `python3 tools/catalog.py` with Python 3.10+ and Pandoc 3.6.4. The catalog builder verifies note counts, Hebrew letter counts and illustration links.
