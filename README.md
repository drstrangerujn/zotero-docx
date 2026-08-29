# zotero-docx

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Tests](https://img.shields.io/badge/tests-67%20passing-brightgreen.svg)](skills/zotero-docx/test_zotero_docx.py)

> Rewrite the body text of a `.docx` without breaking the Zotero citations in it. They stay live: refreshable, restylable, able to regenerate the bibliography.

[中文版 README](README_zh.md)

---

## The problem

Open a manuscript with python-docx, assign `paragraph.text = "..."`, save. The Zotero citations in that paragraph are now dead text. No error is raised and the file still opens, but Zotero's Refresh has nothing left to act on. Most people notice when they try to switch citation styles before submission.

Because the failure is silent, this library refuses by default. Thirteen classes of structural risk are rejected outright, and the output is discarded if the field inventory taken after the rewrite doesn't match the one taken before.

## Quick start

```python
from zotero_docx import process, precheck, Refused

def rewrite(text):            # only ever receives body text outside citation fields
    if len(text) < 4:         # short fragments are usually punctuation
        return None
    return text.replace('old wording', 'new wording')

# 1. Inspect first. Raises Refused rather than guessing.
rep = precheck('paper.docx')
print(rep['fields'], 'fields', rep['bibl'], 'bibliographies', rep['style'])

# 2. Dry run: report every edit, write nothing.
r = process('paper.docx', 'out.docx', fn=rewrite, dry_run=True)
for part, old, new in r['changes'][:10]:
    print(repr(old), '->', repr(new))

# 3. Write. Output is discarded if verification fails.
r = process('paper.docx', 'out.docx', fn=rewrite)
print(r['citations'], 'citations preserved')
```

Switch bibliography style. The user still has to hit Refresh in Word for it to re-render:

```python
process('paper.docx', 'out.docx',
        new_style='http://www.zotero.org/styles/china-national-standard-gb-t-7714-2015-numeric')
```

Three switches, all off by default: `allow_revisions=True` for documents with unresolved tracked changes, `allow_heavy_rewrite=True` when edits exceed half the body, `overwrite=True` when the target exists.

`fn` receives text already joined across runs, so it gets whole sentences instead of fragments. Return `None` to leave a segment alone.

## How Zotero stores a citation

As an OOXML complex field — a sequence of runs, not plain text and not a bookmark:

```
fldChar(begin) → instrText(field code, holds the full CSL JSON) → fldChar(separate) → display text → fldChar(end)
```

The whole bibliographic record — authors, journal, abstract, DOI — sits in the field code, so every citation carries its own data.

The bibliography style is stored outside the body, in `docProps/custom.xml`, as custom properties named `ZOTERO_PREF_1`, `ZOTERO_PREF_2` and so on. Word caps a single custom property at 255 characters, so Zotero slices the preference blob at 255 and spreads it across numbered properties. Reading it means concatenating in order; writing it means re-slicing and renumbering `pid`.

## What breaks it

Measurements below come from one manuscript: 37 citation fields, 1 bibliography, tracked changes on.

**`paragraph.text = "..."` destroys fields.** python-docx's setter calls `clear()` first, which drops every run in the paragraph, fields included.

| Operation | Fields | fldChar |
|---|---|---|
| Original | 37 | 114 |
| Open and save, no edits | 37 | 114 |
| Edit `run.text` (39 sites, skipping fields) | 37 | 114 |
| `p.text = "..."` on one paragraph | **33** | **102** |

One paragraph costs four citations.

**Iterating `paragraph.runs` misses runs.** With tracked changes on, runs get wrapped in `w:ins`, `w:del` or `w:hyperlink`, and python-docx only returns direct children. This file has 1461 `w:r` elements, 76 of which the API does not return; three of those are fldChars. Traversal here follows `root.iter(w:r)` in document order instead.

**Deleted fields use a different tag.** A field inside a deletion mark stores its code in `w:delInstrText` rather than `w:instrText`. One of the 37 `ZOTERO_ITEM` fields in this file was there.

Field state is also tracked per part rather than reset per paragraph, since a field may legally span paragraphs, and citations can appear in `footnotes.xml`, `endnotes.xml` and headers/footers.

## What it refuses

| Situation | Reason |
|---|---|
| Zotero stored citations as Bookmarks | Scanning only fields would report "0 citations" and then rewrite freely |
| Bookmark names prefixed `ZOTERO_` / `CSL_` | Same |
| Strict OOXML | Only validated against transitional |
| Field begin/separate/end unbalanced | File is already damaged |
| No citation fields found | "Found nothing" should not be read as "safe" |
| Contains `altChunk` | Outside the scan's reach |
| Unknown `fldCharType` | A forged marker can hide a real field boundary |
| Source and destination are the same file | No in-place overwrite |
| Style id contains quotes or other illegal characters | Would corrupt the preference blob |
| Destination exists | Unless `overwrite=True` |
| Edits exceed half the body | Unless `allow_heavy_rewrite=True` |
| One segment grows past 3× its original | Judged per segment, so one bloated passage cannot be averaged out by another |
| Unresolved tracked changes | Unless `allow_revisions=True` |
| Digitally signed document | Rewriting the package voids the signature and it cannot be re-signed |
| Field inventory changed after the rewrite | Output discarded, nothing written |

Writing goes through a temp file. Zip integrity, XML parseability and a field-by-field inventory comparison all have to pass before an atomic replace.

The inventory hashes four things per field: the full field code, the display text after `separate`, whether `separate` exists, and the chain of revision wrappers around it (`w:ins`, `w:del`, `w:moveFrom`, `w:moveTo`). The wrapper chain is there because two fields can be byte-identical inside while one sits bare and the other is wrapped in `w:moveFrom` — accept the revisions and the wrapped one disappears along with its citation.

## Hard boundaries

Text is never merged across these. Moving words past them leaves bookmarks pointing at empty ranges and comments anchored to nothing.

- **Between runs**: bookmarks, comment ranges, spell-check marks, permission ranges, move ranges
- **Wrapping runs**: hyperlinks, revision marks, content controls, smartTags, move blocks
- **Inside a run**: any direct child other than `w:rPr` and `w:t` — footnote references, images, symbols, tabs, breaks, soft hyphens, page breaks

The last rule is written as an exclusion rather than an allowlist of anchor types. An allowlist has to enumerate every case correctly, and anything absent from it gets merged across: with `w:lastRenderedPageBreak` missing from such a list, text on both sides merges and the mark relocates to the end of the run.

## Known limits

- Covers `document`, `footnotes`, `endnotes`, `comments`, headers and footers under `word/`
- Text inside charts (DrawingML) is out of scope
- Style switching rewrites the recorded style id only; re-rendering requires Refresh in Word
- Without `docProps/custom.xml`, body rewriting works but style switching raises

## Verification

```bash
python3 test_zotero_docx.py                              # 67 checks (64 without the real sample)
python3 verify_external.py out.docx --compare paper.docx  # LibreOffice + python-docx cross-check
```

Most self-tests run against deliberately malformed files: Bookmark mode, strict OOXML, a field missing `end`, a field missing `separate`, a genuine `altChunk`, bookmarks straddling segments, comment ranges, whether an anchor-bearing run gets relocated, whether nested textbox paragraphs get rewritten twice, whether one bloated segment can be averaged away by another.

External verification reads the output through two independent implementations, since a test suite proves its own assumptions hold and not that other software accepts the file. With `--compare` it renders both to PDF and compares page count and size:

```
PASS LibreOffice   parsed fully (199635 bytes, 30 pages)
PASS python-docx   173 paragraphs, 60158 characters
PASS page count    original 30 / rewritten 30
```

If LibreOffice fails to convert anything at all, including plain text, with `Error: source file could not be loaded`, the cause is a missing component rather than the version. Some environments ship `libreoffice-core`, `-draw` and `-impress` without `libreoffice-writer`, and Writer is what opens anything text-shaped.

```bash
dpkg -l | grep -c libreoffice-writer     # 0 means it's missing
sudo apt install libreoffice-writer
```

## Don't

Don't round-trip through Pandoc. Its docx reader converts citations into Pandoc-native citation objects, which is not a transparent round trip.

Don't open and re-save in LibreOffice. Zotero warns about this explicitly: Word stores citations as Fields, LibreOffice defaults to ReferenceMarks, and converting between them loses data in both directions.

Don't have a script rewrite display text or rebuild the bibliography. Leave that to Zotero's Refresh.

## Rendering citations yourself

The CSL JSON is in the file, so this is possible, but it is a poor main path. `citeproc-py`'s own documentation lists year-suffix disambiguation, collapsing and subsequent-author-substitute as unimplemented. `citeproc-js` states that `makeCitationCluster()` is not for production use, and that the correct approach is `processCitationCluster()` with a document-wide registry, because ordering, disambiguation and *ibid* all depend on position.

No official Zotero CLI can refresh an unopened `.docx` headlessly either. The `ZoteroRefresh` macro acts only on the active document in Word.

## Install as an agent skill

```bash
clawhub install zotero-docx
```

Or point your agent at `skills/zotero-docx/SKILL.md`.

## Acknowledgements

The OOXML behaviour documented here was mapped, and the code and test suite written, with [Claude](https://claude.ai) (Anthropic).

The `w:moveFrom` gap in the field inventory was found by [Codex](https://openai.com/codex) in an adversarial review pass, along with a file-descriptor leak in the temp-file path and a case where a field code split across several `instrText` elements went undetected.

## License

MIT
