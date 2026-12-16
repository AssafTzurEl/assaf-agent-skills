---
name: slide-md-to-pptx
description: >-
  Convert a file written in the user's slide-authoring Markdown (slide-md) format – English, Hebrew, or mixed Hebrew/English – into a basic PowerPoint .pptx skeleton with full right-to-left (RTL) support. Use whenever the user wants to turn slide-md (blocks separated by `---`, content/notes separated by `===`, `# [Section …]` / `## [Slide …]` labels, `**Speaker Notes:**` and `**Design Instructions:**` blocks) into an editable deck, or complains that pasting such Markdown into PowerPoint breaks right-to-left alignment, flips the punctuation around English, or flags every Hebrew word as a typo. Produces real title/body placeholders, native PowerPoint sections, speaker notes with a Design Instructions block for the deck's designer (e.g. Claude for PowerPoint), tables, embedded images, generated QR codes, and per-paragraph text direction. The output is intentionally unstyled, ready to be designed afterwards.
metadata:
  version: 2.1.0
  format-version: "2.1"
  author: Assaf Tzur-El
---

# slide-md → PPTX

Converts a Markdown deck written in slide-authoring Markdown (slide-md) into a clean, RTL-aware `.pptx` skeleton. This is the slide counterpart of the `hebrew-md-to-docx` skill, and the inverse of `pptx-to-slide-md` (so a deck can round-trip: PPTX → slide-md → PPTX).

## Why this skill exists

Pasting slide-md into PowerPoint forces the user to right-align every Hebrew paragraph by hand, and still leaves bugs: punctuation and brackets around English (`ו-CTO.`, `[^]`) drift to the wrong side, and every Hebrew word is underlined as a spelling mistake because the runs carry no Hebrew language tag. This skill fixes all of that at the OOXML level and lays out one slide per block with the title, body, and speaker notes in the right places. Design (theme, layouts, animations) is a later step, driven by the Design Instructions the author wrote.

## How to run it

The converter is `scripts/slide_md_to_pptx.py` (Python 3; needs `python-pptx`, `mistune`, `Pillow`, and `segno`, listed in `requirements.txt`):

```bash
pip install python-pptx mistune Pillow segno --break-system-packages   # if needed
python scripts/slide_md_to_pptx.py INPUT.md -o OUTPUT.pptx
```

Options:

- `--template DECK.pptx` – build on a template so the output inherits a specific theme, fonts, and slide layouts. Without it, python-pptx's plain default theme is used.
- `--overrides overrides.json` – pin the base direction of ambiguous paragraphs (`{ "3": "rtl", "12": "ltr" }`, keyed by the index printed to stderr).
- `--code-font Consolas` – monospace font for code spans/blocks. Default `Consolas`.

Slide size: without a template the deck is **16:9 widescreen** (13.33"×7.5"), and the title/body placeholders are widened to fill it. With `--template`, the template's own slide size and layouts are kept as-is.

By default, run the converter without `--template`: the output is meant to be designed afterwards anyway. Only use `--template` if the user explicitly asks for a specific template, theme, fonts, or layouts.

## Input format (summary)

The converter reads **slide-md format 2.1**. The full specification is the `slide-md-format` skill; load it when you need more than this summary (writing or fixing a slide-md file, or an input the summary doesn't cover).

```markdown
# [Section 1: Section Name (~N min)]   <- native PowerPoint section "Section Name (~N min)"

## [Slide 1: Description (~N min)]     <- slide label, dropped

# Slide Title                          <- the slide title

Slide content: bullets, numbered lists, tables, **bold**, *italic*, `code`, [links](url).

[image: path/to/pic.png — "alt"]       <- embedded on the slide; ![alt](path/to/pic.png) works too

[qr: https://example.com — "alt"]      <- QR code, generated and embedded

"A quote worth showing."
[quote, large font]                    <- design instruction for the text above it

===

**Speaker Notes:**

- Notes in Markdown, with presenter cues inline: [^] click, [pause], …

**Design Instructions:**

Bullets on click, one per click.

---
```

- `---` separates slides; `===` separates the slide content from the notes.
- Section labels (`# [Section N: Name]`, or bare `[Section N: Name]`) start a native section named after the text that follows the colon. Slide labels (`## [Slide N: …]`, or bare `[Slide N]`) are dropped.
- The first `# Heading` is the slide title; `# (untitled)` means no title.
- In the slide content, `[image: …]` (or its alias `![alt](path)`) is embedded, `[qr: URL]` becomes a QR code, `[hidden slide]` is dropped, links and code are kept, and **any other `[bracket]` is a design instruction**: it is removed from the slide and added to the Design Instructions block, labeled with the text it followed.
- The notes are carried as written, brackets included. `*(none)*` means no notes.
- `**Design Instructions:**` is the last block of the notes.

## What gets converted

| slide-md | PowerPoint |
| --- | --- |
| `# [Section …]` | native section |
| `# Title` (first heading in the slide content) | slide title placeholder |
| paragraphs, `##`+ headings | body placeholder paragraphs (headings bold) |
| `-` / `1.` lists | bulleted / auto-numbered paragraphs with hanging indent |
| `**bold**`, `*italic*`, `~~strike~~` | run formatting |
| `` `code` `` / fenced blocks | monospace runs (LTR) |
| `[text](url)` | hyperlinked runs |
| tables | a table shape (RTL column order when Hebrew) |
| `[image: …]`, `![alt](path)` | embedded picture, with its alt text |
| `[qr: URL — "alt"]` | embedded picture of a QR code |
| other `[brackets]` in the slide content | lines in the notes' Design Instructions block, as `"<text>": <instruction>` |
| speaker notes | notes pane; single line breaks preserved |
| `**Design Instructions:**` block | end of the notes pane, after a bold `Design Instructions:` paragraph |

An image file that isn't found (or is a web address) is not embedded: the bracket goes to the Design Instructions block and a warning is printed. Tell the user about every such warning.

## QR codes

`[qr: https://… — "alt"]` is generated locally with `segno` and encodes the URL itself, so nothing on stage depends on a QR site or its redirects. The bracket needs a full URL, scheme included; anything else stays a design instruction, with a warning. The URL is also kept in the picture's name (`qr: https://…`, visible in PowerPoint's Selection Pane), which is how `pptx-to-slide-md` turns the picture back into `[qr: …]`.

Remind the user to scan each code from the final, designed deck: recoloring it, cropping its white margin, or shrinking it can make it unreadable.

## Speaker notes and the Design Instructions block

Notes keep the author's line structure: a single newline becomes a real line break. Bulleted/numbered notes get a hanging indent so the marker is spaced from the text even though the notes text frame defines no list styles.

When a slide has design instructions (its own block, or brackets moved from the slide content), the notes end with:

1. an empty paragraph (unless the notes are otherwise empty),
2. a bold `Design Instructions:` paragraph,
3. an empty paragraph,
4. the author's Design Instructions block, then the moved brackets, one per paragraph. A moved bracket is labeled with up to ~40 characters of the text it followed: `"Premature optimization is the root of…": quote, large font, middle of the slide`. A bracket right after the title has no label.

A `[^]` in the slide content is not part of format 2: it is moved like any other bracket ("click step here: reveal what follows on click") and a warning is printed.

## Next step: design in PowerPoint

The deck is an unstyled skeleton. The usual next step is Claude for PowerPoint, working through a few slides at a time. Give the user this prompt to paste (with the slide range filled in):

> Work on slides N–M. For each slide, read the "Design Instructions:" block at the end of the speaker notes and apply it (animations, formatting). The rest of the notes are for the presenter; don't change them. When you're done, list per slide what you did, then ask me whether to delete those slides' Design Instructions blocks.

In a new Claude for PowerPoint chat, paste the full prompt again; within the same chat, "do slides X–Y" is enough. The `[^]` marks in the notes help it line click steps up with the presenter's cues.

## Direction handling (the RTL core)

Unlike Word, PowerPoint sets text direction per **paragraph**, and there is no per-run RTL flag. So:

- Each paragraph's base direction is chosen by the **majority of strong directional characters** (Hebrew vs Latin), and written as `a:pPr/@rtl` plus a matching `@algn` (right for RTL, left for LTR).
- Within a paragraph, text is split into runs by script, and each run is tagged with a **language** (`a:rPr/@lang` = `he-IL` or `en-US`). This does two jobs: the spell-checker uses the Hebrew dictionary for Hebrew runs (no more everything-is-a-typo), and PowerPoint resolves bidi per run so neutral punctuation (dash, dot, brackets) around English joins the Hebrew side instead of drifting LTR. Digits stay LTR so numbers like `1920` never reverse. A neutral run takes the direction of the letters on both sides when they agree, and the paragraph's own direction otherwise, judged across the whole paragraph (so ` • ` between a phone number and a link in an LTR line stays LTR).
- Near-even paragraphs are printed to stderr as **ambiguous**; resolve them with `--overrides` keyed by the printed index.
- Tables whose header is Hebrew-dominant get right-to-left column order (`a:tbl` `@rtl`).

## Limitations

- The output is a plain, unstyled skeleton (default theme). Styling, layouts, and animations are a deliberate later step, described by the Design Instructions.
- Table and image positioning is a rough estimate (text height can't be known in advance), so a slide that mixes a lot of body text with a table/image may need manual repositioning.
- Hidden slides come through visible (the marker is dropped).
- Every content slide uses the "Title and Content" layout.
