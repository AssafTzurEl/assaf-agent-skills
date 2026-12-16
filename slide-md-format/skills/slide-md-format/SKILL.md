---
name: slide-md-format
description: >-
  The specification of the slide-authoring Markdown (slide-md) format: the plain-text format for authoring a talk's or a course's slides and speaker notes, which slide-md-to-pptx turns into a PowerPoint deck and pptx-to-slide-md extracts back from one. Use whenever writing, editing, reviewing, or validating a slide-md file (blocks separated by `---`, notes after `===`, `# [Section …]` and `## [Slide …]` labels, `**Speaker Notes:**`, `**Design Instructions:**`), when deciding where an animation, formatting, or design instruction should go, or when another skill needs the full format. Not for converting files – use slide-md-to-pptx or pptx-to-slide-md for that.
metadata:
  version: 1.1.0
  format-version: "2.1"
  author: Assaf Tzur-El
---

# The slide-md format (format version 2.1)

Slide-authoring Markdown (slide-md) is a plain-text format for authoring slide decks in Markdown. It is the shared contract between three parties:

- **The author** (the user, usually working with Claude on a talk or a course) writes it.
- **`slide-md-to-pptx`** reads it and builds an unstyled `.pptx` skeleton.
- **`pptx-to-slide-md`** writes it by extracting an existing `.pptx`, so a deck can round-trip: `PPTX → slide-md → PPTX`.

After conversion, the deck is designed in PowerPoint, usually by Claude for PowerPoint, which reads each slide's **Design Instructions** block from the speaker notes and applies it (animations, layout, formatting).

This file is the only full copy of the spec. The converters carry a short summary and point here.

## At a glance

| Marker | Meaning |
| --- | --- |
| `---` (on its own line) | Separates one slide from the next |
| `===` (on its own line) | Within a slide, separates the slide content from the notes |
| `# [Section N: Name (~N min)]` | Starts a presentation section; applies to the slides that follow |
| `## [Slide N: Description (~N min)]` | Slide label; authoring scaffolding only, dropped on build |
| `# Heading` | The slide title (the first `#` heading in the slide content) |
| `[image: path — "alt"]` | An image to embed on the slide |
| `![alt](path)` | The same, in standard Markdown |
| `[qr: https://… — "alt"]` | A QR code for the URL, generated and embedded on build |
| `[hidden slide]` | Marks a hidden slide |
| `[any other text]` in the slide content | A design instruction for the text just above it; moved to the Design Instructions block on build |
| `**Speaker Notes:**` | Starts the speaker notes (after `===`) |
| `[^]` in the notes | A click cue for the presenter |
| `[cue]` in the notes | Any other presenter cue (`[pause]`, `[register: dry]`, …); stays in the notes as written |
| `**Design Instructions:**` | The last block of the notes: instructions for whoever designs the deck |

## A complete slide

```markdown
# [Section 1: Why Undefined Behavior Matters (~6 min)]

## [Slide 1: the compiler's contract (~2 min)]

# Why Undefined Behavior Matters

- The compiler assumes UB never happens
- Optimizations are built on that assumption
- Your "working" code can break on the next compiler upgrade

===

**Speaker Notes:**

Let's start with the basic contract.
- [^] The compiler assumes you never trigger UB.
- [^] Every optimization pass is allowed to rely on that.
- [^] [register: dry] So yes, your code worked yesterday. Congratulations.

**Design Instructions:**

Bullets on click, one per click, in sync with the [^] marks in the notes.

---
```

Blank lines between blocks keep Markdown viewers from merging lines into one paragraph. Within a paragraph, keep one line per paragraph (no manual wrapping); a single line break inside the notes is kept as a real line break.

## Labels: sections and slides

**Section label** – `# [Section N: Name (~N min)]` on its own line, before the first slide of the section. On build it becomes a native PowerPoint section named after the text that follows the colon, time included (`Name (~N min)`). `N` is for the author's orientation and may go stale when sections move; nothing depends on it.

**Slide label** – `## [Slide N: Brief description (~N min)]` on its own line at the top of a slide. It is scaffolding for the author: it is dropped on build, description and time with it. Per-slide times are an authoring aid that keeps the section estimate honest; the section's time is what travels to the deck.

Both labels are always in brackets, so no tool mistakes them for a slide title. Canonical forms are the ones above. Readers also accept the bare forms `[Section N: Name]` and `[Slide N]`, and the time is optional. `pptx-to-slide-md` writes `# [Section N: Name]` (the time, if any, is part of the section name) and `## [Slide N]` (N is the slide's position in the deck; the description can't be recovered).

## Slide title

The first `# Heading` after the slide label is the slide title. Write `# (untitled)` for a slide with no title.

## Slide content

Everything between the title and `===` is the slide content, as Markdown: paragraphs, `-` bullets (nested by two-space indents), `1.` numbered lists, tables, `**bold**`, `*italic*`, `***both***`, `~~strikethrough~~`, `` `code` `` and fenced code blocks, and `[text](url)` links. The content holds only what the audience is meant to see, plus the bracketed items below.

### Bracketed items in the slide content

A `[…]` that is not a link (`[text](url)`) or a Markdown image (`![alt](path)`) and is not inside code is one of:

- **An image** – `[image: path/to/picture.png — "alt text"]`. The path is relative to the MD file. The separator before the alt text is a dash (`—`, `–`, or `-`); the alt text is optional. Embedded on the slide on build.

  Standard Markdown, `![alt text](path/to/picture.png)`, is accepted as an alias and means exactly the same. `[image: …]` is the canonical form, and the one `pptx-to-slide-md` writes. In the alias, put a path that contains spaces in angle brackets (`![alt](<my pics/a.png>)`) or write the spaces as `%20`. Either way the image has to be a local file: a web address is not downloaded. An image that can't be found becomes a design instruction, so it isn't lost.
- **A QR code** – `[qr: https://example.com/talk — "alt text"]`. The separator and alt text work as for images. On build, the code is generated locally and points directly at the URL, with no redirect service in between. Write the full URL, scheme included (`https://`, `mailto:`, …) and without spaces; otherwise the bracket is an ordinary design instruction.
- **A hidden-slide marker** – `[hidden slide]`. (The converter does not re-hide slides yet; the marker is dropped.)
- **A design instruction** – anything else. Write it on its own line right after the text it refers to, or at the end of that line:

  ```markdown
  "Premature optimization is the root of all evil."
  [quote, large font, middle of the slide]

  – Donald Knuth
  [source, aligned to the right below the quote]
  ```

  On build it is removed from the slide and added to the Design Instructions block, labeled with the text it followed (shortened to about 40 characters):

  ```text
  "Premature optimization is the root of all…": quote, large font, middle of the slide
  "– Donald Knuth": source, aligned to the right below the quote
  ```

  A bracket with no text above it (right after the title) is a slide-level instruction and is added without a label.

Use inline brackets for instructions about one piece of text, and the Design Instructions block for instructions about the whole slide. Either way they end up in the same place.

`[^]` belongs in the notes only. Click steps on the slide itself are described in words ("bullets on click, one per click").

## Speaker notes

After `===`, the notes start with `**Speaker Notes:**`. Write `*(none)*` when a slide has no notes (and no Design Instructions block); readers treat it as empty.

The notes are Markdown, usually bullets that follow the slide's bullets. Everything in them except the Design Instructions block is for the presenter and is carried to the deck as written, brackets included:

- `[^]` marks the moment to click (reveal the next bullet, start an animation). It doubles as a hint to the designer: the number of `[^]`s should match the slide's click steps.
- Other presenter cues stay inline in brackets: `[pause]`, `[register: dry]`, `[Show: "…"]`, `[Fallback: …]`, and the like. What cues to use is up to the author's own guides; the format only says they stay in the notes untouched.

## The Design Instructions block

`**Design Instructions:**` on its own line starts the block. It is always the **last** block of a slide's notes: everything after the label, up to `---`, belongs to it.

It holds instructions for whoever designs the deck (in practice, Claude for PowerPoint): animations and click steps, layout, emphasis, colors, which visual treatment to use. Write them as plain Markdown lines – no brackets needed. They are carried into the PPTX notes as written, after a bold `Design Instructions:` paragraph, followed by any instructions moved there from the slide content.

The block sits in the notes rather than on the slide so that it survives the design work: after the designer is done, the author can compare what was asked with what was done, and only then delete the block.

Prefer explicit wording; a vague instruction is a guess. Phrases that work well:

- `Bullets on click, one per click` / `Bullets on click, all at once` / `No animation`
- `In sync with the [^] marks in the notes` (ties click steps to the presenter's cues)
- `"<text>": in red when it appears` / `"<text>": highlight on click N`
- `After the last click, dim the earlier bullets`
- A visual treatment by name (dictionary card, timeline, verdict slide, …) when the author's guides define one

A slide with no design needs has no block.

## Round trip

`pptx-to-slide-md` writes this format back, but a round trip is not byte-for-byte identical:

- Slide labels come back as `## [Slide N]` (position only; description and time are gone).
- Design instructions that were inline in the slide content come back inside the Design Instructions block, labeled with their text, not in their original spots.
- Animations found in the deck are described in the Design Instructions block (click steps and what each reveals), so a designer can rebuild them on a fresh deck. If the deck still has its original Design Instructions block, both appear.
- Charts and SmartArt are described as `[chart: …]` / `[SmartArt/diagram — …]` in the slide content.
- Styling (theme, fonts, colors, layouts) is out of scope. Formatting applied in PowerPoint is not turned back into instructions.

## Changes from format version 2.0

- New: `![alt](path)` is accepted as an alias of `[image: path — "alt"]`.
- New: `[qr: URL — "alt"]` puts a generated QR code on the slide.

Files written for 2.0 work as before.

## Changes from format version 1

- New: the `**Design Instructions:**` block at the end of the notes.
- Changed: bracketed text in the slide content is a design instruction, moved to the Design Instructions block with the text it follows as its label (format v1 moved it to a "Presenter instructions" list in the notes).
- Removed: `[^]` in the slide content, and the "Presenter instructions" notes block.
- Changed: canonical labels are `# [Section N: Name (~N min)]` and `## [Slide N: Description (~N min)]`; extracted decks use them too.

## Checklist for writing a slide-md file

- Every slide has a slide label, a `# Title` (or `# (untitled)`), `===`, and `**Speaker Notes:**`.
- Every section label carries its minutes; slide labels carry theirs while writing.
- The slide content holds only what the audience sees, plus images, QR codes, and bracketed design instructions right after their text.
- Presenter cues stay inline in the notes; `[^]` counts match the slide's click steps.
- Whole-slide design instructions go in a `**Design Instructions:**` block, last in the notes, worded explicitly.
