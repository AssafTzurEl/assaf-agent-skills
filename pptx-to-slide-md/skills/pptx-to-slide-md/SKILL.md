---
name: pptx-to-slide-md
description: >-
  Extract a PowerPoint (.pptx) file into the user's plain-text slide-authoring Markdown (slide-md) format: `# [Section …]` and `## [Slide N]` labels, a Markdown title + body per slide, a `===` separator, then speaker notes ending with a `**Design Instructions:**` block that describes the slide's animations, with `---` between slides. Use this whenever the user uploads or points to a .pptx and wants the slides "as text", "in my slide format", reverse-engineered back into editable source, or wants the bullets / notes / animations / images pulled out of an existing deck. Trigger even if they just say "turn this deck into text" or "extract the slides from this pptx" – that is what this skill is for.
metadata:
  version: 2.1.0
  format-version: "2.1"
  author: Assaf Tzur-El
---

# PPTX → slide-md

Convert an existing `.pptx` back into the plain-text format the user writes slides in, so a finished deck becomes editable source again. The output can be converted back with `slide-md-to-pptx`.

## Target format (summary)

The script writes **slide-md format 2.1**. The full specification is the `slide-md-format` skill; load it when you need more than this summary (for example, to edit the extracted file further).

```markdown
# [Section 1: Section Name]

## [Slide 1]

# Slide Title

Slide content in Markdown: bullets, numbered lists, tables, **bold**, *italic*, ~~strikethrough~~, [links](url).

[image: images/slide1_img1.png — "alt text"]

===

**Speaker Notes:**

Notes in Markdown.

**Design Instructions:**

Animations in the deck – 2 click steps:
- click 1: entrance of "First point"
- click 2: entrance of "Second point"

---
```

- `---` separates slides; `===` separates slide content from notes.
- A `# [Section N: Name]` label precedes the first slide of each section (only when the deck uses sections). The name is the PowerPoint section name, so a time like `(~N min)` comes back with it.
- Each slide starts with `## [Slide N]`, N being its position in the deck (a subset extraction keeps the original numbers). Descriptions and per-slide times from the original MD can't be recovered.
- `*(none)*` marks a slide with no notes.
- `**Design Instructions:**` is the last block of the notes. It holds the deck's own Design Instructions block, if the notes still have one (any capitalization, bold or not), followed by the animations found on the slide.

## How to run it

The work is done by `scripts/extract.py` (Python 3; needs `python-pptx` and `lxml`). `lxml` normally arrives as a dependency of `python-pptx`, but the script imports it directly (`from lxml import etree`), so it is declared in its own right in `requirements.txt`.

```bash
pip install python-pptx lxml --break-system-packages   # if not already present
python scripts/extract.py <input.pptx> -o <output.md>
```

Options:

- `-o, --output` – output path (default: `<input-stem>.md` in the cwd).
- `--slides` – subset to extract, e.g. `--slides 3-20` or `--slides 1,4,7-9` (1-based; default: all). Numbers in `## [Slide N]` stay absolute.
- `--images-dir DIR` – where to write extracted images (default: `<output-stem>_images/` next to the output file).
- `--no-images` – don't write image files; still emit `[image: filename]` inline.

After running, read the output file and make it available to the user. Surface the generated `.md` (and the images folder) using whatever file-sharing mechanism your runtime offers – a file preview or attachment if one exists, otherwise point the user to the output path. Don't paste a huge deck inline if it's long – write the file and show a representative excerpt.

## What gets extracted

- **Title** → `# Heading` (from the slide's title placeholder).
- **Body text** → bullets by indent level (`-`, nested with two spaces), numbered lists for auto-numbered paragraphs, plain paragraphs (each separated by blank lines) when a paragraph has no bullet. Run formatting becomes `**bold**`, `*italic*`, `***both***`, `~~strikethrough~~`, and `[text](url)` for hyperlinks. Adjacent runs with the same formatting are merged; soft line breaks within a paragraph become spaces.
- **Code** → recognized by its monospace font (Consolas, Cascadia Code/Mono, Courier New, Menlo, JetBrains Mono, etc.), whether set on the text or inherited from the text box or layout. Consecutive monospace paragraphs become one fenced block, with indentation and blank lines kept. Compiler, linker, and build output becomes a ` ```text ` block of its own; other code gets no language tag, because the deck doesn't record the language (see "Code languages" below). Monospace words inside other text (including bullets, table cells, and titles) become `` `code` `` spans. The notes are treated the same way.
- **Tables** → Markdown tables (pipes inside cells are escaped).
- **Images** → extracted to the images folder and referenced as `[image: <path> — "<alt text>"]` (alt text included when the shape has it).
- **QR codes** made by `slide-md-to-pptx` → `[qr: <URL> — "<alt text>"]`, read from the picture's name (`qr: https://…`). Any other QR code is an ordinary image.
- **Charts** → `[chart: <type> — "<title>"]` (not the underlying data).
- **SmartArt / diagrams** → `[SmartArt/diagram — text: ...]` when text is reachable, otherwise a note that the text isn't extractable.
- **Speaker notes** → Markdown under `**Speaker Notes:**` (`*(none)*` if empty), presenter cues such as `[^]` and `[pause]` as written.
- **Animations** → lines in the Design Instructions block, best-effort, see below.
- **Hidden slides** → flagged with `[hidden slide]`.
- **Sections** → `# [Section N: Name]` before the first slide of each section.
- Grouped shapes are walked recursively; shapes keep document order, with the title hoisted to the top.

Charts, SmartArt, and other bracketed descriptions in the slide content are treated as design instructions when the file is converted back, so they reach the Design Instructions block of the new deck, labeled with the text above them.

## Animations – what is and isn't recoverable

PowerPoint stores animations as a time-node tree (`<p:timing>`) that `python-pptx` does not expose, so the script parses the raw slide XML. Be honest with the user about the boundaries:

- **Reliable:** the number of click-advance steps, and which shape/paragraph each step reveals (the script maps the animated paragraph range back to its text). Build-by-paragraph reveals (one bullet per click) come through.
- **Reliable:** the effect *category* – entrance, exit, emphasis, motion path.
- **Not reported:** the specific effect *name* (Fade vs. Wipe vs. Fly-In). The preset-ID → name mapping is version-dependent and easy to get wrong, so the script deliberately reports only the category rather than guessing.
- **By design:** the description goes in the notes' Design Instructions block, as `Animations in the deck – N click steps:` followed by one `- click N: …` line per step. Converting the file back carries it into the new deck's notes, where the designer (e.g. Claude for PowerPoint) can rebuild the animations. If the deck still has its original Design Instructions block, both appear; offer to drop whichever is redundant.
- The script does **not** insert `[^]` click markers into the notes, because where each click belongs in the authored notes is not stored in the file. If the user wants `[^]` markers, offer to add them using the click count as a guide.
- If timing XML is present but can't be parsed, the block says `Animations in the deck: present, could not parse (…)` instead of failing.
- Formatting applied in PowerPoint (sizes, colors, alignment) is not turned back into instructions.

## Code languages (always ask)

The script lists every fenced block it left without a language on stderr, under `CODE BLOCKS WITHOUT A LANGUAGE`. After extraction, read those blocks, work out the likely language of each, and ask the user **once** for all of them, as a proposal to confirm or correct: "I created code blocks on slides 2, 3, and 6. They look like C++ (2, 3) and C# (6) – is that right?" Say which ones you can't tell (a short snippet is often valid in several languages). Also ask about blocks that don't look like code at all; they may be a monospace label to unfence.

Then add the confirmed tags to the opening fences in the output file (` ```cpp `, ` ```csharp `). Don't add a tag the user hasn't confirmed; if they skip the question, leave the fences untagged. The tags live only in the Markdown: they don't change the converted deck, and have to be added again if that deck is extracted.

## Build sequences across slides (always surface these)

Decks often split one idea across several consecutive slides: a list that grows one bullet per slide, or a fixed background with different things overlaid. The script flags runs of consecutive slides that share a title and prints them to stderr under `BUILD SEQUENCES DETECTED`, classifying each as either an additive build or a shared base with changing overlays.

Always extract these as separate slides (one block each, as normal) – do not merge them automatically. But after extraction, **tell the user which sequences were detected and offer to compact each into a single slide**, with the build described in the slide's Design Instructions block ("bullets on click, one per click") and `[^]` click markers in the notes. Only compact if the user agrees. This applies to additive lists, overlay-style sequences, and restyled finales (e.g. a slide that repeats the previous one with text struck through).

## Optional follow-ups

- **Describe images:** if your runtime can view images, open the extracted image files and, if the user wants, replace `[image: file]` with a short description.
- **Verify a tricky deck:** if the output looks off (e.g. a text box that should be a heading came through as a bullet, or vice-versa), the slide XML can be inspected directly; bullet detection relies on explicit `buNone`/`buChar`/`buAutoNum` formatting and falls back to "body placeholders bullet, everything else is plain", which is a heuristic, not a guarantee.

## Edge cases worth knowing

- Embedded media, OLE objects, and equations are not extracted (only noted if they carry text).
- Merged table cells repeat their content per the underlying model.
- Code in a proportional font can't be told from text and comes back as plain paragraphs. The same goes for a deck whose theme font is itself monospace: text in that font is not treated as code.
- A monospace font used only for looks (a decorative label, a big number) comes back as code. Check short one-line fences, and unfence the ones that aren't code.
- Code in separate text boxes comes back as separate fenced blocks. If the file is converted back, adjacent blocks land in the same placeholder, so extracting that deck joins them into one block (except build output, which is split off again).
- Syntax coloring and bold/italic inside a fenced block are dropped.
