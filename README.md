# assaf-agent-skills

A personal, vendor-neutral collection of [Agent Skills](https://docs.claude.com/en/docs/agents-and-tools/agent-skills/overview) built on the open `SKILL.md` standard.

A skill is just a folder: a `SKILL.md` file describing when and how to use it, plus any helper scripts. That makes these portable - usable with any AI assistant or agent that can follow the instructions and run the scripts, not tied to a single vendor. They happen to also be packaged as a [Claude Code plugin marketplace](https://code.claude.com/docs/en/plugin-marketplaces) for one-command installs, but that's only one of several ways to use them.

This is an umbrella catalog I add to over time. Each skill is cataloged as its own independently installable unit, so you can take only the ones you want.

## Skills in this collection

| Skill | What it does | Language |
| --- | --- | --- |
| [`hebrew-md-to-docx`](./hebrew-md-to-docx) | Converts Hebrew or mixed Hebrew/English Markdown into a properly formatted, RTL-aware Word `.docx`, setting per-paragraph text direction and fixing the bidi bugs you get from pasting Markdown into Word (reordered inline code, detached numbered markers, punctuation drifting to the wrong side). | Hebrew-focused; works on English too |
| [`slide-md-to-pptx`](./slide-md-to-pptx) | Converts a deck written in [slide-authoring Markdown (slide-md)](./slide-md-format/skills/slide-md-format/SKILL.md) (blocks separated by `---`, body/notes by `===`, design instructions for the deck's designer at the end of the notes) into an RTL-aware PowerPoint `.pptx` skeleton with real title/body placeholders, native sections, and speaker notes. The slide counterpart of `hebrew-md-to-docx`. | Language-agnostic; full Hebrew/RTL support |
| [`hebrew-md-to-html`](./hebrew-md-to-html) | Turns Hebrew or mixed Hebrew/English Markdown into a paste-ready HTML page with a Copy button, so the text pastes into Outlook, Gmail, Teams, or Word formatted and correctly right-to-left, with English terms, numbers, and punctuation kept in place. The quick alternative to going through Word when the text is headed for an email or a message. | Hebrew-focused; works on English too |
| [`pptx-to-slide-md`](./pptx-to-slide-md) | Extracts an existing `.pptx` back into the same [slide-md format](./slide-md-format/skills/slide-md-format/SKILL.md) `slide-md-to-pptx` consumes – so a finished deck becomes editable source again. The inverse of `slide-md-to-pptx`; the two round-trip (`PPTX → slide-md → PPTX`). | Language-agnostic |
| [`slide-md-format`](./slide-md-format) | The specification of the slide-md format shared by `slide-md-to-pptx` and `pptx-to-slide-md`: sections, slide labels, speaker notes, and the Design Instructions block. Install it wherever slide-md files are written, so Claude follows the format there too. | Language-agnostic |

The three `hebrew-*` skills run on English Markdown as well, but their reason to exist is the RTL handling. `pptx-to-slide-md` is language-agnostic.

`slide-md-to-pptx` and `pptx-to-slide-md` share one plain-text slide-authoring format. Its only full copy is the [`slide-md-format`](./slide-md-format/skills/slide-md-format/SKILL.md) skill; the two converters carry a short summary and point to it.

All five are portable: the four converters are pure Python (`python-docx` / `python-pptx` / `mistune` / `beautifulsoup4` / `Pillow` / `segno`) and `slide-md-format` is plain Markdown, with no agent-specific tool dependencies, so they work in any runtime that supports the `SKILL.md` standard.

## Install / use

Pick whichever fits your setup – none is more "official" than the others.

### Manual copy (any agent runtime)

Each skill lives at `<plugin-name>/skills/<skill-name>/`. Copy that inner skill folder into wherever your runtime looks for skills, then point your assistant at it:

```bash
# from a clone of this repo
cp -R hebrew-md-to-docx/skills/hebrew-md-to-docx ~/.claude/skills/
```

Because a skill is just instructions plus Python, you can also hand the folder to any other assistant (ChatGPT, a local agent, etc.) and have it follow `SKILL.md` and run the script directly.

### claude.ai / Claude Desktop (Settings → Capabilities)

Every push that changes a skill publishes a `<skill-name>.skill` archive as a GitHub Release asset (see [`.github/workflows/package-skills.yml`](./.github/workflows/package-skills.yml)). Download the one you want from the [Releases](https://github.com/AssafTzurEl/assaf-agent-skills/releases) page and upload it under **Settings → Capabilities**.

### Claude Code plugin marketplace

Add the marketplace once, then install whichever skills you want:

```text
/plugin marketplace add AssafTzurEl/assaf-agent-skills
/plugin install hebrew-md-to-docx@assaf
/plugin install slide-md-to-pptx@assaf
/plugin install hebrew-md-to-html@assaf
/plugin install pptx-to-slide-md@assaf
/plugin install slide-md-format@assaf
```

`/plugin marketplace add` also accepts the full repository URL. Once installed, Claude activates each skill automatically when a task matches its description.

## Repository layout

```text
assaf-agent-skills/
├── .claude-plugin/
│   └── marketplace.json          # catalogs each skill as a plugin (marketplace name: assaf)
├── hebrew-md-to-docx/            # one plugin per skill
│   ├── .claude-plugin/plugin.json
│   └── skills/hebrew-md-to-docx/ # the actual skill: SKILL.md, scripts/, assets/
├── slide-md-to-pptx/
│   ├── .claude-plugin/plugin.json
│   └── skills/slide-md-to-pptx/
├── hebrew-md-to-html/
│   ├── .claude-plugin/plugin.json
│   └── skills/hebrew-md-to-html/
├── pptx-to-slide-md/
│   ├── .claude-plugin/plugin.json
│   └── skills/pptx-to-slide-md/
├── slide-md-format/              # the slide-md format spec, as a skill
│   ├── .claude-plugin/plugin.json
│   └── skills/slide-md-format/
└── .github/workflows/package-skills.yml
```

The nested `skills/<skill-name>/` layout is what Claude Code requires to discover a skill inside a plugin; the inner folder is also the unit that gets zipped into a portable `.skill` and the unit you copy for manual install.

## License

[MIT](./LICENSE) © Assaf Tzur-El
