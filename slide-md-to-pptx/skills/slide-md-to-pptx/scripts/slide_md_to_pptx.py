#!/usr/bin/env python3
"""
Hebrew slide-authoring Markdown (slide-md) -> PowerPoint (.pptx) converter, RTL-aware.

Reads slide-md format 2.1 (specified in the slide-md-format skill; SKILL.md
has a summary). Produces a basic, editable .pptx
skeleton (one slide per block, native PowerPoint sections, speaker notes), to be
styled afterwards. Without a template the deck is 16:9 widescreen.

Direction handling
------------------
* Each paragraph gets a base direction (a:pPr/@rtl + @algn) by majority of strong
  directional characters.
* Within a paragraph, text is split into runs by script. Each run is tagged with
  a language (a:rPr/@lang = he-IL or en-US). The language tag (a) makes the
  spell-checker use the right dictionary instead of flagging all Hebrew as typos,
  and (b) makes PowerPoint resolve each run's bidi direction, so neutral
  punctuation (dash, dot, brackets) around English stays on the Hebrew side
  instead of drifting LTR. This mirrors the per-run direction marking the
  hebrew-md-to-docx skill does with w:rtl.
* A single newline inside a paragraph is rendered as a real line break (Markdown
  would otherwise collapse it to a space), so the author's line structure in
  speaker notes is preserved.
* Bulleted/numbered paragraphs get a hanging indent so the marker is spaced from
  the text even in text frames (e.g. notes) that define no list styles.
* Ambiguous (near-even) paragraphs are reported; pin them with --overrides.
* Sections are a Microsoft 2010 extension with no python-pptx API, so the
  <p14:sectionLst> is written directly into presentation.xml.
"""

import argparse
import io
import json
import os
import re
import sys
import uuid
from urllib.parse import unquote
from xml.sax.saxutils import escape

import mistune
from pptx import Presentation
from pptx.util import Inches, Emu
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn

# 16:9 widescreen (standard PowerPoint), used when no template is supplied.
WIDE_W = Emu(12192000)   # 13.333"
WIDE_H = Emu(6858000)    # 7.5"

# ---------------------------------------------------------------------------
# Direction detection (ported from hebrew-md-to-docx)
# ---------------------------------------------------------------------------

HEB_RE = re.compile(r"[\u0590-\u05FF\uFB1D-\uFB4F]")   # escapes on purpose: a literal U+FB1D decomposes under normalization
LAT_RE = re.compile(r"[A-Za-z\u00C0-\u024F]")
AMBIGUOUS_BAND = 0.20


def counts(text):
    return len(HEB_RE.findall(text)), len(LAT_RE.findall(text))


def detect_direction(text, base="rtl"):
    h, l = counts(text)
    if h == 0 and l == 0:
        return base, False
    if l == 0:
        return "rtl", False
    if h == 0:
        return "ltr", False
    total = h + l
    direction = "rtl" if h >= l else "ltr"
    return direction, abs(h - l) / total < AMBIGUOUS_BAND


def _char_dir(ch):
    if HEB_RE.match(ch):
        return "rtl"
    if LAT_RE.match(ch) or ch.isdigit():
        return "ltr"
    return "neutral"


def _strong_dir(text, last=False):
    """Direction of the first (or last) strong character in text, or None."""
    for ch in (reversed(text) if last else text):
        d = _char_dir(ch)
        if d != "neutral":
            return d
    return None


def split_runs(text, base="rtl", before="", after=""):
    """Split text into (segment, 'rtl'|'ltr') runs in a paragraph whose base
    direction is `base`. A run of neutral chars takes the direction of the
    strong characters on both sides when they agree, and the paragraph's base
    direction otherwise (as in the Unicode bidi algorithm). `before` and
    `after` are the paragraph's text around `text`, so neutrals at the edge of
    an inline piece (e.g. right before a link) see their real neighbors.
    Ported from hebrew-md-to-docx."""
    if not text:
        return []
    edge_prev = _strong_dir(before, last=True) or base
    edge_next = _strong_dir(after) or base
    atoms = []
    cur, cur_cls = [], None
    for ch in text:
        cls = _char_dir(ch)
        if cur_cls is None or cls == cur_cls:
            cur.append(ch); cur_cls = cls
        else:
            atoms.append(["".join(cur), cur_cls]); cur, cur_cls = [ch], cls
    atoms.append(["".join(cur), cur_cls])

    n = len(atoms)
    for i, atom in enumerate(atoms):
        if atom[1] != "neutral":
            continue
        prev_dir = next((atoms[j][1] for j in range(i - 1, -1, -1)
                         if atoms[j][1] in ("rtl", "ltr")), edge_prev)
        next_dir = next((atoms[j][1] for j in range(i + 1, n)
                         if atoms[j][1] in ("rtl", "ltr")), edge_next)
        atom[1] = prev_dir if prev_dir == next_dir else base

    merged = []
    for seg, d in atoms:
        if merged and merged[-1][1] == d:
            merged[-1][0] += seg
        else:
            merged.append([seg, d])
    return [(s, d) for s, d in merged]


class Director:
    def __init__(self, overrides):
        self.overrides = overrides or {}
        self.idx = 0
        self.ambiguous = []

    def decide(self, text, base="rtl"):
        i = self.idx
        self.idx += 1
        direction, ambiguous = detect_direction(text, base=base)
        ovr = self.overrides.get(str(i))
        if ovr in ("rtl", "ltr"):
            return ovr, i
        if ambiguous:
            self.ambiguous.append((i, direction, text[:60]))
        return direction, i


# ---------------------------------------------------------------------------
# Slide-format parsing
# ---------------------------------------------------------------------------

SECTION_RE = re.compile(r"^(?:#\s+)?\[\s*Section\b[^\]]*\]\s*$", re.IGNORECASE)
SLIDE_HDR_RE = re.compile(r"^##\s+\[\s*Slide\b[^\]]*\]\s*$", re.IGNORECASE)
SLIDE_LABEL_RE = re.compile(r"^\s*\[\s*Slide\s+\d+[^\]]*\]\s*$", re.IGNORECASE)
SECTION_NAME_RE = re.compile(r"^(?:#\s+)?\[\s*(.*?)\s*\]\s*$")
TITLE_RE = re.compile(r"^#\s+(.+?)\s*$")
UNTITLED_RE = re.compile(r"^\(\s*(?:slide\b.*?)?untitled.*\)$", re.IGNORECASE)
SEP_NOTES_RE = re.compile(r"^===\s*$")
NOTES_LABEL_RE = re.compile(r"^\s*\*\*\s*Speaker Notes\s*:?\s*\*\*\s*$", re.IGNORECASE)
DESIGN_LABEL_RE = re.compile(r"^\s*\*\*\s*Design Instructions\s*:?\s*\*\*\s*$", re.IGNORECASE)
NONE_NOTES_RE = re.compile(r"^\s*[*_]\(\s*none\s*\)[*_]\s*$", re.IGNORECASE)
DESIGN_LABEL = "Design Instructions:"
ANCHOR_MAX = 40


def section_name(line):
    m = SECTION_NAME_RE.match(line)
    inside = m.group(1) if m else line.strip()
    return re.sub(r"^Section\s*\d*\s*:?\s*", "", inside, flags=re.IGNORECASE).strip()


CODE_SEG_RE = re.compile(
    r"^[ \t]*(`{3,}|~{3,})[^\n]*\n.*?^[ \t]*\1[^\n]*$"   # fenced block
    r"|(`+)[^`\n](?:.*?[^`])??\2(?!`)",                    # inline code span
    re.MULTILINE | re.DOTALL)


def extract_brackets(text):
    """Pull bracketed items ([...]) out of body text -> (clean, [(instr, anchor)]).
    The anchor is the text the item followed (the nearest non-empty line above
    it, or the start of its own line), so a design instruction can be labeled
    with the text it refers to. Code (fenced blocks and inline spans) is left
    untouched, so C# attributes such as [Fact] stay in the code."""
    out, instr, pos = [], [], 0
    for m in CODE_SEG_RE.finditer(text):
        clean, found = _extract_brackets_plain(text[pos:m.start()], "".join(out))
        out.append(clean); instr.extend(found)
        out.append(m.group(0)); pos = m.end()
    clean, found = _extract_brackets_plain(text[pos:], "".join(out))
    out.append(clean); instr.extend(found)
    return "".join(out), instr


_ANCHOR_PREFIX_RE = re.compile(r"^\s*(?:#+\s+|>\s*|[-*+]\s+|\d+[.)]\s+)+")
_ANCHOR_QUOTES = "\"'“”‘’״"


def anchor_text(prefix):
    """Plain text of the last non-empty line of `prefix`, shortened."""
    for line in reversed(prefix.split("\n")):
        line = line.strip()
        if not line or re.match(r"^(`{3,}|~{3,})", line):
            continue
        line = _ANCHOR_PREFIX_RE.sub("", line)
        for mark in ("**", "__", "~~", "`", "*"):
            line = line.replace(mark, "")
        line = " ".join(line.split()).strip(_ANCHOR_QUOTES + " ")
        if not line:
            continue
        if len(line) > ANCHOR_MAX:
            cut = line[:ANCHOR_MAX]
            sp = cut.rfind(" ")
            if sp > ANCHOR_MAX // 2:
                cut = cut[:sp]
            line = cut.rstrip(" ,.;:") + "…"
        return line
    return ""


# ![alt](path), ![alt](<path with spaces>), optionally with a "title"
MD_IMAGE_RE = re.compile(
    r"""(?<!\\)!\[(?P<alt>(?:[^\[\]]|\[[^\[\]]*\])*)\]
        \(\s*(?:<(?P<angle>[^<>\n]+)>|(?P<path>(?:[^\s()]|\([^\s()]*\))+))
        (?:\s+(?:"[^"]*"|'[^']*'))?\s*\)""", re.VERBOSE)


def _canonical_image(m):
    """A Markdown image as the canonical [image: path — "alt"]."""
    alt = " ".join(m.group("alt").split())
    path = m.group("angle") or m.group("path")
    return f"[image: {path}" + (f' — "{alt}"' if alt else "") + "]"


def _extract_brackets_plain(text, before=""):
    """Bracket extraction on text known to contain no code.
    A '[...]' immediately followed by '(' is a Markdown link and kept, unless a
    '!' before it makes it an image (an alias of [image: ...]). Brackets
    kept literally (so '[^]' stays recognisable). One nesting level tolerated.
    `before` is the body text preceding `text`, used for anchors."""
    out, instr = [], []
    i, n = 0, len(text)
    while i < n:
        ch = text[i]
        if ch == "!":
            m = MD_IMAGE_RE.match(text, i)
            if m:
                instr.append((_canonical_image(m), anchor_text(before + "".join(out))))
                i = m.end(); continue
        if ch == "[":
            depth, j = 1, i + 1
            while j < n and depth:
                if text[j] == "[":
                    depth += 1
                elif text[j] == "]":
                    depth -= 1
                j += 1
            if depth == 0:
                after = text[j] if j < n else ""
                if after == "(":
                    out.append(text[i:j]); i = j; continue
                instr.append((text[i:j], anchor_text(before + "".join(out))))
                i = j; continue
        out.append(ch); i += 1
    return "".join(out), instr


def parse_document(text):
    raw_blocks = re.split(r"(?m)^---\s*$", text)
    slides = []
    for raw in raw_blocks:
        sect, kept = None, []
        for ln in raw.splitlines():
            if SECTION_RE.match(ln):
                sect = section_name(ln); continue
            if SLIDE_HDR_RE.match(ln) or SLIDE_LABEL_RE.match(ln):
                continue
            kept.append(ln)
        body_part, notes_part, design_part = _split_notes(kept)
        if not body_part.strip() and not notes_part.strip() and not design_part.strip():
            continue
        title, body_md = _extract_title(body_part)
        body_md, instr = extract_brackets(body_md)
        notes_md = notes_part.strip("\n")
        if NONE_NOTES_RE.match(notes_md):
            notes_md = ""
        slides.append({"section": sect, "title": title,
                       "body_md": body_md.strip("\n"),
                       "notes_md": notes_md,
                       "design_md": design_part.strip("\n"),
                       "instructions": instr})
    return slides


def _split_notes(lines):
    """-> (body, notes, design). The Design Instructions block is the last
    block of the notes: everything after its label belongs to it."""
    for i, ln in enumerate(lines):
        if SEP_NOTES_RE.match(ln):
            notes = lines[i + 1:]
            while notes and not notes[0].strip():
                notes.pop(0)
            if notes and NOTES_LABEL_RE.match(notes[0]):
                notes.pop(0)
            design = []
            for k, nl in enumerate(notes):
                if DESIGN_LABEL_RE.match(nl):
                    design = notes[k + 1:]
                    notes = notes[:k]
                    break
            return "\n".join(lines[:i]), "\n".join(notes), "\n".join(design)
    return "\n".join(lines), "", ""


def _extract_title(body):
    title, out, found = "", [], False
    for ln in body.splitlines():
        if not found:
            m = TITLE_RE.match(ln)
            if m and not ln.lstrip().startswith("##"):
                cand = m.group(1).strip()
                title = "" if UNTITLED_RE.match(cand) else cand
                found = True
                continue
        out.append(ln)
    return title, "\n".join(out)


# ---------------------------------------------------------------------------
# Markdown helpers
# ---------------------------------------------------------------------------

_md = mistune.create_markdown(renderer=None,
                              plugins=["table", "strikethrough", "url"])


def md_tokens(text):
    return _md(text or "")


def first_inline(text):
    for tok in md_tokens(text):
        if tok.get("type") in ("paragraph", "block_text", "heading"):
            return tok.get("children") or []
    return []


def inline_text(tokens):
    out = []
    for tok in tokens or []:
        t = tok.get("type")
        if t in ("text", "codespan"):
            out.append(tok.get("raw", ""))
        elif t in ("strong", "emphasis", "link", "strikethrough"):
            out.append(inline_text(tok.get("children")))
        elif t in ("softbreak", "linebreak"):
            out.append(" ")
    return "".join(out)


# ---------------------------------------------------------------------------
# Text-frame rendering
# ---------------------------------------------------------------------------

HE_LANG = "he-IL"
EN_LANG = "en-US"
_A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
_BULLET_PRECEDES = ("a:tabLst", "a:defRPr", "a:extLst")
_BULLET_MARGIN = int(Inches(0.3))   # per indent level
_BULLET_HANG = int(Inches(0.25))    # space between marker and text


def set_para_direction(paragraph, rtl):
    pPr = paragraph._p.get_or_add_pPr()
    pPr.set("rtl", "1" if rtl else "0")
    pPr.set("algn", "r" if rtl else "l")


def set_run_lang(run, lang):
    run._r.get_or_add_rPr().set("lang", lang)


def _set_bullet(paragraph, kind):
    pPr = paragraph._p.get_or_add_pPr()
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum", "a:buFont"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    new = []
    if kind == "none":
        new.append(parse_xml(f'<a:buNone {_A}/>'))
    elif kind == "char":
        new.append(parse_xml(f'<a:buFont {_A} typeface="Arial"/>'))
        new.append(parse_xml(f'<a:buChar {_A} char="•"/>'))
    elif kind == "autonum":
        new.append(parse_xml(f'<a:buAutoNum {_A} type="arabicPeriod"/>'))
    if kind in ("char", "autonum"):
        lvl = int(pPr.get("lvl") or 0)
        pPr.set("marL", str(_BULLET_MARGIN * (lvl + 1)))
        pPr.set("indent", str(-_BULLET_HANG))
    anchor = None
    for child in pPr:
        if child.tag in (qn(t) for t in _BULLET_PRECEDES):
            anchor = child; break
    for el in new:
        if anchor is not None:
            anchor.addprevious(el)
        else:
            pPr.append(el)


def add_text(paragraph, text, bold=False, italic=False, url=None,
             base="rtl", before="", after=""):
    """One run per script segment, each tagged with a language so neutral
    punctuation joins the correct side and Hebrew is spell-checked as Hebrew.
    `base` is the paragraph's direction; `before`/`after` are the paragraph's
    text around this piece (see split_runs)."""
    for seg, d in split_runs(text, base, before, after):
        r = paragraph.add_run(); r.text = seg
        if bold:
            r.font.bold = True
        if italic:
            r.font.italic = True
        set_run_lang(r, HE_LANG if d == "rtl" else EN_LANG)
        if url:
            r.hyperlink.address = url


def _flat_text(tokens):
    """The paragraph's text in the order add_inline_runs writes it, for bidi
    context. Code spans are always LTR runs, so they count as Latin letters."""
    out = []
    for tok in tokens or []:
        t = tok.get("type")
        if t == "text":
            out.append(tok.get("raw", ""))
        elif t == "codespan":
            out.append("a" * len(tok.get("raw", "")))
        elif t in ("strong", "emphasis", "strikethrough", "link"):
            out.append(_flat_text(tok.get("children")))
        elif t in ("linebreak", "softbreak"):
            out.append("\n")
    return "".join(out)


def add_inline_runs(paragraph, tokens, code_font, bold=False, italic=False,
                    base="rtl", _ctx=None):
    if _ctx is None:
        _ctx = {"text": _flat_text(tokens), "pos": 0}
    for tok in tokens or []:
        t = tok.get("type")
        if t == "text":
            raw = tok.get("raw", "")
            pos = _ctx["pos"]
            add_text(paragraph, raw, bold, italic, base=base,
                     before=_ctx["text"][:pos],
                     after=_ctx["text"][pos + len(raw):])
            _ctx["pos"] += len(raw)
        elif t == "strong":
            add_inline_runs(paragraph, tok.get("children"), code_font, True, italic, base, _ctx)
        elif t == "emphasis":
            add_inline_runs(paragraph, tok.get("children"), code_font, bold, True, base, _ctx)
        elif t == "strikethrough":
            add_inline_runs(paragraph, tok.get("children"), code_font, bold, italic, base, _ctx)
        elif t == "codespan":
            _ctx["pos"] += len(tok.get("raw", ""))
            r = paragraph.add_run(); r.text = tok.get("raw", "")
            r.font.name = code_font
            if bold:
                r.font.bold = True
            if italic:
                r.font.italic = True
            set_run_lang(r, EN_LANG)
        elif t == "link":
            url = tok.get("attrs", {}).get("url", "")
            start = len(paragraph.runs)
            add_inline_runs(paragraph, tok.get("children"), code_font, bold, italic, base, _ctx)
            for r in paragraph.runs[start:]:
                if url:
                    r.hyperlink.address = url
        elif t in ("linebreak", "softbreak"):
            # Render single newlines as real breaks so the author's line
            # structure (especially in speaker notes) survives.
            paragraph.add_line_break()
            _ctx["pos"] += 1


class BodyWriter:
    def __init__(self, tf, director, code_font):
        self.tf = tf
        self.first = True
        self.director = director
        self.code_font = code_font

    def _para(self):
        if self.first:
            self.first = False
            return self.tf.paragraphs[0]
        return self.tf.add_paragraph()

    def write(self, tokens):
        for tok in tokens or []:
            t = tok.get("type")
            if t in ("paragraph", "block_text"):
                self._flow(tok, bullet="none")
            elif t == "heading":
                self._flow(tok, bullet="none", bold=True)
            elif t == "list":
                self._list(tok)
            elif t == "block_code":
                self._code(tok)
            elif t == "block_quote":
                self.write(tok.get("children"))

    def _flow(self, tok, bullet, level=0, bold=False):
        text = inline_text(tok.get("children"))
        direction, _ = self.director.decide(text)
        p = self._para()
        p.level = level
        set_para_direction(p, direction == "rtl")
        _set_bullet(p, bullet)
        add_inline_runs(p, tok.get("children"), self.code_font, bold=bold,
                        base=direction)
        return p

    def _list(self, tok, level=0):
        ordered = tok.get("attrs", {}).get("ordered", False)
        for item in tok.get("children", []):
            first = True
            for child in item.get("children", []):
                ct = child.get("type")
                if ct in ("block_text", "paragraph"):
                    self._flow(child,
                               bullet=("autonum" if ordered else "char") if first else "none",
                               level=level)
                    first = False
                elif ct == "list":
                    self._list(child, level=level + 1)
                else:
                    self.write([child])

    def _code(self, tok):
        for line in tok.get("raw", "").rstrip("\n").split("\n"):
            p = self._para()
            set_para_direction(p, rtl=False)
            _set_bullet(p, "none")
            r = p.add_run(); r.text = line if line else " "
            r.font.name = self.code_font
            set_run_lang(r, EN_LANG)


# ---------------------------------------------------------------------------
# Tables
# ---------------------------------------------------------------------------

def collect_tables(tokens):
    return [tok for tok in tokens or [] if tok.get("type") == "table"]


def add_table_shape(slide, tok, left, top, width, director, code_font):
    head, body_rows = None, []
    for child in tok.get("children", []):
        if child["type"] == "table_head":
            head = child["children"]
        elif child["type"] == "table_body":
            body_rows = child["children"]
    ncols = len(head) if head else (len(body_rows[0]["children"]) if body_rows else 0)
    if ncols == 0:
        return top
    nrows = (1 if head else 0) + len(body_rows)
    height = Inches(0.4) * nrows
    gf = slide.shapes.add_table(nrows, ncols, left, top, width, height)
    table = gf.table
    sample = inline_text((head or [{}])[0].get("children")) if head else ""
    if detect_direction(sample, base="rtl")[0] == "rtl":
        table._tbl.tblPr.set("rtl", "1")
    r = 0
    if head:
        for c, cellfmt in enumerate(head):
            _fill_cell(table.cell(r, c), cellfmt, director, code_font, bold=True)
        r += 1
    for row in body_rows:
        for c, cellfmt in enumerate(row["children"]):
            if c < ncols:
                _fill_cell(table.cell(r, c), cellfmt, director, code_font, bold=False)
        r += 1
    return top + height + Inches(0.2)


def _unescape_code_pipes(tokens):
    """Inside a table, a pipe in code has to be written \\| too; mistune leaves
    the backslash in (it removes it only outside code)."""
    for tok in tokens or []:
        if tok.get("type") == "codespan":
            tok["raw"] = tok.get("raw", "").replace("\\|", "|")
        else:
            _unescape_code_pipes(tok.get("children"))


def _fill_cell(cell, cellfmt, director, code_font, bold):
    _unescape_code_pipes(cellfmt.get("children"))
    text = inline_text(cellfmt.get("children"))
    direction, _ = director.decide(text)
    p = cell.text_frame.paragraphs[0]
    set_para_direction(p, direction == "rtl")
    add_inline_runs(p, cellfmt.get("children"), code_font, bold=bold,
                    base=direction)


# ---------------------------------------------------------------------------
# Images and QR codes
# ---------------------------------------------------------------------------

IMAGE_RE = re.compile(r"^\s*image:\s*(.*)$", re.IGNORECASE)


QR_RE = re.compile(r"^\s*qr:\s*(.*)$", re.IGNORECASE)
ALT_RE = re.compile(r'\s*[—–-]\s*"(.*)"\s*$')
FULL_URL_RE = re.compile(r"^[a-z][a-z0-9+.-]*:\S+$", re.IGNORECASE)
QR_NAME = "qr: "   # shape-name prefix; pptx-to-slide-md reads the URL back from it


def _parse_media(instruction, kind_re):
    """'[kind: target — "alt"]' -> (target, alt), or None if it's another kind."""
    m = kind_re.match(instruction.strip()[1:-1].strip())
    if not m:
        return None
    alt = ALT_RE.search(m.group(1))
    target = m.group(1)[:alt.start()] if alt else m.group(1)
    return target.strip(), alt.group(1) if alt else ""


def find_image(target, base_dir):
    """Path of an existing local file, or None. %20 etc. are decoded if needed."""
    for name in (target, unquote(target)):
        path = os.path.join(base_dir, name)   # an absolute name wins
        if name and os.path.isfile(path):
            return path
    return None


def make_qr(url):
    """PNG of a QR code that points directly at url, quiet zone included."""
    import segno
    buf = io.BytesIO()
    segno.make(url, error="m", micro=False).save(buf, kind="png", scale=20, border=4)
    buf.seek(0)
    return buf


def design_line(instruction, anchor):
    """A body bracket as a Design Instructions line: '"anchor": text'."""
    inner = instruction.strip()[1:-1].strip()
    if inner == "^":
        inner = "click step here: reveal what follows on click"
    return f'"{anchor}": {inner}' if anchor else inner


def is_hidden_marker(instruction):
    return instruction.strip()[1:-1].strip().lower() == "hidden slide"


def add_image(slide, source, alt, name, left, top, max_w, max_h):
    """Place a picture (a path or a file-like object), centered and scaled to fit."""
    from PIL import Image
    try:
        with Image.open(source) as im:
            iw, ih = im.size
    except Exception:
        iw, ih = 4, 3
    scale = min(max_w / iw, max_h / ih)
    w, h = int(iw * scale), int(ih * scale)
    cx = left + (max_w - w) // 2
    pic = slide.shapes.add_picture(source, cx, top, width=w, height=h)
    if name:
        pic.name = name
    # python-pptx fills in the file name, which is not alt text
    pic._element.nvPicPr.cNvPr.set("descr", alt)
    return top + h + Inches(0.2)


# ---------------------------------------------------------------------------
# Speaker notes
# ---------------------------------------------------------------------------

def write_notes(slide, notes_md, design_md, design_lines, director, code_font):
    """Speaker notes, then (if any) the Design Instructions block: a blank
    paragraph, the bold label, a blank paragraph, the author's own design
    instructions, then the instructions moved from the slide body."""
    if not notes_md and not design_md and not design_lines:
        return
    tf = slide.notes_slide.notes_text_frame
    writer = BodyWriter(tf, director, code_font)
    writer.write(md_tokens(notes_md))
    if not design_md and not design_lines:
        return

    def plain_para():
        p = writer._para()
        set_para_direction(p, rtl=False)
        _set_bullet(p, "none")
        return p

    if not writer.first:
        plain_para()
    r = plain_para().add_run(); r.text = DESIGN_LABEL; r.font.bold = True
    set_run_lang(r, EN_LANG)
    plain_para()
    # One instruction per line: a line that doesn't continue a list starts its
    # own paragraph (instead of a line break inside the previous one).
    design_md = re.sub(r"(?<=\S)\n(?=[ \t]*(?![-*+][ \t]|\d+[.)][ \t])\S)",
                       "\n\n", design_md)
    writer.write(md_tokens(design_md))
    for line in design_lines:
        p = writer._para()
        direction, _ = director.decide(line)
        set_para_direction(p, direction == "rtl")
        _set_bullet(p, "none")
        add_text(p, line, base=direction)


# ---------------------------------------------------------------------------
# Native sections
# ---------------------------------------------------------------------------

SECTION_EXT_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


def add_sections(prs, slide_sections):
    if not any(slide_sections):
        return
    sld_lst = prs.slides._sldIdLst
    sld_ids = [child.get("id") for child in sld_lst]
    groups, cur_name = [], None
    for sid, sect in zip(sld_ids, slide_sections):
        if sect is not None and (not groups or sect != cur_name):
            cur_name = sect
            groups.append([sect, [sid]])
        elif not groups:
            groups.append(["Default Section", [sid]])
        else:
            groups[-1][1].append(sid)

    parts = [f'<p:extLst xmlns:p="{P_NS}">',
             f'<p:ext uri="{SECTION_EXT_URI}">',
             f'<p14:sectionLst xmlns:p14="{P14_NS}">']
    for name, ids in groups:
        gid = "{" + str(uuid.uuid4()).upper() + "}"
        parts.append(f'<p14:section name="{escape(name, {chr(34): "&quot;"})}" id="{gid}">')
        parts.append("<p14:sldIdLst>")
        for sid in ids:
            parts.append(f'<p14:sldId id="{sid}"/>')
        parts.append("</p14:sldIdLst></p14:section>")
    parts.append("</p14:sectionLst></p:ext></p:extLst>")

    pres_el = sld_lst.getparent()
    existing = pres_el.find(qn("p:extLst"))
    new_ext = parse_xml("".join(parts))
    if existing is not None:
        for ext in new_ext.findall(qn("p:ext")):
            existing.append(ext)
    else:
        pres_el.append(new_ext)


# ---------------------------------------------------------------------------
# Build
# ---------------------------------------------------------------------------

def build(slides, out_path, template, overrides, code_font, base_dir):
    prs = Presentation(template) if template else Presentation()
    widescreen = template is None
    if widescreen:
        prs.slide_width = WIDE_W
        prs.slide_height = WIDE_H
    director = Director(overrides)
    layout = prs.slide_layouts[1]
    slide_sections, no_title, warnings = [], [], []
    content_w = prs.slide_width - Inches(1.0)   # 0.5" margins each side

    for n, sl in enumerate(slides, start=1):
        slide = prs.slides.add_slide(layout)
        slide_sections.append(sl["section"])

        title_ph = slide.shapes.title
        if title_ph is not None:
            p = title_ph.text_frame.paragraphs[0]
            if sl["title"]:
                direction, _ = director.decide(sl["title"])
                set_para_direction(p, direction == "rtl")
                add_inline_runs(p, first_inline(sl["title"]), code_font,
                                base=direction)
                if not p.runs:
                    add_text(p, sl["title"], base=direction)
            else:
                no_title.append(n)

        images, design_lines = [], []
        for ins, anchor in sl["instructions"]:
            if is_hidden_marker(ins):
                continue
            media = _parse_media(ins, IMAGE_RE)
            if media:
                path = find_image(media[0], base_dir)
                if path:
                    images.append((path, media[1], None))
                    continue
                warnings.append(f"slide {n}: image not found, left as a design "
                                f"instruction: {media[0]}")
            media = _parse_media(ins, QR_RE)
            if media:
                if FULL_URL_RE.match(media[0]):
                    images.append((make_qr(media[0]), media[1], QR_NAME + media[0]))
                    continue
                warnings.append(f"slide {n}: no QR code made, not a full URL "
                                f"(https://…): {media[0]}")
            if ins.strip()[1:-1].strip() == "^":
                warnings.append(f"slide {n}: [^] in the slide body is not part of "
                                "format 2; describe click steps in the Design "
                                "Instructions block instead")
            design_lines.append(design_line(ins, anchor))

        body_ph = _body_placeholder(slide)

        # The default layout's placeholders are sized for 4:3; widen them to the
        # widescreen content area, preserving their inherited vertical position
        # (setting only width/left would reset top/height to 0).
        if widescreen:
            for ph in (title_ph, body_ph):
                if ph is None:
                    continue
                top, height = ph.top, ph.height   # capture inherited position
                ph.left = Inches(0.5)
                ph.top = top
                ph.width = content_w
                ph.height = height

        tokens = md_tokens(sl["body_md"])
        tables = collect_tables(tokens)
        flow = [t for t in tokens if t.get("type") != "table"]
        n_par = 0
        if body_ph is not None and flow:
            BodyWriter(body_ph.text_frame, director, code_font).write(flow)
            n_par = len(body_ph.text_frame.paragraphs)

        if body_ph is not None:
            left, width = body_ph.left, body_ph.width
            cursor = body_ph.top
            if flow:
                est = Inches(0.45) * n_par + Inches(0.2)
                cursor = body_ph.top + min(est, int(body_ph.height * 0.6))
        else:
            left, width, cursor = Inches(0.5), content_w, Inches(1.8)

        for tok in tables:
            cursor = add_table_shape(slide, tok, left, cursor, width, director, code_font)
        for source, alt, name in images:
            avail_h = max(Inches(1.5), (body_ph.top + body_ph.height - cursor)
                          if body_ph is not None else Inches(4))
            cursor = add_image(slide, source, alt, name, left, cursor, width, avail_h)

        write_notes(slide, sl["notes_md"], sl["design_md"], design_lines,
                    director, code_font)

    add_sections(prs, slide_sections)
    prs.save(out_path)
    return director, no_title, warnings


def _body_placeholder(slide):
    title = slide.shapes.title
    title_el = title._element if title is not None else None
    for ph in slide.placeholders:
        if title_el is not None and ph._element is title_el:
            continue
        return ph
    return None


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="slide-md -> PPTX (RTL-aware)")
    ap.add_argument("input")
    ap.add_argument("-o", "--output")
    ap.add_argument("--template", help="base .pptx to inherit theme/layouts from")
    ap.add_argument("--overrides", help="JSON map of paragraph index -> rtl/ltr")
    ap.add_argument("--code-font", default="Consolas")
    args = ap.parse_args()

    out = args.output or re.sub(r"\.md$", "", args.input) + ".pptx"
    overrides = {}
    if args.overrides:
        with open(args.overrides, encoding="utf-8") as f:
            overrides = json.load(f)

    with open(args.input, encoding="utf-8") as f:
        text = f.read()
    slides = parse_document(text)
    if not slides:
        sys.exit("No slides found. Check the input format (--- between slides).")

    base_dir = os.path.dirname(os.path.abspath(args.input))
    director, no_title, warnings = build(slides, out, args.template, overrides,
                               args.code_font, base_dir)
    print(f"Wrote {out}  ({len(slides)} slides)")
    for w in warnings:
        print(f"Warning: {w}", file=sys.stderr)
    if no_title:
        print(f"\nNote: {len(no_title)} slide(s) had no title line: {no_title}",
              file=sys.stderr)
    if director.ambiguous:
        print(f"\n{len(director.ambiguous)} ambiguous paragraph(s) "
              f"(near-even Hebrew/Latin). Pin with --overrides (index -> rtl/ltr):",
              file=sys.stderr)
        for idx, d, snippet in director.ambiguous:
            print(f"  [{idx}] used={d}: {snippet!r}", file=sys.stderr)


if __name__ == "__main__":
    main()
