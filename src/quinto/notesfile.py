"""Speaker notes in Markdown, rendered in the same way in the .pptx and in HTML.

The notes of a slide are Markdown (CommonMark): paragraphs separated by blank lines, *italics*,
**bold**, `code`, [links](https://...), lists, headings, code blocks and tables (as in GitHub
Markdown, with a header row), and, as in Pandoc, superscripts and subscripts without spaces:
W^Q^, d~k~. Raw HTML is shown as text.
In a deck they are the ::: notes block of each slide (see qmdfile.py).

paragraphs() turns the Markdown of one slide into the paragraphs of the notes, so that the .pptx
(style.notes), the live preview (preview.py) and reveal.js (to_html, via build.py) render the
notes in the same way.
"""
import functools
import html
import re

from markdown_it import MarkdownIt

MD = MarkdownIt("commonmark", {"html": False}).enable("table")
COLUMN_GAP = 14  # pt between the columns of a table
SUPSUB = re.compile(r"\^([^\s^]+)\^|~([^\s~]+)~")  # Pandoc: ^superscript^, ~subscript~, without spaces


def paragraphs(text, style=None):
    """The paragraphs of a section in Markdown. Each is a dict:
    level: list nesting depth (0 outside lists); mark: "•" or "3." on the first paragraph of a list
    item, else None; runs: list of (text, fmt), fmt a dict with any of italic, bold, code, sup, sub
    (True) and link (the address); a run with text "\\n" is a line break.

    A row of a table is a paragraph of its own, with its cells separated by runs "\\t", and two
    more keys: cells, the runs of each cell, and tabs, where each column after the first starts,
    in pt from the start of the row. The cells of the header row are in italics, as in the tables
    of the slides. The columns are measured in the serif font of `style` (a style module, see
    styles/) at its notes size; without one, they are estimated from the number of characters."""
    out, lists, mark, quote = [], [], None, 0
    fmt = {}
    table = None  # the rows of the table being read: lists of cells, each a list of runs
    tokens = MD.parse(text)
    for i, t in enumerate(tokens):
        if t.type == "table_open":
            table = []
        elif t.type == "tr_open":
            table.append([])
        elif t.type in ("th_open", "td_open"):
            fmt = {"italic": True} if t.type == "th_open" else {}
        elif t.type == "inline" and table is not None:
            table[-1].append(_runs(t.children, fmt))
            fmt = {}
        elif t.type == "table_close":
            out += _table(table, len(lists) + quote, style)
            table = None
        elif t.type in ("bullet_list_open", "ordered_list_open"):
            start = int(t.attrGet("start") or 1) if t.type == "ordered_list_open" else None
            lists.append(start)
        elif t.type in ("bullet_list_close", "ordered_list_close"):
            lists.pop()
        elif t.type == "list_item_open":
            if lists[-1] is None:
                mark = "•"
            else:
                mark = f"{lists[-1]}."
                lists[-1] += 1
        elif t.type == "blockquote_open":
            quote += 1
        elif t.type == "blockquote_close":
            quote -= 1
        elif t.type == "heading_open":
            fmt = {"bold": True}
        elif t.type == "heading_close":
            fmt = {}
        elif t.type in ("fence", "code_block"):
            runs = []
            for k, line in enumerate(t.content.rstrip("\n").split("\n")):
                runs += ([("\n", {})] if k else []) + [(line, {"code": True})]
            out.append({"level": len(lists) + quote, "mark": mark, "runs": runs})
            mark = None
        elif t.type == "inline":
            out.append({"level": len(lists) + quote, "mark": mark, "runs": _runs(t.children, fmt)})
            mark = None
    return out


def _table(rows, level, style):
    """The paragraphs of the rows of a table, its columns aligned by tab stops."""
    width = _measure(style)
    ncols = max(len(r) for r in rows)
    cols = [max((width(r[c]) for r in rows if c < len(r)), default=0) for c in range(ncols)]
    tabs, x = [], 0
    for w in cols[:-1]:
        x += w + COLUMN_GAP
        tabs.append(round(x, 1))
    out = []
    for r in rows:
        runs = []
        for c, cell in enumerate(r):
            runs += ([("\t", {})] if c else []) + cell
        out.append({"level": level, "mark": None, "runs": runs, "cells": r, "tabs": tabs})
    return out


def _measure(style):
    """A function giving the width of runs in pt, in the serif of a style at its notes size."""
    if style is None:
        return lambda runs: sum(0.5 * 16 * len(t) for t, _ in runs)
    return functools.partial(_width, style.SERIF_DIR, tuple(sorted(style.SERIF_FILES.items())),
                             style.NOTES_SIZE)


def _width(serif_dir, files, size, runs):
    return sum(_font(serif_dir, files, size, bool(f.get("bold")), bool(f.get("italic"))).getlength(t)
               * (0.7 if f.get("sup") or f.get("sub") else 1) / 10 for t, f in runs)


@functools.lru_cache(maxsize=None)
def _font(serif_dir, files, size, bold, italic):
    from PIL import ImageFont
    return ImageFont.truetype(serif_dir + dict(files)[(bold, italic)], size * 10)


def _runs(children, base):
    runs, f = [], dict(base)
    for c in children:
        if c.type == "text":
            runs += _supsub(c.content, f)
        elif c.type == "softbreak":
            runs.append((" ", dict(f)))
        elif c.type == "hardbreak":
            runs.append(("\n", {}))
        elif c.type == "code_inline":
            runs.append((c.content, dict(f, code=True)))
        elif c.type == "em_open":
            f["italic"] = True
        elif c.type == "em_close":
            f.pop("italic", None)
        elif c.type == "strong_open":
            f["bold"] = True
        elif c.type == "strong_close":
            f.pop("bold", None)
        elif c.type == "link_open":
            f["link"] = c.attrGet("href")
        elif c.type == "link_close":
            f.pop("link", None)
        elif c.type == "image":
            runs.append((c.content, dict(f)))
    # merge neighbouring runs with the same format
    merged = []
    for text, fm in runs:
        if merged and merged[-1][1] == fm and text != "\n" and merged[-1][0] != "\n":
            merged[-1] = (merged[-1][0] + text, fm)
        else:
            merged.append((text, fm))
    return merged


def _supsub(text, f):
    """Runs of a text, with ^superscripts^ and ~subscripts~ as runs of their own."""
    runs, pos = [], 0
    for m in SUPSUB.finditer(text):
        if m.start() > pos:
            runs.append((text[pos:m.start()], dict(f)))
        runs.append((m.group(1), dict(f, sup=True)) if m.group(1) else (m.group(2), dict(f, sub=True)))
        pos = m.end()
    if pos < len(text):
        runs.append((text[pos:], dict(f)))
    return runs


def to_html(text, style=None):
    """The paragraphs of a section as [{level, mark, html}], html being the inline content. The
    cells of a row of a table are boxes as wide as its columns, and a row does not wrap: a table
    too wide for the notes sticks out of them (the preview counts that as overflow)."""
    out = []
    for p in paragraphs(text, style):
        if "cells" in p:
            starts = [0] + p["tabs"]
            h = ""
            for c, cell in enumerate(p["cells"]):
                w = f"width:{starts[c + 1] - starts[c]}pt;" if c + 1 < len(starts) else ""
                h += (f'<span style="display:inline-block;{w}white-space:nowrap;text-indent:0">'
                      f'{_inline_html(cell)}</span>')
            out.append({"level": p["level"], "mark": None,
                        "html": f'<span style="white-space:nowrap">{h}</span>'})
            continue
        out.append({"level": p["level"], "mark": p["mark"], "html": _inline_html(p["runs"])})
    return out


def _inline_html(runs):
    h = ""
    for t, f in runs:
        if t == "\n":
            h += "<br>"
            continue
        s = html.escape(t, quote=False)
        if f.get("code"):
            s = f'<span class="code">{s}</span>'
        if f.get("sup"):
            s = f"<sup>{s}</sup>"
        if f.get("sub"):
            s = f"<sub>{s}</sub>"
        if f.get("italic"):
            s = f"<i>{s}</i>"
        if f.get("bold"):
            s = f"<b>{s}</b>"
        if f.get("link"):
            s = f'<a href="{html.escape(f["link"])}" target="_blank">{s}</a>'
        h += s
    return h
