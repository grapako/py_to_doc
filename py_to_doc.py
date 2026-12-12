#!/usr/bin/env python3
"""py_to_doc - turn Python code into an editable, syntax-highlighted Word table.

The output is a .docx containing ONE table with ONE row and TWO cells:

    | line numbers | code |

Every code line is a paragraph of the right-hand cell, colored token by token,
so it stays real text (editable, copyable) instead of a screenshot. Copy the
table into Word or Google Docs (or open the .docx from Drive).

Two built-in themes:
    "dark"   Spyder's "Spyder Dark" scheme (values taken from spyder.ini).
    "light"  Light palette for printed material.

Usage from Python / Spyder console:

    from py_to_doc import py_to_doc
    py_to_doc("Clase14-Actividad2-JIP.py", mode="dark")      # -> Clase14-Actividad2-JIP_dark.docx
    py_to_doc("Clase14-Actividad2-JIP.py", mode="light", output="ej2.docx")
    py_to_doc("x = 1\\nprint(x)", mode="dark")                # code given as a string

Usage from a terminal:

    python py_to_doc.py Clase14-Actividad2-JIP.py --mode dark

Only the standard library is needed. Tokens are classified with `tokenize`.
"""
from __future__ import annotations

import io
import keyword
import math
import os
import sys
import tokenize
import warnings
import zipfile
from xml.sax.saxutils import escape

__all__ = ["py_to_doc", "THEMES"]

# --------------------------------------------------------------------------
# Themes. Each style is (hex color, bold, italic). A class missing from a
# theme falls back to "normal".
#
# Classes: normal, keyword, builtin, bool_none (True/False/None), definition
# (name after def/class), instance (self/cls), magic (__dunder__), string,
# number, comment.
# --------------------------------------------------------------------------
THEMES = {
    # Spyder "spyder/dark": background, sideareas (gutter) and token colors as
    # stored in spyder.ini. The gutter number color (808080) was measured on a
    # screenshot, since spyder.ini does not store it.
    "dark": {
        "background": "19232D",
        "gutter_background": "222B35",
        "gutter_text": "808080",
        "border": None,
        "styles": {
            "normal": ("DFE1E2", False, False),
            "keyword": ("C670E0", False, False),
            "magic": ("C670E0", False, False),
            "builtin": ("FAB16C", False, False),
            # Assumption: Spyder paints True/False/None like builtins.
            "bool_none": ("FAB16C", False, False),
            "definition": ("57D6E4", True, False),
            "comment": ("999999", False, False),
            "string": ("B0E686", False, True),
            "number": ("FAED5C", False, False),
            "instance": ("EE6772", False, True),
        },
    },
    # Token colors follow the course convention (AGENTS.md). Backgrounds are
    # the ones of Spyder's light scheme (FAFAFA / EFEFEF).
    "light": {
        "background": "FAFAFA",
        "gutter_background": "EFEFEF",
        "gutter_text": "808080",
        "border": "BFBFBF",
        "styles": {
            "normal": ("000000", False, False),
            "keyword": ("1155CC", False, False),
            "builtin": ("9900FF", False, False),
            "bool_none": ("3D85C6", False, False),
            "string": ("38761D", False, False),
            "number": ("990000", False, False),
            "comment": ("666666", False, False),
        },
    },
}

_MODE_ALIASES = {"claro": "light", "oscuro": "dark"}

# Advance width of one character, in em, for common monospace fonts. Only used
# to size the number column and to warn about lines that would wrap.
_ADVANCE_EM = {
    "consolas": 0.5498,
    "courier new": 0.6001,
    "liberation mono": 0.6001,
    "dejavu sans mono": 0.602,
    "menlo": 0.602,
    "lucida console": 0.602,
    "cascadia mono": 0.586,
    "cascadia code": 0.586,
    "source code pro": 0.6,
    "roboto mono": 0.6,
    "fira code": 0.6,
    "jetbrains mono": 0.6,
}

# Fixed list (not dir(builtins)) so the result does not depend on the
# interpreter that runs the script (IPython adds names such as `display`).
_BUILTINS = frozenset("""
abs aiter all anext any ascii bin bool breakpoint bytearray bytes callable chr
classmethod compile complex delattr dict dir divmod enumerate eval exec exit
filter float format frozenset getattr globals hasattr hash help hex id input
int isinstance issubclass iter len list locals map max memoryview min next
object oct open ord pow print property quit range repr reversed round set
setattr slice sorted staticmethod str sum super tuple type vars zip
Ellipsis NotImplemented
ArithmeticError AssertionError AttributeError BaseException BaseExceptionGroup
BlockingIOError BrokenPipeError BufferError BytesWarning ChildProcessError
ConnectionAbortedError ConnectionError ConnectionRefusedError
ConnectionResetError DeprecationWarning EOFError EncodingWarning
EnvironmentError Exception ExceptionGroup FileExistsError FileNotFoundError
FloatingPointError FutureWarning GeneratorExit IOError ImportError
ImportWarning IndentationError IndexError InterruptedError IsADirectoryError
KeyError KeyboardInterrupt LookupError MemoryError ModuleNotFoundError
NameError NotADirectoryError NotImplementedError OSError OverflowError
PendingDeprecationWarning PermissionError ProcessLookupError
PythonFinalizationError RecursionError ReferenceError ResourceWarning
RuntimeError RuntimeWarning StopAsyncIteration StopIteration SyntaxError
SyntaxWarning SystemError SystemExit TabError TimeoutError TypeError
UnboundLocalError UnicodeDecodeError UnicodeEncodeError UnicodeError
UnicodeTranslateError UnicodeWarning UserWarning ValueError Warning
WindowsError ZeroDivisionError
""".split())

# tokenize only defines these from Python 3.12 on.
_FSTRING_START = getattr(tokenize, "FSTRING_START", None)
_FSTRING_END = getattr(tokenize, "FSTRING_END", None)
_SKIP_TOKENS = {
    tokenize.NEWLINE, tokenize.NL, tokenize.INDENT, tokenize.DEDENT,
    tokenize.ENDMARKER,
}


# --------------------------------------------------------------------------
# Highlighting: fills one style class per character of the source.
# --------------------------------------------------------------------------
def _line_starts(text):
    starts = [0]
    for i, ch in enumerate(text):
        if ch == "\n":
            starts.append(i + 1)
    return starts


def _is_fstring(token_text):
    prefix = ""
    for ch in token_text:
        if ch in "'\"":
            break
        prefix += ch
    return "f" in prefix.lower()


def _classify_name(name, prev):
    if prev == ".":
        return "normal"  # attribute access: never keyword/builtin
    if name in ("True", "False", "None"):
        return "bool_none"
    if keyword.iskeyword(name):
        return "keyword"
    if prev in ("def", "class"):
        return "definition"
    if name in ("self", "cls"):
        return "instance"
    if len(name) > 4 and name.startswith("__") and name.endswith("__"):
        return "magic"
    if name in _BUILTINS:
        return "builtin"
    return "normal"


def _highlight(text, styles, base=0, fallback=True):
    """Classify `text`, writing into styles[base : base + len(text)].

    Returns True when tokenization finished without errors. On error, the tokens
    read so far keep their colors and (if `fallback`) the remaining lines are
    tokenized one by one, so broken code never aborts the conversion.
    """
    starts = _line_starts(text)
    nlines = len(starts)

    def at(rc):
        row = min(max(rc[0], 1), nlines)
        return min(starts[row - 1] + rc[1], len(text))

    def paint(a, b, cls):
        for i in range(base + a, base + b):
            styles[i] = cls

    prev = ""
    fdepth = 0
    fstart = 0
    last_row = 0
    clean = True
    try:
        for tok in tokenize.generate_tokens(io.StringIO(text).readline):
            ttype, tstr = tok.type, tok.string
            if ttype != tokenize.ENDMARKER:
                last_row = max(last_row, tok.end[0])
            # Python >= 3.12 splits f-strings into several tokens; the whole
            # span is handled by _paint_fstring so every version behaves alike.
            if ttype == _FSTRING_START:
                if fdepth == 0:
                    fstart = at(tok.start)
                fdepth += 1
                continue
            if ttype == _FSTRING_END:
                fdepth -= 1
                if fdepth == 0:
                    _paint_fstring(text, fstart, at(tok.end), styles, base)
                    prev = "str"
                continue
            if fdepth:
                continue
            if ttype in _SKIP_TOKENS:
                continue
            a, b = at(tok.start), at(tok.end)
            if ttype == tokenize.COMMENT:
                paint(a, b, "comment")
            elif ttype == tokenize.NUMBER:
                paint(a, b, "number")
                prev = tstr
            elif ttype == tokenize.STRING:
                if _is_fstring(tstr):
                    _paint_fstring(text, a, b, styles, base)
                else:
                    paint(a, b, "string")
                prev = "str"
            else:
                if ttype == tokenize.NAME:
                    cls = _classify_name(tstr, prev)
                    if cls != "normal":
                        paint(a, b, cls)
                if tstr.strip():
                    prev = tstr
    except (tokenize.TokenError, SyntaxError):
        clean = False

    if not clean and fallback:
        for row in range(last_row + 1, nlines + 1):
            a = starts[row - 1]
            b = starts[row] - 1 if row < nlines else len(text)
            _highlight(text[a:b], styles, base + a, fallback=False)
    return clean


def _scan_field(raw, start, limit):
    """Find the end of the expression and of the replacement field.

    `start` is the index just after '{'. Returns (expr_end, field_end) where
    expr_end is the index of the ':' / '!' that starts the format spec or
    conversion (or of the closing '}'), and field_end the index of the '}'.
    """
    k = start
    depth = 0
    quote = None
    expr_end = None
    while k < limit:
        ch = raw[k]
        if quote:
            if raw.startswith(quote, k):
                k += len(quote)
                quote = None
            else:
                k += 1
            continue
        if ch in "'\"":
            quote = ch * 3 if raw.startswith(ch * 3, k) else ch
            k += len(quote)
            continue
        if ch in "([{":
            depth += 1
        elif ch in ")]":
            depth -= 1
        elif ch == "}":
            if depth == 0:
                return (k if expr_end is None else expr_end), k
            depth -= 1
        elif depth == 0 and expr_end is None:
            if ch == ":" or (ch == "!" and raw[k + 1:k + 2] != "="):
                expr_end = k
        k += 1
    return (limit if expr_end is None else expr_end), limit


def _paint_fstring(text, a, b, styles, base):
    """Paint an f-string: literal parts as strings, {expr} parts as code."""
    raw = text[a:b]
    i = 0
    while i < len(raw) and raw[i] not in "'\"":
        i += 1
    prefix = raw[:i].lower()
    quote = raw[i:i + 3] if raw[i:i + 3] in ('"""', "'''") else raw[i:i + 1]
    body_start = i + len(quote)
    body_end = max(body_start, len(raw) - len(quote))

    for k in range(a, b):
        styles[base + k] = "string"

    j = body_start
    while j < body_end:
        ch = raw[j]
        if ch == "{":
            if raw[j + 1:j + 2] == "{":  # escaped brace
                j += 2
                continue
            expr_end, field_end = _scan_field(raw, j + 1, body_end)
            # The braces and the expression are not string text.
            stop = expr_end + 1 if raw[expr_end:expr_end + 1] in (":", "!") else expr_end
            for k in range(j, stop):
                styles[base + a + k] = "normal"
            if raw[field_end:field_end + 1] == "}":
                styles[base + a + field_end] = "normal"
            # Classify the expression as code; the "(" stands for the "{" so
            # offsets line up and multi-line expressions tokenize cleanly.
            _highlight("(" + raw[j + 1:expr_end] + ")", styles,
                       base + a + j, fallback=False)
            j = field_end + 1
        elif ch == "\\" and "r" not in prefix and raw[j + 1:j + 3] == "N{":
            close = raw.find("}", j)  # \N{NAME} is a named escape, not a field
            j = (close if close != -1 else body_end) + 1
        elif ch == "}" and raw[j + 1:j + 2] == "}":
            j += 2
        else:
            j += 1


# --------------------------------------------------------------------------
# Word (.docx) writing, standard library only.
# --------------------------------------------------------------------------
_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _clean_text(s):
    return "".join(c for c in s if c >= " " and c != "\x7f")


def _rpr(font, size_hp, style=None):
    color, bold, italic = style if style else (None, False, False)
    xml = ('<w:rFonts w:ascii="{f}" w:hAnsi="{f}" w:eastAsia="{f}" w:cs="{f}"/>'
           .format(f=escape(font, {'"': "&quot;"})))
    if bold:
        xml += "<w:b/><w:bCs/>"
    if italic:
        xml += "<w:i/><w:iCs/>"
    if style:
        xml += "<w:noProof/>"
    if color:
        xml += '<w:color w:val="{}"/>'.format(color)
    xml += '<w:sz w:val="{0}"/><w:szCs w:val="{0}"/>'.format(size_hp)
    return "<w:rPr>{}</w:rPr>".format(xml)


def _paragraph(runs_xml, font, size_hp, align=None):
    ppr = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
    if align:
        ppr += '<w:jc w:val="{}"/>'.format(align)
    ppr += _rpr(font, size_hp)  # paragraph mark: keeps blank lines the same height
    return "<w:p><w:pPr>{}</w:pPr>{}</w:p>".format(ppr, runs_xml)


def _run(text, font, size_hp, style):
    return '<w:r>{}<w:t xml:space="preserve">{}</w:t></w:r>'.format(
        _rpr(font, size_hp, style), escape(_clean_text(text)))


def _code_line_runs(line, line_styles, theme_styles, font, size_hp):
    runs = []
    buf = []
    current = None
    for ch, cls in zip(line, line_styles):
        if cls != current:
            if buf:
                runs.append(_run("".join(buf), font, size_hp,
                                 theme_styles.get(current, theme_styles["normal"])))
            buf, current = [], cls
        buf.append(ch)
    if buf:
        runs.append(_run("".join(buf), font, size_hp,
                         theme_styles.get(current, theme_styles["normal"])))
    return "".join(runs)


def _border_xml(color):
    sides = ("top", "left", "bottom", "right")
    if color is None:
        return "".join('<w:{} w:val="nil"/>'.format(s) for s in sides)
    return "".join('<w:{} w:val="single" w:sz="4" w:space="0" w:color="{}"/>'
                   .format(s, color) for s in sides)


def _build_document_xml(lines, line_styles, number_labels, theme, font,
                        size_pt, total_w, gutter_w):
    size_hp = int(round(size_pt * 2))
    tstyles = theme["styles"]
    code_w = total_w - gutter_w
    page_w = 11906  # A4
    margin = max(567, (page_w - total_w) // 2)

    num_paras = "".join(
        _paragraph(_run(label, font, size_hp, (theme["gutter_text"], False, False)),
                   font, size_hp, align="right")
        for label in number_labels)
    code_paras = "".join(
        _paragraph(_code_line_runs(line, st, tstyles, font, size_hp), font, size_hp)
        for line, st in zip(lines, line_styles))

    cell = ('<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/>'
            '<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>{mar}</w:tcPr>{paras}</w:tc>')
    gutter_cell = cell.format(
        w=gutter_w, fill=theme["gutter_background"], paras=num_paras,
        mar='<w:tcMar><w:left w:w="120" w:type="dxa"/><w:right w:w="140" w:type="dxa"/></w:tcMar>')
    code_cell = cell.format(
        w=code_w, fill=theme["background"], paras=code_paras,
        mar='<w:tcMar><w:left w:w="160" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tcMar>')

    table = (
        "<w:tbl><w:tblPr>"
        '<w:tblW w:w="{total}" w:type="dxa"/>'
        "<w:tblBorders>{borders}</w:tblBorders>"
        '<w:tblLayout w:type="fixed"/>'
        '<w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="120" w:type="dxa"/>'
        '<w:bottom w:w="80" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>'
        "</w:tblPr>"
        '<w:tblGrid><w:gridCol w:w="{g}"/><w:gridCol w:w="{c}"/></w:tblGrid>'
        "<w:tr>{gc}{cc}</w:tr></w:tbl>"
    ).format(total=total_w, borders=_border_xml(theme["border"]),
             g=gutter_w, c=code_w, gc=gutter_cell, cc=code_cell)

    tail = ('<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>'
            '<w:rPr><w:sz w:val="4"/></w:rPr></w:pPr></w:p>')
    sect = ('<w:sectPr><w:pgSz w:w="{pw}" w:h="16838"/>'
            '<w:pgMar w:top="1134" w:right="{m}" w:bottom="1134" w:left="{m}" '
            'w:header="709" w:footer="709" w:gutter="0"/></w:sectPr>').format(pw=page_w, m=margin)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<w:document xmlns:w="{ns}"><w:body>{t}{tail}{s}</w:body></w:document>'
            .format(ns=_W_NS, t=table, tail=tail, s=sect))


def _styles_xml(font, size_pt):
    size_hp = int(round(size_pt * 2))
    f = escape(font, {'"': "&quot;"})
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="{ns}"><w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="{f}" w:hAnsi="{f}" w:eastAsia="{f}" w:cs="{f}"/>'
        '<w:sz w:val="{s}"/><w:szCs w:val="{s}"/></w:rPr></w:rPrDefault>'
        '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>'
        "</w:pPr></w:pPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/><w:qFormat/></w:style>'
        '<w:style w:type="table" w:default="1" w:styleId="TableNormal">'
        '<w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/>'
        '<w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar>'
        '<w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>'
        '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/>'
        "</w:tblCellMar></w:tblPr></w:style></w:styles>"
    ).format(ns=_W_NS, f=f, s=size_hp)


_CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
    "</Types>"
)
_ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    "</Relationships>"
)
_DOC_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    "</Relationships>"
)


# --------------------------------------------------------------------------
# Public API
# --------------------------------------------------------------------------
def _read_source(source):
    """Return (code, default_output_stem)."""
    is_path = isinstance(source, os.PathLike) or (
        isinstance(source, str) and "\n" not in source and os.path.isfile(source))
    if is_path:
        path = os.fspath(source)
        with open(path, "rb") as fh:
            data = fh.read()
        try:
            encoding, _ = tokenize.detect_encoding(io.BytesIO(data).readline)
            code = data.decode(encoding)
        except (SyntaxError, UnicodeDecodeError, LookupError):
            code = data.decode("cp1252", errors="replace")
        return code, os.path.splitext(path)[0]
    if isinstance(source, str):
        if "\n" not in source and source.strip().lower().endswith(".py"):
            raise FileNotFoundError("No such file: {!r}".format(source))
        return source, "code"
    raise TypeError("source must be a path or a string with Python code")


def py_to_doc(source, mode="dark", output=None, *, font="Consolas",
                font_size=10, width_cm=17.0, start_line=1, tab_size=4,
                theme=None):
    """Convert Python code into a Word table (line numbers | colored code).

    Parameters
    ----------
    source : str or path-like
        Path to a .py file, or a string with the code itself.
    mode : {"light", "dark"}
        Built-in theme ("claro" / "oscuro" are accepted as aliases).
    output : str, optional
        Output .docx path. Default: next to the source, named
        ``<name>_<mode>.docx`` (``code_<mode>.docx`` for a code string).
    font, font_size : str, float
        Monospace font and size in points. The font must exist where the
        document is opened.
    width_cm : float
        Table width. 17 cm fits an A4 page with 2 cm margins.
    start_line : int
        Number shown for the first line.
    tab_size : int
        Tabs are expanded to spaces so indentation survives editing.
    theme : dict, optional
        Custom theme with the same layout as ``THEMES["dark"]``; overrides
        ``mode``.

    Returns
    -------
    str
        Path of the .docx written.
    """
    code, stem = _read_source(source)
    mode_key = _MODE_ALIASES.get(str(mode).lower(), str(mode).lower())
    if theme is None:
        if mode_key not in THEMES:
            raise ValueError("mode must be 'light' or 'dark', got {!r}".format(mode))
        theme = THEMES[mode_key]
    if output is None:
        output = "{}_{}.docx".format(stem, mode_key)

    text = code.replace("\ufeff", "").replace("\r\n", "\n").replace("\r", "\n")
    text = text.expandtabs(tab_size).rstrip()
    if not text:
        raise ValueError("the source has no code")

    styles = ["normal"] * len(text)
    if not _highlight(text, styles):
        warnings.warn(
            "Some lines are not valid Python tokens; the tokens before the first "
            "problem keep their exact colors, the following lines are colored "
            "line by line (a multi-line string there may be colored wrongly).",
            stacklevel=2)

    lines = text.split("\n")
    starts = _line_starts(text)
    line_styles = [styles[s:s + len(line)] for s, line in zip(starts, lines)]

    last_label = start_line + len(lines) - 1
    labels = [str(start_line + i) for i in range(len(lines))]

    advance = _ADVANCE_EM.get(font.lower(), 0.6)
    char_w = advance * font_size * 20  # twips per character
    total_w = int(round(width_cm / 2.54 * 1440))
    digits = max(2, len(str(last_label)))
    gutter_w = int(math.ceil((digits + 1) * char_w)) + 260  # +1 char of slack: a tight cell wraps its digits
    max_chars = int((total_w - gutter_w - 160 - 120) / char_w)
    too_long = [start_line + i for i, ln in enumerate(lines) if len(ln) > max_chars]
    if too_long:
        shown = ", ".join(str(n) for n in too_long[:8])
        warnings.warn(
            "Line(s) {} exceed ~{} characters, which is what fits in the code column "
            "with {} {} pt and a {} cm table. They will wrap and the numbers will "
            "drift out of line. Shorten them or raise width_cm.".format(
                shown, max_chars, font, font_size, width_cm),
            stacklevel=2)

    document = _build_document_xml(lines, line_styles, labels, theme, font,
                                   font_size, total_w, gutter_w)
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _CONTENT_TYPES)
        zf.writestr("_rels/.rels", _ROOT_RELS)
        zf.writestr("word/document.xml", document)
        zf.writestr("word/styles.xml", _styles_xml(font, font_size))
        zf.writestr("word/_rels/document.xml.rels", _DOC_RELS)
    return output


def _main(argv):
    import argparse
    parser = argparse.ArgumentParser(
        description="Convert Python code into a syntax-highlighted Word table.")
    parser.add_argument("source", help="path to a .py file")
    parser.add_argument("-m", "--mode", default="light", choices=["light", "dark", "claro", "oscuro"])
    parser.add_argument("-o", "--output", help="output .docx path")
    parser.add_argument("--font", default="Consolas")
    parser.add_argument("--size", type=float, default=10, help="font size in points")
    parser.add_argument("--width-cm", type=float, default=17.0)
    parser.add_argument("--start-line", type=int, default=1)
    args = parser.parse_args(argv)
    print(py_to_doc(args.source, mode=args.mode, output=args.output, font=args.font,
                      font_size=args.size, width_cm=args.width_cm,
                      start_line=args.start_line))


if __name__ == "__main__":
    if len(sys.argv) > 1:
        _main(sys.argv[1:])
    else:
        print(__doc__)
