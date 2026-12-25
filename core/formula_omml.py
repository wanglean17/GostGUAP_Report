"""Гибридная обработка LaTeX-формул для Word (AGENTS.md §3.5).

* Простые инлайн-выражения (``O(1)``, ``N \\le 800``, ``N \\in \\{2000, 5000\\}``)
  превращаются в чистую Unicode-строку без потери скобок и пробелов.
* Сложные выражения (``\\frac``, ``\\sum``, ``\\sqrt``, индексы/степени, матрицы,
  блочные ``$$...$$``) — в нативный Word OMML (``m:oMath`` / ``m:oMathPara``).

Конвертация: LaTeX -> MathML (``latex2mathml``) -> OMML собственным обходом дерева
на ``lxml``. Никакого MS Office / ``MML2OMML.XSL`` не требуется, поэтому код
работает и в собранном ``.exe``. Любая неподдерживаемая команда приводит к
``FormulaConversionError``; вызывающий код откатывается на Unicode-текст.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any

import latex2mathml.converter as _l2m
from latex2mathml.symbols_parser import convert_symbol
from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"

DEFAULT_SIZE_HALF_POINTS = 24  # 12 пт
MATH_FONT = "Cambria Math"

NUMBERED_CENTER_TAB_CM = 8.25
NUMBERED_RIGHT_TAB_CM = 16.5


class FormulaConversionError(Exception):
    """LaTeX не удалось перевести в OMML (неподдерживаемая конструкция)."""


# --------------------------------------------------------------------------
# Классификатор
# --------------------------------------------------------------------------

_COMPLEX_CMD_RE = re.compile(
    r"\\(?:d|t|c)?frac\b|\\(?:sum|prod|coprod|int|iint|iiint|oint|bigcup|bigcap|"
    r"bigvee|bigwedge|sqrt|lim|binom|choose|begin|overline|underline|overbrace|"
    r"underbrace|hat|widehat|bar|vec|tilde|widetilde|dot|ddot|overrightarrow|"
    r"matrix|pmatrix|bmatrix|cases|partial|nabla|stackrel|overset|underset|"
    r"boxed|xrightarrow)\b"
)


def is_complex_latex(latex: str) -> bool:
    """True, если выражение нужно оформлять как Word OMML.

    Сложные: дроби, суммы/интегралы, корни, матрицы, а также любые
    индексы/степени (``^``, ``_``) — по правилам §3.5.
    """
    s = latex.replace("\\_", "").replace("\\^", "")
    if _COMPLEX_CMD_RE.search(s):
        return True
    return "^" in s or "_" in s


# --------------------------------------------------------------------------
# LaTeX -> Unicode
# --------------------------------------------------------------------------

_SUP = str.maketrans(
    "0123456789+-=()niabcdefghjklmoprstuvwxyz",
    "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾ⁿⁱᵃᵇᶜᵈᵉᶠᵍʰʲᵏˡᵐᵒᵖʳˢᵗᵘᵛʷˣʸᶻ",
)
_SUB = str.maketrans(
    "0123456789+-=()aehijklmnoprstuvx",
    "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎ₐₑₕᵢⱼₖₗₘₙₒₚᵣₛₜᵤᵥₓ",
)
_SUP_OK = set("0123456789+-=()niabcdefghjklmoprstuvwxyz")
_SUB_OK = set("0123456789+-=()aehijklmnoprstuvx")

_ESCAPES = {
    "\\{": "\x01",
    "\\}": "\x02",
    "\\%": "%",
    "\\$": "$",
    "\\&": "&",
    "\\_": "_",
    "\\#": "#",
}
_SPACING = {
    "\\,": "\u2009",
    "\\;": "\u2005",
    "\\:": "\u2005",
    "\\!": "",
    "\\ ": " ",
    "\\quad": "\u2003",
    "\\qquad": "\u2003\u2003",
}
_PLAIN_FUNCS = {
    "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
    "sinh", "cosh", "tanh", "log", "ln", "lg", "exp", "lim", "max", "min",
    "sup", "inf", "det", "dim", "gcd", "deg", "arg", "mod", "ker",
}
_WRAPPERS = (
    "text", "textbf", "textit", "textrm", "mathrm", "mathbf", "mathit",
    "mathsf", "mathtt", "mathcal", "mathbb", "operatorname", "boldsymbol",
    "bm", "mbox",
)


def _hex_to_char(code: str | None) -> str | None:
    if not code:
        return None
    try:
        return chr(int(code, 16))
    except ValueError:
        return None


def _match_brace(s: str, start: int) -> int:
    """Индекс закрывающей ``}`` для ``{`` в позиции ``start`` (или -1)."""
    depth = 0
    for i in range(start, len(s)):
        if s[i] == "{":
            depth += 1
        elif s[i] == "}":
            depth -= 1
            if depth == 0:
                return i
    return -1


def _read_arg(s: str, pos: int) -> tuple[str, int]:
    """Прочитать аргумент команды: ``{...}`` или один символ/команду."""
    while pos < len(s) and s[pos] == " ":
        pos += 1
    if pos >= len(s):
        return "", pos
    if s[pos] == "{":
        end = _match_brace(s, pos)
        if end == -1:
            return s[pos + 1 :], len(s)
        return s[pos + 1 : end], end + 1
    if s[pos] == "\\":
        m = re.match(r"\\[A-Za-z]+|\\.", s[pos:])
        if m:
            return m.group(0), pos + len(m.group(0))
    return s[pos], pos + 1


def _is_atom(text: str) -> bool:
    return bool(re.fullmatch(r"[\w.\u0370-\u03ff\u2200-\u22ff]+", text))


def _paren(text: str) -> str:
    text = text.strip()
    return text if _is_atom(text) else f"({text})"


def _script(text: str, sup: bool) -> str:
    text = text.strip()
    table, ok = (_SUP, _SUP_OK) if sup else (_SUB, _SUB_OK)
    if text and all(ch in ok for ch in text):
        return text.translate(table)
    return ("^" if sup else "_") + (text if _is_atom(text) else f"({text})")


def _convert_unicode(s: str) -> str:
    out: list[str] = []
    i = 0
    n = len(s)
    while i < n:
        ch = s[i]
        if ch == "\\":
            two = s[i : i + 2]
            if two in _ESCAPES:
                out.append(_ESCAPES[two])
                i += 2
                continue
            if two in _SPACING:
                out.append(_SPACING[two])
                i += 2
                continue
            m = re.match(r"\\([A-Za-z]+)", s[i:])
            if not m:
                out.append(s[i + 1 : i + 2])
                i += 2
                continue
            name = m.group(1)
            i += len(m.group(0))
            if name in ("left", "right"):
                if i < n and s[i] == ".":
                    i += 1
                elif s.startswith("\\{", i) or s.startswith("\\}", i):
                    pass  # будет обработано как экранированная скобка
                continue
            if name in ("quad", "qquad"):
                out.append(_SPACING["\\" + name])
                continue
            if name in _WRAPPERS:
                arg, i = _read_arg(s, i)
                out.append(_convert_unicode(arg))
                continue
            if name in ("frac", "dfrac", "tfrac", "cfrac"):
                a, i = _read_arg(s, i)
                b, i = _read_arg(s, i)
                out.append(f"{_paren(_convert_unicode(a))}/{_paren(_convert_unicode(b))}")
                continue
            if name == "binom":
                a, i = _read_arg(s, i)
                b, i = _read_arg(s, i)
                out.append(f"C({_convert_unicode(a)}, {_convert_unicode(b)})")
                continue
            if name == "sqrt":
                idx = ""
                j = i
                while j < n and s[j] == " ":
                    j += 1
                if j < n and s[j] == "[":
                    end = s.find("]", j)
                    if end != -1:
                        idx = s[j + 1 : end]
                        i = end + 1
                arg, i = _read_arg(s, i)
                body = _convert_unicode(arg)
                root = "√" if not idx else {"3": "∛", "4": "∜"}.get(idx.strip(), f"{_script(idx, True)}√")
                out.append(f"{root}{_paren(body)}")
                continue
            if name in ("overline", "bar", "hat", "vec", "tilde", "widehat", "widetilde", "dot"):
                arg, i = _read_arg(s, i)
                mark = {"overline": "\u0305", "bar": "\u0304", "hat": "\u0302", "widehat": "\u0302",
                        "vec": "\u20d7", "tilde": "\u0303", "widetilde": "\u0303", "dot": "\u0307"}[name]
                body = _convert_unicode(arg)
                out.append("".join(c + mark for c in body) if len(body) <= 3 else body)
                continue
            if name in _PLAIN_FUNCS:
                out.append(name)
                continue
            char = _hex_to_char(convert_symbol("\\" + name))
            if char is not None:
                out.append(char)
            else:
                out.append(name)  # неизвестная команда -> просто имя
            continue
        if ch in "^_":
            sup = ch == "^"
            arg, i2 = _read_arg(s, i + 1)
            out.append(_script(_convert_unicode(arg), sup))
            i = i2
            continue
        if ch in "{}":
            i += 1
            continue
        if ch == "~":
            out.append(" ")
            i += 1
            continue
        out.append(ch)
        i += 1
    return "".join(out)


def latex_to_unicode(latex: str) -> str:
    """Перевести LaTeX в Unicode-строку, сохраняя пробелы и скобки."""
    text = latex.strip()
    for src, dst in (("\\{", "\x01"), ("\\}", "\x02")):
        text = text.replace(src, dst)
    result = _convert_unicode(text)
    result = result.replace("\x01", "{").replace("\x02", "}")
    return result.strip()


# --------------------------------------------------------------------------
# MathML -> OMML
# --------------------------------------------------------------------------

_NARY_CHARS = set("∑∏∐⋃⋂⋁⋀∫∬∭∮∯∰")
_NARY_UNDOVR = set("∑∏∐⋃⋂⋁⋀")
_LIMIT_FUNCS = {"lim", "max", "min", "sup", "inf", "limsup", "liminf", "argmax", "argmin"}
_ACCENTS = {
    "^": "\u0302", "ˆ": "\u0302", "~": "\u0303", "˜": "\u0303", "→": "\u20d7",
    "˙": "\u0307", ".": "\u0307", "¨": "\u0308", "ˇ": "\u030c", "´": "\u0301",
    "`": "\u0300", "˘": "\u0306",
}
_BARS = {"―", "¯", "‾", "—", "_", "−", "-"}
_STOP_OPS = set("=<>≤≥≠≈≡≪≫→←⇒⇔,;+−-±") | {"\u2192"}
_OPEN = set("([{⟨")
_CLOSE = set(")]}⟩")


def _local(el: etree._Element) -> str:
    tag = el.tag
    if not isinstance(tag, str):
        return ""
    return tag.rsplit("}", 1)[-1]


def _q(ns: str, name: str) -> str:
    return f"{{{ns}}}{name}"


def _msub(parent: etree._Element, name: str, val: str | None = None) -> etree._Element:
    el = etree.SubElement(parent, _q(M_NS, name))
    if val is not None:
        el.set(_q(M_NS, "val"), val)
    return el


def _wsub(parent: etree._Element, name: str, **attrs: str) -> etree._Element:
    el = etree.SubElement(parent, _q(W_NS, name))
    for k, v in attrs.items():
        el.set(_q(W_NS, k), v)
    return el


class _Ctx:
    def __init__(self, size: int = DEFAULT_SIZE_HALF_POINTS) -> None:
        self.size = size

    def fill_wrpr(self, parent: etree._Element) -> None:
        rpr = _wsub(parent, "rPr")
        _wsub(rpr, "rFonts", ascii=MATH_FONT, hAnsi=MATH_FONT)
        _wsub(rpr, "sz", val=str(self.size))
        _wsub(rpr, "szCs", val=str(self.size))


def _finish(props: etree._Element, ctx: _Ctx) -> None:
    ctrl = _msub(props, "ctrlPr")
    ctx.fill_wrpr(ctrl)


def _run(parent: etree._Element, text: str, ctx: _Ctx, style: str | None = None) -> None:
    if text == "":
        return
    r = _msub(parent, "r")
    if style:
        rpr = _msub(r, "rPr")
        if style == "nor":
            _msub(rpr, "nor")
        else:
            _msub(rpr, "sty", "p")
    ctx.fill_wrpr(r)
    t = _msub(r, "t")
    t.text = text
    if text != text.strip() or "  " in text:
        t.set(_q(XML_NS, "space"), "preserve")


def _text_of(node: etree._Element) -> str:
    return "".join(node.itertext()).strip()


def _check_text(text: str) -> str:
    if "\\" in text:
        raise FormulaConversionError(f"Неподдерживаемая команда: {text!r}")
    return text


def _children(node: etree._Element) -> list[etree._Element]:
    return [c for c in node if isinstance(c.tag, str)]


def _nary_char(node: etree._Element) -> str | None:
    if _local(node) == "mo":
        t = _text_of(node)
        if t in _NARY_CHARS:
            return t
    return None


def _is_limit_func(node: etree._Element) -> bool:
    return _local(node) in ("mo", "mi") and _text_of(node) in _LIMIT_FUNCS


def _collect_operand(nodes: list[etree._Element], start: int) -> tuple[list[etree._Element], int]:
    """Операнд после ∑/∫/lim: до отношения или +/- на нулевой глубине скобок."""
    operand: list[etree._Element] = []
    depth = 0
    j = start
    while j < len(nodes):
        node = nodes[j]
        if _local(node) == "mo":
            t = _text_of(node)
            if t in _OPEN:
                depth += 1
            elif t in _CLOSE:
                if depth == 0:
                    break
                depth -= 1
            elif depth == 0 and t in _STOP_OPS:
                # унарный минус в начале операнда допустим
                if not (not operand and t in ("-", "−", "+")):
                    break
        operand.append(node)
        j += 1
    return operand, j


def _conv_seq(nodes: list[etree._Element], parent: etree._Element, ctx: _Ctx) -> None:
    i = 0
    while i < len(nodes):
        node = nodes[i]
        spec = _nary_spec(node)
        if spec is not None:
            chr_, limloc, sub_node, sup_node = spec
            operand, j = _collect_operand(nodes, i + 1)
            nary = _msub(parent, "nary")
            pr = _msub(nary, "naryPr")
            _msub(pr, "chr", chr_)
            _msub(pr, "limLoc", limloc)
            if sub_node is None:
                _msub(pr, "subHide", "1")
            if sup_node is None:
                _msub(pr, "supHide", "1")
            _finish(pr, ctx)
            sub_el = _msub(nary, "sub")
            if sub_node is not None:
                _conv_node(sub_node, sub_el, ctx)
            sup_el = _msub(nary, "sup")
            if sup_node is not None:
                _conv_node(sup_node, sup_el, ctx)
            e = _msub(nary, "e")
            _conv_seq(operand, e, ctx)
            i = j
            continue
        limf = _limit_func_spec(node)
        if limf is not None:
            name, lim_node = limf
            operand, j = _collect_operand(nodes, i + 1)
            func = _msub(parent, "func")
            fpr = _msub(func, "funcPr")
            _finish(fpr, ctx)
            fname = _msub(func, "fName")
            ll = _msub(fname, "limLow")
            llpr = _msub(ll, "limLowPr")
            _finish(llpr, ctx)
            le = _msub(ll, "e")
            _run(le, name, ctx, "p")
            lim = _msub(ll, "lim")
            if lim_node is not None:
                _conv_node(lim_node, lim, ctx)
            e = _msub(func, "e")
            _conv_seq(operand, e, ctx)
            i = j
            continue
        _conv_node(node, parent, ctx)
        i += 1


def _nary_spec(node: etree._Element):
    tag = _local(node)
    kids = _children(node)
    if tag == "mo":
        ch = _nary_char(node)
        if ch:
            return ch, "undOvr" if ch in _NARY_UNDOVR else "subSup", None, None
        return None
    if tag in ("msub", "msup", "msubsup", "munder", "mover", "munderover") and kids:
        ch = _nary_char(kids[0])
        if not ch:
            return None
        under = tag.startswith("munder") or tag.startswith("mover")
        limloc = "undOvr" if (under or ch in _NARY_UNDOVR) else "subSup"
        sub_node = sup_node = None
        if tag in ("msub", "munder"):
            sub_node = kids[1]
        elif tag in ("msup", "mover"):
            sup_node = kids[1]
        else:
            sub_node, sup_node = kids[1], kids[2]
        return ch, limloc, sub_node, sup_node
    return None


def _limit_func_spec(node: etree._Element):
    tag = _local(node)
    if tag in ("msub", "munder"):
        kids = _children(node)
        if len(kids) == 2 and _is_limit_func(kids[0]):
            return _text_of(kids[0]), kids[1]
    if tag in ("mo", "mi") and _text_of(node) in _LIMIT_FUNCS:
        return _text_of(node), None
    return None


def _conv_children_into(node: etree._Element, parent: etree._Element, ctx: _Ctx) -> None:
    _conv_seq(_children(node), parent, ctx)


def _conv_mrow(node: etree._Element, parent: etree._Element, ctx: _Ctx) -> None:
    kids = _children(node)
    if (
        len(kids) == 3
        and _local(kids[1]) == "mtable"
        and _local(kids[0]) == "mo"
        and _local(kids[2]) == "mo"
        and _text_of(kids[0]) in "([{|‖"
        and _text_of(kids[2]) in ")]}|‖"
    ):  # pmatrix / bmatrix / vmatrix
        d = _msub(parent, "d")
        pr = _msub(d, "dPr")
        _msub(pr, "begChr", _text_of(kids[0]))
        _msub(pr, "endChr", _text_of(kids[2]))
        _finish(pr, ctx)
        _conv_node(kids[1], _msub(d, "e"), ctx)
        return
    if kids and _local(kids[0]) == "mo" and kids[0].get("fence") == "true" and kids[0].get("form") == "prefix":
        beg = _text_of(kids[0])
        end = ""
        inner = kids[1:]
        if inner and _local(inner[-1]) == "mo" and inner[-1].get("fence") == "true" and inner[-1].get("form") == "postfix":
            end = _text_of(inner[-1])
            inner = inner[:-1]
        d = _msub(parent, "d")
        pr = _msub(d, "dPr")
        _msub(pr, "begChr", beg)
        _msub(pr, "endChr", end)
        _finish(pr, ctx)
        e = _msub(d, "e")
        _conv_seq(inner, e, ctx)
        return
    _conv_seq(kids, parent, ctx)


def _conv_node(node: etree._Element, parent: etree._Element, ctx: _Ctx) -> None:
    tag = _local(node)
    kids = _children(node)

    if tag in ("math", "mstyle", "mpadded", "mphantom", "semantics", "mrow"):
        if tag == "mrow":
            _conv_mrow(node, parent, ctx)
        else:
            _conv_seq(kids, parent, ctx)
    elif tag == "mi":
        text = _check_text(_text_of(node))
        style = "p" if (node.get("mathvariant") == "normal" or len(text) > 1) else None
        _run(parent, text, ctx, style)
    elif tag == "mn":
        _run(parent, _check_text(_text_of(node)), ctx)
    elif tag == "mo":
        text = _check_text(_text_of(node))
        _run(parent, text, ctx, "p" if text.isalpha() else None)
    elif tag == "mtext":
        _run(parent, _check_text(_text_of(node)), ctx, "nor")
    elif tag == "mspace":
        width = node.get("width", "")
        m = re.match(r"([\d.]+)em", width)
        if m and float(m.group(1)) >= 0.5:
            _run(parent, "\u2003", ctx)
    elif tag == "mfrac":
        if len(kids) != 2:
            raise FormulaConversionError("mfrac")
        f = _msub(parent, "f")
        pr = _msub(f, "fPr")
        if node.get("linethickness") in ("0", "0px", "0em"):
            _msub(pr, "type", "noBar")
        _finish(pr, ctx)
        _conv_node(kids[0], _msub(f, "num"), ctx)
        _conv_node(kids[1], _msub(f, "den"), ctx)
    elif tag in ("msqrt", "mroot"):
        rad = _msub(parent, "rad")
        pr = _msub(rad, "radPr")
        if tag == "msqrt":
            _msub(pr, "degHide", "1")
        _finish(pr, ctx)
        deg = _msub(rad, "deg")
        e = _msub(rad, "e")
        if tag == "msqrt":
            _conv_seq(kids, e, ctx)
        else:
            if len(kids) != 2:
                raise FormulaConversionError("mroot")
            _conv_node(kids[1], deg, ctx)
            _conv_node(kids[0], e, ctx)
    elif tag in ("msub", "msup", "msubsup"):
        if tag == "msub":
            names, need = ("sSub", "sSubPr"), 2
        elif tag == "msup":
            names, need = ("sSup", "sSupPr"), 2
        else:
            names, need = ("sSubSup", "sSubSupPr"), 3
        if len(kids) != need:
            raise FormulaConversionError(tag)
        el = _msub(parent, names[0])
        pr = _msub(el, names[1])
        _finish(pr, ctx)
        _conv_node(kids[0], _msub(el, "e"), ctx)
        if tag == "msub":
            _conv_node(kids[1], _msub(el, "sub"), ctx)
        elif tag == "msup":
            _conv_node(kids[1], _msub(el, "sup"), ctx)
        else:
            _conv_node(kids[1], _msub(el, "sub"), ctx)
            _conv_node(kids[2], _msub(el, "sup"), ctx)
    elif tag in ("munder", "mover", "munderover"):
        _conv_under_over(node, tag, kids, parent, ctx)
    elif tag == "mtable":
        _conv_table(node, kids, parent, ctx)
    elif tag == "mfenced":
        d = _msub(parent, "d")
        pr = _msub(d, "dPr")
        _msub(pr, "begChr", node.get("open", "("))
        _msub(pr, "endChr", node.get("close", ")"))
        _finish(pr, ctx)
        _conv_seq(kids, _msub(d, "e"), ctx)
    else:
        raise FormulaConversionError(f"Неподдерживаемый MathML-элемент: {tag}")


def _conv_under_over(node, tag, kids, parent, ctx) -> None:
    base = kids[0]
    if tag == "munderover":
        if len(kids) != 3:
            raise FormulaConversionError(tag)
        upp = _msub(parent, "limUpp")
        pr = _msub(upp, "limUppPr")
        _finish(pr, ctx)
        e = _msub(upp, "e")
        low = _msub(e, "limLow")
        lpr = _msub(low, "limLowPr")
        _finish(lpr, ctx)
        _conv_node(base, _msub(low, "e"), ctx)
        _conv_node(kids[1], _msub(low, "lim"), ctx)
        _conv_node(kids[2], _msub(upp, "lim"), ctx)
        return
    if len(kids) != 2:
        raise FormulaConversionError(tag)
    mark = kids[1]
    mark_text = _text_of(mark) if _local(mark) == "mo" else ""
    if tag == "mover" and mark_text in _ACCENTS:
        acc = _msub(parent, "acc")
        pr = _msub(acc, "accPr")
        _msub(pr, "chr", _ACCENTS[mark_text])
        _finish(pr, ctx)
        _conv_node(base, _msub(acc, "e"), ctx)
        return
    if mark_text in _BARS:
        bar = _msub(parent, "bar")
        pr = _msub(bar, "barPr")
        _msub(pr, "pos", "top" if tag == "mover" else "bot")
        _finish(pr, ctx)
        _conv_node(base, _msub(bar, "e"), ctx)
        return
    name, pr_name = ("limUpp", "limUppPr") if tag == "mover" else ("limLow", "limLowPr")
    el = _msub(parent, name)
    pr = _msub(el, pr_name)
    _finish(pr, ctx)
    _conv_node(base, _msub(el, "e"), ctx)
    _conv_node(mark, _msub(el, "lim"), ctx)


def _conv_table(node, rows, parent, ctx) -> None:
    m = _msub(parent, "m")
    ncols = max((len(_children(r)) for r in rows), default=0)
    left = any(c.get("columnalign") == "left" for r in rows for c in _children(r))
    if left and ncols:
        pr = _msub(m, "mPr")
        mcs = _msub(pr, "mcs")
        for _ in range(ncols):
            mc = _msub(mcs, "mc")
            mcpr = _msub(mc, "mcPr")
            _msub(mcpr, "count", "1")
            _msub(mcpr, "mcJc", "left")
        _finish(pr, ctx)
    for r in rows:
        if _local(r) not in ("mtr", "mlabeledtr"):
            raise FormulaConversionError("mtable")
        mr = _msub(m, "mr")
        for cell in _children(r):
            e = _msub(mr, "e")
            _conv_seq(_children(cell), e, ctx)


_SAFE_XML_PARSER = etree.XMLParser(
    resolve_entities=False,
    no_network=True,
    dtd_validation=False,
    load_dtd=False,
    huge_tree=False,
)


def latex_to_omml(
    latex: str, *, display: bool = False, size: int = DEFAULT_SIZE_HALF_POINTS
) -> etree._Element:
    """LaTeX -> ``m:oMath`` (или ``m:oMathPara`` при ``display=True``).

    Raises:
        FormulaConversionError: если выражение пустое или не поддерживается.
    """
    source = latex.strip()
    if not source:
        raise FormulaConversionError("Пустая формула")
    try:
        mathml = _l2m.convert(source)
        root = etree.fromstring(mathml.encode("utf-8"), parser=_SAFE_XML_PARSER)
    except FormulaConversionError:
        raise
    except Exception as exc:  # latex2mathml бросает разные исключения
        raise FormulaConversionError(f"latex2mathml: {exc}") from exc

    nsmap = {"m": M_NS, "w": W_NS}
    top: etree._Element
    if display:
        top = etree.Element(_q(M_NS, "oMathPara"), nsmap=nsmap)
        omath = _msub(top, "oMath")
    else:
        top = omath = etree.Element(_q(M_NS, "oMath"), nsmap=nsmap)
    ctx = _Ctx(size)
    _conv_node(root, omath, ctx)
    if len(omath) == 0:
        raise FormulaConversionError("Пустой результат")
    return top


# --------------------------------------------------------------------------
# Высокоуровневый API для docx_builder
# --------------------------------------------------------------------------


@dataclass
class MathRender:
    """Результат подготовки формулы к вставке в абзац."""

    kind: str  # "text" | "omml"
    text: str = ""
    element: Any = None


def render_inline_math(latex: str) -> MathRender:
    """Инлайн-формула: простая -> Unicode, сложная -> OMML (с откатом в Unicode)."""
    if is_complex_latex(latex):
        try:
            return MathRender("omml", latex_to_unicode(latex), latex_to_omml(latex))
        except FormulaConversionError:
            pass
    return MathRender("text", latex_to_unicode(latex))


def render_block_math(latex: str, *, display: bool = False) -> MathRender:
    """Выносная формула: всегда OMML, при ошибке — Unicode-текст.

    ``display=True`` -> ``m:oMathPara`` (центр средствами Word, без номера);
    ``display=False`` -> инлайн ``m:oMath`` (для табуляционной раскладки с номером).
    """
    try:
        return MathRender("omml", latex_to_unicode(latex), latex_to_omml(latex, display=display))
    except FormulaConversionError:
        return MathRender("text", latex_to_unicode(latex))


def fill_numbered_formula_paragraph(paragraph, latex: str, number: str) -> MathRender:
    """Раскладка «формула по центру, номер ``(X.Y)`` по правому краю».

    Используются табуляции: по центру ``8.25 см`` и по правому краю ``16.5 см``
    (как в эталоне ``refs/Авдошин_4517.docx``): ``<tab> <oMath> <tab> (X.Y)``.
    Для надёжности в Word формула вставляется инлайн (не ``oMathPara``).
    """
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.shared import Cm, Pt

    pf = paragraph.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.left_indent = Cm(0)
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.5
    pf.tab_stops.add_tab_stop(Cm(NUMBERED_CENTER_TAB_CM), WD_TAB_ALIGNMENT.CENTER)
    pf.tab_stops.add_tab_stop(Cm(NUMBERED_RIGHT_TAB_CM), WD_TAB_ALIGNMENT.RIGHT)

    render = render_block_math(latex)
    _add_text_run(paragraph, "\t")
    if render.kind == "omml":
        paragraph._p.append(render.element)
    else:
        _add_text_run(paragraph, render.text)
    label = number.strip()
    if not (label.startswith("(") and label.endswith(")")):
        label = f"({label})"
    _add_text_run(paragraph, f"\t{label}")
    return render


def _add_text_run(paragraph, text: str) -> None:
    from docx.shared import Pt

    run = paragraph.add_run(text)
    run.font.name = "Times New Roman"
    run.font.size = Pt(12)
    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(_q(W_NS, "rFonts"))
    if rfonts is not None:
        for attr in ("eastAsia", "cs"):
            rfonts.set(_q(W_NS, attr), "Times New Roman")
