"""Офлайн-движок блок-схем алгоритмов по ГОСТ 19.701-90 / ISO 5807:1985.

Чистый модуль ядра (без импортов PySide6), разделённый на 4 этапа:
1. Парсер и валидатор DSL ``gost-flow`` (с точными номерами строк при ошибках).
2. Конвертер Python AST → ``gost-flow`` (``list_python_functions``, ``python_function_to_gost_flow``).
3. Детерминированный ортогональный раскладчик ``FlowchartLayout`` (9 символов ГОСТ 19.701-90).
4. Рендереры: чистый векторный SVG 1.1 и чёткий 300 DPI PNG через Pillow + TrueType (2x supersampling).
"""

from __future__ import annotations

import ast
from dataclasses import dataclass, field
import io
import math
from pathlib import Path
import re
from typing import Any, Sequence
from xml.sax.saxutils import escape as xml_escape

from PIL import Image, ImageDraw, ImageFont

# --------------------------------------------------------------------------
# Константы и шаблоны
# --------------------------------------------------------------------------

VALID_ARROW_STYLES: frozenset[str] = frozenset({"gost", "minimal"})

_CYR_LOOP_LETTERS = (
    "А", "Б", "В", "Г", "Д", "Е", "Ж", "З", "И", "К",
    "Л", "М", "Н", "П", "Р", "С", "Т", "У", "Ф", "Х",
    "Ц", "Ч", "Ш", "Щ", "Э", "Ю", "Я",
)

FLOWCHART_TEMPLATES: dict[str, str] = {
    "Линейный алгоритм": (
        "start: начало // Вход: a, b\n"
        "io: Ввод a, b\n"
        "proc: sum := a + b\n"
        "call: res := format(sum)\n"
        "io: Вывод res\n"
        "end: конец\n"
    ),
    "Ветвление if / else": (
        "start: начало\n"
        "io: Ввод a, b\n"
        "if a > b {\n"
        "    proc: max := a\n"
        "} else {\n"
        "    proc: max := b\n"
        "}\n"
        "io: Вывод max\n"
        "end: конец\n"
    ),
    "Неполное ветвление if": (
        "start: начало\n"
        "io: Ввод x\n"
        "if x < 0 {\n"
        "    proc: x := -x\n"
        "}\n"
        "io: Вывод x\n"
        "end: конец\n"
    ),
    "Счётный цикл for": (
        "start: начало\n"
        "io: Ввод n\n"
        "proc: sum := 0\n"
        "for i: 1 .. n {\n"
        "    proc: sum := sum + i\n"
        "}\n"
        "io: Вывод sum\n"
        "end: конец\n"
    ),
    "Цикл while / do...while": (
        "start: начало\n"
        "io: Ввод n\n"
        "proc: i := 0\n"
        "while i < n [Цикл А] {\n"
        "    call: step(i)\n"
        "    proc: i := i + 1\n"
        "}\n"
        "do [Цикл Б] {\n"
        "    proc: n := n - 1\n"
        "} while n > 0\n"
        "end: конец\n"
    ),
    "Множественный выбор switch": (
        "start: начало\n"
        "io: Ввод mode\n"
        "switch mode {\n"
        "    case 1: {\n"
        "        call: run_fast()\n"
        "    }\n"
        "    case 2: {\n"
        "        call: run_safe()\n"
        "    }\n"
        "    default: {\n"
        "        io: Вывод \"Ошибка\"\n"
        "    }\n"
        "}\n"
        "end: конец\n"
    ),
}


# --------------------------------------------------------------------------
# 1. Исключения и AST блок-схемы
# --------------------------------------------------------------------------


class FlowchartSyntaxError(ValueError):
    """Структурированная синтаксическая ошибка DSL gost-flow с номером строки (1-based)."""

    def __init__(self, message: str, line_no: int = 1) -> None:
        self.message = message
        self.line_no = max(1, int(line_no))
        super().__init__(f"Строка {self.line_no}: {self.message}")


@dataclass
class FlowNode:
    """Базовый узел AST блок-схемы."""

    kind: str  # start | end | io | proc | call | conn | if | for | while | do_while | switch
    text: str = ""
    line_no: int = 1
    comment: str = ""


@dataclass
class IfNode(FlowNode):
    """Ветвление (полное или неполное)."""

    yes_body: list[FlowNode] = field(default_factory=list)
    no_body: list[FlowNode] | None = None

    def __init__(
        self,
        cond: str,
        yes_body: list[FlowNode],
        no_body: list[FlowNode] | None = None,
        *,
        line_no: int = 1,
        comment: str = "",
    ) -> None:
        super().__init__(kind="if", text=cond, line_no=line_no, comment=comment)
        self.yes_body = yes_body
        self.no_body = no_body


@dataclass
class ForNode(FlowNode):
    """Счётный цикл (подготовка данных — шестиугольник)."""

    body: list[FlowNode] = field(default_factory=list)

    def __init__(
        self,
        header: str,
        body: list[FlowNode],
        *,
        line_no: int = 1,
        comment: str = "",
    ) -> None:
        super().__init__(kind="for", text=header, line_no=line_no, comment=comment)
        self.body = body


@dataclass
class WhileNode(FlowNode):
    """Цикл с предусловием (верхняя/нижняя границы цикла)."""

    loop_name: str = ""
    body: list[FlowNode] = field(default_factory=list)

    def __init__(
        self,
        cond: str,
        body: list[FlowNode],
        *,
        loop_name: str = "",
        line_no: int = 1,
        comment: str = "",
    ) -> None:
        super().__init__(kind="while", text=cond, line_no=line_no, comment=comment)
        self.loop_name = loop_name
        self.body = body


@dataclass
class DoWhileNode(FlowNode):
    """Цикл с постусловием (do ... while)."""

    loop_name: str = ""
    body: list[FlowNode] = field(default_factory=list)

    def __init__(
        self,
        cond: str,
        body: list[FlowNode],
        *,
        loop_name: str = "",
        line_no: int = 1,
        comment: str = "",
    ) -> None:
        super().__init__(kind="do_while", text=cond, line_no=line_no, comment=comment)
        self.loop_name = loop_name
        self.body = body


@dataclass
class SwitchCase:
    """Одна ветка множественного выбора switch."""

    label: str
    body: list[FlowNode] = field(default_factory=list)
    line_no: int = 1


@dataclass
class SwitchNode(FlowNode):
    """Множественный выбор (ромб + ветки case/default)."""

    cases: list[SwitchCase] = field(default_factory=list)

    def __init__(
        self,
        expr: str,
        cases: list[SwitchCase],
        *,
        line_no: int = 1,
        comment: str = "",
    ) -> None:
        super().__init__(kind="switch", text=expr, line_no=line_no, comment=comment)
        self.cases = cases


# --------------------------------------------------------------------------
# Парсер DSL gost-flow
# --------------------------------------------------------------------------

_SIMPLE_DIRECTIVE_RE = re.compile(
    r"^(start|end|io|proc|call|conn|comment|note)\s*(?::\s*(.*))?$",
    re.IGNORECASE,
)
_IF_RE = re.compile(r"^if\b(.*)$", re.IGNORECASE)
_ELSE_IF_RE = re.compile(r"^else\s+if\b(.*)$", re.IGNORECASE)
_ELSE_RE = re.compile(r"^else\b(.*)$", re.IGNORECASE)
_FOR_RE = re.compile(r"^for\b(.*)$", re.IGNORECASE)
_WHILE_RE = re.compile(r"^while\b(.*)$", re.IGNORECASE)
_DO_RE = re.compile(r"^do\b(.*)$", re.IGNORECASE)
_SWITCH_RE = re.compile(r"^switch\b(.*)$", re.IGNORECASE)
_CASE_RE = re.compile(r"^case\b(.*)$", re.IGNORECASE)
_DEFAULT_RE = re.compile(r"^default\b(.*)$", re.IGNORECASE)
_BRACKET_NAME_RE = re.compile(r"\[([^\[\]]+)\]")


def _split_inline_comment(line: str) -> tuple[str, str]:
    """Отделить inline-комментарий ``// ...`` вне кавычек (не трогая ``://``)."""
    in_quote: str | None = None
    escaped = False
    n = len(line)
    for idx in range(n - 1):
        ch = line[idx]
        if escaped:
            escaped = False
            continue
        if ch == "\\" and in_quote is not None:
            escaped = True
            continue
        if ch in ('"', "'"):
            if in_quote is None:
                in_quote = ch
            elif in_quote == ch:
                in_quote = None
            continue
        if in_quote is None and ch == "/" and line[idx + 1] == "/":
            if idx > 0 and line[idx - 1] == ":":
                continue  # http://...
            return line[:idx].rstrip(), line[idx + 2 :].strip()
    return line.rstrip(), ""


def _unescape_newlines(text: str) -> str:
    return text.replace("\\n", "\n").strip()


def _preprocess_lines(source: str) -> list[tuple[int, str, str]]:
    """Подготовить список токенизированных строк: ``(line_no, code, comment)``.

    Строки вида ``} else {`` или ``} while cond`` разбиваются с сохранением
    точного исходного ``line_no``.
    """
    raw_lines = source.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    items: list[tuple[int, str, str]] = []
    for line_no, raw in enumerate(raw_lines, start=1):
        stripped = raw.strip()
        if not stripped or stripped.startswith("#"):
            continue
        code, comment = _split_inline_comment(stripped)
        code = code.strip()
        if not code:
            if comment:
                items.append((line_no, f"comment: {comment}", ""))
            continue

        # Разделяем ведущие `}` на отдельные логические элементы
        while code.startswith("}") and len(code) > 1:
            items.append((line_no, "}", ""))
            code = code[1:].strip()

        if code:
            items.append((line_no, code, comment))
    return items


class _GostFlowParser:
    def __init__(self, source: str) -> None:
        self._items = _preprocess_lines(source)
        self._pos = 0
        self._n = len(self._items)

    def _peek(self) -> tuple[int, str, str] | None:
        if self._pos < self._n:
            return self._items[self._pos]
        return None

    def _pop(self) -> tuple[int, str, str]:
        item = self._items[self._pos]
        self._pos += 1
        return item

    def _consume_open_brace(self, header: str, line_no: int, construct: str) -> str:
        """Извлечь ``{`` из конца заголовка или со следующей строки."""
        if header.endswith("{"):
            return header[:-1].strip()
        nxt = self._peek()
        if nxt is not None and nxt[1] == "{":
            self._pop()
            return header.strip()
        raise FlowchartSyntaxError(
            f"Ожидалась открывающая скобка '{{' для конструкции {construct}",
            line_no,
        )

    def _parse_block(self, open_line: int, construct: str) -> list[FlowNode]:
        nodes: list[FlowNode] = []
        while True:
            nxt = self._peek()
            if nxt is None:
                raise FlowchartSyntaxError(
                    f"Незакрытая фигурная скобка '{{' в конструкции {construct}",
                    open_line,
                )
            if nxt[1] == "}":
                self._pop()
                return nodes
            self._parse_statement(nodes)

    def parse(self) -> list[FlowNode]:
        nodes: list[FlowNode] = []
        while self._pos < self._n:
            nxt = self._peek()
            assert nxt is not None
            if nxt[1] == "}":
                raise FlowchartSyntaxError("Лишняя закрывающая скобка '}'", nxt[0])
            self._parse_statement(nodes)
        if not nodes:
            raise FlowchartSyntaxError("Блок-схема пуста — добавьте хотя бы один блок", 1)
        _assign_missing_loop_names(nodes)
        return nodes

    def _parse_statement(self, target: list[FlowNode]) -> None:
        line_no, code, comment = self._pop()

        # Одиночная { вне конструкции
        if code == "{":
            raise FlowchartSyntaxError("Неожиданная открывающая скобка '{'", line_no)

        # Проверка else без предшествующего if
        if _ELSE_RE.match(code):
            raise FlowchartSyntaxError("Директива else без предшествующего if", line_no)

        # if <cond> { ... } [else ...]
        m_if = _IF_RE.match(code)
        if m_if:
            node = self._parse_if(m_if.group(1).strip(), line_no, comment)
            target.append(node)
            return

        # for <spec> { ... }
        m_for = _FOR_RE.match(code)
        if m_for:
            rest = self._consume_open_brace(m_for.group(1).strip(), line_no, "for")
            if not rest:
                raise FlowchartSyntaxError("Пустой заголовок цикла for", line_no)
            body = self._parse_block(line_no, "for")
            target.append(
                ForNode(_unescape_newlines(rest), body, line_no=line_no, comment=_unescape_newlines(comment))
            )
            return

        # while <cond> [Имя] { ... }
        m_while = _WHILE_RE.match(code)
        if m_while:
            rest = self._consume_open_brace(m_while.group(1).strip(), line_no, "while")
            loop_name, cond = _extract_loop_name(rest)
            if not cond:
                raise FlowchartSyntaxError("Пустое условие цикла while", line_no)
            body = self._parse_block(line_no, "while")
            target.append(
                WhileNode(
                    _unescape_newlines(cond),
                    body,
                    loop_name=loop_name,
                    line_no=line_no,
                    comment=_unescape_newlines(comment),
                )
            )
            return

        # do [Имя] { ... } while <cond>
        m_do = _DO_RE.match(code)
        if m_do:
            rest = self._consume_open_brace(m_do.group(1).strip(), line_no, "do...while")
            loop_name, leftover = _extract_loop_name(rest)
            if leftover:
                raise FlowchartSyntaxError(
                    f"Неожиданный текст после do: «{leftover}» (имя цикла указывайте в [квадратных скобках])",
                    line_no,
                )
            body = self._parse_block(line_no, "do...while")
            nxt = self._peek()
            if nxt is None:
                raise FlowchartSyntaxError("После блока do { ... } ожидалось while <условие>", line_no)
            w_line, w_code, w_comment = nxt
            m_tail = _WHILE_RE.match(w_code)
            if not m_tail:
                raise FlowchartSyntaxError(
                    "После блока do { ... } ожидалось while <условие>",
                    w_line,
                )
            self._pop()
            tail_rest = m_tail.group(1).strip()
            tail_name, cond = _extract_loop_name(tail_rest)
            if not loop_name and tail_name:
                loop_name = tail_name
            if not cond:
                raise FlowchartSyntaxError("Пустое условие в хвосте цикла do...while", w_line)
            merged_comment = comment or w_comment
            target.append(
                DoWhileNode(
                    _unescape_newlines(cond),
                    body,
                    loop_name=loop_name,
                    line_no=line_no,
                    comment=_unescape_newlines(merged_comment),
                )
            )
            return

        # switch <expr> { case ...: { ... } default: { ... } }
        m_sw = _SWITCH_RE.match(code)
        if m_sw:
            expr = self._consume_open_brace(m_sw.group(1).strip(), line_no, "switch")
            if not expr:
                raise FlowchartSyntaxError("Пустое выражение в директиве switch", line_no)
            cases = self._parse_switch_cases(line_no)
            if not cases:
                raise FlowchartSyntaxError("В конструкции switch должна быть хотя бы одна ветка case", line_no)
            target.append(
                SwitchNode(
                    _unescape_newlines(expr),
                    cases,
                    line_no=line_no,
                    comment=_unescape_newlines(comment),
                )
            )
            return

        # Простые директивы: start, end, io, proc, call, conn, comment/note
        m_simple = _SIMPLE_DIRECTIVE_RE.match(code)
        if m_simple:
            kind = m_simple.group(1).lower()
            raw_text = (m_simple.group(2) or "").strip()
            text = _unescape_newlines(raw_text)
            if kind in ("comment", "note"):
                if not text:
                    raise FlowchartSyntaxError("Пустой текст комментария", line_no)
                if not target:
                    raise FlowchartSyntaxError(
                        "Комментарий (comment/note) должен следовать за блоком схемы",
                        line_no,
                    )
                prev = target[-1]
                prev.comment = f"{prev.comment}\n{text}" if prev.comment else text
                return
            if kind == "start":
                text = text or "начало"
            elif kind == "end":
                text = text or "конец"
            elif not text:
                raise FlowchartSyntaxError(f"Пустой текст в директиве {kind}:", line_no)
            target.append(
                FlowNode(kind=kind, text=text, line_no=line_no, comment=_unescape_newlines(comment))
            )
            return

        raise FlowchartSyntaxError(f"Неизвестная директива или синтаксис: «{code}»", line_no)

    def _parse_if(self, rest_raw: str, line_no: int, comment: str) -> IfNode:
        cond = self._consume_open_brace(rest_raw, line_no, "if")
        if not cond:
            raise FlowchartSyntaxError("Пустое условие в директиве if", line_no)
        yes_body = self._parse_block(line_no, "if")
        no_body: list[FlowNode] | None = None

        nxt = self._peek()
        if nxt is not None:
            e_line, e_code, e_comment = nxt
            m_elif = _ELSE_IF_RE.match(e_code)
            if m_elif:
                self._pop()
                nested_if = self._parse_if(m_elif.group(1).strip(), e_line, e_comment)
                no_body = [nested_if]
            else:
                m_else = _ELSE_RE.match(e_code)
                if m_else:
                    self._pop()
                    else_rest = self._consume_open_brace(m_else.group(1).strip(), e_line, "else")
                    if else_rest:
                        raise FlowchartSyntaxError(
                            f"Неожиданный текст после else: «{else_rest}»",
                            e_line,
                        )
                    no_body = self._parse_block(e_line, "else")

        return IfNode(
            _unescape_newlines(cond),
            yes_body,
            no_body,
            line_no=line_no,
            comment=_unescape_newlines(comment),
        )

    def _parse_switch_cases(self, open_line: int) -> list[SwitchCase]:
        cases: list[SwitchCase] = []
        while True:
            nxt = self._peek()
            if nxt is None:
                raise FlowchartSyntaxError("Незакрытая фигурная скобка '{' в конструкции switch", open_line)
            c_line, c_code, _ = nxt
            if c_code == "}":
                self._pop()
                return cases

            m_case = _CASE_RE.match(c_code)
            m_def = _DEFAULT_RE.match(c_code)
            if not m_case and not m_def:
                raise FlowchartSyntaxError(
                    f"Внутри switch ожидались ветки case или default, получено: «{c_code}»",
                    c_line,
                )
            self._pop()

            if m_case:
                rest = m_case.group(1).strip()
                has_brace = rest.endswith("{")
                if has_brace:
                    rest = rest[:-1].strip()
                if rest.endswith(":"):
                    rest = rest[:-1].strip()
                label = _unescape_newlines(rest)
                if not label:
                    raise FlowchartSyntaxError("Пустое значение ветки case", c_line)
            else:
                rest = m_def.group(1).strip()
                has_brace = rest.endswith("{")
                if has_brace:
                    rest = rest[:-1].strip()
                if rest.endswith(":"):
                    rest = rest[:-1].strip()
                if rest:
                    raise FlowchartSyntaxError(
                        f"Неожиданный текст после default: «{rest}»",
                        c_line,
                    )
                label = "иначе"

            # Если ветка оформлена с { ... }
            if has_brace:
                body = self._parse_block(c_line, f"case {label}")
            elif self._peek() is not None and self._peek()[1] == "{":  # type: ignore[index]
                self._pop()
                body = self._parse_block(c_line, f"case {label}")
            else:
                # Бесскобочная форма: читаем операторы до следующего case / default / }
                body = []
                while True:
                    peek_inner = self._peek()
                    if peek_inner is None:
                        raise FlowchartSyntaxError(
                            "Незакрытая фигурная скобка '{' в конструкции switch",
                            open_line,
                        )
                    inner_code = peek_inner[1]
                    if inner_code == "}" or _CASE_RE.match(inner_code) or _DEFAULT_RE.match(inner_code):
                        break
                    self._parse_statement(body)

            cases.append(SwitchCase(label=label, body=body, line_no=c_line))


def _extract_loop_name(text: str) -> tuple[str, str]:
    """Извлечь имя цикла ``[Цикл А]`` из строки заголовка ``while`` / ``do``."""
    m = _BRACKET_NAME_RE.search(text)
    if not m:
        return "", text.strip()
    name = m.group(1).strip()
    rest = (text[: m.start()] + " " + text[m.end() :]).strip()
    rest = re.sub(r"\s{2,}", " ", rest)
    return name, rest


def _collect_explicit_loop_names(nodes: Sequence[FlowNode], used: set[str]) -> None:
    for node in nodes:
        if isinstance(node, (WhileNode, DoWhileNode)) and node.loop_name:
            used.add(node.loop_name)
        if isinstance(node, IfNode):
            _collect_explicit_loop_names(node.yes_body, used)
            if node.no_body:
                _collect_explicit_loop_names(node.no_body, used)
        elif isinstance(node, (ForNode, WhileNode, DoWhileNode)):
            _collect_explicit_loop_names(node.body, used)
        elif isinstance(node, SwitchNode):
            for case in node.cases:
                _collect_explicit_loop_names(case.body, used)


def _assign_missing_loop_names(nodes: Sequence[FlowNode]) -> None:
    used: set[str] = set()
    _collect_explicit_loop_names(nodes, used)

    def _next_name() -> str:
        for ch in _CYR_LOOP_LETTERS:
            cand = f"Цикл {ch}"
            if cand not in used:
                used.add(cand)
                return cand
        idx = 1
        while True:
            cand = f"Цикл {idx}"
            if cand not in used:
                used.add(cand)
                return cand
            idx += 1

    def _walk(seq: Sequence[FlowNode]) -> None:
        for node in seq:
            if isinstance(node, (WhileNode, DoWhileNode)):
                if not node.loop_name:
                    node.loop_name = _next_name()
                _walk(node.body)
            elif isinstance(node, IfNode):
                _walk(node.yes_body)
                if node.no_body:
                    _walk(node.no_body)
            elif isinstance(node, ForNode):
                _walk(node.body)
            elif isinstance(node, SwitchNode):
                for case in node.cases:
                    _walk(case.body)

    _walk(nodes)


def parse_gost_flow(source: str) -> list[FlowNode]:
    """Разобрать текст DSL ``gost-flow`` в список узлов AST."""
    return _GostFlowParser(source).parse()


def validate_gost_flow(source: str) -> FlowchartSyntaxError | None:
    """Проверить синтаксис ``gost-flow``. Возвращает ``None`` при успехе или ошибку."""
    try:
        parse_gost_flow(source)
    except FlowchartSyntaxError as exc:
        return exc
    return None


# --------------------------------------------------------------------------
# 2. Автогенерация gost-flow из Python-кода через встроенный ast
# --------------------------------------------------------------------------

MODULE_SCOPE_OPTION = "<Весь модуль>"


def list_python_functions(source: str) -> list[str]:
    """Вернуть список доступных областей трансляции: ``<Весь модуль>`` и все функции/методы."""
    tree = ast.parse(source)
    names: list[str] = [MODULE_SCOPE_OPTION]

    def _walk(body: Sequence[ast.stmt], prefix: str = "") -> None:
        for stmt in body:
            if isinstance(stmt, (ast.FunctionDef, ast.AsyncFunctionDef)):
                full = f"{prefix}{stmt.name}" if prefix else stmt.name
                names.append(full)
            elif isinstance(stmt, ast.ClassDef):
                _walk(stmt.body, prefix=f"{prefix}{stmt.name}.")

    _walk(tree.body)
    return names


def _unparse(node: ast.AST) -> str:
    try:
        return ast.unparse(node).strip()
    except Exception:  # noqa: BLE001
        return "..."


def _call_base_name(call: ast.Call) -> str:
    func = call.func
    if isinstance(func, ast.Name):
        return func.id
    if isinstance(func, ast.Attribute):
        return func.attr
    return ""


def _contains_input_call(expr: ast.AST) -> bool:
    for sub in ast.walk(expr):
        if isinstance(sub, ast.Call) and _call_base_name(sub) == "input":
            return True
    return False


def _format_for_header(stmt: ast.For) -> str:
    target = _unparse(stmt.target)
    iter_node = stmt.iter
    if isinstance(iter_node, ast.Call) and _call_base_name(iter_node) == "range":
        args = iter_node.args
        if len(args) == 1:
            end_s = _unparse(args[0])
            return f"{target}: 0 .. {end_s} - 1"
        if len(args) == 2:
            start_s = _unparse(args[0])
            end_s = _unparse(args[1])
            return f"{target}: {start_s} .. {end_s} - 1"
        if len(args) == 3:
            start_s = _unparse(args[0])
            end_s = _unparse(args[1])
            step_s = _unparse(args[2])
            return f"{target}: {start_s} .. {end_s} - 1 (шаг {step_s})"
    return f"{target} ∈ {_unparse(iter_node)}"


def _emit_python_stmts(stmts: Sequence[ast.stmt], out: list[str], indent: int = 0) -> None:
    pad = "    " * indent
    for stmt in stmts:
        if isinstance(stmt, ast.Pass):
            continue
        if isinstance(stmt, (ast.Import, ast.ImportFrom)):
            continue
        if isinstance(stmt, ast.Expr):
            # Пропускаем docstring
            if isinstance(stmt.value, ast.Constant) and isinstance(stmt.value.value, str):
                continue
            if isinstance(stmt.value, ast.Call):
                cname = _call_base_name(stmt.value)
                if cname == "print":
                    args_str = ", ".join(_unparse(a) for a in stmt.value.args)
                    out.append(f"{pad}io: Вывод {args_str or 'пустой строки'}")
                elif cname == "input":
                    out.append(f"{pad}io: Ввод данных")
                else:
                    out.append(f"{pad}call: {_unparse(stmt.value)}")
            else:
                out.append(f"{pad}proc: {_unparse(stmt.value)}")
            continue

        if isinstance(stmt, ast.Assign):
            targets = ", ".join(_unparse(t) for t in stmt.targets)
            if _contains_input_call(stmt.value):
                out.append(f"{pad}io: Ввод {targets}")
            elif isinstance(stmt.value, ast.Call):
                out.append(f"{pad}call: {targets} := {_unparse(stmt.value)}")
            else:
                out.append(f"{pad}proc: {targets} := {_unparse(stmt.value)}")
            continue

        if isinstance(stmt, ast.AnnAssign):
            target = _unparse(stmt.target)
            if stmt.value is None:
                out.append(f"{pad}proc: {target}: {_unparse(stmt.annotation)}")
            elif _contains_input_call(stmt.value):
                out.append(f"{pad}io: Ввод {target}")
            elif isinstance(stmt.value, ast.Call):
                out.append(f"{pad}call: {target} := {_unparse(stmt.value)}")
            else:
                out.append(f"{pad}proc: {target} := {_unparse(stmt.value)}")
            continue

        if isinstance(stmt, ast.AugAssign):
            op_map = {
                ast.Add: "+", ast.Sub: "-", ast.Mult: "*", ast.Div: "/",
                ast.FloorDiv: "//", ast.Mod: "%", ast.Pow: "**",
                ast.BitAnd: "&", ast.BitOr: "|", ast.BitXor: "^",
                ast.LShift: "<<", ast.RShift: ">>",
            }
            op_s = op_map.get(type(stmt.op), "+")
            t = _unparse(stmt.target)
            v = _unparse(stmt.value)
            out.append(f"{pad}proc: {t} := {t} {op_s} {v}")
            continue

        if isinstance(stmt, ast.If):
            _emit_python_if(stmt, out, indent)
            continue

        if isinstance(stmt, ast.For):
            header = _format_for_header(stmt)
            out.append(f"{pad}for {header} {{")
            _emit_python_stmts(stmt.body, out, indent + 1)
            out.append(f"{pad}}}")
            continue

        if isinstance(stmt, ast.While):
            cond = _unparse(stmt.test)
            out.append(f"{pad}while {cond} {{")
            _emit_python_stmts(stmt.body, out, indent + 1)
            out.append(f"{pad}}}")
            continue

        if hasattr(ast, "Match") and isinstance(stmt, ast.Match):
            subject = _unparse(stmt.subject)
            out.append(f"{pad}switch {subject} {{")
            for case in stmt.cases:
                pat = case.pattern
                is_wildcard = isinstance(pat, ast.MatchAs) and pat.pattern is None and pat.name is None
                if is_wildcard:
                    out.append(f"{pad}    default: {{")
                else:
                    label = _unparse(pat)
                    out.append(f"{pad}    case {label}: {{")
                _emit_python_stmts(case.body, out, indent + 2)
                out.append(f"{pad}    }}")
            out.append(f"{pad}}}")
            continue

        if isinstance(stmt, ast.Return):
            if stmt.value is not None:
                out.append(f"{pad}io: Возврат {_unparse(stmt.value)}")
            else:
                out.append(f"{pad}proc: Возврат")
            continue

        if isinstance(stmt, (ast.Break, ast.Continue)):
            word = "Прерывание цикла" if isinstance(stmt, ast.Break) else "Следующая итерация"
            out.append(f"{pad}proc: {word}")
            continue

        if isinstance(stmt, ast.Raise):
            exc_s = _unparse(stmt.exc) if stmt.exc is not None else "исключение"
            out.append(f"{pad}proc: Исключение {exc_s}")
            continue

        if isinstance(stmt, ast.With):
            _emit_python_stmts(stmt.body, out, indent)
            continue

        if isinstance(stmt, ast.Try):
            _emit_python_stmts(stmt.body, out, indent)
            continue

        if isinstance(stmt, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            # Пропускаем вложенные определения при разборе модуля, если есть исполняемый код
            continue


def _emit_python_if(stmt: ast.If, out: list[str], indent: int) -> None:
    pad = "    " * indent
    cond = _unparse(stmt.test)
    out.append(f"{pad}if {cond} {{")
    _emit_python_stmts(stmt.body, out, indent + 1)
    if stmt.orelse:
        if len(stmt.orelse) == 1 and isinstance(stmt.orelse[0], ast.If):
            out.append(f"{pad}}} else {{")
            _emit_python_if(stmt.orelse[0], out, indent + 1)
            out.append(f"{pad}}}")
        else:
            out.append(f"{pad}}} else {{")
            _emit_python_stmts(stmt.orelse, out, indent + 1)
            out.append(f"{pad}}}")
    else:
        out.append(f"{pad}}}")


def _find_python_function(
    tree: ast.Module, func_name: str
) -> ast.FunctionDef | ast.AsyncFunctionDef | None:
    def _walk(body: Sequence[ast.stmt], prefix: str = "") -> ast.FunctionDef | ast.AsyncFunctionDef | None:
        for stmt in body:
            if isinstance(stmt, (ast.FunctionDef, ast.AsyncFunctionDef)):
                full = f"{prefix}{stmt.name}" if prefix else stmt.name
                if full == func_name:
                    return stmt
            elif isinstance(stmt, ast.ClassDef):
                found = _walk(stmt.body, prefix=f"{prefix}{stmt.name}.")
                if found is not None:
                    return found
        return None

    return _walk(tree.body)


def _format_func_signature(fn: ast.FunctionDef | ast.AsyncFunctionDef) -> str:
    args_str = _unparse(fn.args)
    ret = f" -> {_unparse(fn.returns)}" if fn.returns is not None else ""
    return f"{fn.name}({args_str}){ret}"


def python_function_to_gost_flow(source: str, func_name: str | None = None) -> str:
    """Конвертировать функцию (или весь модуль) Python в редактируемый ``gost-flow``."""
    tree = ast.parse(source)
    lines: list[str] = []

    if func_name and func_name != MODULE_SCOPE_OPTION:
        fn = _find_python_function(tree, func_name)
        if fn is None:
            raise ValueError(f"Функция «{func_name}» не найдена в исходном коде Python")
        sig = _format_func_signature(fn)
        lines.append(f"start: начало // {sig}")
        _emit_python_stmts(fn.body, lines, indent=0)
    else:
        lines.append("start: начало")
        _emit_python_stmts(tree.body, lines, indent=0)

    lines.append("end: конец")
    return "\n".join(lines) + "\n"


# --------------------------------------------------------------------------
# 3. Детерминированный ортогональный Layout (ГОСТ 19.701-90)
# --------------------------------------------------------------------------

_FONT_SIZE_LOGICAL = 14
_LABEL_FONT_SIZE_LOGICAL = 12
_LINE_HEIGHT_LOGICAL = 18.0

_BASE_W = 190.0
_MIN_H = 44.0
_TERM_MIN_W = 148.0
_TERM_MIN_H = 42.0
_IO_MIN_W = 204.0
_IO_SKEW = 16.0
_CALL_STRIPE = 14.0
_DECISION_MIN_W = 176.0
_DECISION_MIN_H = 66.0
_HEX_CHAMFER = 20.0
_HEX_MIN_W = 204.0
_LOOP_CHAMFER = 14.0
_LOOP_MIN_W = 196.0
_CONN_MIN_R = 22.0
_COMMENT_MIN_W = 120.0
_COMMENT_MAX_TEXT_W = 190.0
_COMMENT_GAP = 28.0
_COMMENT_BRACKET = 12.0

_V_GAP = 26.0
_H_GAP = 36.0
_MARGIN = 26.0
_MAX_TEXT_WIDTH = 164.0
_DECISION_MAX_TEXT_W = 136.0


_FONT_CANDIDATES = (
    "C:/Windows/Fonts/arial.ttf",
    "C:/Windows/Fonts/ARIAL.TTF",
    "C:/Windows/Fonts/calibri.ttf",
    "C:/Windows/Fonts/times.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
)

_CACHED_FONT_PATH: str | None = None
_FONT_PATH_CHECKED = False


def _resolve_truetype_font_path() -> str | None:
    global _CACHED_FONT_PATH, _FONT_PATH_CHECKED
    if not _FONT_PATH_CHECKED:
        for cand in _FONT_CANDIDATES:
            if Path(cand).is_file():
                _CACHED_FONT_PATH = cand
                break
        _FONT_PATH_CHECKED = True
    return _CACHED_FONT_PATH


def _load_pil_font(size_px: int) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    font_path = _resolve_truetype_font_path()
    if font_path:
        try:
            return ImageFont.truetype(font_path, max(8, int(round(size_px))))
        except OSError:
            pass
    try:
        return ImageFont.truetype("arial.ttf", max(8, int(round(size_px))))
    except OSError:
        return ImageFont.load_default()


class _TextMeasurer:
    """Точное измерение ширины/высоты текста через тот же TrueType-шрифт, что и PNG."""

    def __init__(self) -> None:
        # Измеряем на 2x размере для высокой точности и делим на 2
        self._scale = 2.0
        self._font = _load_pil_font(int(_FONT_SIZE_LOGICAL * self._scale))
        self._label_font = _load_pil_font(int(_LABEL_FONT_SIZE_LOGICAL * self._scale))

    def text_width(self, text: str, *, is_label: bool = False) -> float:
        if not text:
            return 0.0
        font = self._label_font if is_label else self._font
        bbox = font.getbbox(text)
        return (bbox[2] - bbox[0]) / self._scale

    def wrap_text(self, text: str, max_width: float) -> tuple[list[str], float, float]:
        """Разбить текст на строки с учётом явных ``\\n`` и максимальной ширины."""
        paragraphs = text.split("\n") if text else [""]
        lines: list[str] = []
        for para in paragraphs:
            words = para.split()
            if not words:
                lines.append("")
                continue
            current = words[0]
            for word in words[1:]:
                trial = f"{current} {word}"
                if self.text_width(trial) <= max_width:
                    current = trial
                else:
                    lines.extend(self._break_long_word(current, max_width))
                    current = word
            lines.extend(self._break_long_word(current, max_width))
        if not lines:
            lines = [""]
        max_w = max((self.text_width(ln) for ln in lines), default=0.0)
        total_h = len(lines) * _LINE_HEIGHT_LOGICAL
        return lines, max_w, total_h

    def _break_long_word(self, word: str, max_width: float) -> list[str]:
        if self.text_width(word) <= max_width or len(word) <= 3:
            return [word]
        chunks: list[str] = []
        cur = ""
        for ch in word:
            if cur and self.text_width(cur + ch) > max_width:
                chunks.append(cur)
                cur = ch
            else:
                cur += ch
        if cur:
            chunks.append(cur)
        return chunks


@dataclass
class LayoutShape:
    """Геометрический примитив одного символа ГОСТ."""

    kind: str  # start | end | io | proc | call | decision | for | loop_begin | loop_end | conn | comment
    x: float
    y: float
    w: float
    h: float
    lines: list[str] = field(default_factory=list)
    extra: dict[str, Any] = field(default_factory=dict)

    def shifted(self, dx: float, dy: float) -> LayoutShape:
        return LayoutShape(
            kind=self.kind,
            x=self.x + dx,
            y=self.y + dy,
            w=self.w,
            h=self.h,
            lines=list(self.lines),
            extra=dict(self.extra),
        )


@dataclass
class LayoutSegment:
    """Ортогональный отрезок соединительной линии (x1 == x2 или y1 == y2)."""

    x1: float
    y1: float
    x2: float
    y2: float
    dashed: bool = False
    arrow_end: bool = False

    def shifted(self, dx: float, dy: float) -> LayoutSegment:
        return LayoutSegment(
            x1=self.x1 + dx,
            y1=self.y1 + dy,
            x2=self.x2 + dx,
            y2=self.y2 + dy,
            dashed=self.dashed,
            arrow_end=self.arrow_end,
        )


@dataclass
class LayoutLabel:
    """Текстовая подпись на линии потока (да, нет, значения case)."""

    x: float
    y: float
    text: str
    anchor: str = "middle"  # start | middle | end

    def shifted(self, dx: float, dy: float) -> LayoutLabel:
        return LayoutLabel(
            x=self.x + dx,
            y=self.y + dy,
            text=self.text,
            anchor=self.anchor,
        )


@dataclass
class FlowchartLayout:
    """Готовая детерминированная раскладка блок-схемы в положительных координатах."""

    width: float
    height: float
    shapes: list[LayoutShape]
    segments: list[LayoutSegment]
    labels: list[LayoutLabel]
    arrow_style: str = "gost"


@dataclass
class _SubLayout:
    """Локальная раскладка поддерева относительно центральной вертикальной оси x = 0."""

    height: float
    left_extent: float
    right_extent: float
    shapes: list[LayoutShape] = field(default_factory=list)
    segments: list[LayoutSegment] = field(default_factory=list)
    labels: list[LayoutLabel] = field(default_factory=list)
    # Якорь для прикрепления комментария к первому/основному символу
    comment_anchor_x: float = 0.0
    comment_anchor_y: float = 0.0

    def shifted(self, dx: float, dy: float) -> _SubLayout:
        return _SubLayout(
            height=self.height,
            left_extent=self.left_extent,
            right_extent=self.right_extent,
            shapes=[s.shifted(dx, dy) for s in self.shapes],
            segments=[s.shifted(dx, dy) for s in self.segments],
            labels=[lb.shifted(dx, dy) for lb in self.labels],
            comment_anchor_x=self.comment_anchor_x + dx,
            comment_anchor_y=self.comment_anchor_y + dy,
        )


class _LayoutEngine:
    def __init__(self, arrow_style: str = "gost") -> None:
        if arrow_style not in VALID_ARROW_STYLES:
            arrow_style = "gost"
        self.arrow_style = arrow_style
        self._tm = _TextMeasurer()

    def _seg(
        self,
        x1: float,
        y1: float,
        x2: float,
        y2: float,
        *,
        dashed: bool = False,
        allow_arrow: bool = True,
    ) -> LayoutSegment:
        # Гарантируем строгую ортогональность (защита от погрешностей float)
        if abs(x1 - x2) < 1e-6:
            x2 = x1
        elif abs(y1 - y2) < 1e-6:
            y2 = y1
        else:
            raise AssertionError(f"Non-orthogonal segment: ({x1},{y1}) -> ({x2},{y2})")

        arrow_end = False
        if allow_arrow and not dashed and self.arrow_style == "gost":
            # ГОСТ 19.701-90 п. 4.2.1: стрелки обязательны при движении снизу вверх или справа налево
            if (y2 < y1 - 1e-3) or (x2 < x1 - 1e-3):
                arrow_end = True
        return LayoutSegment(x1=x1, y1=y1, x2=x2, y2=y2, dashed=dashed, arrow_end=arrow_end)

    def build(self, nodes: Sequence[FlowNode]) -> FlowchartLayout:
        sub = self._layout_seq(nodes)
        min_y = min(
            [0.0]
            + [s.y for s in sub.shapes]
            + [min(seg.y1, seg.y2) for seg in sub.segments]
        )
        max_y = max(
            [sub.height]
            + [s.y + s.h for s in sub.shapes]
            + [max(seg.y1, seg.y2) for seg in sub.segments]
        )
        dx = _MARGIN + sub.left_extent
        dy = _MARGIN - min_y
        shifted = sub.shifted(dx, dy)
        total_w = sub.left_extent + sub.right_extent + 2 * _MARGIN
        total_h = (max_y - min_y) + 2 * _MARGIN
        return FlowchartLayout(
            width=math.ceil(total_w),
            height=math.ceil(total_h),
            shapes=shifted.shapes,
            segments=shifted.segments,
            labels=shifted.labels,
            arrow_style=self.arrow_style,
        )

    def _layout_seq(self, nodes: Sequence[FlowNode]) -> _SubLayout:
        if not nodes:
            # Пустое тело ветки/цикла — проходная вертикальная линия
            h = _V_GAP
            return _SubLayout(
                height=h,
                left_extent=10.0,
                right_extent=10.0,
                segments=[self._seg(0.0, 0.0, 0.0, h)],
            )

        shapes: list[LayoutShape] = []
        segments: list[LayoutSegment] = []
        labels: list[LayoutLabel] = []
        cur_y = 0.0
        left_ext = 0.0
        right_ext = 0.0
        first_anchor = (0.0, 0.0)

        for idx, node in enumerate(nodes):
            if idx > 0:
                segments.append(self._seg(0.0, cur_y, 0.0, cur_y + _V_GAP))
                cur_y += _V_GAP
            sub = self._layout_node(node)
            placed = sub.shifted(0.0, cur_y)
            if idx == 0:
                first_anchor = (placed.comment_anchor_x, placed.comment_anchor_y)
            shapes.extend(placed.shapes)
            segments.extend(placed.segments)
            labels.extend(placed.labels)
            left_ext = max(left_ext, sub.left_extent)
            right_ext = max(right_ext, sub.right_extent)
            cur_y += sub.height

        return _SubLayout(
            height=cur_y,
            left_extent=left_ext,
            right_extent=right_ext,
            shapes=shapes,
            segments=segments,
            labels=labels,
            comment_anchor_x=first_anchor[0],
            comment_anchor_y=first_anchor[1],
        )

    def _attach_comment(self, sub: _SubLayout, comment: str) -> _SubLayout:
        if not comment:
            return sub
        lines, text_w, text_h = self._tm.wrap_text(comment, _COMMENT_MAX_TEXT_W)
        cw = max(_COMMENT_MIN_W, text_w + 18.0)
        ch = max(32.0, text_h + 14.0)

        # Помещаем комментарий правее всего поддерева, чтобы не пересечь линии
        box_x = max(sub.comment_anchor_x, sub.right_extent) + _COMMENT_GAP
        ay = sub.comment_anchor_y
        box_y = max(0.0, ay - ch / 2.0)

        comment_shape = LayoutShape(
            kind="comment",
            x=box_x,
            y=box_y,
            w=cw,
            h=ch,
            lines=lines,
        )
        # Пунктирная горизонтальная линия к скобке [
        dash_y = box_y + ch / 2.0
        # Если сдвинули box_y, чтобы не вылезать выше y=0, подгоняем к anchor_y
        if abs(dash_y - ay) > 1e-3:
            box_y = ay - ch / 2.0
            comment_shape.y = box_y
            dash_y = ay

        seg = self._seg(sub.comment_anchor_x, dash_y, box_x, dash_y, dashed=True, allow_arrow=False)
        new_shapes = list(sub.shapes) + [comment_shape]
        new_segments = list(sub.segments) + [seg]
        new_right = max(sub.right_extent, box_x + cw + 4.0)
        new_height = max(sub.height, box_y + ch)
        return _SubLayout(
            height=new_height,
            left_extent=sub.left_extent,
            right_extent=new_right,
            shapes=new_shapes,
            segments=new_segments,
            labels=list(sub.labels),
            comment_anchor_x=sub.comment_anchor_x,
            comment_anchor_y=sub.comment_anchor_y,
        )

    def _layout_node(self, node: FlowNode) -> _SubLayout:
        if isinstance(node, IfNode):
            sub = self._layout_if(node)
        elif isinstance(node, ForNode):
            sub = self._layout_for(node)
        elif isinstance(node, WhileNode):
            sub = self._layout_while(node)
        elif isinstance(node, DoWhileNode):
            sub = self._layout_do_while(node)
        elif isinstance(node, SwitchNode):
            sub = self._layout_switch(node)
        else:
            sub = self._layout_simple(node)
        return self._attach_comment(sub, node.comment)

    def _layout_simple(self, node: FlowNode) -> _SubLayout:
        kind = node.kind
        if kind in ("start", "end"):
            lines, tw, th = self._tm.wrap_text(node.text, _MAX_TEXT_WIDTH)
            w = max(_TERM_MIN_W, tw + 36.0)
            h = max(_TERM_MIN_H, th + 18.0)
        elif kind == "io":
            lines, tw, th = self._tm.wrap_text(node.text, _MAX_TEXT_WIDTH - 12.0)
            w = max(_IO_MIN_W, tw + 2 * _IO_SKEW + 24.0)
            h = max(_MIN_H, th + 18.0)
        elif kind == "call":
            lines, tw, th = self._tm.wrap_text(node.text, _MAX_TEXT_WIDTH - 2 * _CALL_STRIPE)
            w = max(_BASE_W, tw + 2 * _CALL_STRIPE + 24.0)
            h = max(_MIN_H, th + 18.0)
        elif kind == "conn":
            lines, tw, th = self._tm.wrap_text(node.text, 60.0)
            r = max(_CONN_MIN_R, math.hypot(tw / 2.0, th / 2.0) + 8.0)
            w = h = r * 2.0
        else:  # proc
            lines, tw, th = self._tm.wrap_text(node.text, _MAX_TEXT_WIDTH)
            w = max(_BASE_W, tw + 24.0)
            h = max(_MIN_H, th + 18.0)

        shape = LayoutShape(
            kind=kind,
            x=-w / 2.0,
            y=0.0,
            w=w,
            h=h,
            lines=lines,
        )
        # Для параллелограмма правый край на середине высоты равен w/2 - IO_SKEW/2
        anchor_x = (w / 2.0 - _IO_SKEW / 2.0) if kind == "io" else (w / 2.0)
        return _SubLayout(
            height=h,
            left_extent=w / 2.0,
            right_extent=w / 2.0,
            shapes=[shape],
            comment_anchor_x=anchor_x,
            comment_anchor_y=h / 2.0,
        )

    def _make_decision_shape(self, text: str) -> LayoutShape:
        lines, tw, th = self._tm.wrap_text(text, _DECISION_MAX_TEXT_W)
        # Строгое условие вписывания текстового прямоугольника внутрь ромба:
        # |x|/(w/2) + |y|/(h/2) <= 1 => w >= 2*tw + запас, h >= 2*th + запас
        w = max(_DECISION_MIN_W, tw * 2.0 + 36.0)
        h = max(_DECISION_MIN_H, th * 2.0 + 26.0)
        return LayoutShape(kind="decision", x=-w / 2.0, y=0.0, w=w, h=h, lines=lines)

    def _layout_if(self, node: IfNode) -> _SubLayout:
        diamond = self._make_decision_shape(node.text)
        dw, dh = diamond.w, diamond.h
        cy = dh / 2.0
        yes_sub = self._layout_seq(node.yes_body)

        shapes: list[LayoutShape] = [diamond]
        segments: list[LayoutSegment] = []
        labels: list[LayoutLabel] = []

        if node.no_body is None:
            # Неполное ветвление (refs/блоксхемы.pdf стр. 3, пример 3):
            # «да» вниз из нижней вершины, «нет» из правой вершины вправо → обход тела → возврат на ось
            body_y = dh + _V_GAP
            placed_yes = yes_sub.shifted(0.0, body_y)
            shapes.extend(placed_yes.shapes)
            segments.extend(placed_yes.segments)
            labels.extend(placed_yes.labels)

            # Линия «да» вниз
            segments.append(self._seg(0.0, dh, 0.0, body_y))
            labels.append(LayoutLabel(x=-8.0, y=dh + _V_GAP * 0.55, text="да", anchor="end"))

            # Обход «нет» справа
            bypass_x = max(dw / 2.0 + 44.0, yes_sub.right_extent + _H_GAP)
            merge_y = body_y + yes_sub.height + _V_GAP

            segments.append(self._seg(dw / 2.0, cy, bypass_x, cy))
            labels.append(
                LayoutLabel(x=(dw / 2.0 + bypass_x) / 2.0, y=cy - 6.0, text="нет", anchor="middle")
            )
            segments.append(self._seg(bypass_x, cy, bypass_x, merge_y))
            segments.append(self._seg(0.0, body_y + yes_sub.height, 0.0, merge_y))
            # Горизонтальный возврат справа налево (со стрелкой в режиме "gost")
            segments.append(self._seg(bypass_x, merge_y, 0.0, merge_y))

            return _SubLayout(
                height=merge_y,
                left_extent=max(dw / 2.0, yes_sub.left_extent),
                right_extent=max(dw / 2.0, yes_sub.right_extent, bypass_x + 8.0),
                shapes=shapes,
                segments=segments,
                labels=labels,
                comment_anchor_x=dw / 2.0,
                comment_anchor_y=cy,
            )

        # Полное ветвление (refs/блоксхемы.pdf стр. 3, пример 2):
        # «нет» влево из левой вершины, «да» вправо из правой вершины
        no_sub = self._layout_seq(node.no_body)

        no_axis_x = -max(dw / 2.0 + 44.0, _H_GAP / 2.0 + no_sub.right_extent, dw / 2.0 + 18.0 + no_sub.right_extent * 0.5)
        yes_axis_x = max(dw / 2.0 + 44.0, _H_GAP / 2.0 + yes_sub.left_extent, dw / 2.0 + 18.0 + yes_sub.left_extent * 0.5)
        # Гарантируем, что левая и правая ветки никогда не пересекутся между собой и с центральной осью
        no_axis_x = min(no_axis_x, -(no_sub.right_extent + _H_GAP * 0.5))
        yes_axis_x = max(yes_axis_x, yes_sub.left_extent + _H_GAP * 0.5)

        branch_y = dh + _V_GAP
        placed_no = no_sub.shifted(no_axis_x, branch_y)
        placed_yes = yes_sub.shifted(yes_axis_x, branch_y)
        shapes.extend(placed_no.shapes)
        segments.extend(placed_no.segments)
        labels.extend(placed_no.labels)
        shapes.extend(placed_yes.shapes)
        segments.extend(placed_yes.segments)
        labels.extend(placed_yes.labels)

        # Ветка «нет» (влево от левой вершины ромба)
        segments.append(self._seg(-dw / 2.0, cy, no_axis_x, cy, allow_arrow=False))
        segments.append(self._seg(no_axis_x, cy, no_axis_x, branch_y))
        labels.append(
            LayoutLabel(x=(-dw / 2.0 + no_axis_x) / 2.0, y=cy - 6.0, text="нет", anchor="middle")
        )

        # Ветка «да» (вправо от правой вершины ромба)
        segments.append(self._seg(dw / 2.0, cy, yes_axis_x, cy, allow_arrow=False))
        segments.append(self._seg(yes_axis_x, cy, yes_axis_x, branch_y))
        labels.append(
            LayoutLabel(x=(dw / 2.0 + yes_axis_x) / 2.0, y=cy - 6.0, text="да", anchor="middle")
        )

        # Схождение снизу на общую центральную ось
        no_end_y = branch_y + no_sub.height
        yes_end_y = branch_y + yes_sub.height
        merge_y = max(no_end_y, yes_end_y) + _V_GAP

        segments.append(self._seg(no_axis_x, no_end_y, no_axis_x, merge_y))
        segments.append(self._seg(no_axis_x, merge_y, 0.0, merge_y, allow_arrow=False))
        segments.append(self._seg(yes_axis_x, yes_end_y, yes_axis_x, merge_y))
        segments.append(self._seg(yes_axis_x, merge_y, 0.0, merge_y, allow_arrow=False))

        left_ext = max(dw / 2.0, abs(no_axis_x) + no_sub.left_extent)
        right_ext = max(dw / 2.0, yes_axis_x + yes_sub.right_extent)
        return _SubLayout(
            height=merge_y,
            left_extent=left_ext,
            right_extent=right_ext,
            shapes=shapes,
            segments=segments,
            labels=labels,
            comment_anchor_x=dw / 2.0,
            comment_anchor_y=cy,
        )

    def _layout_for(self, node: ForNode) -> _SubLayout:
        # Счётный цикл for (refs/блоксхемы.pdf стр. 4, пример 4)
        lines, tw, th = self._tm.wrap_text(node.text, _MAX_TEXT_WIDTH - 12.0)
        hw = max(_HEX_MIN_W, tw + 2 * _HEX_CHAMFER + 24.0)
        hh = max(_MIN_H, th + 18.0)
        cy = hh / 2.0

        hex_shape = LayoutShape(kind="for", x=-hw / 2.0, y=0.0, w=hw, h=hh, lines=lines)
        body_sub = self._layout_seq(node.body)
        body_y = hh + _V_GAP
        placed_body = body_sub.shifted(0.0, body_y)

        shapes: list[LayoutShape] = [hex_shape] + placed_body.shapes
        segments: list[LayoutSegment] = list(placed_body.segments)
        labels: list[LayoutLabel] = list(placed_body.labels)

        # Вход в тело снизу шестиугольника
        segments.append(self._seg(0.0, hh, 0.0, body_y))

        # Обратная ветка цикла (влево → вверх → вправо в левую вершину шестиугольника)
        ret_y = body_y + body_sub.height + _V_GAP * 0.85
        left_bus_x = -max(hw / 2.0 + _H_GAP, body_sub.left_extent + _H_GAP)

        segments.append(self._seg(0.0, body_y + body_sub.height, 0.0, ret_y))
        segments.append(self._seg(0.0, ret_y, left_bus_x, ret_y, allow_arrow=False))
        segments.append(self._seg(left_bus_x, ret_y, left_bus_x, cy))  # снизу вверх (стрелка в "gost")
        segments.append(self._seg(left_bus_x, cy, -hw / 2.0, cy))  # слева направо в левую вершину

        # Выход из цикла (из правой вершины вправо → вниз НИЖЕ ret_y → влево на ось)
        exit_y = ret_y + _V_GAP
        right_bus_x = max(hw / 2.0 + _H_GAP, body_sub.right_extent + _H_GAP)

        segments.append(self._seg(hw / 2.0, cy, right_bus_x, cy))
        segments.append(self._seg(right_bus_x, cy, right_bus_x, exit_y))
        segments.append(self._seg(right_bus_x, exit_y, 0.0, exit_y))  # справа налево (стрелка в "gost")

        return _SubLayout(
            height=exit_y,
            left_extent=abs(left_bus_x) + 8.0,
            right_extent=right_bus_x + 8.0,
            shapes=shapes,
            segments=segments,
            labels=labels,
            comment_anchor_x=hw / 2.0,
            comment_anchor_y=cy,
        )

    def _make_loop_bound_shape(self, kind: str, text_lines_in: Sequence[str]) -> LayoutShape:
        wrapped: list[str] = []
        max_w = 0.0
        for part in text_lines_in:
            if not part:
                continue
            lns, tw, _ = self._tm.wrap_text(part, _MAX_TEXT_WIDTH - 10.0)
            wrapped.extend(lns)
            max_w = max(max_w, tw)
        if not wrapped:
            wrapped = [""]
        w = max(_LOOP_MIN_W, max_w + 2 * _LOOP_CHAMFER + 20.0)
        h = max(_MIN_H, len(wrapped) * _LINE_HEIGHT_LOGICAL + 18.0)
        return LayoutShape(kind=kind, x=-w / 2.0, y=0.0, w=w, h=h, lines=wrapped)

    def _layout_while(self, node: WhileNode) -> _SubLayout:
        # Цикл с предусловием (refs/блоксхемы.pdf стр. 4, пример 5)
        top_shape = self._make_loop_bound_shape("loop_begin", [node.text, node.loop_name])
        bot_shape = self._make_loop_bound_shape("loop_end", [node.loop_name])
        return self._stack_loop_bounds(top_shape, node.body, bot_shape)

    def _layout_do_while(self, node: DoWhileNode) -> _SubLayout:
        # Цикл с постусловием (refs/блоксхемы.pdf стр. 4, пример 6)
        top_shape = self._make_loop_bound_shape("loop_begin", [node.loop_name])
        bot_shape = self._make_loop_bound_shape("loop_end", [node.text, node.loop_name])
        return self._stack_loop_bounds(top_shape, node.body, bot_shape)

    def _stack_loop_bounds(
        self,
        top_shape: LayoutShape,
        body_nodes: Sequence[FlowNode],
        bot_shape: LayoutShape,
    ) -> _SubLayout:
        # Согласуем ширину парных границ цикла
        pair_w = max(top_shape.w, bot_shape.w)
        top_shape.w = pair_w
        top_shape.x = -pair_w / 2.0
        bot_shape.w = pair_w
        bot_shape.x = -pair_w / 2.0

        body_sub = self._layout_seq(body_nodes)
        body_y = top_shape.h + _V_GAP
        placed_body = body_sub.shifted(0.0, body_y)
        bot_y = body_y + body_sub.height + _V_GAP
        placed_bot = bot_shape.shifted(0.0, bot_y)

        shapes = [top_shape] + placed_body.shapes + [placed_bot]
        segments = (
            [self._seg(0.0, top_shape.h, 0.0, body_y)]
            + placed_body.segments
            + [self._seg(0.0, body_y + body_sub.height, 0.0, bot_y)]
        )
        return _SubLayout(
            height=bot_y + bot_shape.h,
            left_extent=max(pair_w / 2.0, body_sub.left_extent),
            right_extent=max(pair_w / 2.0, body_sub.right_extent),
            shapes=shapes,
            segments=segments,
            labels=list(placed_body.labels),
            comment_anchor_x=pair_w / 2.0,
            comment_anchor_y=top_shape.h / 2.0,
        )

    def _layout_switch(self, node: SwitchNode) -> _SubLayout:
        # Горизонтальный веер веток (подписи case над вертикальными входами, схождение снизу)
        diamond = self._make_decision_shape(node.text)
        dw, dh = diamond.w, diamond.h

        branch_subs = [self._layout_seq(c.body) for c in node.cases]
        label_widths = [self._tm.text_width(c.label, is_label=True) + 12.0 for c in node.cases]

        # Рассчитываем горизонтальные координаты осей веток слева направо
        axes: list[float] = []
        cursor_x = 0.0
        for idx, sub in enumerate(branch_subs):
            left_pad = max(sub.left_extent, label_widths[idx] / 2.0)
            right_pad = max(sub.right_extent, label_widths[idx] / 2.0)
            if idx == 0:
                axis_x = left_pad
            else:
                axis_x = cursor_x + _H_GAP + left_pad
            axes.append(axis_x)
            cursor_x = axis_x + right_pad

        # Центрируем веер по x = 0
        total_span = cursor_x
        center_shift = total_span / 2.0
        axes = [ax - center_shift for ax in axes]

        shapes: list[LayoutShape] = [diamond]
        segments: list[LayoutSegment] = []
        labels: list[LayoutLabel] = []

        bus_y = dh + _V_GAP * 0.7
        branch_y = bus_y + _V_GAP + 12.0  # запас под подписи case

        # Спуск из нижней вершины ромба на распределительную шину
        segments.append(self._seg(0.0, dh, 0.0, bus_y))
        bus_left = min(0.0, axes[0])
        bus_right = max(0.0, axes[-1])
        if bus_left < 0.0:
            segments.append(self._seg(0.0, bus_y, bus_left, bus_y, allow_arrow=False))
        if bus_right > 0.0:
            segments.append(self._seg(0.0, bus_y, bus_right, bus_y, allow_arrow=False))

        max_end_y = branch_y
        for case, sub, ax in zip(node.cases, branch_subs, axes):
            placed = sub.shifted(ax, branch_y)
            shapes.extend(placed.shapes)
            segments.extend(placed.segments)
            labels.extend(placed.labels)
            # Вход в ветку сверху
            segments.append(self._seg(ax, bus_y, ax, branch_y))
            labels.append(LayoutLabel(x=ax + 5.0, y=bus_y + 18.0, text=case.label, anchor="start"))
            max_end_y = max(max_end_y, branch_y + sub.height)

        merge_y = max_end_y + _V_GAP
        for sub, ax in zip(branch_subs, axes):
            segments.append(self._seg(ax, branch_y + sub.height, ax, merge_y))

        if bus_left < 0.0:
            segments.append(self._seg(bus_left, merge_y, 0.0, merge_y, allow_arrow=False))
        if bus_right > 0.0:
            segments.append(self._seg(bus_right, merge_y, 0.0, merge_y, allow_arrow=False))

        left_ext = max(
            dw / 2.0,
            max(
                (abs(ax) + max(sub.left_extent, lw / 2.0) for ax, sub, lw in zip(axes, branch_subs, label_widths)),
                default=0.0,
            ),
        )
        right_ext = max(
            dw / 2.0,
            max(
                (ax + max(sub.right_extent, lw) for ax, sub, lw in zip(axes, branch_subs, label_widths)),
                default=0.0,
            ),
        )

        return _SubLayout(
            height=merge_y,
            left_extent=left_ext,
            right_extent=right_ext,
            shapes=shapes,
            segments=segments,
            labels=labels,
            comment_anchor_x=dw / 2.0,
            comment_anchor_y=dh / 2.0,
        )


def compute_flowchart_layout(
    source_or_nodes: str | Sequence[FlowNode],
    *,
    arrow_style: str = "gost",
) -> FlowchartLayout:
    """Построить детерминированную ортогональную раскладку ``FlowchartLayout``."""
    nodes = parse_gost_flow(source_or_nodes) if isinstance(source_or_nodes, str) else list(source_or_nodes)
    return _LayoutEngine(arrow_style=arrow_style).build(nodes)


# --------------------------------------------------------------------------
# 4. Рендеринг SVG 1.1 и 300 DPI PNG (Pillow + TrueType + 2x supersampling)
# --------------------------------------------------------------------------

_STROKE_LOGICAL = 1.6
_ARROW_LEN = 9.0
_ARROW_HALF_W = 4.0


def _shape_polygon_points(shape: LayoutShape) -> list[tuple[float, float]] | None:
    x, y, w, h = shape.x, shape.y, shape.w, shape.h
    if shape.kind == "io":
        sk = _IO_SKEW
        return [(x + sk, y), (x + w, y), (x + w - sk, y + h), (x, y + h)]
    if shape.kind == "decision":
        return [(x + w / 2.0, y), (x + w, y + h / 2.0), (x + w / 2.0, y + h), (x, y + h / 2.0)]
    if shape.kind == "for":
        c = _HEX_CHAMFER
        return [
            (x + c, y),
            (x + w - c, y),
            (x + w, y + h / 2.0),
            (x + w - c, y + h),
            (x + c, y + h),
            (x, y + h / 2.0),
        ]
    if shape.kind == "loop_begin":
        c = _LOOP_CHAMFER
        return [(x + c, y), (x + w - c, y), (x + w, y + c), (x + w, y + h), (x, y + h), (x, y + c)]
    if shape.kind == "loop_end":
        c = _LOOP_CHAMFER
        return [(x, y), (x + w, y), (x + w, y + h - c), (x + w - c, y + h), (x + c, y + h), (x, y + h - c)]
    return None


def _arrow_triangle(seg: LayoutSegment) -> list[tuple[float, float]]:
    dx = seg.x2 - seg.x1
    dy = seg.y2 - seg.y1
    length = math.hypot(dx, dy)
    if length < 1e-6:
        return []
    ux, uy = dx / length, dy / length
    px, py = -uy, ux
    tip = (seg.x2, seg.y2)
    base_x = seg.x2 - ux * _ARROW_LEN
    base_y = seg.y2 - uy * _ARROW_LEN
    p1 = (base_x + px * _ARROW_HALF_W, base_y + py * _ARROW_HALF_W)
    p2 = (base_x - px * _ARROW_HALF_W, base_y - py * _ARROW_HALF_W)
    return [tip, p1, p2]


def _ensure_layout(
    source_or_layout: str | FlowchartLayout | Sequence[FlowNode],
    arrow_style: str,
) -> FlowchartLayout:
    if isinstance(source_or_layout, FlowchartLayout):
        return source_or_layout
    return compute_flowchart_layout(source_or_layout, arrow_style=arrow_style)


def render_flowchart_svg(
    source_or_layout: str | FlowchartLayout | Sequence[FlowNode],
    *,
    arrow_style: str = "gost",
) -> str:
    """Сгенерировать чистый векторный SVG 1.1 (ч/б ГОСТ 19.701-90, кириллица UTF-8)."""
    layout = _ensure_layout(source_or_layout, arrow_style)
    w = int(layout.width)
    h = int(layout.height)

    parts: list[str] = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        (
            f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" '
            f'viewBox="0 0 {w} {h}">'
        ),
        f'  <rect x="0" y="0" width="{w}" height="{h}" fill="#FFFFFF"/>',
        '  <g stroke="#000000" fill="none" stroke-linejoin="miter" stroke-linecap="square">',
    ]

    # 1. Линии потока и пунктиры комментариев
    for seg in layout.segments:
        dash_attr = ' stroke-dasharray="5,4"' if seg.dashed else ""
        parts.append(
            f'    <line x1="{seg.x1:.2f}" y1="{seg.y1:.2f}" '
            f'x2="{seg.x2:.2f}" y2="{seg.y2:.2f}" '
            f'stroke-width="{_STROKE_LOGICAL:.2f}"{dash_attr}/>'
        )
        if seg.arrow_end:
            tri = _arrow_triangle(seg)
            if tri:
                pts = " ".join(f"{px:.2f},{py:.2f}" for px, py in tri)
                parts.append(f'    <polygon points="{pts}" fill="#000000" stroke="none"/>')
    parts.append("  </g>")

    # 2. Блоки символов ГОСТ
    parts.append('  <g stroke="#000000" stroke-width="1.60" fill="#FFFFFF">')
    for shape in layout.shapes:
        x, y, sw, sh = shape.x, shape.y, shape.w, shape.h
        if shape.kind in ("start", "end"):
            rx = sh / 2.0
            parts.append(
                f'    <rect x="{x:.2f}" y="{y:.2f}" width="{sw:.2f}" height="{sh:.2f}" '
                f'rx="{rx:.2f}" ry="{rx:.2f}"/>'
            )
        elif shape.kind == "proc":
            parts.append(
                f'    <rect x="{x:.2f}" y="{y:.2f}" width="{sw:.2f}" height="{sh:.2f}"/>'
            )
        elif shape.kind == "call":
            parts.append(
                f'    <rect x="{x:.2f}" y="{y:.2f}" width="{sw:.2f}" height="{sh:.2f}"/>'
            )
            parts.append(
                f'    <line x1="{x + _CALL_STRIPE:.2f}" y1="{y:.2f}" '
                f'x2="{x + _CALL_STRIPE:.2f}" y2="{y + sh:.2f}"/>'
            )
            parts.append(
                f'    <line x1="{x + sw - _CALL_STRIPE:.2f}" y1="{y:.2f}" '
                f'x2="{x + sw - _CALL_STRIPE:.2f}" y2="{y + sh:.2f}"/>'
            )
        elif shape.kind == "conn":
            r = sw / 2.0
            parts.append(
                f'    <circle cx="{x + r:.2f}" cy="{y + r:.2f}" r="{r:.2f}"/>'
            )
        elif shape.kind == "comment":
            # Открытая квадратная скобка `[`
            b = _COMMENT_BRACKET
            d = (
                f"M {x + b:.2f} {y:.2f} L {x:.2f} {y:.2f} "
                f"L {x:.2f} {y + sh:.2f} L {x + b:.2f} {y + sh:.2f}"
            )
            parts.append(f'    <path d="{d}" fill="none"/>')
        else:
            poly = _shape_polygon_points(shape)
            if poly:
                pts = " ".join(f"{px:.2f},{py:.2f}" for px, py in poly)
                parts.append(f'    <polygon points="{pts}"/>')
    parts.append("  </g>")

    # 3. Текст внутри блоков
    parts.append(
        '  <g fill="#000000" font-family="Arial, Liberation Sans, DejaVu Sans, sans-serif" '
        f'font-size="{_FONT_SIZE_LOGICAL}">'
    )
    for shape in layout.shapes:
        if not shape.lines:
            continue
        total_text_h = len(shape.lines) * _LINE_HEIGHT_LOGICAL
        start_y = shape.y + (shape.h - total_text_h) / 2.0 + _LINE_HEIGHT_LOGICAL * 0.78
        if shape.kind == "comment":
            tx = shape.x + 8.0
            anchor = "start"
        else:
            tx = shape.x + shape.w / 2.0
            anchor = "middle"
        for idx, line in enumerate(shape.lines):
            ly = start_y + idx * _LINE_HEIGHT_LOGICAL
            parts.append(
                f'    <text x="{tx:.2f}" y="{ly:.2f}" text-anchor="{anchor}">'
                f"{xml_escape(line)}</text>"
            )
    parts.append("  </g>")

    # 4. Подписи на линиях (да / нет / case)
    if layout.labels:
        parts.append(
            '  <g fill="#000000" font-family="Arial, Liberation Sans, DejaVu Sans, sans-serif" '
            f'font-size="{_LABEL_FONT_SIZE_LOGICAL}">'
        )
        for lb in layout.labels:
            parts.append(
                f'    <text x="{lb.x:.2f}" y="{lb.y:.2f}" text-anchor="{lb.anchor}">'
                f"{xml_escape(lb.text)}</text>"
            )
        parts.append("  </g>")

    parts.append("</svg>")
    return "\n".join(parts) + "\n"


def _draw_dashed_line(
    draw: ImageDraw.ImageDraw,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    *,
    dash_px: float,
    gap_px: float,
    width: int,
) -> None:
    dx = x2 - x1
    dy = y2 - y1
    dist = math.hypot(dx, dy)
    if dist < 1e-3:
        return
    ux, uy = dx / dist, dy / dist
    pos = 0.0
    while pos < dist:
        end = min(pos + dash_px, dist)
        draw.line(
            [(x1 + ux * pos, y1 + uy * pos), (x1 + ux * end, y1 + uy * end)],
            fill=(0, 0, 0),
            width=width,
        )
        pos += dash_px + gap_px


def _draw_polyline_closed(
    draw: ImageDraw.ImageDraw,
    pts: Sequence[tuple[float, float]],
    *,
    width: int,
) -> None:
    draw.polygon(list(pts), fill=(255, 255, 255))
    n = len(pts)
    for idx in range(n):
        p1 = pts[idx]
        p2 = pts[(idx + 1) % n]
        draw.line([p1, p2], fill=(0, 0, 0), width=width)
        # Сглаживаем углы соединением вершин
        r = max(1, width // 2)
        draw.ellipse([p1[0] - r, p1[1] - r, p1[0] + r, p1[1] + r], fill=(0, 0, 0))


def render_flowchart_png(
    source_or_layout: str | FlowchartLayout | Sequence[FlowNode],
    *,
    arrow_style: str = "gost",
    dpi: int = 300,
    output_path: Path | str | None = None,
) -> bytes:
    """Отрендерить блок-схему в чёткий PNG (по умолчанию 300 DPI) через Pillow + Arial (2x SSAA)."""
    layout = _ensure_layout(source_or_layout, arrow_style)
    dpi = max(72, int(dpi))
    base_scale = dpi / 96.0
    ss = 2  # 2x supersampling для идеальной чёткости линий и кириллицы
    scale = base_scale * ss

    target_w = max(1, int(round(layout.width * base_scale)))
    target_h = max(1, int(round(layout.height * base_scale)))
    canvas_w = target_w * ss
    canvas_h = target_h * ss

    img = Image.new("RGB", (canvas_w, canvas_h), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    stroke_px = max(2, int(round(_STROKE_LOGICAL * scale)))
    font = _load_pil_font(int(round(_FONT_SIZE_LOGICAL * scale)))
    label_font = _load_pil_font(int(round(_LABEL_FONT_SIZE_LOGICAL * scale)))

    def sx(v: float) -> float:
        return v * scale

    # 1. Соединительные линии и стрелки
    for seg in layout.segments:
        p1 = (sx(seg.x1), sx(seg.y1))
        p2 = (sx(seg.x2), sx(seg.y2))
        if seg.dashed:
            _draw_dashed_line(
                draw,
                p1[0],
                p1[1],
                p2[0],
                p2[1],
                dash_px=sx(5.0),
                gap_px=sx(4.0),
                width=stroke_px,
            )
        else:
            draw.line([p1, p2], fill=(0, 0, 0), width=stroke_px)
            # Закругляем стык углов
            r = max(1, stroke_px // 2)
            draw.ellipse([p1[0] - r, p1[1] - r, p1[0] + r, p1[1] + r], fill=(0, 0, 0))
            draw.ellipse([p2[0] - r, p2[1] - r, p2[0] + r, p2[1] + r], fill=(0, 0, 0))
        if seg.arrow_end:
            tri = _arrow_triangle(seg)
            if tri:
                draw.polygon([(sx(px), sx(py)) for px, py in tri], fill=(0, 0, 0))

    # 2. Символы ГОСТ 19.701-90
    for shape in layout.shapes:
        x0, y0 = sx(shape.x), sx(shape.y)
        x1, y1 = sx(shape.x + shape.w), sx(shape.y + shape.h)
        if shape.kind in ("start", "end"):
            radius = (y1 - y0) / 2.0
            draw.rounded_rectangle(
                [x0, y0, x1, y1],
                radius=radius,
                fill=(255, 255, 255),
                outline=(0, 0, 0),
                width=stroke_px,
            )
        elif shape.kind == "proc":
            draw.rectangle(
                [x0, y0, x1, y1],
                fill=(255, 255, 255),
                outline=(0, 0, 0),
                width=stroke_px,
            )
        elif shape.kind == "call":
            draw.rectangle(
                [x0, y0, x1, y1],
                fill=(255, 255, 255),
                outline=(0, 0, 0),
                width=stroke_px,
            )
            st = sx(_CALL_STRIPE)
            draw.line([(x0 + st, y0), (x0 + st, y1)], fill=(0, 0, 0), width=stroke_px)
            draw.line([(x1 - st, y0), (x1 - st, y1)], fill=(0, 0, 0), width=stroke_px)
        elif shape.kind == "conn":
            draw.ellipse(
                [x0, y0, x1, y1],
                fill=(255, 255, 255),
                outline=(0, 0, 0),
                width=stroke_px,
            )
        elif shape.kind == "comment":
            b = sx(_COMMENT_BRACKET)
            draw.line([(x0 + b, y0), (x0, y0)], fill=(0, 0, 0), width=stroke_px)
            draw.line([(x0, y0), (x0, y1)], fill=(0, 0, 0), width=stroke_px)
            draw.line([(x0, y1), (x0 + b, y1)], fill=(0, 0, 0), width=stroke_px)
        else:
            poly = _shape_polygon_points(shape)
            if poly:
                _draw_polyline_closed(
                    draw,
                    [(sx(px), sx(py)) for px, py in poly],
                    width=stroke_px,
                )

    # 3. Текст внутри блоков
    line_h_px = sx(_LINE_HEIGHT_LOGICAL)
    for shape in layout.shapes:
        if not shape.lines:
            continue
        total_h = len(shape.lines) * line_h_px
        top_y = sx(shape.y) + (sx(shape.h) - total_h) / 2.0
        for idx, line in enumerate(shape.lines):
            if not line:
                continue
            bbox = draw.textbbox((0, 0), line, font=font)
            tw = bbox[2] - bbox[0]
            th = bbox[3] - bbox[1]
            if shape.kind == "comment":
                tx = sx(shape.x + 8.0) - bbox[0]
            else:
                tx = sx(shape.x + shape.w / 2.0) - tw / 2.0 - bbox[0]
            ty = top_y + idx * line_h_px + (line_h_px - th) / 2.0 - bbox[1]
            draw.text((tx, ty), line, fill=(0, 0, 0), font=font)

    # 4. Подписи на линиях (да / нет / case)
    for lb in layout.labels:
        bbox = draw.textbbox((0, 0), lb.text, font=label_font)
        tw = bbox[2] - bbox[0]
        th = bbox[3] - bbox[1]
        lx = sx(lb.x)
        ly = sx(lb.y) - th - bbox[1]
        if lb.anchor == "middle":
            tx = lx - tw / 2.0 - bbox[0]
        elif lb.anchor == "end":
            tx = lx - tw - bbox[0]
        else:
            tx = lx - bbox[0]
        draw.text((tx, ly), lb.text, fill=(0, 0, 0), font=label_font)

    # Downscale 2x -> 1x (LANCZOS)
    final_img = img.resize((target_w, target_h), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    final_img.save(buf, format="PNG", dpi=(dpi, dpi))
    png_bytes = buf.getvalue()

    if output_path is not None:
        out = Path(output_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_bytes(png_bytes)
    return png_bytes
