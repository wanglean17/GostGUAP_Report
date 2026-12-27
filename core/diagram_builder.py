"""Офлайн-генератор UML-диаграмм классов (Python AST) и ER-диаграмм (SQL CREATE TABLE).

Headless-модуль (строго без PySide6 и без внешних сетевых/graphviz зависимостей):
- Парсер Python AST → классы, наследование, атрибуты, методы, связи ассоциации/композиции.
- Парсер SQL DDL (CREATE TABLE / ALTER TABLE) → таблицы, PK/FK/NOT NULL/UNIQUE, связи 1..*.
- Академический рендер PNG 300 DPI на базе Pillow в едином стиле ГОСТ/ГУАП.
"""

from __future__ import annotations

import ast
from dataclasses import dataclass, field
import io
import math
from pathlib import Path
import re
from typing import Iterable, Sequence

from PIL import Image, ImageDraw, ImageFont

# ---------------------------------------------------------------------------
# Константы и шрифты
# ---------------------------------------------------------------------------

DEFAULT_DPI = 300
_SCALE = 3.0  # логические px -> пиксели 300 DPI (чёткая академическая графика)

_FONT_REGULAR_CANDIDATES: tuple[str, ...] = (
    r"C:\Windows\Fonts\times.ttf",
    r"C:\Windows\Fonts\arial.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
)
_FONT_BOLD_CANDIDATES: tuple[str, ...] = (
    r"C:\Windows\Fonts\timesbd.ttf",
    r"C:\Windows\Fonts\arialbd.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
)
_FONT_ITALIC_CANDIDATES: tuple[str, ...] = (
    r"C:\Windows\Fonts\timesi.ttf",
    r"C:\Windows\Fonts\ariali.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Italic.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf",
)

_COLLECTION_NAMES = frozenset(
    {"list", "List", "set", "Set", "frozenset", "FrozenSet", "tuple", "Tuple", "Sequence", "Iterable", "Collection", "dict", "Dict", "Mapping"}
)
_OPTIONAL_NAMES = frozenset({"Optional", "Union"})


class DiagramParseError(ValueError):
    """Ошибка разбора исходного Python/SQL кода для построения диаграммы."""


def _find_font_path(candidates: Sequence[str]) -> str | None:
    for cand in candidates:
        if Path(cand).is_file():
            return cand
    return None


def _load_font(size_px: int, *, bold: bool = False, italic: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    cands = (
        _FONT_BOLD_CANDIDATES
        if bold
        else (_FONT_ITALIC_CANDIDATES if italic else _FONT_REGULAR_CANDIDATES)
    )
    path = _find_font_path(cands) or _find_font_path(_FONT_REGULAR_CANDIDATES)
    sz = max(9, int(round(size_px)))
    if path:
        try:
            return ImageFont.truetype(path, sz)
        except OSError:
            pass
    try:
        return ImageFont.truetype("arial.ttf", sz)
    except OSError:
        return ImageFont.load_default()


# ---------------------------------------------------------------------------
# Модели UML-диаграммы классов
# ---------------------------------------------------------------------------


@dataclass
class UmlMember:
    """Атрибут или метод класса UML."""

    name: str
    visibility: str = "+"  # "+" public | "#" protected | "-" private
    type_hint: str = ""
    params: str = ""  # только для методов
    is_method: bool = False

    def format_label(self, *, show_types: bool = True) -> str:
        if self.is_method:
            ret = f": {self.type_hint}" if (show_types and self.type_hint) else ""
            return f"{self.visibility} {self.name}({self.params}){ret}"
        t = f": {self.type_hint}" if (show_types and self.type_hint) else ""
        return f"{self.visibility} {self.name}{t}"


@dataclass
class UmlClass:
    """Описание класса UML."""

    name: str
    bases: list[str] = field(default_factory=list)
    stereotype: str = ""
    attributes: list[UmlMember] = field(default_factory=list)
    methods: list[UmlMember] = field(default_factory=list)


@dataclass
class UmlRelation:
    """Связь между классами UML."""

    source: str
    target: str
    kind: str  # "inheritance" | "composition" | "association"
    label: str = ""
    multiplicity: str = ""


@dataclass
class UmlDiagram:
    """Модель UML-диаграммы классов."""

    classes: list[UmlClass] = field(default_factory=list)
    relations: list[UmlRelation] = field(default_factory=list)
    title: str = ""


@dataclass
class UmlRenderOptions:
    """Параметры рендеринга UML-диаграммы."""

    show_private: bool = False
    show_dunder: bool = False
    show_types: bool = True
    max_members: int = 14
    dpi: int = DEFAULT_DPI
    shaded_header: bool = True


# ---------------------------------------------------------------------------
# Модели ER-диаграммы
# ---------------------------------------------------------------------------


@dataclass
class ErColumn:
    """Столбец таблицы БД в ER-диаграмме."""

    name: str
    data_type: str
    is_pk: bool = False
    is_fk: bool = False
    not_null: bool = False
    is_unique: bool = False

    def format_badges(self) -> str:
        tags: list[str] = []
        if self.is_pk:
            tags.append("PK")
        if self.is_fk:
            tags.append("FK")
        return ",".join(tags)

    def format_constraints(self) -> str:
        tags: list[str] = []
        if self.not_null and not self.is_pk:
            tags.append("NN")
        if self.is_unique and not self.is_pk:
            tags.append("UQ")
        return " ".join(tags)


@dataclass
class ErTable:
    """Таблица реляционной БД."""

    name: str
    columns: list[ErColumn] = field(default_factory=list)


@dataclass
class ErRelation:
    """Связь внешнего ключа между таблицами (child FK -> parent PK)."""

    source_table: str  # таблица с FK (сторона *)
    source_column: str
    target_table: str  # родительская таблица (сторона 1)
    target_column: str = ""
    cardinality: str = "1..*"


@dataclass
class ErDiagram:
    """Модель ER-диаграммы."""

    tables: list[ErTable] = field(default_factory=list)
    relations: list[ErRelation] = field(default_factory=list)
    title: str = ""


@dataclass
class ErRenderOptions:
    """Параметры рендеринга ER-диаграммы."""

    show_types: bool = True
    show_constraints: bool = True
    max_columns: int = 18
    dpi: int = DEFAULT_DPI
    shaded_header: bool = True


# ---------------------------------------------------------------------------
# Парсер Python AST -> UmlDiagram
# ---------------------------------------------------------------------------


def _visibility_of(name: str) -> str:
    if name.startswith("__") and name.endswith("__"):
        return "+"
    if name.startswith("__"):
        return "-"
    if name.startswith("_"):
        return "#"
    return "+"


def _safe_unparse(node: ast.AST | None) -> str:
    if node is None:
        return ""
    try:
        return ast.unparse(node).strip()
    except Exception:  # noqa: BLE001
        return ""


def _base_name(node: ast.expr) -> str:
    if isinstance(node, ast.Name):
        return node.id
    if isinstance(node, ast.Attribute):
        return node.attr
    if isinstance(node, ast.Subscript):
        return _base_name(node.value)
    return _safe_unparse(node)


def _extract_referenced_types(ann: ast.AST | None) -> list[tuple[str, bool]]:
    """Вернуть список ``(имя_типа, is_collection)`` из аннотации типа."""
    if ann is None:
        return []
    result: list[tuple[str, bool]] = []

    def walk(node: ast.AST, in_collection: bool) -> None:
        if isinstance(node, ast.Name):
            result.append((node.id, in_collection))
        elif isinstance(node, ast.Attribute):
            result.append((node.attr, in_collection))
        elif isinstance(node, ast.Constant) and isinstance(node.value, str):
            # Forward reference в кавычках, например "Node" или "list[Item]"
            try:
                parsed = ast.parse(node.value, mode="eval").body
                walk(parsed, in_collection)
            except SyntaxError:
                cleaned = node.value.strip()
                if cleaned.isidentifier():
                    result.append((cleaned, in_collection))
        elif isinstance(node, ast.Subscript):
            outer = _base_name(node.value)
            next_col = in_collection or (outer in _COLLECTION_NAMES)
            if outer in _OPTIONAL_NAMES:
                walk(node.slice, in_collection)
            elif outer in _COLLECTION_NAMES:
                walk(node.slice, True)
            else:
                result.append((outer, in_collection))
                walk(node.slice, next_col)
        elif isinstance(node, ast.Tuple):
            for elt in node.elts:
                walk(elt, in_collection)
        elif isinstance(node, ast.BinOp) and isinstance(node.op, ast.BitOr):
            walk(node.left, in_collection)
            walk(node.right, in_collection)

    walk(ann, False)
    return result


def parse_python_uml(
    source: str,
    *,
    show_private: bool = False,
    show_dunder: bool = False,
    title: str = "",
) -> UmlDiagram:
    """Разобрать исходный код Python (AST) в модель ``UmlDiagram``."""
    try:
        tree = ast.parse(source or "")
    except SyntaxError as exc:
        raise DiagramParseError(f"Синтаксическая ошибка Python (строка {exc.lineno}): {exc.msg}") from exc

    classes: list[UmlClass] = []
    class_ann_refs: dict[str, list[tuple[str, str, bool]]] = {}  # cls -> [(attr, target, is_col)]

    for node in ast.walk(tree):
        if not isinstance(node, ast.ClassDef):
            continue
        bases = [b for b in (_base_name(base) for base in node.bases) if b and b != "object"]
        decorators = {_base_name(d) for d in node.decorator_list}
        stereotype = ""
        if "dataclass" in decorators:
            stereotype = "dataclass"
        elif "ABC" in bases or any(
            isinstance(item, (ast.FunctionDef, ast.AsyncFunctionDef))
            and "abstractmethod" in {_base_name(d) for d in item.decorator_list}
            for item in node.body
        ):
            stereotype = "abstract"

        attrs_map: dict[str, UmlMember] = {}
        methods: list[UmlMember] = []
        refs: list[tuple[str, str, bool]] = []

        for stmt in node.body:
            if isinstance(stmt, ast.AnnAssign) and isinstance(stmt.target, ast.Name):
                aname = stmt.target.id
                vis = _visibility_of(aname)
                if vis == "-" and not show_private:
                    continue
                t_str = _safe_unparse(stmt.annotation)
                attrs_map[aname] = UmlMember(
                    name=aname, visibility=vis, type_hint=t_str, is_method=False
                )
                for tgt, is_col in _extract_referenced_types(stmt.annotation):
                    refs.append((aname, tgt, is_col))
            elif isinstance(stmt, ast.Assign):
                for tgt in stmt.targets:
                    if isinstance(tgt, ast.Name):
                        aname = tgt.id
                        if aname.startswith("__") and aname.endswith("__"):
                            continue
                        vis = _visibility_of(aname)
                        if vis == "-" and not show_private:
                            continue
                        attrs_map.setdefault(
                            aname,
                            UmlMember(name=aname, visibility=vis, type_hint="", is_method=False),
                        )
            elif isinstance(stmt, (ast.FunctionDef, ast.AsyncFunctionDef)):
                mname = stmt.name
                is_dunder = mname.startswith("__") and mname.endswith("__")
                vis = _visibility_of(mname)

                # Извлекаем атрибуты self.x из __init__
                if mname == "__init__":
                    for sub in ast.walk(stmt):
                        if (
                            isinstance(sub, ast.AnnAssign)
                            and isinstance(sub.target, ast.Attribute)
                            and isinstance(sub.target.value, ast.Name)
                            and sub.target.value.id == "self"
                        ):
                            aname = sub.target.attr
                            avis = _visibility_of(aname)
                            if avis == "-" and not show_private:
                                continue
                            t_str = _safe_unparse(sub.annotation)
                            attrs_map[aname] = UmlMember(
                                name=aname, visibility=avis, type_hint=t_str, is_method=False
                            )
                            for rtgt, is_col in _extract_referenced_types(sub.annotation):
                                refs.append((aname, rtgt, is_col))
                        elif isinstance(sub, ast.Assign):
                            for atgt in sub.targets:
                                if (
                                    isinstance(atgt, ast.Attribute)
                                    and isinstance(atgt.value, ast.Name)
                                    and atgt.value.id == "self"
                                ):
                                    aname = atgt.attr
                                    avis = _visibility_of(aname)
                                    if avis == "-" and not show_private:
                                        continue
                                    # Пытаемся вытянуть тип из параметра __init__ с тем же именем
                                    inferred = ""
                                    for arg in stmt.args.args[1:]:
                                        if arg.arg == aname and arg.annotation is not None:
                                            inferred = _safe_unparse(arg.annotation)
                                            for rtgt, is_col in _extract_referenced_types(arg.annotation):
                                                refs.append((aname, rtgt, is_col))
                                            break
                                    attrs_map.setdefault(
                                        aname,
                                        UmlMember(
                                            name=aname,
                                            visibility=avis,
                                            type_hint=inferred,
                                            is_method=False,
                                        ),
                                    )

                if is_dunder and mname != "__init__" and not show_dunder:
                    continue
                if vis == "-" and not show_private:
                    continue

                arg_parts: list[str] = []
                for idx_a, arg in enumerate(stmt.args.args):
                    if idx_a == 0 and arg.arg in ("self", "cls"):
                        continue
                    if arg.annotation is not None:
                        arg_parts.append(f"{arg.arg}: {_safe_unparse(arg.annotation)}")
                    else:
                        arg_parts.append(arg.arg)
                if stmt.args.vararg:
                    arg_parts.append(f"*{stmt.args.vararg.arg}")
                if stmt.args.kwarg:
                    arg_parts.append(f"**{stmt.args.kwarg.arg}")
                params_str = ", ".join(arg_parts)
                if len(params_str) > 36:
                    params_str = params_str[:33].rstrip(", ") + "..."
                ret_str = _safe_unparse(stmt.returns)
                methods.append(
                    UmlMember(
                        name=mname,
                        visibility=vis,
                        type_hint=ret_str,
                        params=params_str,
                        is_method=True,
                    )
                )

        classes.append(
            UmlClass(
                name=node.name,
                bases=bases,
                stereotype=stereotype,
                attributes=list(attrs_map.values()),
                methods=methods,
            )
        )
        class_ann_refs[node.name] = refs

    if not classes:
        raise DiagramParseError("В указанном Python-коде не найдено ни одного определения класса (class ...).")

    known_names = {c.name for c in classes}
    relations: list[UmlRelation] = []
    seen_rel: set[tuple[str, str, str]] = set()

    # 1. Наследование
    for cls in classes:
        for base in cls.bases:
            if base in known_names and base != cls.name:
                key = (cls.name, base, "inheritance")
                if key not in seen_rel:
                    seen_rel.add(key)
                    relations.append(UmlRelation(source=cls.name, target=base, kind="inheritance"))

    # 2. Ассоциация и композиция по аннотациям типов
    for cls_name, refs in class_ann_refs.items():
        for attr_name, target_name, is_col in refs:
            if target_name in known_names and target_name != cls_name:
                kind = "composition" if is_col else "association"
                key = (cls_name, target_name, kind)
                if key not in seen_rel:
                    seen_rel.add(key)
                    relations.append(
                        UmlRelation(
                            source=cls_name,
                            target=target_name,
                            kind=kind,
                            label=attr_name,
                            multiplicity="1..*" if is_col else "1",
                        )
                    )

    return UmlDiagram(classes=classes, relations=relations, title=title)


def parse_python_uml_path(
    path: Path | str,
    *,
    show_private: bool = False,
    show_dunder: bool = False,
    max_files: int = 40,
) -> UmlDiagram:
    """Собрать UML-диаграмму из одного ``.py`` файла или каталога с ``.py`` файлами."""
    p = Path(path)
    if p.is_file():
        code = p.read_text(encoding="utf-8", errors="replace")
        return parse_python_uml(
            code, show_private=show_private, show_dunder=show_dunder, title=p.name
        )
    if p.is_dir():
        py_files = sorted(
            f for f in p.rglob("*.py")
            if not any(part in {".venv", "venv", "__pycache__", ".git", "build", "dist"} for part in f.parts)
        )[:max_files]
        if not py_files:
            raise DiagramParseError(f"В каталоге {p} не найдено Python-файлов (.py).")
        chunks: list[str] = []
        for f in py_files:
            try:
                chunks.append(f.read_text(encoding="utf-8", errors="replace"))
            except OSError:
                continue
        combined = "\n\n".join(chunks)
        return parse_python_uml(
            combined, show_private=show_private, show_dunder=show_dunder, title=p.name
        )
    raise FileNotFoundError(f"Путь не найден: {p}")


# ---------------------------------------------------------------------------
# Парсер SQL CREATE TABLE -> ErDiagram
# ---------------------------------------------------------------------------


def _strip_sql_comments(sql: str) -> str:
    # Убираем блочные /* ... */ и строчные -- ... комментарии
    no_block = re.sub(r"/\*.*?\*/", " ", sql, flags=re.DOTALL)
    no_line = re.sub(r"--[^\n]*", "", no_block)
    return no_line


def _unquote_sql_ident(raw: str) -> str:
    s = raw.strip()
    if "." in s:
        s = s.split(".")[-1].strip()
    return s.strip('`"[] ')


def _split_top_level_commas(body: str) -> list[str]:
    parts: list[str] = []
    cur: list[str] = []
    depth = 0
    in_single = False
    in_double = False
    for ch in body:
        if ch == "'" and not in_double:
            in_single = not in_single
        elif ch == '"' and not in_single:
            in_double = not in_double
        elif not in_single and not in_double:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth = max(0, depth - 1)
            elif ch == "," and depth == 0:
                piece = "".join(cur).strip()
                if piece:
                    parts.append(piece)
                cur = []
                continue
        cur.append(ch)
    tail = "".join(cur).strip()
    if tail:
        parts.append(tail)
    return parts


_RE_CREATE_TABLE_HEAD = re.compile(
    r"\bCREATE\s+(?:TEMP(?:ORARY)?\s+)?TABLE\s+(?:IF\s+NOT\s+EXISTS\s+)?([`\"\[\]\w.]+)\s*\(",
    re.IGNORECASE,
)
_RE_TABLE_PK = re.compile(
    r"^(?:CONSTRAINT\s+[`\"\[\]\w]+\s+)?PRIMARY\s+KEY\s*\(([^)]+)\)",
    re.IGNORECASE,
)
_RE_TABLE_FK = re.compile(
    r"^(?:CONSTRAINT\s+[`\"\[\]\w]+\s+)?FOREIGN\s+KEY\s*\(([^)]+)\)\s+REFERENCES\s+([`\"\[\]\w.]+)(?:\s*\(([^)]+)\))?",
    re.IGNORECASE,
)
_RE_TABLE_UNIQUE = re.compile(
    r"^(?:CONSTRAINT\s+[`\"\[\]\w]+\s+)?UNIQUE(?:\s+KEY|\s+INDEX)?(?:\s+[`\"\[\]\w]+)?\s*\(([^)]+)\)",
    re.IGNORECASE,
)
_RE_INLINE_REF = re.compile(
    r"\bREFERENCES\s+([`\"\[\]\w.]+)(?:\s*\(([^)]+)\))?",
    re.IGNORECASE,
)
_RE_ALTER_FK = re.compile(
    r"\bALTER\s+TABLE\s+([`\"\[\]\w.]+)\s+ADD\s+(?:CONSTRAINT\s+[`\"\[\]\w]+\s+)?FOREIGN\s+KEY\s*\(([^)]+)\)\s+REFERENCES\s+([`\"\[\]\w.]+)(?:\s*\(([^)]+)\))?",
    re.IGNORECASE,
)
_RE_COL_DEF = re.compile(
    r"^([`\"\[\]\w]+)\s+([A-Za-z][A-Za-z0-9_]*(?:\s*\([^)]+\))?(?:\s+(?:UNSIGNED|VARYING|PRECISION|WITHOUT\s+TIME\s+ZONE|WITH\s+TIME\s+ZONE))?)(.*)$",
    re.IGNORECASE | re.DOTALL,
)


def parse_sql_er(sql: str, *, title: str = "") -> ErDiagram:
    """Разобрать SQL DDL (``CREATE TABLE`` / ``ALTER TABLE``) в модель ``ErDiagram``."""
    cleaned = _strip_sql_comments(sql or "")
    tables_map: dict[str, ErTable] = {}
    tables_order: list[str] = []
    relations: list[ErRelation] = []
    seen_rel: set[tuple[str, str, str]] = set()

    pos = 0
    while True:
        m = _RE_CREATE_TABLE_HEAD.search(cleaned, pos)
        if not m:
            break
        raw_tname = m.group(1)
        tname = _unquote_sql_ident(raw_tname)
        open_paren = m.end() - 1

        # Ищем парную закрывающую скобку тела CREATE TABLE
        depth = 0
        in_sq = False
        in_dq = False
        end_paren = -1
        for i in range(open_paren, len(cleaned)):
            ch = cleaned[i]
            if ch == "'" and not in_dq:
                in_sq = not in_sq
            elif ch == '"' and not in_sq:
                in_dq = not in_dq
            elif not in_sq and not in_dq:
                if ch == "(":
                    depth += 1
                elif ch == ")":
                    depth -= 1
                    if depth == 0:
                        end_paren = i
                        break
        if end_paren < 0:
            break

        body = cleaned[open_paren + 1 : end_paren]
        pos = end_paren + 1

        cols: list[ErColumn] = []
        col_by_low: dict[str, ErColumn] = {}
        table_pks: list[str] = []
        table_uniques: list[str] = []

        for item in _split_top_level_commas(body):
            s = item.strip()
            if not s:
                continue
            low = s.lower()

            m_pk = _RE_TABLE_PK.match(s)
            if m_pk:
                for c in m_pk.group(1).split(","):
                    table_pks.append(_unquote_sql_ident(c).lower())
                continue

            m_fk = _RE_TABLE_FK.match(s)
            if m_fk:
                src_cols = [_unquote_sql_ident(c) for c in m_fk.group(1).split(",")]
                tgt_tbl = _unquote_sql_ident(m_fk.group(2))
                tgt_cols = (
                    [_unquote_sql_ident(c) for c in m_fk.group(3).split(",")]
                    if m_fk.group(3)
                    else [""]
                )
                for idx_c, sc in enumerate(src_cols):
                    tc = tgt_cols[idx_c] if idx_c < len(tgt_cols) else (tgt_cols[0] if tgt_cols else "")
                    key = (tname.lower(), sc.lower(), tgt_tbl.lower())
                    if key not in seen_rel:
                        seen_rel.add(key)
                        relations.append(
                            ErRelation(
                                source_table=tname,
                                source_column=sc,
                                target_table=tgt_tbl,
                                target_column=tc,
                            )
                        )
                continue

            m_uq = _RE_TABLE_UNIQUE.match(s)
            if m_uq:
                for c in m_uq.group(1).split(","):
                    table_uniques.append(_unquote_sql_ident(c).lower())
                continue

            if low.startswith(("check", "constraint", "index", "key ", "fulltext")):
                continue

            m_col = _RE_COL_DEF.match(s)
            if not m_col:
                continue
            cname = _unquote_sql_ident(m_col.group(1))
            ctype = re.sub(r"\s+", " ", m_col.group(2)).strip().upper()
            rest = m_col.group(3) or ""
            rest_up = rest.upper()

            is_pk = bool(re.search(r"\bPRIMARY\s+KEY\b", rest_up))
            not_null = bool(re.search(r"\bNOT\s+NULL\b", rest_up))
            is_unique = bool(re.search(r"\bUNIQUE\b", rest_up))
            is_fk = False

            m_ref = _RE_INLINE_REF.search(rest)
            if m_ref:
                is_fk = True
                tgt_tbl = _unquote_sql_ident(m_ref.group(1))
                tgt_col = _unquote_sql_ident(m_ref.group(2)) if m_ref.group(2) else ""
                key = (tname.lower(), cname.lower(), tgt_tbl.lower())
                if key not in seen_rel:
                    seen_rel.add(key)
                    relations.append(
                        ErRelation(
                            source_table=tname,
                            source_column=cname,
                            target_table=tgt_tbl,
                            target_column=tgt_col,
                        )
                    )

            col_obj = ErColumn(
                name=cname,
                data_type=ctype,
                is_pk=is_pk,
                is_fk=is_fk,
                not_null=not_null,
                is_unique=is_unique,
            )
            cols.append(col_obj)
            col_by_low[cname.lower()] = col_obj

        for pk_low in table_pks:
            if pk_low in col_by_low:
                col_by_low[pk_low].is_pk = True
        for uq_low in table_uniques:
            if uq_low in col_by_low:
                col_by_low[uq_low].is_unique = True

        tbl = ErTable(name=tname, columns=cols)
        tables_map[tname.lower()] = tbl
        tables_order.append(tname.lower())

    # ALTER TABLE ... ADD FOREIGN KEY ...
    for m_alt in _RE_ALTER_FK.finditer(cleaned):
        src_tbl = _unquote_sql_ident(m_alt.group(1))
        src_col = _unquote_sql_ident(m_alt.group(2).split(",")[0])
        tgt_tbl = _unquote_sql_ident(m_alt.group(3))
        tgt_col = _unquote_sql_ident(m_alt.group(4).split(",")[0]) if m_alt.group(4) else ""
        key = (src_tbl.lower(), src_col.lower(), tgt_tbl.lower())
        if key not in seen_rel:
            seen_rel.add(key)
            relations.append(
                ErRelation(
                    source_table=src_tbl,
                    source_column=src_col,
                    target_table=tgt_tbl,
                    target_column=tgt_col,
                )
            )

    if not tables_order:
        raise DiagramParseError("В SQL-тексте не найдено ни одного выражения CREATE TABLE.")

    # Помечаем FK-флаги на столбцах и нормализуем имена таблиц в связях
    valid_relations: list[ErRelation] = []
    for rel in relations:
        src_tbl_obj = tables_map.get(rel.source_table.lower())
        tgt_tbl_obj = tables_map.get(rel.target_table.lower())
        if src_tbl_obj is not None:
            for col in src_tbl_obj.columns:
                if col.name.lower() == rel.source_column.lower():
                    col.is_fk = True
                    break
        if src_tbl_obj is not None and tgt_tbl_obj is not None:
            valid_relations.append(
                ErRelation(
                    source_table=src_tbl_obj.name,
                    source_column=rel.source_column,
                    target_table=tgt_tbl_obj.name,
                    target_column=rel.target_column,
                    cardinality=rel.cardinality,
                )
            )

    tables = [tables_map[k] for k in tables_order]
    return ErDiagram(tables=tables, relations=valid_relations, title=title)


def parse_sql_er_path(path: Path | str) -> ErDiagram:
    """Разобрать ``.sql`` файл в модель ``ErDiagram``."""
    p = Path(path)
    if not p.is_file():
        raise FileNotFoundError(f"SQL-файл не найден: {p}")
    return parse_sql_er(p.read_text(encoding="utf-8", errors="replace"), title=p.name)


# ---------------------------------------------------------------------------
# Общий академический 300 DPI движок раскладки и рендера на Pillow
# ---------------------------------------------------------------------------


@dataclass
class _CardSection:
    lines: list[str]
    italic: bool = False


@dataclass
class _BoxCard:
    key: str
    title: str
    stereotype: str
    sections: list[_CardSection]
    # Заполняются при раскладке (логические px)
    x: float = 0.0
    y: float = 0.0
    w: float = 180.0
    h: float = 80.0
    header_h: float = 34.0
    section_heights: list[float] = field(default_factory=list)


@dataclass
class _EdgeSpec:
    source: str
    target: str
    kind: str  # "inheritance" | "composition" | "association" | "er_fk"
    label: str = ""
    start_mult: str = ""
    end_mult: str = ""


def _text_w(font: ImageFont.FreeTypeFont | ImageFont.ImageFont, text: str) -> float:
    if not text:
        return 0.0
    bbox = font.getbbox(text)
    return float(bbox[2] - bbox[0])


def _assign_layers(keys: Sequence[str], edges: Sequence[_EdgeSpec]) -> list[list[str]]:
    """Распределить карточки по уровням (родители сверху, потомки снизу) и колонкам."""
    if not keys:
        return []
    # Для иерархии: target — родитель (верх), source — потомок (низ)
    parents_of: dict[str, set[str]] = {k: set() for k in keys}
    children_of: dict[str, set[str]] = {k: set() for k in keys}
    for e in edges:
        if e.source in parents_of and e.target in parents_of and e.source != e.target:
            parents_of[e.source].add(e.target)
            children_of[e.target].add(e.source)

    layer_of: dict[str, int] = {}
    roots = [k for k in keys if not parents_of[k]]
    if not roots:
        roots = [keys[0]]

    queue: list[str] = list(roots)
    for r in roots:
        layer_of[r] = 0

    # BFS с защитой от циклов
    idx = 0
    while idx < len(queue):
        cur = queue[idx]
        idx += 1
        cur_lvl = layer_of[cur]
        for ch in sorted(children_of[cur], key=lambda x: keys.index(x)):
            new_lvl = cur_lvl + 1
            if ch not in layer_of or (new_lvl > layer_of[ch] and new_lvl <= len(keys)):
                layer_of[ch] = new_lvl
                queue.append(ch)

    for k in keys:
        layer_of.setdefault(k, 0)

    by_layer: dict[int, list[str]] = {}
    for k in keys:
        by_layer.setdefault(layer_of[k], []).append(k)

    # Если все элементы попали на один уровень и их много — перекладываем в аккуратную сетку
    max_cols = max(2, min(4, math.ceil(math.sqrt(len(keys)))))
    rows: list[list[str]] = []
    for lvl in sorted(by_layer):
        items = by_layer[lvl]
        for i in range(0, len(items), max_cols):
            rows.append(items[i : i + max_cols])
    return rows


def _draw_arrowhead_triangle(
    draw: ImageDraw.ImageDraw,
    tip: tuple[float, float],
    direction: tuple[float, float],
    size: float,
    *,
    fill: str,
    outline: str,
    width: int,
) -> None:
    dx, dy = direction
    length = math.hypot(dx, dy) or 1.0
    ux, uy = dx / length, dy / length
    px, py = -uy, ux
    base_x = tip[0] - ux * size
    base_y = tip[1] - uy * size
    half = size * 0.52
    pts = [
        tip,
        (base_x + px * half, base_y + py * half),
        (base_x - px * half, base_y - py * half),
    ]
    draw.polygon(pts, fill=fill, outline=outline)
    draw.line([pts[0], pts[1], pts[2], pts[0]], fill=outline, width=width)


def _draw_open_arrow(
    draw: ImageDraw.ImageDraw,
    tip: tuple[float, float],
    direction: tuple[float, float],
    size: float,
    *,
    color: str,
    width: int,
) -> None:
    dx, dy = direction
    length = math.hypot(dx, dy) or 1.0
    ux, uy = dx / length, dy / length
    px, py = -uy, ux
    base_x = tip[0] - ux * size
    base_y = tip[1] - uy * size
    half = size * 0.48
    p1 = (base_x + px * half, base_y + py * half)
    p2 = (base_x - px * half, base_y - py * half)
    draw.line([p1, tip, p2], fill=color, width=width)


def _draw_diamond(
    draw: ImageDraw.ImageDraw,
    anchor: tuple[float, float],
    direction: tuple[float, float],
    size: float,
    *,
    fill: str,
    outline: str,
    width: int,
) -> None:
    dx, dy = direction
    length = math.hypot(dx, dy) or 1.0
    ux, uy = dx / length, dy / length
    px, py = -uy, ux
    mid_x = anchor[0] + ux * (size * 0.65)
    mid_y = anchor[1] + uy * (size * 0.65)
    far_x = anchor[0] + ux * (size * 1.3)
    far_y = anchor[1] + uy * (size * 1.3)
    half = size * 0.42
    pts = [
        anchor,
        (mid_x + px * half, mid_y + py * half),
        (far_x, far_y),
        (mid_x - px * half, mid_y - py * half),
    ]
    draw.polygon(pts, fill=fill, outline=outline)
    draw.line([pts[0], pts[1], pts[2], pts[3], pts[0]], fill=outline, width=width)


def _draw_crows_foot(
    draw: ImageDraw.ImageDraw,
    anchor: tuple[float, float],
    inward_dir: tuple[float, float],
    size: float,
    *,
    color: str,
    width: int,
) -> None:
    """Нарисовать «лапку вороны» (сторона *) на границе дочерней таблицы ER."""
    dx, dy = inward_dir
    length = math.hypot(dx, dy) or 1.0
    ux, uy = dx / length, dy / length
    px, py = -uy, ux
    hub = (anchor[0] + ux * size, anchor[1] + uy * size)
    half = size * 0.55
    p_left = (anchor[0] + px * half, anchor[1] + py * half)
    p_right = (anchor[0] - px * half, anchor[1] - py * half)
    draw.line([hub, p_left], fill=color, width=width)
    draw.line([hub, anchor], fill=color, width=width)
    draw.line([hub, p_right], fill=color, width=width)


def _draw_one_tick(
    draw: ImageDraw.ImageDraw,
    anchor: tuple[float, float],
    inward_dir: tuple[float, float],
    size: float,
    *,
    color: str,
    width: int,
) -> None:
    """Нарисовать перпендикулярную риску (сторона 1) у родительской таблицы ER."""
    dx, dy = inward_dir
    length = math.hypot(dx, dy) or 1.0
    ux, uy = dx / length, dy / length
    px, py = -uy, ux
    cx = anchor[0] + ux * (size * 0.55)
    cy = anchor[1] + uy * (size * 0.55)
    half = size * 0.45
    draw.line(
        [(cx + px * half, cy + py * half), (cx - px * half, cy - py * half)],
        fill=color,
        width=width,
    )


def _render_box_diagram_png(
    cards: list[_BoxCard],
    edges: list[_EdgeSpec],
    *,
    dpi: int = DEFAULT_DPI,
    shaded_header: bool = True,
) -> bytes:
    """Разложить карточки по уровням и отрендерить в PNG 300 DPI."""
    scale = max(2.0, dpi / 100.0)
    title_font = _load_font(int(13 * scale), bold=True)
    stereo_font = _load_font(int(10 * scale), italic=True)
    body_font = _load_font(int(11 * scale), bold=False)
    label_font = _load_font(int(9.5 * scale), bold=False)

    pad_x = 14.0
    pad_y = 8.0
    line_h = 17.0
    min_card_w = 185.0
    max_card_w = 340.0

    # 1. Вычисляем размеры каждой карточки в логических px
    for card in cards:
        w_title = _text_w(title_font, card.title) / scale
        w_stereo = (_text_w(stereo_font, f"«{card.stereotype}»") / scale) if card.stereotype else 0.0
        w_body = 0.0
        for sec in card.sections:
            for ln in sec.lines:
                w_body = max(w_body, _text_w(body_font, ln) / scale)
        card.w = min(max_card_w, max(min_card_w, max(w_title, w_stereo, w_body) + pad_x * 2))

        card.header_h = (pad_y * 2 + 18.0) + (14.0 if card.stereotype else 0.0)
        sec_heights: list[float] = []
        for sec in card.sections:
            if sec.lines:
                sec_heights.append(pad_y * 1.5 + len(sec.lines) * line_h)
            else:
                sec_heights.append(16.0)
        card.section_heights = sec_heights
        card.h = card.header_h + sum(sec_heights)

    card_by_key = {c.key: c for c in cards}
    grid_rows = _assign_layers([c.key for c in cards], edges)

    # 2. Раскладка строк по центру холста с широкими каналами для связей
    h_gap = 72.0
    v_gap = 74.0
    margin = 44.0

    row_widths: list[float] = []
    row_heights: list[float] = []
    for row in grid_rows:
        rw = sum(card_by_key[k].w for k in row) + h_gap * max(0, len(row) - 1)
        rh = max(card_by_key[k].h for k in row)
        row_widths.append(rw)
        row_heights.append(rh)

    content_w = max(row_widths, default=200.0)
    total_w = content_w + margin * 2
    total_h = sum(row_heights) + v_gap * max(0, len(grid_rows) - 1) + margin * 2

    cur_y = margin
    row_index_of: dict[str, int] = {}
    for r_idx, row in enumerate(grid_rows):
        rw = row_widths[r_idx]
        cur_x = margin + (content_w - rw) / 2.0
        for k in row:
            c = card_by_key[k]
            c.x = cur_x
            c.y = cur_y
            cur_x += c.w + h_gap
            row_index_of[k] = r_idx
        cur_y += row_heights[r_idx] + v_gap

    # 3. Создание холста PIL (белый фон, 300 DPI)
    img_w = max(120, int(math.ceil(total_w * scale)))
    img_h = max(120, int(math.ceil(total_h * scale)))
    img = Image.new("RGB", (img_w, img_h), "#FFFFFF")
    draw = ImageDraw.Draw(img)

    border_w = max(2, int(round(1.4 * scale)))
    thin_w = max(1, int(round(1.0 * scale)))
    line_w = max(2, int(round(1.3 * scale)))

    # 4. Рисуем связи (до карточек? Нет — сначала рёбра по каналам, потом карточки поверх,
    #    но наконечники рисуем ПОСЛЕ карточек, чтобы они чётко касались границ!)
    edge_draw_specs: list[tuple[_EdgeSpec, list[tuple[float, float]]]] = []

    # Разводим несколько рёбер по разным точкам крепления и горизонтальным дорожкам
    out_counts: dict[str, int] = {}
    in_counts: dict[str, int] = {}
    for e in edges:
        out_counts[e.source] = out_counts.get(e.source, 0) + 1
        in_counts[e.target] = in_counts.get(e.target, 0) + 1
    out_used: dict[str, int] = {}
    in_used: dict[str, int] = {}

    for e_idx, e in enumerate(edges):
        src = card_by_key.get(e.source)
        tgt = card_by_key.get(e.target)
        if src is None or tgt is None or src is tgt:
            continue

        o_i = out_used.get(e.source, 0)
        out_used[e.source] = o_i + 1
        i_i = in_used.get(e.target, 0)
        in_used[e.target] = i_i + 1

        o_frac = (o_i + 1) / (out_counts[e.source] + 1)
        i_frac = (i_i + 1) / (in_counts[e.target] + 1)

        src_row = row_index_of[src.key]
        tgt_row = row_index_of[tgt.key]

        lane_shift = ((e_idx % 5) - 2) * 7.0

        if src_row == tgt_row:
            # Карточки в одном ряду: соединяем по бокам или сверху через канал
            if abs((src.x + src.w / 2) - (tgt.x + tgt.w / 2)) <= (src.w + tgt.w) / 2 + h_gap + 10:
                if src.x < tgt.x:
                    p0 = (src.x + src.w, src.y + src.h * o_frac)
                    p1 = (tgt.x, tgt.y + tgt.h * i_frac)
                    mid_x = (p0[0] + p1[0]) / 2.0 + lane_shift * 0.4
                    pts = [p0, (mid_x, p0[1]), (mid_x, p1[1]), p1]
                else:
                    p0 = (src.x, src.y + src.h * o_frac)
                    p1 = (tgt.x + tgt.w, tgt.y + tgt.h * i_frac)
                    mid_x = (p0[0] + p1[0]) / 2.0 + lane_shift * 0.4
                    pts = [p0, (mid_x, p0[1]), (mid_x, p1[1]), p1]
            else:
                # Перепрыгиваем поверх ряда
                p0 = (src.x + src.w * o_frac, src.y)
                p1 = (tgt.x + tgt.w * i_frac, tgt.y)
                top_y = min(src.y, tgt.y) - 22.0 - abs(lane_shift)
                pts = [p0, (p0[0], top_y), (p1[0], top_y), p1]
        elif src_row > tgt_row:
            # Потомок ниже родителя: выходим вверх из src и входим снизу в tgt
            p0 = (src.x + src.w * o_frac, src.y)
            p1 = (tgt.x + tgt.w * i_frac, tgt.y + tgt.h)
            mid_y = (p0[1] + p1[1]) / 2.0 + lane_shift
            # Держим mid_y внутри канала между рядами
            upper_bound = tgt.y + tgt.h + 14.0
            lower_bound = src.y - 14.0
            if upper_bound < lower_bound:
                mid_y = max(upper_bound, min(lower_bound, mid_y))
            pts = [p0, (p0[0], mid_y), (p1[0], mid_y), p1]
        else:
            # Источник выше цели: выходим вниз из src и входим сверху в tgt
            p0 = (src.x + src.w * o_frac, src.y + src.h)
            p1 = (tgt.x + tgt.w * i_frac, tgt.y)
            mid_y = (p0[1] + p1[1]) / 2.0 + lane_shift
            upper_bound = src.y + src.h + 14.0
            lower_bound = tgt.y - 14.0
            if upper_bound < lower_bound:
                mid_y = max(upper_bound, min(lower_bound, mid_y))
            pts = [p0, (p0[0], mid_y), (p1[0], mid_y), p1]

        edge_draw_specs.append((e, pts))

    # Сначала рисуем линии рёбер
    for _e, pts in edge_draw_specs:
        s_pts = [(x * scale, y * scale) for x, y in pts]
        draw.line(s_pts, fill="#111111", width=line_w, joint="curve")

    # 5. Рисуем карточки классов/таблиц
    for c in cards:
        x0, y0 = c.x * scale, c.y * scale
        x1, y1 = (c.x + c.w) * scale, (c.y + c.h) * scale
        hh = c.header_h * scale

        # Фон карточки и шапки
        draw.rectangle([x0, y0, x1, y1], fill="#FFFFFF", outline="#000000", width=border_w)
        if shaded_header:
            draw.rectangle([x0 + border_w, y0 + border_w, x1 - border_w, y0 + hh], fill="#F1F4F8")
            draw.rectangle([x0, y0, x1, y1], outline="#000000", width=border_w)

        # Заголовок и стереотип
        ty = y0 + pad_y * scale
        if c.stereotype:
            st_text = f"«{c.stereotype}»"
            sw = _text_w(stereo_font, st_text)
            draw.text((x0 + (x1 - x0 - sw) / 2.0, ty), st_text, fill="#333333", font=stereo_font)
            ty += 14.0 * scale
        tw = _text_w(title_font, c.title)
        draw.text((x0 + (x1 - x0 - tw) / 2.0, ty), c.title, fill="#000000", font=title_font)

        # Секции с разделителями
        cur_sy = y0 + hh
        for sec, sh in zip(c.sections, c.section_heights):
            draw.line([(x0, cur_sy), (x1, cur_sy)], fill="#000000", width=thin_w)
            ly = cur_sy + (pad_y * 0.75) * scale
            for ln in sec.lines:
                # Обрезаем слишком длинную строку с многоточием, чтобы не вылезла за рамку
                max_px = (c.w - pad_x * 2) * scale
                disp = ln
                while len(disp) > 4 and _text_w(body_font, disp) > max_px:
                    disp = disp[:-4].rstrip() + "..."
                draw.text((x0 + pad_x * scale, ly), disp, fill="#000000", font=body_font)
                ly += line_h * scale
            cur_sy += sh * scale

    # 6. Рисуем наконечники и подписи связей поверх границ карточек
    arrow_sz = 11.0 * scale
    for e, pts in edge_draw_specs:
        s_pts = [(x * scale, y * scale) for x, y in pts]
        p_start, p_next = s_pts[0], s_pts[1]
        p_prev, p_end = s_pts[-2], s_pts[-1]
        dir_start = (p_next[0] - p_start[0], p_next[1] - p_start[1])
        dir_end = (p_end[0] - p_prev[0], p_end[1] - p_prev[1])
        inward_end = (-dir_end[0], -dir_end[1])

        if e.kind == "inheritance":
            _draw_arrowhead_triangle(
                draw, p_end, dir_end, arrow_sz, fill="#FFFFFF", outline="#000000", width=line_w
            )
        elif e.kind == "composition":
            _draw_diamond(
                draw, p_start, dir_start, arrow_sz * 0.85, fill="#000000", outline="#000000", width=line_w
            )
            _draw_open_arrow(draw, p_end, dir_end, arrow_sz * 0.85, color="#000000", width=line_w)
        elif e.kind == "association":
            _draw_open_arrow(draw, p_end, dir_end, arrow_sz * 0.85, color="#000000", width=line_w)
        elif e.kind == "er_fk":
            _draw_crows_foot(draw, p_start, dir_start, arrow_sz * 0.85, color="#000000", width=line_w)
            _draw_one_tick(draw, p_end, inward_end, arrow_sz * 0.9, color="#000000", width=line_w)

        # Подпись ребра в середине горизонтального сегмента с белой подложкой
        lbl = e.label.strip()
        if e.end_mult:
            lbl = f"{lbl} ({e.end_mult})" if lbl else e.end_mult
        if lbl and len(s_pts) >= 3:
            mx = (s_pts[1][0] + s_pts[2][0]) / 2.0
            my = (s_pts[1][1] + s_pts[2][1]) / 2.0
            lw = _text_w(label_font, lbl)
            lh = 11.5 * scale
            pad_lbl = 3.0 * scale
            draw.rectangle(
                [mx - lw / 2 - pad_lbl, my - lh / 2 - pad_lbl, mx + lw / 2 + pad_lbl, my + lh / 2 + pad_lbl],
                fill="#FFFFFF",
            )
            draw.text((mx - lw / 2, my - lh / 2), lbl, fill="#222222", font=label_font)

    buf = io.BytesIO()
    img.save(buf, format="PNG", dpi=(dpi, dpi))
    return buf.getvalue()


def render_uml_png(
    diagram: UmlDiagram,
    out_path: Path | str | None = None,
    *,
    options: UmlRenderOptions | None = None,
) -> bytes:
    """Отрендерить ``UmlDiagram`` в PNG 300 DPI (и опционально сохранить на диск)."""
    opts = options or UmlRenderOptions()
    if not diagram.classes:
        raise DiagramParseError("UML-диаграмма не содержит классов для отрисовки.")

    cards: list[_BoxCard] = []
    for cls in diagram.classes:
        attr_lines = [
            a.format_label(show_types=opts.show_types)
            for a in cls.attributes[: opts.max_members]
        ]
        if len(cls.attributes) > opts.max_members:
            attr_lines.append(f"... (+{len(cls.attributes) - opts.max_members})")

        meth_lines = [
            m.format_label(show_types=opts.show_types)
            for m in cls.methods[: opts.max_members]
        ]
        if len(cls.methods) > opts.max_members:
            meth_lines.append(f"... (+{len(cls.methods) - opts.max_members})")

        cards.append(
            _BoxCard(
                key=cls.name,
                title=cls.name,
                stereotype=cls.stereotype,
                sections=[_CardSection(attr_lines), _CardSection(meth_lines)],
            )
        )

    edges = [
        _EdgeSpec(
            source=rel.source,
            target=rel.target,
            kind=rel.kind,
            label=rel.label,
            end_mult=rel.multiplicity,
        )
        for rel in diagram.relations
    ]

    png_bytes = _render_box_diagram_png(
        cards, edges, dpi=opts.dpi, shaded_header=opts.shaded_header
    )
    if out_path is not None:
        dest = Path(out_path)
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_bytes(png_bytes)
    return png_bytes


def render_er_png(
    diagram: ErDiagram,
    out_path: Path | str | None = None,
    *,
    options: ErRenderOptions | None = None,
) -> bytes:
    """Отрендерить ``ErDiagram`` в PNG 300 DPI (и опционально сохранить на диск)."""
    opts = options or ErRenderOptions()
    if not diagram.tables:
        raise DiagramParseError("ER-диаграмма не содержит таблиц для отрисовки.")

    cards: list[_BoxCard] = []
    for tbl in diagram.tables:
        col_lines: list[str] = []
        for col in tbl.columns[: opts.max_columns]:
            badges = col.format_badges()
            prefix = f"[{badges}] " if badges else "     "
            line = f"{prefix}{col.name}"
            if opts.show_types and col.data_type:
                line += f" : {col.data_type}"
            if opts.show_constraints:
                c_str = col.format_constraints()
                if c_str:
                    line += f" ({c_str})"
            col_lines.append(line)
        if len(tbl.columns) > opts.max_columns:
            col_lines.append(f"... (+{len(tbl.columns) - opts.max_columns})")

        cards.append(
            _BoxCard(
                key=tbl.name,
                title=tbl.name,
                stereotype="table",
                sections=[_CardSection(col_lines)],
            )
        )

    edges = [
        _EdgeSpec(
            source=rel.source_table,
            target=rel.target_table,
            kind="er_fk",
            label=rel.source_column,
            end_mult=rel.cardinality,
        )
        for rel in diagram.relations
    ]

    png_bytes = _render_box_diagram_png(
        cards, edges, dpi=opts.dpi, shaded_header=opts.shaded_header
    )
    if out_path is not None:
        dest = Path(out_path)
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_bytes(png_bytes)
    return png_bytes
