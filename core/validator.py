"""Pre-flight проверка отчёта перед сборкой DOCX."""

from __future__ import annotations

import re
from dataclasses import dataclass
from enum import Enum
from pathlib import Path
from typing import Mapping, Sequence

from core.bibliography import check_bibliography_consistency
from core.cross_refs import (
    KIND_RU_NOM,
    PREFIX_TO_KIND,
    block_anchor_kind,
    get_block_anchor_id,
    iter_xrefs,
)
from core.doc_types import get_doc_type_spec
from core.footnotes import collect_document_footnote_refs
from core.code_highlighter import count_code_lines, validate_line_range
from core.gost_flowchart import validate_gost_flow
from core.mermaid_renderer import (
    DEFAULT_MERMAID_CACHE_DIR,
    find_cached_mermaid_png,
    is_mermaid_flowchart_code,
)
from core.models import (
    APPENDIX_FORBIDDEN_LABELS,
    BlockType,
    DocBlock,
    ReportDocument,
    ReportOptions,
    appendix_label,
    appendix_label_rank,
    expand_appendix_label_range,
)


class IssueLevel(str, Enum):
    ERROR = "ERROR"
    WARNING = "WARNING"


@dataclass
class ValidationIssue:
    level: IssueLevel
    message: str
    block_index: int = -1
    slot_id: str | None = None
    target_tab: str | None = None
    source_line: int | None = None

    def __str__(self) -> str:
        return f"[{self.level.value}] {self.message}"


_SLOT_TYPES = {
    BlockType.FIGURE: "рисунка",
    BlockType.EXTERNAL_LISTING: "листинга",
    BlockType.EXTERNAL_TABLE: "таблицы",
}
_STEMS = {
    BlockType.FIGURE: r"(?:рисун(?:ок|к[а-яё]*)|рис\.)",
    BlockType.DIAGRAM: r"(?:рисун(?:ок|к[а-яё]*)|рис\.)",
    BlockType.TABLE: r"(?:таблиц[а-яё]*|табл\.)",
    BlockType.EXTERNAL_TABLE: r"(?:таблиц[а-яё]*|табл\.)",
    BlockType.LISTING: r"листинг[а-яё]*",
    BlockType.EXTERNAL_LISTING: r"листинг[а-яё]*",
}
_NUM_TOKEN = r"(?:[А-ЯЁA-Z]\.\d+|\d+(?:\.\d+)*)"
_APPENDIX_NUM_RE = re.compile(r"[А-ЯЁA-Z]\.\d+", re.IGNORECASE)
_REF_SEP = r"(?:\s*[-–—]\s*|,\s*(?:(?:и|или)\s+)?|\s+(?:и|или)\s+)"
_NUM_SEQ = rf"(?:№\s*)?{_NUM_TOKEN}(?:{_REF_SEP}{_NUM_TOKEN})*"
_PAIR_SPLIT_RE = re.compile(rf"({_NUM_TOKEN})|([-–—])", re.IGNORECASE)
_APP_LBL_TOKEN = r"(?:[А-ЯЁA-Z](?![А-ЯЁа-яёA-Za-z])|\d+)"
_APP_LBL_SEQ = rf"{_APP_LBL_TOKEN}(?:{_REF_SEP}{_APP_LBL_TOKEN})*"
_APP_REF_RE = re.compile(
    rf"(?<!\w)(?i:приложени(?:е|я|ю|ем|и|й|ям|ями|ях)|прил\.)\s+(?P<labels>{_APP_LBL_SEQ})"
)
_APP_PAIR_SPLIT_RE = re.compile(rf"({_APP_LBL_TOKEN})|([-–—])")
_NAMES = {
    BlockType.FIGURE: "Рисунок",
    BlockType.DIAGRAM: "Рисунок",
    BlockType.TABLE: "Таблица",
    BlockType.EXTERNAL_TABLE: "Таблица",
    BlockType.LISTING: "Листинг",
    BlockType.EXTERNAL_LISTING: "Листинг",
}
_TEXT_TYPES = (BlockType.PARAGRAPH, BlockType.LIST_ITEM)
_HEADINGS = (
    BlockType.SECTION,
    BlockType.SUBSECTION,
    BlockType.ITEM_HEADING,
    BlockType.PAGE_BREAK_SECTION,
    BlockType.APPENDIX,
)

_BROKEN_REF_STEMS: tuple[tuple[str, str, str], ...] = (
    ("figure", _STEMS[BlockType.FIGURE], "рисунок"),
    ("table", _STEMS[BlockType.TABLE], "таблицу"),
    ("listing", _STEMS[BlockType.LISTING], "листинг"),
)
_FORMULA_CTX_RE = re.compile(
    r"(?<!\w)(?:формул|выражен|соотношен|уравнен)[а-яё]*",
    re.IGNORECASE,
)
_FORMULA_NUM_PAREN_RE = re.compile(r"(?<!\w)\((?P<num>(?:[А-ЯЁA-Z]\.\d+|\d+(?:\.\d+)*))\)")
_SENTENCE_SPLIT_RE = re.compile(
    r"(?<!\bсм)(?<!\bср)(?<!\bнапр)(?<!\bт\.е)(?<!\bт\.д)(?<!\bрис)(?<!\bтабл)[.!?;]\s+|\n",
    re.IGNORECASE,
)


def _block_texts(b: DocBlock) -> list[str]:
    texts = [b.text, b.caption]
    texts.extend(cell for row in b.rows for cell in row)
    return texts


def _expand_range(start: str, end: str) -> set[str]:
    """Развернуть диапазон номеров вида 1–3 или 5.1–5.4 в множество номеров."""
    result = {start, end}
    if start.isdigit() and end.isdigit():
        a, b = int(start), int(end)
        if 0 <= b - a <= 50:
            result.update(str(v) for v in range(a, b + 1))
        return result
    if "." in start and "." in end:
        p1, n1 = start.rsplit(".", 1)
        p2, n2 = end.rsplit(".", 1)
        if p1 == p2 and n1.isdigit() and n2.isdigit():
            a, b = int(n1), int(n2)
            if 0 <= b - a <= 50:
                result.update(f"{p1}.{v}" for v in range(a, b + 1))
    return result


def _extract_appendix_mentions_ordered(text: str) -> list[str]:
    """Извлечь обозначения приложений из текста в порядке упоминания (включая диапазоны А–В)."""
    mentioned: list[str] = []
    for match in _APP_REF_RE.finditer(text):
        labels_str = match.group("labels")
        last_lbl: str | None = None
        pending_range = False
        for part in _APP_PAIR_SPLIT_RE.finditer(labels_str):
            lbl, dash = part.group(1), part.group(2)
            if lbl is not None:
                lbl_up = lbl.upper()
                if pending_range and last_lbl is not None:
                    expanded = sorted(
                        expand_appendix_label_range(last_lbl, lbl_up),
                        key=lambda x: appendix_label_rank(x) or 9999,
                    )
                    for item in expanded:
                        if item != last_lbl:
                            mentioned.append(item)
                    pending_range = False
                else:
                    mentioned.append(lbl_up)
                last_lbl = lbl_up
            elif dash is not None and last_lbl is not None:
                pending_range = True
    return mentioned


def _extract_mentioned_numbers(text: str, stem: str) -> set[str]:
    """Извлечь все номера объектов (включая пары, перечисления и диапазоны) после stem."""
    ref_re = re.compile(rf"(?<!\w){stem}\s*(?P<nums>{_NUM_SEQ})", re.IGNORECASE)
    mentioned: set[str] = set()
    for match in ref_re.finditer(text):
        nums_str = match.group("nums")
        last_num: str | None = None
        pending_range = False
        for part in _PAIR_SPLIT_RE.finditer(nums_str):
            num, dash = part.group(1), part.group(2)
            if num is not None:
                norm_num = num.upper()
                mentioned.add(norm_num)
                if pending_range and last_num is not None:
                    mentioned.update(_expand_range(last_num, norm_num))
                    pending_range = False
                last_num = norm_num
            elif dash is not None and last_num is not None:
                pending_range = True
    return mentioned


def _has_mention(
    blocks: Sequence[DocBlock],
    idx: int,
    expected_number: str | None = None,
    *,
    in_appendix: bool = False,
) -> bool:
    block = blocks[idx]
    stem = _STEMS[block.block_type]
    anchor_id = get_block_anchor_id(block)
    anchor_kind = block_anchor_kind(block) if anchor_id else None
    candidates: set[str] = set()
    if expected_number:
        candidates.add(expected_number.strip().upper())
    if block.number:
        candidates.add(block.number.strip().upper())
    stem_only_re = re.compile(rf"(?<!\w){stem}", re.IGNORECASE)
    is_appendix_obj = in_appendix or any(_APPENDIX_NUM_RE.fullmatch(c) for c in candidates)

    passed_heading = False
    for k in range(idx - 1, -1, -1):
        prev = blocks[k]
        if prev.block_type in _HEADINGS:
            if not is_appendix_obj or not candidates:
                break
            passed_heading = True
            continue
        if prev.block_type not in (*_TEXT_TYPES, BlockType.NOTE):
            continue
        if anchor_id and anchor_kind:
            for prefix, aid, _s, _e in iter_xrefs(prev.text):
                if aid == anchor_id and PREFIX_TO_KIND.get(prefix) == anchor_kind:
                    return True
        if candidates:
            if _extract_mentioned_numbers(prev.text, stem) & candidates:
                return True
        elif not passed_heading and stem_only_re.search(prev.text):
            return True
    return False


def validate_report(
    doc: ReportDocument,
    assets: Mapping[str, Sequence[str]] | None = None,
    options: ReportOptions | None = None,
    *,
    mermaid_cache_dirs: Sequence[Path | str] | None = None,
    raw_markdown: str | None = None,
    doc_type: str | None = None,
) -> list[ValidationIssue]:
    """Проверить документ. ``assets``: ``slot_id -> [пути файлов]``."""
    assets = assets or {}
    options = options or doc.options
    eff_doc_type = (doc_type if doc_type is not None else getattr(doc, "doc_type", "lab")) or "lab"
    spec = get_doc_type_spec(eff_doc_type)
    cache_dirs: list[Path | str] = (
        list(mermaid_cache_dirs)
        if mermaid_cache_dirs is not None
        else [DEFAULT_MERMAID_CACHE_DIR]
    )
    issues: list[ValidationIssue] = []

    work_num = (doc.title.work_number or "1").strip()
    current_section: str | None = None
    current_appendix: str | None = None
    app_seq = 0
    fig_slot_idx = 0
    table_idx = 0
    listing_idx = 0
    formula_idx = 0
    sec_fig_idx = 0
    sec_table_idx = 0
    sec_listing_idx = 0
    sec_formula_idx = 0
    app_fig_idx = 0
    app_table_idx = 0
    app_listing_idx = 0
    app_formula_idx = 0

    def _next_num(kind: str) -> str:
        nonlocal fig_slot_idx, table_idx, listing_idx, formula_idx
        nonlocal sec_fig_idx, sec_table_idx, sec_listing_idx, sec_formula_idx
        nonlocal app_fig_idx, app_table_idx, app_listing_idx, app_formula_idx
        if current_appendix is not None:
            if kind == "figure":
                app_fig_idx += 1
                return f"{current_appendix}.{app_fig_idx}"
            if kind == "table":
                app_table_idx += 1
                return f"{current_appendix}.{app_table_idx}"
            if kind == "formula":
                app_formula_idx += 1
                return f"{current_appendix}.{app_formula_idx}"
            app_listing_idx += 1
            return f"{current_appendix}.{app_listing_idx}"
        if options.numbering_mode == "by_section":
            if current_section is not None:
                if kind == "figure":
                    sec_fig_idx += 1
                    return f"{current_section}.{sec_fig_idx}"
                if kind == "table":
                    sec_table_idx += 1
                    return f"{current_section}.{sec_table_idx}"
                if kind == "formula":
                    sec_formula_idx += 1
                    return f"{current_section}.{sec_formula_idx}"
                sec_listing_idx += 1
                return f"{current_section}.{sec_listing_idx}"
            if kind == "figure":
                fig_slot_idx += 1
                return str(fig_slot_idx)
            if kind == "table":
                table_idx += 1
                return str(table_idx)
            if kind == "formula":
                formula_idx += 1
                return str(formula_idx)
            listing_idx += 1
            return str(listing_idx)
        if kind == "figure":
            fig_slot_idx += 1
            return str(fig_slot_idx)
        if kind == "table":
            table_idx += 1
            return (
                f"{work_num}.{table_idx}"
                if options.numbering_mode == "by_lab"
                else str(table_idx)
            )
        if kind == "formula":
            formula_idx += 1
            return (
                f"{work_num}.{formula_idx}"
                if options.numbering_mode == "by_lab"
                else str(formula_idx)
            )
        listing_idx += 1
        return (
            f"{work_num}.{listing_idx}"
            if options.numbering_mode == "by_lab"
            else str(listing_idx)
        )

    # Предварительный проход: собираем допустимые номера (и исходные, и итоговые) и приложения
    valid_nums: dict[str, set[str]] = {
        "figure": set(),
        "table": set(),
        "listing": set(),
        "formula": set(),
    }
    appendices: list[tuple[int, DocBlock, str, str]] = []
    app_label_to_assigned: dict[str, str] = {}
    valid_app_labels: set[str] = set()
    _saved_state = (
        current_section,
        current_appendix,
        app_seq,
        fig_slot_idx,
        table_idx,
        listing_idx,
        formula_idx,
        sec_fig_idx,
        sec_table_idx,
        sec_listing_idx,
        sec_formula_idx,
        app_fig_idx,
        app_table_idx,
        app_listing_idx,
        app_formula_idx,
    )
    for b_idx, b in enumerate(doc.blocks):
        if b.block_type == BlockType.APPENDIX:
            app_seq += 1
            assigned_lbl = appendix_label(app_seq)
            raw_lbl = str(b.meta.get("raw_label") or "").strip().upper()
            appendices.append((b_idx, b, assigned_lbl, raw_lbl))
            valid_app_labels.add(assigned_lbl)
            app_label_to_assigned.setdefault(assigned_lbl, assigned_lbl)
            if raw_lbl:
                app_label_to_assigned.setdefault(raw_lbl, assigned_lbl)
            if b.number:
                app_label_to_assigned.setdefault(b.number.strip().upper(), assigned_lbl)
            current_appendix = assigned_lbl
            current_section = None
            app_fig_idx = app_table_idx = app_listing_idx = app_formula_idx = 0
        elif b.block_type == BlockType.SECTION:
            current_appendix = None
            current_section = (b.number or "").strip() or None
            sec_fig_idx = sec_table_idx = sec_listing_idx = sec_formula_idx = 0
        elif b.block_type == BlockType.PAGE_BREAK_SECTION:
            current_appendix = None
            if b.meta.get("kind") in (
                "abstract",
                "terms",
                "abbreviations",
                "introduction",
                "conclusions",
                "references",
            ):
                current_section = None
        elif b.block_type in (BlockType.FIGURE, BlockType.FIGURE_GROUP, BlockType.DIAGRAM):
            valid_nums["figure"].add(_next_num("figure").upper())
            if b.number:
                valid_nums["figure"].add(b.number.strip().upper())
        elif b.block_type in (BlockType.TABLE, BlockType.EXTERNAL_TABLE):
            valid_nums["table"].add(_next_num("table").upper())
            if b.number:
                valid_nums["table"].add(b.number.strip().upper())
        elif b.block_type in (BlockType.LISTING, BlockType.EXTERNAL_LISTING):
            valid_nums["listing"].add(_next_num("listing").upper())
            if b.number:
                valid_nums["listing"].add(b.number.strip().upper())
        elif b.block_type == BlockType.FORMULA_BLOCK and b.number:
            valid_nums["formula"].add(_next_num("formula").upper())
            valid_nums["formula"].add(b.number.strip().upper())
    (
        current_section,
        current_appendix,
        app_seq,
        fig_slot_idx,
        table_idx,
        listing_idx,
        formula_idx,
        sec_fig_idx,
        sec_table_idx,
        sec_listing_idx,
        sec_formula_idx,
        app_fig_idx,
        app_table_idx,
        app_listing_idx,
        app_formula_idx,
    ) = _saved_state

    in_references = False
    in_terms_or_abbr = False
    reported_broken_refs: set[tuple[int, str, str]] = set()
    mentioned_apps: set[str] = set()
    first_seen_app_ranks: dict[str, int] = {}
    max_seen_app_rank = -1
    max_seen_app_lbl = ""
    reported_app_order: set[str] = set()

    for idx, b in enumerate(doc.blocks):
        if b.block_type == BlockType.APPENDIX:
            app_seq += 1
            assigned_lbl = appendix_label(app_seq)
            current_appendix = assigned_lbl
            current_section = None
            app_fig_idx = app_table_idx = app_listing_idx = app_formula_idx = 0
            in_references = False
            in_terms_or_abbr = False
            raw_lbl = str(b.meta.get("raw_label") or "").strip().upper()
            if raw_lbl in APPENDIX_FORBIDDEN_LABELS:
                issues.append(
                    ValidationIssue(
                        IssueLevel.WARNING,
                        f"Недопустимое обозначение приложения «{raw_lbl}» по пп. 7.4–7.6 правил ГУАП "
                        f"(исключены Ё, З, Й, О, Ч, Ъ, Ы, Ь, I, O); при сборке будет заменено на «{assigned_lbl}».",
                        idx,
                        target_tab="text",
                        source_line=b.source_line,
                    )
                )
            continue
        if b.block_type == BlockType.SECTION:
            current_appendix = None
            sec_num = (b.number or "").strip()
            current_section = sec_num or None
            sec_fig_idx = 0
            sec_table_idx = 0
            sec_listing_idx = 0
            sec_formula_idx = 0
            in_references = False
            in_terms_or_abbr = False
        elif b.block_type == BlockType.PAGE_BREAK_SECTION:
            current_appendix = None
            sp_kind = b.meta.get("kind")
            if sp_kind in (
                "abstract",
                "terms",
                "abbreviations",
                "introduction",
                "conclusions",
                "references",
            ):
                current_section = None
            in_references = sp_kind == "references"
            in_terms_or_abbr = sp_kind in ("terms", "abbreviations")

        # Проверка п. 3.14 ГУАП: минимум 3 записи в перечне сокращений
        if b.block_type == BlockType.TERM_TABLE and b.meta.get("kind") == "abbreviations":
            if len(b.rows) < 3:
                issues.append(
                    ValidationIssue(
                        IssueLevel.WARNING,
                        f"По п. 3.14 правил ГУАП в разделе «ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ» "
                        f"рекомендуется указывать не менее 3 записей (найдено: {len(b.rows)}).",
                        idx,
                        target_tab="text",
                        source_line=b.source_line,
                    )
                )

        # Проверка битых ссылок и порядка ссылок на приложения
        if (
            b.block_type in (*_TEXT_TYPES, BlockType.NOTE)
            and not in_references
            and not in_terms_or_abbr
            and b.meta.get("kind") not in ("abstract_stats", "abstract_keywords")
        ):
            for app_lbl in _extract_appendix_mentions_ordered(b.text):
                if app_lbl.isdigit() and int(app_lbl) >= 100:
                    continue
                assigned = app_label_to_assigned.get(app_lbl)
                if assigned is None:
                    dedup_key = (idx, "appendix", app_lbl)
                    if dedup_key not in reported_broken_refs:
                        reported_broken_refs.add(dedup_key)
                        issues.append(
                            ValidationIssue(
                                IssueLevel.WARNING,
                                f"Битая ссылка: в тексте упоминается «приложение {app_lbl}», "
                                f"но такого приложения нет в отчёте.",
                                idx,
                                target_tab="text",
                                source_line=b.source_line,
                            )
                        )
                    continue
                if current_appendix is None:
                    mentioned_apps.add(assigned)
                    rank = appendix_label_rank(assigned)
                    if rank is not None and assigned not in first_seen_app_ranks:
                        first_seen_app_ranks[assigned] = rank
                        if rank < max_seen_app_rank and assigned not in reported_app_order:
                            reported_app_order.add(assigned)
                            issues.append(
                                ValidationIssue(
                                    IssueLevel.WARNING,
                                    f"Нарушен порядок ссылок на приложения: «приложение {assigned}» "
                                    f"впервые упомянуто после «приложение {max_seen_app_lbl}».",
                                    idx,
                                    target_tab="text",
                                    source_line=b.source_line,
                                )
                            )
                        elif rank > max_seen_app_rank:
                            max_seen_app_rank = rank
                            max_seen_app_lbl = assigned

        # Проверка битых текстовых ссылок на рисунки / таблицы / листинги / формулы
        if (
            b.block_type in _TEXT_TYPES
            and not in_references
            and not in_terms_or_abbr
            and b.meta.get("kind") not in ("abstract_stats", "abstract_keywords")
        ):
            for kind, stem, label_acc in _BROKEN_REF_STEMS:
                for ref_num in sorted(_extract_mentioned_numbers(b.text, stem)):
                    if ref_num.isdigit() and int(ref_num) >= 1000:
                        continue
                    if ref_num not in valid_nums[kind]:
                        dedup_key = (idx, kind, ref_num)
                        if dedup_key not in reported_broken_refs:
                            reported_broken_refs.add(dedup_key)
                            issues.append(
                                ValidationIssue(
                                    IssueLevel.WARNING,
                                    f"Битая ссылка: в тексте упоминается «{label_acc} {ref_num}», "
                                    f"но объекта с таким номером нет в отчёте.",
                                    idx,
                                    target_tab="text",
                                    source_line=b.source_line,
                                )
                            )
            for sent in _SENTENCE_SPLIT_RE.split(b.text):
                if not _FORMULA_CTX_RE.search(sent):
                    continue
                for fm in _FORMULA_NUM_PAREN_RE.finditer(sent):
                    fnum = fm.group("num")
                    if fnum.isdigit() and int(fnum) >= 1000:
                        continue
                    if fnum not in valid_nums["formula"]:
                        dedup_key = (idx, "formula", fnum)
                        if dedup_key not in reported_broken_refs:
                            reported_broken_refs.add(dedup_key)
                            issues.append(
                                ValidationIssue(
                                    IssueLevel.WARNING,
                                    f"Битая ссылка: в тексте упоминается «формула ({fnum})», "
                                    f"но формулы с таким номером нет в отчёте.",
                                    idx,
                                    target_tab="text",
                                    source_line=b.source_line,
                                )
                            )

        expected_num: str | None = None
        if b.block_type in (BlockType.FIGURE, BlockType.FIGURE_GROUP, BlockType.DIAGRAM):
            expected_num = _next_num("figure")
        elif b.block_type in (BlockType.TABLE, BlockType.EXTERNAL_TABLE):
            expected_num = _next_num("table")
        elif b.block_type in (BlockType.LISTING, BlockType.EXTERNAL_LISTING):
            expected_num = _next_num("listing")
        elif b.block_type == BlockType.FORMULA_BLOCK and b.number:
            expected_num = _next_num("formula")

        display_num = expected_num or b.number

        # 1. незаполненные слоты
        if b.block_type in _SLOT_TYPES:
            what = _SLOT_TYPES[b.block_type]
            files = list(assets.get(b.slot_id, []))
            label = f"{_NAMES[b.block_type]} {display_num}".strip()
            if not files:
                issues.append(
                    ValidationIssue(
                        IssueLevel.ERROR,
                        f"Не заполнен слот {what}: {label}",
                        idx,
                        b.slot_id,
                        target_tab="assets",
                        source_line=b.source_line,
                    )
                )
            else:
                for f in files:
                    if not Path(f).is_file():
                        issues.append(
                            ValidationIssue(
                                IssueLevel.ERROR,
                                f"Файл слота {what} {label} не найден: {f}",
                                idx,
                                b.slot_id,
                                target_tab="assets",
                                source_line=b.source_line,
                            )
                        )
            # Проверка диапазона строк для внешнего листинга
            if b.block_type == BlockType.EXTERNAL_LISTING:
                line_start = b.meta.get("line_start")
                line_end = b.meta.get("line_end")
                if line_start is not None or line_end is not None:
                    range_desc = b.meta.get("line_range_raw") or f"{line_start or ''}-{line_end or ''}"
                    static_err = validate_line_range(None, line_start, line_end)
                    if static_err is not None:
                        issues.append(
                            ValidationIssue(
                                IssueLevel.ERROR,
                                f"Некорректный диапазон строк ({range_desc}) для {label}: {static_err}",
                                idx,
                                b.slot_id,
                                target_tab="text",
                                source_line=b.source_line,
                            )
                        )
                    elif files and Path(files[0]).is_file():
                        try:
                            raw_text = Path(files[0]).read_text(encoding="utf-8-sig", errors="replace")
                            total_lines = count_code_lines(raw_text)
                            file_err = validate_line_range(total_lines, line_start, line_end)
                            if file_err is not None:
                                issues.append(
                                    ValidationIssue(
                                        IssueLevel.ERROR,
                                        f"Диапазон строк ({range_desc}) для {label} выходит за границы файла: {file_err}",
                                        idx,
                                        b.slot_id,
                                        target_tab="text",
                                        source_line=b.source_line,
                                    )
                                )
                        except OSError:
                            pass
        # 1b. встроенные диаграммы gost-flow и mermaid
        if b.block_type == BlockType.DIAGRAM:
            engine = str(b.meta.get("engine") or b.language or "").lower()
            if engine == "gost-flow":
                syntax_err = validate_gost_flow(b.text)
                if syntax_err is not None:
                    code_start = b.meta.get("code_start_line")
                    exact_line = (
                        int(code_start) + syntax_err.line_no - 1
                        if code_start is not None
                        else b.source_line
                    )
                    issues.append(
                        ValidationIssue(
                            IssueLevel.ERROR,
                            f"Ошибка синтаксиса блок-схемы gost-flow (Рисунок {display_num}): {syntax_err.message}",
                            idx,
                            target_tab="text",
                            source_line=exact_line,
                        )
                    )
            elif engine == "mermaid":
                if is_mermaid_flowchart_code(b.text):
                    issues.append(
                        ValidationIssue(
                            IssueLevel.WARNING,
                            f"Рисунок {display_num} (Mermaid) содержит алгоритм (flowchart/graph) — "
                            f"для строгого ГОСТ 19.701-90 рекомендуется использовать блок ```gost-flow",
                            idx,
                            target_tab="text",
                            source_line=b.source_line,
                        )
                    )
                if not options.render_mermaid_online and find_cached_mermaid_png(b.text, cache_dirs) is None:
                    issues.append(
                        ValidationIssue(
                            IssueLevel.WARNING,
                            f"Рисунок {display_num} (Mermaid): онлайн-рендер выключен и кэш не найден — "
                            f"включите «Онлайн-рендер диаграмм Mermaid» в настройках вкладки 1 (иначе вставится заглушка)",
                            idx,
                            target_tab="title",
                            source_line=b.source_line,
                        )
                    )
        # 2. остатки меток
        for t in _block_texts(b):
            if "[ВСТАВИТЬ" in t.upper():
                issues.append(
                    ValidationIssue(
                        IssueLevel.ERROR,
                        f"Нераспознанная метка вставки в тексте: «{t.strip()[:80]}»",
                        idx,
                        target_tab="text",
                        source_line=b.source_line,
                    )
                )
                break
        # 3. упоминание в тексте
        if b.block_type in _STEMS and not _has_mention(
            doc.blocks,
            idx,
            expected_num,
            in_appendix=current_appendix is not None,
        ):
            label = f"{_NAMES[b.block_type]} {display_num}".strip()
            issues.append(
                ValidationIssue(
                    IssueLevel.WARNING,
                    f"Перед «{label}» нет упоминания в тексте ({_NAMES[b.block_type].lower()[:5]}...)",
                    idx,
                    b.slot_id or None,
                    target_tab="text",
                    source_line=b.source_line,
                )
            )

    # Проверка п. 7.1 правил ГУАП: на каждое приложение должна быть ссылка в тексте отчёта
    app_anchor_to_assigned: dict[str, str] = {}
    for _app_idx, app_b, assigned_lbl, _raw_lbl in appendices:
        aid = get_block_anchor_id(app_b)
        if aid:
            app_anchor_to_assigned[aid] = assigned_lbl
    if app_anchor_to_assigned:
        in_app_scan = False
        for b_scan in doc.blocks:
            if b_scan.block_type == BlockType.APPENDIX:
                in_app_scan = True
                continue
            if in_app_scan or b_scan.block_type not in (*_TEXT_TYPES, BlockType.NOTE):
                continue
            for prefix, aid, _s, _e in iter_xrefs(b_scan.text):
                if PREFIX_TO_KIND.get(prefix) == "appendix" and aid in app_anchor_to_assigned:
                    mentioned_apps.add(app_anchor_to_assigned[aid])

    for app_idx, app_b, assigned_lbl, _raw_lbl in appendices:
        if assigned_lbl not in mentioned_apps:
            issues.append(
                ValidationIssue(
                    IssueLevel.WARNING,
                    f"По п. 7.1 правил ГУАП на приложение {assigned_lbl} отсутствует ссылка в тексте отчёта.",
                    app_idx,
                    target_tab="text",
                    source_line=app_b.source_line,
                )
            )

    if options.include_references and not doc.references:
        issues.append(
            ValidationIssue(
                IssueLevel.WARNING,
                "Включён список использованных источников, но источники не найдены в тексте",
                target_tab="title",
            )
        )
    elif not options.include_references:
        cite_re = re.compile(
            r"\[\s*\d+(?:\s*(?:[-–—]\s*\d+|,\s*\d+))*"
            r"(?:\s*,\s*(?:с|c|стр|pp?|т|вып|разд|гл)\.?\s*[\d\s\-–—,]+)?\s*\]",
            re.IGNORECASE,
        )
        in_refs_scan = False
        first_cite_line: int | None = None
        for b in doc.blocks:
            if b.block_type == BlockType.PAGE_BREAK_SECTION:
                in_refs_scan = b.meta.get("kind") == "references"
                continue
            if b.block_type in (BlockType.SECTION, BlockType.APPENDIX):
                in_refs_scan = False
            if in_refs_scan or b.block_type in (BlockType.LISTING, BlockType.EXTERNAL_LISTING, BlockType.FORMULA_BLOCK):
                continue
            if b.text and cite_re.search(b.text):
                first_cite_line = b.source_line
                break
        if doc.references or first_cite_line is not None:
            if doc.references and first_cite_line is not None:
                msg = (
                    f"В документе есть источники ({len(doc.references)}) и ссылки вида [N], "
                    "но опция «Включить список использованных источников» выключена — раздел не попадёт в .docx."
                )
            elif doc.references:
                msg = (
                    f"В документе найдены источники ({len(doc.references)}), "
                    "но опция «Включить список использованных источников» выключена — раздел не попадёт в .docx."
                )
            else:
                msg = (
                    "В тексте найдены ссылки вида [N], "
                    "но опция «Включить список использованных источников» выключена — раздел не попадёт в .docx."
                )
            issues.append(
                ValidationIssue(
                    IssueLevel.WARNING,
                    msg,
                    target_tab="title",
                    source_line=first_cite_line,
                )
            )

    # Контекстные проверки по типу работы (doc_type)
    def _heading_norm(b: DocBlock) -> str:
        return re.sub(r"^[\d.\s]+", "", (b.text or "").strip()).upper()

    if spec.recommend_abstract:
        has_abstract = any(
            (b.block_type == BlockType.PAGE_BREAK_SECTION and b.meta.get("kind") == "abstract")
            or (b.block_type in _HEADINGS and _heading_norm(b).startswith("РЕФЕРАТ"))
            for b in doc.blocks
        )
        if not has_abstract:
            issues.append(
                ValidationIssue(
                    IssueLevel.WARNING,
                    f"Для типа работы «{spec.name}» рекомендуется раздел «РЕФЕРАТ» (ГОСТ 7.32-2017).",
                    target_tab="text",
                )
            )

    if spec.require_intro_and_conclusion:
        has_intro = any(
            (b.block_type == BlockType.PAGE_BREAK_SECTION and b.meta.get("kind") == "introduction")
            or (
                b.block_type in _HEADINGS
                and _heading_norm(b).startswith("ВВЕДЕНИЕ")
            )
            for b in doc.blocks
        )
        has_conclusion = any(
            (b.block_type == BlockType.PAGE_BREAK_SECTION and b.meta.get("kind") == "conclusions")
            or (
                b.block_type in _HEADINGS
                and _heading_norm(b).startswith(("ЗАКЛЮЧЕНИЕ", "ВЫВОДЫ", "ВЫВОД"))
            )
            for b in doc.blocks
        )
        if not has_intro:
            issues.append(
                ValidationIssue(
                    IssueLevel.WARNING,
                    f"Для типа работы «{spec.name}» рекомендуется раздел «ВВЕДЕНИЕ».",
                    target_tab="text",
                )
            )
        if not has_conclusion:
            issues.append(
                ValidationIssue(
                    IssueLevel.WARNING,
                    f"Для типа работы «{spec.name}» рекомендуется раздел «ЗАКЛЮЧЕНИЕ» (или «Выводы»).",
                    target_tab="text",
                )
            )

    if spec.recommend_toc and not options.include_toc:
        issues.append(
            ValidationIssue(
                IssueLevel.WARNING,
                f"Для типа работы «{spec.name}» рекомендуется включить автосодержание (СОДЕРЖАНИЕ).",
                target_tab="title",
            )
        )

    if spec.require_references_section or spec.min_references > 0:
        has_refs_section = any(
            (b.block_type == BlockType.PAGE_BREAK_SECTION and b.meta.get("kind") == "references")
            or (
                b.block_type in _HEADINGS
                and any(
                    kw in b.text.strip().upper()
                    for kw in ("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "БИБЛИОГРАФИЧЕСКИЙ СПИСОК", "СПИСОК ЛИТЕРАТУРЫ")
                )
            )
            for b in doc.blocks
        )
        refs_count = len(doc.references)
        if spec.require_references_section and not has_refs_section and refs_count == 0:
            issues.append(
                ValidationIssue(
                    IssueLevel.WARNING,
                    f"Для типа работы «{spec.name}» отсутствует раздел «СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ».",
                    target_tab="text",
                )
            )
        elif spec.min_references > 0 and refs_count < spec.min_references:
            issues.append(
                ValidationIssue(
                    IssueLevel.WARNING,
                    f"Для типа работы «{spec.name}» рекомендуется не менее {spec.min_references} "
                    f"источников (сейчас: {refs_count}).",
                    target_tab="text",
                )
            )

    if raw_markdown:
        for bib_issue in check_bibliography_consistency(raw_markdown):
            issues.append(
                ValidationIssue(
                    IssueLevel.WARNING,
                    f"Библиография: {bib_issue.message}",
                    target_tab="text",
                    source_line=bib_issue.source_line,
                )
            )

    issues.extend(_validate_cross_references(doc.blocks))
    issues.extend(_validate_footnotes(doc))
    return issues


def _validate_footnotes(doc: ReportDocument) -> list[ValidationIssue]:
    """Проверить ссылки ``[^id]`` без определения и неиспользуемые определения сносок."""
    out: list[ValidationIssue] = []
    defs = list(getattr(doc, "footnotes", None) or [])
    defs_by_id = {fn.note_id: fn for fn in defs}
    refs = collect_document_footnote_refs(doc)
    used_ids: set[str] = set()
    reported_missing: set[str] = set()

    for note_id, src_line in refs:
        if note_id in defs_by_id:
            used_ids.add(note_id)
        elif note_id not in reported_missing:
            reported_missing.add(note_id)
            out.append(
                ValidationIssue(
                    IssueLevel.WARNING,
                    f"Сноска [^{note_id}] не имеет определения вида [^{note_id}]: Текст.",
                    target_tab="text",
                    source_line=src_line,
                )
            )

    for fn in defs:
        if fn.note_id not in used_ids:
            out.append(
                ValidationIssue(
                    IssueLevel.WARNING,
                    f"Определение сноски [^{fn.note_id}] не используется в тексте отчёта.",
                    target_tab="text",
                    source_line=fn.source_line,
                )
            )
    return out


def _iter_plain_text_spans(tokens: Sequence[Mapping[str, object]]) -> list[str]:
    spans: list[str] = []
    for tok in tokens:
        t = tok.get("type")
        if t in ("math", "hyperlink") or tok.get("code"):
            continue
        txt = tok.get("text")
        if isinstance(txt, str) and txt:
            spans.append(txt)
    return spans


def _validate_cross_references(blocks: Sequence[DocBlock]) -> list[ValidationIssue]:
    """Проверить дубликаты ``{#id}``, несуществующие ссылки и несовпадение типов ``[тип:id]``."""
    out: list[ValidationIssue] = []
    anchors: dict[str, tuple[str, int | None]] = {}

    for idx, block in enumerate(blocks):
        aid = get_block_anchor_id(block)
        if not aid:
            continue
        kind = block_anchor_kind(block)
        if kind is None:
            continue
        if aid in anchors:
            prev_line = anchors[aid][1]
            where = f" (ранее на стр. {prev_line})" if prev_line else ""
            out.append(
                ValidationIssue(
                    IssueLevel.ERROR,
                    f"Дублирующаяся метка {{#{aid}}}{where}.",
                    block_index=idx,
                    target_tab="text",
                    source_line=block.source_line,
                )
            )
            continue
        anchors[aid] = (kind, block.source_line)

    def _check_text(
        text: str,
        *,
        block_index: int,
        source_line: int | None,
    ) -> None:
        for prefix, aid, _start, _end in iter_xrefs(text):
            expected_kind = PREFIX_TO_KIND[prefix]
            entry = anchors.get(aid)
            if entry is None:
                out.append(
                    ValidationIssue(
                        IssueLevel.ERROR,
                        f"Кросс-ссылка [{prefix}:{aid}] указывает на несуществующую метку {{#{aid}}}.",
                        block_index=block_index,
                        target_tab="text",
                        source_line=source_line,
                    )
                )
                continue
            actual_kind, _target_line = entry
            if actual_kind != expected_kind:
                out.append(
                    ValidationIssue(
                        IssueLevel.ERROR,
                        f"Несовпадение типа ссылки [{prefix}:{aid}]: ожидается "
                        f"{KIND_RU_NOM[expected_kind]}, но метка {{#{aid}}} относится к "
                        f"объекту типа «{KIND_RU_NOM[actual_kind]}».",
                        block_index=block_index,
                        target_tab="text",
                        source_line=source_line,
                    )
                )

    for idx, block in enumerate(blocks):
        bt = block.block_type
        # Пропускаем блоки кода, формулы и библиографические элементы
        if bt in (
            BlockType.LISTING,
            BlockType.EXTERNAL_LISTING,
            BlockType.DIAGRAM,
            BlockType.FORMULA_BLOCK,
        ):
            continue

        if bt in (BlockType.PARAGRAPH, BlockType.LIST_ITEM):
            inlines = block.meta.get("inlines")
            if isinstance(inlines, list) and inlines:
                for span in _iter_plain_text_spans(inlines):
                    _check_text(span, block_index=idx, source_line=block.source_line)
            else:
                _check_text(block.text, block_index=idx, source_line=block.source_line)
            continue

        if bt == BlockType.NOTE:
            mode = block.meta.get("mode", "single")
            if mode == "group":
                for item in block.items or []:
                    inlines = item.get("inlines")
                    line = item.get("source_line") or block.source_line
                    if isinstance(inlines, list) and inlines:
                        for span in _iter_plain_text_spans(inlines):
                            _check_text(span, block_index=idx, source_line=line)
                    else:
                        _check_text(str(item.get("text", "")), block_index=idx, source_line=line)
            else:
                inlines = block.meta.get("inlines")
                if isinstance(inlines, list) and inlines:
                    for span in _iter_plain_text_spans(inlines):
                        _check_text(span, block_index=idx, source_line=block.source_line)
                else:
                    _check_text(block.text, block_index=idx, source_line=block.source_line)
            continue

        if bt in (BlockType.TABLE, BlockType.EXTERNAL_TABLE):
            raw_rows = block.meta.get("raw_rows")
            rows_src = raw_rows if isinstance(raw_rows, list) else block.rows
            for row in rows_src:
                for cell in row:
                    if isinstance(cell, str) and ":" in cell and "[" in cell:
                        # Простая защита от инлайн-кода/формул внутри ячейки
                        stripped = re.sub(r"`[^`\n]+`|\$[^$\n]+\$", "", cell)
                        _check_text(stripped, block_index=idx, source_line=block.source_line)
            for note_item in block.meta.get("notes") or []:
                inlines = note_item.get("inlines") if isinstance(note_item, dict) else None
                line = (note_item.get("source_line") if isinstance(note_item, dict) else None) or block.source_line
                if isinstance(inlines, list) and inlines:
                    for span in _iter_plain_text_spans(inlines):
                        _check_text(span, block_index=idx, source_line=line)
                elif isinstance(note_item, dict):
                    _check_text(str(note_item.get("text", "")), block_index=idx, source_line=line)
            continue

        if bt == BlockType.TERM_TABLE:
            for row in block.rows:
                for cell in row:
                    if isinstance(cell, str) and ":" in cell and "[" in cell:
                        stripped = re.sub(r"`[^`\n]+`|\$[^$\n]+\$", "", cell)
                        _check_text(stripped, block_index=idx, source_line=block.source_line)
            continue

        if bt in (BlockType.FIGURE, BlockType.DIAGRAM):
            fig_note = block.meta.get("fig_note")
            if isinstance(fig_note, dict):
                inlines = fig_note.get("inlines")
                line = fig_note.get("source_line") or block.source_line
                if isinstance(inlines, list) and inlines:
                    for span in _iter_plain_text_spans(inlines):
                        _check_text(span, block_index=idx, source_line=line)
                else:
                    _check_text(str(fig_note.get("text", "")), block_index=idx, source_line=line)

    return out


def has_errors(issues: Sequence[ValidationIssue]) -> bool:
    return any(i.level == IssueLevel.ERROR for i in issues)
