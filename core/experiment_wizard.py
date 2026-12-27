"""Headless-логика мастера «Excel/CSV замеров → ГОСТ-таблица + график 300 DPI» (без PySide6).

Переиспользует ``core/tables_import.py``, ``core/table_markdown.py`` и ``core/chart_builder.py``.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
import re
from typing import Mapping, Sequence

import openpyxl

from core.chart_builder import (
    ChartBuildError,
    ChartConfig,
    get_table_headers,
    parse_numeric,
    render_chart_png,
)
from core.table_markdown import MarkdownTableModel, serialize_markdown_table
from core.tables_import import (
    Table,
    TableImportError,
    load_table_from_clipboard_text,
    load_table_from_csv,
    load_table_from_xlsx,
)


class ExperimentWizardError(ValueError):
    """Ошибка подготовки данных эксперимента или сборки фрагмента."""


def sanitize_anchor_id(raw: str, prefix: str) -> str:
    """Нормализовать идентификатор якоря ``{#id}`` для ГОСТ-ссылок."""
    cleaned = re.sub(r"[^A-Za-z0-9_-]+", "_", (raw or "").strip()).strip("_")
    if not cleaned:
        return prefix
    return cleaned


def list_xlsx_sheet_names(path: str | Path) -> list[str]:
    """Вернуть список листов в файле ``.xlsx`` (read-only)."""
    src = Path(path)
    if not src.is_file():
        raise TableImportError(f"Файл не найден: {src}")
    if src.suffix.lower() not in (".xlsx", ".xlsm"):
        return []
    wb = openpyxl.load_workbook(src, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def load_experiment_table_file(
    path: str | Path,
    *,
    sheet_name: str | None = None,
) -> Table:
    """Загрузить таблицу замеров из ``.xlsx`` или ``.csv``."""
    src = Path(path)
    suffix = src.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        return load_table_from_xlsx(src, sheet_name=sheet_name)
    if suffix in (".csv", ".tsv", ".txt"):
        return load_table_from_csv(src)
    raise TableImportError(f"Неподдерживаемый формат файла: {src.suffix or src.name}")


def load_experiment_table_clipboard(text: str) -> Table:
    """Загрузить таблицу замеров из буфера обмена."""
    return load_table_from_clipboard_text(text)


def detect_numeric_columns(rows: Sequence[Sequence[str]]) -> list[int]:
    """Определить индексы столбцов, содержащих числовые данные (строки 1..N)."""
    if len(rows) < 2:
        return []
    max_cols = max((len(r) for r in rows), default=0)
    numeric_cols: list[int] = []
    for col in range(max_cols):
        total = 0
        parsed_ok = 0
        for row in rows[1:]:
            if col >= len(row):
                continue
            cell = str(row[col]).strip()
            if not cell:
                continue
            total += 1
            if parse_numeric(cell) is not None:
                parsed_ok += 1
        if total > 0 and parsed_ok == total:
            numeric_cols.append(col)
    return numeric_cols


def _format_number(value: float, decimals: int, decimal_comma: bool) -> str:
    prec = max(0, min(6, int(decimals)))
    formatted = f"{value:.{prec}f}"
    if decimal_comma:
        formatted = formatted.replace(".", ",")
    return formatted


def format_rounded_table(
    rows: Sequence[Sequence[str]],
    *,
    decimals: int = 2,
    column_decimals: Mapping[int, int] | None = None,
    decimal_comma: bool = True,
) -> Table:
    """Вернуть копию таблицы с округлением числовых ячеек (заголовок не меняется).

    На входе принимает и десятичную точку, и запятую.
    """
    if not rows:
        return []
    col_overrides = column_decimals or {}
    out: Table = [list(rows[0])]
    for row in rows[1:]:
        new_row: list[str] = []
        for col_idx, raw_cell in enumerate(row):
            cell = str(raw_cell).strip()
            if not cell:
                new_row.append("")
                continue
            num = parse_numeric(cell)
            if num is None:
                new_row.append(cell)
            else:
                prec = col_overrides.get(col_idx, decimals)
                new_row.append(_format_number(num, prec, decimal_comma))
        out.append(new_row)
    return out


@dataclass
class ExperimentSpec:
    """Параметры сборки пары «ГОСТ-таблица + график 300 DPI»."""

    rows: Table
    table_caption: str = "Результаты измерений"
    table_anchor: str = "tbl_exp_1"
    figure_caption: str = "График результатов измерений"
    figure_anchor: str = "fig_exp_1"
    decimals: int = 2
    column_decimals: dict[int, int] = field(default_factory=dict)
    decimal_comma: bool = True
    chart_type: str = "line"  # "line" | "bar" | "scatter"
    x_col: int = 0
    y_cols: list[int] = field(default_factory=list)
    x_label: str = ""
    y_label: str = ""
    show_grid: bool = True
    show_markers: bool = True
    include_intro_sentence: bool = True

    def normalized_chart_config(self, *, dpi: int = 300) -> ChartConfig:
        headers = get_table_headers(self.rows)
        y_list = list(self.y_cols)
        if not y_list:
            num_cols = detect_numeric_columns(self.rows)
            y_list = [c for c in num_cols if c != self.x_col] or ([1] if len(headers) > 1 else [0])
        x_lbl = self.x_label.strip() or (headers[self.x_col] if 0 <= self.x_col < len(headers) else "")
        y_lbl = self.y_label.strip() or (
            headers[y_list[0]] if len(y_list) == 1 and 0 <= y_list[0] < len(headers) else ""
        )
        return ChartConfig(
            chart_type=self.chart_type,
            x_col=self.x_col,
            y_cols=y_list,
            x_label=x_lbl,
            y_label=y_lbl,
            title=self.figure_caption.strip(),
            show_title=False,
            show_grid=self.show_grid,
            show_markers=self.show_markers,
            dpi=dpi,
        )


def build_experiment_markdown(spec: ExperimentSpec) -> str:
    """Сформировать готовый Markdown-фрагмент: вводная + таблица ГОСТ + слот графика."""
    if len(spec.rows) < 2:
        raise ExperimentWizardError("Таблица замеров должна содержать строку заголовков и хотя бы одну строку данных.")

    tbl_anchor = sanitize_anchor_id(spec.table_anchor, "tbl_exp")
    fig_anchor = sanitize_anchor_id(spec.figure_anchor, "fig_exp")
    tbl_caption = (spec.table_caption or "Результаты измерений").strip()
    fig_caption = (spec.figure_caption or "График результатов измерений").strip()

    formatted = format_rounded_table(
        spec.rows,
        decimals=spec.decimals,
        column_decimals=spec.column_decimals,
        decimal_comma=spec.decimal_comma,
    )
    model = MarkdownTableModel(
        headers=list(formatted[0]),
        rows=[list(r) for r in formatted[1:]],
        caption=tbl_caption,
        anchor_id=tbl_anchor,
    )
    table_md = serialize_markdown_table(model)

    parts: list[str] = []
    if spec.include_intro_sentence:
        parts.append(
            f"Результаты проведённых измерений приведены в таблице [табл:{tbl_anchor}] "
            f"и проиллюстрированы на рисунке [рис:{fig_anchor}]."
        )
    parts.append(table_md)
    parts.append(f"[ВСТАВИТЬ СКРИНШОТ: {fig_caption} {{#{fig_anchor}}}]")
    return "\n\n".join(parts)


def render_experiment_chart(
    spec: ExperimentSpec,
    *,
    output_path: str | Path | None = None,
    dpi: int = 300,
) -> bytes:
    """Построить академический график (300 DPI) по данным эксперимента."""
    if len(spec.rows) < 2:
        raise ChartBuildError("Недостаточно данных для построения графика.")
    cfg = spec.normalized_chart_config(dpi=dpi)
    return render_chart_png(spec.rows, cfg, output_path=output_path)
