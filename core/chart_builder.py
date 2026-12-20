"""Конструктор академических графиков из таблиц (matplotlib, 300 DPI).

Модуль полностью автономен, не зависит от PySide6 и не использует
``matplotlib.pyplot`` (работает напрямую через ``Figure`` + ``FigureCanvasAgg``).
"""

from __future__ import annotations

from dataclasses import dataclass, field
import io
from pathlib import Path
import re
from typing import Sequence

from matplotlib import font_manager
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure

from core.models import BlockType, ReportDocument
from core.tables_import import (
    Table,
    TableImportError,
    load_table_from_csv,
    load_table_from_xlsx,
)


CHART_TYPES: tuple[tuple[str, str], ...] = (
    ("line", "Линейный график"),
    ("bar", "Столбчатая диаграмма"),
    ("scatter", "Точечная диаграмма"),
)

ACADEMIC_PALETTE: tuple[str, ...] = (
    "#1F4E79",  # тёмно-синий
    "#B83A2D",  # кирпично-красный
    "#2E7D32",  # тёмно-зелёный
    "#7B3F8C",  # фиолетовый
    "#C67B00",  # янтарный
    "#37474F",  # графитовый
)

_MARKERS: tuple[str, ...] = ("o", "s", "^", "D", "v", "P")
_WHITESPACE_NUM_RE = re.compile(r"[\s\u00a0\u2009\u202f]+")

_CACHED_FONT_NAME: str | None = None


class ChartBuildError(ValueError):
    """Ошибка подготовки данных или построения графика."""


@dataclass
class ChartConfig:
    """Параметры построения академического графика."""

    chart_type: str = "line"  # "line" | "bar" | "scatter"
    x_col: int = 0
    y_cols: list[int] = field(default_factory=lambda: [1])
    x_label: str = ""
    y_label: str = ""
    title: str = ""
    show_title: bool = False
    show_grid: bool = True
    show_markers: bool = True
    show_legend: bool | None = None  # None = авто (показывать при >1 серии Y)
    dpi: int = 300
    width_in: float = 6.3
    height_in: float = 3.8


@dataclass
class MarkdownTableSource:
    """Таблица, извлечённая из Markdown-текста отчёта."""

    index: int
    number: str
    caption: str
    rows: Table

    @property
    def display_label(self) -> str:
        num = f"Таблица {self.number}" if self.number else f"Таблица #{self.index}"
        cap = f" – {self.caption}" if self.caption else ""
        return f"{num}{cap} ({len(self.rows)}×{max((len(r) for r in self.rows), default=0)})"


@dataclass
class ExtractedSeries:
    """Извлечённые числовые/категориальные серии из таблицы."""

    x_name: str
    x_is_numeric: bool
    x_numeric: list[float]
    x_labels: list[str]
    y_names: list[str]
    y_series: list[list[float]]
    skipped_rows: int = 0


def resolve_academic_font() -> str:
    """Выбрать Times New Roman, если доступен в системе, иначе DejaVu Serif."""
    global _CACHED_FONT_NAME
    if _CACHED_FONT_NAME is not None:
        return _CACHED_FONT_NAME
    available = {f.name.lower(): f.name for f in font_manager.fontManager.ttflist}
    for candidate in ("times new roman", "liberation serif", "dejavu serif"):
        if candidate in available:
            _CACHED_FONT_NAME = available[candidate]
            return _CACHED_FONT_NAME
    _CACHED_FONT_NAME = "DejaVu Serif"
    return _CACHED_FONT_NAME


def parse_numeric(value: object) -> float | None:
    """Распознать число с поддержкой русской десятичной запятой и пробелов тысяч."""
    if value is None:
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    text = str(value).strip()
    if not text:
        return None
    # Заменяем типографский минус и убираем пробелы-разделители тысяч
    text = text.replace("\u2212", "-").replace("–", "-")
    text = _WHITESPACE_NUM_RE.sub("", text)
    if not text:
        return None
    # Русская десятичная запятая (1,25 -> 1.25)
    if "," in text and "." not in text:
        if text.count(",") == 1:
            text = text.replace(",", ".")
        else:
            return None
    try:
        val = float(text)
    except ValueError:
        return None
    if val != val:  # NaN
        return None
    return val


def load_table_rows_from_file(path: Path | str) -> Table:
    """Загрузить строки таблицы из CSV или XLSX файла."""
    p = Path(path)
    try:
        if p.suffix.lower() in (".xlsx", ".xlsm"):
            rows = load_table_from_xlsx(p)
        else:
            rows = load_table_from_csv(p)
    except (TableImportError, OSError) as exc:
        raise ChartBuildError(f"Не удалось загрузить таблицу {p.name}: {exc}") from exc
    if len(rows) < 2:
        raise ChartBuildError("Таблица должна содержать минимум строку заголовков и 1 строку данных.")
    return rows


def extract_markdown_tables(doc: ReportDocument) -> list[MarkdownTableSource]:
    """Извлечь все Markdown-таблицы (BlockType.TABLE) из разобранного документа."""
    result: list[MarkdownTableSource] = []
    idx = 0
    for block in doc.blocks:
        if block.block_type == BlockType.TABLE and len(block.rows) >= 2:
            idx += 1
            result.append(
                MarkdownTableSource(
                    index=idx,
                    number=block.number,
                    caption=block.caption,
                    rows=[list(r) for r in block.rows],
                )
            )
    return result


def get_table_headers(rows: Sequence[Sequence[str]]) -> list[str]:
    """Вернуть список заголовков столбцов таблицы (с подстановкой «Столбец N» для пустых)."""
    if not rows:
        return []
    ncols = max((len(r) for r in rows), default=0)
    header_row = rows[0]
    headers: list[str] = []
    for c in range(ncols):
        raw = str(header_row[c]).strip() if c < len(header_row) else ""
        headers.append(raw or f"Столбец {c + 1}")
    return headers


def extract_table_series(
    rows: Sequence[Sequence[str]],
    x_col: int,
    y_cols: Sequence[int],
) -> ExtractedSeries:
    """Извлечь очищенные данные X и серий Y из таблицы, пропуская нечисловые строки."""
    if len(rows) < 2:
        raise ChartBuildError("Таблица содержит слишком мало строк для построения графика.")
    headers = get_table_headers(rows)
    ncols = len(headers)
    if not (0 <= x_col < ncols):
        raise ChartBuildError(f"Некорректный индекс столбца X: {x_col}.")
    valid_y_cols = [c for c in y_cols if 0 <= c < ncols]
    if not valid_y_cols:
        raise ChartBuildError("Выберите хотя бы один столбец Y для построения графика.")

    raw_x: list[str] = []
    y_lists: list[list[float]] = [[] for _ in valid_y_cols]
    skipped = 0

    for row in rows[1:]:
        parsed_y: list[float] = []
        row_ok = True
        for c in valid_y_cols:
            cell = row[c] if c < len(row) else ""
            num = parse_numeric(cell)
            if num is None:
                row_ok = False
                break
            parsed_y.append(num)
        if not row_ok:
            skipped += 1
            continue
        x_cell = str(row[x_col]).strip() if x_col < len(row) else ""
        raw_x.append(x_cell or str(len(raw_x) + 1))
        for s_idx, val in enumerate(parsed_y):
            y_lists[s_idx].append(val)

    if not raw_x:
        raise ChartBuildError(
            "В выбранных столбцах Y не найдено числовых строк для построения графика."
        )

    parsed_x = [parse_numeric(v) for v in raw_x]
    x_is_numeric = all(v is not None for v in parsed_x)
    x_numeric = [float(v) for v in parsed_x if v is not None] if x_is_numeric else []

    return ExtractedSeries(
        x_name=headers[x_col],
        x_is_numeric=x_is_numeric,
        x_numeric=x_numeric,
        x_labels=raw_x,
        y_names=[headers[c] for c in valid_y_cols],
        y_series=y_lists,
        skipped_rows=skipped,
    )


def render_chart_png(
    rows: Sequence[Sequence[str]],
    config: ChartConfig,
    *,
    output_path: Path | str | None = None,
) -> bytes:
    """Построить академический график по табличным данным и вернуть байты PNG."""
    chart_type = config.chart_type.strip().lower()
    if chart_type not in ("line", "bar", "scatter"):
        raise ChartBuildError(f"Неподдерживаемый тип графика: {config.chart_type}")

    series = extract_table_series(rows, config.x_col, config.y_cols)
    font_name = resolve_academic_font()

    fig = Figure(
        figsize=(max(3.0, config.width_in), max(2.2, config.height_in)),
        dpi=max(72, int(config.dpi)),
        facecolor="white",
    )
    FigureCanvasAgg(fig)
    ax = fig.add_subplot(111)
    ax.set_facecolor("white")

    n_points = len(series.x_labels)
    n_series = len(series.y_series)

    if chart_type == "bar":
        positions = list(range(n_points))
        group_width = 0.78
        bar_width = group_width / max(1, n_series)
        for idx, (y_name, y_vals) in enumerate(zip(series.y_names, series.y_series)):
            offset = (idx - (n_series - 1) / 2.0) * bar_width
            xs = [p + offset for p in positions]
            color = ACADEMIC_PALETTE[idx % len(ACADEMIC_PALETTE)]
            ax.bar(
                xs,
                y_vals,
                width=bar_width * 0.94,
                label=y_name,
                color=color,
                edgecolor="#222222",
                linewidth=0.5,
                zorder=3,
            )
        ax.set_xticks(positions)
        ax.set_xticklabels(series.x_labels, fontname=font_name, fontsize=10, color="#000000")
        if n_points > 8:
            for tick in ax.get_xticklabels():
                tick.set_rotation(30)
                tick.set_horizontalalignment("right")
    elif chart_type == "scatter":
        xs = series.x_numeric if series.x_is_numeric else list(range(n_points))
        for idx, (y_name, y_vals) in enumerate(zip(series.y_names, series.y_series)):
            color = ACADEMIC_PALETTE[idx % len(ACADEMIC_PALETTE)]
            marker = _MARKERS[idx % len(_MARKERS)]
            ax.scatter(
                xs,
                y_vals,
                s=38,
                marker=marker,
                label=y_name,
                color=color,
                edgecolors="#111111",
                linewidths=0.45,
                zorder=3,
            )
        if not series.x_is_numeric:
            ax.set_xticks(list(range(n_points)))
            ax.set_xticklabels(series.x_labels, fontname=font_name, fontsize=10, color="#000000")
    else:  # line
        xs = series.x_numeric if series.x_is_numeric else list(range(n_points))
        for idx, (y_name, y_vals) in enumerate(zip(series.y_names, series.y_series)):
            color = ACADEMIC_PALETTE[idx % len(ACADEMIC_PALETTE)]
            marker = _MARKERS[idx % len(_MARKERS)] if config.show_markers else None
            ax.plot(
                xs,
                y_vals,
                marker=marker,
                linewidth=1.6,
                markersize=5.0,
                label=y_name,
                color=color,
                zorder=3,
            )
        if not series.x_is_numeric:
            ax.set_xticks(list(range(n_points)))
            ax.set_xticklabels(series.x_labels, fontname=font_name, fontsize=10, color="#000000")

    # Чёткие чёрные оси и шрифт Times New Roman
    for spine in ax.spines.values():
        spine.set_color("#000000")
        spine.set_linewidth(0.9)

    ax.tick_params(
        axis="both",
        colors="#000000",
        labelsize=10,
        direction="out",
        width=0.8,
        length=4,
    )
    for label in ax.get_xticklabels() + ax.get_yticklabels():
        label.set_fontname(font_name)
        label.set_color("#000000")

    if config.show_grid:
        ax.set_axisbelow(True)
        ax.grid(True, linestyle="--", linewidth=0.6, color="#BFBFBF", alpha=0.85)
    else:
        ax.grid(False)

    x_lbl = config.x_label.strip() if config.x_label.strip() else series.x_name
    y_lbl = (
        config.y_label.strip()
        if config.y_label.strip()
        else (series.y_names[0] if len(series.y_names) == 1 else "Значение")
    )
    ax.set_xlabel(x_lbl, fontname=font_name, fontsize=11, color="#000000", labelpad=6)
    ax.set_ylabel(y_lbl, fontname=font_name, fontsize=11, color="#000000", labelpad=6)

    if config.show_title and config.title.strip():
        ax.set_title(
            config.title.strip(),
            fontname=font_name,
            fontsize=11.5,
            color="#000000",
            pad=10,
        )

    want_legend = config.show_legend if config.show_legend is not None else (n_series > 1)
    if want_legend:
        legend = ax.legend(
            frameon=True,
            facecolor="white",
            edgecolor="#666666",
            framealpha=0.95,
            prop={"family": font_name, "size": 9.5},
        )
        for text in legend.get_texts():
            text.set_color("#000000")

    fig.tight_layout(pad=0.9)

    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=max(72, int(config.dpi)), facecolor="white")
    png_bytes = buf.getvalue()

    if output_path is not None:
        out = Path(output_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_bytes(png_bytes)

    return png_bytes
