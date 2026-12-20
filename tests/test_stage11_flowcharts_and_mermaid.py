"""Автотесты этапа 3/4 v1.2.0: ГОСТ 19.701-90 блок-схемы, Mermaid, UI и интеграция."""

from __future__ import annotations

import ast
import io
import json
from pathlib import Path
from unittest.mock import patch
import urllib.error
import xml.etree.ElementTree as ET
import zipfile

from docx import Document
from PIL import Image
import pytest

from core.docx_builder import build_report
from core.gost_flowchart import (
    DoWhileNode,
    FlowchartSyntaxError,
    ForNode,
    IfNode,
    SwitchNode,
    WhileNode,
    compute_flowchart_layout,
    list_python_functions,
    parse_gost_flow,
    python_function_to_gost_flow,
    render_flowchart_png,
    render_flowchart_svg,
    validate_gost_flow,
)
from core.mermaid_renderer import (
    MermaidRenderError,
    find_cached_mermaid_png,
    is_mermaid_flowchart_code,
    mermaid_cache_key,
    render_mermaid_to_png,
)
from core.models import BlockType, ProjectDraft, ReportOptions, TitleData
from core.parser import parse_markdown
from core.project_io import load_project_bundle, save_project_bundle
from core.prompt_builder import PromptParams, build_prompt
from core.validator import IssueLevel, validate_report

_SAMPLE_PNG_BYTES: bytes | None = None


def _make_valid_png_bytes(size: tuple[int, int] = (120, 80)) -> bytes:
    global _SAMPLE_PNG_BYTES
    if _SAMPLE_PNG_BYTES is None or size != (120, 80):
        img = Image.new("RGB", size, (255, 255, 255))
        buf = io.BytesIO()
        img.save(buf, format="PNG", dpi=(150, 150))
        data = buf.getvalue()
        if size == (120, 80):
            _SAMPLE_PNG_BYTES = data
        return data
    return _SAMPLE_PNG_BYTES


def _shapes_overlap(a, b, eps: float = 0.5) -> bool:
    return not (
        a.x + a.w <= b.x + eps
        or b.x + b.w <= a.x + eps
        or a.y + a.h <= b.y + eps
        or b.y + b.h <= a.y + eps
    )


def _assert_layout_invariants(layout) -> None:
    # 1. Все сегменты строго ортогональные
    for seg in layout.segments:
        is_vert = abs(seg.x1 - seg.x2) < 1e-5
        is_horiz = abs(seg.y1 - seg.y2) < 1e-5
        assert is_vert or is_horiz, f"Неортогональный сегмент: {seg}"
        assert seg.x1 >= 0 and seg.x2 >= 0 and seg.y1 >= 0 and seg.y2 >= 0

    # 2. Никакие два блока не перекрываются
    for i in range(len(layout.shapes)):
        for j in range(i + 1, len(layout.shapes)):
            s1, s2 = layout.shapes[i], layout.shapes[j]
            assert not _shapes_overlap(s1, s2), f"Перекрытие блоков: {s1} и {s2}"


# --------------------------------------------------------------------------
# 1. Изоляция слоёв (нет PySide6 в core/)
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    "rel_path",
    ["core/gost_flowchart.py", "core/mermaid_renderer.py"],
)
def test_core_modules_have_no_pyside6_imports(rel_path: str) -> None:
    root = Path(__file__).resolve().parent.parent
    source = (root / rel_path).read_text(encoding="utf-8")
    tree = ast.parse(source)
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith("PySide6"), f"PySide6 import in {rel_path}"
        elif isinstance(node, ast.ImportFrom):
            mod = node.module or ""
            assert not mod.startswith("PySide6"), f"PySide6 import in {rel_path}"


# --------------------------------------------------------------------------
# 2. Парсер и валидатор DSL gost-flow (все 9 символов + ошибки со строками)
# --------------------------------------------------------------------------


def test_parse_all_nine_gost_symbols_and_nested_loops() -> None:
    dsl = """
    # Полная проверка 9 символов ГОСТ 19.701-90
    start: начало // Вход: n, mode
    io: Ввод n, mode
    proc: sum := 0
    call: init(n)
    comment: Инициализация структур
    if n > 0 {
        for i: 1 .. n {
            if i % 2 == 0 {
                proc: sum := sum + i
            }
        }
    } else {
        proc: sum := -1
    }
    while sum > 10 {
        while sum > 20 {
            proc: sum := sum - 5
        }
        proc: sum := sum - 1
    }
    do {
        proc: n := n - 1
    } while n > 0
    switch mode {
        case 1: {
            io: Вывод "Режим 1"
        }
        case 2: {
            io: Вывод "Режим 2"
        }
        default: {
            io: Вывод "Иначе"
        }
    }
    conn: A
    end: конец
    """
    nodes = parse_gost_flow(dsl)
    assert nodes[0].kind == "start"
    assert nodes[0].comment == "Вход: n, mode"
    assert nodes[1].kind == "io"
    assert nodes[2].kind == "proc"
    assert nodes[3].kind == "call"
    assert nodes[3].comment == "Инициализация структур"
    assert isinstance(nodes[4], IfNode) and nodes[4].no_body is not None
    assert isinstance(nodes[4].yes_body[0], ForNode)
    assert isinstance(nodes[4].yes_body[0].body[0], IfNode)
    assert nodes[4].yes_body[0].body[0].no_body is None

    # Автоименование вложенных while и do...while
    outer_while = nodes[5]
    assert isinstance(outer_while, WhileNode)
    inner_while = outer_while.body[0]
    assert isinstance(inner_while, WhileNode)
    do_node = nodes[6]
    assert isinstance(do_node, DoWhileNode)
    assert len({outer_while.loop_name, inner_while.loop_name, do_node.loop_name}) == 3
    assert outer_while.loop_name == "Цикл А"
    assert inner_while.loop_name == "Цикл Б"
    assert do_node.loop_name == "Цикл В"

    sw = nodes[7]
    assert isinstance(sw, SwitchNode)
    assert [c.label for c in sw.cases] == ["1", "2", "иначе"]
    assert nodes[8].kind == "conn" and nodes[8].text == "A"
    assert nodes[9].kind == "end"


@pytest.mark.parametrize(
    ("dsl", "expected_line"),
    [
        ("start: начало\nbogus_cmd: test\nend: конец", 2),
        ("start: начало\nif x > 0 {\n    proc: x := 1\n", 2),
        ("start: начало\nelse {\n    proc: a := 1\n}", 2),
        ("start: начало\nif {\n    proc: a := 1\n}", 2),
        ("start: начало\ndo {\n    proc: a := 1\n}\nproc: x := 2", 5),
        ("start: начало\nproc: a := 1\n}\nend: конец", 3),
    ],
)
def test_gost_flow_syntax_errors_report_exact_line(dsl: str, expected_line: int) -> None:
    err = validate_gost_flow(dsl)
    assert isinstance(err, FlowchartSyntaxError)
    assert err.line_no == expected_line


# --------------------------------------------------------------------------
# 3. Геометрия FlowchartLayout, стрелки и рендеринг SVG + 300 DPI PNG
# --------------------------------------------------------------------------


def test_layout_geometry_nested_if_else_and_for_no_overlaps_and_arrow_modes() -> None:
    dsl = """
    start: начало // Алгоритм обработки
    io: Ввод n
    for i: 1 .. n {
        if i % 2 == 0 {
            if i > 10 {
                proc: a := i * 2
            } else {
                call: handle(i)
            }
        } else {
            if i < 0 {
                proc: b := -i
            }
        }
    }
    io: Вывод a
    end: конец
    """
    layout_gost = compute_flowchart_layout(dsl, arrow_style="gost")
    _assert_layout_invariants(layout_gost)

    arrow_segs = [s for s in layout_gost.segments if s.arrow_end]
    assert len(arrow_segs) >= 3  # возврат for + выход for + неполный if
    for seg in arrow_segs:
        assert (seg.y2 < seg.y1) or (seg.x2 < seg.x1), (
            f"Стрелка в режиме gost допустима только на обратном направлении: {seg}"
        )

    # В режиме minimal стрелок нет вообще
    layout_min = compute_flowchart_layout(dsl, arrow_style="minimal")
    _assert_layout_invariants(layout_min)
    assert not any(s.arrow_end for s in layout_min.segments)


def test_layout_for_exit_passes_below_return_line() -> None:
    dsl = """
    start: начало
    for i: 1 .. n {
        proc: sum := sum + i
    }
    end: конец
    """
    layout = compute_flowchart_layout(dsl, arrow_style="gost")
    _assert_layout_invariants(layout)

    # Ищем вертикальный возвратный сегмент (идёт снизу вверх) и правый выходной сегмент
    up_segs = [s for s in layout.segments if s.x1 == s.x2 and s.y2 < s.y1]
    assert len(up_segs) == 1
    ret_bottom_y = up_segs[0].y1

    # Правый возврат на ось (x1 > x2) на высоте ниже ret_bottom_y
    exit_back = [s for s in layout.segments if s.y1 == s.y2 and s.x2 < s.x1 and s.y1 > ret_bottom_y]
    assert len(exit_back) == 1
    assert exit_back[0].y1 > ret_bottom_y


def test_render_svg_and_300dpi_png_with_cyrillic(tmp_path: Path) -> None:
    dsl = """
    start: начало // Проверка кириллицы
    io: Ввод массива данных
    if размер > 0 {
        call: результат := вычислить(массив)
    } else {
        proc: результат := 0
    }
    io: Вывод результата
    end: конец
    """
    svg = render_flowchart_svg(dsl, arrow_style="gost")
    assert "Ввод массива данных" in svg
    assert "Проверка кириллицы" in svg
    # Валидный XML
    root = ET.fromstring(svg.encode("utf-8"))
    assert root.tag.endswith("svg")

    png_path = tmp_path / "flow.png"
    png_bytes = render_flowchart_png(dsl, arrow_style="gost", dpi=300, output_path=png_path)
    assert png_path.is_file()
    assert png_bytes.startswith(b"\x89PNG\r\n\x1a\n")

    with Image.open(io.BytesIO(png_bytes)) as im:
        w, h = im.size
        assert w > 400 and h > 400
        dpi = im.info.get("dpi")
        assert dpi is not None and round(dpi[0]) == 300
        # Проверяем, что есть и белый фон, и чёрная графика/текст
        colors = im.convert("L").getextrema()
        assert colors[0] < 50 and colors[1] > 240


# --------------------------------------------------------------------------
# 4. Конвертер Python AST → gost-flow → PNG
# --------------------------------------------------------------------------


def test_python_ast_to_gost_flow_and_render() -> None:
    py_code = '''
def process(n: int) -> int:
    """Вычисление суммы."""
    val = int(input("Введите значение: "))
    total = 0
    for i in range(1, n + 1):
        if i % 2 == 0:
            total += helper(i, val)
        else:
            total -= 1
    while total > 100:
        total -= 10
    print(total)
    return total
'''
    funcs = list_python_functions(py_code)
    assert "<Весь модуль>" in funcs
    assert "process" in funcs

    flow = python_function_to_gost_flow(py_code, func_name="process")
    assert "start: начало // process(n: int) -> int" in flow
    assert "io: Ввод val" in flow
    assert "for i: 1 .. n + 1 - 1 {" in flow
    assert "call: total :=" in flow or "proc: total :=" in flow
    assert "while total > 100 {" in flow
    assert "io: Вывод total" in flow
    assert "io: Возврат total" in flow
    assert "end: конец" in flow

    # Генерируемый gost-flow должен парситься и рендериться в PNG без ошибок
    assert validate_gost_flow(flow) is None
    layout = compute_flowchart_layout(flow)
    _assert_layout_invariants(layout)
    png = render_flowchart_png(flow, dpi=150)
    assert png.startswith(b"\x89PNG\r\n\x1a\n")


# --------------------------------------------------------------------------
# 5. Mermaid renderer (строго на моках) + упаковка кэша в .gostrep
# --------------------------------------------------------------------------


class _FakeHttpResponse:
    def __init__(self, payload: bytes) -> None:
        self._payload = payload

    def read(self) -> bytes:
        return self._payload

    def __enter__(self):
        return self

    def __exit__(self, *_args):
        return False


def test_mermaid_renderer_kroki_cache_fallback_and_offline_error(tmp_path: Path) -> None:
    code = "classDiagram\n    User --> Order"
    png_data = _make_valid_png_bytes()
    cache_dir = tmp_path / "mcache"

    # 1. Успешный рендер через kroki.io
    with patch("core.mermaid_renderer.urllib.request.urlopen") as mock_open:
        mock_open.return_value = _FakeHttpResponse(png_data)
        out = render_mermaid_to_png(code, cache_dir=cache_dir)
        assert out.is_file()
        assert out.name == f"{mermaid_cache_key(code)}.png"
        assert mock_open.call_count == 1
        req = mock_open.call_args.args[0]
        assert "kroki.io" in req.full_url

    # 2. Повторный вызов берёт из кэша БЕЗ сети
    with patch("core.mermaid_renderer.urllib.request.urlopen") as mock_open:
        cached_out = render_mermaid_to_png(code, cache_dir=cache_dir)
        assert cached_out == out
        mock_open.assert_not_called()

    # 3. Fallback на mermaid.ink при падении kroki.io
    code2 = "erDiagram\n    STUDENT ||--o{ REPORT : writes"
    with patch("core.mermaid_renderer.urllib.request.urlopen") as mock_open:
        mock_open.side_effect = [
            urllib.error.URLError("kroki down"),
            _FakeHttpResponse(png_data),
        ]
        out2 = render_mermaid_to_png(code2, cache_dir=cache_dir)
        assert out2.is_file()
        assert mock_open.call_count == 2
        assert "mermaid.ink" in mock_open.call_args_list[1].args[0].full_url

    # 4. Мягкая ошибка при полном отсутствии сети
    code3 = "sequenceDiagram\n    A->>B: Hello"
    with patch(
        "core.mermaid_renderer.urllib.request.urlopen",
        side_effect=urllib.error.URLError("offline"),
    ):
        with pytest.raises(MermaidRenderError, match="Не удалось отрендерить"):
            render_mermaid_to_png(code3, cache_dir=cache_dir)


def test_mermaid_cache_packed_into_gostrep_and_restored(tmp_path: Path) -> None:
    mermaid_code = "classDiagram\n    Report --> Flowchart"
    cache_dir = tmp_path / "local_mcache"
    cache_dir.mkdir()
    key = mermaid_cache_key(mermaid_code)
    (cache_dir / f"{key}.png").write_bytes(_make_valid_png_bytes())

    md = (
        "## 1 Архитектура\n\n"
        "На рисунке 1 показана диаграмма классов.\n\n"
        f"```mermaid\n{mermaid_code}\n```\n"
        "Рисунок 1 – Диаграмма классов\n"
    )
    draft = ProjectDraft(
        title=TitleData(work_title="Тест"),
        options=ReportOptions(flowchart_arrow_style="minimal", render_mermaid_online=False),
        markdown=md,
    )
    proj_path = tmp_path / "project.gostrep"
    save_project_bundle(draft, proj_path, mermaid_cache_dirs=[cache_dir])

    with zipfile.ZipFile(proj_path, "r") as zf:
        assert f"assets/mermaid_cache/{key}.png" in zf.namelist()

    loaded = load_project_bundle(proj_path, extract_dir=tmp_path / "extracted")
    assert loaded.draft.options.flowchart_arrow_style == "minimal"
    assert loaded.draft.options.render_mermaid_online is False
    assert loaded.mermaid_cache_dir is not None
    assert find_cached_mermaid_png(mermaid_code, [loaded.mermaid_cache_dir]) is not None


def test_legacy_options_backward_compatibility(tmp_path: Path) -> None:
    legacy_json = {
        "version": 1,
        "title": {"work_number": "2"},
        "options": {"include_toc": True, "numbering_mode": "by_lab"},
        "markdown": "## 1 Цель\n\nТекст.\n",
        "assets": {},
    }
    p = tmp_path / "old.gostrep"
    p.write_text(json.dumps(legacy_json, ensure_ascii=False), encoding="utf-8")
    loaded = load_project_bundle(p)
    assert loaded.draft.options.flowchart_arrow_style == "gost"
    assert loaded.draft.options.render_mermaid_online is False


# --------------------------------------------------------------------------
# 6. Интеграция в parser.py, validator.py и docx_builder.py
# --------------------------------------------------------------------------


def test_parser_validator_and_docx_builder_integration(tmp_path: Path) -> None:
    screenshot_path = tmp_path / "scr.png"
    screenshot_path.write_bytes(_make_valid_png_bytes((200, 120)))

    md = """## 1 Ход работы

На рисунке 1 показан интерфейс, на рисунке 2 представлена схема алгоритма, а на рисунке 3 — диаграмма классов.

[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]
Рисунок 1 – Интерфейс программы

```gost-flow
start: начало
io: Ввод x
if x > 0 {
    proc: y := x * 2
} else {
    proc: y := 0
}
io: Вывод y
end: конец
```
Рисунок 2 – Схема алгоритма вычисления

```mermaid
classDiagram
    App --> Engine
```
Рисунок 3 – Диаграмма классов системы
"""
    parsed = parse_markdown(md, work_num="3")
    doc_ast = parsed.document
    diag_blocks = [b for b in doc_ast.blocks if b.block_type == BlockType.DIAGRAM]
    assert len(diag_blocks) == 2
    assert diag_blocks[0].language == "gost-flow"
    assert diag_blocks[0].number == "2"
    assert diag_blocks[0].caption == "Схема алгоритма вычисления"
    assert diag_blocks[1].language == "mermaid"
    assert diag_blocks[1].number == "3"
    assert diag_blocks[1].caption == "Диаграмма классов системы"

    assets = {doc_ast.slots[0].slot_id: [str(screenshot_path)]}
    empty_cache = tmp_path / "empty_mcache"

    # Pre-flight: нет ошибок, но есть предупреждение по Mermaid (онлайн-рендер выкл.)
    issues = validate_report(doc_ast, assets=assets, mermaid_cache_dirs=[empty_cache])
    assert not any(i.level == IssueLevel.ERROR for i in issues)
    assert any("Mermaid" in i.message and i.target_tab == "title" for i in issues)

    # Сборка DOCX: не падает, вставляет 2 картинки (скриншот + gost-flow) и заглушку для Mermaid
    out_docx = tmp_path / "report.docx"
    build_report(
        doc_ast,
        out_docx,
        assets=assets,
        mermaid_cache_dir=empty_cache,
    )
    assert out_docx.is_file()
    word_doc = Document(str(out_docx))
    all_text = "\n".join(p.text for p in word_doc.paragraphs)
    assert "Рисунок 1 – Интерфейс программы" in all_text
    assert "Рисунок 2 – Схема алгоритма вычисления" in all_text
    assert "Рисунок 3 – Диаграмма классов системы" in all_text
    # Две встроенные картинки (скриншот + gost-flow PNG)
    assert len(word_doc.inline_shapes) == 2
    # И рамка-заглушка 1×1 для Mermaid
    assert any(
        "Диаграмма Mermaid не отрендерена" in tbl.cell(0, 0).text
        for tbl in word_doc.tables
    )


def test_validator_catches_gost_flow_syntax_error_with_exact_markdown_line_and_mermaid_flowchart() -> None:
    md = (
        "## 1 Алгоритм\n"          # line 1
        "\n"                        # line 2
        "На рисунке 1 схема.\n"     # line 3
        "\n"                        # line 4
        "```gost-flow\n"            # line 5
        "start: начало\n"           # line 6 (code line 1)
        "unknown_op: ошибка\n"      # line 7 (code line 2 -> exact line 7!)
        "end: конец\n"              # line 8
        "```\n"                     # line 9
        "Рисунок 1 – Схема\n"       # line 10
        "\n"                        # line 11
        "На рисунке 2 граф.\n"      # line 12
        "\n"                        # line 13
        "```mermaid\n"              # line 14
        "flowchart TD\n"            # line 15
        "    A --> B\n"             # line 16
        "```\n"                     # line 17
        "Рисунок 2 – Алгоритм\n"    # line 18
    )
    assert is_mermaid_flowchart_code("flowchart TD\nA --> B") is True
    assert is_mermaid_flowchart_code("classDiagram\nA --> B") is False

    parsed = parse_markdown(md)
    issues = validate_report(parsed.document, mermaid_cache_dirs=[])
    errors = [i for i in issues if i.level == IssueLevel.ERROR]
    assert len(errors) == 1
    assert errors[0].source_line == 7
    assert errors[0].target_tab == "text"
    assert any("gost-flow" in i.message and i.level == IssueLevel.WARNING for i in issues)


# --------------------------------------------------------------------------
# 7. Prompt builder и UI-тесты (FlowchartDialog, PromptTab, ChartBuilderDialog)
# --------------------------------------------------------------------------


def test_prompt_builder_slice_rules_and_optional_diagrams() -> None:
    p_off = build_prompt(PromptParams(include_diagrams=False))
    assert "[ВСТАВИТЬ ТЕКСТ ФАЙЛА имя.расширение:15-64]" in p_off
    assert "```gost-flow" not in p_off

    p_on = build_prompt(PromptParams(include_diagrams=True))
    assert "```gost-flow" in p_on
    assert "```mermaid" in p_on
    assert "ASCII-псевдографику" in p_on
    assert "Рисунок N – Название" in p_on


def test_ui_flowchart_dialog_prompt_tab_and_chart_preview_fix(tmp_path: Path) -> None:
    from PySide6.QtWidgets import QApplication

    app = QApplication.instance() or QApplication([])
    assert app is not None

    from ui.chart_dialog import ChartBuilderDialog
    from ui.flowchart_dialog import FlowchartDialog
    from ui.prompt_tab import PromptTab

    # 1. FlowchartDialog: живой предпросмотр, ошибка с номером строки, импорт Python, сохранение PNG
    dlg = FlowchartDialog(
        figure_slots=[("figure_1", "Рисунок 1 – Блок-схема")],
        default_slot_id="figure_1",
        pasted_images_dir=tmp_path / "pasted",
    )
    assert dlg.update_preview() is True
    assert dlg.insert_block_btn.isEnabled()

    # Синтаксическая ошибка блокирует сохранение и показывает номер строки
    dlg.code_edit.setPlainText("start: начало\nelse {\n proc: x := 1\n}")
    assert dlg.update_preview() is False
    assert "Строка 2" in dlg.error_label.text()
    assert not dlg.insert_block_btn.isEnabled()

    # Импорт Python AST
    assert dlg.import_from_python_source("def f(x):\n    if x > 0:\n        return x\n    return 0\n", "f") is True
    assert dlg.insert_block_btn.isEnabled()
    saved_png = dlg.save_project_png()
    assert saved_png.is_file()
    dlg.close()

    # 2. PromptTab: чекбокс «В работе нужны блок-схемы / диаграммы»
    tab = PromptTab()
    assert tab.include_diagrams_check.isChecked() is False
    assert "```gost-flow" not in tab.current_prompt()
    tab.include_diagrams_check.setChecked(True)
    assert "```gost-flow" in tab.current_prompt()
    assert "```mermaid" in tab.current_prompt()
    tab.close()

    # 3. ChartBuilderDialog: масштабирование превью под contentsRect и высота списка Y
    rows = [
        ["N", "Алг 1", "Алг 2", "Алг 3", "Алг 4"],
        ["100", "1.2", "2.4", "3.1", "4.0"],
        ["500", "5.5", "8.1", "9.2", "11.0"],
    ]
    cdlg = ChartBuilderDialog(rows, pasted_images_dir=tmp_path / "charts")
    assert cdlg.y_cols_list.minimumHeight() >= 110
    cdlg.resize(900, 620)
    cdlg.update_preview()
    pix = cdlg.preview_label.pixmap()
    assert pix is not None and not pix.isNull()
    # Pixmap не должен выходить за пределы preview_label
    assert pix.width() <= max(440, cdlg.preview_label.width())
    cdlg.close()
