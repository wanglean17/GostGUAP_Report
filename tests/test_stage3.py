"""Интеграционные тесты Этапа 3: формулы OMML, подсветка кода, сборка .docx."""

from __future__ import annotations

from pathlib import Path

import pytest
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml.ns import qn
from docx.shared import Cm
from lxml import etree
from PIL import Image

from core.code_highlighter import color_for_token, fill_cell_with_code, get_lexer, iter_highlighted
from core.docx_builder import ReportBuildError, build_report, build_report_document
from core.formula_omml import (
    M_NS,
    FormulaConversionError,
    is_complex_latex,
    latex_to_omml,
    latex_to_unicode,
    render_inline_math,
)
from core.models import ReportOptions, TitleData
from core.parser import parse_markdown

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "m": M_NS,
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
}

MARKDOWN = r"""
## 1 Постановка задачи
### 1.1 Цель работы
Подробности смотрите на [сайте кафедры](https://example.com/guap) и **жирный** текст с `кодом`. Условие $N \le 800$, множество $N \in \{2000, 5000\}$, оценка $O(n^2)$.

Порядок действий:

1) Первый шаг
   - вложенный пункт
2) Второй шаг
- маркер

$$ GM = \frac{TR - COGS}{TR} \cdot 100\% \quad (1.1) $$

$$ \sum_{i=1}^{n} x_i^2 $$

Таблица 1.1 – Результаты измерений

| Параметр | Значение |
|---|---|
| N | 100 |
| M | 200 |

Листинг 1.1 – Пример программы

```python
def add(a, b):
    # сумма
    return a + b + 42  # ok
print("hi")
```

## 2 Реализация
Как показано на рисунке 1, всё работает.

[ВСТАВИТЬ СКРИНШОТ — Рисунок 1 – Первый экран]

[ВСТАВИТЬ СКРИНШОТ — Рисунок 2 – Второй экран]

Текст между рисунками.

[ВСТАВИТЬ СКРИНШОТ — Рисунок 3 – Одиночный экран]

[ВСТАВИТЬ ТАБЛИЦУ — внешние данные]

[ВСТАВИТЬ ТЕКСТ ФАЙЛА helper.py]

## Выводы
Всё получилось.

## Список использованных источников
1. Источник один
2. Источник два
""".lstrip()


def _make_image(path: Path, size: tuple[int, int], color=(30, 120, 200)) -> str:
    Image.new("RGB", size, color).save(path)
    return str(path)


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    tmp = tmp_path_factory.mktemp("stage3")
    parsed = parse_markdown(MARKDOWN, work_num="1")
    report = parsed.document
    report.title = TitleData(
        department="41",
        teacher_name="И. И. Иванов",
        work_title="Тестовая работа",
        course_name="Основы",
        student_name="П. П. Петров",
    )
    report.options = ReportOptions(include_toc=True, include_references=True)
    files = {
        "figure_1": [
            _make_image(tmp / "a1.png", (800, 600)),
            _make_image(tmp / "a2.png", (600, 800)),
        ],
        "figure_2": [_make_image(tmp / "b.png", (3000, 4000))],
        "figure_3": [_make_image(tmp / "c.png", (200, 100))],
    }
    csv_path = tmp / "data.csv"
    csv_path.write_text("x;y\n1;2\n3;4\n", encoding="utf-8")
    py_path = tmp / "helper.py"
    py_path.write_text("import os\n\n\nclass A:\n    pass\n", encoding="utf-8")
    files["table_1"] = [str(csv_path)]
    files["listing_1"] = [str(py_path)]
    out = tmp / "report.docx"
    build_report(report, out, assets=files)
    return out, Document(str(out)), report


def _w(el, tag):
    return el.find(f".//w:{tag}", NS)


def _par_text(p) -> str:
    return p.text


# --------------------------------------------------------------------------
# formula_omml
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    "latex,expected",
    [
        (r"O(1)", "O(1)"),
        (r"O(n)", "O(n)"),
        (r"N \le 800", "N ≤ 800"),
        (r"N \in \{2000, 5000\}", "N ∈ {2000, 5000}"),
        (r"a \neq b", "a ≠ b"),
    ],
)
def test_simple_formulas_become_unicode(latex, expected):
    assert not is_complex_latex(latex)
    assert latex_to_unicode(latex) == expected
    render = render_inline_math(latex)
    assert render.kind == "text" and render.text == expected


@pytest.mark.parametrize(
    "latex,tag",
    [
        (r"\frac{a+b}{c}", "f"),
        (r"\sum_{i=1}^{n} x_i", "nary"),
        (r"\sqrt{x^2+1}", "rad"),
        (r"x_i^2", "sSubSup"),
        (r"\left( \frac{a}{b} \right)", "d"),
        (r"\begin{cases} 1 & x>0 \\ 0 & x \le 0 \end{cases}", "m"),
        (r"\overline{x}", "bar"),
        (r"\begin{pmatrix} a & b \\ c & d \end{pmatrix}", "m"),
    ],
)
def test_complex_formulas_become_omml(latex, tag):
    assert is_complex_latex(latex)
    el = latex_to_omml(latex)
    assert el.tag == f"{{{M_NS}}}oMath"
    assert el.find(f".//{{{M_NS}}}{tag}") is not None
    assert render_inline_math(latex).kind == "omml"


def test_display_formula_is_omath_para():
    el = latex_to_omml(r"\frac{1}{2}", display=True)
    assert el.tag == f"{{{M_NS}}}oMathPara"
    assert el.find(f"{{{M_NS}}}oMath") is not None


def test_unsupported_command_falls_back_to_unicode():
    with pytest.raises(FormulaConversionError):
        latex_to_omml(r"\foo{x} + \frac{1}{2}")
    render = render_inline_math(r"\foo{x} + \frac{1}{2}")
    assert render.kind == "text" and "1" in render.text


def test_frac_unicode_keeps_parentheses():
    assert latex_to_unicode(r"\frac{a+b}{c}") == "(a+b)/c"
    assert latex_to_unicode(r"x^{2}") == "x²"


# --------------------------------------------------------------------------
# code_highlighter
# --------------------------------------------------------------------------


def test_lexer_fallback_to_text():
    assert get_lexer("definitely-not-a-language").name == "Text only"
    assert get_lexer("", "main.py").name.startswith("Python")


def test_palette_and_no_trailing_newline():
    chunks = list(iter_highlighted("def f():\n    return 1\n", "python"))
    colors = {c for _, c in chunks}
    assert "00008B" in colors  # ключевые слова
    assert "1A4FD6" in colors  # числа
    assert not "".join(t for t, _ in chunks).endswith("\n")
    from pygments.token import Text

    assert color_for_token(Text) == "000000"


def test_highlight_cell_single_paragraph_with_breaks():
    doc = Document()
    table = doc.add_table(rows=1, cols=1)
    fill_cell_with_code(table.cell(0, 0), "a = 1\nb = 'x'\n", "python")
    cell = table.cell(0, 0)
    assert len(cell.paragraphs) == 1
    runs = cell.paragraphs[0]._p.findall(qn("w:r"))
    assert len(cell._tc.findall(".//" + qn("w:br"))) == 1
    assert runs[-1].find(qn("w:br")) is None  # нет завершающего переноса
    for r in runs:
        rpr = r.find(qn("w:rPr"))
        assert rpr.find(qn("w:rFonts")).get(qn("w:ascii")) == "Courier New"
        assert rpr.find(qn("w:sz")).get(qn("w:val")) == "20"
        assert rpr.find(qn("w:shd")) is None
    spacing = cell.paragraphs[0]._p.find(qn("w:pPr")).find(qn("w:spacing"))
    assert spacing.get(qn("w:line")) == "240"


# --------------------------------------------------------------------------
# docx_builder: страница, колонтитулы, оглавление
# --------------------------------------------------------------------------


def test_page_setup_and_footers(built):
    _, doc, _ = built
    s = doc.sections[0]
    assert abs(s.page_width.cm - 21.0) < 0.01 and abs(s.page_height.cm - 29.7) < 0.01
    assert abs(s.top_margin.cm - 2.0) < 0.01 and abs(s.bottom_margin.cm - 2.0) < 0.01
    assert abs(s.left_margin.cm - 3.0) < 0.01 and abs(s.right_margin.cm - 1.5) < 0.01
    assert s.different_first_page_header_footer is True
    footer_xml = s.footer._element.xml
    assert "PAGE" in footer_xml
    assert 'w:jc w:val="center"' in footer_xml
    assert "Times New Roman" in footer_xml and 'w:val="24"' in footer_xml
    assert "PAGE" not in s.first_page_footer._element.xml


def test_title_page_kept(built):
    _, doc, _ = built
    texts = [p.text for p in doc.paragraphs[:12]]
    assert any("КАФЕДРА № 41" in t for t in texts)
    assert any("Санкт-Петербург" in t for t in texts)
    # разрыв страницы титульника на месте
    assert any(p._p.findall(".//" + qn("w:br")) for p in doc.paragraphs[:12])


def test_toc_block_and_update_fields(built):
    _, doc, _ = built
    body = doc.element.body
    instrs = [t.text for t in body.iter(qn("w:instrText"))]
    assert any(t.strip() == 'TOC \\o "1-3" \\h \\z \\u' for t in instrs)
    assert doc.settings.element.find(qn("w:updateFields")).get(qn("w:val")) == "true"
    paras = doc.paragraphs
    idx = next(i for i, p in enumerate(paras) if p.text == "СОДЕРЖАНИЕ")
    p = paras[idx]
    assert p.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert p.runs[0].bold is True
    assert p.paragraph_format.first_line_indent == Cm(0)
    assert p.paragraph_format.page_break_before is True
    # сразу после поля TOC идёт первый раздел с page_break_before=True, без лишнего пустого ¶
    next_after_toc = paras[idx + 2]
    assert next_after_toc.text.strip() != ""
    assert next_after_toc.paragraph_format.page_break_before is True


def test_headings_use_styled_heading_and_gost_params(built):
    _, doc, _ = built
    h1 = next(p for p in doc.paragraphs if p.text.startswith("1\tПостановка"))
    h11 = next(p for p in doc.paragraphs if p.text.startswith("1.1\tЦель"))
    assert h1.style.name == "Заголовок раздела" and h11.style.name == "Заголовок подраздела"
    for p in (h1, h11):
        assert p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
        assert p.paragraph_format.left_indent == Cm(0)
        assert abs(p.paragraph_format.first_line_indent.cm - 1.25) < 0.01
        assert p.paragraph_format.line_spacing == 1.5
        assert p.paragraph_format.keep_with_next is True
        assert p.runs[0].bold is True
        assert p.runs[0].font.name == "Times New Roman"
        assert p.runs[0].font.size.pt == 12
        assert not p.text.rstrip().endswith(".")
    style = h1.style
    assert style.font.bold is True and style.font.name == "Times New Roman"
    assert style.font.size.pt == 12 and str(style.font.color.rgb) == "000000"


def test_no_blank_between_section_and_subsection_but_blank_before_next_section(built):
    _, doc, _ = built
    paras = doc.paragraphs
    i1 = next(i for i, p in enumerate(paras) if p.text.startswith("1\tПостановка"))
    assert paras[i1 + 1].text.startswith("1.1\tЦель")  # без пустой строки
    i2 = next(i for i, p in enumerate(paras) if p.text.startswith("2\tРеализация"))
    prev = paras[i2 - 1]
    assert prev.text == "" and prev.paragraph_format.keep_with_next is False
    assert paras[i2 - 2].text != "" or paras[i2 - 2]._p.findall(".//" + qn("w:drawing"))


# --------------------------------------------------------------------------
# Текст, списки, гиперссылки, инлайн-формулы
# --------------------------------------------------------------------------


def _find_para(doc, startswith):
    return next(p for p in doc.paragraphs if p.text.startswith(startswith))


def test_body_paragraph_formatting_and_inline_markup_stripped(built):
    _, doc, _ = built
    p = _find_para(doc, "Подробности смотрите")
    assert p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert p.paragraph_format.left_indent == Cm(0)
    assert abs(p.paragraph_format.first_line_indent.cm - 1.25) < 0.01
    assert p.paragraph_format.line_spacing == 1.5
    assert p.paragraph_format.space_before.pt == 0 and p.paragraph_format.space_after.pt == 0
    assert p.paragraph_format.widow_control is True and p.paragraph_format.keep_together is True
    assert "**" not in p.text and "`" not in p.text
    for r in p.runs:
        assert not r.bold
        assert r.font.name == "Times New Roman" and r.font.size.pt == 12
    assert "N ≤ 800" in p.text and "N ∈ {2000, 5000}" in p.text


def test_hyperlink_is_clickable_blue_underlined(built):
    _, doc, _ = built
    p = _find_para(doc, "Подробности смотрите")
    links = p._p.findall(qn("w:hyperlink"))
    assert len(links) == 1
    rel = doc.part.rels[links[0].get(qn("r:id"))]
    assert rel.reltype == RT.HYPERLINK and rel.is_external
    assert rel.target_ref == "https://example.com/guap"
    rpr = links[0].find(qn("w:r")).find(qn("w:rPr"))
    assert rpr.find(qn("w:color")).get(qn("w:val")) == "0563C1"
    assert rpr.find(qn("w:u")).get(qn("w:val")) == "single"
    assert rpr.find(qn("w:rFonts")).get(qn("w:ascii")) == "Times New Roman"


def test_complex_inline_formula_is_omml_in_paragraph(built):
    _, doc, _ = built
    p = _find_para(doc, "Подробности смотрите")
    assert p._p.find(f"{{{M_NS}}}oMath") is not None  # O(n^2)


def test_intro_paragraph_keeps_with_next(built):
    _, doc, _ = built
    p = _find_para(doc, "Порядок действий:")
    assert p.paragraph_format.keep_with_next is True


def test_lists_levels_and_markers(built):
    _, doc, _ = built
    first = _find_para(doc, "1)\tПервый")
    nested = _find_para(doc, "-\tвложенный")
    second = _find_para(doc, "2)\tВторой")
    bullet = _find_para(doc, "-\tмаркер")
    for p in (first, second, bullet):
        assert p.paragraph_format.left_indent == Cm(0)
        assert abs(p.paragraph_format.first_line_indent.cm - 1.25) < 0.01
    assert abs(nested.paragraph_format.left_indent.cm - 1.25) < 0.01
    assert abs(nested.paragraph_format.first_line_indent.cm - 1.25) < 0.01
    assert first.paragraph_format.line_spacing == 1.5


# --------------------------------------------------------------------------
# Формулы
# --------------------------------------------------------------------------


def test_numbered_formula_layout(built):
    _, doc, _ = built
    p = next(p for p in doc.paragraphs if p._p.find(f"{{{M_NS}}}oMath") is not None and "(1)" in p.text)
    assert p._p.find(f".//{{{M_NS}}}f") is not None
    stops = {
        ts.get(qn("w:val")): int(ts.get(qn("w:pos")))
        for ts in p._p.find(qn("w:pPr")).find(qn("w:tabs"))
    }
    assert abs(stops["center"] - 4677) <= 2 and abs(stops["right"] - 9354) <= 2
    assert p.text.startswith("\t") and p.text.endswith("\t(1)")
    assert p.paragraph_format.line_spacing == 1.5


def test_unnumbered_block_formula_is_omath_para(built):
    _, doc, _ = built
    paras = [p for p in doc.paragraphs if p._p.find(f"{{{M_NS}}}oMathPara") is not None]
    assert len(paras) == 1
    assert paras[0]._p.find(f".//{{{M_NS}}}nary") is not None
    assert paras[0].alignment == WD_ALIGN_PARAGRAPH.CENTER


# --------------------------------------------------------------------------
# Таблицы и листинги
# --------------------------------------------------------------------------


def _next_after(doc, element):
    nxt = element.getnext()
    return nxt


def test_table_gost_layout(built):
    _, doc, _ = built
    cap = _find_para(doc, "Таблица 1")
    assert cap.text == "Таблица 1 – Результаты измерений"
    assert cap.alignment == WD_ALIGN_PARAGRAPH.RIGHT
    assert cap.paragraph_format.first_line_indent == Cm(0)
    assert cap.runs[0].bold in (None, False)
    assert cap.paragraph_format.keep_with_next is True
    tbl_el = cap._p.getnext()
    assert tbl_el.tag == qn("w:tbl")
    tbl_pr = tbl_el.find(qn("w:tblPr"))
    assert tbl_pr.find(qn("w:tblW")).get(qn("w:w")) == "9354"
    borders = tbl_pr.find(qn("w:tblBorders"))
    assert {b.tag.rsplit("}", 1)[-1] for b in borders} == {
        "top", "left", "bottom", "right", "insideH", "insideV"
    }
    for b in borders:
        assert b.get(qn("w:val")) == "single" and b.get(qn("w:sz")) == "4"
        assert b.get(qn("w:color")) == "000000"
    assert tbl_el.find(".//" + qn("w:shd")) is None
    table = doc.tables[next(i for i, t in enumerate(doc.tables) if t._tbl is tbl_el)]
    assert [c.text for c in table.rows[0].cells] == ["Параметр", "Значение"]
    for row in table.rows:
        for cell in row.cells:
            p = cell.paragraphs[0]
            assert p.alignment == WD_ALIGN_PARAGRAPH.LEFT
            assert p.paragraph_format.line_spacing == 1.5
            assert p.paragraph_format.first_line_indent == Cm(0)
            assert p.runs[0].font.name == "Times New Roman" and p.runs[0].font.size.pt == 12
            assert not p.runs[0].bold
    blank = tbl_el.getnext()
    assert blank.tag == qn("w:p") and "".join(blank.itertext()).strip() == ""


def test_listing_container_and_code_format(built):
    _, doc, _ = built
    cap = _find_para(doc, "Листинг 1")
    assert cap.text == "Листинг 1 – Пример программы"
    assert cap.alignment == WD_ALIGN_PARAGRAPH.LEFT
    assert cap.paragraph_format.first_line_indent == Cm(0)
    assert cap.paragraph_format.keep_with_next is True
    tbl_el = cap._p.getnext()
    assert tbl_el.tag == qn("w:tbl")
    assert tbl_el.find(qn("w:tblPr")).find(qn("w:tblW")).get(qn("w:w")) == "9354"
    assert tbl_el.find(".//" + qn("w:shd")) is None
    assert len(tbl_el.findall(qn("w:tr"))) == 1
    cells = tbl_el.findall(".//" + qn("w:tc"))
    assert len(cells) == 1
    paras = cells[0].findall(qn("w:p"))
    assert len(paras) == 1
    runs = paras[0].findall(qn("w:r"))
    colors = set()
    for r in runs:
        rpr = r.find(qn("w:rPr"))
        assert rpr.find(qn("w:rFonts")).get(qn("w:ascii")) == "Courier New"
        assert rpr.find(qn("w:sz")).get(qn("w:val")) == "20"
        colors.add(rpr.find(qn("w:color")).get(qn("w:val")))
    assert len(colors) >= 3  # подсветка работает
    assert len(paras[0].findall(".//" + qn("w:br"))) == 3  # 4 строки -> 3 мягких переноса
    assert runs[-1].find(qn("w:br")) is None
    assert paras[0].find(qn("w:pPr")).find(qn("w:spacing")).get(qn("w:line")) == "240"
    blank = tbl_el.getnext()
    assert blank.tag == qn("w:p") and "".join(blank.itertext()).strip() == ""


def test_external_table_and_listing_slots(built):
    _, doc, _ = built
    cap_t = _find_para(doc, "Таблица 2")
    tbl = cap_t._p.getnext()
    assert tbl.tag == qn("w:tbl")
    assert "".join(tbl.itertext()).replace("\n", "") != ""
    cap_l = _find_para(doc, "Листинг 2")
    code_tbl = cap_l._p.getnext()
    assert code_tbl.tag == qn("w:tbl")
    assert "class" in "".join(code_tbl.itertext())


# --------------------------------------------------------------------------
# Рисунки
# --------------------------------------------------------------------------


def test_figures_parts_numbering_and_sizes(built):
    _, doc, _ = built
    body = doc.element.body
    inlines = body.findall(".//wp:inline", NS)
    assert len(inlines) == 4
    for el in inlines:
        ext = el.find("wp:extent", NS)
        w_cm, h_cm = int(ext.get("cx")) / 360000, int(ext.get("cy")) / 360000
        assert w_cm <= 16.5 + 0.01 and h_cm <= 13.5 + 0.01
    captions = [p.text for p in doc.paragraphs if p.text.startswith("Рисунок ")]
    assert captions == [
        "Рисунок 1 – Первый экран (часть 1)",
        "Рисунок 1 – Первый экран (часть 2)",
        "Рисунок 2 – Второй экран",
        "Рисунок 3 – Одиночный экран",
    ]
    for p in doc.paragraphs:
        if p.text.startswith("Рисунок "):
            assert p.alignment == WD_ALIGN_PARAGRAPH.CENTER
            assert p.paragraph_format.first_line_indent == Cm(0)
            assert p.runs[0].font.name == "Times New Roman"


def test_figure_wall_has_no_blank_between_and_blank_after(built):
    _, doc, _ = built
    paras = doc.paragraphs
    idx = {p.text: i for i, p in enumerate(paras) if p.text.startswith("Рисунок ")}
    c2 = idx["Рисунок 1 – Первый экран (часть 2)"]
    c1 = idx["Рисунок 1 – Первый экран (часть 1)"]
    # между подписью части 1 и следующей картинкой — пустой строки нет
    assert paras[c1 + 1]._p.findall(".//" + qn("w:drawing"))
    # между рисунками слота 1 и слота 2 (стена): сразу картинка
    assert paras[c2 + 1]._p.findall(".//" + qn("w:drawing"))
    c3 = idx["Рисунок 2 – Второй экран"]
    assert paras[c3 + 1].text == ""  # пустая строка после последнего в группе
    pic = paras[c1 - 1]
    assert pic.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert pic.paragraph_format.keep_with_next is True
    assert pic.paragraph_format.first_line_indent == Cm(0)
    c4 = idx["Рисунок 3 – Одиночный экран"]
    assert paras[c4 + 1].text == ""  # после одиночного
    assert paras[c4 - 2].text == "Текст между рисунками." or paras[c4 - 2].text == ""


# --------------------------------------------------------------------------
# Спецразделы
# --------------------------------------------------------------------------


def test_conclusions_and_references(built):
    _, doc, _ = built
    concl = next(p for p in doc.paragraphs if p.text == "Выводы")
    assert concl.paragraph_format.page_break_before is True
    assert concl.runs[0].bold is True
    assert concl.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
    assert abs(concl.paragraph_format.first_line_indent.cm - 1.25) < 0.01
    assert concl.paragraph_format.left_indent == Cm(0)
    refs = next(p for p in doc.paragraphs if p.text == "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    assert refs.paragraph_format.page_break_before is True
    assert refs.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert refs.paragraph_format.first_line_indent == Cm(0)
    assert refs.runs[0].bold is True
    assert any(p.text == "1. Источник один" for p in doc.paragraphs)


def test_no_leftover_markers(built):
    out, doc, _ = built
    assert "[ВСТАВИТЬ" not in doc.element.xml
    assert "ВСТАВИТЬ" not in doc.element.xml


def test_saved_file_roundtrip(built):
    out, _, _ = built
    again = Document(str(out))
    assert len(again.paragraphs) > 30


# --------------------------------------------------------------------------
# Режимы и ошибки
# --------------------------------------------------------------------------


def test_toc_off_uses_plain_bold_paragraphs_and_no_references(tmp_path):
    parsed = parse_markdown(MARKDOWN.split("[ВСТАВИТЬ СКРИНШОТ")[0] + "\n## Выводы\nOK\n\n## Список использованных источников\n1. A\n")
    report = parsed.document
    report.options = ReportOptions(
        include_toc=False,
        include_references=False,
        syntax_highlight=False,
        use_guap_styles=False,
    )
    doc = build_report_document(report)
    assert "TOC" not in doc.element.xml
    assert doc.settings.element.find(qn("w:updateFields")) is None
    h = next(p for p in doc.paragraphs if p.text.startswith("1\tПостановка"))
    assert h.style.name == "Normal"
    assert h.runs[0].bold is True
    assert abs(h.paragraph_format.first_line_indent.cm - 1.25) < 0.01
    assert not any(p.text == "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ" for p in doc.paragraphs)
    assert not any("A" == p.text.split("\t")[-1] for p in doc.paragraphs)
    # без подсветки код чёрный
    for r in doc.tables[-1]._tbl.iter(qn("w:color")):
        assert r.get(qn("w:val")) == "000000"


def test_missing_slot_file_raises(tmp_path):
    parsed = parse_markdown("## 1 Раздел\n\n[ВСТАВИТЬ СКРИНШОТ — Рисунок 1 – X]\n")
    with pytest.raises(ReportBuildError):
        build_report_document(parsed.document)
    with pytest.raises(ReportBuildError):
        build_report_document(parsed.document, assets={"figure_1": [str(tmp_path / "nope.png")]})


def test_figure_numbers_do_not_shift_after_multi_file_slot(tmp_path):
    md = (
        "## 1 Раздел\n\n[ВСТАВИТЬ СКРИНШОТ — Рисунок 1 – A]\n\nТекст.\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 2 – B]\n"
    )
    parsed = parse_markdown(md)
    files = {
        "figure_1": [_make_image(tmp_path / "1.png", (100, 100)), _make_image(tmp_path / "2.png", (100, 100))],
        "figure_2": [_make_image(tmp_path / "3.png", (100, 100))],
    }
    doc = build_report_document(parsed.document, assets=files)
    caps = [p.text for p in doc.paragraphs if p.text.startswith("Рисунок")]
    assert caps == ["Рисунок 1 – A (часть 1)", "Рисунок 1 – A (часть 2)", "Рисунок 2 – B"]


def test_no_title_page_option(tmp_path):
    parsed = parse_markdown("## 1 Раздел\nТекст.\n")
    parsed.document.options = ReportOptions(include_title_page=False)
    doc = build_report_document(parsed.document)
    assert doc.sections[0].different_first_page_header_footer is False
    assert "PAGE" in doc.sections[0].footer._element.xml
    assert not any("КАФЕДРА" in p.text for p in doc.paragraphs)


# --------------------------------------------------------------------------
# Порядок элементов по схеме WordprocessingML (Word строг к порядку)
# --------------------------------------------------------------------------

_RPR_ORDER = (
    "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint "
    "noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u "
    "effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath"
).split()
_PPR_ORDER = (
    "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers "
    "pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE "
    "autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents "
    "suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle "
    "rPr sectPr pPrChange"
).split()
_TBLPR_ORDER = (
    "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc "
    "tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook"
).split()


def _assert_order(root, tag, order):
    for el in root.iter(qn(f"w:{tag}")):
        names = [c.tag.rsplit("}", 1)[-1] for c in el if c.tag.startswith("{" + NS["w"] + "}")]
        idx = [order.index(n) for n in names if n in order]
        assert idx == sorted(idx), f"{tag}: нарушен порядок {names}"


def test_schema_child_order(built):
    _, doc, _ = built
    for root in (doc.element, doc.sections[0].footer._element, doc.styles.element):
        _assert_order(root, "rPr", _RPR_ORDER)
        _assert_order(root, "pPr", _PPR_ORDER)
    _assert_order(doc.element, "tblPr", _TBLPR_ORDER)


# --------------------------------------------------------------------------
# Этап 5: полировка DOCX, замена '—', формулы в таблицах, титульник, пути
# --------------------------------------------------------------------------


def test_em_dash_replaced_in_text_and_tables_but_kept_in_code(tmp_path: Path):
    md = (
        "## 1 Цель — введение\n"
        "### 1.1 Задачи — детали\n\n"
        "Обычный текст — с длинным тире, но `code — keep` не трогаем.\n\n"
        "1. Пункт — один\n"
        "- Пункт — два с `inline — dash`\n\n"
        "Таблица 1.1 – Сравнение — методы\n\n"
        "| Метод — тип | Описание |\n"
        "|---|---|\n"
        "| Быстрый — сорт | Работает — стабильно, см. `tag — 1` |\n\n"
        "Таблица 1.2 – Внешняя — таблица\n"
        "[ВСТАВИТЬ ТАБЛИЦУ — данные]\n\n"
        "Листинг 1.1 – Код — пример\n\n"
        "```python\n"
        "msg = 'разделитель — в коде'\n"
        "# комментарий — тоже в коде\n"
        "```\n\n"
        "Листинг 1.2 – Внешний — файл\n"
        "[ВСТАВИТЬ ТЕКСТ ФАЙЛА script.py]\n\n"
        "[ВСТАВИТЬ СКРИНШОТ — Рисунок 1 – Экран — результат]\n"
    )
    csv_path = tmp_path / "ext.csv"
    csv_path.write_text("Колонка — 1;Значение — 2\nА — Б;В — Г\n", encoding="utf-8")
    py_path = tmp_path / "script.py"
    py_path.write_text('label = "внешний — код"\n', encoding="utf-8")
    img_path = _make_image(tmp_path / "screen.png", (300, 200))

    parsed = parse_markdown(md, work_num="1")
    doc = build_report_document(
        parsed.document,
        assets={
            "table_1": [str(csv_path)],
            "listing_1": [str(py_path)],
            "figure_1": [img_path],
        },
    )

    # Заголовки, списки и подписи не содержат '—' (по умолчанию заменены на '–')
    assert any(p.text == "1\tЦель – введение" for p in doc.paragraphs)
    assert any(p.text == "1.1\tЗадачи – детали" for p in doc.paragraphs)
    assert any(p.text == "1)\tПункт – один" for p in doc.paragraphs)
    assert any(p.text == "Таблица 1 – Сравнение – методы" for p in doc.paragraphs)
    assert any(p.text == "Таблица 2 – Внешняя – таблица" for p in doc.paragraphs)
    assert any(p.text == "Листинг 1 – Код – пример" for p in doc.paragraphs)
    assert any(p.text == "Листинг 2 – Внешний – файл" for p in doc.paragraphs)
    assert any(p.text == "Рисунок 1 – Экран – результат" for p in doc.paragraphs)

    # В абзаце и списке вне инлайн-кода '—' заменён на '–', а внутри инлайн-кода сохранён
    body_p = next(p for p in doc.paragraphs if p.text.startswith("Обычный текст"))
    assert "Обычный текст – с длинным тире" in body_p.text
    assert "code — keep" in body_p.text

    bullet_p = next(p for p in doc.paragraphs if p.text.startswith("-\tПункт"))
    assert "Пункт – два" in bullet_p.text
    assert "inline — dash" in bullet_p.text

    # Таблицы (Markdown и внешняя): '—' заменён на '–', а внутри инлайн-кода в ячейке сохранён
    cap_t1 = _find_para(doc, "Таблица 1")
    t1_el = cap_t1._p.getnext()
    t1_text = "".join(t1_el.itertext())
    assert "Метод – тип" in t1_text
    assert "Быстрый – сорт" in t1_text
    assert "Работает – стабильно" in t1_text
    assert "tag — 1" in t1_text

    cap_t2 = _find_para(doc, "Таблица 2")
    t2_el = cap_t2._p.getnext()
    t2_text = "".join(t2_el.itertext())
    assert "\u2014" not in t2_text
    assert "Колонка – 1" in t2_text and "А – Б" in t2_text

    # Листинги кода (встроенный и внешний): '—' сохранён нетронутым
    cap_l1 = _find_para(doc, "Листинг 1")
    l1_text = "".join(cap_l1._p.getnext().itertext())
    assert "разделитель — в коде" in l1_text
    assert "комментарий — тоже в коде" in l1_text

    cap_l2 = _find_para(doc, "Листинг 2")
    l2_text = "".join(cap_l2._p.getnext().itertext())
    assert "внешний — код" in l2_text


def test_table_cells_inline_math_and_left_alignment(tmp_path: Path):
    md = (
        "## 1 Сложность\n\n"
        "Таблица 1.1 – Асимптотика\n\n"
        "| **Алгоритм** | Поиск | Худший случай |\n"
        "|---|---|---|\n"
        "| Бинарный | $O(\\log n)$ | $O(n^2)$ |\n"
        "| Хеш-таблица | $O(1)$ | $N \\le 100$ |\n\n"
        "Таблица 1.2 – Импорт с формулами\n"
        "[ВСТАВИТЬ ТАБЛИЦУ — формулы]\n"
    )
    csv_path = tmp_path / "math.csv"
    csv_path.write_text("Операция;Оценка\nВставка;$O(1)$\nСортировка;$O(\\log n)$ и $O(n^2)$\n", encoding="utf-8")

    parsed = parse_markdown(md, work_num="1")
    doc = build_report_document(parsed.document, assets={"table_1": [str(csv_path)]})

    for cap_prefix in ("Таблица 1", "Таблица 2"):
        cap = _find_para(doc, cap_prefix)
        tbl_el = cap._p.getnext()
        table = doc.tables[next(i for i, t in enumerate(doc.tables) if t._tbl is tbl_el)]
        full_text = "".join(tbl_el.itertext())
        assert "$" not in full_text
        assert "**" not in full_text
        assert "O(log n)" in full_text
        assert "O(1)" in full_text
        assert tbl_el.find(f".//{{{M_NS}}}oMath") is not None
        for row in table.rows:
            for cell in row.cells:
                p = cell.paragraphs[0]
                assert p.alignment == WD_ALIGN_PARAGRAPH.LEFT


def test_title_page_no_leading_empty_paragraph(tmp_path: Path):
    from docx.oxml import OxmlElement

    from core.title_generator import DEFAULT_TEMPLATE_PATH, build_title_document

    # 1. На штатном шаблоне первый абзац — сразу «ГУАП», без пустого ¶ сверху
    doc = build_title_document(TitleData(work_title="Длинное название лабораторной работы для проверки вёрстки титульного листа"))
    assert doc.paragraphs[0].text.strip() == "ГУАП"
    assert doc.paragraphs[0].paragraph_format.space_before.pt == 0
    first_body_child = next(iter(doc.element.body))
    assert first_body_child.tag == qn("w:p")
    assert first_body_child is doc.paragraphs[0]._p

    # Город/год закреплён внизу через w:framePr и НЕ содержит w:br[@w:type="page"];
    # при include_page_break=True разрыв вынесен в отдельный абзац вне фрейма
    city_p = next(p for p in doc.paragraphs if p.text.startswith("Санкт-Петербург "))
    assert not any(
        br.get(qn("w:type")) == "page"
        for br in city_p._p.findall(".//" + qn("w:br"))
    )
    assert doc.paragraphs[-1] is not city_p
    assert doc.paragraphs[-1]._p.find("./" + qn("w:pPr") + "/" + qn("w:framePr")) is None
    assert any(
        br.get(qn("w:type")) == "page"
        for br in doc.paragraphs[-1]._p.findall(".//" + qn("w:br"))
    )

    # 2. Если в шаблон попадёт лишний пустой абзац сверху — build_title_document удалит его
    dirty_tpl = tmp_path / "dirty_title.docx"
    raw_doc = Document(str(DEFAULT_TEMPLATE_PATH))
    raw_doc.element.body.insert(0, OxmlElement("w:p"))
    raw_doc.save(str(dirty_tpl))

    cleaned = build_title_document(TitleData(department="42", year="2027"), template_path=dirty_tpl)
    assert cleaned.paragraphs[0].text.strip() == "ГУАП"
    assert cleaned.paragraphs[1].text == "КАФЕДРА № 42"
    assert any(p.text == "Санкт-Петербург 2027" for p in cleaned.paragraphs)


def test_frozen_paths_resolution(monkeypatch, tmp_path: Path):
    import sys

    from core import paths

    meipass_dir = tmp_path / "_internal"
    exe_dir = tmp_path / "dist_app"
    fake_exe = exe_dir / "GostGUAP_Report.exe"

    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "_MEIPASS", str(meipass_dir), raising=False)
    monkeypatch.setattr(sys, "executable", str(fake_exe))

    assert paths.is_frozen() is True
    assert paths.get_asset_path("title_template.docx") == meipass_dir / "assets" / "title_template.docx"
    assert paths.get_data_path("presets.json") == exe_dir.resolve() / "data" / "presets.json"
    assert paths.get_data_path("imported_tables") == exe_dir.resolve() / "data" / "imported_tables"
