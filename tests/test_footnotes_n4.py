"""Автотесты для N4: сноски ГОСТ ([^1] / [^id]), OOXML word/footnotes.xml и round-trip."""

from __future__ import annotations

import ast
from pathlib import Path
import zipfile

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from lxml import etree

from core.docx_builder import build_report
from core.docx_importer import import_docx_for_gost
from core.footnotes import assign_footnote_numbers, extract_footnote_ref_ids
from core.linter import apply_safe_typography_fixes, lint_markdown_report
from core.live_preview import render_preview_html
from core.models import ReportDocument
from core.parser import parse_markdown
from core.spellcheck import check_line
from core.validator import validate_report

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def test_footnotes_module_has_no_pyside6() -> None:
    src = Path("core/footnotes.py").read_text(encoding="utf-8")
    tree = ast.parse(src)
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith("PySide6")
        elif isinstance(node, ast.ImportFrom):
            assert not (node.module or "").startswith("PySide6")


def test_parse_footnotes_skips_code_math_urls_and_keeps_refs() -> None:
    md = """## 1 Введение

Текст с библиографией [1], ссылкой [табл:t1], сноской [^first] и числовой [^2].
В коде `[^in_code]`, формуле $a[^in_math]$ и ссылке https://example.com/[^in_url] сносок нет.

```python
# [^in_fence]: Не является определением
x = "[^in_fence]"
```

Таблица 1 – Данные {#t1}

| Параметр | Значение |
| --- | --- |
| A | 10 |

[^first]: Первое определение, см. [табл:t1].
    Продолжение строки с отступом.
[^2]: Второе определение.
[^unused]: Лишняя сноска.
"""
    res = parse_markdown(md)
    doc = res.document
    assert [f.note_id for f in doc.footnotes] == ["first", "2", "unused"]
    assert "Продолжение строки с отступом." in doc.footnotes[0].text
    assert doc.footnotes[0].source_line is not None
    # Строки определений не попали в абзацы
    assert all("[^first]:" not in b.text for b in doc.blocks)

    id_map, ordered = assign_footnote_numbers(doc)
    assert id_map == {"first": 1, "2": 2}
    assert [f.note_id for f in ordered] == ["first", "2"]
    assert extract_footnote_ref_ids("Текст `[^c]` $x[^m]$ [^ok]") == ["ok"]

    # Round-trip модели ReportDocument
    restored = ReportDocument.from_dict(doc.to_dict())
    assert [f.note_id for f in restored.footnotes] == ["first", "2", "unused"]
    # Старые словари без ключа footnotes читаются без ошибок
    legacy = doc.to_dict()
    legacy.pop("footnotes", None)
    assert ReportDocument.from_dict(legacy).footnotes == []


def test_docx_ooxml_footnotes_xml_and_round_trip(tmp_path: Path) -> None:
    md = """## 1 Анализ

Первый тезис[^alpha] и второй тезис[^beta], а также ссылка на литературу [1].

Таблица 1 – Замеры {#t_res}

| X | Y |
| --- | --- |
| 1 | 2 |

## Список использованных источников

1. Иванов И. И. Тестовый источник. – 2025.

[^alpha]: Пояснение со ссылкой на таблицу [табл:t_res].
[^beta]: Второе пояснение по ГОСТ.
"""
    doc = parse_markdown(md).document
    doc.options.include_title_page = False
    out_docx = tmp_path / "with_footnotes.docx"
    build_report(doc, out_docx)

    with zipfile.ZipFile(out_docx, "r") as zf:
        assert "word/footnotes.xml" in zf.namelist()
        ct = zf.read("[Content_Types].xml").decode("utf-8")
        assert "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml" in ct
        rels = zf.read("word/_rels/document.xml.rels").decode("utf-8")
        assert "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" in rels

        fn_root = etree.fromstring(zf.read("word/footnotes.xml"))
        fn_nodes = fn_root.findall(f"{{{W_NS}}}footnote")
        ids = [(n.get(f"{{{W_NS}}}id"), n.get(f"{{{W_NS}}}type")) for n in fn_nodes]
        assert ids == [("-1", "separator"), ("0", "continuationSeparator"), ("1", None), ("2", None)]

        fn_text_xml = zf.read("word/footnotes.xml").decode("utf-8")
        assert "[табл:t_res]" not in fn_text_xml
        assert "1" in fn_text_xml
        assert "Второе пояснение по ГОСТ." in fn_text_xml

        # Проверка стиля TNR 10 пт, интервал 1.0, без красной строки
        first_user_fn = fn_nodes[2]
        p_el = first_user_fn.find(f"{{{W_NS}}}p")
        assert p_el is not None
        ppr = p_el.find(f"{{{W_NS}}}pPr")
        assert ppr is not None
        sp = ppr.find(f"{{{W_NS}}}spacing")
        assert sp is not None and sp.get(f"{{{W_NS}}}line") == "240"
        ind = ppr.find(f"{{{W_NS}}}ind")
        assert ind is not None and ind.get(f"{{{W_NS}}}firstLine") == "0"
        jc = ppr.find(f"{{{W_NS}}}jc")
        assert jc is not None and jc.get(f"{{{W_NS}}}val") == "both"
        sz_vals = [el.get(f"{{{W_NS}}}val") for el in first_user_fn.findall(f".//{{{W_NS}}}sz")]
        assert "20" in sz_vals

        doc_xml = zf.read("word/document.xml").decode("utf-8")
        assert doc_xml.count("w:footnoteReference") == 2

    # Round-trip import -> parse -> build -> import (идемпотентность)
    imp1 = import_docx_for_gost(out_docx)
    assert "[^1]" in imp1.markdown and "[^2]" in imp1.markdown
    assert "[^1]:" in imp1.markdown and "[^2]:" in imp1.markdown
    assert imp1.stats.get("footnotes") == 2

    doc2 = parse_markdown(imp1.markdown).document
    doc2.options.include_title_page = False
    out_docx2 = tmp_path / "roundtrip.docx"
    build_report(doc2, out_docx2)
    imp2 = import_docx_for_gost(out_docx2)
    assert "[^1]" in imp2.markdown and "[^2]" in imp2.markdown
    assert "[^1]:" in imp2.markdown and "[^2]:" in imp2.markdown
    assert imp2.stats.get("footnotes") == 2


def test_docx_without_footnotes_omits_footnotes_part(tmp_path: Path) -> None:
    doc = parse_markdown("## 1 Раздел\n\nОбычный текст без сносок [1].\n").document
    doc.options.include_title_page = False
    out = tmp_path / "plain.docx"
    build_report(doc, out)
    with zipfile.ZipFile(out, "r") as zf:
        assert "word/footnotes.xml" not in zf.namelist()


def test_endnote_reference_stays_warning(tmp_path: Path) -> None:
    doc = Document()
    p = doc.add_paragraph("Текст с концевой сноской")
    r = OxmlElement("w:r")
    en = OxmlElement("w:endnoteReference")
    en.set(qn("w:id"), "1")
    r.append(en)
    p._p.append(r)
    src = tmp_path / "endnote.docx"
    doc.save(src)
    res = import_docx_for_gost(src)
    assert any("сноск" in e.before.lower() or "сноск" in e.snippet.lower() for e in res.manual_review_items)


def test_validator_linter_spellcheck_preview_with_footnotes() -> None:
    md = """## 1 Раздел

Текст со сноской [^ok], без определения [^missing] и в коде `[^ok]`.

[^ok]: Нормальная сноска.
[^orphan]: Не используется.
"""
    doc = parse_markdown(md).document
    issues = validate_report(doc)
    msgs = [i.message for i in issues]
    assert any("[^missing]" in m for m in msgs)
    assert any("[^orphan]" in m for m in msgs)
    assert all(i.source_line is not None for i in issues if "сноск" in i.message.lower())

    fixed, _stats = apply_safe_typography_fixes(md)
    assert "[^ok]" in fixed and "[^ok]:" in fixed and "[^missing]" in fixed
    _ = lint_markdown_report(md)
    assert check_line("Слово [^ok] и определение [^ok]: текст.") == []

    for theme in ("dark", "light"):
        html = render_preview_html(md, theme=theme)
        assert "<sup" in html
        assert "Нормальная сноска." in html
