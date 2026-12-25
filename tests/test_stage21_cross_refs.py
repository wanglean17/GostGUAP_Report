"""Тесты этапа 2.1-2 (B1 + N4): именованные метки {#id} и кросс-ссылки [тип:id]."""

from __future__ import annotations

from pathlib import Path

import pytest
from docx import Document
from PIL import Image

from core.cli_runner import main as cli_main
from core.docx_builder import build_report_document
from core.linter import apply_safe_typography_fixes, lint_markdown_report
from core.models import BlockType, ReportOptions
from core.parser import parse_markdown
from core.validator import IssueLevel, validate_report


def _all_docx_text(doc: Document) -> str:
    parts = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


def test_parse_anchors_stripped_from_titles_and_captions(tmp_path: Path) -> None:
    md = """\
# ВВЕДЕНИЕ {#intro}

## 1 Архитектура системы {#arch}

### 1.1 База данных {#db}

#### 1.1.1 Индексы {#idx}

Таблица – Сравнение решений {#tbl_cmp}

| Параметр | Значение |
| --- | --- |
| A | B |

Листинг – Парсер {#lst_parser}

```python
def f():
    return "[рис:fig_ui]"
```

[ВСТАВИТЬ СКРИНШОТ: Главное окно {#fig_ui}]

```gost-flow
(Начало)
[Шаг]
(Конец)
```
Рисунок – Алгоритм обработки {#fig_flow}

$$E = mc^2$$ {#eq_energy}

$$a^2 + b^2 = c^2$$ (2) {#eq_pyth}

# ПРИЛОЖЕНИЕ А: Исходный код {#app_code}

Листинг – Вспомогательный модуль {#lst_app}

```python
x = 1
```
"""
    doc = parse_markdown(md).document

    anchors = {
        b.meta.get("anchor_id"): (b.block_type, b.text, b.caption, b.number)
        for b in doc.blocks
        if b.meta.get("anchor_id")
    }

    assert set(anchors.keys()) == {
        "intro",
        "arch",
        "db",
        "idx",
        "tbl_cmp",
        "lst_parser",
        "fig_ui",
        "fig_flow",
        "eq_energy",
        "eq_pyth",
        "app_code",
        "lst_app",
    }

    # Метка {#id} полностью вырезана из заголовков, подписей и label слотов
    for b in doc.blocks:
        assert "{#" not in (b.text or "")
        assert "{#" not in (b.caption or "")
    for slot in doc.slots:
        assert "{#" not in slot.label

    assert anchors["arch"][1] == "Архитектура системы"
    assert anchors["db"][1] == "База данных"
    assert anchors["idx"][1] == "Индексы"
    assert anchors["tbl_cmp"][2] == "Сравнение решений"
    assert anchors["lst_parser"][2] == "Парсер"
    assert anchors["fig_ui"][2] == "Главное окно"
    assert anchors["fig_flow"][2] == "Алгоритм обработки"
    assert anchors["app_code"][1] == "Исходный код"
    assert anchors["eq_pyth"][3] == "2"


def test_cross_refs_resolve_in_all_zones_and_numbering_modes(tmp_path: Path) -> None:
    img_path = tmp_path / "ui.png"
    Image.new("RGB", (120, 80), (240, 240, 240)).save(img_path)

    md = """\
# ВВЕДЕНИЕ {#intro}

См. раздел [разд:arch], подраздел [разд:db], пункт [разд:idx] и раздел [разд:intro].

## 1 Архитектура {#arch}

### 1.1 Хранение {#db}

#### 1.1.1 Индексы {#idx}

В таблице [табл:cmp], на рисунке [рис:ui], в листинге [лист:p], по формуле ([форм:loss]) и в приложении [прил:code] приведены детали.
Не трогать код `[рис:ui]`, формулу $[табл:cmp]$, ссылку [сайт](https://example.com) и источник [1].

- Элемент списка со ссылкой на рисунок [рис:ui] и таблицу [табл:cmp].

Примечание – В примечании ссылка на листинг [лист:p].

Таблица – Сравнение {#cmp}

| Объект | Ссылка |
| --- | --- |
| Рисунок | см. [рис:ui] |

Листинг – Парсер {#p}

```python
print("[рис:ui] {#fake}")
```

[ВСТАВИТЬ СКРИНШОТ: Интерфейс {#ui}]
Подрисуночный текст: см. таблицу [табл:cmp].

$$L = x + y$$ {#loss}

# ПРИЛОЖЕНИЕ: Дополнительные материалы {#code}

Таблица – Таблица в приложении {#app_tbl}

| K | V |
| --- | --- |
| 1 | 2 |

Ссылка на таблицу приложения: [табл:app_tbl].

## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ

1. Пример источника.
"""
    parsed = parse_markdown(md)
    doc = parsed.document
    fig_slot = next(s for s in doc.slots if s.kind == "figure")
    assets = {fig_slot.slot_id: [str(img_path)]}

    # Проверка в режиме continuous
    opts_cont = ReportOptions(
        include_title_page=False,
        include_toc=False,
        numbering_mode="continuous",
    )
    doc.options = opts_cont
    issues = validate_report(doc, assets=assets, raw_markdown=md)
    assert not [i for i in issues if i.level == IssueLevel.ERROR], issues

    docx_cont = build_report_document(doc, assets=assets)
    text_cont = _all_docx_text(docx_cont)
    assert "{#intro}" not in text_cont
    assert "{#arch}" not in text_cont
    assert "{#db}" not in text_cont
    assert "{#idx}" not in text_cont
    assert "{#cmp}" not in text_cont
    assert "{#ui}" not in text_cont
    assert "{#loss}" not in text_cont
    assert "{#code}" not in text_cont
    assert "{#app_tbl}" not in text_cont
    assert "См. раздел 1, подраздел 1.1, пункт 1.1.1 и раздел ВВЕДЕНИЕ." in text_cont
    assert "В таблице 1, на рисунке 1, в листинге 1, по формуле (1) и в приложении А" in text_cont
    assert "Элемент списка со ссылкой на рисунок 1 и таблицу 1." in text_cont
    assert "В примечании ссылка на листинг 1." in text_cont
    assert "см. 1" in text_cont  # внутри ячейки таблицы
    assert "см. таблицу 1." in text_cont  # в подрисуночном тексте
    assert "Ссылка на таблицу приложения: А.1." in text_cont
    # Код и инлайн-код не подменились
    assert "[рис:ui]" in text_cont  # осталось в инлайн-коде и блоке кода
    assert 'print("[рис:ui] {#fake}")' in text_cont
    assert "источник [1]." in text_cont

    # Проверка в режиме by_section
    opts_sec = ReportOptions(
        include_title_page=False,
        include_toc=False,
        numbering_mode="by_section",
    )
    doc.options = opts_sec
    docx_sec = build_report_document(doc, assets=assets)
    text_sec = _all_docx_text(docx_sec)
    assert "В таблице 1.1, на рисунке 1.1, в листинге 1.1, по формуле (1.1) и в приложении А" in text_sec
    assert "Ссылка на таблицу приложения: А.1." in text_sec


def test_cross_ref_follows_auto_moved_long_listing_to_appendix() -> None:
    long_code = "\n".join(f"line_{i} = {i}" for i in range(1, 25))
    md = f"""\
## 1 Реализация {{#impl}}

Полный код алгоритма приведён в листинге [лист:long_main].

Листинг – Главный модуль {{#long_main}}

```python
{long_code}
```
"""
    doc = parse_markdown(md).document
    doc.options = ReportOptions(
        include_title_page=False,
        include_toc=False,
        auto_move_long_code_to_appendix=True,
        code_appendix_line_threshold=10,
        numbering_mode="continuous",
    )
    built = build_report_document(doc)
    text = _all_docx_text(built)
    assert "Полный код алгоритма приведён в листинге А.1." in text
    assert "[лист:long_main]" not in text
    assert "{#long_main}" not in text


def test_validator_errors_for_missing_duplicate_and_mismatch_anchors() -> None:
    md = """\
## 1 Раздел {#dup}

## 2 Второй {#dup}

Таблица – Сводка {#tbl_1}

| A | B |
| --- | --- |
| 1 | 2 |

Несуществующая ссылка [рис:missing] и неверный тип [рис:tbl_1].
В коде `[рис:ghost]` не должно быть ошибки.
"""
    doc = parse_markdown(md).document
    issues = validate_report(doc, raw_markdown=md)
    errors = [i for i in issues if i.level == IssueLevel.ERROR]
    msgs = "\n".join(e.message for e in errors)

    assert "Дублирующаяся метка {#dup}" in msgs
    assert "[рис:missing]" in msgs
    assert "Несовпадение типа ссылки [рис:tbl_1]" in msgs
    assert "ghost" not in msgs
    assert all(e.source_line is not None for e in errors)

    # Сборка DOCX при висячей ссылке не падает и оставляет сырой [рис:missing]
    doc.options = ReportOptions(include_title_page=False, include_toc=False)
    built = build_report_document(doc)
    text = _all_docx_text(built)
    assert "[рис:missing]" in text
    assert "[рис:tbl_1]" in text


def test_linter_preserves_anchors_and_xrefs() -> None:
    md = '## 1 Архитектура {#arch}\n\nСм. рисунок [рис:fig_ui] и "пример" в [разд:arch].\n'
    fixed, stats = apply_safe_typography_fixes(md)
    assert sum(stats.values()) >= 1
    assert "{#arch}" in fixed
    assert "[рис:fig_ui]" in fixed
    assert "[разд:arch]" in fixed
    issues = lint_markdown_report(fixed)
    assert not any("{#arch}" in i.snippet or "[рис:fig_ui]" in i.snippet for i in issues)


def test_cli_build_and_lint_with_cross_refs(tmp_path: Path) -> None:
    md_path = tmp_path / "report.md"
    out_docx = tmp_path / "report.docx"
    md_path.write_text(
        """\
## 1 Раздел {#s1}

В таблице [табл:t1] раздела [разд:s1] указаны параметры.

Таблица – Параметры {#t1}

| Имя | Значение |
| --- | --- |
| k | 1 |
""",
        encoding="utf-8",
    )
    assert cli_main(["lint", str(md_path), "--strict"]) == 0
    assert cli_main(["build", str(md_path), "-o", str(out_docx), "--strict"]) == 0
    assert out_docx.is_file()
    text = _all_docx_text(Document(str(out_docx)))
    assert "В таблице 1 раздела 1 указаны параметры." in text
    assert "{#" not in text

    # Висячая ссылка должна ловиться cli lint --strict (код возврата 1)
    bad_md = tmp_path / "bad.md"
    bad_md.write_text("## 1 Тест {#s1}\n\nСм. рисунок [рис:absent].\n", encoding="utf-8")
    assert cli_main(["lint", str(bad_md), "--strict"]) == 1
