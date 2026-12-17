"""Тесты этапа 2: парсер, импорт таблиц, валидатор, промт."""

from __future__ import annotations

import urllib.error

import pytest

from core.models import BlockType as BT
from core.parser import (
    HyperlinkToken,
    InlineMathToken,
    TextToken,
    parse_markdown,
    tokenize_inline,
)
from core.prompt_builder import PromptParams, build_prompt
from core.tables_import import (
    TableImportError,
    build_google_sheets_export_url,
    load_table_from_clipboard_text,
    load_table_from_csv,
    load_table_from_google_sheets,
    load_table_from_xlsx,
)
from core.validator import IssueLevel, validate_report

REPORT = """Конечно! Вот готовый отчёт:

---

## Титульный лист

- Кафедра: 41
- Тип работы: лабораторная
- Номер работы: 3
- Название работы: Сортировки
- Дисциплина: «Алгоритмы и структуры данных»
- Группа: 4517

---

## 1 Цель работы

Изучить **быстрые** алгоритмы, см. `qsort` и *важно* [https://example.com](https://example.com).
Также https://ru.wikipedia.org/wiki/Sort. Сложность $O(n \\log n)$.

## 2 Ход работы

### 2.1 Подготовка

Список шагов:

1. Первый шаг
    - вложенный пункт
    - ещё один **пункт**
2. Второй шаг
   продолжение строки

Как видно из таблицы 3.1, результаты различны.

Таблица 3.1 – Результаты замеров

| Метод | Время, мс |
|-------|-----------|
| Quick | 12 |
| Merge | 15 |

В листинге 3.1 приведён код.

Листинг 3.1 – Быстрая сортировка

```python
def qsort(a):
    return a
---
```

Формула:

$$
T(n) = n \\log n \\qquad (3.1)
$$

Результат на рисунках 1 и 2.

[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]
*Что должно быть на скриншоте:* окно программы
Рисунок 1 – Запуск

[ВСТАВИТЬ СКРИНШОТ — Рисунок 2]
*Что должно быть на скриншоте:* вывод консоли
Рисунок 2 – Вывод

*Инструкция:* вставьте картинку

Таблица 3.2 – Внешние данные
[ВСТАВИТЬ ТАБЛИЦУ — данные эксперимента]

[ВСТАВИТЬ ТЕКСТ ФАЙЛА main.py]

## Выводы

Всё работает.

### Короткая памятка для студента

- не забудь распечатать
"""


@pytest.fixture(scope="module")
def parsed():
    return parse_markdown(REPORT, work_num=3)


def test_noise_and_hints(parsed):
    texts = " ".join(b.text for b in parsed.document.blocks)
    assert "Конечно" not in texts and "памятк" not in texts.lower()
    assert "Титульный" not in texts and "распечатать" not in texts
    assert "вставьте картинку" not in texts
    h = parsed.title_hints
    assert h["department"] == "41" and h["work_type"] == "ЛАБОРАТОРНОЙ"
    assert h["work_number"] == "3" and h["course_name"] == "Алгоритмы и структуры данных"
    assert h["student_group"] == "4517" and h["work_title"] == "Сортировки"
    assert parsed.document.blocks[0].block_type == BT.SECTION


def test_headings_and_special(parsed):
    bl = parsed.document.blocks
    assert (bl[0].number, bl[0].text) == ("1", "Цель работы")
    subs = [b for b in bl if b.block_type == BT.SUBSECTION]
    assert subs[0].number == "2.1"
    sp = [b for b in bl if b.block_type == BT.PAGE_BREAK_SECTION]
    assert sp[0].meta["kind"] == "conclusions"


def test_inline_tokens(parsed):
    p = parsed.document.blocks[1]
    assert "**" not in p.text and "`" not in p.text
    toks = tokenize_inline(p.text if False else "Изучить **быстрые** `qsort` *важно* [u](https://e.com) https://x.org/a. $O(n)$")
    kinds = [type(t) for t in toks]
    assert HyperlinkToken in kinds and InlineMathToken in kinds
    assert any(isinstance(t, TextToken) and t.italic and t.text == "важно" for t in toks)
    links = [t for t in toks if isinstance(t, HyperlinkToken)]
    assert links[1].url == "https://x.org/a"  # без точки в конце
    assert "быстрые qsort" in "".join(t.text for t in toks if isinstance(t, TextToken))


def test_lists(parsed):
    items = [b for b in parsed.document.blocks if b.block_type == BT.LIST_ITEM]
    assert [(i.level, i.ordered) for i in items] == [(1, True), (2, False), (2, False), (1, True)]
    assert items[2].text == "ещё один пункт"
    assert items[3].list_index == 2 and items[3].text.endswith("продолжение строки")


def test_table_and_listing(parsed):
    bl = parsed.document.blocks
    t = next(b for b in bl if b.block_type == BT.TABLE)
    assert t.number == "3.1" and t.caption == "Результаты замеров"
    assert t.rows == [["Метод", "Время, мс"], ["Quick", "12"], ["Merge", "15"]]
    l = next(b for b in bl if b.block_type == BT.LISTING)
    assert l.number == "3.1" and l.caption == "Быстрая сортировка" and l.language == "python"
    assert "---" in l.text  # внутри кода не удаляется


def test_formula(parsed):
    f = next(b for b in parsed.document.blocks if b.block_type == BT.FORMULA_BLOCK)
    assert f.number == "3.1" and f.text == "T(n) = n \\log n"


def test_figures_grouping_and_slots(parsed):
    figs = [b for b in parsed.document.blocks if b.block_type == BT.FIGURE]
    assert [f.number for f in figs] == ["1", "2"]
    assert figs[0].caption == "Запуск" and figs[0].meta["hint"] == "окно программы"
    assert all(f.meta["is_grouped"] for f in figs)
    kinds = {s.slot_id: s.kind for s in parsed.document.slots}
    assert kinds == {"figure_1": "figure", "figure_2": "figure",
                     "table_1": "table", "listing_1": "listing"}
    ext_t = next(b for b in parsed.document.blocks if b.block_type == BT.EXTERNAL_TABLE)
    assert ext_t.number == "3.2" and ext_t.caption == "Внешние данные"
    ext_l = next(b for b in parsed.document.blocks if b.block_type == BT.EXTERNAL_LISTING)
    assert ext_l.language == "python" and ext_l.meta["auto_caption"]
    assert ext_l.number == "3.2"
    for b in parsed.document.blocks:
        assert "ВСТАВИТЬ" not in b.text


def test_single_figure_not_grouped_and_auto_table_caption():
    md = "## 1 Раздел\n\n[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]\n\n| a | b |\n|---|---|\n| 1 | 2 |\n"
    r = parse_markdown(md, work_num=5)
    fig = r.document.blocks[1]
    assert fig.meta["is_grouped"] is False
    tbl = r.document.blocks[2]
    assert tbl.number == "5.1" and tbl.meta["auto_caption"]


def test_unknown_marker_kept_and_validated():
    r = parse_markdown("## 1 Раздел\n\nТекст [ВСТАВИТЬ ЧТО-ТО]\n")
    issues = validate_report(r.document, {})
    assert any(i.level == IssueLevel.ERROR and "метка" in i.message for i in issues)


# ---------------- validator ----------------


def test_validator_slots_and_mentions(parsed, tmp_path):
    doc = parsed.document
    issues = validate_report(doc, {})
    errs = [i for i in issues if i.level == IssueLevel.ERROR]
    assert {i.slot_id for i in errs} == {"figure_1", "figure_2", "table_1", "listing_1"}
    img = tmp_path / "a.png"
    img.write_bytes(b"x")
    ok = {"figure_1": [str(img)], "figure_2": [str(img)], "table_1": [str(img)],
          "listing_1": [str(img)]}
    issues = validate_report(doc, ok)
    assert not [i for i in issues if i.level == IssueLevel.ERROR]
    warns = [i.message for i in issues if i.level == IssueLevel.WARNING]
    assert not any("Таблица 1" in w or "Листинг 1" in w for w in warns)  # таблица и листинг упомянуты
    assert any("Таблица 2" in w for w in warns)  # внешняя таблица без упоминания
    # рисунки упомянуты парной ссылкой «на рисунках 1 и 2» -> предупреждений быть не должно
    assert not any("Рисунок 1" in w for w in warns)
    assert not any("Рисунок 2" in w for w in warns)
    bad = validate_report(doc, {"figure_1": [str(tmp_path / "nope.png")]})
    assert any("не найден" in i.message for i in bad)


# ---------------- tables import ----------------


def test_csv_semicolon_cp1251(tmp_path):
    p = tmp_path / "t.csv"
    p.write_bytes("Имя;Знач\nА;1,5\nБ;2\n".encode("cp1251"))
    assert load_table_from_csv(p) == [["Имя", "Знач"], ["А", "1,5"], ["Б", "2"]]


def test_csv_comma_utf8(tmp_path):
    p = tmp_path / "t.csv"
    p.write_text("a,b\n1,2\n", encoding="utf-8")
    assert load_table_from_csv(p) == [["a", "b"], ["1", "2"]]


def test_xlsx(tmp_path):
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["x", "y"])
    ws.append([1, 2.5])
    ws.append([3.0, "=A2+1"])
    wb.create_sheet("Other").append(["z"])
    p = tmp_path / "t.xlsx"
    wb.save(p)
    assert load_table_from_xlsx(p, "Data")[:2] == [["x", "y"], ["1", "2.5"]]
    assert load_table_from_xlsx(p, "Other") == [["z"]]
    with pytest.raises(TableImportError):
        load_table_from_xlsx(p, "Nope")


def test_google_sheets():
    url = "https://docs.google.com/spreadsheets/d/AbC_123-x/edit#gid=77"
    assert build_google_sheets_export_url(url) == (
        "https://docs.google.com/spreadsheets/d/AbC_123-x/export?format=csv&gid=77"
    )
    got = {}

    def fetch(u, t):
        got["u"], got["t"] = u, t
        return "a,b\n1,2\n".encode(), "text/csv"

    assert load_table_from_google_sheets(url, fetch=fetch) == [["a", "b"], ["1", "2"]]
    assert got["t"] > 0
    with pytest.raises(TableImportError, match="доступ"):
        load_table_from_google_sheets(url, fetch=lambda u, t: (b"<html>", "text/html"))

    def denied(u, t):
        raise urllib.error.HTTPError(u, 403, "Forbidden", {}, None)

    with pytest.raises(TableImportError, match="доступ"):
        load_table_from_google_sheets(url, fetch=denied)
    with pytest.raises(TableImportError):
        load_table_from_google_sheets("https://example.com")


def test_clipboard():
    assert load_table_from_clipboard_text("a\tb\r\n1\t2\r\n") == [["a", "b"], ["1", "2"]]
    assert load_table_from_clipboard_text('a\t"x\ny"\n') == [["a", "x\ny"]]
    assert load_table_from_clipboard_text("") == []


# ---------------- prompt ----------------


def test_prompt_builder():
    txt = build_prompt(PromptParams("ЛАБОРАТОРНОЙ", "4", "Графы", "АиСД", "7",
                                    "Реализовать BFS", include_references=True))
    for part in ("№ 4", "Графы", "АиСД", "Вариант: 7", "Реализовать BFS", "LaTeX",
                 "Листинг 1", "Таблица 1", "[ВСТАВИТЬ СКРИНШОТ — Рисунок N]",
                 "Markdown", "Список использованных источников"):
        assert part in txt
    assert "Список использованных источников" not in build_prompt(PromptParams())
    txt_by_lab = build_prompt(PromptParams(
        "ЛАБОРАТОРНОЙ", "4", "Графы", "АиСД", "7",
        "Реализовать BFS", include_references=True, numbering_mode="by_lab",
    ))
    assert "Листинг 4.1" in txt_by_lab and "Таблица 4.1" in txt_by_lab
