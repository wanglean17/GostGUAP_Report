"""Автотесты этапа 2/4 (v1.3.0): библиография ГОСТ Р 7.0.100-2018."""

from __future__ import annotations

import ast
import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from PySide6.QtWidgets import QApplication

from core.bibliography import (
    SOURCE_TYPES,
    abbreviate_city,
    check_bibliography_consistency,
    extract_text_citations,
    format_authors,
    format_bibliography_entry,
    parse_bibliography_section,
    reorder_bibliography_by_citations,
    upsert_bibliography_section,
    validate_source_fields,
)
from core.docx_builder import build_report_document
from core.models import ReportOptions
from core.parser import parse_markdown
from core.validator import IssueLevel, validate_report
from ui.bibliography_dialog import BibliographyDialog
from ui.main_window import MainWindow


@pytest.fixture(scope="module")
def qapp():
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


# --------------------------------------------------------------------------
# Инвариант отсутствия PySide6 в core/bibliography.py
# --------------------------------------------------------------------------


def test_core_bibliography_has_no_pyside6_import():
    path = Path(__file__).resolve().parent.parent / "core" / "bibliography.py"
    source = path.read_text(encoding="utf-8")
    tree = ast.parse(source)
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                assert not alias.name.startswith("PySide6")
        elif isinstance(node, ast.ImportFrom):
            assert not (node.module or "").startswith("PySide6")


# --------------------------------------------------------------------------
# Автосокращение городов и авторы
# --------------------------------------------------------------------------


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("Москва", "М."),
        ("г. Москва", "М."),
        ("Санкт-Петербург", "СПб."),
        ("Париж", "P."),
        ("Лондон", "L."),
        ("Нью-Йорк", "N. Y."),
        ("New York", "N. Y."),
        ("Казань", "Казань"),
        ("Ростов-на-Дону", "Ростов-на-Дону"),
    ],
)
def test_abbreviate_city(raw, expected):
    assert abbreviate_city(raw) == expected


def test_format_authors_rules():
    h1, r1 = format_authors("Осин А. В.")
    assert h1 == "Осин, А. В."
    assert r1 == "А. В. Осин"

    h2, r2 = format_authors("Игнатьев С. В.\nМешков И. А.")
    assert h2 == "Игнатьев, С. В."
    assert r2 == "С. В. Игнатьев, И. А. Мешков"

    h3, r3 = format_authors("Варламова Л. Н.; Баюн Л. С.; Бастрикова К. А.")
    assert h3 == "Варламова, Л. Н."
    assert r3 == "Л. Н. Варламова, Л. С. Баюн, К. А. Бастрикова"

    h4, r4 = format_authors("Говдя В. В.; Дегальцева Ж. В.; Чужинов С. В.; Шулепина С. А.")
    assert h4 == ""
    assert r4 == "В. В. Говдя, Ж. В. Дегальцева, С. В. Чужинов, С. А. Шулепина"

    h5, r5 = format_authors("Швецов А. Н.; Суконщиков А. А.; Кочкин Д. В.; Иванов И. И.; Петров П. П.")
    assert h5 == ""
    assert r5 == "А. Н. Швецов, А. А. Суконщиков, Д. В. Кочкин [и др.]"

    hf, rf = format_authors("Subbarac E. C.; Smith J.; Brown A.; White B.; Black C.", foreign=True)
    assert hf == ""
    assert rf.endswith("[et al.]")


# --------------------------------------------------------------------------
# Все 18 категорий из refs/primer_bibl.pdf
# --------------------------------------------------------------------------


def test_all_18_source_types_registered():
    assert len(SOURCE_TYPES) == 18
    orders = [s.order for s in SOURCE_TYPES]
    assert orders == list(range(1, 19))


def test_format_book_author_variants():
    s1 = format_bibliography_entry(
        "book_author",
        {
            "authors": "Осин А. В.",
            "title": "Мультимедиа в образовании",
            "subtitle": "контекст информатизации",
            "city": "Москва",
            "publisher": "Издательский сервис",
            "year": "2004",
            "pages": "320",
        },
    )
    assert s1 == (
        "Осин, А. В. Мультимедиа в образовании: контекст информатизации / А. В. Осин. – "
        "М.: Издательский сервис, 2004. – 320 с."
    )

    s_ed = format_bibliography_entry(
        "book_author",
        {
            "title": "Управленческий учет",
            "editor": "В. В. Говдя",
            "organization": "КубГАУ",
            "city": "Краснодар",
            "publisher": "КубГАУ",
            "year": "2017",
            "pages": "149",
        },
    )
    assert s_ed.startswith("Управленческий учет / под общ. ред. В. В. Говдя; КубГАУ.")
    assert "Краснодар: КубГАУ, 2017. – 149 с." in s_ed

    s5 = format_bibliography_entry(
        "book_author",
        {
            "authors": "А. Н. Швецов; А. А. Суконщиков; Д. В. Кочкин; И. И. Иванов; П. П. Петров",
            "title": "Распределённые системы",
            "subtitle": "монография",
            "city": "Курск",
            "publisher": "Университетская книга",
            "year": "2017",
            "pages": "196",
        },
    )
    assert s5.startswith("Распределённые системы: монография / А. Н. Швецов, А. А. Суконщиков, Д. В. Кочкин [и др.].")


def test_format_categories_2_to_18():
    # 2. Книга без индивидуального автора
    s2 = format_bibliography_entry(
        "book_no_author",
        {
            "title": "Государственный образовательный стандарт",
            "organization": "М-во образования Рос. Федерации",
            "city": "Москва",
            "year": "2000",
        },
    )
    assert s2 == "Государственный образовательный стандарт / М-во образования Рос. Федерации. – М., 2000."

    # 3. Переводное издание (с переводчиком и с 3 составителями)
    s3 = format_bibliography_entry(
        "book_translated",
        {
            "authors": "Брёкерс М.; Шрайер П.",
            "title": "Мы хорошие",
            "lang": "нем.",
            "translator": "Я. М. Элькина",
            "compilers": "Беляев Н. С.; Иванов И. И.; Петров П. П.",
            "city": "Москва",
            "publisher": "РОССПЭН",
            "year": "2017",
            "pages": "134",
        },
    )
    assert "сост. Н. С. Беляев [и др.]" in s3
    assert "пер. с нем. Я. М. Элькина" in s3
    assert "М.: РОССПЭН, 2017. – 134 с." in s3

    # 4. Два места издания
    s4 = format_bibliography_entry(
        "book_two_cities",
        {
            "title": "Странные истории",
            "subtitle": "перевод с английского И. Гуровой [и др.]",
            "city": "Москва",
            "city2": "Тверь",
            "publisher": "Мартин",
            "year": "2017",
            "pages": "381",
        },
    )
    assert "М.; Тверь: Мартин, 2017. – 381 с." in s4

    # 5. Составная часть документа (все 5 подтипов)
    s5_j = format_bibliography_entry(
        "part_document",
        {
            "subtype": "journal",
            "authors": "Гусев А. И.; Зиатдинов С. И.; Осипов Л. А.",
            "title": "Синтез оптимального измерителя",
            "container_title": "Изв. вузов. Сер. Приборостроение",
            "year": "2003",
            "volume": "46",
            "number": "12",
            "page_range": "11-16",
        },
    )
    assert "// Изв. вузов. Сер. Приборостроение. – 2003. – Т. 46. № 12. – С. 11–16." in s5_j

    s5_cw = format_bibliography_entry(
        "part_document",
        {
            "subtype": "collected_works",
            "authors": "Локк Дж.",
            "title": "Опыт о веротерпимости",
            "volumes_total": "3",
            "city": "Москва",
            "year": "2001",
            "volume": "3",
            "page_range": "66–90",
        },
    )
    assert "// Собр. соч.: в 3 т. – М., 2001. – Т. 3. – С. 66–90." in s5_cw

    s5_col = format_bibliography_entry(
        "part_document",
        {
            "subtype": "collection",
            "authors": "Трофимова Т. А.",
            "title": "Оптимизация физических свойств",
            "container_title": "Агроэкологический вестник",
            "city": "Воронеж",
            "year": "2017",
            "issue": "8, ч. 2",
            "page_range": "82–89",
        },
    )
    assert "Воронеж, 2017. Вып. 8, ч. 2. – С. 82–89." in s5_col

    s5_unt = format_bibliography_entry(
        "part_document",
        {
            "subtype": "untitled_collection",
            "authors": "Иванов А. И.",
            "title": "Название статьи",
            "container_subtitle": "Сб. науч. тр.",
            "organization": "Моск. гос. пед. ин-т",
            "year": "2005",
            "issue": "18",
            "page_range": "33–44",
        },
    )
    assert "// Сб. науч. тр. / Моск. гос. пед. ин-т. – 2005. Вып. 18. – С. 33–44." in s5_unt

    s5_np = format_bibliography_entry(
        "part_document",
        {
            "subtype": "newspaper",
            "authors": "Плаксин В. Н.",
            "title": "Он воплотил в жизнь",
            "container_title": "Коммуна",
            "year": "2017",
            "date": "25 апреля",
        },
    )
    assert "// Коммуна. – 2017. – 25 апреля." in s5_np

    # 6. Патентный документ (патент и а. с.)
    s6_pat = format_bibliography_entry(
        "patent",
        {
            "subtype": "patent",
            "number": "2638963",
            "country": "Российская Федерация",
            "classification": "МПК C08L 95/00",
            "title": "Концентрированное вяжущее",
            "authors": "Белкин С. Г.; Дьяченко А. У.",
            "year": "2007",
            "pages": "7",
        },
    )
    assert s6_pat.startswith("Патент № 2638963 Российская Федерация, МПК C08L 95/00.")
    assert "2007. – 7 с." in s6_pat

    s6_ac = format_bibliography_entry(
        "patent",
        {
            "subtype": "author_cert",
            "number": "1007970",
            "country": "СССР",
            "classification": "МКИ3В25 15/00",
            "title": "Устройство для захвата",
            "authors": "Ваулин В. С.; Кемайкин В. Г.",
            "application_no": "3360585",
            "bulletin": "Открытия. Изобретения",
            "year": "1983",
            "issue_no": "12",
            "pages": "2",
        },
    )
    assert s6_ac.startswith("А. с. 1007970 СССР, МКИ3В25 15/00.")
    assert "// Открытия. Изобретения. – 1983. № 12. – 2 с." in s6_ac

    # 7. ГОСТ
    s7 = format_bibliography_entry(
        "gost",
        {
            "designation": "ГОСТ 8.457-2015",
            "title": "ГСИ. Государственная поверочная схема",
            "city": "Москва",
            "publisher": "Стандартинформ",
            "year": "2019",
            "pages": "6",
        },
    )
    assert s7 == "ГОСТ 8.457-2015. ГСИ. Государственная поверочная схема. – М.: Стандартинформ, 2019. – 6 с."

    # 8. Автореферат
    s8 = format_bibliography_entry(
        "autoref",
        {
            "authors": "Гусев А. И.",
            "title": "Повышение помехоустойчивости",
            "degree": "канд. хим. наук",
            "specialty_or_date": "19.05.2006",
            "full_name": "Гусев Александр Игоревич",
            "city": "Санкт-Петербург",
            "year": "2006",
            "pages": "18",
        },
    )
    assert "автореф. дис. … канд. хим. наук: 19.05.2006 / Гусев Александр Игоревич. – СПб., 2006. – 18 с." in s8

    # 9. Диссертация
    s9 = format_bibliography_entry(
        "dissertation",
        {
            "authors": "Гусев А. И.",
            "title": "Повышение помехоустойчивости",
            "degree": "канд. хим. наук",
            "defended_date": "20.06.2006",
            "approved_date": "25.11.2006",
            "full_name": "Гусев Александр Игоревич",
            "city": "Санкт-Петербург",
            "year": "2006",
            "pages": "112",
        },
    )
    assert "защищена 20.06.2006: утв. 25.11.2006" in s9
    assert "СПб., 2006. – 112 с." in s9

    # 10. Отчёт о НИР
    s10 = format_bibliography_entry(
        "nir_report",
        {
            "title": "Проведение испытания камеры",
            "report_kind": "промежуточ.",
            "organization": "ВЗИПП",
            "supervisor": "В. М. Шавра",
            "reg_number": "80057138",
            "inv_number": "Б119699",
            "city": "Москва",
            "year": "2004",
            "pages": "90",
        },
    )
    assert "отчёт о НИР (промежуточ.) / ВЗИПП; рук. В. М. Шавра; № ГР 80057138. – Инв. № Б119699. – М., 2004. – 90 с." in s10

    # 11. Депонированная работа
    s11 = format_bibliography_entry(
        "deposited",
        {
            "authors": "Лабынцев Н. Т.; Шароватова Е. А.",
            "title": "Профессионально-общественная аккредитация",
            "organization": "РИНХ",
            "city": "Ростов-на-Дону",
            "year": "2017",
            "pages": "305",
            "deposited_in": "ВИНИТИ РАН",
            "deposit_date": "10.01.2017",
            "deposit_no": "1-В2017",
        },
    )
    assert "Ростов-на-Дону, 2017. – 305 с. – Деп. в ВИНИТИ РАН 10.01.2017 № 1-В2017." in s11

    # 12. Конференция
    s12 = format_bibliography_entry(
        "conference",
        {
            "authors": "Бочаров А. А.",
            "title": "Моделирование нейронных сетей",
            "conf_title": "Сб. докл. Шестой научной сессии ГУАП",
            "organization": "ГУАП",
            "city": "Санкт-Петербург",
            "year": "2003",
            "page_range": "45-49",
        },
    )
    assert "// Сб. докл. Шестой научной сессии ГУАП / ГУАП. – СПб., 2003. – С. 45–49." in s12

    # 13. Электронный ресурс (веб + диск)
    s13_web = format_bibliography_entry(
        "electronic",
        {
            "subtype": "web",
            "title": "Битрикс: Управление сайтом",
            "url": "https://www.1c-bitrix.ru/",
            "access_date": "11.05.2020",
        },
    )
    assert s13_web == (
        "Битрикс: Управление сайтом. – URL: https://www.1c-bitrix.ru/ "
        "(дата обращения: 11.05.2020). – Текст: электронный."
    )

    s13_disc = format_bibliography_entry(
        "electronic",
        {
            "subtype": "disc",
            "title": "Yandex",
            "subtitle": "интерактив. учеб.",
            "city": "Москва",
            "publisher": "МПром",
            "year": "1999",
            "media_info": "1 электрон. опт. диск",
        },
    )
    assert "1 электрон. опт. диск" in s13_disc
    assert "М.: МПром, 1999" in s13_disc

    # 14. Промышленный каталог
    s14 = format_bibliography_entry(
        "catalog",
        {
            "title": "Подъёмник ПП 122 А",
            "developer": "Моск. з-д электрич. изделий",
            "city": "Москва",
            "year": "2005",
            "pages": "5",
        },
    )
    assert "листок-каталог: разработчик и изготовитель Моск. з-д электрич. изделий. – М., 2005. – 5 с." in s14

    # 15. Программный продукт
    s15 = format_bibliography_entry(
        "software",
        {
            "title": "Программа расчёта пучка",
            "authors": "Казаков В. И.; Сердюк К. В.; Шакин О. В.",
            "reg_number": "2025693338",
            "year": "2025",
        },
    )
    assert s15 == (
        "Программа расчёта пучка / В. И. Казаков, К. В. Сердюк, О. В. Шакин // "
        "Свидетельство о регистрации программы для ЭВМ № 2025693338, 2025 г."
    )

    # 16. Законодательные материалы
    s16 = format_bibliography_entry(
        "law",
        {
            "title": "О воинской обязанности и военной службе",
            "doc_kind": "федер. закон",
            "edition": "4-е изд.",
            "city": "Москва",
            "publisher": "Ось-89",
            "year": "2001",
            "pages": "46",
        },
    )
    assert s16 == (
        "Российская Федерация. Законы. О воинской обязанности и военной службе: "
        "федер. закон. – 4-е изд. – М.: Ось-89, 2001. – 46 с."
    )

    # 17. Правила / РД
    s17 = format_bibliography_entry(
        "rules",
        {
            "title": "Правила безопасности",
            "designation": "РД 153-34.0-03.205",
            "doc_year": "2001",
            "city": "Москва",
            "publisher": "ЭНАС",
            "year": "2001",
            "pages": "158",
        },
    )
    assert "Правила безопасности: РД 153-34.0-03.205. – 2001. – М.: ЭНАС, 2001. – 158 с." == s17

    # 18. Иностранный источник
    s18 = format_bibliography_entry(
        "foreign",
        {
            "subtype": "book",
            "authors": "Subbarac E. C.; Smith J.; Brown A.; White B.; Black C.",
            "title": "Experiments in materials science",
            "city": "Нью-Йорк",
            "publisher": "Mc Graw-Hill",
            "year": "2006",
            "pages": "274",
        },
    )
    assert "[et al.]" in s18
    assert "N. Y.: Mc Graw-Hill, 2006. – 274 p." in s18

    s18_p = format_bibliography_entry(
        "foreign",
        {
            "subtype": "book",
            "authors": "Flanaut J.",
            "title": "Les elements des terres rares",
            "city": "Париж",
            "publisher": "Masson",
            "year": "2005",
            "pages": "165",
        },
    )
    assert "P.: Masson, 2005. – 165 p." in s18_p

    s18_art = format_bibliography_entry(
        "foreign",
        {
            "subtype": "article",
            "authors": "Flanaut J.",
            "title": "Rare earths study",
            "container_title": "IEEE Trans.",
            "year": "2024",
            "volume": "12",
            "number": "4",
            "page_range": "10–18",
        },
    )
    assert "// IEEE Trans. – 2024. – Vol. 12. No. 4. – P. 10–18." in s18_art


def test_validate_source_fields_warnings():
    warns = validate_source_fields(
        "electronic",
        {"subtype": "web", "title": "", "url": "not-a-url", "access_date": "2026-12-22"},
    )
    assert any("Название" in w for w in warns)
    assert any("URL" in w for w in warns)
    assert any("ДД.ММ.ГГГГ" in w for w in warns)


# --------------------------------------------------------------------------
# Парсинг ссылок, защищённые зоны и проверка согласованности
# --------------------------------------------------------------------------


def test_extract_text_citations_skips_protected_zones():
    md = (
        "## 1 Введение\n"
        "В работе [1], а также [2, 5] и [1–3], уточнение [2, с. 10] и [1, 3-5].\n"
        "Не ссылка: инлайн `arr[9]`, формула $a[8] = b$, блок $$x[7]=1$$,\n"
        "маркер [ВСТАВИТЬ СКРИНШОТ — Рисунок 1], [ссылка](https://example.com/[6]),\n"
        "референс [текст][4] и слово [TODO].\n\n"
        "```python\n"
        "x = items[11]\n"
        "```\n\n"
        "```gost-flow\n"
        "proc: A[12]\n"
        "```\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n"
        "1. Источник один\n"
        "2. Источник два\n"
        "3. Источник три\n"
    )
    occs = extract_text_citations(md)
    raws = [o.raw for o in occs]
    assert raws == ["[1]", "[2, 5]", "[1–3]", "[2, с. 10]", "[1, 3-5]"]
    assert occs[3].suffix.strip() == ", с. 10"
    assert occs[2].numbers == [1, 2, 3]


def test_check_bibliography_consistency_issues():
    md_empty = "## 1 Введение\nОбычная лабораторная работа без ссылок.\n"
    assert check_bibliography_consistency(md_empty) == []

    md_bad = (
        "## 1 Теория\n"
        "Сначала ссылка [3], затем [1] и битая [9].\n\n"
        "## Список литературы\n"
        "1. Первый\n"
        "2. Неиспользованный\n"
        "3. Третий\n"
        "5. Пропуск номера\n"
    )
    issues = check_bibliography_consistency(md_bad)
    kinds = {i.kind for i in issues}
    assert "dangling_citation" in kinds
    assert "unused_source" in kinds
    assert "citation_order" in kinds
    assert "list_numbering" in kinds

    dangling = next(i for i in issues if i.kind == "dangling_citation")
    assert dangling.source_line == 2
    assert dangling.number == 9


def test_reorder_bibliography_by_citations_and_idempotency():
    md = (
        "## 1 Обзор\n"
        "Первым упомянут [3], затем диапазон [3–5], потом [2, с. 15], "
        "а в коде `arr[3]` не трогаем.\n\n"
        "```python\n"
        "val = data[5]\n"
        "```\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n"
        "1. Неиспользованный первый\n"
        "2. Источник Б\n"
        "3. Источник А\n"
        "4. Источник В\n"
        "5. Источник Г\n"
    )
    reordered, stats = reorder_bibliography_by_citations(md)
    assert stats["reordered"] is True
    assert stats["unused_count"] == 1
    assert stats["mapping"] == {3: 1, 4: 2, 5: 3, 2: 4, 1: 5}
    assert "Первым упомянут [1]" in reordered
    assert "диапазон [1–3]" in reordered
    assert "[4, с. 15]" in reordered
    assert "`arr[3]`" in reordered
    assert "val = data[5]" in reordered

    sec = parse_bibliography_section(reordered)
    assert [e.text for e in sec.entries] == [
        "Источник А",
        "Источник В",
        "Источник Г",
        "Источник Б",
        "Неиспользованный первый",
    ]
    assert check_bibliography_consistency(reordered) == [
        # только один info про неиспользованный № 5
        pytest.approx(check_bibliography_consistency(reordered)[0])
    ]
    assert all(i.kind == "unused_source" for i in check_bibliography_consistency(reordered))

    # Идемпотентность
    reordered2, stats2 = reorder_bibliography_by_citations(reordered)
    assert reordered2 == reordered
    assert stats2["reordered"] is False


def test_reorder_breaks_discontinuous_range():
    md = (
        "## 1 Обзор\n"
        "Сначала [4], затем диапазон [3–5].\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n"
        "1. Ист 1\n"
        "2. Ист 2\n"
        "3. Ист 3\n"
        "4. Ист 4\n"
        "5. Ист 5\n"
    )
    reordered, _ = reorder_bibliography_by_citations(md)
    # 4->1, 3->2, 5->3 => [3–5] становится [1–3]
    assert "Сначала [1]" in reordered
    assert "[1–3]" in reordered

    # А если перед [3-5] был [5] и [2], старый диапазон [3-5] разрывается:
    md2 = (
        "## 1 Обзор\n"
        "Сначала [5], потом [2], потом [3–5].\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n"
        "1. Ист 1\n"
        "2. Ист 2\n"
        "3. Ист 3\n"
        "4. Ист 4\n"
        "5. Ист 5\n"
    )
    reordered2, stats2 = reorder_bibliography_by_citations(md2)
    # mapping: 5->1, 2->2, 3->3, 4->4, 1->5 => [3–5] -> [1, 3, 4]
    assert stats2["mapping"][5] == 1
    assert "[1, 3, 4]" in reordered2


def test_upsert_bibliography_section_appends_and_replaces():
    md = "## 1 Введение\nТекст.\n\n## Выводы\nИтог.\n"
    added = upsert_bibliography_section(md, ["Книга 1.", "Книга 2."])
    assert "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n1. Книга 1.\n2. Книга 2." in added

    replaced = upsert_bibliography_section(added, ["Новая книга."])
    assert "Книга 1." not in replaced
    assert replaced.count("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ") == 1
    assert "1. Новая книга." in replaced


# --------------------------------------------------------------------------
# Интеграция в validator.py и docx_builder.py
# --------------------------------------------------------------------------


def test_validator_reports_bibliography_issues_with_line():
    md = (
        "## 1 Введение\n"
        "Текст с битой ссылкой [7].\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n"
        "1. Единственный источник.\n"
    )
    parsed = parse_markdown(md)
    issues = validate_report(parsed.document, raw_markdown=md)
    bib_issues = [i for i in issues if "Библиография:" in i.message]
    assert len(bib_issues) >= 2
    assert all(i.level == IssueLevel.WARNING for i in bib_issues)
    assert any(i.source_line == 2 and "[7]" in i.message for i in bib_issues)


def test_docx_references_strict_guap_8_1_formatting():
    md = (
        "## 1 Введение\n"
        "Ссылка [1] и [2].\n\n"
        "## Выводы\n"
        "Работа выполнена.\n\n"
        "## Список литературы\n"
        "1. Осин, А. В. Мультимедиа в образовании / А. В. Осин. – М.: Издательский сервис, 2004. – 320 с.\n"
        "2. Документация Python. – URL: https://docs.python.org/3/ (дата обращения: 22.12.2026). – Текст: электронный.\n"
    )
    parsed = parse_markdown(md)
    parsed.document.options = ReportOptions(
        include_title_page=False,
        include_toc=False,
        include_references=True,
        body_font_size=14,
    )
    doc = build_report_document(parsed.document)
    ref_headings = [p for p in doc.paragraphs if p.text == "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"]
    assert len(ref_headings) == 1
    head = ref_headings[0]
    assert head.paragraph_format.page_break_before is True
    assert head.alignment == WD_ALIGN_PARAGRAPH.CENTER
    assert head.runs[0].bold is True
    assert head.runs[0].font.size == Pt(14)
    assert head._p.find(f".//{qn('w:suppressAutoHyphens')}") is not None

    ref1 = next(p for p in doc.paragraphs if p.text.startswith("1. Осин, А. В."))
    ref2 = next(p for p in doc.paragraphs if p.text.startswith("2. Документация Python."))
    for p in (ref1, ref2):
        assert not p.text.startswith(("1)", "2)"))
        assert p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY
        assert p.paragraph_format.left_indent == Cm(0)
        assert abs(p.paragraph_format.first_line_indent.cm - 1.25) < 0.01
        assert p.paragraph_format.widow_control is True
        assert p.runs[0].font.size == Pt(14)


# --------------------------------------------------------------------------
# Smoke-тесты UI (BibliographyDialog и интеграция с MainWindow)
# --------------------------------------------------------------------------


def test_bibliography_dialog_smoke_all_types_and_actions(qapp):
    initial_md = (
        "## 1 Введение\n"
        "Текст [2] и [1].\n\n"
        "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n"
        "1. Первый источник.\n"
        "2. Второй источник.\n"
    )
    applied: list[tuple[str, bool]] = []
    inserted: list[int] = []
    dlg = BibliographyDialog(
        initial_md,
        on_apply=lambda md, flag: applied.append((md, flag)),
        on_insert_citation=inserted.append,
    )
    try:
        assert len(dlg.get_entries()) == 2
        # Переключаем все 18 типов — форма и предпросмотр обновляются без ошибок
        for idx in range(dlg.type_combo.count()):
            dlg.type_combo.setCurrentIndex(idx)
            assert dlg.type_combo.itemData(idx) == SOURCE_TYPES[idx].type_id

        # Создаём книгу и добавляем
        dlg.type_combo.setCurrentIndex(0)
        dlg.set_field_value("authors", "Иванов И. И.")
        dlg.set_field_value("title", "Тестовая книга")
        dlg.set_field_value("city", "Москва")
        dlg.set_field_value("publisher", "Наука")
        dlg.set_field_value("year", "2025")
        dlg.set_field_value("pages", "100")
        assert "М.: Наука, 2025. – 100 с." in dlg.preview_edit.toPlainText()

        added = dlg.add_constructed_entry()
        assert added is not None
        assert len(dlg.get_entries()) == 3

        # Вверх/вниз и вставка ссылки
        assert dlg.move_selected_up() is True
        assert dlg.move_selected_down() is True
        assert dlg.insert_selected_citation() == 3
        assert inserted == [3]

        # Упорядочивание по ссылкам
        stats = dlg.reorder_by_citations()
        assert stats["reordered"] is True

        # Применение в отчёт
        res_md = dlg.apply_to_report()
        assert applied and applied[-1][1] is True
        assert "Тестовая книга" in res_md
    finally:
        dlg.close()


def test_mainwindow_bibliography_integration_smoke(qapp, tmp_path):
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=tmp_path / "autosave.gostrep",
    )
    try:
        assert hasattr(win, "tools_menu")
        assert win.action_bibliography in win.tools_menu.actions()
        assert hasattr(win, "bibliography_btn")

        win.include_references_check.setChecked(False)
        win.markdown_edit.setPlainText("## 1 Введение\nТекст ")
        cursor = win.markdown_edit.textCursor()
        cursor.movePosition(cursor.MoveOperation.End)
        win.markdown_edit.setTextCursor(cursor)

        win.insert_citation_into_editor(1)
        assert win.markdown_edit.toPlainText().endswith("[1]")

        dlg = win.open_bibliography_dialog()
        assert isinstance(dlg, BibliographyDialog)
        win.apply_bibliography_markdown(
            "## 1 Введение\nТекст [1]\n\n## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n1. Книга.\n",
            enable_references=True,
        )
        assert win.include_references_check.isChecked() is True
        assert win.current_document() is not None
        assert win.current_document().references == ["Книга."]
        dlg.close()
    finally:
        win.close()


def test_regression_insert_citation_autospace_ast_sync_and_docx(qapp, tmp_path):
    """Вставка [N] после слова добавляет пробел, обновляет AST и попадает в .docx."""
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        autosave_path=tmp_path / "autosave.gostrep",
    )
    try:
        base_md = (
            "## 1 Введение\n"
            "Описание работы отчёта.\n\n"
            "## СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ\n"
            "1. Осин, А. В. Мультимедиа / А. В. Осин. – М.: Издательский сервис, 2004. – 320 с.\n"
        )
        win.include_references_check.setChecked(True)
        win.markdown_edit.setPlainText(base_md)
        win.parse_current_markdown()

        # Ставим курсор прямо после слова «отчёта» (перед точкой)
        pos_after_word = base_md.index("отчёта.") + len("отчёта")
        cursor = win.markdown_edit.textCursor()
        cursor.setPosition(pos_after_word)
        win.markdown_edit.setTextCursor(cursor)

        dlg = win.open_bibliography_dialog()
        assert dlg.insert_selected_citation() == 1

        # Пробел перед [1] добавлен, нет слитного «отчёта[1].»
        updated_text = win.markdown_edit.toPlainText()
        assert "отчёта [1]." in updated_text
        assert "отчёта[1]." not in updated_text

        # Распарсенный AST синхронно обновился и попадает в .docx
        doc_ast = win.current_document()
        assert doc_ast is not None
        assert any("отчёта [1]." in b.text for b in doc_ast.blocks)

        docx_obj = build_report_document(doc_ast)
        assert any("отчёта [1]." in p.text for p in docx_obj.paragraphs)

        # Повторное нажатие «Применить в отчёт» в открытом диалоге не затирает вставленную ссылку [1]
        applied_md = dlg.apply_to_report()
        assert "отчёта [1]." in applied_md
        assert "отчёта [1]." in win.markdown_edit.toPlainText()

        # Проверка отсутствия лишнего пробела после «(» и в начале строки
        win.markdown_edit.setPlainText("## 1 Тест\nСм. (")
        c2 = win.markdown_edit.textCursor()
        c2.setPosition(len(win.markdown_edit.toPlainText()))
        win.markdown_edit.setTextCursor(c2)
        win.insert_citation_into_editor(2)
        assert "См. ([2]" in win.markdown_edit.toPlainText()

        # Проверка автопереразбора при переходе на вкладку 4
        win.markdown_edit.setPlainText("## 1 Тест\nНовый абзац [1].\n")
        win.tabs.setCurrentIndex(3)
        assert win.current_document() is not None
        assert any("Новый абзац [1]." in b.text for b in win.current_document().blocks)

        dlg.close()
    finally:
        win.close()


def test_regression_bibliography_dialog_clears_form_and_no_author_leak(qapp):
    """После добавления записи и смены типа поля очищаются, автор не утекает в electronic."""
    dlg = BibliographyDialog("")
    try:
        # 1. Заполняем книгу с автором Осин А. В. и добавляем в список
        dlg.type_combo.setCurrentIndex(0)  # book_author
        dlg.set_field_value("authors", "Осин А. В.")
        dlg.set_field_value("title", "Мультимедиа в образовании")
        dlg.set_field_value("city", "Москва")
        dlg.set_field_value("publisher", "Издательский сервис")
        dlg.set_field_value("year", "2004")
        dlg.set_field_value("pages", "320")

        added_book = dlg.add_constructed_entry()
        assert added_book is not None
        assert "Осин, А. В." in added_book

        # Форма должна быть очищена сразу после добавления
        assert dlg.get_form_data().get("authors", "") == ""
        assert dlg.get_form_data().get("title", "") == ""
        assert dlg.preview_edit.toPlainText().strip() == ""
        scroll_bar = dlg.form_scroll.verticalScrollBar()
        if scroll_bar is not None:
            assert scroll_bar.value() == 0

        # 2. Даже если ввести автора и сразу переключить тип на 13. Электронный ресурс,
        # автор не должен утечь в новый шаблон
        dlg.set_field_value("authors", "Осин А. В.")
        elec_idx = next(
            i for i in range(dlg.type_combo.count()) if dlg.type_combo.itemData(i) == "electronic"
        )
        dlg.type_combo.setCurrentIndex(elec_idx)
        assert dlg.get_form_data().get("authors", "") == ""

        dlg.set_field_value("title", "Документация Python 3")
        dlg.set_field_value("url", "https://docs.python.org/3/")
        dlg.set_field_value("access_date", "22.12.2026")
        preview = dlg.preview_edit.toPlainText()
        assert "Осин" not in preview
        assert preview.startswith("Документация Python 3.")
        added_web = dlg.add_constructed_entry()
        assert added_web is not None
        assert "Осин" not in added_web
    finally:
        dlg.close()
