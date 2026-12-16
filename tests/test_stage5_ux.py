"""Тесты v1.0.1: source_line, навигация по клику и вставка скриншотов из буфера обмена."""

from __future__ import annotations

import os
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import pytest
from PIL import Image
from PySide6.QtCore import QMimeData, Qt, QUrl
from PySide6.QtGui import QColor, QImage
from PySide6.QtWidgets import QApplication

from core.models import BlockType, ReportOptions
from core.parser import parse_markdown
from core.validator import IssueLevel, validate_report
from ui import assets_panel as assets_panel_module
from ui.assets_panel import FigureSlotCard
from ui.main_window import MainWindow
from ui.theme import apply_dark_theme

NAV_MD = """\
Конечно! Вот готовый отчёт:

## Титульный лист
Кафедра: 41
Номер работы: 2

---

## 1 Введение

Первый абзац текста.

### 1.1 Исходные данные

1. Пункт списка
   продолжение пункта

Таблица 2.1 – Встроенная таблица

| A | B |
|---|---|
| 1 | 2 |

Листинг 2.1 – Встроенный код

```python
x = 1
```

$$
y = x^2 (2.1)
$$

[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]
*Что должно быть на скриншоте:* главный экран
Рисунок 1 – Главный экран

[ВСТАВИТЬ ТЕКСТ ФАЙЛА app.py]

[ВСТАВИТЬ ТАБЛИЦУ — замеры]

Неизвестная метка [ВСТАВИТЬ ЧТО-ТО].

## Выводы

Готово.
"""


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    apply_dark_theme(app)
    return app


def _line_of(text: str, needle: str) -> int:
    for idx, line in enumerate(text.splitlines(), start=1):
        if needle in line:
            return idx
    raise AssertionError(f"Строка с {needle!r} не найдена")


def _make_qimage(color: QColor, size: tuple[int, int] = (120, 80)) -> QImage:
    img = QImage(size[0], size[1], QImage.Format.Format_RGBA8888)
    img.fill(color)
    return img


# ---------------------------------------------------------------------------
# 1. Unit-тесты source_line в парсере и метаданных в валидаторе
# ---------------------------------------------------------------------------


def test_parser_assigns_accurate_source_lines_with_ai_noise() -> None:
    res = parse_markdown(NAV_MD, work_num=2)
    blocks = res.document.blocks

    sec = next(b for b in blocks if b.block_type == BlockType.SECTION)
    assert sec.source_line == _line_of(NAV_MD, "## 1 Введение")

    para = next(
        b for b in blocks if b.block_type == BlockType.PARAGRAPH and "Первый абзац" in b.text
    )
    assert para.source_line == _line_of(NAV_MD, "Первый абзац текста.")

    sub = next(b for b in blocks if b.block_type == BlockType.SUBSECTION)
    assert sub.source_line == _line_of(NAV_MD, "### 1.1 Исходные данные")

    item = next(b for b in blocks if b.block_type == BlockType.LIST_ITEM)
    assert item.source_line == _line_of(NAV_MD, "1. Пункт списка")
    assert item.source_end_line == _line_of(NAV_MD, "продолжение пункта")

    tbl = next(b for b in blocks if b.block_type == BlockType.TABLE)
    assert tbl.source_line == _line_of(NAV_MD, "| A | B |")

    lst = next(b for b in blocks if b.block_type == BlockType.LISTING)
    assert lst.source_line == _line_of(NAV_MD, "```python")

    frm = next(b for b in blocks if b.block_type == BlockType.FORMULA_BLOCK)
    assert frm.source_line == _line_of(NAV_MD, "$$")

    fig = next(b for b in blocks if b.block_type == BlockType.FIGURE)
    assert fig.source_line == _line_of(NAV_MD, "[ВСТАВИТЬ СКРИНШОТ")

    ext_l = next(b for b in blocks if b.block_type == BlockType.EXTERNAL_LISTING)
    assert ext_l.source_line == _line_of(NAV_MD, "[ВСТАВИТЬ ТЕКСТ ФАЙЛА")

    ext_t = next(b for b in blocks if b.block_type == BlockType.EXTERNAL_TABLE)
    assert ext_t.source_line == _line_of(NAV_MD, "[ВСТАВИТЬ ТАБЛИЦУ")

    concl = next(b for b in blocks if b.block_type == BlockType.PAGE_BREAK_SECTION)
    assert concl.source_line == _line_of(NAV_MD, "## Выводы")

    # AssetSlot также содержит source_line
    slots_by_id = {s.slot_id: s for s in res.document.slots}
    assert slots_by_id[fig.slot_id].source_line == fig.source_line
    assert slots_by_id[ext_l.slot_id].source_line == ext_l.source_line
    assert slots_by_id[ext_t.slot_id].source_line == ext_t.source_line


def test_parser_warnings_include_source_line() -> None:
    md = "## 1 Раздел\n\n[ВСТАВИТЬ НЕИЗВЕСТНОЕ]\n\n```python\nx = 1\n"
    res = parse_markdown(md)
    assert len(res.warning_items) == 2
    assert res.warning_items[0].source_line == 3
    assert res.warning_items[1].source_line == 5
    assert "(стр. 3)" in res.warnings[0]
    assert "(стр. 5)" in res.warnings[1]


def test_validator_populates_navigation_metadata() -> None:
    res = parse_markdown(NAV_MD, work_num=2)
    doc = res.document
    opts = ReportOptions(include_references=True)
    issues = validate_report(doc, assets={}, options=opts)

    slot_issues = [i for i in issues if i.target_tab == "assets"]
    assert {i.slot_id for i in slot_issues} == {"figure_1", "listing_1", "table_1"}
    assert all(i.source_line is not None for i in slot_issues)

    unknown_marker_issue = next(
        i for i in issues if i.level == IssueLevel.ERROR and "Нераспознанная метка" in i.message
    )
    assert unknown_marker_issue.target_tab == "text"
    assert unknown_marker_issue.source_line == _line_of(NAV_MD, "[ВСТАВИТЬ ЧТО-ТО]")

    mention_warns = [
        i for i in issues if i.level == IssueLevel.WARNING and i.target_tab == "text"
    ]
    assert len(mention_warns) >= 3
    assert all(i.source_line is not None for i in mention_warns)

    refs_warn = next(i for i in issues if "источников" in i.message)
    assert refs_warn.target_tab == "title"


# ---------------------------------------------------------------------------
# 2. UI-тесты навигации и подсветки
# ---------------------------------------------------------------------------


def test_ui_click_validation_issue_navigates_and_highlights(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        pasted_images_dir=tmp_path / "pasted",
    )
    try:
        win.markdown_edit.setPlainText(NAV_MD)
        win.include_references_check.setChecked(True)
        win.parse_current_markdown()
        win.tabs.setCurrentIndex(3)  # Вкладка 4: Проверка и сборка

        # 1) Найти предупреждение по тексту (нет упоминания таблицы/рисунка)
        text_warn_item = None
        asset_err_item = None
        title_warn_item = None
        for row in range(win.issues_list.count()):
            it = win.issues_list.item(row)
            issue = it.data(Qt.ItemDataRole.UserRole)
            if issue is None:
                continue
            if issue.target_tab == "text" and issue.level == IssueLevel.WARNING and text_warn_item is None:
                text_warn_item = it
                assert f"(стр. {issue.source_line})" in it.text()
            elif issue.target_tab == "assets" and asset_err_item is None:
                asset_err_item = it
            elif issue.target_tab == "title" and title_warn_item is None:
                title_warn_item = it

        assert text_warn_item is not None
        assert asset_err_item is not None
        assert title_warn_item is not None

        # Клик по предупреждению -> вкладка 2, курсор на строке, ExtraSelection включён
        target_issue = text_warn_item.data(Qt.ItemDataRole.UserRole)
        win.issues_list.itemClicked.emit(text_warn_item)
        assert win.tabs.currentIndex() == 1
        assert win.markdown_edit.textCursor().blockNumber() + 1 == target_issue.source_line
        assert len(win.markdown_edit.extraSelections()) == 1

        # Редактирование текста снимает подсветку
        win.markdown_edit.insertPlainText(" ")
        assert len(win.markdown_edit.extraSelections()) == 0

        # Клик по ошибке слота -> вкладка 3, активна нужная карточка
        win.tabs.setCurrentIndex(3)
        asset_issue = asset_err_item.data(Qt.ItemDataRole.UserRole)
        win.issues_list.itemClicked.emit(asset_err_item)
        assert win.tabs.currentIndex() == 2
        assert win.assets_panel.active_slot_id() == asset_issue.slot_id
        assert win.assets_panel.slot_cards()[asset_issue.slot_id].is_active() is True

        # Клик по предупреждению источников -> вкладка 1
        win.tabs.setCurrentIndex(3)
        win.issues_list.itemClicked.emit(title_warn_item)
        assert win.tabs.currentIndex() == 0
    finally:
        win.close()


def test_ui_click_structure_tree_and_parser_warning_jumps_to_line(
    qapp: QApplication, tmp_path: Path
) -> None:
    md = "## 1 Раздел\n\nАбзац 1.\n\n[ВСТАВИТЬ НЕИЗВЕСТНОЕ]\n\n## Выводы\n\nИтог.\n"
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        pasted_images_dir=tmp_path / "pasted",
    )
    try:
        win.markdown_edit.setPlainText(md)
        win.parse_current_markdown()

        # Клик по второму top-level элементу дерева ("Выводы")
        concl_item = win.structure_tree.topLevelItem(1)
        assert concl_item is not None
        win.structure_tree.itemClicked.emit(concl_item, 0)
        assert win.markdown_edit.textCursor().blockNumber() + 1 == _line_of(md, "## Выводы")
        assert len(win.markdown_edit.extraSelections()) == 1

        # Клик по предупреждению парсера
        warn_item = win.parser_warnings_list.item(0)
        assert warn_item is not None
        win.parser_warnings_list.itemClicked.emit(warn_item)
        assert win.markdown_edit.textCursor().blockNumber() + 1 == _line_of(
            md, "[ВСТАВИТЬ НЕИЗВЕСТНОЕ]"
        )
        assert len(win.markdown_edit.extraSelections()) == 1
    finally:
        win.close()


# ---------------------------------------------------------------------------
# 3. UI-тесты вставки скриншотов из буфера обмена
# ---------------------------------------------------------------------------


def test_clipboard_paste_qimage_single_and_multipart(
    qapp: QApplication, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    pasted_root = tmp_path / "pasted_images"
    monkeypatch.setattr(
        assets_panel_module,
        "get_data_path",
        lambda *parts: tmp_path.joinpath(*parts),
    )

    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
    )
    try:
        win.markdown_edit.setPlainText(NAV_MD)
        win.parse_current_markdown()
        fig_card = win.assets_panel.slot_cards()["figure_1"]
        assert isinstance(fig_card, FigureSlotCard)

        clipboard = qapp.clipboard()

        # Часть 1 — через кнопку на карточке
        clipboard.setImage(_make_qimage(QColor(220, 50, 50)))
        fig_card.paste_btn.click()
        assert len(fig_card.files()) == 1
        p1 = Path(fig_card.files()[0])
        assert p1.is_file()
        assert p1.parent == pasted_root
        assert p1.suffix == ".png"

        # Часть 2 — через paste_into_active_figure (обработчик Ctrl+V)
        clipboard.setImage(_make_qimage(QColor(50, 180, 90)))
        ok = win.assets_panel.paste_into_active_figure()
        assert ok is True
        assert len(fig_card.files()) == 2
        p2 = Path(fig_card.files()[1])
        assert p2.is_file()
        assert p2 != p1
        assert "(часть 1)" in fig_card.list_widget.item(0).text()
        assert "(часть 2)" in fig_card.list_widget.item(1).text()
    finally:
        qapp.clipboard().clear()
        win.close()


def test_clipboard_paste_file_urls_and_empty_clipboard(
    qapp: QApplication, tmp_path: Path
) -> None:
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        pasted_images_dir=tmp_path / "pasted",
    )
    try:
        win.markdown_edit.setPlainText(NAV_MD)
        win.parse_current_markdown()
        fig_card = win.assets_panel.slot_cards()["figure_1"]
        assert isinstance(fig_card, FigureSlotCard)

        clipboard = qapp.clipboard()

        # Пустой/текстовый буфер -> False + неблокирующее уведомление
        clipboard.setText("обычный текст без картинки")
        assert fig_card.paste_from_clipboard() is False
        assert len(fig_card.files()) == 0
        assert "нет изображения" in fig_card.feedback_label.text().lower()

        # Скопированный файл изображения через URLs
        img_file = tmp_path / "copied_shot.png"
        Image.new("RGB", (64, 64), (10, 90, 200)).save(img_file, format="PNG")
        mime = QMimeData()
        mime.setUrls([QUrl.fromLocalFile(str(img_file))])
        clipboard.setMimeData(mime)

        assert fig_card.paste_from_clipboard() is True
        assert fig_card.files() == [str(img_file.resolve())]
    finally:
        qapp.clipboard().clear()
        win.close()
