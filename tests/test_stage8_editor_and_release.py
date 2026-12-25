"""Тесты этапа 3/3 (v1.1.0): редактор скриншотов, w:framePr титульника, уведомления Windows и релиз."""

from __future__ import annotations

import json
import os
from pathlib import Path
import zipfile

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from docx import Document
from docx.oxml.ns import qn
import pytest
from PySide6.QtCore import QPointF, QRect, QSize
from PySide6.QtGui import QColor, QImage
from PySide6.QtWidgets import QApplication, QSystemTrayIcon

from core.docx_builder import build_report_document
from core.models import ProjectDraft, ReportOptions, TitleData
from core.office_backend import OfficeBackendStatus, PostprocessResult
from core.parser import parse_markdown
from core.project_io import APP_VERSION as PROJECT_IO_APP_VERSION
from core.project_io import save_project_bundle
from core.title_generator import build_title_document, export_title_only
from core.version import APP_NAME, APP_VERSION
from ui.assets_panel import AssetsPanel, FigureSlotCard
from ui.main_window import BuildWorkerResult, MainWindow
from ui.screenshot_editor import (
    ANNOTATION_COLOR_HEX,
    BORDER_COLOR_HEX,
    Annotation,
    ScreenshotEditorDialog,
    apply_crop,
    clamp_crop_rect,
    compute_border_px,
    compute_stroke_px,
    render_edited_image,
)
from ui.theme import apply_dark_theme


@pytest.fixture(scope="module")
def qapp() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication(["pytest-stage8"])
    apply_dark_theme(app)
    return app


def _make_solid_image(width: int, height: int, color_hex: str = "#FFFFFF") -> QImage:
    img = QImage(width, height, QImage.Format.Format_ARGB32)
    img.fill(QColor(color_hex))
    return img


# ---------------------------------------------------------------------------
# 1. Встроенный редактор скриншотов (геометрия, рамка, аннотации, undo/reset)
# ---------------------------------------------------------------------------


def test_screenshot_editor_crop_geometry_and_coord_mapping(qapp: QApplication) -> None:
    src = _make_solid_image(400, 200, "#FFFFFF")
    # Выделяем отличительный пиксель в области crop
    src.setPixelColor(120, 60, QColor("#123456"))

    # clamp_crop_rect ограничивает отрицательные и выходящие за границы координаты
    clamped = clamp_crop_rect(QRect(-20, -10, 500, 300), QSize(400, 200))
    assert clamped == QRect(0, 0, 400, 200)

    cropped = apply_crop(src, QRect(100, 50, 150, 80))
    assert cropped.width() == 150
    assert cropped.height() == 80
    assert cropped.pixelColor(20, 10) == QColor("#123456")

    dlg = ScreenshotEditorDialog(src)
    try:
        dlg.resize(900, 600)
        dlg.canvas.resize(800, 480)
        # Round-trip координат image <-> widget
        orig_pt = QPointF(123.0, 77.0)
        w_pt = dlg.canvas.image_to_widget(orig_pt)
        back_pt = dlg.canvas.widget_to_image(w_pt)
        assert abs(back_pt.x() - orig_pt.x()) < 1.0
        assert abs(back_pt.y() - orig_pt.y()) < 1.0

        assert dlg.apply_crop_rect(QRect(100, 50, 150, 80)) is True
        res = dlg.result_image()
        assert res.width() == 150
        assert res.height() == 80
        assert res.pixelColor(20, 10) == QColor("#123456")
    finally:
        dlg.close()


def test_screenshot_editor_border_05pt_pixels() -> None:
    # Минимум 1 px для маленьких картинок и масштабирование для широких
    assert compute_border_px(300) == 1
    assert compute_border_px(800) == 1
    assert compute_border_px(1600) >= 2

    img = _make_solid_image(500, 300, "#FFFFFF")
    bordered = render_edited_image(img, [], border_enabled=True)
    expected = QColor(BORDER_COLOR_HEX)
    white = QColor("#FFFFFF")

    assert bordered.pixelColor(0, 0) == expected
    assert bordered.pixelColor(499, 0) == expected
    assert bordered.pixelColor(0, 299) == expected
    assert bordered.pixelColor(499, 299) == expected
    assert bordered.pixelColor(250, 0) == expected
    assert bordered.pixelColor(250, 299) == expected
    assert bordered.pixelColor(0, 150) == expected
    assert bordered.pixelColor(499, 150) == expected
    # Внутренняя область остаётся белой
    assert bordered.pixelColor(250, 150) == white


def test_screenshot_editor_rect_and_arrow_render_and_undo_reset(qapp: QApplication) -> None:
    assert compute_stroke_px(1000, 600, "thin") < compute_stroke_px(1000, 600, "medium")
    assert compute_stroke_px(1000, 600, "medium") < compute_stroke_px(1000, 600, "thick")

    base = _make_solid_image(400, 300, "#FFFFFF")
    dlg = ScreenshotEditorDialog(base)
    try:
        assert dlg.has_changes() is False

        # 1. Красный прямоугольник
        dlg.add_rect_annotation(QPointF(50, 50), QPointF(150, 120), thickness="medium")
        assert dlg.has_changes() is True
        img_rect = dlg.result_image()
        red = QColor(ANNOTATION_COLOR_HEX)
        # На верхней стороне прямоугольника пиксель стал красным, центр остался белым
        assert img_rect.pixelColor(100, 50) == red
        assert img_rect.pixelColor(100, 85) == QColor("#FFFFFF")

        # 2. Красная стрелка
        dlg.add_arrow_annotation(QPointF(200, 150), QPointF(320, 150), thickness="thick")
        img_arrow = dlg.result_image()
        # Вдоль стержня стрелки и около острия появились красные пиксели
        assert img_arrow.pixelColor(250, 150) == red
        assert img_arrow.pixelColor(315, 150) == red

        # 3. Рамка 0.5 pt
        dlg.set_border_enabled(True)
        img_bordered = dlg.result_image()
        assert img_bordered.pixelColor(0, 0) == QColor(BORDER_COLOR_HEX)

        # 4. Undo откатывает рамку -> стрелку -> прямоугольник
        assert dlg.undo() is True
        assert dlg.border_check.isChecked() is False
        assert dlg.result_image().pixelColor(0, 0) == QColor("#FFFFFF")
        assert dlg.result_image().pixelColor(250, 150) == red

        assert dlg.undo() is True
        assert dlg.result_image().pixelColor(250, 150) == QColor("#FFFFFF")
        assert dlg.result_image().pixelColor(100, 50) == red

        # 5. Обрезка + Reset всё возвращает к исходному размеру и чистому белому фону
        assert dlg.apply_crop_rect(QRect(40, 40, 200, 150)) is True
        assert dlg.result_image().size() == QSize(200, 150)

        dlg.reset_all()
        restored = dlg.result_image()
        assert restored.size() == QSize(400, 300)
        assert restored.pixelColor(100, 50) == QColor("#FFFFFF")
        assert dlg.has_changes() is False
    finally:
        dlg.close()


def test_assets_panel_editor_preserves_original_and_packs_into_zip(
    qapp: QApplication,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    user_dir = tmp_path / "user_files"
    user_dir.mkdir()
    orig_file_1 = user_dir / "original_1.png"
    orig_file_2 = user_dir / "original_2.png"
    _make_solid_image(200, 120, "#FFFFFF").save(str(orig_file_1), "PNG")
    _make_solid_image(200, 120, "#EEEEEE").save(str(orig_file_2), "PNG")
    orig_bytes_1 = orig_file_1.read_bytes()
    orig_bytes_2 = orig_file_2.read_bytes()

    pasted_dir = tmp_path / "pasted_images"
    panel = AssetsPanel(imported_dir=tmp_path / "tables", pasted_images_dir=pasted_dir)
    try:
        parsed = parse_markdown(
            "## 1 Цель\n\n[ВСТАВИТЬ СКРИНШОТ: Результат работы]\n",
            work_num="1",
        )
        panel.set_document(parsed.document, {"figure_1": [str(orig_file_1), str(orig_file_2)]})
        card = panel._cards["figure_1"]
        assert isinstance(card, FigureSlotCard)

        # Кнопка «Редактировать» есть на карточке и на каждой части многосоставного рисунка
        assert card.edit_btn.isEnabled() is True
        assert len(card._item_edit_buttons) == 2
        assert all(btn.isEnabled() for btn in card._item_edit_buttons)

        # Редактируем часть 2 (накладываем рамку и прямоугольник)
        edited_img = render_edited_image(
            _make_solid_image(200, 120, "#EEEEEE"),
            [Annotation(kind="rect", p1=QPointF(20, 20), p2=QPointF(100, 80))],
            border_enabled=True,
        )
        monkeypatch.setattr(card, "_run_image_editor", lambda _img: edited_img)

        assert card.edit_image_at(1) is True

        # Исходные файлы пользователя на диске НЕ изменены
        assert orig_file_1.read_bytes() == orig_bytes_1
        assert orig_file_2.read_bytes() == orig_bytes_2

        # В слоте часть 2 теперь указывает на новый PNG в pasted_images
        files = card.files()
        assert len(files) == 2
        assert Path(files[0]) == orig_file_1
        new_part_2 = Path(files[1])
        assert new_part_2.is_file()
        assert new_part_2.parent.resolve() == pasted_dir.resolve()
        assert new_part_2 != orig_file_2

        # Новый PNG корректно упаковывается в ZIP .gostrep
        draft = ProjectDraft(
            title=TitleData(work_number="1", work_title="Тест"),
            markdown="## 1 Цель\n\n[ВСТАВИТЬ СКРИНШОТ: Результат работы]\n",
            assets=panel.get_assets(),
        )
        archive_path = tmp_path / "edited_project.gostrep"
        save_res = save_project_bundle(draft, archive_path)
        assert save_res.packed_files == 2
        assert not save_res.warnings

        with zipfile.ZipFile(archive_path, "r") as zf:
            names = zf.namelist()
            manifest = json.loads(zf.read("manifest.json").decode("utf-8"))
            assert manifest["app_version"] == APP_VERSION
            assert any(new_part_2.name in n for n in names)

        # Проверяем чекбокс «Открывать редактор после Ctrl+V»
        panel.open_editor_on_paste_check.setChecked(True)
        clip = QApplication.clipboard()
        clip.setImage(_make_solid_image(120, 80, "#DDEEFF"))

        # Если пользователь отменил редактор (Esc -> None), файл не добавляется
        monkeypatch.setattr(card, "_run_image_editor", lambda _img: None)
        assert card.paste_from_clipboard() is False
        assert len(card.files()) == 2

        # Если пользователь подтвердил (Enter -> QImage), добавляется новая часть
        monkeypatch.setattr(card, "_run_image_editor", lambda img: render_edited_image(img, [], border_enabled=True))
        assert card.paste_from_clipboard() is True
        assert len(card.files()) == 3
    finally:
        panel.close()


# ---------------------------------------------------------------------------
# 2. Закрепление «Санкт-Петербург <год>» внизу первой страницы через w:framePr
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("header_mode", ["short", "official"])
def test_title_city_year_pinned_to_bottom_margin_in_body(
    tmp_path: Path,
    header_mode: str,
) -> None:
    title = TitleData(
        department="41",
        work_type="ЛАБОРАТОРНОЙ",
        work_number="1",
        work_title="Краткая тема",
        course_label="по дисциплине:",
        course_name="Информатика",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )

    # 1. Отдельный титульник
    standalone_path = tmp_path / f"title_{header_mode}.docx"
    export_title_only(title, standalone_path, header_mode=header_mode)
    doc = Document(str(standalone_path))

    city_paras = [p for p in doc.paragraphs if "Санкт-Петербург 2026" in p.text]
    assert len(city_paras) == 1
    city_p = city_paras[0]

    frame_pr = city_p._p.find("./" + qn("w:pPr") + "/" + qn("w:framePr"))
    assert frame_pr is not None
    assert frame_pr.get(qn("w:vAnchor")) == "margin"
    assert frame_pr.get(qn("w:yAlign")) == "bottom"
    assert frame_pr.get(qn("w:hAnchor")) == "margin"
    assert frame_pr.get(qn("w:xAlign")) == "center"
    assert frame_pr.get(qn("w:wrap")) == "none"

    # Город и год НЕ перенесены в колонтитулы
    for section in doc.sections:
        for footer in (section.first_page_footer, section.footer):
            footer_text = "\n".join(p.text for p in footer.paragraphs)
            assert "Санкт-Петербург" not in footer_text

    # 2. В составе полного отчёта (чистый разрыв вне w:framePr)
    parsed = parse_markdown("## 1 Цель\n\nТекст отчёта.\n", work_num="1")
    parsed.document.title = title
    parsed.document.options = ReportOptions(title_header_mode=header_mode)
    full_doc = build_report_document(parsed.document)
    full_city = next(p for p in full_doc.paragraphs if "Санкт-Петербург 2026" in p.text)
    full_frame = full_city._p.find("./" + qn("w:pPr") + "/" + qn("w:framePr"))
    assert full_frame is not None
    assert full_frame.get(qn("w:yAlign")) == "bottom"
    # Внутри фрейма w:framePr НЕ должно быть разрыва страницы (Word его игнорирует)
    assert not any(
        br.get(qn("w:type")) == "page"
        for br in full_city._p.findall(".//" + qn("w:br"))
    )
    first_section = next(p for p in full_doc.paragraphs if p.text == "1\tЦель")
    assert first_section.paragraph_format.page_break_before is True


# ---------------------------------------------------------------------------
# 3. Системное уведомление Windows после долгой сборки (QSystemTrayIcon)
# ---------------------------------------------------------------------------


class _FakeTrayIcon:
    available = True
    instances: list[_FakeTrayIcon] = []

    def __init__(self, icon, parent=None) -> None:
        self.icon = icon
        self.parent = parent
        self.visible = False
        self.tooltip = ""
        self.messages: list[tuple[str, str, object, int]] = []
        self.deleted = False
        _FakeTrayIcon.instances.append(self)

    @staticmethod
    def isSystemTrayAvailable() -> bool:
        return _FakeTrayIcon.available

    def setToolTip(self, tip: str) -> None:
        self.tooltip = tip

    def isVisible(self) -> bool:
        return self.visible

    def show(self) -> None:
        self.visible = True

    def hide(self) -> None:
        self.visible = False

    def deleteLater(self) -> None:
        self.deleted = True

    def showMessage(self, title: str, message: str, icon=None, msecs: int = 0) -> None:
        self.messages.append((title, message, icon, msecs))


def test_windows_tray_notification_logic_and_lifecycle(
    qapp: QApplication,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _FakeTrayIcon.available = True
    _FakeTrayIcon.instances.clear()
    alerts: list[object] = []

    import ui.main_window as mw_mod

    monkeypatch.setattr(mw_mod, "QSystemTrayIcon", _FakeTrayIcon)
    _FakeTrayIcon.MessageIcon = QSystemTrayIcon.MessageIcon
    monkeypatch.setattr(QApplication, "alert", staticmethod(lambda w, msecs=0: alerts.append(w)))

    status = OfficeBackendStatus(word_available=True, libreoffice_path=None)
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "tables",
        pasted_images_dir=tmp_path / "pasted",
        office_status=status,
    )
    try:
        # Проверяем единую версию в заголовке окна
        assert APP_VERSION == "2.1.0"
        assert PROJECT_IO_APP_VERSION == APP_VERSION
        assert f"v{APP_VERSION}" in win.windowTitle()

        out_docx = tmp_path / "Отчет_ЛР1_4517.docx"
        out_docx.write_bytes(b"fake")

        # Сценарий 1: внешний движок включён + окно неактивно -> показываем уведомление и alert
        monkeypatch.setattr(win, "isMinimized", lambda: False)
        monkeypatch.setattr(win, "isActiveWindow", lambda: False)
        win._on_build_finished(
            BuildWorkerResult(
                docx_path=out_docx,
                postprocess=PostprocessResult(docx_path=out_docx, backend_used="word", toc_updated=True),
                used_external_engine=True,
            )
        )
        assert len(alerts) == 1
        assert len(_FakeTrayIcon.instances) == 1
        tray = _FakeTrayIcon.instances[0]
        assert tray.visible is True
        assert len(tray.messages) == 1
        title, text, icon, _ms = tray.messages[0]
        assert title == APP_NAME
        assert out_docx.name in text
        assert icon == QSystemTrayIcon.MessageIcon.Information

        # Сценарий 2: внешний движок с fallback/предупреждением + окно свёрнуто -> Warning
        monkeypatch.setattr(win, "isMinimized", lambda: True)
        monkeypatch.setattr(win, "isActiveWindow", lambda: True)
        win._on_build_finished(
            BuildWorkerResult(
                docx_path=out_docx,
                postprocess=PostprocessResult(
                    docx_path=out_docx,
                    backend_used="none",
                    warnings=["MS Word COM недоступен, применён fallback"],
                ),
                used_external_engine=True,
            )
        )
        assert len(tray.messages) == 2
        assert tray.messages[1][2] == QSystemTrayIcon.MessageIcon.Warning
        assert "fallback" in tray.messages[1][1]

        # Сценарий 3: окно в фокусе -> уведомление НЕ показывается
        monkeypatch.setattr(win, "isMinimized", lambda: False)
        monkeypatch.setattr(win, "isActiveWindow", lambda: True)
        win._on_build_finished(
            BuildWorkerResult(
                docx_path=out_docx,
                used_external_engine=True,
            )
        )
        assert len(tray.messages) == 2
        assert len(alerts) == 2

        # Сценарий 4: мгновенная сборка python-docx (used_external_engine=False) -> НЕ показывается
        monkeypatch.setattr(win, "isMinimized", lambda: True)
        monkeypatch.setattr(win, "isActiveWindow", lambda: False)
        win._on_build_finished(
            BuildWorkerResult(
                docx_path=out_docx,
                used_external_engine=False,
            )
        )
        assert len(tray.messages) == 2
        assert len(alerts) == 2

        # Сценарий 5: недоступный системный трей -> безопасно возвращает False без исключений
        _FakeTrayIcon.available = False
        assert (
            win._notify_long_build_finished(
                used_external_engine=True,
                message="test",
            )
            is False
        )
    finally:
        win.close()

    # После closeEvent иконка трея скрыта и очищена
    assert tray.visible is False
    assert tray.deleted is True
    assert win._tray_icon is None


# ---------------------------------------------------------------------------
# 4. Регрессия: разрыв титульника с СОДЕРЖАНИЕ, отсутствие outlineLvl и вкладка 4
# ---------------------------------------------------------------------------


def test_toc_page_break_outside_frame_and_no_blank_before_section1() -> None:
    """Баг 1: чистый разрыв между титульником (с w:framePr) и СОДЕРЖАНИЕ, без пустого ¶ перед разделом 1."""
    title = TitleData(
        department="41",
        work_type="ЛАБОРАТОРНОЙ",
        work_number="3",
        work_title="Исследование структур данных",
        course_label="по дисциплине:",
        course_name="Информатика",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )
    parsed = parse_markdown("## 1 Постановка задачи\n\nТекст раздела.\n", work_num="3")
    parsed.document.title = title
    parsed.document.options = ReportOptions(include_toc=True, include_title_page=True)

    doc = build_report_document(parsed.document)
    paras = doc.paragraphs

    city_idx = next(i for i, p in enumerate(paras) if "Санкт-Петербург 2026" in p.text)
    toc_idx = next(i for i, p in enumerate(paras) if p.text == "СОДЕРЖАНИЕ")
    sec1_idx = next(i for i, p in enumerate(paras) if p.text == "1\tПостановка задачи")

    city_p = paras[city_idx]
    toc_p = paras[toc_idx]
    sec1_p = paras[sec1_idx]

    # «Санкт-Петербург 2026» прижат к нижнему полю через w:framePr и НЕ содержит w:br[@w:type="page"]
    frame_pr = city_p._p.find("./" + qn("w:pPr") + "/" + qn("w:framePr"))
    assert frame_pr is not None
    assert frame_pr.get(qn("w:yAlign")) == "bottom"
    assert not any(
        br.get(qn("w:type")) == "page"
        for br in city_p._p.findall(".//" + qn("w:br"))
    )

    # «СОДЕРЖАНИЕ» начинается строго с 2-й страницы (разрыв вне w:framePr)
    assert toc_p._p.find("./" + qn("w:pPr") + "/" + qn("w:framePr")) is None
    assert toc_p.paragraph_format.page_break_before is True

    # Между полем TOC (toc_idx + 1) и разделом 1 нет лишнего пустого абзаца ¶
    assert sec1_idx == toc_idx + 2
    assert sec1_p.paragraph_format.page_break_before is True
    assert not any(
        br.get(qn("w:type")) == "page"
        for br in paras[toc_idx + 1]._p.findall(".//" + qn("w:br"))
    )


def test_title_page_has_no_outline_lvl_or_heading_styles(tmp_path: Path) -> None:
    """Баг 2: ни один абзац титульника (в теле и в таблицах) не имеет w:outlineLvl или стиля Heading/Заголовок."""
    from docx.oxml import OxmlElement

    from core.title_generator import DEFAULT_TEMPLATE_PATH

    title = TitleData(
        department="41",
        work_type="ЛАБОРАТОРНОЙ",
        work_number="2",
        work_title="Название работы не должно попадать в оглавление",
        course_label="по дисциплине:",
        course_name="Алгоритмы и структуры данных",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )

    def _assert_no_toc_entries_in_title(title_doc: Document) -> None:
        all_title_paragraphs = list(title_doc.paragraphs)
        for tbl in title_doc.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    all_title_paragraphs.extend(cell.paragraphs)

        for p in all_title_paragraphs:
            style_name = (p.style.name or "").strip().lower() if p.style else ""
            assert not style_name.startswith("heading"), f"Heading style on title: {p.text!r} ({style_name})"
            assert not style_name.startswith("заголовок"), f"Заголовок style on title: {p.text!r} ({style_name})"
            ppr = p._p.find(qn("w:pPr"))
            if ppr is not None:
                assert ppr.find(qn("w:outlineLvl")) is None, f"w:outlineLvl left on title: {p.text!r}"

    # 1. Штатный шаблон (short и official)
    for mode in ("short", "official"):
        doc = build_title_document(title, include_page_break=False, header_mode=mode)
        _assert_no_toc_entries_in_title(doc)

    # 2. Шаблон с искусственно проставленным стилем Heading 1 и w:outlineLvl=0 в ячейке названия работы
    dirty_tpl = tmp_path / "dirty_heading_title.docx"
    raw = Document(str(DEFAULT_TEMPLATE_PATH))
    work_p = raw.tables[1].rows[1].cells[0].paragraphs[0]
    work_p.style = raw.styles["Heading 1"]
    ppr = work_p._p.get_or_add_pPr()
    ol = OxmlElement("w:outlineLvl")
    ol.set(qn("w:val"), "0")
    ppr.append(ol)
    raw.save(str(dirty_tpl))

    cleaned = build_title_document(title, template_path=dirty_tpl, include_page_break=False)
    _assert_no_toc_entries_in_title(cleaned)
    assert cleaned.tables[1].rows[1].cells[0].paragraphs[0].text == title.work_title


def test_export_tab_controls_not_squished_in_default_window(
    qapp: QApplication,
    tmp_path: Path,
) -> None:
    """Баг 3: на вкладке 4 в неразвёрнутом окне баннер движка и QComboBox не сплющиваются ниже sizeHint."""
    from PySide6.QtWidgets import QScrollArea

    from ui.theme import apply_dark_theme

    apply_dark_theme(qapp)

    status = OfficeBackendStatus(
        word_available=True,
        mode="word",
        summary="MS Word найден: автообновление оглавления, точные таблицы и PDF доступны",
    )
    win = MainWindow(
        presets_path=tmp_path / "presets.json",
        imported_tables_dir=tmp_path / "imported_tables",
        pasted_images_dir=tmp_path / "pasted_images",
        office_status=status,
    )
    try:
        # Вкладка 4 обёрнута в QScrollArea с widgetResizable=True
        export_tab = win.tabs.widget(3)
        assert isinstance(export_tab, QScrollArea)
        assert export_tab.widgetResizable() is True

        # Стартовый неразвёрнутый размер окна (1180x780)
        win.tabs.setCurrentIndex(3)
        win.show()
        qapp.processEvents()

        def _expected_height(w) -> int:
            if w.hasHeightForWidth() and w.width() > 0:
                return w.heightForWidth(w.width())
            return w.sizeHint().height()

        assert win.office_backend_badge.height() >= _expected_height(win.office_backend_badge)
        assert win.office_backend_badge.height() >= 30
        assert win.export_table_align_combo.height() >= win.export_table_align_combo.sizeHint().height()
        assert win.export_postprocess_box.height() >= win.export_postprocess_box.sizeHint().height()

        # Даже при появлении многострочного баннера результата и минимальной высоте окна контролы не сжимаются
        win.build_result_label.setText(
            "Отчёт успешно сформирован: C:/Reports/Отчет_ЛР3_4517.docx\n"
            "Постобработка: оглавление и поля обновлены в MS Word; PDF сформирован через MS Word."
        )
        win.build_result_label.setVisible(True)
        win.resize(940, 620)
        qapp.processEvents()

        assert win.office_backend_badge.height() >= _expected_height(win.office_backend_badge)
        assert win.office_backend_badge.height() >= 30
        assert win.export_table_align_combo.height() >= win.export_table_align_combo.sizeHint().height()
        assert win.export_postprocess_box.height() >= win.export_postprocess_box.sizeHint().height()
    finally:
        win.close()
