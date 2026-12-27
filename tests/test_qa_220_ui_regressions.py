"""Регрессионные UI-тесты QA-2 для релиза v2.2.0."""

from __future__ import annotations

from pathlib import Path

from PIL import Image
from PySide6.QtWidgets import QApplication

from core.models import TitleData
from core.normcontrol import NormControlIssue, NormControlReport, NormControlSummary
from core.snapshots import ProjectSnapshot
from ui.composite_figure_dialog import CompositeFigureDialog
from ui.diagram_dialog import DiagramGeneratorDialog
from ui.experiment_wizard_dialog import ExperimentWizardDialog
from ui.normcontrol_dialog import NormControlDialog
from ui.snapshots_dialog import SnapshotsDialog
from ui.submission_dialog import SubmissionPackDialog
from ui.theme import apply_theme

VALID_BADGE_STATES = {"ok", "warning", "error", "neutral"}


def _ensure_app() -> QApplication:
    app = QApplication.instance()
    if app is None:
        app = QApplication([])
    return app


def _process(ticks: int = 6) -> None:
    app = _ensure_app()
    for _ in range(ticks):
        app.processEvents()


def test_diagram_dialog_init_no_caption_attribute_error(tmp_path: Path) -> None:
    """DiagramGeneratorDialog не должен вызывать _on_tab_changed до создания caption_edit."""
    _ensure_app()
    dlg = DiagramGeneratorDialog(output_dir=tmp_path)
    dlg.show()
    _process()
    assert dlg.caption_edit.text().strip() != ""
    dlg.tabs.setCurrentIndex(1)
    _process()
    assert "ER" in dlg.caption_edit.text()
    dlg.close()


def test_composite_dialog_preview_and_checkbox_fit(tmp_path: Path) -> None:
    """Чекбокс рамки не обрезан, а pixmap превью вписан в ширину preview_label."""
    app = _ensure_app()
    apply_theme(app, "dark")
    imgs = []
    for idx in range(2):
        p = tmp_path / f"img_{idx}.png"
        Image.new("RGB", (600, 400), (240, 240, 240)).save(p)
        imgs.append(p)

    dlg = CompositeFigureDialog(initial_images=imgs, output_dir=tmp_path)
    dlg.show()
    _process()

    # border_check занимает всю строку QFormLayout (а не узкую 2-ю колонку)
    assert dlg.border_check.width() >= dlg.layout_combo.width()
    pm = dlg.preview_label.pixmap()
    assert pm is not None and not pm.isNull()
    assert pm.width() <= dlg.preview_label.width()
    dlg.close()


def test_experiment_wizard_apply_button_and_intro_check_not_clipped(tmp_path: Path) -> None:
    """Кнопка округления столбца и чекбокс вводной фразы не обрезаются при 960x630."""
    app = _ensure_app()
    apply_theme(app, "dark")
    rows = [
        ["Размер N", "QuickSort, мс", "MergeSort, мс"],
        ["1000", "1.24", "1.65"],
        ["5000", "6.80", "8.40"],
    ]
    dlg = ExperimentWizardDialog(output_dir=tmp_path, initial_rows=rows)
    dlg.show()
    _process()

    assert dlg.col_round_apply_btn.width() >= 72
    assert dlg.intro_check.width() >= dlg.x_col_combo.width()
    dlg.close()


def test_normcontrol_snapshots_submission_badges_preserve_text_on_apply_theme(
    tmp_path: Path,
) -> None:
    """apply_theme('light'/'dark') не перезаписывает текст бейджей и использует валидные статусы."""
    app = _ensure_app()

    # 1. NormControlDialog
    nc = NormControlDialog()
    nc.apply_report(
        NormControlReport(
            docx_path=str(tmp_path / "sample.docx"),
            profile_id="guap_gost_14",
            profile_name="ГОСТ 14 пт",
            checked_at="2026-12-27 15:00",
            paragraph_count=10,
            table_count=1,
            issues=[
                NormControlIssue("E1", "Поля", "error", "стр. 1", "Ошибка поля", "Исправьте"),
                NormControlIssue("W1", "Шрифт", "warning", "стр. 2", "Предупреждение", "Проверьте"),
            ],
            summary=NormControlSummary(10, 8, 1, 1, 0, 80.0, "Нужны правки"),
        )
    )
    for theme in ("light", "dark"):
        apply_theme(app, theme)
        nc.apply_theme(theme)
        for lbl in (nc.badge_score, nc.badge_verdict, nc.badge_errors, nc.badge_warnings, nc.badge_infos):
            assert lbl.text() != theme
            assert lbl.property("badge") in VALID_BADGE_STATES
    nc.close()

    # 2. SnapshotsDialog
    snaps = [
        ProjectSnapshot("s1", "Старый", "2026-12-26 10:00", "old\n", "", 4, 1),
        ProjectSnapshot("s2", "Новый", "2026-12-27 10:00", "new\nline\n", "", 9, 2),
    ]
    sd = SnapshotsDialog(snapshots=snaps, current_markdown_provider=lambda: "new\nline\n")
    sd.snap_list.setCurrentRow(1)
    for theme in ("light", "dark"):
        apply_theme(app, theme)
        sd.apply_theme(theme)
        assert sd.diff_stats_badge.text() != theme
        assert sd.diff_stats_badge.property("badge") in VALID_BADGE_STATES
    sd.close()

    # 3. SubmissionPackDialog
    sub = SubmissionPackDialog(
        title_data=TitleData(student_name="Иванов И. И.", student_group="4517"),
        doc_type="lab",
        default_dir=tmp_path,
    )
    for theme in ("light", "dark"):
        apply_theme(app, theme)
        sub.apply_theme(theme)
        for lbl in (sub.badge_files, sub.badge_size, sub.badge_skipped):
            assert lbl.text() != theme
            assert lbl.property("badge") in VALID_BADGE_STATES
    sub.close()
