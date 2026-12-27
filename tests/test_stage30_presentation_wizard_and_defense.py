"""Автотесты этапа 3.0-2: автосборка презентации, мастер UI, N1 (подготовка к защите), N11/ВКР."""

from __future__ import annotations

import ast
import json
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
import zipfile

from PIL import Image
from pptx import Presentation
import pytest

from core.ai_client import AIConfig, AIGenerationResult
from core.cli_runner import EXIT_OK, main as cli_main
from core.defense_prep import (
    apply_speech_to_speaker_notes,
    build_defense_prep_prompt,
    build_offline_defense_draft,
    format_defense_prep_markdown,
    generate_defense_prep_via_ai,
    parse_defense_prep_response,
)
from core.doc_types import DocExtraMeta
from core.docx_builder import export_vkr_bundle
from core.models import ProjectDraft, ReportDocument, ReportOptions, TitleData
from core.parser import parse_markdown
from core.pptx_builder import (
    PresentationSpec,
    SLIDE_KINDS,
    build_presentation,
)
from core.pptx_extractor import (
    MAX_TARGET_SLIDES,
    MIN_TARGET_SLIDES,
    extract_presentation_from_markdown,
    extract_presentation_from_project,
    infer_institute_code,
    suggest_presentation_filename,
)
from core.project_io import load_project_bundle, save_project_bundle
from core.submission_packer import (
    SubmissionOptions,
    collect_submission_plan,
    pack_submission_zip,
)

REPO_ROOT = Path(__file__).resolve().parent.parent


def _make_png(path: Path, size: tuple[int, int] = (320, 200), color: tuple[int, int, int] = (0, 90, 170)) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    img = Image.new("RGB", size, color)
    img.save(path, format="PNG")
    return path


def _rich_markdown() -> str:
    rows = "\n".join(f"| Алгоритм {i} | {i * 10} мс | {100 - i}% | {i * 2} МБ | Ок | Примечание {i} |" for i in range(1, 10))
    return f"""## ВВЕДЕНИЕ

Актуальность темы обусловлена ростом объёмов обрабатываемых данных и необходимостью автоматизации отчётности в ГУАП.
Целью работы является разработка офлайн-модуля генерации презентаций и подготовки к защите.

Для достижения цели поставлены следующие задачи:
- Проанализировать требования брендбука ГУАП и макеты слайдов.
- Реализовать движок автосборки презентации из отчёта.
- Реализовать модуль подготовки защитной речи и вопросов комиссии.
- Проверить корректность сборки автотестами.

## 1 Аналитический обзор

### 1.1 Существующие решения

Рассмотрены шаблоны MS PowerPoint, онлайн-сервисы и генераторы на Python. Онлайн-решения требуют постоянного подключения и не учитывают брендбук ГУАП.

### 1.2 Требования к системе

Система должна работать автономно без интернета и MS Office. Все данные хранятся локально, без утечки ключей API.

## 2 Проектирование и реализация

### 2.1 Архитектура модулей

Архитектура разделена на независимое ядро core/ без PySide6 и тонкий слой интерфейса ui/.

[ВСТАВИТЬ СКРИНШОТ — Рисунок 1]
*Что должно быть на скриншоте:* блок-схема алгоритма работы
Рисунок 1 – Блок-схема алгоритма формирования презентации

### 2.2 Экспериментальная оценка

В таблице 1 представлены сводные показатели тестирования на 9 наборах данных.

Таблица 1 – Сравнение производительности алгоритмов
| Метод | Время | Точность | Память | Статус | Комментарий |
|---|---|---|---|---|---|
{rows}

[ВСТАВИТЬ СКРИНШОТ — Рисунок 2]
*Что должно быть на скриншоте:* график ускорения
Рисунок 2 – График зависимости времени от объёма данных

## ЗАКЛЮЧЕНИЕ

Разработана автономная подсистема генерации презентаций ГУАП.
Подтверждена корректность вёрстки и перенос речи в заметки докладчика.
Все поставленные задачи выполнены в полном объёме.
"""


# ---------------------------------------------------------------------------
# 1. AST-изоляция core/ от PySide6
# ---------------------------------------------------------------------------

@pytest.mark.parametrize(
    "rel_path",
    [
        "core/pptx_extractor.py",
        "core/defense_prep.py",
        "core/submission_packer.py",
        "core/docx_builder.py",
        "core/cli_runner.py",
    ],
)
def test_core_modules_have_no_pyside6_imports(rel_path: str) -> None:
    src = (REPO_ROOT / rel_path).read_text(encoding="utf-8")
    tree = ast.parse(src, filename=rel_path)
    forbidden: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                if alias.name.startswith("PySide6"):
                    forbidden.append(alias.name)
        elif isinstance(node, ast.ImportFrom):
            mod = node.module or ""
            if mod.startswith("PySide6"):
                forbidden.append(mod)
    assert not forbidden, f"Найдены запрещённые импорты PySide6 в {rel_path}: {forbidden}"


# ---------------------------------------------------------------------------
# 2. Автосборка презентации (core/pptx_extractor.py)
# ---------------------------------------------------------------------------

def test_extract_presentation_rich_report_and_build_pptx(tmp_path: Path) -> None:
    img_diag = _make_png(tmp_path / "alg_flowchart.png", (420, 260), (20, 80, 140))
    img_chart = _make_png(tmp_path / "speed_chart.png", (420, 260), (0, 140, 200))

    td = TitleData(
        department="41",
        teacher_position="Доцент",
        teacher_name="П. П. Петров",
        work_type="ВКР",
        work_number="1",
        work_title="Система автоматической генерации отчётов и презентаций ГУАП",
        course_name="Программная инженерия",
        student_group="4517",
        student_name="Е. В. Авдошин",
        year="2026",
    )
    extra = DocExtraMeta(
        department_name="Кафедра информационных технологий и программирования",
    )
    md = _rich_markdown()
    parsed = parse_markdown(md)
    fig_slots = [s.slot_id for s in parsed.document.slots if s.kind == "figure"]
    assert len(fig_slots) >= 2
    assets = {
        fig_slots[0]: [str(img_diag)],
        fig_slots[1]: [str(img_chart)],
    }

    spec = extract_presentation_from_markdown(
        md,
        title_data=td,
        extra_meta=extra,
        doc_type="vkr",
        assets=assets,
        base_dir=tmp_path,
        target_slides=12,
    )

    assert MIN_TARGET_SLIDES <= len(spec.slides) <= MAX_TARGET_SLIDES
    assert spec.config.institute_code == "i04"
    assert spec.slides[0].kind == "title"
    assert spec.slides[1].kind == "goal_tasks"
    assert "офлайн-модуля" in spec.slides[1].goal_text.lower()
    assert len(spec.slides[1].tasks) >= 3
    assert spec.slides[-1].kind == "closing"
    assert any("4517" in c for c in spec.slides[-1].contacts)

    # Проверяем таблицу с усечением строк и столбцов
    table_slides = [s for s in spec.slides if s.kind == "table"]
    assert table_slides
    ts = table_slides[0]
    assert len(ts.table_headers) <= 5
    assert len(ts.table_rows) <= 6
    assert "показаны первые" in ts.table_caption.lower()

    # Проверяем маппинг блок-схемы на diagram с прямыми углами
    diag_slides = [s for s in spec.slides if s.kind == "diagram"]
    assert diag_slides, "Блок-схема должна маппиться на kind='diagram'"
    assert diag_slides[0].round_top_left is False
    fig_slides = [s for s in spec.slides if s.kind == "figure"]
    assert fig_slides

    # Реальная сборка валидного .pptx
    out_pptx = tmp_path / "extracted.pptx"
    saved = build_presentation(spec, out_pptx, base_dir=tmp_path)
    assert saved.is_file() and saved.stat().st_size > 10_000
    prs = Presentation(str(saved))
    assert len(prs.slides) == len(spec.slides)


def test_extract_prefers_vkr_meta_and_caps_huge_report() -> None:
    sections = []
    for i in range(1, 22):
        sections.append(
            f"## {i} Раздел номер {i}\n\n"
            f"Подробное описание этапа {i} с важными результатами и измерениями параметров работы системы.\n"
            f"В ходе анализа этапа {i} подтверждено соблюдение требований стандартов.\n"
        )
    huge_md = "\n".join(sections) + "\n## ЗАКЛЮЧЕНИЕ\n\nВсе 21 раздел успешно выполнены."
    td = TitleData(department="11", work_title="Огромная ВКР", student_name="Иванов И. И.", student_group="1234")
    extra = DocExtraMeta(
        vkr_goal="Создать надёжную систему обработки телеметрии.",
        vkr_tasks="1. Исследовать предметную область.\n2. Разработать прототип.\n3. Провести испытания.",
    )
    spec = extract_presentation_from_markdown(huge_md, title_data=td, extra_meta=extra, target_slides=12)
    assert spec.config.institute_code == "i01"
    assert len(spec.slides) <= MAX_TARGET_SLIDES
    assert spec.slides[1].kind == "goal_tasks"
    assert "телеметрии" in spec.slides[1].goal_text.lower()
    assert len(spec.slides[1].tasks) == 3
    assert infer_institute_code(TitleData(department="82")) == "i08"


# ---------------------------------------------------------------------------
# 3. Round-trip .gostrep с presentation_spec и обратная совместимость
# ---------------------------------------------------------------------------

def test_gostrep_presentation_spec_roundtrip_and_legacy_compat(tmp_path: Path) -> None:
    td = TitleData(department="41", work_title="Проект с презентацией", student_name="Авдошин Е. В.", student_group="4517")
    md = _rich_markdown()
    draft = ProjectDraft(
        title=td,
        options=ReportOptions(),
        markdown=md,
    )
    spec = extract_presentation_from_project(draft)
    spec.slides[0].speaker_notes = "Приветственная реплика"
    draft.presentation_spec = spec.to_dict()

    bundle_path = tmp_path / "with_pptx.gostrep"
    save_project_bundle(draft, bundle_path)
    loaded = load_project_bundle(bundle_path)
    try:
        assert loaded.draft.presentation_spec is not None
        restored = PresentationSpec.from_dict(loaded.draft.presentation_spec)
        assert len(restored.slides) == len(spec.slides)
        assert restored.slides[0].speaker_notes == "Приветственная реплика"
    finally:
        if loaded.temp_dir:
            import shutil
            shutil.rmtree(loaded.temp_dir, ignore_errors=True)

    # Старый JSON v1 без поля presentation_spec
    legacy_path = tmp_path / "legacy_v1.gostrep"
    legacy_payload = {
        "version": 1,
        "title": td.to_dict(),
        "options": ReportOptions().to_dict(),
        "markdown": "## 1 Цель\n\nТекст.",
        "assets": {},
    }
    legacy_path.write_text(json.dumps(legacy_payload, ensure_ascii=False), encoding="utf-8")
    old_loaded = load_project_bundle(legacy_path)
    assert old_loaded.draft.presentation_spec is None
    assert old_loaded.draft.title.work_title == "Проект с презентацией"


# ---------------------------------------------------------------------------
# 4. CLI build-pptx на .gostrep и .md
# ---------------------------------------------------------------------------

def test_cli_build_pptx_from_gostrep_and_markdown(tmp_path: Path) -> None:
    md_path = tmp_path / "report.md"
    md_path.write_text(_rich_markdown(), encoding="utf-8")

    out_from_md = tmp_path / "from_md.pptx"
    rc_md = cli_main(["build-pptx", str(md_path), "-o", str(out_from_md), "--slides", "10", "--institute", "i04"])
    assert rc_md == EXIT_OK
    assert out_from_md.is_file()
    prs_md = Presentation(str(out_from_md))
    assert 5 <= len(prs_md.slides) <= MAX_TARGET_SLIDES

    gostrep_path = tmp_path / "proj.gostrep"
    draft = ProjectDraft(
        title=TitleData(department="42", work_title="CLI Презентация", student_name="Петров П. П.", student_group="4231"),
        options=ReportOptions(),
        markdown=_rich_markdown(),
    )
    save_project_bundle(draft, gostrep_path)

    out_from_proj = tmp_path / "from_proj.pptx"
    rc_proj = cli_main(["build-pptx", str(gostrep_path), "-o", str(out_from_proj)])
    assert rc_proj == EXIT_OK
    assert out_from_proj.is_file()
    prs_proj = Presentation(str(out_from_proj))
    assert 5 <= len(prs_proj.slides) <= MAX_TARGET_SLIDES


# ---------------------------------------------------------------------------
# 5. Подготовка к защите (core/defense_prep.py, N1)
# ---------------------------------------------------------------------------

def _sample_ai_defense_response() -> str:
    qa_lines = "\n".join(
        f"{i}. Вопрос: Как проверялся модуль №{i}?\n   Ответ: Модуль №{i} проверен на {i * 5} контрольных тестах без ошибок."
        for i in range(1, 13)
    )
    return f"""#### БЛОК 1. ЗАЩИТНАЯ РЕЧЬ С ПРИВЯЗКОЙ К СЛАЙДАМ
[Слайд 1] (0:00–0:25)
Здравствуйте, уважаемая комиссия! Представляю работу по автоматизации презентаций ГУАП.

[Слайд 2] (0:25–1:00)
Целью работы является создание офлайн-модуля без зависимости от интернета и MS Office.

[Слайд 3] (1:00–1:35)
На слайде показаны основные архитектурные решения и результаты сравнения.

#### БЛОК 2. ВОПРОСЫ КОМИССИИ И ОТВЕТЫ
{qa_lines}
"""


def test_defense_prep_prompt_parse_notes_and_pptx(tmp_path: Path) -> None:
    td = TitleData(work_title="Автосборка презентаций ГУАП", student_name="Е. В. Авдошин", student_group="4517")
    spec = extract_presentation_from_markdown(_rich_markdown(), title_data=td)

    prompt = build_defense_prep_prompt(
        _rich_markdown(),
        title_data=td,
        spec=spec,
        doc_type="vkr",
        duration_min=5,
        question_count=12,
    )
    assert "[Слайд 1]" in prompt
    assert "600–750 слов" in prompt
    assert "12" in prompt
    assert "ВОПРОСЫ КОМИССИИ" in prompt

    parsed = parse_defense_prep_response(_sample_ai_defense_response())
    assert len(parsed.speech_by_slide) == 3
    assert "Здравствуйте" in parsed.speech_by_slide[1]
    assert len(parsed.qa_list) == 12
    assert parsed.qa_list[0].question.startswith("Как проверялся модуль")

    updated = apply_speech_to_speaker_notes(spec, parsed.speech_by_slide)
    assert updated == 3
    assert "офлайн-модуля" in spec.slides[1].speaker_notes

    out_pptx = tmp_path / "with_notes.pptx"
    build_presentation(spec, out_pptx)
    prs = Presentation(str(out_pptx))
    note_1 = prs.slides[0].notes_slide.notes_text_frame.text
    note_2 = prs.slides[1].notes_slide.notes_text_frame.text
    assert "Здравствуйте" in note_1
    assert "офлайн-модуля" in note_2

    # Офлайн-заготовка без ИИ
    offline = build_offline_defense_draft(spec, title_data=td, duration_min=3, question_count=10)
    assert len(offline.speech_by_slide) == len(spec.slides)
    assert len(offline.qa_list) == 10
    md_out = format_defense_prep_markdown(offline, spec, td)
    assert "Блок 1. Защитная речь" in md_out
    assert "Блок 2. Вопросы комиссии" in md_out


def test_defense_prep_byok_mock() -> None:
    cfg = AIConfig(provider_preset="openai", api_key="sk-test-fake", model="gpt-4o-mini", base_url="https://api.openai.com/v1")
    fake_res = AIGenerationResult(markdown=_sample_ai_defense_response(), model="gpt-4o-mini")
    with patch("core.defense_prep.generate_report_markdown", return_value=fake_res) as mock_gen:
        res = generate_defense_prep_via_ai(cfg, "test prompt")
    mock_gen.assert_called_once()
    assert len(res.speech_by_slide) == 3
    assert len(res.qa_list) == 12


# ---------------------------------------------------------------------------
# 6. Интеграция в ZIP для сдачи (N11) и export_vkr_bundle
# ---------------------------------------------------------------------------

def test_submission_zip_and_vkr_bundle_with_pptx(tmp_path: Path) -> None:
    td = TitleData(
        department="41",
        work_title="ВКР с презентацией",
        student_name="Е. В. Авдошин",
        student_group="4517",
        year="2026",
    )
    docx_file = tmp_path / "Авдошин_4517_ВКР.docx"
    docx_file.write_bytes(b"fake-docx")
    pptx_file = tmp_path / "custom_deck.pptx"
    pptx_file.write_bytes(b"fake-pptx")

    # Старый вызов без include_pptx (обратная совместимость)
    old_plan = collect_submission_plan(title_data=td, doc_type="vkr_bachelor", docx_path=docx_file)
    assert all(it.category != "pptx" for it in old_plan.items)

    # Новый вызов через SubmissionOptions с include_pptx=True
    opts = SubmissionOptions(include_docx=True, include_pptx=True, pptx_path=pptx_file)
    plan = collect_submission_plan(title_data=td, doc_type="vkr_bachelor", docx_path=docx_file, options=opts)
    expected_pptx_name = suggest_presentation_filename(td)
    assert expected_pptx_name == "Авдошин_4517_Презентация.pptx"
    assert any(it.category == "pptx" and it.arcname == expected_pptx_name for it in plan.items)

    zip_path = tmp_path / "out.zip"
    pack_res = pack_submission_zip(plan, zip_path)
    assert pack_res.zip_path.is_file()
    with zipfile.ZipFile(pack_res.zip_path, "r") as zf:
        assert expected_pptx_name in zf.namelist()

    # export_vkr_bundle: старый вызов без include_pptx и новый с include_pptx=True
    parsed = parse_markdown(_rich_markdown())
    fig_slots = [s.slot_id for s in parsed.document.slots if s.kind == "figure"]
    vkr_assets = {sid: [str(_make_png(tmp_path / f"{sid}.png"))] for sid in fig_slots}
    report = ReportDocument(
        title=td,
        options=ReportOptions(),
        blocks=parsed.document.blocks,
        references=parsed.document.references,
        doc_type="vkr_bachelor",
        extra_meta={},
    )
    out_dir_no = tmp_path / "vkr_no_pptx"
    res_no = export_vkr_bundle(report, out_dir_no, assets=vkr_assets)
    assert res_no.pptx_path is None
    assert not list(out_dir_no.glob("*.pptx"))

    out_dir_yes = tmp_path / "vkr_with_pptx"
    res_yes = export_vkr_bundle(report, out_dir_yes, assets=vkr_assets, include_pptx=True)
    assert res_yes.pptx_path is not None and res_yes.pptx_path.is_file()
    assert any(p == res_yes.pptx_path for p, _ in res_yes.created_files)
    prs = Presentation(str(res_yes.pptx_path))
    assert len(prs.slides) >= 4


# ---------------------------------------------------------------------------
# 7. UI-тесты PresentationWizardDialog и SubmissionPackDialog (dark & light)
# ---------------------------------------------------------------------------

@pytest.mark.parametrize("theme_name", ["dark", "light"])
def test_presentation_wizard_and_submission_dialog_ui(tmp_path: Path, theme_name: str) -> None:
    from PySide6.QtWidgets import QApplication
    from ui.presentation_dialog import PresentationWizardDialog
    from ui.submission_dialog import SubmissionPackDialog
    from ui.theme import apply_theme as apply_app_theme

    qapp = QApplication.instance() or QApplication([])
    apply_app_theme(qapp, theme_name)
    td = TitleData(
        department="41",
        work_title="UI тест презентации ГУАП",
        student_name="Е. В. Авдошин",
        student_group="4517",
        year="2026",
    )
    saved_plans: list[dict] = []
    exported_paths: list[Path] = []

    md = _rich_markdown()
    parsed = parse_markdown(md)
    ui_assets = {
        s.slot_id: [str(_make_png(tmp_path / f"ui_{s.slot_id}.png"))]
        for s in parsed.document.slots
        if s.kind == "figure"
    }
    dlg = PresentationWizardDialog(
        markdown=md,
        title_data=td,
        doc_type="vkr_bachelor",
        assets=ui_assets,
        base_dir=tmp_path,
        default_dir=tmp_path,
        on_save_plan=saved_plans.append,
        on_pptx_exported=exported_paths.append,
    )
    dlg.resize(1024, 700)
    dlg.apply_theme(theme_name)
    dlg.show()
    qapp.processEvents()

    # Переключение всех 9 типов слайдов без ошибок
    dlg.select_slide(0)
    for kind in SLIDE_KINDS:
        dlg.set_slide_kind(kind)
        qapp.processEvents()
        assert dlg.current_spec().slides[0].kind == kind

    # Повторная автосборка из отчёта
    spec = dlg.extract_from_report()
    assert MIN_TARGET_SLIDES <= len(spec.slides) <= MAX_TARGET_SLIDES

    # Вкладка 2: офлайн-промт, офлайн-черновик, разнесение в заметки
    dlg.open_tab(1)
    prompt = dlg.generate_defense_prompt()
    assert "[Слайд 1]" in prompt
    dlg.generate_offline_defense_draft()
    updated = dlg.apply_defense_response_to_notes()
    assert updated == len(spec.slides)
    assert dlg.status_badge.property("badge") in ("ok", "warning", "error", "neutral")

    # Сохранение плана и экспорт .pptx
    dlg.save_plan_to_project()
    assert len(saved_plans) == 1
    out_pptx = tmp_path / "ui_test.pptx"
    saved_path = dlg.export_pptx_to(out_pptx)
    assert saved_path.is_file()
    assert exported_paths == [saved_path]
    dlg.close()

    # SubmissionPackDialog с включённым .pptx
    sub = SubmissionPackDialog(
        title_data=td,
        doc_type="vkr_bachelor",
        pptx_path=saved_path,
        default_dir=tmp_path,
    )
    sub.resize(960, 620)
    sub.apply_theme(theme_name)
    sub.show()
    qapp.processEvents()
    assert sub.include_pptx_check.isChecked()
    plan = sub.refresh_plan()
    assert any(it.category == "pptx" for it in plan.items)
    assert sub.pptx_hint_label.isVisible()
    assert "Презентация.pptx" in sub.pptx_hint_label.text()
    sub.close()
