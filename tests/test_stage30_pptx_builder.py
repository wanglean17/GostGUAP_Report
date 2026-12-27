"""Автотесты этапа 3.0-1: движок фирменных презентаций ГУАП и headless CLI build-pptx."""

from __future__ import annotations

import ast
from io import BytesIO
import json
from pathlib import Path
import subprocess
import sys
import zipfile

from lxml import etree
from PIL import Image
from pptx import Presentation
import pytest

from core.pptx_builder import (
    GUAP_BLUE,
    GUAP_INSTITUTES,
    LAYOUT_BLANK_WITH_TITLE,
    LAYOUT_CLOSING_CONTACTS,
    LAYOUT_TEXT_1COL,
    LAYOUT_TEXT_2COL,
    LAYOUT_TITLE,
    PresentationBuildError,
    PresentationConfig,
    PresentationSpec,
    SLIDE_KINDS,
    SlideSpec,
    apply_guap_top_left_rounding,
    build_presentation,
    build_sample_presentation_spec,
    get_template_path,
    get_university_logo_path,
    resolve_institute_code,
)

ROOT = Path(__file__).resolve().parent.parent
REF_PPTX = ROOT / "refs" / "guap_pptx" / "guap_16-9_2023.pptx"


def _assert_no_pyside6_import(py_file: Path) -> None:
    tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
    bad: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                if alias.name == "PySide6" or alias.name.startswith("PySide6."):
                    bad.append(alias.name)
        elif isinstance(node, ast.ImportFrom):
            mod = node.module or ""
            if mod == "PySide6" or mod.startswith("PySide6."):
                bad.append(mod)
    assert not bad, f"Обнаружен запрещённый импорт PySide6 в {py_file}: {bad}"


def _make_sample_png(path: Path, size: tuple[int, int] = (400, 300), color: tuple[int, int, int] = (0, 90, 170)) -> Path:
    img = Image.new("RGB", size, color)
    img.save(path, format="PNG")
    return path


# ---------------------------------------------------------------------------
# Изоляция от PySide6
# ---------------------------------------------------------------------------

def test_no_pyside6_imports_in_pptx_and_cli_modules() -> None:
    _assert_no_pyside6_import(ROOT / "core" / "pptx_builder.py")
    _assert_no_pyside6_import(ROOT / "core" / "cli_runner.py")
    _assert_no_pyside6_import(ROOT / "cli.py")


# ---------------------------------------------------------------------------
# Очищенный шаблон и ассеты
# ---------------------------------------------------------------------------

def test_cleaned_template_validity_and_size() -> None:
    tpl = get_template_path()
    assert tpl.is_file()
    size_bytes = tpl.stat().st_size
    assert size_bytes < 3 * 1024 * 1024, f"Шаблон слишком большой: {size_bytes} байт"

    prs = Presentation(str(tpl))
    assert len(prs.slides) == 0
    assert len(prs.slide_masters) == 4
    layout_names = {lay.name for m in prs.slide_masters for lay in m.slide_layouts}
    assert len(layout_names) == 14
    for required in (
        LAYOUT_TITLE,
        LAYOUT_TEXT_1COL,
        LAYOUT_TEXT_2COL,
        LAYOUT_BLANK_WITH_TITLE,
        LAYOUT_CLOSING_CONTACTS,
    ):
        assert required in layout_names

    # Проверка очистки ZIP от слайдов, шрифтов, заметок и статичных RU-логотипов
    with zipfile.ZipFile(tpl, "r") as z:
        names = z.namelist()
        assert not [n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml")]
        assert not [n for n in names if n.startswith("ppt/fonts/")]
        assert not [n for n in names if n.startswith("ppt/notesSlides/")]
        media = sorted(n for n in names if n.startswith("ppt/media/"))
        assert media == ["ppt/media/image1.png", "ppt/media/image6.png"]

        # На slideMaster1–4 и closing layouts не должно остаться <p:pic> со старыми RU-логотипами
        p_ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
        for i in range(1, 5):
            xml = etree.fromstring(z.read(f"ppt/slideMasters/slideMaster{i}.xml"))
            assert len(xml.findall(f".//{{{p_ns}}}pic")) == 0, f"Остался статичный логотип на slideMaster{i}"
        for i in (10, 11, 12, 13):
            xml = etree.fromstring(z.read(f"ppt/slideLayouts/slideLayout{i}.xml"))
            expected_pics = 0 if i == 10 else 1  # только QR-код image6.png на L11–L13
            assert len(xml.findall(f".//{{{p_ns}}}pic")) == expected_pics


@pytest.mark.skipif(not REF_PPTX.exists(), reason="refs/guap_pptx/guap_16-9_2023.pptx отсутствует")
def test_cleaned_template_much_smaller_than_reference() -> None:
    tpl_size = get_template_path().stat().st_size
    ref_size = REF_PPTX.stat().st_size
    assert tpl_size < ref_size * 0.1


def test_all_logos_and_12_institutes_assets_exist() -> None:
    assert len(GUAP_INSTITUTES) == 12
    for lang in ("ru", "en"):
        for on_dark in (True, False):
            for with_desc in (True, False):
                p = get_university_logo_path(language=lang, on_dark=on_dark, with_descriptor=with_desc)
                assert p.is_file(), f"Не найден логотип {p}"
                with Image.open(p) as im:
                    assert im.width > 100 and im.height > 50

    for code, info in GUAP_INSTITUTES.items():
        for on_dark in (True, False):
            lp = info.logo_path(on_dark=on_dark)
            assert lp.is_file(), f"Не найден логотип института {code} (on_dark={on_dark}): {lp}"
            with Image.open(lp) as im:
                assert im.mode == "RGBA"
                assert im.width > 50 and im.height > 30


# ---------------------------------------------------------------------------
# Подбор подразделения и JSON-модели
# ---------------------------------------------------------------------------

@pytest.mark.parametrize(
    "text,expected",
    [
        ("i04", "i04"),
        ("Институт информационных технологий и программирования", "i04"),
        ("Институт № 4", "i04"),
        ("ИИТП", "i04"),
        ("Institute of Aerospace Instrumentation and Systems", "i01"),
        ("ИРИТ", "i02"),
        ("Киберфизических систем", "i03"),
        ("Институт технологий предпринимательства и права", "i08"),
        ("ИФПТИ", "ifpti"),
        ("Ивангородский филиал ГУАП", "igf"),
        ("Гуманитарный факультет", "humf"),
        ("ФСПО", "fspo"),
        ("ФДПО", "fdpo"),
        ("ИНДО", "indo"),
        ("Военный учебный центр", "vuc"),
        ("Неизвестная организация", ""),
        ("", ""),
    ],
)
def test_resolve_institute_code(text: str, expected: str) -> None:
    assert resolve_institute_code(text) == expected


def test_presentation_spec_json_roundtrip_and_validation() -> None:
    spec = build_sample_presentation_spec(language="ru", institute_code="i04")
    raw = json.dumps(spec.to_dict(), ensure_ascii=False)
    restored = PresentationSpec.from_dict(json.loads(raw))
    assert restored.config == spec.config
    assert len(restored.slides) == 9
    assert {s.kind for s in restored.slides} == set(SLIDE_KINDS)

    with pytest.raises(PresentationBuildError):
        PresentationConfig(language="de").validate()
    with pytest.raises(PresentationBuildError):
        PresentationConfig(font_family="Comic Sans").validate()
    with pytest.raises(PresentationBuildError):
        PresentationConfig(institute_code="i99").validate()
    with pytest.raises(PresentationBuildError):
        PresentationConfig(title_theme="green").validate()
    with pytest.raises(PresentationBuildError):
        SlideSpec(kind="unknown_kind").validate()
    with pytest.raises(PresentationBuildError):
        PresentationSpec.from_dict({"config": {}, "slides": []})


# ---------------------------------------------------------------------------
# Фирменное скругление верхнего левого угла
# ---------------------------------------------------------------------------

def test_apply_guap_top_left_rounding_preserves_source(tmp_path: Path) -> None:
    src = _make_sample_png(tmp_path / "pic.png", size=(400, 300), color=(0, 90, 170))
    orig_bytes = src.read_bytes()

    stream = apply_guap_top_left_rounding(src, radius_ratio=0.12)
    assert src.read_bytes() == orig_bytes

    with Image.open(stream) as out:
        assert out.mode == "RGBA"
        assert out.size == (400, 300)
        # Верхний левый угол прозрачен
        assert out.getpixel((0, 0))[3] == 0
        # Остальные 3 угла остаются полностью непрозрачными
        assert out.getpixel((399, 0))[3] == 255
        assert out.getpixel((0, 299))[3] == 255
        assert out.getpixel((399, 299))[3] == 255
        # Центр полностью непрозрачен
        assert out.getpixel((200, 150))[3] == 255


# ---------------------------------------------------------------------------
# Сборка полных презентаций (.pptx)
# ---------------------------------------------------------------------------

def test_build_full_ru_presentation_all_9_slide_kinds(tmp_path: Path) -> None:
    img = _make_sample_png(tmp_path / "chart.png", size=(640, 400), color=(0, 184, 238))
    spec = build_sample_presentation_spec(
        language="ru",
        institute_code="i04",
        font_family="Arial",
        title_theme="blue",
        round_image_corner=True,
        image_path=str(img),
    )
    out = build_presentation(spec, tmp_path / "deck_ru.pptx")
    assert out.is_file() and out.stat().st_size > 50_000

    prs = Presentation(str(out))
    assert len(prs.slides) == 9
    assert round(prs.slide_width.cm, 2) == 33.87
    assert round(prs.slide_height.cm, 2) == 19.05

    # 1. Титульный слайд: заметки докладчика и логотипы
    s_title = prs.slides[0]
    assert "Представить тему" in s_title.notes_slide.notes_text_frame.text
    title_pics = [sh for sh in s_title.shapes if sh.shape_type == 13]
    assert len(title_pics) >= 2  # логотип ГУАП + логотип института

    # 3. text_1col: соблюдение правила ¾ ширины (≤ 23.5 см, явный textbox ниже шапки)
    s_1col = prs.slides[2]
    body_boxes = [sh for sh in s_1col.shapes if sh.has_text_frame and sh.top.cm >= 3.4 and sh.height.cm >= 10.0]
    assert body_boxes, "Expected explicit content textbox on text_1col slide"
    assert body_boxes[0].width.cm <= 23.5

    # 5. table: нативная таблица с фирменной шапкой #005AAA
    s_table = prs.slides[4]
    tables = [sh.table for sh in s_table.shapes if sh.has_table]
    assert len(tables) == 1
    tbl = tables[0]
    assert len(tbl.rows) == 5
    assert len(tbl.columns) == 4
    header_rgb = str(tbl.cell(0, 0).fill.fore_color.rgb)
    assert f"#{header_rgb}" == GUAP_BLUE.upper()

    # 7. figure: скруглённый верхний левый угол в сохранённом изображении
    s_fig = prs.slides[6]
    fig_pics = [sh for sh in s_fig.shapes if sh.shape_type == 13]
    # В слайде 2 картинки: логотип в правом верхнем углу и график (больший по площади)
    main_fig = max(fig_pics, key=lambda sh: sh.width * sh.height)
    with Image.open(BytesIO(main_fig.image.blob)) as im:
        assert im.mode == "RGBA"
        assert im.getpixel((0, 0))[3] == 0
        assert im.getpixel((im.width - 1, 0))[3] == 255

    # 8. diagram: по умолчанию прямые углы (не скруглена!)
    s_diag = prs.slides[7]
    diag_pics = [sh for sh in s_diag.shapes if sh.shape_type == 13]
    main_diag = max(diag_pics, key=lambda sh: sh.width * sh.height)
    with Image.open(BytesIO(main_diag.image.blob)) as im:
        rgba = im.convert("RGBA")
        assert rgba.getpixel((0, 0))[3] == 255

    # 9. closing: «Спасибо за внимание!» и контакты
    s_close = prs.slides[8]
    closing_text = "\n".join(sh.text_frame.text for sh in s_close.shapes if sh.has_text_frame)
    assert "Спасибо за внимание!" in closing_text
    assert "student@guap.ru" in closing_text


def test_build_en_white_theme_roboto_and_explicit_diagram_rounding(tmp_path: Path) -> None:
    img = _make_sample_png(tmp_path / "diag.png", size=(500, 320), color=(171, 58, 141))
    spec = build_sample_presentation_spec(
        language="en",
        institute_code="i01",
        font_family="Roboto",
        title_theme="white",
        round_image_corner=False,
        image_path=str(img),
    )
    spec.config.show_slide_numbers = False
    spec.slides[7].round_top_left = True  # явное переопределение для диаграммы
    out = build_presentation(spec, tmp_path / "deck_en.pptx")

    prs = Presentation(str(out))
    assert len(prs.slides) == 9
    # Проверяем Roboto на одном из прогонов заголовка/текста
    fonts = {
        run.font.name
        for sh in prs.slides[0].shapes
        if sh.has_text_frame
        for p in sh.text_frame.paragraphs
        for run in p.runs
        if run.font.name
    }
    assert "Roboto" in fonts
    # Финальный слайд EN
    closing_text = "\n".join(sh.text_frame.text for sh in prs.slides[8].shapes if sh.has_text_frame)
    assert "Thank you for your attention!" in closing_text
    # Диаграмма с явным round_top_left=True скруглена
    diag_pics = [sh for sh in prs.slides[7].shapes if sh.shape_type == 13]
    main_diag = max(diag_pics, key=lambda sh: sh.width * sh.height)
    with Image.open(BytesIO(main_diag.image.blob)) as im:
        assert im.convert("RGBA").getpixel((0, 0))[3] == 0


def test_build_presentation_missing_image_raises(tmp_path: Path) -> None:
    spec = PresentationSpec(
        config=PresentationConfig(title="Test"),
        slides=[SlideSpec(kind="figure", title="Missing", image_path="does_not_exist.png")],
    )
    with pytest.raises(PresentationBuildError):
        build_presentation(spec, tmp_path / "fail.pptx", base_dir=tmp_path)


# ---------------------------------------------------------------------------
# Headless CLI: --list-institutes и build-pptx
# ---------------------------------------------------------------------------

def test_cli_list_institutes_no_pyside6() -> None:
    code = (
        "import sys; "
        "from core.cli_runner import main; "
        "rc = main(['--list-institutes']); "
        "assert 'PySide6' not in sys.modules, 'PySide6 loaded!'; "
        "raise SystemExit(rc)"
    )
    res = subprocess.run(
        [sys.executable, "-c", code],
        cwd=str(ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert res.returncode == 0, res.stderr
    for inst_code in GUAP_INSTITUTES:
        assert inst_code in res.stdout


def test_cli_build_pptx_demo_and_json_overrides(tmp_path: Path) -> None:
    demo_out = tmp_path / "demo.pptx"
    res = subprocess.run(
        [
            sys.executable, "cli.py", "build-pptx",
            "--demo", "-o", str(demo_out),
            "--institute", "i03", "--lang", "en", "--font", "Roboto", "--no-round-corners",
        ],
        cwd=str(ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert res.returncode == 0, res.stderr
    assert demo_out.is_file()
    prs = Presentation(str(demo_out))
    assert len(prs.slides) == 9

    # JSON-спецификация + относительный путь картинки + переопределение флагами
    img = _make_sample_png(tmp_path / "plot.png", size=(320, 240))
    spec = build_sample_presentation_spec(language="ru", institute_code="i04", image_path=img.name)
    json_path = tmp_path / "spec.json"
    json_path.write_text(json.dumps(spec.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")
    out_from_json = tmp_path / "from_json.pptx"
    res2 = subprocess.run(
        [
            sys.executable, "cli.py", "build-pptx",
            str(json_path), "-o", str(out_from_json),
            "--institute", "i02", "--lang", "ru",
        ],
        cwd=str(ROOT),
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert res2.returncode == 0, res2.stderr
    assert out_from_json.is_file()
    assert len(Presentation(str(out_from_json)).slides) == 9


def test_cli_build_pptx_error_exit_codes(tmp_path: Path) -> None:
    out = tmp_path / "err.pptx"
    # Без входа и без --demo -> 2
    r1 = subprocess.run(
        [sys.executable, "cli.py", "build-pptx", "-o", str(out)],
        cwd=str(ROOT), capture_output=True, text=True, encoding="utf-8",
    )
    assert r1.returncode == 2

    # Несуществующий JSON -> 2
    r2 = subprocess.run(
        [sys.executable, "cli.py", "build-pptx", str(tmp_path / "no.json"), "-o", str(out)],
        cwd=str(ROOT), capture_output=True, text=True, encoding="utf-8",
    )
    assert r2.returncode == 2

    # Битый JSON -> 2
    bad = tmp_path / "bad.json"
    bad.write_text("{not valid json", encoding="utf-8")
    r3 = subprocess.run(
        [sys.executable, "cli.py", "build-pptx", str(bad), "-o", str(out)],
        cwd=str(ROOT), capture_output=True, text=True, encoding="utf-8",
    )
    assert r3.returncode == 2
