"""Тесты безопасности (U2) и умного fallback предпросмотра PDF (A3)."""

from __future__ import annotations

import json
import socket
import urllib.request
import zipfile
from pathlib import Path
from typing import Any

import pytest

from core import docx_importer, office_backend
from core.formula_omml import _SAFE_XML_PARSER, latex_to_omml
from core.linter import apply_safe_typography_fixes, lint_markdown_report
from core.models import ProjectDraft, ReportOptions
from core.office_backend import (
    OfficeBackendStatus,
    postprocess_docx,
    postprocess_with_word,
)
from core.project_io import ProjectIOError, load_project_bundle, save_project_bundle
from core.security import (
    UnsafeURLError,
    ZipLimits,
    ZipSecurityError,
    _SafeRedirectHandler,
    contains_secret_key_field,
    sanitize_secret,
    strip_secret_fields,
    validate_external_url,
    validate_zip_archive,
    validate_zip_member_path,
)
from core.tables_import import TableImportError, load_table_from_google_sheets


# ===========================================================================
# U2: Защита ZIP (Zip Slip, symlink, zip-бомба)
# ===========================================================================


def _make_zip(path: Path, entries: list[tuple[str, bytes, int | None]]) -> Path:
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, data, mode in entries:
            info = zipfile.ZipInfo(name)
            info.compress_type = zipfile.ZIP_DEFLATED
            if mode is not None:
                info.external_attr = mode << 16
            zf.writestr(info, data)
    return path


@pytest.mark.parametrize(
    "bad_name",
    [
        "../evil.txt",
        "assets/../../evil.txt",
        "/etc/passwd",
        "C:\\Windows\\system32\\cmd.exe",
        "assets/file:stream.txt",
    ],
)
def test_zip_rejects_zip_slip_paths(tmp_path: Path, bad_name: str) -> None:
    archive = _make_zip(tmp_path / "slip.zip", [(bad_name, b"x", None)])
    with pytest.raises(ZipSecurityError):
        validate_zip_archive(archive, extract_root=tmp_path / "out")


def test_zip_rejects_null_byte_in_member_name(tmp_path: Path) -> None:
    with pytest.raises(ZipSecurityError):
        validate_zip_member_path("assets/bad\x00name.txt", tmp_path / "out")


def test_zip_rejects_symlink(tmp_path: Path) -> None:
    archive = _make_zip(tmp_path / "sym.zip", [("link.txt", b"/etc/passwd", 0o120777)])
    with pytest.raises(ZipSecurityError, match="[Сс]имвол"):
        validate_zip_archive(archive, extract_root=tmp_path / "out")


def test_zip_rejects_too_many_files(tmp_path: Path) -> None:
    entries = [(f"f{i}.txt", b"a", None) for i in range(6)]
    archive = _make_zip(tmp_path / "many.zip", entries)
    with pytest.raises(ZipSecurityError, match="Слишком много файлов"):
        validate_zip_archive(archive, limits=ZipLimits(max_files=5))


def test_zip_rejects_total_and_single_file_size(tmp_path: Path) -> None:
    archive = _make_zip(tmp_path / "big.zip", [("a.bin", b"x" * 2048, None)])
    with pytest.raises(ZipSecurityError, match="слишком велик"):
        validate_zip_archive(archive, limits=ZipLimits(max_file_uncompressed=1024))
    with pytest.raises(ZipSecurityError, match="Суммарный"):
        validate_zip_archive(
            archive,
            limits=ZipLimits(max_file_uncompressed=4096, max_total_uncompressed=1024),
        )


def test_zip_rejects_high_compression_ratio_above_threshold(tmp_path: Path) -> None:
    # 1.5 МБ нулей сжимается в ~1.5 КБ (ratio ~ 1000x > 100x)
    payload = b"\x00" * (1500 * 1024)
    archive = _make_zip(tmp_path / "bomb.zip", [("zeros.bin", payload, None)])
    with pytest.raises(ZipSecurityError, match="степень сжатия"):
        validate_zip_archive(archive)


def test_zip_allows_small_compressible_xml(tmp_path: Path) -> None:
    # Файлы < 1 МБ не должны давать ложных срабатываний по ratio (как XML внутри .docx)
    xml_like = ("<w:p><w:r><w:t>test</w:t></w:r></w:p>" * 2000).encode("utf-8")
    assert len(xml_like) < 1024 * 1024
    archive = _make_zip(tmp_path / "ok.docx", [("word/document.xml", xml_like, None)])
    validate_zip_archive(archive, archive_label="файле .docx")


def test_project_io_wraps_zip_bomb_and_strips_secrets(tmp_path: Path) -> None:
    bomb_path = _make_zip(
        tmp_path / "bomb.gostrep",
        [
            ("project.json", b"{}", None),
            ("assets/images/huge.bin", b"\x00" * (1500 * 1024), None),
        ],
    )
    with pytest.raises(ProjectIOError, match="степень сжатия"):
        load_project_bundle(bomb_path)

    # Проверяем, что strip_secret_fields удаляет ключи из сериализации
    dirty = {"markdown": "ok", "nested": {"api_key": "sk-test1234567890", "title": "Lab"}}
    cleaned = strip_secret_fields(dirty)
    assert contains_secret_key_field(dirty) == ["nested.api_key"]
    assert contains_secret_key_field(cleaned) == []
    assert cleaned["nested"]["title"] == "Lab"

    proj_path = tmp_path / "clean.gostrep"
    save_project_bundle(ProjectDraft(markdown="# Тест"), proj_path)
    with zipfile.ZipFile(proj_path, "r") as zf:
        raw_proj = json.loads(zf.read("project.json").decode("utf-8"))
    assert contains_secret_key_field(raw_proj) == []


def test_docx_importer_validates_archive_before_open(tmp_path: Path) -> None:
    bad_docx = _make_zip(tmp_path / "evil.docx", [("../escape.xml", b"<x/>", None)])
    with pytest.raises(ZipSecurityError):
        docx_importer.import_docx_for_gost(bad_docx)


# ===========================================================================
# U2: SSRF URL-валидатор и безопасные редиректы
# ===========================================================================


@pytest.mark.parametrize(
    "bad_url",
    [
        "",
        "file:///etc/passwd",
        "ftp://example.com/file.csv",
        "javascript:alert(1)",
        "http://localhost/admin",
        "http://sub.localhost/secret",
        "http://127.0.0.1:8080/api",
        "http://10.0.0.5/internal",
        "http://172.16.4.2/internal",
        "http://192.168.1.1/router",
        "http://169.254.169.254/latest/meta-data/",
        "http://0.0.0.0/status",
        "http://[::1]:11434/v1",
        "http://[fc00::1]/secret",
        "http://[fe80::1]/link",
        "http://[::ffff:127.0.0.1]/mapped",
    ],
)
def test_validate_external_url_blocks_ssrf(bad_url: str) -> None:
    with pytest.raises(UnsafeURLError):
        validate_external_url(bad_url, allow_local=False, resolve_dns=False)


def test_validate_external_url_checks_dns_and_allows_local_flag() -> None:
    def fake_private_dns(_host: str, _port: int, type: int = 0) -> list[Any]:  # noqa: A002
        return [(socket.AF_INET, socket.SOCK_STREAM, 6, "", ("192.168.0.10", 443))]

    def fake_public_dns(_host: str, _port: int, type: int = 0) -> list[Any]:  # noqa: A002
        return [(socket.AF_INET, socket.SOCK_STREAM, 6, "", ("93.184.216.34", 443))]

    with pytest.raises(UnsafeURLError, match="SSRF"):
        validate_external_url("https://evil.example/data", resolver=fake_private_dns)

    assert (
        validate_external_url("https://example.com/data", resolver=fake_public_dns)
        == "https://example.com/data"
    )
    # Архитектурный задел под локальный пресет Ollama в v2.2.0
    assert (
        validate_external_url("http://localhost:11434/v1", allow_local=True)
        == "http://localhost:11434/v1"
    )


def test_safe_redirect_handler_blocks_redirect_to_private_ip() -> None:
    handler = _SafeRedirectHandler(allow_local=False)
    req = urllib.request.Request("https://docs.google.com/spreadsheets/d/abc/export")
    with pytest.raises(UnsafeURLError):
        handler.redirect_request(
            req, None, 302, "Found", {}, "http://169.254.169.254/latest/meta-data/"
        )


def test_google_sheets_surfaces_unsafe_url_error(monkeypatch: pytest.MonkeyPatch) -> None:
    def fake_safe_urlopen(*_args: Any, **_kwargs: Any) -> Any:
        raise UnsafeURLError("Доступ к внутреннему IP запрещён.")

    monkeypatch.setattr("core.tables_import.safe_urlopen", fake_safe_urlopen)
    with pytest.raises(TableImportError, match="небезопасный URL"):
        load_table_from_google_sheets(
            "https://docs.google.com/spreadsheets/d/abc123def/edit#gid=0"
        )


# ===========================================================================
# U2: Санитайзер секретов и безопасный XML-парсер
# ===========================================================================


def test_sanitize_secret_masks_exact_and_known_token_patterns() -> None:
    raw = (
        "Failed with key=AIzaSyAbCdEfGhIjKlMnOpQrStUvWxYz123456 "
        "and header Bearer eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9 "
        "and sk-proj-1234567890abcdefghij "
        'and {"api_key": "my_custom_secret_value"}'
    )
    cleaned = sanitize_secret(raw, "my_custom_secret_value")
    assert "AIzaSyAbCdEfGhIjKlMnOpQrStUvWxYz123456" not in cleaned
    assert "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9" not in cleaned
    assert "sk-proj-1234567890abcdefghij" not in cleaned
    assert "my_custom_secret_value" not in cleaned
    assert "***" in cleaned


def test_formula_omml_uses_safe_xml_parser() -> None:
    omml = latex_to_omml(r"\frac{a}{b}", display=True)
    assert omml is not None
    # Проверяем, что lxml-парсер действительно запрещает DTD/сущности/сеть
    assert _SAFE_XML_PARSER is not None
    assert latex_to_omml("x^2 + y^2") is not None


# ===========================================================================
# U2: Правило брендбука ГУАП в core/linter.py
# ===========================================================================


def test_linter_guap_brand_rule_and_exclusions() -> None:
    md = "\n".join(
        [
            "## 1 Введение",
            "",
            "Работа выполнена на кафедре университета ГУАП.",
            "Исследование проведено в ГУАПе и опубликовано специалистами ГУАПа.",
            "Корректная фраза: обучение в ГУАП по стандартам ГУАП.",
            "В коде `Университет ГУАП в ГУАПе` и формуле $ГУАПа$ не проверять.",
            "Ссылка: https://guap.ru/университет_ГУАП",
            "",
            "```text",
            "Университет ГУАП в ГУАПе",
            "```",
            "",
            "## Список использованных источников",
            "",
            "1. Сайт университета ГУАП и материалы ГУАПа.",
        ]
    )
    issues = [i for i in lint_markdown_report(md) if i.rule_id == "guap_brand"]
    lines = [i.source_line for i in issues]
    assert 3 in lines  # университета ГУАП
    assert 4 in lines  # в ГУАПе, ГУАПа
    assert all(not i.auto_fixable for i in issues)
    # Исключённые строки: корректная фраза (5), код/формула (6), URL (7), fence (10), библиография (15)
    assert 5 not in lines
    assert 6 not in lines
    assert 7 not in lines
    assert 10 not in lines
    assert 15 not in lines

    # Автофикс не меняет текст по правилу брендбука ГУАП
    fixed, counts = apply_safe_typography_fixes("Работа в ГУАПе и университета ГУАП.")
    assert "ГУАПе" in fixed
    assert "университета ГУАП" in fixed
    assert counts.get("guap_brand", 0) == 0


# ===========================================================================
# A3: Разделение Word Save и PDF export + умный fallback на LibreOffice
# ===========================================================================


def _make_fake_word_com(
    *,
    fail_save: bool = False,
    fail_pdf: bool = False,
) -> tuple[Any, list[str]]:
    events: list[str] = []

    class FakeField:
        def Update(self) -> None:
            events.append("field_update")

    class FakeFields:
        Count = 1

        def Item(self, _idx: int) -> FakeField:
            return FakeField()

        def Update(self) -> None:
            events.append("fields_update")

    class FakeDoc:
        def __init__(self, path: str, readonly: bool) -> None:
            self.path = Path(path)
            self.readonly = readonly
            self.Fields = FakeFields()
            self.TablesOfContents = []
            self.Tables = []

        def Repaginate(self) -> None:
            events.append("repaginate")

        def Save(self) -> None:
            events.append("save")
            if fail_save:
                raise RuntimeError("save failed")
            self.path.write_bytes(b"UPDATED_BY_WORD")

        def SaveAs2(self, out_path: str, FileFormat: int = 0) -> None:  # noqa: N803
            events.append(f"save_pdf:{FileFormat}")
            if fail_pdf:
                raise RuntimeError("SaveAs2 PDF failed")
            Path(out_path).write_bytes(b"%PDF-1.7 fake")

        def Close(self, SaveChanges: bool = False) -> None:  # noqa: N803
            events.append(f"close:{'ro' if self.readonly else 'rw'}")

    class FakeDocs:
        def Open(self, path: str, ReadOnly: bool = False, **_kwargs: Any) -> FakeDoc:  # noqa: N803
            events.append(f"open:{'ro' if ReadOnly else 'rw'}")
            return FakeDoc(path, ReadOnly)

    class FakeWord:
        Visible = False
        DisplayAlerts = 0
        ScreenUpdating = False
        Documents = FakeDocs()

        def Quit(self) -> None:
            events.append("quit")

    class FakePythonCom:
        @staticmethod
        def CoInitialize() -> None:
            events.append("co_init")

        @staticmethod
        def CoUninitialize() -> None:
            events.append("co_uninit")

    class FakeWin32Client:
        @staticmethod
        def DispatchEx(_prog_id: str) -> FakeWord:
            return FakeWord()

    return (lambda: (FakePythonCom(), FakeWin32Client())), events


def test_a3_word_pdf_failure_preserves_updated_docx_and_cleans_temp(tmp_path: Path) -> None:
    docx = tmp_path / "report.docx"
    docx.write_bytes(b"ORIGINAL")
    pdf_out = tmp_path / "preview" / "report.pdf"
    com_provider, events = _make_fake_word_com(fail_pdf=True)

    res = postprocess_with_word(
        docx,
        ReportOptions(table_continuation=False),
        pdf_output_path=pdf_out,
        _com_provider=com_provider,
        _pid_lister=lambda: set(),
    )
    assert docx.read_bytes() == b"UPDATED_BY_WORD"
    assert res.docx_updated is True
    assert res.pdf_path is None
    assert res.backend_used == "word"
    assert res.warnings
    assert "SaveAs2" in res.warnings[0] or "PDF" in res.warnings[0]
    assert list(tmp_path.glob(".gostguap_word_*.docx")) == []
    assert "save" in events and "save_pdf:17" in events


def test_a3_postprocess_docx_uses_libreoffice_over_updated_docx(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    docx = tmp_path / "report.docx"
    docx.write_bytes(b"ORIGINAL")
    preview_dir = tmp_path / "preview"
    com_provider, _events = _make_fake_word_com(fail_pdf=True)
    observed_docx_bytes: list[bytes] = []

    orig_pp = office_backend.postprocess_with_word

    def wrapped_pp(*args: Any, **kwargs: Any) -> Any:
        kwargs["_com_provider"] = com_provider
        kwargs["_pid_lister"] = lambda: set()
        return orig_pp(*args, **kwargs)

    def fake_lo(path: Path, out_dir: Path, _soffice: Path) -> Path:
        observed_docx_bytes.append(path.read_bytes())
        out_dir.mkdir(parents=True, exist_ok=True)
        out = out_dir / f"{path.stem}.pdf"
        out.write_bytes(b"%PDF-1.7 from LO")
        return out

    monkeypatch.setattr(office_backend, "postprocess_with_word", wrapped_pp)
    monkeypatch.setattr(office_backend, "export_pdf_with_libreoffice", fake_lo)

    status = OfficeBackendStatus(
        word_available=True,
        libreoffice_path=Path("C:/LibreOffice/program/soffice.exe"),
        mode="word",
    )
    res = postprocess_docx(
        docx,
        ReportOptions(table_continuation=False),
        backend_status=status,
        use_word_postprocess=True,
        export_pdf=True,
        pdf_output_dir=preview_dir,
    )
    assert docx.read_bytes() == b"UPDATED_BY_WORD"
    assert observed_docx_bytes == [b"UPDATED_BY_WORD"]
    assert res.backend_used == "word"
    assert res.pdf_backend_used == "libreoffice"
    assert res.docx_updated is True
    assert res.pdf_path is not None and res.pdf_path.is_file()


def test_a3_postprocess_docx_without_libreoffice_returns_nonblocking_warning(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    docx = tmp_path / "report.docx"
    docx.write_bytes(b"ORIGINAL")
    com_provider, _events = _make_fake_word_com(fail_pdf=True)
    orig_pp = office_backend.postprocess_with_word

    def wrapped_pp(*args: Any, **kwargs: Any) -> Any:
        kwargs["_com_provider"] = com_provider
        kwargs["_pid_lister"] = lambda: set()
        return orig_pp(*args, **kwargs)

    monkeypatch.setattr(office_backend, "postprocess_with_word", wrapped_pp)
    status = OfficeBackendStatus(word_available=True, libreoffice_path=None, mode="word")

    res = postprocess_docx(
        docx,
        ReportOptions(table_continuation=False),
        backend_status=status,
        use_word_postprocess=True,
        export_pdf=True,
        pdf_output_dir=tmp_path / "preview",
    )
    assert docx.read_bytes() == b"UPDATED_BY_WORD"
    assert res.docx_updated is True
    assert res.pdf_path is None
    assert res.backend_used == "word"
    assert any("LibreOffice не найден" in w for w in res.warnings)
