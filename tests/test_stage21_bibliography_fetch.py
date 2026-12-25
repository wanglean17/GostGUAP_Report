"""Тесты этапа 2.1-2 (B3): автозаполнение библиографии по DOI/URL (сеть строго на моках)."""

from __future__ import annotations

import json
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any

import pytest
from PySide6.QtCore import QEventLoop, QTimer
from PySide6.QtWidgets import QApplication

from core.bibliography import (
    BibliographyFetchError,
    extract_doi,
    extract_doi_from_html,
    fetch_url_or_doi_metadata,
    format_bibliography_entry,
    parse_crossref_message,
    parse_html_metadata,
)
from core.security import UnsafeURLError
from ui.bibliography_dialog import BibliographyDialog
from ui.theme import apply_dark_theme, apply_light_theme


class _FakeResp:
    def __init__(self, body: bytes, content_type: str = "text/html; charset=utf-8") -> None:
        self._body = body
        self.headers = {"Content-Type": content_type}

    def read(self, n: int = -1) -> bytes:
        return self._body if n < 0 else self._body[:n]

    def __enter__(self) -> _FakeResp:
        return self

    def __exit__(self, *_args: Any) -> None:
        return None


def test_extract_doi_variants() -> None:
    assert extract_doi("10.1000/xyz123") == "10.1000/xyz123"
    assert extract_doi("doi:10.1145/1234567.1234568") == "10.1145/1234567.1234568"
    assert extract_doi("https://doi.org/10.1038/s41586-020-2649-2.") == "10.1038/s41586-020-2649-2"
    assert extract_doi("http://dx.doi.org/10.1007%2Fs10994-021-05959-y") == "10.1007/s10994-021-05959-y"
    assert extract_doi("https://example.com/article") == ""


def test_crossref_mapping_cyrillic_and_latin() -> None:
    ru_msg = {
        "type": "journal-article",
        "title": ["Исследование алгоритмов сортировки"],
        "container-title": ["Вестник ГУАП"],
        "author": [{"family": "Иванов", "given": "Иван Петрович"}],
        "published-print": {"date-parts": [[2025, 3]]},
        "volume": "12",
        "issue": "4",
        "page": "10-18",
        "DOI": "10.1234/guap.2025.12.4",
    }
    ru_meta = parse_crossref_message(ru_msg)
    assert ru_meta.source_type == "part_document"
    assert ru_meta.subtype == "journal"
    assert ru_meta.fields["doi"] == "10.1234/guap.2025.12.4"
    formatted_ru = format_bibliography_entry(
        ru_meta.source_type,
        {"subtype": ru_meta.subtype, **ru_meta.fields},
    )
    assert "Вестник ГУАП" in formatted_ru
    assert "DOI: 10.1234/guap.2025.12.4." in formatted_ru

    en_msg = {
        "type": "journal-article",
        "title": ["Attention Is All You Need"],
        "container-title": ["Advances in Neural Information Processing Systems"],
        "author": [{"family": "Vaswani", "given": "Ashish"}],
        "issued": {"date-parts": [[2017]]},
        "volume": "30",
        "page": "5998-6008",
        "DOI": "10.5555/3295222.3295349",
    }
    en_meta = parse_crossref_message(en_msg)
    assert en_meta.source_type == "foreign"
    assert en_meta.subtype == "article"
    formatted_en = format_bibliography_entry(
        en_meta.source_type,
        {"subtype": en_meta.subtype, **en_meta.fields},
    )
    assert "Vaswani" in formatted_en
    assert "DOI: 10.5555/3295222.3295349." in formatted_en

    # Проверка обратной совместимости: без DOI суффикс DOI не дописывается
    no_doi = format_bibliography_entry("foreign", {"subtype": "article", "title": "Test", "year": "2020"})
    assert "DOI:" not in no_doi


def test_fetch_url_windows1251_and_embedded_doi_crossref_fallback() -> None:
    # 1. Страница в windows-1251 без DOI
    html_1251 = (
        '<html><head>'
        '<meta charset="windows-1251">'
        '<title>Документация &amp; Справочник</title>'
        '<meta property="og:site_name" content="Хабр">'
        '<meta name="author" content="Петров А. А.">'
        '<meta property="article:published_time" content="2024-05-10">'
        '</head><body></body></html>'
    ).encode("windows-1251")

    def fake_opener_html(req: urllib.request.Request, **_kw: Any) -> _FakeResp:
        assert _kw.get("allow_local") is False
        return _FakeResp(html_1251, "text/html; charset=windows-1251")

    meta_html = fetch_url_or_doi_metadata(
        "https://habr.com/ru/articles/1/",
        access_date="26.12.2026",
        opener=fake_opener_html,
    )
    assert meta_html.source_type == "electronic"
    assert meta_html.resolved_from == "url"
    assert meta_html.fields["title"] == "Документация & Справочник"
    assert meta_html.fields["site_name"] == "Хабр"
    assert meta_html.fields["authors"] == "Петров А. А."
    assert meta_html.fields["year"] == "2024"
    assert meta_html.fields["access_date"] == "26.12.2026"

    # 2. Страница с citation_doi -> автоматическое обогащение через Crossref
    html_with_doi = (
        '<html><head>'
        '<meta name="citation_doi" content="10.1000/demo123">'
        '<title>Fallback Title</title>'
        '</head></html>'
    ).encode("utf-8")
    cr_payload = json.dumps(
        {
            "message": {
                "type": "proceedings-article",
                "title": ["Доклад на конференции"],
                "container-title": ["Труды ГУАП"],
                "author": [{"family": "Сидоров", "given": "Сергей"}],
                "issued": {"date-parts": [[2025]]},
                "DOI": "10.1000/demo123",
            }
        }
    ).encode("utf-8")

    calls: list[str] = []

    def fake_opener_both(req: urllib.request.Request, **_kw: Any) -> _FakeResp:
        calls.append(req.full_url)
        if "api.crossref.org" in req.full_url:
            return _FakeResp(cr_payload, "application/json")
        return _FakeResp(html_with_doi, "text/html; charset=utf-8")

    meta_enriched = fetch_url_or_doi_metadata(
        "https://example.org/paper",
        opener=fake_opener_both,
    )
    assert len(calls) == 2
    assert meta_enriched.resolved_from == "url->crossref"
    assert meta_enriched.source_type == "conference"
    assert meta_enriched.fields["conf_title"] == "Труды ГУАП"


def test_fetch_error_handling_ssrf_size_http_timeout() -> None:
    # SSRF
    def ssrf_opener(_req: Any, **_kw: Any) -> None:
        raise UnsafeURLError("blocked localhost")

    with pytest.raises(BibliographyFetchError, match="безопасности"):
        fetch_url_or_doi_metadata("http://127.0.0.1/secret", opener=ssrf_opener)

    # Превышение размера
    def huge_opener(_req: Any, **_kw: Any) -> _FakeResp:
        return _FakeResp(b"x" * 2048, "text/html")

    with pytest.raises(BibliographyFetchError, match="размер"):
        fetch_url_or_doi_metadata("https://example.com/huge", max_bytes=1024, opener=huge_opener)

    # HTTP 404
    def not_found_opener(req: urllib.request.Request, **_kw: Any) -> None:
        raise urllib.error.HTTPError(req.full_url, 404, "Not Found", hdrs=None, fp=None)  # type: ignore[arg-type]

    with pytest.raises(BibliographyFetchError, match="404"):
        fetch_url_or_doi_metadata("10.1000/missing", opener=not_found_opener)

    # Timeout
    def timeout_opener(_req: Any, **_kw: Any) -> None:
        raise TimeoutError("timed out")

    with pytest.raises(BibliographyFetchError, match="ожидания"):
        fetch_url_or_doi_metadata("https://example.com/slow", timeout=5.0, opener=timeout_opener)


def test_bibliography_dialog_fetch_worker_and_themes(monkeypatch: pytest.MonkeyPatch) -> None:
    app = QApplication.instance() or QApplication([])

    def fake_fetch(query: str, **_kw: Any):
        assert query == "10.1000/ui-test"
        return parse_crossref_message(
            {
                "type": "book",
                "title": ["Основы Python"],
                "author": [{"family": "Смирнов", "given": "Алексей"}],
                "publisher": "ГУАП",
                "publisher-location": "СПб.",
                "issued": {"date-parts": [[2025]]},
                "DOI": "10.1000/ui-test",
            }
        )

    monkeypatch.setattr("ui.bibliography_dialog.fetch_url_or_doi_metadata", fake_fetch)

    for apply_theme_fn in (apply_dark_theme, apply_light_theme):
        apply_theme_fn(app)
        dlg = BibliographyDialog()
        dlg.resize(1024, 700)
        dlg.fetch_url_input.setText("10.1000/ui-test")
        dlg.fetch_metadata_from_input()

        loop = QEventLoop()
        if dlg._fetch_worker is not None:
            dlg._fetch_worker.finished.connect(loop.quit)
            QTimer.singleShot(3000, loop.quit)
            loop.exec()
        app.processEvents()

        assert dlg._current_type_id == "book_author"
        assert "Основы Python" in dlg.preview_edit.toPlainText()
        assert "DOI: 10.1000/ui-test." in dlg.preview_edit.toPlainText()
        assert dlg.fetch_url_btn.isEnabled() is True
        dlg.close()

    apply_dark_theme(app)
