"""Опциональный бэкенд постобработки DOCX (MS Word COM / LibreOffice).

Модуль не зависит от PySide6 и сохраняет полную автономность приложения:
при отсутствии MS Word и LibreOffice возвращает статус ``mode="none"``
без ошибок.
"""

from __future__ import annotations

import ctypes
from ctypes import wintypes
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Callable, Sequence

from core.models import ReportOptions


# ---------------------------------------------------------------------------
# Константы Word COM API
# ---------------------------------------------------------------------------

WD_ALERTS_NONE = 0
WD_FORMAT_PDF = 17
WD_ACTIVE_END_PAGE_NUMBER = 3
WD_ALIGN_PARAGRAPH_LEFT = 0
WD_ALIGN_PARAGRAPH_CENTER = 1
WD_ALIGN_PARAGRAPH_RIGHT = 2
WD_LINE_SPACE_SINGLE = 0
WD_LINE_SPACE_1PT5 = 1

MAX_SPLITS_PER_TABLE = 20
DEFAULT_LIBREOFFICE_TIMEOUT = 90
DEFAULT_WORD_TIMEOUT = 60.0


class WordTimeoutError(TimeoutError):
    """Raised when a hidden MS Word COM process exceeds its watchdog timeout."""

_TABLE_CAPTION_RE = re.compile(
    r"^Таблица\s+([A-Za-zА-Яа-я0-9]+(?:\.[A-Za-zА-Яа-я0-9]+)*)(?:\s*(?:[–—-].*)?)?$",
    re.IGNORECASE,
)


# ---------------------------------------------------------------------------
# Модели статуса и результата
# ---------------------------------------------------------------------------


@dataclass
class OfficeBackendStatus:
    """Результат обнаружения доступных офисных движков на системе."""

    word_available: bool = False
    word_reason: str = ""
    libreoffice_path: Path | None = None
    mode: str = "none"  # "word" | "libreoffice" | "none"
    summary: str = ""

    @property
    def libreoffice_available(self) -> bool:
        return self.libreoffice_path is not None

    @property
    def pdf_available(self) -> bool:
        return self.word_available or self.libreoffice_available


@dataclass
class PostprocessResult:
    """Итог опциональной постобработки .docx и/или экспорта PDF."""

    docx_path: Path
    pdf_path: Path | None = None
    backend_used: str = "none"  # "word" | "libreoffice" | "none"
    toc_updated: bool = False
    tables_split: int = 0
    warnings: list[str] = field(default_factory=list)
    docx_updated: bool = False
    pdf_backend_used: str = "none"  # "word" | "libreoffice" | "none"


# ---------------------------------------------------------------------------
# Детекция MS Word COM и LibreOffice
# ---------------------------------------------------------------------------


def _import_word_com_modules() -> tuple[Any, Any] | None:
    """Попытаться импортировать pythoncom и win32com.client."""
    if sys.platform != "win32":
        return None
    try:
        import pythoncom  # type: ignore[import-not-found]
        import win32com.client  # type: ignore[import-not-found]
    except Exception:  # noqa: BLE001
        return None
    return pythoncom, win32com.client


def _is_word_com_registered() -> bool:
    """Проверить регистрацию Word.Application в реестре Windows без запуска Word."""
    if sys.platform != "win32":
        return False
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"):
            return True
    except OSError:
        return False


def _find_libreoffice() -> Path | None:
    """Найти исполняемый файл LibreOffice (soffice.exe) в PATH или Program Files."""
    for cmd in ("soffice.exe", "soffice"):
        found = shutil.which(cmd)
        if found:
            p = Path(found)
            if p.is_file():
                return p

    candidates: list[Path] = []
    if sys.platform == "win32":
        for env_key, fallback in (
            ("ProgramFiles", r"C:\Program Files"),
            ("ProgramFiles(x86)", r"C:\Program Files (x86)"),
        ):
            base = os.environ.get(env_key) or fallback
            candidates.append(Path(base) / "LibreOffice" / "program" / "soffice.exe")
    else:
        candidates.extend(
            [
                Path("/usr/bin/soffice"),
                Path("/usr/local/bin/soffice"),
                Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
            ]
        )

    for candidate in candidates:
        if candidate.is_file():
            return candidate
    return None


def detect_office_backend() -> OfficeBackendStatus:
    """Определить доступность MS Word COM и LibreOffice без запуска процессов."""
    word_available = False
    word_reason = ""

    if sys.platform != "win32":
        word_reason = "MS Word COM поддерживается только в Windows."
    else:
        com_modules = _import_word_com_modules()
        if com_modules is None:
            word_reason = "Пакет pywin32 не установлен."
        elif not _is_word_com_registered():
            word_reason = "Microsoft Word не установлен в системе."
        else:
            word_available = True

    lo_path = _find_libreoffice()

    if word_available:
        mode = "word"
        summary = "MS Word найден: автообновление оглавления, точные таблицы и PDF доступны"
    elif lo_path is not None:
        mode = "libreoffice"
        summary = "LibreOffice найден: доступен предпросмотр PDF"
    else:
        mode = "none"
        summary = "MS Word и LibreOffice не найдены: стандартный автономный режим"

    return OfficeBackendStatus(
        word_available=word_available,
        word_reason=word_reason,
        libreoffice_path=lo_path,
        mode=mode,
        summary=summary,
    )


# ---------------------------------------------------------------------------
# Вспомогательные функции разбора таблиц и подписей
# ---------------------------------------------------------------------------


def _clean_word_text(text: Any) -> str:
    """Очистить текст из Word COM (убрать маркеры конца ячейки \\x07, \\r и лишние пробелы)."""
    if text is None:
        return ""
    s = str(text).replace("\x07", "").replace("\r", " ").replace("\n", " ").replace("\xa0", " ")
    return " ".join(s.split())


def parse_table_caption_number(text: str) -> str | None:
    """Извлечь номер таблицы из подписи вида «Таблица 1 – ...» или «Таблица 3.2 – ...».

    Возвращает None для «Продолжение таблицы ...», «Листинг ...» и обычного текста.
    """
    cleaned = _clean_word_text(text)
    if not cleaned:
        return None
    m = _TABLE_CAPTION_RE.match(cleaned)
    if not m:
        return None
    return m.group(1)


def _is_column_numbers_row(cell_texts: Sequence[str]) -> bool:
    """Проверить, является ли строка табличной строкой номеров столбцов «1 | 2 | ... | k»."""
    if len(cell_texts) < 2:
        return False
    for idx, raw in enumerate(cell_texts, start=1):
        if _clean_word_text(raw) != str(idx):
            return False
    return True


def _alignment_to_word_const(align: str) -> int:
    """Преобразовать настройку table_continuation_align в константу Word."""
    if align == "right":
        return WD_ALIGN_PARAGRAPH_RIGHT
    return WD_ALIGN_PARAGRAPH_LEFT


# ---------------------------------------------------------------------------
# Постобработка через MS Word COM
# ---------------------------------------------------------------------------


def _safe_repaginate(doc: Any) -> None:
    try:
        doc.Repaginate()
    except Exception:  # noqa: BLE001
        pass


def _update_all_fields_and_toc(doc: Any) -> bool:
    """Обновить поля тела документа, все оглавления и поля в колонтитулах.

    Перед обновлением полей вызывается ``doc.Repaginate()``, чтобы поле
    ``NUMPAGES`` (например, в РЕФЕРАТЕ) вычислялось по реальной разбивке на
    страницы, а не оставалось равным ``1``. После обновления оглавлений
    выполняются повторная пагинация и ``doc.Fields.Update()``, чтобы все
    поля тела документа отражали итоговое число страниц.
    """
    toc_updated = False
    _safe_repaginate(doc)
    try:
        doc.Fields.Update()
    except Exception:  # noqa: BLE001
        pass

    try:
        tocs = doc.TablesOfContents
        count = int(getattr(tocs, "Count", 0))
        for idx in range(1, count + 1):
            tocs(idx).Update()
            toc_updated = True
    except Exception:  # noqa: BLE001
        pass

    if toc_updated:
        _safe_repaginate(doc)
        try:
            doc.Fields.Update()
        except Exception:  # noqa: BLE001
            pass

    try:
        sections = doc.Sections
        sec_count = int(getattr(sections, "Count", 0))
        for s_idx in range(1, sec_count + 1):
            sec = sections(s_idx)
            for collection_name in ("Headers", "Footers"):
                coll = getattr(sec, collection_name, None)
                if coll is None:
                    continue
                coll_count = int(getattr(coll, "Count", 0))
                for h_idx in range(1, coll_count + 1):
                    try:
                        hf = coll(h_idx)
                        if getattr(hf, "Exists", True):
                            hf.Range.Fields.Update()
                    except Exception:  # noqa: BLE001
                        pass
    except Exception:  # noqa: BLE001
        pass

    return toc_updated


def _row_page_number(row: Any) -> int:
    """Получить реальный номер страницы строки таблицы через Word Information API."""
    try:
        val = row.Range.Information(WD_ACTIVE_END_PAGE_NUMBER)
        return int(val)
    except Exception:  # noqa: BLE001
        return -1


def _row_cell_texts(row: Any) -> list[str]:
    cells = row.Cells
    count = int(cells.Count)
    return [_clean_word_text(cells(i).Range.Text) for i in range(1, count + 1)]


def _find_table_caption_number(table: Any) -> str | None:
    """Найти номер таблицы по абзацу непосредственно над ней (до 2 шагов назад)."""
    try:
        para = table.Range.Paragraphs(1)
    except Exception:  # noqa: BLE001
        return None

    cur = para
    for _ in range(3):
        try:
            prev = cur.Previous()
        except Exception:  # noqa: BLE001
            return None
        if prev is None:
            return None
        cur = prev
        text = _clean_word_text(getattr(cur.Range, "Text", ""))
        if not text:
            continue
        return parse_table_caption_number(text)
    return None


def _fill_column_numbers_row(row: Any) -> None:
    """Заполнить строку таблицы номерами столбцов 1..k (TNR 11, центр, без разрыва)."""
    try:
        row.AllowBreakAcrossPages = 0
    except Exception:  # noqa: BLE001
        pass
    try:
        row.HeadingFormat = 0
    except Exception:  # noqa: BLE001
        pass

    cells = row.Cells
    ncols = int(cells.Count)
    for col_idx in range(1, ncols + 1):
        cell = cells(col_idx)
        rng = cell.Range
        rng.Text = str(col_idx)
        font = rng.Font
        font.Name = "Times New Roman"
        font.Size = 11
        font.Bold = 0
        font.Italic = 0
        try:
            font.Color = 0
        except Exception:  # noqa: BLE001
            pass
        pfmt = rng.ParagraphFormat
        pfmt.Alignment = WD_ALIGN_PARAGRAPH_CENTER
        pfmt.LeftIndent = 0
        pfmt.RightIndent = 0
        pfmt.FirstLineIndent = 0
        pfmt.SpaceBefore = 0
        pfmt.SpaceAfter = 0
        pfmt.LineSpacingRule = WD_LINE_SPACE_SINGLE


def _format_continuation_paragraph(
    para: Any,
    table_number: str,
    align_mode: str,
) -> None:
    """Оформить абзац «Продолжение таблицы N» по ГОСТ и настройке выравнивания."""
    text = f"Продолжение таблицы {table_number}"
    rng = para.Range
    try:
        if int(rng.End) > int(rng.Start):
            rng.End = int(rng.End) - 1
    except Exception:  # noqa: BLE001
        pass
    rng.Text = text

    full_rng = para.Range
    font = full_rng.Font
    font.Name = "Times New Roman"
    font.Size = 12
    font.Bold = 0
    font.Italic = 0
    try:
        font.Color = 0
    except Exception:  # noqa: BLE001
        pass

    pfmt = para.Format
    pfmt.Alignment = _alignment_to_word_const(align_mode)
    pfmt.LeftIndent = 0
    pfmt.RightIndent = 0
    pfmt.FirstLineIndent = 0
    pfmt.SpaceBefore = 0
    pfmt.SpaceAfter = 0
    pfmt.LineSpacingRule = WD_LINE_SPACE_1PT5
    pfmt.KeepWithNext = -1
    pfmt.KeepTogether = -1


def _split_long_tables_in_word(
    doc: Any,
    options: ReportOptions,
    warnings: list[str],
) -> int:
    """Найти реально переносимые таблицы и разбить их по границе страниц с подписью продолжения.

    Возвращает общее количество выполненных разбиений.
    """
    total_splits = 0
    tbl_idx = 1

    while tbl_idx <= int(doc.Tables.Count):
        tbl = doc.Tables(tbl_idx)
        ncols = int(tbl.Columns.Count)
        nrows = int(tbl.Rows.Count)

        # Пропускаем рамки листингов кода (1x1) и таблицы с <2 строками
        if ncols < 2 or nrows < 2:
            tbl_idx += 1
            continue

        table_number = _find_table_caption_number(tbl)
        if not table_number:
            tbl_idx += 1
            continue

        _safe_repaginate(doc)
        start_page = _row_page_number(tbl.Rows(1))
        end_page = _row_page_number(tbl.Rows(int(tbl.Rows.Count)))
        if start_page <= 0 or end_page <= start_page:
            tbl_idx += 1
            continue

        # Таблица реально переносится на следующую страницу.
        # Проверяем, есть ли уже строка номеров столбцов (добавлена docx_builder для >5 строк).
        has_num_row = (
            int(tbl.Rows.Count) >= 2
            and _is_column_numbers_row(_row_cell_texts(tbl.Rows(2)))
        )
        if not has_num_row:
            # Строгий ГОСТ: таблица <=5 строк, но разорвалась -> вставляем строку номеров в 1-ю часть.
            inserted = tbl.Rows.Add(BeforeRow=tbl.Rows(2))
            _fill_column_numbers_row(inserted)
            _safe_repaginate(doc)

        # Отключаем автоповтор текстовой шапки в Word, чтобы не конфликтовать со строкой номеров
        for header_idx in (1, 2):
            if header_idx <= int(tbl.Rows.Count):
                try:
                    tbl.Rows(header_idx).HeadingFormat = 0
                except Exception:  # noqa: BLE001
                    pass

        for r_i in range(1, int(tbl.Rows.Count) + 1):
            try:
                tbl.Rows(r_i).AllowBreakAcrossPages = 0
            except Exception:  # noqa: BLE001
                pass

        current_tbl = tbl
        first_data_row = 3  # 1: текстовая шапка, 2: строка номеров столбцов
        splits_for_table = 0

        while splits_for_table < MAX_SPLITS_PER_TABLE:
            _safe_repaginate(doc)
            cur_rows = int(current_tbl.Rows.Count)
            if cur_rows < first_data_row:
                break

            cur_start_page = _row_page_number(current_tbl.Rows(1))
            cur_end_page = _row_page_number(current_tbl.Rows(cur_rows))
            if cur_start_page <= 0 or cur_end_page <= cur_start_page:
                break

            split_row_idx: int | None = None
            for r_idx in range(first_data_row, cur_rows + 1):
                r_page = _row_page_number(current_tbl.Rows(r_idx))
                if r_page > cur_start_page:
                    split_row_idx = r_idx
                    break

            if split_row_idx is None:
                break

            # Предохранитель прогресса: после разбиения в нижней части должно быть строго меньше строк
            remaining_rows = cur_rows - split_row_idx + 1
            if remaining_rows >= cur_rows or remaining_rows <= 0:
                warnings.append(
                    f"Таблица {table_number}: остановлено разбиение (нет прогресса по строкам)."
                )
                break

            cont_tbl = current_tbl.Split(split_row_idx)
            if cont_tbl is None:
                break

            # Над таблицей-продолжением Word вставляет разделительный абзац
            sep_para = cont_tbl.Range.Paragraphs(1).Previous()
            if sep_para is not None:
                _format_continuation_paragraph(
                    sep_para,
                    table_number,
                    options.table_continuation_align,
                )

            # Вставляем строку номеров столбцов в шапку продолжения (без дубликата)
            cont_first_is_nums = (
                int(cont_tbl.Rows.Count) >= 1
                and _is_column_numbers_row(_row_cell_texts(cont_tbl.Rows(1)))
            )
            if not cont_first_is_nums:
                cont_num_row = cont_tbl.Rows.Add(BeforeRow=cont_tbl.Rows(1))
                _fill_column_numbers_row(cont_num_row)

            splits_for_table += 1
            total_splits += 1
            current_tbl = cont_tbl
            first_data_row = 2  # в продолжении 1-я строка — номера столбцов
        else:
            warnings.append(
                f"Таблица {table_number}: достигнут лимит разбиений ({MAX_SPLITS_PER_TABLE})."
            )

        # Пропускаем исходную таблицу и все её созданные продолжения
        tbl_idx += 1 + splits_for_table

    return total_splits


# ---------------------------------------------------------------------------
# Целевой PID-watchdog для скрытых процессов WINWORD.EXE (Windows WinAPI)
# ---------------------------------------------------------------------------

_TH32CS_SNAPPROCESS = 0x00000002
_PROCESS_TERMINATE = 0x0001
_INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value


def _get_visible_titled_pids() -> set[int]:
    """Вернуть PID процессов, имеющих видимое окно с непустым заголовком."""
    if sys.platform != "win32":
        return set()
    visible_pids: set[int] = set()
    try:
        user32 = ctypes.windll.user32
        enum_proc_type = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

        def _cb(hwnd: int, _lparam: int) -> bool:
            if user32.IsWindowVisible(hwnd) and user32.GetWindowTextLengthW(hwnd) > 0:
                pid = wintypes.DWORD(0)
                user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                if pid.value:
                    visible_pids.add(int(pid.value))
            return True

        user32.EnumWindows(enum_proc_type(_cb), 0)
    except Exception:  # noqa: BLE001
        return set()
    return visible_pids


def _list_winword_pids() -> set[int]:
    """Вернуть все PID запущенных процессов WINWORD.EXE через Toolhelp32."""
    if sys.platform != "win32":
        return set()

    class _PROCESSENTRY32W(ctypes.Structure):
        _fields_ = [
            ("dwSize", wintypes.DWORD),
            ("cntUsage", wintypes.DWORD),
            ("th32ProcessID", wintypes.DWORD),
            ("th32DefaultHeapID", ctypes.POINTER(ctypes.c_ulong)),
            ("th32ModuleID", wintypes.DWORD),
            ("cntThreads", wintypes.DWORD),
            ("th32ParentProcessID", wintypes.DWORD),
            ("pcPriClassBase", ctypes.c_long),
            ("dwFlags", wintypes.DWORD),
            ("szExeFile", wintypes.WCHAR * 260),
        ]

    pids: set[int] = set()
    try:
        kernel32 = ctypes.windll.kernel32
        snap = kernel32.CreateToolhelp32Snapshot(_TH32CS_SNAPPROCESS, 0)
        if not snap or snap == _INVALID_HANDLE_VALUE:
            return set()
        try:
            entry = _PROCESSENTRY32W()
            entry.dwSize = ctypes.sizeof(_PROCESSENTRY32W)
            ok = kernel32.Process32FirstW(snap, ctypes.byref(entry))
            while ok:
                if entry.szExeFile.lower() == "winword.exe":
                    pids.add(int(entry.th32ProcessID))
                ok = kernel32.Process32NextW(snap, ctypes.byref(entry))
        finally:
            kernel32.CloseHandle(snap)
    except Exception:  # noqa: BLE001
        return set()
    return pids


def _list_hidden_word_pids() -> set[int]:
    """Вернуть PID только скрытых процессов WINWORD.EXE (без видимого окна с заголовком)."""
    return _list_winword_pids() - _get_visible_titled_pids()


def _get_pid_from_hwnd(hwnd: int) -> int | None:
    """Получить PID процесса по HWND окна Windows."""
    if sys.platform != "win32" or not hwnd:
        return None
    try:
        user32 = ctypes.windll.user32
        pid = wintypes.DWORD(0)
        user32.GetWindowThreadProcessId(int(hwnd), ctypes.byref(pid))
        return int(pid.value) if pid.value else None
    except Exception:  # noqa: BLE001
        return None


def _terminate_pid(pid: int) -> bool:
    """Принудительно завершить конкретный процесс по его PID (без затрагивания других)."""
    if sys.platform != "win32" or pid <= 0:
        return False
    try:
        kernel32 = ctypes.windll.kernel32
        handle = kernel32.OpenProcess(_PROCESS_TERMINATE, False, int(pid))
        if not handle:
            return False
        try:
            return bool(kernel32.TerminateProcess(handle, 1))
        finally:
            kernel32.CloseHandle(handle)
    except Exception:  # noqa: BLE001
        return False


def _resolve_spawned_word_pid(
    word: Any,
    pids_before: set[int],
    pids_after: set[int],
    hwnd_pid_resolver: Callable[[int], int | None],
) -> int | None:
    """Определить PID именно порождённого скрытого экземпляра Word."""
    new_pids = pids_after - pids_before
    hwnd_pid: int | None = None
    try:
        hwnd = getattr(word, "Hwnd", None)
        if isinstance(hwnd, int) and hwnd > 0:
            hwnd_pid = hwnd_pid_resolver(hwnd)
    except Exception:  # noqa: BLE001
        hwnd_pid = None

    if hwnd_pid is not None and hwnd_pid in new_pids:
        return hwnd_pid
    if len(new_pids) == 1:
        return next(iter(new_pids))
    if hwnd_pid is not None and hwnd_pid not in pids_before:
        return hwnd_pid
    if new_pids:
        return max(new_pids)
    return None


_WORD_TEMP_PREFIX = ".gostguap_word_"
_WORD_TEMP_SUFFIX = ".docx"


def _cleanup_stale_word_temp_files(directory: Path) -> int:
    """Безопасно удалить осиротевшие временные копии ``.gostguap_word_*.docx``.

    Не трогает чужие файлы и молча пропускает занятые Word/другим процессом.
    """
    removed = 0
    if not directory.is_dir():
        return 0
    try:
        entries = list(directory.iterdir())
    except OSError:
        return 0
    for entry in entries:
        name = entry.name
        if not (
            name.startswith(_WORD_TEMP_PREFIX)
            and name.endswith(_WORD_TEMP_SUFFIX)
            and entry.is_file()
        ):
            continue
        try:
            entry.unlink(missing_ok=True)
            removed += 1
        except OSError:
            pass
    return removed


def postprocess_with_word(
    docx_path: Path,
    options: ReportOptions,
    *,
    pdf_output_path: Path | None = None,
    modify_docx: bool = True,
    timeout: float = DEFAULT_WORD_TIMEOUT,
    status_callback: Callable[[str], None] | None = None,
    _com_provider: Callable[[], tuple[Any, Any]] | None = None,
    _pid_lister: Callable[[], set[int]] | None = None,
    _pid_terminator: Callable[[int], bool] | None = None,
    _hwnd_pid_resolver: Callable[[int], int | None] | None = None,
) -> PostprocessResult:
    """Выполнить постобработку .docx через MS Word COM и опционально экспортировать PDF.

    Вызывать из фонового потока (использует CoInitialize / CoUninitialize).
    При превышении ``timeout`` принудительно завершает только порождённый PID
    скрытого Word и оставляет исходный ``.docx`` нетронутым.
    """
    docx_abs = Path(docx_path).resolve()
    if _com_provider is not None:
        pythoncom, win32_client = _com_provider()
    else:
        modules = _import_word_com_modules()
        if modules is None:
            raise RuntimeError("MS Word COM недоступен (pywin32 не установлен).")
        pythoncom, win32_client = modules

    pid_lister = _pid_lister if _pid_lister is not None else _list_hidden_word_pids
    pid_terminator = _pid_terminator if _pid_terminator is not None else _terminate_pid
    hwnd_resolver = (
        _hwnd_pid_resolver if _hwnd_pid_resolver is not None else _get_pid_from_hwnd
    )

    warnings: list[str] = []
    tables_split = 0
    toc_updated = False
    docx_committed = False
    exported_pdf: Path | None = None
    pdf_backend_used = "none"

    # Подчищаем осиротевшие временные копии от прошлых принудительных завершений
    _cleanup_stale_word_temp_files(docx_abs.parent)

    # При modify_docx=True работаем с временной копией, чтобы исходный .docx не пострадал при зависании
    work_docx = docx_abs
    temp_work_copy: Path | None = None
    if modify_docx and docx_abs.is_file():
        fd, tmp_name = tempfile.mkstemp(
            prefix=_WORD_TEMP_PREFIX,
            suffix=_WORD_TEMP_SUFFIX,
            dir=str(docx_abs.parent),
        )
        os.close(fd)
        temp_work_copy = Path(tmp_name)
        shutil.copy2(docx_abs, temp_work_copy)
        work_docx = temp_work_copy

    word = None
    doc = None
    target_pid_box: list[int | None] = [None]
    timed_out = threading.Event()
    timer: threading.Timer | None = None

    def _on_timeout() -> None:
        timed_out.set()
        pid = target_pid_box[0]
        if pid is not None:
            pid_terminator(pid)

    pythoncom.CoInitialize()
    try:
        if status_callback:
            status_callback("Запуск Microsoft Word в фоновом режиме...")
        pids_before = set(pid_lister())
        word = win32_client.DispatchEx("Word.Application")
        pids_after = set(pid_lister())
        target_pid_box[0] = _resolve_spawned_word_pid(
            word, pids_before, pids_after, hwnd_resolver
        )

        if timeout > 0:
            timer = threading.Timer(timeout, _on_timeout)
            timer.daemon = True
            timer.start()

        word.Visible = False
        word.DisplayAlerts = WD_ALERTS_NONE
        try:
            word.ScreenUpdating = False
        except Exception:  # noqa: BLE001
            pass

        if status_callback:
            status_callback(
                "Обновление полей и оглавления в MS Word..."
                if modify_docx
                else "Открытие документа в MS Word для экспорта PDF..."
            )
        doc = word.Documents.Open(
            str(work_docx),
            ConfirmConversions=False,
            ReadOnly=not modify_docx,
            AddToRecentFiles=False,
        )

        if modify_docx:
            toc_updated = _update_all_fields_and_toc(doc)

            if options.table_continuation:
                if status_callback:
                    status_callback("Проверка и разбиение переносимых таблиц по ГОСТ...")
                tables_split = _split_long_tables_in_word(doc, options, warnings)
                if tables_split > 0:
                    if status_callback:
                        status_callback("Повторное обновление полей и оглавления...")
                    if _update_all_fields_and_toc(doc):
                        toc_updated = True

            doc.Save()

            if timed_out.is_set():
                raise WordTimeoutError(
                    f"MS Word превысил таймаут ({timeout:g} с) и был принудительно завершён."
                )

            # Шаг 1 завершён: закрываем и атомарно фиксируем обновлённый .docx ДО экспорта PDF,
            # чтобы сбой или зависание SaveAs2(PDF) никогда не уничтожали обновлённые TOC/NUMPAGES.
            doc.Close(SaveChanges=False)
            doc = None

            if temp_work_copy is not None and temp_work_copy.is_file():
                os.replace(temp_work_copy, docx_abs)
                temp_work_copy = None
            docx_committed = True

        # Шаг 2: отдельный экспорт PDF (в ReadOnly-режиме из уже зафиксированного docx_abs)
        if pdf_output_path is not None:
            if status_callback:
                status_callback("Экспорт PDF для предпросмотра через MS Word...")
            pdf_abs = Path(pdf_output_path).resolve()
            pdf_abs.parent.mkdir(parents=True, exist_ok=True)
            try:
                if doc is None:
                    doc = word.Documents.Open(
                        str(docx_abs),
                        ConfirmConversions=False,
                        ReadOnly=True,
                        AddToRecentFiles=False,
                    )
                doc.SaveAs2(str(pdf_abs), FileFormat=WD_FORMAT_PDF)
                if timed_out.is_set():
                    raise WordTimeoutError(
                        f"MS Word превысил таймаут при экспорте PDF ({timeout:g} с)."
                    )
                exported_pdf = pdf_abs
                pdf_backend_used = "word"
            except WordTimeoutError as pdf_exc:
                if not docx_committed:
                    raise
                warnings.append(
                    f"Экспорт PDF через MS Word превысил таймаут ({pdf_exc}). "
                    "Обновлённый .docx успешно сохранён."
                )
            except Exception as pdf_exc:  # noqa: BLE001
                if timed_out.is_set():
                    if not docx_committed:
                        raise WordTimeoutError(
                            f"MS Word превысил таймаут ({timeout:g} с) и был принудительно завершён."
                        ) from pdf_exc
                    warnings.append(
                        f"Экспорт PDF через MS Word превысил таймаут ({timeout:g} с). "
                        "Обновлённый .docx успешно сохранён."
                    )
                elif not docx_committed:
                    raise
                else:
                    warnings.append(
                        f"Не удалось экспортировать PDF через MS Word ({pdf_exc}). "
                        "Обновлённый .docx успешно сохранён."
                    )
            finally:
                if doc is not None and not timed_out.is_set():
                    try:
                        doc.Close(SaveChanges=False)
                    except Exception:  # noqa: BLE001
                        pass
                    doc = None

        if timed_out.is_set() and not docx_committed:
            raise WordTimeoutError(
                f"MS Word превысил таймаут ({timeout:g} с) и был принудительно завершён."
            )

        if doc is not None and not timed_out.is_set():
            doc.Close(SaveChanges=False)
            doc = None

        if temp_work_copy is not None and temp_work_copy.is_file():
            os.replace(temp_work_copy, docx_abs)
            temp_work_copy = None
            docx_committed = True

        return PostprocessResult(
            docx_path=docx_abs,
            pdf_path=exported_pdf,
            backend_used="word",
            toc_updated=toc_updated,
            tables_split=tables_split,
            warnings=warnings,
            docx_updated=docx_committed,
            pdf_backend_used=pdf_backend_used,
        )
    except WordTimeoutError:
        raise
    except Exception as exc:
        if timed_out.is_set():
            raise WordTimeoutError(
                f"MS Word превысил таймаут ({timeout:g} с) и был принудительно завершён."
            ) from exc
        raise
    finally:
        if timer is not None:
            timer.cancel()
        if not timed_out.is_set():
            if doc is not None:
                try:
                    doc.Close(SaveChanges=False)
                except Exception:  # noqa: BLE001
                    pass
            if word is not None:
                try:
                    word.Quit()
                except Exception:  # noqa: BLE001
                    pass
        if temp_work_copy is not None:
            try:
                temp_work_copy.unlink(missing_ok=True)
            except OSError:
                pass
        _cleanup_stale_word_temp_files(docx_abs.parent)
        try:
            pythoncom.CoUninitialize()
        except Exception:  # noqa: BLE001
            pass


# ---------------------------------------------------------------------------
# Fallback: экспорт PDF через LibreOffice
# ---------------------------------------------------------------------------


def export_pdf_with_libreoffice(
    docx_path: Path,
    output_dir: Path,
    soffice_path: Path,
    *,
    timeout: int = DEFAULT_LIBREOFFICE_TIMEOUT,
) -> Path:
    """Конвертировать .docx в PDF через LibreOffice в headless-режиме."""
    docx_abs = Path(docx_path).resolve()
    out_dir = Path(output_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    cmd = [
        str(soffice_path),
        "--headless",
        "--norestore",
        "--convert-to",
        "pdf",
        "--outdir",
        str(out_dir),
        str(docx_abs),
    ]
    completed = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        timeout=timeout,
        creationflags=creationflags,
        check=False,
    )
    if completed.returncode != 0:
        err = (completed.stderr or completed.stdout or "").strip()
        raise RuntimeError(
            f"LibreOffice завершился с кодом {completed.returncode}"
            + (f": {err}" if err else ".")
        )

    expected_pdf = out_dir / f"{docx_abs.stem}.pdf"
    if not expected_pdf.is_file():
        raise RuntimeError(
            f"LibreOffice не создал PDF-файл: ожидался {expected_pdf.name}."
        )
    return expected_pdf


# ---------------------------------------------------------------------------
# Высокоуровневый оркестратор с мягким fallback
# ---------------------------------------------------------------------------


def postprocess_docx(
    docx_path: Path,
    options: ReportOptions,
    *,
    backend_status: OfficeBackendStatus | None = None,
    use_word_postprocess: bool = True,
    export_pdf: bool = True,
    pdf_output_dir: Path | None = None,
    word_timeout: float = DEFAULT_WORD_TIMEOUT,
    status_callback: Callable[[str], None] | None = None,
) -> PostprocessResult:
    """Выполнить опциональную постобработку .docx и/или экспорт PDF с мягким fallback.

    При сбое или таймауте MS Word COM исходный .docx остаётся нетронутым,
    в ``warnings`` добавляется предупреждение, и при наличии LibreOffice
    выполняется автоматический fallback на LibreOffice для генерации PDF.
    """
    docx_abs = Path(docx_path).resolve()
    status = backend_status if backend_status is not None else detect_office_backend()
    warnings: list[str] = []

    want_word = use_word_postprocess and status.word_available
    pdf_target: Path | None = None
    if export_pdf and pdf_output_dir is not None:
        pdf_target = Path(pdf_output_dir).resolve() / f"{docx_abs.stem}.pdf"

    # Ветка 1: MS Word COM (постобработка и/или PDF)
    word_result: PostprocessResult | None = None
    if want_word or (export_pdf and status.word_available and not status.libreoffice_available):
        if want_word:
            try:
                word_result = postprocess_with_word(
                    docx_abs,
                    options,
                    pdf_output_path=pdf_target if export_pdf else None,
                    timeout=word_timeout,
                    status_callback=status_callback,
                )
                if not export_pdf or word_result.pdf_path is not None:
                    return word_result
                warnings.extend(word_result.warnings)
            except WordTimeoutError as exc:
                warnings.append(
                    f"Превышен таймаут MS Word ({exc}). "
                    "Исходный .docx сохранён без изменений."
                )
            except Exception as exc:  # noqa: BLE001
                warnings.append(
                    f"Постобработка в MS Word не выполнена ({exc}). "
                    "Исходный .docx сохранён в автономном режиме."
                )
        elif export_pdf and pdf_target is not None:
            # Пользователь выключил постобработку Word, но хочет предпросмотр PDF и доступен только Word
            try:
                res = postprocess_with_word(
                    docx_abs,
                    options,
                    pdf_output_path=pdf_target,
                    modify_docx=False,
                    timeout=word_timeout,
                    status_callback=status_callback,
                )
                if res.pdf_path is not None:
                    return res
                warnings.extend(res.warnings)
            except WordTimeoutError as exc:
                warnings.append(
                    f"Превышен таймаут экспорта PDF через MS Word ({exc})."
                )
            except Exception as exc:  # noqa: BLE001
                warnings.append(f"Не удалось экспортировать PDF через MS Word ({exc}).")

    # Ветка 2: Fallback на LibreOffice для PDF (при наличии обновлённого .docx рендерим именно его)
    if export_pdf and pdf_output_dir is not None and status.libreoffice_path is not None:
        try:
            if status_callback:
                status_callback("Экспорт PDF для предпросмотра через LibreOffice...")
            pdf_path = export_pdf_with_libreoffice(
                docx_abs,
                Path(pdf_output_dir),
                status.libreoffice_path,
            )
            if word_result is not None and word_result.docx_updated:
                warnings.append(
                    "Предпросмотр PDF построен через LibreOffice поверх обновлённого .docx."
                )
                return PostprocessResult(
                    docx_path=docx_abs,
                    pdf_path=pdf_path,
                    backend_used="word",
                    toc_updated=word_result.toc_updated,
                    tables_split=word_result.tables_split,
                    warnings=warnings,
                    docx_updated=True,
                    pdf_backend_used="libreoffice",
                )
            return PostprocessResult(
                docx_path=docx_abs,
                pdf_path=pdf_path,
                backend_used="libreoffice",
                toc_updated=False,
                tables_split=0,
                warnings=warnings,
                docx_updated=False,
                pdf_backend_used="libreoffice",
            )
        except Exception as exc:  # noqa: BLE001
            warnings.append(f"Экспорт PDF через LibreOffice не удался ({exc}).")

    # Если Word успел обновить .docx, но PDF не удалось получить ни через Word, ни через LibreOffice
    if word_result is not None and word_result.docx_updated:
        if export_pdf and status.libreoffice_path is None:
            warnings.append(
                "Предпросмотр PDF недоступен: LibreOffice не найден. "
                "Итоговый .docx обновлён и готов к открытию."
            )
        return PostprocessResult(
            docx_path=docx_abs,
            pdf_path=None,
            backend_used="word",
            toc_updated=word_result.toc_updated,
            tables_split=word_result.tables_split,
            warnings=warnings,
            docx_updated=True,
            pdf_backend_used="none",
        )

    # Ветка 3: Автономный режим без офисных пакетов (или оба не сработали)
    return PostprocessResult(
        docx_path=docx_abs,
        pdf_path=None,
        backend_used="none",
        toc_updated=False,
        tables_split=0,
        warnings=warnings,
        docx_updated=False,
        pdf_backend_used="none",
    )
