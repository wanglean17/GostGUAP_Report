"""Диалог автономного PDF-экстрактора методичек (Markdown + картинки и PDF -> DOCX)."""

from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, QThread, QTimer, QUrl, Signal
from PySide6.QtGui import QCloseEvent, QDesktopServices, QFont, QIcon, QPixmap
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QSplitter,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from core.pdf_extractor import (
    DEFAULT_SCAN_RENDER_DPI,
    PdfDocxResult,
    PdfMarkdownResult,
    convert_pdf_to_docx,
    extract_pdf_to_markdown,
    get_pdf_page_count,
    is_pdf2docx_available,
    parse_page_range,
    render_scan_pages_to_png,
    save_markdown_and_images,
)
from ui.theme import set_badge_style, theme_colors


class MarkdownExtractWorker(QThread):
    """Фоновое извлечение Markdown, таблиц и изображений из PDF."""

    progress = Signal(int, int, str)
    finished_ok = Signal(object)
    failed = Signal(str)

    def __init__(
        self,
        pdf_path: Path,
        pages_spec: str,
        strip_headers_footers: bool,
        extract_media: bool,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._pdf_path = pdf_path
        self._pages_spec = pages_spec
        self._strip_headers_footers = strip_headers_footers
        self._extract_media = extract_media

    def run(self) -> None:
        try:
            result = extract_pdf_to_markdown(
                self._pdf_path,
                pages=self._pages_spec,
                strip_headers_footers=self._strip_headers_footers,
                extract_tables=self._extract_media,
                extract_images=self._extract_media,
                progress_callback=self.progress.emit,
            )
            self.finished_ok.emit(result)
        except Exception as exc:  # noqa: BLE001
            self.failed.emit(str(exc))


class PdfToDocxWorker(QThread):
    """Фоновая конвертация PDF -> DOCX."""

    progress = Signal(int, int, str)
    finished_ok = Signal(object)
    failed = Signal(str)

    def __init__(
        self,
        pdf_path: Path,
        output_path: Path,
        pages_spec: str,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._pdf_path = pdf_path
        self._output_path = output_path
        self._pages_spec = pages_spec

    def run(self) -> None:
        try:
            result = convert_pdf_to_docx(
                self._pdf_path,
                self._output_path,
                pages=self._pages_spec,
                progress_callback=self.progress.emit,
            )
            self.finished_ok.emit(result)
        except Exception as exc:  # noqa: BLE001
            self.failed.emit(str(exc))


class PdfExtractorDialog(QDialog):
    """Диалог «PDF-методичка»: извлечение Markdown + картинки и конвертер PDF -> DOCX."""

    send_to_prompt_requested = Signal(str)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("PDF-методичка: Markdown и конвертер DOCX — GostGUAP Report")
        self.setWindowFlags(
            self.windowFlags()
            | Qt.WindowType.WindowMinimizeButtonHint
            | Qt.WindowType.WindowMaximizeButtonHint
        )
        self.resize(960, 680)
        self.setMinimumSize(760, 520)

        self._pdf_path: Path | None = None
        self._total_pages: int = 0
        self._md_result: PdfMarkdownResult | None = None
        self._docx_result: PdfDocxResult | None = None
        self._md_worker: MarkdownExtractWorker | None = None
        self._docx_worker: PdfToDocxWorker | None = None
        self._md_busy: bool = False
        self._docx_busy: bool = False

        self._build_ui()
        self._update_controls_state()

    # ------------------------------------------------------------------
    # Построение интерфейса
    # ------------------------------------------------------------------

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(14, 14, 14, 14)
        root.setSpacing(10)

        # Верхний блок: выбор PDF и диапазон страниц
        top_card = QFrame()
        top_card.setObjectName("SlotCard")
        top_layout = QVBoxLayout(top_card)
        top_layout.setContentsMargins(12, 10, 12, 10)
        top_layout.setSpacing(8)

        file_row = QHBoxLayout()
        file_row.setSpacing(8)
        self.choose_pdf_btn = QPushButton("Выбрать PDF...")
        self.choose_pdf_btn.setProperty("variant", "primary")
        self.choose_pdf_btn.clicked.connect(self._on_choose_pdf)

        self.pdf_path_label = QLabel("Файл PDF не выбран")
        self.pdf_path_label.setObjectName("MutedLabel")
        self.pdf_path_label.setWordWrap(False)

        self.page_count_badge = QLabel("0 стр.")
        set_badge_style(self.page_count_badge, "neutral")

        file_row.addWidget(self.choose_pdf_btn)
        file_row.addWidget(self.pdf_path_label, 1)
        file_row.addWidget(self.page_count_badge)
        top_layout.addLayout(file_row)

        pages_row = QHBoxLayout()
        pages_row.setSpacing(8)
        pages_lbl = QLabel("Страницы:")
        self.pages_edit = QLineEdit()
        self.pages_edit.setPlaceholderText("Все (или например: 1-3, 14)")
        self.pages_edit.textChanged.connect(self._validate_pages_input)

        self.pages_validation_label = QLabel("Будут обработаны все страницы")
        self.pages_validation_label.setObjectName("MutedLabel")

        pages_row.addWidget(pages_lbl)
        pages_row.addWidget(self.pages_edit, 1)
        pages_row.addWidget(self.pages_validation_label)
        top_layout.addLayout(pages_row)

        root.addWidget(top_card)

        # Вкладки режимов
        self.mode_tabs = QTabWidget()
        self.mode_tabs.addTab(
            self._build_markdown_tab(), "Методичка → Markdown + картинки"
        )
        self.mode_tabs.addTab(
            self._build_docx_tab(), "Конвертер PDF → DOCX"
        )
        root.addWidget(self.mode_tabs, 1)

    def _build_markdown_tab(self) -> QWidget:
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(8)

        opts_row = QHBoxLayout()
        opts_row.setSpacing(12)
        self.strip_headers_check = QCheckBox("Убирать колонтитулы и номера страниц")
        self.strip_headers_check.setChecked(True)
        self.extract_media_check = QCheckBox("Извлекать картинки и таблицы")
        self.extract_media_check.setChecked(True)

        self.extract_md_btn = QPushButton("Извлечь Markdown")
        self.extract_md_btn.setProperty("variant", "primary")
        self.extract_md_btn.clicked.connect(self.start_markdown_extraction)

        opts_row.addWidget(self.strip_headers_check)
        opts_row.addWidget(self.extract_media_check)
        opts_row.addStretch(1)
        opts_row.addWidget(self.extract_md_btn)
        layout.addLayout(opts_row)

        prog_row = QHBoxLayout()
        prog_row.setSpacing(8)
        self.md_progress_bar = QProgressBar()
        self.md_progress_bar.setRange(0, 100)
        self.md_progress_bar.setValue(0)
        self.md_progress_bar.setVisible(False)
        self.md_status_label = QLabel("Выберите PDF и нажмите «Извлечь Markdown».")
        self.md_status_label.setObjectName("MutedLabel")
        prog_row.addWidget(self.md_progress_bar, 1)
        prog_row.addWidget(self.md_status_label, 2)
        layout.addLayout(prog_row)

        # Плашка предупреждения о сканах
        self.scan_warning_frame = QFrame()
        self.scan_warning_frame.setObjectName("SlotCard")
        scan_row = QHBoxLayout(self.scan_warning_frame)
        scan_row.setContentsMargins(10, 8, 10, 8)
        scan_row.setSpacing(8)
        self.scan_warning_label = QLabel("")
        self.scan_warning_label.setWordWrap(True)
        set_badge_style(self.scan_warning_label, "warning")
        self.save_scans_btn = QPushButton("Сохранить страницы-сканы в PNG...")
        self.save_scans_btn.clicked.connect(self._on_save_scan_pages)
        scan_row.addWidget(self.scan_warning_label, 1)
        scan_row.addWidget(self.save_scans_btn)
        self.scan_warning_frame.setVisible(False)
        layout.addWidget(self.scan_warning_frame)

        # Предпросмотр Markdown + список картинок
        splitter = QSplitter(Qt.Orientation.Horizontal)

        md_box = QWidget()
        md_box_layout = QVBoxLayout(md_box)
        md_box_layout.setContentsMargins(0, 0, 4, 0)
        md_box_layout.setSpacing(4)
        md_title = QLabel("Очищенный Markdown (можно отредактировать перед отправкой)")
        md_title.setObjectName("SectionHint")
        self.markdown_preview = QPlainTextEdit()
        mono = QFont("Consolas", 10)
        mono.setStyleHint(QFont.StyleHint.Monospace)
        self.markdown_preview.setFont(mono)
        self.markdown_preview.setPlaceholderText(
            "Здесь появится очищенный текст методички в формате Markdown..."
        )
        self.markdown_preview.textChanged.connect(self._update_controls_state)
        md_box_layout.addWidget(md_title)
        md_box_layout.addWidget(self.markdown_preview, 1)
        splitter.addWidget(md_box)

        img_box = QWidget()
        img_box_layout = QVBoxLayout(img_box)
        img_box_layout.setContentsMargins(4, 0, 0, 0)
        img_box_layout.setSpacing(4)
        self.images_header_label = QLabel("Извлечённые картинки (0)")
        self.images_header_label.setObjectName("SectionHint")
        self.images_list = QListWidget()
        self.images_list.setIconSize(self.images_list.iconSize().expandedTo(
            QPixmap(48, 48).size()
        ))
        img_box_layout.addWidget(self.images_header_label)
        img_box_layout.addWidget(self.images_list, 1)
        splitter.addWidget(img_box)

        splitter.setSizes([640, 260])
        layout.addWidget(splitter, 1)

        # Кнопки действий
        actions_row = QHBoxLayout()
        actions_row.setSpacing(8)
        self.copy_md_btn = QPushButton("Копировать Markdown")
        self.copy_md_btn.clicked.connect(self._on_copy_markdown)

        self.save_md_btn = QPushButton("Сохранить Markdown и картинки...")
        self.save_md_btn.clicked.connect(self._on_save_markdown_and_images)

        self.send_to_prompt_btn = QPushButton("Отправить в Промт для ИИ (вкладка 5)")
        self.send_to_prompt_btn.setProperty("variant", "primary")
        self.send_to_prompt_btn.clicked.connect(self._on_send_to_prompt)

        actions_row.addWidget(self.copy_md_btn)
        actions_row.addWidget(self.save_md_btn)
        actions_row.addStretch(1)
        actions_row.addWidget(self.send_to_prompt_btn)
        layout.addLayout(actions_row)

        return tab

    def _build_docx_tab(self) -> QWidget:
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(10)

        engine_name = (
            "pdf2docx (с резервным движком PyMuPDF + python-docx)"
            if is_pdf2docx_available()
            else "PyMuPDF + python-docx (нативный)"
        )
        hint = QLabel(
            "Конвертирует выбранные страницы PDF в редактируемый документ Word (.docx) "
            f"полностью офлайн.\nДвижок: {engine_name}."
        )
        hint.setObjectName("SectionHint")
        hint.setWordWrap(True)
        layout.addWidget(hint)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.save_docx_btn = QPushButton("Сохранить .docx...")
        self.save_docx_btn.setProperty("variant", "primary")
        self.save_docx_btn.clicked.connect(self._on_choose_and_convert_docx)

        self.open_docx_btn = QPushButton("Открыть готовый файл")
        self.open_docx_btn.setEnabled(False)
        self.open_docx_btn.clicked.connect(self._on_open_docx)

        btn_row.addWidget(self.save_docx_btn)
        btn_row.addWidget(self.open_docx_btn)
        btn_row.addStretch(1)
        layout.addLayout(btn_row)

        self.docx_progress_bar = QProgressBar()
        self.docx_progress_bar.setRange(0, 100)
        self.docx_progress_bar.setValue(0)
        self.docx_progress_bar.setVisible(False)
        layout.addWidget(self.docx_progress_bar)

        self.docx_status_label = QLabel("Выберите PDF и нажмите «Сохранить .docx...».")
        self.docx_status_label.setObjectName("MutedLabel")
        layout.addWidget(self.docx_status_label)

        self.docx_log_edit = QPlainTextEdit()
        self.docx_log_edit.setReadOnly(True)
        self.docx_log_edit.setPlaceholderText("Здесь появится отчёт о конвертации PDF → DOCX...")
        layout.addWidget(self.docx_log_edit, 1)

        return tab

    # ------------------------------------------------------------------
    # Выбор PDF и валидация страниц
    # ------------------------------------------------------------------

    def _on_choose_pdf(self) -> None:
        path_str, _ = QFileDialog.getOpenFileName(
            self,
            "Выбрать PDF-методичку",
            str(self._pdf_path.parent) if self._pdf_path else "",
            "PDF-документы (*.pdf);;Все файлы (*.*)",
        )
        if not path_str:
            return
        self.set_pdf_path(path_str)

    def set_pdf_path(self, pdf_path: Path | str) -> bool:
        """Установить PDF-файл, прочитать число страниц и обновить интерфейс."""
        p = Path(pdf_path)
        try:
            total = get_pdf_page_count(p)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Ошибка открытия PDF", str(exc))
            return False

        self._pdf_path = p
        self._total_pages = total
        self._md_result = None
        self._docx_result = None
        self.pdf_path_label.setText(p.name)
        self.pdf_path_label.setToolTip(str(p))
        set_badge_style(self.page_count_badge, "ok", f"{total} стр.")
        self.markdown_preview.clear()
        self.images_list.clear()
        self.images_header_label.setText("Извлечённые картинки (0)")
        self.scan_warning_frame.setVisible(False)
        self.open_docx_btn.setEnabled(False)
        self.md_status_label.setText("Файл загружен. Нажмите «Извлечь Markdown».")
        self.docx_status_label.setText("Файл загружен. Нажмите «Сохранить .docx...».")
        self._validate_pages_input()
        self._update_controls_state()
        return True

    def _validate_pages_input(self) -> bool:
        if self._total_pages <= 0:
            self.pages_validation_label.setText("Сначала выберите PDF")
            self.pages_validation_label.setStyleSheet("")
            return False
        spec = self.pages_edit.text().strip()
        try:
            indices = parse_page_range(spec, self._total_pages)
        except ValueError as exc:
            self.pages_validation_label.setText(str(exc))
            self.pages_validation_label.setStyleSheet(f"color: {theme_colors()['text_error']};")
            self._update_controls_state()
            return False

        if not spec:
            self.pages_validation_label.setText(
                f"Все страницы ({self._total_pages})"
            )
        else:
            self.pages_validation_label.setText(f"Выбрано страниц: {len(indices)}")
        self.pages_validation_label.setStyleSheet(f"color: {theme_colors()['text_ok']};")
        self._update_controls_state()
        return True

    def _is_pages_valid(self) -> bool:
        if self._total_pages <= 0:
            return False
        try:
            parse_page_range(self.pages_edit.text(), self._total_pages)
            return True
        except ValueError:
            return False

    def _is_busy(self) -> bool:
        md_busy = self._md_busy or (
            self._md_worker is not None and self._md_worker.isRunning()
        )
        docx_busy = self._docx_busy or (
            self._docx_worker is not None and self._docx_worker.isRunning()
        )
        return md_busy or docx_busy

    def _update_controls_state(self) -> None:
        has_pdf = self._pdf_path is not None and self._total_pages > 0
        pages_ok = has_pdf and self._is_pages_valid()
        busy = self._is_busy()
        has_md = bool(self.markdown_preview.toPlainText().strip())
        has_exportable = has_md or (
            self._md_result is not None and bool(self._md_result.images)
        )

        self.choose_pdf_btn.setEnabled(not busy)
        self.pages_edit.setEnabled(has_pdf and not busy)
        self.extract_md_btn.setEnabled(pages_ok and not busy)
        self.save_docx_btn.setEnabled(pages_ok and not busy)
        self.copy_md_btn.setEnabled(has_md and not busy)
        self.save_md_btn.setEnabled(has_exportable and not busy)
        self.send_to_prompt_btn.setEnabled(has_md and not busy)
        self.open_docx_btn.setEnabled(
            self._docx_result is not None
            and self._docx_result.docx_path.is_file()
            and not busy
        )
        for btn in (self.copy_md_btn, self.save_md_btn, self.send_to_prompt_btn):
            btn.update()

    # ------------------------------------------------------------------
    # Вкладка 1: Методичка -> Markdown + картинки
    # ------------------------------------------------------------------

    def start_markdown_extraction(self) -> None:
        if self._pdf_path is None or not self._validate_pages_input() or self._is_busy():
            return

        self.md_progress_bar.setVisible(True)
        self.md_progress_bar.setRange(0, 0)
        self.md_status_label.setText("Извлечение текста, таблиц и картинок...")
        self.scan_warning_frame.setVisible(False)

        self._md_busy = True
        self._md_worker = MarkdownExtractWorker(
            pdf_path=self._pdf_path,
            pages_spec=self.pages_edit.text().strip(),
            strip_headers_footers=self.strip_headers_check.isChecked(),
            extract_media=self.extract_media_check.isChecked(),
            parent=self,
        )
        self._md_worker.progress.connect(self._on_md_progress)
        self._md_worker.finished_ok.connect(self._on_md_finished)
        self._md_worker.failed.connect(self._on_md_failed)
        self._md_worker.finished.connect(self._on_md_worker_cleanup)
        self._md_worker.start()
        self._update_controls_state()

    def _on_md_progress(self, current: int, total: int, message: str) -> None:
        if total > 0:
            self.md_progress_bar.setRange(0, total)
            self.md_progress_bar.setValue(min(current, total))
        self.md_status_label.setText(message)

    def _on_md_finished(self, result: PdfMarkdownResult) -> None:
        self._md_busy = False
        self._md_result = result
        self.md_progress_bar.setVisible(False)
        self.markdown_preview.setPlainText(result.markdown)

        self.images_list.clear()
        for img in result.images:
            item = QListWidgetItem(
                f"{img.filename}\nстр. {img.page_number} • {img.width}×{img.height} px"
            )
            pix = QPixmap()
            if pix.loadFromData(img.png_bytes, "PNG"):
                item.setIcon(QIcon(pix.scaled(
                    48,
                    48,
                    Qt.AspectRatioMode.KeepAspectRatio,
                    Qt.TransformationMode.SmoothTransformation,
                )))
            self.images_list.addItem(item)
        self.images_header_label.setText(f"Извлечённые картинки ({len(result.images)})")

        if result.scan_pages:
            pages_str = ", ".join(str(p) for p in result.scan_pages)
            self.scan_warning_label.setText(
                f"Обнаружены страницы-сканы без текста: стр. {pages_str}."
            )
            self.scan_warning_frame.setVisible(True)
        else:
            self.scan_warning_frame.setVisible(False)

        self.md_status_label.setText(
            f"Готово: обработано стр. {len(result.processed_pages)}, "
            f"таблиц: {result.tables_count}, картинок: {len(result.images)}."
        )
        # Поток может завершаться миллисекундой позже сигнала finished_ok — явно активируем кнопки
        has_md = bool(self.markdown_preview.toPlainText().strip())
        has_exportable = has_md or bool(result.images)
        self.copy_md_btn.setEnabled(has_md)
        self.save_md_btn.setEnabled(has_exportable)
        self.send_to_prompt_btn.setEnabled(has_md)
        self._update_controls_state()

    def _on_md_failed(self, error_text: str) -> None:
        self._md_busy = False
        self.md_progress_bar.setVisible(False)
        self.md_status_label.setText(f"Ошибка: {error_text}")
        QMessageBox.critical(self, "Ошибка извлечения PDF", error_text)
        self._update_controls_state()

    def _on_md_worker_cleanup(self) -> None:
        self._md_busy = False
        self._md_worker = None
        self._update_controls_state()

    def _on_copy_markdown(self) -> None:
        text = self.markdown_preview.toPlainText()
        if not text.strip():
            return
        clipboard = QApplication.clipboard()
        if clipboard is not None:
            clipboard.setText(text)
        self.copy_md_btn.setText("Скопировано ✓")
        QTimer.singleShot(2000, lambda: self.copy_md_btn.setText("Копировать Markdown"))

    def _on_send_to_prompt(self) -> None:
        text = self.markdown_preview.toPlainText().strip()
        if not text:
            return
        self.send_to_prompt_requested.emit(text)

    def _on_save_markdown_and_images(self) -> None:
        text = self.markdown_preview.toPlainText()
        if not text.strip():
            return
        default_name = f"{self._pdf_path.stem}.md" if self._pdf_path else "methodology.md"
        default_path = (
            str(self._pdf_path.parent / default_name) if self._pdf_path else default_name
        )
        path_str, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить Markdown и картинки",
            default_path,
            "Markdown (*.md);;Текстовый файл (*.txt)",
        )
        if not path_str:
            return

        result = self._md_result or PdfMarkdownResult(markdown=text)
        # Учитываем возможные ручные правки пользователя в превью
        export_result = PdfMarkdownResult(
            markdown=text,
            images=list(result.images),
            total_pages=result.total_pages,
            processed_pages=list(result.processed_pages),
            scan_pages=list(result.scan_pages),
            tables_count=result.tables_count,
            warnings=list(result.warnings),
        )
        try:
            saved_md, images_dir = save_markdown_and_images(export_result, path_str)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Ошибка сохранения", str(exc))
            return

        msg = f"Markdown сохранён:\n{saved_md}"
        if images_dir is not None:
            msg += f"\n\nКартинки ({len(export_result.images)} шт.) сохранены в:\n{images_dir}"
        QMessageBox.information(self, "Сохранено", msg)

    def _on_save_scan_pages(self) -> None:
        if self._pdf_path is None or self._md_result is None or not self._md_result.scan_pages:
            return
        out_dir = QFileDialog.getExistingDirectory(
            self,
            "Выберите папку для сохранения страниц-сканов в PNG (200 DPI)",
            str(self._pdf_path.parent),
        )
        if not out_dir:
            return
        try:
            saved = render_scan_pages_to_png(
                self._pdf_path,
                self._md_result.scan_pages,
                out_dir,
                dpi=DEFAULT_SCAN_RENDER_DPI,
            )
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "Ошибка рендера сканов", str(exc))
            return

        QMessageBox.information(
            self,
            "Страницы-сканы сохранены",
            f"Сохранено PNG-файлов: {len(saved)} (200 DPI)\nПапка: {out_dir}",
        )

    # ------------------------------------------------------------------
    # Вкладка 2: Конвертер PDF -> DOCX
    # ------------------------------------------------------------------

    def _on_choose_and_convert_docx(self) -> None:
        if self._pdf_path is None or not self._validate_pages_input() or self._is_busy():
            return
        default_path = str(self._pdf_path.with_suffix(".docx"))
        path_str, _ = QFileDialog.getSaveFileName(
            self,
            "Сохранить конвертированный .docx",
            default_path,
            "Документ Word (*.docx)",
        )
        if not path_str:
            return
        out_path = Path(path_str)
        if out_path.suffix.lower() != ".docx":
            out_path = out_path.with_suffix(".docx")
        self.start_docx_conversion(out_path)

    def start_docx_conversion(self, output_path: Path | str) -> None:
        """Запустить фоновую конвертацию текущего PDF в ``output_path``."""
        if self._pdf_path is None or not self._validate_pages_input() or self._is_busy():
            return

        self.docx_progress_bar.setVisible(True)
        self.docx_progress_bar.setRange(0, 0)
        self.docx_status_label.setText("Конвертация PDF → DOCX...")
        self.docx_log_edit.clear()

        self._docx_busy = True
        self._docx_worker = PdfToDocxWorker(
            pdf_path=self._pdf_path,
            output_path=Path(output_path),
            pages_spec=self.pages_edit.text().strip(),
            parent=self,
        )
        self._docx_worker.progress.connect(self._on_docx_progress)
        self._docx_worker.finished_ok.connect(self._on_docx_finished)
        self._docx_worker.failed.connect(self._on_docx_failed)
        self._docx_worker.finished.connect(self._on_docx_worker_cleanup)
        self._docx_worker.start()
        self._update_controls_state()

    def _on_docx_progress(self, current: int, total: int, message: str) -> None:
        if total > 0:
            self.docx_progress_bar.setRange(0, total)
            self.docx_progress_bar.setValue(min(current, total))
        self.docx_status_label.setText(message)

    def _on_docx_finished(self, result: PdfDocxResult) -> None:
        self._docx_busy = False
        self._docx_result = result
        self.docx_progress_bar.setVisible(False)
        self.docx_status_label.setText(
            f"Готово: сохранено в {result.docx_path.name} ({len(result.processed_pages)} стр.)"
        )
        lines = [
            f"Файл: {result.docx_path}",
            f"Обработано страниц: {len(result.processed_pages)} из {result.total_pages}",
            f"Движок: {result.engine}",
        ]
        if result.warnings:
            lines.append("")
            lines.append("Предупреждения:")
            for w in result.warnings:
                lines.append(f"• {w}")
        self.docx_log_edit.setPlainText("\n".join(lines))
        self._update_controls_state()

    def _on_docx_failed(self, error_text: str) -> None:
        self._docx_busy = False
        self.docx_progress_bar.setVisible(False)
        self.docx_status_label.setText(f"Ошибка конвертации: {error_text}")
        self.docx_log_edit.setPlainText(f"Ошибка: {error_text}")
        QMessageBox.critical(self, "Ошибка конвертации PDF → DOCX", error_text)
        self._update_controls_state()

    def _on_docx_worker_cleanup(self) -> None:
        self._docx_busy = False
        self._docx_worker = None
        self._update_controls_state()

    def _on_open_docx(self) -> None:
        if self._docx_result is None or not self._docx_result.docx_path.is_file():
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(self._docx_result.docx_path)))

    # ------------------------------------------------------------------
    # Закрытие диалога без утечки потоков
    # ------------------------------------------------------------------

    def closeEvent(self, event: QCloseEvent) -> None:  # noqa: N802
        for worker in (self._md_worker, self._docx_worker):
            if worker is not None and worker.isRunning():
                worker.wait(5000)
        super().closeEvent(event)
