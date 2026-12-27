"""Диалог настройки API нейросети (BYOK) в тёмной теме."""

from __future__ import annotations

from PySide6.QtCore import QThread, Signal
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSpinBox,
    QVBoxLayout,
    QWidget,
)

from core.ai_client import (
    AI_PROVIDER_PRESETS,
    AIConfig,
    AIConfigStore,
    get_provider_preset,
    is_dpapi_available,
    normalize_provider_preset_key,
    test_connection,
)
from ui.theme import set_badge_style


class ConnectionTestWorker(QThread):
    """Фоновая проверка подключения к API без блокировки UI."""

    finished_result = Signal(bool, str)

    def __init__(self, config: AIConfig, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._config = config

    def run(self) -> None:
        ok, message = test_connection(self._config)
        self.finished_result.emit(ok, message)


class AISettingsDialog(QDialog):
    """Окно настройки провайдера, модели и API-ключа (BYOK)."""

    def __init__(
        self,
        store: AIConfigStore | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Настройки API нейросети (BYOK)")
        self.setMinimumWidth(560)
        self._store = store or AIConfigStore()
        self._config: AIConfig = self._store.load()
        self._test_worker: ConnectionTestWorker | None = None
        self._loading = False
        self._applying_preset = False
        self._build_ui()
        self._populate_from_config(self._config)

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(16, 16, 16, 16)
        root.setSpacing(12)

        intro = QLabel(
            "Подключение к API опционально: без ключа приложение работает полностью офлайн. "
            "Ключ хранится только в вашем профиле Windows и никогда не попадает в проекты .gostrep."
        )
        intro.setObjectName("MutedLabel")
        intro.setWordWrap(True)
        root.addWidget(intro)

        form = QFormLayout()
        form.setSpacing(10)

        self.provider_combo = QComboBox()
        for preset in AI_PROVIDER_PRESETS:
            self.provider_combo.addItem(preset.label, preset.key)
        self.provider_combo.currentIndexChanged.connect(self._on_provider_changed)
        form.addRow("Провайдер:", self.provider_combo)

        self.base_url_edit = QLineEdit()
        self.base_url_edit.setPlaceholderText("https://api.openai.com/v1")
        self.base_url_edit.textChanged.connect(self._on_base_url_changed)
        form.addRow("Base URL:", self.base_url_edit)

        self.model_edit = QLineEdit()
        self.model_edit.setPlaceholderText("Например: gemini-2.5-flash или gpt-4o-mini")
        form.addRow("Модель:", self.model_edit)

        key_row = QHBoxLayout()
        key_row.setSpacing(6)
        self.api_key_edit = QLineEdit()
        self.api_key_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.api_key_edit.setPlaceholderText("Вставьте API-ключ (необязательно для Ollama/LM Studio)")
        self.toggle_key_btn = QPushButton("Показать")
        self.toggle_key_btn.setCheckable(True)
        self.toggle_key_btn.toggled.connect(self._on_toggle_key_visibility)
        self.clear_key_btn = QPushButton("Очистить ключ")
        self.clear_key_btn.clicked.connect(self._on_clear_key)
        key_row.addWidget(self.api_key_edit, 1)
        key_row.addWidget(self.toggle_key_btn)
        key_row.addWidget(self.clear_key_btn)
        form.addRow("API-ключ:", key_row)

        params_row = QHBoxLayout()
        params_row.setSpacing(12)
        self.temperature_spin = QDoubleSpinBox()
        self.temperature_spin.setRange(0.0, 2.0)
        self.temperature_spin.setSingleStep(0.1)
        self.temperature_spin.setDecimals(2)
        self.temperature_spin.setValue(0.2)

        self.timeout_spin = QSpinBox()
        self.timeout_spin.setRange(15, 600)
        self.timeout_spin.setSingleStep(15)
        self.timeout_spin.setSuffix(" с")
        self.timeout_spin.setValue(120)

        params_row.addWidget(QLabel("Temperature:"))
        params_row.addWidget(self.temperature_spin)
        params_row.addSpacing(12)
        params_row.addWidget(QLabel("Таймаут:"))
        params_row.addWidget(self.timeout_spin)
        params_row.addStretch(1)
        form.addRow("Параметры:", params_row)

        root.addLayout(form)

        storage_text = (
            f"Шифрование: Windows DPAPI · файл: {self._store.path}"
            if is_dpapi_available()
            else f"Внимание: Windows DPAPI недоступен на этой ОС · файл: {self._store.path}"
        )
        self.storage_hint = QLabel(storage_text)
        self.storage_hint.setObjectName("MutedLabel")
        self.storage_hint.setWordWrap(True)
        root.addWidget(self.storage_hint)

        # Строка проверки подключения
        test_row = QHBoxLayout()
        test_row.setSpacing(8)
        self.test_btn = QPushButton("Проверить подключение")
        self.test_btn.clicked.connect(self._on_test_connection)
        self.status_badge = QLabel("Не проверялось")
        self.status_badge.setWordWrap(True)
        set_badge_style(self.status_badge, "neutral")
        test_row.addWidget(self.test_btn)
        test_row.addWidget(self.status_badge, 1)
        root.addLayout(test_row)

        # Кнопки диалога
        btn_row = QHBoxLayout()
        btn_row.addStretch(1)
        self.cancel_btn = QPushButton("Отмена")
        self.cancel_btn.clicked.connect(self.reject)
        self.save_btn = QPushButton("Сохранить")
        self.save_btn.setProperty("variant", "primary")
        self.save_btn.clicked.connect(self._on_save)
        btn_row.addWidget(self.cancel_btn)
        btn_row.addWidget(self.save_btn)
        root.addLayout(btn_row)

    def _populate_from_config(self, cfg: AIConfig) -> None:
        self._loading = True
        try:
            preset_key = normalize_provider_preset_key(cfg.provider_preset)
            idx = self.provider_combo.findData(preset_key)
            if idx < 0:
                idx = self.provider_combo.findData("custom")
            if idx >= 0:
                self.provider_combo.setCurrentIndex(idx)
            self.base_url_edit.setText(cfg.base_url)
            self.model_edit.setText(cfg.model)
            self.api_key_edit.setText(cfg.api_key)
            self.temperature_spin.setValue(cfg.temperature)
            self.timeout_spin.setValue(cfg.timeout_sec)
        finally:
            self._loading = False

    def _on_provider_changed(self, _index: int) -> None:
        if self._loading:
            return
        key = str(self.provider_combo.currentData() or "custom")
        preset = get_provider_preset(key)
        self._applying_preset = True
        try:
            if preset.base_url:
                self.base_url_edit.setText(preset.base_url)
            if preset.default_model:
                self.model_edit.setText(preset.default_model)
        finally:
            self._applying_preset = False
        set_badge_style(self.status_badge, "neutral", "Не проверялось")

    def _on_base_url_changed(self, new_text: str) -> None:
        if self._loading or self._applying_preset:
            return
        stripped = new_text.strip()
        current_key = str(self.provider_combo.currentData() or "custom")
        if current_key == "custom":
            for p in AI_PROVIDER_PRESETS:
                if p.base_url and stripped == p.base_url.strip():
                    p_idx = self.provider_combo.findData(p.key)
                    if p_idx >= 0:
                        self.provider_combo.blockSignals(True)
                        try:
                            self.provider_combo.setCurrentIndex(p_idx)
                        finally:
                            self.provider_combo.blockSignals(False)
                    break
            return
        preset = get_provider_preset(current_key)
        if stripped != (preset.base_url or "").strip():
            # Если пользователь ввёл адрес другого известного пресета — выбираем его.
            target_key = "custom"
            for p in AI_PROVIDER_PRESETS:
                if p.base_url and stripped == p.base_url.strip():
                    target_key = p.key
                    break
            target_idx = self.provider_combo.findData(target_key)
            if target_idx >= 0:
                self.provider_combo.blockSignals(True)
                try:
                    self.provider_combo.setCurrentIndex(target_idx)
                finally:
                    self.provider_combo.blockSignals(False)

    def _on_toggle_key_visibility(self, checked: bool) -> None:
        self.api_key_edit.setEchoMode(
            QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password
        )
        self.toggle_key_btn.setText("Скрыть" if checked else "Показать")

    def _on_clear_key(self) -> None:
        self.api_key_edit.clear()
        set_badge_style(self.status_badge, "neutral", "Ключ очищен (нажмите «Сохранить»)")

    def current_config(self) -> AIConfig:
        return AIConfig(
            provider_preset=str(self.provider_combo.currentData() or "custom"),
            base_url=self.base_url_edit.text().strip(),
            model=self.model_edit.text().strip(),
            api_key=self.api_key_edit.text().strip(),
            temperature=round(float(self.temperature_spin.value()), 2),
            timeout_sec=int(self.timeout_spin.value()),
        )

    def _on_test_connection(self) -> None:
        if self._test_worker is not None and self._test_worker.isRunning():
            return
        cfg = self.current_config()
        self.test_btn.setEnabled(False)
        set_badge_style(self.status_badge, "neutral", "Проверка подключения...")
        worker = ConnectionTestWorker(cfg, parent=self)
        worker.finished_result.connect(self._on_test_finished)
        worker.finished.connect(worker.deleteLater)
        self._test_worker = worker
        worker.start()

    def _on_test_finished(self, ok: bool, message: str) -> None:
        self.test_btn.setEnabled(True)
        self._test_worker = None
        set_badge_style(self.status_badge, "ok" if ok else "error", message)

    def _on_save(self) -> None:
        cfg = self.current_config()
        try:
            self._store.save(cfg)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(
                self,
                "Ошибка сохранения настроек AI",
                f"Не удалось сохранить конфигурацию:\n{exc}",
            )
            return
        self._config = cfg
        self.accept()

    def saved_config(self) -> AIConfig:
        return self._config

    def closeEvent(self, event) -> None:  # noqa: ANN001
        if self._test_worker is not None and self._test_worker.isRunning():
            self._test_worker.quit()
            self._test_worker.wait(1500)
        super().closeEvent(event)
