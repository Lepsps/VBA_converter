"""Диалог настроек: API-ключ Gemini, модель, папка сохранения результата."""
from __future__ import annotations

from PyQt6.QtWidgets import (
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLineEdit,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from config import AVAILABLE_MODELS, AppConfig
from desktop_utils import get_desktop_dir


class SettingsDialog(QDialog):
    def __init__(self, config: AppConfig, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Настройки")
        self.setMinimumWidth(420)
        self._config = config

        self.api_key_edit = QLineEdit(config.api_key)
        self.api_key_edit.setEchoMode(QLineEdit.EchoMode.Password)
        self.api_key_edit.setPlaceholderText("Ключ Gemini API")

        self.show_key_btn = QPushButton("👁")
        self.show_key_btn.setCheckable(True)
        self.show_key_btn.setFixedWidth(32)
        self.show_key_btn.toggled.connect(self._toggle_key_visibility)

        key_row = QHBoxLayout()
        key_row.addWidget(self.api_key_edit)
        key_row.addWidget(self.show_key_btn)

        self.model_combo = QComboBox()
        self.model_combo.addItems(AVAILABLE_MODELS)
        if config.model in AVAILABLE_MODELS:
            self.model_combo.setCurrentText(config.model)
        else:
            self.model_combo.setEditable(True)
            self.model_combo.setCurrentText(config.model)

        self.output_dir_edit = QLineEdit(config.output_dir)
        placeholder = str(get_desktop_dir())
        self.output_dir_edit.setPlaceholderText(f"По умолчанию: {placeholder}")
        browse_btn = QPushButton("Обзор…")
        browse_btn.clicked.connect(self._browse_output_dir)

        dir_row = QHBoxLayout()
        dir_row.addWidget(self.output_dir_edit)
        dir_row.addWidget(browse_btn)

        form = QFormLayout()
        form.addRow("API-ключ Gemini:", self._wrap(key_row))
        form.addRow("Модель:", self.model_combo)
        form.addRow("Папка сохранения:", self._wrap(dir_row))

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)

        layout = QVBoxLayout(self)
        layout.addLayout(form)
        layout.addWidget(buttons)

    @staticmethod
    def _wrap(inner_layout) -> QWidget:
        w = QWidget()
        w.setLayout(inner_layout)
        return w

    def _toggle_key_visibility(self, checked: bool) -> None:
        mode = QLineEdit.EchoMode.Normal if checked else QLineEdit.EchoMode.Password
        self.api_key_edit.setEchoMode(mode)

    def _browse_output_dir(self) -> None:
        start_dir = self.output_dir_edit.text() or str(get_desktop_dir())
        directory = QFileDialog.getExistingDirectory(self, "Выберите папку", start_dir)
        if directory:
            self.output_dir_edit.setText(directory)

    def result_config(self) -> AppConfig:
        return AppConfig(
            api_key=self.api_key_edit.text().strip(),
            model=self.model_combo.currentText().strip() or AVAILABLE_MODELS[0],
            output_dir=self.output_dir_edit.text().strip(),
        )
