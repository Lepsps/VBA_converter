"""Главное окно приложения."""
from __future__ import annotations

import subprocess
import sys
from datetime import datetime
from pathlib import Path

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QDragEnterEvent, QDropEvent
from PyQt6.QtWidgets import (
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QMainWindow,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from config import AppConfig, load_config, save_config
from desktop_utils import get_desktop_dir
from office_automation import is_supported as automation_is_supported
from settings_dialog import SettingsDialog
from style import apply_shadow, make_emoji_icon, status_pill_style, step_badge_style
from workers import ConvertWorker, OfficeAutomationWorker

# Шаги инструкции, которая показывается в главном окне под списком файлов.
_GUIDE_STEPS = [
    "Откройте Microsoft Word.",
    "Нажмите комбинацию клавиш ALT + F11 (откроется редактор VBA).",
    "В верхнем меню выберите Insert → Module.",
    "Скопируйте весь код, приведённый в сохранённом .txt-файле, и вставьте "
    "его в большое белое окно.",
    "Нажмите F5 на клавиатуре или кнопку «Play» (зелёный треугольник) на "
    "панели инструментов сверху.",
    "Перейдите обратно в окно Word — ваш документ будет готов!",
]

FILE_FILTER = "PDF и изображения (*.pdf *.jpg *.jpeg);;Все файлы (*)"
ALLOWED_EXTENSIONS = {".pdf", ".jpg", ".jpeg"}

_TARGET_LABELS = {"word": "Word", "excel": "Excel"}
_TARGET_EXTENSIONS = {"word": ".docx", "excel": ".xlsx"}
_FILE_ICONS = {".pdf": "📄", ".jpg": "🖼️", ".jpeg": "🖼️"}


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("Gemini VBA Конвертер")
        self.setWindowIcon(make_emoji_icon("✨"))
        self.resize(620, 820)
        self.setAcceptDrops(True)

        self.config: AppConfig = load_config()
        self.attached_files: list[Path] = []
        self.worker: ConvertWorker | None = None
        self.office_worker: OfficeAutomationWorker | None = None

        self._build_ui()
        self._refresh_files_ui()
        self._update_buttons_enabled()

    # ------------------------------------------------------------------ UI
    def _build_ui(self) -> None:
        # ВАЖНО: фон QScrollArea/central задаётся ТОЛЬКО через глобальный QSS
        # (objectName-селекторы ниже), а не через setStyleSheet() на самих
        # виджетах — локальный setStyleSheet() на предке карточки ломает
        # отрисовку QGraphicsDropShadowEffect у дочерних виджетов (карточка
        # рендерится "смытой", кнопки теряют градиент).
        scroll = QScrollArea()
        scroll.setObjectName("mainScroll")
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QScrollArea.Shape.NoFrame)
        self.setCentralWidget(scroll)

        central = QWidget()
        central.setObjectName("scrollContent")
        scroll.setWidget(central)
        outer = QVBoxLayout(central)
        outer.setContentsMargins(20, 16, 20, 20)
        outer.setSpacing(16)

        # Меню "Настройки"
        settings_menu = self.menuBar().addMenu("Настройки")
        open_settings_action = settings_menu.addAction("Открыть настройки…")
        open_settings_action.triggered.connect(self._open_settings)

        # Заголовок
        header = QVBoxLayout()
        header.setSpacing(2)
        title = QLabel("✨ Gemini VBA Конвертер")
        title.setStyleSheet("font-size: 20px; font-weight: 700;")
        subtitle = QLabel("Фото или PDF документа → готовый VBA-макрос для Word/Excel")
        subtitle.setProperty("role", "subtitle")
        header.addWidget(title)
        header.addWidget(subtitle)
        outer.addLayout(header)

        # Карточка с основным контентом
        card = QWidget()
        card.setObjectName("card")
        apply_shadow(card, blur=36, y_offset=10, alpha=35)
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(24, 24, 24, 22)
        card_layout.setSpacing(16)
        outer.addWidget(card, 1)

        hint = QLabel(
            "Прикрепите один или несколько PDF/JPG файлов (можно перетащить "
            "их прямо в окно) — все они будут отправлены в Gemini вместе, как "
            "страницы одного документа."
        )
        hint.setProperty("role", "hint")
        hint.setWordWrap(True)
        card_layout.addWidget(hint)

        card_layout.addStretch(1)

        # Центральные кнопки конвертации
        self.word_btn = QPushButton("📝  Конвертировать в Word")
        self.word_btn.setObjectName("wordButton")
        self.excel_btn = QPushButton("📊  Конвертировать в Excel")
        self.excel_btn.setObjectName("excelButton")
        for btn in (self.word_btn, self.excel_btn):
            btn.setMinimumHeight(52)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)

        self.word_btn.clicked.connect(lambda: self._start_conversion("word"))
        self.excel_btn.clicked.connect(lambda: self._start_conversion("excel"))

        buttons_row = QHBoxLayout()
        buttons_row.setSpacing(12)
        buttons_row.addWidget(self.word_btn)
        buttons_row.addWidget(self.excel_btn)
        card_layout.addLayout(buttons_row)

        # Статус / прогресс
        self.status_label = QLabel("Готово к работе")
        self.status_label.setObjectName("statusPill")
        self.status_label.setStyleSheet(status_pill_style("idle"))
        self.status_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        card_layout.addWidget(self.status_label)

        self.progress_bar = QProgressBar()
        self.progress_bar.setObjectName("busyBar")
        self.progress_bar.setRange(0, 0)  # неопределённый ("бесконечный") прогресс
        self.progress_bar.setTextVisible(False)
        self.progress_bar.hide()
        card_layout.addWidget(self.progress_bar)

        card_layout.addStretch(1)

        # Список прикреплённых файлов
        files_header = QHBoxLayout()
        files_title = QLabel("Прикреплённые файлы")
        files_title.setProperty("role", "hint")
        self.files_count_label = QLabel("")
        self.files_count_label.setProperty("role", "hint")
        files_header.addWidget(files_title)
        files_header.addStretch(1)
        files_header.addWidget(self.files_count_label)
        card_layout.addLayout(files_header)

        self.files_list = QListWidget()
        self.files_list.setObjectName("filesList")
        self.files_list.setMaximumHeight(130)
        self.files_list.setToolTip(
            "Прикреплённые файлы. Выделите файл и нажмите Delete, чтобы убрать его."
        )
        card_layout.addWidget(self.files_list)

        # Нижняя панель: кнопка прикрепления и очистки
        bottom_row = QHBoxLayout()
        self.attach_btn = QPushButton("📎")
        self.attach_btn.setObjectName("attachButton")
        self.attach_btn.setToolTip("Прикрепить PDF/JPG файлы")
        self.attach_btn.setFixedSize(48, 48)
        self.attach_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.attach_btn.clicked.connect(self._attach_files)
        apply_shadow(self.attach_btn, blur=18, y_offset=4, alpha=60)

        self.clear_btn = QPushButton("Очистить список")
        self.clear_btn.setObjectName("linkButton")
        self.clear_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.clear_btn.clicked.connect(self._clear_files)

        bottom_row.addWidget(self.attach_btn)
        bottom_row.addSpacing(4)
        bottom_row.addWidget(self.clear_btn)
        bottom_row.addStretch(1)
        card_layout.addLayout(bottom_row)

        # Карточка с инструкцией "как использовать код"
        outer.addWidget(self._build_guide_card())

        self.statusBar().showMessage("Готово")

    def _build_guide_card(self) -> QWidget:
        guide_card = QWidget()
        guide_card.setObjectName("card")
        apply_shadow(guide_card, blur=30, y_offset=8, alpha=28)
        guide_layout = QVBoxLayout(guide_card)
        guide_layout.setContentsMargins(24, 22, 24, 22)
        guide_layout.setSpacing(14)

        title = QLabel("🧭  Как использовать этот код")
        title.setStyleSheet("font-size: 16px; font-weight: 700;")
        guide_layout.addWidget(title)

        subtitle = QLabel("После сохранения .txt-файла с VBA-кодом:")
        subtitle.setProperty("role", "hint")
        guide_layout.addWidget(subtitle)

        steps_count = len(_GUIDE_STEPS)
        for index, step_text in enumerate(_GUIDE_STEPS, start=1):
            row = QHBoxLayout()
            row.setSpacing(12)

            badge = QLabel(str(index))
            badge.setFixedSize(28, 28)
            badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
            t = (index - 1) / (steps_count - 1) if steps_count > 1 else 0
            badge.setStyleSheet(step_badge_style(t))
            row.addWidget(badge, 0, Qt.AlignmentFlag.AlignTop)

            text_label = QLabel(step_text)
            text_label.setWordWrap(True)
            text_label.setStyleSheet("font-size: 13px;")
            row.addWidget(text_label, 1)

            guide_layout.addLayout(row)

        return guide_card

    # ------------------------------------------------------------- helpers
    def _update_buttons_enabled(self) -> None:
        has_files = bool(self.attached_files)
        busy = (self.worker is not None and self.worker.isRunning()) or (
            self.office_worker is not None and self.office_worker.isRunning()
        )
        enabled = has_files and not busy
        self.word_btn.setEnabled(enabled)
        self.excel_btn.setEnabled(enabled)
        self.attach_btn.setEnabled(not busy)
        self.clear_btn.setEnabled(has_files and not busy)
        self.progress_bar.setVisible(busy)

    def _refresh_files_ui(self) -> None:
        count = len(self.attached_files)
        if count == 0:
            self.files_count_label.setText("")
        elif count == 1:
            self.files_count_label.setText("1 файл")
        else:
            self.files_count_label.setText(f"{count} файлов вместе")

    def _set_status(self, text: str, kind: str = "idle") -> None:
        self.status_label.setText(text)
        self.status_label.setStyleSheet(status_pill_style(kind))

    def keyPressEvent(self, event) -> None:  # noqa: N802 - имя метода из Qt
        if event.key() == Qt.Key.Key_Delete and self.files_list.hasFocus():
            self._remove_selected_file()
        else:
            super().keyPressEvent(event)

    def _remove_selected_file(self) -> None:
        row = self.files_list.currentRow()
        if row < 0:
            return
        self.files_list.takeItem(row)
        del self.attached_files[row]
        self._refresh_files_ui()
        self._update_buttons_enabled()

    # --------------------------------------------------------- drag & drop
    def dragEnterEvent(self, event: QDragEnterEvent) -> None:  # noqa: N802
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent) -> None:  # noqa: N802
        paths = [url.toLocalFile() for url in event.mimeData().urls() if url.isLocalFile()]
        self._add_paths(paths)
        event.acceptProposedAction()

    # ------------------------------------------------------------- actions
    def _open_settings(self) -> None:
        dialog = SettingsDialog(self.config, self)
        if dialog.exec():
            self.config = dialog.result_config()
            save_config(self.config)
            self.statusBar().showMessage("Настройки сохранены", 3000)

    def _attach_files(self) -> None:
        paths, _ = QFileDialog.getOpenFileNames(
            self, "Выберите PDF или JPG файлы", str(Path.home()), FILE_FILTER
        )
        self._add_paths(paths)

    def _add_paths(self, paths: list[str]) -> None:
        added = 0
        skipped = 0
        for p in paths:
            path = Path(p)
            if path.suffix.lower() not in ALLOWED_EXTENSIONS:
                skipped += 1
                continue
            if path not in self.attached_files:
                self.attached_files.append(path)
                icon = _FILE_ICONS.get(path.suffix.lower(), "📎")
                self.files_list.addItem(f"{icon}  {path.name}")
                added += 1
        if skipped:
            self.statusBar().showMessage(
                f"Пропущено файлов с неподдерживаемым форматом: {skipped}", 4000
            )
        if added:
            self._refresh_files_ui()
            self._update_buttons_enabled()

    def _clear_files(self) -> None:
        self.attached_files.clear()
        self.files_list.clear()
        self._refresh_files_ui()
        self._update_buttons_enabled()

    def _start_conversion(self, target: str) -> None:
        if not self.config.api_key:
            QMessageBox.warning(
                self,
                "Нет API-ключа",
                "Сначала укажите API-ключ Gemini в меню «Настройки».",
            )
            self._open_settings()
            if not self.config.api_key:
                return
        if not self.attached_files:
            QMessageBox.information(self, "Нет файлов", "Прикрепите PDF или JPG файлы.")
            return

        self._set_status("Подготовка запроса…", "busy")
        self.worker = ConvertWorker(
            self.config.api_key, self.config.model, list(self.attached_files), target
        )
        self.worker.progress.connect(lambda msg: self._set_status(msg, "busy"))
        self.worker.finished_ok.connect(lambda code: self._on_conversion_done(code, target))
        self.worker.finished_error.connect(self._on_conversion_error)
        self.worker.finished.connect(self._update_buttons_enabled)
        self.worker.start()
        self._update_buttons_enabled()

    def _on_conversion_error(self, message: str) -> None:
        self._set_status("Ошибка при конвертации", "error")
        self.statusBar().showMessage("Ошибка", 5000)
        QMessageBox.critical(self, "Ошибка конвертации", message)

    def _on_conversion_done(self, code: str, target: str) -> None:
        self.statusBar().showMessage("Готово", 5000)
        output_dir = Path(self.config.output_dir) if self.config.output_dir else get_desktop_dir()
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
        except OSError:
            output_dir = get_desktop_dir()
            output_dir.mkdir(parents=True, exist_ok=True)

        timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        label = _TARGET_LABELS[target]
        code_path = output_dir / f"VBA_{label}_{timestamp}.txt"
        try:
            code_path.write_text(code, encoding="utf-8")
        except OSError as exc:
            self._set_status("Ошибка при конвертации", "error")
            QMessageBox.critical(
                self, "Ошибка сохранения", f"Не удалось сохранить файл: {exc}"
            )
            return

        if not automation_is_supported():
            # Автоматическое выполнение VBA доступно только на Windows с
            # установленным Office (см. office_automation.is_supported) —
            # без этого ограничиваемся прежним поведением: только .txt с
            # кодом для ручной вставки в редактор VBA.
            self._set_status("Готово ✅", "success")
            self._show_result_dialog(code_path)
            return

        office_path = output_dir / f"VBA_{label}_{timestamp}{_TARGET_EXTENSIONS[target]}"
        self._set_status(f"Выполняю код в {_TARGET_LABELS[target]}…", "busy")
        self.office_worker = OfficeAutomationWorker(code, target, office_path)
        self.office_worker.finished_ok.connect(
            lambda saved_path: self._on_office_automation_done(saved_path, code_path)
        )
        self.office_worker.finished_error.connect(
            lambda message, partial: self._on_office_automation_error(message, partial, code_path)
        )
        self.office_worker.finished.connect(self._update_buttons_enabled)
        self.office_worker.start()
        self._update_buttons_enabled()

    def _on_office_automation_done(self, office_path: Path, code_path: Path) -> None:
        self._set_status("Готово ✅", "success")
        self.statusBar().showMessage("Готово", 5000)
        self._show_result_dialog(
            office_path, extra_note=f"Исходный код VBA также сохранён отдельно:\n{code_path}"
        )

    def _on_office_automation_error(
        self, message: str, partial_path: Path | None, code_path: Path
    ) -> None:
        self._set_status("Выполнено с ошибкой ⚠️", "error")
        self.statusBar().showMessage("Готово с ошибкой", 5000)
        detail = message
        if partial_path is not None:
            detail += f"\n\nЧастично сформированный файл всё же сохранён:\n{partial_path}"
        detail += (
            f"\n\nКод VBA сохранён отдельно — его можно вставить в редактор "
            f"VBA вручную (Alt+F11 → Insert → Module → F5):\n{code_path}"
        )
        QMessageBox.warning(self, "Не удалось выполнить VBA автоматически", detail)

    def _show_result_dialog(self, file_path: Path, extra_note: str = "") -> None:
        box = QMessageBox(self)
        box.setWindowTitle("Готово")
        box.setIcon(QMessageBox.Icon.Information)
        text = f"Файл сохранён:\n{file_path}"
        if extra_note:
            text += f"\n\n{extra_note}"
        box.setText(text)
        open_folder_btn = box.addButton("Открыть папку", QMessageBox.ButtonRole.ActionRole)
        box.addButton(QMessageBox.StandardButton.Ok)
        box.exec()
        if box.clickedButton() is open_folder_btn:
            self._open_in_file_manager(file_path.parent)

    @staticmethod
    def _open_in_file_manager(folder: Path) -> None:
        try:
            if sys.platform == "win32":
                import os

                os.startfile(str(folder))  # noqa: S606 - безопасно, открываем локальную папку
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(folder)])
            else:
                subprocess.Popen(["xdg-open", str(folder)])
        except OSError:
            pass
