"""Фоновый поток для обращения к Gemini API без блокировки интерфейса."""
from __future__ import annotations

from pathlib import Path

from PyQt6.QtCore import QThread, pyqtSignal

from gemini_client import GeminiConversionError, Target, convert_files_to_vba
from office_automation import OfficeAutomationError, build_office_file


class ConvertWorker(QThread):
    finished_ok = pyqtSignal(str)
    finished_error = pyqtSignal(str)
    progress = pyqtSignal(str)

    def __init__(
        self,
        api_key: str,
        model: str,
        files: list[Path],
        target: Target,
        parent=None,
    ) -> None:
        super().__init__(parent)
        self._api_key = api_key
        self._model = model
        self._files = files
        self._target = target

    def run(self) -> None:
        try:
            code = convert_files_to_vba(
                self._api_key,
                self._model,
                self._files,
                self._target,
                progress_callback=self.progress.emit,
            )
        except GeminiConversionError as exc:
            self.finished_error.emit(str(exc))
        except Exception as exc:  # noqa: BLE001
            self.finished_error.emit(f"Непредвиденная ошибка: {exc}")
        else:
            self.finished_ok.emit(code)


class OfficeAutomationWorker(QThread):
    """Выполняет сгенерированный VBA-код в реальном Word/Excel через COM и
    сохраняет готовый .docx/.xlsx — без блокировки интерфейса."""

    finished_ok = pyqtSignal(Path)
    finished_error = pyqtSignal(str, object)  # (сообщение, partial_path: Path | None)

    def __init__(self, code: str, target: Target, output_path: Path, parent=None) -> None:
        super().__init__(parent)
        self._code = code
        self._target = target
        self._output_path = output_path

    def run(self) -> None:
        try:
            saved_path = build_office_file(self._code, self._target, self._output_path)
        except OfficeAutomationError as exc:
            self.finished_error.emit(str(exc), exc.partial_path)
        except Exception as exc:  # noqa: BLE001
            self.finished_error.emit(f"Непредвиденная ошибка автоматизации: {exc}", None)
        else:
            self.finished_ok.emit(saved_path)
