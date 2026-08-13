"""Фоновый поток для обращения к Gemini API без блокировки интерфейса."""
from __future__ import annotations

from pathlib import Path

from PyQt6.QtCore import QThread, pyqtSignal

from gemini_client import GeminiConversionError, Target, convert_files_to_vba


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
