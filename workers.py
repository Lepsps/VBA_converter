"""Фоновый поток для полного цикла автоконвертации без блокировки интерфейса."""
from __future__ import annotations

from pathlib import Path

from PyQt6.QtCore import QThread, pyqtSignal

from conversion_pipeline import AutoConvertResult, run_auto_convert
from gemini_client import GeminiConversionError, Target


class AutoConvertWorker(QThread):
    """Генерирует VBA-код через Gemini и, если доступна COM-автоматизация,
    выполняет его в реальном Word/Excel с автоматическим исправлением кода
    при ошибках выполнения (см. conversion_pipeline.run_auto_convert) —
    без блокировки интерфейса."""

    finished_ok = pyqtSignal(object)  # AutoConvertResult
    finished_error = pyqtSignal(str)
    progress = pyqtSignal(str)

    def __init__(
        self,
        api_key: str,
        model: str,
        files: list[Path],
        target: Target,
        office_output_path: Path,
        parent=None,
    ) -> None:
        super().__init__(parent)
        self._api_key = api_key
        self._model = model
        self._files = files
        self._target = target
        self._office_output_path = office_output_path

    def run(self) -> None:
        try:
            result: AutoConvertResult = run_auto_convert(
                self._api_key,
                self._model,
                self._files,
                self._target,
                self._office_output_path,
                progress_callback=self.progress.emit,
            )
        except GeminiConversionError as exc:
            self.finished_error.emit(str(exc))
        except Exception as exc:  # noqa: BLE001
            self.finished_error.emit(f"Непредвиденная ошибка: {exc}")
        else:
            self.finished_ok.emit(result)
