"""Полный цикл автоконвертации: генерация VBA-кода через Gemini, попытка
выполнить его в реальном Word/Excel и, если выполнение упало с ошибкой
именно в самом коде, — автоматический запрос к Gemini на исправление с
повторной попыткой (несколько раз), вместо того чтобы сразу сдаваться на
первой же ошибке компиляции/выполнения VBA.

Модуль намеренно не зависит от Qt — вся логика здесь чисто питоновская и
тестируется без запуска приложения; связывающий её с фоновым потоком код
находится в workers.AutoConvertWorker.
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Callable

from gemini_client import GeminiConversionError, Target, convert_files_to_vba, repair_vba_code
from office_automation import OfficeAutomationError, build_office_file, is_supported

ProgressCallback = Callable[[str], None]

# Сколько раз пробуем попросить Gemini исправить код после первой неудачной
# попытки выполнить его (итого попыток выполнения: 1 + это число).
_MAX_REPAIR_ATTEMPTS = 2


@dataclass
class AutoConvertResult:
    """Итог полного цикла — код всегда есть (это последняя опробованная
    версия, при успешных исправлениях — уже рабочая), остальные поля
    описывают, удалось ли получить готовый .docx/.xlsx."""

    code: str
    office_path: Path | None
    automation_error: str | None = None
    partial_path: Path | None = None


def _notify(progress_callback: ProgressCallback | None, message: str) -> None:
    if progress_callback is not None:
        progress_callback(message)


def run_auto_convert(
    api_key: str,
    model: str,
    files: list[Path],
    target: Target,
    office_output_path: Path,
    progress_callback: ProgressCallback | None = None,
) -> AutoConvertResult:
    """Генерирует VBA-код и, если доступна COM-автоматизация, пытается его
    выполнить и сохранить готовый файл — с автоматическим исправлением
    кода через Gemini при ошибках выполнения самого кода.

    Поднимает GeminiConversionError, только если не удалось сгенерировать
    код в принципе (тут чинить нечего, ошибка фатальна). Ошибки
    автоматизации в исключение не заворачиваются — они отражены в полях
    результата, чтобы вызывающий код мог показать пользователю хотя бы
    сохранённый код, даже если готовый файл собрать не удалось.
    """
    code = convert_files_to_vba(api_key, model, files, target, progress_callback)

    if not is_supported():
        return AutoConvertResult(code=code, office_path=None)

    total_tries = _MAX_REPAIR_ATTEMPTS + 1
    last_error: OfficeAutomationError | None = None

    for attempt in range(1, total_tries + 1):
        if attempt == 1:
            _notify(progress_callback, "Выполняю код в Word/Excel…")
        else:
            _notify(
                progress_callback,
                f"Пробую исправленный код в Word/Excel (попытка {attempt}/{total_tries})…",
            )
        try:
            office_path = build_office_file(code, target, office_output_path)
        except OfficeAutomationError as exc:
            last_error = exc
        except Exception as exc:  # noqa: BLE001 - непредвиденная ошибка COM/окружения
            # Не связано с содержимым кода (например, само приложение не
            # запустилось) — чинить код бессмысленно, дальше не пробуем.
            last_error = OfficeAutomationError(f"Непредвиденная ошибка автоматизации: {exc}")
            break
        else:
            return AutoConvertResult(code=code, office_path=office_path)

        is_last_attempt = attempt == total_tries
        if not last_error.is_code_error or is_last_attempt:
            break

        _notify(
            progress_callback,
            f"VBA завершился с ошибкой — прошу Gemini исправить код "
            f"(попытка {attempt}/{_MAX_REPAIR_ATTEMPTS})…",
        )
        try:
            code = repair_vba_code(api_key, model, code, target, str(last_error), progress_callback)
        except GeminiConversionError:
            # Не удалось получить исправление — сдаёмся с последней
            # известной ошибкой выполнения, а не с этой (она менее полезна
            # пользователю: сообщает лишь о сбое самого запроса к Gemini).
            break

    return AutoConvertResult(
        code=code,
        office_path=None,
        automation_error=str(last_error) if last_error else None,
        partial_path=last_error.partial_path if last_error else None,
    )
