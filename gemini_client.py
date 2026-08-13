"""Обёртка над Gemini Interactions API: отправка PDF/JPG файлов и получение
VBA-кода в ответ.

Используется Files API (client.files.upload) для загрузки вложений, а не
инлайн base64 — так можно надёжно отправлять сразу несколько файлов и файлы
большого размера за один запрос, не упираясь в лимит размера inline-запроса
(частая причина ошибок 503/413 при отправке "тяжёлых" фотографий целиком).
"""
from __future__ import annotations

import mimetypes
import re
import time
from pathlib import Path
from typing import Callable, Literal

Target = Literal["word", "excel"]
ProgressCallback = Callable[[str], None]

_MIME_OVERRIDES = {
    ".pdf": "application/pdf",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".png": "image/png",
}

_TARGET_INFO = {
    "word": {
        "app_name": "Microsoft Word",
        "ext": ".docx",
        "sub_name": "CreateWordDocument",
        "hint": (
            "Используй объектную модель Word (Documents.Add, объект Selection или "
            "Range, ActiveDocument). Воспроизведи текст, абзацы, заголовки, "
            "таблицы (Tables.Add) и базовое форматирование (жирный, курсив, "
            "размер и название шрифта, выравнивание) так, как это выглядит на "
            "исходном изображении/PDF."
        ),
    },
    "excel": {
        "app_name": "Microsoft Excel",
        "ext": ".xlsx",
        "sub_name": "CreateExcelWorkbook",
        "hint": (
            "Используй объектную модель Excel (Workbooks.Add, объект Worksheets, "
            "диапазоны Range/Cells). Воспроизведи структуру таблицы: значения "
            "ячеек, объединения (Merge), границы (Borders), жирный шрифт для "
            "заголовков и, при необходимости, простые формулы."
        ),
    },
}

_CODE_FENCE_RE = re.compile(r"^```[a-zA-Z]*\n|```$", re.MULTILINE)

# Повторные попытки при временной перегрузке сервера Gemini (503) или
# превышении лимита запросов (429).
_RETRYABLE_STATUS_CODES = {429, 503}
_MAX_ATTEMPTS = 4
_BASE_DELAY_SECONDS = 2.0


class GeminiConversionError(RuntimeError):
    """Ошибка при обращении к Gemini API или обработке ответа."""


def _guess_mime_type(path: Path) -> str:
    ext = path.suffix.lower()
    if ext in _MIME_OVERRIDES:
        return _MIME_OVERRIDES[ext]
    guessed, _ = mimetypes.guess_type(path.name)
    return guessed or "application/octet-stream"


def _build_prompt(target: Target) -> str:
    info = _TARGET_INFO[target]
    return (
        "Ты — эксперт по VBA-макросам для Microsoft Office.\n"
        "Тебе передано одно или несколько изображений и/или PDF-файлов "
        "(сканы, фотографии бланков, таблиц или текстовых документов).\n\n"
        "Проанализируй весь текст, таблицы, структуру и форматирование в "
        "приложенных файлах (если файлов несколько — считай их страницами "
        "одного документа, в том порядке, в котором они приложены) и "
        f"сгенерируй ГОТОВЫЙ VBA-код для {info['app_name']}, который при "
        "запуске создаст НОВЫЙ документ и воспроизведёт в нём это "
        "содержимое максимально точно.\n\n"
        f"{info['hint']}\n\n"
        "Требования к коду:\n"
        f"1. Код должен быть самодостаточной процедурой `Sub {info['sub_name']}()` "
        "... `End Sub`, которую пользователь сможет вставить в редактор VBA "
        "(Alt+F11 -> Insert -> Module) и запустить клавишей F5.\n"
        "2. Процедура должна создавать новый документ/книгу с нуля, не "
        "полагаясь на уже открытый файл или внешние данные.\n"
        "3. Не используй обращения к файлам на диске, сети или внешним "
        "библиотекам — только стандартная объектная модель Office.\n"
        "4. Добавляй краткие комментарии на русском языке для ключевых "
        "шагов кода.\n"
        f"5. В конце процедуры сохрани документ через SaveAs в формате "
        f"{info['ext']}, используя относительное имя файла (без указания "
        "конкретного диска/папки).\n"
        "6. В ответе верни ТОЛЬКО код VBA — без markdown-разметки (без "
        "```), без пояснений до или после кода."
    )


def _extract_status_code(exc: Exception) -> int | None:
    for attr in ("code", "status_code"):
        value = getattr(exc, attr, None)
        if isinstance(value, int):
            return value
    text = str(exc)
    for candidate in (503, 429, 500, 502):
        if str(candidate) in text:
            return candidate
    return None


def _is_retryable(exc: Exception) -> bool:
    if _extract_status_code(exc) in _RETRYABLE_STATUS_CODES:
        return True
    text = str(exc).lower()
    return "overloaded" in text or "unavailable" in text or "resource_exhausted" in text


def _friendly_error_message(exc: Exception) -> str:
    if _is_retryable(exc):
        return (
            "Сервер Gemini временно перегружен (ошибка 503/429). Приложение "
            "уже автоматически повторило запрос несколько раз, но безуспешно. "
            "Подождите немного и попробуйте снова, либо выберите другую модель "
            "в Настройках."
        )
    return f"Ошибка обращения к Gemini API: {exc}"


def _notify(callback: ProgressCallback | None, message: str) -> None:
    if callback is not None:
        callback(message)


def _upload_one_file(client, file_path: Path):
    last_error: Exception | None = None
    for attempt in range(1, _MAX_ATTEMPTS + 1):
        try:
            return client.files.upload(file=str(file_path))
        except Exception as exc:  # noqa: BLE001
            last_error = exc
            if attempt < _MAX_ATTEMPTS and _is_retryable(exc):
                time.sleep(_BASE_DELAY_SECONDS * attempt)
                continue
            raise GeminiConversionError(
                f"Не удалось загрузить файл {file_path.name}: "
                f"{_friendly_error_message(exc)}"
            ) from exc
    raise GeminiConversionError(f"Не удалось загрузить файл {file_path.name}")


def _create_interaction_with_retry(client, model: str, input_parts: list, progress: ProgressCallback | None):
    last_error: Exception | None = None
    for attempt in range(1, _MAX_ATTEMPTS + 1):
        try:
            return client.interactions.create(model=model, input=input_parts)
        except Exception as exc:  # noqa: BLE001
            last_error = exc
            if attempt < _MAX_ATTEMPTS and _is_retryable(exc):
                delay = _BASE_DELAY_SECONDS * (2 ** (attempt - 1))
                _notify(
                    progress,
                    f"Сервер Gemini перегружен, повтор через {int(delay)} с… "
                    f"(попытка {attempt}/{_MAX_ATTEMPTS})",
                )
                time.sleep(delay)
                continue
            raise GeminiConversionError(_friendly_error_message(exc)) from exc
    raise GeminiConversionError(_friendly_error_message(last_error))


def convert_files_to_vba(
    api_key: str,
    model: str,
    files: list[Path],
    target: Target,
    progress_callback: ProgressCallback | None = None,
) -> str:
    """Отправляет все прикреплённые файлы одним запросом в Gemini
    Interactions API и возвращает сгенерированный VBA-код."""
    if not api_key:
        raise GeminiConversionError("Не указан API-ключ Gemini. Откройте Настройки.")
    if not files:
        raise GeminiConversionError("Не выбрано ни одного файла для конвертации.")

    try:
        from google import genai
    except ImportError as exc:
        raise GeminiConversionError(
            "Не установлена библиотека google-genai. Выполните: "
            "pip install -r requirements.txt"
        ) from exc

    client = genai.Client(api_key=api_key)
    uploaded_files: list = []
    try:
        # Все файлы загружаются через Files API и отправляются ОДНИМ запросом —
        # Gemini рассматривает их как страницы одного документа.
        for index, file_path in enumerate(files, start=1):
            _notify(
                progress_callback,
                f"Загрузка файла {index}/{len(files)}: {file_path.name}…",
            )
            uploaded_files.append(_upload_one_file(client, file_path))

        input_parts: list[dict] = []
        for uploaded_file, original_path in zip(uploaded_files, files):
            mime_type = getattr(uploaded_file, "mime_type", None) or _guess_mime_type(original_path)
            part_type = "image" if mime_type.startswith("image/") else "document"
            input_parts.append(
                {
                    "type": part_type,
                    "uri": uploaded_file.uri,
                    "mime_type": mime_type,
                }
            )
        input_parts.append({"type": "text", "text": _build_prompt(target)})

        _notify(progress_callback, "Отправка запроса в Gemini…")
        interaction = _create_interaction_with_retry(client, model, input_parts, progress_callback)
    finally:
        # Удаляем временные файлы с серверов Google сразу после использования,
        # не дожидаясь их автоматического удаления через 48 часов.
        for uploaded_file in uploaded_files:
            try:
                client.files.delete(name=uploaded_file.name)
            except Exception:  # noqa: BLE001 - удаление лучше не критично
                pass

    text = getattr(interaction, "output_text", None)
    if not text:
        raise GeminiConversionError("Gemini вернул пустой ответ. Попробуйте ещё раз.")

    return _CODE_FENCE_RE.sub("", text).strip()
