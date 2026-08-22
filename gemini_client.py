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
import shutil
import tempfile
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
            "исходном изображении/PDF. Если приложено несколько файлов/страниц, "
            "ОБЯЗАТЕЛЬНО перенеси содержимое КАЖДОЙ из них без исключения и "
            "вставляй между страницами разрыв страницы "
            "(Selection.InsertBreak Type:=wdPageBreak) — так итоговый документ "
            "будет содержать столько же страниц, сколько было в источнике."
        ),
        "pitfalls": (
            "- Многострочный/переносимый текст внутри абзаца добавляй "
            "отдельными вызовами Selection.TypeText / Selection.TypeParagraph "
            "(или отдельными элементами Paragraphs), а не одной строкой с "
            "переносом внутри кавычек."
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
            "заголовков и, при необходимости, простые формулы. Если приложено "
            "несколько файлов/страниц, ОБЯЗАТЕЛЬНО перенеси содержимое КАЖДОЙ из "
            "них без исключения: если страницы — это независимые таблицы, "
            "выноси каждую на отдельный лист (Worksheets.Add) с понятным именем "
            "(например, «Страница 1», «Страница 2»); если это продолжение одной "
            "таблицы — переноси их одну под другой на одном листе."
        ),
        "pitfalls": (
            "- Многострочный текст внутри одной ячейки склеивай через "
            "vbLf/vbCrLf в значении ячейки (Cells(r, c).Value = \"Строка1\" & "
            "vbLf & \"Строка2\") и включай перенос по словам "
            "(Cells(r, c).WrapText = True) — не переноси текст внутри кавычек.\n"
            "- У объекта Range есть свойства HorizontalAlignment и "
            "VerticalAlignment для выравнивания — свойства Range.Alignment "
            "(без Horizontal/Vertical) НЕ СУЩЕСТВУЕТ, не используй его.\n"
            "- RowHeight и ColumnWidth — свойства объекта Range/Rows/Columns, "
            "а не Worksheet: пиши ws.Rows(1).RowHeight = ... или "
            "ws.Range(\"A1\").RowHeight = ..., но НЕ ws.RowHeight = ... "
            "(у объекта Worksheet такого свойства нет).\n"
            "- Имя листа (Worksheets.Add(...).Name = ...) не должно превышать "
            "31 символ и не должно содержать символы : \\ / ? * [ ]."
        ),
    },
}

# Правила безопасной генерации VBA-кода — вынесены отдельно, так как их
# нарушение (в первую очередь п.1, буквальные переносы строк внутри строковых
# литералов) — самая частая причина синтаксических ошибок, которые обрывают
# выполнение макроса на середине и приводят к тому, что часть страниц
# исходного документа не попадает в результат.
_CODE_SAFETY_RULES = (
    "Критически важные правила синтаксиса VBA (нарушение любого из них "
    "приводит к ошибке компиляции и обрыву выполнения макроса на середине, "
    "из-за чего часть содержимого/страниц не воспроизводится):\n"
    "- НИКОГДА не помещай буквальный перенос строки (реальный символ новой "
    "строки) внутри строкового литерала в двойных кавычках — VBA не "
    "допускает многострочные строки. Склеивай части текста через "
    "vbCrLf/vbCr/vbLf как отдельные строковые константы, например: "
    "\"Первая строка\" & vbCrLf & \"Вторая строка\" — но никогда не переноси "
    "сам текст программы посреди кавычек. (Ниже, в разделе про целевое "
    "приложение, есть более точные указания для этого случая.)\n"
    "- Если в исходном тексте встречается символ двойной кавычки (\"), "
    "экранируй его удвоением двойной кавычки (\"\") внутри литерала, как "
    "того требует синтаксис VBA.\n"
    "- Длинные логические строки кода разбивай на несколько физических строк "
    "с помощью пробела и подчёркивания в конце строки (\" _\"), но НИКОГДА "
    "не разрывай таким образом строковый литерал — можно переносить только "
    "между операторами/операндами вне кавычек (например, после \"&\" или "
    "перед именем следующего аргумента). Не используй более 24 таких "
    "переносов подряд для одной логической строки.\n"
    "- Перед тем как вернуть ответ, мысленно проверь код на "
    "сбалансированность: каждому Sub соответствует End Sub, каждому With — "
    "End With, каждому If — End If, каждому For — Next, все строки в "
    "двойных кавычках корректно открыты и закрыты на той же физической "
    "строке.\n"
    "- Обработай ВСЕ приложенные файлы и ВСЕ страницы внутри каждого PDF "
    "целиком — не останавливайся после первой страницы или первого файла, "
    "даже если контента много.\n"
    "- Используй только реально существующие свойства и методы объектной "
    "модели (см. ниже точный список типичных ошибок для целевого "
    "приложения) — обращение к несуществующему свойству/методу при раннем "
    "связывании (Dim x As Range/Worksheet/...) — это ошибка КОМПИЛЯЦИИ, "
    "которая мешает выполниться вообще любой строке кода во всём модуле, а "
    "не только вызвавшей ошибку."
)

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
        f"{_CODE_SAFETY_RULES}\n\n"
        f"Типичные ошибки именно в {info['app_name']}, которых нужно избегать:\n"
        f"{info['pitfalls']}\n\n"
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


def _build_repair_prompt(code: str, target: Target, error_message: str) -> str:
    info = _TARGET_INFO[target]
    return (
        "Ты — эксперт по VBA-макросам для Microsoft Office. Ранее ты "
        f"сгенерировал следующий VBA-код для {info['app_name']}, но при "
        "попытке его реально выполнить в приложении возникла ошибка.\n\n"
        "Код:\n"
        f"{code}\n\n"
        "Текст ошибки при выполнении:\n"
        f"{error_message}\n\n"
        "Проанализируй код, найди причину именно ЭТОЙ ошибки (чаще всего "
        "это использование несуществующего свойства/метода объектной "
        "модели или нарушение синтаксиса VBA) и верни ИСПРАВЛЕННУЮ, "
        "ПОЛНУЮ версию кода целиком — всю процедуру от Sub до End Sub, а "
        "не только фрагмент. Не переписывай остальную логику и "
        "форматирование без необходимости — исправь именно то, что "
        "вызывает эту ошибку.\n\n"
        f"{_CODE_SAFETY_RULES}\n\n"
        f"Типичные ошибки именно в {info['app_name']}, которых нужно избегать:\n"
        f"{info['pitfalls']}\n\n"
        "В ответе верни ТОЛЬКО код VBA — без markdown-разметки (без "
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


# Ключевые слова в тексте ошибки, по которым отказ Gemini считается похожим
# на проблему с кодировкой/структурой самого PDF-файла (нестандартные PDF от
# старых сканеров и МФУ иногда используют нестандартные кодовые страницы во
# внутренних потоках, что часть PDF-парсеров отклоняет).
_ENCODING_ERROR_KEYWORDS = (
    "encoding",
    "utf-8",
    "utf8",
    "decode",
    "codec",
    "unicode",
    "invalid character",
    "cp1251",
    "windows-1251",
    " ansi",
)


def _is_encoding_error(exc: Exception) -> bool:
    text = str(exc).lower()
    return any(keyword in text for keyword in _ENCODING_ERROR_KEYWORDS)


def _render_pdf_to_png_pages(pdf_path: Path, dpi: int = 200) -> list[Path]:
    """Рендерит все страницы PDF в отдельные PNG-файлы без потери данных.

    Запасной путь на случай, если Gemini отклоняет исходный PDF из-за
    проблем с его текстовой кодировкой/структурой: растровое изображение
    страницы полностью сохраняет её визуальное содержимое (весь текст и
    таблицы остаются видны на картинке для распознавания), но не зависит от
    внутренней кодировки текстовых потоков PDF, которая и вызывала отказ.
    """
    try:
        import pymupdf  # `import fitz` — устаревший алиас в актуальных версиях PyMuPDF.
    except ImportError as exc:
        raise GeminiConversionError(
            "Не установлена библиотека PyMuPDF, необходимая для обхода "
            "проблемы с кодировкой PDF. Выполните: pip install -r requirements.txt"
        ) from exc

    out_dir = Path(tempfile.mkdtemp(prefix="vba_pdf_pages_"))
    zoom = dpi / 72
    matrix = pymupdf.Matrix(zoom, zoom)
    image_paths: list[Path] = []
    try:
        with pymupdf.open(pdf_path) as document:
            for page_index in range(document.page_count):
                page = document.load_page(page_index)
                pixmap = page.get_pixmap(matrix=matrix)
                image_path = out_dir / f"{pdf_path.stem}_page{page_index + 1:03d}.png"
                pixmap.save(image_path)
                image_paths.append(image_path)
    except Exception as exc:  # noqa: BLE001
        shutil.rmtree(out_dir, ignore_errors=True)
        raise GeminiConversionError(
            f"Не удалось преобразовать {pdf_path.name} в изображения: {exc}"
        ) from exc

    if not image_paths:
        shutil.rmtree(out_dir, ignore_errors=True)
        raise GeminiConversionError(f"В файле {pdf_path.name} не найдено ни одной страницы.")

    return image_paths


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


def _has_non_ascii(text: str) -> bool:
    try:
        text.encode("ascii")
    except UnicodeEncodeError:
        return True
    return False


def _ascii_safe_upload_path(file_path: Path) -> Path:
    """Возвращает путь для передачи в client.files.upload().

    Если имя файла не-ASCII (например, кириллица) — возвращает временную
    копию с синтетическим ASCII-именем, иначе исходный путь без изменений.

    Библиотека google-genai кладёт `os.path.basename(file)` напрямую в
    HTTP-заголовок `X-Goog-Upload-File-Name` без экранирования (см.
    google/genai/_extra_utils.py, prepare_resumable_upload). HTTP-заголовки
    должны быть ASCII, поэтому не-ASCII имя файла ломает запрос ещё до
    отправки в Gemini — с ошибкой вида `'ascii' codec can't encode
    characters...`, которая выглядит как проблема кодировки содержимого
    файла, но на самом деле вообще не связана с содержимым.
    """
    if not _has_non_ascii(file_path.name):
        return file_path
    temp_dir = Path(tempfile.mkdtemp(prefix="vba_ascii_upload_"))
    safe_path = temp_dir / f"upload{file_path.suffix.lower()}"
    shutil.copyfile(file_path, safe_path)
    return safe_path


def _upload_one_file(client, file_path: Path):
    upload_path = _ascii_safe_upload_path(file_path)
    temp_dir = upload_path.parent if upload_path != file_path else None
    try:
        last_error: Exception | None = None
        for attempt in range(1, _MAX_ATTEMPTS + 1):
            try:
                return client.files.upload(file=str(upload_path))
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
    finally:
        if temp_dir is not None:
            shutil.rmtree(temp_dir, ignore_errors=True)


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
    # Источник для каждого элемента uploaded_files — сам исходный файл, либо,
    # если PDF пришлось перерендерить в изображения (см. ниже), путь к
    # соответствующей странице-картинке. Списки идут параллельно uploaded_files.
    uploaded_sources: list[Path] = []
    temp_dirs: list[Path] = []
    try:
        # Все файлы загружаются через Files API и отправляются ОДНИМ запросом —
        # Gemini рассматривает их как страницы одного документа.
        for index, file_path in enumerate(files, start=1):
            _notify(
                progress_callback,
                f"Загрузка файла {index}/{len(files)}: {file_path.name}…",
            )
            try:
                uploaded_files.append(_upload_one_file(client, file_path))
                uploaded_sources.append(file_path)
            except GeminiConversionError as exc:
                # Запасной путь только для PDF, отклонённых по причине,
                # похожей на проблему с кодировкой/структурой файла —
                # рендерим его страницы в PNG и загружаем их вместо PDF.
                if file_path.suffix.lower() != ".pdf" or not _is_encoding_error(exc):
                    raise
                _notify(
                    progress_callback,
                    f"Файл {file_path.name} отклонён Gemini (похоже на "
                    "проблему с кодировкой PDF) — конвертирую страницы в "
                    "изображения без потери данных…",
                )
                page_images = _render_pdf_to_png_pages(file_path)
                temp_dirs.append(page_images[0].parent)
                for page_index, image_path in enumerate(page_images, start=1):
                    _notify(
                        progress_callback,
                        f"Загрузка страницы {page_index}/{len(page_images)} "
                        f"файла {file_path.name}…",
                    )
                    uploaded_files.append(_upload_one_file(client, image_path))
                    uploaded_sources.append(image_path)

        input_parts: list[dict] = []
        for uploaded_file, original_path in zip(uploaded_files, uploaded_sources):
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
        # Удаляем локальные временные PNG, созданные при рендере "проблемных" PDF.
        for temp_dir in temp_dirs:
            shutil.rmtree(temp_dir, ignore_errors=True)

    text = getattr(interaction, "output_text", None)
    if not text:
        raise GeminiConversionError("Gemini вернул пустой ответ. Попробуйте ещё раз.")

    return _CODE_FENCE_RE.sub("", text).strip()


def repair_vba_code(
    api_key: str,
    model: str,
    code: str,
    target: Target,
    error_message: str,
    progress_callback: ProgressCallback | None = None,
) -> str:
    """Просит Gemini исправить ранее сгенерированный VBA-код по тексту
    реальной ошибки его выполнения в Word/Excel.

    В отличие от convert_files_to_vba, это текстовый follow-up запрос без
    вложений — файлы уже не нужны, у нас есть и код, и точная ошибка."""
    if not api_key:
        raise GeminiConversionError("Не указан API-ключ Gemini. Откройте Настройки.")

    try:
        from google import genai
    except ImportError as exc:
        raise GeminiConversionError(
            "Не установлена библиотека google-genai. Выполните: "
            "pip install -r requirements.txt"
        ) from exc

    client = genai.Client(api_key=api_key)
    input_parts = [{"type": "text", "text": _build_repair_prompt(code, target, error_message)}]

    _notify(progress_callback, "Прошу Gemini исправить код…")
    interaction = _create_interaction_with_retry(client, model, input_parts, progress_callback)

    text = getattr(interaction, "output_text", None)
    if not text:
        raise GeminiConversionError("Gemini вернул пустой ответ при попытке исправить код.")

    return _CODE_FENCE_RE.sub("", text).strip()
