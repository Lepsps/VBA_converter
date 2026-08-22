"""COM-автоматизация Microsoft Word/Excel: программный запуск сгенерированного
VBA-кода в реальном приложении и сохранение готового .docx/.xlsx.

Работает только на Windows с установленным Microsoft Office и с включённой
настройкой Trust Center «Доверять доступ к объектной модели проектов VBA»
(Word/Excel -> Файл -> Параметры -> Центр управления безопасностью -> Параметры
центра управления безопасностью -> Параметры макросов) — без неё Office
запрещает программную вставку кода в VBA-проект документа. Без этой настройки
(или на не-Windows платформе, или без pywin32) `is_supported()` вернёт False —
вызывающий код должен в этом случае показать пользователю сохранённый .txt с
кодом для ручной вставки в редактор VBA, как раньше.
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

from gemini_client import Target

# Ищем имя первой процедуры Sub в сгенерированном коде — оно должно совпадать
# с именем из промпта (см. gemini_client._TARGET_INFO), но модель иногда может
# отклониться от инструкции, поэтому не полагаемся на константу вслепую.
_SUB_NAME_RE = re.compile(r"(?im)^\s*(?:public\s+|private\s+)?sub\s+(\w+)\s*\(")

_FALLBACK_SUB_NAMES = {"word": "CreateWordDocument", "excel": "CreateExcelWorkbook"}

# vbext_ct_StdModule — тип компонента VBA-проекта для обычного модуля кода.
_VBEXT_CT_STDMODULE = 1

# Параметры автоматизации, специфичные для каждого приложения Office.
_TARGET_APP_INFO = {
    "word": {
        "prog_id": "Word.Application",
        "collection_attr": "Documents",
        "active_attr": "ActiveDocument",
        "save_method": "SaveAs2",
        "format_kwarg": "FileFormat",
        "format_value": 12,  # wdFormatXMLDocument (.docx)
        "alerts_value": 0,  # wdAlertsNone
    },
    "excel": {
        "prog_id": "Excel.Application",
        "collection_attr": "Workbooks",
        "active_attr": "ActiveWorkbook",
        "save_method": "SaveAs",
        "format_kwarg": "FileFormat",
        "format_value": 51,  # xlOpenXMLWorkbook (.xlsx)
        "alerts_value": False,
    },
}


class OfficeAutomationError(RuntimeError):
    """Не удалось программно выполнить VBA-код и/или сохранить готовый файл."""

    def __init__(
        self,
        message: str,
        partial_path: Path | None = None,
        is_code_error: bool = False,
    ) -> None:
        super().__init__(message)
        # Если не None — документ всё же удалось сохранить (возможно, не до
        # конца заполненным), несмотря на ошибку при выполнении макроса.
        self.partial_path = partial_path
        # True только если причина — реальная ошибка выполнения/компиляции
        # САМОГО сгенерированного VBA-кода (т.е. VBA-код вызвал run_error) —
        # такую ошибку осмысленно пробовать чинить повторной генерацией кода.
        # False для проблем окружения (не включён доступ к VBA-проекту, нет
        # Office и т.п.) — там дело не в коде, повторная генерация не поможет.
        self.is_code_error = is_code_error


def is_supported() -> bool:
    """True, если есть шанс запустить COM-автоматизацию (Windows + pywin32)."""
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # noqa: F401
    except ImportError:
        return False
    return True


def _extract_sub_name(code: str, target: Target) -> str:
    match = _SUB_NAME_RE.search(code)
    if match:
        return match.group(1)
    return _FALLBACK_SUB_NAMES[target]


def _friendly_automation_error(exc: Exception) -> str:
    text = str(exc)
    lowered = text.lower()
    if "programmatic access" in lowered or "vbproject" in lowered or "trust access" in lowered:
        return (
            "Office запрещает программный доступ к VBA-проекту. Включите "
            "один раз в Word/Excel: Файл → Параметры → Центр управления "
            "безопасностью → Параметры центра управления безопасностью → "
            "Параметры макросов → «Доверять доступ к объектной модели "
            "проектов VBA», затем повторите попытку."
        )
    return f"Не удалось выполнить VBA-код автоматически: {text}"


def _add_and_run_macro(vb_project, app, code: str, target: Target) -> Exception | None:
    """Вставляет код новым модулем в VBA-проект и запускает его.

    Возвращает исключение, если выполнение макроса прервалось ошибкой
    (сам вызов не поднимается — вызывающая сторона решает, что делать
    дальше, т.к. документ мог успеть частично сформироваться до ошибки).
    """
    try:
        component = vb_project.VBComponents.Add(_VBEXT_CT_STDMODULE)
    except Exception as exc:  # noqa: BLE001
        raise OfficeAutomationError(_friendly_automation_error(exc)) from exc

    component.CodeModule.AddFromString(code)
    sub_name = _extract_sub_name(code, target)
    try:
        app.Run(sub_name)
    except Exception as exc:  # noqa: BLE001
        return exc
    return None


def _run_office_app(target: Target, code: str, output_path: Path) -> Path:
    import win32com.client

    info = _TARGET_APP_INFO[target]
    app = win32com.client.Dispatch(info["prog_id"])
    app.Visible = False
    app.DisplayAlerts = info["alerts_value"]

    host_document = None
    result_document = None
    try:
        # Документ-носитель нужен только для того, чтобы было куда вставить
        # VBA-модуль перед запуском — сам сгенерированный макрос, по
        # инструкции в промпте (см. gemini_client.py, п.2 требований),
        # самодостаточен и создаёт СВОЙ НОВЫЙ документ/книгу с нуля
        # (Documents.Add/Workbooks.Add внутри Sub), а не пишет в host_document.
        host_document = getattr(app, info["collection_attr"]).Add()
        try:
            vb_project = host_document.VBProject
        except Exception as exc:  # noqa: BLE001
            raise OfficeAutomationError(_friendly_automation_error(exc)) from exc

        run_error = _add_and_run_macro(vb_project, app, code, target)

        # После запуска активным становится именно тот документ, который
        # реально создал и заполнил макрос (или host_document, если модель
        # не последовала инструкции и писала прямо в него) — в обоих
        # случаях это правильный объект для сохранения, в отличие от
        # host_document, который мы создали заранее вслепую.
        try:
            result_document = getattr(app, info["active_attr"])
        except Exception as exc:  # noqa: BLE001
            if run_error is not None:
                raise OfficeAutomationError(
                    _friendly_automation_error(run_error), is_code_error=True
                ) from run_error
            raise OfficeAutomationError(_friendly_automation_error(exc)) from exc

        # Независимо от того, успел ли макрос сам сохранить файл (см. п.5
        # промпта в gemini_client.py — он всегда пытается сделать SaveAs),
        # мы принудительно сохраняем результат туда, куда нужно приложению:
        # относительный путь внутри самого VBA ненадёжен и нам неизвестен.
        save_method = getattr(result_document, info["save_method"])
        try:
            save_method(str(output_path), **{info["format_kwarg"]: info["format_value"]})
        except Exception as save_exc:  # noqa: BLE001
            if run_error is not None:
                raise OfficeAutomationError(
                    _friendly_automation_error(run_error), is_code_error=True
                ) from run_error
            raise OfficeAutomationError(_friendly_automation_error(save_exc)) from save_exc

        if run_error is not None:
            # Сохранить успели, но макрос оборвался с ошибкой раньше своего
            # конца — содержимое файла может быть неполным, предупреждаем.
            raise OfficeAutomationError(
                _friendly_automation_error(run_error),
                partial_path=output_path,
                is_code_error=True,
            )
        return output_path
    finally:
        # host_document и result_document могут оказаться одним и тем же
        # документом (если макрос писал прямо в носитель) — тогда второй
        # Close() просто получит ошибку на уже закрытый объект, которую мы
        # здесь же и глушим, это ожидаемо и не является проблемой.
        for doc in (result_document, host_document):
            if doc is not None:
                try:
                    doc.Close(SaveChanges=False)
                except Exception:  # noqa: BLE001
                    pass
        try:
            app.Quit()
        except Exception:  # noqa: BLE001
            pass


def build_office_file(code: str, target: Target, output_path: Path) -> Path:
    """Выполняет `code` в реальном Word/Excel и сохраняет результат в output_path.

    Возвращает output_path при полном успехе. При ошибке поднимает
    OfficeAutomationError; если документ всё же успел частично
    сформироваться и сохраниться, путь к нему кладётся в
    `OfficeAutomationError.partial_path`.
    """
    if not is_supported():
        raise OfficeAutomationError(
            "Автоматическое выполнение VBA доступно только на Windows с "
            "установленным пакетом pywin32 и Microsoft Office (см. "
            "requirements.txt)."
        )

    import pythoncom

    # COM должен быть инициализирован в потоке, из которого идёт вызов —
    # эта функция вызывается из фонового QThread, а не из главного потока.
    pythoncom.CoInitialize()
    try:
        return _run_office_app(target, code, output_path)
    finally:
        pythoncom.CoUninitialize()
