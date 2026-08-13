"""Точка входа в приложение.

Запуск: python main.py
"""
from __future__ import annotations

import sys
import traceback

from PyQt6.QtWidgets import QApplication, QMessageBox


def _install_exception_hook(app: QApplication) -> None:
    """Показывает необработанные исключения в диалоге, а не молча падает
    (актуально для собранного .exe на Windows, где нет консоли)."""

    def handle(exc_type, exc_value, exc_tb) -> None:
        message = "".join(traceback.format_exception(exc_type, exc_value, exc_tb))
        sys.stderr.write(message)
        QMessageBox.critical(None, "Непредвиденная ошибка", message[-2000:])

    sys.excepthook = handle


def main() -> int:
    app = QApplication(sys.argv)
    _install_exception_hook(app)

    from style import APP_QSS, make_emoji_icon

    app.setStyleSheet(APP_QSS)
    app.setWindowIcon(make_emoji_icon("✨"))

    from main_window import MainWindow

    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
