"""Оформление приложения: палитра, QSS-стили и мелкие визуальные хелперы."""
from __future__ import annotations

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QColor, QFont, QIcon, QPainter, QPixmap
from PyQt6.QtWidgets import QGraphicsDropShadowEffect, QWidget

# ---------------------------------------------------------------- палитра
BG = "#eef1f8"
CARD_BG = "#ffffff"
TEXT_PRIMARY = "#1f2430"
TEXT_SECONDARY = "#6b7280"
BORDER = "#e3e6ef"
BORDER_STRONG = "#c7cce0"

WORD_GRAD = ("#2b6cb0", "#1a73e8")
WORD_GRAD_HOVER = ("#3579c2", "#2e83f0")
EXCEL_GRAD = ("#188038", "#34a853")
EXCEL_GRAD_HOVER = ("#1f9a45", "#3fbb5f")
ATTACH_GRAD = ("#8e44ad", "#d946a0")
ATTACH_GRAD_HOVER = ("#9d52bd", "#e85cb0")

SUCCESS = "#188038"
ERROR = "#d93025"
WARNING = "#b06a00"
INFO = "#1a73e8"
DISABLED_BG = "#c9ccd6"

APP_QSS = f"""
* {{
    font-family: "Segoe UI", "Noto Sans", sans-serif;
}}

QMainWindow, QDialog {{
    background: {BG};
}}

QLabel {{
    color: {TEXT_PRIMARY};
}}

QLabel[role="subtitle"] {{
    color: {TEXT_SECONDARY};
    font-size: 12px;
}}

QLabel[role="hint"] {{
    color: {TEXT_SECONDARY};
    font-size: 12.5px;
}}

QWidget#card {{
    background: {CARD_BG};
    border-radius: 18px;
}}

QScrollArea#mainScroll {{
    background: {BG};
    border: none;
}}

QWidget#scrollContent {{
    background: {BG};
}}

QMenuBar {{
    background: transparent;
    padding: 4px;
    color: {TEXT_PRIMARY};
}}
QMenuBar::item {{
    padding: 6px 12px;
    border-radius: 6px;
}}
QMenuBar::item:selected {{
    background: {BORDER};
}}
QMenu {{
    background: {CARD_BG};
    border: 1px solid {BORDER};
    border-radius: 8px;
    padding: 4px;
}}
QMenu::item {{
    padding: 6px 20px;
    border-radius: 6px;
    color: {TEXT_PRIMARY};
}}
QMenu::item:selected {{
    background: {BG};
}}

QPushButton#wordButton, QPushButton#excelButton {{
    color: white;
    border: none;
    border-radius: 14px;
    font-size: 15px;
    font-weight: 600;
    padding: 14px 18px;
}}
QPushButton#wordButton {{
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
        stop:0 {WORD_GRAD[0]}, stop:1 {WORD_GRAD[1]});
}}
QPushButton#wordButton:hover {{
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
        stop:0 {WORD_GRAD_HOVER[0]}, stop:1 {WORD_GRAD_HOVER[1]});
}}
QPushButton#wordButton:pressed {{
    background: {WORD_GRAD[0]};
}}
QPushButton#excelButton {{
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
        stop:0 {EXCEL_GRAD[0]}, stop:1 {EXCEL_GRAD[1]});
}}
QPushButton#excelButton:hover {{
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
        stop:0 {EXCEL_GRAD_HOVER[0]}, stop:1 {EXCEL_GRAD_HOVER[1]});
}}
QPushButton#excelButton:pressed {{
    background: {EXCEL_GRAD[0]};
}}
QPushButton#wordButton:disabled, QPushButton#excelButton:disabled {{
    background: {DISABLED_BG};
    color: #f2f3f6;
}}

QPushButton#attachButton {{
    color: white;
    border: none;
    border-radius: 24px;
    font-size: 19px;
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
        stop:0 {ATTACH_GRAD[0]}, stop:1 {ATTACH_GRAD[1]});
}}
QPushButton#attachButton:hover {{
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
        stop:0 {ATTACH_GRAD_HOVER[0]}, stop:1 {ATTACH_GRAD_HOVER[1]});
}}
QPushButton#attachButton:pressed {{
    background: {ATTACH_GRAD[0]};
}}
QPushButton#attachButton:disabled {{
    background: {DISABLED_BG};
}}

QPushButton#linkButton {{
    color: {TEXT_SECONDARY};
    border: none;
    background: transparent;
    text-decoration: underline;
    font-size: 12.5px;
}}
QPushButton#linkButton:hover {{
    color: {TEXT_PRIMARY};
}}
QPushButton#linkButton:disabled {{
    color: {BORDER_STRONG};
}}

QListWidget#filesList {{
    background: {BG};
    border: 1.5px dashed {BORDER_STRONG};
    border-radius: 12px;
    padding: 6px;
    font-size: 13px;
    color: {TEXT_PRIMARY};
}}
QListWidget#filesList::item {{
    padding: 6px 8px;
    border-radius: 8px;
    margin: 2px 0;
}}
QListWidget#filesList::item:selected {{
    background: #dde3f5;
    color: {TEXT_PRIMARY};
}}

QLabel#statusPill {{
    border-radius: 10px;
    padding: 8px 14px;
    font-size: 12.5px;
    font-weight: 600;
}}

QProgressBar#busyBar {{
    border: none;
    border-radius: 3px;
    background: {BORDER};
    height: 6px;
}}
QProgressBar#busyBar::chunk {{
    border-radius: 3px;
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
        stop:0 {ATTACH_GRAD[0]}, stop:1 {WORD_GRAD[1]});
}}

QLineEdit, QComboBox {{
    background: {CARD_BG};
    border: 1.5px solid {BORDER};
    border-radius: 8px;
    padding: 7px 10px;
    color: {TEXT_PRIMARY};
    selection-background-color: {ATTACH_GRAD[1]};
}}
QLineEdit:focus, QComboBox:focus {{
    border: 1.5px solid {ATTACH_GRAD[1]};
}}

QDialogButtonBox QPushButton, QMessageBox QPushButton {{
    border-radius: 8px;
    padding: 6px 16px;
    background: {BG};
    border: 1.5px solid {BORDER};
}}
QDialogButtonBox QPushButton:hover, QMessageBox QPushButton:hover {{
    background: {BORDER};
}}

QStatusBar {{
    background: transparent;
    color: {TEXT_SECONDARY};
}}
"""


def lerp_color(c1: str, c2: str, t: float) -> str:
    """Линейно смешивает два HEX-цвета (t от 0 до 1) — используется для
    плавного градиента цифр-бейджей в инструкции."""
    a, b = QColor(c1), QColor(c2)
    r = round(a.red() + (b.red() - a.red()) * t)
    g = round(a.green() + (b.green() - a.green()) * t)
    bl = round(a.blue() + (b.blue() - a.blue()) * t)
    return QColor(r, g, bl).name()


def step_badge_style(t: float) -> str:
    """Стиль круглого номера шага в инструкции, t от 0 (первый шаг) до 1 (последний)."""
    color = lerp_color(ATTACH_GRAD[0], WORD_GRAD[1], t)
    return (
        f"background: {color}; color: white; font-weight: 700; font-size: 13px; "
        "border-radius: 14px;"
    )


def status_pill_style(kind: str) -> str:
    """Возвращает inline-стиль для статусного 'бейджа' в зависимости от состояния."""
    colors = {
        "idle": (TEXT_SECONDARY, "#e7e9f2"),
        "busy": (INFO, "#dbe8fd"),
        "success": (SUCCESS, "#dcf3e2"),
        "error": (ERROR, "#fbe0dd"),
    }
    fg, bg = colors.get(kind, colors["idle"])
    return f"color: {fg}; background: {bg};"


def apply_shadow(widget: QWidget, blur: int = 32, y_offset: int = 8, alpha: int = 40) -> None:
    """Добавляет мягкую тень под виджет (используется для карточки и кнопок)."""
    effect = QGraphicsDropShadowEffect(widget)
    effect.setBlurRadius(blur)
    effect.setOffset(0, y_offset)
    effect.setColor(QColor(31, 36, 48, alpha))
    widget.setGraphicsEffect(effect)


def make_emoji_icon(emoji: str, size: int = 64) -> QIcon:
    """Рисует эмодзи на прозрачном QPixmap и возвращает как QIcon —
    удобный способ получить иконку приложения без внешних файлов."""
    pixmap = QPixmap(size, size)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    font = QFont("Segoe UI Emoji")
    font.setPixelSize(int(size * 0.78))
    painter.setFont(font)
    painter.drawText(pixmap.rect(), Qt.AlignmentFlag.AlignCenter, emoji)
    painter.end()
    return QIcon(pixmap)
