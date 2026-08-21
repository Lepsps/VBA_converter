"""Генерирует многоразмерную .ico-иконку для .exe из PNG-исходника в icon/.

Формат .ico для каждого размера хранит обычный PNG (поддерживается всеми
Windows начиная с Vista) — так не нужно вручную собирать BMP/DIB-структуры
для каждого размера. Используется только Qt (уже основная зависимость
проекта) и стандартная библиотека — новых зависимостей не требуется.

Запуск (один раз, при смене исходной картинки):
    env/bin/python tools/generate_icon.py
"""
from __future__ import annotations

import struct
import sys
from pathlib import Path

from PyQt6.QtCore import QBuffer, QIODevice, Qt
from PyQt6.QtGui import QImage
from PyQt6.QtWidgets import QApplication

SOURCE_PNG = Path(__file__).resolve().parent.parent / "icon" / "icons8-джаспер-ай-96.png"
OUTPUT_ICO = Path(__file__).resolve().parent.parent / "icon" / "app_icon.ico"

# Стандартный набор размеров для .ico: от значка в списке файлов (16) до
# крупного вида "Огромные значки" в проводнике (256). Источник — 96x96, для
# размеров больше исходного используется сглаженное увеличение (Qt
# SmoothTransformation) — небольшая потеря чёткости на 128/256 неизбежна и
# ожидаема, так как Windows в любом случае отобразит что-то отмасштабированное.
ICON_SIZES = [16, 24, 32, 48, 64, 96, 128, 256]


def _image_to_png_bytes(image: QImage) -> bytes:
    buffer = QBuffer()
    buffer.open(QIODevice.OpenModeFlag.WriteOnly)
    image.save(buffer, "PNG")
    return bytes(buffer.data())


def build_ico(source_path: Path, sizes: list[int]) -> bytes:
    source = QImage(str(source_path))
    if source.isNull():
        raise RuntimeError(f"Не удалось загрузить исходное изображение: {source_path}")

    entries: list[bytes] = []
    directory: list[tuple[int, int, int]] = []  # (size, byte_length, offset-заглушка)

    for size in sizes:
        scaled = source.scaled(
            size,
            size,
            Qt.AspectRatioMode.IgnoreAspectRatio,
            Qt.TransformationMode.SmoothTransformation,
        )
        png_bytes = _image_to_png_bytes(scaled)
        entries.append(png_bytes)
        directory.append((size, len(png_bytes), 0))

    header = struct.pack("<HHH", 0, 1, len(sizes))  # ICONDIR: reserved, type=icon, count

    dir_entries = b""
    data_offset = 6 + 16 * len(sizes)  # заголовок + все ICONDIRENTRY
    for (size, byte_length, _), _png in zip(directory, entries):
        wh_byte = 0 if size >= 256 else size  # 0 в байте означает 256px
        dir_entries += struct.pack(
            "<BBBBHHII",
            wh_byte,  # width
            wh_byte,  # height
            0,  # colorCount (0 = >=256 цветов)
            0,  # reserved
            1,  # planes
            32,  # bitCount
            byte_length,
            data_offset,
        )
        data_offset += byte_length

    return header + dir_entries + b"".join(entries)


def main() -> None:
    if not SOURCE_PNG.exists():
        print(f"Не найден исходник: {SOURCE_PNG}", file=sys.stderr)
        raise SystemExit(1)

    # QImage/QBuffer требуют существующего QApplication (или QGuiApplication)
    # даже для чисто оффскрин-обработки изображений.
    QApplication.instance() or QApplication([])

    ico_bytes = build_ico(SOURCE_PNG, ICON_SIZES)
    OUTPUT_ICO.write_bytes(ico_bytes)
    print(f"Готово: {OUTPUT_ICO} ({len(ico_bytes)} байт, {len(ICON_SIZES)} размеров)")


if __name__ == "__main__":
    main()
