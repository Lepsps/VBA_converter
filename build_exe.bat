@echo off
REM Сборка приложения в один .exe файл для Windows 10/11 с помощью PyInstaller.
REM Запускать в командной строке Windows из этой папки.

REM Принудительно переходим в папку, где лежит сам .bat-файл: при запуске
REM "от имени администратора" через UAC Windows часто стартует cmd.exe с
REM рабочей директорией C:\Windows\System32 независимо от того, откуда
REM реально запущен скрипт — без этой строки pip не находит requirements.txt.
cd /d "%~dp0"

pip install -r requirements.txt pyinstaller
if errorlevel 1 goto :error

pyinstaller --noconfirm --onefile --windowed --name "VBAConverter" --icon "icon\app_icon.ico" main.py
if errorlevel 1 goto :error

echo.
echo Готово! Файл VBAConverter.exe находится в папке dist
pause
goto :eof

:error
echo.
echo Произошла ошибка при сборке. Смотрите сообщения выше.
pause
