@echo off
chcp 65001 >nul
echo === Сборка "Учёт" ===

if not exist libs (
    echo [1/3] Установка зависимостей в libs\ ...
    python -m pip install --target libs ttkbootstrap tkinterdnd2 openpyxl matplotlib xlrd
    if errorlevel 1 (
        echo ОШИБКА: pip завершился с ошибкой
        pause
        exit /b 1
    )
) else (
    echo [1/3] Папка libs\ уже существует — пропускаем
)

echo [2/3] Проверка PyInstaller ...
python -m PyInstaller --version >nul 2>&1
if errorlevel 1 (
    echo Установка PyInstaller ...
    python -m pip install pyinstaller
)

echo [3/3] Сборка .exe ...
python -m PyInstaller build.spec --clean --noconfirm
if errorlevel 1 (
    echo ОШИБКА сборки
    pause
    exit /b 1
)

echo.
echo === Готово: dist\Учёт.exe ===
pause
