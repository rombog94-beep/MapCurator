@echo off
chcp 65001 >nul
title Установка зависимостей
color 0B

echo ========================================
echo    Установка зависимостей для бота
echo ========================================
echo.

REM Проверка наличия Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [ОШИБКА] Python не найден!
    echo Установите Python с https://www.python.org/
    pause
    exit /b 1
)

echo [OK] Python найден
echo.
echo [ИНФО] Установка зависимостей...
echo.

python -m pip install --upgrade pip
python -m pip install python-telegram-bot python-dotenv

if errorlevel 1 (
    echo.
    echo [ОШИБКА] Не удалось установить зависимости!
    pause
    exit /b 1
)

echo.
echo [OK] Все зависимости успешно установлены!
echo.
pause

