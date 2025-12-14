@echo off
chcp 65001 >nul
title Telegram Bot - Маршруты
color 0A

echo ========================================
echo    Telegram Bot - Управление маршрутами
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

REM Проверка наличия зависимостей
python -c "import telegram" >nul 2>&1
if errorlevel 1 (
    echo [ИНФО] Установка зависимостей...
    python -m pip install python-telegram-bot python-dotenv
    if errorlevel 1 (
        echo [ОШИБКА] Не удалось установить зависимости!
        pause
        exit /b 1
    )
    echo [OK] Зависимости установлены
    echo.
)

echo [OK] Запуск бота...
echo.
echo ========================================
echo    Бот запущен! Нажмите Ctrl+C для остановки
echo ========================================
echo.

python bot.py

if errorlevel 1 (
    echo.
    echo [ОШИБКА] Бот завершился с ошибкой!
    pause
)

