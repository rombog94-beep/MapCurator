@echo off
chcp 65001 >nul
echo Установка зависимостей...
python -m pip install python-telegram-bot python-dotenv
echo.
echo Запуск бота...
python bot.py

