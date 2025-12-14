import os
import json
from datetime import datetime
from typing import Dict, List, Optional
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application,
    CommandHandler,
    CallbackQueryHandler,
    MessageHandler,
    ConversationHandler,
    ContextTypes,
    filters
)
from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment

try:
    from geopy.distance import geodesic
    from geopy.geocoders import Nominatim
    GEOPY_AVAILABLE = True
except ImportError:
    GEOPY_AVAILABLE = False

try:
    import pandas as pd
    PANDAS_AVAILABLE = True
except ImportError:
    PANDAS_AVAILABLE = False

load_dotenv()

# Состояния для ConversationHandler
WAITING_FOR_ROUTE_NAME, WAITING_FOR_POINT_NAME, WAITING_FOR_POINT_QUANTITY, WAITING_FOR_POINT_NOTES, \
WAITING_FOR_FINAL_NOTES, WAITING_FOR_EDIT_ROUTE_NAME, WAITING_FOR_EDIT_POINT_NAME, \
WAITING_FOR_EDIT_POINT_QUANTITY, WAITING_FOR_EDIT_POINT_NOTES, WAITING_FOR_NEW_ROUTE_NAME, \
WAITING_FOR_COORDINATES, WAITING_FOR_SEARCH, WAITING_FOR_IMPORT_FILE = range(13)

# Путь к папке с данными
DATA_DIR = "data"
ROUTES_FILE = os.path.join(DATA_DIR, "routes.json")
ACTIVE_ROUTES_FILE = os.path.join(DATA_DIR, "active_routes.json")
STATISTICS_FILE = os.path.join(DATA_DIR, "statistics.json")
HISTORY_FILE = os.path.join(DATA_DIR, "history.json")


def ensure_data_dir():
    """Создает папку для данных, если её нет"""
    if not os.path.exists(DATA_DIR):
        os.makedirs(DATA_DIR)


def load_routes() -> Dict:
    """Загружает маршруты из файла"""
    ensure_data_dir()
    if os.path.exists(ROUTES_FILE):
        with open(ROUTES_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}


def save_routes(routes: Dict):
    """Сохраняет маршруты в файл"""
    ensure_data_dir()
    with open(ROUTES_FILE, 'w', encoding='utf-8') as f:
        json.dump(routes, f, ensure_ascii=False, indent=2)


def load_active_routes() -> Dict:
    """Загружает активные маршруты (текущие прохождения)"""
    ensure_data_dir()
    if os.path.exists(ACTIVE_ROUTES_FILE):
        with open(ACTIVE_ROUTES_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}


def save_active_routes(active_routes: Dict):
    """Сохраняет активные маршруты"""
    ensure_data_dir()
    with open(ACTIVE_ROUTES_FILE, 'w', encoding='utf-8') as f:
        json.dump(active_routes, f, ensure_ascii=False, indent=2)


def load_statistics() -> Dict:
    """Загружает статистику"""
    ensure_data_dir()
    if os.path.exists(STATISTICS_FILE):
        with open(STATISTICS_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}


def save_statistics(statistics: Dict):
    """Сохраняет статистику"""
    ensure_data_dir()
    with open(STATISTICS_FILE, 'w', encoding='utf-8') as f:
        json.dump(statistics, f, ensure_ascii=False, indent=2)


def load_history() -> Dict:
    """Загружает историю прохождений"""
    ensure_data_dir()
    if os.path.exists(HISTORY_FILE):
        with open(HISTORY_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return {}


def save_history(history: Dict):
    """Сохраняет историю"""
    ensure_data_dir()
    with open(HISTORY_FILE, 'w', encoding='utf-8') as f:
        json.dump(history, f, ensure_ascii=False, indent=2)


def get_coordinates_from_address(address: str) -> Optional[tuple]:
    """Получает координаты по адресу"""
    if not GEOPY_AVAILABLE:
        return None
    try:
        geolocator = Nominatim(user_agent="route_bot")
        location = geolocator.geocode(address, timeout=10)
        if location:
            return (location.latitude, location.longitude)
    except:
        pass
    return None


def calculate_distance(coord1: tuple, coord2: tuple) -> float:
    """Вычисляет расстояние между двумя точками в километрах"""
    if not GEOPY_AVAILABLE:
        return 0.0
    try:
        return geodesic(coord1, coord2).kilometers
    except:
        return 0.0


def get_main_menu_keyboard():
    """Создает главное меню с кнопками"""
    keyboard = [
        [InlineKeyboardButton("➕ Создать маршрут", callback_data="menu_new_route")],
        [InlineKeyboardButton("📋 Мои маршруты", callback_data="menu_my_routes")],
        [InlineKeyboardButton("📍 Добавить точку", callback_data="menu_add_point")],
        [InlineKeyboardButton("✏️ Редактировать маршрут", callback_data="menu_edit_route")],
        [InlineKeyboardButton("🚗 Начать маршрут", callback_data="menu_start_route")],
        [
            InlineKeyboardButton("📊 Статистика", callback_data="menu_statistics"),
            InlineKeyboardButton("🔍 Поиск", callback_data="menu_search")
        ],
        [
            InlineKeyboardButton("📤 Импорт", callback_data="menu_import"),
            InlineKeyboardButton("📥 Экспорт", callback_data="menu_export")
        ],
        [InlineKeyboardButton("ℹ️ Справка", callback_data="menu_help")]
    ]
    return InlineKeyboardMarkup(keyboard)


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик команды /start"""
    welcome_text = """
🚗 Добро пожаловать в бота управления маршрутами!

Выберите действие из меню ниже:
"""
    reply_markup = get_main_menu_keyboard()
    
    if update.message:
        await update.message.reply_text(welcome_text, reply_markup=reply_markup)
    elif update.callback_query:
        await update.callback_query.edit_message_text(welcome_text, reply_markup=reply_markup)
        await update.callback_query.answer()


async def show_main_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Показывает главное меню"""
    query = update.callback_query
    await query.answer()
    
    welcome_text = """
🚗 Главное меню

Выберите действие:
"""
    reply_markup = get_main_menu_keyboard()
    await query.edit_message_text(welcome_text, reply_markup=reply_markup)


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик команды /help"""
    help_text = """
📖 Справка по использованию бота:

1️⃣ Создание маршрута:
   Нажмите "➕ Создать маршрут" и введите название

2️⃣ Добавление точек:
   Нажмите "📍 Добавить точку" и выберите маршрут
   Для каждой точки укажите:
   - Название/адрес
   - Количество товара (можно пропустить)
   - Пометки (можно пропустить)

3️⃣ Прохождение маршрута:
   Нажмите "🚗 Начать маршрут" и выберите маршрут
   Бот будет показывать точки по очереди
   Нажмите "✅ Проехал" когда проехали точку
   Следующая точка появится автоматически

4️⃣ Просмотр маршрутов:
   Нажмите "📋 Мои маршруты" чтобы посмотреть все маршруты
"""
    keyboard = [[InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    if update.message:
        await update.message.reply_text(help_text, reply_markup=reply_markup)
    elif update.callback_query:
        await update.callback_query.edit_message_text(help_text, reply_markup=reply_markup)
        await update.callback_query.answer()


async def new_route(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начинает создание нового маршрута"""
    text = "📝 Введите название нового маршрута:\n\n(или нажмите /cancel для отмены)"
    keyboard = [[InlineKeyboardButton("❌ Отмена", callback_data="cancel_operation")]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    if update.message:
        await update.message.reply_text(text, reply_markup=reply_markup)
    elif update.callback_query:
        await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
        await update.callback_query.answer()
    
    return WAITING_FOR_ROUTE_NAME


async def route_name_received(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает название маршрута"""
    route_name = update.message.text.strip()
    user_id = str(update.effective_user.id)
    
    routes = load_routes()
    if user_id not in routes:
        routes[user_id] = {}
    
    if route_name in routes[user_id]:
        keyboard = [[InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.message.reply_text(
            f"⚠️ Маршрут '{route_name}' уже существует. Используйте другое название.",
            reply_markup=reply_markup
        )
        return WAITING_FOR_ROUTE_NAME
    
    routes[user_id][route_name] = {
        "points": [],
        "created_at": datetime.now().isoformat()
    }
    save_routes(routes)
    
    text = f"✅ Маршрут '{route_name}' создан!\n\n"
    text += "Теперь добавьте точки к маршруту."
    keyboard = [
        [InlineKeyboardButton("📍 Добавить точку", callback_data="menu_add_point")],
        [InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(text, reply_markup=reply_markup)
    return ConversationHandler.END


async def my_routes(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Показывает все маршруты пользователя"""
    user_id = str(update.effective_user.id)
    routes = load_routes()
    
    if user_id not in routes or not routes[user_id]:
        text = "📭 У вас пока нет маршрутов.\n\nСоздайте первый маршрут!"
        keyboard = [
            [InlineKeyboardButton("➕ Создать маршрут", callback_data="menu_new_route")],
            [InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]
        ]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        if update.message:
            await update.message.reply_text(text, reply_markup=reply_markup)
        elif update.callback_query:
            await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
            await update.callback_query.answer()
        return
    
    text = "📋 Ваши маршруты:\n\n"
    for route_name, route_data in routes[user_id].items():
        points_count = len(route_data.get("points", []))
        text += f"📍 {route_name}\n"
        text += f"   Точек: {points_count}\n\n"
    
    keyboard = [[InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    if update.message:
        await update.message.reply_text(text, reply_markup=reply_markup)
    elif update.callback_query:
        await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
        await update.callback_query.answer()


async def add_point_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начинает добавление точки к маршруту"""
    # Обрабатываем callback_query если он есть
    if update.callback_query:
        await update.callback_query.answer()
    
    # Очищаем предыдущие данные на случай, если ConversationHandler был активен
    context.user_data.pop("current_route", None)
    context.user_data.pop("current_point", None)
    
    # Принудительно сбрасываем состояние ConversationHandler
    # ConversationHandler хранит состояние в ключе, который начинается с имени обработчика
    # Очищаем все ключи, связанные с состоянием
    # В python-telegram-bot состояние хранится в ключе вида: (handler_name, chat_id, user_id)
    # Но проще всего просто очистить все временные ключи
    keys_to_remove = []
    for key in list(context.user_data.keys()):
        # Удаляем ключи, которые могут быть связаны с состоянием ConversationHandler
        if isinstance(key, tuple) or (isinstance(key, str) and key.startswith('_')):
            keys_to_remove.append(key)
    for key in keys_to_remove:
        context.user_data.pop(key, None)
    
    user_id = str(update.effective_user.id)
    routes = load_routes()
    
    if user_id not in routes or not routes[user_id]:
        text = "⚠️ У вас нет маршрутов. Сначала создайте маршрут!"
        keyboard = [
            [InlineKeyboardButton("➕ Создать маршрут", callback_data="menu_new_route")],
            [InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]
        ]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        if update.message:
            await update.message.reply_text(text, reply_markup=reply_markup)
        elif update.callback_query:
            await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
            await update.callback_query.answer()
        return ConversationHandler.END
    
    # Создаем клавиатуру с маршрутами
    keyboard = []
    for route_name in routes[user_id].keys():
        points_count = len(routes[user_id][route_name].get("points", []))
        keyboard.append([InlineKeyboardButton(
            f"📍 {route_name} ({points_count} точек)", 
            callback_data=f"select_route_{route_name}"
        )])
    keyboard.append([InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")])
    
    reply_markup = InlineKeyboardMarkup(keyboard)
    text = "📌 Выберите маршрут, к которому хотите добавить точку:"
    
    if update.message:
        await update.message.reply_text(text, reply_markup=reply_markup)
    elif update.callback_query:
        await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
        await update.callback_query.answer()
    
    return WAITING_FOR_POINT_NAME


async def route_selected(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает выбор маршрута для добавления точки"""
    query = update.callback_query
    await query.answer()
    
    route_name = query.data.replace("select_route_", "")
    context.user_data["current_route"] = route_name
    
    text = f"📍 Добавление точки к маршруту '{route_name}'\n\n"
    text += "Введите название/адрес точки:\n"
    text += "(или /cancel для отмены)"
    
    keyboard = [[InlineKeyboardButton("❌ Отмена", callback_data="cancel_operation")]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await query.edit_message_text(text, reply_markup=reply_markup)
    return WAITING_FOR_POINT_NAME


async def point_name_received(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает название точки"""
    point_name = update.message.text.strip()
    context.user_data["current_point"] = {"name": point_name}
    
    await update.message.reply_text(
        f"📦 Введите количество товара для точки '{point_name}':\n"
        f"(или отправьте '0' или '-' чтобы пропустить)"
    )
    return WAITING_FOR_POINT_QUANTITY


async def point_quantity_received(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает количество товара"""
    quantity = update.message.text.strip()
    if quantity.lower() in ['-', '0', 'нет', 'н']:
        quantity = ""
    
    context.user_data["current_point"]["quantity"] = quantity
    
    await update.message.reply_text(
        "📝 Введите пометки для этой точки:\n"
        "(или отправьте '-' чтобы пропустить)"
    )
    return WAITING_FOR_POINT_NOTES


async def point_notes_received(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает пометки и сохраняет точку"""
    notes = update.message.text.strip()
    if notes == '-':
        notes = ""
    
    user_id = str(update.effective_user.id)
    route_name = context.user_data.get("current_route")
    point_data = context.user_data.get("current_point", {})
    
    routes = load_routes()
    if user_id in routes and route_name in routes[user_id]:
        point = {
            "name": point_data.get("name", ""),
            "quantity": point_data.get("quantity", ""),
            "notes": notes,
            "completed": False,
            "final_notes": "",
            "completed_at": None
        }
        routes[user_id][route_name]["points"].append(point)
        save_routes(routes)
        
        text = f"✅ Точка добавлена в маршрут '{route_name}':\n\n"
        text += f"📍 {point['name']}\n"
        if point['quantity']:
            text += f"📦 Товар: {point['quantity']}\n"
        if point['notes']:
            text += f"📝 Пометки: {point['notes']}\n"
        
        keyboard = [
            [InlineKeyboardButton("📍 Добавить еще точку", callback_data="menu_add_point")],
            [InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]
        ]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        await update.message.reply_text(text, reply_markup=reply_markup)
        
        # Очищаем временные данные
        context.user_data.pop("current_route", None)
        context.user_data.pop("current_point", None)
        
        # Явно завершаем ConversationHandler
        return ConversationHandler.END
    else:
        keyboard = [[InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.message.reply_text("❌ Ошибка: маршрут не найден", reply_markup=reply_markup)
        return ConversationHandler.END


async def start_route(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начинает прохождение маршрута"""
    user_id = str(update.effective_user.id)
    routes = load_routes()
    
    if user_id not in routes or not routes[user_id]:
        text = "⚠️ У вас нет маршрутов. Сначала создайте маршрут!"
        keyboard = [
            [InlineKeyboardButton("➕ Создать маршрут", callback_data="menu_new_route")],
            [InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]
        ]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        if update.message:
            await update.message.reply_text(text, reply_markup=reply_markup)
        elif update.callback_query:
            await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
            await update.callback_query.answer()
        return
    
    # Фильтруем маршруты с точками
    routes_with_points = {
        name: data for name, data in routes[user_id].items()
        if data.get("points")
    }
    
    if not routes_with_points:
        text = "⚠️ У вас нет маршрутов с точками. Добавьте точки к маршруту!"
        keyboard = [
            [InlineKeyboardButton("📍 Добавить точку", callback_data="menu_add_point")],
            [InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]
        ]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        if update.message:
            await update.message.reply_text(text, reply_markup=reply_markup)
        elif update.callback_query:
            await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
            await update.callback_query.answer()
        return
    
    # Создаем клавиатуру с маршрутами
    keyboard = []
    for route_name, route_data in routes_with_points.items():
        points_count = len(route_data.get("points", []))
        keyboard.append([InlineKeyboardButton(
            f"🚗 {route_name} ({points_count} точек)", 
            callback_data=f"start_route_{route_name}"
        )])
    keyboard.append([InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")])
    
    reply_markup = InlineKeyboardMarkup(keyboard)
    text = "🚗 Выберите маршрут для прохождения:"
    
    if update.message:
        await update.message.reply_text(text, reply_markup=reply_markup)
    elif update.callback_query:
        await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
        await update.callback_query.answer()


async def route_started(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает начало прохождения маршрута"""
    query = update.callback_query
    await query.answer()
    
    route_name = query.data.replace("start_route_", "")
    user_id = str(query.from_user.id)
    
    routes = load_routes()
    if user_id not in routes or route_name not in routes[user_id]:
        await query.edit_message_text("❌ Маршрут не найден")
        return
    
    # Сбрасываем статус прохождения всех точек
    for point in routes[user_id][route_name]["points"]:
        point["completed"] = False
    save_routes(routes)
    
    # Сохраняем активный маршрут
    active_routes = load_active_routes()
    active_routes[user_id] = {
        "route_name": route_name,
        "current_point_index": 0,
        "start_time": datetime.now().isoformat()
    }
    save_active_routes(active_routes)
    
    # Показываем первую точку
    await show_current_point(query, user_id, route_name, 0)


async def show_current_point(query, user_id: str, route_name: str, point_index: int):
    """Показывает текущую точку маршрута"""
    routes = load_routes()
    points = routes[user_id][route_name]["points"]
    
    if point_index >= len(points):
        text = f"🎉 Маршрут '{route_name}' завершен!\n\n"
        text += f"✅ Все {len(points)} точек пройдены!"
        
        keyboard = [
            [InlineKeyboardButton("📊 Скачать отчет Excel", callback_data=f"generate_excel_{route_name}")],
            [InlineKeyboardButton("🚗 Начать другой маршрут", callback_data="menu_start_route")],
            [InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]
        ]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        await query.edit_message_text(text, reply_markup=reply_markup)
        
        # Удаляем активный маршрут
        active_routes = load_active_routes()
        active_routes.pop(user_id, None)
        save_active_routes(active_routes)
        return
    
    point = points[point_index]
    total_points = len(points)
    
    # Прогресс-бар
    progress = "█" * (point_index + 1) + "░" * (total_points - point_index - 1)
    
    text = f"📍 Точка {point_index + 1} из {total_points}\n"
    text += f"Маршрут: {route_name}\n"
    text += f"Прогресс: {progress}\n\n"
    text += f"📍 {point['name']}\n"
    
    if point.get('quantity'):
        text += f"📦 Товар: {point['quantity']}\n"
    
    if point.get('notes'):
        text += f"📝 Пометки: {point['notes']}\n"
    
    keyboard = [
        [InlineKeyboardButton("✅ Проехал", callback_data=f"complete_point_{point_index}")],
    ]
    
    # Добавляем кнопки карт если есть координаты
    if point.get('coordinates'):
        lat, lon = point['coordinates']
        keyboard.append([
            InlineKeyboardButton("🗺️ Яндекс Карты", url=f"https://yandex.ru/maps/?pt={lon},{lat}&z=17"),
            InlineKeyboardButton("🗺️ Google Maps", url=f"https://www.google.com/maps?q={lat},{lon}")
        ])
    
    keyboard.append([InlineKeyboardButton("⏹️ Остановить маршрут", callback_data="stop_route")])
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await query.edit_message_text(text, reply_markup=reply_markup)


async def point_completed(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает отметку о прохождении точки - запрашивает итоговую заметку"""
    query = update.callback_query
    await query.answer()
    
    point_index = int(query.data.replace("complete_point_", ""))
    user_id = str(query.from_user.id)
    
    active_routes = load_active_routes()
    if user_id not in active_routes:
        await query.edit_message_text("❌ Активный маршрут не найден")
        return ConversationHandler.END
    
    route_name = active_routes[user_id]["route_name"]
    
    # Сохраняем индекс точки для последующей обработки
    context.user_data["completing_point_index"] = point_index
    context.user_data["completing_route_name"] = route_name
    
    # Запрашиваем итоговую заметку
    routes = load_routes()
    if user_id in routes and route_name in routes[user_id]:
        points = routes[user_id][route_name]["points"]
        if point_index < len(points):
            point = points[point_index]
            text = f"✅ Точка '{point['name']}' пройдена!\n\n"
            text += "📝 Введите итоговую заметку для этой точки:\n"
            text += "(или отправьте '-' чтобы пропустить)"
            
            await query.message.reply_text(text)
            return WAITING_FOR_FINAL_NOTES
    
    await query.edit_message_text("❌ Ошибка: точка не найдена")
    return ConversationHandler.END


async def final_notes_received(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает итоговую заметку и завершает точку"""
    final_notes = update.message.text.strip()
    if final_notes == '-':
        final_notes = ""
    
    user_id = str(update.effective_user.id)
    point_index = context.user_data.get("completing_point_index")
    route_name = context.user_data.get("completing_route_name")
    
    # Очищаем временные данные
    context.user_data.pop("completing_point_index", None)
    context.user_data.pop("completing_route_name", None)
    
    routes = load_routes()
    active_routes = load_active_routes()
    
    if user_id in routes and route_name in routes[user_id]:
        points = routes[user_id][route_name]["points"]
        if point_index < len(points):
            # Сохраняем итоговую заметку и время завершения
            points[point_index]["completed"] = True
            points[point_index]["final_notes"] = final_notes
            points[point_index]["completed_at"] = datetime.now().isoformat()
            save_routes(routes)
            
            # Переходим к следующей точке
            next_index = point_index + 1
            active_routes[user_id]["current_point_index"] = next_index
            save_active_routes(active_routes)
            
            # Показываем следующую точку
            query = update.callback_query if update.callback_query else None
            if query:
                await show_current_point(query, user_id, route_name, next_index)
            else:
                # Если это сообщение, создаем новый query объект
                await show_current_point_message(update, user_id, route_name, next_index)
            return ConversationHandler.END
    
    await update.message.reply_text("❌ Ошибка: точка не найдена")
    return ConversationHandler.END


async def show_current_point_message(update: Update, user_id: str, route_name: str, point_index: int):
    """Показывает текущую точку маршрута через сообщение"""
    routes = load_routes()
    points = routes[user_id][route_name]["points"]
    
    if point_index >= len(points):
        text = f"🎉 Маршрут '{route_name}' завершен!\n\n"
        text += f"✅ Все {len(points)} точек пройдены!"
        
        keyboard = [
            [InlineKeyboardButton("📊 Скачать отчет Excel", callback_data=f"generate_excel_{route_name}")],
            [InlineKeyboardButton("🚗 Начать другой маршрут", callback_data="menu_start_route")],
            [InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]
        ]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        await update.message.reply_text(text, reply_markup=reply_markup)
        
        # Удаляем активный маршрут
        active_routes = load_active_routes()
        active_routes.pop(user_id, None)
        save_active_routes(active_routes)
        return
    
    point = points[point_index]
    total_points = len(points)
    
    # Прогресс-бар
    progress = "█" * (point_index + 1) + "░" * (total_points - point_index - 1)
    
    text = f"📍 Точка {point_index + 1} из {total_points}\n"
    text += f"Маршрут: {route_name}\n"
    text += f"Прогресс: {progress}\n\n"
    text += f"📍 {point['name']}\n"
    
    if point.get('quantity'):
        text += f"📦 Товар: {point['quantity']}\n"
    
    if point.get('notes'):
        text += f"📝 Пометки: {point['notes']}\n"
    
    keyboard = [
        [InlineKeyboardButton("✅ Проехал", callback_data=f"complete_point_{point_index}")],
    ]
    
    # Добавляем кнопки карт если есть координаты
    if point.get('coordinates'):
        lat, lon = point['coordinates']
        keyboard.append([
            InlineKeyboardButton("🗺️ Яндекс Карты", url=f"https://yandex.ru/maps/?pt={lon},{lat}&z=17"),
            InlineKeyboardButton("🗺️ Google Maps", url=f"https://www.google.com/maps?q={lat},{lon}")
        ])
    
    keyboard.append([InlineKeyboardButton("⏹️ Остановить маршрут", callback_data="stop_route")])
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(text, reply_markup=reply_markup)


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Отменяет текущую операцию"""
    text = "❌ Операция отменена"
    reply_markup = get_main_menu_keyboard()
    
    # Очищаем временные данные
    context.user_data.pop("current_route", None)
    context.user_data.pop("current_point", None)
    
    if update.message:
        await update.message.reply_text(text, reply_markup=reply_markup)
    elif update.callback_query:
        await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
        await update.callback_query.answer()
    
    return ConversationHandler.END


async def cancel_operation(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик кнопки отмены"""
    query = update.callback_query
    await query.answer()
    
    # Очищаем временные данные
    context.user_data.pop("current_route", None)
    context.user_data.pop("current_point", None)
    
    # Явно завершаем ConversationHandler
    await show_main_menu(update, context)
    return ConversationHandler.END


async def stop_route(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Останавливает прохождение маршрута"""
    query = update.callback_query
    await query.answer()
    
    user_id = str(query.from_user.id)
    active_routes = load_active_routes()
    
    if user_id in active_routes:
        route_name = active_routes[user_id]["route_name"]
        active_routes.pop(user_id, None)
        save_active_routes(active_routes)
        
        text = f"⏹️ Прохождение маршрута '{route_name}' остановлено."
    else:
        text = "❌ Активный маршрут не найден"
    
    keyboard = [
        [InlineKeyboardButton("🚗 Начать маршрут", callback_data="menu_start_route")],
        [InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await query.edit_message_text(text, reply_markup=reply_markup)


async def generate_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Генерирует Excel файл с отчетом о маршруте"""
    query = update.callback_query
    await query.answer()
    
    route_name = query.data.replace("generate_excel_", "")
    user_id = str(query.from_user.id)
    
    routes = load_routes()
    if user_id not in routes or route_name not in routes[user_id]:
        await query.edit_message_text("❌ Маршрут не найден")
        return
    
    points = routes[user_id][route_name]["points"]
    if not points:
        await query.edit_message_text("❌ В маршруте нет точек")
        return
    
    # Создаем Excel файл
    wb = Workbook()
    ws = wb.active
    ws.title = "Маршрут"
    
    # Заголовки
    headers = ["Адрес", "Время завершения", "Итоговая заметка"]
    ws.append(headers)
    
    # Стили для заголовков
    header_font = Font(bold=True)
    header_alignment = Alignment(horizontal='center', vertical='center')
    
    for col in range(1, 4):
        cell = ws.cell(row=1, column=col)
        cell.font = header_font
        cell.alignment = header_alignment
    
    # Данные
    for point in points:
        address = point.get("name", "")
        
        # Время завершения
        completed_at = point.get("completed_at", "")
        if completed_at:
            try:
                dt = datetime.fromisoformat(completed_at)
                time_str = dt.strftime("%d.%m.%Y %H:%M:%S")
            except:
                time_str = completed_at
        else:
            time_str = "Не завершено"
        
        # Итоговая заметка
        final_notes = point.get("final_notes", "")
        
        ws.append([address, time_str, final_notes])
    
    # Автоматическая ширина столбцов
    ws.column_dimensions['A'].width = 30
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 50
    
    # Сохраняем файл
    excel_filename = f"{route_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    excel_path = os.path.join(DATA_DIR, excel_filename)
    wb.save(excel_path)
    
    # Отправляем файл пользователю
    try:
        with open(excel_path, 'rb') as excel_file:
            await query.message.reply_document(
                document=excel_file,
                filename=excel_filename,
                caption=f"📊 Отчет по маршруту '{route_name}'"
            )
        await query.edit_message_text(
            f"✅ Отчет по маршруту '{route_name}' успешно сформирован и отправлен!"
        )
    except Exception as e:
        await query.edit_message_text(f"❌ Ошибка при создании файла: {str(e)}")
    finally:
        # Удаляем временный файл
        if os.path.exists(excel_path):
            try:
                os.remove(excel_path)
            except:
                pass


async def edit_route_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Начинает редактирование маршрута"""
    user_id = str(update.effective_user.id)
    routes = load_routes()
    
    if user_id not in routes or not routes[user_id]:
        text = "⚠️ У вас нет маршрутов для редактирования."
        keyboard = [
            [InlineKeyboardButton("➕ Создать маршрут", callback_data="menu_new_route")],
            [InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]
        ]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        if update.message:
            await update.message.reply_text(text, reply_markup=reply_markup)
        elif update.callback_query:
            await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
            await update.callback_query.answer()
        return
    
    # Создаем клавиатуру с маршрутами
    keyboard = []
    for route_name in routes[user_id].keys():
        keyboard.append([InlineKeyboardButton(
            f"✏️ {route_name}",
            callback_data=f"edit_route_{route_name}"
        )])
    keyboard.append([InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")])
    
    reply_markup = InlineKeyboardMarkup(keyboard)
    text = "✏️ Выберите маршрут для редактирования:"
    
    if update.message:
        await update.message.reply_text(text, reply_markup=reply_markup)
    elif update.callback_query:
        await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
        await update.callback_query.answer()


async def edit_route_selected(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает выбор маршрута для редактирования"""
    query = update.callback_query
    await query.answer()
    
    route_name = query.data.replace("edit_route_", "")
    user_id = str(query.from_user.id)
    
    routes = load_routes()
    if user_id not in routes or route_name not in routes[user_id]:
        await query.edit_message_text("❌ Маршрут не найден")
        return
    
    points = routes[user_id][route_name]["points"]
    
    # Создаем меню редактирования
    keyboard = [
        [InlineKeyboardButton("✏️ Изменить название маршрута", callback_data=f"edit_route_name_{route_name}")],
        [InlineKeyboardButton("🗑️ Удалить маршрут", callback_data=f"delete_route_{route_name}")],
        [InlineKeyboardButton("📍 Управление точками", callback_data=f"manage_points_{route_name}")],
        [InlineKeyboardButton("🔄 Изменить порядок точек", callback_data=f"reorder_points_{route_name}")],
        [InlineKeyboardButton("📋 Копировать маршрут", callback_data=f"copy_route_{route_name}")],
        [InlineKeyboardButton("🔙 Назад", callback_data="menu_edit_route")]
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    text = f"✏️ Редактирование маршрута '{route_name}'\n\n"
    text += f"Точек в маршруте: {len(points)}\n"
    completed = sum(1 for p in points if p.get("completed", False))
    text += f"Выполнено: {completed}/{len(points)}\n\n"
    text += "Выберите действие:"
    
    await query.edit_message_text(text, reply_markup=reply_markup)


async def delete_route(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Удаляет маршрут"""
    query = update.callback_query
    await query.answer()
    
    route_name = query.data.replace("delete_route_", "")
    user_id = str(query.from_user.id)
    
    routes = load_routes()
    if user_id in routes and route_name in routes[user_id]:
        del routes[user_id][route_name]
        save_routes(routes)
        
        text = f"✅ Маршрут '{route_name}' удален"
        keyboard = [[InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        await query.edit_message_text(text, reply_markup=reply_markup)
    else:
        await query.edit_message_text("❌ Маршрут не найден")


async def manage_points(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Управление точками маршрута"""
    query = update.callback_query
    await query.answer()
    
    route_name = query.data.replace("manage_points_", "")
    user_id = str(query.from_user.id)
    
    routes = load_routes()
    if user_id not in routes or route_name not in routes[user_id]:
        await query.edit_message_text("❌ Маршрут не найден")
        return
    
    points = routes[user_id][route_name]["points"]
    if not points:
        await query.edit_message_text("❌ В маршруте нет точек")
        return
    
    # Создаем список точек с кнопками
    keyboard = []
    for i, point in enumerate(points):
        status = "✅" if point.get("completed") else "⏳"
        keyboard.append([InlineKeyboardButton(
            f"{status} {i+1}. {point['name'][:30]}",
            callback_data=f"edit_point_{route_name}_{i}"
        )])
    
    keyboard.append([InlineKeyboardButton("➕ Добавить точку", callback_data=f"add_point_to_{route_name}")])
    keyboard.append([InlineKeyboardButton("🔙 Назад", callback_data=f"edit_route_{route_name}")])
    
    reply_markup = InlineKeyboardMarkup(keyboard)
    text = f"📍 Управление точками маршрута '{route_name}':\n\n"
    text += f"Всего точек: {len(points)}\n"
    text += "Выберите точку для редактирования:"
    
    await query.edit_message_text(text, reply_markup=reply_markup)


async def edit_point_details(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Редактирование конкретной точки"""
    query = update.callback_query
    await query.answer()
    
    data = query.data.replace("edit_point_", "").split("_")
    route_name = "_".join(data[:-1])
    point_index = int(data[-1])
    user_id = str(query.from_user.id)
    
    routes = load_routes()
    if user_id not in routes or route_name not in routes[user_id]:
        await query.edit_message_text("❌ Маршрут не найден")
        return
    
    points = routes[user_id][route_name]["points"]
    if point_index >= len(points):
        await query.edit_message_text("❌ Точка не найдена")
        return
    
    point = points[point_index]
    context.user_data["editing_route"] = route_name
    context.user_data["editing_point_index"] = point_index
    
    text = f"✏️ Редактирование точки:\n\n"
    text += f"📍 Адрес: {point['name']}\n"
    text += f"📦 Товар: {point.get('quantity', 'Не указано')}\n"
    text += f"📝 Пометки: {point.get('notes', 'Нет')}\n"
    text += f"✅ Завершена: {'Да' if point.get('completed') else 'Нет'}\n\n"
    text += "Выберите что изменить:"
    
    keyboard = [
        [InlineKeyboardButton("✏️ Изменить адрес", callback_data=f"change_point_name_{route_name}_{point_index}")],
        [InlineKeyboardButton("📦 Изменить товар", callback_data=f"change_point_quantity_{route_name}_{point_index}")],
        [InlineKeyboardButton("📝 Изменить пометки", callback_data=f"change_point_notes_{route_name}_{point_index}")],
        [InlineKeyboardButton("🗑️ Удалить точку", callback_data=f"remove_point_{route_name}_{point_index}")],
        [InlineKeyboardButton("📍 Добавить координаты", callback_data=f"add_coords_{route_name}_{point_index}")],
        [InlineKeyboardButton("🔙 Назад", callback_data=f"manage_points_{route_name}")]
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await query.edit_message_text(text, reply_markup=reply_markup)


async def remove_point(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Удаляет точку из маршрута"""
    query = update.callback_query
    await query.answer()
    
    data = query.data.replace("remove_point_", "").split("_")
    route_name = "_".join(data[:-1])
    point_index = int(data[-1])
    user_id = str(query.from_user.id)
    
    routes = load_routes()
    if user_id in routes and route_name in routes[user_id]:
        points = routes[user_id][route_name]["points"]
        if point_index < len(points):
            point_name = points[point_index]["name"]
            del points[point_index]
            save_routes(routes)
            
            text = f"✅ Точка '{point_name}' удалена из маршрута"
            keyboard = [[InlineKeyboardButton("🔙 Назад", callback_data=f"manage_points_{route_name}")]]
            reply_markup = InlineKeyboardMarkup(keyboard)
            await query.edit_message_text(text, reply_markup=reply_markup)
            return
    
    await query.edit_message_text("❌ Ошибка при удалении точки")


async def copy_route(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Копирует маршрут"""
    query = update.callback_query
    await query.answer()
    
    route_name = query.data.replace("copy_route_", "")
    user_id = str(query.from_user.id)
    
    routes = load_routes()
    if user_id not in routes or route_name not in routes[user_id]:
        await query.edit_message_text("❌ Маршрут не найден")
        return
    
    context.user_data["copying_route"] = route_name
    text = "📋 Введите новое название для копии маршрута:"
    await query.message.reply_text(text)
    return WAITING_FOR_NEW_ROUTE_NAME


async def new_route_name_for_copy(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает новое название для копии маршрута"""
    new_name = update.message.text.strip()
    user_id = str(update.effective_user.id)
    original_name = context.user_data.get("copying_route")
    
    routes = load_routes()
    if user_id not in routes:
        routes[user_id] = {}
    
    if new_name in routes[user_id]:
        await update.message.reply_text("⚠️ Маршрут с таким названием уже существует. Используйте другое название.")
        return WAITING_FOR_NEW_ROUTE_NAME
    
    if user_id in routes and original_name in routes[user_id]:
        # Копируем маршрут
        original_route = routes[user_id][original_name]
        routes[user_id][new_name] = {
            "points": [point.copy() for point in original_route.get("points", [])],
            "created_at": datetime.now().isoformat()
        }
        save_routes(routes)
        
        text = f"✅ Маршрут '{original_name}' скопирован как '{new_name}'"
        keyboard = [[InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.message.reply_text(text, reply_markup=reply_markup)
        
        context.user_data.pop("copying_route", None)
        return ConversationHandler.END
    
    await update.message.reply_text("❌ Ошибка при копировании маршрута")
    return ConversationHandler.END


async def show_statistics(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Показывает статистику по маршрутам"""
    user_id = str(update.effective_user.id)
    routes = load_routes()
    history = load_history()
    
    if user_id not in routes or not routes[user_id]:
        text = "📊 У вас пока нет маршрутов для статистики."
        keyboard = [[InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        if update.message:
            await update.message.reply_text(text, reply_markup=reply_markup)
        elif update.callback_query:
            await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
            await update.callback_query.answer()
        return
    
    # Собираем статистику
    total_routes = len(routes[user_id])
    total_points = sum(len(r.get("points", [])) for r in routes[user_id].values())
    completed_points = 0
    total_time = 0
    route_times = []
    
    user_history = history.get(user_id, {})
    
    for route_name, route_data in routes[user_id].items():
        points = route_data.get("points", [])
        completed = sum(1 for p in points if p.get("completed", False))
        completed_points += completed
        
        # Время прохождения из истории
        if route_name in user_history:
            for completion in user_history[route_name]:
                if "duration" in completion:
                    total_time += completion["duration"]
                    route_times.append(completion["duration"])
    
    avg_time_per_point = total_time / completed_points if completed_points > 0 else 0
    completion_rate = (completed_points / total_points * 100) if total_points > 0 else 0
    
    text = "📊 Статистика по маршрутам:\n\n"
    text += f"📋 Всего маршрутов: {total_routes}\n"
    text += f"📍 Всего точек: {total_points}\n"
    text += f"✅ Выполнено точек: {completed_points}\n"
    text += f"📈 Процент выполнения: {completion_rate:.1f}%\n"
    
    if route_times:
        text += f"⏱️ Общее время: {total_time/60:.1f} мин\n"
        text += f"⏱️ Среднее время на точку: {avg_time_per_point/60:.1f} мин\n"
        text += f"⏱️ Среднее время маршрута: {sum(route_times)/len(route_times)/60:.1f} мин\n"
    
    keyboard = [
        [InlineKeyboardButton("📜 История", callback_data="menu_history")],
        [InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]
    ]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    if update.message:
        await update.message.reply_text(text, reply_markup=reply_markup)
    elif update.callback_query:
        await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
        await update.callback_query.answer()


async def search_routes(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Поиск маршрутов"""
    text = "🔍 Введите название маршрута для поиска:"
    keyboard = [[InlineKeyboardButton("❌ Отмена", callback_data="menu_main")]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    if update.message:
        await update.message.reply_text(text, reply_markup=reply_markup)
    elif update.callback_query:
        await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
        await update.callback_query.answer()
    
    return WAITING_FOR_SEARCH


async def search_results(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает результаты поиска"""
    search_query = update.message.text.strip().lower()
    user_id = str(update.effective_user.id)
    routes = load_routes()
    
    if user_id not in routes or not routes[user_id]:
        await update.message.reply_text("❌ Маршруты не найдены")
        return ConversationHandler.END
    
    # Поиск маршрутов
    found_routes = []
    for route_name, route_data in routes[user_id].items():
        if search_query in route_name.lower():
            found_routes.append((route_name, route_data))
    
    if not found_routes:
        text = f"❌ Маршруты по запросу '{search_query}' не найдены"
        keyboard = [[InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.message.reply_text(text, reply_markup=reply_markup)
        return ConversationHandler.END
    
    text = f"🔍 Найдено маршрутов: {len(found_routes)}\n\n"
    keyboard = []
    for route_name, route_data in found_routes:
        points_count = len(route_data.get("points", []))
        text += f"📍 {route_name} ({points_count} точек)\n"
        keyboard.append([InlineKeyboardButton(
            f"📍 {route_name}",
            callback_data=f"start_route_{route_name}"
        )])
    
    keyboard.append([InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")])
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    await update.message.reply_text(text, reply_markup=reply_markup)
    return ConversationHandler.END


async def import_routes(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Импорт маршрутов из файла"""
    text = "📤 Отправьте Excel файл с маршрутами для импорта.\n\n"
    text += "Формат файла:\n"
    text += "- Первая строка: название маршрута\n"
    text += "- Столбцы: Адрес, Товар, Пометки\n"
    keyboard = [[InlineKeyboardButton("❌ Отмена", callback_data="menu_main")]]
    reply_markup = InlineKeyboardMarkup(keyboard)
    
    if update.message:
        await update.message.reply_text(text, reply_markup=reply_markup)
    elif update.callback_query:
        await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
        await update.callback_query.answer()
    
    return WAITING_FOR_IMPORT_FILE


async def export_routes(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Экспорт всех маршрутов в Excel"""
    user_id = str(update.effective_user.id)
    routes = load_routes()
    
    if user_id not in routes or not routes[user_id]:
        text = "❌ У вас нет маршрутов для экспорта"
        keyboard = [[InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        
        if update.message:
            await update.message.reply_text(text, reply_markup=reply_markup)
        elif update.callback_query:
            await update.callback_query.edit_message_text(text, reply_markup=reply_markup)
            await update.callback_query.answer()
        return
    
    # Создаем Excel файл со всеми маршрутами
    wb = Workbook()
    ws = wb.active
    ws.title = "Все маршруты"
    
    # Заголовки
    headers = ["Маршрут", "Адрес", "Товар", "Пометки", "Статус", "Время завершения", "Итоговая заметка"]
    ws.append(headers)
    
    # Стили для заголовков
    header_font = Font(bold=True)
    for col in range(1, 8):
        cell = ws.cell(row=1, column=col)
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center')
    
    # Данные
    for route_name, route_data in routes[user_id].items():
        points = route_data.get("points", [])
        for point in points:
            status = "✅ Выполнено" if point.get("completed") else "⏳ Не выполнено"
            completed_at = point.get("completed_at", "")
            if completed_at:
                try:
                    dt = datetime.fromisoformat(completed_at)
                    time_str = dt.strftime("%d.%m.%Y %H:%M:%S")
                except:
                    time_str = completed_at
            else:
                time_str = ""
            
            ws.append([
                route_name,
                point.get("name", ""),
                point.get("quantity", ""),
                point.get("notes", ""),
                status,
                time_str,
                point.get("final_notes", "")
            ])
    
    # Автоматическая ширина столбцов
    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 30
    ws.column_dimensions['C'].width = 15
    ws.column_dimensions['D'].width = 30
    ws.column_dimensions['E'].width = 15
    ws.column_dimensions['F'].width = 20
    ws.column_dimensions['G'].width = 40
    
    # Сохраняем файл
    excel_filename = f"all_routes_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    excel_path = os.path.join(DATA_DIR, excel_filename)
    wb.save(excel_path)
    
    # Отправляем файл
    try:
        with open(excel_path, 'rb') as excel_file:
            if update.message:
                await update.message.reply_document(
                    document=excel_file,
                    filename=excel_filename,
                    caption="📥 Все ваши маршруты экспортированы"
                )
            elif update.callback_query:
                await update.callback_query.message.reply_document(
                    document=excel_file,
                    filename=excel_filename,
                    caption="📥 Все ваши маршруты экспортированы"
                )
                await update.callback_query.answer("✅ Экспорт завершен")
    except Exception as e:
        text = f"❌ Ошибка при экспорте: {str(e)}"
        if update.callback_query:
            await update.callback_query.edit_message_text(text)
    finally:
        if os.path.exists(excel_path):
            try:
                os.remove(excel_path)
            except:
                pass


async def handle_import_file(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает импорт маршрутов из Excel файла"""
    if not update.message or not update.message.document:
        await update.message.reply_text("❌ Пожалуйста, отправьте Excel файл")
        return ConversationHandler.END
    
    user_id = str(update.effective_user.id)
    document = update.message.document
    
    # Проверяем формат файла
    if not document.file_name.endswith(('.xlsx', '.xls')):
        await update.message.reply_text("❌ Файл должен быть в формате Excel (.xlsx или .xls)")
        return ConversationHandler.END
    
    try:
        # Скачиваем файл
        file = await context.bot.get_file(document.file_id)
        file_path = os.path.join(DATA_DIR, f"import_{user_id}_{document.file_id}.xlsx")
        await file.download_to_drive(file_path)
        
        # Читаем Excel файл
        wb = load_workbook(file_path)
        ws = wb.active
        
        routes = load_routes()
        if user_id not in routes:
            routes[user_id] = {}
        
        imported_count = 0
        
        # Парсим данные (предполагаем формат: маршрут, адрес, товар, пометки)
        current_route = None
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not any(row):
                continue
            
            route_name = str(row[0]).strip() if row[0] else None
            address = str(row[1]).strip() if len(row) > 1 and row[1] else None
            
            if route_name and route_name != current_route:
                current_route = route_name
                if route_name not in routes[user_id]:
                    routes[user_id][route_name] = {
                        "points": [],
                        "created_at": datetime.now().isoformat()
                    }
            
            if address and current_route:
                point = {
                    "name": address,
                    "quantity": str(row[2]).strip() if len(row) > 2 and row[2] else "",
                    "notes": str(row[3]).strip() if len(row) > 3 and row[3] else "",
                    "completed": False,
                    "final_notes": "",
                    "completed_at": None,
                    "coordinates": None,
                    "photos": [],
                    "documents": []
                }
                routes[user_id][current_route]["points"].append(point)
                imported_count += 1
        
        save_routes(routes)
        
        # Удаляем временный файл
        if os.path.exists(file_path):
            os.remove(file_path)
        
        text = f"✅ Импорт завершен!\n\n"
        text += f"Импортировано точек: {imported_count}\n"
        text += f"Маршрутов: {len([r for r in routes[user_id].keys() if routes[user_id][r].get('points')])}"
        
        keyboard = [[InlineKeyboardButton("🔙 Назад в меню", callback_data="menu_main")]]
        reply_markup = InlineKeyboardMarkup(keyboard)
        await update.message.reply_text(text, reply_markup=reply_markup)
        
    except Exception as e:
        await update.message.reply_text(f"❌ Ошибка при импорте: {str(e)}")
    
    return ConversationHandler.END


async def save_route_statistics(user_id: str, route_name: str, start_time: datetime, end_time: datetime):
    """Сохраняет статистику прохождения маршрута"""
    history = load_history()
    if user_id not in history:
        history[user_id] = {}
    
    if route_name not in history[user_id]:
        history[user_id][route_name] = []
    
    duration = (end_time - start_time).total_seconds()
    history[user_id][route_name].append({
        "date": end_time.isoformat(),
        "duration": duration,
        "points_count": 0  # Будет обновлено при завершении
    })
    
    save_history(history)


async def menu_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обработчик кнопок главного меню"""
    query = update.callback_query
    await query.answer()
    
    action = query.data
    
    if action == "menu_main":
        await show_main_menu(update, context)
    elif action == "menu_my_routes":
        await my_routes(update, context)
    elif action == "menu_edit_route":
        await edit_route_start(update, context)
    elif action == "menu_start_route":
        await start_route(update, context)
    elif action == "menu_statistics":
        await show_statistics(update, context)
    elif action == "menu_search":
        await search_routes(update, context)
    elif action == "menu_import":
        await import_routes(update, context)
    elif action == "menu_export":
        await export_routes(update, context)
    elif action == "menu_help":
        await help_command(update, context)
    # menu_new_route и menu_add_point обрабатываются через ConversationHandler entry_points


def main():
    """Запускает бота"""
    token = os.getenv("BOT_TOKEN")
    if not token:
        token = "8490263230:AAGhWA0ZqLcTJo-BOyHXB8zSkB1_VnZPZAo"
    
    application = Application.builder().token(token).build()
    
    # Обработчик создания маршрута
    new_route_handler = ConversationHandler(
        entry_points=[
            CommandHandler("new_route", new_route),
            CallbackQueryHandler(new_route, pattern="^menu_new_route$")
        ],
        states={
            WAITING_FOR_ROUTE_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, route_name_received)],
        },
        fallbacks=[
            CommandHandler("cancel", cancel),
            CallbackQueryHandler(cancel_operation, pattern="^cancel_operation$")
        ]
    )
    
    # Обработчик добавления точки
    add_point_handler = ConversationHandler(
        entry_points=[
            CommandHandler("add_point", add_point_start),
            CallbackQueryHandler(add_point_start, pattern="^menu_add_point$")
        ],
        states={
            WAITING_FOR_POINT_NAME: [
                CallbackQueryHandler(route_selected, pattern="^select_route_"),
                MessageHandler(filters.TEXT & ~filters.COMMAND, point_name_received)
            ],
            WAITING_FOR_POINT_QUANTITY: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, point_quantity_received)
            ],
            WAITING_FOR_POINT_NOTES: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, point_notes_received)
            ],
        },
        fallbacks=[
            CommandHandler("cancel", cancel),
            CallbackQueryHandler(cancel_operation, pattern="^cancel_operation$"),
            CallbackQueryHandler(cancel_operation, pattern="^menu_main$")
        ],
        per_chat=True,
        per_user=True,
        per_message=False
    )
    
    # Регистрируем обработчики
    # ВАЖНО: ConversationHandler должны быть зарегистрированы ПЕРЕД общими CallbackQueryHandler
    application.add_handler(CommandHandler("start", start))
    application.add_handler(CommandHandler("help", help_command))
    application.add_handler(new_route_handler)  # ConversationHandler для создания маршрута
    application.add_handler(add_point_handler)   # ConversationHandler для добавления точки
    application.add_handler(CommandHandler("my_routes", my_routes))
    application.add_handler(CommandHandler("start_route", start_route))
    
    # Обработчик итоговой заметки при завершении точки
    final_notes_handler = ConversationHandler(
        entry_points=[
            CallbackQueryHandler(point_completed, pattern="^complete_point_")
        ],
        states={
            WAITING_FOR_FINAL_NOTES: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, final_notes_received)
            ],
        },
        fallbacks=[
            CommandHandler("cancel", cancel),
            CallbackQueryHandler(cancel_operation, pattern="^cancel_operation$")
        ],
        per_chat=True,
        per_user=True,
        per_message=False
    )
    
    # Регистрируем обработчики
    # ВАЖНО: ConversationHandler должны быть зарегистрированы ПЕРЕД общими CallbackQueryHandler
    application.add_handler(CommandHandler("start", start))
    application.add_handler(CommandHandler("help", help_command))
    application.add_handler(new_route_handler)  # ConversationHandler для создания маршрута
    application.add_handler(add_point_handler)   # ConversationHandler для добавления точки
    application.add_handler(final_notes_handler) # ConversationHandler для итоговой заметки
    application.add_handler(CommandHandler("my_routes", my_routes))
    application.add_handler(CommandHandler("start_route", start_route))
    
    # Обработчики кнопок меню (исключаем menu_new_route и menu_add_point - они обрабатываются ConversationHandler)
    # Регистрируем ПОСЛЕ ConversationHandler, чтобы они не перехватывали entry_points
    # Обработчик копирования маршрута
    copy_route_handler = ConversationHandler(
        entry_points=[CallbackQueryHandler(copy_route, pattern="^copy_route_")],
        states={
            WAITING_FOR_NEW_ROUTE_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, new_route_name_for_copy)],
        },
        fallbacks=[
            CommandHandler("cancel", cancel),
            CallbackQueryHandler(cancel_operation, pattern="^cancel_operation$")
        ]
    )
    
    # Обработчик поиска
    search_handler = ConversationHandler(
        entry_points=[CallbackQueryHandler(search_routes, pattern="^menu_search$")],
        states={
            WAITING_FOR_SEARCH: [MessageHandler(filters.TEXT & ~filters.COMMAND, search_results)],
        },
        fallbacks=[
            CommandHandler("cancel", cancel),
            CallbackQueryHandler(cancel_operation, pattern="^cancel_operation$")
        ]
    )
    
    # Обработчик импорта
    import_handler = ConversationHandler(
        entry_points=[CallbackQueryHandler(import_routes, pattern="^menu_import$")],
        states={
            WAITING_FOR_IMPORT_FILE: [MessageHandler(filters.Document.ALL, handle_import_file)],
        },
        fallbacks=[
            CommandHandler("cancel", cancel),
            CallbackQueryHandler(cancel_operation, pattern="^cancel_operation$")
        ]
    )
    
    application.add_handler(copy_route_handler)
    application.add_handler(search_handler)
    application.add_handler(import_handler)
    
    application.add_handler(CallbackQueryHandler(menu_handler, pattern="^(menu_main|menu_my_routes|menu_edit_route|menu_start_route|menu_statistics|menu_search|menu_import|menu_export|menu_help)$"))
    application.add_handler(CallbackQueryHandler(cancel_operation, pattern="^cancel_operation$"))
    application.add_handler(CallbackQueryHandler(stop_route, pattern="^stop_route$"))
    application.add_handler(CallbackQueryHandler(route_started, pattern="^start_route_"))
    application.add_handler(CallbackQueryHandler(generate_excel, pattern="^generate_excel_"))
    application.add_handler(CallbackQueryHandler(edit_route_selected, pattern="^edit_route_"))
    application.add_handler(CallbackQueryHandler(delete_route, pattern="^delete_route_"))
    application.add_handler(CallbackQueryHandler(manage_points, pattern="^manage_points_"))
    application.add_handler(CallbackQueryHandler(edit_point_details, pattern="^edit_point_"))
    application.add_handler(CallbackQueryHandler(remove_point, pattern="^remove_point_"))
    
    # Запускаем бота
    print("🤖 Бот запущен!")
    application.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()

