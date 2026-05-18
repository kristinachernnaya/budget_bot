import logging
import re
import json
import os
from datetime import datetime, timedelta
from telegram import Update, ReplyKeyboardMarkup, KeyboardButton
from telegram.ext import Application, CommandHandler, MessageHandler, filters, ContextTypes
from excel_manager import ExcelManager

logging.basicConfig(
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    level=logging.INFO
)
logger = logging.getLogger(__name__)

# Category keywords (Russian) — based on Cristina's budget style
CATEGORIES = {
    "🛒 Продукты": ["продукт", "еда", "магазин", "супермаркет", "kaufland", "lidl", "auchan", "ашан", "овощи", "фрукты", "мясо", "молоко", "хлеб", "метро продукты", "продукты"],
    "🍕 Рестораны": ["кафе", "ресторан", "обед", "ужин", "завтрак", "кофе", "пицца", "суши", "бургер", "доставка", "олива", "козлована", "траттория", "воки", "перекус"],
    "🛋️ Коммуналку": ["коммуналка", "квартплата", "свет", "газ", "вода", "интернет", "жкх", "unite", "premier energy", "termoelectrica", "starnet", "infocom", "домофон"],
    "🏎️ Машина": ["бензин", "заправка", "топливо", "автосервис", "запчасти", "шины", "шиномонтаж", "rca", "carte verde", "страховка авто", "техосмотр", "ремонт машины", "развал"],
    "🏠 Для дома": ["для дома", "мебель", "ремонт", "стройматериал", "плитка", "ламинат", "краска", "инструмент", "ikea", "шкаф", "диван", "стол", "кухня"],
    "💊 Аптека": ["аптека", "лекарство", "врач", "больница", "клиника", "таблетки", "анализ", "медицина", "здоровье", "стоматолог"],
    "👠 Кристина": ["ногти", "маникюр", "педикюр", "шугаринг", "депиляция", "филлер", "брови", "косметика", "крем", "духи", "украшения", "губы", "волосы", "стрижка"],
    "🐶 Кейси": ["кейси", "ветеринар", "корм для собак", "поводок", "для собаки", "собак"],
    "👗 Одежда": ["одежда", "обувь", "платье", "джинсы", "куртка", "блузка", "юбка", "свитер", "кроссовки", "сапоги", "вещи", "zara", "lcwaikiki", "waikiki"],
    "🎉 Развлечения": ["кино", "театр", "концерт", "развлечения", "игра", "подписка", "netflix", "spotify", "клуб", "бар", "боулинг", "бассейн", "summerfest"],
    "✈️ Путешествия": ["отпуск", "море", "путешествие", "отель", "билет", "авиа", "поезд", "airbnb", "booking", "тур", "горы"],
    "💰 Доход": ["зарплата", "аванс", "доход", "получил", "получила", "фриланс", "подработка", "перевод", "пришло", "зп", "монтажные", "верстка", "pixtoon"],
    "📦 Другое": []
}

def detect_category(text: str) -> str:
    text_lower = text.lower()
    for category, keywords in CATEGORIES.items():
        for keyword in keywords:
            if keyword in text_lower:
                return category
    return "📦 Другое"

def parse_transaction(text: str):
    """Parse amount and description from user message."""
    # Patterns: "500 продукты", "-1200 ресторан", "+50000 зарплата", "потратил 300 на кофе"
    patterns = [
        r'^([+-]?\d+(?:[.,]\d{1,2})?)\s+(.+)$',
        r'^(.+?)\s+([+-]?\d+(?:[.,]\d{1,2})?)$',
        r'^потратил[а]?\s+(\d+(?:[.,]\d{1,2})?)\s+(?:на\s+)?(.+)$',
        r'^купил[а]?\s+(.+?)\s+за\s+(\d+(?:[.,]\d{1,2})?)$',
    ]
    
    for i, pattern in enumerate(patterns):
        match = re.match(pattern, text.strip(), re.IGNORECASE)
        if match:
            if i == 0:
                amount_str, description = match.groups()
            elif i == 1:
                description, amount_str = match.groups()
            elif i == 2:
                amount_str, description = match.groups()
            elif i == 3:
                description, amount_str = match.groups()
            
            amount_str = amount_str.replace(',', '.')
            amount = float(amount_str)
            
            # If no explicit sign and category is income, make positive; else negative
            return amount, description.strip()
    
    return None, None

excel_manager = ExcelManager()

MAIN_KEYBOARD = ReplyKeyboardMarkup([
    [KeyboardButton("📊 Статистика"), KeyboardButton("📤 Экспорт")],
    [KeyboardButton("📅 За эту неделю"), KeyboardButton("📅 За этот месяц")],
    [KeyboardButton("❓ Помощь")]
], resize_keyboard=True)

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user = update.effective_user
    await update.message.reply_text(
        f"Привет, {user.first_name}! 👋\n\n"
        "Я помогу вести учёт доходов и расходов для вас двоих.\n\n"
        "**Как записывать:**\n"
        "• `500 продукты` — расход 500\n"
        "• `-1200 ресторан` — расход 1200\n"
        "• `+50000 зарплата` — доход 50000\n"
        "• `потратила 300 на кофе`\n"
        "• `купила туфли за 2500`\n\n"
        "Я сам определю категорию! 🤖",
        parse_mode='Markdown',
        reply_markup=MAIN_KEYBOARD
    )

async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    cats = "\n".join([f"  {cat}" for cat in CATEGORIES.keys()])
    await update.message.reply_text(
        "📖 **Как пользоваться ботом:**\n\n"
        "**Записать расход:**\n"
        "`500 продукты`\n"
        "`-800 такси`\n"
        "`потратила 1500 на одежду`\n\n"
        "**Записать доход:**\n"
        "`+50000 зарплата`\n"
        "`30000 аванс`\n\n"
        f"**Категории:**\n{cats}\n\n"
        "**Экспорт в Excel:**\nНажми кнопку «📤 Экспорт»",
        parse_mode='Markdown',
        reply_markup=MAIN_KEYBOARD
    )

async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text
    user = update.effective_user
    user_name = user.first_name or user.username or "Неизвестно"
    
    if text in ["📊 Статистика", "📤 Экспорт", "📅 За эту неделю", "📅 За этот месяц", "❓ Помощь"]:
        await handle_menu(update, context, text, user_name)
        return
    
    amount, description = parse_transaction(text)
    
    if amount is None:
        await update.message.reply_text(
            "🤔 Не понял формат. Попробуй так:\n"
            "`500 продукты` или `+50000 зарплата`",
            parse_mode='Markdown'
        )
        return
    
    category = detect_category(description)
    
    # If starts with + or income category detected — it's income
    is_income = text.startswith('+') or category == "💰 Доход"
    if is_income and amount < 0:
        amount = abs(amount)
    elif not is_income and amount > 0 and not text.startswith('+'):
        amount = -abs(amount)  # expenses are negative
    
    now = datetime.now()
    record = {
        "date": now.strftime("%d.%m.%Y"),
        "time": now.strftime("%H:%M"),
        "user": user_name,
        "amount": amount,
        "description": description,
        "category": category
    }
    
    excel_manager.add_record(record)
    
    sign = "+" if amount > 0 else ""
    emoji = "✅" if amount > 0 else "💸"
    
    await update.message.reply_text(
        f"{emoji} Записано!\n\n"
        f"📂 Категория: {category}\n"
        f"💵 Сумма: {sign}{amount:,.0f}\n"
        f"📝 Описание: {description}\n"
        f"👤 Кто: {user_name}",
        reply_markup=MAIN_KEYBOARD
    )

async def handle_menu(update: Update, context: ContextTypes.DEFAULT_TYPE, text: str, user_name: str):
    if text == "❓ Помощь":
        await help_command(update, context)
        return
    
    if text == "📊 Статистика":
        stats = excel_manager.get_stats("month")
        await update.message.reply_text(stats, parse_mode='Markdown', reply_markup=MAIN_KEYBOARD)
        return
    
    if text == "📅 За эту неделю":
        stats = excel_manager.get_stats("week")
        await update.message.reply_text(stats, parse_mode='Markdown', reply_markup=MAIN_KEYBOARD)
        return
    
    if text == "📅 За этот месяц":
        stats = excel_manager.get_stats("month")
        await update.message.reply_text(stats, parse_mode='Markdown', reply_markup=MAIN_KEYBOARD)
        return
    
    if text == "📤 Экспорт":
        filepath = excel_manager.get_export_path()
        if filepath and os.path.exists(filepath):
            with open(filepath, 'rb') as f:
                await update.message.reply_document(
                    document=f,
                    filename=os.path.basename(filepath),
                    caption="📊 Ваш файл с бюджетом"
                )
        else:
            await update.message.reply_text("📭 Пока нет записей для экспорта.")

def main():
    token = os.getenv("BOT_TOKEN")
    if not token:
        print("ERROR: Set BOT_TOKEN environment variable")
        return
    
    app = Application.builder().token(token).build()
    
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("help", help_command))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))
    
    print("Bot is running...")
    app.run_polling(allowed_updates=Update.ALL_TYPES)

if __name__ == "__main__":
    main()
