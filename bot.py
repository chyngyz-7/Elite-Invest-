import logging
import gspread
import openpyxl
import os
from datetime import datetime
from oauth2client.service_account import ServiceAccountCredentials
from telegram import Update, ReplyKeyboardMarkup, ReplyKeyboardRemove
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    ConversationHandler,
    filters,
    ContextTypes,
)

# ============================================================
#   НАСТРОЙКИ — МЕНЯЙ ТОЛЬКО ЗДЕСЬ
# ============================================================

TOKEN = "8793634490:AAFrQ6uYdzPObDJYPsjZdo8frLI9zcWnPhE"

# Твой личный Telegram ID (узнай через @userinfobot)
ADMIN_CHAT_ID = 6414606784

# ID группы/канала куда слать заявки
# Для группы: зайди в группу, добавь бота, перешли любое сообщение боту @userinfobot — он покажет ID группы
# ID группы выглядит так: -1001234567890  (со знаком минус!)
GROUP_CHAT_ID = -5207358385

# Путь к папке с видео (положи видео рядом с bot.py)
VIDEO_LESSON_1 = "videos/lesson1.mp4"
VIDEO_LESSON_2 = "videos/lesson2.mp4"
VIDEO_LESSON_3 = "videos/lesson3.mp4"

# Название файла Excel куда сохранять заявки
EXCEL_FILE = "leads.xlsx"

# ID Google Таблицы (из ссылки: docs.google.com/spreadsheets/d/ВОТ_ЭТО_ID/edit)
GOOGLE_SHEET_ID = "1j2F42zgGuEhrij6-_86IATt72KsNpysNCS8lDVT3QFk"

# Файл ключей Google (скачаешь из Google Cloud, инструкция ниже)
GOOGLE_CREDS_FILE = "google_creds.json"

# ============================================================
#   ТЕКСТЫ УРОКОВ
# ============================================================

LESSON_1_TEXT = """
📘 *Урок 1. Почему большинство теряют деньги на старте*

Большинство начинающих инвесторов совершают одну и ту же ошибку — они действуют без понимания базовых принципов.

В этом уроке вы узнаете:
• Почему эмоциональные решения разрушают капитал
• Как работает диверсификация и зачем она нужна
• Какие ошибки новичков можно избежать с самого начала

💡 Инвестирование — это не про быстрые деньги. Это про системный подход и понимание рисков.
"""

LESSON_2_TEXT = """
📗 *Урок 2. Как выбрать инструменты под свои цели*

Разные инструменты подходят для разных задач. Акции, облигации, фонды — у каждого своя роль.

В этом уроке:
• Чем отличаются консервативные и агрессивные стратегии
• Как соотносить инструменты с вашим горизонтом инвестирования
• На что обращать внимание при анализе активов

💡 Нет универсального портфеля. Есть портфель, который соответствует вашим целям.
"""

LESSON_3_TEXT = """
📕 *Урок 3. Как начать действовать осознанно*

Знания без действия не дают результата. Но действие без знаний — опасно.

В этом уроке:
• Как сформировать первый шаг без лишнего риска
• Как понять, готовы ли вы к инвестированию
• Почему личная консультация помогает избежать дорогостоящих ошибок

💡 Осознанный инвестор — это не тот, кто знает всё. Это тот, кто знает, что спросить.
"""

# ============================================================
#   СОСТОЯНИЯ ДИАЛОГА
# ============================================================

(
    WAIT_LESSON_1,
    WAIT_LESSON_2,
    WAIT_LESSON_3,
    WAIT_CONSULT,
    ASK_NAME,
    ASK_PHONE,
    ASK_EXPERIENCE,
    ASK_TIME,
) = range(8)

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO
)


# ============================================================
#   ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ============================================================

def init_excel():
    """Создаёт Excel-файл с заголовками если его нет."""
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Заявки"
        ws.append(["Дата", "Имя", "Телефон", "Опыт", "Удобное время", "Telegram", "User ID"])
        wb.save(EXCEL_FILE)
        print(f"✅ Создан файл {EXCEL_FILE}")


def save_to_excel(data: dict):
    """Добавляет заявку в Excel."""
    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active
        ws.append([
            data["date"],
            data["name"],
            data["phone"],
            data["experience"],
            data["time"],
            data["username"],
            data["user_id"],
        ])
        wb.save(EXCEL_FILE)
        print(f"✅ Заявка сохранена в Excel: {data['name']}")
    except Exception as e:
        print(f"❌ Ошибка Excel: {e}")


def save_to_google_sheets(data: dict):
    """Добавляет заявку в Google Таблицу."""
    try:
        scope = [
            "https://spreadsheets.google.com/feeds",
            "https://www.googleapis.com/auth/drive",
        ]
        creds = ServiceAccountCredentials.from_json_keyfile_name(GOOGLE_CREDS_FILE, scope)
        client = gspread.authorize(creds)
        sheet = client.open_by_key(GOOGLE_SHEET_ID).sheet1
        sheet.append_row([
            data["date"],
            data["name"],
            data["phone"],
            data["experience"],
            data["time"],
            data["username"],
            str(data["user_id"]),
        ])
        print(f"✅ Заявка сохранена в Google Sheets: {data['name']}")
    except Exception as e:
        print(f"❌ Ошибка Google Sheets: {e}")


async def send_video_or_text(update: Update, video_path: str, caption: str, reply_markup):
    """Отправляет видео если файл есть, иначе просто текст."""
    if os.path.exists(video_path):
        await update.message.reply_video(
            video=open(video_path, "rb"),
            caption=caption,
            reply_markup=reply_markup,
            parse_mode="Markdown",
            supports_streaming=True,
        )
    else:
        # Если видео ещё нет — отправляем текст
        await update.message.reply_text(
            caption + "\n\n_(видео появится позже)_",
            reply_markup=reply_markup,
            parse_mode="Markdown",
        )


# ============================================================
#   ОБРАБОТЧИКИ
# ============================================================

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    keyboard = [["📘 Получить урок 1"]]
    reply_markup = ReplyKeyboardMarkup(keyboard, resize_keyboard=True)

    await update.message.reply_text(
        "👋 Привет! Добро пожаловать в *Elite Invest*.\n\n"
        "Здесь вы получите 3 бесплатных урока, которые помогут:\n"
        "• Разобраться в основах инвестирования\n"
        "• Понять, как избежать типичных ошибок новичков\n"
        "• Принимать осознанные финансовые решения\n\n"
        "Нажмите кнопку, чтобы начать 👇",
        reply_markup=reply_markup,
        parse_mode="Markdown",
    )
    return WAIT_LESSON_1


async def send_lesson_1(update: Update, context: ContextTypes.DEFAULT_TYPE):
    keyboard = [["📗 Смотреть урок 2"]]
    reply_markup = ReplyKeyboardMarkup(keyboard, resize_keyboard=True)

    await send_video_or_text(update, VIDEO_LESSON_1, LESSON_1_TEXT, reply_markup)
    return WAIT_LESSON_2


async def send_lesson_2(update: Update, context: ContextTypes.DEFAULT_TYPE):
    keyboard = [["📕 Смотреть урок 3"]]
    reply_markup = ReplyKeyboardMarkup(keyboard, resize_keyboard=True)

    await send_video_or_text(update, VIDEO_LESSON_2, LESSON_2_TEXT, reply_markup)
    return WAIT_LESSON_3


async def send_lesson_3(update: Update, context: ContextTypes.DEFAULT_TYPE):
    keyboard = [["🤝 Получить консультацию"]]
    reply_markup = ReplyKeyboardMarkup(keyboard, resize_keyboard=True)

    await send_video_or_text(update, VIDEO_LESSON_3, LESSON_3_TEXT, reply_markup)
    return WAIT_CONSULT


async def start_consultation(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Отлично! Давайте оформим заявку на консультацию.\n\n"
        "Как вас зовут? Введите ваше имя 👇",
        reply_markup=ReplyKeyboardRemove(),
    )
    return ASK_NAME


async def ask_name(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["name"] = update.message.text
    await update.message.reply_text(
        f"Приятно познакомиться, {update.message.text}! 👋\n\n"
        "Укажите ваш номер телефона для связи:"
    )
    return ASK_PHONE


async def ask_phone(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["phone"] = update.message.text
    await update.message.reply_text(
        "Есть ли у вас опыт инвестирования?\n\n"
        "Например: «Нет, я новичок» или «Есть опыт с акциями 2 года»"
    )
    return ASK_EXPERIENCE


async def ask_experience(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["experience"] = update.message.text
    await update.message.reply_text(
        "В какое время вам удобно, чтобы с вами связался наш специалист?\n\n"
        "Например: «Будни с 10:00 до 18:00» или «Вечером после 19:00»"
    )
    return ASK_TIME


async def ask_time(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["time"] = update.message.text

    user = update.message.from_user
    now = datetime.now().strftime("%d.%m.%Y %H:%M")

    # Собираем данные заявки
    lead_data = {
        "date": now,
        "name": context.user_data.get("name", "—"),
        "phone": context.user_data.get("phone", "—"),
        "experience": context.user_data.get("experience", "—"),
        "time": context.user_data.get("time", "—"),
        "username": f"@{user.username}" if user.username else "не указан",
        "user_id": user.id,
    }

    # Текст заявки для Telegram
    application_text = (
        f"🔔 *Новая заявка на консультацию*\n\n"
        f"🗓 Дата: {lead_data['date']}\n"
        f"👤 Имя: {lead_data['name']}\n"
        f"📞 Телефон: {lead_data['phone']}\n"
        f"📊 Опыт: {lead_data['experience']}\n"
        f"🕐 Удобное время: {lead_data['time']}\n\n"
        f"Telegram: {lead_data['username']}\n"
        f"ID: {lead_data['user_id']}"
    )

    # 1. Отправляем тебе лично
    await context.bot.send_message(
        chat_id=ADMIN_CHAT_ID,
        text=application_text,
        parse_mode="Markdown",
    )

    # 2. Отправляем в группу/канал
    try:
        await context.bot.send_message(
            chat_id=GROUP_CHAT_ID,
            text=application_text,
            parse_mode="Markdown",
        )
    except Exception as e:
        print(f"❌ Ошибка отправки в группу: {e}")

    # 3. Сохраняем в Excel
    save_to_excel(lead_data)

    # 4. Сохраняем в Google Sheets
    save_to_google_sheets(lead_data)

    # Финальное сообщение пользователю
    await update.message.reply_text(
        "✅ Ваша заявка принята!\n\n"
        f"Наш специалист свяжется с вами в удобное время: *{lead_data['time']}*\n\n"
        "Если у вас появятся вопросы — напишите нам в любое время.\n\n"
        "Благодарим за интерес к Elite Invest! 🙏",
        parse_mode="Markdown",
    )
    return ConversationHandler.END


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Вы вышли из диалога. Чтобы начать заново — напишите /start",
        reply_markup=ReplyKeyboardRemove(),
    )
    return ConversationHandler.END


# ============================================================
#   ЗАПУСК
# ============================================================

def main():
    init_excel()  # Создаём Excel если нет

    app = Application.builder().token(TOKEN).build()

    conv_handler = ConversationHandler(
        entry_points=[CommandHandler("start", start)],
        states={
            WAIT_LESSON_1: [
                MessageHandler(filters.Regex("^📘 Получить урок 1$"), send_lesson_1)
            ],
            WAIT_LESSON_2: [
                MessageHandler(filters.Regex("^📗 Смотреть урок 2$"), send_lesson_2)
            ],
            WAIT_LESSON_3: [
                MessageHandler(filters.Regex("^📕 Смотреть урок 3$"), send_lesson_3)
            ],
            WAIT_CONSULT: [
                MessageHandler(filters.Regex("^🤝 Получить консультацию$"), start_consultation)
            ],
            ASK_NAME: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, ask_name)
            ],
            ASK_PHONE: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, ask_phone)
            ],
            ASK_EXPERIENCE: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, ask_experience)
            ],
            ASK_TIME: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, ask_time)
            ],
        },
        fallbacks=[CommandHandler("cancel", cancel)],
    )

    app.add_handler(conv_handler)

    print("✅ Бот запущен. Напиши /start в Telegram.")
    app.run_polling()


if __name__ == "__main__":
    main()