import logging
import pandas as pd
from datetime import datetime, timedelta
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup, ReplyKeyboardMarkup, KeyboardButton, InputFile
from telegram.ext import Application, CommandHandler, MessageHandler, CallbackQueryHandler, ConversationHandler, filters, ContextTypes
import asyncio
import os


logging.getLogger("telegram").setLevel(logging.WARNING)
logging.getLogger("httpx").setLevel(logging.WARNING)


# Admin faylidan import qilish
from admin import (
    is_admin,
    auto_admin_menu,
    BRANCH_NAMES,
    CHANNEL_IDS,
    send_appointment_to_channel,
    excel_manager as admin_excel_manager,
    handle_cancel_callback,
    handle_reply_message,
    is_super_admin,
    is_filial_admin,
    send_advertisement,
    ask_super_advertisement,
    ask_branch_advertisement,
    is_any_admin,
    handle_admin_commands,
    CANCEL_CALLBACK_PREFIX,
    send_cancellation_to_channel,
    schedule_appointment_reminders,
    handle_ad_confirmation,
    setup_reminders
)

# Log sozlash
logging.basicConfig(
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    level=logging.INFO
)
logger = logging.getLogger(__name__)

# Konfiguratsiya
BOT_TOKEN = "8541661199:AAHfYz4JThBIFe6nhgLl59GZF1aZ8NV6xOo"
EXCEL_FILE = "Raximamed.xlsx"

# Conversation bosqichlari
LANGUAGE, MAIN_MENU, SELECTING_BRANCH, SELECTING_SERVICE, SELECTING_DATE, SELECTING_TIME, CLIENT_INFO, CONFIRMATION = range(8)

# Til sozlamalari
TEXTS = {
    'uz': {
        'welcome': "👋 Raximamed botiga xush kelibsiz!",
        'select_lang': "Tilni tanlang:",
        'main_menu': "Asosiy menyu:",
        'navbat': "📅 Navbatga yozilish",
        'services': "💅 Xizmatlar",
        'cancel_navbat': "❌ Navbatni bekor qilish",
        'branches': "📍 Filiallar manzili",
        'back': "🔙 Orqaga",
        'services_title': "💎 Raximamed xizmatlari va narxlari",
        'nails': "💅 Tirnoq qo'ydirish — 125,000 so'm",
        'remove': "✂️ Tirnoq oldirish — 110,000 so'm",
        'treatment': "🧴 Lecheniya qildirish — 25,000 so'm",
        'select_branch': "Qaysi tumandagi filialga navbat olmoqchisiz?",
        'select_service': "Qaysi xizmat uchun navbat olmoqchisiz?",
        'select_date': "📅 Qaysi kunga navbat olmoqchisiz?",
        'select_time': "⏰ Bo'sh vaqtlar:",
        'no_time': "❌ Ushbu kunda bo'sh vaqt mavjud emas.\nIltimos, boshqa sanani tanlang.",
        'enter_name': "1️⃣ Familiya va Ismingizni kiriting\nMasalan: Abdullayeva Asal",
        'enter_phone': "2️⃣ Telefon raqamingizni yuboring",
        'send_contact': "📲 Kontakt yuborish",
        'confirmation': "✅ Navbatingiz muvaffaqiyatli olindi!\n\n",
        'arrive_early': "⏰ Iltimos, 15 daqiqa oldin kelishingizni tavsiya qilamiz",
        'cancel_success': "✅ Navbat bekor qilindi",
        'no_navbat': "❌ Sizda faol navbat yo'q",
        'branch_info': "📍 Filiallar manzili:\n\n",
        'today': "Bugun",
        'tomorrow': "Ertaga",
        'choose': "Tanlang",
        'orqaga': "Orqaga",
        'tasdiqlash': "✅ Tasdiqlash",
        'bekor_qilish': "❌ Bekor qilish"
    },
    'ru': {
        'welcome': "👋 Добро пожаловать в бот Raximamed!",
        'select_lang': "Выберите язык:",
        'main_menu': "Главное меню:",
        'navbat': "📅 Запись на прием",
        'services': "💅 Услуги",
        'cancel_navbat': "❌ Отменить запись",
        'branches': "📍 Адреса филиалов",
        'back': "🔙 Назад",
        'services_title': "💎 Услуги Raximamed и цены",
        'nails': "💅 Наращивание ногтей — 125,000 сум",
        'remove': "✂️ Снятие ногтей — 110,000 сум",
        'treatment': "🧴 Лечение — 25,000 сум",
        'select_branch': "В какой филиал вы хотите записаться?",
        'select_service': "На какую услугу хотите записаться?",
        'select_date': "📅 На какой день записаться?",
        'select_time': "⏰ Свободное время:",
        'no_time': "❌ На этот день нет свободного времени.\nПожалуйста, выберите другую дату.",
        'enter_name': "1️⃣ Введите Фамилию и Имя\nПример: Иванов Иван",
        'enter_phone': "2️⃣ Отправьте ваш номер телефона",
        'send_contact': "📲 Отправить контакт",
        'confirmation': "✅ Ваша запись успешно создана!\n\n",
        'arrive_early': "⏰ Пожалуйста, приходите за 15 минут до записи",
        'cancel_success': "✅ Запись отменена",
        'no_navbat': "❌ У вас нет активных записей",
        'branch_info': "📍 Адреса филиалов:\n\n",
        'today': "Сегодня",
        'tomorrow': "Завтра",
        'choose': "Выбрать",
        'orqaga': "Назад",
        'tasdiqlash': "✅ Подтвердить",
        'bekor_qilish': "❌ Отменить"
    }
}

# Filiallar ma'lumotlari
import os
from pathlib import Path

# Video fayllarni tekshirish funksiyasi
def check_videos_exist():
    video_paths = {
        'yunusobod': "videos1/yunusobod.mp4",
        'nurafshon': "videos1/nurafshon.mp4", 
        'oybek': "videos1/oybek.mp4",
        'sergeli': "videos1/sergeli.mp4"
    }
    
    for branch, path in video_paths.items():
        if os.path.exists(path):
            print(f"✅ {branch}: {path} - MAVJUD")
        else:
            print(f"❌ {branch}: {path} - MAVJUD EMAS")

# Dastur boshida tekshirish
check_videos_exist()

# BRANCHES lug'atini to'g'rilash
BRANCHES = {
    "yunusobod": {
        "uz": {"name": "Yunusobod", "address": "11-mavze, 32A"},
        "ru": {"name": "Юнусабад", "address": "11-й массив, 32A"},
        "video": "videos1/yunusobod.mp4",
        "location": {"lat": 41.367042, "lon": 69.288624}
    },
    "nurafshon": {
        "uz": {"name": "Nurafshon", "address": "Yesenin ko'chasi, 15"},
        "ru": {"name": "Нурафшон", "address": "улица Есенина, 15"},
        "video": "videos1/nurafshon.mp4",
        "location": {"lat": 41.305450, "lon": 69.207160}
    },
    "oybek": {
        "uz": {"name": "Oybek", "address": "Afrosiyob ko'chasi, 12"},
        "ru": {"name": "Ойбек", "address": "улица Афросиаб, 12"},
        "video": "videos1/oybek.mp4",
        "location": {"lat": 41.299786, "lon": 69.271214}
    },
    "sergeli": {
        "uz": {"name": "Sergeli", "address": "Mirzo Tursunzoda ko'chasi, 42A"},
        "ru": {"name": "Сергели", "address": "улица Мирзо Турсунзаде, 42A"},
        "video": "videos1/sergeli.mp4",
        "location": {"lat": 41.226253, "lon": 69.205153}
    }
}


# Xizmatlar
SERVICES = {
    'pedicure': {
        'uz': 'Pedikyur — 200 000 so‘m',
        'ru': 'Педикюр — 200 000 сум',
        'price': 200000
    },
    'manicure': {
        'uz': 'Manikyur — 100 000 so‘m',
        'ru': 'Маникюр — 100 000 сум',
        'price': 100000
    },
    'remove': {
        'uz': 'Tirnoqni oldirish — 150 000 so‘m',
        'ru': 'Снятие ногтей — 150 000 сум',
        'price': 150000
    }
}

# User data management
class UserData:
    def __init__(self):
        self.user_data = {}
   
    def set_language(self, chat_id: int, lang: str):
        if chat_id not in self.user_data:
            self.user_data[chat_id] = {}
        self.user_data[chat_id]['language'] = lang
   
    def get_language(self, chat_id: int) -> str:
        return self.user_data.get(chat_id, {}).get('language', None)
   
    def set_temp_data(self, chat_id: int, key: str, value):
        if chat_id not in self.user_data:
            self.user_data[chat_id] = {}
        self.user_data[chat_id][key] = value
   
    def get_temp_data(self, chat_id: int, key: str, default=None):
        return self.user_data.get(chat_id, {}).get(key, default)
   
    def clear_temp_data(self, chat_id: int):
        if chat_id in self.user_data:
            lang = self.user_data[chat_id].get('language')
            self.user_data[chat_id] = {'language': lang}

user_data = UserData()

# Tugmalar
class Keyboards:
    @staticmethod
    def language_keyboard():
        return ReplyKeyboardMarkup([
            ["🇺🇿 O'zbek tili", "🇷🇺 Русский язык"]
        ], resize_keyboard=True, one_time_keyboard=True)
   
    @staticmethod
    def main_menu_keyboard(lang: str):
        text = TEXTS[lang]
        return ReplyKeyboardMarkup([
            [text['navbat'], text['services']],
            [text['cancel_navbat'], text['branches']]
        ], resize_keyboard=True)
   
    @staticmethod
    def back_keyboard(lang: str):
        return ReplyKeyboardMarkup([[TEXTS[lang]['back']]], resize_keyboard=True, one_time_keyboard=True)
   
    @staticmethod
    def branches_keyboard(lang: str):
        keyboard = []
        branches = list(BRANCHES.items())
       
        for i in range(0, len(branches), 2):
            row = []
            branch_id1, branch_info1 = branches[i]
            row.append(f"🏢 {branch_info1[lang]['name']}")
           
            if i + 1 < len(branches):
                branch_id2, branch_info2 = branches[i + 1]
                row.append(f"🏢 {branch_info2[lang]['name']}")
           
            keyboard.append(row)
       
        keyboard.append([TEXTS[lang]['back']])
        return ReplyKeyboardMarkup(keyboard, resize_keyboard=True)
   
    @staticmethod
    def services_for_appointment_keyboard(lang: str):
        keyboard = []
        services = list(SERVICES.items())
       
        for i in range(0, len(services), 2):
            row = []
            service_id1, service_info1 = services[i]
            row.append(service_info1[lang])
           
            if i + 1 < len(services):
                service_id2, service_info2 = services[i + 1]
                row.append(service_info2[lang])
           
            keyboard.append(row)
       
        keyboard.append([TEXTS[lang]['back']])
        return ReplyKeyboardMarkup(keyboard, resize_keyboard=True)
   
    @staticmethod
    def dates_keyboard(lang: str):
        keyboard = []
        today = datetime.now()
       
        row = []
        for i in range(7):
            date = today + timedelta(days=i)
           
            if i == 0:
                display_date = TEXTS[lang]['today']
            elif i == 1:
                display_date = TEXTS[lang]['tomorrow']
            else:
                weekdays_uz = ['du', 'se', 'ch', 'pa', 'ju', 'sh', 'ya']
                weekdays_ru = ['пн', 'вт', 'ср', 'чт', 'пт', 'сб', 'вс']
                months_uz = ['yanvar', 'fevral', 'mart', 'aprel', 'may', 'iyun',
                           'iyul', 'avgust', 'sentabr', 'oktabr', 'noyabr', 'dekabr']
                months_ru = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
                           'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря']
               
                if lang == 'uz':
                    display_date = f"{date.day}-{months_uz[date.month-1]}, {weekdays_uz[date.weekday()]}"
                else:
                    display_date = f"{date.day} {months_ru[date.month-1]}, {weekdays_ru[date.weekday()]}"
           
            row.append(f"📅 {display_date}")
           
            if (i + 1) % 3 == 0 or i == 6:
                keyboard.append(row)
                row = []
       
        keyboard.append([TEXTS[lang]['back']])
        return ReplyKeyboardMarkup(keyboard, resize_keyboard=True)
   
    @staticmethod
    def times_keyboard(available_times: list, lang: str):
        keyboard = []
        row = []
       
        for i, time in enumerate(available_times):
            row.append(f"⏰ {time}")
           
            if (i + 1) % 3 == 0 or i == len(available_times) - 1:
                keyboard.append(row)
                row = []
       
        if not available_times:
            keyboard.append([TEXTS[lang]['no_time']])
       
        keyboard.append([TEXTS[lang]['back']])
        return ReplyKeyboardMarkup(keyboard, resize_keyboard=True)
   
    @staticmethod
    def phone_keyboard(lang: str):
        return ReplyKeyboardMarkup([
            [KeyboardButton(TEXTS[lang]['send_contact'], request_contact=True)],
            [TEXTS[lang]['back']]
        ], resize_keyboard=True, one_time_keyboard=True)
   
    @staticmethod
    def confirmation_keyboard(lang: str):
        text = TEXTS[lang]
        return ReplyKeyboardMarkup([
            [text['tasdiqlash'], text['bekor_qilish']]
        ], resize_keyboard=True, one_time_keyboard=True)

# ==================== BOT FUNKSIYALARI ====================
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
   
    admin_type = is_admin(chat_id)
   
    if admin_type:
        await auto_admin_menu(update, context)
        return ConversationHandler.END
   
    await update.message.reply_text(
        "👋 Raximamed botiga xush kelibsiz!\n👋 Добро пожаловать в бот Raximamed!\n\n" +
        "Iltimos, tilni tanlang / Пожалуйста, выберите язык:",
        reply_markup=Keyboards.language_keyboard()
    )
   
    return LANGUAGE

async def admin_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id

    admin_type = is_admin(chat_id)

    if not admin_type:
        await update.message.reply_text(
            "😅 Adashib ketdim\n"
            "🔄 Qaytadan boshlash uchun /start ni bosing\n\n"
            "🇷🇺 RU\n"
            "😅 Вы запутались\n"
            "🔄 Чтобы начать заново, нажмите /start"
        )
        return ConversationHandler.END

    await auto_admin_menu(update, context)
    return ConversationHandler.END

async def select_language(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    message = update.message.text
   
    if "O'zbek" in message or "ўзбек" in message.lower():
        lang = 'uz'
    elif "Русский" in message or "русск" in message.lower():
        lang = 'ru'
    else:
        await update.message.reply_text(
            "Iltimos, tilni tanlang / Пожалуйста, выберите язык:",
            reply_markup=Keyboards.language_keyboard()
        )
        return LANGUAGE
   
    user_data.set_language(chat_id, lang)
    await show_main_menu(update, context, lang)
    return MAIN_MENU

async def show_main_menu(update: Update, context: ContextTypes.DEFAULT_TYPE, lang: str = None):
    chat_id = update.effective_chat.id
   
    if lang is None:
        lang = user_data.get_language(chat_id)
        if lang is None:
            await update.message.reply_text(
                "Iltimos, tilni tanlang / Пожалуйста, выберите язык:",
                reply_markup=Keyboards.language_keyboard()
            )
            return LANGUAGE
   
    text = TEXTS[lang]
   
    await update.message.reply_text(
        text['main_menu'],
        reply_markup=Keyboards.main_menu_keyboard(lang)
    )

async def handle_main_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    lang = user_data.get_language(chat_id)

    if lang is None:
        await update.message.reply_text(
            "Iltimos, tilni tanlang / Пожалуйста, выберите язык:",
            reply_markup=Keyboards.language_keyboard()
        )
        return LANGUAGE

    text = TEXTS[lang]
    message = update.message.text

    if message == text['navbat']:
        user_data.set_temp_data(chat_id, 'current_step', 'name')
        await update.message.reply_text(
            text['select_branch'],
            reply_markup=Keyboards.branches_keyboard(lang)
        )
        return SELECTING_BRANCH

    elif message == text['services']:
        services_text = text['services_title'] + "\n\n"
        for service_id, service_info in SERVICES.items():
            services_text += f"• {service_info[lang]}\n"

        keyboard = [
            [text['navbat']],
            [text['back']]
        ]

        await update.message.reply_text(
            services_text,
            reply_markup=ReplyKeyboardMarkup(keyboard, resize_keyboard=True)
        )
        return MAIN_MENU

    elif message == text['cancel_navbat']:
        cancelled, appointment_info = admin_excel_manager.cancel_appointment(chat_id)

        if cancelled:
            await update.message.reply_text(text['cancel_success'])
            try:
                await send_cancellation_to_channel(
                    context=context,
                    appointment_info=appointment_info
                )
            except Exception as e:
                logger.error(f"Kanalga bekor qilishda xatolik: {e}")
        else:
            await update.message.reply_text(text['no_navbat'])

        await show_main_menu(update, context, lang)
        return MAIN_MENU

    elif message == text['branches']:
        branch_text = "📍 <b>Filiallar manzili:</b>\n\n"

        for branch_id, branch_info in BRANCHES.items():
            name = branch_info[lang]['name']
            address = branch_info[lang].get('address_copy', branch_info[lang]['address'])

            branch_text += f"🏢 <b>{name}</b>\n"
            branch_text += f"📍 <code>{address}</code>\n"
            branch_text += "🕘 09:00 - 20:00\n\n"

        branch_text += (
            "Quyidagi manzillardan qaysi biri sizga yaqin bo'lsa, "
            "shundan nusxa olib <b>Yandex Go</b>, <b>Uklon</b>, "
            "<b>MyTaxi</b> xizmatlaridan topsangiz bo'ladi."
        )

        await update.message.reply_text(
            branch_text,
            parse_mode="HTML"
        )

        await show_main_menu(update, context, lang)
        return MAIN_MENU

    elif message == text['back']:
        await show_main_menu(update, context, lang)
        return MAIN_MENU

async def select_branch(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    lang = user_data.get_language(chat_id)
    message = update.message.text
   
    if message == TEXTS[lang]['back']:
        await show_main_menu(update, context, lang)
        return MAIN_MENU
   
    selected_branch = None
    for branch_id, branch_info in BRANCHES.items():
        if branch_info[lang]['name'] in message:
            selected_branch = branch_id
            break
   
    if selected_branch:
        user_data.set_temp_data(chat_id, 'branch', selected_branch)
        user_data.set_temp_data(chat_id, 'branch_name', BRANCHES[selected_branch][lang]['name'])
       
        await update.message.reply_text(
            TEXTS[lang]['select_service'],
            reply_markup=Keyboards.services_for_appointment_keyboard(lang)
        )
        return SELECTING_SERVICE
    else:
        await update.message.reply_text(
            TEXTS[lang]['select_branch'],
            reply_markup=Keyboards.branches_keyboard(lang)
        )
        return SELECTING_BRANCH

async def select_service(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    lang = user_data.get_language(chat_id)
    message = update.message.text
   
    if message == TEXTS[lang]['back']:
        await update.message.reply_text(
            TEXTS[lang]['select_branch'],
            reply_markup=Keyboards.branches_keyboard(lang)
        )
        return SELECTING_BRANCH
   
    selected_service = None
    for service_id, service_info in SERVICES.items():
        if message.startswith(service_info[lang].split('—')[0].strip()):
            selected_service = service_id
            break
   
    if selected_service:
        user_data.set_temp_data(chat_id, 'service', selected_service)
        user_data.set_temp_data(chat_id, 'service_name', SERVICES[selected_service][lang])
        user_data.set_temp_data(chat_id, 'price', SERVICES[selected_service]['price'])
       
        await update.message.reply_text(
            TEXTS[lang]['select_date'],
            reply_markup=Keyboards.dates_keyboard(lang)
        )
        return SELECTING_DATE
    else:
        await update.message.reply_text(
            "Iltimos, xizmatni tanlang:",
            reply_markup=Keyboards.services_for_appointment_keyboard(lang)
        )
        return SELECTING_SERVICE

async def select_date(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    lang = user_data.get_language(chat_id)
    message = update.message.text
   
    if message == TEXTS[lang]['back']:
        await update.message.reply_text(
            TEXTS[lang]['select_service'],
            reply_markup=Keyboards.services_for_appointment_keyboard(lang)
        )
        return SELECTING_SERVICE
   
    today = datetime.now()
    selected_date = None
   
    if message.startswith("📅"):
        date_text = message[2:].strip()
       
        if TEXTS[lang]['today'] in date_text:
            selected_date = today
        elif TEXTS[lang]['tomorrow'] in date_text:
            selected_date = today + timedelta(days=1)
        else:
            try:
                if lang == 'uz':
                    day = int(date_text.split('-')[0])
                    month_str = date_text.split('-')[1].split(',')[0]
                    months = ['yanvar', 'fevral', 'mart', 'aprel', 'may', 'iyun',
                             'iyul', 'avgust', 'sentabr', 'oktabr', 'noyabr', 'dekabr']
                    month = months.index(month_str) + 1
                else:
                    day = int(date_text.split()[0])
                    month_str = date_text.split()[1].replace(',', '')
                    months = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
                             'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря']
                    month = months.index(month_str) + 1
               
                year = today.year
                if month < today.month:
                    year += 1
               
                selected_date = datetime(year, month, day)
            except:
                pass
   
    if selected_date:
        if selected_date.date() < today.date():
            await update.message.reply_text(
                "❌ Ushbu sana o'tib ketgan. Iltimos, boshqa sana tanlang.",
                reply_markup=Keyboards.dates_keyboard(lang)
            )
            return SELECTING_DATE
       
        date_str = selected_date.strftime("%Y-%m-%d")
        user_data.set_temp_data(chat_id, 'date', date_str)
       
        branch = user_data.get_temp_data(chat_id, 'branch')
        booked_times = admin_excel_manager.get_booked_times(branch, date_str)
       
        all_times = [f"{hour:02d}:00" for hour in range(9, 20)]
        available_times = [t for t in all_times if t not in booked_times]
       
        selected_date = datetime.strptime(date_str, "%Y-%m-%d")
        if selected_date.date() == today.date():
            current_time = today.strftime("%H:%M")
            available_times = [t for t in available_times if t >= current_time]
       
        if available_times:
            await update.message.reply_text(
                TEXTS[lang]['select_time'],
                reply_markup=Keyboards.times_keyboard(available_times, lang)
            )
            return SELECTING_TIME
        else:
            await update.message.reply_text(
                TEXTS[lang]['no_time'],
                reply_markup=Keyboards.dates_keyboard(lang)
            )
            return SELECTING_DATE
    else:
        await update.message.reply_text(
            "Iltimos, sanani tanlang:",
            reply_markup=Keyboards.dates_keyboard(lang)
        )
        return SELECTING_DATE

async def select_time(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    lang = user_data.get_language(chat_id)
    message = update.message.text
   
    if message == TEXTS[lang]['back']:
        await update.message.reply_text(
            TEXTS[lang]['select_date'],
            reply_markup=Keyboards.dates_keyboard(lang)
        )
        return SELECTING_DATE
   
    if message.startswith("⏰"):
        time_str = message[2:].strip()
       
        try:
            if ':' in time_str:
                hour = time_str.split(':')[0]
                time_str = f"{hour}:00"
           
            datetime.strptime(time_str, "%H:%M")
            user_data.set_temp_data(chat_id, 'time', time_str)
           
            await update.message.reply_text(
                TEXTS[lang]['enter_name'],
                reply_markup=Keyboards.back_keyboard(lang)
            )
            return CLIENT_INFO
        except:
            pass
   
    branch = user_data.get_temp_data(chat_id, 'branch')
    date_str = user_data.get_temp_data(chat_id, 'date')
    booked_times = admin_excel_manager.get_booked_times(branch, date_str)
    all_times = [f"{hour:02d}:00" for hour in range(9, 20)]
    available_times = [t for t in all_times if t not in booked_times]
   
    selected_date = datetime.strptime(date_str, "%Y-%m-%d")
    today = datetime.now()
    if selected_date.date() == today.date():
        current_time = today.strftime("%H:%M")
        available_times = [t for t in available_times if t >= current_time]
   
    await update.message.reply_text(
        TEXTS[lang]['select_time'],
        reply_markup=Keyboards.times_keyboard(available_times, lang)
    )
    return SELECTING_TIME

async def get_client_info(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    lang = user_data.get_language(chat_id)
    
    if update.message.contact:
        phone = update.message.contact.phone_number
        user_data.set_temp_data(chat_id, 'phone', phone)
        
        await show_confirmation(update, context, chat_id, lang)
        return CONFIRMATION
    
    message = update.message.text
   
    if message == TEXTS[lang]['back']:
        branch = user_data.get_temp_data(chat_id, 'branch')
        date_str = user_data.get_temp_data(chat_id, 'date')
        booked_times = admin_excel_manager.get_booked_times(branch, date_str)
        all_times = [f"{hour:02d}:00" for hour in range(9, 20)]
        available_times = [t for t in all_times if t not in booked_times]
       
        selected_date = datetime.strptime(date_str, "%Y-%m-%d")
        today = datetime.now()
        if selected_date.date() == today.date():
            current_time = today.strftime("%H:%M")
            available_times = [t for t in available_times if t >= current_time]
       
        await update.message.reply_text(
            TEXTS[lang]['select_time'],
            reply_markup=Keyboards.times_keyboard(available_times, lang)
        )
        return SELECTING_TIME
   
    current_step = user_data.get_temp_data(chat_id, 'current_step', 'name')
   
    if current_step == 'name':
        user_data.set_temp_data(chat_id, 'fio', message.strip())
        user_data.set_temp_data(chat_id, 'current_step', 'phone')
       
        await update.message.reply_text(
            TEXTS[lang]['enter_phone'],
            reply_markup=Keyboards.phone_keyboard(lang)
        )
        return CLIENT_INFO
   
    elif current_step == 'phone':
        phone = message.strip()
        user_data.set_temp_data(chat_id, 'phone', phone)
        
        await show_confirmation(update, context, chat_id, lang)
        return CONFIRMATION

async def show_confirmation(update: Update, context: ContextTypes.DEFAULT_TYPE, chat_id: int, lang: str):
    branch_name = user_data.get_temp_data(chat_id, 'branch_name')
    service_name = user_data.get_temp_data(chat_id, 'service_name')
    date_str = user_data.get_temp_data(chat_id, 'date')
    time_str = user_data.get_temp_data(chat_id, 'time')
    price = user_data.get_temp_data(chat_id, 'price')
    fio = user_data.get_temp_data(chat_id, 'fio')
    phone = user_data.get_temp_data(chat_id, 'phone')
   
    selected_date = datetime.strptime(date_str, "%Y-%m-%d")
    months_uz = ['yanvar', 'fevral', 'mart', 'aprel', 'may', 'iyun',
                'iyul', 'avgust', 'sentabr', 'oktabr', 'noyabr', 'dekabr']
    weekdays_uz = ['Yakshanba', 'Dushanba', 'Seshanba', 'Chorshanba',
                  'Payshanba', 'Juma', 'Shanba']
    months_ru = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
                'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря']
    weekdays_ru = ['воскресенье', 'понедельник', 'вторник', 'среда',
                  'четверг', 'пятница', 'суббота']
   
    if lang == 'uz':
        formatted_date = f"{selected_date.day}-{months_uz[selected_date.month-1]}, {weekdays_uz[selected_date.weekday()]}"
    else:
        formatted_date = f"{selected_date.day} {months_ru[selected_date.month-1]}, {weekdays_ru[selected_date.weekday()]}"
   
    confirmation_text = "❗️ Navbatingizni tasdiqlaysizmi?\n\n"
    confirmation_text += f"🏢 Filial: {branch_name}\n"
    confirmation_text += f"👤 Ism: {fio}\n"
    confirmation_text += f"📞 Telefon: {phone}\n"
    confirmation_text += f"💅 Xizmat: {service_name}\n"
    confirmation_text += f"📅 Sana: {formatted_date}\n"
    confirmation_text += f"🕒 Vaqt: {time_str}\n"
    confirmation_text += f"💰 Narx: {price:,} so'm\n"
   
    await update.message.reply_text(
        confirmation_text,
        reply_markup=Keyboards.confirmation_keyboard(lang)
    )

async def confirm_appointment(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    lang = user_data.get_language(chat_id)
    message = update.message.text

    if message in (TEXTS[lang]['bekor_qilish'], TEXTS[lang]['back']):
        user_data.clear_temp_data(chat_id)
        await update.message.reply_text("❌ Navbat bekor qilindi.")
        await show_main_menu(update, context, lang)
        return MAIN_MENU

    if message == TEXTS[lang]['tasdiqlash']:
        branch = user_data.get_temp_data(chat_id, 'branch')
        branch_name = user_data.get_temp_data(chat_id, 'branch_name')
        date = user_data.get_temp_data(chat_id, 'date')
        time = user_data.get_temp_data(chat_id, 'time')
        service_name = user_data.get_temp_data(chat_id, 'service_name')
        price = user_data.get_temp_data(chat_id, 'price')
        fio = user_data.get_temp_data(chat_id, 'fio')
        phone = user_data.get_temp_data(chat_id, 'phone')

        appointment_data = {
            'branch': branch,
            'date': date,
            'time': time,
            'service_name': service_name,
            'price': price,
            'fio': fio,
            'phone': phone,
            'chat_id': chat_id
        }

        success = admin_excel_manager.add_appointment(branch, appointment_data, is_admin=False)
        if not success:
            await update.message.reply_text("❌ Navbatni saqlashda xatolik yuz berdi.")
            await show_main_menu(update, context, lang)
            return MAIN_MENU

        branch_address = BRANCHES[branch][lang]['address']
        selected_date = datetime.strptime(date, "%Y-%m-%d")

        if lang == 'uz':
            months = ['yanvar', 'fevral', 'mart', 'aprel', 'may', 'iyun',
                      'iyul', 'avgust', 'sentabr', 'oktabr', 'noyabr', 'dekabr']
            days = ['Dushanba', 'Seshanba', 'Chorshanba', 'Payshanba', 'Juma', 'Shanba', 'Yakshanba']

            formatted_date = f"{selected_date.day}-{months[selected_date.month-1]}, {days[selected_date.weekday()]}"
            final_text = "✅ Navbatingiz muvaffaqiyatli qabul qilindi!\n\n"
        else:
            months = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
                      'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря']
            days = ['понедельник', 'вторник', 'среда', 'четверг', 'пятница', 'суббота', 'воскресенье']

            formatted_date = f"{selected_date.day} {months[selected_date.month-1]}, {days[selected_date.weekday()]}"
            final_text = "✅ Ваша запись успешно принята!\n\n"

        final_text += (
            f"🏢 Filial: {branch_name}\n"
            f"📍 Manzil: {branch_address}\n"
            f"👤 Ism: {fio}\n"
            f"💅 Xizmat: {service_name}\n"
            f"📅 Sana: {formatted_date}\n"
            f"🕒 Vaqt: {time}\n"
            f"💰 Narx: {price:,} so'm\n\n"
            f"{TEXTS[lang]['arrive_early']}"
        )

        await update.message.reply_text(final_text)

        # VIDEO YUBORISH - TO'G'RI KOD
        try:
            video_path = BRANCHES[branch]["video"]
            
            # Video fayl mavjudligini tekshirish
            if os.path.exists(video_path):
                # Video faylni ochish
                with open(video_path, 'rb') as video_file:
                    await update.message.reply_video(
                        video=video_file,
                        caption="📹 Filialga qanday kelish mumkin"
                    )
                logger.info(f"Video yuborildi: {video_path}")
            else:
                logger.error(f"Video fayl topilmadi: {video_path}")
                await update.message.reply_text(
                    "⚠️ Video mavjud emas. Iltimos, filial manziliga e'tibor bering."
                )
        except Exception as e:
            logger.error(f"Video yuborishda xatolik {branch}: {e}")
            # Agar video yuborishda xatolik bo'lsa, faqat text yuborish
            await update.message.reply_text(
                f"📍 {branch_name} filiali manzili: {branch_address}"
            )

        try:
            location = BRANCHES[branch]["location"]
            await update.message.reply_location(
                latitude=location["lat"],
                longitude=location["lon"]
            )
        except Exception as e:
            logger.error(f"Lokatsiya yuborishda xatolik: {e}")

        try:
            await send_appointment_to_channel(
                context=context,
                branch=branch,
                appointment_data=appointment_data,
                lang=lang
            )
        except Exception as e:
            logger.error(f"Kanalga yuborishda xatolik: {e}")

        # Eslatmalarni rejalashtirish
        try:
            await schedule_appointment_reminders(
                context=context,
                appointment_data=appointment_data,
                chat_id=chat_id,
                lang=lang
            )
        except Exception as e:
            logger.error(f"Eslatmalarni rejalashtirishda xatolik: {e}")

        user_data.clear_temp_data(chat_id)
        await show_main_menu(update, context, lang)
        return MAIN_MENU

async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    lang = user_data.get_language(chat_id) or 'uz'
    await update.message.reply_text("Operatsiya bekor qilindi.", reply_markup=Keyboards.main_menu_keyboard(lang))
    user_data.clear_temp_data(chat_id)
    return ConversationHandler.END

async def error_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    logger.error("Xatolik:", exc_info=context.error)
    if update and update.effective_chat:
        await context.bot.send_message(chat_id=update.effective_chat.id, text="Xatolik yuz berdi. /start ni bosing.")

# ==================== ASOSIY BOT ====================
def main():
    if BOT_TOKEN == "YOUR_BOT_TOKEN_HERE":
        print("⚠️ BOT_TOKEN ni o'zgartiring!")
        return

    application = Application.builder().token(BOT_TOKEN).build()

    # 1. ODDIY MIJOZLAR UCHUN
    client_conv_handler = ConversationHandler(
        entry_points=[CommandHandler("start", start)],
        states={
            LANGUAGE: [MessageHandler(filters.TEXT & ~filters.COMMAND, select_language)],
            MAIN_MENU: [MessageHandler(filters.TEXT & ~filters.COMMAND, handle_main_menu)],
            SELECTING_BRANCH: [MessageHandler(filters.TEXT & ~filters.COMMAND, select_branch)],
            SELECTING_SERVICE: [MessageHandler(filters.TEXT & ~filters.COMMAND, select_service)],
            SELECTING_DATE: [MessageHandler(filters.TEXT & ~filters.COMMAND, select_date)],
            SELECTING_TIME: [MessageHandler(filters.TEXT & ~filters.COMMAND, select_time)],
            CLIENT_INFO: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, get_client_info),
                MessageHandler(filters.CONTACT, get_client_info)
            ],
            CONFIRMATION: [MessageHandler(filters.TEXT & ~filters.COMMAND, confirm_appointment)],
        },
        fallbacks=[CommandHandler("cancel", cancel)],
        per_chat=True,
        conversation_timeout=600,
    )
    application.add_handler(client_conv_handler)

    # 2. Admin panelga kirish
    application.add_handler(CommandHandler("admin", admin_command))

    # 3. Inline tugma orqali navbat bekor qilish
    application.add_handler(CallbackQueryHandler(handle_cancel_callback, pattern=f"^{CANCEL_CALLBACK_PREFIX}"))

    # 4. Kanal/guruhdagi reply xabarlarni ushlash (MUHIM: FAQAT SUPER_GROUP)
    application.add_handler(MessageHandler(
        filters.REPLY & filters.ChatType.SUPERGROUP,
        handle_reply_message
    ))

    # 5. Shaxsiy chatdagi oddiy xabarlar — admin menyusi
    application.add_handler(MessageHandler(
        filters.TEXT & ~filters.COMMAND & filters.ChatType.PRIVATE,
        handle_admin_commands
    ))

    # 6. Xatoliklarni ushlash
    application.add_error_handler(error_handler)

    # 7. Eslatmalarni o'rnatish
    application.job_queue.run_once(setup_reminders, when=5)

    print("🤖 Bot ishga tushdi!")
    print("⏰ Eslatmalar faollashtirildi!")
    application.run_polling(allowed_updates=Update.ALL_TYPES)
if __name__ == "__main__":
    main()