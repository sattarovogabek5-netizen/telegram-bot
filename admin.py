import logging
import pandas as pd
from datetime import datetime, timedelta
from telegram import Update, ReplyKeyboardMarkup, KeyboardButton, InlineKeyboardButton, InlineKeyboardMarkup, InputFile
from telegram.ext import ContextTypes
import os
import asyncio
import re
import io

logger = logging.getLogger(__name__)

# ==================== KONFIGURATSIYA ====================
# Kanal ID lari
CHANNEL_IDS = {
    'yunusobod': -1003608376722,
    'nurafshon': -1003082725548,
    'oybek': -1003637757466,
    'sergeli': -1003568835392
}

# Admin ID lari
SUPER_ADMIN_IDS = {7512762749, 7459833029
}
ALL_ADMIN_IDS = {
    7512762749, 7459833041, 5410989705, 1079198452, 7459833030
}

FILIAL_ADMIN_IDS = {
    'yunusobod': [7459833041, 7512762749],
    'nurafshon': [5410989705, 7512762749],
    'oybek': [7459833032, 7512762749],
    'sergeli': [1079198452, 7512762749]
}

BRANCH_NAMES = {
    'yunusobod': 'Yunusobod',
    'nurafshon': 'Nurafshon',
    'oybek': 'Oybek',
    'sergeli': 'Sergeli'
}

EXCEL_FILE = "Raximamed.xlsx"

# ==================== INLINE CALLBACK KONSTANTALARI ====================
CANCEL_CALLBACK_PREFIX = "cancel_"

# ==================== EXCEL MANAGER KLASSI ====================
class ExcelManager:
    def __init__(self, filename=EXCEL_FILE):
        self.filename = filename
        self.ensure_excel_exists()
  
    def ensure_excel_exists(self):
        if not os.path.exists(self.filename):
            with pd.ExcelWriter(self.filename, engine='openpyxl') as writer:
                for branch in BRANCH_NAMES.keys():
                    df = pd.DataFrame(columns=[
                        'Sana', 'Vaqt', 'Xizmat', 'Narx', 'FIO',
                        'Telefon', 'Holat', 'ChatID', 'IsAdmin'
                    ])
                    df.to_excel(writer, sheet_name=branch, index=False)
  
    def get_booked_times(self, branch: str, date: str, include_admin_slots=True):
        try:
            df = pd.read_excel(self.filename, sheet_name=branch)
            if df.empty:
                return []
          
            if include_admin_slots:
                booked = df[(df['Sana'] == date) & (df['Holat'] == 'active')]['Vaqt'].tolist()
            else:
                booked = df[(df['Sana'] == date) & (df['Holat'] == 'active') & (df['IsAdmin'] == False)]['Vaqt'].tolist()
          
            booked_times = []
            for t in booked:
                try:
                    if isinstance(t, str):
                        time_str = t.split(':')[0] + ':00'
                    else:
                        time_str = str(t).split(':')[0] + ':00'
                    booked_times.append(time_str)
                except:
                    continue
          
            return booked_times
        except Exception as e:
            logger.error(f"Band vaqtlarni olishda xatolik: {e}")
            return []
  
    def add_appointment(self, branch: str, data: dict, is_admin=False):
        try:
            df = pd.read_excel(self.filename, sheet_name=branch)
          
            time_str = data['time']
            if ':' in time_str and len(time_str.split(':')) > 1:
                hour = time_str.split(':')[0]
                time_str = f"{hour}:00"
          
            new_row = {
                'Sana': data['date'],
                'Vaqt': time_str,
                'Xizmat': data['service_name'],
                'Narx': data['price'],
                'FIO': data['fio'],
                'Telefon': data['phone'],
                'Holat': 'active',
                'ChatID': data['chat_id'],
                'IsAdmin': is_admin
            }
          
            df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
          
            with pd.ExcelWriter(self.filename, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                df.to_excel(writer, sheet_name=branch, index=False)
          
            return True
        except Exception as e:
            logger.error(f"Navbat qo'shishda xatolik: {e}")
            return False
  
    def get_appointment_by_chat_id(self, chat_id: int):
        try:
            for branch in BRANCH_NAMES.keys():
                df = pd.read_excel(self.filename, sheet_name=branch)
              
                if not df.empty:
                    mask = (df['ChatID'] == chat_id) & (df['Holat'] == 'active')
                    if mask.any():
                        idx = df[mask].index[-1]
                      
                        time_value = df.at[idx, 'Vaqt']
                        if pd.notna(time_value):
                            if isinstance(time_value, str):
                                time_str = time_value.split(':')[0] + ':00'
                            else:
                                time_str = str(time_value).split(':')[0] + ':00'
                        else:
                            time_str = "Noma'lum"
                      
                        return {
                            'branch': branch,
                            'fio': str(df.at[idx, 'FIO']) if pd.notna(df.at[idx, 'FIO']) else "Noma'lum",
                            'phone': str(df.at[idx, 'Telefon']) if pd.notna(df.at[idx, 'Telefon']) else "Noma'lum",
                            'chat_id': int(df.at[idx, 'ChatID']) if pd.notna(df.at[idx, 'ChatID']) else 0,
                            'date': str(df.at[idx, 'Sana']) if pd.notna(df.at[idx, 'Sana']) else "Noma'lum",
                            'time': time_str,
                            'service': str(df.at[idx, 'Xizmat']) if pd.notna(df.at[idx, 'Xizmat']) else "Noma'lum",
                            'price': float(df.at[idx, 'Narx']) if pd.notna(df.at[idx, 'Narx']) else 0,
                            'is_admin': bool(df.at[idx, 'IsAdmin']) if pd.notna(df.at[idx, 'IsAdmin']) else False
                        }
            return None
        except Exception as e:
            logger.error(f"Chat ID bo'yicha navbat topishda xatolik: {e}")
            return None
  
    def cancel_appointment(self, chat_id: int):
        try:
            cancelled = False
            appointment_info = None
          
            for branch in BRANCH_NAMES.keys():
                df = pd.read_excel(self.filename, sheet_name=branch)
              
                if not df.empty:
                    mask = (df['ChatID'] == chat_id) & (df['Holat'] == 'active')
                    if mask.any():
                        idx = df[mask].index[-1]
                      
                        time_value = df.at[idx, 'Vaqt']
                        if pd.notna(time_value):
                            if isinstance(time_value, str):
                                time_str = time_value.split(':')[0] + ':00'
                            else:
                                time_str = str(time_value).split(':')[0] + ':00'
                        else:
                            time_str = "Noma'lum"
                      
                        appointment_info = {
                            'branch': branch,
                            'fio': str(df.at[idx, 'FIO']) if pd.notna(df.at[idx, 'FIO']) else "Noma'lum",
                            'phone': str(df.at[idx, 'Telefon']) if pd.notna(df.at[idx, 'Telefon']) else "Noma'lum",
                            'date': str(df.at[idx, 'Sana']) if pd.notna(df.at[idx, 'Sana']) else "Noma'lum",
                            'time': time_str,
                            'service': str(df.at[idx, 'Xizmat']) if pd.notna(df.at[idx, 'Xizmat']) else "Noma'lum",
                            'price': float(df.at[idx, 'Narx']) if pd.notna(df.at[idx, 'Narx']) else 0,
                            'is_admin': bool(df.at[idx, 'IsAdmin']) if pd.notna(df.at[idx, 'IsAdmin']) else False
                        }
                      
                        df.at[idx, 'Holat'] = 'cancelled'
                        cancelled = True
                      
                        with pd.ExcelWriter(self.filename, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                            df.to_excel(writer, sheet_name=branch, index=False)
                      
                        break
          
            return cancelled, appointment_info
        except Exception as e:
            logger.error(f"Navbatni bekor qilishda xatolik: {e}")
            return False, None
  
    def get_empty_slots(self, branch: str, date: str, is_admin=False):
        try:
            all_times = [f"{hour:02d}:00" for hour in range(9, 20)]
           
            if is_admin:
                booked_times = self.get_booked_times(branch, date, include_admin_slots=False)
            else:
                booked_times = self.get_booked_times(branch, date, include_admin_slots=True)
          
            empty_slots = [t for t in all_times if t not in booked_times]
          
            if date == datetime.now().strftime("%Y-%m-%d"):
                current_time = datetime.now().strftime("%H:%M")
                empty_slots = [t for t in empty_slots if t >= current_time]
          
            return empty_slots
        except Exception as e:
            logger.error(f"Bo'sh vaqtlarni olishda xatolik: {e}")
            return []
            
    def get_branch_stats(self, branch: str):
        try:
            df = pd.read_excel(self.filename, sheet_name=branch)
            
            if df.empty:
                return {
                    'total': 0,
                    'active': 0,
                    'cancelled': 0,
                    'today': 0,
                    'revenue': 0,
                    'today_revenue': 0
                }
            
            # Umumiy statistikalar
            total = len(df)
            active = len(df[df['Holat'] == 'active'])
            cancelled = len(df[df['Holat'] == 'cancelled'])
            
            # Bugungi navbatlar
            today = datetime.now().strftime("%Y-%m-%d")
            today_appointments = df[(df['Sana'] == today) & (df['Holat'] == 'active')]
            today_count = len(today_appointments)
            
            # Daromadlar
            revenue = df[df['Holat'] == 'active']['Narx'].sum() if 'Narx' in df.columns else 0
            today_revenue = today_appointments['Narx'].sum() if not today_appointments.empty else 0
            
            return {
                'total': total,
                'active': active,
                'cancelled': cancelled,
                'today': today_count,
                'revenue': revenue,
                'today_revenue': today_revenue
            }
        except Exception as e:
            logger.error(f"Filial statistikasini olishda xatolik: {e}")
            return None
            
    def get_all_clients(self):
        try:
            all_clients = []
            for branch in BRANCH_NAMES.keys():
                df = pd.read_excel(self.filename, sheet_name=branch)
                
                if not df.empty:
                    for _, row in df.iterrows():
                        client_info = {
                            'branch': branch,
                            'fio': str(row['FIO']) if pd.notna(row['FIO']) else "Noma'lum",
                            'phone': str(row['Telefon']) if pd.notna(row['Telefon']) else "Noma'lum",
                            'date': str(row['Sana']) if pd.notna(row['Sana']) else "Noma'lum",
                            'time': str(row['Vaqt']).split(':')[0] + ':00' if pd.notna(row['Vaqt']) else "Noma'lum",
                            'service': str(row['Xizmat']) if pd.notna(row['Xizmat']) else "Noma'lum",
                            'price': float(row['Narx']) if pd.notna(row['Narx']) else 0,
                            'chat_id': int(row['ChatID']) if pd.notna(row['ChatID']) else 0,
                            'is_admin': bool(row['IsAdmin']) if pd.notna(row['IsAdmin']) else False,
                            'status': str(row['Holat']) if pd.notna(row['Holat']) else 'unknown'
                        }
                        all_clients.append(client_info)
            
            return all_clients
        except Exception as e:
            logger.error(f"Barcha mijozlarni olishda xatolik: {e}")
            return []
            
    def get_branch_clients(self, branch: str):
        try:
            df = pd.read_excel(self.filename, sheet_name=branch)
            clients = []
            
            if not df.empty:
                for _, row in df.iterrows():
                    client_info = {
                        'fio': str(row['FIO']) if pd.notna(row['FIO']) else "Noma'lum",
                        'phone': str(row['Telefon']) if pd.notna(row['Telefon']) else "Noma'lum",
                        'date': str(row['Sana']) if pd.notna(row['Sana']) else "Noma'lum",
                        'time': str(row['Vaqt']).split(':')[0] + ':00' if pd.notna(row['Vaqt']) else "Noma'lum",
                        'service': str(row['Xizmat']) if pd.notna(row['Xizmat']) else "Noma'lum",
                        'price': float(row['Narx']) if pd.notna(row['Narx']) else 0,
                        'chat_id': int(row['ChatID']) if pd.notna(row['ChatID']) else 0,
                        'is_admin': bool(row['IsAdmin']) if pd.notna(row['IsAdmin']) else False,
                        'status': str(row['Holat']) if pd.notna(row['Holat']) else 'unknown'
                    }
                    clients.append(client_info)
            
            return clients
        except Exception as e:
            logger.error(f"Filial mijozlarini olishda xatolik: {e}")
            return []
            
    def get_today_appointments_all(self):
        try:
            today = datetime.now().strftime("%Y-%m-%d")
            all_appointments = []
            
            for branch in BRANCH_NAMES.keys():
                df = pd.read_excel(self.filename, sheet_name=branch)
                
                if not df.empty:
                    today_appointments = df[(df['Sana'] == today) & (df['Holat'] == 'active')]
                    
                    for _, row in today_appointments.iterrows():
                        appointment = {
                            'branch': branch,
                            'fio': str(row['FIO']) if pd.notna(row['FIO']) else "Noma'lum",
                            'phone': str(row['Telefon']) if pd.notna(row['Telefon']) else "Noma'lum",
                            'time': str(row['Vaqt']).split(':')[0] + ':00' if pd.notna(row['Vaqt']) else "Noma'lum",
                            'service': str(row['Xizmat']) if pd.notna(row['Xizmat']) else "Noma'lum",
                            'price': float(row['Narx']) if pd.notna(row['Narx']) else 0,
                            'chat_id': int(row['ChatID']) if pd.notna(row['ChatID']) else 0,
                            'is_admin': bool(row['IsAdmin']) if pd.notna(row['IsAdmin']) else False
                        }
                        all_appointments.append(appointment)
            
            return all_appointments
        except Exception as e:
            logger.error(f"Bugungi navbatlarni olishda xatolik: {e}")
            return []
            
    def get_total_revenue(self):
        try:
            total_revenue = 0
            today = datetime.now().strftime("%Y-%m-%d")
            today_revenue = 0
            
            for branch in BRANCH_NAMES.keys():
                df = pd.read_excel(self.filename, sheet_name=branch)
                
                if not df.empty:
                    active_payments = df[df['Holat'] == 'active']
                    total_revenue += active_payments['Narx'].sum() if 'Narx' in active_payments.columns else 0
                    
                    today_payments = df[(df['Sana'] == today) & (df['Holat'] == 'active')]
                    today_revenue += today_payments['Narx'].sum() if 'Narx' in today_payments.columns else 0
            
            return {
                'total_revenue': total_revenue,
                'today_revenue': today_revenue
            }
        except Exception as e:
            logger.error(f"Umumiy daromadni hisoblashda xatolik: {e}")
            return {'total_revenue': 0, 'today_revenue': 0}

excel_manager = ExcelManager()

# ==================== ADMIN TEKSHIRISH ====================
def is_super_admin(chat_id: int) -> bool:
    return chat_id in SUPER_ADMIN_IDS

def is_filial_admin(chat_id: int):
    for branch, admin_ids in FILIAL_ADMIN_IDS.items():
        if chat_id in admin_ids:
            return branch
    return None

def is_admin(chat_id: int):
    if is_super_admin(chat_id):
        return "super_admin"
    filial = is_filial_admin(chat_id)
    if filial:
        return filial
    return None

def is_any_admin(chat_id: int) -> bool:
    return chat_id in ALL_ADMIN_IDS

# ==================== AUTOMATIK ADMIN OYNASI ====================
async def auto_admin_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
   
    context.user_data.clear()
  
    admin_type = is_admin(chat_id)
  
    if admin_type == "super_admin":
        keyboard = [
            ["📊 Umumiy statistika", "👥 Barcha mijozlar"],
            ["📅 Bugungi navbatlar", "💰 Umumiy daromad"],
            ["📢 Reklama yuborish", "📤 Excel yuklab olish"],
            ["🏢 Filiallar", "❌ Asosiy bot menyusi"]
        ]
      
        await update.message.reply_text(
            "👑 SUPER ADMIN PANELI\n\n"
            "Barcha filiallar ustidan to'liq nazorat.\n\n"
            "Quyidagi imkoniyatlar mavjud:",
            reply_markup=ReplyKeyboardMarkup(keyboard, resize_keyboard=True)
        )
        return "SUPER_ADMIN_MENU"
  
    elif admin_type in ['yunusobod', 'nurafshon', 'oybek', 'sergeli']:
        branch_name = BRANCH_NAMES[admin_type]
        channel_id = CHANNEL_IDS.get(admin_type)
        channel_link = f"https://t.me/c/{str(abs(channel_id))[4:]}" if channel_id else "Mavjud emas"
      
        keyboard = [
            [f"📊 {branch_name} statistika", f"📅 {branch_name} navbatlari"],
            [f"👥 {branch_name} mijozlari", f"💰 {branch_name} daromadi"],
            [f"📢 {branch_name} reklama", "❌ Asosiy bot menyusi"]
        ]
      
        await update.message.reply_text(
            f"🏢 {branch_name.upper()} ADMIN PANELI\n\n"
            f"Faqat {branch_name} filiali ustidan nazorat.\n\n"
            f"Kanal: {channel_link}\n\n"
            f"Kanalda istalgan xabarga javob yozishingiz va mijozga xabar boradi.",
            reply_markup=ReplyKeyboardMarkup(keyboard, resize_keyboard=True),
            disable_web_page_preview=True
        )
        return "FILIAL_ADMIN_MENU"
  
    else:
        return None

# ==================== ADMIN BUYRUG'LARINI BOSHQARISH ====================
async def handle_admin_commands(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    
    if 'ad_type' in context.user_data:
        await send_advertisement(update, context)
        return
    
    admin_type = is_admin(chat_id)
    
    if not admin_type:
        await update.message.reply_text(
            "😅 Adashib ketdim\n"
            "🔄 Qaytadan boshlash uchun /start ni bosing\n\n"
            "🇷🇺 RU\n"
            "😅 Вы запутались\n"
            "🔄 Чтобы начать заново, нажмите /start"
        )
        return
    
    message_text = update.message.text
    
    # Super admin buyruqlari
    if admin_type == "super_admin":
        if message_text == "📊 Umumiy statistika":
            await show_super_stats(update, context)
        elif message_text == "👥 Barcha mijozlar":
            await show_all_clients_super(update, context)
        elif message_text == "📅 Bugungi navbatlar":
            await show_today_appointments_all(update, context)
        elif message_text == "💰 Umumiy daromad":
            await show_total_revenue(update, context)
        elif message_text == "📢 Reklama yuborish":
            await ask_super_advertisement(update, context)
            return "WAITING_AD_TEXT"
        elif message_text == "📤 Excel yuklab olish":
            await export_excel_super(update, context)
        elif message_text == "🏢 Filiallar":
            await show_branches_info(update, context)
        elif message_text == "❌ Asosiy bot menyusi":
            await update.message.reply_text(
                "🏠 Asosiy bot menyusiga qaytildi.\n"
                "Admin paneliga qaytish uchun /admin yozing.",
                reply_markup=ReplyKeyboardMarkup([['/start']], resize_keyboard=True)
            )
            return "END"
        else:
            await update.message.reply_text("❌ Noma'lum buyruq!")
    
    # Filial admin buyruqlari
    elif admin_type in ['yunusobod', 'nurafshon', 'oybek', 'sergeli']:
        branch_name = BRANCH_NAMES[admin_type]
        
        if message_text == f"📊 {branch_name} statistika":
            await show_branch_stats(update, context, admin_type)
        elif message_text == f"📅 {branch_name} navbatlari":
            await show_branch_appointments(update, context, admin_type)
        elif message_text == f"👥 {branch_name} mijozlari":
            await show_branch_clients(update, context, admin_type)
        elif message_text == f"💰 {branch_name} daromadi":
            await show_branch_revenue(update, context, admin_type)
        elif message_text == f"📢 {branch_name} reklama":
            await ask_branch_advertisement(update, context, admin_type)
            return "WAITING_AD_TEXT"
        elif message_text == "❌ Asosiy bot menyusi":
            await update.message.reply_text(
                "🏠 Asosiy bot menyusiga qaytildi.\n"
                "Admin paneliga qaytish uchun /admin yozing.",
                reply_markup=ReplyKeyboardMarkup([['/start']], resize_keyboard=True)
            )
            return "END"
        else:
            await update.message.reply_text("❌ Noma'lum buyruq!")

# ==================== SUPER ADMIN FUNKSIYALARI ====================
async def show_super_stats(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        stats_text = "📊 UMUMIY STATISTIKA\n\n"
        total_clients = 0
        total_today = 0
        total_revenue = 0
        total_today_revenue = 0
        
        for branch in BRANCH_NAMES.keys():
            stats = excel_manager.get_branch_stats(branch)
            if stats:
                branch_name = BRANCH_NAMES[branch]
                stats_text += f"🏢 {branch_name}:\n"
                stats_text += f"• Jami navbatlar: {stats['total']}\n"
                stats_text += f"• Aktiv navbatlar: {stats['active']}\n"
                stats_text += f"• Bekor qilingan: {stats['cancelled']}\n"
                stats_text += f"• Bugungi navbatlar: {stats['today']}\n"
                stats_text += f"• Bugungi daromad: {stats['today_revenue']:,.0f} so'm\n"
                stats_text += f"• Umumiy daromad: {stats['revenue']:,.0f} so'm\n\n"
                
                total_clients += stats['active']
                total_today += stats['today']
                total_revenue += stats['revenue']
                total_today_revenue += stats['today_revenue']
        
        stats_text += f"📈 UMUMIY HISOB:\n"
        stats_text += f"• Jami mijozlar: {total_clients}\n"
        stats_text += f"• Bugungi navbatlar: {total_today}\n"
        stats_text += f"• Bugungi daromad: {total_today_revenue:,.0f} so'm\n"
        stats_text += f"• Umumiy daromad: {total_revenue:,.0f} so'm"
        
        await update.message.reply_text(stats_text)
    except Exception as e:
        logger.error(f"Super admin statistikasini ko'rsatishda xatolik: {e}")
        await update.message.reply_text("❌ Statistika yuklashda xatolik yuz berdi!")

async def show_all_clients_super(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        clients = excel_manager.get_all_clients()
        
        if not clients:
            await update.message.reply_text("ℹ️ Hozircha mijozlar mavjud emas!")
            return
        
        text = "👥 BARCHA MIJOZLAR\n\n"
        text += f"📊 Jami mijozlar: {len(clients)}\n\n"
        
        for i, client in enumerate(clients[:50], 1):
            status_icon = "✅" if client.get('status') == 'active' else "❌"
            text += f"{i}. {status_icon} {client['fio']}\n"
            text += f"   📞 {client['phone']}\n"
            text += f"   🏢 {BRANCH_NAMES[client['branch']]}\n"
            text += f"   📅 {client['date']} - {client['time']}\n"
            text += f"   💅 {client['service']}\n"
            text += f"   💰 {client['price']:,.0f} so'm\n"
            text += f"   📱 ChatID: {client['chat_id']}\n"
            text += f"   👑 {'Admin' if client['is_admin'] else 'Mijoz'}\n"
            text += f"   📊 Holat: {client.get('status', 'noma\'lum')}\n"
            text += "─" * 30 + "\n"
        
        if len(clients) > 50:
            text += f"\n... va yana {len(clients) - 50} ta mijoz"
        
        await update.message.reply_text(text[:4000])
        
    except Exception as e:
        logger.error(f"Barcha mijozlarni ko'rsatishda xatolik: {e}")
        await update.message.reply_text("❌ Mijozlar ro'yxatini yuklashda xatolik!")

async def show_today_appointments_all(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        appointments = excel_manager.get_today_appointments_all()
        today = datetime.now().strftime("%Y-%m-%d")
        
        if not appointments:
            await update.message.reply_text(f"📅 {today} kuni hozircha navbatlar mavjud emas!")
            return
        
        text = f"📅 BUGUNGI NAVBATLAR ({today})\n\n"
        text += f"📊 Jami navbatlar: {len(appointments)}\n\n"
        
        for i, app in enumerate(appointments, 1):
            text += f"{i}. {app['fio']}\n"
            text += f"   📞 {app['phone']}\n"
            text += f"   🏢 {BRANCH_NAMES[app['branch']]}\n"
            text += f"   ⏰ {app['time']}\n"
            text += f"   💅 {app['service']}\n"
            text += f"   💰 {app['price']:,.0f} so'm\n"
            text += f"   📱 ChatID: {app['chat_id']}\n"
            text += f"   👑 {'Admin' if app['is_admin'] else 'Mijoz'}\n"
            text += "─" * 30 + "\n"
        
        await update.message.reply_text(text[:4000])
        
    except Exception as e:
        logger.error(f"Bugungi navbatlarni ko'rsatishda xatolik: {e}")
        await update.message.reply_text("❌ Bugungi navbatlarni yuklashda xatolik!")

async def show_total_revenue(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        revenue_data = excel_manager.get_total_revenue()
        
        text = "💰 UMUMIY DAROMAD\n\n"
        
        for branch in BRANCH_NAMES.keys():
            stats = excel_manager.get_branch_stats(branch)
            if stats:
                branch_name = BRANCH_NAMES[branch]
                text += f"🏢 {branch_name}:\n"
                text += f"   • Jami daromad: {stats['revenue']:,.0f} so'm\n"
                text += f"   • Bugungi daromad: {stats['today_revenue']:,.0f} so'm\n\n"
        
        text += f"📈 JAMI:\n"
        text += f"• Jami daromad: {revenue_data['total_revenue']:,.0f} so'm\n"
        text += f"• Bugungi daromad: {revenue_data['today_revenue']:,.0f} so'm"
        
        await update.message.reply_text(text)
        
    except Exception as e:
        logger.error(f"Umumiy daromadni ko'rsatishda xatolik: {e}")
        await update.message.reply_text("❌ Daromad ma'lumotlarini yuklashda xatolik!")

async def ask_super_advertisement(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "📢 REKLAMA YUBORISH (BARCHA FILIALLARGA)\n\n"
        "Super admin sifatida reklama BARCHA filial mijozlariga yuboriladi.\n\n"
        "📝 Endi reklama matnini kiriting:",
        reply_markup=ReplyKeyboardMarkup([["🔙 Orqaga"]], resize_keyboard=True)
    )
    
    context.user_data['ad_type'] = 'super'
    return "WAITING_AD_TEXT"

async def export_excel_super(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        with open(EXCEL_FILE, 'rb') as file:
            await update.message.reply_document(
                document=InputFile(file, filename=f"Raximamed_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"),
                caption="📤 Excel fayl yuklab olindi!\n"
                       f"🕒 Yuklab olish vaqti: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
            )
        
        logger.info(f"Super admin excel faylni yuklab oldi: {update.effective_chat.id}")
        
    except Exception as e:
        logger.error(f"Excel faylni yuborishda xatolik: {e}")
        await update.message.reply_text("❌ Excel faylni yuklashda xatolik yuz berdi!")

async def show_branches_info(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        text = "🏢 FILIALLAR HAQIDA MA'LUMOT\n\n"
        
        for branch_id, branch_name in BRANCH_NAMES.items():
            # Filial statistikasini olish
            stats = excel_manager.get_branch_stats(branch_id)
            
            text += f"📍 {branch_name}:\n"
            
            # Kanal havolasi
            channel_id = CHANNEL_IDS.get(branch_id)
            if channel_id:
                channel_link = f"https://t.me/c/{str(abs(channel_id))[4:]}"
                text += f"   • Kanal: {channel_link}\n"
            
            # Adminlar ro'yxati
            admins = FILIAL_ADMIN_IDS.get(branch_id, [])
            admin_names = []
            for admin_id in admins:
                try:
                    user = await context.bot.get_chat(admin_id)
                    admin_name = f"@{user.username}" if user.username else user.first_name
                    admin_names.append(admin_name)
                except:
                    admin_names.append(str(admin_id))
            
            if admin_names:
                text += f"   • Adminlar: {', '.join(admin_names)}\n"
            
            # Statistikalar
            if stats:
                text += f"   • Aktiv mijozlar: {stats['active']}\n"
                text += f"   • Bugungi navbatlar: {stats['today']}\n"
                text += f"   • Umumiy daromad: {stats['revenue']:,.0f} so'm\n"
            
            text += "\n"
        
        # Manzillar
        text += "📍 MANZILLAR:\n"
        addresses = {
            'yunusobod': '11-mavze, 32A',
            'nurafshon': 'Yesenin ko\'chasi, 15',
            'oybek': 'Afrosiyob ko\'chasi, 12',
            'sergeli': 'Mirzo Tursunzoda ko\'chasi, 42A'
        }
        
        for branch_id, address in addresses.items():
            text += f"   • {BRANCH_NAMES[branch_id]}: {address}\n"
        
        await update.message.reply_text(text, disable_web_page_preview=True)
        
    except Exception as e:
        logger.error(f"Filiallar ma'lumotini ko'rsatishda xatolik: {e}")
        await update.message.reply_text("❌ Filiallar ma'lumotini yuklashda xatolik!")

# ==================== FILIAL ADMIN FUNKSIYALARI ====================
async def show_branch_stats(update: Update, context: ContextTypes.DEFAULT_TYPE, branch: str):
    try:
        stats = excel_manager.get_branch_stats(branch)
        
        if not stats:
            await update.message.reply_text("ℹ️ Hozircha statistik ma'lumotlar mavjud emas!")
            return
        
        branch_name = BRANCH_NAMES[branch]
        
        text = f"📊 {branch_name.upper()} STATISTIKASI\n\n"
        text += f"📈 Umumiy ko'rsatkichlar:\n"
        text += f"• Jami navbatlar: {stats['total']}\n"
        text += f"• Aktiv navbatlar: {stats['active']}\n"
        text += f"• Bekor qilingan: {stats['cancelled']}\n"
        text += f"• Bugungi navbatlar: {stats['today']}\n\n"
        
        text += f"💰 Daromadlar:\n"
        text += f"• Bugungi daromad: {stats['today_revenue']:,.0f} so'm\n"
        text += f"• Umumiy daromad: {stats['revenue']:,.0f} so'm"
        
        await update.message.reply_text(text)
        
    except Exception as e:
        logger.error(f"{branch} statistikasini ko'rsatishda xatolik: {e}")
        await update.message.reply_text("❌ Statistikani yuklashda xatolik!")

async def show_branch_appointments(update: Update, context: ContextTypes.DEFAULT_TYPE, branch: str):
    try:
        today = datetime.now().strftime("%Y-%m-%d")
        df = pd.read_excel(EXCEL_FILE, sheet_name=branch)
        
        if df.empty:
            await update.message.reply_text(f"📅 {today} kuni hozircha navbatlar mavjud emas!")
            return
        
        # Bugungi va kelajakdagi navbatlar
        today_appointments = df[(df['Sana'] >= today) & (df['Holat'] == 'active')]
        
        if today_appointments.empty:
            await update.message.reply_text(f"📅 {today} kuni hozircha navbatlar mavjud emas!")
            return
        
        branch_name = BRANCH_NAMES[branch]
        text = f"📅 {branch_name.upper()} NAVBATLARI\n\n"
        
        # Sanalar bo'yicha guruhlash
        for date in sorted(today_appointments['Sana'].unique()):
            date_appointments = today_appointments[today_appointments['Sana'] == date]
            
            # Sana formatlash
            date_obj = datetime.strptime(str(date), "%Y-%m-%d")
            months_uz = ['yanvar', 'fevral', 'mart', 'aprel', 'may', 'iyun',
                        'iyul', 'avgust', 'sentabr', 'oktabr', 'noyabr', 'dekabr']
            weekdays_uz = ['Yakshanba', 'Dushanba', 'Seshanba', 'Chorshanba',
                          'Payshanba', 'Juma', 'Shanba']
            
            formatted_date = f"{date_obj.day}-{months_uz[date_obj.month-1]}, {weekdays_uz[date_obj.weekday()]}"
            
            text += f"📅 {formatted_date}:\n"
            
            # Vaqt tartibida
            date_appointments = date_appointments.sort_values('Vaqt')
            
            for _, row in date_appointments.iterrows():
                time_str = str(row['Vaqt']).split(':')[0] + ':00' if pd.notna(row['Vaqt']) else "Noma'lum"
                fio = str(row['FIO']) if pd.notna(row['FIO']) else "Noma'lum"
                phone = str(row['Telefon']) if pd.notna(row['Telefon']) else "Noma'lum"
                service = str(row['Xizmat']) if pd.notna(row['Xizmat']) else "Noma'lum"
                price = f"{row['Narx']:,.0f}" if pd.notna(row['Narx']) else "0"
                is_admin = "👑" if row.get('IsAdmin', False) else "👤"
                
                text += f"   ⏰ {time_str} - {fio}\n"
                text += f"      📞 {phone} | 💅 {service} | 💰 {price} so'm {is_admin}\n"
            
            text += "\n"
        
        await update.message.reply_text(text[:4000])
        
    except Exception as e:
        logger.error(f"{branch} navbatlarini ko'rsatishda xatolik: {e}")
        await update.message.reply_text("❌ Navbatlarni yuklashda xatolik!")

async def show_branch_clients(update: Update, context: ContextTypes.DEFAULT_TYPE, branch: str):
    try:
        clients = excel_manager.get_branch_clients(branch)
        
        if not clients:
            await update.message.reply_text("ℹ️ Hozircha mijozlar mavjud emas!")
            return
        
        branch_name = BRANCH_NAMES[branch]
        text = f"👥 {branch_name.upper()} MIJOZLARI\n\n"
        text += f"📊 Jami mijozlar: {len(clients)}\n\n"
        
        for i, client in enumerate(clients[:30], 1):
            status_icon = "✅" if client.get('status') == 'active' else "❌"
            text += f"{i}. {status_icon} {client['fio']}\n"
            text += f"   📞 {client['phone']}\n"
            text += f"   📅 {client['date']} - {client['time']}\n"
            text += f"   💅 {client['service']}\n"
            text += f"   💰 {client['price']:,.0f} so'm\n"
            text += f"   📱 ChatID: {client['chat_id']}\n"
            text += f"   👑 {'Admin' if client['is_admin'] else 'Mijoz'}\n"
            text += f"   📊 Holat: {client.get('status', 'noma\'lum')}\n"
            text += "─" * 30 + "\n"
        
        if len(clients) > 30:
            text += f"\n... va yana {len(clients) - 30} ta mijoz"
        
        await update.message.reply_text(text[:4000])
        
    except Exception as e:
        logger.error(f"{branch} mijozlarini ko'rsatishda xatolik: {e}")
        await update.message.reply_text("❌ Mijozlar ro'yxatini yuklashda xatolik!")

async def show_branch_revenue(update: Update, context: ContextTypes.DEFAULT_TYPE, branch: str):
    try:
        stats = excel_manager.get_branch_stats(branch)
        
        if not stats:
            await update.message.reply_text("ℹ️ Hozircha daromad ma'lumotlari mavjud emas!")
            return
        
        branch_name = BRANCH_NAMES[branch]
        
        text = f"💰 {branch_name.upper()} DAROMADI\n\n"
        text += f"📈 Bugungi daromad: {stats['today_revenue']:,.0f} so'm\n"
        text += f"💰 Umumiy daromad: {stats['revenue']:,.0f} so'm\n\n"
        
        # Xizmatlar bo'yicha daromad
        try:
            df = pd.read_excel(EXCEL_FILE, sheet_name=branch)
            
            if not df.empty:
                active_payments = df[df['Holat'] == 'active']
                
                if not active_payments.empty:
                    service_revenue = active_payments.groupby('Xizmat')['Narx'].sum()
                    
                    text += "💅 XIZMATLAR BO'YICHA DAROMAD:\n"
                    for service, revenue in service_revenue.items():
                        text += f"• {service}: {revenue:,.0f} so'm\n"
        
        except Exception as e:
            logger.error(f"Xizmatlar bo'yicha daromadni hisoblashda xatolik: {e}")
        
        await update.message.reply_text(text)
        
    except Exception as e:
        logger.error(f"{branch} daromadini ko'rsatishda xatolik: {e}")
        await update.message.reply_text("❌ Daromad ma'lumotlarini yuklashda xatolik!")

async def ask_branch_advertisement(update: Update, context: ContextTypes.DEFAULT_TYPE, branch: str):
    branch_name = BRANCH_NAMES[branch]
    
    await update.message.reply_text(
        f"📢 {branch_name.upper()} REKLAMASI\n\n"
        "Reklama matnini kiriting:\n\n"
        "ℹ️ Eslatma: Reklama faqat sizning filialingiz mijozlariga yuboriladi.",
        reply_markup=ReplyKeyboardMarkup([["🔙 Orqaga"]], resize_keyboard=True)
    )
    
    context.user_data['ad_type'] = 'branch'
    context.user_data['ad_branch'] = branch
    
    return "WAITING_AD_TEXT"

# ==================== REKLAMA FUNKSIYASI ====================
async def send_advertisement(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    admin_type = is_admin(chat_id)
    
    if not admin_type:
        await update.message.reply_text("❌ Siz admin emassiz!")
        return
    
    message_text = update.message.text
    
    if message_text in ["✅ Ha, yuborish", "❌ Yo'q, bekor qilish", "❌ Yoq, bekor qilish"]:
        await handle_ad_confirmation(update, context)
        return
    
    if message_text == "🔙 Orqaga":
        context.user_data.clear()
        await auto_admin_menu(update, context)
        return
    
    # Matnni saqlash
    context.user_data['ad_text'] = message_text
    
    # Tasdiqlash
    await confirm_advertisement(update, context)
    return "CONFIRM_AD"

async def confirm_advertisement(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Reklamani tasdiqlash"""
    ad_text = context.user_data.get('ad_text', '')
    ad_type = context.user_data.get('ad_type')
    ad_branch = context.user_data.get('ad_branch')
    
    confirm_text = "📢 REKLAMA TASDIQLASH\n\n"
    confirm_text += f"📝 Matn: {ad_text[:100]}{'...' if len(ad_text) > 100 else ''}\n\n"
    
    if ad_type == 'super':
        clients = excel_manager.get_all_clients()
        confirm_text += f"🎯 Maqsad: BARCHA filial mijozlari\n"
    else:  # branch
        clients = excel_manager.get_branch_clients(ad_branch)
        branch_name = BRANCH_NAMES.get(ad_branch, ad_branch)
        confirm_text += f"🎯 Maqsad: {branch_name} filiali mijozlari\n"
    
    total_count = len(clients)
    
    # Holat bo'yicha hisob
    active_count = sum(1 for c in clients if c.get('status') == 'active')
    cancelled_count = sum(1 for c in clients if c.get('status') == 'cancelled')
    
    confirm_text += f"👥 Jami mijozlar: {total_count}\n"
    confirm_text += f"   • Aktiv mijozlar: {active_count}\n"
    confirm_text += f"   • Bekor qilingan: {cancelled_count}\n"
    
    confirm_text += f"\n⚠️ Reklamani yuborishni tasdiqlaysizmi?"
    
    keyboard = [
        ["✅ Ha, yuborish", "❌ Yo'q, bekor qilish"]
    ]
    
    await update.message.reply_text(
        confirm_text,
        reply_markup=ReplyKeyboardMarkup(keyboard, resize_keyboard=True)
    )

async def handle_ad_confirmation(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    message_text = update.message.text

    if message_text == "🔙 Orqaga":
        await auto_admin_menu(update, context)
        return

    if message_text == "✅ Ha, yuborish":
        ad_text = context.user_data.get('ad_text', '')
        ad_type = context.user_data.get('ad_type')
        ad_branch = context.user_data.get('ad_branch')
        admin_name = update.effective_user.username or update.effective_user.first_name or "Admin"

        if not ad_text:
            await update.message.reply_text("❌ Reklama matni topilmadi!")
            await auto_admin_menu(update, context)
            return

        full_ad_text = f"\n\n{ad_text}\n\n"

        sent_count = 0
        failed_count = 0
        active_sent = 0
        cancelled_sent = 0

        # ==================== MIJOZLARNI OLISH ====================
        if ad_type == 'super':
            raw_clients = excel_manager.get_all_clients()
        else:
            raw_clients = excel_manager.get_branch_clients(ad_branch)

        # ==================== CHAT_ID BO‘YICHA UNIKAL QILISH ====================
        unique_clients = {}
        for client in raw_clients:
            cid = client.get('chat_id')
            if cid and cid not in unique_clients:
                unique_clients[cid] = client

        clients = list(unique_clients.values())
        # ======================================================================

        # ==================== REKLAMA YUBORISH ====================
        for client in clients:
            try:
                await context.bot.send_message(
                    chat_id=client['chat_id'],
                    text=full_ad_text
                )

                sent_count += 1

                status = client.get('status', 'unknown')
                if status == 'active':
                    active_sent += 1
                elif status == 'cancelled':
                    cancelled_sent += 1

                await asyncio.sleep(0.1)  # Telegram spam limit

            except Exception as e:
                failed_count += 1
                logger.error(f"Reklama yuborishda xatolik {client.get('chat_id')}: {e}")

        # ==================== NATIJA ====================
        result_text = (
            "✅ REKLAMA YUBORILDI\n\n"
            f"📊 Yuborildi: {sent_count} ta\n"
            f"❌ Yuborilmadi: {failed_count} ta\n\n"
            "📈 Tafsilotlar:\n"
            f"   • Aktiv mijozlar: {active_sent}\n"
            f"   • Bekor qilingan: {cancelled_sent}\n\n"
            f"👤 Admin: @{admin_name}"
        )

        await update.message.reply_text(result_text)

    elif message_text in ["❌ Yo'q, bekor qilish", "❌ Yoq, bekor qilish"]:
        await update.message.reply_text("❌ Reklama yuborish bekor qilindi.")

    # ==================== TOZALASH ====================
    context.user_data.clear()
    await auto_admin_menu(update, context)
# ==================== INLINE CALLBACK HANDLER ====================
async def handle_cancel_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
  
    callback_data = query.data
    user_id = query.from_user.id
  
    if not is_any_admin(user_id):
        await query.edit_message_text(
            "❌ Siz admin emassiz! Faqat adminlar navbatni bekor qilishi mumkin.\n\n"
            f"Foydalanuvchi: @{query.from_user.username or query.from_user.first_name}"
        )
        return
  
    try:
        chat_id = int(callback_data.replace(CANCEL_CALLBACK_PREFIX, ""))
    except:
        await query.edit_message_text("❌ Noto'g'ri format!")
        return
  
    appointment = excel_manager.get_appointment_by_chat_id(chat_id)
  
    if not appointment:
        await query.edit_message_text("❌ Navbat topilmadi!")
        return
  
    branch = appointment['branch']
  
    context.user_data['cancelling_chat_id'] = chat_id
    context.user_data['cancelling_branch'] = branch
    context.user_data['cancelling_user_id'] = user_id
    context.user_data['cancelling_username'] = query.from_user.username or query.from_user.first_name
  
    await query.edit_message_text(
        f"⚠️ NAVBATNI BEKOR QILISH\n\n"
        f"🏢 Filial: {BRANCH_NAMES[branch]}\n"
        f"👤 Mijoz: {appointment['fio']}\n"
        f"📞 Telefon: {appointment['phone']}\n"
        f"📅 Sana: {appointment['date']}\n"
        f"⏰ Vaqt: {appointment['time']}\n"
        f"💅 Xizmat: {appointment['service']}\n"
        f"👑 {'Admin' if appointment.get('is_admin') else 'Mijoz'}\n\n"
        f"❓ Navbatni nima uchun bekor qilmoqchisiz?\n"
        f"Bekor qilish sababini kiriting:",
        parse_mode="HTML"
    )
  
    return

# ==================== REPLY XABARLARNI QABUL QILISH ====================
async def handle_reply_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Kanal/guruhdagi reply xabarni mijozga yuborish"""
    user_id = update.effective_user.id
    
    if not is_any_admin(user_id):
        logger.info(f"Not admin tried to reply: {user_id}")
        return
    
    if 'cancelling_chat_id' in context.user_data:
        await handle_cancellation_reason(update, context)
        return
    
    if not update.message.reply_to_message:
        logger.info("No reply_to_message found")
        return
    
    replied_message = update.message.reply_to_message
    replied_text = replied_message.text or replied_message.caption or ""
    
    if not replied_text:
        await update.message.reply_text("❌ Javob berilayotgan xabarda matn topilmadi!")
        return
    
    chat_id_match = None
    
    chat_id_pattern = r"ChatID:\s*(\d+)"
    match = re.search(chat_id_pattern, replied_text, re.IGNORECASE)
    
    if match:
        try:
            chat_id_match = int(match.group(1))
            logger.info(f"Found ChatID via pattern: {chat_id_match}")
        except:
            pass
    
    if not chat_id_match:
        pattern1 = r"📱\s*ChatID\s*:\s*(\d+)"
        match1 = re.search(pattern1, replied_text)
        if match1:
            try:
                chat_id_match = int(match1.group(1))
                logger.info(f"Found ChatID via pattern1: {chat_id_match}")
            except:
                pass
        
        pattern2 = r"ChatID\s*:\s*(\d+)"
        match2 = re.search(pattern2, replied_text, re.IGNORECASE)
        if match2 and not chat_id_match:
            try:
                chat_id_match = int(match2.group(1))
                logger.info(f"Found ChatID via pattern2: {chat_id_match}")
            except:
                pass
        
        pattern3 = r"(\d{8,})"
        matches = re.findall(pattern3, replied_text)
        for match in matches:
            try:
                chat_id_match = int(match)
                if 10000000 <= chat_id_match <= 9999999999:
                    logger.info(f"Found ChatID via numeric pattern: {chat_id_match}")
                    break
            except:
                continue
    
    if not chat_id_match:
        logger.error(f"ChatID not found in message: {replied_text[:100]}...")
        
        error_msg = (
            "❌ Mijoz ChatID sini aniqlay olmadim!\n\n"
            "Quyidagilarni tekshiring:\n"
            "1. Xabarda 'ChatID: 123456789' qatori borligi\n"
            "2. ChatID raqam ko'rinishida ekanligi\n"
            "3. Siz admin ekanligingiz\n\n"
            "📝 Masalan, to'g'ri xabar formatı:\n"
            "✅ YANGI NAVBAT\n"
            "🏢 Filial: Yunusobod\n"
            "👤 Mijoz: Ali Valiyev\n"
            "📱 ChatID: 7459833029\n"
            "..."
        )
        await update.message.reply_text(error_msg)
        return
    
    admin_name = update.effective_user.username or update.effective_user.first_name or "Admin"
    admin_mention = f"@{admin_name}" if update.effective_user.username else admin_name
    
    try:
        client_text = (
            f"✉️ RAXIMAMED:\n\n"
            f"{update.message.text}\n\n"
            f"👤 Yuboruvchi: {admin_mention}"
        )
        
        await context.bot.send_message(
            chat_id=chat_id_match,
            text=client_text
        )
        
        success_msg = (
            f"✅ Xabar mijozga yuborildi!\n\n"
            f"👤 Mijoz ChatID: {chat_id_match}\n"
            f"👤 Admin: {admin_mention}\n"
            f"⏰ Vaqt: {datetime.now().strftime('%H:%M:%S')}"
        )
        
        await update.message.reply_text(success_msg)
        
        logger.info(f"Message sent to client {chat_id_match} from admin {user_id}")
        
    except Exception as e:
        error_msg = f"❌ Xabar yuborilmadi! Sabab: {str(e)}"
        
        if "bot was blocked" in str(e).lower() or "chat not found" in str(e).lower():
            error_msg = "❌ Mijoz botni bloklagan yoki chiqib ketgan!"
        
        await update.message.reply_text(error_msg)
        logger.error(f"Failed to send to client {chat_id_match}: {e}")

async def handle_cancellation_reason(update: Update, context: ContextTypes.DEFAULT_TYPE):
    target_chat_id = context.user_data['cancelling_chat_id']
    branch = context.user_data['cancelling_branch']
    admin_name = context.user_data.get('cancelling_username', 'Admin')
    reason = update.message.text
    
    if reason.strip() == "/start":
        context.user_data.clear()
        await update.message.reply_text("✅ Bekor qilish jarayoni bekor qilindi.")
        return
    
    cancelled = excel_manager.cancel_appointment(target_chat_id)
    
    if cancelled:
        try:
            await context.bot.send_message(
                chat_id=target_chat_id,
                text=f"❌ NAVBATINGIZ BEKOR QILINDI\n\n"
                     f"🏢 Filial: {BRANCH_NAMES.get(branch, 'Noma\'lum')}\n"
                     f"📝 Sabab: {reason}\n"
                     f"👤 Admin: @{admin_name}\n\n"
                     f"ℹ️ Yangi navbat olish uchun /start buyrug'ini bosing."
            )
        except Exception as e:
            logger.error(f"Eslatma yuborishda xatolik: {e}")
        
        await update.message.reply_text(
            f"✅ NAVBAT MUVAFFAQIYATLI BEKOR QILINDI\n\n"
            f"👤 Mijoz ChatID: {target_chat_id}\n"
            f"📝 Sabab: {reason}"
        )
    else:
        await update.message.reply_text("❌ Bekor qilishda xatolik yuz berdi!")
    
    keys_to_clear = ['cancelling_chat_id', 'cancelling_branch', 'cancelling_user_id', 'cancelling_username']
    for key in keys_to_clear:
        context.user_data.pop(key, None)

# ==================== NAVBATNI KANALGA YUBORISH ====================
async def send_appointment_to_channel(context, branch, appointment_data, lang):
    try:
        channel_id = CHANNEL_IDS.get(branch)
      
        if not channel_id:
            logger.error(f"{branch} kanali topilmadi!")
            return None
      
        if lang == 'uz':
            text = f"✅ YANGI NAVBAT\n\n"
            text += f"🏢 Filial: {BRANCH_NAMES[branch]}\n"
            text += f"👤 Mijoz: {appointment_data['fio']}\n"
            text += f"📞 Telefon: {appointment_data['phone']}\n"
            text += f"📅 Sana: {appointment_data['date']}\n"
            text += f"⏰ Vaqt: {appointment_data['time']}\n"
            text += f"💅 Xizmat: {appointment_data['service_name']}\n"
            text += f"💰 Narx: {appointment_data['price']:,} so'm\n"
            text += f"📱 ChatID: {appointment_data['chat_id']}"
        else:
            text = f"✅ НОВАЯ ЗАПИСЬ\n\n"
            text += f"🏢 Филиал: {BRANCH_NAMES[branch]}\n"
            text += f"👤 Клиент: {appointment_data['fio']}\n"
            text += f"📞 Телефон: {appointment_data['phone']}\n"
            text += f"📅 Дата: {appointment_data['date']}\n"
            text += f"⏰ Время: {appointment_data['time']}\n"
            text += f"💅 Услуга: {appointment_data['service_name']}\n"
            text += f"💰 Цена: {appointment_data['price']:,} сум\n"
            text += f"📱 ChatID: {appointment_data['chat_id']}"
      
        keyboard = [
            [
                InlineKeyboardButton(
                    "❌ Cancel",
                    callback_data=f"{CANCEL_CALLBACK_PREFIX}{appointment_data['chat_id']}"
                )
            ]
        ]
      
        sent_message = await context.bot.send_message(
            chat_id=channel_id,
            text=text,
            parse_mode="HTML",
            reply_markup=InlineKeyboardMarkup(keyboard)
        )
      
        return sent_message.message_id
      
    except Exception as e:
        logger.error(f"Kanalga yuborishda xatolik: {e}")
        return None

async def send_cancellation_to_channel(context: ContextTypes.DEFAULT_TYPE, appointment_info: dict):
    branch = appointment_info['branch']
    channel_id = CHANNEL_IDS.get(branch)
   
    if not channel_id:
        logger.error(f"{branch} uchun kanal topilmadi!")
        return
    
    text = f"⚠️ NAVBAT BEKOR QILINDI\n\n"
    text += f"🏢 Filial: {BRANCH_NAMES.get(branch, branch)}\n"
    text += f"👤 Mijoz: {appointment_info['fio']}\n"
    text += f"📞 Telefon: {appointment_info['phone']}\n"
    text += f"📅 Sana: {appointment_info['date']}\n"
    text += f"⏰ Vaqt: {appointment_info['time']}\n"
    text += f"💅 Xizmat: {appointment_info['service']}\n"
    
    if appointment_info.get('is_admin'):
        text += f"\n👑 Admin navbati edi"
    
    try:
        await context.bot.send_message(
            chat_id=channel_id,
            text=text
        )
        logger.info(f"Bekor qilish xabari kanalga yuborildi: {branch}")
    except Exception as e:
        logger.error(f"Kanalga bekor xabari yuborishda xatolik: {e}")

# ==================== ESLATMA FUNKSIYALARI ====================
async def schedule_appointment_reminders(context: ContextTypes.DEFAULT_TYPE, appointment_data: dict, chat_id: int, lang: str):
    """Navbatdan 1 kun va 1 soat oldin eslatma berish"""
    try:
        # Sana va vaqtni olish
        date_str = appointment_data['date']
        time_str = appointment_data['time']
        
        # DateTime yaratish
        appointment_datetime = datetime.strptime(f"{date_str} {time_str}", "%Y-%m-%d %H:%M")
        
        # 1 kun oldin eslatma
        reminder_1_day = appointment_datetime - timedelta(days=1)
        current_time = datetime.now()
        
        if reminder_1_day > current_time:
            # 1 kun oldin eslatma
            delay_seconds = (reminder_1_day - current_time).total_seconds()
            context.job_queue.run_once(
                send_reminder,
                delay_seconds,
                data={'chat_id': chat_id, 'type': '1_day', 'appointment': appointment_data, 'lang': lang},
                name=f"reminder_1day_{chat_id}_{date_str}"
            )
        
        # 1 soat oldin eslatma
        reminder_1_hour = appointment_datetime - timedelta(hours=1)
        if reminder_1_hour > current_time:
            delay_seconds = (reminder_1_hour - current_time).total_seconds()
            context.job_queue.run_once(
                send_reminder,
                delay_seconds,
                data={'chat_id': chat_id, 'type': '1_hour', 'appointment': appointment_data, 'lang': lang},
                name=f"reminder_1hour_{chat_id}_{date_str}"
            )
        
        logger.info(f"Eslatmalar rejalashtirildi: chat_id={chat_id}, date={date_str}")
        
    except Exception as e:
        logger.error(f"Eslatmalarni rejalashtirishda xatolik: {e}")

async def send_reminder(context: ContextTypes.DEFAULT_TYPE):
    """Eslatma yuborish"""
    job_data = context.job.data
    chat_id = job_data['chat_id']
    reminder_type = job_data['type']
    appointment = job_data['appointment']
    lang = job_data['lang']
    
    branch_name = BRANCH_NAMES.get(appointment['branch'], appointment['branch'])
    
    if reminder_type == '1_day':
        if lang == 'uz':
            message = f"⏰ ESLATMA\n\n"
            message += f"Yaqinlashingizni eslatamiz!\n\n"
            message += f"🏢 Filial: {branch_name}\n"
            message += f"📅 Sana: {appointment['date']}\n"
            message += f"🕒 Vaqt: {appointment['time']}\n"
            message += f"💅 Xizmat: {appointment['service_name']}\n\n"
            message += f"ℹ️ Iltimos, navbatingizga 15 daqiqa oldin kelishingizni tavsiya qilamiz."
        else:
            message = f"⏰ НАПОМИНАНИЕ\n\n"
            message += f"Напоминаем о вашей записи!\n\n"
            message += f"🏢 Филиал: {branch_name}\n"
            message += f"📅 Дата: {appointment['date']}\n"
            message += f"🕒 Время: {appointment['time']}\n"
            message += f"💅 Услуга: {appointment['service_name']}\n\n"
            message += f"ℹ️ Пожалуйста, приходите за 15 минут до записи."
    
    elif reminder_type == '1_hour':
        if lang == 'uz':
            message = f"⏰ SO'NGGI ESLATMA\n\n"
            message += f"Eslatib o'tamiz, sizning navbatingiz 1 soatdan keyin!\n\n"
            message += f"🏢 Filial: {branch_name}\n"
            message += f"🕒 Vaqt: {appointment['time']}\n\n"
            message += f"ℹ️ Iltimos, vaqtida kelishingizni so'raymiz."
        else:
            message = f"⏰ ПОСЛЕДНЕЕ НАПОМИНАНИЕ\n\n"
            message += f"Напоминаем, ваша запись через 1 час!\n\n"
            message += f"🏢 Филиал: {branch_name}\n"
            message += f"🕒 Время: {appointment['time']}\n\n"
            message += f"ℹ️ Пожалуйста, приходите вовремя."
    
    try:
        await context.bot.send_message(chat_id=chat_id, text=message)
        logger.info(f"Eslatma yuborildi: chat_id={chat_id}, type={reminder_type}")
    except Exception as e:
        logger.error(f"Eslatma yuborishda xatolik: {e}")

async def setup_reminders(context: ContextTypes.DEFAULT_TYPE):
    """Bot ishga tushganda eski eslatmalarni tozalash"""
    logger.info("Eslatmalar tozalandi")

print("✅ Admin.py fayli to'liq yuklandi!")
print(f"✅ Super adminlar: {SUPER_ADMIN_IDS}")
print(f"✅ Filial adminlari: {FILIAL_ADMIN_IDS}")
print(f"✅ Kanallar: {CHANNEL_IDS}")
print("✅ Admin paneli tayyor!")