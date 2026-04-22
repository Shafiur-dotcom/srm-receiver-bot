import telebot
from telebot import types
import sqlite3
import openpyxl
import io
from flask import Flask
from threading import Thread

# --- Flask Server for Render (Keep Alive) ---
app = Flask('')

@app.route('/')
def home():
    return "SRM BOT IS ALIVE!"

def run():
    app.run(host='0.0.0.0', port=8080)

def keep_alive():
    t = Thread(target=run)
    t.daemon = True
    t.start()

# --- Bot Settings ---
API_TOKEN = '8776209954:AAFf_lx3KQ0H0wQFeW6sNDWwQQ9O0UZw9lY'
ADMIN_ID = 6975210933 
SUPPORT_USER = "Shafiur275" # ইউজারনেম @ ছাড়া

bot = telebot.TeleBot(API_TOKEN)

# --- Database Setup (Version Updated to Fix Column Error) ---
conn = sqlite3.connect('srm_final_deployment.db', check_same_thread=False)
cursor = conn.cursor()
cursor.execute('CREATE TABLE IF NOT EXISTS users (user_id INTEGER UNIQUE, total_ids INTEGER DEFAULT 0)')
conn.commit()

# Categories Status
cat_status = {"ig": "🔴", "2fa": "🔴", "fb": "🔴", "00fd": "🔴", "30fd": "🔴"}

# --- Start Command ---
@bot.message_handler(commands=['start'])
def start(message):
    cursor.execute('INSERT OR IGNORE INTO users (user_id, total_ids) VALUES (?, 0)', (message.chat.id,))
    conn.commit()
    markup = types.ReplyKeyboardMarkup(row_width=2, resize_keyboard=True)
    # বাটনগুলোর নাম হুবহু ইমোজিসহ দেওয়া হয়েছে
    markup.add("📞 Support ID", "📤 Submit File", "⚙️ Payment Setting")
    bot.send_message(message.chat.id, "Welcome to SRM! Category select korun:", reply_markup=markup)

# --- Admin Commands (ON/OFF) ---
@bot.message_handler(commands=['on', 'off'])
def toggle_category(message):
    if message.chat.id == ADMIN_ID:
        try:
            cmd = message.text.split()
            status = "🟢" if cmd[0] == "/on" else "🔴"
            cat = cmd[1].lower()
            if cat in cat_status:
                cat_status[cat] = status
                bot.reply_to(message, f"Success: {cat} ekhon {status}")
        except:
            bot.reply_to(message, "Usage: `/on 00fd` (ig, 2fa, fb, 00fd, 30fd)")

# --- Support ID Handler ---
@bot.message_handler(func=lambda message: message.text == "📞 Support ID")
def support(message):
    bot.send_message(message.chat.id, f"👤 Support Admin: https://t.me/{SUPPORT_USER}")

# --- Payment Setting Handler ---
@bot.message_handler(func=lambda message: message.text == "⚙️ Payment Setting")
def pay_set(message):
    markup = types.InlineKeyboardMarkup(row_width=2)
    markup.add(
        types.InlineKeyboardButton("Bkash", callback_data='p_bk'), 
        types.InlineKeyboardButton("Nagad", callback_data='p_ng')
    )
    bot.send_message(message.chat.id, "পেমেন্ট মেথড সিলেক্ট করুন:", reply_markup=markup)

# --- Submit File Handler ---
@bot.message_handler(func=lambda message: message.text == "📤 Submit File")
def show_categories(message):
    markup = types.InlineKeyboardMarkup(row_width=1)
    markup.add(
        types.InlineKeyboardButton(f"{cat_status['ig']} IG COOKIES", callback_data='s_ig'),
        types.InlineKeyboardButton(f"{cat_status['2fa']} ANY IG 2FA", callback_data='s_2fa'),
        types.InlineKeyboardButton(f"{cat_status['fb']} NUMBER FB 0FD 2FA", callback_data='s_fb'),
        types.InlineKeyboardButton(f"{cat_status['00fd']} 00FD FB HOTMAIL 2FA", callback_data='s_00fd'),
        types.InlineKeyboardButton(f"{cat_status['30fd']} 30FD FB HOTMAIL 2FA", callback_data='s_30fd')
    )
    bot.send_message(message.chat.id, "ক্যাটাগরি সিলেক্ট করুন:", reply_markup=markup)

# --- Callback Handlers ---
@bot.callback_query_handler(func=lambda call: True)
def handle_query(call):
    # Category Selection
    if call.data.startswith('s_'):
        key = call.data.split('_')[1]
        if cat_status[key] == "🔴":
            bot.answer_callback_query(call.id, "এই আইডি এখন নেওয়া হচ্ছে না!", show_alert=True)
        else:
            msg = bot.send_message(call.message.chat.id, f"📁 আপনার {key.upper()} Excel (.xlsx) ফাইল পাঠান:")
            bot.register_next_step_handler(msg, receive_excel)
    
    # Payment Selection
    elif call.data.startswith('p_'):
        method = "Bkash" if call.data == 'p_bk' else "Nagad"
        msg = bot.send_message(call.message.chat.id, f"📝 আপনার {method} নাম্বার দিন:")
        bot.register_next_step_handler(msg, save_pay_info, method)

# --- Receive Excel Function ---
def receive_excel(message):
    try:
        if message.document and message.document.file_name.endswith('.xlsx'):
            file_info = bot.get_file(message.document.file_id)
            downloaded_file = bot.download_file(file_info.file_path)
            wb = openpyxl.load_workbook(filename=io.BytesIO(downloaded_file), data_only=True)
            sheet = wb.active
            
            real_row_count = 0
            for row in sheet.iter_rows(min_row=1, max_row=sheet.max_row):
                if any(cell.value is not None for cell in row):
                    real_row_count += 1
            
            cursor.execute('UPDATE users SET total_ids = total_ids + ? WHERE user_id = ?', (real_row_count, message.chat.id))
            conn.commit()
            
            username = f"@{message.from_user.username}" if message.from_user.username else "No Username"
            bot.send_message(ADMIN_ID, f"📩 **নতুন সাবমিশন!**\nইউজার: {message.from_user.first_name}\nইউজারনেম: {username}\nআইডি সংখ্যা: {real_row_count} pice", parse_mode="Markdown")
            bot.forward_message(ADMIN_ID, message.chat.id, message.message_id)
            bot.send_message(message.chat.id, f"✅ ফাইল জমা হয়েছে! আইডি: {real_row_count}")
        else:
            bot.send_message(message.chat.id, "❌ ভুল ফাইল! .xlsx এক্সেল ফাইল পাঠান।")
    except:
        bot.send_message(message.chat.id, "❌ ফাইলটি প্রসেস করতে সমস্যা হয়েছে।")

# --- Save Payment Info ---
def save_pay_info(message, method):
    username = f"@{message.from_user.username}" if message.from_user.username else "No Username"
    bot.send_message(ADMIN_ID, f"💰 **পেমেন্ট তথ্য!**\nইউজারনেম: {username}\nমেথড: {method}\nনাম্বার: `{message.text}`", parse_mode="Markdown")
    bot.send_message(message.chat.id, f"✅ আপনার {method} নাম্বারটি সেভ হয়েছে।")

# --- Broadcast Command ---
@bot.message_handler(commands=['broadcast'])
def admin_broadcast(message):
    if message.chat.id == ADMIN_ID:
        msg_body = message.text.replace('/broadcast ', '')
        cursor.execute('SELECT user_id FROM users')
        for u in cursor.fetchall():
            try: bot.send_message(u[0], f"📢 **অ্যাডমিন মেসেজ❤️:**\n\n{msg_body}", parse_mode="Markdown")
            except: pass
        bot.reply_to(message, "Broadcast Done!")

# --- Main Run ---
if __name__ == '__main__':
    keep_alive()
    print("✅ SRM Bot is Running...")
    bot.polling(none_stop=True)
