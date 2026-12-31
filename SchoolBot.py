import telebot
import sqlite3
import os
import openpyxl
from openpyxl.utils import get_column_letter
from telebot.types import InlineKeyboardMarkup, InlineKeyboardButton
from telebot.apihelper import ApiTelegramException
from datetime import datetime, timedelta
import html

token = os.environ.get("TELEGRAM_BOT_TOKEN", "").strip()
if not token:
    raise SystemExit("Set TELEGRAM_BOT_TOKEN before starting the bot.")

admin_ids = os.environ.get("TELEGRAM_ADMIN_IDS", "")
try:
    ADMINS = list(dict.fromkeys(int(item.strip()) for item in admin_ids.split(",") if item.strip()))
except ValueError:
    raise SystemExit("TELEGRAM_ADMIN_IDS must contain comma-separated numeric Telegram user IDs.")
if not ADMINS or any(admin_id <= 0 for admin_id in ADMINS):
    raise SystemExit("Set TELEGRAM_ADMIN_IDS to one or more positive Telegram user IDs.")

bot = telebot.TeleBot(token)
active_sessions = {}
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.environ.get("SCHOOL_BOT_DATA_DIR") or BASE_DIR
DB_PATH = os.path.join(DATA_DIR, "bot_logs.db")
EXPORT_DIR = os.path.join(DATA_DIR, "exports")
os.makedirs(EXPORT_DIR, exist_ok=True)


def init_db():
    try:
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute('''CREATE TABLE IF NOT EXISTS user_logs (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            user_id INTEGER,
                            username TEXT,
                            first_name TEXT,
                            timestamp TEXT)''')
        cursor.execute('''CREATE TABLE IF NOT EXISTS song_logs (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            user_id INTEGER,
                            username TEXT,
                            first_name TEXT,
                            song_text TEXT,
                            file_name TEXT,
                            timestamp TEXT)''')
        cursor.execute('''CREATE TABLE IF NOT EXISTS message_logs (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            user_id INTEGER,
                            username TEXT,
                            first_name TEXT,
                            message TEXT,
                            is_admin BOOLEAN,
                            timestamp TEXT)''')
        cursor.execute('''CREATE TABLE IF NOT EXISTS all_users (
                            user_id INTEGER PRIMARY KEY)''')
        cursor.execute('''CREATE TABLE IF NOT EXISTS blocked_users (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            user_id INTEGER,
                            username TEXT,
                            first_name TEXT,
                            block_reason TEXT,
                            block_duration TEXT,
                            blocked_until TEXT,
                            timestamp TEXT)''')
        cursor.execute('''CREATE TABLE IF NOT EXISTS settings (
                            setting_name TEXT PRIMARY KEY,
                            setting_value TEXT)''')
        cursor.execute("INSERT OR IGNORE INTO settings (setting_name, setting_value) VALUES (?, ?)", ('song_collection_open', '1'))
        conn.commit()
        conn.close()
    except sqlite3.Error as error:
        raise SystemExit(f"Could not initialize the database: {error}") from error

def is_song_collection_open():
    try:
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT setting_value FROM settings WHERE setting_name = ?", ('song_collection_open',))
        result = cursor.fetchone()
        conn.close()
        return result[0] == '1' if result else True
    except Exception:
        return True

def check_blocked(user_id):
    try:
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT blocked_until FROM blocked_users WHERE user_id = ?", (user_id,))
        result = cursor.fetchone()
        if result:
            blocked_until = datetime.strptime(result[0], "%Y-%m-%d %H:%M:%S")
            if datetime.now() >= blocked_until:
                cursor.execute("DELETE FROM blocked_users WHERE user_id = ?", (user_id,))
                conn.commit()
                try:
                    bot.send_message(user_id, "✅ Вы были разблокированы!")
                except ApiTelegramException:
                    pass
                conn.close()
                return False
            conn.close()
            return True
        conn.close()
        return False
    except Exception:
        return False

def format_table(headers, rows):
    try:
        if not rows:
            return "Нет данных."
        col_widths = [max(len(str(cell)) if cell else 0 for cell in col) for col in zip(headers, *rows)]
        header_line = " | ".join(f"{header:<{width}}" for header, width in zip(headers, col_widths))
        separator = "-+-".join("-" * width for width in col_widths)
        table = [header_line, separator]
        for row in rows:
            row_line = " | ".join(f"{str(cell) if cell else 'N/A':<{width}}" for cell, width in zip(row, col_widths))
            table.append(row_line)
        return "\n".join(table)
    except Exception:
        return "Нет данных."

def export_to_excel(user_id, query, headers, title, params=()):
    try:
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute(query, params)
        rows = cursor.fetchall()
        conn.close()
        if not rows:
            bot.send_message(user_id, "📭 Нет данных.")
            return None
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = title
        for col, header in enumerate(headers, 1):
            ws[f"{get_column_letter(col)}1"] = header
        for row, data in enumerate(rows, 2):
            for col, value in enumerate(data, 1):
                cell = ws.cell(row=row, column=col, value=value if value is not None else "N/A")
                if isinstance(value, str):
                    cell.data_type = "s"
        file_path = os.path.join(EXPORT_DIR, f"{title.lower().replace(' ', '_')}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        wb.save(file_path)
        return file_path
    except Exception:
        return None

@bot.message_handler(commands=['start'], chat_types=['private'])
def start(message):
    try:
        user_id = message.chat.id
        if check_blocked(user_id):
            conn = sqlite3.connect(DB_PATH)
            cursor = conn.cursor()
            cursor.execute("SELECT blocked_until FROM blocked_users WHERE user_id = ?", (user_id,))
            blocked_until = cursor.fetchone()[0]
            conn.close()
            bot.send_message(user_id, f"🚫 Вы заблокированы до {blocked_until}.")
            return
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("INSERT OR IGNORE INTO all_users (user_id) VALUES (?)", (user_id,))
        cursor.execute("INSERT INTO user_logs (user_id, username, first_name, timestamp) VALUES (?, ?, ?, ?)",
                       (user_id, message.from_user.username or "N/A", message.from_user.first_name or "N/A",
                        datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        conn.commit()
        conn.close()
        markup = InlineKeyboardMarkup()
        if is_song_collection_open():
            markup.add(InlineKeyboardButton("🎵 Отправить песню", callback_data="suggest_song"))
        markup.add(InlineKeyboardButton("📞 Связаться с администратором", callback_data="contact_admin"))
        text = "🎉 Привет! Это бот для сбора предложений песен на школьную дискотеку! Выбери, что хочешь сделать:"
        if not is_song_collection_open():
            text += "\n\n⚠️ Сбор заявок на песни временно закрыт."
        bot.send_message(user_id, text, reply_markup=markup)
    except Exception:
        pass

@bot.message_handler(commands=['admin'], chat_types=['private'])
def admin_menu(message):
    try:
        user_id = message.chat.id
        if user_id not in ADMINS:
            bot.send_message(user_id, "🚫 Доступ запрещен.")
            return
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("📋 Логи пользователей", callback_data="user_logs"),
                   InlineKeyboardButton("📥 Выгрузить логи пользователей (Excel)", callback_data="export_user_logs"))
        markup.add(InlineKeyboardButton("🎵 Логи песен", callback_data="song_logs"),
                   InlineKeyboardButton("📥 Выгрузить логи песен (Excel)", callback_data="export_song_logs"))
        markup.add(InlineKeyboardButton("💬 Логи общения по ID", callback_data="message_logs"),
                   InlineKeyboardButton("📥 Выгрузить логи общения по ID (Excel)", callback_data="export_message_logs"))
        markup.add(InlineKeyboardButton("📛 Список заблокированных", callback_data="blocked_users"),
                   InlineKeyboardButton("📥 Выгрузить логи заблокированных (Excel)", callback_data="export_blocked_users"))
        markup.add(InlineKeyboardButton("🔓 Разблокировать пользователя", callback_data="unblock_user"))
        markup.add(InlineKeyboardButton(
            "⛔ Закрыть сбор заявок" if is_song_collection_open() else "✅ Открыть сбор заявок",
            callback_data="toggle_song_collection"))
        markup.add(InlineKeyboardButton("📢 Рассылка всем", callback_data="broadcast"))
        bot.send_message(user_id, "🔐 Админ-меню:", reply_markup=markup)
    except Exception:
        pass

@bot.callback_query_handler(func=lambda call: True)
def callback_handler(call):
    if not call.message or call.message.chat.type != "private":
        return
    try:
        user_id = call.from_user.id
        if call.data == "suggest_song":
            if check_blocked(user_id):
                conn = sqlite3.connect(DB_PATH)
                cursor = conn.cursor()
                cursor.execute("SELECT blocked_until FROM blocked_users WHERE user_id = ?", (user_id,))
                blocked_until = cursor.fetchone()[0]
                conn.close()
                bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                                      text=f"🚫 Вы заблокированы до {blocked_until}.")
                return
            if not is_song_collection_open():
                markup = InlineKeyboardMarkup()
                markup.add(InlineKeyboardButton("📞 Связаться с администратором", callback_data="contact_admin"))
                bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                                      text="⛔ Сбор заявок на песни закрыт.", reply_markup=markup)
                return
            show_rules(call)
        elif call.data == "contact_admin":
            if check_blocked(user_id):
                conn = sqlite3.connect(DB_PATH)
                cursor = conn.cursor()
                cursor.execute("SELECT blocked_until FROM blocked_users WHERE user_id = ?", (user_id,))
                blocked_until = cursor.fetchone()[0]
                conn.close()
                bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                                      text=f"🚫 Вы заблокированы до {blocked_until}.")
                return
            start_feedback(call)
        elif call.data == "rules_accepted":
            start_song_suggestion(call)
        elif call.data == "cancel_feedback":
            cancel_feedback(call)
        elif call.data == "back_to_main":
            back_to_main(call)
        elif call.data == "end_support":
            end_support(call)
        elif call.data == "user_logs" and user_id in ADMINS:
            show_user_logs(call)
        elif call.data == "export_user_logs" and user_id in ADMINS:
            export_and_send_logs(call, "SELECT user_id, username, first_name, timestamp FROM user_logs",
                                ["User ID", "Username", "First Name", "Timestamp"], "User Logs")
        elif call.data == "song_logs" and user_id in ADMINS:
            show_song_logs(call)
        elif call.data == "export_song_logs" and user_id in ADMINS:
            export_and_send_logs(call, "SELECT user_id, username, first_name, song_text, file_name, timestamp FROM song_logs",
                                ["User ID", "Username", "First Name", "Song Text", "File Name", "Timestamp"], "Song Logs")
        elif call.data == "message_logs" and user_id in ADMINS:
            request_user_id_for_logs(call)
        elif call.data == "export_message_logs" and user_id in ADMINS:
            request_user_id_for_message_logs_export(call)
        elif call.data == "blocked_users" and user_id in ADMINS:
            show_blocked_users(call)
        elif call.data == "export_blocked_users" and user_id in ADMINS:
            export_and_send_logs(call, "SELECT user_id, username, first_name, block_reason, block_duration, blocked_until, timestamp FROM blocked_users",
                                ["User ID", "Username", "First Name", "Reason", "Duration", "Blocked Until", "Timestamp"], "Blocked Users")
        elif call.data == "unblock_user" and user_id in ADMINS:
            request_user_id_for_unblock(call)
        elif call.data == "toggle_song_collection" and user_id in ADMINS:
            toggle_song_collection(call)
        elif call.data == "broadcast" and user_id in ADMINS:
            start_broadcast(call)
        elif call.data == "admin_menu" and user_id in ADMINS:
            back_to_admin_menu(call)
        elif user_id in ADMINS and call.data.startswith("block_user_"):
            user_id_to_block = int(call.data.split("_")[2])
            show_block_duration_options(call, user_id_to_block)
        elif user_id in ADMINS and call.data.startswith("block_duration_"):
            parts = call.data.split("_")
            user_id_to_block = int(parts[2])
            duration = parts[3]
            block_user(call, user_id_to_block, duration)
        elif call.data == "finish_song":
            finish_song_suggestion(call)
    except Exception:
        pass

def show_rules(call):
    try:
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("✅ Я ознакомлен с правилами", callback_data="rules_accepted"),
                   InlineKeyboardButton("❌ Назад", callback_data="back_to_main"))
        bot.edit_message_text(chat_id=call.message.chat.id, message_id=call.message.message_id,
                              text="📜 *Правила предложения песен:*\n\n1. Песни не должны содержать нецензурную лексику.\n2. Укажите название песни и исполнителя, ссылку или отправьте аудиофайл (до 50 МБ).\n3. Предлагайте песни, подходящие для школьной дискотеки.\n\nПожалуйста, ознакомьтесь с правилами и подтвердите.\n\n\nЕсли вы не определились с песней которую можно предложить, то можно посмотреть подборки этих сервисов:\n1)https://music.yandex.ru\n2)https://t.me/mus_vir_bot",
                              parse_mode="Markdown", reply_markup=markup)
    except Exception:
        pass

def start_song_suggestion(call):
    try:
        user_id = call.message.chat.id
        active_sessions[user_id] = {
            "type": "suggest_song",
            "messages": []
        }

        markup = InlineKeyboardMarkup()
        markup.add(
            InlineKeyboardButton("✅ Завершить отправку", callback_data="finish_song"),
            InlineKeyboardButton("❌ Отменить", callback_data="back_to_main")
        )

        bot.edit_message_text(
            chat_id=user_id,
            message_id=call.message.message_id,
            text="🎵 Отправляйте песни (можно несколько файлов).\n"
                 "Когда закончите — нажмите «Завершить отправку».",
            reply_markup=markup
        )

    except Exception:
        pass

def finish_song_suggestion(call):
    try:
        user_id = call.message.chat.id

        if user_id not in active_sessions:
            return

        session = active_sessions[user_id]

        if session["type"] != "suggest_song":
            return

        messages = session["messages"]

        if not messages:
            bot.answer_callback_query(call.id, "⚠ Вы ничего не отправили.")
            return

        # Пересылаем ВСЁ админу
        for msg in messages:
            for admin_id in ADMINS:
                try:
                    bot.forward_message(admin_id, user_id, msg.message_id)
                except:
                    pass

        bot.edit_message_text(
            chat_id=user_id,
            message_id=call.message.message_id,
            text="✅ Все песни отправлены администратору!"
        )

        active_sessions.pop(user_id, None)

    except Exception as e:
        print("Ошибка finish_song_suggestion:", e)

def process_song_suggestion(message, username, first_name):
    try:
        user_id = message.chat.id
        if user_id not in active_sessions or active_sessions[user_id] != "suggest_song":
            return
        song_text = message.text
        file_name = None
        file_id = None
        is_audio = False
        if message.audio:
            if message.audio.file_size > 50 * 1024 * 1024:
                markup = InlineKeyboardMarkup()
                markup.add(InlineKeyboardButton("❌ Отменить", callback_data="back_to_main"))
                msg = bot.send_message(user_id, "⚠️ Файл слишком большой (максимум 50 МБ).", reply_markup=markup)
                bot.register_next_step_handler(msg, process_song_suggestion, username, first_name)
                return
            file_name = message.audio.file_name or "audio_file"
            file_id = message.audio.file_id
            is_audio = True
            song_text = message.caption or "Аудиофайл без названия"
        elif not song_text:
            markup = InlineKeyboardMarkup()
            markup.add(InlineKeyboardButton("❌ Отменить", callback_data="back_to_main"))
            msg = bot.send_message(user_id, "⚠️ Пожалуйста, введите название песни, исполнителя, ссылку или отправьте аудиофайл.", reply_markup=markup)
            bot.register_next_step_handler(msg, process_song_suggestion, username, first_name)
            return
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("INSERT INTO song_logs (user_id, username, first_name, song_text, file_name, timestamp) VALUES (?, ?, ?, ?, ?, ?)",
                      (user_id, username or "N/A", first_name or "N/A", song_text, file_name, datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        conn.commit()
        conn.close()
        escaped_song_text = html.escape(song_text) if song_text else "N/A"
        success = False
        for admin_id in ADMINS:
            try:
                markup = InlineKeyboardMarkup()
                markup.add(InlineKeyboardButton("📛 Заблокировать пользователя", callback_data=f"block_user_{user_id}"))
                if is_audio:
                    bot.send_audio(admin_id, file_id, caption=f"🎵 <b>Новое предложение песни от пользователя {user_id}:</b>\n{escaped_song_text}\n<i>Файл: {file_name}</i>",
                                  parse_mode="HTML", reply_markup=markup)
                else:
                    bot.send_message(admin_id, f"🎵 <b>Новое предложение песни от пользователя {user_id}:</b>\n{escaped_song_text}",
                                    parse_mode="HTML", reply_markup=markup)
                success = True
            except ApiTelegramException:
                try:
                    markup = InlineKeyboardMarkup()
                    markup.add(InlineKeyboardButton("📛 Заблокировать пользователя", callback_data=f"block_user_{user_id}"))
                    bot.send_message(admin_id, f"🎵 Новое предложение песни от пользователя {user_id}:\n{song_text}\n(Аудиофайл не удалось отправить: {file_name})" if is_audio else f"🎵 Новое предложение песни от пользователя {user_id}:\n{song_text}",
                                    reply_markup=markup)
                    success = True
                except ApiTelegramException:
                    pass
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("🔙 Вернуться в меню", callback_data="back_to_main"))
        bot.send_message(user_id, "✅ Ваше предложение песни отправлено! Спасибо!" if success else "❌ Не удалось отправить предложение.", reply_markup=markup)
        active_sessions.pop(user_id, None)
    except Exception:
        active_sessions.pop(message.chat.id, None)
        pass

def start_feedback(call):
    try:
        user_id = call.message.chat.id
        active_sessions[user_id] = "feedback"
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("❌ Отменить", callback_data="cancel_feedback"),
                   InlineKeyboardButton("🔙 Вернуться в меню", callback_data="back_to_main"))
        msg = bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                                    text="📝 Напишите ваше сообщение для администратора:", reply_markup=markup)
        bot.register_next_step_handler(msg, process_feedback, call.from_user.username, call.from_user.first_name)
    except Exception:
        pass

def process_feedback(message, username, first_name):
    try:
        user_id = message.chat.id
        if user_id not in active_sessions or active_sessions[user_id] != "feedback":
            return
        feedback_text = message.text
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("INSERT INTO message_logs (user_id, username, first_name, message, is_admin, timestamp) VALUES (?, ?, ?, ?, ?, ?)",
                      (user_id, username or "N/A", first_name or "N/A", feedback_text, False, datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        conn.commit()
        conn.close()
        success = False
        for admin_id in ADMINS:
            try:
                markup = InlineKeyboardMarkup()
                markup.add(InlineKeyboardButton("📛 Заблокировать пользователя", callback_data=f"block_user_{user_id}"))
                bot.send_message(admin_id, f"❓ <b>Новое сообщение от пользователя {user_id}:</b>\n{html.escape(feedback_text)}",
                                parse_mode="HTML", reply_markup=markup)
                success = True
            except ApiTelegramException:
                try:
                    markup = InlineKeyboardMarkup()
                    markup.add(InlineKeyboardButton("📛 Заблокировать пользователя", callback_data=f"block_user_{user_id}"))
                    bot.send_message(admin_id, f"❓ Новое сообщение от пользователя {user_id}:\n{feedback_text}", reply_markup=markup)
                    success = True
                except ApiTelegramException:
                    pass
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("🔙 Вернуться в меню", callback_data="back_to_main"))
        bot.send_message(user_id, "✅ Ваше сообщение отправлено администратору!" if success else "❌ Не удалось отправить сообщение.", reply_markup=markup)
        active_sessions.pop(user_id, None)
    except Exception:
        active_sessions.pop(message.chat.id, None)
        pass

def show_block_duration_options(call, user_id_to_block):
    try:
        markup = InlineKeyboardMarkup()
        markup.row(InlineKeyboardButton("1 час", callback_data=f"block_duration_{user_id_to_block}_1h"),
                   InlineKeyboardButton("3 часа", callback_data=f"block_duration_{user_id_to_block}_3h"))
        markup.row(InlineKeyboardButton("1 день", callback_data=f"block_duration_{user_id_to_block}_1d"),
                   InlineKeyboardButton("1 неделя", callback_data=f"block_duration_{user_id_to_block}_1w"))
        markup.add(InlineKeyboardButton("1 месяц", callback_data=f"block_duration_{user_id_to_block}_1m"),
                   InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
        bot.edit_message_text(chat_id=call.message.chat.id, message_id=call.message.message_id,
                              text=f"⏰ Выберите срок блокировки для пользователя {user_id_to_block}:", reply_markup=markup)
    except Exception:
        pass

def block_user(call, user_id_to_block, duration):
    try:
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT username, first_name FROM user_logs WHERE user_id = ? LIMIT 1", (user_id_to_block,))
        user_info = cursor.fetchone()
        username = user_info[0] if user_info else "N/A"
        first_name = user_info[1] if user_info else "N/A"
        current_time = datetime.now()
        duration_map = {"1h": (timedelta(hours=1), "1 час"), "3h": (timedelta(hours=3), "3 часа"),
                        "1d": (timedelta(days=1), "1 день"), "1w": (timedelta(weeks=1), "1 неделя"),
                        "1m": (timedelta(days=30), "1 месяц")}
        blocked_until = current_time + duration_map[duration][0]
        duration_text = duration_map[duration][1]
        cursor.execute("INSERT INTO blocked_users (user_id, username, first_name, block_reason, block_duration, blocked_until, timestamp) VALUES (?, ?, ?, ?, ?, ?, ?)",
                      (user_id_to_block, username, first_name, "Нарушение правил", duration_text, blocked_until.strftime("%Y-%m-%d %H:%M:%S"), current_time.strftime("%Y-%m-%d %H:%M:%S")))
        conn.commit()
        conn.close()
        try:
            bot.send_message(user_id_to_block, f"🚫 Вы были заблокированы до {blocked_until.strftime('%Y-%m-%d %H:%M:%S')}.")
        except ApiTelegramException:
            pass
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
        bot.edit_message_text(chat_id=call.message.chat.id, message_id=call.message.message_id,
                              text=f"✅ Пользователь {user_id_to_block} заблокирован до {blocked_until.strftime('%Y-%m-%d %H:%M:%S')}.", reply_markup=markup)
    except Exception:
        pass

def show_blocked_users(call):
    try:
        user_id = call.message.chat.id
        if user_id not in ADMINS:
            return
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT user_id, username, first_name, block_reason, block_duration, blocked_until, timestamp FROM blocked_users")
        rows = cursor.fetchall()
        current_time = datetime.now()
        for row in rows:
            blocked_user_id = row[0]
            blocked_until = datetime.strptime(row[5], "%Y-%m-%d %H:%M:%S")
            if current_time >= blocked_until:
                cursor.execute("DELETE FROM blocked_users WHERE user_id = ?", (blocked_user_id,))
                conn.commit()
                try:
                    bot.send_message(blocked_user_id, "✅ Вы были разблокированы!")
                except ApiTelegramException:
                    pass
        cursor.execute("SELECT user_id, username, first_name, block_reason, block_duration, blocked_until, timestamp FROM blocked_users")
        rows = cursor.fetchall()
        conn.close()
        headers = ["User ID", "Username", "First Name", "Reason", "Duration", "Blocked Until", "Timestamp"]
        table = format_table(headers, rows)
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
        bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                              text=f"📛 *Список заблокированных пользователей:*\n```\n{table}\n```", parse_mode="Markdown", reply_markup=markup)
    except Exception:
        pass

def export_and_send_logs(call, query, headers, title, params=()):
    try:
        user_id = call.message.chat.id
        if user_id not in ADMINS:
            return
        file_path = export_to_excel(user_id, query, headers, title, params)
        if file_path:
            try:
                with open(file_path, 'rb') as file:
                    bot.send_document(user_id, file, caption=f"📥 {title} (Excel)")
                markup = InlineKeyboardMarkup()
                markup.add(InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
                bot.send_message(user_id, f"✅ Файл с {title.lower()} отправлен.", reply_markup=markup)
            except (FileNotFoundError, ApiTelegramException):
                pass
    except Exception:
        pass

def toggle_song_collection(call):
    try:
        user_id = call.message.chat.id
        if user_id not in ADMINS:
            return
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT setting_value FROM settings WHERE setting_name = ?", ('song_collection_open',))
        new_state = '0' if cursor.fetchone()[0] == '1' else '1'
        cursor.execute("UPDATE settings SET setting_value = ? WHERE setting_name = ?", (new_state, 'song_collection_open'))
        conn.commit()
        cursor.execute("SELECT user_id FROM all_users")
        users = [row[0] for row in cursor.fetchall()]
        conn.close()
        message_text = "⛔ Сбор заявок на песни закрыт." if new_state == '0' else "✅ Сбор заявок на песни открыт!"
        success_count = 0
        for target_user_id in users:
            if check_blocked(target_user_id):
                continue
            try:
                bot.send_message(target_user_id, message_text)
                success_count += 1
            except ApiTelegramException:
                pass
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
        bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                              text=f"✅ Сбор заявок {'закрыт' if new_state == '0' else 'открыт'}. Уведомлено {success_count} из {len(users)} пользователей.", reply_markup=markup)
    except Exception:
        pass

def request_user_id_for_unblock(call):
    try:
        user_id = call.message.chat.id
        if user_id not in ADMINS:
            return
        active_sessions[user_id] = "unblock_user"
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("❌ Отменить", callback_data="admin_menu"))
        msg = bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                                    text="🆔 Введите ID пользователя для разблокировки:", reply_markup=markup)
        bot.register_next_step_handler(msg, process_unblock_user)
    except Exception:
        pass

def process_unblock_user(message):
    try:
        user_id = message.chat.id
        if user_id not in active_sessions or active_sessions[user_id] != "unblock_user":
            return
        try:
            target_user_id = int(message.text)
        except ValueError:
            markup = InlineKeyboardMarkup()
            markup.add(InlineKeyboardButton("❌ Отменить", callback_data="admin_menu"))
            msg = bot.send_message(user_id, "⚠️ Пожалуйста, введите корректный ID (число).", reply_markup=markup)
            bot.register_next_step_handler(msg, process_unblock_user)
            return
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT user_id FROM blocked_users WHERE user_id = ?", (target_user_id,))
        if not cursor.fetchone():
            markup = InlineKeyboardMarkup()
            markup.add(InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
            bot.send_message(user_id, f"❌ Пользователь {target_user_id} не найден в списке заблокированных.", reply_markup=markup)
            conn.close()
            active_sessions.pop(user_id, None)
            return
        cursor.execute("DELETE FROM blocked_users WHERE user_id = ?", (target_user_id,))
        conn.commit()
        conn.close()
        try:
            bot.send_message(target_user_id, "✅ Вы были разблокированы!")
        except ApiTelegramException:
            pass
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
        bot.send_message(user_id, f"✅ Пользователь {target_user_id} успешно разблокирован.", reply_markup=markup)
        active_sessions.pop(user_id, None)
    except Exception:
        active_sessions.pop(message.chat.id, None)
        pass

def cancel_feedback(call):
    try:
        user_id = call.message.chat.id
        active_sessions.pop(user_id, None)
        markup = InlineKeyboardMarkup()
        if is_song_collection_open():
            markup.add(InlineKeyboardButton("🎵 Отправить песню", callback_data="suggest_song"))
        markup.add(InlineKeyboardButton("📞 Связаться с администратором", callback_data="contact_admin"))
        text = "❌ Вы отменили отправку сообщения.\n\nВыберите, что хотите сделать:"
        if not is_song_collection_open():
            text += "\n\n⚠️ Сбор заявок на песни временно закрыт."
        bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id, text=text, reply_markup=markup)
    except Exception:
        pass

def back_to_main(call):
    try:
        user_id = call.message.chat.id
        active_sessions.pop(user_id, None)
        markup = InlineKeyboardMarkup()
        if is_song_collection_open():
            markup.add(InlineKeyboardButton("🎵 Отправить песню", callback_data="suggest_song"))
        markup.add(InlineKeyboardButton("📞 Связаться с администратором", callback_data="contact_admin"))
        text = "🎉 Привет! Это бот для сбора предложений песен на школьную дискотеку! Выбери, что хотите сделать:"
        if not is_song_collection_open():
            text += "\n\n⚠️ Сбор заявок на песни временно закрыт."
        bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id, text=text, reply_markup=markup)
    except Exception:
        pass

def show_user_logs(call):
    try:
        user_id = call.message.chat.id
        if user_id not in ADMINS:
            return
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT user_id, username, first_name, timestamp FROM user_logs")
        rows = cursor.fetchall()
        conn.close()
        headers = ["User ID", "Username", "First Name", "Timestamp"]
        table = format_table(headers, rows)
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
        bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                              text=f"📋 *Логи пользователей:*\n```\n{table}\n```", parse_mode="Markdown", reply_markup=markup)
    except Exception:
        pass

def show_song_logs(call):
    try:
        user_id = call.message.chat.id
        if user_id not in ADMINS:
            return
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT user_id, username, first_name, song_text, file_name, timestamp FROM song_logs")
        rows = cursor.fetchall()
        conn.close()
        headers = ["User ID", "Username", "First Name", "Song Text", "File Name", "Timestamp"]
        table = format_table(headers, rows)
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
        bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                              text=f"🎵 *Логи предложенных песен:*\n```\n{table}\n```", parse_mode="Markdown", reply_markup=markup)
    except Exception:
        pass

def request_user_id_for_logs(call):
    try:
        user_id = call.message.chat.id
        if user_id not in ADMINS:
            return
        active_sessions[user_id] = "message_logs"
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("❌ Отменить", callback_data="admin_menu"))
        msg = bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                                    text="🆔 Введите ID пользователя для просмотра логов общения:", reply_markup=markup)
        bot.register_next_step_handler(msg, process_message_logs)
    except Exception:
        pass

def request_user_id_for_message_logs_export(call):
    try:
        user_id = call.message.chat.id
        if user_id not in ADMINS:
            return
        active_sessions[user_id] = "export_message_logs"
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("❌ Отменить", callback_data="admin_menu"))
        msg = bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                                    text="🆔 Введите ID пользователя для выгрузки логов общения в Excel:", reply_markup=markup)
        bot.register_next_step_handler(msg, process_message_logs_export)
    except Exception:
        pass

def process_message_logs(message):
    try:
        user_id = message.chat.id
        if user_id not in active_sessions or active_sessions[user_id] != "message_logs":
            return
        try:
            target_user_id = int(message.text)
        except ValueError:
            markup = InlineKeyboardMarkup()
            markup.add(InlineKeyboardButton("❌ Отменить", callback_data="admin_menu"))
            msg = bot.send_message(user_id, "⚠️ Пожалуйста, введите корректный ID (число).", reply_markup=markup)
            bot.register_next_step_handler(msg, process_message_logs)
            return
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT user_id, username, first_name, message, is_admin, timestamp FROM message_logs WHERE user_id = ?", (target_user_id,))
        filtered_logs = cursor.fetchall()
        conn.close()
        if not filtered_logs:
            markup = InlineKeyboardMarkup()
            markup.add(InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
            bot.send_message(user_id, f"📭 Нет сообщений для пользователя {target_user_id}.", reply_markup=markup)
            active_sessions.pop(user_id, None)
            return
        log_text = f"💬 *Логи общения для пользователя {target_user_id}:*\n\n"
        for log in filtered_logs:
            sender = "Админ" if log[4] else "Пользователь"
            log_text += f"[{log[5]}] {sender} ({log[1]}, {log[2]}):\n{log[3]}\n\n"
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
        bot.send_message(user_id, log_text, parse_mode="Markdown", reply_markup=markup)
        active_sessions.pop(user_id, None)
    except Exception:
        active_sessions.pop(message.chat.id, None)
        pass

def process_message_logs_export(message):
    try:
        user_id = message.chat.id
        if user_id not in active_sessions or active_sessions[user_id] != "export_message_logs":
            return
        try:
            target_user_id = int(message.text)
        except ValueError:
            markup = InlineKeyboardMarkup()
            markup.add(InlineKeyboardButton("❌ Отменить", callback_data="admin_menu"))
            msg = bot.send_message(user_id, "⚠️ Пожалуйста, введите корректный ID (число).", reply_markup=markup)
            bot.register_next_step_handler(msg, process_message_logs_export)
            return
        file_path = export_to_excel(user_id, "SELECT user_id, username, first_name, message, is_admin, timestamp FROM message_logs WHERE user_id = ?",
                                   ["User ID", "Username", "First Name", "Message", "Is Admin", "Timestamp"],
                                   f"Message Logs {target_user_id}", (target_user_id,))
        if file_path:
            try:
                with open(file_path, 'rb') as file:
                    bot.send_document(user_id, file, caption=f"📥 Логи общения для пользователя {target_user_id} (Excel)")
                markup = InlineKeyboardMarkup()
                markup.add(InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
                bot.send_message(user_id, f"✅ Файл с логами общения для пользователя {target_user_id} отправлен.", reply_markup=markup)
            except (FileNotFoundError, ApiTelegramException):
                pass
        active_sessions.pop(user_id, None)
    except Exception:
        active_sessions.pop(message.chat.id, None)
        pass

def start_broadcast(call):
    try:
        user_id = call.message.chat.id
        if user_id not in ADMINS:
            return
        active_sessions[user_id] = "broadcast"
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("❌ Отменить", callback_data="admin_menu"))
        msg = bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                                    text="📢 Введите текст для рассылки всем пользователям:", reply_markup=markup)
        bot.register_next_step_handler(msg, process_broadcast)
    except Exception:
        pass

def process_broadcast(message):
    try:
        user_id = message.chat.id
        if user_id not in active_sessions or active_sessions[user_id] != "broadcast":
            return
        broadcast_text = message.text
        if not broadcast_text:
            markup = InlineKeyboardMarkup()
            markup.add(InlineKeyboardButton("❌ Отменить", callback_data="admin_menu"))
            msg = bot.send_message(user_id, "⚠️ Пожалуйста, введите текст для рассылки.", reply_markup=markup)
            bot.register_next_step_handler(msg, process_broadcast)
            return
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("SELECT user_id FROM all_users")
        users = [row[0] for row in cursor.fetchall()]
        conn.close()
        success_count = 0
        for target_user_id in users:
            if check_blocked(target_user_id):
                continue
            try:
                bot.send_message(target_user_id, f"📢 <b>Объявление:</b>\n{html.escape(broadcast_text)}", parse_mode="HTML")
                success_count += 1
            except ApiTelegramException:
                pass
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("🔙 Назад в админ-меню", callback_data="admin_menu"))
        bot.send_message(user_id, f"✅ Рассылка завершена. Отправлено {success_count} из {len(users)} пользователям.", reply_markup=markup)
        active_sessions.pop(user_id, None)
    except Exception:
        active_sessions.pop(message.chat.id, None)
        pass

def back_to_admin_menu(call):
    try:
        user_id = call.message.chat.id
        if user_id not in ADMINS:
            return
        active_sessions.pop(user_id, None)
        markup = InlineKeyboardMarkup()
        markup.add(InlineKeyboardButton("📋 Логи пользователей", callback_data="user_logs"),
                   InlineKeyboardButton("📥 Выгрузить логи пользователей (Excel)", callback_data="export_user_logs"))
        markup.add(InlineKeyboardButton("🎵 Логи песен", callback_data="song_logs"),
                   InlineKeyboardButton("📥 Выгрузить логи песен (Excel)", callback_data="export_song_logs"))
        markup.add(InlineKeyboardButton("💬 Логи общения по ID", callback_data="message_logs"),
                   InlineKeyboardButton("📥 Выгрузить логи общения по ID (Excel)", callback_data="export_message_logs"))
        markup.add(InlineKeyboardButton("📛 Список заблокированных", callback_data="blocked_users"),
                   InlineKeyboardButton("📥 Выгрузить логи заблокированных (Excel)", callback_data="export_blocked_users"))
        markup.add(InlineKeyboardButton("🔓 Разблокировать пользователя", callback_data="unblock_user"))
        markup.add(InlineKeyboardButton(
            "⛔ Закрыть сбор заявок" if is_song_collection_open() else "✅ Открыть сбор заявок",
            callback_data="toggle_song_collection"))
        markup.add(InlineKeyboardButton("📢 Рассылка всем", callback_data="broadcast"))
        bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id,
                              text="🔐 Админ-меню:", reply_markup=markup)
    except Exception:
        pass

@bot.message_handler(func=lambda message: message.reply_to_message)
def handle_admin_reply(message):
    try:
        if message.from_user.id not in ADMINS:
            return

        reply = message.reply_to_message

        # Безопасно получаем текст
        original_msg = reply.text or reply.caption

        if not original_msg:
            return

        # Пытаемся достать user_id
        try:
            user_id = int(original_msg.split("от пользователя ")[1].split(":")[0])
        except:
            return

        admin_response = message.text or message.caption
        if not admin_response:
            return

        # Логирование
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()
        cursor.execute("""
            INSERT INTO message_logs
            (user_id, username, first_name, message, is_admin, timestamp)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (
            user_id,
            message.from_user.username or "N/A",
            message.from_user.first_name or "N/A",
            admin_response,
            True,
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ))
        conn.commit()
        conn.close()

        # -------- ТВОЙ БЛОК ОСТАЁТСЯ --------
        markup = InlineKeyboardMarkup()
        if original_msg.startswith("❓"):
            markup.add(
                InlineKeyboardButton("🔄 Продолжить", callback_data="contact_admin"),
                InlineKeyboardButton("❌ Завершить", callback_data="end_support")
            )
        else:
            markup.add(
                InlineKeyboardButton("🔙 Вернуться в меню", callback_data="back_to_main")
            )
        # -------------------------------------

        bot.send_message(
            user_id,
            f"✉️ <b>Ответ администратора:</b>\n{html.escape(admin_response)}",
            parse_mode="HTML",
            reply_markup=markup
        )

    except Exception as e:
        print("Ошибка в handle_admin_reply:", e)

def end_support(call):
    try:
        user_id = call.message.chat.id
        markup = InlineKeyboardMarkup()
        if is_song_collection_open():
            markup.add(InlineKeyboardButton("🎵 Отправить песню", callback_data="suggest_song"))
        markup.add(InlineKeyboardButton("📞 Связаться с администратором", callback_data="contact_admin"))
        text = "📨 Мы были рады помочь. Если появятся вопросы, обращайтесь снова!\n\nВыберите, что хотите сделать:"
        if not is_song_collection_open():
            text += "\n\n⚠️ Сбор заявок на песни временно закрыт."
        bot.edit_message_text(chat_id=user_id, message_id=call.message.message_id, text=text, reply_markup=markup)
    except Exception:
        pass

@bot.message_handler(content_types=[
    'text', 'photo', 'audio', 'video',
    'document', 'voice', 'sticker'
], chat_types=['private'])
def universal_handler(message):
    try:
        user_id = message.chat.id

        # 1️⃣ Не обрабатываем админов
        if message.from_user.id in ADMINS:
            return

        # 2️⃣ Проверка блокировки
        if check_blocked(user_id):
            return

        # ---------------- ЕСЛИ suggest_song ----------------
        if user_id in active_sessions:

            session = active_sessions[user_id]

            # Если это режим отправки песен
            if isinstance(session, dict) and session.get("type") == "suggest_song":
                session["messages"].append(message)
                print(f"Добавлено сообщение. Всего: {len(session['messages'])}")
                return

            # Если другая сессия — не мешаем
            return

        # ---------------- ОБЫЧНЫЕ СООБЩЕНИЯ ----------------

        # Логирование
        conn = sqlite3.connect(DB_PATH)
        cursor = conn.cursor()

        content = message.text or message.caption or f"[{message.content_type}]"

        cursor.execute("""
            INSERT INTO message_logs
            (user_id, username, first_name, message, is_admin, timestamp)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (
            user_id,
            message.from_user.username or "N/A",
            message.from_user.first_name or "N/A",
            content,
            False,
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ))

        conn.commit()
        conn.close()

        # Пересылка админу
        for admin_id in ADMINS:
            try:
                bot.forward_message(admin_id, user_id, message.message_id)
            except Exception as e:
                print("Ошибка пересылки:", e)

    except Exception as e:
        print("Ошибка universal_handler:", e)

if __name__ == "__main__":
    init_db()
    bot.infinity_polling()
