# bot.py
import os
import re
import sqlite3
from datetime import datetime, timezone, timedelta
from zoneinfo import ZoneInfo
from io import BytesIO

import telebot
from telebot.types import InputFile
from openpyxl import Workbook

# --- Настройки ---
TOKEN = os.getenv("BOT_TOKEN")
if not TOKEN:
    raise RuntimeError("Set BOT_TOKEN env var")

bot = telebot.TeleBot(TOKEN)

DB_PATH = os.getenv("DB_PATH", "bot_data.db")
MOSCOW = ZoneInfo("Europe/Moscow")

# --- Простые in-memory состояния для /start (у каждого чата) ---
pending = {}  # chat_id -> {"step": "rate"|"percent", "temp_rate": float}

# --- БД ---
def init_db():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    c = conn.cursor()
    c.execute("""
    CREATE TABLE IF NOT EXISTS settings (
        chat_id INTEGER PRIMARY KEY,
        rate REAL,
        percent REAL,
        active INTEGER DEFAULT 1
    )
    """)
    c.execute("""
    CREATE TABLE IF NOT EXISTS checks (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        chat_id INTEGER,
        kind TEXT, -- 'add' or 'corr'
        amount_rub REAL,
        amount_usd REAL,
        note TEXT,
        ts_utc TEXT
    )
    """)
    c.execute("""
    CREATE TABLE IF NOT EXISTS payouts (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        chat_id INTEGER,
        amount_usd REAL,
        ts_utc TEXT
    )
    """)
    conn.commit()
    return conn

conn = init_db()

# --- Вспомогательные функции ---
def now_msk():
    return datetime.now(tz=MOSCOW)

def utc_now_iso():
    return datetime.now(timezone.utc).isoformat()

def date_msk_from_iso(iso_ts):
    dt = datetime.fromisoformat(iso_ts)
    return dt.astimezone(MOSCOW).date()

def get_settings(chat_id):
    cur = conn.cursor()
    cur.execute("SELECT rate, percent, active FROM settings WHERE chat_id = ?", (chat_id,))
    r = cur.fetchone()
    if r:
        return {"rate": r[0], "percent": r[1], "active": bool(r[2])}
    return None

def set_settings(chat_id, rate, percent):
    cur = conn.cursor()
    cur.execute("INSERT INTO settings(chat_id, rate, percent, active) VALUES(?,?,?,1) ON CONFLICT(chat_id) DO UPDATE SET rate=excluded.rate, percent=excluded.percent, active=1", (chat_id, rate, percent))
    conn.commit()

def set_active(chat_id, active):
    cur = conn.cursor()
    cur.execute("INSERT INTO settings(chat_id, rate, percent, active) VALUES(?,?,?,?) ON CONFLICT(chat_id) DO UPDATE SET active=excluded.active", (chat_id, 0.0, 0.0, 1 if active else 0))
    conn.commit()

def add_check(chat_id, kind, amount_rub, note=None):
    settings = get_settings(chat_id)
    rate = settings["rate"] if settings else 1.0
    amount_usd = amount_rub / rate if rate else 0.0
    cur = conn.cursor()
    cur.execute("INSERT INTO checks(chat_id, kind, amount_rub, amount_usd, note, ts_utc) VALUES(?,?,?,?,?,?)",
                (chat_id, kind, amount_rub, amount_usd, note or "", utc_now_iso()))
    conn.commit()

def add_payout(chat_id, amount_usd):
    cur = conn.cursor()
    cur.execute("INSERT INTO payouts(chat_id, amount_usd, ts_utc) VALUES(?,?,?)", (chat_id, amount_usd, utc_now_iso()))
    conn.commit()

def get_today_checks(chat_id):
    today = now_msk().date()
    cur = conn.cursor()
    cur.execute("SELECT id, kind, amount_rub, amount_usd, note, ts_utc FROM checks WHERE chat_id = ? ORDER BY id DESC", (chat_id,))
    rows = cur.fetchall()
    # filter by MSK date
    out = []
    for r in rows:
        if date_msk_from_iso(r[5]) == today:
            out.append({
                "id": r[0],
                "kind": r[1],
                "amount_rub": r[2],
                "amount_usd": r[3],
                "note": r[4],
                "ts_utc": r[5]
            })
    return out

def get_today_payouts(chat_id):
    today = now_msk().date()
    cur = conn.cursor()
    cur.execute("SELECT id, amount_usd, ts_utc FROM payouts WHERE chat_id = ? ORDER BY id DESC", (chat_id,))
    rows = cur.fetchall()
    out = []
    for r in rows:
        if date_msk_from_iso(r[2]) == today:
            out.append({"id": r[0], "amount_usd": r[1], "ts_utc": r[2]})
    return out

def build_report_text(chat_id):
    settings = get_settings(chat_id)
    if not settings:
        return "Настройки курса и процента не заданы. Используйте /start чтобы установить."

    checks = get_today_checks(chat_id)
    payouts = get_today_payouts(chat_id)

    count_checks = len(checks)
    last5 = checks[:5]  # already ordered desc
    total_rub = sum(c["amount_rub"] for c in checks)
    total_usd = sum(c["amount_usd"] for c in checks)
    percent = settings["percent"]
    rate = settings["rate"]

    gross_usd = total_usd
    net_usd = gross_usd * (1 - percent / 100)
    paid_usd = sum(p["amount_usd"] for p in payouts)
    remaining_usd = net_usd - paid_usd

    # Format last5 nicely with local time
    lst_lines = []
    for c in last5:
        dt = datetime.fromisoformat(c["ts_utc"]).astimezone(MOSCOW)
        timestr = dt.strftime("%Y-%m-%d %H:%M:%S")
        sign = "+" if c["kind"] == "add" else "-"  # corr displayed as -
        lst_lines.append(f"{sign}{c['amount_rub']:.2f} RUB ({c['amount_usd']:.2f} $) — {timestr}")

    text = (
        f"Отчёт (день): {now_msk().strftime('%Y-%m-%d %H:%M:%S (MSK)')}\n\n"
        f"1) Количество чеков (сегодня): {count_checks}\n\n"
        f"2) Последние 5 чеков:\n" + ("\n".join(lst_lines) if lst_lines else "Нет чеков\n") + "\n\n"
        f"3) Оборот:\n   RUB: {total_rub:.2f} ₽\n   USD: {total_usd:.2f} $\n\n"
        f"4) Курс: {rate:.4f}\n   Комиссия: {percent:.2f}%\n\n"
        f"5) Сумма к выплате (после вычета комиссии): {net_usd:.2f} $\n\n"
        f"6) Выплачено (сегодня): {paid_usd:.2f} $\n"
        f"   Остаток к выплате: {remaining_usd:.2f} $\n\n"
        f"7) Время отчёта (МСК): {now_msk().strftime('%Y-%m-%d %H:%M:%S')}"
    )
    return text

# --- Хэндлеры ---
@bot.message_handler(commands=["start"])
def handle_start(message):
    chat_id = message.chat.id
    pending[chat_id] = {"step": "rate"}
    bot.send_message(chat_id, "Привет! Укажи текущий курс RUB→USD (числом, например 95.5).")

@bot.message_handler(commands=["report"])
def handle_report(message):
    chat_id = message.chat.id
    text = build_report_text(chat_id)
    bot.send_message(chat_id, text)

@bot.message_handler(commands=["full"])
def handle_full(message):
    chat_id = message.chat.id
    checks = get_today_checks(chat_id)
    if not checks:
        bot.send_message(chat_id, "Нет чеков за сегодня.")
        return
    lines = []
    for c in reversed(checks):  # chronological
        dt = datetime.fromisoformat(c["ts_utc"]).astimezone(MOSCOW)
        timestr = dt.strftime("%Y-%m-%d %H:%M:%S")
        lines.append(f"#{c['id']} {c['kind']} {c['amount_rub']:.2f} RUB ({c['amount_usd']:.2f} $) — {timestr}")
    bot.send_message(chat_id, "Все чеки за сегодня:\n" + "\n".join(lines))

@bot.message_handler(commands=["stop"])
def handle_stop(message):
    chat_id = message.chat.id
    # Generate Excel and send; then deactivate chat (не удаляем данные)
    fileobj = make_excel_for_chat(chat_id)
    if not fileobj:
        bot.send_message(chat_id, "Нет данных для экспорта.")
        return
    fileobj.seek(0)
    bot.send_document(chat_id, InputFile(fileobj, filename=f"report_{chat_id}_{now_msk().date()}.xlsx"))
    # деактивируем учёт в этом чате
    set_active(chat_id, False)
    bot.send_message(chat_id, "Учёт в этом чате остановлен (active=false). Для возобновления используйте /start и установите курс и процент снова.")

# --- Парсинг числовых сообщений и логика /start диалога ---
@bot.message_handler(func=lambda m: True, content_types=['text'])
def handle_text(message):
    chat_id = message.chat.id
    text = message.text.strip()

    # 1) Если ждём курс/процент
    if chat_id in pending:
        state = pending[chat_id]
        if state["step"] == "rate":
            try:
                rate = float(text.replace(",", "."))
                state["temp_rate"] = rate
                state["step"] = "percent"
                bot.send_message(chat_id, f"Курс сохранён: {rate:.4f}. Теперь укажи процент комиссии (например 2.5).")
                return
            except:
                bot.send_message(chat_id, "Неверный формат курса. Введите число, например: 95.5")
                return
        elif state["step"] == "percent":
            try:
                percent = float(text.replace(",", "."))
                rate = state.get("temp_rate", 1.0)
                set_settings(chat_id, rate, percent)
                pending.pop(chat_id, None)
                bot.send_message(chat_id, f"Настройки сохранены.\nКурс: {rate:.4f}\nКомиссия: {percent:.2f}%\n\nБот активен в этом чате.")
                # после установки сразу отправляем текущий отчёт
                bot.send_message(chat_id, build_report_text(chat_id))
                return
            except:
                bot.send_message(chat_id, "Неверный формат процента. Введите число, например: 2.5")
                return

    # 2) Если чат деактивирован
    st = get_settings(chat_id)
    if st and not st["active"]:
        bot.send_message(chat_id, "Учёт в этом чате сейчас остановлен. Используйте /start чтобы возобновить и задать курс/процент.")
        return

    # 3) +amount (добавление)
    m = re.match(r'^\+ ?([0-9]+(?:[.,][0-9]+)?)$', text)
    if m:
        try:
            val = float(m.group(1).replace(",", "."))
            add_check(chat_id, "add", val)
            bot.send_message(chat_id, "Чек добавлен.")
            bot.send_message(chat_id, build_report_text(chat_id))
            return
        except Exception as e:
            bot.send_message(chat_id, "Ошибка при добавлении чека.")
            return

    # 4) -amount (корректировка, отдельный чек с минусом)
    m = re.match(r'^\- ?([0-9]+(?:[.,][0-9]+)?)$', text)
    if m:
        try:
            val = float(m.group(1).replace(",", "."))
            add_check(chat_id, "corr", -val)
            bot.send_message(chat_id, "Корректировка применена (отображается как отдельный чек со знаком минус).")
            bot.send_message(chat_id, build_report_text(chat_id))
            return
        except Exception as e:
            bot.send_message(chat_id, "Ошибка при применении корректировки.")
            return

    # 5) выплата amount (в долларах)
    m = re.match(r'^(выплата|Выплата|ВЫПЛАТА)\s+([0-9]+(?:[.,][0-9]+)?)$', text)
    if m:
        try:
            val = float(m.group(2).replace(",", "."))
            add_payout(chat_id, val)
            bot.send_message(chat_id, f"Выплата {val:.2f} $ учтена.")
            bot.send_message(chat_id, build_report_text(chat_id))
            return
        except Exception as e:
            bot.send_message(chat_id, "Ошибка при учёте выплаты.")
            return

    # Если сообщение не распознано
    bot.send_message(chat_id, "Не распознано. Используйте:\n+1000 (добавить чек)\n-1000 (корректировка)\nвыплата 50 (выплата $)\n/report /full /stop")

# --- Excel генерация ---
def make_excel_for_chat(chat_id):
    checks = get_today_checks(chat_id)
    payouts = get_today_payouts(chat_id)
    if not checks and not payouts:
        return None

    settings = get_settings(chat_id) or {"rate": 0.0, "percent": 0.0}

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Checks"
    ws1.append(["id", "kind", "amount_rub", "amount_usd", "note", "time_msk"])
    for c in reversed(checks):  # chronological
        dt = datetime.fromisoformat(c["ts_utc"]).astimezone(MOSCOW).strftime("%Y-%m-%d %H:%M:%S")
        ws1.append([c["id"], c["kind"], c["amount_rub"], c["amount_usd"], c["note"], dt])

    ws2 = wb.create_sheet("Payouts")
    ws2.append(["id", "amount_usd", "time_msk"])
    for p in reversed(payouts):
        dt = datetime.fromisoformat(p["ts_utc"]).astimezone(MOSCOW).strftime("%Y-%m-%d %H:%M:%S")
        ws2.append([p["id"], p["amount_usd"], dt])

    ws3 = wb.create_sheet("Summary")
    total_rub = sum(c["amount_rub"] for c in checks)
    total_usd = sum(c["amount_usd"] for c in checks)
    gross_usd = total_usd
    net_usd = gross_usd * (1 - settings["percent"] / 100)
    paid_usd = sum(p["amount_usd"] for p in payouts)
    rem_usd = net_usd - paid_usd
    ws3.append(["Report date MSK", now_msk().strftime("%Y-%m-%d %H:%M:%S")])
    ws3.append([])
    ws3.append(["Total RUB", total_rub])
    ws3.append(["Total USD (gross)", total_usd])
    ws3.append(["Rate RUB->USD", settings["rate"]])
    ws3.append(["Percent", settings["percent"]])
    ws3.append(["Net USD (after percent)", net_usd])
    ws3.append(["Paid USD", paid_usd])
    ws3.append(["Remaining USD", rem_usd])

    bio = BytesIO()
    wb.save(bio)
    bio.name = f"report_{chat_id}_{now_msk().date()}.xlsx"
    return bio

# --- Запуск polling ---
if __name__ == "__main__":
    print("Bot started")
    bot.infinity_polling(timeout=60, long_polling_timeout = 60)
