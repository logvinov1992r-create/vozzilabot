from aiogram import Bot, Dispatcher, executor, types
import json, os
from datetime import datetime, timedelta
from openpyxl import Workbook, load_workbook

import os
TOKEN = os.getenv("BOT_TOKEN")
ADMIN_ID = 958069473

bot = Bot(token=TOKEN)
dp = Dispatcher(bot)

user_data = {}
admin_state = {}

FILE = "data.json"
EXCEL_FILE = "orders.xlsx"

# -------- ЗАГРУЗКА --------
if os.path.exists(FILE):
    with open(FILE, "r", encoding="utf-8") as f:
        data = json.load(f)
        orders = data.get("orders", {})
        busy_times = set(data.get("busy_times", []))
else:
    orders = {}
    busy_times = set()

def save_data():
    with open(FILE, "w", encoding="utf-8") as f:
        json.dump({
            "orders": orders,
            "busy_times": list(busy_times)
        }, f, ensure_ascii=False, indent=2)

# -------- EXCEL --------
def init_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "CRM"
        ws.append([
            "ID","Дата","Время","Часы",
            "Услуга","Откуда","Куда","Цена"
        ])
        wb.save(EXCEL_FILE)

def save_to_excel(uid, data, time, total):
    init_excel()
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active

    ws.append([
        uid,
        data["date"],
        time,
        data["hours"],
        data["service"],
        data["from"],
        data["to"],
        total
    ])

    wb.save(EXCEL_FILE)

# -------- ВРЕМЯ --------
TIME_SLOTS = [f"{h:02d}:00" for h in range(8, 21)]

def generate_slots(date, start, hours):
    h = int(start.split(":")[0])
    return [f"{date}_{h+i:02d}:00" for i in range(hours)]

def is_free(date, time, hours):
    return all(s not in busy_times for s in generate_slots(date, time, hours))

def can_cancel(order):
    try:
        dt = datetime.strptime(f"{order['date']} {order['time']}", "%d.%m.%Y %H:%M")
        return (dt - datetime.now()).total_seconds() > 2400
    except:
        return True

# -------- КАЛЕНДАРЬ --------
def get_dates():
    kb = types.InlineKeyboardMarkup(row_width=3)
    today = datetime.now()

    for i in range(6):
        d = today + timedelta(days=i)
        txt = d.strftime("%d.%m.%Y")
        kb.insert(types.InlineKeyboardButton(txt, callback_data=f"date_{txt}"))
    return kb

# -------- СТАРТ --------
@dp.message_handler(commands=['start'])
async def start(msg: types.Message):
    kb = types.ReplyKeyboardMarkup(resize_keyboard=True)

    if msg.from_user.id == ADMIN_ID:
        kb.add("🚚 Заказать","📦 Мои заказы","⚙️ Админ")
    else:
        kb.add("🚚 Заказать","📦 Мои заказы")

    await msg.answer("🚛 Бот переездов", reply_markup=kb)

# -------- АДМИН --------
@dp.message_handler(lambda m: m.text == "⚙️ Админ")
async def admin_menu(msg: types.Message):
    if msg.from_user.id != ADMIN_ID:
        return

    kb = types.ReplyKeyboardMarkup(resize_keyboard=True)
    kb.add("📊 Excel","📋 Заказы")
    kb.add("❌ Удалить","🧹 Очистить день")
    kb.add("🔒 Блок","🔓 Разблок")
    kb.add("🔙 Назад")

    await msg.answer("Админ панель", reply_markup=kb)

@dp.message_handler(lambda m: m.text == "📊 Excel")
async def excel(msg: types.Message):
    if msg.from_user.id != ADMIN_ID:
        return
    init_excel()
    with open(EXCEL_FILE, "rb") as f:
        await msg.answer_document(f)

@dp.message_handler(lambda m: m.text == "📋 Заказы")
async def all_orders(msg: types.Message):
    if msg.from_user.id != ADMIN_ID:
        return

    if not orders:
        await msg.answer("Нет заказов")
        return

    text = ""
    for uid, o in orders.items():
        text += f"ID:{uid}\n{o['text']}\n\n"

    await msg.answer(text, parse_mode="HTML")

# -------- АДМИН ДЕЙСТВИЯ --------
@dp.message_handler(lambda m: m.text in ["❌ Удалить","🧹 Очистить день","🔒 Блок","🔓 Разблок"])
async def admin_actions(msg: types.Message):
    if msg.from_user.id != ADMIN_ID:
        return

    action = msg.text
    admin_state[msg.from_user.id] = action

    if action == "❌ Удалить":
        await msg.answer("Введи ID заказа")
    elif action == "🧹 Очистить день":
        await msg.answer("Введи дату (например: 20.04 или 20.04.2026)")
    elif action == "🔒 Блок":
        await msg.answer("Формат: 20.04.2026 10")
    elif action == "🔓 Разблок":
        await msg.answer("Формат: 20.04.2026 10")

# -------- ЗАКАЗ --------
@dp.message_handler(lambda m: m.text == "🚚 Заказать")
async def order(msg: types.Message):
    user_data[msg.from_user.id] = {"step":"car"}
    kb = types.InlineKeyboardMarkup()
    kb.add(types.InlineKeyboardButton("🚐 Микроавтобус", callback_data="car"))
    await msg.answer("Выбери транспорт", reply_markup=kb)

@dp.message_handler(lambda m: m.text == "📦 Мои заказы")
async def my(msg: types.Message):
    uid = str(msg.from_user.id)

    if uid not in orders:
        await msg.answer("❌ У тебя нет заказов")
        return

    o = orders[uid]

    kb = types.InlineKeyboardMarkup()
    kb.add(types.InlineKeyboardButton("❌ Отменить заказ", callback_data="cancel"))

    await msg.answer(o["text"], reply_markup=kb, parse_mode="HTML")

# -------- CALLBACK --------
@dp.callback_query_handler()
async def cb(call: types.CallbackQuery):
    uid = call.from_user.id

    if call.data == "car":
        user_data[uid]["car"]="Микроавтобус"
        kb = types.InlineKeyboardMarkup()
        kb.add(
            types.InlineKeyboardButton("💪 С грузчиками", callback_data="yes"),
            types.InlineKeyboardButton("❌ Без грузчиков", callback_data="no")
        )
        await call.message.answer("Грузчики?", reply_markup=kb)

    elif call.data in ["yes","no"]:
        user_data[uid]["service"]="С грузчиками" if call.data=="yes" else "Без грузчиков"
        kb = types.InlineKeyboardMarkup()
        for i in range(1,6):
            kb.insert(types.InlineKeyboardButton(f"{i}ч", callback_data=f"h_{i}"))
        await call.message.answer("Часы", reply_markup=kb)

    elif call.data.startswith("h_"):
        user_data[uid]["hours"]=int(call.data.split("_")[1])
        user_data[uid]["step"]="from"
        await call.message.answer("Откуда?")

    elif call.data.startswith("date_"):
        date = call.data.split("_")[1]
        user_data[uid]["date"]=date

        kb = types.InlineKeyboardMarkup()
        h = user_data[uid]["hours"]

        for t in TIME_SLOTS:
            if is_free(date,t,h):
                kb.insert(types.InlineKeyboardButton(t,callback_data=f"time_{t}"))

        await call.message.answer("Выбери время", reply_markup=kb)

    elif call.data.startswith("time_"):
        time = call.data.split("_")[1]
        data = user_data[uid]

        slots = generate_slots(data["date"], time, data["hours"])
        for s in slots:
            busy_times.add(s)

        price = 60 if data["service"]=="С грузчиками" else 30
        total = price * data["hours"]

        text = (
            f"🚛 <b>ЗАКАЗ ОФОРМЛЕН</b>\n\n"
            f"📅 {data['date']}  🕒 {time}\n"
            f"🚐 {data['service']}\n"
            f"⏱ {data['hours']} ч\n"
            f"━━━━━━━━━━━━━━━\n"
            f"📍 {data['from']} ➜ {data['to']}\n"
            f"━━━━━━━━━━━━━━━\n"
            f"💰 <b>{total} руб</b>"
        )

        orders[str(uid)] = {
            "text": text,
            "slots": slots,
            "date": data["date"],
            "time": time,
            "price": total
        }

        save_data()
        save_to_excel(uid,data,time,total)

        kb = types.InlineKeyboardMarkup()
        kb.add(types.InlineKeyboardButton("❌ Отменить заказ", callback_data="cancel"))

        await call.message.answer(text, reply_markup=kb, parse_mode="HTML")
        await bot.send_message(ADMIN_ID, text, parse_mode="HTML")

        del user_data[uid]

    elif call.data == "cancel":
        uid_str = str(uid)

        if uid_str not in orders:
            await call.message.answer("❌ Заказ не найден")
            return

        order = orders[uid_str]

        if not can_cancel(order):
            await call.message.answer("❌ Нельзя отменить (менее 40 мин)")
            return

        for s in order["slots"]:
            busy_times.discard(s)

        del orders[uid_str]
        save_data()

        await call.message.answer("❌ Заказ отменён")

    await call.answer()

# -------- ТЕКСТ --------
@dp.message_handler()
async def text_handler(msg: types.Message):
    uid = msg.from_user.id

    # -------- АДМИН ЛОГИКА --------
    if uid == ADMIN_ID and uid in admin_state:
        action = admin_state[uid]

        if action == "❌ Удалить":
            target = msg.text.strip()

            if target in orders:
                for s in orders[target]["slots"]:
                    busy_times.discard(s)

                del orders[target]
                save_data()
                await msg.answer("✅ Заказ удалён")
            else:
                await msg.answer("❌ ID не найден")

        elif action == "🧹 Очистить день":
            date_input = msg.text.strip()

            removed = 0

            for s in list(busy_times):
                if s.startswith(date_input):
                    busy_times.discard(s)
                    removed += 1

            for uid_order in list(orders.keys()):
                if orders[uid_order]["date"].startswith(date_input):
                    del orders[uid_order]

            save_data()
            await msg.answer(f"🧹 Очищено слотов: {removed}")

        elif action == "🔒 Блок":
            try:
                date, hour = msg.text.split()
                slot = f"{date}_{int(hour):02d}:00"
                busy_times.add(slot)
                save_data()
                await msg.answer(f"🔒 Заблокировано: {slot}")
            except:
                await msg.answer("❌ Формат: 20.04.2026 10")

        elif action == "🔓 Разблок":
            try:
                date, hour = msg.text.split()
                slot = f"{date}_{int(hour):02d}:00"
                busy_times.discard(slot)
                save_data()
                await msg.answer(f"🔓 Разблокировано: {slot}")
            except:
                await msg.answer("❌ Формат: 20.04.2026 10")

        admin_state.pop(uid)
        return

    # -------- ПОЛЬЗОВАТЕЛЬ --------
    if uid not in user_data:
        return

    step = user_data[uid].get("step")

    if step == "from":
        user_data[uid]["from"]=msg.text
        user_data[uid]["step"]="to"
        await msg.answer("Куда?")

    elif step == "to":
        user_data[uid]["to"]=msg.text
        await msg.answer("Выбери дату", reply_markup=get_dates())

# -------- НАЗАД --------
@dp.message_handler(lambda m: m.text == "🔙 Назад")
async def back(msg: types.Message):
    await start(msg)

# -------- ЗАПУСК --------
if __name__ == "__main__":
    print("🚀 CRM PRO MAX запущена")
    executor.start_polling(dp, skip_updates=True)