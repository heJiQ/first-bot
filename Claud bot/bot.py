import asyncio
import sqlite3
from datetime import datetime, timedelta
from pathlib import Path

from aiogram import Bot, Dispatcher, F, Router
from aiogram.filters import Command, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (
    CallbackQuery,
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
)
from openpyxl import Workbook
from openpyxl.styles import Font

import config as cfg

router = Router()

BASE_DIR = Path(__file__).parent
DB_PATH = BASE_DIR / "bookings.db"
EXPORT_PATH = BASE_DIR / "bookings_export.xlsx"

WORK_START, WORK_END = 10, 19
ALL_SLOTS = [f"{h:02d}:00" for h in range(WORK_START, WORK_END)]


# ============ БАЗА ДАННЫХ (SQLite) ============
def init_db() -> None:
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS bookings (
                id      INTEGER PRIMARY KEY AUTOINCREMENT,
                date    TEXT NOT NULL,
                time    TEXT NOT NULL,
                name    TEXT NOT NULL,
                phone   TEXT NOT NULL,
                haircut TEXT NOT NULL,
                UNIQUE (date, time)
            )
        """)


def get_free_slots(date_str: str) -> list[str]:
    with sqlite3.connect(DB_PATH) as conn:
        rows = conn.execute(
            "SELECT time FROM bookings WHERE date = ?",
            (date_str,),
        ).fetchall()
    booked = {row[0] for row in rows}
    return [slot for slot in ALL_SLOTS if slot not in booked]


def add_booking(date_str: str, time_str: str, name: str, phone: str, haircut: str) -> bool:
    try:
        with sqlite3.connect(DB_PATH) as conn:
            conn.execute(
                """
                INSERT INTO bookings (date, time, name, phone, haircut)
                VALUES (?, ?, ?, ?, ?)
                """,
                (date_str, time_str, name, phone, haircut),
            )
        return True
    except sqlite3.IntegrityError:
        return False


def build_export_xlsx() -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Записи"

    headers = ["ID", "Дата", "Время", "Имя", "Телефон", "Услуга"]
    widths = [8, 14, 10, 22, 20, 22]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + idx)].width = width

    with sqlite3.connect(DB_PATH) as conn:
        rows = conn.execute(
            "SELECT id, date, time, name, phone, haircut FROM bookings ORDER BY date, time"
        ).fetchall()

    for r_idx, row in enumerate(rows, start=2):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=str(val if val is not None else ""))
            cell.data_type = "s"
            cell.number_format = "@"

    wb.save(EXPORT_PATH)
    return EXPORT_PATH


# ============ ШАГИ ЗАПИСИ (FSM) ============
class BookingOrder(StatesGroup):
    waiting_service = State()
    waiting_date = State()
    waiting_time = State()
    waiting_name = State()
    waiting_phone = State()


# ============ КНОПКИ ============
def main_menu() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=cfg.BTN_PRICES, callback_data="prices")],
        [InlineKeyboardButton(text=cfg.BTN_ORDER, callback_data="order")],
        [InlineKeyboardButton(text=cfg.BTN_CONTACTS, callback_data="contacts")],
        [InlineKeyboardButton(text=cfg.BTN_ABOUT, callback_data="about")],
    ])


def services_kb() -> InlineKeyboardMarkup:
    rows = [
        [InlineKeyboardButton(text=f"{title} — {price} {cfg.CURRENCY}", callback_data=f"srv:{title}")]
        for title, price in cfg.SERVICES
    ]
    return InlineKeyboardMarkup(inline_keyboard=rows)


def dates_kb() -> InlineKeyboardMarkup:
    today = datetime.now().date()
    rows = []
    for offset in range(0, 5):
        d = today + timedelta(days=offset)
        d_str = d.strftime("%Y-%m-%d")
        label = "Сегодня" if offset == 0 else ("Завтра" if offset == 1 else d.strftime("%d.%m (%a)"))
        rows.append([InlineKeyboardButton(text=f"{label} — {d_str}", callback_data=f"dt:{d_str}")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def times_kb(slots: list[str]) -> InlineKeyboardMarkup:
    rows = []
    line = []
    for slot in slots:
        line.append(InlineKeyboardButton(text=slot, callback_data=f"tm:{slot}"))
        if len(line) == 3:
            rows.append(line)
            line = []
    if line:
        rows.append(line)
    return InlineKeyboardMarkup(inline_keyboard=rows)


# ============ ОБРАБОТЧИКИ ============
@router.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext):
    await state.clear()
    await message.answer(cfg.GREETING.format(name=cfg.BUSINESS_NAME), reply_markup=main_menu())


@router.message(Command("export"))
async def cmd_export(message: Message):
    if message.from_user.id != cfg.OWNER_ID:
        return
    try:
        path = build_export_xlsx()
    except PermissionError:
        await message.answer("⚠️ Закрой открытый Excel-файл bookings_export.xlsx и попробуй снова.")
        return
    await message.answer_document(FSInputFile(path), caption="Актуальная база записей 📄")


@router.callback_query(F.data == "prices")
async def cb_prices(call: CallbackQuery):
    lines = [f"{name} — {price} {cfg.CURRENCY}" for name, price in cfg.SERVICES]
    await call.message.answer("\n".join(lines), reply_markup=main_menu())
    await call.answer()


@router.callback_query(F.data == "contacts")
async def cb_contacts(call: CallbackQuery):
    await call.message.answer(f"Адрес: {cfg.ADDRESS}\nТел.: {cfg.PHONE}", reply_markup=main_menu())
    await call.answer()


@router.callback_query(F.data == "about")
async def cb_about(call: CallbackQuery):
    await call.message.answer(f"«{cfg.BUSINESS_NAME}» — ждём вас на запись!", reply_markup=main_menu())
    await call.answer()


@router.callback_query(F.data == "order")
async def cb_order_start(call: CallbackQuery, state: FSMContext):
    await state.clear()
    await state.set_state(BookingOrder.waiting_service)
    await call.message.answer("Выберите услугу:", reply_markup=services_kb())
    await call.answer()


@router.callback_query(BookingOrder.waiting_service, F.data.startswith("srv:"))
async def cb_service(call: CallbackQuery, state: FSMContext):
    service = call.data.removeprefix("srv:")
    await state.update_data(haircut=service)
    await state.set_state(BookingOrder.waiting_date)
    await call.message.answer("Выберите дату:", reply_markup=dates_kb())
    await call.answer()


@router.callback_query(BookingOrder.waiting_date, F.data.startswith("dt:"))
async def cb_date(call: CallbackQuery, state: FSMContext):
    date_str = call.data.removeprefix("dt:")
    free = get_free_slots(date_str)
    if not free:
        await call.message.answer("На эту дату свободных слотов нет. Выберите другую дату:", reply_markup=dates_kb())
        await call.answer()
        return

    await state.update_data(date=date_str)
    await state.set_state(BookingOrder.waiting_time)
    await call.message.answer(f"Свободное время на {date_str}:", reply_markup=times_kb(free))
    await call.answer()


@router.callback_query(BookingOrder.waiting_time, F.data.startswith("tm:"))
async def cb_time(call: CallbackQuery, state: FSMContext):
    time_str = call.data.removeprefix("tm:")
    data = await state.get_data()
    free = get_free_slots(data["date"])
    if time_str not in free:
        await call.message.answer("Этот слот только что заняли. Выберите другое время:", reply_markup=times_kb(free))
        await call.answer()
        return

    await state.update_data(time=time_str)
    await state.set_state(BookingOrder.waiting_name)
    await call.message.answer(cfg.ASK_NAME)
    await call.answer()


@router.message(BookingOrder.waiting_name)
async def msg_name(message: Message, state: FSMContext):
    name = (message.text or "").strip()
    if not name:
        await message.answer("Напишите имя текстом:")
        return
    await state.update_data(name=name)
    await state.set_state(BookingOrder.waiting_phone)
    await message.answer(cfg.ASK_PHONE)


@router.message(BookingOrder.waiting_phone)
async def msg_phone(message: Message, state: FSMContext, bot: Bot):
    phone = (message.text or "").strip()
    data = await state.get_data()
    await state.clear()

    saved = add_booking(
        date_str=data["date"],
        time_str=data["time"],
        name=data["name"],
        phone=phone,
        haircut=data["haircut"],
    )

    if not saved:
        await message.answer(
            "К сожалению, это время уже заняли. Нажмите «Записаться» и выберите другой слот.",
            reply_markup=main_menu(),
        )
        return

    await message.answer(
        f"{cfg.THANKS}\n\n"
        f"Услуга: {data['haircut']}\n"
        f"Дата: {data['date']} в {data['time']}",
        reply_markup=main_menu(),
    )

    username = f"@{message.from_user.username}" if message.from_user.username else "нет"
    await bot.send_message(
        cfg.OWNER_ID,
        "💈 Новая запись в базе!\n"
        f"Услуга: {data['haircut']}\n"
        f"Дата и время: {data['date']} {data['time']}\n"
        f"Имя: {data['name']}\n"
        f"Телефон: {phone}\n"
        f"Telegram: {username}",
    )


# ============ ЗАПУСК ============
async def main():
    init_db()
    bot = Bot(cfg.TOKEN)
    dp = Dispatcher(storage=MemoryStorage())
    dp.include_router(router)
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
