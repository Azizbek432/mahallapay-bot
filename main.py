import asyncio
import logging
import os
from aiohttp import web
from aiogram import Bot, Dispatcher, F
from aiogram.filters import Command
from aiogram.types import (
    Document,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
)
from apscheduler.schedulers.asyncio import AsyncIOScheduler
from dotenv import load_dotenv

from excel_db import (
    EXCEL_PATH,
    ensure_excel_exists,
    find_and_link_by_phone,
    get_all_debtors,
    get_debt_by_telegram_id,
    get_summary_stats,
)

load_dotenv()
logging.basicConfig(level=logging.INFO)

BOT_TOKEN = os.getenv("BOT_TOKEN")
ADMIN_IDS = {
    int(x.strip())
    for x in os.getenv("ADMIN_IDS", "").split(",")
    if x.strip().isdigit()
}
REMINDER_HOUR = int(os.getenv("REMINDER_HOUR", "10"))
REMINDER_MINUTE = int(os.getenv("REMINDER_MINUTE", "0"))
PORT = int(os.getenv("PORT", "8080"))

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()


def format_sum(amount: int) -> str:
    return f"{amount:,}".replace(",", " ")


def user_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="📱 Kontaktni yuborish", request_contact=True)],
            [KeyboardButton(text="💧 Qarzdorlikni tekshirish")],
        ],
        resize_keyboard=True,
    )


def admin_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text="📊 Umumiy hisobot"), KeyboardButton(text="🔔 Qarzdorlarga eslatma yuborish")],
            [KeyboardButton(text="📥 Excel bazani yuklab olish")],
            [KeyboardButton(text="📱 Kontaktni yuborish", request_contact=True), KeyboardButton(text="💧 Qarzdorlikni tekshirish")],
        ],
        resize_keyboard=True,
    )


def kb_for(user_id: int) -> ReplyKeyboardMarkup:
    return admin_keyboard() if user_id in ADMIN_IDS else user_keyboard()


async def notify_admins(text: str):
    for admin_id in ADMIN_IDS:
        try:
            await bot.send_message(admin_id, text)
        except Exception as e:
            logging.error(f"Admin {admin_id} ga DM yuborishda xato: {e}")


def build_debt_message(full_name: str, debt: int, last_paid: str = "") -> str:
    paid_line = f"\n🗓 Oxirgi to‘lov: {last_paid}" if last_paid else ""
    if debt > 0:
        return (
            f"Assalomu alaykum, <b>{full_name}</b>!\n\n"
            f"💧 Suv nasosi to‘lovi bo‘yicha joriy qarzdorligingiz: "
            f"<b>{format_sum(debt)} so‘m</b>.{paid_line}\n\n"
            f"Iltimos, to‘lovni o‘z vaqtida amalga oshiring."
        )
    return (
        f"Assalomu alaykum, <b>{full_name}</b>!\n\n"
        f"✅ Suv nasosi to‘lovi bo‘yicha qarzdorligingiz yo‘q (<b>0 so‘m</b>).{paid_line}"
    )


@dp.message(Command("start"))
async def cmd_start(message: Message):
    await message.answer(
        "Assalomu alaykum! <b>MahallaPay</b> tizimiga xush kelibsiz.\n\n"
        "Suv nasosi bo‘yicha ma’lumotlaringizni topish uchun pastdagi "
        "<b>«📱 Kontaktni yuborish»</b> tugmasini bosing.",
        parse_mode="HTML",
        reply_markup=kb_for(message.from_user.id),
    )


@dp.message(F.contact)
async def handle_contact(message: Message):
    phone = message.contact.phone_number
    tg_id = message.from_user.id
    tg_user = f"@{message.from_user.username}" if message.from_user.username else message.from_user.full_name

    record = find_and_link_by_phone(phone, tg_id)
    if record:
        msg = build_debt_message(record["full_name"], record["debt"], record["last_paid"])
        await message.answer(msg, parse_mode="HTML", reply_markup=kb_for(tg_id))
        await notify_admins(
            f"✅ <b>Yangi ulanish (MahallaPay)</b>\n"
            f"👤 Xonadon: <b>{record['full_name']}</b>\n"
            f"📞 Raqam: <code>{phone}</code>\n"
            f"💧 Qarzdorlik: <b>{format_sum(record['debt'])} so‘m</b>\n"
            f"🆔 TG: {tg_user} (<code>{tg_id}</code>)"
        )
    else:
        await message.answer(
            "❌ Kechirasiz, telefon raqamingiz bazadan topilmadi.\n"
            "Ma’lumotlar mutasaddi xodimga yuborildi — tekshirib bog‘laniladi.",
            reply_markup=kb_for(tg_id),
        )
        await notify_admins(
            f"⚠️ <b>Bazadan topilmagan raqam!</b>\n"
            f"👤 Telegram: {tg_user} (<code>{tg_id}</code>)\n"
            f"📞 Yuborilgan raqam: <code>{phone}</code>"
        )


@dp.message(F.text == "💧 Qarzdorlikni tekshirish")
async def check_debt(message: Message):
    record = get_debt_by_telegram_id(message.from_user.id)
    if not record:
        await message.answer(
            "Avval <b>«📱 Kontaktni yuborish»</b> tugmasi orqali raqamingizni tasdiqlang.",
            parse_mode="HTML",
            reply_markup=kb_for(message.from_user.id),
        )
        return

    msg = build_debt_message(record["full_name"], record["debt"], record["last_paid"])
    await message.answer(msg, parse_mode="HTML", reply_markup=kb_for(message.from_user.id))


@dp.message(F.text == "📊 Umumiy hisobot")
async def admin_summary(message: Message):
    if message.from_user.id not in ADMIN_IDS:
        return
    stats = get_summary_stats()
    await message.answer(
        f"📊 <b>MahallaPay — Umumiy Hisobot</b>\n\n"
        f"🏠 Jami xonadonlar: <b>{stats['total_households']}</b>\n"
        f"🔗 Botga ulanganlar: <b>{stats['linked_count']}</b>\n"
        f"❗ Qarzdorlar soni: <b>{stats['debtor_count']}</b>\n"
        f"💰 Jami qarzdorlik: <b>{format_sum(stats['total_debt'])} so‘m</b>",
        parse_mode="HTML",
        reply_markup=admin_keyboard(),
    )


@dp.message(F.text == "📥 Excel bazani yuklab olish")
async def admin_download_excel(message: Message):
    if message.from_user.id not in ADMIN_IDS:
        return
    ensure_excel_exists()
    from aiogram.types import FSInputFile
    await message.answer_document(
        document=FSInputFile(EXCEL_PATH),
        caption="📄 Joriy Excel baza (<code>nasos_baza.xlsx</code>)",
        parse_mode="HTML",
        reply_markup=admin_keyboard(),
    )


@dp.message(F.document)
async def handle_excel_upload(message: Message):
    if message.from_user.id not in ADMIN_IDS:
        return
    doc: Document = message.document
    if not (doc.file_name and doc.file_name.lower().endswith(".xlsx")):
        await message.reply("Iltimos, faqat <code>.xlsx</code> formatdagi Excel fayl yuboring.", parse_mode="HTML")
        return

    await bot.download(doc, destination=EXCEL_PATH)
    stats = get_summary_stats()
    await message.answer(
        f"✅ Excel baza muvaffaqiyatli yangilandi!\n"
        f"🏠 Xonadonlar: <b>{stats['total_households']}</b> | "
        f"💰 Jami qarz: <b>{format_sum(stats['total_debt'])} so‘m</b>",
        parse_mode="HTML",
        reply_markup=admin_keyboard(),
    )


async def send_daily_debt_reminders():
    debtors = get_all_debtors()
    sent_count = 0
    for item in debtors:
        if not item["telegram_id"]:
            continue
        try:
            await bot.send_message(
                item["telegram_id"],
                f"🔔 <b>Kunlik eslatma — MahallaPay</b>\n\n"
                f"Assalomu alaykum, <b>{item['full_name']}</b>!\n"
                f"Sizda suv nasosi to‘lovi bo‘yicha <b>{format_sum(item['debt'])} so‘m</b> qarzdorlik mavjud. "
                f"Iltimos, to‘lovni amalga oshiring.",
                parse_mode="HTML",
            )
            sent_count += 1
        except Exception as e:
            logging.error(f"Eslatma yuborishda xato ({item['telegram_id']}): {e}")

    await notify_admins(
        f"📨 <b>Kunlik eslatma yakunlandi</b>\n"
        f"• Qarzdor xonadonlar: <b>{len(debtors)}</b>\n"
        f"• Xabar yuborilganlar: <b>{sent_count}</b>"
    )


@dp.message(F.text == "🔔 Qarzdorlarga eslatma yuborish")
async def manual_reminders(message: Message):
    if message.from_user.id not in ADMIN_IDS:
        return
    await send_daily_debt_reminders()


async def health_handler(request):
    return web.Response(text="MahallaPayBot is alive!")


async def start_web_server():
    app = web.Application()
    app.router.add_get("/", health_handler)
    app.router.add_get("/health", health_handler)
    runner = web.AppRunner(app)
    await runner.setup()
    site = web.TCPSite(runner, "0.0.0.0", PORT)
    await site.start()


async def main():
    ensure_excel_exists()
    await start_web_server()

    scheduler = AsyncIOScheduler(timezone="Asia/Tashkent")
    scheduler.add_job(
        send_daily_debt_reminders,
        trigger="cron",
        hour=REMINDER_HOUR,
        minute=REMINDER_MINUTE,
    )
    scheduler.start()

    logging.info("@MahallaPayBot ishga tushdi!")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())