import asyncio
import logging
import os
from aiogram import Bot, Dispatcher, F
from aiogram.filters import Command
from aiogram.types import (
    Document,
    FSInputFile,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
)
from aiogram.webhook.aiohttp_server import SimpleRequestHandler, setup_application
from aiohttp import web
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

BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
WEBHOOK_URL = os.getenv("WEBHOOK_URL", "").strip()
WEBHOOK_PATH = "/webhook"
WEBHOOK_SECRET = os.getenv("WEBHOOK_SECRET", "").strip() or None
ADMIN_IDS = {
    int(x.strip())
    for x in os.getenv("ADMIN_IDS", "").split(",")
    if x.strip().isdigit()
}
REMINDER_HOUR = int(os.getenv("REMINDER_HOUR", "10"))
REMINDER_MINUTE = int(os.getenv("REMINDER_MINUTE", "0"))
PORT = int(os.getenv("PORT", "8080"))

if not BOT_TOKEN:
    raise RuntimeError("BOT_TOKEN topilmadi! Render Environment yoki .env faylni tekshiring.")

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
scheduler = AsyncIOScheduler(timezone="Asia/Tashkent")


def is_admin(user_id: int | None) -> bool:
    return bool(user_id and user_id in ADMIN_IDS)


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


def kb_for(user_id: int | None) -> ReplyKeyboardMarkup:
    return admin_keyboard() if is_admin(user_id) else user_keyboard()


async def notify_admins(text: str):
    for admin_id in ADMIN_IDS:
        try:
            await bot.send_message(admin_id, text, parse_mode="HTML")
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
    user_id = message.from_user.id if message.from_user else None
    await message.answer(
        "Assalomu alaykum! <b>MahallaPay</b> tizimiga xush kelibsiz.\n\n"
        "Suv nasosi bo‘yicha ma’lumotlaringizni topish uchun pastdagi "
        "<b>«📱 Kontaktni yuborish»</b> tugmasini bosing.",
        parse_mode="HTML",
        reply_markup=kb_for(user_id),
    )


@dp.message(F.contact)
async def handle_contact(message: Message):
    if not message.from_user or not message.contact:
        return

    if message.contact.user_id and message.contact.user_id != message.from_user.id:
        await message.answer(
            "Iltimos, o‘zingizning telefon raqamingizni <b>«📱 Kontaktni yuborish»</b> tugmasi orqali yuboring.",
            parse_mode="HTML",
            reply_markup=kb_for(message.from_user.id),
        )
        return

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
    if not message.from_user:
        return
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
    if not message.from_user or not is_admin(message.from_user.id):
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
    if not message.from_user or not is_admin(message.from_user.id):
        return
    ensure_excel_exists()
    await message.answer_document(
        document=FSInputFile(EXCEL_PATH),
        caption="📄 Joriy Excel baza (<code>nasos_baza.xlsx</code>)",
        parse_mode="HTML",
        reply_markup=admin_keyboard(),
    )


@dp.message(F.document)
async def handle_excel_upload(message: Message):
    if not message.from_user or not is_admin(message.from_user.id):
        return
    doc: Document | None = message.document
    if not doc or not (doc.file_name and doc.file_name.lower().endswith(".xlsx")):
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
    if not message.from_user or not is_admin(message.from_user.id):
        return
    await send_daily_debt_reminders()


async def health_check(request: web.Request) -> web.Response:
    return web.Response(text="MahallaPayBot is alive!")


async def start_health_server() -> web.AppRunner:
    app = web.Application()
    app.router.add_get("/", health_check)
    app.router.add_get("/health", health_check)
    runner = web.AppRunner(app)
    await runner.setup()
    site = web.TCPSite(runner, "0.0.0.0", PORT)
    await site.start()
    logging.info(f"Health server port {PORT} da ishga tushdi.")
    return runner


def start_scheduler() -> None:
    if not scheduler.running:
        scheduler.add_job(
            send_daily_debt_reminders,
            trigger="cron",
            hour=REMINDER_HOUR,
            minute=REMINDER_MINUTE,
            id="daily_debt_reminders",
            replace_existing=True,
        )
        scheduler.start()
        logging.info(f"Scheduler ishga tushdi ({REMINDER_HOUR:02d}:{REMINDER_MINUTE:02d} Asia/Tashkent).")


async def run_polling_mode() -> None:
    ensure_excel_exists()
    await bot.delete_webhook(drop_pending_updates=False)
    await start_health_server()
    start_scheduler()
    logging.info("Polling rejimida ishga tushdi (/start darhol ishlaydi).")
    try:
        await dp.start_polling(bot)
    finally:
        if scheduler.running:
            scheduler.shutdown(wait=False)
        await bot.session.close()


async def on_startup(bot: Bot) -> None:
    ensure_excel_exists()
    await bot.set_webhook(url=WEBHOOK_URL, secret_token=WEBHOOK_SECRET)
    logging.info(f"Webhook o'rnatildi: {WEBHOOK_URL}")
    start_scheduler()


async def on_shutdown(bot: Bot) -> None:
    if scheduler.running:
        scheduler.shutdown(wait=False)
    await bot.session.close()


def run_webhook_mode() -> None:
    dp.startup.register(on_startup)
    dp.shutdown.register(on_shutdown)

    app = web.Application()
    app.router.add_get("/", health_check)
    app.router.add_get("/health", health_check)

    SimpleRequestHandler(
        dispatcher=dp,
        bot=bot,
        secret_token=WEBHOOK_SECRET,
    ).register(app, path=WEBHOOK_PATH)

    setup_application(app, dp, bot=bot)
    web.run_app(app, host="0.0.0.0", port=PORT)


def main() -> None:
    if WEBHOOK_URL:
        run_webhook_mode()
    else:
        asyncio.run(run_polling_mode())


if __name__ == "__main__":
    main()