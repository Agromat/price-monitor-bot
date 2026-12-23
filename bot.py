"""
Бот моніторингу цін конкурентів.

Як працює:
1. Раз на тиждень хтось із команди надсилає в робочий чат (або боту особисто)
   Excel-файл моніторингу цін (competitor-prices-full).
2. Бот рахує зведення, таблицю по магазинах, порушення ВТМ по кожному конкуренту
   і зміни порівняно з минулим тижнем.
3. Бот надсилає результати текстом і двома Excel-файлами.
4. Бот закріплює файл у чаті: так наступного тижня він знає, з чим порівнювати.
"""

import asyncio
import hashlib
import logging
import os
from pathlib import Path

from dotenv import load_dotenv
from telegram import InputFile, Update
from telegram.constants import ChatAction, ChatType, ParseMode
from telegram.error import TelegramError
from telegram.ext import Application, CommandHandler, ContextTypes, MessageHandler, filters

import report

BASE_DIR = Path(__file__).parent
load_dotenv(BASE_DIR / "config.txt")

TELEGRAM_TOKEN = os.getenv("TELEGRAM_TOKEN", "").strip()
WEBHOOK_BASE = (os.getenv("WEBHOOK_URL") or os.getenv("RENDER_EXTERNAL_URL") or "").strip().rstrip("/")


def _ids(name: str) -> set[int]:
    raw = os.getenv(name, "").replace(" ", "").split(",")
    return {int(x) for x in raw if x.lstrip("-").isdigit()}


# Хто може користуватися ботом: окремі люди (ID) і цілі чати (ID групи, починається з мінуса)
ALLOWED_USER_IDS = _ids("ALLOWED_USER_IDS")
ALLOWED_CHAT_IDS = _ids("ALLOWED_CHAT_IDS")

logging.basicConfig(format="%(asctime)s | %(levelname)s | %(message)s", level=logging.INFO)
logging.getLogger("httpx").setLevel(logging.WARNING)
log = logging.getLogger("price-bot")

MAX_FILE_MB = 20  # більші файли боти Telegram завантажити не можуть


def is_allowed(update: Update) -> bool:
    if not ALLOWED_USER_IDS and not ALLOWED_CHAT_IDS:
        return True
    user, chat = update.effective_user, update.effective_chat
    return (user and user.id in ALLOWED_USER_IDS) or (chat and chat.id in ALLOWED_CHAT_IDS)


# ---------------------------------------------------------------------------
# Команди
# ---------------------------------------------------------------------------
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    chat, user = update.effective_chat, update.effective_user
    text = (
        "Привіт! Я рахую моніторинг цін конкурентів.\n\n"
        "Раз на тиждень надішли сюди Excel-файл моніторингу (competitor-prices-full) — "
        "я пришлю:\n"
        "• зведення по порушеннях і медіанах;\n"
        "• таблицю по магазинах;\n"
        "• порушення ВТМ по кожному конкуренту (окремий Excel);\n"
        "• зміни за тиждень і повний Excel.\n\n"
        "Файл я закріплю в чаті, щоб наступного тижня було з чим порівнювати. "
        "Тому не відкріплюй його.\n\n"
        f"Твій ID: {user.id}\nID цього чату: {chat.id}"
    )
    await update.message.reply_text(text)


async def id_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text(
        f"Твій ID: {update.effective_user.id}\nID цього чату: {update.effective_chat.id}"
    )


# ---------------------------------------------------------------------------
# Обробка файлу
# ---------------------------------------------------------------------------
async def previous_file(context: ContextTypes.DEFAULT_TYPE, chat_id: int, current_msg_id: int):
    """Беремо файл минулого тижня із закріпленого повідомлення в чаті."""
    try:
        chat = await context.bot.get_chat(chat_id)
        pinned = chat.pinned_message
        if not pinned or not pinned.document or pinned.message_id == current_msg_id:
            return None, None
        if not (pinned.document.file_name or "").lower().endswith(".xlsx"):
            return None, None
        f = await pinned.document.get_file()
        return bytes(await f.download_as_bytearray()), pinned.document.file_name
    except Exception:
        # Без файлу минулого тижня звіт усе одно рахуємо, просто без порівняння
        log.exception("Не вдалося отримати закріплений файл")
        return None, None


async def handle_file(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    msg, chat = update.message, update.effective_chat
    if not is_allowed(update):
        if chat.type == ChatType.PRIVATE:
            await msg.reply_text(f"Цей бот приватний. Твій ID: {update.effective_user.id}. "
                                 "Попроси власника додати тебе.")
        return

    doc = msg.document
    name = doc.file_name or "file.xlsx"
    if not name.lower().endswith(".xlsx"):
        if chat.type == ChatType.PRIVATE:
            await msg.reply_text("Надішли Excel-файл моніторингу у форматі .xlsx.")
        return  # у групі мовчки ігноруємо інші файли
    if doc.file_size and doc.file_size > MAX_FILE_MB * 1024 * 1024:
        await msg.reply_text(f"Файл більший за {MAX_FILE_MB} МБ, Telegram не дає ботам такі завантажувати.")
        return

    status = await msg.reply_text("⏳ Рахую моніторинг…")
    await context.bot.send_chat_action(chat.id, ChatAction.UPLOAD_DOCUMENT)

    data = bytes(await (await doc.get_file()).download_as_bytearray())
    prev_data, prev_name = await previous_file(context, chat.id, msg.message_id)

    try:
        # Розрахунок важкий, тож виконуємо його в окремому потоці, щоб бот не «зависав»
        r = await asyncio.to_thread(report.build_report, data, name, prev_data)
    except report.ReportError as e:
        await status.edit_text(f"⚠️ {e}")
        return
    except Exception:
        log.exception("Помилка під час розрахунку")
        if prev_data:
            # можливо, зіпсований файл минулого тижня — пробуємо без порівняння
            try:
                r = await asyncio.to_thread(report.build_report, data, name, None)
                prev_data = None
            except Exception:
                await status.edit_text("⚠️ Не вдалося обробити файл. Перевір, що це файл моніторингу цін.")
                return
        else:
            await status.edit_text("⚠️ Не вдалося обробити файл. Перевір, що це файл моніторингу цін.")
            return

    if prev_data:
        prev_date = report.report_date_from(prev_name)
        r_messages = report.telegram_messages(r)
        r_messages[-1] += f"\n<i>Порівняння з файлом на {prev_date}.</i>"
    else:
        r_messages = report.telegram_messages(r)

    await status.delete()
    for text in r_messages:
        await msg.reply_text(text, parse_mode=ParseMode.HTML, disable_web_page_preview=True)

    stamp = r.report_date.replace(".", "-")
    vtm_xlsx = await asyncio.to_thread(report.vtm_workbook, r)
    full_xlsx = await asyncio.to_thread(report.full_workbook, r)
    await msg.reply_document(InputFile(vtm_xlsx, filename=f"Порушення_ВТМ_по_конкурентах_{stamp}.xlsx"),
                             caption="🏷 Порушення ВТМ: окремий аркуш на кожного конкурента")
    await msg.reply_document(InputFile(full_xlsx, filename=f"Моніторинг_цін_повний_{stamp}.xlsx"),
                             caption="📒 Повний звіт: магазини, топи порушень, зміни за тиждень, усі SKU")

    # Закріплюємо файл, щоб наступного тижня порівняти з ним
    try:
        await context.bot.pin_chat_message(chat.id, msg.message_id, disable_notification=True)
    except TelegramError:
        log.warning("Не вдалося закріпити файл у чаті %s", chat.id)
        await msg.reply_text(
            "ℹ️ Не можу закріпити файл, тому наступного тижня не буде порівняння. "
            "У групі зроби мене адміністратором з правом «Закріплювати повідомлення»."
        )
    log.info("Звіт на %s надіслано в чат %s", r.report_date, chat.id)


async def handle_other(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if update.effective_chat.type == ChatType.PRIVATE and is_allowed(update):
        await update.message.reply_text("Надішли мені Excel-файл моніторингу цін (.xlsx), і я все порахую.")


# ---------------------------------------------------------------------------
# Запуск
# ---------------------------------------------------------------------------
def main() -> None:
    where = "у налаштуваннях Render (Environment)" if WEBHOOK_BASE else "у config.txt"
    if not TELEGRAM_TOKEN or "сюди" in TELEGRAM_TOKEN:
        raise SystemExit(f"❌ Немає TELEGRAM_TOKEN. Впиши токен від @BotFather {where}")

    app = Application.builder().token(TELEGRAM_TOKEN).concurrent_updates(True).build()
    app.add_handler(CommandHandler(["start", "help"], start))
    app.add_handler(CommandHandler("id", id_cmd))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_file))
    app.add_handler(MessageHandler(filters.ChatType.PRIVATE & ~filters.COMMAND, handle_other))

    if ALLOWED_USER_IDS or ALLOWED_CHAT_IDS:
        access = f"доступ: люди {sorted(ALLOWED_USER_IDS)}, чати {sorted(ALLOWED_CHAT_IDS)}"
    else:
        access = "доступ для всіх (додай ID!)"

    if WEBHOOK_BASE:
        secret = hashlib.sha256(TELEGRAM_TOKEN.encode()).hexdigest()[:32]
        print(f"✅ Бот цін запущено в хмарі, {access}", flush=True)
        app.run_webhook(listen="0.0.0.0", port=int(os.getenv("PORT", "10000")), url_path="telegram",
                        webhook_url=f"{WEBHOOK_BASE}/telegram", secret_token=secret)
    else:
        print(f"✅ Бот цін запущено, {access}\n   Щоб зупинити, натисни Ctrl+C")
        app.run_polling()


if __name__ == "__main__":
    main()
