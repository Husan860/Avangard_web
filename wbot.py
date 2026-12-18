"""
Telegram Kanal Backup Boti (Ketma-ketlik va server yuklamasini nazorat qilish bilan)

O'rnatish:
    pip install aiogram>=3.4.0

Ishga tushirish:
    python telegram_backup_bot.py
"""

import asyncio
import logging
import sqlite3
from datetime import datetime, timezone, timedelta
from typing import Optional

from aiogram import Bot, Dispatcher, F, Router
from aiogram.enums import ParseMode
from aiogram.exceptions import TelegramBadRequest, TelegramRetryAfter
from aiogram.filters import CommandStart
from aiogram.types import (
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
)

# ======================== SOZLAMALAR ========================
BOT_TOKEN = "BU_YERGA_BOT_TOKENINGIZNI_YOZING"

# Kanal ID raqamlari (masalan: -1001234567890)
# Bot har ikkala kanalda ham ADMIN bo'lishi shart!
SOURCE_CHANNEL_ID = -1000000000001   # Asosiy (darslar tashlanadigan) kanal
BACKUP_CHANNEL_ID = -1000000000002   # Backup (saqlanadigan) kanal

# Botni boshqarishga ruxsati bor admin ID raqamlari
ADMIN_IDS = {123456789}

# Ketma-ketlik va serverga nagruzka tushirmaslik sozlamalari
DELAY_BETWEEN_MESSAGES = 3.0   # Har bir xabar orasidagi kutish vaqti (soniya)
DB_PATH = "backup_bot.db"      # Ma'lumotlar bazasi fayli (o'chib ketmaydi)

# Toshkent vaqti (UTC+5)
UZ_TZ = timezone(timedelta(hours=5))
# ============================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
)
logger = logging.getLogger(__name__)

router = Router()

# Bir vaqtning o'zida ikkita backup ishlab ketmasligi uchun qulf (Lock)
backup_lock = asyncio.Lock()
stop_backup_event = asyncio.Event()


# ===================== MA'LUMOTLAR BAZASI =====================
class Database:
    def __init__(self, path: str):
        self.path = path
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.path)
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self) -> None:
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS messages (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    source_msg_id INTEGER UNIQUE NOT NULL,
                    backup_msg_id INTEGER,
                    title TEXT NOT NULL,
                    content_type TEXT NOT NULL,
                    status TEXT NOT NULL DEFAULT 'pending',
                    created_at TEXT NOT NULL,
                    backed_up_at TEXT
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT
                )
                """
            )
            conn.commit()

    def add_incoming_message(self, source_msg_id: int, title: str, content_type: str) -> bool:
        now = get_uz_time_str()
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT OR IGNORE INTO messages (source_msg_id, title, content_type, status, created_at)
                VALUES (?, ?, ?, 'pending', ?)
                """,
                (source_msg_id, title, content_type, now),
            )
            conn.commit()
            return cur.rowcount > 0

    def get_pending_messages(self) -> list[sqlite3.Row]:
        """Qat'iy ketma-ketlikda (source_msg_id bo'yicha o'sish tartibida) oladi."""
        with self._connect() as conn:
            return conn.execute(
                """
                SELECT * FROM messages
                WHERE status = 'pending'
                ORDER BY source_msg_id ASC
                """
            ).fetchall()

    def mark_backed_up(self, source_msg_id: int, backup_msg_id: int) -> None:
        now = get_uz_time_str()
        with self._connect() as conn:
            conn.execute(
                """
                UPDATE messages
                SET status = 'done', backup_msg_id = ?, backed_up_at = ?
                WHERE source_msg_id = ?
                """,
                (backup_msg_id, now, source_msg_id),
            )
            conn.commit()

    def mark_failed(self, source_msg_id: int) -> None:
        with self._connect() as conn:
            conn.execute(
                "UPDATE messages SET status = 'failed' WHERE source_msg_id = ?",
                (source_msg_id,),
            )
            conn.commit()

    def retry_failed(self) -> int:
        with self._connect() as conn:
            cur = conn.execute(
                "UPDATE messages SET status = 'pending' WHERE status = 'failed'"
            )
            conn.commit()
            return cur.rowcount

    def get_stats(self) -> dict:
        with self._connect() as conn:
            total_done = conn.execute(
                "SELECT COUNT(*) FROM messages WHERE status = 'done'"
            ).fetchone()[0]
            total_pending = conn.execute(
                "SELECT COUNT(*) FROM messages WHERE status = 'pending'"
            ).fetchone()[0]
            total_failed = conn.execute(
                "SELECT COUNT(*) FROM messages WHERE status = 'failed'"
            ).fetchone()[0]
            by_type = conn.execute(
                """
                SELECT content_type, COUNT(*) as cnt
                FROM messages
                WHERE status = 'done'
                GROUP BY content_type
                """
            ).fetchall()
            recent_items = conn.execute(
                """
                SELECT title, backed_up_at
                FROM messages
                WHERE status = 'done'
                ORDER BY source_msg_id DESC
                LIMIT 10
                """
            ).fetchall()

        return {
            "done": total_done,
            "pending": total_pending,
            "failed": total_failed,
            "by_type": {row["content_type"]: row["cnt"] for row in by_type},
            "recent": recent_items,
        }

    def get_setting(self, key: str) -> Optional[str]:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT value FROM settings WHERE key = ?", (key,)
            ).fetchone()
            return row["value"] if row else None

    def set_setting(self, key: str, value: str) -> None:
        with self._connect() as conn:
            conn.execute(
                "INSERT OR REPLACE INTO settings (key, value) VALUES (?, ?)",
                (key, value),
            )
            conn.commit()


db = Database(DB_PATH)


# ===================== YORDAMCHI FUNKSIYALAR =====================
def get_uz_time_str() -> str:
    return datetime.now(UZ_TZ).strftime("%d.%m.%Y | %H:%M:%S")


def extract_title_and_type(msg: Message) -> tuple[str, str]:
    raw_text = (msg.caption or msg.text or "").strip()
    if raw_text:
        first_line = raw_text.splitlines()[0][:55]
    else:
        first_line = f"Xabar #{msg.message_id}"

    if msg.video:
        c_type = "Video dars"
    elif msg.document:
        c_type = "Fayl/Hujjat"
        if not raw_text and msg.document.file_name:
            first_line = msg.document.file_name[:55]
    elif msg.audio or msg.voice:
        c_type = "Audio"
    elif msg.photo:
        c_type = "Rasm"
    else:
        c_type = "Matn"

    return first_line, c_type


def build_control_panel(is_running: bool = False) -> InlineKeyboardMarkup:
    buttons = [
        [
            InlineKeyboardButton(
                text="⏳ Backup jarayonda..." if is_running else "🔄 Backup boshlash",
                callback_data="start_backup",
            ),
            InlineKeyboardButton(
                text="⏹ To'xtatish",
                callback_data="stop_backup",
            ),
        ],
        [
            InlineKeyboardButton(
                text="📊 Holatni yangilash",
                callback_data="refresh_status",
            ),
            InlineKeyboardButton(
                text="🔁 Xatolarni qayta urinish",
                callback_data="retry_failed",
            ),
        ],
    ]
    return InlineKeyboardMarkup(inline_keyboard=buttons)


def format_pinned_status_text(state_label: str = "Kutish rejimida") -> str:
    stats = db.get_stats()
    type_lines = []
    if stats["by_type"]:
        for c_type, count in stats["by_type"].items():
            type_lines.append(f"  • {c_type}: <b>{count} ta</b>")
    else:
        type_lines.append("  • Hozircha saqlangan darslar yo'q")

    recent_lines = []
    if stats["recent"]:
        for idx, row in enumerate(stats["recent"], start=1):
            recent_lines.append(f"  {idx}. {row['title']}")
    else:
        recent_lines.append("  —")

    return (
        "📌 <b>BACKUP KANAL HOLATI</b>\n"
        "━━━━━━━━━━━━━━━━━━━━\n"
        f"⚙️ Holat: <b>{state_label}</b>\n"
        f"✅ Saqlangan darslar: <b>{stats['done']} ta</b>\n"
        f"📥 Navbatdagi yangi darslar: <b>{stats['pending']} ta</b>\n"
        f"⚠️ Xatolik bo'lganlar: <b>{stats['failed']} ta</b>\n\n"
        "📂 <b>Nimalar saqlangan (turlari bo'yicha):</b>\n"
        + "\n".join(type_lines)
        + "\n\n"
        "📝 <b>Oxirgi saqlangan darslar:</b>\n"
        + "\n".join(recent_lines)
        + "\n━━━━━━━━━━━━━━━━━━━━\n"
        f"🕒 <b>Oxirgi yangilanish:</b> <code>{get_uz_time_str()}</code>"
    )


async def update_pinned_status_message(bot: Bot, state_label: str = "Kutish rejimida") -> None:
    """
    Qayta-qayta yangi xabar tashlamaydi!
    Avvalgi qadalgan xabar ID sini bazadan oladi va faqat o'shani tahrirlaydi (edit).
    Agar u xabar o'chirib yuborilgan bo'lsa, shundagina yangisini yuborib qadaydi.
    """
    text = format_pinned_status_text(state_label)
    pinned_id_str = db.get_setting("pinned_status_msg_id")

    if pinned_id_str:
        try:
            await bot.edit_message_text(
                chat_id=BACKUP_CHANNEL_ID,
                message_id=int(pinned_id_str),
                text=text,
                parse_mode=ParseMode.HTML,
            )
            return
        except TelegramBadRequest as e:
            if "message is not modified" in str(e).lower():
                return
            logger.warning("Eski qadalgan xabarni tahrirlab bo'lmadi (%s), yangisi yaratiladi.", e)
        except TelegramRetryAfter as e:
            await asyncio.sleep(e.retry_after + 1)
            return

    # Faqat birinchi marta yoki eski xabar yo'q bo'lganda yangi xabar yuborib qadaydi
    sent = await bot.send_message(
        chat_id=BACKUP_CHANNEL_ID,
        text=text,
        parse_mode=ParseMode.HTML,
    )
    db.set_setting("pinned_status_msg_id", str(sent.message_id))
    try:
        await bot.pin_chat_message(
            chat_id=BACKUP_CHANNEL_ID,
            message_id=sent.message_id,
            disable_notification=True,
        )
    except TelegramBadRequest as e:
        logger.warning("Xabarni qadashda xatolik (botda pin huquqi bormi?): %s", e)


# ===================== KANAL KUZATUVCHISI =====================
@router.channel_post()
async def on_new_channel_post(message: Message, bot: Bot) -> None:
    """
    Asosiy kanalga yangi dars tashlanganda uni bazaga 'pending' qilib yozib qo'yadi.
    Hech narsani o'chirmaydi va serverga ortiqcha yuklama bermaydi.
    """
    if message.chat.id != SOURCE_CHANNEL_ID:
        return

    title, content_type = extract_title_and_type(message)
    added = db.add_incoming_message(message.message_id, title, content_type)
    if added:
        logger.info("Yangi dars navbatga qo'shildi: #%s (%s)", message.message_id, title)
        await update_pinned_status_message(bot, state_label="Yangi dars aniqlandi")


# ===================== ADMIN PANEL HANDLERLARI =====================
def is_admin(user_id: int) -> bool:
    return user_id in ADMIN_IDS


@router.message(CommandStart())
async def cmd_start(message: Message) -> None:
    if not message.from_user or not is_admin(message.from_user.id):
        return

    stats = db.get_stats()
    await message.answer(
        "👋 <b>Backup boshqaruv paneli</b>\n\n"
        f"✅ Saqlanganlar: <b>{stats['done']} ta</b>\n"
        f"📥 Navbatdagi yangi darslar: <b>{stats['pending']} ta</b>\n"
        f"⚠️ Xatoliklar: <b>{stats['failed']} ta</b>\n"
        f"🕒 Vaqt: <code>{get_uz_time_str()}</code>",
        parse_mode=ParseMode.HTML,
        reply_markup=build_control_panel(is_running=backup_lock.locked()),
    )


@router.callback_query(F.data == "refresh_status")
async def cb_refresh_status(callback: CallbackQuery, bot: Bot) -> None:
    if not is_admin(callback.from_user.id):
        await callback.answer("Ruxsat yo'q.", show_alert=True)
        return

    await update_pinned_status_message(
        bot,
        state_label="Backup ishlamoqda..." if backup_lock.locked() else "Kutish rejimida",
    )
    stats = db.get_stats()
    text = (
        "👋 <b>Backup boshqaruv paneli</b>\n\n"
        f"✅ Saqlanganlar: <b>{stats['done']} ta</b>\n"
        f"📥 Navbatdagi yangi darslar: <b>{stats['pending']} ta</b>\n"
        f"⚠️ Xatoliklar: <b>{stats['failed']} ta</b>\n"
        f"🕒 Oxirgi tekshiruv: <code>{get_uz_time_str()}</code>"
    )
    try:
        await callback.message.edit_text(
            text,
            parse_mode=ParseMode.HTML,
            reply_markup=build_control_panel(is_running=backup_lock.locked()),
        )
    except TelegramBadRequest:
        pass
    await callback.answer("Holat yangilandi ✅")


@router.callback_query(F.data == "retry_failed")
async def cb_retry_failed(callback: CallbackQuery) -> None:
    if not is_admin(callback.from_user.id):
        await callback.answer("Ruxsat yo'q.", show_alert=True)
        return

    count = db.retry_failed()
    await callback.answer(f"{count} ta xabar qayta navbatga qo'yildi.", show_alert=True)


@router.callback_query(F.data == "stop_backup")
async def cb_stop_backup(callback: CallbackQuery) -> None:
    if not is_admin(callback.from_user.id):
        await callback.answer("Ruxsat yo'q.", show_alert=True)
        return

    if not backup_lock.locked():
        await callback.answer("Hozir backup ishlamayapti.")
        return

    stop_backup_event.set()
    await callback.answer("Backup to'xtatilmoqda... Joriy xabardan keyin to'xtaydi.", show_alert=True)


@router.callback_query(F.data == "start_backup")
async def cb_start_backup(callback: CallbackQuery, bot: Bot) -> None:
    if not is_admin(callback.from_user.id):
        await callback.answer("Ruxsat yo'q.", show_alert=True)
        return

    if backup_lock.locked():
        await callback.answer("Backup allaqachon ketma-ketlikda ishlamoqda!", show_alert=True)
        return

    pending = db.get_pending_messages()
    if not pending:
        await update_pinned_status_message(bot, state_label="Barcha darslar saqlangan")
        await callback.answer("Yangi yuklanmagan darslar yo'q ✅", show_alert=True)
        return

    await callback.answer(f"{len(pending)} ta yangi dars ketma-ket yuklanmoqda...")
    asyncio.create_task(run_sequential_backup(bot, callback.message))


async def run_sequential_backup(bot: Bot, panel_msg: Message) -> None:
    """
    Yangi darslarni QAT'IY KETMA-KETLIKDA, sekin va serverga nagruzka tushirmasdan
    backup kanalga nusxalaydi.
    """
    async with backup_lock:
        stop_backup_event.clear()
        pending = db.get_pending_messages()
        total = len(pending)
        completed = 0

        try:
            await panel_msg.edit_reply_markup(reply_markup=build_control_panel(is_running=True))
        except TelegramBadRequest:
            pass

        await update_pinned_status_message(bot, state_label=f"Yuklanmoqda (0/{total})...")

        for item in pending:
            if stop_backup_event.is_set():
                logger.info("Backup admin tomonidan to'xtatildi.")
                break

            src_id = item["source_msg_id"]
            success = False

            # FloodWait bo'lsa kutib, qayta urinish sikli
            for attempt in range(3):
                try:
                    copied = await bot.copy_message(
                        chat_id=BACKUP_CHANNEL_ID,
                        from_chat_id=SOURCE_CHANNEL_ID,
                        message_id=src_id,
                    )
                    db.mark_backed_up(src_id, copied.message_id)
                    completed += 1
                    success = True
                    logger.info("Backup qilindi (%d/%d): source_msg_id=%s", completed, total, src_id)
                    break
                except TelegramRetryAfter as e:
                    wait_sec = e.retry_after + 2
                    logger.warning("Telegram limiti (FloodWait). %s soniya kutilmoqda...", wait_sec)
                    await asyncio.sleep(wait_sec)
                except TelegramBadRequest as e:
                    logger.error("Xabar #%s nusxalanmadi: %s", src_id, e)
                    break
                except Exception as e:
                    logger.exception("Kutilmagan xato (urinish %d): %s", attempt + 1, e)
                    await asyncio.sleep(3)

            if not success:
                db.mark_failed(src_id)

            # Qadalgan xabarni va vaqtni yangilab borish
            await update_pinned_status_message(
                bot,
                state_label=f"Yuklanmoqda ({completed}/{total})...",
            )

            # Server va Telegram API ga birdan nagruzka tushirmaslik uchun pauza
            await asyncio.sleep(DELAY_BETWEEN_MESSAGES)

        final_state = "To'xtatildi" if stop_backup_event.is_set() else "Yakunlandi ✅"
        await update_pinned_status_message(bot, state_label=final_state)

        stats = db.get_stats()
        try:
            await panel_msg.edit_text(
                f"✅ <b>Backup natijasi ({final_state})</b>\n\n"
                f"📥 Bu safar yuklandi: <b>{completed}/{total} ta</b>\n"
                f"📊 Jami saqlangan: <b>{stats['done']} ta</b>\n"
                f"⏳ Qolgan navbat: <b>{stats['pending']} ta</b>\n"
                f"⚠️ Xatoliklar: <b>{stats['failed']} ta</b>\n"
                f"🕒 Vaqt: <code>{get_uz_time_str()}</code>",
                parse_mode=ParseMode.HTML,
                reply_markup=build_control_panel(is_running=False),
            )
        except TelegramBadRequest:
            pass


# ===================== ISHGA TUSHIRISH =====================
async def main() -> None:
    bot = Bot(token=BOT_TOKEN)
    dp = Dispatcher()
    dp.include_router(router)

    logger.info("Bot ishga tushdi. Asosiy kanal kuzatilmoqda...")
    await dp.start_polling(bot, allowed_updates=["message", "channel_post", "callback_query"])


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except (KeyboardInterrupt, SystemExit):
        logger.info("Bot to'xtatildi.")
