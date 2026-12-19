import os
import io
import re
import json
import time
import hmac
import hashlib
import secrets
import shutil
import socket
import subprocess
import signal
import threading
from datetime import datetime, timezone, timedelta
from collections import OrderedDict
import telebot
from telebot.types import (
    InlineKeyboardMarkup,
    InlineKeyboardButton,
    ReplyKeyboardMarkup,
    KeyboardButton,
    WebAppInfo,
    InputMediaDocument,
)
from flask import Flask, Response, render_template_string, redirect, url_for, request, jsonify
from PIL import Image, ImageDraw, ImageFont

try:
    import fitz  # pymupdf
except ImportError:
    fitz = None

try:
    from pptx import Presentation
except ImportError:
    Presentation = None

try:
    import docx
except ImportError:
    docx = None

try:
    import openpyxl
except ImportError:
    openpyxl = None


BOT_TOKEN = os.getenv("BOT_TOKEN", "")
ADMIN_ID = int(os.getenv("ADMIN_ID", "0"))
def _env_int(*names: str, default: int = 0) -> int:
    for n in names:
        val = (os.getenv(n) or "").strip()
        if val:
            try:
                return int(val)
            except ValueError:
                pass
    return default


CHANNEL_ID1 = _env_int("CHANNEL_ID1", "CHANNEL_ID_1", "CHANNEL_ID", "id1", "ID1", default=0)  # 1-kanal: Darslar kanali
CHANNEL_ID2 = _env_int("CHANNEL_ID2", "CHANNEL_ID_2", "BACKUP_CHANNEL_ID", "id2", "ID2", default=0)  # 2-kanal: Yagona qadalgan JSON backup va obunachilar
BACKUP_SYNC_LOCK = threading.Lock()
BACKUP_DEBOUNCE_SEC = float(os.getenv("BACKUP_DEBOUNCE_SEC", "1.5"))
UZ_TZ = timezone(timedelta(hours=5))

WEB_PORT = int(os.getenv("PORT", os.getenv("WEB_PORT", "5000")))
RENDER_URL = os.getenv("RENDER_EXTERNAL_URL", "").rstrip("/")
ENV_SECRET_KEY = os.getenv("SECRET_KEY", "").strip()
SECRET_KEY = ENV_SECRET_KEY or secrets.token_hex(24)
MAX_RAM_IMAGES = int(os.getenv("MAX_RAM_IMAGES", "180"))  # Oxirgi darslar 180 sahifa RAM kesh limiti

# Xavfsizlik limitlari (Render Environment orqali ham o'zgartirish mumkin)
DAILY_IMG_LIMIT = int(os.getenv("DAILY_IMG_LIMIT", "300"))
MINUTE_IMG_LIMIT = int(os.getenv("MINUTE_IMG_LIMIT", "80"))
PROMO_MAX_ATTEMPTS = int(os.getenv("PROMO_MAX_ATTEMPTS", "15"))
INACTIVE_DAYS_LIMIT = int(os.getenv("INACTIVE_DAYS_LIMIT", "30"))  # 1 oy (30 kun)
INACTIVE_CHECK_INTERVAL = int(os.getenv("INACTIVE_CHECK_INTERVAL", str(6 * 3600)))  # Har 6 soatda tekshirish

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TMP_DIR = os.path.join(BASE_DIR, "tmp_docs")
STATE_FILE = os.path.join(BASE_DIR, "bot_state.json")
DECKS_META_FILE = os.path.join(BASE_DIR, "decks_meta.json")
BACKUP_BUNDLE_FILE = os.path.join(BASE_DIR, "wbot_backup.json")

backup_dirty_event = threading.Event()
backup_status = {
    "pinned_msg_id": 0,
    "last_sync_at": 0,
    "last_sync_uz": "Hali sinxronlanmagan",
    "restored_on_start": False,
    "last_error": "",
}

os.makedirs(TMP_DIR, exist_ok=True)

bot = telebot.TeleBot(BOT_TOKEN, threaded=True, num_threads=6)
app = Flask(__name__)

# ==================== PERSISTENT META + LRU RAM CACHE ====================
MEM_DECKS = []
MEM_IMAGES = OrderedDict()
mem_lock = threading.Lock()
state_lock = threading.Lock()

# Har bir dars uchun alohida lock (bitta dars yuklanayotganda boshqalar kutib qolmaydi)
deck_locks_guard = threading.Lock()
deck_hydration_locks = {}

preload_status = {
    "running": False,
    "done": False,
    "loaded_pages": 0,
    "target_pages": MAX_RAM_IMAGES,
    "loaded_decks": 0,
}

user_steps = {}
last_phone_prompt = {}
phone_prompt_lock = threading.Lock()

# ==================== RATE LIMIT (300/KUN & 80/DAQIQA) ====================
rate_lock = threading.Lock()
user_daily_reqs = {}   # tg_id -> {"day": int, "count": int}
user_minute_reqs = {}  # tg_id -> [timestamp, ...]


def get_deck_lock(msg_id: int) -> threading.Lock:
    with deck_locks_guard:
        lk = deck_hydration_locks.get(msg_id)
        if lk is None:
            lk = threading.Lock()
            deck_hydration_locks[msg_id] = lk
        return lk


def esc_md(text) -> str:
    """Telegram legacy Markdown uchun maxsus belgilarni (_, *, `, [) xavfsiz qiladi."""
    s = str(text or "")
    for ch in ("\\", "_", "*", "`", "["):
        s = s.replace(ch, "\\" + ch)
    return s


def get_daily_img_usage(tg_id: int) -> tuple[int, int]:
    """(ishlatilgan_sahifa_soni, qolgan_sahifa_soni) qaytaradi."""
    today = int(time.time() // 86400)
    with rate_lock:
        rec = user_daily_reqs.get(tg_id)
        if not rec or rec["day"] != today:
            used = 0
        else:
            used = int(rec.get("count", 0))
    remain = max(0, DAILY_IMG_LIMIT - used)
    return used, remain


def check_img_rate_limit(tg_id: int) -> tuple[bool, str]:
    if tg_id == ADMIN_ID:
        return True, ""

    now = time.time()
    today = int(now // 86400)

    with rate_lock:
        recent = [t for t in user_minute_reqs.get(tg_id, []) if now - t < 60]
        if len(recent) >= MINUTE_IMG_LIMIT:
            user_minute_reqs[tg_id] = recent
            return False, "Juda tez so'rov yuborildi. 1 daqiqa kuting."
        recent.append(now)
        user_minute_reqs[tg_id] = recent

        rec = user_daily_reqs.get(tg_id)
        if not rec or rec["day"] != today:
            user_daily_reqs[tg_id] = {"day": today, "count": 1}
            return True, ""

        if rec["count"] >= DAILY_IMG_LIMIT:
            return False, f"Kunlik limit ({DAILY_IMG_LIMIT} ta sahifa) tugadi. Ertaga qayta urining."

        rec["count"] += 1
        return True, ""


def get_local_ip() -> str:
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "127.0.0.1"


def base_web_url() -> str:
    if RENDER_URL:
        return RENDER_URL
    return f"http://{get_local_ip()}:{WEB_PORT}"


# ==================== USER, PROMO & STATS DATABASE ====================

def get_uz_time_str(ts: int = 0) -> str:
    dt = datetime.fromtimestamp(ts, UZ_TZ) if ts else datetime.now(UZ_TZ)
    return dt.strftime("%d.%m.%Y %H:%M:%S")


def default_state() -> dict:
    return {
        "next_uid": 1001,
        "red_button_active": False,
        "secret_key": ENV_SECRET_KEY or SECRET_KEY,
        "backup_pinned_msg_id": 0,
        "updated_at": 0,
        "users": {},
        "promos": {},
        "pending_requests": {},
        "free_decks": [],
        "deck_views": {},
        "total_views": 0
    }


def _atomic_write_json(path: str, data):
    tmp_path = f"{path}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp_path, path)


def _sync_secret_key_from_state(st: dict):
    global SECRET_KEY
    if ENV_SECRET_KEY:
        SECRET_KEY = ENV_SECRET_KEY
        st["secret_key"] = ENV_SECRET_KEY
        return
    saved_key = (st.get("secret_key") or "").strip()
    if saved_key:
        SECRET_KEY = saved_key
    else:
        st["secret_key"] = SECRET_KEY


def load_state() -> dict:
    with state_lock:
        if not os.path.exists(STATE_FILE):
            st = default_state()
            _atomic_write_json(STATE_FILE, st)
            return st
        try:
            with open(STATE_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if not isinstance(data, dict):
                    return default_state()
                for k, v in default_state().items():
                    data.setdefault(k, v)
                _sync_secret_key_from_state(data)
                if int(data.get("backup_pinned_msg_id", 0) or 0) > 0 and not backup_status["pinned_msg_id"]:
                    backup_status["pinned_msg_id"] = int(data["backup_pinned_msg_id"])
                return data
        except Exception:
            return default_state()


def _serialize_decks_unlocked() -> list:
    meta_list = []
    for d in MEM_DECKS:
        meta_list.append({
            "msg_id": int(d.get("msg_id", 0)),
            "file_id": d.get("file_id", ""),
            "media_type": d.get("media_type", ""),
            "title": d.get("title", ""),
            "file_name": d.get("file_name", ""),
            "doc_type": d.get("doc_type", ""),
            "caption": d.get("caption", ""),
            "slides": [
                {
                    "title": s.get("title", "Sahifa"),
                    "image": s.get("image", ""),
                    "caption": s.get("caption", "")
                }
                for s in d.get("slides", [])
            ]
        })
    return meta_list


def build_backup_bundle() -> dict:
    st = load_state()
    with mem_lock:
        decks = _serialize_decks_unlocked()
    now = int(time.time())
    return {
        "version": 2,
        "updated_at": now,
        "updated_at_uz": get_uz_time_str(now),
        "state": st,
        "decks": decks,
    }


def _format_backup_caption(bundle: dict) -> str:
    st = bundle.get("state") or {}
    users = st.get("users") or {}
    decks = bundle.get("decks") or []
    promos = st.get("promos") or {}
    total_users = len(users)
    verified_users = sum(1 for u in users.values() if u.get("phone"))
    blocked_users = sum(1 for u in users.values() if u.get("blocked"))
    active_promos = sum(
        1 for p in promos.values()
        if len(p.get("used_by", [])) < int(p.get("max_uses", 1))
    )
    return (
        f"#WBOT_BACKUP\n"
        f"Obunachilar: {total_users} (raqamli: {verified_users}) | Bloklanganlar: {blocked_users}\n"
        f"Darslar: {len(decks)} | Faol promolar: {active_promos}\n"
        f"Yangilangan (UZ): {bundle.get('updated_at_uz', get_uz_time_str())}"
    )


def _discover_pinned_backup_msg_id() -> int:
    if backup_status["pinned_msg_id"]:
        return int(backup_status["pinned_msg_id"])
    st = load_state()
    saved_id = int(st.get("backup_pinned_msg_id", 0) or 0)
    if saved_id > 0:
        backup_status["pinned_msg_id"] = saved_id
        return saved_id
    if not CHANNEL_ID2:
        return 0
    try:
        chat = bot.get_chat(CHANNEL_ID2)
        pinned = getattr(chat, "pinned_message", None)
        if pinned and getattr(pinned, "document", None):
            backup_status["pinned_msg_id"] = int(pinned.message_id)
            return int(pinned.message_id)
    except Exception as e:
        print(f"[Backup discover pinned error]: {e}")
    return 0


def _save_pinned_msg_id_locally(msg_id: int):
    backup_status["pinned_msg_id"] = int(msg_id)
    with state_lock:
        try:
            if os.path.exists(STATE_FILE):
                with open(STATE_FILE, "r", encoding="utf-8") as f:
                    st = json.load(f)
            else:
                st = default_state()
            if int(st.get("backup_pinned_msg_id", 0) or 0) != int(msg_id):
                st["backup_pinned_msg_id"] = int(msg_id)
                _atomic_write_json(STATE_FILE, st)
        except Exception:
            pass


def sync_backup_to_channel(force: bool = False) -> bool:
    """
    bot_state.json + decks_meta.json ni yagona wbot_backup.json fayliga jamlab,
    2-kanaldagi (CHANNEL_ID2) BITTA qadalgan (pinned) xabarni joyida tahrirlaydi (edit_message_media).
    Agar qadalgan xabar hali yo'q bo'lsa yoki o'chirilgan bo'lsa, yangisini yuborib qadaydi.
    """
    if not CHANNEL_ID2:
        return False

    with BACKUP_SYNC_LOCK:
        bundle = build_backup_bundle()
        try:
            _atomic_write_json(BACKUP_BUNDLE_FILE, bundle)
        except Exception as e:
            backup_status["last_error"] = str(e)
            print(f"[Backup write bundle error]: {e}")
            return False

        caption = _format_backup_caption(bundle)
        pinned_id = _discover_pinned_backup_msg_id()

        for attempt in range(3):
            try:
                if pinned_id > 0:
                    try:
                        with open(BACKUP_BUNDLE_FILE, "rb") as f:
                            media = InputMediaDocument(media=f, caption=caption)
                            bot.edit_message_media(
                                media=media,
                                chat_id=CHANNEL_ID2,
                                message_id=pinned_id
                            )
                        now = int(time.time())
                        backup_status["last_sync_at"] = now
                        backup_status["last_sync_uz"] = get_uz_time_str(now)
                        backup_status["last_error"] = ""
                        return True
                    except Exception as edit_err:
                        err_low = str(edit_err).lower()
                        if "message is not modified" in err_low:
                            now = int(time.time())
                            backup_status["last_sync_at"] = now
                            backup_status["last_sync_uz"] = get_uz_time_str(now)
                            backup_status["last_error"] = ""
                            return True
                        if "retry after" in err_low or "429" in err_low:
                            m = re.search(r"retry after (\d+)", err_low)
                            wait_s = int(m.group(1)) + 1 if m else 5
                            time.sleep(min(wait_s, 30))
                            continue
                        if (
                            "message to edit not found" in err_low
                            or "message_id_invalid" in err_low
                            or "message can't be edited" in err_low
                        ):
                            pinned_id = 0
                            backup_status["pinned_msg_id"] = 0
                        else:
                            raise

                # Qadalgan xabar yo'q bo'lsa yangisini yuborib qadaymiz
                with open(BACKUP_BUNDLE_FILE, "rb") as f:
                    sent = bot.send_document(
                        CHANNEL_ID2,
                        f,
                        caption=caption
                    )
                pinned_id = int(sent.message_id)
                _save_pinned_msg_id_locally(pinned_id)
                try:
                    bot.pin_chat_message(CHANNEL_ID2, pinned_id, disable_notification=True)
                except Exception as pin_err:
                    print(f"[Backup pin warning]: {pin_err}")

                now = int(time.time())
                backup_status["last_sync_at"] = now
                backup_status["last_sync_uz"] = get_uz_time_str(now)
                backup_status["last_error"] = ""
                return True
            except Exception as e:
                err_low = str(e).lower()
                if "retry after" in err_low or "429" in err_low:
                    m = re.search(r"retry after (\d+)", err_low)
                    wait_s = int(m.group(1)) + 1 if m else 5
                    time.sleep(min(wait_s, 30))
                    continue
                backup_status["last_error"] = str(e)
                print(f"[Backup sync error (attempt {attempt + 1})]: {e}")
                time.sleep(2)
        return False


def schedule_backup_sync():
    if CHANNEL_ID2:
        backup_dirty_event.set()


def backup_state_async():
    schedule_backup_sync()


def backup_decks_meta_async():
    schedule_backup_sync()


def backup_worker_loop():
    """Barcha o'zgarishlarni real vaqtda (qisqa debounce bilan) 2-kanaldagi yagona JSON xabarga yozib boradi."""
    while True:
        backup_dirty_event.wait()
        time.sleep(BACKUP_DEBOUNCE_SEC)
        backup_dirty_event.clear()
        try:
            sync_backup_to_channel()
        except Exception as e:
            print(f"[Backup worker error]: {e}")


def merge_states(local_st: dict, remote_st: dict) -> dict:
    """
    Server qayta yoqilganda / yangilanganda 2-kanaldagi backup va lokal faylni xavfsiz birlashtiradi:
    - Barcha obunachilar doim saqlanib qoladi (o'chib ketmaydi);
    - Bloklanganlar (blocked=True) hech qachon qayta ochilib ketmaydi;
    - Promo-kodlar, kvotalar, ochilgan darslar, next_uid va secret_key saqlanadi.
    """
    base = default_state()
    if not isinstance(local_st, dict):
        local_st = default_state()
    if not isinstance(remote_st, dict):
        remote_st = default_state()

    local_ts = int(local_st.get("updated_at", 0) or 0)
    remote_ts = int(remote_st.get("updated_at", 0) or 0)
    local_has_users = bool(local_st.get("users"))
    remote_has_users = bool(remote_st.get("users"))

    if remote_has_users and not local_has_users:
        primary, secondary = remote_st, local_st
    elif local_has_users and not remote_has_users:
        primary, secondary = local_st, remote_st
    elif remote_ts >= local_ts:
        primary, secondary = remote_st, local_st
    else:
        primary, secondary = local_st, remote_st

    merged = dict(base)
    merged["red_button_active"] = bool(primary.get("red_button_active", False))
    merged["total_views"] = max(int(local_st.get("total_views", 0) or 0), int(remote_st.get("total_views", 0) or 0))
    merged["updated_at"] = max(local_ts, remote_ts, int(time.time()))
    merged["backup_pinned_msg_id"] = int(
        remote_st.get("backup_pinned_msg_id", 0) or local_st.get("backup_pinned_msg_id", 0) or 0
    )

    if ENV_SECRET_KEY:
        merged["secret_key"] = ENV_SECRET_KEY
    else:
        merged["secret_key"] = (
            (primary.get("secret_key") or "").strip()
            or (secondary.get("secret_key") or "").strip()
            or SECRET_KEY
        )

    merged_users = {}
    all_keys = set((secondary.get("users") or {}).keys()) | set((primary.get("users") or {}).keys())
    max_uid = 1000
    for k in all_keys:
        u_p = (primary.get("users") or {}).get(k)
        u_s = (secondary.get("users") or {}).get(k)
        if u_p and not u_s:
            u = dict(u_p)
        elif u_s and not u_p:
            u = dict(u_s)
        else:
            u = dict(u_p)
            u["uid"] = int(u_p.get("uid") or u_s.get("uid") or 0)
            u["tg_id"] = int(u_p.get("tg_id") or u_s.get("tg_id") or (int(k) if k.isdigit() else 0))
            u["phone"] = (u_p.get("phone") or "").strip() or (u_s.get("phone") or "").strip()
            u["accepted_terms"] = bool(u_p.get("accepted_terms")) or bool(u_s.get("accepted_terms"))
            u["quota"] = max(int(u_p.get("quota", 2) or 0), int(u_s.get("quota", 2) or 0))
            unlocked_set = {int(x) for x in (u_p.get("unlocked_decks") or [])} | {int(x) for x in (u_s.get("unlocked_decks") or [])}
            u["unlocked_decks"] = sorted(unlocked_set)
            # BLOKLANGANLAR HECH QACHON OCHILIB KETMASIN:
            u["blocked"] = bool(u_p.get("blocked")) or bool(u_s.get("blocked"))
            u["promo_locked"] = bool(u_p.get("promo_locked")) or bool(u_s.get("promo_locked"))
            u["promo_fails"] = max(int(u_p.get("promo_fails", 0) or 0), int(u_s.get("promo_fails", 0) or 0))
            u["views"] = max(int(u_p.get("views", 0) or 0), int(u_s.get("views", 0) or 0))
            u["last_active"] = max(int(u_p.get("last_active", 0) or 0), int(u_s.get("last_active", 0) or 0))
            joined_candidates = [x for x in [int(u_p.get("joined_at", 0) or 0), int(u_s.get("joined_at", 0) or 0)] if x > 0]
            u["joined_at"] = min(joined_candidates) if joined_candidates else int(time.time())
        if int(u.get("uid", 0) or 0) > max_uid:
            max_uid = int(u["uid"])
        merged_users[k] = u

    merged["users"] = merged_users
    merged["next_uid"] = max(
        int(local_st.get("next_uid", 1001) or 1001),
        int(remote_st.get("next_uid", 1001) or 1001),
        max_uid + 1
    )

    merged_promos = {}
    all_codes = set((secondary.get("promos") or {}).keys()) | set((primary.get("promos") or {}).keys())
    for code in all_codes:
        p_p = (primary.get("promos") or {}).get(code)
        p_s = (secondary.get("promos") or {}).get(code)
        if p_p and not p_s:
            merged_promos[code] = dict(p_p)
        elif p_s and not p_p:
            merged_promos[code] = dict(p_s)
        else:
            p = dict(p_p)
            used_union = list(dict.fromkeys((p_p.get("used_by") or []) + (p_s.get("used_by") or [])))
            p["used_by"] = used_union
            merged_promos[code] = p
    merged["promos"] = merged_promos

    merged_pending = {}
    all_req_codes = set((secondary.get("pending_requests") or {}).keys()) | set((primary.get("pending_requests") or {}).keys())
    for rc in all_req_codes:
        r_p = (primary.get("pending_requests") or {}).get(rc)
        r_s = (secondary.get("pending_requests") or {}).get(rc)
        if r_p and not r_s:
            merged_pending[rc] = dict(r_p)
        elif r_s and not r_p:
            merged_pending[rc] = dict(r_s)
        else:
            r = dict(r_p)
            r["approved"] = bool(r_p.get("approved")) or bool(r_s.get("approved"))
            merged_pending[rc] = r
    merged["pending_requests"] = merged_pending

    merged_views = {}
    all_vkeys = set((secondary.get("deck_views") or {}).keys()) | set((primary.get("deck_views") or {}).keys())
    for vk in all_vkeys:
        merged_views[vk] = max(
            int((primary.get("deck_views") or {}).get(vk, 0) or 0),
            int((secondary.get("deck_views") or {}).get(vk, 0) or 0),
        )
    merged["deck_views"] = merged_views
    p_free = [int(x) for x in (primary.get("free_decks") or [])]
    s_free = [int(x) for x in (secondary.get("free_decks") or [])]
    merged["free_decks"] = p_free if p_free else s_free
    return merged


def merge_decks_lists(local_decks: list, remote_decks: list) -> list:
    """Darslar ro'yxatini msg_id bo'yicha birlashtiradi (qayta yubormasdan avtomatik tiklash uchun)."""
    by_id = OrderedDict()
    for src_list in (remote_decks or [], local_decks or []):
        if not isinstance(src_list, list):
            continue
        for item in src_list:
            if not isinstance(item, dict):
                continue
            mid = int(item.get("msg_id", 0) or 0)
            if mid <= 0:
                continue
            existing = by_id.get(mid)
            if existing is None or len(item.get("slides") or []) >= len(existing.get("slides") or []):
                by_id[mid] = item
    return list(by_id.values())


def restore_from_backup_payload(payload, pinned_msg_id: int = 0) -> tuple[int, int, int]:
    """
    JSON backup ma'lumotini bot_state.json va decks_meta.json ga tiklaydi.
    Qaytaradi: (users_count, blocked_count, decks_count)
    """
    remote_state = None
    remote_decks = None

    if isinstance(payload, dict):
        if "state" in payload or "decks" in payload:
            remote_state = payload.get("state") if isinstance(payload.get("state"), dict) else None
            remote_decks = payload.get("decks") if isinstance(payload.get("decks"), list) else None
        elif "users" in payload and "promos" in payload:
            remote_state = payload
    elif isinstance(payload, list):
        remote_decks = payload

    if remote_state is not None:
        local_st = load_state()
        merged_st = merge_states(local_st, remote_state)
        if pinned_msg_id > 0:
            merged_st["backup_pinned_msg_id"] = int(pinned_msg_id)
        _sync_secret_key_from_state(merged_st)
        with state_lock:
            _atomic_write_json(STATE_FILE, merged_st)
    else:
        merged_st = load_state()

    if remote_decks is not None:
        with mem_lock:
            merged_decks = merge_decks_lists(list(MEM_DECKS), remote_decks)
            MEM_DECKS.clear()
            MEM_DECKS.extend(merged_decks)
            _atomic_write_json(DECKS_META_FILE, _serialize_decks_unlocked())

    users = merged_st.get("users") or {}
    blocked_cnt = sum(1 for u in users.values() if u.get("blocked"))
    with mem_lock:
        decks_cnt = len(MEM_DECKS)
    return len(users), blocked_cnt, decks_cnt


def restore_from_backup_channel() -> tuple[bool, str]:
    """
    Server ishga tushganda (yoki yangilanish / texnik to'xtatishdan keyin)
    2-kanaldagi (CHANNEL_ID2) qadalgan JSON faylni yuklab olib,
    barcha obunachilar, bloklanganlar, promokodlar va darslarni avtomatik tiklaydi.
    """
    if not CHANNEL_ID2:
        return False, "CHANNEL_ID2 sozlanmagan."

    try:
        chat = bot.get_chat(CHANNEL_ID2)
        pinned = getattr(chat, "pinned_message", None)
        if not pinned or not getattr(pinned, "document", None):
            print("[Restore] 2-kanalda qadalgan backup JSON topilmadi — mavjud ma'lumotlar saqlanadi.")
            return False, "2-kanalda qadalgan JSON backup xabari topilmadi."

        doc = pinned.document
        file_info = bot.get_file(doc.file_id)
        raw_bytes = bot.download_file(file_info.file_path)
        payload = json.loads(raw_bytes.decode("utf-8"))

        pinned_id = int(pinned.message_id)
        backup_status["pinned_msg_id"] = pinned_id
        u_cnt, b_cnt, d_cnt = restore_from_backup_payload(payload, pinned_msg_id=pinned_id)
        backup_status["restored_on_start"] = True
        backup_status["last_error"] = ""
        msg = (
            f"2-kanaldan tiklandi (msg_id={pinned_id}): "
            f"{u_cnt} ta obunachi, {b_cnt} ta bloklangan, {d_cnt} ta dars."
        )
        print(f"[Restore OK] {msg}")
        return True, msg
    except Exception as e:
        backup_status["last_error"] = str(e)
        print(f"[Restore error]: {e}")
        return False, f"Tiklashda xatolik: {e}"


def save_state(st: dict):
    st["updated_at"] = int(time.time())
    if backup_status["pinned_msg_id"] and not st.get("backup_pinned_msg_id"):
        st["backup_pinned_msg_id"] = int(backup_status["pinned_msg_id"])
    _sync_secret_key_from_state(st)
    with state_lock:
        _atomic_write_json(STATE_FILE, st)
    schedule_backup_sync()


def get_or_create_user(tg_user) -> dict:
    st = load_state()
    key = str(tg_user.id)
    now = int(time.time())
    u = st["users"].get(key)
    full_name = f"{tg_user.first_name or ''} {tg_user.last_name or ''}".strip() or "Foydalanuvchi"
    username = tg_user.username or ""

    if u is None:
        uid = int(st.get("next_uid", 1001))
        st["next_uid"] = uid + 1
        initial_quota = 0 if bool(st.get("red_button_active", False)) else 2
        u = {
            "uid": uid,
            "tg_id": tg_user.id,
            "name": full_name,
            "username": username,
            "phone": "",
            "accepted_terms": (tg_user.id == ADMIN_ID),
            "unlocked_decks": [],
            "quota": initial_quota,
            "blocked": False,
            "promo_fails": 0,
            "promo_locked": False,
            "views": 0,
            "last_active": now,
            "joined_at": now
        }
        st["users"][key] = u
        save_state(st)
    else:
        u["name"] = full_name
        u["username"] = username
        u["last_active"] = now
        u.setdefault("promo_fails", 0)
        u.setdefault("promo_locked", False)
        if "accepted_terms" not in u:
            u["accepted_terms"] = bool(u.get("phone")) or (tg_user.id == ADMIN_ID)
        save_state(st)
    return u


def touch_user_activity(tg_id: int):
    """Web oynadan foydalanganda ham foydalanuvchi faolligini yangilab turadi (nofaol deb o'chib ketmasligi uchun)."""
    now = int(time.time())
    st = load_state()
    key = str(tg_id)
    u = st.get("users", {}).get(key)
    if u is None:
        return
    prev = int(u.get("last_active") or 0)
    # Har 10 daqiqada bir marta diskka yozish (ortiqcha I/O va backup bo'lmasligi uchun)
    if now - prev >= 600:
        u["last_active"] = now
        st["updated_at"] = now
        with state_lock:
            _atomic_write_json(STATE_FILE, st)
        schedule_backup_sync()


def find_user_by_uid(uid: int):
    st = load_state()
    for key, u in st["users"].items():
        if int(u.get("uid", 0)) == int(uid):
            return key, u
    return None, None


def make_access_token(tg_id: int) -> str:
    sig = hmac.new(SECRET_KEY.encode("utf-8"), str(tg_id).encode("utf-8"), hashlib.sha256).hexdigest()[:18]
    return f"{tg_id}.{sig}"


def verify_access_token(token: str):
    if not token or "." not in token:
        return None
    parts = token.split(".", 1)
    if not parts[0].isdigit():
        return None
    tg_id = int(parts[0])
    expected = make_access_token(tg_id)
    if hmac.compare_digest(token, expected):
        return tg_id
    return None


def make_deck_link(tg_id: int, msg_id: int, page: int = 0) -> str:
    tok = make_access_token(tg_id)
    return f"{base_web_url()}/deck/{msg_id}?page={page}&t={tok}&tg_id={tg_id}"


# ==================== 2-KANALDAGI NOFAOL OBUNACHILARNI 1 OYDA AVTOMATIK O'CHIRISH ====================

def kick_user_from_second_channel(tg_id: int) -> bool:
    """Foydalanuvchi 2-kanalda (CHANNEL_ID2) obunachi bo'lsa, uni kanaldan chiqarib yuboradi."""
    if not CHANNEL_ID2 or not tg_id or tg_id == ADMIN_ID:
        return False
    try:
        member = bot.get_chat_member(CHANNEL_ID2, int(tg_id))
        status = getattr(member, "status", "")
        if status in ("member", "restricted"):
            bot.ban_chat_member(CHANNEL_ID2, int(tg_id))
            # Qayta qo'shila olishi uchun unban qilib qo'yamiz (kick)
            bot.unban_chat_member(CHANNEL_ID2, int(tg_id), only_if_banned=True)
            return True
    except Exception as e:
        err = str(e).lower()
        if "user not found" not in err and "participant" not in err and "chat not found" not in err:
            print(f"[2-channel kick error tg_id={tg_id}]: {e}")
    return False


def cleanup_inactive_subscribers(notify_admin: bool = False) -> tuple[int, int]:
    """
    1 oy (INACTIVE_DAYS_LIMIT kun) dan beri faol bo'lmagan obunachilarni:
    1) 2-kanaldan (CHANNEL_ID2) chiqarib yuboradi;
    2) bot_state.json bazasidan o'chiradi (bloklanganlar va admin saqlanadi).
    Qaytaradi: (bazadan_ochirilganlar, 2_kanaldan_ochirilganlar)
    """
    st = load_state()
    now = int(time.time())
    cutoff = now - (INACTIVE_DAYS_LIMIT * 86400)

    users = st.get("users", {})
    kept_users = {}
    removed_from_db = 0
    kicked_from_ch2 = 0

    for k, u in users.items():
        u_tg = int(u.get("tg_id", 0))
        last_act = int(u.get("last_active") or u.get("joined_at") or now)

        if u_tg != ADMIN_ID and not u.get("blocked") and last_act < cutoff:
            if kick_user_from_second_channel(u_tg):
                kicked_from_ch2 += 1
            removed_from_db += 1
            continue
        kept_users[k] = u

    if removed_from_db > 0:
        st["users"] = kept_users
        save_state(st)
        print(f"[Inactive cleanup] {removed_from_db} ta nofaol bazadan, {kicked_from_ch2} ta 2-kanaldan o'chirildi.")
        if notify_admin and ADMIN_ID:
            try:
                bot.send_message(
                    ADMIN_ID,
                    f"🧹 **Avtomatik 1 oylik tozalash bajarildi**\n\n"
                    f"• Bazadan o'chirilgan nofaollar ({INACTIVE_DAYS_LIMIT}+ kun): **{removed_from_db} ta**\n"
                    f"• 2-kanaldan chiqarilgan obunachilar: **{kicked_from_ch2} ta**",
                    parse_mode="Markdown"
                )
            except Exception:
                pass

    return removed_from_db, kicked_from_ch2


def inactive_cleanup_loop():
    """Server ishlash davomida 1 oylik nofaol obunachilarni avtomatik tozalab boradi."""
    time.sleep(60)
    while True:
        try:
            cleanup_inactive_subscribers(notify_admin=True)
        except Exception as e:
            print(f"[Inactive cleanup loop error]: {e}")
        time.sleep(INACTIVE_CHECK_INTERVAL)


# ==================== PERSISTENT META & LRU RAM IMAGE MANAGEMENT ====================

def save_decks_meta_unlocked(do_backup: bool = True):
    meta_list = []
    for d in MEM_DECKS:
        meta_list.append({
            "msg_id": int(d.get("msg_id", 0)),
            "file_id": d.get("file_id", ""),
            "media_type": d.get("media_type", ""),
            "title": d.get("title", ""),
            "file_name": d.get("file_name", ""),
            "doc_type": d.get("doc_type", ""),
            "caption": d.get("caption", ""),
            "slides": [
                {
                    "title": s.get("title", "Sahifa"),
                    "image": s.get("image", ""),
                    "caption": s.get("caption", "")
                }
                for s in d.get("slides", [])
            ]
        })
    try:
        with open(DECKS_META_FILE, "w", encoding="utf-8") as f:
            json.dump(meta_list, f, ensure_ascii=False, indent=2)
        if do_backup:
            backup_decks_meta_async()
    except Exception as e:
        print(f"[save_decks_meta error]: {e}")


def load_decks_meta():
    with mem_lock:
        if not os.path.exists(DECKS_META_FILE):
            return
        try:
            with open(DECKS_META_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, list):
                MEM_DECKS.clear()
                for item in data:
                    if isinstance(item, dict) and int(item.get("msg_id", 0)) > 0:
                        MEM_DECKS.append(item)
        except Exception as e:
            print(f"[load_decks_meta error]: {e}")


def load_decks() -> list:
    with mem_lock:
        return list(MEM_DECKS)


def get_deck_by_msg_id(msg_id: int):
    with mem_lock:
        for d in MEM_DECKS:
            if int(d.get("msg_id", 0)) == int(msg_id):
                return d
    return None


def put_mem_image(img: Image.Image, key_base: str) -> str:
    if img.mode not in ("RGB", "RGBA"):
        img = img.convert("RGB")
    max_w = 1320
    if img.width > max_w:
        ratio = max_w / float(img.width)
        new_h = max(1, int(img.height * ratio))
        img = img.resize((max_w, new_h), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    # method=2 sifatni saqlagan holda method=4 ga nisbatan 2-3x tezroq kodlaydi
    img.save(buf, "WEBP", quality=80, method=2)
    key = f"{key_base}.webp"
    with mem_lock:
        if key in MEM_IMAGES:
            MEM_IMAGES.pop(key, None)
        MEM_IMAGES[key] = buf.getvalue()
        while len(MEM_IMAGES) > MAX_RAM_IMAGES:
            MEM_IMAGES.popitem(last=False)
    return key


def get_mem_image_lru(filename: str):
    with mem_lock:
        raw = MEM_IMAGES.get(filename)
        if raw is not None:
            MEM_IMAGES.move_to_end(filename)
        return raw


def _drop_deck_images_unlocked(deck: dict):
    for s in deck.get("slides", []):
        img_key = s.get("image")
        if img_key:
            MEM_IMAGES.pop(img_key, None)


def _cleanup_user_unlocked_msg_id(msg_id: int):
    st = load_state()
    changed = False
    for u in st.get("users", {}).values():
        ul = u.get("unlocked_decks", [])
        if msg_id in ul:
            u["unlocked_decks"] = [x for x in ul if x != msg_id]
            changed = True
    if str(msg_id) in st.get("deck_views", {}):
        st["deck_views"].pop(str(msg_id), None)
        changed = True
    free_list = [int(x) for x in st.get("free_decks", [])]
    if msg_id in free_list:
        st["free_decks"] = [x for x in free_list if x != msg_id]
        changed = True
    if changed:
        save_state(st)


def remove_deck_by_msg_id(msg_id: int) -> str:
    removed_title = ""
    with mem_lock:
        for i, d in enumerate(MEM_DECKS):
            if int(d.get("msg_id", 0)) == int(msg_id):
                removed = MEM_DECKS.pop(i)
                _drop_deck_images_unlocked(removed)
                removed_title = removed.get("title", "")
                save_decks_meta_unlocked(do_backup=True)
                break
    if removed_title:
        _cleanup_user_unlocked_msg_id(int(msg_id))
    return removed_title


def delete_deck_everywhere(msg_id: int) -> tuple[str, bool]:
    """
    Darsni ham 1-kanaldan (CHANNEL_ID1), ham JSON bazadan (decks_meta.json, bot_state.json)
    va server RAM keshidan butunlay o'chiradi.
    Qaytaradi: (removed_title, channel_deleted)
    """
    channel_deleted = False
    if CHANNEL_ID1 and int(msg_id) > 0:
        try:
            bot.delete_message(chat_id=CHANNEL_ID1, message_id=int(msg_id))
            channel_deleted = True
        except Exception as e:
            err = str(e).lower()
            if "message to delete not found" in err or "message_id_invalid" in err:
                channel_deleted = True
            else:
                print(f"[Delete channel msg error msg_id={msg_id}]: {e}")

    removed_title = remove_deck_by_msg_id(int(msg_id))
    return removed_title, channel_deleted


def check_channel_post_exists(msg_id: int):
    """
    Kanaldagi xabar o'chirilgan-o'chirilmaganini ADMIN_ID ga hech qanday fayl/xabar
    yubormasdan tekshiradi.
    """
    if not CHANNEL_ID1 or msg_id <= 0:
        return None
    try:
        bot.edit_message_reply_markup(
            chat_id=CHANNEL_ID1,
            message_id=int(msg_id),
            reply_markup=None
        )
        return True
    except Exception as e:
        err_txt = str(e).lower()
        if "message is not modified" in err_txt:
            return True
        if (
            "message to edit not found" in err_txt
            or "message_id_invalid" in err_txt
            or "message not found" in err_txt
        ):
            return False
        return None


def verify_channel_posts_alive() -> int:
    decks = load_decks()
    if not decks:
        return 0
    removed_cnt = 0
    for d in decks:
        msg_id = int(d.get("msg_id", 0))
        status = check_channel_post_exists(msg_id)
        if status is False:
            if remove_deck_by_msg_id(msg_id):
                removed_cnt += 1
    return removed_cnt


def _is_deck_hydrated(deck: dict) -> bool:
    slides = deck.get("slides", [])
    if not slides:
        return False
    with mem_lock:
        return all(s.get("image") in MEM_IMAGES for s in slides)


def hydrate_deck_images_if_needed(msg_id: int, max_pages_limit: int = 0) -> bool:
    """
    RAM keshda slaydlar bo'lmasa, saqlangan file_id orqali to'g'ridan-to'g'ri yuklab
    sahifalarni tayyorlaydi. Har bir dars uchun alohida lock ishlatiladi va meta
    o'zgarmasa ortiqcha JSON/backup yozilmaydi.
    """
    deck = get_deck_by_msg_id(msg_id)
    if deck is None:
        return False

    if _is_deck_hydrated(deck):
        return True

    lk = get_deck_lock(int(msg_id))
    with lk:
        deck = get_deck_by_msg_id(msg_id)
        if deck is None:
            return False
        if _is_deck_hydrated(deck):
            return True

        file_id = (deck.get("file_id") or "").strip()
        media_type = (deck.get("media_type") or "").strip()
        if not file_id:
            return False

        try:
            file_info = bot.get_file(file_id)
            raw_bytes = bot.download_file(file_info.file_path)
        except Exception as e:
            print(f"[Hydration download error msg_id={msg_id}]: {e}")
            # Faqat yuklash xato berganda post o'chirilgan-o'chirilmaganini tekshiramiz
            status = check_channel_post_exists(msg_id)
            if status is False:
                remove_deck_by_msg_id(msg_id)
            return False

        raw_caption = (deck.get("caption") or "").strip()
        old_slides_count = len(deck.get("slides", []))

        if media_type == "photo" or deck.get("doc_type") == "img":
            try:
                topic_title, note = parse_topic_meta(raw_caption, deck.get("title") or "Kanal rasmlari")
                img = Image.open(io.BytesIO(raw_bytes)).convert("RGB")
                out = put_mem_image(img, f"p_{msg_id}")
                pages = [{"title": note or topic_title, "image": out}]
                add_slides_to_topic(
                    topic_title, pages, msg_id=msg_id,
                    file_name=deck.get("file_name") or topic_title,
                    doc_type="img", raw_caption=raw_caption,
                    file_id=file_id, media_type="photo",
                    save_meta=(old_slides_count != len(pages))
                )
                return True
            except Exception as e:
                print(f"[Hydration photo error]: {e}")
                return False

        fname = deck.get("file_name") or f"file_{msg_id}"
        ext = os.path.splitext(fname)[1].lower()
        doc_type = ext.lstrip(".") or deck.get("doc_type", "")
        file_title = clean_topic_name(os.path.splitext(fname)[0])
        local_doc = os.path.join(TMP_DIR, f"{msg_id}_{fname}")

        try:
            with open(local_doc, "wb") as f:
                f.write(raw_bytes)

            inside_title = extract_topic_from_doc(local_doc, ext)
            fallback_topic = deck.get("title") or file_title or inside_title or "Yangi dars"
            topic_title, _ = parse_topic_meta(raw_caption, fallback_topic)

            prefix = f"d_{msg_id}"
            if ext == ".pdf":
                pages = process_pdf(local_doc, prefix, topic_title)
            elif ext == ".pptx":
                pages = process_pptx(local_doc, prefix, topic_title)
            elif ext == ".docx":
                pages = process_docx(local_doc, prefix, topic_title)
            elif ext == ".xlsx":
                pages = process_xlsx(local_doc, prefix, topic_title)
            else:
                out = render_text_slide_webp(topic_title, f"Fayl: {fname}\nFormat: {ext}", f"{prefix}_info")
                pages = [{"title": fname, "image": out}]

            add_slides_to_topic(
                topic_title, pages, msg_id=msg_id,
                file_name=fname, doc_type=doc_type, raw_caption=raw_caption,
                file_id=file_id, media_type="document",
                save_meta=(old_slides_count != len(pages))
            )
            return True
        except Exception as e:
            print(f"[Hydration doc error]: {e}")
            return False
        finally:
            try:
                if os.path.exists(local_doc):
                    os.remove(local_doc)
            except Exception:
                pass


def preload_latest_decks(max_pages: int = MAX_RAM_IMAGES):
    """
    Server ishga tushishi bilan eng oxirgi darslarning jami `max_pages` (180) sahifasini
    oldindan RAMga yuklab tayyorlab qo'yadi.
    Eng yangi darslar LRU keshning eng yuqorisida turishi uchun tanlangan darslar
    eskisidan yangisiga qarab yuklanadi.
    """
    preload_status["running"] = True
    preload_status["done"] = False
    preload_status["target_pages"] = max_pages

    try:
        decks = load_decks()
        if not decks:
            preload_status["done"] = True
            return

        # Eng oxirgi (yangi) darslardan boshlab saralaymiz
        newest_first = sorted(decks, key=lambda d: int(d.get("msg_id", 0)), reverse=True)

        selected = []
        acc_pages = 0
        for d in newest_first:
            cnt = max(1, len(d.get("slides", [])))
            if selected and acc_pages + cnt > max_pages:
                # Agar hali 180 ga yetmagan bo'lsa, oxirgi sig'adigan darsni ham qo'shamiz
                if acc_pages < max_pages:
                    selected.append(d)
                    acc_pages += cnt
                break
            selected.append(d)
            acc_pages += cnt
            if acc_pages >= max_pages:
                break

        # Eskisidan yangisiga qarab yuklaymiz: shunda eng oxirgi darslar LRU keshda qoladi
        loaded_decks = 0
        for d in reversed(selected):
            mid = int(d.get("msg_id", 0))
            title = d.get("title", f"msg_{mid}")
            ok = hydrate_deck_images_if_needed(mid)
            if ok:
                loaded_decks += 1
                with mem_lock:
                    preload_status["loaded_pages"] = len(MEM_IMAGES)
                preload_status["loaded_decks"] = loaded_decks
                print(f"[Preload] Tayyor: {title} (RAM: {preload_status['loaded_pages']}/{max_pages} bet)")

        with mem_lock:
            preload_status["loaded_pages"] = len(MEM_IMAGES)
        print(
            f"[Preload yakunlandi] Oxirgi {loaded_decks} ta dars — "
            f"{preload_status['loaded_pages']}/{max_pages} sahifa server RAMida tayyor!"
        )
    except Exception as e:
        print(f"[Preload error]: {e}")
    finally:
        preload_status["running"] = False
        preload_status["done"] = True


def channel_sync_loop():
    while True:
        time.sleep(300)
        try:
            verify_channel_posts_alive()
        except Exception as e:
            print(f"[Channel sync loop error]: {e}")


# ==================== IMAGE & FONT HELPERS ====================

def get_font(size: int = 26, bold: bool = False):
    if os.name == "nt":
        candidates = (
            [r"C:\Windows\Fonts\arialbd.ttf", r"C:\Windows\Fonts\calibrib.ttf", r"C:\Windows\Fonts\segoeuib.ttf"]
            if bold else
            [r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\calibri.ttf", r"C:\Windows\Fonts\segoeui.ttf"]
        )
    else:
        candidates = [
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
            if bold else
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
        ]
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size=size)
            except Exception:
                pass
    return ImageFont.load_default()


def wrap_lines(draw: ImageDraw.ImageDraw, text: str, font, max_width: int) -> list:
    result = []
    for paragraph in (text or "").splitlines():
        words = paragraph.split()
        if not words:
            result.append("")
            continue
        current = words[0]
        for w in words[1:]:
            test = f"{current} {w}"
            bbox = draw.textbbox((0, 0), test, font=font)
            if (bbox[2] - bbox[0]) <= max_width:
                current = test
            else:
                result.append(current)
                current = w
        result.append(current)
    return result


def render_text_slide_webp(title: str, body: str, key_base: str, page_num: int = 1, total_pages: int = 1) -> str:
    W, H = 1280, 720
    img = Image.new("RGB", (W, H), color=(248, 250, 252))
    draw = ImageDraw.Draw(img)

    draw.rectangle([0, 0, W, 92], fill=(15, 23, 42))
    title_font = get_font(30, bold=True)
    body_font = get_font(26, bold=False)
    meta_font = get_font(20, bold=True)

    clean_title = (title or "Dars sahifasi")[:65]
    draw.text((32, 28), clean_title, fill=(255, 255, 255), font=title_font)
    draw.text((W - 150, 34), f"{page_num}/{total_pages}", fill=(148, 163, 184), font=meta_font)

    lines = wrap_lines(draw, body or "", body_font, W - 96)
    y = 124
    line_height = 36
    for line in lines:
        if y + line_height > H - 64:
            draw.text((48, y), "... (davomi keyingi sahifada)", fill=(100, 116, 139), font=meta_font)
            break
        draw.text((48, y), line, fill=(30, 41, 59), font=body_font)
        y += line_height

    draw.line([(32, H - 48), (W - 32, H - 48)], fill=(203, 213, 225), width=2)
    draw.text((32, H - 38), "Web Slayd Ko'ruvchi • Avangard", fill=(100, 116, 139), font=meta_font)

    return put_mem_image(img, key_base)


# ==================== ORIGINAL BACKGROUND / DESIGN CONVERTERS ====================

def find_soffice():
    path = shutil.which("soffice") or shutil.which("libreoffice")
    if path:
        return path
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    return None


def convert_office_via_com(file_path: str, pdf_out: str, ext: str) -> bool:
    if os.name != "nt":
        return False
    try:
        import importlib
        pythoncom = importlib.import_module("pythoncom")
        win32_client = importlib.import_module("win32com.client")
    except Exception:
        return False

    abs_in = os.path.abspath(file_path)
    abs_out = os.path.abspath(pdf_out)
    pythoncom.CoInitialize()
    app_obj = None
    doc_obj = None
    try:
        if ext == ".pptx":
            app_obj = win32_client.DispatchEx("PowerPoint.Application")
            doc_obj = app_obj.Presentations.Open(abs_in, WithWindow=False)
            doc_obj.SaveAs(abs_out, 32)
        elif ext == ".docx":
            app_obj = win32_client.DispatchEx("Word.Application")
            app_obj.Visible = False
            doc_obj = app_obj.Documents.Open(abs_in, ReadOnly=True)
            doc_obj.SaveAs(abs_out, FileFormat=17)
        elif ext == ".xlsx":
            app_obj = win32_client.DispatchEx("Excel.Application")
            app_obj.Visible = False
            doc_obj = app_obj.Workbooks.Open(abs_in, ReadOnly=True)
            doc_obj.ExportAsFixedFormat(0, abs_out)
        else:
            return False
        return os.path.exists(abs_out)
    except Exception:
        return False
    finally:
        try:
            if doc_obj is not None:
                doc_obj.Close()
        except Exception:
            pass
        try:
            if app_obj is not None:
                app_obj.Quit()
        except Exception:
            pass
        pythoncom.CoUninitialize()


def convert_to_pdf_native(file_path: str, ext: str, prefix: str) -> str:
    pdf_out = os.path.join(TMP_DIR, f"{prefix}_native.pdf")
    if os.path.exists(pdf_out):
        os.remove(pdf_out)

    soffice = find_soffice()
    if soffice:
        try:
            subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", TMP_DIR, os.path.abspath(file_path)],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=90,
                check=False
            )
            expected = os.path.join(TMP_DIR, os.path.splitext(os.path.basename(file_path))[0] + ".pdf")
            if os.path.exists(expected):
                shutil.move(expected, pdf_out)
                return pdf_out
        except Exception:
            pass

    if convert_office_via_com(file_path, pdf_out, ext):
        return pdf_out

    return ""


def clean_topic_name(raw: str) -> str:
    name = (raw or "").strip()
    for prefix in ("mavzu:", "dars:", "bo'lim:", "bolim:", "topic:"):
        if name.lower().startswith(prefix):
            name = name.split(":", 1)[1].strip()
            break
    return name.replace("_", " ").strip()


def extract_topic_from_doc(file_path: str, ext: str) -> str:
    try:
        if ext == ".pptx" and Presentation is not None:
            prs = Presentation(file_path)
            if prs.slides:
                first_slide = prs.slides[0]
                if first_slide.shapes.title and first_slide.shapes.title.text.strip():
                    return clean_topic_name(first_slide.shapes.title.text.strip().splitlines()[0])
                for shape in first_slide.shapes:
                    if shape.has_text_frame and shape.text_frame.text.strip():
                        return clean_topic_name(shape.text_frame.text.strip().splitlines()[0])
        elif ext == ".docx" and docx is not None:
            d = docx.Document(file_path)
            for p in d.paragraphs:
                t = p.text.strip()
                if t:
                    return clean_topic_name(t)
        elif ext == ".pdf" and fitz is not None:
            doc = fitz.open(file_path)
            if len(doc) > 0:
                lines = [l.strip() for l in doc[0].get_text("text").splitlines() if l.strip()]
                doc.close()
                if lines:
                    return clean_topic_name(lines[0])
            else:
                doc.close()
        elif ext == ".xlsx" and openpyxl is not None:
            wb = openpyxl.load_workbook(file_path, data_only=True)
            if wb.sheetnames:
                ws = wb[wb.sheetnames[0]]
                for r in ws.iter_rows(values_only=True):
                    vals = [str(c).strip() for c in r if c is not None and str(c).strip()]
                    if vals:
                        wb.close()
                        return clean_topic_name(vals[0])
            wb.close()
    except Exception:
        pass
    return ""


def parse_topic_meta(raw_text: str, fallback_topic: str):
    lines = [l.strip() for l in (raw_text or "").splitlines() if l.strip()]
    topic_title = clean_topic_name(fallback_topic) or "Umumiy mavzu"
    note = ""

    if lines:
        first = lines[0].split("|")[0].strip()
        cleaned = clean_topic_name(first)
        if cleaned:
            topic_title = cleaned[:90]
        note = " ".join(lines[1:]).strip()

    return topic_title, note


def add_slides_to_topic(
    topic_title: str,
    new_pages: list,
    msg_id: int = 0,
    file_name: str = "",
    doc_type: str = "",
    raw_caption: str = "",
    file_id: str = "",
    media_type: str = "",
    save_meta: bool = True
):
    with mem_lock:
        target = None
        for d in MEM_DECKS:
            if int(d.get("msg_id", 0)) == int(msg_id) or d.get("title", "").strip().lower() == topic_title.strip().lower():
                target = d
                break

        slides_data = [
            {
                "title": p.get("title", "Sahifa"),
                "image": p["image"],
                "caption": p.get("caption", "")
            }
            for p in new_pages
        ]

        if target is None:
            target = {
                "msg_id": int(msg_id),
                "file_id": file_id,
                "media_type": media_type,
                "title": topic_title,
                "file_name": file_name or topic_title,
                "doc_type": doc_type,
                "caption": raw_caption,
                "slides": slides_data
            }
            MEM_DECKS.append(target)
        else:
            old_msg_id = int(target.get("msg_id", 0))
            if old_msg_id != int(msg_id):
                _drop_deck_images_unlocked(target)
            target["msg_id"] = int(msg_id)
            target["title"] = topic_title
            target["slides"] = slides_data
            if file_id:
                target["file_id"] = file_id
            if media_type:
                target["media_type"] = media_type
            if file_name:
                target["file_name"] = file_name
            if doc_type:
                target["doc_type"] = doc_type
            if raw_caption:
                target["caption"] = raw_caption
            if old_msg_id and old_msg_id != int(msg_id):
                _cleanup_user_unlocked_msg_id(old_msg_id)

        if save_meta:
            save_decks_meta_unlocked(do_backup=True)
        return len(target["slides"])


def process_pdf(file_path: str, prefix: str, topic_title: str) -> list:
    pages = []
    if fitz is None:
        out = render_text_slide_webp(topic_title, "pymupdf (fitz) kutubxonasi o'rnatilmagan.", f"{prefix}_err")
        return [{"title": topic_title, "image": out}]

    doc = fitz.open(file_path)
    total = len(doc)
    for i, page in enumerate(doc):
        pix = page.get_pixmap(dpi=125)
        pil_img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        out = put_mem_image(pil_img, f"{prefix}_p{i+1}")
        pages.append({"title": f"{topic_title} — {i+1}/{total}-bet", "image": out})
    doc.close()
    return pages


def process_pptx(file_path: str, prefix: str, topic_title: str) -> list:
    native_pdf = convert_to_pdf_native(file_path, ".pptx", prefix)
    if native_pdf and fitz is not None:
        pages = process_pdf(native_pdf, prefix, topic_title)
        try:
            os.remove(native_pdf)
        except Exception:
            pass
        return pages

    pages = []
    if Presentation is None:
        out = render_text_slide_webp(topic_title, "python-pptx kutubxonasi o'rnatilmagan.", f"{prefix}_err")
        return [{"title": topic_title, "image": out}]

    prs = Presentation(file_path)
    total = len(prs.slides)
    for idx, slide in enumerate(prs.slides):
        texts = []
        bg_img = None
        for shape in slide.shapes:
            if shape.has_text_frame:
                t = shape.text_frame.text.strip()
                if t:
                    texts.append(t)
            if shape.shape_type == 13 and bg_img is None:
                try:
                    bg_img = Image.open(io.BytesIO(shape.image.blob)).convert("RGB")
                except Exception:
                    pass

        out_base = f"{prefix}_s{idx+1}"
        slide_title = texts[0] if texts else f"{topic_title} — Slayd {idx+1}"
        body_txt = "\n\n".join(texts[1:]) if len(texts) > 1 else ("\n\n".join(texts) if texts else "")

        if bg_img is not None:
            canvas = bg_img.resize((1280, 720))
            if body_txt:
                overlay = Image.new("RGBA", (1280, 720), (15, 23, 42, 165))
                canvas = Image.alpha_composite(canvas.convert("RGBA"), overlay).convert("RGB")
                draw = ImageDraw.Draw(canvas)
                t_font = get_font(32, bold=True)
                b_font = get_font(25, bold=False)
                draw.text((48, 36), slide_title[:60], fill=(255, 255, 255), font=t_font)
                y = 100
                for line in wrap_lines(draw, body_txt, b_font, 1180):
                    if y > 650:
                        break
                    draw.text((48, y), line, fill=(241, 245, 249), font=b_font)
                    y += 34
            out = put_mem_image(canvas, out_base)
        else:
            out = render_text_slide_webp(slide_title, body_txt or "Slayd tasviri", out_base, idx + 1, max(1, total))

        pages.append({"title": f"{slide_title[:45]} ({idx+1}/{max(1, total)})", "image": out})
    return pages


def process_docx(file_path: str, prefix: str, topic_title: str) -> list:
    native_pdf = convert_to_pdf_native(file_path, ".docx", prefix)
    if native_pdf and fitz is not None:
        pages = process_pdf(native_pdf, prefix, topic_title)
        try:
            os.remove(native_pdf)
        except Exception:
            pass
        return pages

    pages = []
    if docx is None:
        out = render_text_slide_webp(topic_title, "python-docx kutubxonasi o'rnatilmagan.", f"{prefix}_err")
        return [{"title": topic_title, "image": out}]

    d = docx.Document(file_path)
    chunks = []
    buf = ""
    for p in d.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        if len(buf) + len(txt) + 2 > 950 and buf:
            chunks.append(buf)
            buf = txt
        else:
            buf = f"{buf}\n\n{txt}" if buf else txt
    if buf:
        chunks.append(buf)
    if not chunks:
        chunks = ["Hujjatda matn topilmadi."]

    total = len(chunks)
    for i, ch in enumerate(chunks):
        out = render_text_slide_webp(f"{topic_title} ({i+1}/{total})", ch, f"{prefix}_doc{i+1}", i + 1, total)
        pages.append({"title": f"{topic_title} — {i+1}/{total}", "image": out})
    return pages


def process_xlsx(file_path: str, prefix: str, topic_title: str) -> list:
    native_pdf = convert_to_pdf_native(file_path, ".xlsx", prefix)
    if native_pdf and fitz is not None:
        pages = process_pdf(native_pdf, prefix, topic_title)
        try:
            os.remove(native_pdf)
        except Exception:
            pass
        return pages

    pages = []
    if openpyxl is None:
        out = render_text_slide_webp(topic_title, "openpyxl kutubxonasi o'rnatilmagan.", f"{prefix}_err")
        return [{"title": topic_title, "image": out}]

    wb = openpyxl.load_workbook(file_path, data_only=True)
    sheets = wb.sheetnames
    total = len(sheets)
    for i, s_name in enumerate(sheets):
        ws = wb[s_name]
        rows_txt = []
        for r in list(ws.iter_rows(values_only=True))[:22]:
            vals = [str(c) if c is not None else "" for c in r]
            if any(vals):
                rows_txt.append(" | ".join(vals[:8]))
        body = "\n".join(rows_txt) if rows_txt else "Bo'sh jadval varag'i."
        out = render_text_slide_webp(f"{topic_title} — {s_name}", body, f"{prefix}_xl{i+1}", i + 1, max(1, total))
        pages.append({"title": f"{s_name} ({i+1}/{max(1, total)})", "image": out})
    wb.close()
    return pages


# ==================== CLIENT-POWERED SPA WEB INTERFACE (INDEXEDDB + CANVAS + ADMIN DELETE) ====================

WEB_UI_CSS = """* { box-sizing: border-box; font-family: system-ui, -apple-system, Segoe UI, Roboto, sans-serif; }
body {
  margin: 0;
  min-height: 100vh;
  color: #f8fafc;
  user-select: none;
  -webkit-user-select: none;
  /* iPhone Liquid Glass / Suvga o'xshash chuqur moviy fon (100% telefon brauzeri chizadi) */
  background-color: #061529;
  background-image:
    radial-gradient(circle at 14% 16%, rgba(56, 189, 248, 0.36) 0%, transparent 42%),
    radial-gradient(circle at 86% 22%, rgba(14, 165, 233, 0.28) 0%, transparent 45%),
    radial-gradient(circle at 50% 84%, rgba(6, 182, 212, 0.26) 0%, transparent 50%),
    radial-gradient(circle at 22% 76%, rgba(37, 99, 235, 0.24) 0%, transparent 45%),
    linear-gradient(145deg, #061529 0%, #0b2545 48%, #09304d 100%);
  background-attachment: fixed;
}
.wrap { max-width: 1120px; margin: 0 auto; padding: 10px 12px; }
@media print {
  body { display: none !important; }
}
h1 { font-size: 17px; margin: 0 0 8px; line-height: 1.25; text-shadow: 0 1px 6px rgba(0, 0, 0, 0.28); }
.sub { color: #bae6fd; font-size: 14px; margin-bottom: 14px; }
.action-bar {
  display: flex; flex-wrap: wrap; align-items: center;
  justify-content: space-between; gap: 6px; margin-bottom: 10px;
}
.btn-group { display: flex; flex-wrap: wrap; gap: 6px; }

/* Barcha tugmalar: eng oxirgi iOS Liquid Glass kabi o'ta shaffof (ko'k emas) */
.web-btn {
  display: inline-flex; align-items: center; justify-content: center; gap: 5px;
  padding: 7px 11px; border-radius: 14px;
  border: 1px solid rgba(255, 255, 255, 0.22);
  background: rgba(255, 255, 255, 0.08);
  backdrop-filter: blur(18px) saturate(160%);
  -webkit-backdrop-filter: blur(18px) saturate(160%);
  box-shadow: inset 0 1px 0.5px rgba(255, 255, 255, 0.34), 0 4px 14px rgba(0, 0, 0, 0.16);
  color: rgba(255, 255, 255, 0.94);
  text-decoration: none;
  font-size: 13px; font-weight: 600; cursor: pointer;
  transition: background .16s, transform .12s, border-color .16s;
}
.web-btn:hover {
  background: rgba(255, 255, 255, 0.15);
  border-color: rgba(255, 255, 255, 0.38);
}
.web-btn:active { transform: scale(0.96); }
.web-btn.primary,
.web-btn.success {
  border-color: rgba(255, 255, 255, 0.26);
  background: rgba(255, 255, 255, 0.10);
}
.web-btn.danger {
  border-color: rgba(252, 165, 165, 0.34);
  background: rgba(255, 255, 255, 0.08);
  color: #fecaca;
}
.web-btn:disabled { opacity: 0.55; cursor: not-allowed; }

/* Darslar kartochkasi: shaffof yashil oynasimon (Glassmorphism) */
.card {
  background: rgba(10, 44, 34, 0.52);
  border: 1px solid rgba(110, 231, 183, 0.26);
  box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.15), 0 12px 32px rgba(2, 6, 23, 0.38);
  backdrop-filter: blur(16px);
  -webkit-backdrop-filter: blur(16px);
  border-radius: 16px;
  padding: 10px 12px;
  margin-bottom: 12px;
}
.lesson-row {
  display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between;
  gap: 12px; padding: 13px 10px;
  border-bottom: 1px solid rgba(110, 231, 183, 0.16);
}
.lesson-row:last-child { border-bottom: none; }
.lesson-right { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }
.topic-link { font-weight: 700; font-size: 17px; color: #f8fafc; text-decoration: none; }
.topic-link:hover { color: #6ee7b7; }
.badge {
  display: inline-block; font-size: 11px; font-weight: 700; padding: 2px 8px;
  border-radius: 6px;
  background: rgba(16, 185, 129, 0.24);
  border: 1px solid rgba(110, 231, 183, 0.35);
  color: #a7f3d0; margin-left: 6px; text-transform: uppercase;
}
.lesson-meta { color: #a7f3d0; opacity: 0.85; font-size: 13px; margin-top: 4px; }
.num-btns { display: flex; flex-wrap: wrap; gap: 7px; }
.num-btn {
  display: inline-flex; align-items: center; justify-content: center;
  min-width: 38px; height: 38px; padding: 0 11px; border-radius: 10px;
  background: rgba(56, 189, 248, 0.24);
  border: 1px solid rgba(125, 211, 252, 0.38);
  color: #f0f9ff; text-decoration: none; font-weight: 700;
  cursor: pointer; transition: background .12s, transform .1s;
}
.num-btn:hover { background: rgba(56, 189, 248, 0.40); }
.num-btn.active {
  background: #16a34a;
  border-color: #22c55e;
  color: #fff;
}
.slide-stage {
  position: relative;
  width: 100%;
  aspect-ratio: 210 / 297;
  max-height: 66vh;
  min-height: 0;
  border-radius: 14px; overflow: hidden;
  border: 1px solid rgba(110, 231, 183, 0.28);
  background: rgba(2, 16, 18, 0.72);
  display: flex; align-items: center; justify-content: center;
  touch-action: none;
  cursor: zoom-in;
}
.slide-stage.zoomed { cursor: grab; }
.slide-stage.dragging { cursor: grabbing; }
.slide-stage.is-fullscreen {
  position: fixed !important;
  inset: 0 !important;
  width: 100vw !important;
  height: 100vh !important;
  height: 100dvh !important;
  aspect-ratio: auto !important;
  max-height: none !important;
  z-index: 9999 !important;
  border-radius: 0 !important;
  border: none !important;
  margin: 0 !important;
  background: #020617 !important;
}
.slide-stage.is-fullscreen .viewer-canvas {
  max-height: 100dvh !important;
  max-width: 100vw !important;
  width: 100% !important;
  height: 100% !important;
}
body.fs-locked {
  overflow: hidden !important;
  overscroll-behavior: none !important;
}
body.fs-locked .card {
  backdrop-filter: none !important;
  -webkit-backdrop-filter: none !important;
  transform: none !important;
}
.fs-topbar {
  position: absolute;
  top: calc(max(var(--tg-safe-area-inset-top, 0px), env(safe-area-inset-top, 0px), 40px) + max(var(--tg-content-safe-area-inset-top, 0px), 56px) + 8px);
  left: 12px; right: 12px;
  z-index: 20;
  display: none;
  align-items: center;
  justify-content: space-between;
  pointer-events: none;
}
.slide-stage.is-fullscreen .fs-topbar,
.slide-stage:fullscreen .fs-topbar {
  display: flex;
}
.fs-badge {
  background: rgba(10, 25, 47, 0.78);
  border: 1px solid rgba(125, 211, 252, 0.35);
  color: #f8fafc;
  font-size: 13px;
  font-weight: 700;
  padding: 6px 12px;
  border-radius: 10px;
  backdrop-filter: blur(8px);
  pointer-events: auto;
}
.fs-close-btn {
  background: rgba(220, 38, 38, 0.92);
  border: 1px solid #ef4444;
  color: #fff;
  font-size: 14px;
  font-weight: 700;
  padding: 7px 14px;
  border-radius: 10px;
  cursor: pointer;
  pointer-events: auto;
}
.fs-close-btn:active { background: #b91c1c; }
.viewer-canvas {
  width: 100%; height: 100%; max-height: 100%; object-fit: contain; display: block;
  pointer-events: none;
  transform-origin: 0 0;
  will-change: transform;
}
.zoom-controls {
  position: absolute;
  bottom: 10px; right: 10px; z-index: 15;
  display: flex; align-items: center; gap: 6px;
  background: rgba(10, 25, 47, 0.72);
  border: 1px solid rgba(125, 211, 252, 0.32);
  padding: 5px 8px; border-radius: 12px;
  backdrop-filter: blur(10px);
  -webkit-backdrop-filter: blur(10px);
}
.zoom-btn {
  background: rgba(56, 189, 248, 0.20); color: #f8fafc;
  border: 1px solid rgba(125, 211, 252, 0.38);
  border-radius: 7px; min-width: 32px; height: 30px; padding: 0 8px;
  font-size: 14px; font-weight: 700; cursor: pointer;
}
.zoom-btn:hover { background: rgba(56, 189, 248, 0.36); }
.zoom-level {
  color: #f472b6; font-size: 12px; font-weight: 700; min-width: 42px; text-align: center;
}
.loader-pill {
  position: absolute;
  top: 10px; right: 10px; z-index: 12;
  background: rgba(10, 25, 47, 0.80);
  border: 1px solid rgba(125, 211, 252, 0.35);
  color: #7dd3fc;
  font-size: 12px; font-weight: 600;
  padding: 4px 10px; border-radius: 999px;
  backdrop-filter: blur(8px);
  display: none;
}
/* Samsung One UI 9 uslubidagi o'ng vertikal sahifa ustuni + 1 raqamli suzuvchi panelcha */
.stage-row {
  display: flex;
  align-items: stretch;
  gap: 8px;
  position: relative;
}
.stage-row .slide-stage {
  flex: 1;
  min-width: 0;
}
.side-rail-wrap {
  flex: 0 0 36px;
  width: 36px;
  position: relative;
  display: flex;
  flex-direction: column;
  align-items: center;
  user-select: none;
}
.side-rail {
  position: absolute;
  inset: 0;
  width: 36px;
  height: 100%;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 4px;
  overflow-y: auto;
  overflow-x: hidden;
  padding: 6px 3px;
  border-radius: 18px;
  background: rgba(255, 255, 255, 0.06);
  border: 1px solid rgba(255, 255, 255, 0.18);
  backdrop-filter: blur(18px) saturate(160%);
  -webkit-backdrop-filter: blur(18px) saturate(160%);
  box-shadow: inset 0 1px 0.5px rgba(255, 255, 255, 0.30);
  scrollbar-width: none;
  -ms-overflow-style: none;
  touch-action: none;
  cursor: ns-resize;
}
.side-rail::-webkit-scrollbar { display: none; }
.side-rail .num-btn {
  flex: 0 0 auto;
  width: 28px;
  min-width: 28px;
  height: 26px;
  padding: 0;
  border-radius: 8px;
  font-size: 12px;
  font-weight: 700;
  background: rgba(255, 255, 255, 0.05);
  border: 1px solid rgba(255, 255, 255, 0.12);
  color: rgba(255, 255, 255, 0.78);
  transition: background .12s, transform .12s, border-color .12s;
}
.side-rail .num-btn.active {
  background: rgba(255, 255, 255, 0.28);
  border-color: rgba(255, 255, 255, 0.65);
  box-shadow: inset 0 1px 1px rgba(255, 255, 255, 0.5), 0 2px 8px rgba(0, 0, 0, 0.22);
  color: #ffffff;
  transform: scale(1.06);
}
/* Raqamlar ustida/yonida kichik 1 raqamni egallaydigan suzuvchi panelcha (One UI scrubber bubble) */
.rail-bubble {
  position: absolute;
  right: 44px;
  top: 0;
  min-width: 40px;
  height: 36px;
  padding: 0 10px;
  border-radius: 14px;
  background: rgba(255, 255, 255, 0.20);
  border: 1px solid rgba(255, 255, 255, 0.55);
  backdrop-filter: blur(20px) saturate(180%);
  -webkit-backdrop-filter: blur(20px) saturate(180%);
  box-shadow: inset 0 1px 1px rgba(255, 255, 255, 0.55), 0 6px 20px rgba(0, 0, 0, 0.30);
  color: #ffffff;
  font-size: 16px;
  font-weight: 800;
  display: flex;
  align-items: center;
  justify-content: center;
  pointer-events: none;
  z-index: 30;
  opacity: 0;
  transform: translateY(-50%) scale(0.82);
  transition: opacity .15s ease, transform .15s cubic-bezier(0.22, 1, 0.36, 1);
}
.rail-bubble.visible {
  opacity: 1;
  transform: translateY(-50%) scale(1);
}

/* Pastki navigatsiya: bir to'g'ri chiziqda, ikki chetda iOS o'ta shaffof aylana tugmalar, o'rtada Boshi/Oxiri */
.nav-bar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  margin-top: 12px;
  flex-wrap: nowrap;
}
.nav-circle {
  flex: 0 0 auto;
  width: 50px;
  height: 50px;
  border-radius: 50%;
  border: 1px solid rgba(255, 255, 255, 0.28);
  background: rgba(255, 255, 255, 0.09);
  backdrop-filter: blur(20px) saturate(170%);
  -webkit-backdrop-filter: blur(20px) saturate(170%);
  box-shadow: inset 0 1px 1px rgba(255, 255, 255, 0.42), 0 6px 18px rgba(0, 0, 0, 0.22);
  color: #ffffff;
  font-size: 24px;
  font-weight: 700;
  line-height: 1;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  cursor: pointer;
  transition: transform .12s, background .16s, border-color .16s;
  position: relative;
  overflow: hidden;
}
.nav-circle:hover {
  background: rgba(255, 255, 255, 0.18);
  border-color: rgba(255, 255, 255, 0.48);
}
.nav-circle:active { transform: scale(0.92); }
.nav-circle:disabled { opacity: 0.30; pointer-events: none; }

.nav-mid {
  flex: 1;
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 8px;
  min-width: 0;
}
.nav-edge-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  height: 38px;
  padding: 0 13px;
  border-radius: 19px;
  border: 1px solid rgba(255, 255, 255, 0.24);
  background: rgba(255, 255, 255, 0.08);
  backdrop-filter: blur(18px) saturate(160%);
  -webkit-backdrop-filter: blur(18px) saturate(160%);
  box-shadow: inset 0 1px 0.5px rgba(255, 255, 255, 0.36), 0 4px 12px rgba(0, 0, 0, 0.16);
  color: rgba(255, 255, 255, 0.94);
  font-size: 13px;
  font-weight: 600;
  cursor: pointer;
  white-space: nowrap;
  position: relative;
  overflow: hidden;
  transition: transform .12s, background .15s;
}
.nav-edge-btn:hover { background: rgba(255, 255, 255, 0.16); }
.nav-edge-btn:active { transform: scale(0.95); }
.nav-edge-btn:disabled { opacity: 0.35; pointer-events: none; }
.alert-box {
  background: rgba(15, 34, 58, 0.65);
  border: 1px solid rgba(239, 68, 68, 0.72);
  backdrop-filter: blur(16px);
  -webkit-backdrop-filter: blur(16px);
  border-radius: 16px;
  padding: 24px; text-align: center; margin-top: 40px;
}
.status-row { display: flex; flex-wrap: wrap; gap: 6px; align-items: center; margin-bottom: 6px; }
.id-pill {
  display: inline-block;
  background: rgba(15, 23, 42, 0.55);
  border: 1px solid rgba(236, 72, 153, 0.55);
  color: #f472b6; font-weight: 700; padding: 4px 10px; border-radius: 8px;
  font-size: 13px;
}
.cache-pill {
  display: inline-block;
  background: rgba(15, 23, 42, 0.55);
  border: 1px solid rgba(110, 231, 183, 0.32);
  color: #4ade80; font-weight: 600; padding: 4px 10px; border-radius: 8px;
  font-size: 12px;
}

/* ===== SUVLI OYNA (LIQUID GLASS RIPPLE & WOBBLE) ANIMATSIYALARI ===== */
.slide-stage::after {
  content: "";
  position: absolute;
  inset: -20%;
  pointer-events: none;
  z-index: 8;
  opacity: 0;
  background: linear-gradient(
    115deg,
    transparent 30%,
    rgba(186, 230, 253, 0.22) 48%,
    rgba(255, 255, 255, 0.34) 50%,
    rgba(56, 189, 248, 0.18) 54%,
    transparent 70%
  );
  transform: translateX(-65%) skewX(-12deg);
}
.slide-stage.liquid-wobble-next .viewer-canvas,
.slide-stage.liquid-wobble-prev .viewer-canvas {
  animation: softCanvasFade 0.18s ease-out;
}
@keyframes softCanvasFade {
  0%   { opacity: 0.78; }
  100% { opacity: 1; }
}
.slide-stage.liquid-zoom-pulse {
  animation: liquidZoomPulse 0.34s cubic-bezier(0.22, 1, 0.36, 1);
}
.slide-stage.liquid-wobble-next::after,
.slide-stage.liquid-wobble-prev::after,
.slide-stage.liquid-zoom-pulse::after {
  animation: liquidSheen 0.46s ease-out;
}
@keyframes liquidWobbleNext {
  0%   { transform: scale(1, 1) translateX(0); }
  25%  { transform: scale(0.985, 1.015) translateX(-8px); }
  55%  { transform: scale(1.01, 0.992) translateX(4px); }
  80%  { transform: scale(0.997, 1.003) translateX(-1px); }
  100% { transform: scale(1, 1) translateX(0); }
}
@keyframes liquidWobblePrev {
  0%   { transform: scale(1, 1) translateX(0); }
  25%  { transform: scale(0.985, 1.015) translateX(8px); }
  55%  { transform: scale(1.01, 0.992) translateX(-4px); }
  80%  { transform: scale(0.997, 1.003) translateX(1px); }
  100% { transform: scale(1, 1) translateX(0); }
}
@keyframes liquidZoomPulse {
  0%   { transform: scale(1, 1); }
  35%  { transform: scale(1.012, 0.99); }
  70%  { transform: scale(0.996, 1.005); }
  100% { transform: scale(1, 1); }
}
@keyframes liquidSheen {
  0%   { opacity: 0; transform: translateX(-65%) skewX(-12deg); }
  35%  { opacity: 0.95; }
  100% { opacity: 0; transform: translateX(65%) skewX(-12deg); }
}
/* ===== HAQIQIY SHAFFOF SUV TO'LQINI (CANVAS REFRACTION + GPU) ===== */
.water-wave-canvas {
  position: absolute;
  inset: 0;
  width: 100%;
  height: 100%;
  pointer-events: none;
  z-index: 10;
  opacity: 0;
  will-change: opacity, transform;
  transition: opacity 0.16s ease-out;
}
.water-wave-canvas.active {
  opacity: 1;
}
.water-ripple {
  position: absolute;
  width: 18px;
  height: 18px;
  margin-left: -9px;
  margin-top: -9px;
  border-radius: 50%;
  pointer-events: none;
  z-index: 18;
  border: 1.5px solid rgba(224, 242, 254, 0.52);
  background: radial-gradient(circle, rgba(255, 255, 255, 0.20) 0%, rgba(186, 230, 253, 0.08) 60%, transparent 80%);
  transform: translate3d(0, 0, 0) scale(0.45);
  opacity: 0.72;
  will-change: transform, opacity;
  animation: waterRippleExpand 0.52s cubic-bezier(0.22, 0.8, 0.25, 1) forwards;
}
@keyframes waterRippleExpand {
  0%   { transform: translate3d(0, 0, 0) scale(0.45); opacity: 0.72; }
  65%  { opacity: 0.30; }
  100% { transform: translate3d(0, 0, 0) scale(4.0); opacity: 0; }
}
.web-btn, .nav-btn, .num-btn {
  position: relative;
  overflow: hidden;
}

"""


WEB_MANIFEST_JSON = """{
  "name": "Avangard Darslar",
  "short_name": "Darslar",
  "start_url": "/",
  "display": "standalone",
  "background_color": "#061529",
  "theme_color": "#0b2545",
  "orientation": "any"
}
"""

WEB_SW_JS = """const SHELL_CACHE = 'wbot-shell-v18w3';
const PAGE_CACHE = 'wbot-pages-v18w3';
const SHELL_ASSETS = [
  '/static/ui_v18w3.css',
  '/static/app_v18w3.js',
  '/manifest.webmanifest'
];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(SHELL_CACHE).then((cache) => cache.addAll(SHELL_ASSETS)).catch(() => {})
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((k) => k !== SHELL_CACHE && k !== PAGE_CACHE)
          .map((k) => caches.delete(k))
      )
    )
  );
  self.clients.claim();
});

self.addEventListener('fetch', (event) => {
  const req = event.request;
  if (req.method !== 'GET') return;
  const url = new URL(req.url);
  if (url.origin !== self.location.origin) return;

  // 1. Statik dizayn va JS fayllari: 100% telefondan (0 KB server yuklamasi)
  if (url.pathname.startsWith('/static/') || url.pathname === '/manifest.webmanifest') {
    event.respondWith(
      caches.match(req).then((cached) => {
        if (cached) return cached;
        return fetch(req).then((resp) => {
          if (resp && resp.ok) {
            const copy = resp.clone();
            caches.open(SHELL_CACHE).then((c) => c.put(req, copy)).catch(() => {});
          }
          return resp;
        });
      })
    );
    return;
  }

  // 2. Dars sahifasi HTMLi: Network-First (har doim yangi token bilan ochiladi, oflaynda keshdan)
  if (url.pathname.startsWith('/deck/')) {
    const cacheKey = new Request(url.origin + url.pathname);
    event.respondWith(
      caches.open(PAGE_CACHE).then((cache) =>
        fetch(req)
          .then((resp) => {
            if (resp && resp.ok && resp.status === 200) {
              cache.put(cacheKey, resp.clone()).catch(() => {});
            } else if (resp && (resp.status === 403 || resp.status === 404)) {
              cache.delete(cacheKey).catch(() => {});
            }
            return resp;
          })
          .catch(() => cache.match(cacheKey))
      )
    );
  }
});
"""

WEB_APP_JS = r"""(function () {
  const CFG = window.__WBOT_CFG__ || {};
  const tg = window.Telegram && window.Telegram.WebApp;

  if (tg) {
    try {
      tg.ready();
      tg.expand();
    } catch (e) {}
  }

  function haptic(style) {
    try {
      if (tg && tg.HapticFeedback && typeof tg.HapticFeedback.impactOccurred === 'function') {
        tg.HapticFeedback.impactOccurred(style || 'light');
      }
    } catch (e) {}
  }

  // ===== 0. PWA SERVICE WORKER + PERSISTENT STORAGE (TELEFON XOTIRASIDA SAQLASH) =====
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('/sw.js', { scope: '/' }).catch(() => {});
  }
  if (navigator.storage && typeof navigator.storage.persist === 'function') {
    navigator.storage.persist().catch(() => {});
  }

  // ===== SUVLI OYNA (WATER-GLASS RIPPLE & WOBBLE) =====
  function spawnWaterRipple(clientX, clientY, container) {
    if (!container) return;
    const rect = container.getBoundingClientRect();
    const x = clientX - rect.left;
    const y = clientY - rect.top;
    const el = document.createElement('span');
    el.className = 'water-ripple';
    el.style.left = x + 'px';
    el.style.top = y + 'px';
    container.appendChild(el);
    setTimeout(() => {
      if (el.parentNode) el.parentNode.removeChild(el);
    }, 650);
  }

  let wobbleTimer = null;
  let lastNavWaveTs = 0;
  let waveRafId = null;
  let waveCanvasEl = null;

  function ensureWaveCanvas(stageEl) {
    if (!stageEl) return null;
    if (!waveCanvasEl) {
      waveCanvasEl = document.createElement('canvas');
      waveCanvasEl.className = 'water-wave-canvas';
      stageEl.appendChild(waveCanvasEl);
    }
    const dpr = Math.min(window.devicePixelRatio || 1, 1.5);
    const w = Math.max(1, stageEl.clientWidth);
    const h = Math.max(1, stageEl.clientHeight);
    const targetW = Math.round(w * dpr);
    const targetH = Math.round(h * dpr);
    if (waveCanvasEl.width !== targetW || waveCanvasEl.height !== targetH) {
      waveCanvasEl.width = targetW;
      waveCanvasEl.height = targetH;
    }
    return waveCanvasEl;
  }

  function runWaterWave(stageEl, dir, sustained) {
    const wc = ensureWaveCanvas(stageEl);
    if (!wc) return;
    const ctx = wc.getContext('2d');
    if (!ctx) return;

    if (waveRafId) {
      cancelAnimationFrame(waveRafId);
      waveRafId = null;
    }

    const w = wc.width;
    const h = wc.height;
    const startTs = performance.now();
    const duration = sustained ? 950 : 580;
    wc.classList.add('active');

    function frame(now) {
      const elapsed = now - startTs;
      const p = Math.min(1, elapsed / duration);
      ctx.clearRect(0, 0, w, h);

      // Qator-qator chiziqlarsiz, faqat yumshoq shaffof suvsifat mavjli o'tish
      const fade = sustained
        ? (p < 0.15 ? p / 0.15 : (p > 0.8 ? (1 - p) / 0.2 : 1))
        : Math.sin(p * Math.PI);

      // Keng shaffof suv pardasi (dir < 0 => o'ngdan chapga, dir > 0 => chapdan o'ngga)
      const bandW = w * 0.62;
      const travel = w + bandW;
      const cx = (dir < 0)
        ? (w + bandW * 0.5 - p * travel)
        : (-bandW * 0.5 + p * travel);

      const grad = ctx.createLinearGradient(cx - bandW * 0.5, 0, cx + bandW * 0.5, 0);
      grad.addColorStop(0.0, 'rgba(125, 211, 252, 0)');
      grad.addColorStop(0.35, 'rgba(186, 230, 253, ' + (0.09 * fade).toFixed(3) + ')');
      grad.addColorStop(0.55, 'rgba(224, 242, 254, ' + (0.14 * fade).toFixed(3) + ')');
      grad.addColorStop(0.8, 'rgba(56, 189, 248, ' + (0.07 * fade).toFixed(3) + ')');
      grad.addColorStop(1.0, 'rgba(125, 211, 252, 0)');

      ctx.save();
      ctx.fillStyle = grad;
      ctx.fillRect(0, 0, w, h);

      // Yumshoq halqasimon suv mavji (kichik amplituda, chiziqsiz)
      const radX = w * (0.28 + p * 0.55);
      const radY = h * (0.22 + p * 0.42);
      const rCenterX = (dir < 0) ? (w * (1 - p * 0.65)) : (w * (p * 0.65));
      const rGrad = ctx.createRadialGradient(rCenterX, h * 0.5, radX * 0.1, rCenterX, h * 0.5, Math.max(radX, radY));
      rGrad.addColorStop(0.0, 'rgba(255, 255, 255, ' + (0.08 * fade).toFixed(3) + ')');
      rGrad.addColorStop(0.65, 'rgba(186, 230, 253, ' + (0.05 * fade).toFixed(3) + ')');
      rGrad.addColorStop(1.0, 'rgba(125, 211, 252, 0)');
      ctx.fillStyle = rGrad;
      ctx.fillRect(0, 0, w, h);
      ctx.restore();

      if (p < 1) {
        waveRafId = requestAnimationFrame(frame);
      } else {
        ctx.clearRect(0, 0, w, h);
        wc.classList.remove('active');
        waveRafId = null;
      }
    }

    waveRafId = requestAnimationFrame(frame);
  }

  function triggerLiquidWobble(stageEl, kind) {
    if (!stageEl) return;
    const now = Date.now();
    const isRapid = (kind === 'next' || kind === 'prev') && (now - lastNavWaveTs < 480);
    lastNavWaveTs = now;

    stageEl.classList.remove('liquid-wobble-next', 'liquid-wobble-prev', 'liquid-zoom-pulse');
    void stageEl.offsetWidth;
    const cls =
      kind === 'next' ? 'liquid-wobble-next' :
      kind === 'prev' ? 'liquid-wobble-prev' :
      'liquid-zoom-pulse';
    stageEl.classList.add(cls);

    if (kind === 'next') {
      runWaterWave(stageEl, -1, isRapid); // O'ngga o'tkazsa -> chapga (o'ngdan chapga) to'lqin
    } else if (kind === 'prev') {
      runWaterWave(stageEl, 1, isRapid);  // Chapga o'tkazsa -> o'ngga (chapdan o'ngga) to'lqin
    }

    if (wobbleTimer) clearTimeout(wobbleTimer);
    wobbleTimer = setTimeout(() => {
      stageEl.classList.remove('liquid-wobble-next', 'liquid-wobble-prev', 'liquid-zoom-pulse');
    }, isRapid ? 980 : 560);
  }

  // Barcha tugmalarga barmoq tekkanda suvli to'lqin effekti
  document.addEventListener('pointerdown', (e) => {
    const btn = e.target.closest('.web-btn, .nav-btn, .num-btn, .nav-circle, .nav-edge-btn');
    if (btn && !btn.disabled) {
      spawnWaterRipple(e.clientX, e.clientY, btn);
      haptic('light');
    }
  }, { passive: true });

  window.closeMiniApp = function () {
    if (tg && typeof tg.close === 'function') {
      tg.close();
    } else {
      window.close();
    }
  };

  let fsPlaceholder = null;

  function restoreStageParent(stage) {
    if (fsPlaceholder && fsPlaceholder.parentNode) {
      fsPlaceholder.parentNode.insertBefore(stage, fsPlaceholder);
      fsPlaceholder.parentNode.removeChild(fsPlaceholder);
      fsPlaceholder = null;
    }
  }

  window.toggleFullscreen = function (forceState) {
    const stage = document.getElementById('slideStage') || document.querySelector('.slide-stage');
    if (!stage) return;
    const isCurrentlyFs = stage.classList.contains('is-fullscreen') || !!document.fullscreenElement;
    const enterFs = (typeof forceState === 'boolean') ? forceState : !isCurrentlyFs;

    if (enterFs) {
      if (stage.parentNode && stage.parentNode !== document.body) {
        fsPlaceholder = document.createComment('fs-stage-placeholder');
        stage.parentNode.insertBefore(fsPlaceholder, stage);
        document.body.appendChild(stage);
      }
      stage.classList.add('is-fullscreen');
      document.body.classList.add('fs-locked');
      if (typeof window.resetZoom === 'function') window.resetZoom();
      try {
        if (tg && typeof tg.requestFullscreen === 'function') tg.requestFullscreen();
        else if (tg && typeof tg.expand === 'function') tg.expand();
      } catch (e) {}
      const reqFs = stage.requestFullscreen || stage.webkitRequestFullscreen;
      if (reqFs && !document.fullscreenElement) {
        try {
          const p = reqFs.call(stage);
          if (p && typeof p.catch === 'function') p.catch(() => {});
        } catch (e) {}
      }
    } else {
      stage.classList.remove('is-fullscreen');
      document.body.classList.remove('fs-locked');
      restoreStageParent(stage);
      if (typeof window.resetZoom === 'function') window.resetZoom();
      try {
        if (tg && typeof tg.exitFullscreen === 'function') tg.exitFullscreen();
      } catch (e) {}
      if (document.fullscreenElement) {
        const exitFs = document.exitFullscreen || document.webkitExitFullscreen;
        if (exitFs) {
          try {
            const p = exitFs.call(document);
            if (p && typeof p.catch === 'function') p.catch(() => {});
          } catch (e) {}
        }
      }
    }
  };

  document.addEventListener('fullscreenchange', () => {
    const stage = document.getElementById('slideStage') || document.querySelector('.slide-stage');
    if (!stage) return;
    if (!document.fullscreenElement && stage.classList.contains('is-fullscreen')) {
      stage.classList.remove('is-fullscreen');
      document.body.classList.remove('fs-locked');
      restoreStageParent(stage);
      if (typeof window.resetZoom === 'function') window.resetZoom();
    }
  });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      const stage = document.querySelector('.slide-stage');
      if (stage && stage.classList.contains('is-fullscreen')) {
        window.toggleFullscreen(false);
      }
    }
  });

  // ===== HOME PAGE (ADMIN DELETE) =====
  if (CFG.mode === 'home') {
    window.deleteDeck = async function (msgId, title, redirectHome, btnEl) {
      if (!confirm('«' + title + '» darsini 1-kanaldan ham, JSON bazadan ham butunlay o\'chirishni tasdiqlaysizmi?')) {
        return;
      }
      if (btnEl) {
        btnEl.disabled = true;
        btnEl.textContent = '⏳ O\'chirilmoqda...';
      }
      try {
        const resp = await fetch('/api/delete_deck/' + msgId + '?t=' + encodeURIComponent(CFG.token || ''), {
          method: 'POST',
          credentials: 'same-origin'
        });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok || !data.ok) {
          alert('❌ O\'chirishda xatolik: ' + (data.error || resp.statusText));
          if (btnEl) {
            btnEl.disabled = false;
            btnEl.textContent = '🗑 O\'chirish';
          }
          return;
        }
        const row = document.getElementById('deck-row-' + msgId);
        if (row) row.remove();
        if (document.querySelectorAll('.lesson-row').length === 0) {
          const card = document.getElementById('decksCard');
          if (card) card.innerHTML = '<p>Hali faol darslar yuklanmagan.</p>';
        }
      } catch (e) {
        alert('❌ Tarmoq xatoligi: ' + e.message);
        if (btnEl) {
          btnEl.disabled = false;
          btnEl.textContent = '🗑 O\'chirish';
        }
      }
    };
    return;
  }

  if (CFG.mode !== 'deck') return;

  // ===== DECK VIEWER MODE =====
  const DECK_TITLE = CFG.deckTitle || '';
  const DECK_MSG_ID = CFG.deckMsgId || 0;
  const SLIDES = CFG.slides || [];
  const TOKEN = CFG.token || '';
  const USER_UID = CFG.userUid || 0;
  let curIdx = CFG.pageIdx || 0;
  const memBlobCache = {};
  const inflight = {};

  // Telefon xotirasida ruxsat etilgan dars holatini saqlash
  try {
    const savedState = JSON.parse(localStorage.getItem('wbot_app_state_v3') || '{}');
    savedState.uid = USER_UID;
    savedState.decks = savedState.decks || {};
    savedState.decks[String(DECK_MSG_ID)] = {
      title: DECK_TITLE,
      total: SLIDES.length,
      ts: Date.now()
    };
    localStorage.setItem('wbot_app_state_v3', JSON.stringify(savedState));
  } catch (e) {}

  window.deleteCurrentDeck = async function () {
    if (!confirm('«' + DECK_TITLE + '» darsini 1-kanaldan ham, JSON bazadan ham butunlay o\'chirishni tasdiqlaysizmi?')) {
      return;
    }
    const btn = document.getElementById('delDeckBtn');
    if (btn) {
      btn.disabled = true;
      btn.textContent = '⏳ O\'chirilmoqda...';
    }
    try {
      const resp = await fetch('/api/delete_deck/' + DECK_MSG_ID + '?t=' + encodeURIComponent(TOKEN), {
        method: 'POST',
        credentials: 'same-origin'
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok || !data.ok) {
        alert('❌ O\'chirishda xatolik: ' + (data.error || resp.statusText));
        if (btn) {
          btn.disabled = false;
          btn.textContent = '🗑 Darsni o\'chirish';
        }
        return;
      }
      alert('✅ Dars 1-kanaldan va JSON bazadan o\'chirildi!');
      window.location.href = '/?t=' + encodeURIComponent(TOKEN);
    } catch (e) {
      alert('❌ Tarmoq xatoligi: ' + e.message);
      if (btn) {
        btn.disabled = false;
        btn.textContent = '🗑 Darsni o\'chirish';
      }
    }
  };

  // ===== 1. TELEFON BRAUZER XOTIRASI (IndexedDB) =====
  const DB_NAME = 'lesson_client_cache_v1';
  const STORE_NAME = 'slides';
  const MAX_PHONE_ITEMS = 180;

  function openPhoneDB() {
    return new Promise((resolve) => {
      if (!window.indexedDB) return resolve(null);
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = (e) => {
        const db = e.target.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          const st = db.createObjectStore(STORE_NAME, { keyPath: 'key' });
          st.createIndex('ts', 'ts', { unique: false });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    });
  }

  async function getFromPhoneDB(key) {
    if (memBlobCache[key]) return memBlobCache[key];
    const db = await openPhoneDB();
    if (!db) return null;
    return new Promise((resolve) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const req = tx.objectStore(STORE_NAME).get(key);
      req.onsuccess = () => {
        const rec = req.result;
        if (rec && rec.blob) {
          memBlobCache[key] = rec.blob;
          resolve(rec.blob);
        } else {
          resolve(null);
        }
      };
      req.onerror = () => resolve(null);
    });
  }

  async function putToPhoneDB(key, blob) {
    memBlobCache[key] = blob;
    const db = await openPhoneDB();
    if (!db) return;
    try {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      store.put({ key: key, blob: blob, ts: Date.now() });
      const countReq = store.count();
      countReq.onsuccess = () => {
        if (countReq.result > MAX_PHONE_ITEMS) {
          const idx = store.index('ts');
          const cur = idx.openCursor();
          let deleted = 0;
          const toDel = countReq.result - MAX_PHONE_ITEMS;
          cur.onsuccess = (ev) => {
            const cursor = ev.target.result;
            if (cursor && deleted < toDel) {
              store.delete(cursor.primaryKey);
              deleted++;
              cursor.continue();
            }
          };
        }
      };
    } catch (e) {}
  }

  function imgUrl(fname) {
    return '/img/' + fname + '?mid=' + encodeURIComponent(DECK_MSG_ID) + (TOKEN ? ('&t=' + encodeURIComponent(TOKEN)) : '');
  }

  async function fetchSlideBlob(idx, updateBadge) {
    if (idx < 0 || idx >= SLIDES.length) return null;
    const fname = SLIDES[idx].image;
    const cacheKey = DECK_MSG_ID + ':' + fname;

    const cached = await getFromPhoneDB(cacheKey);
    if (cached) {
      if (updateBadge) {
        const _csEl = document.getElementById('cacheStatus'); if (_csEl) _csEl.textContent = '⚡ Telefon xotirasidan ochildi (0 KB trafik)';
      }
      return cached;
    }

    if (inflight[cacheKey]) return inflight[cacheKey];

    inflight[cacheKey] = (async () => {
      try {
        const resp = await fetch(imgUrl(fname), { credentials: 'same-origin' });
        if (resp.status === 429) {
          if (updateBadge) {
            const errMsg = await resp.text();
            const _csEl = document.getElementById('cacheStatus'); if (_csEl) _csEl.textContent = '⚠️ ' + (errMsg || 'Kunlik limit tugadi');
          }
          return null;
        }
        if (!resp.ok) {
          if (updateBadge) {
            const stText = resp.status === 403
              ? '⛔ Ruxsat eskirgan — botdan darsni qayta oching'
              : ('⚠️ Sahifa yuklanmadi (xato: ' + resp.status + ')');
            const _csEl = document.getElementById('cacheStatus'); if (_csEl) _csEl.textContent = stText;
          }
          return null;
        }
        const blob = await resp.blob();
        await putToPhoneDB(cacheKey, blob);
        if (updateBadge) {
          const _csEl = document.getElementById('cacheStatus'); if (_csEl) _csEl.textContent = '⚡ Server RAMdan yuklandi va telefon keshiga saqlandi';
        }
        return blob;
      } catch (e) {
        return null;
      } finally {
        delete inflight[cacheKey];
      }
    })();

    return inflight[cacheKey];
  }

  // ===== 2. DOIMIY KO'RINIB TURADIGAN WATERMARK TO'RI =====
  let currentBmp = null;

  function renderCanvasFrame() {
    if (!currentBmp) return;
    const canvas = document.getElementById('slideCanvas');
    if (!canvas) return;
    const ctx = canvas.getContext('2d');
    const imgW = currentBmp.naturalWidth || currentBmp.width || 1280;
    const imgH = currentBmp.naturalHeight || currentBmp.height || 720;

    if (canvas.width !== imgW || canvas.height !== imgH) {
      canvas.width = imgW;
      canvas.height = imgH;
    }
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(currentBmp, 0, 0, imgW, imgH);

    ctx.save();
    const fontSize = Math.max(24, Math.round(canvas.width / 29));
    ctx.font = '800 ' + fontSize + 'px system-ui, -apple-system, Segoe UI, Roboto, sans-serif';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';

    ctx.shadowBlur = 0;
    ctx.shadowColor = 'transparent';
    ctx.fillStyle = 'rgba(236, 72, 153, 0.40)';
    ctx.strokeStyle = 'rgba(255, 255, 255, 0.22)';
    ctx.lineWidth = Math.max(1.5, Math.round(fontSize / 18));

    const stepX = Math.max(230, Math.round(canvas.width / 3.5));
    const stepY = Math.max(165, Math.round(canvas.height / 4.6));
    const label = 'ID:' + USER_UID;

    let rowIdx = 0;
    for (let y = stepY * 0.45; y < canvas.height + stepY * 0.45; y += stepY) {
      const rowShift = (rowIdx % 2 === 1) ? (stepX * 0.5) : 0;
      for (let x = (stepX * 0.35) - stepX + rowShift; x < canvas.width + stepX; x += stepX) {
        ctx.save();
        ctx.translate(x, y);
        ctx.rotate(-22 * Math.PI / 180);
        ctx.strokeText(label, 0, 0);
        ctx.fillText(label, 0, 0);
        ctx.restore();
      }
      rowIdx++;
    }
    ctx.restore();
  }

  function loadBlobAsImage(blob) {
    return new Promise((resolve, reject) => {
      const objUrl = URL.createObjectURL(blob);
      const img = new Image();
      img.onload = () => {
        URL.revokeObjectURL(objUrl);
        resolve(img);
      };
      img.onerror = (err) => {
        URL.revokeObjectURL(objUrl);
        reject(err);
      };
      img.src = objUrl;
    });
  }

  async function drawBlobToCanvas(blob) {
    let drawable = null;
    if (typeof createImageBitmap === 'function') {
      try {
        drawable = await createImageBitmap(blob);
      } catch (e) {
        drawable = null;
      }
    }
    if (!drawable) {
      drawable = await loadBlobAsImage(blob);
    }
    if (currentBmp && typeof currentBmp.close === 'function') {
      try { currentBmp.close(); } catch (e) {}
    }
    currentBmp = drawable;
    renderCanvasFrame();
  }

  const stageEl = document.getElementById('slideStage');
  const canvasEl = document.getElementById('slideCanvas');
  const zoomLevelEl = document.getElementById('zoomLevel');
  const MIN_SCALE = 1;
  const MAX_SCALE = 5;
  let zoomScale = 1;
  let panX = 0;
  let panY = 0;
  let isInitialLoad = true;

  function clampPan() {
    const w = canvasEl.offsetWidth || stageEl.clientWidth;
    const h = canvasEl.offsetHeight || stageEl.clientHeight;
    if (zoomScale <= 1.001) {
      zoomScale = 1;
      panX = 0;
      panY = 0;
      return;
    }
    const minX = w - w * zoomScale;
    const minY = h - h * zoomScale;
    panX = Math.min(0, Math.max(minX, panX));
    panY = Math.min(0, Math.max(minY, panY));
  }

  function applyTransform() {
    clampPan();
    canvasEl.style.transform = 'translate3d(' + panX.toFixed(1) + 'px, ' + panY.toFixed(1) + 'px, 0) scale(' + zoomScale.toFixed(3) + ')';
    if (zoomLevelEl) {
      zoomLevelEl.textContent = Math.round(zoomScale * 100) + '%';
    }
    stageEl.classList.toggle('zoomed', zoomScale > 1.01);
  }

  function zoomAtClientPoint(newScale, clientX, clientY, withRipple) {
    const rect = canvasEl.getBoundingClientRect();
    const baseLeft = rect.left - panX;
    const baseTop = rect.top - panY;
    const clampedScale = Math.min(MAX_SCALE, Math.max(MIN_SCALE, newScale));
    if (clampedScale === zoomScale) return;

    const localX = (clientX - baseLeft - panX) / zoomScale;
    const localY = (clientY - baseTop - panY) / zoomScale;

    zoomScale = clampedScale;
    panX = (clientX - baseLeft) - localX * zoomScale;
    panY = (clientY - baseTop) - localY * zoomScale;
    applyTransform();
    if (withRipple) {
      spawnWaterRipple(clientX, clientY, stageEl);
      triggerLiquidWobble(stageEl, 'zoom');
      haptic('light');
    }
  }

  window.zoomStep = function (delta) {
    const rect = stageEl.getBoundingClientRect();
    zoomAtClientPoint(zoomScale + delta, rect.left + rect.width / 2, rect.top + rect.height / 2, true);
  };

  window.resetZoom = function () {
    zoomScale = 1;
    panX = 0;
    panY = 0;
    applyTransform();
  };

  window.stepPage = function (delta) { window.goPage(curIdx + delta); };

  window.goPage = async function (idx) {
    if (idx < 0 || idx >= SLIDES.length) return;
    const prevIdx = curIdx;
    window.resetZoom();
    curIdx = idx;
    const s = SLIDES[curIdx];
    const loader = document.getElementById('loaderPill');

    if (!isInitialLoad && idx !== prevIdx) {
      triggerLiquidWobble(stageEl, idx > prevIdx ? 'next' : 'prev');
      haptic('light');
    }
    isInitialLoad = false;

    document.getElementById('headTitle').textContent = DECK_TITLE + ' — ' + (curIdx + 1) + ' / ' + SLIDES.length;
    const fsBadge = document.getElementById('fsPageBadge');
    if (fsBadge) fsBadge.textContent = (curIdx + 1) + ' / ' + SLIDES.length;
    document.getElementById('prevBtn').disabled = (curIdx <= 0);
    document.getElementById('nextBtn').disabled = (curIdx >= SLIDES.length - 1);
    const firstBtn = document.getElementById('firstBtn');
    const lastBtn = document.getElementById('lastBtn');
    if (firstBtn) firstBtn.disabled = (curIdx <= 0);
    if (lastBtn) lastBtn.disabled = (curIdx >= SLIDES.length - 1);

    const ribbon = document.getElementById('numBtns');
    const btns = ribbon.children;
    for (let i = 0; i < btns.length; i++) {
      const isAct = (i === curIdx);
      btns[i].classList.toggle('active', isAct);
      if (isAct && typeof btns[i].scrollIntoView === 'function') {
        try { btns[i].scrollIntoView({ behavior: 'smooth', block: 'center', inline: 'nearest' }); } catch (e) {}
      }
    }
    const q = '?page=' + curIdx + (TOKEN ? ('&t=' + encodeURIComponent(TOKEN)) : '');
    history.replaceState(null, '', q);

    loader.style.display = 'block';
    const blob = await fetchSlideBlob(curIdx, true);
    if (blob && curIdx === idx) {
      await drawBlobToCanvas(blob);
    }
    loader.style.display = 'none';

    fetchSlideBlob(curIdx + 1, false);
    fetchSlideBlob(curIdx + 2, false);
    fetchSlideBlob(curIdx + 3, false);
    fetchSlideBlob(curIdx - 1, false);
  };

  window.prefetchAllToPhone = async function () {
    const btn = document.getElementById('prefetchAllBtn');
    btn.disabled = true;
    for (let i = 0; i < SLIDES.length; i++) {
      btn.textContent = '📥 Saqlanmoqda: ' + (i + 1) + '/' + SLIDES.length;
      const ok = await fetchSlideBlob(i, false);
      if (!ok) {
        btn.textContent = '⚠️ Limit (' + i + '/' + SLIDES.length + ')';
        btn.disabled = false;
        return;
      }
    }
    btn.textContent = '✅ Saqlandi';
  };

  // Sichqoncha g'ildiragi bilan zoom
  let wheelWobbleCooldown = 0;
  stageEl.addEventListener('wheel', (e) => {
    e.preventDefault();
    const factor = e.deltaY < 0 ? 1.18 : (1 / 1.18);
    const now = Date.now();
    const doRipple = (now - wheelWobbleCooldown > 280);
    if (doRipple) wheelWobbleCooldown = now;
    zoomAtClientPoint(zoomScale * factor, e.clientX, e.clientY, doRipple);
  }, { passive: false });

  // Desktop double-click zoom
  stageEl.addEventListener('dblclick', (e) => {
    if (e.target.closest('#zoomControls')) return;
    e.preventDefault();
    if (zoomScale > 1.2) {
      window.resetZoom();
      spawnWaterRipple(e.clientX, e.clientY, stageEl);
      triggerLiquidWobble(stageEl, 'zoom');
    } else {
      zoomAtClientPoint(2.6, e.clientX, e.clientY, true);
    }
  });

  // Sichqoncha bilan surish
  let isMouseDragging = false;
  let dragStartX = 0, dragStartY = 0, dragOrigX = 0, dragOrigY = 0;
  stageEl.addEventListener('mousedown', (e) => {
    if (e.target.closest('#zoomControls')) return;
    spawnWaterRipple(e.clientX, e.clientY, stageEl);
    if (zoomScale <= 1.01) return;
    isMouseDragging = true;
    dragStartX = e.clientX;
    dragStartY = e.clientY;
    dragOrigX = panX;
    dragOrigY = panY;
    stageEl.classList.add('dragging');
  });
  window.addEventListener('mousemove', (e) => {
    if (!isMouseDragging) return;
    panX = dragOrigX + (e.clientX - dragStartX);
    panY = dragOrigY + (e.clientY - dragStartY);
    applyTransform();
  });
  window.addEventListener('mouseup', () => {
    if (!isMouseDragging) return;
    isMouseDragging = false;
    stageEl.classList.remove('dragging');
  });

  // Mobil: pinch-to-zoom, pan, double-tap, swipe + suvli oyna to'lqini
  let pinchActive = false;
  let pinchStartDist = 0;
  let pinchStartScale = 1;
  let touchPanActive = false;
  let touchStartX = 0, touchStartY = 0;
  let touchOrigPanX = 0, touchOrigPanY = 0;
  let lastTapTime = 0, lastTapX = 0, lastTapY = 0;
  let touchSwiping = false;

  function touchDistance(t1, t2) {
    return Math.hypot(t2.clientX - t1.clientX, t2.clientY - t1.clientY);
  }

  stageEl.addEventListener('touchstart', (e) => {
    if (e.target.closest('#zoomControls') || e.target.closest('#fsTopbar')) return;
    if (e.touches.length === 2) {
      e.preventDefault();
      pinchActive = true;
      touchPanActive = false;
      touchSwiping = false;
      pinchStartDist = touchDistance(e.touches[0], e.touches[1]) || 1;
      pinchStartScale = zoomScale;
      const midX = (e.touches[0].clientX + e.touches[1].clientX) / 2;
      const midY = (e.touches[0].clientY + e.touches[1].clientY) / 2;
      spawnWaterRipple(midX, midY, stageEl);
    } else if (e.touches.length === 1) {
      const t = e.touches[0];
      spawnWaterRipple(t.clientX, t.clientY, stageEl);
      const now = Date.now();
      if (now - lastTapTime < 300 && Math.hypot(t.clientX - lastTapX, t.clientY - lastTapY) < 40) {
        e.preventDefault();
        if (zoomScale > 1.2) {
          window.resetZoom();
          triggerLiquidWobble(stageEl, 'zoom');
          haptic('light');
        } else {
          zoomAtClientPoint(2.6, t.clientX, t.clientY, true);
        }
        lastTapTime = 0;
        return;
      }
      lastTapTime = now;
      lastTapX = t.clientX;
      lastTapY = t.clientY;

      touchStartX = t.clientX;
      touchStartY = t.clientY;
      touchOrigPanX = panX;
      touchOrigPanY = panY;
      touchPanActive = (zoomScale > 1.01);
      touchSwiping = (zoomScale <= 1.01);
    }
  }, { passive: false });

  stageEl.addEventListener('touchmove', (e) => {
    if (e.target.closest('#zoomControls') || e.target.closest('#fsTopbar')) return;
    if (pinchActive && e.touches.length === 2) {
      e.preventDefault();
      const dist = touchDistance(e.touches[0], e.touches[1]);
      const midX = (e.touches[0].clientX + e.touches[1].clientX) / 2;
      const midY = (e.touches[0].clientY + e.touches[1].clientY) / 2;
      const targetScale = pinchStartScale * (dist / pinchStartDist);
      zoomAtClientPoint(targetScale, midX, midY, false);
    } else if (touchPanActive && e.touches.length === 1) {
      e.preventDefault();
      panX = touchOrigPanX + (e.touches[0].clientX - touchStartX);
      panY = touchOrigPanY + (e.touches[0].clientY - touchStartY);
      applyTransform();
    } else if (touchSwiping && e.touches.length === 1) {
      const dx = e.touches[0].clientX - touchStartX;
      const dy = e.touches[0].clientY - touchStartY;
      if (Math.abs(dx) > 12 && Math.abs(dx) > Math.abs(dy)) {
        e.preventDefault();
      }
    }
  }, { passive: false });

  stageEl.addEventListener('touchend', (e) => {
    if (e.target.closest('#zoomControls') || e.target.closest('#fsTopbar')) return;
    if (pinchActive) {
      if (e.touches.length < 2) {
        pinchActive = false;
        triggerLiquidWobble(stageEl, 'zoom');
        if (zoomScale <= 1.02) window.resetZoom();
      }
      return;
    }
    if (touchPanActive) {
      touchPanActive = false;
      return;
    }
    if (touchSwiping && zoomScale <= 1.01 && e.changedTouches && e.changedTouches.length) {
      touchSwiping = false;
      const dx = e.changedTouches[0].clientX - touchStartX;
      const dy = e.changedTouches[0].clientY - touchStartY;
      if (Math.abs(dx) > 45 && Math.abs(dx) > Math.abs(dy) * 1.15) {
        if (dx < 0) window.goPage(curIdx + 1);
        else window.goPage(curIdx - 1);
      }
    }
    touchSwiping = false;
  }, { passive: true });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'ArrowRight') window.goPage(curIdx + 1);
    if (e.key === 'ArrowLeft') window.goPage(curIdx - 1);
    if (e.key === '+' || e.key === '=') window.zoomStep(0.5);
    if (e.key === '-') window.zoomStep(-0.5);
    if (e.key === '0') window.resetZoom();
  });



  // ===== SAMSUNG ONE UI 9 USLUBIDAGI O'NG VERTIKAL USTUN + 1 RAQAMLI PANELCHA =====
  const sideRail = document.getElementById('numBtns');
  const sideRailWrap = document.getElementById('sideRailWrap');
  const railBubble = document.getElementById('railBubble');
  if (sideRail && sideRailWrap && railBubble) {
    let railDragging = false;
    let bubbleHideTimer = null;
    let lastScrubIdx = -1;

    function showRailBubble(idx, clientY) {
      const wrapRect = sideRailWrap.getBoundingClientRect();
      let relY = clientY - wrapRect.top;
      relY = Math.max(20, Math.min(wrapRect.height - 20, relY));
      railBubble.style.top = relY.toFixed(1) + 'px';
      railBubble.textContent = String(idx + 1);
      railBubble.classList.add('visible');
      if (bubbleHideTimer) clearTimeout(bubbleHideTimer);
    }

    function hideRailBubbleSoon() {
      if (bubbleHideTimer) clearTimeout(bubbleHideTimer);
      bubbleHideTimer = setTimeout(() => {
        railBubble.classList.remove('visible');
      }, 420);
    }

    function scrubToClientY(clientY) {
      if (!SLIDES.length) return;
      const rect = sideRail.getBoundingClientRect();
      const ratio = Math.max(0, Math.min(1, (clientY - rect.top) / Math.max(1, rect.height)));
      const targetIdx = Math.min(SLIDES.length - 1, Math.floor(ratio * SLIDES.length));
      showRailBubble(targetIdx, clientY);
      if (targetIdx !== lastScrubIdx) {
        lastScrubIdx = targetIdx;
        haptic('light');
        if (targetIdx !== curIdx) {
          window.goPage(targetIdx);
        }
      }
    }

    sideRail.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      railDragging = true;
      lastScrubIdx = -1;
      try { sideRail.setPointerCapture(e.pointerId); } catch (err) {}
      const btn = e.target.closest('.num-btn');
      if (btn && btn.dataset && btn.dataset.idx !== undefined) {
        const idx = parseInt(btn.dataset.idx, 10);
        if (!isNaN(idx)) {
          lastScrubIdx = idx;
          showRailBubble(idx, e.clientY);
          if (idx !== curIdx) window.goPage(idx);
          return;
        }
      }
      scrubToClientY(e.clientY);
    });

    sideRail.addEventListener('pointermove', (e) => {
      if (!railDragging) return;
      e.preventDefault();
      scrubToClientY(e.clientY);
    });

    function endRailDrag() {
      if (!railDragging) return;
      railDragging = false;
      hideRailBubbleSoon();
    }
    sideRail.addEventListener('pointerup', endRailDrag);
    sideRail.addEventListener('pointercancel', endRailDrag);
  }

  window.goPage(curIdx);
})();
"""

WEB_TEMPLATE = """<!doctype html>
<html lang="uz">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=3">
  <meta name="theme-color" content="#0b2545">
  <meta name="robots" content="noindex, nofollow, noarchive, noai, noimageai">
  <meta name="apple-mobile-web-app-capable" content="yes">
  <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
  <title>Darslar — Tezkor Sahifa Ko'ruvchi</title>
  <link rel="manifest" href="/manifest.webmanifest">
  <script src="https://telegram.org/js/telegram-web-app.js"></script>
  <link rel="stylesheet" href="/static/ui_v18w3.css">
</head>
<body oncontextmenu="return false;" ondragstart="return false;" onselectstart="return false;">
<div class="wrap" id="appRoot">
  {% if mode == 'denied' %}
    <div class="alert-box">
      <h2>⛔ Kirish cheklangan</h2>
      <p>{{ reason }}</p>
      <p style="color:#94a3b8; font-size:14px;">Telegram botga qaytib, telefon raqamingizni ulashing yoki kerakli darsni tanlang.</p>
      <div style="margin-top:16px;">
        <button type="button" class="web-btn success" onclick="closeMiniApp()">🤖 Botga qaytish</button>
      </div>
    </div>
  {% elif mode == 'home' %}
    <div class="action-bar">
      <div>
        <h1>📚 Darslar</h1>
        <div class="sub" style="margin-bottom:0;">Dars yoki sahifani tanlang</div>
      </div>
      <div class="btn-group">
        <button type="button" class="web-btn" onclick="location.reload()">🔄 Yangilash</button>
        <button type="button" class="web-btn success" onclick="closeMiniApp()">🤖 Botga qaytish</button>
      </div>
    </div>
    <div class="card" id="decksCard">
      {% if decks %}
        {% for d in decks %}
          {% set idx = loop.index0 %}
          {% set count = d.slides|length %}
          <div class="lesson-row" id="deck-row-{{ d.msg_id }}">
            <div>
              <a class="topic-link" href="/deck/{{ d.msg_id }}?page=0&t={{ token }}">
                {{ idx + 1 }}. {{ d.title }}
                {% if d.doc_type %}<span class="badge">{{ d.doc_type }}</span>{% endif %}
              </a>
              <div class="lesson-meta">Sahifalar soni: {{ count }} ta</div>
            </div>
            <div class="lesson-right">
              <div class="num-btns">
                {% for s in d.slides %}
                  <a class="num-btn" href="/deck/{{ d.msg_id }}?page={{ loop.index0 }}&t={{ token }}">{{ loop.index }}</a>
                {% endfor %}
              </div>
              {% if is_admin %}
                <button type="button" class="web-btn danger" onclick="deleteDeck({{ d.msg_id }}, {{ d.title | tojson }}, false, this)">🗑 O'chirish</button>
              {% endif %}
            </div>
          </div>
        {% endfor %}
      {% else %}
        <p>Hali faol darslar yuklanmagan.</p>
      {% endif %}
    </div>
    <script>
      window.__WBOT_CFG__ = { mode: 'home', token: {{ token | tojson }} };
    </script>
  {% else %}
    <div class="action-bar">
      <div class="btn-group">
        {% if token %}
          <a class="web-btn" href="/?t={{ token }}">📚 Darslar</a>
        {% endif %}
        <button type="button" class="web-btn" id="prefetchAllBtn" onclick="prefetchAllToPhone()">📥 Saqlash</button>
        <button type="button" class="web-btn primary" onclick="toggleFullscreen()">⛶ Kattalashtirish</button>
        {% if is_admin %}
          <button type="button" class="web-btn danger" id="delDeckBtn" onclick="deleteCurrentDeck()">🗑 O'chirish</button>
        {% endif %}
        <button type="button" class="web-btn success" onclick="closeMiniApp()">🤖 Botga</button>
      </div>
    </div>
    <div class="card">
      <div class="status-row">
        <div class="id-pill">🛡 ID: {{ user_uid }}</div>
      </div>
      <h1 id="headTitle">{{ deck.title }} — {{ page_idx + 1 }} / {{ total }}</h1>
      <div class="stage-row">
        <div class="slide-stage" id="slideStage">
          <div class="fs-topbar" id="fsTopbar" onclick="event.stopPropagation()" ontouchstart="event.stopPropagation()" ontouchend="event.stopPropagation()">
            <span class="fs-badge" id="fsPageBadge">{{ page_idx + 1 }} / {{ total }}</span>
            <button type="button" class="fs-close-btn" onclick="toggleFullscreen(false)">✕ Yopish</button>
          </div>
          <div class="loader-pill" id="loaderPill">Yuklanmoqda...</div>
          <canvas id="slideCanvas" class="viewer-canvas" aria-hidden="true" tabindex="-1"></canvas>
          <div class="zoom-controls" id="zoomControls" onclick="event.stopPropagation()" ontouchstart="event.stopPropagation()" ontouchend="event.stopPropagation()">
            <button type="button" class="zoom-btn" onclick="zoomStep(-0.5)" title="Uzoqlashtirish">➖</button>
            <span class="zoom-level" id="zoomLevel">100%</span>
            <button type="button" class="zoom-btn" onclick="zoomStep(0.5)" title="Yaqinlashtirish">➕</button>
            <button type="button" class="zoom-btn" onclick="resetZoom()" title="Asl o'lcham">1:1</button>
          </div>
        </div>
        <div class="side-rail-wrap" id="sideRailWrap">
          <div class="rail-bubble" id="railBubble">{{ page_idx + 1 }}</div>
          <div class="side-rail" id="numBtns" aria-label="Sahifa raqamlari">
            {% for s in deck.slides %}
              <button type="button" class="num-btn {% if loop.index0 == page_idx %}active{% endif %}" data-idx="{{ loop.index0 }}" onclick="goPage({{ loop.index0 }})">{{ loop.index }}</button>
            {% endfor %}
          </div>
        </div>
      </div>
      <div class="nav-bar">
        <button type="button" id="prevBtn" class="nav-circle" onclick="stepPage(-1)" aria-label="Oldingi">‹</button>
        <div class="nav-mid">
          <button type="button" id="firstBtn" class="nav-edge-btn" onclick="goPage(0)">⏮ Boshi</button>
          <button type="button" id="lastBtn" class="nav-edge-btn" onclick="goPage({{ total - 1 }})">Oxiri ⏭</button>
        </div>
        <button type="button" id="nextBtn" class="nav-circle" onclick="stepPage(1)" aria-label="Keyingi">›</button>
      </div>
    </div>
    <script>
      window.__WBOT_CFG__ = {
        mode: 'deck',
        deckTitle: {{ deck.title | tojson }},
        deckMsgId: {{ deck.msg_id | tojson }},
        slides: {{ deck.slides | tojson }},
        token: {{ token | tojson }},
        userUid: {{ user_uid | tojson }},
        pageIdx: {{ page_idx }}
      };
    </script>
  {% endif %}
</div>
<script src="/static/app_v18w3.js"></script>
</body>
</html>
"""


def prompt_phone_on_tg(tg_id: int, reason_text: str = ""):
    if not tg_id or tg_id <= 0:
        return
    now = int(time.time())
    with phone_prompt_lock:
        prev = last_phone_prompt.get(tg_id, 0)
        if now - prev < 15:
            return
        last_phone_prompt[tg_id] = now

    try:
        st = load_state()
        u = st.get("users", {}).get(str(tg_id))
        if u and u.get("blocked") and tg_id != ADMIN_ID:
            bot.send_message(
                tg_id,
                f"⛔ Sizning akkauntingiz (ID: `{u.get('uid', '')}`) bloklangan.",
                parse_mode="Markdown"
            )
            return

        msg = (
            "🔐 **Veb-sahifani ochish uchun avtorizatsiya talab etiladi!**\n\n"
            + (f"⚠️ _{esc_md(reason_text)}_\n\n" if reason_text else "")
            + "Iltimos, pastdagi tugma orqali **telefon raqamingizni ulashing** — shundan so‘ng darslarni ochishingiz mumkin bo‘ladi:"
        )
        bot.send_message(tg_id, msg, reply_markup=phone_request_kb(), parse_mode="Markdown")
    except Exception as e:
        print(f"[Prompt phone error]: {e}")


def authorize_web_user(token: str, tg_id_hint: int = 0):
    tg_id = verify_access_token(token)
    target_tg_id = tg_id if tg_id is not None else (int(tg_id_hint) if int(tg_id_hint or 0) > 0 else 0)

    if tg_id is None:
        if target_tg_id > 0:
            prompt_phone_on_tg(target_tg_id, "Havola eskirgan yoki tasdiqlanmagan.")
        return None, "Avtorizatsiya talab qilinadi. Telegram botga qaytib /start bosing va telefon raqamingizni ulashing."

    st = load_state()
    u = st["users"].get(str(tg_id))
    if u is None:
        prompt_phone_on_tg(tg_id, "Siz hali ro'yxatdan o'tmagansiz.")
        return None, "Foydalanuvchi topilmadi. Botda /start bosib telefon raqamingizni ulashing."

    if u.get("blocked") and tg_id != ADMIN_ID:
        return None, "Sizning akkauntingiz xavfsizlik qoidalarini buzganlik sababli bloklangan."

    if not u.get("accepted_terms") and tg_id != ADMIN_ID:
        return None, "Foydalanish shartlari (oferta) hali tasdiqlanmagan. Botga qaytib shartlarni qabul qiling."

    if not u.get("phone") and tg_id != ADMIN_ID:
        prompt_phone_on_tg(tg_id, "Telefon raqamingiz ulashilmagan.")
        return None, "Telefon raqam ulashilmagan. Telegram botda raqamingizni ulashing."

    touch_user_activity(tg_id)
    return u, ""


@app.route("/static/ui_v18w3.css")
def web_ui_css():
    etag = '"wbot-ui-v18w3"'
    if request.headers.get("If-None-Match") == etag:
        return Response(status=304)
    resp = Response(WEB_UI_CSS, mimetype="text/css; charset=utf-8")
    resp.headers["Cache-Control"] = "public, max-age=31536000, immutable"
    resp.headers["ETag"] = etag
    return resp


@app.route("/static/app_v18w3.js")
def web_app_js():
    etag = '"wbot-app-v18w3"'
    if request.headers.get("If-None-Match") == etag:
        return Response(status=304)
    resp = Response(WEB_APP_JS, mimetype="application/javascript; charset=utf-8")
    resp.headers["Cache-Control"] = "public, max-age=31536000, immutable"
    resp.headers["ETag"] = etag
    return resp


@app.route("/sw.js")
def web_sw_js():
    resp = Response(WEB_SW_JS, mimetype="application/javascript; charset=utf-8")
    resp.headers["Cache-Control"] = "no-cache"
    resp.headers["Service-Worker-Allowed"] = "/"
    return resp


@app.route("/manifest.webmanifest")
def web_manifest():
    resp = Response(WEB_MANIFEST_JSON, mimetype="application/manifest+json; charset=utf-8")
    resp.headers["Cache-Control"] = "public, max-age=86400"
    return resp


@app.route("/")
def web_home():
    token = request.args.get("t", "")
    try:
        tg_hint_int = int(request.args.get("tg_id", "0"))
    except ValueError:
        tg_hint_int = 0

    u, err = authorize_web_user(token, tg_hint_int)
    if u is None:
        return render_template_string(WEB_TEMPLATE, mode="denied", reason=err), 403
    decks = load_decks()
    return render_template_string(
        WEB_TEMPLATE,
        mode="home",
        decks=decks,
        token=token,
        is_admin=(int(u["tg_id"]) == ADMIN_ID)
    )


@app.route("/health")
def web_health():
    with mem_lock:
        ram_imgs = len(MEM_IMAGES)
    return jsonify({
        "status": "ok",
        "decks": len(load_decks()),
        "ram_cached_slides": ram_imgs,
        "max_ram_slides": MAX_RAM_IMAGES,
        "preload": preload_status,
        "daily_img_limit": DAILY_IMG_LIMIT
    })


@app.route("/api/delete_deck/<int:msg_id>", methods=["POST"])
def api_delete_deck(msg_id: int):
    token = request.args.get("t", "")
    u, err = authorize_web_user(token)
    if u is None:
        return jsonify({"ok": False, "error": err or "Forbidden"}), 403
    if int(u["tg_id"]) != ADMIN_ID:
        return jsonify({"ok": False, "error": "Faqat admin dars o'chira oladi."}), 403

    deck = get_deck_by_msg_id(msg_id)
    if deck is None:
        return jsonify({"ok": False, "error": "Dars topilmadi."}), 404

    removed_title, channel_deleted = delete_deck_everywhere(msg_id)
    if not removed_title:
        return jsonify({"ok": False, "error": "Darsni o'chirishda xatolik."}), 500

    return jsonify({
        "ok": True,
        "msg_id": msg_id,
        "title": removed_title,
        "channel_deleted": channel_deleted
    })


@app.route("/deck/<int:msg_id>")
def web_deck(msg_id: int):
    token = request.args.get("t", "")
    try:
        tg_hint_int = int(request.args.get("tg_id", "0"))
    except ValueError:
        tg_hint_int = 0

    u, err = authorize_web_user(token, tg_hint_int)
    if u is None:
        return render_template_string(WEB_TEMPLATE, mode="denied", reason=err), 403

    deck = get_deck_by_msg_id(msg_id)
    if deck is None:
        return render_template_string(
            WEB_TEMPLATE,
            mode="denied",
            reason="Bu dars kanaldan o'chirilgan yoki topilmadi."
        ), 404

    tg_id = int(u["tg_id"])
    unlocked = [int(x) for x in u.get("unlocked_decks", [])]
    if tg_id != ADMIN_ID:
        if is_red_dot_active() and not u.get("has_promo") and int(u.get("quota", 2)) <= 2:
            return render_template_string(
                WEB_TEMPLATE,
                mode="denied",
                reason="🔴 Qizil tugma yoqilgan! Darslarni ko'rish uchun Telegram botda promo-kod kiriting."
            ), 403
        if int(msg_id) not in unlocked:
            return render_template_string(
                WEB_TEMPLATE,
                mode="denied",
                reason="Bu dars hali ochilmagan. Telegram bot menyusidan darsni oching yoki promo-kod kiriting."
            ), 403

    # Agar dars hali RAMda bo'lmasa, HTMLni darhol qaytarib, fonda yuklashni boshlaymiz
    # (oxirgi 180 sahifa esa allaqachon RAMda tayyor bo'ladi!)
    if not _is_deck_hydrated(deck):
        threading.Thread(target=hydrate_deck_images_if_needed, args=(msg_id,), daemon=True).start()

    slides = deck.get("slides", [])
    if not slides:
        # Agar slaydlar ro'yxati ham bo'sh bo'lsa, sinxron yuklab olamiz
        if not hydrate_deck_images_if_needed(msg_id):
            return render_template_string(
                WEB_TEMPLATE,
                mode="denied",
                reason="Bu dars kanaldan o'chirilgani sababli ro'yxatdan olib tashlandi."
            ), 404
        deck = get_deck_by_msg_id(msg_id)
        if deck is None or not deck.get("slides"):
            return redirect(url_for("web_home", t=token))
        slides = deck.get("slides", [])

    try:
        page_idx = int(request.args.get("page", "0"))
    except ValueError:
        page_idx = 0
    page_idx = max(0, min(page_idx, len(slides) - 1))

    return render_template_string(
        WEB_TEMPLATE,
        mode="deck",
        deck=deck,
        deck_idx=msg_id,
        slide=slides[page_idx],
        page_idx=page_idx,
        total=len(slides),
        user_uid=u.get("uid", 0),
        token=token,
        is_admin=(tg_id == ADMIN_ID)
    )


@app.route("/img/<path:filename>")
def web_img(filename: str):
    token = request.args.get("t", "")
    u, err = authorize_web_user(token)
    if u is None:
        return "Forbidden", 403

    allowed, limit_reason = check_img_rate_limit(int(u["tg_id"]))
    if not allowed:
        return limit_reason, 429

    raw = get_mem_image_lru(filename)

    if not raw:
        try:
            mid = int(request.args.get("mid", "0"))
        except ValueError:
            mid = 0
        if mid > 0 and hydrate_deck_images_if_needed(mid):
            raw = get_mem_image_lru(filename)

    if not raw:
        return "Not found", 404
    resp = Response(raw, mimetype="image/webp")
    resp.headers["Cache-Control"] = "private, max-age=86400"
    resp.headers["X-Robots-Tag"] = "noindex, nofollow, noai, noimageai"
    return resp


def run_web():
    app.run(host="0.0.0.0", port=WEB_PORT, debug=False, use_reloader=False, threaded=True)


# ==================== WATERMARK ID DETECTION (OCR / PATTERN) ====================

def detect_uid_from_image(image_bytes: bytes) -> list:
    found = set()
    try:
        img = Image.open(io.BytesIO(image_bytes)).convert("RGB")
        try:
            import pytesseract
            gray = img.convert("L")
            txt = pytesseract.image_to_string(gray, config="--psm 6")
            for m in re.findall(r"ID\s*[:\-]?\s*(\d{4,9})", txt, flags=re.IGNORECASE):
                found.add(int(m))
        except Exception:
            pass
    except Exception:
        pass
    return sorted(found)


# ==================== TELEGRAM BOT KEYBOARDS ====================

def doc_icon(doc_type: str) -> str:
    t = (doc_type or "").lower()
    if t == "pdf":
        return "📕"
    if t in ("doc", "docx"):
        return "📘"
    if t in ("xls", "xlsx"):
        return "📗"
    if t in ("ppt", "pptx"):
        return "📙"
    return "📄"


def phone_request_kb() -> ReplyKeyboardMarkup:
    kb = ReplyKeyboardMarkup(resize_keyboard=True, one_time_keyboard=True)
    kb.add(KeyboardButton("📱 Telefon raqamni ulashish", request_contact=True))
    return kb


def is_red_dot_active() -> bool:
    st = load_state()
    return bool(st.get("red_button_active", False))


def toggle_red_dot() -> bool:
    st = load_state()
    new_val = not bool(st.get("red_button_active", False))
    st["red_button_active"] = new_val
    save_state(st)
    return new_val


def _red_dot_label(active: bool = None) -> str:
    if active is None:
        active = is_red_dot_active()
    return "🔴 Qizil tugma: YONIQ" if active else "🔴 Qizil tugma: O'CHIQ"


def admin_reply_kb() -> ReplyKeyboardMarkup:
    kb = ReplyKeyboardMarkup(resize_keyboard=True)
    kb.row(KeyboardButton("📚 Darslar"), KeyboardButton("🎟 Promo kod to'g'rilash"))
    kb.row(KeyboardButton("🎁 Bepul darslar"), KeyboardButton("🎫 Faol promokodlar"))
    kb.row(KeyboardButton("📊 Statistika"), KeyboardButton("🔥 Eng ko'p o'qilganlar"))
    kb.row(KeyboardButton("👥 Faollar"), KeyboardButton("🔄 Reset statistika"))
    kb.row(KeyboardButton(_red_dot_label()), KeyboardButton("🔍 ID tekshirish va bloklash"))
    return kb


def user_reply_kb() -> ReplyKeyboardMarkup:
    kb = ReplyKeyboardMarkup(resize_keyboard=True)
    kb.row(KeyboardButton("📚 Darslar"), KeyboardButton("🎟 Promo kod kiritish"))
    kb.row(KeyboardButton("👤 Mening ID va limitim"))
    return kb


def lessons_inline_kb(u: dict) -> InlineKeyboardMarkup:
    decks = load_decks()
    kb = InlineKeyboardMarkup(row_width=1)
    tg_id = int(u["tg_id"])
    unlocked = {int(x) for x in u.get("unlocked_decks", [])}
    is_admin_u = (tg_id == ADMIN_ID)
    st = load_state()
    free_set = {int(x) for x in st.get("free_decks", [])}
    red_on = bool(st.get("red_button_active", False))

    for idx, d in enumerate(decks):
        msg_id = int(d.get("msg_id", 0))
        dtype = d.get("doc_type", "")
        icon = doc_icon(dtype)
        tag = f" [{dtype.upper()}]" if dtype else ""
        cnt = len(d.get("slides", []))

        if is_admin_u or msg_id in unlocked:
            kb.add(
                InlineKeyboardButton(
                    f"✅ {icon} {idx + 1}. {d['title']}{tag} ({cnt} bet)",
                    web_app=WebAppInfo(url=make_deck_link(tg_id, msg_id, 0))
                )
            )
        else:
            lock_icon = "🎁" if (msg_id in free_set and not red_on) else "🔒"
            kb.add(
                InlineKeyboardButton(
                    f"{lock_icon} {icon} {idx + 1}. {d['title']}{tag} ({cnt} bet)",
                    callback_data=f"unlock_deck:{msg_id}"
                )
            )

    kb.add(InlineKeyboardButton("🎟 Promo kod kiritish", callback_data="enter_promo"))
    return kb


def send_lessons_menu(chat_id: int, u: dict):
    # Sinxron verify_channel_posts_alive() olib tashlandi — fon sikli bajaradi, menyu darhol ochiladi
    decks = load_decks()
    active_ids = {int(d.get("msg_id", 0)) for d in decks}
    quota = int(u.get("quota", 2))
    unlocked_cnt = len([x for x in u.get("unlocked_decks", []) if int(x) in active_ids])
    remain = max(0, quota - unlocked_cnt)
    uid = u.get("uid", 0)
    red_on = is_red_dot_active()

    if not decks:
        bot.send_message(
            chat_id,
            f"🆔 Sizning ID: `{uid}`\n📚 Hozircha kanalda faol darslar mavjud emas.",
            parse_mode="Markdown"
        )
        return

    if int(u["tg_id"]) == ADMIN_ID:
        red_txt = "YONIQ 🔴" if red_on else "O'CHIQ ⚪"
        header = f"👑 **Admin panel • Darslar ro'yxati**\n🆔 ID: `{uid}` | Qizil tugma: **{red_txt}** | Barcha darslar ochiq:"
    elif red_on and quota <= 2:
        header = (
            f"🔴 **Qizil tugma faol!**\n"
            f"🆔 Sizning ID: `{uid}`\n"
            f"Hozircha promokodsiz dars ochish va ko'rish vaqtincha yopiq.\n"
            f"Darslarni ochish uchun **🎟 Promo kod kiritish** tugmasini bosing:"
        )
    else:
        header = (
            f"📚 **Darslar ro'yxati**\n"
            f"🆔 Sizning ID: `{uid}`\n"
            f"🔓 Ochilgan darslar: **{unlocked_cnt} / {quota}** (yana **{remain}** ta dars ochish mumkin)\n\n"
            f"Kerakli darsni tanlang:"
        )

    bot.send_message(
        chat_id,
        header,
        reply_markup=lessons_inline_kb(u),
        parse_mode="Markdown"
    )


def send_oferta_prompt(chat_id: int, u: dict):
    kb = InlineKeyboardMarkup(row_width=1)
    kb.add(InlineKeyboardButton("✅ Shartlarni o'qidim va qabul qilaman", callback_data="accept_oferta"))
    text = (
        f"📜 **FOYDALANISH SHARTLARI VA OGOHLANTIRISH (OFERTA)**\n\n"
        f"👋 Assalomu alaykum, **{esc_md(u['name'])}**!\n"
        f"🆔 Sizning shaxsiy ID: `{u['uid']}`\n\n"
        f"Botdan foydalanishdan oldin quyidagi qoidalar bilan tanishib chiqing:\n\n"
        f"1️⃣ **Kunlik sahifa limiti:** Har bir foydalanuvchi 24 soat ichida ko'pi bilan **{DAILY_IMG_LIMIT} ta sahifa** yuklay oladi.\n"
        f"2️⃣ **Tezkor ishlash va kesh:** O'qilgan sahifalar telefoningiz xotirasiga avtomatik saqlanadi — keyingi safar internet sarflamasdan **juda tez** ochiladi va kunlik limitdan olmaydi. Dars ichidagi *«📥 Telefon keshiga saqlash»* tugmasi ham tezlikni oshiradi.\n"
        f"3️⃣ **Shaxsiy ID Watermark va mualliflik himoyasi:** Har bir sahifa ustiga sizning shaxsiy raqamingiz (`ID:{u['uid']}`) tushirilgan. Sahifalarni rasmga (skrinshot) olib tarqatish yoki boshqalarga yuborish aniqlansa, akkauntingiz **umrbod bloklanadi**.\n"
        f"4️⃣ **Promo-kod orqali darslarni ochish:** Qo'shimcha darslarni ochish uchun **🎟 Promo kod kiritish** bo'limidan kerakli darslarni tanlab, berilgan maxsus kodni adminga yuboring. To'lov tasdiqlangach, admin ushbu kodni faollashtirib beradi.\n\n"
        f"Davom etish uchun pastdagi tugmani bosing:"
    )
    bot.send_message(chat_id, text, reply_markup=kb, parse_mode="Markdown")


def ensure_registered(message) -> dict | None:
    u = get_or_create_user(message.from_user)
    if u.get("blocked") and message.from_user.id != ADMIN_ID:
        bot.send_message(
            message.chat.id,
            f"⛔ Sizning akkauntingiz (ID: `{u['uid']}`) xavfsizlik qoidalarini buzgani uchun bloklangan.",
            parse_mode="Markdown"
        )
        return None

    if not u.get("accepted_terms") and message.from_user.id != ADMIN_ID:
        send_oferta_prompt(message.chat.id, u)
        return None

    if not u.get("phone") and message.from_user.id != ADMIN_ID:
        bot.send_message(
            message.chat.id,
            f"📱 **Ro'yxatdan o'tishni yakunlash**\n"
            f"🆔 Sizga berilgan shaxsiy ID: `{u['uid']}`\n\n"
            "Botdan foydalanish va 2 ta bepul darsni ochish uchun pastdagi tugma orqali **telefon raqamingizni ulashing**:",
            reply_markup=phone_request_kb(),
            parse_mode="Markdown"
        )
        return None
    return u


# ==================== CONTACT REGISTRATION ====================

@bot.message_handler(content_types=["contact"])
def on_contact_shared(message):
    contact = message.contact
    if contact is None or contact.user_id != message.from_user.id:
        bot.send_message(
            message.chat.id,
            "⚠️ Iltimos, faqat o'zingizning Telegram raqamingizni tugma orqali ulashing.",
            reply_markup=phone_request_kb()
        )
        return

    u = get_or_create_user(message.from_user)
    st = load_state()
    key = str(message.from_user.id)
    phone = contact.phone_number
    if not phone.startswith("+"):
        phone = "+" + phone
    st["users"][key]["phone"] = phone
    st["users"][key]["accepted_terms"] = True
    st["users"][key]["last_active"] = int(time.time())
    save_state(st)

    u = st["users"][key]
    kb = admin_reply_kb() if message.from_user.id == ADMIN_ID else user_reply_kb()
    bot.send_message(
        message.chat.id,
        f"✅ **Ro'yxatdan o'tish tasdiqlandi!**\n"
        f"🆔 Shaxsiy ID: `{u['uid']}`\n"
        f"📱 Telefon: `{phone}`\n"
        + ("🔴 **Qizil tugma faol:** darslarni ko'rish uchun promo-kod kiriting!" if is_red_dot_active() else "🎁 Sizga **2 ta darsni bepul** ochish limiti berildi!"),
        reply_markup=kb,
        parse_mode="Markdown"
    )
    send_lessons_menu(message.chat.id, u)


# ==================== COMMANDS & USER MENU ====================

@bot.message_handler(commands=["start", "web", "darslar"])
def cmd_start(message):
    user_steps.pop(message.from_user.id, None)
    u = ensure_registered(message)
    if u is None:
        return
    kb = admin_reply_kb() if message.from_user.id == ADMIN_ID else user_reply_kb()
    bot.send_message(
        message.chat.id,
        f"🆔 Sizning shaxsiy ID: `{u['uid']}`",
        reply_markup=kb,
        parse_mode="Markdown"
    )
    send_lessons_menu(message.chat.id, u)


@bot.message_handler(func=lambda m: m.text == "📚 Darslar")
def btn_lessons(message):
    user_steps.pop(message.from_user.id, None)
    u = ensure_registered(message)
    if u is None:
        return
    send_lessons_menu(message.chat.id, u)


@bot.message_handler(func=lambda m: m.text == "👤 Mening ID va limitim")
def btn_my_profile(message):
    u = ensure_registered(message)
    if u is None:
        return
    decks = load_decks()
    active_ids = {int(d.get("msg_id", 0)) for d in decks}
    quota = int(u.get("quota", 2))
    unlocked_cnt = len([x for x in u.get("unlocked_decks", []) if int(x) in active_ids])
    remain = max(0, quota - unlocked_cnt)
    promo_status = "⛔ Bloklangan (15 ta xato)" if u.get("promo_locked") else "✅ Ochiq"

    if message.from_user.id == ADMIN_ID:
        daily_line = "♾ Cheksiz (Admin)"
    else:
        used_pages, rem_pages = get_daily_img_usage(message.from_user.id)
        daily_line = f"**{used_pages} / {DAILY_IMG_LIMIT} bet** (qolgan: **{rem_pages} bet**)"

    bot.send_message(
        message.chat.id,
        f"👤 **Profil va limitlar ma'lumoti**\n\n"
        f"🆔 Shaxsiy ID: `{u['uid']}`\n"
        f"📱 Telefon: `{u.get('phone') or 'Kiritilmagan'}`\n"
        f"📚 Ochilgan darslar: **{unlocked_cnt} / {quota}** (qolgan: **{remain} ta dars**)\n"
        f"📄 Bugungi sahifa limiti: {daily_line}\n"
        f"🎟 Promo-kod bo'limi: **{promo_status}**\n\n"
        f"💡 *Eslatma: Bir marta ochilgan sahifalar telefon keshidan ochiladi va kunlik sahifa limitidan sarflamaydi. Sahifalardagi `ID:{u['uid']}` belgisini rasmga olib tarqatish bloklanishga olib keladi.*",
        parse_mode="Markdown"
    )


def _user_buy_decks_kb(selected: list, unlocked_set: set) -> InlineKeyboardMarkup:
    decks = load_decks()
    sel_set = {int(x) for x in selected}
    kb = InlineKeyboardMarkup(row_width=1)
    for idx, d in enumerate(decks, start=1):
        mid = int(d.get("msg_id", 0))
        if mid in unlocked_set:
            mark = "✅"
        elif mid in sel_set:
            mark = "🟢"
        else:
            mark = "⬜"
        title = str(d.get("title", f"Dars {idx}"))[:40]
        kb.add(InlineKeyboardButton(f"{mark} {idx}. {title}", callback_data=f"user_req_toggle:{mid}"))
    kb.add(InlineKeyboardButton(f"✅ Tanlashni tasdiqlash ({len(sel_set)} ta)", callback_data="user_req_confirm"))
    kb.add(InlineKeyboardButton("🔑 Tayyor promo-kod kiritish", callback_data="enter_promo_direct"))
    return kb


def start_user_promo_selection(chat_id: int, u: dict):
    tg_id = int(u["tg_id"])
    decks = load_decks()
    if not decks:
        bot.send_message(chat_id, "📚 Hozircha kanalda darslar mavjud emas.")
        return
    unlocked_set = {int(x) for x in u.get("unlocked_decks", [])}
    user_steps[tg_id] = {"step": "user_select_decks", "selected": []}
    bot.send_message(
        chat_id,
        f"🎟 **Darslarni tanlang va promo-kod oling**\n\n"
        f"Ochmoqchi bo'lgan darslaringizni pastdan belgilang (tanlangan darslar 🟢 yashil bo'ladi).\n"
        f"Tugatgach **✅ Tanlashni tasdiqlash** tugmasini bosing — sizga maxsus raqam beriladi.\n"
        f"ℹ️ *Promo-kodni admindan sotib oling.*\n"
        f"*(Allaqachon ochilgan darslar ✅ bilan belgilangan)*",
        reply_markup=_user_buy_decks_kb([], unlocked_set),
        parse_mode="Markdown"
    )


def generate_request_code(st: dict) -> str:
    pending = st.setdefault("pending_requests", {})
    for _ in range(30):
        code = str(secrets.randbelow(900000) + 100000)
        if code not in pending:
            return code
    return secrets.token_hex(3).upper()


def approve_pending_request(code: str) -> tuple[bool, str]:
    clean_code = (code or "").strip().upper()
    st = load_state()
    pending = st.get("pending_requests", {})
    req = pending.get(clean_code)
    if not req:
        return False, f"❌ `{esc_md(clean_code)}` raqamli so'rov topilmadi."
    if req.get("approved"):
        return False, f"⚠️ `{esc_md(clean_code)}` kodi allaqachon faollashtirilgan."

    target_tg = int(req.get("tg_id", 0))
    key = str(target_tg)
    u_db = st.get("users", {}).get(key)
    if not u_db:
        return False, "❌ Foydalanuvchi bazada topilmadi."

    deck_ids = [int(x) for x in req.get("deck_ids", [])]
    unlocked_now = [int(x) for x in u_db.get("unlocked_decks", [])]
    added_titles = []
    for mid in deck_ids:
        if mid not in unlocked_now:
            unlocked_now.append(mid)
        dk = get_deck_by_msg_id(mid)
        if dk:
            added_titles.append(esc_md(dk.get("title", f"Dars #{mid}")))

    u_db["unlocked_decks"] = unlocked_now
    u_db["has_promo"] = True
    u_db["promo_fails"] = 0
    u_db["quota"] = max(int(u_db.get("quota", 2)), len(unlocked_now))
    req["approved"] = True
    req["approved_at"] = int(time.time())
    save_state(st)

    titles_txt = "\n".join(f"• {t}" for t in added_titles) if added_titles else f"{len(deck_ids)} ta dars"
    try:
        bot.send_message(
            target_tg,
            f"🎉 **Tabriklaymiz! Promo-kodingiz (`{clean_code}`) faollashtirildi!**\n\n"
            f"🔓 Siz tanlagan quyidagi **{len(deck_ids)} ta dars** ochildi:\n{titles_txt}",
            parse_mode="Markdown"
        )
        send_lessons_menu(target_tg, u_db)
    except Exception as e:
        print(f"[Notify approved user error]: {e}")

    return True, (
        f"✅ **Kod muvaffaqiyatli faollashtirildi!**\n\n"
        f"🔑 Kod: `{clean_code}`\n"
        f"👤 Foydalanuvchi: **{esc_md(u_db.get('name', ''))}** (`ID:{u_db.get('uid', '')}`)\n"
        f"📱 Telefon: `{u_db.get('phone') or 'yoq'}`\n"
        f"🔓 Ochilgan darslar ({len(deck_ids)} ta):\n{titles_txt}"
    )


@bot.message_handler(func=lambda m: m.text == "🎟 Promo kod kiritish")
def btn_enter_promo_text(message):
    u = ensure_registered(message)
    if u is None:
        return
    if u.get("promo_locked") and message.from_user.id != ADMIN_ID:
        bot.send_message(
            message.chat.id,
            f"🔒 **Promo-kod kiritish bo'limingiz yopilgan!**\n\n"
            f"Siz ketma-ket **{PROMO_MAX_ATTEMPTS} marta** noto'g'ri kod kiritganingiz uchun xavfsizlik tizimi bu funksiyani blokladi.\n"
            f"Qayta ochish uchun adminga shaxsiy ID raqamingizni (`{u['uid']}`) yuboring.",
            parse_mode="Markdown"
        )
        return
    start_user_promo_selection(message.chat.id, u)


# ==================== ADMIN FEATURES ====================

def is_admin(message) -> bool:
    return message.from_user and message.from_user.id == ADMIN_ID


@bot.message_handler(commands=["sync"])
def cmd_sync_channel(message):
    if not is_admin(message):
        return
    removed = verify_channel_posts_alive()
    decks = load_decks()
    bot.send_message(
        message.chat.id,
        f"🔄 **Kanal bilan sinxronlandi!**\n"
        f"🗑 O'chirilgan darslar: **{removed} ta**\n"
        f"📚 Faol darslar: **{len(decks)} ta**",
        parse_mode="Markdown"
    )


@bot.message_handler(commands=["backup"])
def cmd_manual_backup(message):
    if not is_admin(message):
        return
    ok = sync_backup_to_channel(force=True)
    if ok:
        st = load_state()
        users = st.get("users", {})
        blocked = sum(1 for u in users.values() if u.get("blocked"))
        bot.send_message(
            message.chat.id,
            f"☁️ **2-kanaldagi qadalgan JSON backup yangilandi!**\n\n"
            f"👥 Obunachilar: **{len(users)} ta**\n"
            f"⛔ Bloklanganlar: **{blocked} ta**\n"
            f"📚 Darslar: **{len(load_decks())} ta**\n"
            f"🕒 Vaqt: `{backup_status['last_sync_uz']}`",
            parse_mode="Markdown"
        )
    else:
        bot.send_message(
            message.chat.id,
            f"⚠️ Backup sinxronizatsiyasida xatolik: `{esc_md(backup_status.get('last_error') or 'CHANNEL_ID2 tekshiring')}`",
            parse_mode="Markdown"
        )


@bot.message_handler(commands=["restore"])
def cmd_manual_restore(message):
    if not is_admin(message):
        return
    ok, info = restore_from_backup_channel()
    if ok:
        threading.Thread(target=preload_latest_decks, args=(MAX_RAM_IMAGES,), daemon=True).start()
        bot.send_message(
            message.chat.id,
            f"✅ **2-kanaldan muvaffaqiyatli tiklandi!**\n{esc_md(info)}\n⚡ Oxirgi sahifalar RAMga yuklanmoqda...",
            parse_mode="Markdown"
        )
    else:
        bot.send_message(message.chat.id, f"⚠️ {esc_md(info)}", parse_mode="Markdown")


@bot.message_handler(commands=["preload"])
def cmd_preload_now(message):
    if not is_admin(message):
        return
    if preload_status["running"]:
        bot.send_message(message.chat.id, "⏳ Oldindan yuklash jarayoni allaqachon ishlamoqda...")
        return
    threading.Thread(target=preload_latest_decks, args=(MAX_RAM_IMAGES,), daemon=True).start()
    bot.send_message(
        message.chat.id,
        f"⚡ Oxirgi darslarning **{MAX_RAM_IMAGES} sahifasini** server RAMiga oldindan yuklash boshlandi.",
        parse_mode="Markdown"
    )


@bot.message_handler(commands=["clean_inactive"])
def cmd_clean_inactive(message):
    if not is_admin(message):
        return
    rem_db, rem_ch2 = cleanup_inactive_subscribers(notify_admin=False)
    bot.send_message(
        message.chat.id,
        f"🧹 **1 oylik nofaol obunachilar tozalandi!**\n\n"
        f"• Bazadan o'chirilganlar ({INACTIVE_DAYS_LIMIT}+ kun): **{rem_db} ta**\n"
        f"• 2-kanaldan chiqarilganlar: **{rem_ch2} ta**",
        parse_mode="Markdown"
    )


@bot.message_handler(commands=["del_deck"])
def cmd_del_deck(message):
    if not is_admin(message):
        return
    parts = (message.text or "").split(maxsplit=1)
    decks = load_decks()
    if len(parts) < 2 or not parts[1].strip().isdigit():
        lines = ["🗑 O'chirish uchun raqamni yozing: `/del_deck 1`\n"]
        for i, d in enumerate(decks, start=1):
            lines.append(f"{i}. {esc_md(d.get('title'))} ({len(d.get('slides', []))} bet)")
        bot.send_message(message.chat.id, "\n".join(lines) if decks else "Darslar yo'q.", parse_mode="Markdown")
        return

    idx = int(parts[1].strip()) - 1
    if idx < 0 or idx >= len(decks):
        bot.send_message(message.chat.id, "❌ Bunday raqamli dars topilmadi.")
        return

    msg_id = int(decks[idx].get("msg_id", 0))
    title, ch_del = delete_deck_everywhere(msg_id)
    ch_txt = "va 1-kanaldan" if ch_del else "(1-kanaldan o'chirishda cheklov bo'ldi)"
    bot.send_message(
        message.chat.id,
        f"✅ **{esc_md(title)}** darsi JSON bazadan {ch_txt} o'chirildi.",
        parse_mode="Markdown"
    )


def _promo_count_kb() -> InlineKeyboardMarkup:
    kb = InlineKeyboardMarkup(row_width=4)
    kb.add(
        InlineKeyboardButton("5 ta", callback_data="promo_cnt:5"),
        InlineKeyboardButton("10 ta", callback_data="promo_cnt:10"),
        InlineKeyboardButton("15 ta", callback_data="promo_cnt:15"),
        InlineKeyboardButton("20 ta", callback_data="promo_cnt:20"),
    )
    return kb


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "🎟 Promo kod to'g'rilash")
def admin_approve_promo_start(message):
    user_steps[ADMIN_ID] = {"step": "admin_approve_req_code"}
    st = load_state()
    pending = st.get("pending_requests", {})
    unapproved = [(c, r) for c, r in pending.items() if not r.get("approved")]
    extra = ""
    if unapproved:
        lines = ["\n\n📋 **Kutayotgan so'rovlar:**"]
        for c, r in unapproved[-10:]:
            lines.append(f"• `{c}` — {esc_md(r.get('name', ''))} (`ID:{r.get('uid', '')}`) — {len(r.get('deck_ids', []))} ta dars")
        extra = "\n".join(lines)
    bot.send_message(
        message.chat.id,
        "🎟 **Promo kod to'g'rilash (faollashtirish)**\n\n"
        "Foydalanuvchi yuborgan **kodni (raqamni)** kiriting — to'lov tasdiqlangach uning tanlagan darslari darhol ochiladi:"
        + extra,
        parse_mode="Markdown"
    )


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "🎟 Promo yasash")
def admin_create_promo_start(message):
    user_steps[ADMIN_ID] = {"step": "admin_promo_count"}
    bot.send_message(
        message.chat.id,
        "🎟 **Yangi promo-kod yasash**\n\n"
        "Ushbu promo-kod nechta dars ochish imkonini bersin?\n"
        "Darslar sonini **raqamda yozing** (masalan: `10`) yoki pastdan tanlang:",
        reply_markup=_promo_count_kb(),
        parse_mode="Markdown"
    )


def _free_decks_select_kb(selected: list) -> InlineKeyboardMarkup:
    decks = load_decks()
    sel_set = {int(x) for x in selected}
    kb = InlineKeyboardMarkup(row_width=1)
    for idx, d in enumerate(decks, start=1):
        mid = int(d.get("msg_id", 0))
        mark = "🟢" if mid in sel_set else "⬜"
        title = str(d.get("title", f"Dars {idx}"))[:42]
        kb.add(InlineKeyboardButton(f"{mark} {idx}. {title}", callback_data=f"free_toggle:{mid}"))
    kb.row(
        InlineKeyboardButton(f"✅ Tugallash ({len(sel_set)} ta)", callback_data="free_done"),
        InlineKeyboardButton("🗑 Tozalash (xohlagan 2 ta)", callback_data="free_clear"),
    )
    return kb


def _promo_decks_select_kb(selected: list, limit: int) -> InlineKeyboardMarkup:
    decks = load_decks()
    sel_set = {int(x) for x in selected}
    kb = InlineKeyboardMarkup(row_width=1)
    for idx, d in enumerate(decks, start=1):
        mid = int(d.get("msg_id", 0))
        mark = "🟢" if mid in sel_set else "⬜"
        title = str(d.get("title", f"Dars {idx}"))[:42]
        kb.add(InlineKeyboardButton(f"{mark} {idx}. {title}", callback_data=f"promo_deck_toggle:{mid}"))
    kb.add(InlineKeyboardButton(f"✅ Tugallash (tanlangan: {len(sel_set)}/{limit})", callback_data="promo_deck_done"))
    kb.add(InlineKeyboardButton(f"⏭ O'tib ketish (xohlagan {limit} ta dars)", callback_data="promo_deck_skip"))
    return kb


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "🎁 Bepul darslar")
def admin_free_decks_start(message):
    decks = load_decks()
    if not decks:
        bot.send_message(message.chat.id, "📚 Hozircha kanalda darslar mavjud emas.")
        return
    st = load_state()
    active_ids = {int(d.get("msg_id", 0)) for d in decks}
    current_free = [int(x) for x in st.get("free_decks", []) if int(x) in active_ids]
    user_steps[ADMIN_ID] = {"step": "admin_select_free_decks", "selected": current_free}
    bot.send_message(
        message.chat.id,
        "🎁 **Bepul darslarni tanlash (odatda 2 ta)**\n\n"
        "Foydalanuvchilar uchun bepul ochiladigan darslarni belgilang.\n"
        "Tanlangan darslar 🟢 yashil rangga o'tadi. Tugatgach **✅ Tugallash** tugmasini bosing:",
        reply_markup=_free_decks_select_kb(current_free),
        parse_mode="Markdown"
    )


def create_promo_code(custom_code: str = "", bonus: int = 10, max_uses: int = 1, specific_decks=None) -> str:
    st = load_state()
    spec = [int(x) for x in (specific_decks or [])]
    bonus_val = len(spec) if spec else max(1, int(bonus))
    code = re.sub(r"[^A-Z0-9_\-]", "", (custom_code or "").upper().strip())
    if not code:
        code = f"DARS{bonus_val}-" + secrets.token_hex(2).upper()
    st["promos"][code] = {
        "code": code,
        "bonus_lessons": bonus_val,
        "specific_decks": spec,
        "max_uses": max_uses,
        "used_by": [],
        "created_at": int(time.time())
    }
    save_state(st)
    return code


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "🎫 Faol promokodlar")
def admin_active_promos(message):
    user_steps.pop(ADMIN_ID, None)
    st = load_state()
    promos = st.get("promos", {})
    active = []
    for code, p in promos.items():
        used_by = p.get("used_by", [])
        max_uses = int(p.get("max_uses", 1))
        if len(used_by) < max_uses:
            bonus = int(p.get("bonus_lessons", 10))
            spec = p.get("specific_decks") or []
            active.append((code, bonus, len(used_by), max_uses, len(spec)))

    if not active:
        bot.send_message(
            message.chat.id,
            "🎫 **Faol promokodlar yo'q.**\n"
            "Yangi kod yaratish uchun **🎟 Promo yasash** tugmasini bosing.",
            parse_mode="Markdown"
        )
        return

    lines = [f"🎫 **Faol promokodlar ({len(active)} ta):**\n"]
    for idx, (code, bonus, used_cnt, max_uses, spec_cnt) in enumerate(active, start=1):
        mode_txt = f"🎯 aniq {spec_cnt} ta dars" if spec_cnt > 0 else f"✨ xohlagan +{bonus} ta dars"
        lines.append(f"{idx}. `{code}` — **{mode_txt}** (ishlatilgan: {used_cnt}/{max_uses})")
    bot.send_message(message.chat.id, "\n".join(lines), parse_mode="Markdown")


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "📊 Statistika")
def admin_stats(message):
    user_steps.pop(ADMIN_ID, None)
    st = load_state()
    decks = load_decks()
    users = st.get("users", {})
    total_users = len(users)
    verified_users = sum(1 for u in users.values() if u.get("phone"))
    blocked_users = sum(1 for u in users.values() if u.get("blocked"))
    promo_locked_users = sum(1 for u in users.values() if u.get("promo_locked"))
    promo_users = sum(1 for u in users.values() if int(u.get("quota", 2)) > 2)
    total_views = int(st.get("total_views", 0))
    active_promos = sum(1 for p in st.get("promos", {}).values() if len(p.get("used_by", [])) < int(p.get("max_uses", 1)))
    with mem_lock:
        ram_imgs = len(MEM_IMAGES)

    preload_txt = "⏳ Yuklanmoqda..." if preload_status["running"] else "✅ Tayyor"
    bot.send_message(
        message.chat.id,
        f"📊 **Umumiy statistika**\n\n"
        f"👥 Jami foydalanuvchilar: **{total_users}**\n"
        f"📱 Raqam ulashganlar: **{verified_users}**\n"
        f"🎟 Promo olganlar: **{promo_users}**\n"
        f"⛔ Bloklanganlar: **{blocked_users}** (Promo blok: **{promo_locked_users}**)\n"
        f"📚 Kanaldagi faol darslar: **{len(decks)}**\n"
        f"🧠 Server RAM kesh: **{ram_imgs} / {MAX_RAM_IMAGES} bet** ({preload_txt})\n"
        f"🛡 Kunlik sahifa limiti: **{DAILY_IMG_LIMIT} ta/kun**\n"
        f"👁 Jami dars ochishlar soni: **{total_views}**\n"
        f"🎫 Ishlatilmagan promo-kodlar: **{active_promos}**\n"
        f"☁️ 2-kanal JSON backup: **{backup_status['last_sync_uz']}**",
        parse_mode="Markdown"
    )


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "🔥 Eng ko'p o'qilganlar")
def admin_top_books(message):
    user_steps.pop(ADMIN_ID, None)
    st = load_state()
    decks = load_decks()
    deck_views = st.get("deck_views", {})
    if not decks:
        bot.send_message(message.chat.id, "📚 Hozircha darslar mavjud emas.")
        return

    ranked = []
    for idx, d in enumerate(decks):
        mid = str(d.get("msg_id", 0))
        v = int(deck_views.get(mid, 0))
        ranked.append((v, idx, d.get("title", f"Dars {idx+1}")))
    ranked.sort(key=lambda x: (-x[0], x[1]))

    lines = ["🔥 **Eng ko'p o'qilgan darslar (Top 10):**\n"]
    for pos, (v, idx, title) in enumerate(ranked[:10], start=1):
        lines.append(f"{pos}. **{esc_md(title)}** — {v} marta ochilgan")

    bot.send_message(message.chat.id, "\n".join(lines), parse_mode="Markdown")


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "👥 Faollar")
def admin_active_users(message):
    user_steps.pop(ADMIN_ID, None)
    st = load_state()
    users = list(st.get("users", {}).values())
    if not users:
        bot.send_message(message.chat.id, "👥 Hozircha foydalanuvchilar yo'q.")
        return

    users.sort(key=lambda u: (-int(u.get("views", 0)), -int(u.get("last_active", 0))))
    lines = ["👥 **Eng faol foydalanuvchilar (Top 15):**\n"]
    for pos, u in enumerate(users[:15], start=1):
        status = "⛔" if u.get("blocked") else ("🔒" if u.get("promo_locked") else "✅")
        phone = u.get("phone") or "raqamsiz"
        lines.append(
            f"{pos}. {status} `ID:{u['uid']}` | **{esc_md(u['name'])}** ({phone}) — "
            f"{u.get('views', 0)} marta | limit: {len(u.get('unlocked_decks', []))}/{u.get('quota', 2)}"
        )

    bot.send_message(message.chat.id, "\n".join(lines), parse_mode="Markdown")


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "🔄 Reset statistika")
def admin_reset_stats_confirm(message):
    user_steps.pop(ADMIN_ID, None)
    kb = InlineKeyboardMarkup(row_width=2)
    kb.add(
        InlineKeyboardButton("✅ Ha, tozalash", callback_data="confirm_reset_stats"),
        InlineKeyboardButton("❌ Bekor qilish", callback_data="cancel_reset_stats"),
    )
    bot.send_message(
        message.chat.id,
        f"⚠️ **Tozalash (Reset) amallarini tasdiqlaysizmi?**\n\n"
        f"• Dars ko'rishlar statistikasi **0** ga tushiriladi;\n"
        f"• **1 oy ({INACTIVE_DAYS_LIMIT} kun)** dan beri kirmagan nofaol foydalanuvchilar bazadan va 2-kanaldan o'chiriladi;\n"
        f"• Ishlatilib bo'lingan eski promo-kodlar bazadan tozalanadi.\n"
        f"*(Faol foydalanuvchilar, bloklanganlar ro'yxati va darslar saqlanib qoladi)*",
        reply_markup=kb,
        parse_mode="Markdown"
    )


def handle_admin_red_dot(message):
    user_steps.pop(ADMIN_ID, None)
    new_state = toggle_red_dot()
    if new_state:
        status_msg = (
            "🔴 **QIZIL TUGMA FAOLLASHTIRILDI!**\n\n"
            "Endi promo-kod faollashtirmagan foydalanuvchilar bepul dars ocholmaydi va ko'ra olmaydi.\n"
            "Qayta bepul rejimga qaytish uchun buyruq yoki tugmani yana bosing."
        )
    else:
        status_msg = (
            "⚪ **Qizil tugma o'chirildi.**\n\n"
            "Standart bepul dars limiti qayta tiklandi."
        )
    bot.send_message(
        message.chat.id,
        status_msg,
        reply_markup=admin_reply_kb(),
        parse_mode="Markdown"
    )


@bot.message_handler(commands=["qizil_tugma", "qiziltugma", "qizil_nuqta", "qizilnuqta", "red_button", "red_dot"])
def cmd_red_dot(message):
    if not is_admin(message):
        return
    handle_admin_red_dot(message)


@bot.message_handler(func=lambda m: is_admin(m) and isinstance(m.text, str) and (m.text.startswith("🔴 Qizil tugma") or m.text.startswith("🔴 Qizil nuqta")))
def btn_red_dot(message):
    handle_admin_red_dot(message)


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "🔍 ID tekshirish va bloklash")
def admin_check_id_start(message):
    user_steps[ADMIN_ID] = {"step": "admin_inspect_id"}
    bot.send_message(
        message.chat.id,
        "🔍 **ID tekshirish va bloklash**\n\n"
        "Tarqatilgan **rasmni (skrinshotni)** shu yerga tashlang yoki bitta / bir nechta **ID raqamini** yozing (masalan: `1002` yoki `1002 1003 1005`):",
        parse_mode="Markdown"
    )


def _user_inspection_kb(u: dict) -> InlineKeyboardMarkup:
    uid = u["uid"]
    kb = InlineKeyboardMarkup(row_width=2)
    kb.add(
        InlineKeyboardButton("⛔ Bloklansin", callback_data=f"block_uid:{uid}"),
        InlineKeyboardButton("✅ Bloklanmasin", callback_data=f"unblock_uid:{uid}"),
    )
    if u.get("promo_locked") or int(u.get("promo_fails", 0)) > 0:
        kb.add(InlineKeyboardButton("🔓 Promo-kod blokini ochish", callback_data=f"unlock_promo_uid:{uid}"))
    kb.add(InlineKeyboardButton("🗑 Bazadan o'chirish", callback_data=f"ask_del_uid:{uid}"))
    return kb


def send_admin_user_inspection(chat_id: int, uid: int):
    key, u = find_user_by_uid(uid)
    if u is None:
        bot.send_message(chat_id, f"❌ `ID:{uid}` bo'yicha foydalanuvchi topilmadi.", parse_mode="Markdown")
        return

    status = "⛔ BLOKLANGAN" if u.get("blocked") else "✅ FAOL"
    promo_st = f"🔒 Yopiq ({u.get('promo_fails', 0)}/{PROMO_MAX_ATTEMPTS} xato)" if u.get("promo_locked") else f"✅ Ochiq ({u.get('promo_fails', 0)} xato)"
    raw_uname = (u.get("username") or "").strip().lstrip("@")
    uname = f"@{esc_md(raw_uname)}" if raw_uname else "yo'q"
    safe_name = esc_md(u.get("name") or "Foydalanuvchi")
    used_p, rem_p = get_daily_img_usage(int(u.get("tg_id", 0)))
    text = (
        f"🛡 **Foydalanuvchi ma'lumotlari**\n\n"
        f"🆔 Shaxsiy ID: `{u['uid']}`\n"
        f"👤 Ism: **{safe_name}**\n"
        f"🔗 Username: {uname}\n"
        f"📱 Telefon: `{u.get('phone') or 'Ulashilmagan'}`\n"
        f"📊 Akkaunt holati: **{status}**\n"
        f"🎟 Promo-kod bo'limi: **{promo_st}**\n"
        f"📚 Ochilgan darslar: **{len(u.get('unlocked_decks', []))} / {u.get('quota', 2)}**\n"
        f"📄 Bugungi sahifalar: **{used_p} / {DAILY_IMG_LIMIT}** (qolgan: {rem_p})"
    )
    bot.send_message(chat_id, text, reply_markup=_user_inspection_kb(u), parse_mode="Markdown")


@bot.message_handler(content_types=["photo"])
def on_private_photo(message):
    if not is_admin(message):
        return
    file_info = bot.get_file(message.photo[-1].file_id)
    img_bytes = bot.download_file(file_info.file_path)

    caption_ids = [int(x) for x in re.findall(r"\d{4,9}", message.caption or "")]
    detected_ids = detect_uid_from_image(img_bytes)
    all_ids = sorted(set(caption_ids + detected_ids))

    user_steps[ADMIN_ID] = {"step": "admin_inspect_id"}
    if len(all_ids) == 1:
        send_admin_user_inspection(message.chat.id, all_ids[0])
    elif len(all_ids) > 1:
        kb = InlineKeyboardMarkup(row_width=2)
        for uid in all_ids:
            kb.add(InlineKeyboardButton(f"🆔 ID:{uid}", callback_data=f"inspect_uid:{uid}"))
        bot.send_message(
            message.chat.id,
            f"🔍 Rasmda bir nechta ID aniqlandi: {', '.join(str(x) for x in all_ids)}. Qaysi birini tekshiramiz?",
            reply_markup=kb
        )
    else:
        bot.send_message(
            message.chat.id,
            "🔎 Rasm qabul qilindi, lekin undagi `ID:...` yozuvi avtomatik o'qilmadi (xira yoki kesilgan bo'lishi mumkin).\n"
            "Iltimos, rasmda ko'ringan **ID raqamini** raqam ko'rinishida yozib yuboring (masalan: `1002` yoki `1002 1003`):",
            parse_mode="Markdown"
        )


# ==================== TEXT STATE HANDLER (PROMO & ID INPUT) ====================

def _extract_unique_uids(text: str) -> list[int]:
    seen = set()
    uids = []
    for m in re.findall(r"\d{4,9}", text or ""):
        val = int(m)
        if val not in seen:
            seen.add(val)
            uids.append(val)
    return uids


@bot.message_handler(func=lambda m: m.chat.type == "private" and isinstance(m.text, str))
def on_private_text(message):
    uid_tg = message.from_user.id
    txt = message.text.strip()
    state_info = user_steps.get(uid_tg)

    if state_info and state_info.get("step") == "await_promo_code":
        u = ensure_registered(message)
        if u is None:
            user_steps.pop(uid_tg, None)
            return

        st = load_state()
        key = str(uid_tg)
        u_db = st["users"][key]

        if u_db.get("promo_locked") and uid_tg != ADMIN_ID:
            user_steps.pop(uid_tg, None)
            bot.send_message(
                message.chat.id,
                f"🔒 **Promo-kod kiritish bo'limingiz yopilgan!**\n"
                f"Admin bilan bog'laning (ID: `{u_db['uid']}`).",
                parse_mode="Markdown"
            )
            return

        code = txt.upper().strip()
        promo = st.get("promos", {}).get(code)

        if not promo:
            if uid_tg != ADMIN_ID:
                fails = int(u_db.get("promo_fails", 0)) + 1
                u_db["promo_fails"] = fails
                if fails >= PROMO_MAX_ATTEMPTS:
                    u_db["promo_locked"] = True
                    save_state(st)
                    user_steps.pop(uid_tg, None)
                    bot.send_message(
                        message.chat.id,
                        f"⛔ **Xavfsizlik bloki!**\n\n"
                        f"Siz ketma-ket **{PROMO_MAX_ATTEMPTS} marta** noto'g'ri promo-kod kiritdingiz.\n"
                        f"Promo-kod kiritish bo'limingiz butunlay yopildi. Uni qayta ochish uchun adminga ID raqamingizni (`{u_db['uid']}`) yuboring.",
                        parse_mode="Markdown"
                    )
                    if ADMIN_ID:
                        try:
                            bot.send_message(
                                ADMIN_ID,
                                f"🚨 **Ogohlantirish:** `ID:{u_db['uid']}` ({esc_md(u_db['name'])}) ketma-ket {PROMO_MAX_ATTEMPTS} marta xato promo-kod kiritdi va promo-kod bo'limi yopildi!",
                                parse_mode="Markdown"
                            )
                        except Exception:
                            pass
                    return
                save_state(st)
                remain_tries = PROMO_MAX_ATTEMPTS - fails
                bot.send_message(
                    message.chat.id,
                    f"❌ Bunday promo-kod topilmadi.\n"
                    f"⚠️ Qolgan urinishlar: **{remain_tries} ta** (shundan so'ng promo-kod bo'limi yopiladi).",
                    parse_mode="Markdown"
                )
            else:
                user_steps.pop(uid_tg, None)
                bot.send_message(message.chat.id, "❌ Bunday promo-kod topilmadi.")
            return

        used_by = promo.get("used_by", [])
        if uid_tg in used_by:
            user_steps.pop(uid_tg, None)
            bot.send_message(message.chat.id, "⚠️ Siz bu promo-koddan avval foydalangansiz.")
            return
        if len(used_by) >= int(promo.get("max_uses", 1)):
            user_steps.pop(uid_tg, None)
            bot.send_message(message.chat.id, "❌ Bu promo-kod allaqachon ishlatib bo'lingan.")
            return

        user_steps.pop(uid_tg, None)
        bonus = int(promo.get("bonus_lessons", 10))
        spec_decks = [int(x) for x in (promo.get("specific_decks") or [])]
        used_by.append(uid_tg)
        promo["used_by"] = used_by
        u_db["has_promo"] = True
        u_db["promo_fails"] = 0

        if spec_decks:
            unlocked_now = [int(x) for x in u_db.get("unlocked_decks", [])]
            added_titles = []
            for mid in spec_decks:
                if mid not in unlocked_now:
                    unlocked_now.append(mid)
                dk = get_deck_by_msg_id(mid)
                if dk:
                    added_titles.append(esc_md(dk.get("title", f"Dars #{mid}")))
            u_db["unlocked_decks"] = unlocked_now
            u_db["quota"] = max(int(u_db.get("quota", 2)), len(unlocked_now))
            save_state(st)
            titles_txt = "\n".join(f"• {t}" for t in added_titles) if added_titles else f"{len(spec_decks)} ta dars"
            bot.send_message(
                message.chat.id,
                f"🎉 **Promo-kod faollashtirildi!**\n\n"
                f"🔓 Siz uchun quyidagi **{len(spec_decks)} ta dars** ochildi:\n{titles_txt}",
                parse_mode="Markdown"
            )
        else:
            u_db["quota"] = int(u_db.get("quota", 2)) + bonus
            u_db["general_quota"] = int(u_db.get("general_quota", 0)) + bonus
            save_state(st)
            bot.send_message(
                message.chat.id,
                f"🎉 **Promo-kod faollashtirildi!**\n"
                f"➕ Sizga **xohlagan +{bonus} ta dars** ochish huquqi qo'shildi.\n"
                f"🔓 Umumiy limitingiz: **{u_db['quota']} ta dars**.",
                parse_mode="Markdown"
            )
        send_lessons_menu(message.chat.id, u_db)
        return

    if is_admin(message) and state_info:
        step = state_info.get("step")
        if step == "admin_approve_req_code":
            user_steps.pop(ADMIN_ID, None)
            ok, res_msg = approve_pending_request(txt)
            bot.send_message(message.chat.id, res_msg, parse_mode="Markdown")
            return

        if step == "admin_promo_count":
            m = re.search(r"\d+", txt)
            if not m or int(m.group(0)) <= 0:
                bot.send_message(
                    message.chat.id,
                    "⚠️ Iltimos, musbat butun son kiriting (masalan: `5`, `10` yoki `25`):",
                    reply_markup=_promo_count_kb(),
                    parse_mode="Markdown"
                )
                return
            bonus_val = int(m.group(0))
            decks = load_decks()
            if decks:
                user_steps[ADMIN_ID] = {"step": "admin_promo_select_decks", "bonus": bonus_val, "selected": []}
                bot.send_message(
                    message.chat.id,
                    f"🎟 **Promo-kod uchun {bonus_val} ta dars tanlandi.**\n\n"
                    f"Aynan qaysi darslar ochilishini pastdan belgilang (🟢 yashil bo'ladi) va **✅ Tugallash** ni bosing,\n"
                    f"yoki **⏭ O'tib ketish** tugmasi orqali xohlagan {bonus_val} ta darsga ruxsat bering:",
                    reply_markup=_promo_decks_select_kb([], bonus_val),
                    parse_mode="Markdown"
                )
            else:
                user_steps[ADMIN_ID] = {"step": "admin_promo_custom", "bonus": bonus_val, "selected": []}
                kb = InlineKeyboardMarkup(row_width=1)
                kb.add(InlineKeyboardButton(f"⚡ Avtomatik kod yaratish (+{bonus_val} dars)", callback_data=f"gen_auto_promo:{bonus_val}"))
                bot.send_message(
                    message.chat.id,
                    f"🎟 **Promo-kod uchun +{bonus_val} ta dars tanlandi.**\n\n"
                    f"Endi o'zingiz xohlagan kod nomini yozing (masalan: `FIZIKA{bonus_val}`) yoki avtomatik yarating:",
                    reply_markup=kb,
                    parse_mode="Markdown"
                )
            return

        if step == "admin_promo_custom":
            bonus_val = int(state_info.get("bonus", 10))
            spec_decks = list(state_info.get("selected") or [])
            user_steps.pop(ADMIN_ID, None)
            code = create_promo_code(txt, bonus=bonus_val, max_uses=1, specific_decks=spec_decks)
            mode_info = f"🎯 Aniq belgilangan **{len(spec_decks)} ta dars**" if spec_decks else f"✨ Xohlagan **+{bonus_val} ta dars**"
            bot.send_message(
                message.chat.id,
                f"✅ **Yangi promo-kod tayyor!**\n\n"
                f"🎟 Kod: `{code}`\n"
                f"📚 Imkoniyati: {mode_info} (1 kishilik)\n\n"
                f"Foydalanuvchiga shu kodni yuboring.",
                parse_mode="Markdown"
            )
            return

        if step == "admin_inspect_id":
            uids = _extract_unique_uids(txt)
            if not uids:
                bot.send_message(
                    message.chat.id,
                    "⚠️ Iltimos, to'g'ri ID raqamini kiriting (masalan: `1002` yoki `1002 1003`).",
                    parse_mode="Markdown"
                )
                return
            user_steps[ADMIN_ID] = {"step": "admin_inspect_id"}
            for target_uid in uids:
                send_admin_user_inspection(message.chat.id, target_uid)
            return

    if is_admin(message) and state_info is None:
        if re.fullmatch(r"[\s,;:#idID\-]*\d{4,9}(?:[\s,;:#idID\-]+\d{4,9})*[\s,;]*", txt):
            uids = _extract_unique_uids(txt)
            if uids:
                user_steps[ADMIN_ID] = {"step": "admin_inspect_id"}
                for target_uid in uids:
                    send_admin_user_inspection(message.chat.id, target_uid)
                return

    u = ensure_registered(message)
    if u is not None:
        send_lessons_menu(message.chat.id, u)


# ==================== CALLBACK QUERIES ====================

@bot.callback_query_handler(func=lambda c: True)
def on_callback(call):
    data = call.data or ""
    tg_id = call.from_user.id

    if data == "accept_oferta":
        u = get_or_create_user(call.from_user)
        st = load_state()
        key = str(tg_id)
        if key in st["users"]:
            st["users"][key]["accepted_terms"] = True
            st["users"][key]["last_active"] = int(time.time())
            save_state(st)
            u = st["users"][key]

        bot.answer_callback_query(call.id, "✅ Shartlar qabul qilindi!")
        try:
            bot.edit_message_reply_markup(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                reply_markup=None
            )
        except Exception:
            pass

        if not u.get("phone") and tg_id != ADMIN_ID:
            bot.send_message(
                call.message.chat.id,
                f"✅ **Shartlar qabul qilindi!**\n"
                f"Endi ro'yxatdan o'tishni yakunlash uchun pastdagi tugma orqali **telefon raqamingizni ulashing**:",
                reply_markup=phone_request_kb(),
                parse_mode="Markdown"
            )
        else:
            kb = admin_reply_kb() if tg_id == ADMIN_ID else user_reply_kb()
            bot.send_message(call.message.chat.id, "✅ Xush kelibsiz!", reply_markup=kb)
            send_lessons_menu(call.message.chat.id, u)
        return

    if data == "enter_promo":
        bot.answer_callback_query(call.id)
        u = get_or_create_user(call.from_user)
        if u.get("blocked") and tg_id != ADMIN_ID:
            bot.send_message(call.message.chat.id, "⛔ Akkauntingiz bloklangan.")
            return
        if not u.get("accepted_terms") and tg_id != ADMIN_ID:
            send_oferta_prompt(call.message.chat.id, u)
            return
        if not u.get("phone") and tg_id != ADMIN_ID:
            bot.send_message(
                call.message.chat.id,
                "📱 Avval telefon raqamingizni ulashing:",
                reply_markup=phone_request_kb()
            )
            return
        if u.get("promo_locked") and tg_id != ADMIN_ID:
            bot.send_message(
                call.message.chat.id,
                f"🔒 **Promo-kod kiritish bo'limingiz yopilgan!**\n"
                f"Siz {PROMO_MAX_ATTEMPTS} marta xato kod kiritgansiz. Admin bilan bog'laning (ID: `{u['uid']}`).",
                parse_mode="Markdown"
            )
            return
        start_user_promo_selection(call.message.chat.id, u)
        return

    if data == "enter_promo_direct":
        bot.answer_callback_query(call.id)
        u = get_or_create_user(call.from_user)
        if u.get("promo_locked") and tg_id != ADMIN_ID:
            bot.send_message(
                call.message.chat.id,
                f"🔒 **Promo-kod kiritish bo'limingiz yopilgan!**\n"
                f"Admin bilan bog'laning (ID: `{u['uid']}`).",
                parse_mode="Markdown"
            )
            return
        user_steps[tg_id] = {"step": "await_promo_code"}
        rem_try = max(1, PROMO_MAX_ATTEMPTS - int(u.get("promo_fails", 0)))
        bot.send_message(
            call.message.chat.id,
            f"🎟 **Promo kodni yozib yuboring:**\n"
            f"ℹ️ *Promo-kodni admindan sotib oling.*\n"
            f"*(Qolgan urinishlar: {rem_try} ta)*",
            parse_mode="Markdown"
        )
        return

    if data.startswith("user_req_toggle:"):
        try:
            mid = int(data.split(":", 1)[1])
        except ValueError:
            bot.answer_callback_query(call.id)
            return
        u = get_or_create_user(call.from_user)
        unlocked_set = {int(x) for x in u.get("unlocked_decks", [])}
        if mid in unlocked_set:
            bot.answer_callback_query(call.id, "✅ Bu dars sizda allaqachon ochiq!")
            return
        st_info = user_steps.get(tg_id)
        if not st_info or st_info.get("step") != "user_select_decks":
            st_info = {"step": "user_select_decks", "selected": []}
            user_steps[tg_id] = st_info
        sel = [int(x) for x in st_info.get("selected", [])]
        if mid in sel:
            sel.remove(mid)
        else:
            sel.append(mid)
        st_info["selected"] = sel
        bot.answer_callback_query(call.id, f"Tanlangan: {len(sel)} ta")
        try:
            bot.edit_message_reply_markup(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                reply_markup=_user_buy_decks_kb(sel, unlocked_set)
            )
        except Exception:
            pass
        return

    if data == "user_req_confirm":
        u = get_or_create_user(call.from_user)
        st_info = user_steps.get(tg_id) or {}
        sel = [int(x) for x in st_info.get("selected", [])]
        if not sel:
            bot.answer_callback_query(call.id, "⚠️ Avval kamida 1 ta dars tanlang!", show_alert=True)
            return

        user_steps.pop(tg_id, None)
        st = load_state()
        req_code = generate_request_code(st)
        deck_titles = []
        for mid in sel:
            dk = get_deck_by_msg_id(mid)
            if dk:
                deck_titles.append(str(dk.get("title", f"Dars #{mid}")))

        st.setdefault("pending_requests", {})[req_code] = {
            "code": req_code,
            "tg_id": tg_id,
            "uid": u.get("uid", 0),
            "name": u.get("name", ""),
            "phone": u.get("phone", ""),
            "deck_ids": sel,
            "deck_titles": deck_titles,
            "created_at": int(time.time()),
            "approved": False,
        }
        save_state(st)

        titles_txt = "\n".join(f"• {esc_md(t)}" for t in deck_titles) if deck_titles else f"{len(sel)} ta dars"
        bot.answer_callback_query(call.id, f"✅ Kod yaratildi: {req_code}")
        try:
            bot.edit_message_text(
                f"🎟 **Sizning maxsus kodingiz: `{req_code}`**\n\n"
                f"📚 **Tanlangan darslar ({len(sel)} ta):**\n{titles_txt}\n\n"
                f"📌 **Adminga quyidagi raqamni (`{req_code}`) tashlab promo-kod sotib oling.**\n"
                f"To'lov qilganingizdan so'ng admin quyidagi raqamni faollashtirib beradi va darslar avtomatik ochiladi!",
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                parse_mode="Markdown"
            )
        except Exception:
            bot.send_message(
                call.message.chat.id,
                f"🎟 **Sizning maxsus kodingiz: `{req_code}`**\n\n"
                f"📚 **Tanlangan darslar ({len(sel)} ta):**\n{titles_txt}\n\n"
                f"📌 **Adminga quyidagi raqamni (`{req_code}`) tashlab promo-kod sotib oling.**\n"
                f"To'lov qilganingizdan so'ng admin quyidagi raqamni faollashtirib beradi va darslar avtomatik ochiladi!",
                parse_mode="Markdown"
            )

        if ADMIN_ID:
            try:
                adm_kb = InlineKeyboardMarkup(row_width=1)
                adm_kb.add(InlineKeyboardButton(f"✅ Faollashtirish ({req_code})", callback_data=f"admin_approve_req:{req_code}"))
                raw_uname = (u.get("username") or "").strip().lstrip("@")
                uname_txt = f"@{esc_md(raw_uname)}" if raw_uname else "yo'q"
                bot.send_message(
                    ADMIN_ID,
                    f"🔔 **Yangi dars sotib olish so'rovi!**\n\n"
                    f"🔑 Maxsus kod: `{req_code}`\n"
                    f"👤 Foydalanuvchi: **{esc_md(u.get('name', ''))}** (`ID:{u.get('uid', '')}`)\n"
                    f"🔗 Username: {uname_txt}\n"
                    f"📱 Telefon: `{u.get('phone') or 'Ulashilmagan'}`\n"
                    f"📚 **Tanlangan darslar ({len(sel)} ta):**\n{titles_txt}\n\n"
                    f"To'lov qilingach **🎟 Promo kod to'g'rilash** tugmasini bosib `{req_code}` kodini kiriting yoki pastdagi tugmani bosing:",
                    reply_markup=adm_kb,
                    parse_mode="Markdown"
                )
            except Exception as e:
                print(f"[Admin notify request error]: {e}")
        return

    if data.startswith("unlock_deck:"):
        try:
            msg_id = int(data.split(":", 1)[1])
        except ValueError:
            bot.answer_callback_query(call.id, "Xato so'rov")
            return

        u = get_or_create_user(call.from_user)
        if u.get("blocked") and tg_id != ADMIN_ID:
            bot.answer_callback_query(call.id, "⛔ Akkauntingiz bloklangan!", show_alert=True)
            return

        if not u.get("accepted_terms") and tg_id != ADMIN_ID:
            bot.answer_callback_query(call.id, "Avval foydalanish shartlarini qabul qiling!", show_alert=True)
            send_oferta_prompt(call.message.chat.id, u)
            return

        if not u.get("phone") and tg_id != ADMIN_ID:
            bot.answer_callback_query(call.id, "Avval telefon raqamingizni ulashing!", show_alert=True)
            bot.send_message(
                call.message.chat.id,
                "📱 Darslarni ochish uchun avval telefon raqamingizni ulashing:",
                reply_markup=phone_request_kb()
            )
            return

        deck = get_deck_by_msg_id(msg_id)
        if deck is None:
            bot.answer_callback_query(call.id, "❌ Bu dars o'chirilgan yoki topilmadi!", show_alert=True)
            return

        decks = load_decks()
        active_ids = {int(d.get("msg_id", 0)) for d in decks}

        st = load_state()
        key = str(tg_id)
        u_db = st["users"][key]
        unlocked = [int(x) for x in u_db.get("unlocked_decks", []) if int(x) in active_ids]
        quota = int(u_db.get("quota", 2))

        if tg_id != ADMIN_ID and bool(st.get("red_button_active", False)) and not u_db.get("has_promo") and quota <= 2:
            bot.answer_callback_query(call.id, "🔴 Qizil tugma yoqilgan! Promo-kod kiriting.", show_alert=True)
            kb = InlineKeyboardMarkup(row_width=1)
            kb.add(InlineKeyboardButton("🎟 Promo kod kiritish", callback_data="enter_promo"))
            bot.send_message(
                call.message.chat.id,
                f"🔴 **Qizil tugma yoqilgan!**\n\n"
                f"Hozircha promokodsiz dars ko'ra olmaysiz. Darslarni ochish uchun **promo-kod kiriting**.\n"
                f"🆔 Sizning ID: `{u_db['uid']}`",
                reply_markup=kb,
                parse_mode="Markdown"
            )
            return

        free_decks = [int(x) for x in st.get("free_decks", []) if int(x) in active_ids]
        if msg_id not in unlocked and tg_id != ADMIN_ID:
            if free_decks:
                if msg_id in free_decks:
                    unlocked.append(msg_id)
                    u_db["unlocked_decks"] = unlocked
                else:
                    gen_q = int(u_db.get("general_quota", max(0, quota - 2)))
                    if gen_q <= 0:
                        bot.answer_callback_query(call.id, "🔒 Bu dars bepul darslar ro'yxatida emas!", show_alert=True)
                        kb = InlineKeyboardMarkup(row_width=1)
                        kb.add(InlineKeyboardButton("🎟 Promo kod kiritish", callback_data="enter_promo"))
                        bot.send_message(
                            call.message.chat.id,
                            f"🔒 **Bu dars bepul darslar ro'yxatida emas!**\n\n"
                            f"🎁 Belgilangan bepul darslarni ochishingiz yoki **promo-kod** kiritib qolgan darslarni ochishingiz mumkin.\n"
                            f"🆔 Sizning ID: `{u_db['uid']}`",
                            reply_markup=kb,
                            parse_mode="Markdown"
                        )
                        return
                    u_db["general_quota"] = gen_q - 1
                    unlocked.append(msg_id)
                    u_db["unlocked_decks"] = unlocked
            else:
                if len(unlocked) >= quota:
                    bot.answer_callback_query(call.id, "Bepul limit tugadi!", show_alert=True)
                    kb = InlineKeyboardMarkup(row_width=1)
                    kb.add(InlineKeyboardButton("🎟 Promo kod kiritish", callback_data="enter_promo"))
                    bot.send_message(
                        call.message.chat.id,
                        f"🔒 **Sizning dars ochish limitingiz tugadi!**\n\n"
                        f"Davom etish uchun **admindan promo-kod sotib oling**.\n"
                        f"🆔 Sizning ID: `{u_db['uid']}`",
                        reply_markup=kb,
                        parse_mode="Markdown"
                    )
                    return
                unlocked.append(msg_id)
                u_db["unlocked_decks"] = unlocked

        u_db["views"] = int(u_db.get("views", 0)) + 1
        u_db["last_active"] = int(time.time())
        st["deck_views"][str(msg_id)] = int(st["deck_views"].get(str(msg_id), 0)) + 1
        st["total_views"] = int(st.get("total_views", 0)) + 1
        save_state(st)

        # Dars ochilishi bilan fonda RAMga oldindan yuklashni boshlaymiz (agar hali bo'lmasa)
        if not _is_deck_hydrated(deck):
            threading.Thread(target=hydrate_deck_images_if_needed, args=(msg_id,), daemon=True).start()

        bot.answer_callback_query(call.id, "✅ Dars ochildi!")
        try:
            bot.edit_message_reply_markup(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                reply_markup=lessons_inline_kb(u_db)
            )
        except Exception:
            pass

        link = make_deck_link(tg_id, msg_id, 0)
        open_kb = InlineKeyboardMarkup(row_width=1)
        open_kb.add(
            InlineKeyboardButton(
                f"📖 {deck['title']} — Mini App'da ochish",
                web_app=WebAppInfo(url=link)
            )
        )
        bot.send_message(
            call.message.chat.id,
            f"✅ **{esc_md(deck['title'])}** darsi ochildi!\n"
            f"🛡 Sahifada sizning shaxsiy ID (`{u_db['uid']}`) ko'rinadi.",
            reply_markup=open_kb,
            parse_mode="Markdown"
        )
        return

    if tg_id == ADMIN_ID:
        if data.startswith("admin_approve_req:"):
            req_code = data.split(":", 1)[1].strip()
            ok, res_msg = approve_pending_request(req_code)
            bot.answer_callback_query(call.id, "✅ Faollashtirildi!" if ok else "⚠️ Xatolik", show_alert=not ok)
            if ok:
                try:
                    bot.edit_message_text(
                        res_msg,
                        chat_id=call.message.chat.id,
                        message_id=call.message.message_id,
                        parse_mode="Markdown"
                    )
                except Exception:
                    bot.send_message(call.message.chat.id, res_msg, parse_mode="Markdown")
            else:
                bot.send_message(call.message.chat.id, res_msg, parse_mode="Markdown")
            return

        if data.startswith("free_toggle:"):
            try:
                mid = int(data.split(":", 1)[1])
            except ValueError:
                bot.answer_callback_query(call.id)
                return
            st_info = user_steps.get(ADMIN_ID)
            if not st_info or st_info.get("step") != "admin_select_free_decks":
                st_cur = load_state()
                st_info = {"step": "admin_select_free_decks", "selected": [int(x) for x in st_cur.get("free_decks", [])]}
                user_steps[ADMIN_ID] = st_info
            sel = [int(x) for x in st_info.get("selected", [])]
            if mid in sel:
                sel.remove(mid)
            else:
                sel.append(mid)
            st_info["selected"] = sel
            bot.answer_callback_query(call.id, f"Tanlangan: {len(sel)} ta")
            try:
                bot.edit_message_reply_markup(
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
                    reply_markup=_free_decks_select_kb(sel)
                )
            except Exception:
                pass
            return

        if data == "free_clear":
            st = load_state()
            st["free_decks"] = []
            save_state(st)
            user_steps.pop(ADMIN_ID, None)
            bot.answer_callback_query(call.id, "✅ Tozalandi!")
            bot.edit_message_text(
                "🎁 **Bepul darslar ro'yxati tozalandi.**\n"
                "Endi foydalanuvchilar xohlagan 2 ta darsini bepul ocha oladi.",
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                parse_mode="Markdown"
            )
            return

        if data == "free_done":
            st_info = user_steps.get(ADMIN_ID) or {}
            sel = [int(x) for x in st_info.get("selected", [])]
            st = load_state()
            st["free_decks"] = sel
            save_state(st)
            user_steps.pop(ADMIN_ID, None)
            bot.answer_callback_query(call.id, "✅ Saqlandi!")
            if sel:
                names = []
                for mid in sel:
                    dk = get_deck_by_msg_id(mid)
                    if dk:
                        names.append(f"• {esc_md(dk.get('title', f'Dars #{mid}'))}")
                body = "\n".join(names)
                bot.edit_message_text(
                    f"✅ **Bepul darslar saqlandi ({len(sel)} ta)!**\n\n"
                    f"Endi foydalanuvchilar aynan quyidagi darslarni bepul ocha oladi:\n{body}",
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
                    parse_mode="Markdown"
                )
            else:
                bot.edit_message_text(
                    "✅ **Bepul darslar belgilanmadi.**\n"
                    "Foydalanuvchilar xohlagan 2 ta darsini bepul ocha oladi.",
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
                    parse_mode="Markdown"
                )
            return

        if data.startswith("promo_cnt:"):
            try:
                bonus_val = max(1, int(data.split(":", 1)[1]))
            except ValueError:
                bonus_val = 10
            bot.answer_callback_query(call.id, f"{bonus_val} ta dars tanlandi")
            decks = load_decks()
            if decks:
                user_steps[ADMIN_ID] = {"step": "admin_promo_select_decks", "bonus": bonus_val, "selected": []}
                bot.send_message(
                    call.message.chat.id,
                    f"🎟 **Promo-kod uchun {bonus_val} ta dars tanlandi.**\n\n"
                    f"Aynan qaysi darslar ochilishini pastdan belgilang (🟢 yashil bo'ladi) va **✅ Tugallash** ni bosing,\n"
                    f"yoki **⏭ O'tib ketish** tugmasi orqali xohlagan {bonus_val} ta darsga ruxsat bering:",
                    reply_markup=_promo_decks_select_kb([], bonus_val),
                    parse_mode="Markdown"
                )
            else:
                user_steps[ADMIN_ID] = {"step": "admin_promo_custom", "bonus": bonus_val, "selected": []}
                kb = InlineKeyboardMarkup(row_width=1)
                kb.add(InlineKeyboardButton(f"⚡ Avtomatik kod yaratish (+{bonus_val} dars)", callback_data=f"gen_auto_promo:{bonus_val}"))
                bot.send_message(
                    call.message.chat.id,
                    f"🎟 **Promo-kod uchun +{bonus_val} ta dars tanlandi.**\n\n"
                    f"O'zingiz xohlagan kod nomini yozing yoki avtomatik yarating:",
                    reply_markup=kb,
                    parse_mode="Markdown"
                )
            return

        if data.startswith("promo_deck_toggle:"):
            try:
                mid = int(data.split(":", 1)[1])
            except ValueError:
                bot.answer_callback_query(call.id)
                return
            st_info = user_steps.get(ADMIN_ID)
            if not st_info or st_info.get("step") != "admin_promo_select_decks":
                bot.answer_callback_query(call.id, "⚠️ Avval 🎟 Promo yasash tugmasini bosing.", show_alert=True)
                return
            limit = int(st_info.get("bonus", 5))
            sel = [int(x) for x in st_info.get("selected", [])]
            if mid in sel:
                sel.remove(mid)
            else:
                if len(sel) >= limit:
                    bot.answer_callback_query(call.id, f"⚠️ Maksimal {limit} ta dars tanlash mumkin!", show_alert=True)
                    return
                sel.append(mid)
            st_info["selected"] = sel
            bot.answer_callback_query(call.id, f"Tanlangan: {len(sel)}/{limit}")
            try:
                bot.edit_message_reply_markup(
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
                    reply_markup=_promo_decks_select_kb(sel, limit)
                )
            except Exception:
                pass
            return

        if data == "promo_deck_done":
            st_info = user_steps.get(ADMIN_ID)
            if not st_info or st_info.get("step") != "admin_promo_select_decks":
                bot.answer_callback_query(call.id, "⚠️ Sessiya tugagan.", show_alert=True)
                return
            sel = [int(x) for x in st_info.get("selected", [])]
            if not sel:
                bot.answer_callback_query(call.id, "⚠️ Kamida 1 ta dars tanlang yoki O'tib ketish ni bosing!", show_alert=True)
                return
            bonus_val = len(sel)
            user_steps[ADMIN_ID] = {"step": "admin_promo_custom", "bonus": bonus_val, "selected": sel}
            bot.answer_callback_query(call.id, f"✅ {bonus_val} ta dars belgilandi!")
            kb = InlineKeyboardMarkup(row_width=1)
            kb.add(InlineKeyboardButton(f"⚡ Avtomatik kod yaratish (aniq {bonus_val} ta dars)", callback_data=f"gen_auto_promo:{bonus_val}"))
            bot.edit_message_text(
                f"🎯 **Aniq {bonus_val} ta dars tanlandi!**\n\n"
                f"Endi o'zingiz xohlagan promo-kod nomini yozing yoki avtomatik yarating:",
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                reply_markup=kb,
                parse_mode="Markdown"
            )
            return

        if data == "promo_deck_skip":
            st_info = user_steps.get(ADMIN_ID)
            if not st_info or st_info.get("step") != "admin_promo_select_decks":
                bot.answer_callback_query(call.id, "⚠️ Sessiya tugagan.", show_alert=True)
                return
            bonus_val = int(st_info.get("bonus", 10))
            user_steps[ADMIN_ID] = {"step": "admin_promo_custom", "bonus": bonus_val, "selected": []}
            bot.answer_callback_query(call.id, f"⏭ Xohlagan {bonus_val} ta dars rejimi")
            kb = InlineKeyboardMarkup(row_width=1)
            kb.add(InlineKeyboardButton(f"⚡ Avtomatik kod yaratish (xohlagan +{bonus_val} dars)", callback_data=f"gen_auto_promo:{bonus_val}"))
            bot.edit_message_text(
                f"✨ **Xohlagan +{bonus_val} ta dars rejimi tanlandi!**\n\n"
                f"Endi o'zingiz xohlagan promo-kod nomini yozing yoki avtomatik yarating:",
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                reply_markup=kb,
                parse_mode="Markdown"
            )
            return

        if data == "gen_auto_promo" or data.startswith("gen_auto_promo:"):
            bonus_val = 10
            if ":" in data:
                try:
                    bonus_val = max(1, int(data.split(":", 1)[1]))
                except ValueError:
                    bonus_val = 10
            st_info = user_steps.pop(ADMIN_ID, None) or {}
            spec_decks = list(st_info.get("selected") or [])
            code = create_promo_code("", bonus=bonus_val, max_uses=1, specific_decks=spec_decks)
            mode_info = f"🎯 Aniq belgilangan **{len(spec_decks)} ta dars**" if spec_decks else f"✨ Xohlagan **+{bonus_val} ta dars**"
            bot.answer_callback_query(call.id, "✅ Kod yaratildi!")
            bot.send_message(
                call.message.chat.id,
                f"✅ **Avtomatik promo-kod yaratildi!**\n\n"
                f"🎟 Kod: `{code}`\n"
                f"📚 Imkoniyati: {mode_info} (1 kishilik)",
                parse_mode="Markdown"
            )
            return

        if data == "confirm_reset_stats":
            removed_users_cnt, kicked_ch2_cnt = cleanup_inactive_subscribers(notify_admin=False)
            st = load_state()
            st["deck_views"] = {}
            st["total_views"] = 0
            for u in st.get("users", {}).values():
                u["views"] = 0

            promos = st.get("promos", {})
            kept_promos = {}
            removed_promos_cnt = 0
            for code, p in promos.items():
                used_cnt = len(p.get("used_by", []))
                max_uses = int(p.get("max_uses", 1))
                if used_cnt >= max_uses:
                    removed_promos_cnt += 1
                    continue
                kept_promos[code] = p
            st["promos"] = kept_promos

            save_state(st)
            bot.answer_callback_query(call.id, "✅ Tozalash yakunlandi!")
            bot.edit_message_text(
                f"🔄 **Reset va tozalash muvaffaqiyatli yakunlandi!**\n\n"
                f"• Ko'rishlar statistikasi: **0** ga tushirildi\n"
                f"• O'chirilgan nofaol foydalanuvchilar ({INACTIVE_DAYS_LIMIT}+ kun): **{removed_users_cnt} ta**\n"
                f"• 2-kanaldan chiqarilgan obunachilar: **{kicked_ch2_cnt} ta**\n"
                f"• O'chirilgan ishlatilgan promo-kodlar: **{removed_promos_cnt} ta**",
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                parse_mode="Markdown"
            )
            return

        if data == "cancel_reset_stats":
            bot.answer_callback_query(call.id, "Bekor qilindi")
            bot.delete_message(call.message.chat.id, call.message.message_id)
            return

        if data.startswith("inspect_uid:"):
            uid = int(data.split(":", 1)[1])
            bot.answer_callback_query(call.id)
            send_admin_user_inspection(call.message.chat.id, uid)
            return

        if data.startswith("block_uid:"):
            uid = int(data.split(":", 1)[1])
            key, u = find_user_by_uid(uid)
            if u is not None:
                if int(u.get("tg_id", 0)) == ADMIN_ID:
                    bot.answer_callback_query(call.id, "⚠️ Admin akkauntini bloklab bo'lmaydi!", show_alert=True)
                    return
                st = load_state()
                st["users"][key]["blocked"] = True
                save_state(st)
                u_updated = st["users"][key]
                bot.answer_callback_query(call.id, f"⛔ ID:{uid} bloklandi!", show_alert=True)
                bot.edit_message_text(
                    f"⛔ **Foydalanuvchi bloklandi!**\n"
                    f"🆔 ID: `{uid}` | **{esc_md(u_updated['name'])}** (`{u_updated.get('phone') or ''}`)",
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
                    reply_markup=_user_inspection_kb(u_updated),
                    parse_mode="Markdown"
                )
            else:
                bot.answer_callback_query(call.id, "Topilmadi")
            return

        if data.startswith("unblock_uid:"):
            uid = int(data.split(":", 1)[1])
            key, u = find_user_by_uid(uid)
            if u is not None:
                st = load_state()
                st["users"][key]["blocked"] = False
                st["users"][key]["promo_locked"] = False
                st["users"][key]["promo_fails"] = 0
                save_state(st)
                u_updated = st["users"][key]
                bot.answer_callback_query(call.id, f"✅ ID:{uid} blokdan chiqarildi!", show_alert=True)
                bot.edit_message_text(
                    f"✅ **Foydalanuvchi bloklanmadi / faol holatda!**\n"
                    f"🆔 ID: `{uid}` | **{esc_md(u_updated['name'])}** (`{u_updated.get('phone') or ''}`)",
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
                    reply_markup=_user_inspection_kb(u_updated),
                    parse_mode="Markdown"
                )
            else:
                bot.answer_callback_query(call.id, "Topilmadi")
            return

        if data.startswith("unlock_promo_uid:"):
            uid = int(data.split(":", 1)[1])
            key, u = find_user_by_uid(uid)
            if u is not None:
                st = load_state()
                st["users"][key]["promo_locked"] = False
                st["users"][key]["promo_fails"] = 0
                save_state(st)
                u_updated = st["users"][key]
                bot.answer_callback_query(call.id, f"🔓 ID:{uid} promo bloki ochildi!", show_alert=True)
                bot.edit_message_text(
                    f"🔓 **Promo-kod bo'limi qayta ochildi!**\n"
                    f"🆔 ID: `{uid}` | **{esc_md(u_updated['name'])}** (`{u_updated.get('phone') or ''}`)",
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
                    reply_markup=_user_inspection_kb(u_updated),
                    parse_mode="Markdown"
                )
            else:
                bot.answer_callback_query(call.id, "Topilmadi")
            return

        if data.startswith("ask_del_uid:"):
            uid = int(data.split(":", 1)[1])
            key, u = find_user_by_uid(uid)
            if u is None:
                bot.answer_callback_query(call.id, "Topilmadi")
                return
            if int(u.get("tg_id", 0)) == ADMIN_ID:
                bot.answer_callback_query(call.id, "⚠️ Admin akkauntini o'chirib bo'lmaydi!", show_alert=True)
                return
            bot.answer_callback_query(call.id)
            kb = InlineKeyboardMarkup(row_width=2)
            kb.add(
                InlineKeyboardButton("🗑 Ha, o'chirilsin", callback_data=f"confirm_del_uid:{uid}"),
                InlineKeyboardButton("↩️ Orqaga", callback_data=f"cancel_del_uid:{uid}"),
            )
            bot.edit_message_text(
                f"⚠️ **Foydalanuvchini bazadan butunlay o'chirishni tasdiqlaysizmi?**\n\n"
                f"🆔 ID: `{uid}` | **{esc_md(u['name'])}** (`{u.get('phone') or 'raqamsiz'}`)",
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                reply_markup=kb,
                parse_mode="Markdown"
            )
            return

        if data.startswith("cancel_del_uid:"):
            uid = int(data.split(":", 1)[1])
            key, u = find_user_by_uid(uid)
            bot.answer_callback_query(call.id, "Bekor qilindi")
            if u is not None:
                status = "⛔ BLOKLANGAN" if u.get("blocked") else "✅ FAOL"
                bot.edit_message_text(
                    f"🛡 **Foydalanuvchi:** `ID:{uid}` | **{esc_md(u['name'])}** — **{status}**",
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
                    reply_markup=_user_inspection_kb(u),
                    parse_mode="Markdown"
                )
            return

        if data.startswith("confirm_del_uid:"):
            uid = int(data.split(":", 1)[1])
            key, u = find_user_by_uid(uid)
            if u is not None:
                if int(u.get("tg_id", 0)) == ADMIN_ID:
                    bot.answer_callback_query(call.id, "⚠️ Admin akkauntini o'chirib bo'lmaydi!", show_alert=True)
                    return
                st = load_state()
                removed = st["users"].pop(key, None)
                save_state(st)
                bot.answer_callback_query(call.id, f"🗑 ID:{uid} bazadan o'chirildi!", show_alert=True)
                bot.edit_message_text(
                    f"🗑 **Foydalanuvchi bazadan o'chirildi!**\n"
                    f"🆔 ID: `{uid}` | **{esc_md((removed or u).get('name', ''))}**",
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
                    parse_mode="Markdown"
                )
            else:
                bot.answer_callback_query(call.id, "Topilmadi")
            return

    bot.answer_callback_query(call.id)


# ==================== SILENT CHANNEL AUTO-UPLOAD ====================

def build_channel_upload_table() -> str:
    decks = load_decks()
    if not decks:
        return "📚 Hozircha yuklangan darslar yo'q."
    lines = [
        f"📋 **Yuklangan darslar jadvali (jami: {len(decks)} ta)**\n",
        "| # | Mavzu | Turi | Bet |",
        "| - | - | - | - |"
    ]
    total_slides = 0
    for i, d in enumerate(decks, start=1):
        title = esc_md(str(d.get("title", f"Dars {i}")).replace("|", "/").strip())
        dtype = str(d.get("doc_type") or "-").upper().replace("|", "/")
        cnt = len(d.get("slides", []))
        total_slides += cnt
        lines.append(f"| {i} | {title} | {dtype} | {cnt} |")
    lines.append(f"\n📄 Jami sahifalar: **{total_slides} ta**")
    return "\n".join(lines)


def notify_admin_channel_table(added_topic: str, added_pages_cnt: int):
    if not ADMIN_ID:
        return
    try:
        tbl = build_channel_upload_table()
        msg = (
            f"✅ **Kanaldan yangi material qo'shildi:** **{esc_md(added_topic)}** (+{added_pages_cnt} bet)\n\n"
            f"{tbl}"
        )
        bot.send_message(ADMIN_ID, msg, parse_mode="Markdown")
    except Exception as e:
        print(f"[Admin table notify error]: {e}")


def handle_channel_material_bg(message):
    try:
        raw_caption = (message.caption or "").strip()

        if message.photo:
            photo_obj = message.photo[-1]
            file_info = bot.get_file(photo_obj.file_id)
            data = bot.download_file(file_info.file_path)
            topic_title, note = parse_topic_meta(raw_caption, "Kanal rasmlari")
            img = Image.open(io.BytesIO(data)).convert("RGB")
            out = put_mem_image(img, f"p_{message.message_id}")
            pages = [{"title": note or topic_title, "image": out}]
            add_slides_to_topic(
                topic_title, pages, msg_id=message.message_id,
                file_name=topic_title, doc_type="img", raw_caption=raw_caption,
                file_id=photo_obj.file_id, media_type="photo"
            )
            notify_admin_channel_table(topic_title, len(pages))
            return

        if message.document:
            doc_obj = message.document
            fname = doc_obj.file_name or f"file_{message.message_id}"
            ext = os.path.splitext(fname)[1].lower()
            doc_type = ext.lstrip(".")
            file_title = clean_topic_name(os.path.splitext(fname)[0])

            file_info = bot.get_file(doc_obj.file_id)
            raw_bytes = bot.download_file(file_info.file_path)
            local_doc = os.path.join(TMP_DIR, f"{message.message_id}_{fname}")
            with open(local_doc, "wb") as f:
                f.write(raw_bytes)

            try:
                inside_title = extract_topic_from_doc(local_doc, ext)
                fallback_topic = file_title or inside_title or "Yangi dars"
                topic_title, _ = parse_topic_meta(raw_caption, fallback_topic)

                prefix = f"d_{message.message_id}"
                if ext == ".pdf":
                    pages = process_pdf(local_doc, prefix, topic_title)
                elif ext == ".pptx":
                    pages = process_pptx(local_doc, prefix, topic_title)
                elif ext == ".docx":
                    pages = process_docx(local_doc, prefix, topic_title)
                elif ext == ".xlsx":
                    pages = process_xlsx(local_doc, prefix, topic_title)
                else:
                    out = render_text_slide_webp(topic_title, f"Fayl: {fname}\nFormat: {ext}", f"{prefix}_info")
                    pages = [{"title": fname, "image": out}]

                add_slides_to_topic(
                    topic_title, pages, msg_id=message.message_id,
                    file_name=fname, doc_type=doc_type, raw_caption=raw_caption,
                    file_id=doc_obj.file_id, media_type="document"
                )
                notify_admin_channel_table(topic_title, len(pages))
            finally:
                try:
                    if os.path.exists(local_doc):
                        os.remove(local_doc)
                except Exception:
                    pass
    except Exception as e:
        print(f"[Channel material error]: {e}")


@bot.channel_post_handler(content_types=["photo", "document"])
def on_channel_material(message):
    if message.chat.id != CHANNEL_ID1:
        return
    threading.Thread(target=handle_channel_material_bg, args=(message,), daemon=True).start()


def _graceful_shutdown_handler(signum, frame):
    print(f"[Shutdown] Signal {signum} qabul qilindi — 2-kanalga oxirgi backup saqlanmoqda...")
    try:
        sync_backup_to_channel(force=True)
    except Exception as e:
        print(f"[Shutdown backup error]: {e}")
    raise SystemExit(0)


if __name__ == "__main__":
    signal.signal(signal.SIGTERM, _graceful_shutdown_handler)
    signal.signal(signal.SIGINT, _graceful_shutdown_handler)

    # 1. Lokal fayllarni o'qish va 2-kanaldagi qadalgan JSON backupdan to'liq tiklash
    load_state()
    load_decks_meta()
    restored_ok, restored_info = restore_from_backup_channel()
    if not restored_ok and CHANNEL_ID2:
        # Birinchi marta ishga tushganda 2-kanalda qadalgan JSON xabarni yaratib qo'yamiz
        schedule_backup_sync()

    # 2. Web serverni darhol ishga tushiramiz
    t = threading.Thread(target=run_web, daemon=True)
    t.start()

    # 3. 2-kanaldagi yagona qadalgan JSON backupni real vaqtda yangilovchi fon oqimi
    threading.Thread(target=backup_worker_loop, daemon=True).start()

    # 4. Tiklangan darslardan oxirgi 180 sahifani server RAMiga oldindan yuklab tayyorlaymiz
    threading.Thread(target=preload_latest_decks, args=(MAX_RAM_IMAGES,), daemon=True).start()

    # 5. 1-kanal sinxronizatsiyasi va 2-kanal 1 oylik nofaollarni avtomatik tozalash sikllari
    threading.Thread(target=channel_sync_loop, daemon=True).start()
    threading.Thread(target=inactive_cleanup_loop, daemon=True).start()

    print(f"Web sahifa ishga tushdi: http://127.0.0.1:{WEB_PORT} (Public/LAN: {base_web_url()})")
    print(f"Backup tiklash holati: {restored_info}")
    print(f"Oxirgi {MAX_RAM_IMAGES} sahifa serverga oldindan yuklanmoqda...")
    print(f"Bot ishga tushdi (CHANNEL_ID1={CHANNEL_ID1}, CHANNEL_ID2={CHANNEL_ID2})...")
    bot.infinity_polling(allowed_updates=["message", "callback_query", "channel_post"])
