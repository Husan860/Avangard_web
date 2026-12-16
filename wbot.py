import os
import io
import re
import gc
import json
import time
import hmac
import struct
import ctypes
import hashlib
import secrets
import shutil
import socket
import subprocess
import threading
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
    import fitz  # pymupdf (C/C++ MuPDF engine)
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
CHANNEL_ID1 = int(os.getenv("CHANNEL_ID1", os.getenv("CHANNEL_ID", "0")))
CHANNEL_ID2 = int(os.getenv("CHANNEL_ID2", "0"))
WEB_PORT = int(os.getenv("PORT", os.getenv("WEB_PORT", "5000")))
RENDER_URL = (os.getenv("RENDER_EXTERNAL_URL") or os.getenv("WEB_URL") or os.getenv("APP_URL") or "").strip().rstrip("/")

# Server restart bo'lganda ham tokenlar o'zgarmasligi uchun barqaror SECRET_KEY
_env_secret = (os.getenv("SECRET_KEY") or "").strip()
if _env_secret:
    SECRET_KEY = _env_secret
elif BOT_TOKEN:
    SECRET_KEY = hashlib.sha256(f"avangard_stable_key:{BOT_TOKEN}".encode("utf-8")).hexdigest()[:48]
else:
    SECRET_KEY = secrets.token_hex(24)

# Server RAM himoyasi (512 MB Render uchun optimal LRU kesh)
MAX_RAM_IMAGES = int(os.getenv("MAX_RAM_IMAGES", "75"))
MAX_DISK_CACHED_DOCS = int(os.getenv("MAX_DISK_CACHED_DOCS", "6"))

# Xavfsizlik limitlari (2 ta to'liq darsni telefon keshiga avto-yuklashga moslangan)
DAILY_IMG_LIMIT = int(os.getenv("DAILY_IMG_LIMIT", "1200"))
MINUTE_IMG_LIMIT = int(os.getenv("MINUTE_IMG_LIMIT", "450"))
PROMO_MAX_ATTEMPTS = int(os.getenv("PROMO_MAX_ATTEMPTS", "15"))
INACTIVE_DAYS_LIMIT = int(os.getenv("INACTIVE_DAYS_LIMIT", "30"))

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TMP_DIR = os.path.join(BASE_DIR, "tmp_docs")
STATE_FILE = os.path.join(BASE_DIR, "bot_state.json")
DECKS_META_FILE = os.path.join(BASE_DIR, "decks_meta.json")
BACKUP_FILENAME = "avangard_backup.json"

os.makedirs(TMP_DIR, exist_ok=True)


# ==================== C++ NATIVE ACCELERATION ENGINE ====================

CPP_FAST_SOURCE = r"""
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <algorithm>

extern "C" {

// GIL-free C++ bilinear RGB image downscaler
int fast_downscale_rgb(
    const uint8_t* src, int src_w, int src_h,
    uint8_t* dst, int dst_w, int dst_h
) {
    if (!src || !dst || src_w <= 0 || src_h <= 0 || dst_w <= 0 || dst_h <= 0) {
        return -1;
    }
    const float scale_x = static_cast<float>(src_w) / static_cast<float>(dst_w);
    const float scale_y = static_cast<float>(src_h) / static_cast<float>(dst_h);

    for (int y = 0; y < dst_h; ++y) {
        float fy = (y + 0.5f) * scale_y - 0.5f;
        int y0 = static_cast<int>(fy);
        if (y0 < 0) y0 = 0;
        int y1 = std::min(y0 + 1, src_h - 1);
        float wy = fy - static_cast<float>(y0);
        if (wy < 0.0f) wy = 0.0f;
        const float wy_inv = 1.0f - wy;

        const uint8_t* row0 = src + static_cast<size_t>(y0) * src_w * 3;
        const uint8_t* row1 = src + static_cast<size_t>(y1) * src_w * 3;
        uint8_t* out_row = dst + static_cast<size_t>(y) * dst_w * 3;

        for (int x = 0; x < dst_w; ++x) {
            float fx = (x + 0.5f) * scale_x - 0.5f;
            int x0 = static_cast<int>(fx);
            if (x0 < 0) x0 = 0;
            int x1 = std::min(x0 + 1, src_w - 1);
            float wx = fx - static_cast<float>(x0);
            if (wx < 0.0f) wx = 0.0f;
            const float wx_inv = 1.0f - wx;

            const float w00 = wy_inv * wx_inv;
            const float w01 = wy_inv * wx;
            const float w10 = wy * wx_inv;
            const float w11 = wy * wx;

            const uint8_t* p00 = row0 + x0 * 3;
            const uint8_t* p01 = row0 + x1 * 3;
            const uint8_t* p10 = row1 + x0 * 3;
            const uint8_t* p11 = row1 + x1 * 3;

            out_row[x * 3 + 0] = static_cast<uint8_t>(p00[0] * w00 + p01[0] * w01 + p10[0] * w10 + p11[0] * w11 + 0.5f);
            out_row[x * 3 + 1] = static_cast<uint8_t>(p00[1] * w00 + p01[1] * w01 + p10[1] * w10 + p11[1] * w11 + 0.5f);
            out_row[x * 3 + 2] = static_cast<uint8_t>(p00[2] * w00 + p01[2] * w01 + p10[2] * w10 + p11[2] * w11 + 0.5f);
        }
    }
    return 0;
}

// Single-pass C++ binary frame packer: [uint32_le index][uint32_le len][bytes...]
int pack_chunk_frames(
    int count,
    const uint32_t* indices,
    const uint32_t* lengths,
    const uint8_t* const* buffers,
    uint8_t* out_buf,
    size_t out_capacity
) {
    if (count < 0 || !out_buf) return -1;
    size_t offset = 0;
    for (int i = 0; i < count; ++i) {
        uint32_t idx = indices[i];
        uint32_t len = lengths[i];
        if (offset + 8 + static_cast<size_t>(len) > out_capacity) {
            return -2;
        }
        std::memcpy(out_buf + offset, &idx, 4);
        std::memcpy(out_buf + offset + 4, &len, 4);
        if (len > 0 && buffers[i] != nullptr) {
            std::memcpy(out_buf + offset + 8, buffers[i], len);
        }
        offset += 8 + static_cast<size_t>(len);
    }
    return static_cast<int>(offset);
}

}
"""

_cpp_lib = None


def init_cpp_accelerator():
    global _cpp_lib
    try:
        ext = ".dll" if os.name == "nt" else ".so"
        so_path = os.path.join(TMP_DIR, f"libavangard_fast{ext}")
        cpp_path = os.path.join(TMP_DIR, "avangard_fast.cpp")
        if not os.path.exists(so_path):
            compiler = shutil.which("g++") or shutil.which("clang++")
            if not compiler:
                return None
            with open(cpp_path, "w", encoding="utf-8") as f:
                f.write(CPP_FAST_SOURCE)
            cmd = [compiler, "-O3", "-shared", cpp_path, "-o", so_path]
            if os.name != "nt":
                cmd.insert(2, "-fPIC")
            res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=25)
            if res.returncode != 0 or not os.path.exists(so_path):
                return None

        lib = ctypes.CDLL(so_path)
        lib.fast_downscale_rgb.argtypes = [
            ctypes.c_char_p, ctypes.c_int, ctypes.c_int,
            ctypes.c_char_p, ctypes.c_int, ctypes.c_int,
        ]
        lib.fast_downscale_rgb.restype = ctypes.c_int

        lib.pack_chunk_frames.argtypes = [
            ctypes.c_int,
            ctypes.POINTER(ctypes.c_uint32),
            ctypes.POINTER(ctypes.c_uint32),
            ctypes.POINTER(ctypes.c_char_p),
            ctypes.c_char_p,
            ctypes.c_size_t,
        ]
        lib.pack_chunk_frames.restype = ctypes.c_int
        _cpp_lib = lib
        print("[C++ Accelerator OK]: libavangard_fast faollashtirildi.")
        return lib
    except Exception as e:
        print(f"[C++ Accelerator fallback]: {e}")
        return None


init_cpp_accelerator()


def fast_resize_rgb_image(img: Image.Image, max_w: int = 1160) -> Image.Image:
    if img.mode != "RGB":
        img = img.convert("RGB")
    if img.width <= max_w:
        return img
    ratio = max_w / float(img.width)
    new_w = max_w
    new_h = max(1, int(img.height * ratio))

    if _cpp_lib is not None:
        try:
            src_bytes = img.tobytes()
            dst_buf = ctypes.create_string_buffer(new_w * new_h * 3)
            rc = _cpp_lib.fast_downscale_rgb(
                src_bytes, img.width, img.height,
                dst_buf, new_w, new_h
            )
            if rc == 0:
                return Image.frombytes("RGB", (new_w, new_h), dst_buf.raw)
        except Exception:
            pass

    return img.resize((new_w, new_h), Image.Resampling.BILINEAR)


def pack_binary_frames(frames: list[tuple[int, bytes]]) -> bytes:
    """
    Bir nechta WebP sahifalarni yagona tezkor binar oqimga joylaydi:
    [uint32_le count] + har bir sahifa uchun [uint32_le page_idx][uint32_le length][webp_bytes]
    """
    cnt = len(frames)
    header = struct.pack("<I", cnt)
    if cnt == 0:
        return header

    total_payload = sum(8 + len(b) for _, b in frames)
    if _cpp_lib is not None:
        try:
            indices_arr = (ctypes.c_uint32 * cnt)(*[int(i) for i, _ in frames])
            lengths_arr = (ctypes.c_uint32 * cnt)(*[len(b) for _, b in frames])
            buffers_arr = (ctypes.c_char_p * cnt)(*[b for _, b in frames])
            out_buf = ctypes.create_string_buffer(total_payload)
            written = _cpp_lib.pack_chunk_frames(
                cnt, indices_arr, lengths_arr, buffers_arr, out_buf, total_payload
            )
            if written == total_payload:
                return header + out_buf.raw
        except Exception:
            pass

    out = bytearray(4 + total_payload)
    out[0:4] = header
    pos = 4
    for idx, raw in frames:
        ln = len(raw)
        struct.pack_into("<II", out, pos, int(idx), ln)
        pos += 8
        out[pos:pos + ln] = raw
        pos += ln
    return bytes(out)


bot = telebot.TeleBot(BOT_TOKEN, threaded=True, num_threads=4)
app = Flask(__name__)

# ==================== PERSISTENT META + LRU RAM CACHE ====================
MEM_DECKS = []
MEM_IMAGES = OrderedDict()
mem_lock = threading.Lock()
state_lock = threading.Lock()
doc_prep_locks = {}
doc_prep_master_lock = threading.Lock()
page_render_locks = {}
page_render_master_lock = threading.Lock()
render_semaphore = threading.Semaphore(2)
sync2_lock = threading.Lock()
warming_lessons = set()
warming_lock = threading.Lock()
user_steps = {}

last_phone_prompt = {}
phone_prompt_lock = threading.Lock()

# ==================== RATE LIMIT ====================
rate_lock = threading.Lock()
user_daily_reqs = {}
user_minute_reqs = {}


def _get_doc_lock(msg_id: int) -> threading.Lock:
    with doc_prep_master_lock:
        lk = doc_prep_locks.get(msg_id)
        if lk is None:
            lk = threading.Lock()
            doc_prep_locks[msg_id] = lk
        return lk


def _get_page_lock(key: str) -> threading.Lock:
    with page_render_master_lock:
        lk = page_render_locks.get(key)
        if lk is None:
            lk = threading.Lock()
            page_render_locks[key] = lk
        return lk


def esc_md(text) -> str:
    s = str(text or "")
    for ch in ("\\", "_", "*", "`", "["):
        s = s.replace(ch, "\\" + ch)
    return s


def get_daily_img_usage(tg_id: int) -> tuple[int, int]:
    today = int(time.time() // 86400)
    with rate_lock:
        rec = user_daily_reqs.get(tg_id)
        if not rec or rec["day"] != today:
            used = 0
        else:
            used = int(rec.get("count", 0))
    remain = max(0, DAILY_IMG_LIMIT - used)
    return used, remain


def check_img_rate_limit(tg_id: int, cost: int = 1, is_batch: bool = False) -> tuple[bool, str]:
    if tg_id == ADMIN_ID:
        return True, ""

    now = time.time()
    today = int(now // 86400)
    step = max(1, int(cost))

    with rate_lock:
        if not is_batch:
            recent = [t for t in user_minute_reqs.get(tg_id, []) if now - t < 60]
            if len(recent) >= MINUTE_IMG_LIMIT:
                user_minute_reqs[tg_id] = recent
                return False, "Juda tez so'rov yuborildi. Biroz kuting."
            recent.append(now)
            user_minute_reqs[tg_id] = recent

        rec = user_daily_reqs.get(tg_id)
        if not rec or rec["day"] != today:
            if step > DAILY_IMG_LIMIT:
                return False, f"Kunlik limit ({DAILY_IMG_LIMIT} ta sahifa) tugadi."
            user_daily_reqs[tg_id] = {"day": today, "count": step}
            return True, ""

        if rec["count"] + step > DAILY_IMG_LIMIT:
            return False, f"Kunlik limit ({DAILY_IMG_LIMIT} ta sahifa) tugadi. Ertaga qayta urining."

        rec["count"] += step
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
        url = RENDER_URL
        if url.startswith("http://") and "localhost" not in url and "127.0.0.1" not in url:
            url = "https://" + url[len("http://"):]
        return url
    return f"http://{get_local_ip()}:{WEB_PORT}"


# ==================== USER, PROMO & STATS DATABASE + CHANNEL_ID2 BACKUP ====================

def default_state() -> dict:
    return {
        "next_uid": 1001,
        "red_button_active": False,
        "backup_msg_id": 0,
        "deleted_msg_ids": [],
        "users": {},
        "promos": {},
        "deck_views": {},
        "total_views": 0
    }


def _build_backup_payload(st: dict) -> bytes:
    with mem_lock:
        decks_snapshot = [
            {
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
            }
            for d in MEM_DECKS
        ]
    payload = {
        "backup_version": 2,
        "updated_at": int(time.time()),
        "state": st,
        "decks_meta": decks_snapshot
    }
    return json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")


def sync_backup_to_channel2(force_new: bool = False) -> tuple[bool, str]:
    if not CHANNEL_ID2 or not BOT_TOKEN:
        return False, "CHANNEL_ID2 yoki BOT_TOKEN sozlanmagan"
    with sync2_lock:
        st = load_state()
        raw_bytes = _build_backup_payload(st)
        users = st.get("users", {})
        verified_cnt = sum(1 for u in users.values() if u.get("phone"))
        caption = (
            f"📊 <b>Avangard Baza va Statistika (Avto-yangilanuvchi)</b>\n"
            f"👥 Jami obunachilar: <b>{len(users)}</b> (📱 Kontaktli: <b>{verified_cnt}</b>)\n"
            f"📚 Faol darslar: <b>{len(load_decks())}</b>\n"
            f"👁 Umumiy ko'rishlar: <b>{st.get('total_views', 0)}</b>\n"
            f"🕒 Yangilangan: <code>{time.strftime('%Y-%m-%d %H:%M:%S')}</code>"
        )

        msg_id = int(st.get("backup_msg_id") or 0)
        bio = io.BytesIO(raw_bytes)
        bio.name = BACKUP_FILENAME

        if msg_id > 0 and not force_new:
            try:
                media = InputMediaDocument(media=bio, caption=caption, parse_mode="HTML")
                bot.edit_message_media(
                    chat_id=CHANNEL_ID2,
                    message_id=msg_id,
                    media=media
                )
                try:
                    bot.pin_chat_message(chat_id=CHANNEL_ID2, message_id=msg_id, disable_notification=True)
                except Exception:
                    pass
                return True, "Mavjud backup fayli yangilandi"
            except Exception as e:
                err_txt = str(e).lower()
                if "message is not modified" in err_txt:
                    return True, "Baza allaqachon eng oxirgi holatda"
                if "retry after" in err_txt:
                    return False, f"Telegram vaqtinchalik cheklovi: {e}"

        try:
            bio2 = io.BytesIO(raw_bytes)
            bio2.name = BACKUP_FILENAME
            sent = bot.send_document(
                chat_id=CHANNEL_ID2,
                document=bio2,
                caption=caption,
                parse_mode="HTML"
            )
            with state_lock:
                cur_st = _read_state_unlocked()
                cur_st["backup_msg_id"] = int(sent.message_id)
                _write_state_unlocked(cur_st)
            try:
                bot.pin_chat_message(chat_id=CHANNEL_ID2, message_id=sent.message_id, disable_notification=True)
            except Exception:
                pass
            return True, "Yangi backup fayli yaratildi va pin qilindi"
        except Exception as e:
            print(f"[CHANNEL_ID2 backup send error]: {e}")
            return False, str(e)


_backup_timer_lock = threading.Lock()
_backup_pending = False


def schedule_channel2_sync(delay: float = 2.5):
    global _backup_pending
    if not CHANNEL_ID2:
        return
    with _backup_timer_lock:
        if _backup_pending:
            return
        _backup_pending = True

    def _worker():
        global _backup_pending
        time.sleep(delay)
        with _backup_timer_lock:
            _backup_pending = False
        sync_backup_to_channel2()

    threading.Thread(target=_worker, daemon=True).start()


def apply_backup_payload(raw_bytes: bytes, source_msg_id: int = 0) -> tuple[bool, str]:
    try:
        parsed = json.loads(raw_bytes.decode("utf-8"))
    except Exception as e:
        return False, f"JSON o'qishda xato: {e}"

    if not isinstance(parsed, dict):
        return False, "Noto'g'ri JSON tuzilmasi."

    incoming_state = parsed.get("state") if isinstance(parsed.get("state"), dict) else parsed
    incoming_decks = parsed.get("decks_meta") if isinstance(parsed.get("decks_meta"), list) else None

    with state_lock:
        cur_st = _read_state_unlocked()
        merged = default_state()
        merged.update(cur_st)

        merged_users = dict(incoming_state.get("users") or {})
        for k, u in (cur_st.get("users") or {}).items():
            if k not in merged_users:
                merged_users[k] = u
            else:
                inc_u = merged_users[k]
                inc_u["quota"] = max(int(inc_u.get("quota", 2)), int(u.get("quota", 2)))
                inc_u["views"] = max(int(inc_u.get("views", 0)), int(u.get("views", 0)))
                inc_u["unlocked_decks"] = sorted(set(
                    [int(x) for x in inc_u.get("unlocked_decks", [])] +
                    [int(x) for x in u.get("unlocked_decks", [])]
                ))
                if not inc_u.get("phone") and u.get("phone"):
                    inc_u["phone"] = u["phone"]
                if u.get("accepted_terms"):
                    inc_u["accepted_terms"] = True
                if u.get("blocked"):
                    inc_u["blocked"] = True
                merged_users[k] = inc_u

        merged_promos = dict(incoming_state.get("promos") or {})
        for code, p in (cur_st.get("promos") or {}).items():
            if code not in merged_promos:
                merged_promos[code] = p

        merged_deck_views = dict(incoming_state.get("deck_views") or {})
        for mid, cnt in (cur_st.get("deck_views") or {}).items():
            merged_deck_views[mid] = max(int(merged_deck_views.get(mid, 0)), int(cnt))

        max_uid_from_users = max([1000] + [int(u.get("uid", 1000)) for u in merged_users.values()])
        merged["next_uid"] = max(
            int(incoming_state.get("next_uid", 1001)),
            int(cur_st.get("next_uid", 1001)),
            max_uid_from_users + 1
        )
        merged_deleted = sorted(set(
            [int(x) for x in (incoming_state.get("deleted_msg_ids") or [])] +
            [int(x) for x in (cur_st.get("deleted_msg_ids") or [])]
        ))
        deleted_set = set(merged_deleted)

        merged["red_button_active"] = bool(incoming_state.get("red_button_active", cur_st.get("red_button_active", False)))
        merged["deleted_msg_ids"] = merged_deleted
        merged["users"] = merged_users
        merged["promos"] = merged_promos
        merged["deck_views"] = {k: v for k, v in merged_deck_views.items() if int(k) not in deleted_set}
        merged["total_views"] = max(int(incoming_state.get("total_views", 0)), int(cur_st.get("total_views", 0)))

        if source_msg_id > 0:
            merged["backup_msg_id"] = int(source_msg_id)
        elif int(incoming_state.get("backup_msg_id", 0)) > 0:
            merged["backup_msg_id"] = int(incoming_state["backup_msg_id"])

        _write_state_unlocked(merged)

    if incoming_decks is not None:
        with mem_lock:
            for i in range(len(MEM_DECKS) - 1, -1, -1):
                if int(MEM_DECKS[i].get("msg_id", 0)) in deleted_set:
                    _drop_deck_images_unlocked(MEM_DECKS.pop(i))

            existing_by_mid = {int(d.get("msg_id", 0)): d for d in MEM_DECKS}
            for item in incoming_decks:
                if isinstance(item, dict) and int(item.get("msg_id", 0)) > 0:
                    mid = int(item["msg_id"])
                    if mid not in deleted_set and mid not in existing_by_mid:
                        MEM_DECKS.append(item)
            save_decks_meta_unlocked()

    users_cnt = len(merged["users"])
    phones_cnt = sum(1 for u in merged["users"].values() if u.get("phone"))
    return True, f"Obunachilar: {users_cnt} ta (kontaktli: {phones_cnt} ta), ko'rishlar: {merged['total_views']}"


def restore_backup_from_channel2_on_startup():
    if not CHANNEL_ID2 or not BOT_TOKEN:
        return
    try:
        chat_info = bot.get_chat(CHANNEL_ID2)
        pinned = getattr(chat_info, "pinned_message", None)
        if pinned and getattr(pinned, "document", None):
            doc = pinned.document
            if (doc.file_name or "").lower().endswith(".json"):
                f_info = bot.get_file(doc.file_id)
                raw = bot.download_file(f_info.file_path)
                ok, info = apply_backup_payload(raw, source_msg_id=int(pinned.message_id))
                if ok:
                    print(f"[CHANNEL_ID2 startup restore OK]: {info}")
                    return
    except Exception as e:
        print(f"[CHANNEL_ID2 pinned restore check]: {e}")

    st = load_state()
    if st.get("users") or load_decks():
        schedule_channel2_sync(delay=1.5)


def _read_state_unlocked() -> dict:
    if not os.path.exists(STATE_FILE):
        st = default_state()
        with open(STATE_FILE, "w", encoding="utf-8") as f:
            json.dump(st, f, ensure_ascii=False, indent=2)
        return st
    try:
        with open(STATE_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            if not isinstance(data, dict):
                return default_state()
            for k, v in default_state().items():
                data.setdefault(k, v)
            return data
    except Exception:
        return default_state()


def _write_state_unlocked(st: dict):
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(st, f, ensure_ascii=False, indent=2)


def load_state() -> dict:
    with state_lock:
        return _read_state_unlocked()


def save_state(st: dict, sync_cloud: bool = True):
    with state_lock:
        _write_state_unlocked(st)
    if sync_cloud:
        schedule_channel2_sync()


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
        save_state(st, sync_cloud=True)
    else:
        changed = (u.get("name") != full_name) or (u.get("username") != username)
        u["name"] = full_name
        u["username"] = username
        u["last_active"] = now
        u.setdefault("promo_fails", 0)
        u.setdefault("promo_locked", False)
        if "accepted_terms" not in u:
            u["accepted_terms"] = bool(u.get("phone")) or (tg_user.id == ADMIN_ID)
        save_state(st, sync_cloud=changed)
    return u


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


# ==================== PERSISTENT META & LRU RAM CACHE ====================

def save_decks_meta_unlocked():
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
    """
    Rasmni C++ bilan tezlashtirilgan o'lchamga keltirib WEBP ga o'giradi va LRU RAM keshda saqlaydi.
    """
    img = fast_resize_rgb_image(img, max_w=1160)
    buf = io.BytesIO()
    img.save(buf, "WEBP", quality=76, method=2)
    key = key_base if key_base.endswith(".webp") else f"{key_base}.webp"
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


def has_mem_image(filename: str) -> bool:
    with mem_lock:
        return filename in MEM_IMAGES


def get_mem_image_count() -> int:
    with mem_lock:
        return len(MEM_IMAGES)


def _drop_deck_images_unlocked(deck: dict):
    for s in deck.get("slides", []):
        img_key = s.get("image")
        if img_key:
            MEM_IMAGES.pop(img_key, None)


def _cleanup_disk_cache_for_msg(msg_id: int):
    for suffix in (f"doc_{msg_id}_", f"native_{msg_id}.pdf"):
        try:
            for fn in os.listdir(TMP_DIR):
                if fn.startswith(suffix) or fn == suffix:
                    os.remove(os.path.join(TMP_DIR, fn))
        except Exception:
            pass


def _trim_disk_doc_cache():
    """Diskda ko'pi bilan MAX_DISK_CACHED_DOCS ta oxirgi dars faylini qoldiradi."""
    try:
        entries = []
        for fn in os.listdir(TMP_DIR):
            if fn.startswith("libavangard_fast") or fn == "avangard_fast.cpp":
                continue
            fp = os.path.join(TMP_DIR, fn)
            if os.path.isfile(fp):
                entries.append((os.path.getmtime(fp), fp))
        entries.sort(reverse=True)
        for _, old_fp in entries[MAX_DISK_CACHED_DOCS * 2:]:
            try:
                os.remove(old_fp)
            except Exception:
                pass
    except Exception:
        pass


def _cleanup_user_unlocked_msg_id(msg_id: int, mark_deleted: bool = False):
    st = load_state()
    changed = False
    if mark_deleted and int(msg_id) > 0:
        del_list = [int(x) for x in st.get("deleted_msg_ids", [])]
        if int(msg_id) not in del_list:
            del_list.append(int(msg_id))
            st["deleted_msg_ids"] = sorted(del_list)
            changed = True
    for u in st.get("users", {}).values():
        ul = u.get("unlocked_decks", [])
        if msg_id in ul:
            u["unlocked_decks"] = [x for x in ul if x != msg_id]
            changed = True
    if str(msg_id) in st.get("deck_views", {}):
        st["deck_views"].pop(str(msg_id), None)
        changed = True
    if changed:
        save_state(st, sync_cloud=True)


def remove_deck_by_msg_id(msg_id: int, mark_deleted: bool = True) -> str:
    removed_title = ""
    with mem_lock:
        for i, d in enumerate(MEM_DECKS):
            if int(d.get("msg_id", 0)) == int(msg_id):
                removed = MEM_DECKS.pop(i)
                _drop_deck_images_unlocked(removed)
                removed_title = removed.get("title", "")
                save_decks_meta_unlocked()
                break
    _cleanup_disk_cache_for_msg(int(msg_id))
    if removed_title or mark_deleted:
        _cleanup_user_unlocked_msg_id(int(msg_id), mark_deleted=mark_deleted)
        schedule_channel2_sync()
    return removed_title


def delete_lesson_and_channel_file(msg_id: int) -> tuple[bool, str, str]:
    deck = get_deck_by_msg_id(msg_id)
    title = deck.get("title", f"Dars #{msg_id}") if deck else f"Dars #{msg_id}"
    channel_note = "Veb va 2-kanal bazasidan o'chirildi"

    if CHANNEL_ID1 and int(msg_id) > 0:
        try:
            bot.delete_message(chat_id=CHANNEL_ID1, message_id=int(msg_id))
            channel_note = "1-kanal, veb va 2-kanal bazasidan butunlay o'chirildi"
        except Exception as e:
            err_txt = str(e).lower()
            if "message to delete not found" in err_txt or "message_id_invalid" in err_txt:
                channel_note = "Kanalda avval o'chirilgan ekan, bazadan tozalandi"
            else:
                channel_note = "Veb va 2-kanal bazasidan o'chirildi (1-kanalda 48 soat o'tgani sababli qoldi, lekin qayta o'qilmaydi)"

    removed_title = remove_deck_by_msg_id(int(msg_id), mark_deleted=True)
    sync_backup_to_channel2()
    final_title = removed_title or title
    return True, final_title, channel_note


def check_channel_post_exists(msg_id: int):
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
        time.sleep(0.25)
    return removed_cnt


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
    W, H = 1160, 652
    img = Image.new("RGB", (W, H), color=(248, 250, 252))
    draw = ImageDraw.Draw(img)

    draw.rectangle([0, 0, W, 84], fill=(15, 23, 42))
    title_font = get_font(28, bold=True)
    body_font = get_font(24, bold=False)
    meta_font = get_font(18, bold=True)

    clean_title = (title or "Dars sahifasi")[:65]
    draw.text((28, 25), clean_title, fill=(255, 255, 255), font=title_font)
    draw.text((W - 135, 30), f"{page_num}/{total_pages}", fill=(148, 163, 184), font=meta_font)

    lines = wrap_lines(draw, body or "", body_font, W - 88)
    y = 112
    line_height = 33
    for line in lines:
        if y + line_height > H - 56:
            draw.text((44, y), "... (davomi keyingi sahifada)", fill=(100, 116, 139), font=meta_font)
            break
        draw.text((44, y), line, fill=(30, 41, 59), font=body_font)
        y += line_height

    draw.line([(28, H - 44), (W - 28, H - 44)], fill=(203, 213, 225), width=2)
    draw.text((28, H - 34), "Web Slayd Ko'ruvchi • Avangard", fill=(100, 116, 139), font=meta_font)

    return put_mem_image(img, key_base)


# ==================== ON-DEMAND & C++ RENDERING ENGINE ====================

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


def convert_to_pdf_native(file_path: str, ext: str, pdf_out: str) -> str:
    if os.path.exists(pdf_out) and os.path.getsize(pdf_out) > 0:
        return pdf_out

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


def ensure_local_source_file(msg_id: int) -> tuple[str, str]:
    """
    Asl hujjatni (PDF/PPTX/DOCX/XLSX) vaqtinchalik disk keshida tayyorlaydi.
    """
    deck = get_deck_by_msg_id(msg_id)
    if deck is None:
        return "", ""

    fname = deck.get("file_name") or f"file_{msg_id}"
    ext = os.path.splitext(fname)[1].lower()
    safe_fname = re.sub(r"[^A-Za-z0-9._\-]", "_", fname)
    local_doc = os.path.join(TMP_DIR, f"doc_{msg_id}_{safe_fname}")
    native_pdf = os.path.join(TMP_DIR, f"native_{msg_id}.pdf")

    if ext == ".pdf" and os.path.exists(local_doc) and os.path.getsize(local_doc) > 0:
        os.utime(local_doc, None)
        return local_doc, ".pdf"

    if ext in (".pptx", ".docx", ".xlsx"):
        if os.path.exists(native_pdf) and os.path.getsize(native_pdf) > 0:
            os.utime(native_pdf, None)
            return native_pdf, ".pdf"
        if os.path.exists(local_doc) and os.path.getsize(local_doc) > 0:
            os.utime(local_doc, None)
            return local_doc, ext

    lk = _get_doc_lock(msg_id)
    with lk:
        if ext == ".pdf" and os.path.exists(local_doc) and os.path.getsize(local_doc) > 0:
            return local_doc, ".pdf"
        if ext in (".pptx", ".docx", ".xlsx"):
            if os.path.exists(native_pdf) and os.path.getsize(native_pdf) > 0:
                return native_pdf, ".pdf"
            if os.path.exists(local_doc) and os.path.getsize(local_doc) > 0:
                return local_doc, ext

        file_id = (deck.get("file_id") or "").strip()
        if not file_id:
            return "", ""

        try:
            file_info = bot.get_file(file_id)
            raw_bytes = bot.download_file(file_info.file_path)
            with open(local_doc, "wb") as f:
                f.write(raw_bytes)
        except Exception as e:
            print(f"[Source file download error msg_id={msg_id}]: {e}")
            return "", ""

        if ext in (".pptx", ".docx", ".xlsx"):
            conv = convert_to_pdf_native(local_doc, ext, native_pdf)
            if conv:
                try:
                    os.remove(local_doc)
                except Exception:
                    pass
                _trim_disk_doc_cache()
                return conv, ".pdf"

        _trim_disk_doc_cache()
        return local_doc, ext


def build_slides_metadata_only(file_path: str, ext: str, msg_id: int, topic_title: str, fname: str) -> list:
    prefix = f"d_{msg_id}"

    if ext in (".pptx", ".docx", ".xlsx"):
        native_pdf = os.path.join(TMP_DIR, f"native_{msg_id}.pdf")
        conv = convert_to_pdf_native(file_path, ext, native_pdf)
        if conv:
            file_path = conv
            ext = ".pdf"

    if ext == ".pdf" and fitz is not None:
        doc = fitz.open(file_path)
        total = max(1, len(doc))
        doc.close()
        return [
            {"title": f"{topic_title} — {i+1}/{total}-bet", "image": f"{prefix}_p{i+1}.webp"}
            for i in range(total)
        ]

    if ext == ".pptx" and Presentation is not None:
        prs = Presentation(file_path)
        total = max(1, len(prs.slides))
        slides = []
        for idx, slide in enumerate(prs.slides):
            s_title = ""
            for shape in slide.shapes:
                if shape.has_text_frame and shape.text_frame.text.strip():
                    s_title = shape.text_frame.text.strip().splitlines()[0]
                    break
            s_title = s_title or f"{topic_title} — Slayd {idx+1}"
            slides.append({"title": f"{s_title[:45]} ({idx+1}/{total})", "image": f"{prefix}_s{idx+1}.webp"})
        return slides

    if ext == ".docx" and docx is not None:
        d = docx.Document(file_path)
        chunks_cnt = 0
        buf_len = 0
        for p in d.paragraphs:
            txt = p.text.strip()
            if not txt:
                continue
            if buf_len + len(txt) + 2 > 950 and buf_len > 0:
                chunks_cnt += 1
                buf_len = len(txt)
            else:
                buf_len += len(txt) + 2
        if buf_len > 0:
            chunks_cnt += 1
        total = max(1, chunks_cnt)
        return [
            {"title": f"{topic_title} — {i+1}/{total}", "image": f"{prefix}_doc{i+1}.webp"}
            for i in range(total)
        ]

    if ext == ".xlsx" and openpyxl is not None:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        sheets = list(wb.sheetnames)
        wb.close()
        total = max(1, len(sheets))
        return [
            {"title": f"{s_name} ({i+1}/{total})", "image": f"{prefix}_xl{i+1}.webp"}
            for i, s_name in enumerate(sheets)
        ]

    return [{"title": fname, "image": f"{prefix}_info.webp"}]


def _extract_pptx_slide_texts(slide) -> list[str]:
    texts = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            t = shape.text_frame.text.strip()
            if t:
                texts.append(t)
        elif getattr(shape, "has_table", False):
            for row in shape.table.rows:
                vals = [c.text.strip() for c in row.cells if c.text and c.text.strip()]
                if vals:
                    texts.append(" | ".join(vals))
    return texts


def render_single_page_on_demand(msg_id: int, filename: str) -> bytes | None:
    """
    Aynan so'ralgan sahifani C++ MuPDF + C++ resize bilan render qiladi va RAM keshga qo'yadi.
    """
    raw = get_mem_image_lru(filename)
    if raw is not None:
        return raw

    if int(msg_id) in set(int(x) for x in load_state().get("deleted_msg_ids", [])):
        remove_deck_by_msg_id(msg_id, mark_deleted=True)
        return None

    deck = get_deck_by_msg_id(msg_id)
    if deck is None:
        return None

    p_lk = _get_page_lock(f"{msg_id}:{filename}")
    with p_lk:
        raw = get_mem_image_lru(filename)
        if raw is not None:
            return raw

        slides = deck.get("slides", [])
        page_idx = 0
        for idx, s in enumerate(slides):
            if s.get("image") == filename:
                page_idx = idx
                break
        else:
            m = re.search(r"_(?:p|s|doc|xl)(\d+)\.webp$", filename)
            if m:
                page_idx = max(0, int(m.group(1)) - 1)

        total_pages = max(1, len(slides))
        topic_title = deck.get("title") or "Dars"
        media_type = (deck.get("media_type") or "").strip()

        with render_semaphore:
            raw = get_mem_image_lru(filename)
            if raw is not None:
                return raw

            # 1. Rasm post bo'lsa
            if media_type == "photo" or deck.get("doc_type") == "img":
                file_id = (deck.get("file_id") or "").strip()
                if not file_id:
                    return None
                try:
                    f_info = bot.get_file(file_id)
                    img_bytes = bot.download_file(f_info.file_path)
                    img = Image.open(io.BytesIO(img_bytes)).convert("RGB")
                    put_mem_image(img, filename)
                    return get_mem_image_lru(filename)
                except Exception as e:
                    print(f"[Photo on-demand error]: {e}")
                    return None

            # 2. Hujjat (PDF / PPTX / DOCX / XLSX) dan sahifani render qilish
            src_path, actual_ext = ensure_local_source_file(msg_id)
            if not src_path or not os.path.exists(src_path):
                return None

            try:
                if actual_ext == ".pdf" and fitz is not None:
                    doc = fitz.open(src_path)
                    if len(doc) == 0:
                        doc.close()
                        return None
                    safe_idx = max(0, min(page_idx, len(doc) - 1))
                    pix = doc[safe_idx].get_pixmap(dpi=115, alpha=False)
                    pil_img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    doc.close()
                    try:
                        fitz.TOOLS.store_shrink(100)
                    except Exception:
                        pass
                    put_mem_image(pil_img, filename)
                    return get_mem_image_lru(filename)

                if actual_ext == ".pptx" and Presentation is not None:
                    prs = Presentation(src_path)
                    if not prs.slides:
                        return None
                    safe_idx = max(0, min(page_idx, len(prs.slides) - 1))
                    slide = prs.slides[safe_idx]
                    texts = _extract_pptx_slide_texts(slide)
                    bg_img = None
                    for shape in slide.shapes:
                        if shape.shape_type == 13 and bg_img is None:
                            try:
                                bg_img = Image.open(io.BytesIO(shape.image.blob)).convert("RGB")
                            except Exception:
                                pass
                    slide_title = texts[0] if texts else f"{topic_title} — Slayd {safe_idx + 1}"
                    body_txt = "\n\n".join(texts[1:]) if len(texts) > 1 else ("\n\n".join(texts) if texts else "")
                    if bg_img is not None:
                        canvas = bg_img.resize((1160, 652))
                        if body_txt:
                            overlay = Image.new("RGBA", (1160, 652), (15, 23, 42, 165))
                            canvas = Image.alpha_composite(canvas.convert("RGBA"), overlay).convert("RGB")
                            draw = ImageDraw.Draw(canvas)
                            t_font = get_font(28, bold=True)
                            b_font = get_font(23, bold=False)
                            draw.text((44, 32), slide_title[:60], fill=(255, 255, 255), font=t_font)
                            y = 92
                            for line in wrap_lines(draw, body_txt, b_font, 1070):
                                if y > 590:
                                    break
                                draw.text((44, y), line, fill=(241, 245, 249), font=b_font)
                                y += 31
                        put_mem_image(canvas, filename)
                    else:
                        render_text_slide_webp(slide_title, body_txt or "Slayd tasviri", filename, safe_idx + 1, total_pages)
                    return get_mem_image_lru(filename)

                if actual_ext == ".docx" and docx is not None:
                    d = docx.Document(src_path)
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
                    safe_idx = max(0, min(page_idx, len(chunks) - 1))
                    render_text_slide_webp(
                        f"{topic_title} ({safe_idx+1}/{len(chunks)})",
                        chunks[safe_idx],
                        filename,
                        safe_idx + 1,
                        len(chunks)
                    )
                    return get_mem_image_lru(filename)

                if actual_ext == ".xlsx" and openpyxl is not None:
                    wb = openpyxl.load_workbook(src_path, data_only=True)
                    sheets = wb.sheetnames
                    safe_idx = max(0, min(page_idx, len(sheets) - 1))
                    s_name = sheets[safe_idx]
                    ws = wb[s_name]
                    rows_txt = []
                    for r in list(ws.iter_rows(values_only=True))[:22]:
                        vals = [str(c) if c is not None else "" for c in r]
                        if any(vals):
                            rows_txt.append(" | ".join(vals[:8]))
                    wb.close()
                    body = "\n".join(rows_txt) if rows_txt else "Bo'sh jadval varag'i."
                    render_text_slide_webp(f"{topic_title} — {s_name}", body, filename, safe_idx + 1, max(1, len(sheets)))
                    return get_mem_image_lru(filename)

                fname = deck.get("file_name") or topic_title
                render_text_slide_webp(topic_title, f"Fayl: {fname}\nFormat: {actual_ext}", filename)
                return get_mem_image_lru(filename)
            except Exception as e:
                print(f"[On-demand page render error msg_id={msg_id}, file={filename}]: {e}")
                return None


def warm_requested_lesson_async(msg_id: int, priority_idx: int = 0):
    """
    Talaba so'ragan darsni birinchi sahifadan boshlab zudlik bilan keshga tayyorlaydi.
    """
    deck = get_deck_by_msg_id(msg_id)
    if not deck:
        return
    slides = deck.get("slides", [])
    if not slides:
        return

    with warming_lock:
        if msg_id in warming_lessons:
            return
        warming_lessons.add(msg_id)

    def _bg():
        try:
            total = len(slides)
            p0 = max(0, min(priority_idx, total - 1))
            order = [p0]
            for idx in range(total):
                if idx != p0:
                    order.append(idx)

            # Birinchi 20 ta sahifani zudlik bilan RAM keshga tayyorlab qo'yish
            for idx in order[:20]:
                img_name = slides[idx].get("image")
                if img_name and not has_mem_image(img_name):
                    render_single_page_on_demand(msg_id, img_name)
                    time.sleep(0.015)
            gc.collect()
        except Exception as e:
            print(f"[Warm lesson error msg_id={msg_id}]: {e}")
        finally:
            with warming_lock:
                warming_lessons.discard(msg_id)

    threading.Thread(target=_bg, daemon=True).start()


def add_slides_to_topic(
    topic_title: str,
    new_pages: list,
    msg_id: int = 0,
    file_name: str = "",
    doc_type: str = "",
    raw_caption: str = "",
    file_id: str = "",
    media_type: str = ""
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

        save_decks_meta_unlocked()

    if int(msg_id) > 0:
        st = load_state()
        del_list = [int(x) for x in st.get("deleted_msg_ids", [])]
        if int(msg_id) in del_list:
            st["deleted_msg_ids"] = [x for x in del_list if x != int(msg_id)]
            save_state(st, sync_cloud=False)

    schedule_channel2_sync()
    with mem_lock:
        for d in MEM_DECKS:
            if int(d.get("msg_id", 0)) == int(msg_id):
                return len(d.get("slides", []))
    return len(new_pages)


# ==================== CLIENT-POWERED SPA WEB INTERFACE ====================

WEB_TEMPLATE = """<!doctype html>
<html lang="uz">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=3">
  <title>Darslar — Tezkor Sahifa Ko'ruvchi</title>
  <script src="https://telegram.org/js/telegram-web-app.js"></script>
  <style>
    * { box-sizing: border-box; font-family: system-ui, -apple-system, Segoe UI, Roboto, sans-serif; }
    body { margin: 0; background: #0f172a; color: #f8fafc; user-select: none; -webkit-user-select: none; }
    .wrap { max-width: 1120px; margin: 0 auto; padding: 16px; }
    @media print {
      body { display: none !important; }
    }
    h1 { font-size: 20px; margin: 0 0 6px; }
    .sub { color: #94a3b8; font-size: 14px; margin-bottom: 14px; }
    .action-bar {
      display: flex; flex-wrap: wrap; align-items: center;
      justify-content: space-between; gap: 10px; margin-bottom: 14px;
    }
    .btn-group { display: flex; flex-wrap: wrap; gap: 8px; }
    .web-btn {
      display: inline-flex; align-items: center; justify-content: center; gap: 6px;
      padding: 9px 14px; border-radius: 10px; border: 1px solid #475569;
      background: #1e293b; color: #f8fafc; text-decoration: none;
      font-size: 14px; font-weight: 600; cursor: pointer; transition: background .15s, opacity .15s;
    }
    .web-btn:hover { background: #334155; }
    .web-btn.primary { background: #2563eb; border-color: #2563eb; color: #fff; }
    .web-btn.primary:hover { background: #1d4ed8; }
    .web-btn.success { background: #16a34a; border-color: #16a34a; color: #fff; }
    .web-btn.success:hover { background: #15803d; }
    .web-btn.danger { background: #dc2626; border-color: #dc2626; color: #fff; }
    .web-btn.danger:hover { background: #b91c1c; }
    .web-btn:disabled { opacity: 0.55; pointer-events: none; }
    .card { background: #1e293b; border: 1px solid #334155; border-radius: 14px; padding: 14px; margin-bottom: 16px; }
    .lesson-row { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 12px; padding: 13px 10px; border-bottom: 1px solid #334155; }
    .lesson-row:last-child { border-bottom: none; }
    .topic-link { font-weight: 700; font-size: 17px; color: #f8fafc; text-decoration: none; }
    .topic-link:hover { color: #60a5fa; }
    .badge {
      display: inline-block; font-size: 11px; font-weight: 700; padding: 2px 8px;
      border-radius: 6px; background: #334155; color: #93c5fd; margin-left: 6px; text-transform: uppercase;
    }
    .cached-lesson-badge {
      display: inline-block; font-size: 11px; font-weight: 700; padding: 2px 8px;
      border-radius: 6px; background: #0f3d3e; border: 1px solid #14b8a6; color: #5eead4; margin-left: 6px;
    }
    .lesson-meta { color: #94a3b8; font-size: 13px; margin-top: 4px; }
    .num-btns { display: flex; flex-wrap: wrap; gap: 7px; align-items: center; }
    .num-btn {
      display: inline-flex; align-items: center; justify-content: center;
      min-width: 38px; height: 38px; padding: 0 11px; border-radius: 9px;
      background: #2563eb; color: #fff; text-decoration: none; font-weight: 700;
      border: 2px solid transparent; cursor: pointer; transition: background .12s, border-color .12s;
    }
    .num-btn:hover { background: #1d4ed8; }
    .num-btn.cached { background: #1e3a8a; border-bottom: 3px solid #38bdf8; }
    .num-btn.active { background: #16a34a !important; border-color: #86efac !important; box-shadow: 0 0 0 2px rgba(134, 239, 172, 0.45); }
    .admin-del-row { margin-top: 8px; display: flex; gap: 8px; flex-wrap: wrap; }
    .admin-deck-footer {
      margin-top: 16px; padding-top: 14px; border-top: 1px solid #334155;
      display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px;
    }
    .slide-stage {
      position: relative;
      width: 100%; min-height: 280px; border-radius: 12px; overflow: hidden;
      border: 1px solid #334155; background: #020617;
      display: flex; align-items: center; justify-content: center;
      touch-action: pan-y;
    }
    .viewer-canvas {
      width: 100%; max-height: 78vh; object-fit: contain; display: block;
      pointer-events: none;
    }
    .loader-pill {
      position: absolute;
      top: 10px; right: 10px; z-index: 12;
      background: rgba(15, 23, 42, 0.92);
      border: 1px solid #38bdf8;
      color: #93c5fd;
      font-size: 12px; font-weight: 600;
      padding: 5px 11px; border-radius: 999px;
      display: none;
    }
    .stage-error {
      position: absolute;
      inset: 0;
      z-index: 10;
      display: none;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      gap: 10px;
      padding: 20px;
      text-align: center;
      background: rgba(2, 6, 23, 0.92);
      color: #fca5a5;
      font-size: 14px;
    }
    .nav-bar { display: flex; align-items: center; justify-content: space-between; gap: 12px; margin-top: 14px; flex-wrap: wrap; }
    .nav-btn {
      background: #334155; color: #fff; text-decoration: none; padding: 10px 18px;
      border-radius: 10px; font-weight: 600; border: none; cursor: pointer; font-size: 15px;
    }
    .nav-btn.primary { background: #2563eb; }
    .nav-btn:disabled { opacity: 0.4; pointer-events: none; }
    .alert-box {
      background: #1e293b; border: 1px solid #ef4444; border-radius: 14px;
      padding: 24px; text-align: center; margin-top: 40px;
    }
    .status-row { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-bottom: 10px; }
    .id-pill {
      display: inline-block; background: #0f172a; border: 1px solid #334155;
      color: #38bdf8; font-weight: 700; padding: 4px 10px; border-radius: 8px;
      font-size: 13px;
    }
    .cache-pill {
      display: inline-block; background: #0f172a; border: 1px solid #334155;
      color: #4ade80; font-weight: 600; padding: 4px 10px; border-radius: 8px;
      font-size: 12px;
    }
  </style>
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
        <div class="sub" style="margin-bottom:0;" id="homeSubText">Bitta bosishda ochiladi • 2 tagacha dars telefon xotirasida saqlanadi</div>
      </div>
      <div class="btn-group">
        <button type="button" class="web-btn primary" id="homeRefreshBtn" onclick="refreshHomePage()">🔄 Yangilash</button>
        <button type="button" class="web-btn success" onclick="closeMiniApp()">🤖 Botga qaytish</button>
      </div>
    </div>
    <div class="card" id="homeDecksCard">
      {% if decks %}
        {% for d in decks %}
          {% set idx = loop.index0 %}
          {% set count = d.slides|length %}
          <div class="lesson-row" id="lesson-row-{{ d.msg_id }}" data-mid="{{ d.msg_id }}">
            <div style="flex:1; min-width:220px;">
              <a class="topic-link" href="/deck/{{ d.msg_id }}?page=0&t={{ token }}">
                {{ idx + 1 }}. {{ d.title }}
                {% if d.doc_type %}<span class="badge">{{ d.doc_type }}</span>{% endif %}
                <span class="cached-lesson-badge" id="cached-badge-{{ d.msg_id }}" style="display:none;">⚡ Keshda tayyor</span>
              </a>
              <div class="lesson-meta">Sahifalar soni: {{ count }} ta</div>
              {% if is_admin %}
                <div class="admin-del-row">
                  <button type="button" class="web-btn danger js-del-lesson" data-mid="{{ d.msg_id }}" data-redirect="0">
                    🗑 Dars va kanal faylini o'chirish
                  </button>
                </div>
              {% endif %}
            </div>
            <div class="num-btns">
              {% for s in d.slides %}
                <a class="num-btn" href="/deck/{{ d.msg_id }}?page={{ loop.index0 }}&t={{ token }}">{{ loop.index }}</a>
              {% endfor %}
            </div>
          </div>
        {% endfor %}
      {% else %}
        <p>Hali faol darslar yuklanmagan.</p>
      {% endif %}
    </div>
    <script>
      const HOME_TOKEN = {{ token | tojson }};
      async function markCachedLessonsOnHome() {
        if (!window.indexedDB) return;
        try {
          const req = indexedDB.open('avangard_phone_cache_v2', 1);
          req.onsuccess = () => {
            const db = req.result;
            if (!db.objectStoreNames.contains('lessons')) return;
            const tx = db.transaction('lessons', 'readonly');
            const getAll = tx.objectStore('lessons').getAll();
            getAll.onsuccess = () => {
              const items = getAll.result || [];
              items.forEach((item) => {
                const badge = document.getElementById('cached-badge-' + item.msg_id);
                if (badge) badge.style.display = 'inline-block';
              });
            };
          };
        } catch (e) {}
      }

      async function refreshHomePage() {
        const btn = document.getElementById('homeRefreshBtn');
        if (btn) {
          btn.disabled = true;
          btn.textContent = '⏳ Yangilanmoqda...';
        }
        try {
          const res = await fetch('/api/decks?t=' + encodeURIComponent(HOME_TOKEN) + '&_ts=' + Date.now(), {
            cache: 'no-store',
            credentials: 'same-origin'
          });
          if (res.ok) {
            window.location.replace('/?t=' + encodeURIComponent(HOME_TOKEN) + '&_r=' + Date.now());
            return;
          }
        } catch (e) {}
        window.location.reload();
      }

      markCachedLessonsOnHome();
    </script>
  {% else %}
    <div class="action-bar">
      <div class="btn-group">
        {% if token %}
          <a class="web-btn" href="/?t={{ token }}">📚 Barcha darslar</a>
        {% endif %}
        <button type="button" class="web-btn" onclick="goPage(0)">⏮ 1-bet</button>
        <button type="button" class="web-btn" onclick="goPage(SLIDES.length - 1)">⏭ Oxirgi bet</button>
      </div>
      <div class="btn-group">
        <button type="button" class="web-btn" id="lessonRefreshBtn" onclick="refreshCurrentLesson()">🔄 Yangilash</button>
        <button type="button" class="web-btn primary" onclick="toggleFullscreen()">⛶ Kattalashtirish</button>
        <button type="button" class="web-btn success" onclick="closeMiniApp()">🤖 Botga qaytish</button>
      </div>
    </div>
    <div class="card">
      <div class="status-row">
        <div class="id-pill">🛡 Himoyalangan ko'rish • ID: {{ user_uid }}</div>
        <div class="cache-pill" id="cacheStatus">⚡ Telefon keshiga yuklanmoqda...</div>
      </div>
      <h1 id="headTitle">{{ deck.title }} — Sahifa {{ page_idx + 1 }} / {{ total }}</h1>
      <div class="num-btns" id="numBtns" style="margin-bottom: 14px;">
        {% for s in deck.slides %}
          <button type="button" class="num-btn {% if loop.index0 == page_idx %}active{% endif %}" onclick="goPage({{ loop.index0 }})">{{ loop.index }}</button>
        {% endfor %}
      </div>
      <div class="slide-stage" id="slideStage">
        <div class="loader-pill" id="loaderPill">Sahifa ochilmoqda...</div>
        <div class="stage-error" id="stageError">
          <div id="stageErrorMsg">Sahifani yuklashda muammo yuz berdi.</div>
          <button type="button" class="web-btn primary" onclick="retryCurrentPage()">🔄 Qayta yuklash</button>
        </div>
        <canvas id="slideCanvas" class="viewer-canvas"></canvas>
      </div>
      <div class="nav-bar">
        <button type="button" id="prevBtn" class="nav-btn" onclick="goPage(curIdx - 1)">⬅️ Oldingi</button>
        <span id="captionText"><strong>{{ page_idx + 1 }} / {{ total }}</strong> — {{ slide.title }}</span>
        <button type="button" id="nextBtn" class="nav-btn primary" onclick="goPage(curIdx + 1)">Keyingi ➡️</button>
      </div>
      {% if is_admin %}
        <div class="admin-deck-footer">
          <span style="color:#94a3b8; font-size:13px;">👑 Admin boshqaruvi (kanaldan ham o'chadi):</span>
          <button type="button" class="web-btn danger js-del-lesson" data-mid="{{ deck.msg_id }}" data-redirect="1">
            🗑 Dars va kanal faylini o'chirish
          </button>
        </div>
      {% endif %}
    </div>
    <script>
      const DECK_TITLE = {{ deck.title | tojson }};
      const DECK_MSG_ID = Number({{ deck.msg_id | tojson }});
      const SLIDES = {{ deck.slides | tojson }};
      const TOKEN = {{ token | tojson }};
      const USER_UID = {{ user_uid | tojson }};
      let curIdx = Number({{ page_idx }});
      let navSeq = 0;
      let autoCacheGeneration = 0;

      const memBlobCache = {};
      const bitmapCache = {};
      const inflight = {};

      // ===== 1. TELEFON XOTIRASI (IndexedDB — 2 TA TO'LIQ DARSGACHA AVTO-SAQLASH) =====
      const DB_NAME = 'avangard_phone_cache_v2';
      const SLIDES_STORE = 'slides';
      const LESSONS_STORE = 'lessons';
      const MAX_PHONE_LESSONS = 2;
      let dbPromise = null;

      function openPhoneDB() {
        if (dbPromise) return dbPromise;
        dbPromise = new Promise((resolve) => {
          if (!window.indexedDB) return resolve(null);
          try {
            const req = indexedDB.open(DB_NAME, 1);
            req.onupgradeneeded = (e) => {
              const db = e.target.result;
              if (!db.objectStoreNames.contains(SLIDES_STORE)) {
                const st = db.createObjectStore(SLIDES_STORE, { keyPath: 'key' });
                st.createIndex('msg_id', 'msg_id', { unique: false });
              }
              if (!db.objectStoreNames.contains(LESSONS_STORE)) {
                db.createObjectStore(LESSONS_STORE, { keyPath: 'msg_id' });
              }
            };
            req.onsuccess = () => resolve(req.result);
            req.onerror = () => resolve(null);
          } catch (e) {
            resolve(null);
          }
        });
        return dbPromise;
      }

      async function enforceMaxTwoLessonsInDB(currentMsgId, title, totalCount) {
        const db = await openPhoneDB();
        if (!db) return;
        return new Promise((resolve) => {
          try {
            const tx = db.transaction([LESSONS_STORE, SLIDES_STORE], 'readwrite');
            const lessonsStore = tx.objectStore(LESSONS_STORE);
            const slidesStore = tx.objectStore(SLIDES_STORE);
            const msgIdx = slidesStore.index('msg_id');

            lessonsStore.put({
              msg_id: Number(currentMsgId),
              title: title,
              total: Number(totalCount),
              updated_at: Date.now()
            });

            const getAllReq = lessonsStore.getAll();
            getAllReq.onsuccess = () => {
              const allLessons = (getAllReq.result || []).sort((a, b) => (b.updated_at || 0) - (a.updated_at || 0));
              if (allLessons.length > MAX_PHONE_LESSONS) {
                const toEvict = allLessons.slice(MAX_PHONE_LESSONS);
                toEvict.forEach((oldLesson) => {
                  const oldId = Number(oldLesson.msg_id);
                  lessonsStore.delete(oldId);
                  const cursorReq = msgIdx.openKeyCursor(IDBKeyRange.only(oldId));
                  cursorReq.onsuccess = (ev) => {
                    const cur = ev.target.result;
                    if (cur) {
                      slidesStore.delete(cur.primaryKey);
                      cur.continue();
                    }
                  };
                });
              }
            };
            tx.oncomplete = () => resolve();
            tx.onerror = () => resolve();
          } catch (e) {
            resolve();
          }
        });
      }

      async function clearLessonFromPhoneDB(msgId) {
        for (let i = 0; i < SLIDES.length; i++) {
          const k = msgId + ':' + SLIDES[i].image;
          delete memBlobCache[k];
          if (bitmapCache[k] && typeof bitmapCache[k].close === 'function') {
            try { bitmapCache[k].close(); } catch (e) {}
          }
          delete bitmapCache[k];
        }
        const db = await openPhoneDB();
        if (!db) return;
        return new Promise((resolve) => {
          try {
            const tx = db.transaction([LESSONS_STORE, SLIDES_STORE], 'readwrite');
            tx.objectStore(LESSONS_STORE).delete(Number(msgId));
            const msgIdx = tx.objectStore(SLIDES_STORE).index('msg_id');
            const cursorReq = msgIdx.openKeyCursor(IDBKeyRange.only(Number(msgId)));
            cursorReq.onsuccess = (ev) => {
              const cur = ev.target.result;
              if (cur) {
                tx.objectStore(SLIDES_STORE).delete(cur.primaryKey);
                cur.continue();
              }
            };
            tx.oncomplete = () => resolve();
            tx.onerror = () => resolve();
          } catch (e) {
            resolve();
          }
        });
      }

      async function getFromPhoneDB(key) {
        if (memBlobCache[key]) return memBlobCache[key];
        const db = await openPhoneDB();
        if (!db) return null;
        return new Promise((resolve) => {
          try {
            const tx = db.transaction(SLIDES_STORE, 'readonly');
            const req = tx.objectStore(SLIDES_STORE).get(key);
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
          } catch (e) {
            resolve(null);
          }
        });
      }

      async function putSlidesBatchToPhoneDB(items) {
        if (!items || !items.length) return;
        for (const it of items) {
          memBlobCache[it.key] = it.blob;
        }
        const db = await openPhoneDB();
        if (!db) return;
        return new Promise((resolve) => {
          try {
            const tx = db.transaction(SLIDES_STORE, 'readwrite');
            const store = tx.objectStore(SLIDES_STORE);
            for (const it of items) {
              store.put({
                key: it.key,
                msg_id: Number(DECK_MSG_ID),
                page_idx: Number(it.page_idx),
                blob: it.blob
              });
            }
            tx.oncomplete = () => resolve();
            tx.onerror = () => resolve();
          } catch (e) {
            resolve();
          }
        });
      }

      function markCachedButton(idx) {
        const btns = document.getElementById('numBtns');
        if (btns && btns.children[idx]) {
          btns.children[idx].classList.add('cached');
        }
      }

      function updateCacheProgressPill() {
        let cachedCount = 0;
        for (let i = 0; i < SLIDES.length; i++) {
          if (memBlobCache[DECK_MSG_ID + ':' + SLIDES[i].image]) {
            cachedCount++;
          }
        }
        const el = document.getElementById('cacheStatus');
        if (!el) return;
        if (cachedCount >= SLIDES.length && SLIDES.length > 0) {
          el.textContent = '✅ To\'liq dars telefon xotirasida (' + cachedCount + '/' + SLIDES.length + ' bet)';
        } else {
          el.textContent = '⚡ Telefon keshiga yuklanmoqda: ' + cachedCount + ' / ' + SLIDES.length + ' bet';
        }
      }

      async function loadExistingLessonCacheState() {
        for (let i = 0; i < SLIDES.length; i++) {
          const key = DECK_MSG_ID + ':' + SLIDES[i].image;
          const b = await getFromPhoneDB(key);
          if (b) markCachedButton(i);
        }
        updateCacheProgressPill();
      }

      function imgUrl(fname, bypassCache) {
        let u = '/img/' + fname + '?mid=' + encodeURIComponent(DECK_MSG_ID) + (TOKEN ? ('&t=' + encodeURIComponent(TOKEN)) : '');
        if (bypassCache) u += '&_ts=' + Date.now();
        return u;
      }

      async function fetchWithTimeout(url, timeoutMs, options) {
        const controller = new AbortController();
        const timer = setTimeout(() => controller.abort(), timeoutMs);
        try {
          const opts = Object.assign({ credentials: 'same-origin', signal: controller.signal }, options || {});
          return await fetch(url, opts);
        } finally {
          clearTimeout(timer);
        }
      }

      async function fetchWithRetry(url, retries, timeoutMs) {
        for (let attempt = 0; attempt <= retries; attempt++) {
          try {
            const resp = await fetchWithTimeout(url, timeoutMs || 10000);
            if (resp.ok || resp.status === 429 || resp.status === 403 || resp.status === 404) {
              return resp;
            }
          } catch (e) {
            if (attempt >= retries) throw e;
          }
          await new Promise((r) => setTimeout(r, 450));
        }
        return null;
      }

      async function fetchSlideBlob(idx, bypassCache) {
        if (idx < 0 || idx >= SLIDES.length) return { blob: null, error: 'Noto\'g\'ri sahifa' };
        const fname = SLIDES[idx].image;
        const cacheKey = DECK_MSG_ID + ':' + fname;

        if (!bypassCache) {
          const cached = await getFromPhoneDB(cacheKey);
          if (cached) {
            markCachedButton(idx);
            return { blob: cached, error: '' };
          }
        }

        if (inflight[cacheKey]) return inflight[cacheKey];

        inflight[cacheKey] = (async () => {
          try {
            const resp = await fetchWithRetry(imgUrl(fname, bypassCache), 2, 10000);
            if (!resp) {
              return { blob: null, error: 'Server javob bermadi. Qayta urinib ko\'ring.' };
            }
            if (resp.status === 429) {
              const errMsg = await resp.text();
              return { blob: null, error: errMsg || 'Kunlik sahifa limiti tugadi.' };
            }
            if (resp.status === 403) {
              return { blob: null, error: 'Kirish rad etildi. Botdan qayta oching.' };
            }
            if (!resp.ok) {
              return { blob: null, error: 'Sahifa tayyorlanmoqda (' + resp.status + '). Qayta bosing.' };
            }
            const blob = await resp.blob();
            if (!blob || blob.size === 0) {
              return { blob: null, error: 'Bo\'sh tasvir keldi.' };
            }
            await putSlidesBatchToPhoneDB([{ key: cacheKey, page_idx: idx, blob: blob }]);
            markCachedButton(idx);
            updateCacheProgressPill();
            return { blob: blob, error: '' };
          } catch (e) {
            return { blob: null, error: 'Tarmoq sekinlashdi. Qayta yuklashni bosing.' };
          } finally {
            delete inflight[cacheKey];
          }
        })();

        return inflight[cacheKey];
      }

      // ===== 2. TELEFON RESURSI ORQALI TEZKOR DEKODLASH + GPU WATERMARK STAMP =====
      let cachedWmCanvas = null;
      let cachedWmKey = '';

      function getWatermarkLayer(w, h) {
        const key = w + 'x' + h + ':' + USER_UID;
        if (cachedWmCanvas && cachedWmKey === key) return cachedWmCanvas;

        const wm = document.createElement('canvas');
        wm.width = w;
        wm.height = h;
        const wctx = wm.getContext('2d');

        const fontSize = Math.max(22, Math.round(w / 29));
        wctx.font = '800 ' + fontSize + 'px system-ui, -apple-system, Segoe UI, Roboto, sans-serif';
        wctx.textAlign = 'center';
        wctx.textBaseline = 'middle';
        wctx.fillStyle = 'rgba(220, 38, 38, 0.28)';
        wctx.strokeStyle = 'rgba(255, 255, 255, 0.24)';
        wctx.lineWidth = Math.max(2, Math.round(fontSize / 14));

        const stepX = Math.max(250, Math.round(w / 3.1));
        const stepY = Math.max(175, Math.round(h / 4.2));
        const label = 'ID:' + USER_UID;

        let rowIdx = 0;
        for (let y = stepY * 0.45; y < h + stepY * 0.45; y += stepY) {
          const rowShift = (rowIdx % 2 === 1) ? (stepX * 0.5) : 0;
          for (let x = (stepX * 0.35) - stepX + rowShift; x < w + stepX; x += stepX) {
            wctx.save();
            wctx.translate(x, y);
            wctx.rotate(-22 * Math.PI / 180);
            wctx.strokeText(label, 0, 0);
            wctx.fillText(label, 0, 0);
            wctx.restore();
          }
          rowIdx++;
        }
        cachedWmCanvas = wm;
        cachedWmKey = key;
        return wm;
      }

      async function getDecodedDrawable(cacheKey, blob) {
        if (bitmapCache[cacheKey]) return bitmapCache[cacheKey];
        if (typeof createImageBitmap === 'function') {
          try {
            const bmp = await createImageBitmap(blob);
            bitmapCache[cacheKey] = bmp;
            return bmp;
          } catch (e) {}
        }
        return new Promise((resolve, reject) => {
          const objUrl = URL.createObjectURL(blob);
          const img = new Image();
          img.onload = () => {
            URL.revokeObjectURL(objUrl);
            resolve(img);
          };
          img.onerror = (err) => {
            URL.revokeObjectURL(objUrl);
            reject(err || new Error('Rasmni ochib bo\'lmadi'));
          };
          img.src = objUrl;
        });
      }

      function renderCanvasFromDrawable(drawable) {
        const canvas = document.getElementById('slideCanvas');
        if (!canvas || !drawable) return;
        const ctx = canvas.getContext('2d', { alpha: false });
        const w = drawable.naturalWidth || drawable.width || 1160;
        const h = drawable.naturalHeight || drawable.height || 652;

        if (canvas.width !== w || canvas.height !== h) {
          canvas.width = w;
          canvas.height = h;
        }
        ctx.drawImage(drawable, 0, 0, canvas.width, canvas.height);
        const wmLayer = getWatermarkLayer(canvas.width, canvas.height);
        ctx.drawImage(wmLayer, 0, 0);
      }

      async function drawBlobToCanvas(cacheKey, blob) {
        const drawable = await getDecodedDrawable(cacheKey, blob);
        renderCanvasFromDrawable(drawable);
      }

      function preDecodeNeighbor(idx) {
        if (idx < 0 || idx >= SLIDES.length) return;
        const key = DECK_MSG_ID + ':' + SLIDES[idx].image;
        const blob = memBlobCache[key];
        if (blob && !bitmapCache[key] && typeof createImageBitmap === 'function') {
          createImageBitmap(blob).then((bmp) => { bitmapCache[key] = bmp; }).catch(() => {});
        }
      }

      // ===== 3. TEZKOR SAHIFA OCHISH =====
      async function goPage(idx, bypassCache) {
        if (!SLIDES || SLIDES.length === 0) return;
        if (idx < 0 || idx >= SLIDES.length) return;
        curIdx = idx;
        const seq = ++navSeq;
        const s = SLIDES[curIdx];
        const loader = document.getElementById('loaderPill');
        const errBox = document.getElementById('stageError');
        const errMsgEl = document.getElementById('stageErrorMsg');

        document.getElementById('headTitle').textContent = DECK_TITLE + ' — Sahifa ' + (curIdx + 1) + ' / ' + SLIDES.length;
        document.getElementById('captionText').innerHTML = '<strong>' + (curIdx + 1) + ' / ' + SLIDES.length + '</strong> — ' + s.title;
        document.getElementById('prevBtn').disabled = (curIdx <= 0);
        document.getElementById('nextBtn').disabled = (curIdx >= SLIDES.length - 1);

        const btns = document.getElementById('numBtns').children;
        for (let i = 0; i < btns.length; i++) {
          btns[i].classList.toggle('active', i === curIdx);
        }
        const q = '?page=' + curIdx + (TOKEN ? ('&t=' + encodeURIComponent(TOKEN)) : '');
        history.replaceState(null, '', q);

        errBox.style.display = 'none';
        const cacheKey = DECK_MSG_ID + ':' + s.image;

        // Agar telefon xotirasida tayyor bo'lsa, spinner ko'rsatmasdan darhol chizish
        if (!bypassCache && memBlobCache[cacheKey]) {
          try {
            await drawBlobToCanvas(cacheKey, memBlobCache[cacheKey]);
            loader.style.display = 'none';
            preDecodeNeighbor(curIdx + 1);
            preDecodeNeighbor(curIdx - 1);
            return;
          } catch (e) {}
        }

        loader.style.display = 'block';

        try {
          const res = await fetchSlideBlob(curIdx, Boolean(bypassCache));
          if (seq !== navSeq) return;
          if (res && res.blob) {
            await drawBlobToCanvas(cacheKey, res.blob);
            preDecodeNeighbor(curIdx + 1);
            preDecodeNeighbor(curIdx - 1);
          } else {
            errMsgEl.textContent = (res && res.error) ? res.error : 'Sahifani yuklashda muammo yuz berdi.';
            errBox.style.display = 'flex';
          }
        } catch (e) {
          if (seq === navSeq) {
            errMsgEl.textContent = 'Sahifani chizishda xatolik yuz berdi. Qayta yuklashni bosing.';
            errBox.style.display = 'flex';
          }
        } finally {
          if (seq === navSeq) {
            loader.style.display = 'none';
          }
        }
      }

      function retryCurrentPage() {
        goPage(curIdx, true);
      }

      // ===== 4. SO'RALGAN DARSNI AVTOMATIK TELEFON KESHIGA YUKLASH (BINAR PAKETLAR ORQALI) =====
      function unpackBinaryChunk(arrayBuffer) {
        const view = new DataView(arrayBuffer);
        if (arrayBuffer.byteLength < 4) return [];
        const count = view.getUint32(0, true);
        let offset = 4;
        const unpacked = [];
        for (let i = 0; i < count; i++) {
          if (offset + 8 > arrayBuffer.byteLength) break;
          const pageIdx = view.getUint32(offset, true);
          const byteLen = view.getUint32(offset + 4, true);
          offset += 8;
          if (offset + byteLen > arrayBuffer.byteLength) break;
          const slice = arrayBuffer.slice(offset, offset + byteLen);
          offset += byteLen;
          unpacked.push({
            page_idx: pageIdx,
            blob: new Blob([slice], { type: 'image/webp' })
          });
        }
        return unpacked;
      }

      async function autoCacheFullLessonToPhone(genId) {
        await enforceMaxTwoLessonsInDB(DECK_MSG_ID, DECK_TITLE, SLIDES.length);
        await loadExistingLessonCacheState();

        // Qo'shni sahifalarni birinchi bo'lib tayyorlash
        if (curIdx + 1 < SLIDES.length) fetchSlideBlob(curIdx + 1, false);
        if (curIdx + 2 < SLIDES.length) fetchSlideBlob(curIdx + 2, false);

        const CHUNK_SIZE = 20;
        for (let start = 0; start < SLIDES.length; start += CHUNK_SIZE) {
          if (genId !== autoCacheGeneration) return;

          const end = Math.min(SLIDES.length, start + CHUNK_SIZE);
          let hasMissing = false;
          for (let i = start; i < end; i++) {
            const k = DECK_MSG_ID + ':' + SLIDES[i].image;
            if (!memBlobCache[k]) {
              const dbBlob = await getFromPhoneDB(k);
              if (!dbBlob) {
                hasMissing = true;
                break;
              } else {
                markCachedButton(i);
              }
            }
          }
          updateCacheProgressPill();
          if (!hasMissing) continue;

          try {
            const url = '/api/deck/' + encodeURIComponent(DECK_MSG_ID) +
              '/chunk?start=' + start + '&count=' + (end - start) +
              (TOKEN ? ('&t=' + encodeURIComponent(TOKEN)) : '');
            const resp = await fetchWithTimeout(url, 22000);
            if (genId !== autoCacheGeneration) return;
            if (!resp || !resp.ok) {
              // Binar paket kechiksa, sahifama-sahifa zaxira yuklash
              for (let i = start; i < end; i++) {
                if (genId !== autoCacheGeneration) return;
                await fetchSlideBlob(i, false);
              }
              continue;
            }
            const buf = await resp.arrayBuffer();
            const frames = unpackBinaryChunk(buf);
            const batch = [];
            for (const fr of frames) {
              if (fr.page_idx >= 0 && fr.page_idx < SLIDES.length && fr.blob.size > 0) {
                const k = DECK_MSG_ID + ':' + SLIDES[fr.page_idx].image;
                batch.push({ key: k, page_idx: fr.page_idx, blob: fr.blob });
                markCachedButton(fr.page_idx);
              }
            }
            await putSlidesBatchToPhoneDB(batch);
            updateCacheProgressPill();
            preDecodeNeighbor(curIdx + 1);
            preDecodeNeighbor(curIdx - 1);
          } catch (e) {
            for (let i = start; i < end; i++) {
              if (genId !== autoCacheGeneration) return;
              await fetchSlideBlob(i, false);
            }
          }
        }
        updateCacheProgressPill();
      }

      // ===== 5. YANGILASH TUGMASI (KESHNI TOZALAB QAYTA YUKLASH) =====
      async function refreshCurrentLesson() {
        const btn = document.getElementById('lessonRefreshBtn');
        if (btn) {
          btn.disabled = true;
          btn.textContent = '⏳ Yangilanmoqda...';
        }
        autoCacheGeneration++;
        const myGen = autoCacheGeneration;

        try {
          await clearLessonFromPhoneDB(DECK_MSG_ID);
          const btns = document.getElementById('numBtns').children;
          for (let i = 0; i < btns.length; i++) {
            btns[i].classList.remove('cached');
          }
          document.getElementById('cacheStatus').textContent = '🔄 Dars yangilanmoqda...';

          try {
            await fetchWithTimeout('/api/deck/' + encodeURIComponent(DECK_MSG_ID) + '/refresh?t=' + encodeURIComponent(TOKEN), 8000, {
              method: 'POST'
            });
          } catch (e) {}

          await goPage(curIdx, true);
          autoCacheFullLessonToPhone(myGen);
          showToastNotice('✅ Dars va sahifalar yangilandi!');
        } finally {
          if (btn) {
            btn.disabled = false;
            btn.textContent = '🔄 Yangilash';
          }
        }
      }

      let touchStartX = 0;
      const stageEl = document.getElementById('slideStage');
      stageEl.addEventListener('touchstart', (e) => {
        if (e.changedTouches && e.changedTouches.length) {
          touchStartX = e.changedTouches[0].clientX;
        }
      }, { passive: true });
      stageEl.addEventListener('touchend', (e) => {
        if (e.changedTouches && e.changedTouches.length) {
          const dx = e.changedTouches[0].clientX - touchStartX;
          if (Math.abs(dx) > 48) {
            if (dx < 0) goPage(curIdx + 1);
            else goPage(curIdx - 1);
          }
        }
      }, { passive: true });

      document.addEventListener('keydown', (e) => {
        if (e.key === 'ArrowRight') goPage(curIdx + 1);
        if (e.key === 'ArrowLeft') goPage(curIdx - 1);
      });

      // Avval mavjud telefon keshini tekshirib, joriy sahifani darhol ochish va darsni keshga yuklash
      (async function initViewer() {
        await loadExistingLessonCacheState();
        await goPage(curIdx, false);
        autoCacheGeneration++;
        autoCacheFullLessonToPhone(autoCacheGeneration);
      })();
    </script>
  {% endif %}
</div>
<script>
  const PAGE_TOKEN = {{ token | default('') | tojson }};

  function showToastNotice(msg) {
    let el = document.getElementById('adminToastNotice');
    if (!el) {
      el = document.createElement('div');
      el.id = 'adminToastNotice';
      el.style.cssText = 'position:fixed;bottom:18px;left:50%;transform:translateX(-50%);background:#0f172a;border:1px solid #38bdf8;color:#f8fafc;padding:10px 16px;border-radius:10px;font-size:13px;font-weight:600;z-index:9999;max-width:92vw;text-align:center;box-shadow:0 8px 24px rgba(0,0,0,0.45);';
      document.body.appendChild(el);
    }
    el.textContent = msg;
    el.style.display = 'block';
    clearTimeout(el._timer);
    el._timer = setTimeout(() => { el.style.display = 'none'; }, 3500);
  }

  async function executeAdminDelete(btn) {
    const msgId = Number(btn.getAttribute('data-mid') || 0);
    const redirectHome = btn.getAttribute('data-redirect') === '1';
    const defaultLabel = "🗑 Dars va kanal faylini o'chirish";

    btn.disabled = true;
    btn.textContent = "⏳ O'chirilmoqda...";

    try {
      const url = '/api/admin/delete_lesson?t=' + encodeURIComponent(PAGE_TOKEN) + '&msg_id=' + encodeURIComponent(msgId);
      const resp = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ t: PAGE_TOKEN, msg_id: msgId })
      });
      const res = await resp.json();
      if (res.ok) {
        showToastNotice('✅ ' + (res.note || "O'chirildi"));
        if (redirectHome) {
          setTimeout(() => {
            window.location.href = '/?t=' + encodeURIComponent(PAGE_TOKEN);
          }, 400);
        } else {
          const row = document.getElementById('lesson-row-' + msgId);
          if (row) row.remove();
        }
      } else {
        showToastNotice('❌ Xatolik: ' + (res.error || "O'chirib bo'lmadi"));
        btn.disabled = false;
        btn.removeAttribute('data-armed');
        btn.style.background = '';
        btn.textContent = defaultLabel;
      }
    } catch (e) {
      showToastNotice('❌ Server bilan aloqa uzildi');
      btn.disabled = false;
      btn.removeAttribute('data-armed');
      btn.style.background = '';
      btn.textContent = defaultLabel;
    }
  }

  document.addEventListener('click', function (ev) {
    const btn = ev.target.closest('.js-del-lesson');
    if (!btn) return;
    ev.preventDefault();
    ev.stopPropagation();

    if (btn.getAttribute('data-armed') === '1') {
      clearTimeout(btn._armTimer);
      executeAdminDelete(btn);
    } else {
      btn.setAttribute('data-armed', '1');
      btn.style.background = '#991b1b';
      btn.textContent = "⚠️ Tasdiqlash: Ha, o'chirilsin!";
      clearTimeout(btn._armTimer);
      btn._armTimer = setTimeout(() => {
        btn.removeAttribute('data-armed');
        btn.style.background = '';
        btn.textContent = "🗑 Dars va kanal faylini o'chirish";
      }, 5000);
    }
  });

  function closeMiniApp() {
    const tg = window.Telegram && window.Telegram.WebApp;
    if (tg && typeof tg.close === 'function') {
      tg.close();
    } else {
      window.close();
    }
  }

  function toggleFullscreen() {
    const stage = document.querySelector('.slide-stage');
    if (!stage) return;
    if (!document.fullscreenElement && stage.requestFullscreen) {
      stage.requestFullscreen().catch(() => {});
    } else if (document.fullscreenElement && document.exitFullscreen) {
      document.exitFullscreen().catch(() => {});
    }
  }

  (function () {
    const tg = window.Telegram && window.Telegram.WebApp;
    if (tg) {
      tg.ready();
      tg.expand();
    }
  })();
</script>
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
        if tg_id == ADMIN_ID:
            u = {
                "uid": 1000,
                "tg_id": ADMIN_ID,
                "name": "Admin",
                "username": "",
                "phone": "",
                "accepted_terms": True,
                "unlocked_decks": [],
                "quota": 999999,
                "blocked": False,
                "promo_fails": 0,
                "promo_locked": False,
                "views": 0,
                "last_active": int(time.time()),
                "joined_at": int(time.time())
            }
            st["users"][str(ADMIN_ID)] = u
            save_state(st, sync_cloud=False)
            return u, ""
        prompt_phone_on_tg(tg_id, "Siz hali ro'yxatdan o'tmagansiz.")
        return None, "Foydalanuvchi topilmadi. Botda /start bosib telefon raqamingizni ulashing."

    if u.get("blocked") and tg_id != ADMIN_ID:
        return None, "Sizning akkauntingiz xavfsizlik qoidalarini buzganlik sababli bloklangan."

    if not u.get("accepted_terms") and tg_id != ADMIN_ID:
        return None, "Foydalanish shartlari (oferta) hali tasdiqlanmagan. Botga qaytib shartlarni qabul qiling."

    if not u.get("phone") and tg_id != ADMIN_ID:
        prompt_phone_on_tg(tg_id, "Telefon raqamingiz ulashilmagan.")
        return None, "Telefon raqam ulashilmagan. Telegram botda raqamingizni ulashing."

    return u, ""


@app.route("/")
def web_home():
    token = request.args.get("t", "")
    try:
        tg_hint_int = int(request.args.get("tg_id", "0"))
    except ValueError:
        tg_hint_int = 0

    u, err = authorize_web_user(token, tg_hint_int)
    if u is None:
        return render_template_string(WEB_TEMPLATE, mode="denied", reason=err, token=token), 403
    decks = load_decks()
    is_adm = (int(u["tg_id"]) == ADMIN_ID)
    return render_template_string(WEB_TEMPLATE, mode="home", decks=decks, token=token, is_admin=is_adm)


@app.route("/api/decks")
def api_decks_list():
    token = request.args.get("t", "")
    u, err = authorize_web_user(token)
    if u is None:
        return jsonify({"ok": False, "error": err}), 403
    decks = load_decks()
    return jsonify({
        "ok": True,
        "decks": [
            {
                "msg_id": int(d.get("msg_id", 0)),
                "title": d.get("title", ""),
                "doc_type": d.get("doc_type", ""),
                "slides_count": len(d.get("slides", []))
            }
            for d in decks
        ]
    })


@app.route("/api/deck/<int:msg_id>/refresh", methods=["POST", "GET"])
def api_deck_refresh(msg_id: int):
    token = request.args.get("t", "")
    u, err = authorize_web_user(token)
    if u is None:
        return jsonify({"ok": False, "error": err}), 403
    deck = get_deck_by_msg_id(msg_id)
    if deck is None:
        return jsonify({"ok": False, "error": "Dars topilmadi"}), 404
    warm_requested_lesson_async(msg_id, 0)
    return jsonify({"ok": True, "slides_count": len(deck.get("slides", []))})


@app.route("/api/deck/<int:msg_id>/chunk")
def api_deck_chunk(msg_id: int):
    """
    Talaba so'ragan dars sahifalarini C++ bilan paketlangan binar oqimda
    to'g'ridan-to'g'ri telefonning IndexedDB keshiga yuboradi.
    """
    token = request.args.get("t", "")
    u, err = authorize_web_user(token)
    if u is None:
        return "Forbidden", 403

    deck = get_deck_by_msg_id(msg_id)
    if deck is None:
        return "Not found", 404

    tg_id = int(u["tg_id"])
    unlocked = [int(x) for x in u.get("unlocked_decks", [])]
    if tg_id != ADMIN_ID:
        if is_red_dot_active() and int(u.get("quota", 2)) <= 2:
            return "Red button active", 403
        if int(msg_id) not in unlocked:
            return "Locked lesson", 403

    slides = deck.get("slides", [])
    if not slides:
        return "Empty deck", 404

    try:
        start = max(0, int(request.args.get("start", "0")))
    except ValueError:
        start = 0
    try:
        count = max(1, min(30, int(request.args.get("count", "20"))))
    except ValueError:
        count = 20

    end = min(len(slides), start + count)
    if start >= end:
        return Response(pack_binary_frames([]), mimetype="application/octet-stream")

    allowed, limit_reason = check_img_rate_limit(tg_id, cost=(end - start), is_batch=True)
    if not allowed:
        return limit_reason, 429

    frames = []
    for idx in range(start, end):
        fname = slides[idx].get("image")
        if not fname:
            continue
        raw = get_mem_image_lru(fname)
        if raw is None:
            raw = render_single_page_on_demand(msg_id, fname)
        if raw:
            frames.append((idx, raw))

    packed = pack_binary_frames(frames)
    resp = Response(packed, mimetype="application/octet-stream")
    resp.headers["Cache-Control"] = "private, max-age=86400"
    return resp


@app.route("/api/admin/delete_lesson", methods=["POST", "GET"])
def api_admin_delete_lesson():
    body = request.get_json(silent=True) or {}
    token = str(body.get("t") or request.args.get("t") or "")
    u, err = authorize_web_user(token)
    if u is None or int(u.get("tg_id", 0)) != ADMIN_ID:
        return jsonify({"ok": False, "error": "Faqat admin o'chira oladi"}), 403

    raw_mid = body.get("msg_id") if body.get("msg_id") is not None else request.args.get("msg_id", 0)
    try:
        msg_id = int(raw_mid)
    except (ValueError, TypeError):
        msg_id = 0

    if msg_id <= 0:
        return jsonify({"ok": False, "error": "Noto'g'ri dars ID"}), 400

    ok, title, note = delete_lesson_and_channel_file(msg_id)
    if not ok:
        return jsonify({"ok": False, "error": note}), 500

    return jsonify({"ok": True, "title": title, "note": note})


@app.route("/health")
def web_health():
    return jsonify({
        "status": "ok",
        "cpp_accelerated": (_cpp_lib is not None),
        "decks": len(load_decks()),
        "ram_cached_slides": get_mem_image_count(),
        "max_ram_images": MAX_RAM_IMAGES,
        "daily_img_limit": DAILY_IMG_LIMIT,
        "channel_id1": CHANNEL_ID1,
        "channel_id2": CHANNEL_ID2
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
        return render_template_string(WEB_TEMPLATE, mode="denied", reason=err, token=token), 403

    deck = get_deck_by_msg_id(msg_id)
    if deck is None:
        return render_template_string(
            WEB_TEMPLATE,
            mode="denied",
            reason="Bu dars kanaldan o'chirilgan yoki topilmadi.",
            token=token
        ), 404

    tg_id = int(u["tg_id"])
    unlocked = [int(x) for x in u.get("unlocked_decks", [])]
    if tg_id != ADMIN_ID:
        if is_red_dot_active() and int(u.get("quota", 2)) <= 2:
            return render_template_string(
                WEB_TEMPLATE,
                mode="denied",
                reason="🔴 Qizil tugma yoqilgan! Darslarni ko'rish uchun Telegram botda promo-kod kiriting.",
                token=token
            ), 403
        if int(msg_id) not in unlocked:
            return render_template_string(
                WEB_TEMPLATE,
                mode="denied",
                reason="Bu dars hali ochilmagan. Telegram bot menyusidan darsni oching yoki promo-kod kiriting.",
                token=token
            ), 403

    slides = deck.get("slides", [])
    if not slides:
        return render_template_string(
            WEB_TEMPLATE,
            mode="denied",
            reason="Ushbu darsda ko'rsatish uchun sahifalar topilmadi.",
            token=token
        ), 404

    try:
        page_idx = int(request.args.get("page", "0"))
    except ValueError:
        page_idx = 0
    page_idx = max(0, min(page_idx, len(slides) - 1))

    # Talaba so'ragan darsni fonda keshga tayyorlashni darhol boshlash
    warm_requested_lesson_async(msg_id, page_idx)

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

    allowed, limit_reason = check_img_rate_limit(int(u["tg_id"]), cost=1, is_batch=False)
    if not allowed:
        return limit_reason, 429

    raw = get_mem_image_lru(filename)

    if not raw:
        try:
            mid = int(request.args.get("mid", "0"))
        except ValueError:
            mid = 0
        if mid <= 0:
            m = re.match(r"^(?:d|p)_(\d+)(?:_|\.)", filename)
            if m:
                mid = int(m.group(1))
        if mid > 0:
            raw = render_single_page_on_demand(mid, filename)

    if not raw:
        return "Not found", 404
    resp = Response(raw, mimetype="image/webp")
    resp.headers["Cache-Control"] = "private, max-age=86400"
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
    save_state(st, sync_cloud=True)
    return new_val


def _red_dot_label(active: bool = None) -> str:
    if active is None:
        active = is_red_dot_active()
    return "🔴 Qizil tugma: YONIQ" if active else "🔴 Qizil tugma: O'CHIQ"


def admin_reply_kb() -> ReplyKeyboardMarkup:
    kb = ReplyKeyboardMarkup(resize_keyboard=True)
    kb.row(KeyboardButton("📚 Darslar"), KeyboardButton("🎟 Promo yasash"))
    kb.row(KeyboardButton("📊 Statistika"), KeyboardButton("🔥 Eng ko'p o'qilganlar"))
    kb.row(KeyboardButton("👥 Faollar"), KeyboardButton("🎫 Faol promokodlar"))
    kb.row(KeyboardButton("🔄 Reset statistika"), KeyboardButton(_red_dot_label()))
    kb.row(KeyboardButton("🔍 ID tekshirish va bloklash"), KeyboardButton("💾 Baza backup"))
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
            kb.add(
                InlineKeyboardButton(
                    f"🔒 {icon} {idx + 1}. {d['title']}{tag} ({cnt} bet)",
                    callback_data=f"unlock_deck:{msg_id}"
                )
            )

    kb.add(InlineKeyboardButton("🎟 Promo kod kiritish", callback_data="enter_promo"))
    return kb


def send_lessons_menu(chat_id: int, u: dict):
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
        cpp_txt = "C++ ON ⚡" if _cpp_lib is not None else "PyMuPDF"
        header = (
            f"👑 **Admin panel • Darslar ro'yxati**\n"
            f"🆔 ID: `{uid}` | Qizil tugma: **{red_txt}** | Dvigatel: **{cpp_txt}** | RAM kesh: **{get_mem_image_count()}/{MAX_RAM_IMAGES}**:"
        )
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
            f"Kerakli darsni tanlang (bitta bosishda ochiladi va 2 tagacha dars telefoningiz keshiga saqlanadi):"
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
        f"2️⃣ **Tezkor avto-kesh:** Tanlangan dars (2 tagacha dars) avtomatik telefoningiz xotirasiga saqlanadi — sahifalar internet sarflamasdan **juda tez** ochiladi.\n"
        f"3️⃣ **Shaxsiy ID Watermark va mualliflik himoyasi:** Har bir sahifa ustiga sizning shaxsiy raqamingiz (`ID:{u['uid']}`) tushirilgan. Sahifalarni rasmga (skrinshot) olib tarqatish yoki boshqalarga yuborish aniqlansa, akkauntingiz **umrbod bloklanadi**.\n\n"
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

    get_or_create_user(message.from_user)
    st = load_state()
    key = str(message.from_user.id)
    phone = contact.phone_number
    if not phone.startswith("+"):
        phone = "+" + phone
    st["users"][key]["phone"] = phone
    st["users"][key]["accepted_terms"] = True
    st["users"][key]["last_active"] = int(time.time())
    save_state(st, sync_cloud=True)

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
        f"💡 *Eslatma: Tanlangan dars (2 tagacha dars) avtomatik telefon keshiga saqlanadi va qayta ochilganda internet sarflamaydi. Sahifalardagi `ID:{u['uid']}` belgisini rasmga olib tarqatish bloklanishga olib keladi.*",
        parse_mode="Markdown"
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
    user_steps[message.from_user.id] = {"step": "await_promo_code"}
    rem_try = max(1, PROMO_MAX_ATTEMPTS - int(u.get("promo_fails", 0)))
    bot.send_message(
        message.chat.id,
        f"🎟 **Promo kodni yuboring:**\n"
        f"*(Qolgan urinishlar soni: {rem_try} ta)*",
        parse_mode="Markdown"
    )


# ==================== ADMIN FEATURES ====================

def is_admin(message) -> bool:
    return message.from_user and message.from_user.id == ADMIN_ID


@bot.message_handler(commands=["sync"])
def cmd_sync_channel(message):
    if not is_admin(message):
        return
    bot.send_message(message.chat.id, "⏳ Kanallar bilan sinxronlash boshlandi...")
    removed = verify_channel_posts_alive()
    sync_backup_to_channel2()
    decks = load_decks()
    bot.send_message(
        message.chat.id,
        f"🔄 **Kanallar bilan sinxronlandi!**\n"
        f"🗑 O'chirilgan darslar: **{removed} ta**\n"
        f"📚 Faol darslar: **{len(decks)} ta**\n"
        f"⚡ C++ tezlashtirgich: **{'Faol' if _cpp_lib is not None else 'Standart'}**\n"
        f"💾 2-kanal backup fayli yangilandi.",
        parse_mode="Markdown"
    )


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "💾 Baza backup")
def admin_manual_backup(message):
    if not CHANNEL_ID2:
        bot.send_message(message.chat.id, "⚠️ `CHANNEL_ID2` sozlanmagan (Environment variables'ga qo'shing).", parse_mode="Markdown")
        return
    ok, note = sync_backup_to_channel2()
    st = load_state()
    if ok:
        bot.send_message(
            message.chat.id,
            f"✅ **Baza va statistika 2-kanalga (`{CHANNEL_ID2}`) saqlandi!**\n"
            f"📌 Holat: _{esc_md(note)}_\n"
            f"👥 Obunachilar: **{len(st.get('users', {}))} ta**\n"
            f"📚 Darslar: **{len(load_decks())} ta**\n"
            f"🧠 Server RAM kesh: **{get_mem_image_count()} / {MAX_RAM_IMAGES} bet**\n"
            f"👁 Ko'rishlar: **{st.get('total_views', 0)}**",
            parse_mode="Markdown"
        )
    else:
        bot.send_message(
            message.chat.id,
            f"❌ **Backup saqlashda xatolik:** `{esc_md(note)}`",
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
    ok, title, note = delete_lesson_and_channel_file(msg_id)
    if ok:
        bot.send_message(
            message.chat.id,
            f"✅ **{esc_md(title)}** darsi o'chirildi ({esc_md(note)}).",
            parse_mode="Markdown"
        )
    else:
        bot.send_message(message.chat.id, f"❌ Xatolik: {esc_md(note)}", parse_mode="Markdown")


def _promo_count_kb() -> InlineKeyboardMarkup:
    kb = InlineKeyboardMarkup(row_width=4)
    kb.add(
        InlineKeyboardButton("5 ta", callback_data="promo_cnt:5"),
        InlineKeyboardButton("10 ta", callback_data="promo_cnt:10"),
        InlineKeyboardButton("15 ta", callback_data="promo_cnt:15"),
        InlineKeyboardButton("20 ta", callback_data="promo_cnt:20"),
    )
    return kb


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


def create_promo_code(custom_code: str = "", bonus: int = 10, max_uses: int = 1) -> str:
    st = load_state()
    bonus_val = max(1, int(bonus))
    code = re.sub(r"[^A-Z0-9_\-]", "", (custom_code or "").upper().strip())
    if not code:
        code = f"DARS{bonus_val}-" + secrets.token_hex(2).upper()
    st["promos"][code] = {
        "code": code,
        "bonus_lessons": bonus_val,
        "max_uses": max_uses,
        "used_by": [],
        "created_at": int(time.time())
    }
    save_state(st, sync_cloud=True)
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
            active.append((code, bonus, len(used_by), max_uses))

    if not active:
        bot.send_message(
            message.chat.id,
            "🎫 **Faol promokodlar yo'q.**\n"
            "Yangi kod yaratish uchun **🎟 Promo yasash** tugmasini bosing.",
            parse_mode="Markdown"
        )
        return

    lines = [f"🎫 **Faol promokodlar ({len(active)} ta):**\n"]
    for idx, (code, bonus, used_cnt, max_uses) in enumerate(active, start=1):
        lines.append(f"{idx}. `{code}` — **+{bonus} ta dars** (ishlatilgan: {used_cnt}/{max_uses})")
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
    ram_imgs = get_mem_image_count()
    total_deck_slides = sum(len(d.get("slides", [])) for d in decks)
    cpp_note = "⚡ C++ + MuPDF" if _cpp_lib is not None else "MuPDF"

    bot.send_message(
        message.chat.id,
        f"📊 **Umumiy statistika**\n\n"
        f"👥 Jami foydalanuvchilar: **{total_users}**\n"
        f"📱 Raqam ulashganlar: **{verified_users}**\n"
        f"🎟 Promo olganlar: **{promo_users}**\n"
        f"⛔ Bloklanganlar: **{blocked_users}** (Promo blok: **{promo_locked_users}**)\n"
        f"📚 Kanaldagi faol darslar: **{len(decks)}** (jami {total_deck_slides} bet)\n"
        f"🧠 Server RAM kesh: **{ram_imgs} / {MAX_RAM_IMAGES} bet** ({cpp_note})\n"
        f"🛡 Kunlik sahifa limiti: **{DAILY_IMG_LIMIT} ta/kun**\n"
        f"👁 Jami dars ochishlar soni: **{total_views}**\n"
        f"🎫 Ishlatilmagan promo-kodlar: **{active_promos}**",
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
        f"• **1 oy ({INACTIVE_DAYS_LIMIT} kun)** dan beri kirmagan nofaol foydalanuvchilar (bloklanmagan) o'chiriladi;\n"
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


@bot.message_handler(content_types=["document"])
def on_private_document(message):
    if not is_admin(message) or not message.document:
        return
    fname = (message.document.file_name or "").lower()
    if not fname.endswith(".json"):
        return
    try:
        f_info = bot.get_file(message.document.file_id)
        raw = bot.download_file(f_info.file_path)
        ok, info = apply_backup_payload(raw)
        if ok:
            sync_backup_to_channel2()
            bot.send_message(
                message.chat.id,
                f"✅ **JSON baza faylidan ma'lumotlar tiklandi va 2-kanalga sinxronlandi!**\n{esc_md(info)}",
                parse_mode="Markdown"
            )
        else:
            bot.send_message(message.chat.id, f"❌ {esc_md(info)}")
    except Exception as e:
        bot.send_message(message.chat.id, f"❌ Faylni o'qishda xatolik: {e}")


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
                    save_state(st, sync_cloud=True)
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
                save_state(st, sync_cloud=False)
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
        used_by.append(uid_tg)
        promo["used_by"] = used_by
        u_db["quota"] = int(u_db.get("quota", 2)) + bonus
        u_db["promo_fails"] = 0
        save_state(st, sync_cloud=True)

        bot.send_message(
            message.chat.id,
            f"🎉 **Promo-kod faollashtirildi!**\n"
            f"➕ Sizga **+{bonus} ta dars** ochish huquqi qo'shildi.\n"
            f"🔓 Umumiy limitingiz: **{u_db['quota']} ta dars**.",
            parse_mode="Markdown"
        )
        send_lessons_menu(message.chat.id, u_db)
        return

    if is_admin(message) and state_info:
        step = state_info.get("step")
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
            user_steps[ADMIN_ID] = {"step": "admin_promo_custom", "bonus": bonus_val}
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
            user_steps.pop(ADMIN_ID, None)
            code = create_promo_code(txt, bonus=bonus_val, max_uses=1)
            bot.send_message(
                message.chat.id,
                f"✅ **Yangi promo-kod tayyor!**\n\n"
                f"🎟 Kod: `{code}`\n"
                f"📚 Imkoniyati: **+{bonus_val} ta dars** (1 kishilik)\n\n"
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
            save_state(st, sync_cloud=True)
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
        user_steps[tg_id] = {"step": "await_promo_code"}
        rem_try = max(1, PROMO_MAX_ATTEMPTS - int(u.get("promo_fails", 0)))
        bot.send_message(
            call.message.chat.id,
            f"🎟 **Promo kodni yozib yuboring:**\n*(Qolgan urinishlar: {rem_try} ta)*",
            parse_mode="Markdown"
        )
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
            bot.answer_callback_query(call.id, "❌ Bu dars topilmadi yoki o'chirilgan!", show_alert=True)
            return

        decks = load_decks()
        active_ids = {int(d.get("msg_id", 0)) for d in decks}

        st = load_state()
        key = str(tg_id)
        u_db = st["users"][key]
        unlocked = [int(x) for x in u_db.get("unlocked_decks", []) if int(x) in active_ids]
        quota = int(u_db.get("quota", 2))

        if tg_id != ADMIN_ID and bool(st.get("red_button_active", False)) and quota <= 2:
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

        if msg_id not in unlocked and tg_id != ADMIN_ID:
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
        save_state(st, sync_cloud=True)

        # So'ralgan dars sahifalarini fonda keshga tayyorlashni zudlik bilan boshlash
        warm_requested_lesson_async(msg_id, 0)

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
                f"📖 {deck['title']} — Ochish",
                web_app=WebAppInfo(url=link)
            )
        )
        bot.send_message(
            call.message.chat.id,
            f"✅ **{esc_md(deck['title'])}** darsi ochildi!\n"
            f"⚡ Dars avtomatik telefoningiz keshiga yuklanadi (ID: `{u_db['uid']}`).",
            reply_markup=open_kb,
            parse_mode="Markdown"
        )
        return

    if tg_id == ADMIN_ID:
        if data.startswith("promo_cnt:"):
            try:
                bonus_val = max(1, int(data.split(":", 1)[1]))
            except ValueError:
                bonus_val = 10
            user_steps[ADMIN_ID] = {"step": "admin_promo_custom", "bonus": bonus_val}
            bot.answer_callback_query(call.id, f"+{bonus_val} dars tanlandi")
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

        if data == "gen_auto_promo" or data.startswith("gen_auto_promo:"):
            bonus_val = 10
            if ":" in data:
                try:
                    bonus_val = max(1, int(data.split(":", 1)[1]))
                except ValueError:
                    bonus_val = 10
            user_steps.pop(ADMIN_ID, None)
            code = create_promo_code("", bonus=bonus_val, max_uses=1)
            bot.answer_callback_query(call.id, "✅ Kod yaratildi!")
            bot.send_message(
                call.message.chat.id,
                f"✅ **Avtomatik promo-kod yaratildi!**\n\n"
                f"🎟 Kod: `{code}`\n"
                f"📚 Imkoniyati: **+{bonus_val} ta dars** (1 kishilik)",
                parse_mode="Markdown"
            )
            return

        if data == "confirm_reset_stats":
            st = load_state()
            now = int(time.time())
            inactive_cutoff = now - (INACTIVE_DAYS_LIMIT * 86400)

            st["deck_views"] = {}
            st["total_views"] = 0

            users = st.get("users", {})
            kept_users = {}
            removed_users_cnt = 0
            for k, u in users.items():
                u_tg = int(u.get("tg_id", 0))
                last_act = int(u.get("last_active") or u.get("joined_at") or now)
                if u_tg != ADMIN_ID and not u.get("blocked") and last_act < inactive_cutoff:
                    removed_users_cnt += 1
                    continue
                u["views"] = 0
                kept_users[k] = u
            st["users"] = kept_users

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

            save_state(st, sync_cloud=True)
            bot.answer_callback_query(call.id, "✅ Tozalash yakunlandi!")
            bot.edit_message_text(
                f"🔄 **Reset va tozalash muvaffaqiyatli yakunlandi!**\n\n"
                f"• Ko'rishlar statistikasi: **0** ga tushirildi\n"
                f"• O'chirilgan nofaol foydalanuvchilar ({INACTIVE_DAYS_LIMIT}+ kun): **{removed_users_cnt} ta**\n"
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
                save_state(st, sync_cloud=True)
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
                save_state(st, sync_cloud=True)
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
                save_state(st, sync_cloud=True)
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
                save_state(st, sync_cloud=True)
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


# ==================== SILENT CHANNEL AUTO-UPLOAD & CHANNEL_ID2 RESTORE ====================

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
    lines.append(f"\n📄 Jami sahifalar: **{total_slides} ta** (Server RAM: **{get_mem_image_count()}/{MAX_RAM_IMAGES}**)")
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
            safe_fname = re.sub(r"[^A-Za-z0-9._\-]", "_", fname)
            local_doc = os.path.join(TMP_DIR, f"doc_{message.message_id}_{safe_fname}")
            with open(local_doc, "wb") as f:
                f.write(raw_bytes)

            inside_title = extract_topic_from_doc(local_doc, ext)
            fallback_topic = file_title or inside_title or "Yangi dars"
            topic_title, _ = parse_topic_meta(raw_caption, fallback_topic)

            pages = build_slides_metadata_only(local_doc, ext, message.message_id, topic_title, fname)
            if ext in (".pptx", ".docx", ".xlsx"):
                try:
                    os.remove(local_doc)
                except Exception:
                    pass
            _trim_disk_doc_cache()

            add_slides_to_topic(
                topic_title, pages, msg_id=message.message_id,
                file_name=fname, doc_type=doc_type, raw_caption=raw_caption,
                file_id=doc_obj.file_id, media_type="document"
            )
            notify_admin_channel_table(topic_title, len(pages))
    except Exception as e:
        print(f"[Channel material error]: {e}")


def handle_channel2_backup_restore(message):
    try:
        doc_obj = message.document
        if not doc_obj or not (doc_obj.file_name or "").lower().endswith(".json"):
            return
        file_info = bot.get_file(doc_obj.file_id)
        raw_bytes = bot.download_file(file_info.file_path)
        ok, info = apply_backup_payload(raw_bytes, source_msg_id=int(message.message_id))
        if ok:
            try:
                bot.pin_chat_message(chat_id=CHANNEL_ID2, message_id=message.message_id, disable_notification=True)
            except Exception:
                pass
            if ADMIN_ID:
                try:
                    bot.send_message(
                        ADMIN_ID,
                        f"✅ **2-kanaldan (`CHANNEL_ID2`) JSON baza o'qildi va tiklandi!**\n{esc_md(info)}",
                        parse_mode="Markdown"
                    )
                except Exception:
                    pass
    except Exception as e:
        print(f"[CHANNEL_ID2 restore error]: {e}")


@bot.channel_post_handler(content_types=["photo", "document"])
def on_channel_material(message):
    if message.chat.id == CHANNEL_ID1:
        threading.Thread(target=handle_channel_material_bg, args=(message,), daemon=True).start()
    elif CHANNEL_ID2 and message.chat.id == CHANNEL_ID2 and message.document:
        threading.Thread(target=handle_channel2_backup_restore, args=(message,), daemon=True).start()


def startup_background_tasks():
    restore_backup_from_channel2_on_startup()
    verify_channel_posts_alive()


if __name__ == "__main__":
    load_state()
    load_decks_meta()
    # Render 502 bermasligi uchun veb-server birinchi bo'lib darhol ko'tariladi
    t = threading.Thread(target=run_web, daemon=True)
    t.start()
    threading.Thread(target=startup_background_tasks, daemon=True).start()
    threading.Thread(target=channel_sync_loop, daemon=True).start()
    print(f"Web sahifa ishga tushdi: http://127.0.0.1:{WEB_PORT} (Public/LAN: {base_web_url()})")
    print(f"Bot ishga tushdi (CHANNEL_ID1={CHANNEL_ID1}, CHANNEL_ID2={CHANNEL_ID2})...")
    bot.infinity_polling(
        allowed_updates=["message", "callback_query", "channel_post"],
        timeout=20,
        long_polling_timeout=20
    )
