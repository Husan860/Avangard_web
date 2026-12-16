from __future__ import annotations

"""
wbot.py — Avangard Web Bot (Xatosiz Render versiyasi + 2-kanal JSON kesh + WebP/JPEG siqish)

Tuzatilgan xatolar:
1. Pillow (PIL) majburiy importi olib tashlandi — PyMuPDF (fitz) to'g'ridan-to'g'ri WebP/JPEG yaratadi
   (Pillow o'rnatilmagan bo'lsa ham ModuleNotFoundError bermaydi).
2. Render zero-downtime deploy vaqtida yuz beradigan TelegramConflictError va webhook konflikti
   hal qilindi (delete_webhook + qayta ulanish sikli).
3. Kanal ID larini ham raqam (-100...), ham @username ko'rinishida xavfsiz o'qiydi (ValueError bermaydi).
4. from __future__ import annotations qo'shildi — Python 3.8+ barcha versiyalarda ishlaydi.
"""

import asyncio
import base64
import io
import json
import logging
import os
import time
from typing import Optional, Union

from aiohttp import web
from aiogram import Bot, Dispatcher, F, Router
from aiogram.exceptions import TelegramConflictError
from aiogram.filters import CommandStart
from aiogram.types import (
    BufferedInputFile,
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    InputMediaDocument,
    Message,
    WebAppInfo,
)

try:
    from PIL import Image
except ImportError:
    Image = None

try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None

try:
    import pypdfium2 as pdfium
except ImportError:
    pdfium = None


# ==================== SOZLAMALAR ====================
def _env_str(name: str, default: str = "") -> str:
    val = os.getenv(name)
    return val.strip() if val and val.strip() else default


def _env_int(name: str, default: int) -> int:
    val = _env_str(name, "")
    if not val:
        return default
    try:
        return int(val)
    except ValueError:
        return default


def _env_chat_id(name: str, default: Union[int, str]) -> Union[int, str]:
    val = _env_str(name, "")
    if not val:
        return default
    try:
        return int(val)
    except ValueError:
        return val  # @channel_username bo'lsa ham ishlaydi


BOT_TOKEN = _env_str("BOT_TOKEN", "")
WEBAPP_URL = _env_str("WEBAPP_URL", "https://avangard-web-1.onrender.com").rstrip("/")
SOURCE_CHANNEL_ID = _env_chat_id("SOURCE_CHANNEL_ID", -1001111111111)  # 1-kanal (PDF)
JSON_CHANNEL_ID = _env_chat_id("JSON_CHANNEL_ID", -1002222222222)      # 2-kanal (JSON kesh)
ADMIN_IDS = {
    int(x.strip())
    for x in _env_str("ADMIN_IDS", "1001").split(",")
    if x.strip().lstrip("-").isdigit()
}

PORT = _env_int("PORT", 8080)
INDEX_FILE = _env_str("LESSONS_INDEX_FILE", "lessons_index.json")

# 1 nuqta pasaytirilgan, lekin formulalari juda tiniq sifat (~35-65 KB/sahifa)
RENDER_ZOOM = float(_env_str("RENDER_ZOOM", "1.28"))
IMAGE_QUALITY = _env_int("WEBP_QUALITY", 68)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
logger = logging.getLogger("avangard_wbot")

if not BOT_TOKEN:
    raise RuntimeError("BOT_TOKEN bo'sh! Render Environment Variables bo'limida BOT_TOKEN ni tekshiring.")

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
router = Router()
dp.include_router(router)

_build_locks: dict[str, asyncio.Lock] = {}
_bg_tasks: set[asyncio.Task] = set()
_ram_lesson_cache: dict[str, dict] = {}
MAX_RAM_LESSONS = 3


def _get_lock(lesson_id: str) -> asyncio.Lock:
    if lesson_id not in _build_locks:
        _build_locks[lesson_id] = asyncio.Lock()
    return _build_locks[lesson_id]


def _remember_in_ram(lesson_id: str, payload: dict) -> None:
    if lesson_id in _ram_lesson_cache:
        _ram_lesson_cache.pop(lesson_id)
    elif len(_ram_lesson_cache) >= MAX_RAM_LESSONS:
        oldest_key = next(iter(_ram_lesson_cache))
        _ram_lesson_cache.pop(oldest_key, None)
    _ram_lesson_cache[lesson_id] = payload


def _match_chat(chat, target: Union[int, str]) -> bool:
    if chat is None:
        return False
    if isinstance(target, int):
        return chat.id == target
    t = str(target).lstrip("@").lower()
    return (chat.username or "").lower() == t


# ==================== INDEKS ====================
def load_index() -> dict:
    if not os.path.exists(INDEX_FILE):
        return {"lessons": {}}
    try:
        with open(INDEX_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"lessons": {}}


def save_index(data: dict) -> None:
    tmp = f"{INDEX_FILE}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, INDEX_FILE)


# ==================== PDF -> TEZKOR SIQILGAN RASM RENDER ====================
def get_pdf_page_count(pdf_bytes: bytes) -> int:
    if fitz is not None:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        try:
            return len(doc)
        finally:
            doc.close()
    if pdfium is not None:
        doc = pdfium.PdfDocument(pdf_bytes)
        try:
            return len(doc)
        finally:
            doc.close()
    raise RuntimeError("PDF o'qish uchun PyMuPDF (fitz) yoki pypdfium2 o'rnatilmagan.")


def render_page_compressed_b64(pdf_bytes: bytes, page_index: int) -> tuple[str, str]:
    """
    Sahifani 1 nuqta pasaytirilgan sifatda siqib (base64_str, mime_type) qaytaradi.
    Pillow bo'lmasa ham PyMuPDF (fitz) ning ichki WebP/JPEG encoderidan foydalanadi.
    """
    if fitz is not None:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        try:
            page = doc.load_page(page_index)
            pix = page.get_pixmap(matrix=fitz.Matrix(RENDER_ZOOM, RENDER_ZOOM), alpha=False)

            if Image is not None:
                img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                buf = io.BytesIO()
                img.save(buf, format="WEBP", quality=IMAGE_QUALITY, method=4)
                return base64.b64encode(buf.getvalue()).decode("ascii"), "image/webp"

            # Pillow o'rnatilmagan bo'lsa — fitz ning o'zidan WebP yoki JPEG olamiz
            try:
                raw = pix.tobytes("webp", jpg_quality=IMAGE_QUALITY)
                return base64.b64encode(raw).decode("ascii"), "image/webp"
            except Exception:
                raw = pix.tobytes("jpeg", jpg_quality=IMAGE_QUALITY)
                return base64.b64encode(raw).decode("ascii"), "image/jpeg"
        finally:
            doc.close()

    if pdfium is not None and Image is not None:
        doc = pdfium.PdfDocument(pdf_bytes)
        try:
            bitmap = doc[page_index].render(scale=RENDER_ZOOM)
            img = bitmap.to_pil().convert("RGB")
            buf = io.BytesIO()
            img.save(buf, format="WEBP", quality=IMAGE_QUALITY, method=4)
            return base64.b64encode(buf.getvalue()).decode("ascii"), "image/webp"
        finally:
            doc.close()

    raise RuntimeError("PDF render uchun PyMuPDF (fitz) o'rnatilmagan.")


# ==================== 2-KANALDA JSON YARATISH / YANGILASH / O'QISH ====================
async def download_telegram_file_bytes(file_id: str) -> bytes:
    tg_file = await bot.get_file(file_id)
    buf = io.BytesIO()
    await bot.download_file(tg_file.file_path, destination=buf)
    return buf.getvalue()


async def fetch_lesson_json_from_channel2(lesson_id: str) -> Optional[dict]:
    if lesson_id in _ram_lesson_cache:
        return _ram_lesson_cache[lesson_id]

    idx = load_index()
    meta = idx.get("lessons", {}).get(lesson_id)
    if not meta or not meta.get("json_file_id"):
        return None

    try:
        raw = await download_telegram_file_bytes(meta["json_file_id"])
        payload = json.loads(raw.decode("utf-8"))
        _remember_in_ram(lesson_id, payload)
        return payload
    except Exception as exc:
        logger.warning("2-kanaldan JSON o'qishda xato (%s): %s", lesson_id, exc)
        return None


async def build_and_sync_json_to_channel2(
    lesson_id: str,
    pdf_bytes: bytes,
    first_page_num: int,
    first_page_b64: str,
    mime: str = "image/webp",
) -> None:
    lock = _get_lock(lesson_id)
    async with lock:
        total_pages = await asyncio.to_thread(get_pdf_page_count, pdf_bytes)
        pages_map: dict[str, str] = {str(first_page_num): first_page_b64}
        detected_mime = mime

        for i in range(total_pages):
            p_no = i + 1
            if str(p_no) in pages_map:
                continue
            b64, detected_mime = await asyncio.to_thread(render_page_compressed_b64, pdf_bytes, i)
            pages_map[str(p_no)] = b64
            await asyncio.sleep(0.01)

        idx = load_index()
        meta = idx.setdefault("lessons", {}).setdefault(lesson_id, {})
        payload = {
            "lesson_id": lesson_id,
            "title": meta.get("title", f"Dars #{lesson_id}"),
            "total_pages": total_pages,
            "mime": detected_mime,
            "zoom": RENDER_ZOOM,
            "quality": IMAGE_QUALITY,
            "updated_at": int(time.time()),
            "pages": pages_map,
        }

        json_bytes = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
        doc_file = BufferedInputFile(json_bytes, filename=f"lesson_{lesson_id}.json")
        caption = f"#lesson_json id:{lesson_id} | pages:{total_pages}"

        old_msg_id = meta.get("json_msg_id")
        if old_msg_id:
            try:
                edited = await bot.edit_message_media(
                    chat_id=JSON_CHANNEL_ID,
                    message_id=old_msg_id,
                    media=InputMediaDocument(media=doc_file, caption=caption),
                )
                meta["json_file_id"] = edited.document.file_id
            except Exception:
                sent = await bot.send_document(
                    chat_id=JSON_CHANNEL_ID, document=doc_file, caption=caption
                )
                meta["json_msg_id"] = sent.message_id
                meta["json_file_id"] = sent.document.file_id
        else:
            sent = await bot.send_document(
                chat_id=JSON_CHANNEL_ID, document=doc_file, caption=caption
            )
            meta["json_msg_id"] = sent.message_id
            meta["json_file_id"] = sent.document.file_id

        meta["total_pages"] = total_pages
        save_index(idx)
        _remember_in_ram(lesson_id, payload)
        logger.info("2-kanal JSON tayyorlandi: lesson_%s (%d sahifa)", lesson_id, total_pages)


async def delete_lesson_from_channel2(lesson_id: Optional[str] = None) -> int:
    idx = load_index()
    lessons = idx.get("lessons", {})
    target_ids = [lesson_id] if lesson_id else list(lessons.keys())
    deleted = 0

    for lid in target_ids:
        meta = lessons.pop(lid, None)
        _ram_lesson_cache.pop(lid, None)
        if not meta:
            continue
        msg_id = meta.get("json_msg_id")
        if msg_id:
            try:
                await bot.delete_message(chat_id=JSON_CHANNEL_ID, message_id=msg_id)
            except Exception:
                pass
        deleted += 1

    save_index(idx)
    return deleted


# ==================== TELEGRAM BOT HANDLERLARI ====================
@router.channel_post(F.document)
async def on_new_pdf_in_source_channel(message: Message) -> None:
    if not _match_chat(message.chat, SOURCE_CHANNEL_ID):
        return

    doc = message.document
    if not doc or not (doc.file_name or "").lower().endswith(".pdf"):
        return

    lesson_id = str(message.message_id)
    title = (message.caption or doc.file_name or f"Dars {lesson_id}").replace(".pdf", "").strip()

    idx = load_index()
    idx.setdefault("lessons", {})[lesson_id] = {
        "lesson_id": lesson_id,
        "title": title,
        "pdf_file_id": doc.file_id,
        "pdf_msg_id": message.message_id,
        "total_pages": 0,
        "json_msg_id": None,
        "json_file_id": None,
    }
    save_index(idx)

    pdf_bytes = await download_telegram_file_bytes(doc.file_id)
    first_b64, mime = await asyncio.to_thread(render_page_compressed_b64, pdf_bytes, 0)
    await build_and_sync_json_to_channel2(lesson_id, pdf_bytes, 1, first_b64, mime)


@router.message(CommandStart())
async def cmd_start(message: Message) -> None:
    uid = message.from_user.id if message.from_user else 1001
    kb = [
        [
            InlineKeyboardButton(
                text="📚 Darslarni ochish",
                web_app=WebAppInfo(url=f"{WEBAPP_URL}/webapp?uid={uid}"),
            )
        ]
    ]
    if uid in ADMIN_IDS:
        kb.append(
            [InlineKeyboardButton(text="🗑 Darslarni o'chirish", callback_data="admin:delete_all")]
        )
    await message.answer(
        "Avangard Web platformasiga xush kelibsiz:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=kb),
    )


@router.callback_query(F.data == "admin:delete_all")
async def cb_delete_all_lessons(call: CallbackQuery) -> None:
    if not call.from_user or call.from_user.id not in ADMIN_IDS:
        await call.answer("Ruxsat yo'q", show_alert=True)
        return
    count = await delete_lesson_from_channel2(None)
    await call.answer(f"{count} ta dars va 2-kanal JSON keshi o'chirildi.", show_alert=True)


# ==================== WEB API VA MINI APP ====================
async def health_check(request: web.Request) -> web.Response:
    return web.json_response({"status": "ok"})


async def api_lessons(request: web.Request) -> web.Response:
    idx = load_index()
    items = [
        {
            "lesson_id": k,
            "title": v.get("title", f"Dars {k}"),
            "total_pages": v.get("total_pages", 0),
        }
        for k, v in idx.get("lessons", {}).items()
    ]
    return web.json_response({"ok": True, "lessons": items})


async def api_page(request: web.Request) -> web.Response:
    lesson_id = str(request.query.get("lesson_id", "")).strip()
    try:
        page_num = max(1, int(request.query.get("page", "1")))
    except ValueError:
        page_num = 1

    idx = load_index()
    meta = idx.get("lessons", {}).get(lesson_id)
    if not meta:
        return web.json_response({"ok": False, "error": "Dars topilmadi"}, status=404)

    cached_json = await fetch_lesson_json_from_channel2(lesson_id)
    if cached_json and str(page_num) in cached_json.get("pages", {}):
        return web.json_response(
            {
                "ok": True,
                "source": "channel2_json",
                "title": cached_json.get("title", meta.get("title", "")),
                "page": page_num,
                "total_pages": int(cached_json.get("total_pages", len(cached_json["pages"]))),
                "mime": cached_json.get("mime", "image/webp"),
                "page_b64": cached_json["pages"][str(page_num)],
            }
        )

    pdf_bytes = await download_telegram_file_bytes(meta["pdf_file_id"])
    total_pages = await asyncio.to_thread(get_pdf_page_count, pdf_bytes)
    safe_page = min(page_num, total_pages)
    page_b64, mime = await asyncio.to_thread(render_page_compressed_b64, pdf_bytes, safe_page - 1)

    task = asyncio.create_task(
        build_and_sync_json_to_channel2(lesson_id, pdf_bytes, safe_page, page_b64, mime)
    )
    _bg_tasks.add(task)
    task.add_done_callback(_bg_tasks.discard)

    return web.json_response(
        {
            "ok": True,
            "source": "fresh_render",
            "title": meta.get("title", ""),
            "page": safe_page,
            "total_pages": total_pages,
            "mime": mime,
            "page_b64": page_b64,
        }
    )


MINI_APP_HTML = """<!doctype html>
<html lang="uz">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,maximum-scale=3">
<title>Avangard web bot</title>
<style>
  body{margin:0;background:#141824;color:#fff;font-family:system-ui,sans-serif;padding:12px}
  .top{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:12px}
  button{background:#252c3f;color:#fff;border:1px solid #353f59;border-radius:10px;padding:9px 14px;font-weight:600;cursor:pointer}
  button.primary{background:#2563eb;border-color:#2563eb}
  button.active{background:#16a34a;border-color:#4ade80}
  .card{background:#1c2232;border-radius:14px;padding:12px}
  .badge{display:inline-block;background:#262f45;padding:5px 10px;border-radius:8px;font-size:13px;margin:0 6px 8px 0}
  .pages{display:flex;flex-wrap:wrap;gap:6px;margin:10px 0}
  .pages button{min-width:36px;padding:7px 10px}
  canvas{width:100%;height:auto;display:block;border-radius:10px;background:#0d1018;margin:10px 0}
  select{background:#252c3f;color:#fff;border:1px solid #353f59;border-radius:10px;padding:9px}
</style>
</head>
<body>
  <div class="top">
    <select id="lessonSelect"></select>
    <button onclick="goPage(1)">⏮ 1-bet</button>
    <button onclick="goPage(totalPages)">⏭ Oxirgi bet</button>
    <button onclick="reloadLesson()">🔄 Yangilash</button>
  </div>
  <div class="card">
    <div class="badge" id="uidBadge">🛡 Himoyalangan ko'rish</div>
    <div class="badge" id="statusBadge">⚡ Yuklanmoqda...</div>
    <h3 id="lessonTitle" style="margin:6px 0">Dars tanlanmoqda...</h3>
    <div class="pages" id="pageButtons"></div>
    <canvas id="pageCanvas"></canvas>
    <div class="top">
      <button onclick="goPage(currentPage - 1)">⬅️ Oldingi</button>
      <button class="primary" onclick="goPage(currentPage + 1)">Keyingi ➡️</button>
    </div>
  </div>
<script>
const params = new URLSearchParams(location.search);
const USER_ID = params.get("uid") || "1001";
document.getElementById("uidBadge").textContent = `🛡 Himoyalangan ko'rish • ID: ${USER_ID}`;

const CACHE_NAME = "avangard-v2";
const MEM_CACHE = new Map();
let currentLesson = null, currentPage = 1, totalPages = 1, loadToken = 0;

async function getPageDataUrl(lessonId, page) {
  const key = `https://avangard.local/${lessonId}/${page}`;
  if (MEM_CACHE.has(key)) return MEM_CACHE.get(key);
  if ("caches" in window) {
    try {
      const c = await caches.open(CACHE_NAME);
      const m = await c.match(key);
      if (m) { const txt = await m.text(); MEM_CACHE.set(key, txt); return txt; }
    } catch (_) {}
  }
  const res = await fetch(`/api/page?lesson_id=${encodeURIComponent(lessonId)}&page=${page}`);
  const data = await res.json();
  if (!data.ok || !data.page_b64) throw new Error(data.error || "Bo'sh sahifa");
  totalPages = data.total_pages || totalPages;
  const url = `data:${data.mime || "image/webp"};base64,${data.page_b64}`;
  MEM_CACHE.set(key, url);
  if ("caches" in window) {
    try { const c = await caches.open(CACHE_NAME); await c.put(key, new Response(url)); } catch (_) {}
  }
  return url;
}

function drawCanvas(dataUrl) {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const canvas = document.getElementById("pageCanvas");
      canvas.width = img.naturalWidth;
      canvas.height = img.naturalHeight;
      const ctx = canvas.getContext("2d");
      ctx.drawImage(img, 0, 0);
      ctx.save();
      ctx.fillStyle = "rgba(120,130,155,0.16)";
      ctx.font = `600 ${Math.max(16, Math.round(canvas.width / 34))}px sans-serif`;
      ctx.translate(canvas.width / 2, canvas.height / 2);
      ctx.rotate(-0.42);
      for (let y = -canvas.height; y <= canvas.height; y += Math.round(canvas.height * 0.24)) {
        for (let x = -canvas.width; x <= canvas.width; x += Math.round(canvas.width * 0.42)) {
          ctx.fillText(`ID: ${USER_ID}`, x, y);
        }
      }
      ctx.restore();
      resolve();
    };
    img.src = dataUrl;
  });
}

function renderButtons() {
  const box = document.getElementById("pageButtons");
  box.innerHTML = "";
  for (let p = 1; p <= totalPages; p++) {
    const b = document.createElement("button");
    b.textContent = p;
    if (p === currentPage) b.className = "active";
    b.onclick = () => goPage(p);
    box.appendChild(b);
  }
}

async function goPage(p) {
  if (!currentLesson || p < 1 || p > totalPages) return;
  currentPage = p;
  renderButtons();
  const url = await getPageDataUrl(currentLesson, p);
  await drawCanvas(url);
}

async function openLesson(lessonId, title, knownTotal) {
  currentLesson = lessonId;
  currentPage = 1;
  totalPages = knownTotal || 1;
  const token = ++loadToken;
  const status = document.getElementById("statusBadge");
  document.getElementById("lessonTitle").textContent = `${title} — Sahifa 1 / ${totalPages}`;
  status.textContent = "⚡ 1-sahifa ochilmoqda...";
  try {
    const first = await getPageDataUrl(lessonId, 1);
    if (token !== loadToken) return;
    document.getElementById("lessonTitle").textContent = `${title} — Sahifa 1 / ${totalPages}`;
    renderButtons();
    await drawCanvas(first);
    status.textContent = "⚡ Telefon keshiga yuklanmoqda...";
    for (let p = 2; p <= totalPages; p++) {
      if (token !== loadToken) return;
      await getPageDataUrl(lessonId, p);
    }
    if (token === loadToken) status.textContent = "✅ Tayyor";
  } catch (e) {
    status.textContent = "⚠️ Yuklashda xatolik";
  }
}

async function reloadLesson() {
  MEM_CACHE.clear();
  if ("caches" in window) await caches.delete(CACHE_NAME);
  const sel = document.getElementById("lessonSelect");
  const opt = sel.options[sel.selectedIndex];
  if (opt) openLesson(opt.value, opt.dataset.title, Number(opt.dataset.pages));
}

(async () => {
  const res = await fetch("/api/lessons");
  const data = await res.json();
  const sel = document.getElementById("lessonSelect");
  (data.lessons || []).forEach((l) => {
    const opt = document.createElement("option");
    opt.value = l.lesson_id;
    opt.textContent = l.title;
    opt.dataset.title = l.title;
    opt.dataset.pages = l.total_pages || 1;
    sel.appendChild(opt);
  });
  sel.onchange = () => {
    const opt = sel.options[sel.selectedIndex];
    if (opt) openLesson(opt.value, opt.dataset.title, Number(opt.dataset.pages));
  };
  if (sel.options.length) sel.onchange();
})();
</script>
</body>
</html>"""


async def webapp_page(request: web.Request) -> web.Response:
    return web.Response(text=MINI_APP_HTML, content_type="text/html")


async def run_bot_polling_resilient() -> None:
    """
    Render yangi deploy qilayotganda eski instance bilan getUpdates konflikti
    yuz bersa yoki webhook qolib ketgan bo'lsa, status 1 bilan qulamasdan qayta ulanadi.
    """
    try:
        await bot.delete_webhook(drop_pending_updates=True)
    except Exception as exc:
        logger.warning("Webhook tozalashda ogohlantirish: %s", exc)

    while True:
        try:
            await dp.start_polling(bot, handle_signals=False)
            break
        except TelegramConflictError:
            logger.warning("Eski bot nusxasi hali yopilmagan (Conflict). 3 soniyadan so'ng qayta ulanadi...")
            await asyncio.sleep(3)
        except Exception as exc:
            logger.exception("Bot polling xatosi, 3 soniyadan so'ng qayta uriniladi: %s", exc)
            await asyncio.sleep(3)


async def start_services() -> None:
    app = web.Application()
    app.router.add_get("/", health_check)
    app.router.add_get("/health", health_check)
    app.router.add_get("/webapp", webapp_page)
    app.router.add_get("/api/lessons", api_lessons)
    app.router.add_get("/api/page", api_page)

    runner = web.AppRunner(app)
    await runner.setup()
    site = web.TCPSite(runner, "0.0.0.0", PORT)
    await site.start()
    logger.info("Web server 0.0.0.0:%s portda ishga tushdi", PORT)

    await run_bot_polling_resilient()


if __name__ == "__main__":
    asyncio.run(start_services())
