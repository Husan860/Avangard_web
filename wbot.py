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
import threading
import telebot
from telebot.types import (
    InlineKeyboardMarkup,
    InlineKeyboardButton,
    ReplyKeyboardMarkup,
    KeyboardButton,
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
CHANNEL_ID = int(os.getenv("CHANNEL_ID", "0"))
WEB_PORT = int(os.getenv("PORT", os.getenv("WEB_PORT", "5000")))
RENDER_URL = os.getenv("RENDER_EXTERNAL_URL", "").rstrip("/")
SECRET_KEY = os.getenv("SECRET_KEY", "") or secrets.token_hex(24)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TMP_DIR = os.path.join(BASE_DIR, "tmp_docs")
STATE_FILE = os.path.join(BASE_DIR, "bot_state.json")

os.makedirs(TMP_DIR, exist_ok=True)

bot = telebot.TeleBot(BOT_TOKEN, threaded=True, num_threads=4)
app = Flask(__name__)

# ==================== IN-MEMORY CHANNEL STORAGE (NO DISK SLIDE DB) ====================
# Darslar va slayd rasmlari diskda (slides_db.json / slides_img) saqlanmaydi —
# faqat CHANNEL_ID maxfiy kanaldan yuklangan postlar RAM xotirada saqlanadi.
MEM_DECKS = []      # [{"msg_id": int, "title": str, "file_name": str, "doc_type": str, "slides": [{"title": str, "image": str, "caption": str}]}]
MEM_IMAGES = {}     # key -> bytes (WEBP)
mem_lock = threading.Lock()
state_lock = threading.Lock()
user_steps = {}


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

def default_state() -> dict:
    return {
        "next_uid": 1001,
        "red_button_active": False,
        "users": {},      # str(tg_id) -> {uid, tg_id, name, username, phone, unlocked_decks, quota, blocked, views, last_active, joined_at}
        "promos": {},     # CODE -> {code, bonus_lessons, max_uses, used_by, created_at}
        "deck_views": {}, # str(deck_idx) -> int
        "total_views": 0
    }


def load_state() -> dict:
    with state_lock:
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


def save_state(st: dict):
    with state_lock:
        with open(STATE_FILE, "w", encoding="utf-8") as f:
            json.dump(st, f, ensure_ascii=False, indent=2)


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
            "unlocked_decks": [],
            "quota": initial_quota,
            "blocked": False,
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
        save_state(st)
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


def make_deck_link(tg_id: int, deck_idx: int, page: int = 0) -> str:
    tok = make_access_token(tg_id)
    return f"{base_web_url()}/deck/{deck_idx}?page={page}&t={tok}"


# ==================== IN-MEMORY DECK & IMAGE MANAGEMENT ====================

def load_decks() -> list:
    with mem_lock:
        return list(MEM_DECKS)


def put_mem_image(img: Image.Image, key_base: str) -> str:
    if img.mode not in ("RGB", "RGBA"):
        img = img.convert("RGB")
    max_w = 1360
    if img.width > max_w:
        ratio = max_w / float(img.width)
        new_h = max(1, int(img.height * ratio))
        img = img.resize((max_w, new_h), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, "WEBP", quality=82, method=4)
    key = f"{key_base}.webp"
    with mem_lock:
        MEM_IMAGES[key] = buf.getvalue()
    return key


def _drop_deck_images_unlocked(deck: dict):
    for s in deck.get("slides", []):
        img_key = s.get("image")
        if img_key:
            MEM_IMAGES.pop(img_key, None)


def remove_deck_by_msg_id(msg_id: int) -> str:
    """Kanaldan post o'chirilganda (yoki admin /del_deck bilan o'chirganda) xotiradan darhol o'chiradi."""
    with mem_lock:
        for i, d in enumerate(MEM_DECKS):
            if int(d.get("msg_id", 0)) == int(msg_id):
                removed = MEM_DECKS.pop(i)
                _drop_deck_images_unlocked(removed)
                return removed.get("title", "")
    return ""


def verify_channel_posts_alive():
    """
    Telegram Bot API forwardMessage / copyMessage + deleteMessage usuli orqali
    kanaldagi post hali mavjud yoki o'chirilganini tekshiradi.
    O'chirilgan postlar darhol xotiradan olib tashlanadi.
    """
    if not CHANNEL_ID or not ADMIN_ID:
        return 0
    decks = load_decks()
    if not decks:
        return 0

    removed_cnt = 0
    for d in decks:
        msg_id = int(d.get("msg_id", 0))
        if msg_id <= 0:
            continue
        try:
            # Xabarni tekshirish uchun admin chatga nusxa olib darhol o'chiramiz (silent)
            copied = bot.copy_message(
                chat_id=ADMIN_ID,
                from_chat_id=CHANNEL_ID,
                message_id=msg_id,
                disable_notification=True
            )
            try:
                bot.delete_message(ADMIN_ID, copied.message_id)
            except Exception:
                pass
        except Exception as e:
            err_txt = str(e).lower()
            if "message to copy not found" in err_txt or "message_id_invalid" in err_txt or "message not found" in err_txt:
                if remove_deck_by_msg_id(msg_id):
                    removed_cnt += 1
    return removed_cnt


def channel_sync_loop():
    """Har 5 daqiqada kanaldagi postlar o'chirilmaganini tekshirib turadi."""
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


def add_slides_to_topic(topic_title: str, new_pages: list, msg_id: int = 0, file_name: str = "", doc_type: str = ""):
    with mem_lock:
        target = None
        for d in MEM_DECKS:
            if d.get("title", "").strip().lower() == topic_title.strip().lower():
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
                "title": topic_title,
                "file_name": file_name or topic_title,
                "doc_type": doc_type,
                "slides": slides_data
            }
            MEM_DECKS.append(target)
        else:
            # Bir xil mavzu qayta yuklansa, eskisini xotiradan o'chirib yangisiga almashtiradi
            _drop_deck_images_unlocked(target)
            target["msg_id"] = int(msg_id)
            target["slides"] = slides_data
            if file_name:
                target["file_name"] = file_name
            if doc_type:
                target["doc_type"] = doc_type

        return len(target["slides"])


def process_pdf(file_path: str, prefix: str, topic_title: str) -> list:
    pages = []
    if fitz is None:
        out = render_text_slide_webp(topic_title, "pymupdf (fitz) kutubxonasi o'rnatilmagan.", f"{prefix}_err")
        return [{"title": topic_title, "image": out}]

    doc = fitz.open(file_path)
    total = len(doc)
    for i, page in enumerate(doc):
        pix = page.get_pixmap(dpi=135)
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


# ==================== FAST SPA WEB INTERFACE WITH WATERMARK ====================

WEB_TEMPLATE = """<!doctype html>
<html lang="uz">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Darslar — Tezkor Sahifa Ko'ruvchi</title>
  <style>
    * { box-sizing: border-box; font-family: system-ui, -apple-system, Segoe UI, Roboto, sans-serif; }
    body { margin: 0; background: #0f172a; color: #f8fafc; user-select: none; -webkit-user-select: none; }
    .wrap { max-width: 1120px; margin: 0 auto; padding: 16px; }
    h1 { font-size: 21px; margin: 0 0 6px; }
    .sub { color: #94a3b8; font-size: 14px; margin-bottom: 14px; }
    .card { background: #1e293b; border: 1px solid #334155; border-radius: 14px; padding: 14px; margin-bottom: 16px; }
    .lesson-row { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 12px; padding: 13px 10px; border-bottom: 1px solid #334155; }
    .lesson-row:last-child { border-bottom: none; }
    .topic-link { font-weight: 700; font-size: 17px; color: #f8fafc; text-decoration: none; }
    .topic-link:hover { color: #60a5fa; }
    .badge {
      display: inline-block; font-size: 11px; font-weight: 700; padding: 2px 8px;
      border-radius: 6px; background: #334155; color: #93c5fd; margin-left: 6px; text-transform: uppercase;
    }
    .lesson-meta { color: #94a3b8; font-size: 13px; margin-top: 4px; }
    .num-btns { display: flex; flex-wrap: wrap; gap: 7px; }
    .num-btn {
      display: inline-flex; align-items: center; justify-content: center;
      min-width: 38px; height: 38px; padding: 0 11px; border-radius: 9px;
      background: #2563eb; color: #fff; text-decoration: none; font-weight: 700;
      border: none; cursor: pointer; transition: background .12s;
    }
    .num-btn:hover { background: #1d4ed8; }
    .num-btn.active { background: #16a34a; }
    .slide-stage {
      position: relative;
      width: 100%; min-height: 240px; border-radius: 12px; overflow: hidden;
      border: 1px solid #334155; background: #020617;
      display: flex; align-items: center; justify-content: center;
    }
    .viewer-img {
      width: 100%; max-height: 78vh; object-fit: contain; display: block;
      pointer-events: none;
    }
    .wm-layer {
      position: absolute;
      inset: 0;
      pointer-events: none;
      overflow: hidden;
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      grid-template-rows: repeat(4, 1fr);
      align-items: center;
      justify-items: center;
      z-index: 10;
    }
    .wm-tag {
      transform: rotate(-24deg);
      font-size: clamp(13px, 2vw, 21px);
      font-weight: 800;
      letter-spacing: 1.5px;
      color: rgba(239, 68, 68, 0.24);
      text-shadow: 0 0 2px rgba(255, 255, 255, 0.35);
      white-space: nowrap;
      font-family: monospace;
    }
    .nav-bar { display: flex; align-items: center; justify-content: space-between; gap: 12px; margin-top: 14px; flex-wrap: wrap; }
    .nav-btn {
      background: #334155; color: #fff; text-decoration: none; padding: 10px 18px;
      border-radius: 10px; font-weight: 600; border: none; cursor: pointer; font-size: 15px;
    }
    .nav-btn.primary { background: #2563eb; }
    .nav-btn:disabled { opacity: 0.4; pointer-events: none; }
    .top-link { color: #93c5fd; text-decoration: none; font-size: 14px; display: inline-block; margin-bottom: 12px; }
    .alert-box {
      background: #1e293b; border: 1px solid #ef4444; border-radius: 14px;
      padding: 24px; text-align: center; margin-top: 40px;
    }
    .id-pill {
      display: inline-block; background: #0f172a; border: 1px solid #334155;
      color: #38bdf8; font-weight: 700; padding: 4px 10px; border-radius: 8px;
      font-size: 13px; margin-bottom: 10px;
    }
  </style>
</head>
<body oncontextmenu="return false;">
<div class="wrap">
  {% if mode == 'denied' %}
    <div class="alert-box">
      <h2>⛔ Kirish cheklangan</h2>
      <p>{{ reason }}</p>
      <p style="color:#94a3b8; font-size:14px;">Telegram botga qaytib, kerakli darsni tanlang yoki promo-kod kiriting.</p>
    </div>
  {% elif mode == 'home' %}
    <h1>📚 Darslar</h1>
    <div class="sub">Darslarni ochish uchun Telegram bot menyusidan foydalaning</div>
    <div class="card">
      {% if decks %}
        {% for d in decks %}
          {% set idx = loop.index0 %}
          {% set count = d.slides|length %}
          <div class="lesson-row">
            <div>
              <a class="topic-link" href="/deck/{{ idx }}?page=0&t={{ token }}">
                {{ idx + 1 }}. {{ d.title }}
                {% if d.doc_type %}<span class="badge">{{ d.doc_type }}</span>{% endif %}
              </a>
              <div class="lesson-meta">Sahifalar soni: {{ count }} ta</div>
            </div>
            <div class="num-btns">
              {% for s in d.slides %}
                <a class="num-btn" href="/deck/{{ idx }}?page={{ loop.index0 }}&t={{ token }}">{{ loop.index }}</a>
              {% endfor %}
            </div>
          </div>
        {% endfor %}
      {% else %}
        <p>Hali darslar yuklanmagan.</p>
      {% endif %}
    </div>
  {% else %}
    {% if token %}
      <a class="top-link" href="/?t={{ token }}">⬅️ Darslar ro'yxatiga qaytish</a>
    {% endif %}
    <div class="card">
      <div class="id-pill">🛡 Himoyalangan ko'rish • ID: {{ user_uid }}</div>
      <h1 id="headTitle">{{ deck.title }} — Sahifa {{ page_idx + 1 }} / {{ total }}</h1>
      <div class="num-btns" id="numBtns" style="margin-bottom: 14px;">
        {% for s in deck.slides %}
          <button type="button" class="num-btn {% if loop.index0 == page_idx %}active{% endif %}" onclick="goPage({{ loop.index0 }})">{{ loop.index }}</button>
        {% endfor %}
      </div>
      <div class="slide-stage">
        <img id="slideImg" class="viewer-img" src="/img/{{ slide.image }}?t={{ token }}" alt="{{ slide.title }}" decoding="async">
        <div class="wm-layer" aria-hidden="true">
          {% for _ in range(12) %}
            <div class="wm-tag">ID:{{ user_uid }}</div>
          {% endfor %}
        </div>
      </div>
      <div class="nav-bar">
        <button type="button" id="prevBtn" class="nav-btn" onclick="goPage(curIdx - 1)">⬅️ Oldingi</button>
        <span id="captionText"><strong>{{ page_idx + 1 }} / {{ total }}</strong> — {{ slide.title }}</span>
        <button type="button" id="nextBtn" class="nav-btn primary" onclick="goPage(curIdx + 1)">Keyingi ➡️</button>
      </div>
    </div>
    <script>
      const DECK_TITLE = {{ deck.title | tojson }};
      const SLIDES = {{ deck.slides | tojson }};
      const TOKEN = {{ token | tojson }};
      let curIdx = {{ page_idx }};
      const imgCache = {};

      function imgUrl(fname) {
        return '/img/' + fname + (TOKEN ? ('?t=' + encodeURIComponent(TOKEN)) : '');
      }

      function preload(idx) {
        if (idx >= 0 && idx < SLIDES.length && !imgCache[idx]) {
          const im = new Image();
          im.src = imgUrl(SLIDES[idx].image);
          imgCache[idx] = im;
        }
      }

      function goPage(idx) {
        if (idx < 0 || idx >= SLIDES.length) return;
        curIdx = idx;
        const s = SLIDES[curIdx];
        document.getElementById('slideImg').src = imgUrl(s.image);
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
        preload(curIdx + 1);
        preload(curIdx + 2);
        preload(curIdx - 1);
      }

      document.addEventListener('keydown', (e) => {
        if (e.key === 'ArrowRight') goPage(curIdx + 1);
        if (e.key === 'ArrowLeft') goPage(curIdx - 1);
      });

      goPage(curIdx);
    </script>
  {% endif %}
</div>
</body>
</html>
"""


def authorize_web_user(token: str):
    tg_id = verify_access_token(token)
    if tg_id is None:
        return None, "Havola eskirgan yoki noto'g'ri. Telegram botdan /start bosib kiring."
    st = load_state()
    u = st["users"].get(str(tg_id))
    if u is None:
        return None, "Foydalanuvchi topilmadi. Botda /start bosing."
    if u.get("blocked") and tg_id != ADMIN_ID:
        return None, "Sizning akkauntingiz xavfsizlik qoidalarini buzganlik sababli bloklangan."
    if not u.get("phone") and tg_id != ADMIN_ID:
        return None, "Avval botda telefon raqamingizni ulashib ro'yxatdan o'ting."
    return u, ""


@app.route("/")
def web_home():
    token = request.args.get("t", "")
    u, err = authorize_web_user(token)
    if u is None:
        return render_template_string(WEB_TEMPLATE, mode="denied", reason=err), 403
    decks = load_decks()
    return render_template_string(WEB_TEMPLATE, mode="home", decks=decks, token=token)


@app.route("/health")
def web_health():
    return jsonify({"status": "ok", "decks": len(load_decks())})


@app.route("/deck/<int:deck_idx>")
def web_deck(deck_idx: int):
    token = request.args.get("t", "")
    u, err = authorize_web_user(token)
    if u is None:
        return render_template_string(WEB_TEMPLATE, mode="denied", reason=err), 403

    decks = load_decks()
    if deck_idx < 0 or deck_idx >= len(decks):
        return redirect(url_for("web_home", t=token))

    tg_id = int(u["tg_id"])
    unlocked = u.get("unlocked_decks", [])
    if tg_id != ADMIN_ID:
        if is_red_dot_active() and int(u.get("quota", 2)) <= 2:
            return render_template_string(
                WEB_TEMPLATE,
                mode="denied",
                reason="🔴 Qizil tugma yoqilgan! Darslarni ko'rish uchun Telegram botda promo-kod kiriting."
            ), 403
        if deck_idx not in unlocked:
            return render_template_string(
                WEB_TEMPLATE,
                mode="denied",
                reason="Bu dars hali ochilmagan. Telegram bot menyusidan darsni oching yoki promo-kod kiriting."
            ), 403

    deck = decks[deck_idx]
    slides = deck.get("slides", [])
    if not slides:
        return redirect(url_for("web_home", t=token))
    try:
        page_idx = int(request.args.get("page", "0"))
    except ValueError:
        page_idx = 0
    page_idx = max(0, min(page_idx, len(slides) - 1))

    return render_template_string(
        WEB_TEMPLATE,
        mode="deck",
        deck=deck,
        deck_idx=deck_idx,
        slide=slides[page_idx],
        page_idx=page_idx,
        total=len(slides),
        user_uid=u.get("uid", 0),
        token=token
    )


@app.route("/img/<path:filename>")
def web_img(filename: str):
    token = request.args.get("t", "")
    u, err = authorize_web_user(token)
    if u is None:
        return "Forbidden", 403
    with mem_lock:
        raw = MEM_IMAGES.get(filename)
    if not raw:
        return "Not found", 404
    resp = Response(raw, mimetype="image/webp")
    resp.headers["Cache-Control"] = "private, max-age=3600"
    return resp


def run_web():
    app.run(host="0.0.0.0", port=WEB_PORT, debug=False, use_reloader=False, threaded=True)


# ==================== WATERMARK ID DETECTION (OCR / PATTERN) ====================

def detect_uid_from_image(image_bytes: bytes) -> list:
    """Skrinshot yoki rasmdan ID:1001 ko'rinishidagi raqamni aniqlash."""
    found = set()
    try:
        img = Image.open(io.BytesIO(image_bytes)).convert("RGB")
        try:
            import pytesseract
            gray = img.convert("L")
            txt = pytesseract.image_to_string(gray, config="--psm 6")
            for m in re.findall(r"ID\s*[:\-]?\s*(\d{4,7})", txt, flags=re.IGNORECASE):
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
    kb.row(KeyboardButton("📚 Darslar"), KeyboardButton("🎟 Promo yasash"))
    kb.row(KeyboardButton("📊 Statistika"), KeyboardButton("🔥 Eng ko'p o'qilganlar"))
    kb.row(KeyboardButton("👥 Faollar"), KeyboardButton("🎫 Faol promokodlar"))
    kb.row(KeyboardButton("🔄 Reset statistika"), KeyboardButton(_red_dot_label()))
    kb.row(KeyboardButton("🔍 ID tekshirish va bloklash"))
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
    unlocked = set(u.get("unlocked_decks", []))
    is_admin = (tg_id == ADMIN_ID)

    for idx, d in enumerate(decks):
        dtype = d.get("doc_type", "")
        icon = doc_icon(dtype)
        tag = f" [{dtype.upper()}]" if dtype else ""
        cnt = len(d.get("slides", []))

        if is_admin or idx in unlocked:
            kb.add(
                InlineKeyboardButton(
                    f"✅ {icon} {idx + 1}. {d['title']}{tag} ({cnt} bet)",
                    url=make_deck_link(tg_id, idx, 0)
                )
            )
        else:
            kb.add(
                InlineKeyboardButton(
                    f"🔒 {icon} {idx + 1}. {d['title']}{tag} ({cnt} bet)",
                    callback_data=f"unlock_deck:{idx}"
                )
            )

    kb.add(InlineKeyboardButton("🎟 Promo kod kiritish", callback_data="enter_promo"))
    return kb


def send_lessons_menu(chat_id: int, u: dict):
    # Avval kanaldagi o'chirilgan postlarni tekshirib, o'chganlarini ro'yxatdan chiqaramiz
    verify_channel_posts_alive()
    decks = load_decks()
    quota = int(u.get("quota", 2))
    unlocked_cnt = len(u.get("unlocked_decks", []))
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


def ensure_registered(message) -> dict | None:
    u = get_or_create_user(message.from_user)
    if u.get("blocked") and message.from_user.id != ADMIN_ID:
        bot.send_message(
            message.chat.id,
            f"⛔ Sizning akkauntingiz (ID: `{u['uid']}`) xavfsizlik qoidalarini buzgani uchun bloklangan.",
            parse_mode="Markdown"
        )
        return None

    if not u.get("phone") and message.from_user.id != ADMIN_ID:
        bot.send_message(
            message.chat.id,
            f"👋 Assalomu alaykum, **{u['name']}**!\n"
            f"🆔 Sizga berilgan shaxsiy ID: `{u['uid']}`\n\n"
            "Botdan foydalanish va 2 ta bepul darsni ochish uchun avval pastdagi tugma orqali **telefon raqamingizni ulashing**:",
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
    quota = int(u.get("quota", 2))
    unlocked_cnt = len(u.get("unlocked_decks", []))
    remain = max(0, quota - unlocked_cnt)
    bot.send_message(
        message.chat.id,
        f"👤 **Profil ma'lumotlari**\n\n"
        f"🆔 Shaxsiy ID: `{u['uid']}`\n"
        f"📱 Telefon: `{u.get('phone') or 'Kiritilmagan'}`\n"
        f"🔓 Ochilgan darslar: **{unlocked_cnt} / {quota}**\n"
        f"🎯 Qolgan limit: **{remain} ta dars**\n\n"
        "⚠️ *Diqqat: Har bir sahifa ustida sizning shaxsiy ID raqamingiz tushirilgan. Sahifalarni rasmga olib tarqatish bloklanishga olib keladi.*",
        parse_mode="Markdown"
    )


@bot.message_handler(func=lambda m: m.text == "🎟 Promo kod kiritish")
def btn_enter_promo_text(message):
    u = ensure_registered(message)
    if u is None:
        return
    user_steps[message.from_user.id] = {"step": "await_promo_code"}
    bot.send_message(
        message.chat.id,
        "🎟 **Promo kodni yuboring:**\n"
        "*(Admindan olgan promo-kodni yozing — u sizga belgilangan miqdorda dars ochish imkonini beradi)*",
        parse_mode="Markdown"
    )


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


@bot.message_handler(commands=["del_deck"])
def cmd_del_deck(message):
    if not is_admin(message):
        return
    parts = (message.text or "").split(maxsplit=1)
    decks = load_decks()
    if len(parts) < 2 or not parts[1].strip().isdigit():
        lines = ["🗑 O'chirish uchun raqamni yozing: `/del_deck 1`\n"]
        for i, d in enumerate(decks, start=1):
            lines.append(f"{i}. {d.get('title')} ({len(d.get('slides', []))} bet)")
        bot.send_message(message.chat.id, "\n".join(lines) if decks else "Darslar yo'q.", parse_mode="Markdown")
        return

    idx = int(parts[1].strip()) - 1
    if idx < 0 or idx >= len(decks):
        bot.send_message(message.chat.id, "❌ Bunday raqamli dars topilmadi.")
        return

    with mem_lock:
        removed = MEM_DECKS.pop(idx)
        _drop_deck_images_unlocked(removed)
    bot.send_message(message.chat.id, f"✅ **{removed.get('title')}** darsi xotiradan o'chirildi.", parse_mode="Markdown")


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
    save_state(st)
    return code


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "🎫 Faol promokodlar")
def admin_active_promos(message):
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
    st = load_state()
    decks = load_decks()
    users = st.get("users", {})
    total_users = len(users)
    verified_users = sum(1 for u in users.values() if u.get("phone"))
    blocked_users = sum(1 for u in users.values() if u.get("blocked"))
    promo_users = sum(1 for u in users.values() if int(u.get("quota", 2)) > 2)
    total_views = int(st.get("total_views", 0))
    active_promos = sum(1 for p in st.get("promos", {}).values() if len(p.get("used_by", [])) < int(p.get("max_uses", 1)))

    bot.send_message(
        message.chat.id,
        f"📊 **Umumiy statistika**\n\n"
        f"👥 Jami foydalanuvchilar: **{total_users}**\n"
        f"📱 Raqam ulashganlar: **{verified_users}**\n"
        f"🎟 Promo olganlar: **{promo_users}**\n"
        f"⛔ Bloklanganlar: **{blocked_users}**\n"
        f"📚 Kanaldagi faol darslar: **{len(decks)}**\n"
        f"👁 Jami dars ochishlar soni: **{total_views}**\n"
        f"🎫 Ishlatilmagan promo-kodlar: **{active_promos}**",
        parse_mode="Markdown"
    )


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "🔥 Eng ko'p o'qilganlar")
def admin_top_books(message):
    st = load_state()
    decks = load_decks()
    deck_views = st.get("deck_views", {})
    if not decks:
        bot.send_message(message.chat.id, "📚 Hozircha darslar mavjud emas.")
        return

    ranked = []
    for idx, d in enumerate(decks):
        v = int(deck_views.get(str(idx), 0))
        ranked.append((v, idx, d.get("title", f"Dars {idx+1}")))
    ranked.sort(key=lambda x: (-x[0], x[1]))

    lines = ["🔥 **Eng ko'p o'qilgan darslar (Top 10):**\n"]
    for pos, (v, idx, title) in enumerate(ranked[:10], start=1):
        lines.append(f"{pos}. **{title}** — {v} marta ochilgan")

    bot.send_message(message.chat.id, "\n".join(lines), parse_mode="Markdown")


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "👥 Faollar")
def admin_active_users(message):
    st = load_state()
    users = list(st.get("users", {}).values())
    if not users:
        bot.send_message(message.chat.id, "👥 Hozircha foydalanuvchilar yo'q.")
        return

    users.sort(key=lambda u: (-int(u.get("views", 0)), -int(u.get("last_active", 0))))
    lines = ["👥 **Eng faol foydalanuvchilar (Top 15):**\n"]
    for pos, u in enumerate(users[:15], start=1):
        status = "⛔" if u.get("blocked") else "✅"
        phone = u.get("phone") or "raqamsiz"
        lines.append(
            f"{pos}. {status} `ID:{u['uid']}` | **{u['name']}** ({phone}) — "
            f"{u.get('views', 0)} marta | limit: {len(u.get('unlocked_decks', []))}/{u.get('quota', 2)}"
        )

    bot.send_message(message.chat.id, "\n".join(lines), parse_mode="Markdown")


@bot.message_handler(func=lambda m: is_admin(m) and m.text == "🔄 Reset statistika")
def admin_reset_stats_confirm(message):
    kb = InlineKeyboardMarkup(row_width=2)
    kb.add(
        InlineKeyboardButton("✅ Ha, nolga tushir", callback_data="confirm_reset_stats"),
        InlineKeyboardButton("❌ Bekor qilish", callback_data="cancel_reset_stats"),
    )
    bot.send_message(
        message.chat.id,
        "⚠️ **Statistikani nolga tushirishni tasdiqlaysizmi?**\n"
        "*(Dars ko'rishlar soni va faollik hisoblagichlari 0 bo'ladi, foydalanuvchilar va darslar o'chmaydi)*",
        reply_markup=kb,
        parse_mode="Markdown"
    )


def handle_admin_red_dot(message):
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
        "Tarqatilgan **rasmni (skrinshotni)** shu yerga tashlang yoki rasm ustidagi **ID raqamini** yozing (masalan: `1001`):",
        parse_mode="Markdown"
    )


def send_admin_user_inspection(chat_id: int, uid: int):
    key, u = find_user_by_uid(uid)
    if u is None:
        bot.send_message(chat_id, f"❌ `ID:{uid}` bo'yicha foydalanuvchi topilmadi.", parse_mode="Markdown")
        return

    status = "⛔ BLOKLANGAN" if u.get("blocked") else "✅ FAOL"
    uname = f"@{u['username']}" if u.get("username") else "yo'q"
    text = (
        f"🛡 **Foydalanuvchi ma'lumotlari**\n\n"
        f"🆔 Shaxsiy ID: `{u['uid']}`\n"
        f"👤 Ism: **{u['name']}**\n"
        f"🔗 Username: {uname}\n"
        f"📱 Telefon: `{u.get('phone') or 'Ulashilmagan'}`\n"
        f"📊 Holati: **{status}**\n"
        f"🔓 Ochilgan darslar: **{len(u.get('unlocked_decks', []))} / {u.get('quota', 2)}**"
    )
    kb = InlineKeyboardMarkup(row_width=2)
    kb.add(
        InlineKeyboardButton("⛔ Bloklansin", callback_data=f"block_uid:{u['uid']}"),
        InlineKeyboardButton("✅ Bloklanmasin", callback_data=f"unblock_uid:{u['uid']}"),
    )
    bot.send_message(chat_id, text, reply_markup=kb, parse_mode="Markdown")


@bot.message_handler(content_types=["photo"])
def on_private_photo(message):
    if not is_admin(message):
        return
    file_info = bot.get_file(message.photo[-1].file_id)
    img_bytes = bot.download_file(file_info.file_path)

    caption_ids = [int(x) for x in re.findall(r"\d{4,7}", message.caption or "")]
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
            "Iltimos, rasmda ko'ringan **ID raqamini** raqam ko'rinishida yozib yuboring (masalan: `1001`):",
            parse_mode="Markdown"
        )


# ==================== TEXT STATE HANDLER (PROMO & ID INPUT) ====================

@bot.message_handler(func=lambda m: m.chat.type == "private" and isinstance(m.text, str))
def on_private_text(message):
    uid_tg = message.from_user.id
    txt = message.text.strip()
    state_info = user_steps.get(uid_tg)

    if state_info and state_info.get("step") == "await_promo_code":
        user_steps.pop(uid_tg, None)
        u = ensure_registered(message)
        if u is None:
            return
        code = txt.upper().strip()
        st = load_state()
        promo = st.get("promos", {}).get(code)
        if not promo:
            bot.send_message(message.chat.id, "❌ Bunday promo-kod topilmadi. Kodni tekshirib qayta urinib ko'ring.")
            return
        used_by = promo.get("used_by", [])
        if uid_tg in used_by:
            bot.send_message(message.chat.id, "⚠️ Siz bu promo-koddan avval foydalangansiz.")
            return
        if len(used_by) >= int(promo.get("max_uses", 1)):
            bot.send_message(message.chat.id, "❌ Bu promo-kod allaqachon ishlatib bo'lingan.")
            return

        bonus = int(promo.get("bonus_lessons", 10))
        used_by.append(uid_tg)
        promo["used_by"] = used_by
        key = str(uid_tg)
        st["users"][key]["quota"] = int(st["users"][key].get("quota", 2)) + bonus
        save_state(st)

        updated_u = st["users"][key]
        bot.send_message(
            message.chat.id,
            f"🎉 **Promo-kod faollashtirildi!**\n"
            f"➕ Sizga **+{bonus} ta dars** ochish huquqi qo'shildi.\n"
            f"🔓 Umumiy limitingiz: **{updated_u['quota']} ta dars**.",
            parse_mode="Markdown"
        )
        send_lessons_menu(message.chat.id, updated_u)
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
            m = re.search(r"\d{4,7}", txt)
            if not m:
                bot.send_message(message.chat.id, "⚠️ Iltimos, to'g'ri ID raqamini kiriting (masalan: `1001`).", parse_mode="Markdown")
                return
            user_steps.pop(ADMIN_ID, None)
            send_admin_user_inspection(message.chat.id, int(m.group(0)))
            return

    u = ensure_registered(message)
    if u is not None:
        send_lessons_menu(message.chat.id, u)


# ==================== CALLBACK QUERIES ====================

@bot.callback_query_handler(func=lambda c: True)
def on_callback(call):
    data = call.data or ""
    tg_id = call.from_user.id

    if data == "enter_promo":
        bot.answer_callback_query(call.id)
        u = get_or_create_user(call.from_user)
        if u.get("blocked") and tg_id != ADMIN_ID:
            bot.send_message(call.message.chat.id, "⛔ Akkauntingiz bloklangan.")
            return
        if not u.get("phone") and tg_id != ADMIN_ID:
            bot.send_message(
                call.message.chat.id,
                "📱 Avval telefon raqamingizni ulashing:",
                reply_markup=phone_request_kb()
            )
            return
        user_steps[tg_id] = {"step": "await_promo_code"}
        bot.send_message(
            call.message.chat.id,
            "🎟 **Promo kodni yozib yuboring:**",
            parse_mode="Markdown"
        )
        return

    if data.startswith("unlock_deck:"):
        try:
            deck_idx = int(data.split(":", 1)[1])
        except ValueError:
            bot.answer_callback_query(call.id, "Xato so'rov")
            return

        u = get_or_create_user(call.from_user)
        if u.get("blocked") and tg_id != ADMIN_ID:
            bot.answer_callback_query(call.id, "⛔ Akkauntingiz bloklangan!", show_alert=True)
            return

        if not u.get("phone") and tg_id != ADMIN_ID:
            bot.answer_callback_query(call.id, "Avval telefon raqamingizni ulashing!", show_alert=True)
            bot.send_message(
                call.message.chat.id,
                "📱 Darslarni ochish uchun avval telefon raqamingizni ulashing:",
                reply_markup=phone_request_kb()
            )
            return

        decks = load_decks()
        if deck_idx < 0 or deck_idx >= len(decks):
            bot.answer_callback_query(call.id, "Dars topilmadi")
            return

        st = load_state()
        key = str(tg_id)
        u_db = st["users"][key]
        unlocked = u_db.get("unlocked_decks", [])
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

        if deck_idx not in unlocked and tg_id != ADMIN_ID:
            if len(unlocked) >= quota:
                bot.answer_callback_query(call.id, "Bepul limit tugadi!", show_alert=True)
                kb = InlineKeyboardMarkup(row_width=1)
                kb.add(InlineKeyboardButton("🎟 Promo kod kiritish", callback_data="enter_promo"))
                bot.send_message(
                    call.message.chat.id,
                    f"🔒 **Sizning bepul 2 ta dars ochish limitingiz tugadi!**\n\n"
                    f"Davom etish uchun **admindan promo-kod sotib oling** va **+10 ta dars** oching.\n"
                    f"🆔 Sizning ID: `{u_db['uid']}`",
                    reply_markup=kb,
                    parse_mode="Markdown"
                )
                return

            unlocked.append(deck_idx)
            u_db["unlocked_decks"] = unlocked

        u_db["views"] = int(u_db.get("views", 0)) + 1
        u_db["last_active"] = int(time.time())
        st["deck_views"][str(deck_idx)] = int(st["deck_views"].get(str(deck_idx), 0)) + 1
        st["total_views"] = int(st.get("total_views", 0)) + 1
        save_state(st)

        bot.answer_callback_query(call.id, "✅ Dars ochildi!")
        try:
            bot.edit_message_reply_markup(
                chat_id=call.message.chat.id,
                message_id=call.message.message_id,
                reply_markup=lessons_inline_kb(u_db)
            )
        except Exception:
            pass

        link = make_deck_link(tg_id, deck_idx, 0)
        open_kb = InlineKeyboardMarkup(row_width=1)
        open_kb.add(InlineKeyboardButton(f"📖 {decks[deck_idx]['title']} — Ochish", url=link))
        bot.send_message(
            call.message.chat.id,
            f"✅ **{decks[deck_idx]['title']}** darsi ochildi!\n"
            f"🛡 Sahifada sizning shaxsiy ID (`{u_db['uid']}`) ko'rinadi.",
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
            st["deck_views"] = {}
            st["total_views"] = 0
            for u in st.get("users", {}).values():
                u["views"] = 0
            save_state(st)
            bot.answer_callback_query(call.id, "✅ Statistika tozalandi!")
            bot.edit_message_text(
                "🔄 **Statistika muvaffaqiyatli nolga tushirildi.**",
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
                st = load_state()
                st["users"][key]["blocked"] = True
                save_state(st)
                bot.answer_callback_query(call.id, f"⛔ ID:{uid} bloklandi!", show_alert=True)
                bot.edit_message_text(
                    f"⛔ **Foydalanuvchi bloklandi!**\n"
                    f"🆔 ID: `{uid}` | **{u['name']}** (`{u.get('phone') or ''}`)",
                    chat_id=call.message.chat.id,
                    message_id=call.message.message_id,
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
                save_state(st)
                bot.answer_callback_query(call.id, f"✅ ID:{uid} blokdan chiqarildi!", show_alert=True)
                bot.edit_message_text(
                    f"✅ **Foydalanuvchi bloklanmadi / faol holatda!**\n"
                    f"🆔 ID: `{uid}` | **{u['name']}** (`{u.get('phone') or ''}`)",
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
        title = str(d.get("title", f"Dars {i}")).replace("|", "/").strip()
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
            f"✅ **Kanaldan yangi material qo'shildi:** **{added_topic}** (+{added_pages_cnt} bet)\n\n"
            f"{tbl}"
        )
        bot.send_message(ADMIN_ID, msg, parse_mode="Markdown")
    except Exception as e:
        print(f"[Admin table notify error]: {e}")


def handle_channel_material_bg(message):
    try:
        raw_caption = (message.caption or "").strip()

        if message.photo:
            file_info = bot.get_file(message.photo[-1].file_id)
            data = bot.download_file(file_info.file_path)
            topic_title, note = parse_topic_meta(raw_caption, "Kanal rasmlari")
            img = Image.open(io.BytesIO(data)).convert("RGB")
            out = put_mem_image(img, f"p_{message.message_id}")
            pages = [{"title": note or topic_title, "image": out}]
            add_slides_to_topic(topic_title, pages, msg_id=message.message_id, file_name=topic_title, doc_type="img")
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

                add_slides_to_topic(topic_title, pages, msg_id=message.message_id, file_name=fname, doc_type=doc_type)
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
    if message.chat.id != CHANNEL_ID:
        return
    threading.Thread(target=handle_channel_material_bg, args=(message,), daemon=True).start()


if __name__ == "__main__":
    load_state()
    threading.Thread(target=channel_sync_loop, daemon=True).start()
    t = threading.Thread(target=run_web, daemon=True)
    t.start()
    print(f"Web sahifa ishga tushdi: http://127.0.0.1:{WEB_PORT} (Public/LAN: {base_web_url()})")
    print("Bot ishga tushdi (Faqat CHANNEL_ID maxfiy kanal rejimi)...")
    bot.infinity_polling(allowed_updates=["message", "callback_query", "channel_post"])
