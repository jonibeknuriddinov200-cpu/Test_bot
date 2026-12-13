import os
import io
import tempfile
import shutil
import re
import time
import json
import datetime
import threading
import hashlib
import random
import requests
import telebot
from telebot import types
from flask import Flask, request, abort, send_file
from urllib.parse import urlparse
import docx
from docx.shared import Pt as DPt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH as DA, WD_BREAK
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

TOKEN = os.environ["BOT_TOKEN"]  # Render'da Environment Variables ichiga qoʻyiladi
SECRET = hashlib.sha256(TOKEN.encode()).hexdigest()[:32]  # webhook himoyasi

bot = telebot.TeleBot(TOKEN, threaded=False)
app = Flask(__name__)
BTN_PRES = "🎞 Taqdimot"
BTN_REF = "📄 Referat"
BTN_MUST = "📝 Mustaqil taʼlim"
BTN_ART = "🔬 Ilmiy maqola"
BTN_DL = "📥 Video yuklash"
BTN_HELP = "ℹ️ Yordam"
BTN_CHESS = "♟ Shaxmat"
BTN_CHECK = "⚪ Shashka"

SEP = r"(?m)^\s*(?:-{3,}|[—–]+|_{3,}|={3,}|\*{3,})\s*$"  # slaydlar orasidagi ajratgich
MAX_SLIDES = 20
GREEN = RGBColor(0x1B, 0x5E, 0x20)
LIGHT = RGBColor(0xE8, 0xF5, 0xE9)
DARK = RGBColor(0x21, 0x21, 0x21)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

pres_wait = set()  # taqdimot matnini kutayotgan foydalanuvchilar


def main_keyboard():
    kb = types.ReplyKeyboardMarkup(resize_keyboard=True, row_width=2)
    kb.add(types.KeyboardButton(BTN_PRES), types.KeyboardButton(BTN_REF),
           types.KeyboardButton(BTN_MUST), types.KeyboardButton(BTN_ART), types.KeyboardButton(BTN_DL), types.KeyboardButton(BTN_CHESS), types.KeyboardButton(BTN_CHECK), types.KeyboardButton(BTN_HELP))
    return kb


def parse_slides(text):
    """Matnni [(sarlavha, [punktlar]), ...] ga ajratadi. 1-blok — titul sahifa."""
    slides = []
    for block in re.split(SEP, text.strip()):
        lines = [l.strip() for l in block.strip().splitlines() if l.strip()]
        if not lines:
            continue
        title = lines[0].lstrip("#").strip()
        items = [re.sub(r"^[-•*–]\s+", "", l) for l in lines[1:]]
        slides.append((title, items))
    return slides[:MAX_SLIDES]


def _text(slide, text, x, y, w, h, size, bold=False, color=DARK,
          align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for i, line in enumerate(text.split("\n")):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        para.space_after = Pt(10)
        run = para.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.name = "Calibri"
        run.font.color.rgb = color
    return box


# Taqdimot uslublari: rang + dizayn (layout)
THEMES = {
    "green":  dict(title="🟢 Yashil",      main="1B5E20", light="E8F5E9", bg="FFFFFF", text="212121", head="FFFFFF", layout="bar"),
    "blue":   dict(title="🔵 Koʻk",        main="0D47A1", light="E3F2FD", bg="FFFFFF", text="212121", head="FFFFFF", layout="side"),
    "purple": dict(title="🟣 Binafsha",    main="4A148C", light="F3E5F5", bg="FFFFFF", text="212121", head="FFFFFF", layout="line"),
    "orange": dict(title="🟠 Toʻq sariq",  main="E65100", light="FFF3E0", bg="FFFFFF", text="212121", head="FFFFFF", layout="bar"),
    "red":    dict(title="🔴 Qizil",       main="B71C1C", light="FFEBEE", bg="FFFFFF", text="212121", head="FFFFFF", layout="line"),
    "teal":   dict(title="🩵 Moviy-yashil", main="00695C", light="E0F2F1", bg="FFFFFF", text="212121", head="FFFFFF", layout="side"),
    "dark":   dict(title="⚫ Qora",        main="FFC107", light="2A3547", bg="161F2C", text="ECEFF1", head="161F2C", layout="dark"),
}


def _rect(slide, x, y, w, h, color):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    return shp


def build_pptx(slides, theme="green"):
    th = THEMES.get(theme, THEMES["green"])
    C = {k: RGBColor.from_string(th[k]) for k in ("main", "light", "bg", "text", "head")}
    layout = th["layout"]
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    def background(sl, color):
        sl.background.fill.solid()
        sl.background.fill.fore_color.rgb = color

    # titul sahifa
    title, items = slides[0]
    s = prs.slides.add_slide(blank)
    if layout == "dark":
        tbg, tfg, sfg, line = C["bg"], C["main"], C["text"], C["main"]
    else:
        tbg, tfg, sfg, line = C["main"], C["head"], C["light"], C["light"]
    background(s, tbg)
    if layout == "side":
        _rect(s, 0, 0, 0.45, 7.5, line)
    tsize = 48 if len(title) <= 40 else (36 if len(title) <= 70 else 28)
    _text(s, title, 1, 2.2, 11.3, 2.0, tsize, True, tfg, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
    _rect(s, 5.67, 4.25, 2.0, 0.07, line)
    if items:
        _text(s, "\n".join(items), 1, 4.5, 11.3, 1.8, 24, False, sfg, PP_ALIGN.CENTER)

    # qolgan slaydlar
    for n, (title, items) in enumerate(slides[1:], start=2):
        s = prs.slides.add_slide(blank)
        if not items:  # faqat sarlavha — boʻlim slaydi
            background(s, C["light"])
            _text(s, title, 1, 2.5, 11.3, 2.5, 40, True, C["main"], PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        else:
            background(s, C["bg"])
            hsize = 34 if len(title) <= 45 else (28 if len(title) <= 70 else 22)
            x0, w0, y0 = 0.8, 11.7, 1.8
            if layout == "bar":
                _rect(s, 0, 0, 13.333, 1.3, C["main"])
                _text(s, title, 0.6, 0.15, 12.1, 1.0, hsize, True, C["head"], PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
                y0 = 1.7
            elif layout == "side":
                _rect(s, 0, 0, 0.45, 7.5, C["main"])
                _text(s, title, 0.9, 0.2, 11.8, 1.1, hsize, True, C["main"], PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
                _rect(s, 0.9, 1.35, 11.8, 0.04, C["main"])
                x0, w0, y0 = 1.1, 11.4, 1.75
            elif layout == "line":
                _text(s, title, 0.8, 0.25, 11.7, 1.1, hsize, True, C["main"], PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
                _rect(s, 0.8, 1.4, 2.5, 0.09, C["main"])
                y0 = 1.85
            else:  # dark
                _rect(s, 0, 0, 0.25, 7.5, C["main"])
                _text(s, title, 0.8, 0.25, 11.7, 1.1, hsize, True, C["main"], PP_ALIGN.LEFT, MSO_ANCHOR.MIDDLE)
                _rect(s, 0.8, 1.4, 11.7, 0.03, C["light"])
                y0 = 1.8
            total = sum(len(i) for i in items)
            if len(items) > 12 or total > 1000:
                size = 16
            elif len(items) > 9 or total > 700:
                size = 20
            elif len(items) > 6 or total > 450:
                size = 24
            else:
                size = 28
            _text(s, "\n".join("•  " + i for i in items), x0, y0, w0, 7.1 - y0, size, color=C["text"])
        _text(s, str(n), 12.2, 6.85, 0.8, 0.4, 14, False, C["main"], PP_ALIGN.RIGHT)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf


style_wait = {}  # uslub tanlashni kutayotgan soʻrovlar: user_id -> {...}


def style_markup():
    markup = types.InlineKeyboardMarkup(row_width=2)
    markup.add(*[types.InlineKeyboardButton(t["title"], callback_data=f"st:{k}") for k, t in THEMES.items()])
    markup.add(types.InlineKeyboardButton("🎲 Tasodifiy", callback_data="st:random"))
    return markup


def ask_style(chat_id):
    bot.send_message(chat_id, "🎨 Taqdimot uslubini tanlang:", reply_markup=style_markup())


def send_pptx(chat_id, slides, theme, caption):
    bot.send_chat_action(chat_id, "upload_document")
    buf = build_pptx(slides, theme)
    fname = (re.sub(r"[^\w\-]+", "_", slides[0][0]).strip("_")[:40] or "taqdimot") + ".pptx"
    buf.name = fname
    bot.send_document(chat_id, buf, visible_file_name=fname, caption=caption)


def make_presentation(chat_id, uid, text):
    slides = parse_slides(text)
    if len(slides) < 2:
        bot.send_message(chat_id, "Kamida 2 ta blok kerak: titul sahifa va bitta slayd.\n"
                                  "Bloklar orasiga --- qatorini qoʻying. Namuna uchun «🎞 Taqdimot» ni bosing.")
        return
    style_wait[uid] = {"kind": "text", "text": text}
    ask_style(chat_id)


def build_text_presentation(chat_id, uid, text, theme):
    try:
        slides = parse_slides(text)
        send_pptx(chat_id, slides, theme, f"✅ Taqdimot tayyor: {len(slides)} ta slayd.")
        pres_wait.discard(uid)
    except Exception as e:
        print("Taqdimot xatosi:", e)
        bot.send_message(chat_id, "Taqdimot yaratishda xatolik boʻldi. Matnni tekshirib, qayta yuboring.")


PRES_HELP = (
    "🎞 Taqdimot tayyorlash\n\n"
    "Slaydlar matnini BITTA xabarda yuboring:\n"
    "• Slaydlar orasiga --- (uchta chiziq) qatorini qoʻying.\n"
    "• Birinchi blok — titul sahifa (1-qator sarlavha, qolgani muallif).\n"
    "• Keyingi bloklarda 1-qator — slayd sarlavhasi, qolgan qatorlar — punktlar.\n"
    f"• Eng koʻpi bilan {MAX_SLIDES} ta slayd.\n\n"
    "Pastdagi namunani nusxalab, oʻzgartirib yuboring. Bekor qilish: /bekor"
)
PRES_EXAMPLE = (
    "Fermentatsiya asoslari\n"
    "Talaba: Ismingiz\n"
    "---\n"
    "Fermentatsiya nima?\n"
    "- Mikroorganizmlar yordamida moddalar hosil qilish\n"
    "- Aerob va anaerob turlari bor\n"
    "---\n"
    "Harorat va pH\n"
    "- Optimal harorat oʻsishni tezlashtiradi\n"
    "- Juda yuqori harorat fermentlarni buzadi\n"
    "---\n"
    "Xulosa\n"
    "- Omillarni nazorat qilish unumdorlikni oshiradi"
)


# ---------- AI taqdimot (Gemini) ----------
GEMINI_KEY = os.environ.get("GEMINI_API_KEY")
# Model nomlari tez-tez yangilanadi: GEMINI_MODEL berilsa, birinchi shu sinaladi
GEMINI_MODELS = [m for m in [os.environ.get("GEMINI_MODEL"), "gemini-flash-latest",
                             "gemini-3.5-flash", "gemini-2.5-flash"] if m]
# Zaxira AI: OpenAI formatidagi istalgan API (standart: Groq, bepul). Gemini ishlamasa shu ishlaydi.
FALLBACK_KEY = os.environ.get("GROQ_API_KEY") or os.environ.get("FALLBACK_API_KEY")
FALLBACK_URL = os.environ.get("FALLBACK_URL", "https://api.groq.com/openai/v1/chat/completions")
FALLBACK_MODEL = os.environ.get("FALLBACK_MODEL")  # berilmasa, Groq modellari ketma-ket sinaladi
FALLBACK_MODELS = [FALLBACK_MODEL] if FALLBACK_MODEL else ["llama-3.3-70b-versatile", "openai/gpt-oss-120b", "llama-3.1-8b-instant"]
fb_note = ""  # zaxira AI nima uchun ishlamagani (foydalanuvchiga koʻrsatiladi)

ai_wait = set()
_good_model = None


class GeminiBusy(Exception):
    pass


def build_prompt(topic, n):
    return (
        f'Sen taqdimot matnini yozuvchi yordamchisan. Mavzu: "{topic}".\n'
        "Til: o\u02bbzbek tili, lotin yozuvi.\n"
        f"Jami {n} ta slayd yoz: 1-slayd — titul sahifa, oxirgi slayd — xulosa.\n\n"
        "FORMAT (qat\u02bciy rioya qil):\n"
        "- Slaydlar orasiga alohida qatorda --- qo\u02bby.\n"
        "- Titul sahifa: faqat 1 qator — taqdimot sarlavhasi.\n"
        "- Boshqa slaydlarda 1-qator — slayd sarlavhasi, keyingi qatorlar — punktlar, har biri \"- \" bilan boshlansin.\n"
        "- Har slaydda 4–6 ta punkt, har biri bitta to\u02bbliq jumla (20 so\u02bbzdan oshmasin).\n"
        "- Markdown (**, #, jadval), \"Slayd 1\" kabi raqamlash va izoh yozma. Faqat taqdimot matni bo\u02bblsin.\n\n"
        "Mazmun izchil bo\u02bblsin: kirish, asosiy tushunchalar, jarayonlar, misollar, qo\u02bbllanilishi, xulosa.\n"
        "Faqat aniq va ishonchli ma\u02bclumot yoz. Bilmagan raqam yoki faktni o\u02bbylab topma."
    )


def _gemini_post(model, prompt):
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    return requests.post(
        url,
        headers={"x-goog-api-key": GEMINI_KEY, "Content-Type": "application/json"},
        json={"contents": [{"parts": [{"text": prompt}]}],
              "generationConfig": {"temperature": 0.6, "maxOutputTokens": 8192}},
        timeout=100,
    )


def _discover_models():
    """Kalit uchun mavjud flash modellarini Google'dan soʻraydi."""
    try:
        r = requests.get("https://generativelanguage.googleapis.com/v1beta/models?pageSize=200",
                         headers={"x-goog-api-key": GEMINI_KEY}, timeout=20)
        r.raise_for_status()
        bad = ("lite", "image", "tts", "live", "audio", "embedding", "robotics", "computer", "native")
        names = [m["name"].split("/")[-1] for m in r.json().get("models", [])
                 if "generateContent" in m.get("supportedGenerationMethods", [])]
        flash = [n for n in names if "flash" in n and not any(x in n for x in bad)]
        print("Topilgan flash modellar:", flash[:8])
        return sorted(flash, reverse=True)[:4]
    except Exception as e:
        print("Modellarni aniqlashda xato:", repr(e))
        return []


def _gemini_text(prompt):
    """Gemini'dan matn oladi. Model topilmasa yoki limiti boʻlsa, keyingisini sinaydi."""
    global _good_model
    order = ([_good_model] if _good_model else []) + [m for m in GEMINI_MODELS if m != _good_model]
    tried, busy = set(), []

    def attempt(model):
        global _good_model
        tried.add(model)
        r = _gemini_post(model, prompt)
        if r.status_code in (404, 429, 503):
            print(f"Gemini {model}: {r.status_code} {r.text[:300]}")
            if r.status_code != 404:
                busy.append(f"{model}: {r.status_code}")
            if model == _good_model:
                _good_model = None
            return None
        if r.status_code >= 400:  # kalit notoʻgʻri, hudud cheklovi va h.k.
            print(f"Gemini {model}: {r.status_code} {r.text[:300]}")
            raise RuntimeError(f"{model}: {r.status_code}")
        parts = r.json()["candidates"][0]["content"]["parts"]
        _good_model = model
        return "".join(p.get("text", "") for p in parts)

    for model in order:
        text = attempt(model)
        if text is not None:
            return text
    for model in _discover_models():
        if model in tried:
            continue
        text = attempt(model)
        if text is not None:
            return text
    if busy:
        raise GeminiBusy("; ".join(busy))
    raise RuntimeError("Mos Gemini modeli topilmadi")


def fallback_text(prompt):
    global fb_note
    last = ""
    for model in FALLBACK_MODELS:
        r = requests.post(
            FALLBACK_URL,
            headers={"Authorization": f"Bearer {FALLBACK_KEY}", "Content-Type": "application/json"},
            json={"model": model,
                  "messages": [{"role": "user", "content": prompt}],
                  "temperature": 0.6, "max_tokens": 6000},
            timeout=100,
        )
        if r.status_code < 400:
            return r.json()["choices"][0]["message"]["content"]
        print(f"Zaxira AI {model}: {r.status_code} {r.text[:300]}")
        try:
            msg = r.json().get("error", {}).get("message", "")
        except Exception:
            msg = ""
        last = f"{model}: {r.status_code} {msg[:120]}".strip()
        if r.status_code in (401, 403):  # kalit notoʻgʻri — boshqa model yordam bermaydi
            break
    fb_note = "Zaxira AI xatosi — " + last
    raise RuntimeError(fb_note)


def gemini_text(prompt):
    """Avval Gemini, ishlamasa zaxira AI."""
    global fb_note
    err = None
    fb_note = "" if FALLBACK_KEY else "Zaxira AI ulanmagan (Render'da GROQ_API_KEY topilmadi)."
    if GEMINI_KEY:
        try:
            return _gemini_text(prompt)
        except Exception as e:
            err = e
            print("Gemini ishlamadi:", repr(e))
    if FALLBACK_KEY:
        try:
            return fallback_text(prompt)
        except Exception as e:
            print("Zaxira AI ishlamadi:", repr(e))
            if err is None:
                raise
    if err is not None:
        raise err
    raise RuntimeError("AI kaliti topilmadi")


def _clean_line(l):
    l = l.replace("**", "").replace("__", "").replace("`", "")
    l = re.sub(r"^\s*#+\s*", "", l)
    return l.strip()


def slides_from_text(raw, name=None):
    """Gemini yozgan oddiy matnni slaydlarga ajratadi (qoʻlda yozilgan matn bilan bir xil format)."""
    raw = "\n".join(_clean_line(l) for l in raw.replace("\r", "").splitlines())
    slides = []
    for t, items in parse_slides(raw):
        t = re.sub(r"^(?:slayd|slide)\s*\d+\s*[:.\-–—]\s*", "", t, flags=re.I)[:100]
        items = [i[:250] for i in items if i][:10]
        if t:
            slides.append((t, items))
    if len(slides) < 2:
        raise ValueError("Boʻsh yoki notoʻgʻri javob")
    if name:
        slides[0] = (slides[0][0], [f"Tayyorladi: {name}"])
    return slides


def parse_request(text):
    """'Fermentatsiya, 8 slayd' -> ('Fermentatsiya', 8)"""
    text = " ".join(text.split())
    n = 15
    m = re.search(r"(\d{1,2})\s*(?:ta\s*)?sl[ae]?[yi]?d\w*", text, re.I)
    if m:
        n = int(m.group(1))
        text = (text[:m.start()] + " " + text[m.end():])
    topic = text.strip(" ,.;:-")[:120]
    return topic, max(15, min(MAX_SLIDES, n))


def run_ai(chat_id, uid, topic, n, name, theme="green"):
    try:
        bot.send_chat_action(chat_id, "typing")
        slides = slides_from_text(gemini_text(build_prompt(topic, n)), name)
        bot.send_chat_action(chat_id, "upload_document")
        buf = build_pptx(slides, theme)
        fname = (re.sub(r"[^\w\-]+", "_", slides[0][0]).strip("_")[:40] or "taqdimot") + ".pptx"
        buf.name = fname
        bot.send_document(
            chat_id, buf, visible_file_name=fname,
            caption=f"✅ {len(slides)} ta slayd tayyor.\n⚠️ AI xato qilishi mumkin: maʼlumotlarni tekshirib chiqing.",
        )
    except GeminiBusy as e:
        print("Gemini band:", e)
        bot.send_message(chat_id, "Gemini limiti tugadi yoki AI band. Birozdan soʻng (yoki ertaga) qayta urinib koʻring, "
                                  "yoki «✍️ Oʻz matnim bilan» usulidan foydalaning."
                                  + (f"\n\nℹ️ {fb_note}" if fb_note else ""))
    except Exception as e:
        print("AI xatosi:", repr(e))
        bot.send_message(chat_id, "Taqdimot tayyorlashda xatolik boʻldi. Mavzuni boshqacha yozib, qayta urinib koʻring."
                                  + (f"\n\nℹ️ {fb_note}" if fb_note else ""))


def start_ai(m, text):
    uid, chat_id = m.from_user.id, m.chat.id
    topic, n = parse_request(text)
    if len(topic) < 3:
        bot.send_message(chat_id, "Mavzuni aniqroq yozing. Masalan: Fermentatsiya omillari, 16 slayd")
        return
    ai_wait.discard(uid)
    style_wait[uid] = {"kind": "ai", "topic": topic, "n": n, "name": m.from_user.first_name}
    ask_style(chat_id)


def launch_ai(chat_id, uid, p, theme):
    bot.send_message(chat_id, f"⏳ «{p['topic']}» mavzusida {p['n']} ta slayd tayyorlanmoqda... (20–60 soniya)")
    threading.Thread(target=run_ai, args=(chat_id, uid, p["topic"], p["n"], p["name"], theme), daemon=True).start()


# ---------- Referat va mustaqil taʼlim (AI -> Word) ----------
UNIVERSITET = os.environ.get("UNIVERSITET", "SAMARQAND DAVLAT VETERINARIYA MEDITSINASI, CHORVACHILIK VA BIOTEXNOLOGIYALAR UNIVERSITETI")
FAKULTET = os.environ.get("FAKULTET", "Biotexnologiya fakulteti")
SHAHAR = os.environ.get("SHAHAR", "Samarqand")
MIN_PAGES, MAX_PAGES, DEF_PAGES = 5, 20, 10
art_wait = {}  # ilmiy maqola holati
doc_wait = {}  # user_id -> {"kind","stage","topic","pages"}


def clear_waits(uid):
    pres_wait.discard(uid)
    ai_wait.discard(uid)
    doc_wait.pop(uid, None)
    art_wait.pop(uid, None)
    style_wait.pop(uid, None)


def parse_doc_request(text):
    """'Fermentatsiya, 12 bet' -> ('Fermentatsiya', 12)"""
    text = " ".join(text.split())
    pages = DEF_PAGES
    m = re.search(r"(\d{1,2})\s*(?:ta\s*)?(?:bet|sahifa|varaq)\w*", text, re.I)
    if m:
        pages = int(m.group(1))
        text = text[:m.start()] + " " + text[m.end():]
    topic = text.strip(" ,.;:-")[:150]
    return topic, max(MIN_PAGES, min(MAX_PAGES, pages))


def _ask(prompt):
    """AI ga soʻrov; daqiqalik limitga tushsa, bir marta kutib qayta urinadi."""
    try:
        return gemini_text(prompt)
    except Exception as e:
        print("AI qayta uriniladi:", repr(e))
        time.sleep(10)
        return gemini_text(prompt)


def parse_plan(raw, k):
    titles = []
    for l in raw.replace("\r", "").split("\n"):
        l = l.replace("**", "").replace("`", "")
        l = re.sub(r"^\s*(?:#+|[-•*–]|\d{1,2}[.)])\s*", "", l).strip(" «»\"'.:;")
        if 3 <= len(l) <= 120 and l.lower() not in ("kirish", "xulosa"):
            titles.append(l)
    if len(titles) < 2:
        raise ValueError("Reja chiqmadi")
    return titles[:k]


STYLE_RULES = (
    "Talablar:\n"
    "- Ilmiy-rasmiy uslub, oʻzbek tili (lotin yozuvi), aniq va ishonchli maʼlumot.\n"
    "- Bilmagan raqam, tadqiqot, muallif yoki yilni oʻylab topma.\n"
    "- Oddiy matn: abzatslar boʻsh qator bilan ajratilsin. Markdown (**, #, jadval) ishlatma.\n"
    "- Boʻlim sarlavhasini qayta yozma, boshqa boʻlimlar mazmunini takrorlama.\n"
)


def section_prompt(kname, topic, fan, titles, role, title, words):
    head = (f'Sen oliy taʼlim talabasi uchun {kname} yozyapsan. Umumiy mavzu: "{topic}".'
            + (f" Fan: {fan}." if fan else "") + "\n"
            "Ish rejasi: Kirish; " + "; ".join(f"{i}) {t}" for i, t in enumerate(titles, 1)) + "; Xulosa.\n")
    if role == "intro":
        task = f"Hozir faqat KIRISH qismini yoz: mavzuning dolzarbligi, ishning maqsadi va vazifalari. Hajmi kamida {words} soʻz."
    elif role == "main":
        task = f"Hozir faqat «{title}» boʻlimini batafsil yoz. Hajmi kamida {words} soʻz."
    elif role == "terms":
        task = ("Hozir faqat TAYANCH TUSHUNCHALAR qismini yoz: 6–10 ta atamani «Atama — qisqa taʼrif» koʻrinishida, "
                "har birini yangi qatordan «- » bilan boshlab.")
    elif role == "concl":
        task = f"Hozir faqat XULOSA qismini yoz: asosiy fikrlarni umumlashtir, yangi maʼlumot qoʻshma. Hajmi kamida {words} soʻz."
    elif role == "questions":
        task = "Hozir faqat NAZORAT SAVOLLARI qismini yoz: mavzu boʻyicha 6–8 ta savol, har biri yangi qatordan «- » bilan."
    else:  # refs
        task = ("Hozir faqat FOYDALANILGAN ADABIYOTLAR roʻyxatini yoz: 5–8 ta, har biri yangi qatordan «- » bilan. "
                "Faqat oʻzing aniq bilgan, haqiqatda mavjud mashhur darslik/qoʻllanmalarni va rasmiy veb-saytlarni "
                "(masalan: lex.uz, ziyonet.uz, pubmed.ncbi.nlm.nih.gov) yoz. Aniq bilmasang muallif, yil yoki "
                "sahifani yozma — oʻylab topma.")
    return head + task + "\n" + STYLE_RULES


def _norm(x):
    return re.sub(r"[\W\d_]+", "", x.lower())


def clean_body(text, title=""):
    """AI matnini ('p', matn) va ('li', matn) boʻlaklariga ajratadi."""
    text = text.replace("**", "").replace("__", "").replace("`", "")
    # "#" bilan boshlangan qatorlar — AI qoʻygan sarlavhalar; oʻzimiz sarlavha qoʻyamiz, shuning uchun tashlab yuboramiz
    lines = ["" if l.lstrip().startswith("#") else l.rstrip() for l in text.replace("\r", "").split("\n")]
    for i, l in enumerate(lines):  # sarlavhani takrorlagan birinchi qatorni olib tashlaymiz
        if l.strip():
            if title and len(l) < 100 and _norm(title) and _norm(title) in _norm(l):
                lines[i] = ""
            break
    out, buf = [], []

    def flush():
        if buf:
            out.append(("p", " ".join(buf)))
            buf.clear()

    for l in lines:
        if not l.strip():
            flush()
            continue
        m = re.match(r"^\s*(?:[-•*–]|\d{1,2}[.)])\s+(.*)", l)
        if m:
            flush()
            out.append(("li", m.group(1).strip()))
        else:
            buf.append(l.strip())
    flush()
    return out


def _dfont(run, size=14, bold=False, italic=False):
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    run.font.size = DPt(size)
    run.bold = bold
    run.italic = italic


def _para(d, text="", size=14, bold=False, align="j", indent=True, after=0, italic=False, left=None, line=1.5):
    p = d.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = {"j": DA.JUSTIFY, "c": DA.CENTER, "l": DA.LEFT, "r": DA.RIGHT}[align]
    pf.line_spacing = line
    pf.space_before = DPt(0)
    pf.space_after = DPt(after)
    if indent:
        pf.first_line_indent = Cm(1.25)
    if left is not None:
        pf.left_indent = Cm(left)
    if text:
        _dfont(p.add_run(text), size, bold, italic)
    return p


def _page_numbers(section):
    section.different_first_page_header_footer = True  # titul sahifada raqam yoʻq
    p = section.footer.paragraphs[0]
    p.alignment = DA.CENTER
    run = p.add_run()
    for kind, val in (("begin", None), ("instr", "PAGE"), ("end", None)):
        if kind == "instr":
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = val
        else:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), kind)
        run._r.append(el)
    _dfont(run, 12)


def build_docx(kind, topic, info, plan, sections):
    """plan: reja qatorlari; sections: [(sarlavha, [('p'|'li', matn), ...]), ...]"""
    d = docx.Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin, sec.right_margin = Cm(3), Cm(1.5)
    sec.top_margin = sec.bottom_margin = Cm(2)
    _page_numbers(sec)
    st = d.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = DPt(14)

    # titul sahifa
    for t, b in (("OʻZBEKISTON RESPUBLIKASI OLIY TAʼLIM, FAN VA INNOVATSIYALAR VAZIRLIGI", True),
                 (UNIVERSITET, True), (FAKULTET, False)):
        if t:
            _para(d, t, 14, b, "c", False, after=6, line=1.15)
    for _ in range(4):
        _para(d, "", indent=False)
    if info.get("fan"):
        _para(d, f"{info['fan']} fanidan", 16, False, "c", False, after=12)
    _para(d, "REFERAT" if kind == "ref" else "MUSTAQIL TAʼLIM ISHI", 24, True, "c", False, after=12)
    _para(d, f"Mavzu: «{topic}»", 16, True, "c", False, after=12, line=1.15)
    for _ in range(3):
        _para(d, "", indent=False)
    for label, key in (("Bajardi", "talaba"), ("Guruh", "guruh"), ("Qabul qildi", "oqituvchi")):
        if info.get(key):
            _para(d, f"{label}: {info[key]}", 14, False, "r", False, after=4, line=1.15)
    for _ in range(3):
        _para(d, "", indent=False)
    _para(d, f"{SHAHAR} – {datetime.date.today().year}".strip(" –"), 14, True, "c", False)
    d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # reja
    _para(d, "REJA", 14, True, "c", False, after=12)
    for line in plan:
        _para(d, line, 14, False, "l", False, left=1.25)
    d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # boʻlimlar
    for title, items in sections:
        _para(d, title, 14, True, "c", False, after=6)
        for kind_, text in items:
            if kind_ == "li":
                _para(d, "– " + text)
            else:
                _para(d, text)
    buf = io.BytesIO()
    d.save(buf)
    buf.seek(0)
    return buf


def run_doc(chat_id, uid, dd):
    kind, topic, pages = dd["kind"], dd["topic"], dd["pages"]
    info = {k: dd.get(k, "") for k in ("fan", "talaba", "guruh", "oqituvchi")}
    kname = "referat" if kind == "ref" else "mustaqil taʼlim ishi"
    msg = bot.send_message(chat_id, "⏳ Reja tuzilmoqda...")

    def progress(t):
        try:
            bot.edit_message_text(t, chat_id, msg.message_id)
        except Exception:
            pass

    try:
        k = 3 if pages <= 8 else 4 if pages <= 12 else 5 if pages <= 16 else 6
        titles = parse_plan(_ask(
            f'"{topic}" mavzusidagi {kname} uchun {k} ta asosiy boʻlim sarlavhasini yoz (Kirish va Xulosa kirmasin). '
            "Har bir sarlavha qisqa (3–9 soʻz), mantiqiy ketma-ketlikda boʻlsin. Oʻzbek tili (lotin). "
            "Faqat sarlavhalar: har qatorda bittadan, izoh va ortiqcha belgilarsiz."), k)

        unit = max(200, min(700, int((pages - 2) * 250 / (len(titles) + 1.1))))
        tasks = [("KIRISH", "intro", int(unit * 0.6))]
        if kind == "must":
            tasks.append(("TAYANCH TUSHUNCHALAR", "terms", 0))
        tasks += [(f"{i}. {t}", "main", unit) for i, t in enumerate(titles, 1)]
        tasks.append(("XULOSA", "concl", int(unit * 0.5)))
        if kind == "must":
            tasks.append(("NAZORAT SAVOLLARI", "questions", 0))
        tasks.append(("FOYDALANILGAN ADABIYOTLAR", "refs", 0))

        plan = []
        for title, role, _ in tasks:
            plan.append(title.capitalize() if title.isupper() else title)
        sections, words = [], 0
        for i, (title, role, w) in enumerate(tasks, 1):
            progress(f"⏳ Yozilmoqda: {i}/{len(tasks)} — {title.capitalize() if title.isupper() else title}")
            bot.send_chat_action(chat_id, "typing")
            raw_title = re.sub(r"^\d+\.\s*", "", title)
            raw = _ask(section_prompt(kname, topic, info["fan"], titles, role, raw_title, w))
            items = clean_body(raw, raw_title)
            if not items:
                raise ValueError("Boʻsh boʻlim")
            words += sum(len(t.split()) for _, t in items)
            sections.append((title, items))

        progress("⏳ Word fayl yigʻilmoqda...")
        bot.send_chat_action(chat_id, "upload_document")
        buf = build_docx(kind, topic, info, plan, sections)
        fname = (re.sub(r"[^\w\-]+", "_", topic).strip("_")[:40] or "ish") + ("_referat" if kind == "ref" else "_mustaqil") + ".docx"
        buf.name = fname
        bot.send_document(
            chat_id, buf, visible_file_name=fname,
            caption=f"✅ {kname.capitalize()} tayyor (~{words} soʻz).\n"
                    "⚠️ AI xato qilishi mumkin: maʼlumotlarni va adabiyotlar roʻyxatini tekshirib, oʻzingiz tahrirlang.",
        )
        try:
            bot.delete_message(chat_id, msg.message_id)
        except Exception:
            pass
    except GeminiBusy as e:
        print("Gemini band:", e)
        progress("Gemini limiti tugadi yoki AI band. Birozdan soʻng (yoki ertaga) qayta urinib koʻring."
                 + (f"\n\nℹ️ {fb_note}" if fb_note else ""))
    except Exception as e:
        print("Hujjat xatosi:", repr(e))
        progress("Yozishda xatolik boʻldi. Mavzuni boshqacha yozib, qayta urinib koʻring."
                 + (f"\n\nℹ️ {fb_note}" if fb_note else ""))


def start_doc(chat_id, uid, kind):
    if not (GEMINI_KEY or FALLBACK_KEY):
        bot.send_message(chat_id, "AI hozircha ulanmagan.")
        return
    clear_waits(uid)
    doc_wait[uid] = {"kind": kind, "stage": "topic"}
    name = "Referat" if kind == "ref" else "Mustaqil taʼlim ishi"
    bot.send_message(
        chat_id,
        f"{'📄' if kind == 'ref' else '📝'} {name}\n\nMavzu va betlar sonini yozing.\n\n"
        f"Masalan:\nFermentatsiya omillari, 12 bet\n\n"
        f"Betlar soni {MIN_PAGES}–{MAX_PAGES} (yozmasangiz, {DEF_PAGES} ta). Bekor qilish: /bekor",
    )


def doc_step(m, text):
    uid, chat_id = m.from_user.id, m.chat.id
    dd = doc_wait[uid]
    if dd["stage"] == "topic":
        topic, pages = parse_doc_request(text)
        if len(topic) < 3:
            bot.send_message(chat_id, "Mavzuni aniqroq yozing. Masalan: Fermentatsiya omillari, 12 bet")
            return
        dd.update(topic=topic, pages=pages, stage="titul")
        bot.send_message(
            chat_id,
            "Titul varaq uchun maʼlumot yozing — har birini yangi qatordan:\n\n"
            "1) Fan nomi\n2) Ism familiyangiz\n3) Guruh\n4) Oʻqituvchi\n\n"
            "Masalan:\nMikrob biotexnologiyasi\nAli Valiyev\n301-guruh\nB. Karimov\n\n"
            "Oʻtkazib yuborish uchun «-» yuboring.",
        )
        return
    # titul maʼlumotlari
    vals = [] if text.strip() == "-" else [l.strip() for l in re.split(r"[\n;]+", text) if l.strip()]
    for key, v in zip(("fan", "talaba", "guruh", "oqituvchi"), vals):
        dd[key] = "" if v == "-" else v
    doc_wait.pop(uid, None)
    bot.send_message(
        chat_id,
        f"⏳ «{dd['topic']}» mavzusida ~{dd['pages']} betlik ish tayyorlanmoqda... (2–5 daqiqa ketishi mumkin)",
    )
    threading.Thread(target=run_doc, args=(chat_id, uid, dd), daemon=True).start()


# ---------- Ilmiy maqola (sharh): manbalar -> AI konspekt -> maqola -> tabiiy uslub ----------
MAX_SRC = 8        # eng koʻpi bilan nechta manba
SRC_CHARS = 22000  # har bir manbadan AI ga beriladigan matn hajmi (belgi)
ART_H = {  # annotatsiya, kalit soʻzlar, boʻlimlar, adabiyotlar
    "uz": ("Annotatsiya", "Kalit soʻzlar", ["Kirish", "Materiallar va usullar", "Adabiyotlar tahlili", "Muhokama", "Xulosa"], "Foydalanilgan adabiyotlar"),
    "en": ("Abstract", "Keywords", ["Introduction", "Materials and methods", "Literature analysis", "Discussion", "Conclusion"], "References"),
    "ru": ("Аннотация", "Ключевые слова", ["Введение", "Материалы и методы", "Анализ литературы", "Обсуждение", "Заключение"], "Список литературы"),
}
LANG_NAME = {"uz": "oʻzbek tili (lotin yozuvi)", "en": "English", "ru": "русский язык"}


def extract_text(name, data):
    ext = name.lower().rsplit(".", 1)[-1] if "." in name else ""
    if ext == "pdf":
        from pypdf import PdfReader
        parts, total = [], 0
        for pg in PdfReader(io.BytesIO(data)).pages[:40]:
            t = pg.extract_text() or ""
            parts.append(t)
            total += len(t)
            if total > SRC_CHARS * 1.3:
                break
        text = "\n".join(parts)
    elif ext == "docx":
        text = "\n".join(p.text for p in docx.Document(io.BytesIO(data)).paragraphs)
    elif ext in ("txt", "md"):
        try:
            text = data.decode("utf-8")
        except UnicodeDecodeError:
            text = data.decode("cp1251", errors="ignore")
    else:
        raise ValueError("Faqat PDF, DOCX yoki TXT fayllar qabul qilinadi.")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text).strip()
    return text[:SRC_CHARS]


def note_prompt(name, text, lang):
    return (
        f"Quyidagi ilmiy manba matnidan qisqa ilmiy konspekt tuz. Til: {LANG_NAME[lang]}. "
        "Matndan koʻchirma olma, oʻz soʻzlaring bilan yoz. Matnda yoʻq narsani oʻylab topma.\n"
        "Format (yorliqlarni aynan shunday yoz):\n"
        "SARLAVHA: manbaning asl sarlavhasi (tarjima qilma; matnda boʻlmasa «aniqlanmadi»)\n"
        "MUALLIFLAR: matnda koʻrsatilgan mualliflar (boʻlmasa «aniqlanmadi»)\n"
        "YIL/JURNAL: nashr yili va jurnal/nashriyot (boʻlmasa «aniqlanmadi»)\n"
        "MAQSAD: 1–2 jumla\n"
        "USUL: 1–2 jumla\n"
        "ASOSIY NATIJALAR: 4–7 ta qisqa punkt (matndagi aniq raqamlar bilan)\n"
        "CHEKLOVLAR VA XULOSA: 1–2 jumla\n"
        "Umumiy hajm 250 soʻzdan oshmasin.\n\n"
        f"Fayl nomi: {name}\nMATN:\n{text}"
    )


def biblio_line(note, fallback):
    def field(key):
        m = re.search(rf"(?im)^\s*{key}\s*:\s*(.+)$", note)
        v = m.group(1).strip(" .") if m else ""
        return "" if re.fullmatch(r"\W*(aniqlanmadi|unknown|n/?a|-)\W*", v, re.I) else v
    title = field("SARLAVHA") or re.sub(r"\.\w{2,4}$", "", fallback)
    parts = [field("MUALLIFLAR"), title, field(r"YIL/JURNAL")]
    return ". ".join(p for p in parts if p) + "."


STYLE_ART = (
    "Qoidalar:\n"
    "- Faqat yuqoridagi konspektlardagi maʼlumotlarga tayan; konspektda yoʻq raqam, tadqiqot yoki faktni oʻylab topma.\n"
    "- Manba fikrini oʻz soʻzlaring bilan bayon qil, jumlalarni koʻchirma. Havola uchun [1], [2] koʻrinishida manba raqamini qoʻy (faqat mavjud raqamlar).\n"
    "- Ilmiy uslub; markdown (**, #) ishlatma; abzatslar boʻsh qator bilan ajratilsin; boʻlim sarlavhasini qayta yozma.\n"
)


def art_prompt(role, topic, lang, notes_text, n, words, heads, how=""):
    ctx = (f'Sen sharh (review) ilmiy maqola yozyapsan. Mavzu: "{topic}". Til: {LANG_NAME[lang]}.\n'
           f"MANBALAR KONSPEKTLARI ({n} ta; raqam — havola belgisi):\n{notes_text}\n\n")
    tasks = {
        "intro": f"Hozir faqat «{heads[0]}» qismini yoz (~{words} soʻz): mavzuning dolzarbligi, muammo va maqolaning maqsadi.",
        "method": (f"Hozir faqat «{heads[1]}» qismini yoz (~{words} soʻz): bu sharh maqola ekanini, {n} ta manba tanlab "
                   "tahlil qilinib, solishtirilganini bayon qil. Oʻzimiz eksperiment oʻtkazdik deb yozma." + how),
        "review": (f"Hozir faqat «{heads[2]}» qismini yoz (~{words} soʻz): manbalardagi asosiy natijalarni mavzular boʻyicha "
                   "guruhlab, har bir fikrga [n] havola bilan tahlil qil; manbalar orasidagi oʻxshashlik va farqlarga eʼtibor ber."),
        "disc": (f"Hozir faqat «{heads[3]}» qismini yoz (~{words} soʻz): manbalar natijalarini taqqosla, kelishmovchiliklar, "
                 "cheklovlar va hali oʻrganilmagan jihatlarni koʻrsat."),
        "concl": f"Hozir faqat «{heads[4]}» qismini yoz (~{words} soʻz): asosiy xulosalar, yangi maʼlumot qoʻshma.",
    }
    return ctx + tasks[role] + "\n" + STYLE_ART


def fix_cites(text, n):
    def rep(m):
        nums = [int(x) for x in re.findall(r"\d+", m.group(0))]
        return m.group(0) if nums and all(1 <= x <= n for x in nums) else ""
    return re.sub(r"\[\d+(?:\s*[,–-]\s*\d+)*\]", rep, text)


def items_to_text(items):
    return "\n\n".join(("- " if k == "li" else "") + t for k, t in items)


def humanize_prompt(text, lang):
    return (
        f"Quyidagi ilmiy matnni tahrir qil, tili oʻzgarmasin ({LANG_NAME[lang]}). Maqsad: matn tabiiy, jonli ilmiy uslubda oʻqilsin.\n"
        "Qoidalar:\n"
        "- Maʼno, faktlar, raqamlar va [n] havolalarini aynan saqla; yangi maʼlumot qoʻshma, hech narsani tushirib qoldirma.\n"
        "- Jumla uzunligi va tuzilishini xilma-xil qil: qisqa va uzun jumlalarni aralashtir.\n"
        "- Shablon, bir xil boshlanadigan iboralarni («shuni taʼkidlash joizki», «bugungi kunda», «xulosa qilib aytganda» kabi) "
        "kamaytir, takror va ortiqcha umumiy gaplarni olib tashla.\n"
        "- Oddiy, aniq soʻzlar ishlat; markdown ishlatma; abzatslar boʻsh qator bilan ajratilsin.\n\n"
        "MATN:\n" + text
    )


def _cite_set(t):
    return set(re.findall(r"\d+", " ".join(re.findall(r"\[[\d,\s–-]+\]", t))))


def parse_abs(raw, a_label, k_label):
    raw = raw.replace("**", "").strip()
    m = re.search(rf"(?is){a_label}\s*:\s*(.*?)\s*{k_label}\s*:\s*(.*)$", raw)
    if m:
        return m.group(1).strip(), m.group(2).strip(" .\n")
    return raw, ""


def _para2(d, parts, size=12, align="j", indent=True, after=0, line=1.5, left=None):
    p = d.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = {"j": DA.JUSTIFY, "c": DA.CENTER, "l": DA.LEFT, "r": DA.RIGHT}[align]
    pf.line_spacing = line
    pf.space_before = DPt(0)
    pf.space_after = DPt(after)
    if indent:
        pf.first_line_indent = Cm(1.25)
    if left is not None:
        pf.left_indent = Cm(left)
    for text, bold, italic in parts:
        _dfont(p.add_run(text), size, bold, italic)
    return p


def build_article_docx(title, author, abstract, kws, abs_en, kws_en, sections, biblio, lang):
    H = ART_H[lang]
    d = docx.Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2)
    _page_numbers(sec)
    sec.different_first_page_header_footer = False
    d.styles["Normal"].font.name = "Times New Roman"
    d.styles["Normal"].font.size = DPt(12)

    _para2(d, [(title.upper(), True, False)], 14, "c", False, after=8, line=1.15)
    for i, l in enumerate([x for x in author.split("\n") if x.strip()]):
        _para2(d, [(l.strip(), i == 0, i > 0)], 12, "c", False, after=2, line=1.15)
    _para2(d, [("", False, False)], 12, "l", False, after=6)
    if abstract:
        _para2(d, [(f"{H[0]}. ", True, False), (abstract, False, True)], 12, "j", True, after=4, line=1.15)
    if kws:
        _para2(d, [(f"{H[1]}: ", True, False), (kws, False, True)], 12, "j", True, after=10, line=1.15)
    if abs_en:
        _para2(d, [("Abstract. ", True, False), (abs_en, False, True)], 12, "j", True, after=4, line=1.15)
    if kws_en:
        _para2(d, [("Keywords: ", True, False), (kws_en, False, True)], 12, "j", True, after=10, line=1.15)
    for head, items in sections:
        _para2(d, [(head, True, False)], 12, "c", False, after=4, line=1.5)
        for k, t in items:
            _para2(d, [(("– " + t) if k == "li" else t, False, False)])
    _para2(d, [(H[3], True, False)], 12, "c", False, after=4)
    for i, b in enumerate(biblio, 1):
        _para2(d, [(f"[{i}] {b}", False, False)], 12, "j", False, after=2, line=1.15, left=0)
    buf = io.BytesIO()
    d.save(buf)
    buf.seek(0)
    return buf


def run_article(chat_id, uid, st):
    topic, lang, srcs, human = st["topic"], st["lang"], st["sources"], st["human"]
    n = len(srcs)
    H = ART_H[lang]
    n_auto = sum(1 for x in srcs if len(x) > 2 and x[2])
    steps = (n - n_auto) + 5 + 1 + (1 if lang != "en" else 0) + (5 if human else 0)
    how = (f" Manbalarning {n_auto} tasi Europe PMC va OpenAlex ilmiy bazalaridan qidirib topilgan va ularning "
           "annotatsiyalari tahlil qilingan; buni ham yoz.") if n_auto else ""
    cnt = [0]
    msg = bot.send_message(chat_id, "⏳ Manbalar tahlil qilinmoqda...")

    def progress(t):
        try:
            bot.edit_message_text(t, chat_id, msg.message_id)
        except Exception:
            pass

    def step(t):
        cnt[0] += 1
        progress(f"⏳ {cnt[0]}/{steps}: {t}")
        bot.send_chat_action(chat_id, "typing")

    try:
        notes, biblio = [], []
        done_ai = 0
        for i, src in enumerate(srcs, 1):
            name, text = src[0], src[1]
            meta = src[2] if len(src) > 2 else None
            if meta:  # internetdan topilgan: maʼlumotlari tayyor, AI konspekt shart emas
                notes.append(f"[{i}]\n{meta_note(meta)}")
                biblio.append(meta_biblio(meta))
                continue
            done_ai += 1
            step(f"manba tahlili ({done_ai}/{n - n_auto})")
            raw = _ask(note_prompt(name, text, lang)).strip()[:3000]
            notes.append(f"[{i}]\n{raw}")
            biblio.append(biblio_line(raw, name))
        notes_text = "\n\n".join(notes)

        plan = [("intro", 300), ("method", 120), ("review", max(450, min(1000, 180 * n))), ("disc", 450), ("concl", 180)]
        sections, words = [], 0
        for idx, (role, w) in enumerate(plan):
            step(f"«{H[2][idx]}» yozilmoqda")
            raw = _ask(art_prompt(role, topic, lang, notes_text, n, w, H[2], how))
            items = clean_body(fix_cites(raw, n), H[2][idx])
            if not items:
                raise ValueError("Boʻsh boʻlim")
            sections.append([f"{idx + 1}. {H[2][idx]}", items])

        step("annotatsiya va kalit soʻzlar")
        body_text = "\n".join(items_to_text(it) for _, it in sections)[:9000]
        raw = _ask(f'Quyidagi maqola matniga asoslanib, "{topic}" mavzusidagi maqola uchun annotatsiya (~120 soʻz) va 5–7 ta kalit soʻz yoz. '
                   f"Til: {LANG_NAME[lang]}. Format:\nANNOTATSIYA: ...\nKALIT SOʻZLAR: soʻz1, soʻz2, ...\n\nMATN:\n{body_text}")
        abstract, kws = parse_abs(raw, "ANNOTATSIYA", r"KALIT\s+SO\S*")
        abs_en = kws_en = ""
        if lang != "en":
            step("inglizcha abstract")
            raw = _ask("Translate the following annotation and keywords into English (academic style). "
                       f"Format:\nABSTRACT: ...\nKEYWORDS: a, b, c\n\nAnnotation: {abstract}\nKeywords: {kws}")
            abs_en, kws_en = parse_abs(raw, "ABSTRACT", "KEYWORDS")

        human_failed = False
        if human:
            for i, (head, items) in enumerate(sections):
                step(f"tabiiy uslub: «{H[2][i]}»")
                orig = items_to_text(items)
                try:
                    new_items = clean_body(fix_cites(_ask(humanize_prompt(orig, lang)), n))
                    new = items_to_text(new_items)
                    # havolalar yoʻqolmagan va matn keskin qisqarmagan boʻlsa qabul qilamiz
                    if new_items and _cite_set(orig) <= _cite_set(new) and len(new) >= 0.6 * len(orig):
                        sections[i][1] = new_items
                    else:
                        human_failed = True
                except Exception as e:
                    print("Tabiiy uslub xatosi:", repr(e))
                    human_failed = True

        words = sum(len(t.split()) for _, it in sections for _, t in it)
        progress("⏳ Word fayl yigʻilmoqda...")
        bot.send_chat_action(chat_id, "upload_document")
        title = topic[:1].upper() + topic[1:]
        buf = build_article_docx(title, st.get("author", ""), abstract, kws, abs_en, kws_en, sections, biblio, lang)
        fname = (re.sub(r"[^\w\-]+", "_", topic).strip("_")[:40].strip("_") or "maqola") + "_maqola.docx"
        buf.name = fname
        cap = f"✅ Ilmiy maqola (sharh) tayyor: ~{words} soʻz, {n} ta manba."
        if human:
            cap += "\n🧑 Tabiiy uslubda qayta ishlandi" + (" (ayrim boʻlimlar asl holida qoldi)." if human_failed else ".")
        cap += ("\n⚠️ Maqola faqat siz yuborgan manbalarga tayanadi, original tajriba maʼlumoti yoʻq. "
                "Matn va havolalarni oʻqib chiqib, oʻzingiz tahrirlang.")
        bot.send_document(chat_id, buf, visible_file_name=fname, caption=cap)
        try:
            bot.delete_message(chat_id, msg.message_id)
        except Exception:
            pass
    except GeminiBusy as e:
        print("Gemini band:", e)
        progress("Gemini limiti tugadi yoki AI band. Birozdan soʻng (yoki ertaga) qayta urinib koʻring."
                 + (f"\n\nℹ️ {fb_note}" if fb_note else ""))
    except Exception as e:
        print("Maqola xatosi:", repr(e))
        progress("Maqola yozishda xatolik boʻldi. Manbalarni kamaytirib yoki mavzuni oʻzgartirib, qayta urinib koʻring."
                 + (f"\n\nℹ️ {fb_note}" if fb_note else ""))


def parse_art_topic(text):
    lang = "uz"
    if re.search(r"ingliz|english", text, re.I):
        lang = "en"
    elif re.search(r"\brus", text, re.I):
        lang = "ru"
    text = re.sub(r"[,;]?\s*(?:ingliz|english|rus)\w*(?:\s+tilida)?", " ", text, flags=re.I)
    return " ".join(text.split()).strip(" ,.;:-")[:200], lang


def start_art(chat_id, uid):
    if not (GEMINI_KEY or FALLBACK_KEY):
        bot.send_message(chat_id, "AI hozircha ulanmagan.")
        return
    clear_waits(uid)
    art_wait[uid] = {"stage": "topic", "sources": []}
    bot.send_message(
        chat_id,
        "🔬 Ilmiy maqola (sharh)\n\nBot siz yuborgan maqolalarni tahlil qilib, ular asosida havolalari bilan yangi maqola yozadi.\n\n"
        "Avval maqola mavzusini yozing.\nMasalan: Fermentatsiya jarayonini optimallashtirish\n\n"
        "Maqola oʻzbekcha chiqadi; boshqa tilda kerak boʻlsa oxiriga «ingliz tilida» yoki «rus tilida» deb yozing. Bekor qilish: /bekor",
    )


def art_step(m, text):
    uid, chat_id = m.from_user.id, m.chat.id
    st = art_wait[uid]
    if st["stage"] == "topic":
        topic, lang = parse_art_topic(text)
        if len(topic) < 5:
            bot.send_message(chat_id, "Mavzuni aniqroq yozing.")
            return
        st.update(topic=topic, lang=lang, stage="choose")
        markup = types.InlineKeyboardMarkup(row_width=1)
        markup.add(
            types.InlineKeyboardButton("🌐 Internetdan avtomatik topilsin", callback_data="as:auto"),
            types.InlineKeyboardButton("📎 Oʻzim fayl yuboraman", callback_data="as:own"),
        )
        bot.send_message(chat_id, "Manbalarni qanday olamiz?", reply_markup=markup)
    elif st["stage"] == "sources":
        if len(text) >= 300 and len(st["sources"]) < MAX_SRC:
            st["sources"].append((f"Matn {len(st['sources']) + 1}", text[:SRC_CHARS]))
            bot.send_message(chat_id, f"✅ {len(st['sources'])}-manba qabul qilindi. Yana yuboring yoki /tayyor.")
        else:
            bot.send_message(chat_id, "Manba maqola faylini (PDF/DOCX/TXT) yuboring, yoki kamida 300 belgili matn tashlang. Tugagach /tayyor.")
    elif st["stage"] == "author":
        st["author"] = "" if text.strip() == "-" else "\n".join(l.strip() for l in text.split("\n") if l.strip())
        st["stage"] = "style"
        markup = types.InlineKeyboardMarkup(row_width=1)
        markup.add(
            types.InlineKeyboardButton("🧑 Ha, tabiiy uslubda qayta ishlansin", callback_data="hm:1"),
            types.InlineKeyboardButton("Yoʻq, shu holicha qolsin", callback_data="hm:0"),
        )
        bot.send_message(
            chat_id,
            "✍️ Matn tabiiy, jonli ilmiy uslubga keltirilsinmi (shablon iboralar kamayadi, jumlalar xilma-xil boʻladi)?\n"
            "Bu qoʻshimcha AI soʻrovlari talab qiladi, shuning uchun biroz koʻproq vaqt ketadi.",
            reply_markup=markup,
        )
    else:
        bot.send_message(chat_id, "Yuqoridagi tugmalardan birini tanlang. Bekor qilish: /bekor")


def launch_art(chat_id, uid, human):
    st = art_wait.pop(uid, None)
    if not st:
        bot.send_message(chat_id, "Bu tanlov eskirgan. «🔬 Ilmiy maqola» ni qaytadan bosing.")
        return
    st["human"] = human
    bot.send_message(
        chat_id,
        f"⏳ {len(st['sources'])} ta manba asosida maqola tayyorlanmoqda... (3–8 daqiqa ketishi mumkin)",
    )
    threading.Thread(target=run_article, args=(chat_id, uid, st), daemon=True).start()


# ---------- Manbalarni internetdan avtomatik topish (Europe PMC + OpenAlex) ----------
AUTO_N = 6  # avtomatik topiladigan manbalar soni
CONTACT = os.environ.get("CONTACT_EMAIL", "")  # ixtiyoriy: OpenAlex uchun elektron pochta
UA = {"User-Agent": "TaqdimotBot/1.0 (Telegram bot; scientific review helper)"}


def _short_authors(names):
    names = [n.strip(" .") for n in names if n and n.strip(" .")]
    return ", ".join(names[:3]) + (" et al." if len(names) > 3 else "")


def search_europepmc(q, n=15):
    r = requests.get(
        "https://www.ebi.ac.uk/europepmc/webservices/rest/search",
        params={"query": f"({q}) AND PUB_YEAR:[2010 TO {datetime.date.today().year}]",
                "format": "json", "resultType": "core", "pageSize": n},
        headers=UA, timeout=25,
    )
    r.raise_for_status()
    out = []
    for it in (r.json().get("resultList") or {}).get("result", []):
        ab = " ".join(re.sub(r"<[^>]+>", " ", it.get("abstractText") or "").split())
        title = (it.get("title") or "").strip(" .")
        if len(ab) < 300 or not title:
            continue
        ji = it.get("journalInfo") or {}
        journal = it.get("journalTitle") or (ji.get("journal") or {}).get("title") or ""
        doi = (it.get("doi") or "").strip()
        url = f"https://doi.org/{doi}" if doi else (f"https://pubmed.ncbi.nlm.nih.gov/{it['pmid']}/" if it.get("pmid") else "")
        out.append(dict(title=title, authors=_short_authors((it.get("authorString") or "").split(", ")),
                        year=str(it.get("pubYear") or ""), journal=journal, doi=doi, url=url, abstract=ab))
    return out


def search_openalex(q, n=15):
    params = {"search": q, "per-page": n,
              "filter": "has_abstract:true,from_publication_date:2010-01-01"}
    if CONTACT:
        params["mailto"] = CONTACT
    r = requests.get("https://api.openalex.org/works", params=params, headers=UA, timeout=25)
    r.raise_for_status()
    out = []
    for it in r.json().get("results", []):
        inv = it.get("abstract_inverted_index") or {}
        ab = " ".join(w for _, w in sorted((p, w) for w, ps in inv.items() for p in ps))
        title = (it.get("title") or it.get("display_name") or "").strip(" .")
        if len(ab) < 300 or not title:
            continue
        names = [(a.get("author") or {}).get("display_name") for a in (it.get("authorships") or [])]
        src = ((it.get("primary_location") or {}).get("source") or {}).get("display_name") or ""
        doi = (it.get("doi") or "").replace("https://doi.org/", "")
        out.append(dict(title=title, authors=_short_authors(names), year=str(it.get("publication_year") or ""),
                        journal=src, doi=doi, url=f"https://doi.org/{doi}" if doi else (it.get("id") or ""), abstract=ab))
    return out


def parse_queries(raw, topic):
    qs = []
    for l in raw.replace("\r", "").split("\n"):
        l = re.sub(r"^\s*(?:[-•*]|\d{1,2}[.)])\s*", "", l.replace("**", "")).strip(" «»\"'.")
        if 3 <= len(l) <= 80:
            qs.append(l)
    if not qs and re.fullmatch(r"[\x00-\x7f]+", topic):
        qs = [topic]
    return qs[:3]


def find_sources(topic, k):
    qs = parse_queries(_ask(
        f'Mavzu: "{topic}". Ilmiy bazalarda (PubMed, OpenAlex) qidirish uchun 3 ta turli inglizcha qidiruv iborasini yoz '
        "(har biri 2–5 ta asosiy ilmiy atama). Har qatorda bittadan, raqamsiz va izohsiz."), topic)
    if not qs:
        return []
    lists = []
    for q in qs:
        for fn in (search_europepmc, search_openalex):
            try:
                lists.append(fn(q))
            except Exception as e:
                print(f"Qidiruv xatosi ({fn.__name__}):", repr(e))
    seen, merged = set(), []
    for i in range(max((len(l) for l in lists), default=0)):
        for lst in lists:
            if i < len(lst):
                c = lst[i]
                keys = {(c["doi"] or "").lower(), _norm(c["title"])} - {""}
                if keys & seen:
                    continue
                seen |= keys
                merged.append(c)
    merged = merged[:24]
    if len(merged) <= k:
        return merged
    try:  # eng mosini AI tanlaydi
        lines = "\n".join(f"{i}. {c['title']} ({c['year']})" for i, c in enumerate(merged, 1))
        raw = _ask(f'Mavzu: "{topic}". Quyidagi maqolalardan mavzuga eng mos {k} tasini tanla. '
                   f"Faqat raqamlarni vergul bilan yoz.\n{lines}")
        idx = []
        for x in re.findall(r"\d+", raw):
            x = int(x) - 1
            if 0 <= x < len(merged) and x not in idx:
                idx.append(x)
        idx += [i for i in range(len(merged)) if i not in idx]
        return [merged[i] for i in idx[:k]]
    except Exception as e:
        print("Tanlashda xato:", repr(e))
        return merged[:k]


def meta_note(f):
    return (f"SARLAVHA: {f['title']}\nMUALLIFLAR: {f['authors'] or 'aniqlanmadi'}\n"
            f"YIL/JURNAL: {', '.join(x for x in (f['year'], f['journal']) if x) or 'aniqlanmadi'}\n"
            f"ANNOTATSIYA (manba): {f['abstract'][:1800]}")


def meta_biblio(f):
    tail = ", ".join(x for x in (f["journal"], f["year"]) if x)
    s = ". ".join(p.strip(" .") for p in (f["authors"], f["title"], tail) if p)
    return s + "." + (f" {f['url']}" if f.get("url") else "")


def run_search(chat_id, uid, st, k):
    try:
        bot.send_message(chat_id, "🔎 Ilmiy bazalardan (Europe PMC, OpenAlex) manbalar qidirilmoqda... (20–60 soniya)")
        found = find_sources(st["topic"], k)
        if art_wait.get(uid) is not st:  # foydalanuvchi bekor qilgan
            return
        if not found:
            bot.send_message(chat_id, "Manba topilmadi. Mavzuni aniqroq yozib qayta urinib koʻring yoki oʻzingiz fayl yuboring.")
            return
        for f in found:
            st["sources"].append((f["title"], f["abstract"], f))
        lines = []
        for i, x in enumerate(st["sources"], 1):
            f = x[2] if len(x) > 2 and x[2] else None
            lines.append(f"{i}. {f['title'][:110]} — {f['authors'] or 'muallif noaniq'} ({f['year']})" if f else f"{i}. {x[0][:110]}")
        lst = "\n".join(lines)
        bot.send_message(
            chat_id,
            f"✅ Manbalar ({len(st['sources'])} ta):\n\n{lst}\n\n"
            "ℹ️ Bot bu maqolalarning toʻliq matnini emas, annotatsiyalarini oʻqiydi. Chuqurroq tahlil uchun toʻliq PDF "
            "fayllarni ham yuborishingiz mumkin.\n\nDavom etish uchun /tayyor ni bosing.",
        )
    except GeminiBusy as e:
        print("Gemini band:", e)
        bot.send_message(chat_id, "Gemini limiti tugadi yoki AI band. Birozdan soʻng qayta urinib koʻring.")
    except Exception as e:
        print("Manba qidirish xatosi:", repr(e))
        bot.send_message(chat_id, "Manba qidirishda xatolik boʻldi. Qayta urinib koʻring yoki oʻzingiz fayl yuboring.")
    finally:
        st["busy"] = False


def do_auto(chat_id, uid):
    st = art_wait.get(uid)
    if not st or st["stage"] not in ("choose", "sources"):
        bot.send_message(chat_id, "Avval «🔬 Ilmiy maqola» tugmasini bosib, mavzuni yozing.", reply_markup=main_keyboard())
        return
    if st.get("busy"):
        bot.send_message(chat_id, "Qidiruv davom etmoqda, biroz kuting.")
        return
    room = MAX_SRC - len(st["sources"])
    if room <= 0:
        bot.send_message(chat_id, f"Manbalar soni {MAX_SRC} taga yetdi. /tayyor ni bosing.")
        return
    st["stage"] = "sources"
    st["busy"] = True
    threading.Thread(target=run_search, args=(chat_id, uid, st, min(AUTO_N, room)), daemon=True).start()


def own_sources_help(chat_id):
    bot.send_message(
        chat_id,
        f"📎 Manba maqolalarni yuboring: PDF, Word (.docx) yoki .txt fayl (eng koʻpi {MAX_SRC} ta, 3–6 ta yaxshi). "
        "Matnni xabar qilib yuborsangiz ham boʻladi.\n\n"
        "Bot internetdan ham topishi mumkin: /avto\n"
        "Hammasi tayyor boʻlgach /tayyor ni bosing.",
    )


@bot.message_handler(commands=["avto"])
def cmd_auto(m):
    do_auto(m.chat.id, m.from_user.id)


@bot.message_handler(commands=["maqola"])
def cmd_art(m):
    start_art(m.chat.id, m.from_user.id)


@bot.message_handler(commands=["tayyor"])
def cmd_ready(m):
    uid, chat_id = m.from_user.id, m.chat.id
    st = art_wait.get(uid)
    if not st or st["stage"] != "sources":
        bot.send_message(chat_id, "Hozir manba kutilmayapti. «🔬 Ilmiy maqola» tugmasini bosing.", reply_markup=main_keyboard())
        return
    if st.get("busy"):
        bot.send_message(chat_id, "Manba qidirilmoqda, tugashini kuting.")
        return
    if not st["sources"]:
        bot.send_message(chat_id, "Avval kamida 1 ta manba (fayl yoki matn) yuboring yoki /avto ni bosing.")
        return
    st["stage"] = "author"
    bot.send_message(
        chat_id,
        "Maqola sarlavhasi ostida koʻrinadigan muallif maʼlumotini yozing:\n"
        "1-qator: ism familiya\n2-qator: ish yoki oʻqish joyi\n\n"
        "Masalan:\nAli Valiyev\nSamDVMCHBU, Biotexnologiya fakulteti, 3-kurs talabasi\n\nOʻtkazib yuborish uchun «-» yuboring.",
    )


@bot.message_handler(content_types=["document"])
def on_document(m):
    uid, chat_id = m.from_user.id, m.chat.id
    st = art_wait.get(uid)
    if not st or st["stage"] != "sources":
        bot.send_message(chat_id, "Fayl qabul qilish uchun avval «🔬 Ilmiy maqola» tugmasini bosing.", reply_markup=main_keyboard())
        return
    if len(st["sources"]) >= MAX_SRC:
        bot.send_message(chat_id, f"Eng koʻpi bilan {MAX_SRC} ta manba. Davom etish uchun /tayyor ni bosing.")
        return
    if st.get("busy"):
        bot.send_message(chat_id, "Manba qidirilmoqda, tugashini kuting.")
        return
    d = m.document
    name = d.file_name or "manba"
    if (d.file_size or 0) > 20 * 1024 * 1024:
        bot.send_message(chat_id, "Fayl 20 MB dan katta — Telegram bot bunday faylni yuklab ola olmaydi.")
        return
    try:
        info = bot.get_file(d.file_id)
        text = extract_text(name, bot.download_file(info.file_path))
    except ValueError as e:
        bot.send_message(chat_id, str(e))
        return
    except Exception as e:
        print("Faylni oʻqish xatosi:", repr(e))
        bot.send_message(chat_id, "Faylni oʻqib boʻlmadi. Boshqa fayl yuboring yoki matnni nusxalab tashlang.")
        return
    if len(text) < 300:
        bot.send_message(chat_id, "Fayldan yetarli matn topilmadi (skanerlangan PDF boʻlishi mumkin). Matni nusxalanadigan fayl yuboring.")
        return
    st["sources"].append((name, text))
    bot.send_message(chat_id, f"✅ {len(st['sources'])}-manba qabul qilindi: {name} (~{len(text) // 1000} ming belgi). Yana yuboring yoki /tayyor.")


# ---------- Video yuklash (YouTube / Instagram havolasidan) ----------
DL_MAX_BYTES = 49 * 1024 * 1024  # Telegram botlar 50 MB gacha fayl yubora oladi
DL_MAX_SEC = 20 * 60             # eng uzun video — 20 daqiqa
DL_FORMATS = [                   # ffmpeg talab qilmaydigan (bitta faylli) formatlar, sifatdan pastga qarab
    "best[height<=720][ext=mp4]/best[ext=mp4]/best",
    "best[height<=480]/best[height<=480][ext=mp4]",
    "best[height<=360]/worst",
]
DL_HOSTS = ("youtube.com", "youtu.be", "instagram.com", "instagr.am")
YT_COOKIES = os.environ.get("YT_COOKIES", "")  # ixtiyoriy: Netscape cookies.txt mazmuni
dl_slots = threading.BoundedSemaphore(2)      # bir vaqtda 2 tadan ortiq yuklash yoʻq (xotirani asraymiz)
LINK_RE = re.compile(r"https?://[^\s<>\"']+", re.I)


def find_video_link(text):
    for u in LINK_RE.findall(text or ""):
        u = u.rstrip(".,;:!?)»")
        host = (urlparse(u).hostname or "").lower()
        if any(host == d or host.endswith("." + d) for d in DL_HOSTS):
            return u
    return None


def dl_error_text(e):
    t = str(e).lower()
    if "confirm you" in t or ("sign in" in t and "bot" in t):
        return ("YouTube bu serverdan kelgan soʻrovni bloklayapti (bot deb hisoblayapti). "
                "Birozdan soʻng qayta urinib koʻring yoki boshqa havola yuboring.")
    if "login" in t or "log in" in t or "empty media" in t or "rate-limit" in t or "cookies" in t:
        return ("Bu video koʻrish uchun tizimga kirishni talab qilyapti (Instagram koʻpincha shunday). "
                "Ochiq (public) videoning havolasini yuboring.")
    if "private" in t:
        return "Bu video yopiq (private), yuklab boʻlmaydi."
    if "no video formats" in t or "there is no video" in t or "no video could be found" in t:
        return "Bu havolada video topilmadi (rasm yoki matnli post boʻlishi mumkin)."
    if "unavailable" in t or "not available" in t or "removed" in t:
        return "Video mavjud emas, oʻchirilgan yoki hududingizda cheklangan."
    return "Videoni yuklab boʻlmadi. Havolani tekshirib, birozdan soʻng qayta urinib koʻring."


def run_download(chat_id, url):
    if not dl_slots.acquire(blocking=False):
        bot.send_message(chat_id, "Hozir bir nechta video yuklanmoqda. Bir daqiqadan soʻng havolani qayta yuboring.")
        return
    tmp = tempfile.mkdtemp(prefix="dl_")
    msg = None
    try:
        msg = bot.send_message(chat_id, "⏳ Video yuklanmoqda...")
        import yt_dlp
        base = {"quiet": True, "no_warnings": True, "noplaylist": True, "noprogress": True,
                "socket_timeout": 30, "retries": 2, "outtmpl": os.path.join(tmp, "%(id)s.%(ext)s")}
        if YT_COOKIES:
            cpath = os.path.join(tmp, "cookies.txt")
            with open(cpath, "w", encoding="utf-8") as fh:
                fh.write(YT_COOKIES)
            base["cookiefile"] = cpath
        with yt_dlp.YoutubeDL(dict(base, skip_download=True)) as ydl:
            info = ydl.extract_info(url, download=False) or {}
        if info.get("is_live"):
            raise ValueError("Jonli efirni yuklab boʻlmaydi.")
        dur = info.get("duration") or 0
        if dur and dur > DL_MAX_SEC:
            raise ValueError(f"Video juda uzun ({dur // 60} daqiqa). {DL_MAX_SEC // 60} daqiqagacha videolar yuklanadi.")
        files = []
        for fmt in DL_FORMATS:
            for f in os.listdir(tmp):
                if f != "cookies.txt":
                    os.remove(os.path.join(tmp, f))
            with yt_dlp.YoutubeDL(dict(base, format=fmt, max_filesize=DL_MAX_BYTES)) as ydl:
                ydl.download([url])
            files = [os.path.join(tmp, f) for f in sorted(os.listdir(tmp))
                     if f != "cookies.txt" and not f.endswith((".part", ".ytdl"))]
            files = [f for f in files if os.path.getsize(f) <= DL_MAX_BYTES]
            if files:
                break
        if not files:
            raise ValueError("Video juda katta: Telegram bot 50 MB gacha fayl yubora oladi. Qisqaroq video yuboring.")
        bot.send_chat_action(chat_id, "upload_video")
        cap = "🎬 " + (info.get("title") or "Video")[:180]
        for i, f in enumerate(files[:5]):
            with open(f, "rb") as fh:
                try:
                    bot.send_video(chat_id, fh, caption=cap if i == 0 else None, supports_streaming=True, timeout=180)
                except Exception as e:
                    print("send_video xatosi, hujjat sifatida yuboriladi:", repr(e))
                    fh.seek(0)
                    bot.send_document(chat_id, fh, caption=cap if i == 0 else None, timeout=180)
        try:
            bot.delete_message(chat_id, msg.message_id)
        except Exception:
            pass
    except ValueError as e:
        bot.send_message(chat_id, str(e))
    except Exception as e:
        print("Video yuklash xatosi:", repr(e)[:500])
        bot.send_message(chat_id, dl_error_text(e))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
        dl_slots.release()


def start_download(chat_id, url):
    threading.Thread(target=run_download, args=(chat_id, url), daemon=True).start()


@bot.message_handler(commands=["start", "menu"])
def cmd_start(m):
    clear_waits(m.from_user.id)
    bot.send_message(
        m.chat.id,
        "Assalomu alaykum! 👋\n\nPastdagi tugmalardan foydalaning:\n"
        "🎞 Taqdimot — mavzudan yoki matndan .pptx fayl\n"
        "📄 Referat — mavzudan AI yozgan Word fayl\n"
        "📝 Mustaqil taʼlim — mavzudan AI yozgan Word fayl\n"
        "🔬 Ilmiy maqola — manbalar (internetdan yoki sizdan) asosida sharh maqola\n"
        "📥 Video yuklash — YouTube/Instagram havolasini yuboring\n"
        "♟ Shaxmat — bot bilan shaxmat oʻynash\n"
        "⚪ Shashka — bot bilan shashka oʻynash",
        reply_markup=main_keyboard(),
    )


def open_game(chat_id, path, label, text):
    base = os.environ.get("RENDER_EXTERNAL_URL") or os.environ.get("WEBHOOK_URL")
    if not base:
        bot.send_message(chat_id, "Oʻyin uchun WEBHOOK_URL sozlanmagan.")
        return
    markup = types.InlineKeyboardMarkup()
    markup.add(types.InlineKeyboardButton(label, web_app=types.WebAppInfo(url=base.rstrip("/") + path)))
    bot.send_message(chat_id, text, reply_markup=markup)


def open_chess(chat_id):
    open_game(chat_id, "/chess", "♟ Shaxmat oʻynash", "♟ Bot bilan shaxmat oʻynash uchun tugmani bosing:")


def open_checkers(chat_id):
    open_game(chat_id, "/shashka", "⚪ Shashka oʻynash", "⚪ Bot bilan shashka oʻynash uchun tugmani bosing:")


@bot.message_handler(commands=["shaxmat"])
def cmd_chess(m):
    clear_waits(m.from_user.id)
    open_chess(m.chat.id)


@bot.message_handler(commands=["shashka"])
def cmd_checkers(m):
    clear_waits(m.from_user.id)
    open_checkers(m.chat.id)


@bot.message_handler(commands=["referat"])
def cmd_ref(m):
    start_doc(m.chat.id, m.from_user.id, "ref")


@bot.message_handler(commands=["mustaqil"])
def cmd_must(m):
    start_doc(m.chat.id, m.from_user.id, "must")


@bot.callback_query_handler(func=lambda c: True)
def on_button(c):
    uid = c.from_user.id
    chat_id = c.message.chat.id

    if c.data in ("as:auto", "as:own"):
        bot.answer_callback_query(c.id)
        st = art_wait.get(uid)
        if not st or st["stage"] not in ("choose", "sources"):
            bot.send_message(chat_id, "Bu tanlov eskirgan. «🔬 Ilmiy maqola» ni qaytadan bosing.")
            return
        try:
            bot.edit_message_text("Manbalar: " + ("internetdan avtomatik" if c.data == "as:auto" else "oʻzim yuboraman"),
                                  chat_id, c.message.message_id)
        except Exception:
            pass
        if c.data == "as:auto":
            do_auto(chat_id, uid)
        else:
            st["stage"] = "sources"
            own_sources_help(chat_id)
        return

    if c.data in ("hm:0", "hm:1"):
        bot.answer_callback_query(c.id)
        try:
            bot.edit_message_text("🧑 Tabiiy uslub: " + ("ha" if c.data == "hm:1" else "yoʻq"), chat_id, c.message.message_id)
        except Exception:
            pass
        launch_art(chat_id, uid, c.data == "hm:1")
        return

    if c.data == "pres:text":
        bot.answer_callback_query(c.id)
        show_manual_help(chat_id, uid)
        return

    if c.data == "pres:ai":
        bot.answer_callback_query(c.id)
        ai_wait.add(uid)
        bot.send_message(
            chat_id,
            "🤖 Mavzu va slaydlar sonini yozing.\n\nMasalan:\nFermentatsiya omillari, 16 slayd\n\n"
            f"Slaydlar soni 15–20 (yozmasangiz, 15 ta). Bekor qilish: /bekor",
        )
        return

    if c.data.startswith("st:"):
        key = c.data.split(":")[1]
        p = style_wait.pop(uid, None)
        if not p:
            bot.answer_callback_query(c.id, "Bu tanlov eskirgan. Mavzu yoki matnni qayta yuboring.", show_alert=True)
            return
        if key not in THEMES:
            key = random.choice(list(THEMES))
        bot.answer_callback_query(c.id)
        try:
            bot.edit_message_text(f"🎨 Uslub: {THEMES[key]['title']}", chat_id, c.message.message_id)
        except Exception:
            pass
        if p["kind"] == "ai":
            launch_ai(chat_id, uid, p, key)
        else:
            build_text_presentation(chat_id, uid, p["text"], key)
        return

    bot.answer_callback_query(c.id)


def show_manual_help(chat_id, uid):
    pres_wait.add(uid)
    bot.send_message(chat_id, PRES_HELP)
    bot.send_message(chat_id, PRES_EXAMPLE)


@bot.message_handler(commands=["taqdimot"])
def cmd_pres(m):
    if not (GEMINI_KEY or FALLBACK_KEY):
        show_manual_help(m.chat.id, m.from_user.id)
        return
    markup = types.InlineKeyboardMarkup(row_width=1)
    markup.add(
        types.InlineKeyboardButton("🤖 Mavzudan avtomatik (AI)", callback_data="pres:ai"),
        types.InlineKeyboardButton("✍️ Oʻz matnim bilan", callback_data="pres:text"),
    )
    bot.send_message(m.chat.id, "Taqdimotni qanday tayyorlaymiz?", reply_markup=markup)


@bot.message_handler(commands=["bekor"])
def cmd_cancel(m):
    clear_waits(m.from_user.id)
    bot.send_message(m.chat.id, "Bekor qilindi.", reply_markup=main_keyboard())


@bot.message_handler(content_types=["text"])
def on_text(m):  # eng oxirida roʻyxatdan oʻtadi: buyruqlar yuqorida ishlaydi
    text = (m.text or "").strip()
    uid, chat_id = m.from_user.id, m.chat.id
    if text == BTN_PRES:
        clear_waits(uid)
        cmd_pres(m)
    elif text == BTN_REF:
        start_doc(chat_id, uid, "ref")
    elif text == BTN_MUST:
        start_doc(chat_id, uid, "must")
    elif text == BTN_ART:
        start_art(chat_id, uid)
    elif text == BTN_DL:
        clear_waits(uid)
        bot.send_message(chat_id, "📥 YouTube yoki Instagram videosining havolasini yuboring — bot videoni yuklab beradi.\n\n"
                                  "Eʼtibor: video 20 daqiqagacha va 50 MB dan oshmasligi kerak, Instagramda faqat ochiq (public) videolar.")
    elif text == BTN_CHESS:
        clear_waits(uid)
        open_chess(chat_id)
    elif text == BTN_CHECK:
        clear_waits(uid)
        open_checkers(chat_id)
    elif text == BTN_HELP:
        clear_waits(uid)
        bot.send_message(
            chat_id,
            "ℹ️ Yordam\n\n🎞 Taqdimot — mavzudan (AI) yoki oʻz matningizdan .pptx fayl.\n"
            "📄 Referat — mavzu va betlar sonini yozasiz, bot Word (.docx) fayl yuboradi.\n"
            "📝 Mustaqil taʼlim — xuddi shunday, qoʻshimcha tayanch tushunchalar va nazorat savollari bilan.\n"
            "🔬 Ilmiy maqola — bot manbalarni internetdan oʻzi topadi (yoki PDF/DOCX/TXT yuborasiz) va havolali sharh maqola yozadi.\n\n"
            "♟ Shaxmat va ⚪ Shashka — bot bilan oʻynash (donani bosib, keyin katakni bosasiz).\n\n"
            "/start — bosh menyu, /bekor — bekor qilish",
        )
    elif uid in art_wait:
        art_step(m, text)
    elif uid in doc_wait:
        doc_step(m, text)
    elif uid in ai_wait:
        start_ai(m, text)
    elif uid in pres_wait or re.search(SEP, text):
        make_presentation(chat_id, uid, text)
    elif find_video_link(text):
        start_download(chat_id, find_video_link(text))
    else:
        bot.send_message(chat_id, "Pastdagi tugmalardan birini tanlang yoki /start ni bosing.",
                         reply_markup=main_keyboard())


# ---------- Webhook (Render) ----------
@app.route("/")
def home():
    return "Bot ishlayapti", 200


@app.route("/chess")
def chess_page():
    return send_file(os.path.join(os.path.dirname(os.path.abspath(__file__)), "chess.html"), mimetype="text/html")


@app.route("/shashka")
def checkers_page():
    return send_file(os.path.join(os.path.dirname(os.path.abspath(__file__)), "shashka.html"), mimetype="text/html")


@app.route("/games")
def games_page():
    return send_file(os.path.join(os.path.dirname(os.path.abspath(__file__)), "games.html"), mimetype="text/html")


@app.route("/webhook", methods=["POST"])
def webhook():
    if request.headers.get("X-Telegram-Bot-Api-Secret-Token") != SECRET:
        abort(403)
    try:
        update = telebot.types.Update.de_json(request.get_data().decode("utf-8"))
        bot.process_new_updates([update])
    except Exception as e:  # xato boʻlsa ham 200 qaytaramiz, Telegram takror yubormasin
        print("Xato:", e)
    return "", 200


BASE_URL = os.environ.get("RENDER_EXTERNAL_URL") or os.environ.get("WEBHOOK_URL")
if BASE_URL:
    bot.remove_webhook()
    bot.set_webhook(url=BASE_URL.rstrip("/") + "/webhook", secret_token=SECRET)
    print("Webhook oʻrnatildi:", BASE_URL)
    # chap pastdagi menyu tugmasi — oʻyinlar sahifasini ochadi (kerak boʻlmasa, quyidagi 5 qatorni oʻchiring)
    try:
        bot.set_chat_menu_button(menu_button=types.MenuButtonWebApp(
            text="🎮 Oʻyinlar", web_app=types.WebAppInfo(url=BASE_URL.rstrip("/") + "/games")))
    except Exception as e:
        print("Menu button xatosi:", e)
