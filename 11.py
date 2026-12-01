import os
import re
import time
import asyncio
import threading
import logging
from http.server import BaseHTTPRequestHandler, HTTPServer

from google import genai
from pptx import Presentation
from pptx.util import Pt
from telegram import Update
from telegram.ext import Application, CommandHandler, MessageHandler, filters, ContextTypes

BOT_TOKEN = os.environ["BOT_TOKEN"]
GEMINI_API_KEY = os.environ["GEMINI_API_KEY"]
MODEL = "gemini-2.5-flash"
CHUNK = 6  # bir so'rovda nechta slayd mazmuni olinadi

logging.basicConfig(level=logging.INFO)
client = genai.Client(api_key=GEMINI_API_KEY)


# ---------- Gemini ----------
def ask(prompt: str) -> str:
    last = None
    for i in range(3):
        try:
            r = client.models.generate_content(model=MODEL, contents=prompt)
            text = (r.text or "").replace("```markdown", "").replace("```", "").strip()
            if text:
                return text
        except Exception as e:
            last = e
            logging.warning("Gemini xato: %s", e)
        time.sleep(5 * (i + 1))
    raise RuntimeError(f"Gemini javob bermadi: {last}")


def parse_titles(text: str):
    titles = []
    for line in text.splitlines():
        line = re.sub(r"^\s*(\d+[\.\)\-]|[#\-\*])\s*", "", line.strip()).strip()
        if line:
            titles.append(line)
    return titles


def make_plan(topic: str, n: int):
    text = ask(
        f"Mavzu: {topic}\n"
        f"Shu mavzuda {n} ta slaydli taqdimot uchun slayd sarlavhalarini yoz.\n"
        f"Mavzu qaysi tilda yozilgan bo'lsa, shu tilda yoz.\n"
        f"Har qatorda bitta sarlavha bo'lsin. Boshqa hech narsa yozma."
    )
    return parse_titles(text)[:n]


def make_content(topic: str, titles):
    lst = "\n".join(f"{i+1}. {t}" for i, t in enumerate(titles))
    return ask(
        f"Taqdimot mavzusi: {topic}\n"
        f"Quyidagi slaydlar uchun mazmun yoz. Mavzu tilida yoz.\n"
        f"Format qat'iy: har slayd '# Sarlavha' bilan boshlansin, keyin 3-5 ta "
        f"'- punkt' qatori. Har punkt bitta qisqa jumla bo'lsin. "
        f"Boshqa hech narsa yozma.\n\nSlaydlar:\n{lst}"
    )


# ---------- PPTX ----------
def build_pptx(topic: str, text: str, path: str):
    prs = Presentation()

    # titul slayd
    s = prs.slides.add_slide(prs.slide_layouts[0])
    s.shapes.title.text = topic
    if len(s.placeholders) > 1:
        s.placeholders[1].text = "Taqdimot"

    slide, tf, first = None, None, True
    for line in text.splitlines():
        line = line.strip()
        if line.startswith("#"):
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            slide.shapes.title.text = line.lstrip("# ").strip()
            tf = slide.placeholders[1].text_frame
            tf.word_wrap = True
            first = True
        elif line[:1] in ("-", "*", "•") and slide is not None:
            t = line[1:].strip()
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.text = t
            for r in p.runs:
                r.font.size = Pt(22)
    prs.save(path)


# ---------- Telegram ----------
def parse_request(text: str):
    nums = re.findall(r"\d+", text)
    n = int(nums[-1]) if nums else 10
    n = max(3, min(n, 30))
    topic = re.sub(r"\d+", "", text).strip(" ,.-:") or "Taqdimot"
    return topic, n


async def start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Salom! Mavzu va slaydlar sonini yozing.\n"
        "Masalan: Quyosh tizimi 20\n(3 dan 30 gacha)"
    )


async def handle(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    topic, n = parse_request(update.message.text)
    msg = await update.message.reply_text(f"Reja tuzilmoqda: {topic} ({n} slayd)...")
    try:
        titles = await asyncio.to_thread(make_plan, topic, n)
        if not titles:
            raise RuntimeError("Reja bo'sh chiqdi")

        parts = []
        for i in range(0, len(titles), CHUNK):
            chunk = titles[i:i + CHUNK]
            await msg.edit_text(f"Yozilmoqda: {min(i + CHUNK, len(titles))}/{len(titles)} slayd...")
            parts.append(await asyncio.to_thread(make_content, topic, chunk))
            await asyncio.sleep(3)

        path = f"/tmp/taqdimot_{update.effective_user.id}_{int(time.time())}.pptx"
        await asyncio.to_thread(build_pptx, topic, "\n".join(parts), path)

        await msg.edit_text("Tayyor! Fayl yuborilmoqda...")
        with open(path, "rb") as f:
            await update.message.reply_document(f, filename=f"{topic[:40]}.pptx")
        os.remove(path)
    except Exception as e:
        logging.exception("Xato")
        await msg.edit_text(f"Xato bo'ldi: {e}\nBiroz kutib, qayta urinib ko'ring.")


# ---------- Render uchun oddiy server ----------
class Ping(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.end_headers()
        self.wfile.write(b"ok")

    def log_message(self, *a):
        pass


def run_server():
    port = int(os.environ.get("PORT", 10000))
    HTTPServer(("0.0.0.0", port), Ping).serve_forever()


if __name__ == "__main__":
    threading.Thread(target=run_server, daemon=True).start()
    app = Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle))
    app.run_polling()
