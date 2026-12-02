import os
import io
import re
import json
import datetime
import threading
import hashlib
import random
import requests
import telebot
from telebot import types
from flask import Flask, request, abort
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

TOKEN = os.environ["BOT_TOKEN"]  # Render'da Environment Variables ichiga qoʻyiladi
SECRET = hashlib.sha256(TOKEN.encode()).hexdigest()[:32]  # webhook himoyasi

bot = telebot.TeleBot(TOKEN, threaded=False)
app = Flask(__name__)
L = "ABCD"

Q_OZIQA = [
["Oziqa muhitlari tarkibiga koʻra qanday guruhlarga boʻlinadi?",
 ["Suyuq, yarim suyuq va zich", "Tabiiy, sintetik va yarim sintetik", "Selektiv, differensial va elektiv", "Aerob, anaerob va fakultativ"]],
["Kimyoviy tarkibi aniq maʼlum boʻlgan sof birikmalardan tayyorlangan muhit qanday ataladi?",
 ["Tabiiy", "Murakkab", "Sintetik", "Boyituvchi"]],
["Goʻsht ekstrakti, pepton, sut, kartoshka kabi tabiiy mahsulotlardan tayyorlanadigan, aniq kimyoviy tarkibi nomaʼlum muhit qanday ataladi?",
 ["Tabiiy (murakkab)", "Sintetik", "Minimal", "Selektiv"]],
["Yarim sintetik muhit bu:",
 ["Faqat tabiiy mahsulotlardan iborat muhit", "Faqat mineral tuzlardan iborat muhit", "Agar qoʻshilmagan suyuq muhit", "Tarkibi maʼlum tuzlar va uglerod manbaiga tabiiy komponent (pepton, xamirturush ekstrakti) qoʻshilgan muhit"]],
["Goʻsht-peptonli bulyon (GPB) tarkibiga quyidagilardan qaysilar kiradi?",
 ["Goʻsht ekstrakti, pepton, NaCl va suv", "Saxaroza, NaNO₃, K₂HPO₄ va MgSO₄", "Solod ekstrakti va agar", "Kraxmal va (NH₄)₂SO₄"]],
["Goʻsht-peptonli agar (GPA) tayyorlashda GPB ga odatda qancha agar-agar qoʻshiladi?",
 ["0,1–0,3 %", "0,5–0,7 %", "1,5–2 %", "10–15 %"]],
["Agar-agar qaysi manbadan olinadi?",
 ["Dengiz qizil suv oʻtlaridan", "Hayvon suyagi va terisidan", "Bugʻdoy donidan", "Sut zardobidan"]],
["Agar-agarning oziqa muhitidagi asosiy vazifasi qanday?",
 ["Uglerod manbai boʻlish", "Muhitni quyuqlashtirish (zichlash)", "Azot manbai boʻlish", "Vitamin manbai boʻlish"]],
["Agar taxminan qanday haroratlarda eriydi va qotadi?",
 ["40 °C da eriydi, 20 °C da qotadi", "60 °C da eriydi va 60 °C da qotadi", "100 °C ga yaqin haroratda eriydi, 40–45 °C da qotadi", "121 °C da eriydi, 100 °C da qotadi"]],
["Konsistensiyasiga (zichligiga) koʻra oziqa muhitlari qanday turlarga boʻlinadi?",
 ["Tabiiy va sintetik", "Selektiv va elektiv", "Minimal va toʻliq", "Suyuq, yarim suyuq va zich (qattiq)"]],
["Yarim suyuq oziqa muhiti tayyorlash uchun agarning miqdori qancha boʻladi?",
 ["0,05 %", "0,5–0,7 %", "1,5–2 %", "5 %"]],
["Suyuq oziqa muhitlari asosan nima uchun ishlatiladi?",
 ["Biomassa toʻplash, mikroorganizmlarni boyitish va biokimyoviy xossalarini oʻrganish uchun", "Alohida koloniyalar olish uchun", "Mikroorganizmlarni quritib saqlash uchun", "Faqat sterillikni tekshirish uchun"]],
["Zich (agarli) oziqa muhitlari asosan nima uchun ishlatiladi?",
 ["Hujayralarni suyuq holda markazdan qochirish uchun", "Hujayralarni faqat suyuq muhitda koʻpaytirish uchun", "Muhit pH ini oʻlchash uchun", "Alohida koloniyalar olish, sof kultura ajratish va mikroorganizmlarni sanash uchun"]],
["Foydalanish maqsadiga koʻra oziqa muhitlari qanday turlarga boʻlinadi?",
 ["Tabiiy, sintetik, yarim sintetik", "Suyuq va zich", "Universal, selektiv (elektiv), differensial-diagnostik, boyituvchi", "Aerob va anaerob"]],
["Selektiv muhit qanday muhit?",
 ["Barcha mikroorganizmlar bir xil oʻsadigan muhit", "Ingibitor yoki maxsus substrat hisobiga maʼlum guruh oʻsishini taʼminlab, boshqalarini toʻxtatadigan muhit", "Faqat tabiiy komponentlardan iborat muhit", "Faqat suyuq holatdagi muhit"]],
["Differensial-diagnostik muhitlarning vazifasi nima?",
 ["Mikroorganizmlarni fermentativ xossalariga (indikator rangi, koloniya koʻrinishi) koʻra farqlash", "Barcha mikroorganizmlarni oʻldirish", "Muhitni sterillash", "Mikroorganizmlarni uzoq saqlash"]],
["Endo muhitida laktozani parchalovchi E. coli koloniyalari qanday koʻrinishda boʻladi?",
 ["Rangsiz, tiniq", "Koʻk", "Toʻq qizil, metall yaltiroq", "Sariq"]],
["Zamburugʻlar va xamirturushlarni oʻstirish uchun kislotali (pH ≈ 5,6) muhitlardan qaysi biri qoʻllanadi?",
 ["Endo muhiti", "GPA", "Levin muhiti", "Saburo muhiti"]],
["Xamirturush va moʻr zamburugʻlarini oʻstirish uchun qaysi tabiiy muhit qoʻllanadi?",
 ["Giss muhiti", "Solod suslosi (suslo-agar)", "Endo muhiti", "Kitt-Tarozzi muhiti"]],
["Aktinomisetlarni oʻstirish uchun qaysi muhit keng qoʻllanadi?",
 ["Kraxmal-ammiakli agar (KAA)", "Endo muhiti", "Levin muhiti", "Goʻsht-peptonli bulyon"]],
["Chapek-Dox sintetik muhitida azot manbai vazifasini nima bajaradi?",
 ["Pepton", "Goʻsht ekstrakti", "Kazein gidrolizati", "NaNO₃"]],
["Minimal oziqa muhiti qanday muhit?",
 ["Barcha aminokislotalar va vitaminlar qoʻshilgan muhit", "Qon qoʻshilgan muhit", "Faqat mineral tuzlar va bitta uglerod manbaidan iborat, prototroflar oʻsadigan muhit", "Goʻsht ekstrakti bilan boyitilgan muhit"]],
["Auksotrof mikroorganizmlar oʻsishi uchun muhitga nima qoʻshilishi zarur?",
 ["Faqat distillangan suv", "Ular oʻzi sintez qila olmaydigan oʻsish omillari (aminokislota, vitamin va h.k.)", "Agar-agar", "Antibiotik"]],
["Quyidagilardan qaysi biri organik uglerod manbai hisoblanadi?",
 ["Glukoza", "NaCl", "MgSO₄", "(NH₄)₂SO₄"]],
["Quyidagilardan qaysi biri anorganik azot manbai hisoblanadi?",
 ["Pepton", "Goʻsht ekstrakti", "(NH₄)₂SO₄", "Kazein gidrolizati"]],
["Pepton nima?",
 ["Uglevodlar polimeri", "Vitaminlar aralashmasi", "Mineral tuz", "Oqsillarning (goʻsht, kazein, fibrin) fermentativ gidrolizi mahsuloti, azot manbai"]],
["Xamirturush ekstrakti oziqa muhitiga nima uchun qoʻshiladi?",
 ["B guruhi vitaminlari, aminokislotalar va boshqa oʻsish omillari manbai sifatida", "Muhitni qotirish uchun", "Muhit pH ini keskin oshirish uchun", "Muhitni sterillash uchun"]],
["Koʻpchilik bakteriyalar uchun oziqa muhitining optimal pH qiymati qancha?",
 ["2,0–3,0", "7,0–7,4", "9,5–10,5", "11–12"]],
["Oziqa muhitidagi fosfatlar (K₂HPO₄, KH₂PO₄) qanday vazifani bajaradi?",
 ["Muhitni quyuqlashtiradi", "Uglerod manbai boʻladi", "Indikator vazifasini bajaradi", "Bufer sifatida pH ni barqarorlashtiradi va fosfor manbai boʻladi"]],
["Oziqa muhitlari odatda avtoklavda qanday rejimda sterillanadi?",
 ["60 °C, 5 daqiqa", "100 °C, 5 daqiqa", "121 °C (≈ 1 atm ortiqcha bosim), 15–20 daqiqa", "180 °C, 2 soat"]],
]

Q_FERM = [
["Fermentatsiyaga taʼsir etuvchi asosiy fizik-kimyoviy omillar qaysilar?",
 ["Faqat idish rangi", "Harorat, pH, kislorod va oziqa muhiti tarkibi", "Faqat yorugʻlik", "Faqat idish hajmi"]],
["Harorat optimumdan juda oshib ketsa, mikroorganizmlarga nima boʻladi?",
 ["Tezroq koʻpayadi", "Hech narsa oʻzgarmaydi", "Fermentlari buziladi (denaturatsiya) va hujayralar halok boʻladi", "Kislorodni koʻproq yutadi"]],
["Koʻpchilik bakteriyalar uchun optimal pH qiymati qancha?",
 ["6,5–7,5", "2,0–3,0", "4,0–4,5", "10–11"]],
["Aspergillus niger bilan limon kislotasi ishlab chiqarishda muhit pH i qanday boʻladi?",
 ["Neytral (7,0)", "Ishqoriy (8–9)", "Kuchli ishqoriy (11–12)", "Kislotali (2,0–3,0)"]],
["Penicillium chrysogenum bilan penitsillin olish uchun optimal harorat qancha?",
 ["25–27 °C", "4–5 °C", "50–55 °C", "80 °C"]],
["Aerob fermentatsiyada bioreaktorga uzluksiz nima yuboriladi?",
 ["Azot gazi", "Havo (kislorod)", "Vodorod", "Karbonat angidrid"]],
["Aerob mikroorganizmlar uchun kislorod yetishmasa nima boʻladi?",
 ["Oʻsish tezlashadi", "Hujayralar kattalashadi", "Hech narsa oʻzgarmaydi", "Oʻsish sekinlashadi"]],
["Fermentatsiyada muhitni aralashtirishning asosiy vazifasi nima?",
 ["Muhitni qizdirish", "Muhitni sovitish", "Hujayra, oziqa va kislorodni bir tekis taqsimlash", "pH ni pasaytirish"]],
["Muhitda qand konsentratsiyasi juda yuqori boʻlsa nima yuz beradi?",
 ["Oʻsish tezlashadi", "Hujayralar suv yoʻqotadi (plazmoliz), oʻsish sekinlashadi", "Kislorod koʻpayadi", "pH koʻtariladi"]],
["Mahsulot (masalan, etanol) koʻp toʻplansa, xamirturush oʻsishi qanday boʻladi?",
 ["Susayadi va toʻxtaydi", "Tezlashadi", "Oʻzgarmaydi", "Ikki baravar oshadi"]],
["Qatʼiy anaerob bakteriyalar (klostridiyalar) uchun muhitda nima boʻlmasligi kerak?",
 ["Qand", "Suv", "Kislorod", "Azot manbai"]],
["Oziqa muhitlari avtoklavda odatda qanday rejimda sterillanadi?",
 ["60 °C, 5 daqiqa", "100 °C, 5 daqiqa", "180 °C, 2 soat", "121 °C, 15–20 daqiqa"]],
["Fermentatsiya paytida koʻp koʻpik hosil boʻlsa, nima qoʻshiladi?",
 ["Qand", "Antifom (koʻpik soʻndirgich)", "Kislota", "Osh tuzi"]],
["Xemostat nima?",
 ["Yangi muhit uzluksiz kiritilib, shuncha miqdor chiqarib turiladigan bioreaktor", "Faqat bir marta toʻldiriladigan idish", "Sterilizatsiya qurilmasi", "Sovitgich"]],
["Pasteur effekti nima?",
 ["Haroratni oshirganda oʻsish tezlashishi", "pH ning pasayishi", "Qandning koʻpayishi", "Kislorod boʻlganda bijgʻish (glikoliz) tezligining kamayishi"]],
["Monod tenglamasi nimani bogʻlaydi?",
 ["Haroratni pH bilan", "Bosimni hajm bilan", "Oʻsish tezligini substrat konsentratsiyasi bilan", "Rangni hid bilan"]],
["Muhit pH i barqaror turishi uchun unga nima qoʻshiladi?",
 ["Bufer (masalan, fosfatlar)", "Faqat distillangan suv", "Agar-agar", "Faqat qand"]],
["Haroratni 10 °C ga oshirganda (optimumgacha) reaksiya tezligi taxminan necha marta oshadi (Q10)?",
 ["Deyarli oʻzgarmaydi", "Taxminan 2 marta", "100 marta", "Kamayadi"]],
["Fermentatsiyada pH ni sozlash uchun nimalar qoʻshiladi?",
 ["Faqat suv", "Faqat qand", "Kislota yoki ishqor eritmasi", "Faqat havo"]],
["D-qiymati nima?",
 ["Sonni 2 marta kamaytiradigan vaqt", "Sonni 1000 marta oshiradigan vaqt", "Muhitning pH qiymati", "Mikroorganizmlar sonini 10 marta kamaytiradigan vaqt"]],
]

ANS_OZIQA = "BCADACABCDBADCBACDBADCBACDABDC"
ANS_FERM = "BCADABDCBACDBADCABCD"

TOPICS = {
    "oziqa": {
        "title": "Oziqa muhitlari",
        "full": "Mikroorganizmlarni kultivatsiya qilish uchun oziqa muhitlarining turlari va tarkibi",
        "q": Q_OZIQA, "ans": ANS_OZIQA, "n": 30,
    },
    "ferm": {
        "title": "Fermentatsiya omillari",
        "full": "Fermentatsiya jarayonlariga taʼsir etuvchi fizik-kimyoviy omillar",
        "q": Q_FERM, "ans": ANS_FERM, "n": 20,
    },
}

# ---------- Reyting (Upstash Redis) ----------
UP_URL = os.environ.get("UPSTASH_REDIS_REST_URL")
UP_TOKEN = os.environ.get("UPSTASH_REDIS_REST_TOKEN")
_mem_names = {}
_mem_lb = {}  # zaxira: Upstash ulanmagan boʻlsa (bot qayta ishga tushsa, oʻchadi)


def _redis(commands):
    r = requests.post(
        UP_URL.rstrip("/") + "/pipeline",
        headers={"Authorization": "Bearer " + UP_TOKEN},
        json=commands,
        timeout=8,
    )
    r.raise_for_status()
    return [x.get("result") for x in r.json()]


def lb_submit(topic, uid, score, name=None):
    """Natijani saqlaydi (eng yaxshisi qoladi) va (oʻrin, jami, eng yaxshi natija) qaytaradi."""
    key = f"lb:{topic}"
    member = str(uid)
    name = (name or "Nomaʼlum")[:20]  # faqat ism (familiya va username saqlanmaydi)
    try:
        if UP_URL and UP_TOKEN:
            res = _redis([["ZADD", key, "GT", score, member], ["ZSCORE", key, member], ["ZCARD", key],
                          ["HSET", "names", member, name]])
            best, total = int(float(res[1])), int(res[2])
            higher = int(_redis([["ZCOUNT", key, f"({best}", "+inf"]])[0])
            return higher + 1, total, best
        _mem_names[member] = name
        board = _mem_lb.setdefault(topic, {})
        board[member] = max(board.get(member, 0), score)
        best = board[member]
        higher = sum(1 for v in board.values() if v > best)
        return higher + 1, len(board), best
    except Exception as e:
        print("Reyting xatosi:", e)
        return None


def lb_top(topic, uid, n=10):
    """Eng yaxshi n ta ishtirokchi: (qatorlar, jami, meniki). Qator: (oʻrin, ism, ball, menmi)."""
    key = f"lb:{topic}"
    me = str(uid)
    try:
        if UP_URL and UP_TOKEN:
            flat, total, my_score = _redis([["ZREVRANGE", key, 0, n - 1, "WITHSCORES"],
                                            ["ZCARD", key], ["ZSCORE", key, me]])
            members = flat[0::2]
            scores = [int(float(x)) for x in flat[1::2]]
            names = _redis([["HMGET", "names"] + members])[0] if members else []
            total = int(total)
            my = None
            if my_score is not None:
                my_score = int(float(my_score))
                my = (int(_redis([["ZCOUNT", key, f"({my_score}", "+inf"]])[0]) + 1, my_score)
        else:
            board = _mem_lb.get(topic, {})
            items = sorted(board.items(), key=lambda kv: -kv[1])[:n]
            members = [k for k, _ in items]
            scores = [v for _, v in items]
            names = [_mem_names.get(k) for k in members]
            total = len(board)
            my = None
            if me in board:
                my = (sum(1 for v in board.values() if v > board[me]) + 1, board[me])
        rows = []
        for i, (m, sc) in enumerate(zip(members, scores)):
            rank = scores.index(sc) + 1  # teng ballar bir xil oʻrin oladi
            rows.append((rank, names[i] or "Nomaʼlum", sc, m == me))
        return rows, total, my
    except Exception as e:
        print("Reyting xatosi:", e)
        return None


def format_top(topic, uid):
    t = TOPICS[topic]
    data = lb_top(topic, uid)
    if data is None:
        return "Reyting hozircha mavjud emas. Keyinroq urinib koʻring."
    rows, total, my = data
    if not rows:
        return f"«{t['title']}» boʻyicha hali hech kim testni tugatmagan."
    medals = {1: "🥇", 2: "🥈", 3: "🥉"}
    lines = [f"🏆 {t['title']}: eng yaxshi {len(rows)} ta", ""]
    for rank, name, sc, is_me in rows:
        lines.append(f"{medals.get(rank, str(rank) + '.')} {name} — {sc}/{t['n']}" + ("  👈 siz" if is_me else ""))
    if my and not any(r[3] for r in rows):
        lines += ["…", f"{my[0]}. Siz — {my[1]}/{t['n']}"]
    lines += ["", f"Jami ishtirokchi: {total}"]
    return "\n".join(lines)


# ---------- Taqdimot (.pptx) ----------
BTN_TEST = "📝 Test topshirish"
BTN_TOP = "🏆 Reyting"
BTN_PRES = "🎞 Taqdimot"
BTN_HELP = "ℹ️ Yordam"

SEP = r"(?m)^\s*(?:-{3,}|[—–]+|_{3,}|={3,}|\*{3,})\s*$"  # slaydlar orasidagi ajratgich
MAX_SLIDES = 20
GREEN = RGBColor(0x1B, 0x5E, 0x20)
LIGHT = RGBColor(0xE8, 0xF5, 0xE9)
DARK = RGBColor(0x21, 0x21, 0x21)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

pres_wait = set()  # taqdimot matnini kutayotgan foydalanuvchilar


def main_keyboard():
    kb = types.ReplyKeyboardMarkup(resize_keyboard=True, row_width=2)
    kb.add(types.KeyboardButton(BTN_TEST), types.KeyboardButton(BTN_TOP),
           types.KeyboardButton(BTN_PRES), types.KeyboardButton(BTN_HELP))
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
AI_USER_LIMIT = int(os.environ.get("AI_DAILY_LIMIT", "10"))      # bitta foydalanuvchiga kuniga
AI_GLOBAL_LIMIT = int(os.environ.get("AI_GLOBAL_LIMIT", "150"))  # hamma uchun kuniga

ai_wait = set()
_good_model = None
_mem_ai = {}


class GeminiBusy(Exception):
    pass


def ai_allowed(uid):
    """Kunlik limitni tekshiradi. (ruxsat, sabab) qaytaradi."""
    day = datetime.datetime.now(datetime.timezone.utc).strftime("%Y%m%d")
    ukey, gkey = f"ai:u:{day}:{uid}", f"ai:g:{day}"
    try:
        if UP_URL and UP_TOKEN:
            u = int(_redis([["INCR", ukey], ["EXPIRE", ukey, 172800]])[0])
            if u > AI_USER_LIMIT:
                return False, "user"
            g = int(_redis([["INCR", gkey], ["EXPIRE", gkey, 172800]])[0])
            return (g <= AI_GLOBAL_LIMIT), ("global" if g > AI_GLOBAL_LIMIT else None)
        _mem_ai[ukey] = _mem_ai.get(ukey, 0) + 1
        if _mem_ai[ukey] > AI_USER_LIMIT:
            return False, "user"
        _mem_ai[gkey] = _mem_ai.get(gkey, 0) + 1
        return (_mem_ai[gkey] <= AI_GLOBAL_LIMIT), ("global" if _mem_ai[gkey] > AI_GLOBAL_LIMIT else None)
    except Exception as e:
        print("Limit xatosi:", e)
        return True, None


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


users = {}  # user_id -> {"topic","order","pos","score","perm"}


def menu_markup():
    markup = types.InlineKeyboardMarkup(row_width=1)
    for key, t in TOPICS.items():
        markup.add(types.InlineKeyboardButton(f"📘 {t['title']} ({t['n']} ta)", callback_data=f"t:{key}"))
    return markup


def show_menu(chat_id):
    bot.send_message(chat_id, "Mavzuni tanlang:", reply_markup=menu_markup())


def question_text(st):
    questions = TOPICS[st["topic"]]["q"]
    qi = st["order"][st["pos"]]
    q, opts = questions[qi]
    perm = list(range(len(opts)))
    random.shuffle(perm)  # variantlar tartibi aralashtiriladi
    st["perm"][qi] = perm
    lines = [f"{st['pos'] + 1}/{len(st['order'])}", "", q, ""]
    lines += [f"{L[j]}) {opts[p]}" for j, p in enumerate(perm)]
    return qi, "\n".join(lines)


def send_question(chat_id, uid):
    st = users[uid]
    if st["pos"] >= len(st["order"]):
        finish(chat_id, uid)
        return
    qi, text = question_text(st)
    markup = types.InlineKeyboardMarkup(row_width=4)
    markup.add(*[types.InlineKeyboardButton(L[j], callback_data=f"a:{qi}:{j}") for j in range(4)])
    bot.send_message(chat_id, text, reply_markup=markup)


def finish(chat_id, uid):
    st = users[uid]
    total = len(st["order"])
    pct = round(st["score"] * 100 / total)
    if pct >= 86:
        baho = "A'lo (5)"
    elif pct >= 71:
        baho = "Yaxshi (4)"
    elif pct >= 55:
        baho = "Qoniqarli (3)"
    else:
        baho = "Qoniqarsiz (2)"
    markup = types.InlineKeyboardMarkup(row_width=1)
    markup.add(
        types.InlineKeyboardButton("🏆 Reyting jadvali", callback_data=f"top:{st['topic']}"),
        types.InlineKeyboardButton("🔁 Qayta boshlash", callback_data=f"t:{st['topic']}"),
        types.InlineKeyboardButton("📚 Mavzu tanlash", callback_data="menu"),
    )
    extra = ""
    rank = lb_submit(st["topic"], uid, st["score"], st.get("name"))
    if rank:
        r, n_users, best = rank
        extra = (
            f"\n\n🏆 Reyting: {r}-oʻrin ({n_users} ishtirokchi ichida)"
            f"\nEng yaxshi natijangiz: {best}/{total}"
        )
    bot.send_message(
        chat_id,
        f"Test yakunlandi!\n\nMavzu: {TOPICS[st['topic']]['title']}\nNatija: {st['score']}/{total} ({pct}%)\nBaho: {baho}{extra}",
        reply_markup=markup,
    )


def start_quiz(chat_id, uid, topic, name=None):
    t = TOPICS[topic]
    order = list(range(len(t["q"])))
    random.shuffle(order)
    users[uid] = {"topic": topic, "order": order[:t["n"]], "pos": 0, "score": 0, "perm": {}, "name": name}
    bot.send_message(chat_id, f"«{t['full']}» mavzusi boʻyicha test boshlandi.\nHar bir savolga A, B, C yoki D tugmasini bosing.")
    send_question(chat_id, uid)


@bot.message_handler(commands=["start", "test", "menu"])
def cmd_start(m):
    bot.send_message(
        m.chat.id,
        "Assalomu alaykum! 👋\n\nPastdagi tugmalardan foydalaning:\n"
        "📝 Test — savollarga javob berish\n"
        "🏆 Reyting — eng yaxshi natijalar\n"
        "🎞 Taqdimot — matndan .pptx fayl tayyorlash",
        reply_markup=main_keyboard(),
    )
    show_menu(m.chat.id)


@bot.message_handler(commands=["top"])
def cmd_top(m):
    markup = types.InlineKeyboardMarkup(row_width=1)
    for key, t in TOPICS.items():
        markup.add(types.InlineKeyboardButton(f"🏆 {t['title']}", callback_data=f"top:{key}"))
    bot.send_message(m.chat.id, "Qaysi mavzu reytingini koʻrasiz?", reply_markup=markup)


@bot.callback_query_handler(func=lambda c: True)
def on_button(c):
    uid = c.from_user.id
    chat_id = c.message.chat.id

    if c.data == "menu":
        bot.answer_callback_query(c.id)
        show_menu(chat_id)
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

    if c.data.startswith("top:"):
        bot.answer_callback_query(c.id)
        topic = c.data.split(":")[1]
        if topic in TOPICS:
            bot.send_message(chat_id, format_top(topic, uid))
        return

    if c.data.startswith("t:"):
        bot.answer_callback_query(c.id)
        topic = c.data.split(":")[1]
        if topic in TOPICS:
            start_quiz(chat_id, uid, topic, c.from_user.first_name)
        return

    if not c.data.startswith("a:"):
        bot.answer_callback_query(c.id)
        return

    _, qi, j = c.data.split(":")
    qi, j = int(qi), int(j)
    st = users.get(uid)

    # Bot qayta ishga tushgan boʻlsa, holat yoʻqolgan boʻladi
    if not st:
        bot.answer_callback_query(c.id, "Bot qayta ishga tushdi. /start ni bosing.", show_alert=True)
        return

    # Eskirgan yoki allaqachon javob berilgan savol
    if st["pos"] >= len(st["order"]) or st["order"][st["pos"]] != qi:
        bot.answer_callback_query(c.id, "Bu savolga allaqachon javob berilgan.")
        return

    t = TOPICS[st["topic"]]
    correct_orig = L.index(t["ans"][qi])          # asl tartibdagi toʻgʻri javob
    correct = st["perm"][qi].index(correct_orig)   # ekrandagi harf oʻrni
    if j == correct:
        st["score"] += 1
        result = "✅ Toʻgʻri!"
    else:
        result = f"❌ Notoʻgʻri. Toʻgʻri javob: {L[correct]}) {t['q'][qi][1][correct_orig]}"

    bot.answer_callback_query(c.id)
    bot.edit_message_text(
        c.message.text + f"\n\nSizning javobingiz: {L[j]}\n{result}",
        chat_id,
        c.message.message_id,
    )
    st["pos"] += 1
    send_question(chat_id, uid)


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
    pres_wait.discard(m.from_user.id)
    ai_wait.discard(m.from_user.id)
    bot.send_message(m.chat.id, "Bekor qilindi.", reply_markup=main_keyboard())


@bot.message_handler(content_types=["text"])
def on_text(m):  # eng oxirida roʻyxatdan oʻtadi: buyruqlar yuqorida ishlaydi
    text = (m.text or "").strip()
    uid, chat_id = m.from_user.id, m.chat.id
    if text == BTN_TEST:
        show_menu(chat_id)
    elif text == BTN_TOP:
        cmd_top(m)
    elif text == BTN_PRES:
        cmd_pres(m)
    elif text == BTN_HELP:
        bot.send_message(
            chat_id,
            "ℹ️ Yordam\n\n📝 Test — mavzu tanlab, savollarga javob bering.\n"
            "🏆 Reyting — eng yaxshi 10 talik.\n🎞 Taqdimot — matndan .pptx fayl.\n\n"
            "/start — bosh menyu, /bekor — bekor qilish",
        )
    elif uid in ai_wait:
        start_ai(m, text)
    elif uid in pres_wait or re.search(SEP, text):
        make_presentation(chat_id, uid, text)
    else:
        bot.send_message(chat_id, "Pastdagi tugmalardan birini tanlang yoki /start ni bosing.",
                         reply_markup=main_keyboard())


# ---------- Webhook (Render) ----------
@app.route("/")
def home():
    return "Bot ishlayapti", 200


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
