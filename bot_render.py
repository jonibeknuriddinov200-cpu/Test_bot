import os
import hashlib
import random
import telebot
from telebot import types
from flask import Flask, request, abort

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
        types.InlineKeyboardButton("🔁 Qayta boshlash", callback_data=f"t:{st['topic']}"),
        types.InlineKeyboardButton("📚 Mavzu tanlash", callback_data="menu"),
    )
    bot.send_message(
        chat_id,
        f"Test yakunlandi!\n\nMavzu: {TOPICS[st['topic']]['title']}\nNatija: {st['score']}/{total} ({pct}%)\nBaho: {baho}",
        reply_markup=markup,
    )


def start_quiz(chat_id, uid, topic):
    t = TOPICS[topic]
    order = list(range(len(t["q"])))
    random.shuffle(order)
    users[uid] = {"topic": topic, "order": order[:t["n"]], "pos": 0, "score": 0, "perm": {}}
    bot.send_message(chat_id, f"«{t['full']}» mavzusi boʻyicha test boshlandi.\nHar bir savolga A, B, C yoki D tugmasini bosing.")
    send_question(chat_id, uid)


@bot.message_handler(commands=["start", "test", "menu"])
def cmd_start(m):
    bot.send_message(m.chat.id, "Assalomu alaykum! 👋\n\nBu bot test oladi. Quyidan mavzuni tanlang.")
    show_menu(m.chat.id)


@bot.callback_query_handler(func=lambda c: True)
def on_button(c):
    uid = c.from_user.id
    chat_id = c.message.chat.id

    if c.data == "menu":
        bot.answer_callback_query(c.id)
        show_menu(chat_id)
        return

    if c.data.startswith("t:"):
        bot.answer_callback_query(c.id)
        topic = c.data.split(":")[1]
        if topic in TOPICS:
            start_quiz(chat_id, uid, topic)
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
