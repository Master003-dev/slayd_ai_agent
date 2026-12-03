import os
import re
import json
import time
import asyncio
from docx import Document
from pypdf import PdfReader
from aiohttp import web

from aiogram import Bot, Dispatcher, types, F
from aiogram.filters import CommandStart
from aiogram.types import (
    FSInputFile,
    InputMediaPhoto,
    ReplyKeyboardMarkup,
    KeyboardButton,
    InlineKeyboardMarkup,
    InlineKeyboardButton,
)
from google import genai

from preview_gen import DESIGN_STYLES, generate_style_previews
from pptx_builder import build_gamma_presentation, try_convert_to_pdf

BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
client = genai.Client(api_key=GEMINI_API_KEY)

user_langs = {}
user_sessions = {}

LANG_CONFIG = {
    "🇺🇿 O'zbekcha": {
        "prompt_lang": "o'zbek tilida",
        "ask_topic": "Til tanlandi: 🇺🇿 *O'zbekcha*\n\nMenga taqdimot mavzusini yozing yoki tayyor **Word (.docx) / PDF** fayl yuboring:",
        "choose_count": "📊 *1-qadam: Slaydlar sonini tanlang:*",
        "choose_design": "🎨 *2-qadam: Dizayn uslubini ko'rib chiqing va tanlang!*\n\nPastdagi raqamlardan birini bosing — men sizga o'sha dizaynning **4 ta slayd ko'rinishini (rasm albomi)** ko'rsataman:",
        "btn_select_this": "✅ Shu dizaynni tanlash",
        "ask_notes": "✍️ *3-qadam: Qo'shimcha talab yoki urg'u beriladigan jihat bormi?*\n\nMasalan: _\"Ko'proq raqamlar va tarixiy faktlar bo'lsin\"_ deb yozing yoki **\"⏭ O'tkazib yuborish\"** tugmasini bosing:",
        "skip_btn": "⏭ O'tkazib yuborish",
        "making_outline": "🧠 Mavzu tahlil qilinib, boy reja tuzilmoqda...",
        "outline_title": "📋 *Taqdimot rejasi:*\n\n{outline}\n\nTasdiqlaysizmi?",
        "btn_approve": "✅ Tasdiqlash va yaratish",
        "btn_regen": "🔄 Rejani qayta tuzish",
        "wait": "🎨 Gamma uslubida boy infografikalar, kartochkalar va HD rasmlar bilan slaydlar yig'ilmoqda (30-45 soniya)...",
        "done": "✅ \"{topic}\" mavzusidagi to'la-to'kis taqdimotingiz tayyor!\n💡 *Maslahat:* PowerPoint'da ochib *F5* bossangiz, barcha animatsiyalar ishlaydi.",
        "pdf_caption": "📄 Telefon uchun qulay PDF ko'rinishi",
        "subtitle": "Sun'iy intellekt yordamida yaratildi",
        "key_facts": "Asosiy ko'rsatkichlar",
        "famous_for": "Chuqur tahlil va jihatlar",
        "fun_fact": "Muhim fakt:",
        "timeline_lbl": "Rivojlanish bosqichlari",
        "conclusion_title": "XULOSA VA YAKUNIY TAHLIL",
        "conclusion_sub": "Asosiy xulosalar va kelajak istiqbollari",
        "file_read_ok": "📎 Fayl o'qildi! Endi slaydlar sonini tanlang:",
        "file_err": "❌ Faylni o'qib bo'lmadi. Iltimos, matnli .docx yoki .pdf yuboring."
    },
    "🇬🇧 English": {
        "prompt_lang": "in English",
        "ask_topic": "Language selected: 🇬🇧 *English*\n\nSend me a topic or upload a **Word (.docx) / PDF** file:",
        "choose_count": "📊 *Step 1: Choose number of slides:*",
        "choose_design": "🎨 *Step 2: Preview & choose a design style!*\n\nTap any style below to see **4 sample slide previews** before selecting:",
        "btn_select_this": "✅ Select This Design",
        "ask_notes": "✍️ *Step 3: Any specific focus or instructions?*\n\nType your notes or press **\"⏭ Skip\"**:",
        "skip_btn": "⏭ Skip",
        "making_outline": "🧠 Analyzing topic and generating rich outline...",
        "outline_title": "📋 *Presentation Outline:*\n\n{outline}\n\nApprove and generate?",
        "btn_approve": "✅ Approve & Generate",
        "btn_regen": "🔄 Regenerate Outline",
        "wait": "🎨 Crafting Gamma-style rich infographics, cards & HD visuals (30-45 sec)...",
        "done": "✅ Your rich presentation on \"{topic}\" is ready!\n💡 *Tip:* Press *F5* in PowerPoint to view slide transitions.",
        "pdf_caption": "📄 Mobile-friendly PDF version",
        "subtitle": "Created with AI",
        "key_facts": "Key Metrics & Data",
        "famous_for": "In-Depth Analysis",
        "fun_fact": "Key Insight:",
        "timeline_lbl": "Evolution & Milestones",
        "conclusion_title": "CONCLUSION & KEY TAKEAWAYS",
        "conclusion_sub": "Core insights and future outlook",
        "file_read_ok": "📎 File extracted! Choose number of slides:",
        "file_err": "❌ Could not read file. Please send a valid .docx or .pdf document."
    },
    "🇷🇺 Русский": {
        "prompt_lang": "на русском языке",
        "ask_topic": "Выбран язык: 🇷🇺 *Русский*\n\nНапишите тему или отправьте **Word (.docx) / PDF** файл:",
        "choose_count": "📊 *Шаг 1: Выберите количество слайдов:*",
        "choose_design": "🎨 *Шаг 2: Посмотрите примеры и выберите дизайн!*\n\nНажмите на любой стиль ниже — я пришлю **4 примера слайдов (альбом)** этого дизайна:",
        "btn_select_this": "✅ Выбрать этот дизайн",
        "ask_notes": "✍️ *Шаг 3: Есть ли особые пожелания или акценты?*\n\nНапишите уточнения или нажмите **«⏭ Пропустить»**:",
        "skip_btn": "⏭ Пропустить",
        "making_outline": "🧠 Анализирую тему и составляю насыщенный план...",
        "outline_title": "📋 *План презентации:*\n\n{outline}\n\nПодтвердить и создать?",
        "btn_approve": "✅ Подтвердить и создать",
        "btn_regen": "🔄 Переделать план",
        "wait": "🎨 Собираю слайды в стиле Gamma с инфографикой, карточками и HD-фото (30-45 сек)...",
        "done": "✅ Ваша насыщенная презентация на тему «{topic}» готова!\n💡 *Совет:* Нажмите *F5* в PowerPoint для просмотра анимаций.",
        "pdf_caption": "📄 Удобная PDF-версия для телефона",
        "subtitle": "Создано с помощью ИИ",
        "key_facts": "Ключевые показатели",
        "famous_for": "Глубокий анализ",
        "fun_fact": "Важный факт:",
        "timeline_lbl": "Этапы развития",
        "conclusion_title": "ЗАКЛЮЧЕНИЕ И ВЫВОДЫ",
        "conclusion_sub": "Основные итоги и перспективы",
        "file_read_ok": "📎 Файл прочитан! Выберите количество слайдов:",
        "file_err": "❌ Не удалось прочитать файл. Отправьте текстовый .docx или .pdf."
    }
}

lang_keyboard = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🇺🇿 O'zbekcha"), KeyboardButton(text="🇬🇧 English")],
        [KeyboardButton(text="🇷🇺 Русский")]
    ],
    resize_keyboard=True
)


def get_count_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="6 slayd", callback_data="cnt_6"),
            InlineKeyboardButton(text="8 slayd", callback_data="cnt_8"),
            InlineKeyboardButton(text="10 slayd", callback_data="cnt_10"),
            InlineKeyboardButton(text="12 slayd", callback_data="cnt_12"),
        ]
    ])


def get_design_gallery_keyboard(cfg: dict, current_style: str = None) -> InlineKeyboardMarkup:
    rows = [
        [
            InlineKeyboardButton(text="1️⃣ Cyber Dark", callback_data="prev_style_1"),
            InlineKeyboardButton(text="2️⃣ Editorial", callback_data="prev_style_2"),
            InlineKeyboardButton(text="3️⃣ Bento Blue", callback_data="prev_style_3"),
        ],
        [
            InlineKeyboardButton(text="4️⃣ Emerald", callback_data="prev_style_4"),
            InlineKeyboardButton(text="5️⃣ Crimson", callback_data="prev_style_5"),
            InlineKeyboardButton(text="6️⃣ Minimalist", callback_data="prev_style_6"),
        ]
    ]
    if current_style:
        rows.append([InlineKeyboardButton(text=cfg["btn_select_this"], callback_data=f"pick_{current_style}")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def get_skip_keyboard(cfg: dict) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=cfg["skip_btn"], callback_data="notes_skip")]
    ])


def get_outline_keyboard(cfg: dict) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=cfg["btn_approve"], callback_data="out_approve")],
        [InlineKeyboardButton(text=cfg["btn_regen"], callback_data="out_regen")],
    ])


def extract_text_from_file(file_path: str, ext: str) -> str:
    text_parts = []
    if ext == ".docx":
        doc = Document(file_path)
        for p in doc.paragraphs:
            if p.text.strip():
                text_parts.append(p.text.strip())
    elif ext == ".pdf":
        reader = PdfReader(file_path)
        for page in reader.pages[:15]:
            t = page.extract_text()
            if t:
                text_parts.append(t.strip())
    return "\n".join(text_parts)[:14000]


def clean_json_response(raw_text: str) -> dict | list:
    text = raw_text.strip()
    if "```" in text:
        match = re.search(r"```(?:json)?\s*([\s\S]*?)```", text)
        if match:
            text = match.group(1).strip()
    start = text.find("{")
    end = text.rfind("}")
    if start != -1 and end != -1:
        text = text[start:end + 1]
    text = re.sub(r",\s*([}\]])", r"\1", text)
    return json.loads(text)


def call_gemini_with_retry(prompt: str) -> str:
    models_to_try = ["gemini-3.5-flash-lite", "gemini-2.5-flash"]
    last_err = None
    for model_name in models_to_try:
        for attempt in range(3):
            try:
                interaction = client.interactions.create(
                    model=model_name,
                    input=prompt,
                )
                return interaction.output_text
            except Exception as e:
                last_err = e
                err_str = str(e).lower()
                if "503" in err_str or "unavailable" in err_str or "high demand" in err_str or "429" in err_str:
                    time.sleep(2.5 * (attempt + 1))
                    continue
                raise e
    raise last_err


def generate_outline(source_text: str, prompt_lang: str, slide_count: int, notes: str) -> dict:
    inner_count = max(4, slide_count - 2)
    prompt = f"""
    Asosiy mavzu yoki matn:
    \"\"\"{source_text[:6000]}\"\"\"

    Qo'shimcha talablar: {notes or "Chuqur, faktlarga boy yoritish"}

    Shu asosda {prompt_lang} {slide_count} ta slayddan iborat chuqur taqdimot rejasini tuz.
    MUHIM: Javobni FAQAT yaroqli JSON formatida qaytar. Matn ichida ikkitalik qo'shtirnoq (") ishlatma, yakka tirnoq (') ishlat.
    {{
        "short_topic": "Taqdimotning 2-4 so'zli qisqa nomi",
        "main_title": "ASOSIY MUQOVA SARLAVHASI",
        "subtitle": "Mazmunli podzagolovok",
        "section_titles": [
            "1-bo'lim sarlavhasi",
            "2-bo'lim sarlavhasi"
        ]
    }}
    Eslatma: "section_titles" ro'yxatida aynan {inner_count} ta sarlavha bo'lsin.
    """
    for _ in range(2):
        try:
            raw = call_gemini_with_retry(prompt)
            return clean_json_response(raw)
        except json.JSONDecodeError:
            time.sleep(1)
    return clean_json_response(call_gemini_with_retry(prompt))


def generate_rich_presentation_data(source_text: str, outline_data: dict, prompt_lang: str, notes: str) -> dict:
    sections = outline_data.get("section_titles", [])
    safe_main = outline_data.get("main_title", "TAQDIMOT").replace('"', "'")
    safe_sub = outline_data.get("subtitle", "").replace('"', "'")
    prompt = f"""
    Sen Gamma AI kabi professional taqdimot kontent muallifisan.
    Vazifa: har bir slaydni BOY, CHUQUR, RAQAMLARGA BOY MA'LUMOTLAR bilan to'ldirib tashlash.

    Asosiy mavzu: \"\"\"{source_text[:8000]}\"\"\"
    Qo'shimcha talablar: {notes or "Yo'q"}
    Tasdiqlangan bo'limlar ({len(sections)} ta): {json.dumps(sections, ensure_ascii=False)}

    HAR BIR SLAYD UCHUN {prompt_lang} QUYIDAGILARNI TO'LIQ YOZ:
    - "summary": 3-4 gapdan iborat batafsil, mazmunli kirish tahlili (240-320 belgi).
    - "stats": 4 ta aniq raqamli yoki faktik ko'rsatkich.
    - "cards": 3 ta alohida tahliliy kartochka ("heading": qisqa sarlavha, "body": 2 gaplik batafsil izoh).
    - "highlights": 4 ta muhim fakt/xulosa (har biri 1-2 gapdan iborat).
    - "timeline": 3 ta ketma-ket bosqich ("step": yil yoki bosqich nomi, "desc": 1-2 gaplik izoh).
    - "fun_fact": Ushbu mavzuga oid kam ma'lum bo'lgan qiziqarli yoki ilmiy fakt (2 gap).
    - "image_query_1" va "image_query_2": Wikimedia Commons / Wikipedia'dan aynan shu bo'limga mos haqiqiy rasm topish uchun INGLIZ TILIDA 2-3 so'zli aniq predmet nomi (masalan: "Medieval iron sword", "Cannon artillery history", "Modern fighter jet", "Persian cat portrait").

    MUHIM: Javobni FAQAT yaroqli JSON formatida qaytar. Matn ichida ASLO ikkitalik qo'shtirnoq (") ishlatma, yakka tirnoq (') yoki « » ishlat!
    {{
        "main_title": "{safe_main}",
        "subtitle": "{safe_sub}",
        "cover_query_1": "specific english main subject photo",
        "cover_query_2": "different specific english related photo",
        "slides": [
            {{
                "title": "Bo'lim sarlavhasi",
                "tagline": "Kalit so'z 1 • Kalit so'z 2 • Kalit so'z 3",
                "summary": "3-4 gapdan iborat chuqur tahliliy matn.",
                "stats": [
                    {{"label": "Ko'rsatkich 1", "value": "Qiymat 1"}},
                    {{"label": "Ko'rsatkich 2", "value": "Qiymat 2"}},
                    {{"label": "Ko'rsatkich 3", "value": "Qiymat 3"}},
                    {{"label": "Ko'rsatkich 4", "value": "Qiymat 4"}}
                ],
                "cards": [
                    {{"heading": "1-jihat", "body": "2 gapdan iborat batafsil tushuntirish."}},
                    {{"heading": "2-jihat", "body": "2 gapdan iborat batafsil tushuntirish."}},
                    {{"heading": "3-jihat", "body": "2 gapdan iborat batafsil tushuntirish."}}
                ],
                "highlights": [
                    "1-batafsil muhim tezis va sababi",
                    "2-batafsil muhim tezis va natijasi",
                    "3-batafsil muhim tezis va misoli",
                    "4-batafsil muhim tezis va xulosasi"
                ],
                "timeline": [
                    {{"step": "1-bosqich", "desc": "Qisqa izoh"}},
                    {{"step": "2-bosqich", "desc": "Qisqa izoh"}},
                    {{"step": "3-bosqich", "desc": "Qisqa izoh"}}
                ],
                "fun_fact": "2 gapdan iborat qiziqarli ilmiy yoki tarixiy fakt.",
                "image_query_1": "specific english noun",
                "image_query_2": "another specific english noun"
            }}
        ],
        "conclusion_cards": [
            {{"heading": "1-asosiy xulosa", "text": "3 gapdan iborat batafsil yakuniy tahlil"}},
            {{"heading": "2-asosiy xulosa", "text": "3 gapdan iborat batafsil yakuniy tahlil"}},
            {{"heading": "3-asosiy xulosa", "text": "3 gapdan iborat batafsil yakuniy tahlil"}}
        ],
        "final_quote": "Yakuniy chuqur va ilhomlantiruvchi xulosa."
    }}
    """
    for _ in range(2):
        try:
            raw = call_gemini_with_retry(prompt)
            data = clean_json_response(raw)
            if isinstance(data, dict) and len(data.get("slides", [])) >= 1:
                return data
        except Exception:
            time.sleep(1.5)
    return clean_json_response(call_gemini_with_retry(prompt))


# ==================== TELEGRAM HANDLERLAR ====================

@dp.message(CommandStart())
async def start_handler(message: types.Message):
    await message.answer(
        "Assalomu alaykum! / Hello! / Здравствуйте!\n\n"
        "Taqdimot tilini tanlang / Choose language / Выберите язык:",
        reply_markup=lang_keyboard
    )


@dp.message(F.text.in_(LANG_CONFIG.keys()))
async def language_handler(message: types.Message):
    selected = message.text
    user_langs[message.from_user.id] = selected
    cfg = LANG_CONFIG[selected]
    await message.answer(cfg["ask_topic"], parse_mode="Markdown")


@dp.message(F.document)
async def document_handler(message: types.Message):
    uid = message.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    doc = message.document
    ext = os.path.splitext(doc.file_name or "")[1].lower()

    if ext not in (".docx", ".pdf"):
        await message.answer(cfg["file_err"])
        return

    temp_file = f"upload_{uid}{ext}"
    await bot.download(doc, destination=temp_file)

    try:
        extracted = await asyncio.to_thread(extract_text_from_file, temp_file, ext)
        if len(extracted) < 30:
            await message.answer(cfg["file_err"])
            return
        user_sessions[uid] = {
            "source_text": extracted,
            "display_topic": os.path.splitext(doc.file_name)[0],
            "step": "count"
        }
        await message.answer(cfg["file_read_ok"], reply_markup=get_count_keyboard())
    finally:
        if os.path.exists(temp_file):
            os.remove(temp_file)


@dp.message(F.text)
async def text_handler(message: types.Message):
    uid = message.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    session = user_sessions.get(uid)

    if session and session.get("step") == "awaiting_notes":
        session["notes"] = message.text
        session["step"] = "outline"
        wait_msg = await message.answer(cfg["making_outline"])
        await build_and_send_outline(uid, wait_msg, cfg)
        return

    user_sessions[uid] = {
        "source_text": message.text,
        "display_topic": message.text[:40],
        "step": "count"
    }
    await message.answer(cfg["choose_count"], parse_mode="Markdown", reply_markup=get_count_keyboard())


@dp.callback_query(F.data.startswith("cnt_"))
async def count_callback(call: types.CallbackQuery):
    uid = call.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    if uid not in user_sessions:
        await call.answer("Avval mavzu yozing!", show_alert=True)
        return

    count = int(call.data.split("_")[1])
    user_sessions[uid]["slide_count"] = count
    user_sessions[uid]["step"] = "design"
    await call.message.edit_text(
        cfg["choose_design"],
        parse_mode="Markdown",
        reply_markup=get_design_gallery_keyboard(cfg)
    )


@dp.callback_query(F.data.startswith("prev_"))
async def preview_design_callback(call: types.CallbackQuery):
    uid = call.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    if uid not in user_sessions:
        await call.answer("Avval mavzu yozing!", show_alert=True)
        return

    style_key = call.data.replace("prev_", "")
    st_info = DESIGN_STYLES.get(style_key, DESIGN_STYLES["style_1"])
    await call.answer(f"{st_info['name']} yuklanmoqda...")

    # 4 ta namunaviy slayd rasmini yaratib albom (MediaGroup) qilib yuboradi
    img_paths = await asyncio.to_thread(generate_style_previews, style_key)
    media = []
    for idx, p in enumerate(img_paths):
        cap = f"*{st_info['name']}*\n{st_info['desc']}" if idx == 0 else None
        media.append(InputMediaPhoto(media=FSInputFile(p), caption=cap, parse_mode="Markdown" if cap else None))

    # Eski albom xabarlari bo'lsa o'chirib tozalaydi
    old_album_ids = user_sessions[uid].get("album_ids", [])
    for mid in old_album_ids:
        try:
            await bot.delete_message(chat_id=call.message.chat.id, message_id=mid)
        except Exception:
            pass

    sent_msgs = await call.message.answer_media_group(media=media)
    user_sessions[uid]["album_ids"] = [m.message_id for m in sent_msgs]

    try:
        await call.message.delete()
    except Exception:
        pass

    await call.message.answer(
        f"🎨 Tanlangan ko'rinish: *{st_info['name']}*\n\nBoshqa dizaynlarni ham ko'rishingiz yoki shuni tasdiqlashingiz mumkin:",
        parse_mode="Markdown",
        reply_markup=get_design_gallery_keyboard(cfg, current_style=style_key)
    )


@dp.callback_query(F.data.startswith("pick_"))
async def pick_design_callback(call: types.CallbackQuery):
    uid = call.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    if uid not in user_sessions:
        await call.answer("Avval mavzu yozing!", show_alert=True)
        return

    style_key = call.data.replace("pick_", "")
    user_sessions[uid]["style_key"] = style_key
    user_sessions[uid]["step"] = "awaiting_notes"

    # Albom rasmlarini tozalash
    for mid in user_sessions[uid].get("album_ids", []):
        try:
            await bot.delete_message(chat_id=call.message.chat.id, message_id=mid)
        except Exception:
            pass
    user_sessions[uid]["album_ids"] = []

    await call.message.edit_text(cfg["ask_notes"], parse_mode="Markdown", reply_markup=get_skip_keyboard(cfg))


async def build_and_send_outline(uid: int, msg_to_edit: types.Message, cfg: dict):
    session = user_sessions[uid]
    try:
        outline_data = await asyncio.to_thread(
            generate_outline,
            session["source_text"],
            cfg["prompt_lang"],
            session.get("slide_count", 8),
            session.get("notes", "")
        )
        session["outline"] = outline_data
        lines = [f"*{outline_data.get('main_title', '')}*"]
        for i, st in enumerate(outline_data.get("section_titles", []), 1):
            lines.append(f"{i}. {st}")
        outline_str = "\n".join(lines)
        await msg_to_edit.edit_text(
            cfg["outline_title"].format(outline=outline_str),
            parse_mode="Markdown",
            reply_markup=get_outline_keyboard(cfg)
        )
    except Exception as e:
        await msg_to_edit.edit_text(f"❌ Error / Xatolik: {e}")


@dp.callback_query(F.data == "notes_skip")
async def skip_notes_callback(call: types.CallbackQuery):
    uid = call.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    if uid not in user_sessions:
        return

    user_sessions[uid]["notes"] = ""
    user_sessions[uid]["step"] = "outline"
    await call.message.edit_text(cfg["making_outline"])
    await build_and_send_outline(uid, call.message, cfg)


@dp.callback_query(F.data == "out_regen")
async def regen_callback(call: types.CallbackQuery):
    uid = call.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    if uid not in user_sessions:
        return

    await call.message.edit_text(cfg["making_outline"])
    await build_and_send_outline(uid, call.message, cfg)


@dp.callback_query(F.data == "out_approve")
async def approve_callback(call: types.CallbackQuery):
    uid = call.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    if uid not in user_sessions or "outline" not in user_sessions[uid]:
        await call.answer("Sessiya tugagan, qaytadan mavzu yozing.", show_alert=True)
        return

    session = user_sessions[uid]
    await call.message.edit_text(cfg["wait"])

    pptx_path = f"presentation_{uid}.pptx"
    pdf_path = None
    try:
        rich_data = await asyncio.to_thread(
            generate_rich_presentation_data,
            session["source_text"],
            session["outline"],
            cfg["prompt_lang"],
            session.get("notes", "")
        )
        await asyncio.to_thread(
            build_gamma_presentation,
            rich_data,
            pptx_path,
            cfg,
            session.get("style_key", "style_1")
        )

        topic_title = session["outline"].get("short_topic", session["display_topic"])
        safe_name = "".join(c for c in topic_title[:25] if c.isalnum() or c in (" ", "-", "_")).strip() or "presentation"

        doc = FSInputFile(pptx_path, filename=f"{safe_name}.pptx")
        await call.message.answer_document(doc, caption=cfg["done"].format(topic=topic_title), parse_mode="Markdown")

        pdf_path = await asyncio.to_thread(try_convert_to_pdf, pptx_path)
        if pdf_path and os.path.exists(pdf_path):
            pdf_doc = FSInputFile(pdf_path, filename=f"{safe_name}.pdf")
            await call.message.answer_document(pdf_doc, caption=cfg["pdf_caption"])

        await call.message.delete()
        user_sessions.pop(uid, None)
    except Exception as e:
        await call.message.edit_text(f"❌ Error / Xatolik: {e}")
    finally:
        for p in (pptx_path, pdf_path):
            if p and os.path.exists(p):
                os.remove(p)


# ==================== 24/7 SERVER UCHUN HEALTH-CHECK ====================

async def health_handler(request):
    return web.Response(text="Bot is running 24/7!")


async def start_web_server():
    port = int(os.getenv("PORT", "8080"))
    app = web.Application()
    app.router.add_get("/", health_handler)
    runner = web.AppRunner(app)
    await runner.setup()
    site = web.TCPSite(runner, "0.0.0.0", port)
    await site.start()


async def main():
    await start_web_server()
    await bot.delete_webhook(drop_pending_updates=True)
    print("Bot 24/7 rejimida ishga tushdi...")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
