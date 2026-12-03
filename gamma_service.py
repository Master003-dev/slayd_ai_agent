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
    ReplyKeyboardMarkup,
    KeyboardButton,
    InlineKeyboardMarkup,
    InlineKeyboardButton,
)
from google import genai

from gamma_service import generate_via_gamma
from pptx_builder import try_convert_to_pdf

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
        "choose_style": "🎨 *2-qadam: Gamma dizayn uslubini tanlang:*",
        "ask_notes": "✍️ *3-qadam: Qo'shimcha talab yoki urg'u beriladigan jihat bormi?*\n\nMasalan: _\"Ko'proq raqamlar, jadvallar va tarixiy faktlar bo'lsin\"_ deb yozing yoki **\"⏭ O'tkazib yuborish\"** tugmasini bosing:",
        "skip_btn": "⏭ O'tkazib yuborish",
        "making_outline": "🧠 Mavzu tahlil qilinib, reja tuzilmoqda...",
        "outline_title": "📋 *Taqdimot rejasi:*\n\n{outline}\n\nTasdiqlaysizmi?",
        "btn_approve": "✅ Gamma'da yaratish",
        "btn_regen": "🔄 Rejani qayta tuzish",
        "wait": "🚀 **Gamma AI** noldan dizayn, infografikalar va rasmlar bilan haqiqiy taqdimotni yaratmoqda (30-60 soniya)...",
        "done": "✅ \"{topic}\" mavzusidagi **Gamma AI** taqdimotingiz tayyor!\n{link_line}",
        "pdf_caption": "📄 Telefon uchun qulay PDF ko'rinishi",
        "file_read_ok": "📎 Fayl o'qildi! Endi slaydlar sonini tanlang:",
        "file_err": "❌ Faylni o'qib bo'lmadi. Iltimos, matnli .docx yoki .pdf yuboring."
    },
    "🇬🇧 English": {
        "prompt_lang": "in English",
        "ask_topic": "Language selected: 🇬🇧 *English*\n\nSend me a topic or upload a **Word (.docx) / PDF** file:",
        "choose_count": "📊 *Step 1: Choose number of slides:*",
        "choose_style": "🎨 *Step 2: Choose Gamma visual style:*",
        "ask_notes": "✍️ *Step 3: Any specific focus or instructions?*\n\nType your notes or press **\"⏭ Skip\"**:",
        "skip_btn": "⏭ Skip",
        "making_outline": "🧠 Analyzing topic and generating outline...",
        "outline_title": "📋 *Presentation Outline:*\n\n{outline}\n\nApprove and generate?",
        "btn_approve": "✅ Generate in Gamma",
        "btn_regen": "🔄 Regenerate Outline",
        "wait": "🚀 **Gamma AI** is designing slides, layouts, and visuals from scratch (30-60 sec)...",
        "done": "✅ Your **Gamma AI** presentation on \"{topic}\" is ready!\n{link_line}",
        "pdf_caption": "📄 Mobile-friendly PDF version",
        "file_read_ok": "📎 File extracted! Choose number of slides:",
        "file_err": "❌ Could not read file. Please send a valid .docx or .pdf document."
    },
    "🇷🇺 Русский": {
        "prompt_lang": "на русском языке",
        "ask_topic": "Выбран язык: 🇷🇺 *Русский*\n\nНапишите тему или отправьте **Word (.docx) / PDF** файл:",
        "choose_count": "📊 *Шаг 1: Выберите количество слайдов:*",
        "choose_style": "🎨 *Шаг 2: Выберите визуальный стиль Gamma:*",
        "ask_notes": "✍️ *Шаг 3: Есть ли особые пожелания или акценты?*\n\nНапишите уточнения или нажмите **«⏭ Пропустить»**:",
        "skip_btn": "⏭ Пропустить",
        "making_outline": "🧠 Анализирую тему и составляю план...",
        "outline_title": "📋 *План презентации:*\n\n{outline}\n\nПодтвердить и создать?",
        "btn_approve": "✅ Создать в Gamma",
        "btn_regen": "🔄 Переделать план",
        "wait": "🚀 **Gamma AI** с нуля создает дизайн, инфографику и иллюстрации (30-60 сек)...",
        "done": "✅ Ваша презентация **Gamma AI** на тему «{topic}» готова!\n{link_line}",
        "pdf_caption": "📄 Удобная PDF-версия для телефона",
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


def get_style_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="🌑 Modern Dark & Neon", callback_data="sty_dark"),
            InlineKeyboardButton(text="☀️ Clean Minimal Light", callback_data="sty_light"),
        ],
        [
            InlineKeyboardButton(text="💼 Corporate Executive", callback_data="sty_corp"),
            InlineKeyboardButton(text="🎨 Creative Editorial", callback_data="sty_creative"),
        ],
        [
            InlineKeyboardButton(text="🤖 Gamma o'zi moslasin", callback_data="sty_auto"),
        ]
    ])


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


def clean_json_response(raw_text: str) -> dict:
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
    user_sessions[uid]["step"] = "style"
    await call.message.edit_text(cfg["choose_style"], parse_mode="Markdown", reply_markup=get_style_keyboard())


@dp.callback_query(F.data.startswith("sty_"))
async def style_callback(call: types.CallbackQuery):
    uid = call.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    if uid not in user_sessions:
        await call.answer("Avval mavzu yozing!", show_alert=True)
        return

    style_map = {
        "sty_dark": "Use a sleek, modern dark-mode visual theme with vibrant glowing accents, rich bento cards, and high-contrast visuals.",
        "sty_light": "Use a clean, bright minimalist light theme with crisp typography, structured columns, and airy whitespace.",
        "sty_corp": "Use an executive corporate business theme with structured data blocks, KPI metrics, charts, and professional palette.",
        "sty_creative": "Use a bold, creative editorial magazine layout with asymmetric cards, timelines, and rich visual storytelling.",
        "sty_auto": "Choose the most fitting, visually diverse Gamma theme with rich infographics, cards, and varied layouts."
    }
    user_sessions[uid]["style_prompt"] = style_map.get(call.data, style_map["sty_auto"])
    user_sessions[uid]["step"] = "awaiting_notes"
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
    await call.message.edit_text(cfg["wait"], parse_mode="Markdown")

    pptx_path = f"gamma_presentation_{uid}.pptx"
    pdf_path = None
    try:
        outline = session["outline"]
        sections_text = "\n".join([f"{i+1}. {t}" for i, t in enumerate(outline.get("section_titles", []))])
        gamma_prompt = (
            f"Create a rich, visually diverse presentation {cfg['prompt_lang']}.\n"
            f"Title: {outline.get('main_title', '')}\n"
            f"Subtitle: {outline.get('subtitle', '')}\n"
            f"Approved Outline:\n{sections_text}\n\n"
            f"Visual & Layout Style: {session.get('style_prompt', '')}\n"
            f"Additional User Instructions: {session.get('notes') or 'Make every slide unique with rich infographics, key metrics, structured cards, timelines, and high-quality relevant images. Avoid repetitive layouts.'}\n\n"
            f"Source Material:\n{session['source_text'][:12000]}"
        )

        result = await asyncio.to_thread(
            generate_via_gamma,
            gamma_prompt,
            session.get("slide_count", 8),
            pptx_path,
        )

        topic_title = outline.get("short_topic", session["display_topic"])
        safe_name = "".join(c for c in topic_title[:25] if c.isalnum() or c in (" ", "-", "_")).strip() or "presentation"

        gamma_url = result.get("gamma_url")
        link_line = f"🔗 [Gamma'da onlayn ochish va tahrirlash]({gamma_url})" if gamma_url else ""

        doc = FSInputFile(pptx_path, filename=f"{safe_name}.pptx")
        await call.message.answer_document(
            doc,
            caption=cfg["done"].format(topic=topic_title, link_line=link_line),
            parse_mode="Markdown"
        )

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
