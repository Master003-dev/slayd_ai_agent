import os
import io
import re
import json
import time
import random
import asyncio
import subprocess
import urllib.parse
import requests
from PIL import Image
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
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.oxml import parse_xml

# Serverda muhit o'zgaruvchilaridan (ENV) oladi
BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()
client = genai.Client(api_key=GEMINI_API_KEY)

# Foydalanuvchi holati (xotirada)
user_langs = {}
user_sessions = {}

LANG_CONFIG = {
    "🇺🇿 O'zbekcha": {
        "prompt_lang": "o'zbek tilida",
        "ask_topic": "Til tanlandi: 🇺🇿 *O'zbekcha*\n\nMenga taqdimot mavzusini yozing yoki tayyor **Word (.docx) / PDF** fayl yuboring:",
        "choose_count": "📊 *1-qadam: Slaydlar sonini tanlang:*",
        "choose_purpose": "🎯 *2-qadam: Taqdimot maqsadi va chuqurligini tanlang:*",
        "ask_notes": "✍️ *3-qadam: Qo'shimcha talab yoki urg'u beriladigan jihat bormi?*\n\nMasalan: _\"Ko'proq raqamlar va tarixiy faktlar bo'lsin\"_ deb yozing yoki **\"⏭ O'tkazib yuborish\"** tugmasini bosing:",
        "skip_btn": "⏭ O'tkazib yuborish",
        "making_outline": "🧠 Mavzu chuqur tahlil qilinib, noyob dizayn va reja tuzilmoqda...",
        "outline_title": "📋 *Taqdimot rejasi:*\n\n{outline}\n\nTasdiqlaysizmi?",
        "btn_approve": "✅ Tasdiqlash va yaratish",
        "btn_regen": "🔄 Rejani qayta tuzish",
        "wait": "⏳ HD rasmlar qidirilmoqda va mutlaqo noyob dizayndagi taqdimot yig'ilmoqda (25-45 soniya)...",
        "done": "✅ \"{topic}\" mavzusidagi noyob taqdimotingiz tayyor!\n💡 *Maslahat:* PowerPoint'da ochib *F5* bossangiz, barcha animatsiyalar ishlaydi.",
        "pdf_caption": "📄 Telefon uchun qulay PDF ko'rinishi",
        "subtitle": "Sun'iy intellekt yordamida yaratildi",
        "key_facts": "Asosiy ko'rsatkichlar",
        "famous_for": "Chuqur tahlil va jihatlar",
        "fun_fact": "Muhim fakt:",
        "conclusion_title": "XULOSA VA YAKUNIY TAHLIL",
        "conclusion_sub": "Asosiy xulosalar va istiqbollar",
        "file_read_ok": "📎 Fayl o'qildi! Endi slaydlar sonini tanlang:",
        "file_err": "❌ Faylni o'qib bo'lmadi. Iltimos, matnli .docx yoki .pdf yuboring."
    },
    "🇬🇧 English": {
        "prompt_lang": "in English",
        "ask_topic": "Language selected: 🇬🇧 *English*\n\nSend me a topic, long text, or upload a **Word (.docx) / PDF** file:",
        "choose_count": "📊 *Step 1: Choose number of slides:*",
        "choose_purpose": "🎯 *Step 2: Choose presentation purpose & depth:*",
        "ask_notes": "✍️ *Step 3: Any specific focus or instructions?*\n\nType your notes (e.g., _\"Include real statistics and case studies\"_) or press **\"⏭ Skip\"**:",
        "skip_btn": "⏭ Skip",
        "making_outline": "🧠 Analyzing topic deeply and crafting unique design & outline...",
        "outline_title": "📋 *Presentation Outline:*\n\n{outline}\n\nApprove and generate?",
        "btn_approve": "✅ Approve & Generate",
        "btn_regen": "🔄 Regenerate Outline",
        "wait": "⏳ Fetching HD visuals and crafting a one-of-a-kind presentation (25-45 sec)...",
        "done": "✅ Your unique presentation on \"{topic}\" is ready!\n💡 *Tip:* Press *F5* in PowerPoint to view slide transitions.",
        "pdf_caption": "📄 Mobile-friendly PDF version",
        "subtitle": "Created with AI",
        "key_facts": "Key Metrics & Facts",
        "famous_for": "In-Depth Insights",
        "fun_fact": "Key Insight:",
        "conclusion_title": "CONCLUSION & KEY TAKEAWAYS",
        "conclusion_sub": "Core insights and future outlook",
        "file_read_ok": "📎 File extracted! Choose number of slides:",
        "file_err": "❌ Could not read file. Please send a valid .docx or .pdf document."
    },
    "🇷🇺 Русский": {
        "prompt_lang": "на русском языке",
        "ask_topic": "Выбран язык: 🇷🇺 *Русский*\n\nНапишите тему, длинный текст или отправьте **Word (.docx) / PDF** файл:",
        "choose_count": "📊 *Шаг 1: Выберите количество слайдов:*",
        "choose_purpose": "🎯 *Шаг 2: Выберите цель и глубину презентации:*",
        "ask_notes": "✍️ *Шаг 3: Есть ли особые пожелания или акценты?*\n\nНапишите уточнения (например: _«Больше цифр и реальных фактов»_) или нажмите **«⏭ Пропустить»**:",
        "skip_btn": "⏭ Пропустить",
        "making_outline": "🧠 Глубоко анализирую тему и создаю уникальный дизайн и план...",
        "outline_title": "📋 *План презентации:*\n\n{outline}\n\nПодтвердить и создать?",
        "btn_approve": "✅ Подтвердить и создать",
        "btn_regen": "🔄 Переделать план",
        "wait": "⏳ Подбираю HD-фотографии и собираю уникальный дизайн слайдов (25-45 сек)...",
        "done": "✅ Ваша уникальная презентация на тему «{topic}» готова!\n💡 *Совет:* Нажмите *F5* в PowerPoint для просмотра анимаций.",
        "pdf_caption": "📄 Удобная PDF-версия для телефона",
        "subtitle": "Создано с помощью ИИ",
        "key_facts": "Ключевые показатели",
        "famous_for": "Глубокий разбор",
        "fun_fact": "Важный факт:",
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


def get_purpose_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="🎓 Ilmiy / Batafsil tahlil", callback_data="purp_academic"),
            InlineKeyboardButton(text="💼 Biznes / Pitch Deck", callback_data="purp_business"),
        ],
        [
            InlineKeyboardButton(text="🎨 Kreativ / Vizual hikoya", callback_data="purp_creative"),
            InlineKeyboardButton(text="⚡ Zamonaviy / Ekspert", callback_data="purp_expert"),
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
    # Oxirgi ortiqcha vergullarni tozalash (trailing commas)
    text = re.sub(r",\s*([}\]])", r"\1", text)
    return json.loads(text)


def call_gemini_with_retry(prompt: str) -> str:
    """503 vaqtinchalik yuklama xatolarida kutib qayta urinadi va zaxira modelga o'tadi."""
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


def generate_outline(source_text: str, prompt_lang: str, slide_count: int, purpose: str, notes: str) -> dict:
    inner_count = max(4, slide_count - 2)
    prompt = f"""
    Asosiy mavzu yoki matn:
    \"\"\"{source_text[:6000]}\"\"\"

    Taqdimot maqsadi/uslubi: {purpose}
    Foydalanuvchining qo'shimcha talablari: {notes or "Standart chuqur yoritish"}

    Shu asosda {prompt_lang} {slide_count} ta slayddan iborat chuqur va mantiqiy taqdimot rejasini tuz.
    MUHIM: Javobni FAQAT yaroqli (valid) JSON formatida qaytar. Matn ichida qo'shtirnoq (") ishlatma, uning o'rniga yakka tirnoq (') ishlat.
    {{
        "short_topic": "Taqdimotning 2-4 so'zli qisqa nomi",
        "main_title": "ASOSIY MUQOVA SARLAVHASI",
        "subtitle": "Mazmunli va qiziqarli podzagolovok",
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
    raw = call_gemini_with_retry(prompt)
    return clean_json_response(raw)


def generate_full_presentation_data(source_text: str, outline_data: dict, prompt_lang: str, purpose: str, notes: str) -> dict:
    sections = outline_data.get("section_titles", [])
    entropy_seed = random.randint(10000, 99999)
    prompt = f"""
    Sen dunyo darajasidagi taqdimot dizayneri va tahlilchisan (Gamma AI kabi).
    Har bir taqdimot QOR PARCHASI kabi mutlaqo noyob bo'lishi shart — oldingi dizaynlarni aslo takrorlama!
    Noyoblik kodi (Entropy Seed): {entropy_seed}

    Asosiy mavzu/matn:
    \"\"\"{source_text[:8000]}\"\"\"
    Maqsad: {purpose}
    Qo'shimcha talablar: {notes or "Yo'q"}
    Tasdiqlangan reja sarlavhalari: {json.dumps(sections, ensure_ascii=False)}

    VAZIFA:
    1) Ushbu mavzuning ruhiyati va maqsadiga mos MUTLAQO YANGI ranglar palitrasi (RGB massivlar [R, G, B]), shrift juftligi va geometrik uslubni o'ylab top (to'q fonli yoki och fonli, issiq yoki sovuq — mavzuga qarab noodatiy tanla).
    2) Har bir slayd uchun sayoz emas, balki BOY, CHUQUR VA ANIQ MA'LUMOTLAR yoz ({prompt_lang}):
       - "summary": 3-4 ta mazmunli gapdan iborat batafsil tushuntirish (kamida 220-320 belgi).
       - "stats": 4 ta aniq raqamli yoki faktik ko'rsatkich.
       - "highlights": 4 ta kengaytirilgan muhim tezis (har biri 1-2 gapdan iborat batafsil fikr).
       - "fun_fact": Mavzuga oid chuqur ekspert xulosasi yoki kam ma'lum bo'lgan fakt.
       - "image_query_1" va "image_query_2": Wikimedia/Wikipedia bazasidan haqiqiy, aniq rasm topish uchun ingliz tilida 2-3 so'zli aniq qidiruv so'rovi (masalan: "Persian cat portrait", "Samarkand Registan architecture", "Artificial intelligence neural network").

    MUHIM QOIDA: Javobni FAQAT toza, yaroqli (valid) JSON formatida qaytar. JSON qiymatlari (matnlar) ichida ASLO ikkitalik qo'shtirnoq (") ishlatma, uning o'rniga yakka tirnoq (') yoki « » belgisini ishlat!
    {{
        "design_dna": {{
            "bg": [15, 23, 42],
            "card": [30, 41, 59],
            "card_alt": [38, 52, 74],
            "border": [56, 189, 248],
            "accent": [56, 189, 248],
            "accent_2": [244, 114, 182],
            "title": [255, 255, 255],
            "text": [226, 232, 240],
            "muted": [148, 163, 184],
            "fact_bg": [23, 37, 64],
            "title_font": "Georgia",
            "body_font": "Calibri",
            "corner_style": "rounded",
            "cover_variant": 2
        }},
        "main_title": "{outline_data.get('main_title', 'TAQDIMOT').replace('"', "'")}",
        "subtitle": "{outline_data.get('subtitle', '').replace('"', "'")}",
        "cover_image": "english 2-3 words keyword for main cover photo",
        "slides": [
            {{
                "badge": "01",
                "title": "Bo'lim sarlavhasi",
                "tagline": "Qisqa shior • Asosiy yo'nalish • Kalit so'z",
                "summary": "3-4 gapdan iborat batafsil, chuqur tahliliy matn.",
                "stats": [
                    {{"label": "Ko'rsatkich 1", "value": "Aniq qiymat 1"}},
                    {{"label": "Ko'rsatkich 2", "value": "Aniq qiymat 2"}},
                    {{"label": "Ko'rsatkich 3", "value": "Aniq qiymat 3"}},
                    {{"label": "Ko'rsatkich 4", "value": "Aniq qiymat 4"}}
                ],
                "highlights": [
                    "1-batafsil tahliliy fikr va uning sababi",
                    "2-batafsil tahliliy fikr va amaliy misoli",
                    "3-batafsil tahliliy fikr va natijasi",
                    "4-batafsil tahliliy fikr va xulosasi"
                ],
                "fun_fact": "Ushbu bo'limga oid chuqur fakt yoki ekspert izohi.",
                "image_query_1": "specific english noun phrase",
                "image_query_2": "different specific english noun phrase"
            }}
        ],
        "conclusion_cards": [
            {{"heading": "1-strategik xulosa", "text": "3 gapdan iborat batafsil yakuniy fikr"}},
            {{"heading": "2-strategik xulosa", "text": "3 gapdan iborat batafsil yakuniy fikr"}},
            {{"heading": "3-strategik xulosa", "text": "3 gapdan iborat batafsil yakuniy fikr"}}
        ],
        "final_quote": "Yakuniy chuqur va esda qolarli xulosa."
    }}
    Eslatma: "corner_style" quyidagilardan biri bo'lsin: "sharp" (0.0), "subtle" (0.02), "rounded" (0.06), "pill" (0.12).
    "cover_variant" 1, 2, 3 yoki 4 bo'lsin.
    "title_font" va "body_font" quyidagilardan har xil tanlansin: "Calibri", "Georgia", "Arial", "Trebuchet MS", "Verdana", "Segoe UI", "Times New Roman".
    """
    for _ in range(2):
        try:
            raw = call_gemini_with_retry(prompt)
            return clean_json_response(raw)
        except json.JSONDecodeError:
            time.sleep(1.5)
    raw = call_gemini_with_retry(prompt)
    return clean_json_response(raw)


def parse_rgb(val, fallback: tuple[int, int, int]) -> RGBColor:
    try:
        if isinstance(val, list) and len(val) >= 3:
            r = max(0, min(255, int(val[0])))
            g = max(0, min(255, int(val[1])))
            b = max(0, min(255, int(val[2])))
            return RGBColor(r, g, b)
    except Exception:
        pass
    return RGBColor(*fallback)


def build_snowflake_theme(dna: dict) -> dict:
    """Har bir taqdimot uchun noyob RGB palitra, shrift va geometriya yaratadi."""
    corner_map = {
        "sharp": 0.0,
        "subtle": 0.02,
        "rounded": 0.06,
        "pill": 0.12
    }
    c_style = dna.get("corner_style", random.choice(list(corner_map.keys())))
    return {
        "bg": parse_rgb(dna.get("bg"), (248, 250, 252)),
        "card": parse_rgb(dna.get("card"), (255, 255, 255)),
        "card_alt": parse_rgb(dna.get("card_alt"), (239, 246, 255)),
        "border": parse_rgb(dna.get("border"), (191, 219, 254)),
        "accent": parse_rgb(dna.get("accent"), (37, 99, 235)),
        "accent_2": parse_rgb(dna.get("accent_2"), (16, 185, 129)),
        "title": parse_rgb(dna.get("title"), (15, 23, 42)),
        "text": parse_rgb(dna.get("text"), (51, 65, 85)),
        "muted": parse_rgb(dna.get("muted"), (100, 116, 139)),
        "fact_bg": parse_rgb(dna.get("fact_bg"), (239, 246, 255)),
        "title_font": dna.get("title_font", random.choice(["Georgia", "Trebuchet MS", "Segoe UI", "Arial"])),
        "body_font": dna.get("body_font", random.choice(["Calibri", "Arial", "Verdana", "Segoe UI"])),
        "radius": corner_map.get(c_style, 0.04),
        "cover_variant": int(dna.get("cover_variant", random.randint(1, 4))),
    }


def add_slide_transition(slide, style: str = "fade"):
    transitions = {
        "fade": '<p:transition xmlns:p="[http://schemas.openxmlformats.org/presentationml/2006/main](http://schemas.openxmlformats.org/presentationml/2006/main)" spd="med"><p:fade/></p:transition>',
        "push": '<p:transition xmlns:p="[http://schemas.openxmlformats.org/presentationml/2006/main](http://schemas.openxmlformats.org/presentationml/2006/main)" spd="med"><p:push dir="r"/></p:transition>',
        "wipe": '<p:transition xmlns:p="[http://schemas.openxmlformats.org/presentationml/2006/main](http://schemas.openxmlformats.org/presentationml/2006/main)" spd="med"><p:wipe dir="d"/></p:transition>',
        "uncover": '<p:transition xmlns:p="[http://schemas.openxmlformats.org/presentationml/2006/main](http://schemas.openxmlformats.org/presentationml/2006/main)" spd="med"><p:uncover dir="l"/></p:transition>',
        "cover": '<p:transition xmlns:p="[http://schemas.openxmlformats.org/presentationml/2006/main](http://schemas.openxmlformats.org/presentationml/2006/main)" spd="med"><p:cover dir="u"/></p:transition>',
        "split": '<p:transition xmlns:p="[http://schemas.openxmlformats.org/presentationml/2006/main](http://schemas.openxmlformats.org/presentationml/2006/main)" spd="med"><p:split orient="vert" dir="out"/></p:transition>',
    }
    slide._element.append(parse_xml(transitions.get(style, transitions["fade"])))


def search_wikimedia_image(query: str) -> str | None:
    """Wikimedia Commons API orqali mavzuga aniq mos HD rasm URL manzilini topadi."""
    headers = {"User-Agent": "SlaydAIAgent/2.0 (Educational Presentation Bot)"}
    try:
        api_url = "[https://commons.wikimedia.org/w/api.php](https://commons.wikimedia.org/w/api.php)"
        params = {
            "action": "query",
            "format": "json",
            "generator": "search",
            "gsrsearch": f"filetype:bitmap {query}",
            "gsrnamespace": 6,
            "gsrlimit": 6,
            "prop": "imageinfo",
            "iiprop": "url|size",
            "iiurlwidth": 1280
        }
        resp = requests.get(api_url, params=params, headers=headers, timeout=8)
        if resp.status_code == 200:
            pages = resp.json().get("query", {}).get("pages", {})
            candidates = []
            for p in pages.values():
                ii = p.get("imageinfo", [{}])[0]
                w = ii.get("width", 0)
                h = ii.get("height", 0)
                thumb_url = ii.get("thumburl") or ii.get("url")
                if thumb_url and w >= 600 and h >= 400 and not thumb_url.lower().endswith((".svg", ".tif", ".tiff")):
                    candidates.append(thumb_url)
            if candidates:
                return random.choice(candidates[:3])
    except Exception:
        pass
    return None


def fetch_cropped_image(query: str, width_px: int, height_px: int, seed: int) -> io.BytesIO | None:
    headers = {"User-Agent": "SlaydAIAgent/2.0 (Educational Presentation Bot)"}
    urls = []

    wiki_url = search_wikimedia_image(query)
    if wiki_url:
        urls.append(wiki_url)

    encoded = urllib.parse.quote(query)
    urls.extend([
        f"[https://loremflickr.com/](https://loremflickr.com/){width_px}/{height_px}/{encoded}?lock={seed}",
        f"[https://picsum.photos/seed/](https://picsum.photos/seed/){seed}/{width_px}/{height_px}"
    ])

    for url in urls:
        try:
            resp = requests.get(url, headers=headers, timeout=10)
            if resp.status_code == 200 and len(resp.content) > 5000:
                img = Image.open(io.BytesIO(resp.content)).convert("RGB")
                target_ratio = width_px / height_px
                w, h = img.size
                current_ratio = w / h
                if current_ratio > target_ratio:
                    new_w = int(h * target_ratio)
                    left = (w - new_w) // 2
                    img = img.crop((left, 0, left + new_w, h))
                else:
                    new_h = int(w / target_ratio)
                    top = (h - new_h) // 2
                    img = img.crop((0, top, w, top + new_h))
                img = img.resize((width_px, height_px), Image.Resampling.LANCZOS)

                out = io.BytesIO()
                img.save(out, format="JPEG", quality=92)
                out.seek(0)
                return out
        except Exception:
            continue
    return None


def set_slide_bg(slide, color):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = color
    bg.line.fill.background()


def add_styled_card(slide, left, top, width, height, fill_color, border_color=None, border_pt=1, radius=0.04):
    shape_type = MSO_SHAPE.RECTANGLE if radius == 0.0 else MSO_SHAPE.ROUNDED_RECTANGLE
    shape = slide.shapes.add_shape(shape_type, left, top, width, height)
    if radius > 0.0:
        shape.adjustments[0] = radius
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, left, top, width, height, text, size=14, bold=False, color=RGBColor(30, 41, 59), align=PP_ALIGN.LEFT, font_name="Calibri"):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = align
    p.text = str(text)
    p.font.name = font_name
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = color
    return tf


def add_fun_fact_box(slide, left, top, width, height, label: str, fact_text: str, th: dict):
    add_styled_card(slide, left, top, width, height, th["fact_bg"], th["border"], 1, th["radius"])
    tb = slide.shapes.add_textbox(left + Inches(0.25), top + Inches(0.12), width - Inches(0.5), height - Inches(0.24))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r1 = p.add_run()
    r1.text = f"💡 {label} " if label else "✨ "
    r1.font.name = th["body_font"]
    r1.font.size = Pt(13)
    r1.font.bold = True
    r1.font.color.rgb = th["accent"]

    r2 = p.add_run()
    r2.text = fact_text
    r2.font.name = th["body_font"]
    r2.font.size = Pt(13)
    r2.font.color.rgb = th["text"]


def create_presentation(data: dict, filename: str, cfg: dict):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    th = build_snowflake_theme(data.get("design_dna", {}))
    rand_seed = random.randint(100, 9999)
    t_font = th["title_font"]
    b_font = th["body_font"]
    rad = th["radius"]

    # 1. MUQOVA SLAYDI (4 xil noyob variant)
    s0 = prs.slides.add_slide(blank)
    add_slide_transition(s0, "fade")
    cover_variant = th["cover_variant"]

    if cover_variant == 1:
        set_slide_bg(s0, th["bg"])
        cover_img = fetch_cropped_image(data.get("cover_image", "modern concept"), 800, 1000, seed=rand_seed)
        if cover_img:
            s0.shapes.add_picture(cover_img, Inches(7.933), 0, width=Inches(5.4), height=Inches(7.5))

        stripe = s0.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.75), Inches(1.8), Inches(0.14), Inches(3.8))
        stripe.fill.solid()
        stripe.fill.fore_color.rgb = th["accent"]
        stripe.line.fill.background()

        add_text(s0, Inches(1.15), Inches(1.85), Inches(6.3), Inches(2.3), data.get("main_title", "").upper(), size=36, bold=True, color=th["title"], align=PP_ALIGN.LEFT, font_name=t_font)
        add_text(s0, Inches(1.15), Inches(4.35), Inches(6.3), Inches(1.2), data.get("subtitle", cfg["subtitle"]), size=16, color=th["accent_2"], align=PP_ALIGN.LEFT, font_name=b_font)

    elif cover_variant == 2:
        cover_img = fetch_cropped_image(data.get("cover_image", "modern concept"), 1600, 900, seed=rand_seed)
        if cover_img:
            s0.shapes.add_picture(cover_img, 0, 0, width=prs.slide_width, height=prs.slide_height)
        else:
            set_slide_bg(s0, th["bg"])

        add_styled_card(s0, Inches(1.4), Inches(1.7), Inches(10.533), Inches(4.1), th["bg"], th["accent"], 2, rad)
        add_text(s0, Inches(1.8), Inches(2.15), Inches(9.733), Inches(2.0), data.get("main_title", "").upper(), size=38, bold=True, color=th["title"], align=PP_ALIGN.CENTER, font_name=t_font)
        add_text(s0, Inches(2.0), Inches(4.3), Inches(9.333), Inches(1.0), data.get("subtitle", cfg["subtitle"]), size=17, color=th["accent"], align=PP_ALIGN.CENTER, font_name=b_font)

    elif cover_variant == 3:
        set_slide_bg(s0, th["bg"])
        cover_img = fetch_cropped_image(data.get("cover_image", "modern concept"), 750, 950, seed=rand_seed)
        if cover_img:
            s0.shapes.add_picture(cover_img, Inches(0.6), Inches(0.6), width=Inches(5.3), height=Inches(6.3))

        add_styled_card(s0, Inches(6.2), Inches(0.6), Inches(6.533), Inches(6.3), th["card"], th["border"], 1.5, rad)
        bar = s0.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.7), Inches(1.4), Inches(1.8), Inches(0.1))
        bar.fill.solid()
        bar.fill.fore_color.rgb = th["accent_2"]
        bar.line.fill.background()

        add_text(s0, Inches(6.7), Inches(1.75), Inches(5.5), Inches(2.5), data.get("main_title", "").upper(), size=34, bold=True, color=th["title"], align=PP_ALIGN.LEFT, font_name=t_font)
        add_text(s0, Inches(6.7), Inches(4.45), Inches(5.5), Inches(1.3), data.get("subtitle", cfg["subtitle"]), size=16, color=th["accent"], align=PP_ALIGN.LEFT, font_name=b_font)

    else:
        set_slide_bg(s0, th["bg"])
        cover_img = fetch_cropped_image(data.get("cover_image", "modern concept"), 1600, 600, seed=rand_seed)
        if cover_img:
            s0.shapes.add_picture(cover_img, 0, 0, width=prs.slide_width, height=Inches(3.7))

        add_text(s0, Inches(1.0), Inches(4.05), Inches(11.333), Inches(1.7), data.get("main_title", "").upper(), size=38, bold=True, color=th["title"], align=PP_ALIGN.CENTER, font_name=t_font)
        add_text(s0, Inches(1.5), Inches(5.85), Inches(10.333), Inches(0.9), data.get("subtitle", cfg["subtitle"]), size=17, color=th["accent"], align=PP_ALIGN.CENTER, font_name=b_font)

    # 2. ICHKI SLAYDLAR (Har biri noyob kompozitsiya + chuqur matn)
    slides = data.get("slides", [])
    layout_pool = [0, 1, 2, 3, 4, 5]
    random.shuffle(layout_pool)
    transition_styles = ["push", "wipe", "uncover", "cover", "split", "fade"]

    for idx, item in enumerate(slides):
        slide = prs.slides.add_slide(blank)
        add_slide_transition(slide, transition_styles[(idx + rand_seed) % len(transition_styles)])
        layout_type = layout_pool[idx % len(layout_pool)]

        badge = f"{idx + 1:02d}"
        title = item.get("title", "")
        tagline = item.get("tagline", "")
        summary = item.get("summary", "")
        stats = item.get("stats", [])[:4]
        highlights = item.get("highlights", [])[:4]
        fun_fact = item.get("fun_fact", "")
        q1 = item.get("image_query_1", "architecture")
        q2 = item.get("image_query_2", "science")

        if layout_type == 0:
            set_slide_bg(slide, th["bg"])
            img = fetch_cropped_image(q1, 700, 1000, seed=rand_seed + idx + 1)
            if img:
                slide.shapes.add_picture(img, 0, 0, width=Inches(4.5), height=Inches(7.5))

            add_styled_card(slide, Inches(4.9), Inches(0.4), Inches(0.95), Inches(0.32), th["card_alt"], th["border"], 1, rad)
            add_text(slide, Inches(4.9), Inches(0.45), Inches(0.95), Inches(0.25), badge, size=11, bold=True, color=th["accent"], align=PP_ALIGN.CENTER, font_name=b_font)

            add_text(slide, Inches(4.9), Inches(0.8), Inches(7.8), Inches(0.65), title.upper(), size=25, bold=True, color=th["title"], font_name=t_font)
            add_text(slide, Inches(4.9), Inches(1.45), Inches(7.8), Inches(0.32), tagline, size=13, bold=True, color=th["accent_2"], font_name=b_font)
            add_text(slide, Inches(4.9), Inches(1.85), Inches(7.8), Inches(1.25), summary, size=13, color=th["text"], font_name=b_font)

            add_text(slide, Inches(4.9), Inches(3.2), Inches(3.5), Inches(0.35), cfg["key_facts"], size=15, bold=True, color=th["accent"], font_name=t_font)
            tf_left = add_text(slide, Inches(4.9), Inches(3.6), Inches(3.5), Inches(2.1), "", size=12, color=th["text"], font_name=b_font)
            for s_idx, st in enumerate(stats):
                p = tf_left.paragraphs[0] if s_idx == 0 else tf_left.add_paragraph()
                p.text = f"▪ {st.get('label')}: {st.get('value')}"
                p.font.name = b_font
                p.font.size = Pt(12)
                p.font.color.rgb = th["text"]
                p.space_after = Pt(7)

            add_text(slide, Inches(8.6), Inches(3.2), Inches(4.1), Inches(0.35), cfg["famous_for"], size=15, bold=True, color=th["accent"], font_name=t_font)
            add_styled_card(slide, Inches(8.6), Inches(3.6), Inches(4.1), Inches(2.05), th["card_alt"], th["border"], 1, rad)
            tf_right = add_text(slide, Inches(8.8), Inches(3.72), Inches(3.7), Inches(1.85), "", size=12, color=th["text"], font_name=b_font)
            for h_idx, hl in enumerate(highlights):
                p = tf_right.paragraphs[0] if h_idx == 0 else tf_right.add_paragraph()
                p.text = f"✓ {hl}"
                p.font.name = b_font
                p.font.size = Pt(12)
                p.font.color.rgb = th["text"]
                p.space_after = Pt(6)

            add_fun_fact_box(slide, Inches(4.9), Inches(5.85), Inches(7.8), Inches(1.15), cfg["fun_fact"], fun_fact, th)

        elif layout_type == 1:
            set_slide_bg(slide, th["bg"])
            add_styled_card(slide, Inches(0.6), Inches(0.4), Inches(0.95), Inches(0.32), th["card_alt"], th["border"], 1, rad)
            add_text(slide, Inches(0.6), Inches(0.45), Inches(0.95), Inches(0.25), badge, size=11, bold=True, color=th["accent"], align=PP_ALIGN.CENTER, font_name=b_font)

            add_text(slide, Inches(0.6), Inches(0.8), Inches(5.8), Inches(0.85), title, size=25, bold=True, color=th["title"], font_name=t_font)
            add_text(slide, Inches(0.6), Inches(1.7), Inches(5.8), Inches(0.32), tagline, size=13, bold=True, color=th["accent_2"], font_name=b_font)
            add_text(slide, Inches(0.6), Inches(2.1), Inches(5.8), Inches(1.65), summary, size=13, color=th["text"], font_name=b_font)

            add_fun_fact_box(slide, Inches(0.6), Inches(3.85), Inches(5.8), Inches(1.35), cfg["fun_fact"], fun_fact, th)

            img = fetch_cropped_image(q1, 900, 680, seed=rand_seed + idx + 11)
            if img:
                slide.shapes.add_picture(img, Inches(6.7), Inches(0.45), width=Inches(6.0), height=Inches(4.75))

            card_w = Inches(2.85)
            gap = Inches(0.24)
            for c_idx, st in enumerate(stats):
                c_left = Inches(0.6) + c_idx * (card_w + gap)
                add_styled_card(slide, c_left, Inches(5.45), card_w, Inches(1.55), th["card"], th["border"], 1, rad)
                add_text(slide, c_left + Inches(0.18), Inches(5.6), card_w - Inches(0.36), Inches(0.4), st.get("label", ""), size=12, bold=True, color=th["accent"], font_name=b_font)
                add_text(slide, c_left + Inches(0.18), Inches(6.08), card_w - Inches(0.36), Inches(0.75), st.get("value", ""), size=13, bold=True, color=th["text"], font_name=b_font)

        elif layout_type == 2:
            set_slide_bg(slide, th["bg"])
            img = fetch_cropped_image(q1, 520, 950, seed=rand_seed + idx + 21)
            if img:
                slide.shapes.add_picture(img, 0, 0, width=Inches(3.4), height=Inches(7.5))

            for c_idx, st in enumerate(stats):
                c_top = Inches(0.55) + c_idx * Inches(1.64)
                add_styled_card(slide, Inches(3.7), c_top, Inches(2.7), Inches(1.48), th["card"], th["border"], 1, rad)
                add_text(slide, Inches(3.88), c_top + Inches(0.15), Inches(2.34), Inches(0.4), st.get("label", ""), size=12, bold=True, color=th["accent"], font_name=b_font)
                add_text(slide, Inches(3.88), c_top + Inches(0.6), Inches(2.34), Inches(0.7), st.get("value", ""), size=13, bold=True, color=th["title"], font_name=b_font)

            add_styled_card(slide, Inches(6.7), Inches(0.55), Inches(0.95), Inches(0.32), th["card_alt"], th["border"], 1, rad)
            add_text(slide, Inches(6.7), Inches(0.6), Inches(0.95), Inches(0.25), badge, size=11, bold=True, color=th["accent"], align=PP_ALIGN.CENTER, font_name=b_font)

            add_text(slide, Inches(6.7), Inches(0.95), Inches(6.0), Inches(0.65), title.upper(), size=24, bold=True, color=th["title"], font_name=t_font)
            add_text(slide, Inches(6.7), Inches(1.62), Inches(6.0), Inches(0.3), tagline, size=13, bold=True, color=th["accent_2"], font_name=b_font)
            add_text(slide, Inches(6.7), Inches(2.0), Inches(6.0), Inches(1.25), summary, size=13, color=th["text"], font_name=b_font)

            add_styled_card(slide, Inches(6.7), Inches(3.4), Inches(6.0), Inches(2.15), th["card_alt"], th["border"], 1, rad)
            tf_hl = add_text(slide, Inches(6.95), Inches(3.52), Inches(5.5), Inches(1.9), "", size=12, color=th["text"], font_name=b_font)
            for h_idx, hl in enumerate(highlights):
                p = tf_hl.paragraphs[0] if h_idx == 0 else tf_hl.add_paragraph()
                p.text = f"✓  {hl}"
                p.font.name = b_font
                p.font.size = Pt(12)
                p.font.color.rgb = th["text"]
                p.space_after = Pt(6)

            add_fun_fact_box(slide, Inches(6.7), Inches(5.75), Inches(6.0), Inches(1.2), cfg["fun_fact"], fun_fact, th)

        elif layout_type == 3:
            set_slide_bg(slide, th["bg"])
            img1 = fetch_cropped_image(q1, 850, 460, seed=rand_seed + idx + 31)
            img2 = fetch_cropped_image(q2, 850, 460, seed=rand_seed + idx + 41)
            if img1:
                slide.shapes.add_picture(img1, Inches(0.65), Inches(0.45), width=Inches(5.85), height=Inches(2.75))
            if img2:
                slide.shapes.add_picture(img2, Inches(6.8), Inches(0.45), width=Inches(5.85), height=Inches(2.75))

            add_text(slide, Inches(0.65), Inches(3.38), Inches(6.0), Inches(0.5), title.upper(), size=23, bold=True, color=th["title"], font_name=t_font)
            add_text(slide, Inches(0.65), Inches(3.88), Inches(6.0), Inches(0.3), tagline, size=12, bold=True, color=th["accent_2"], font_name=b_font)
            add_text(slide, Inches(0.65), Inches(4.25), Inches(6.0), Inches(1.45), summary, size=13, color=th["text"], font_name=b_font)

            add_text(slide, Inches(6.85), Inches(3.38), Inches(5.8), Inches(0.4), cfg["famous_for"], size=16, bold=True, color=th["accent"], font_name=t_font)
            tf_st = add_text(slide, Inches(6.85), Inches(3.85), Inches(5.8), Inches(1.85), "", size=12, color=th["text"], font_name=b_font)
            for h_idx, hl in enumerate(highlights):
                p = tf_st.paragraphs[0] if h_idx == 0 else tf_st.add_paragraph()
                p.text = f"✓ {hl}"
                p.font.name = b_font
                p.font.size = Pt(12)
                p.font.color.rgb = th["text"]
                p.space_after = Pt(6)

            add_fun_fact_box(slide, Inches(0.65), Inches(5.9), Inches(12.0), Inches(1.1), cfg["fun_fact"], fun_fact, th)

        elif layout_type == 4:
            bg_img = fetch_cropped_image(q1, 1600, 900, seed=rand_seed + idx + 51)
            if bg_img:
                slide.shapes.add_picture(bg_img, 0, 0, width=prs.slide_width, height=prs.slide_height)
            else:
                set_slide_bg(slide, th["bg"])

            card_left = Inches(0.6) if idx % 2 == 0 else Inches(6.4)
            inner_left = card_left + Inches(0.35)

            add_styled_card(slide, card_left, Inches(0.4), Inches(6.3), Inches(6.7), th["bg"], th["accent"], 1.5, rad)
            add_styled_card(slide, inner_left, Inches(0.68), Inches(0.95), Inches(0.32), th["card_alt"], th["border"], 1, rad)
            add_text(slide, inner_left, Inches(0.73), Inches(0.95), Inches(0.25), badge, size=11, bold=True, color=th["accent"], align=PP_ALIGN.CENTER, font_name=b_font)

            add_text(slide, inner_left, Inches(1.08), Inches(5.6), Inches(0.6), title.upper(), size=24, bold=True, color=th["title"], font_name=t_font)
            add_text(slide, inner_left, Inches(1.68), Inches(5.6), Inches(0.32), tagline, size=12, bold=True, color=th["accent_2"], font_name=b_font)
            add_text(slide, inner_left, Inches(2.08), Inches(5.6), Inches(1.3), summary, size=13, color=th["text"], font_name=b_font)

            stat_line = "  |  ".join([f"{s.get('label')}: {s.get('value')}" for s in stats[:2]])
            add_text(slide, inner_left, Inches(3.45), Inches(5.6), Inches(0.35), stat_line, size=12, bold=True, color=th["accent"], font_name=b_font)

            tf_dk = add_text(slide, inner_left, Inches(3.9), Inches(5.6), Inches(1.7), "", size=12, color=th["text"], font_name=b_font)
            for h_idx, hl in enumerate(highlights[:3]):
                p = tf_dk.paragraphs[0] if h_idx == 0 else tf_dk.add_paragraph()
                p.text = f"✓  {hl}"
                p.font.name = b_font
                p.font.size = Pt(12)
                p.font.color.rgb = th["text"]
                p.space_after = Pt(6)

            add_fun_fact_box(slide, inner_left, Inches(5.7), Inches(5.6), Inches(1.15), cfg["fun_fact"], fun_fact, th)

        else:
            set_slide_bg(slide, th["bg"])
            add_text(slide, Inches(0.65), Inches(0.45), Inches(8.0), Inches(0.6), f"{badge} • {title.upper()}", size=24, bold=True, color=th["title"], font_name=t_font)
            add_text(slide, Inches(0.65), Inches(1.08), Inches(8.0), Inches(0.32), tagline, size=13, bold=True, color=th["accent_2"], font_name=b_font)
            add_text(slide, Inches(0.65), Inches(1.5), Inches(7.8), Inches(1.3), summary, size=13, color=th["text"], font_name=b_font)

            img = fetch_cropped_image(q1, 650, 900, seed=rand_seed + idx + 61)
            if img:
                slide.shapes.add_picture(img, Inches(8.75), Inches(0.45), width=Inches(3.95), height=Inches(5.15))

            for h_idx, hl in enumerate(highlights):
                col = h_idx % 2
                row = h_idx // 2
                c_l = Inches(0.65) + col * Inches(3.95)
                c_t = Inches(2.95) + row * Inches(1.38)
                add_styled_card(slide, c_l, c_t, Inches(3.75), Inches(1.22), th["card"], th["border"], 1, rad)
                add_text(slide, c_l + Inches(0.18), c_t + Inches(0.15), Inches(3.4), Inches(0.95), f"▪ {hl}", size=12, color=th["text"], font_name=b_font)

            add_fun_fact_box(slide, Inches(0.65), Inches(5.85), Inches(12.05), Inches(1.15), cfg["fun_fact"], fun_fact, th)

    # 3. OXIRGI XULOSA SLAYDI
    s_end = prs.slides.add_slide(blank)
    add_slide_transition(s_end, "fade")
    set_slide_bg(s_end, th["bg"])

    add_text(s_end, Inches(1.0), Inches(0.95), Inches(11.333), Inches(0.75), cfg["conclusion_title"], size=32, bold=True, color=th["accent"], align=PP_ALIGN.CENTER, font_name=t_font)
    add_text(s_end, Inches(1.0), Inches(1.8), Inches(11.333), Inches(0.4), cfg["conclusion_sub"], size=15, color=th["muted"], align=PP_ALIGN.CENTER, font_name=b_font)

    c_cards = data.get("conclusion_cards", [])[:3]
    col_w = Inches(3.55)
    col_gap = Inches(0.4)
    for idx, card_info in enumerate(c_cards):
        left = Inches(0.92) + idx * (col_w + col_gap)
        add_styled_card(s_end, left, Inches(2.5), col_w, Inches(2.6), th["card"], th["border"], 1.2, rad)
        add_text(s_end, left + Inches(0.22), Inches(2.7), col_w - Inches(0.44), Inches(0.5), card_info.get("heading", ""), size=17, bold=True, color=th["accent"], font_name=t_font)
        add_text(s_end, left + Inches(0.22), Inches(3.3), col_w - Inches(0.44), Inches(1.65), card_info.get("text", ""), size=13, color=th["text"], font_name=b_font)

    add_fun_fact_box(s_end, Inches(0.92), Inches(5.4), Inches(11.45), Inches(1.05), "", data.get("final_quote", ""), th)
    prs.save(filename)


def try_convert_to_pdf(pptx_path: str) -> str | None:
    """Agar tizimda LibreOffice o'rnatilgan bo'lsa, .pptx ni bepul PDF ga aylantiradi."""
    out_dir = os.path.dirname(os.path.abspath(pptx_path))
    pdf_path = os.path.splitext(pptx_path)[0] + ".pdf"
    for cmd in ["soffice", "libreoffice", r"C:\Program Files\LibreOffice\program\soffice.exe"]:
        try:
            subprocess.run(
                [cmd, "--headless", "--convert-to", "pdf", "--outdir", out_dir, pptx_path],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=30,
                check=True,
            )
            if os.path.exists(pdf_path):
                return pdf_path
        except Exception:
            continue
    return None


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
    user_sessions[uid]["step"] = "purpose"
    await call.message.edit_text(cfg["choose_purpose"], parse_mode="Markdown", reply_markup=get_purpose_keyboard())


@dp.callback_query(F.data.startswith("purp_"))
async def purpose_callback(call: types.CallbackQuery):
    uid = call.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    if uid not in user_sessions:
        await call.answer("Avval mavzu yozing!", show_alert=True)
        return

    purpose_map = {
        "purp_academic": "Ilmiy, akademik va chuqur faktlarga asoslangan tahlil",
        "purp_business": "Biznes, strategiya, raqamlar va natijaga yo'naltirilgan taqdimot",
        "purp_creative": "Kreativ, vizual hikoya va ilhomlantiruvchi uslub",
        "purp_expert": "Zamonaviy ekspert sharhi va amaliy misollar"
    }
    user_sessions[uid]["purpose"] = purpose_map.get(call.data, "Zamonaviy ekspert sharhi")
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
            session.get("purpose", "Zamonaviy ekspert sharhi"),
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
        full_data = await asyncio.to_thread(
            generate_full_presentation_data,
            session["source_text"],
            session["outline"],
            cfg["prompt_lang"],
            session.get("purpose", "Zamonaviy ekspert sharhi"),
            session.get("notes", "")
        )
        await asyncio.to_thread(create_presentation, full_data, pptx_path, cfg)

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
