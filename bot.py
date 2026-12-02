import os
import io
import json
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

# Serverda muhit o'zgaruvchilaridan (ENV) oladi, bo'lmasa standart qiymatni ishlatadi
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
        "choose_count": "📊 *Slaydlar sonini tanlang:*",
        "choose_theme": "🎨 *Dizayn uslubini tanlang:*",
        "making_outline": "🧠 Mavzu tahlil qilinib, slaydlar rejasi tuzilmoqda...",
        "outline_title": "📋 *Taqdimot rejasi:*\n\n{outline}\n\nTasdiqlaysizmi?",
        "btn_approve": "✅ Tasdiqlash va yaratish",
        "btn_regen": "🔄 Rejani qayta tuzish",
        "wait": "⏳ Rasmlar yuklanmoqda va premium taqdimot tayyorlanmoqda (20-35 soniya)...",
        "done": "✅ \"{topic}\" mavzusidagi taqdimotingiz tayyor!\n💡 *Maslahat:* PowerPoint'da ochib *F5* bossangiz, barcha animatsiyalar ishlaydi.",
        "pdf_caption": "📄 Telefon uchun qulay PDF ko'rinishi",
        "subtitle": "Sun'iy intellekt yordamida yaratildi",
        "key_facts": "Asosiy faktlar",
        "famous_for": "Muhim jihatlar",
        "fun_fact": "Qiziqarli fakt:",
        "conclusion_title": "XULOSA VA YAKUNIY FIKRLAR",
        "conclusion_sub": "Asosiy xulosalar va kelajak istiqbollari",
        "file_read_ok": "📎 Fayl o'qildi! Endi slaydlar sonini tanlang:",
        "file_err": "❌ Faylni o'qib bo'lmadi. Iltimos, matnli .docx yoki .pdf yuboring."
    },
    "🇬🇧 English": {
        "prompt_lang": "in English",
        "ask_topic": "Language selected: 🇬🇧 *English*\n\nSend me a topic, long text, or upload a **Word (.docx) / PDF** file:",
        "choose_count": "📊 *Choose number of slides:*",
        "choose_theme": "🎨 *Choose a design theme:*",
        "making_outline": "🧠 Analyzing topic and generating slide outline...",
        "outline_title": "📋 *Presentation Outline:*\n\n{outline}\n\nApprove and generate?",
        "btn_approve": "✅ Approve & Generate",
        "btn_regen": "🔄 Regenerate Outline",
        "wait": "⏳ Fetching visuals and building your presentation (20-35 sec)...",
        "done": "✅ Your presentation on \"{topic}\" is ready!\n💡 *Tip:* Press *F5* in PowerPoint to view slide transitions.",
        "pdf_caption": "📄 Mobile-friendly PDF version",
        "subtitle": "Created with AI",
        "key_facts": "Key Facts",
        "famous_for": "Highlights",
        "fun_fact": "Fun Fact:",
        "conclusion_title": "CONCLUSION & KEY TAKEAWAYS",
        "conclusion_sub": "Core insights and future outlook",
        "file_read_ok": "📎 File extracted! Choose number of slides:",
        "file_err": "❌ Could not read file. Please send a valid .docx or .pdf document."
    },
    "🇷🇺 Русский": {
        "prompt_lang": "на русском языке",
        "ask_topic": "Выбран язык: 🇷🇺 *Русский*\n\nНапишите тему, длинный текст или отправьте **Word (.docx) / PDF** файл:",
        "choose_count": "📊 *Выберите количество слайдов:*",
        "choose_theme": "🎨 *Выберите стиль дизайна:*",
        "making_outline": "🧠 Анализирую тему и составляю план слайдов...",
        "outline_title": "📋 *План презентации:*\n\n{outline}\n\nПодтвердить и создать?",
        "btn_approve": "✅ Подтвердить и создать",
        "btn_regen": "🔄 Переделать план",
        "wait": "⏳ Загружаю картинки и оформляю слайды (20-35 сек)...",
        "done": "✅ Ваша презентация на тему «{topic}» готова!\n💡 *Совет:* Нажмите *F5* в PowerPoint для просмотра анимаций.",
        "pdf_caption": "📄 Удобная PDF-версия для телефона",
        "subtitle": "Создано с помощью ИИ",
        "key_facts": "Ключевые факты",
        "famous_for": "Главные особенности",
        "fun_fact": "Интересный факт:",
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

THEMES = {
    "cyber_dark": {
        "bg": RGBColor(11, 15, 25),
        "card": RGBColor(20, 28, 46),
        "card_alt": RGBColor(30, 41, 59),
        "border": RGBColor(56, 189, 248),
        "accent": RGBColor(56, 189, 248),
        "title": RGBColor(255, 255, 255),
        "text": RGBColor(226, 232, 240),
        "muted": RGBColor(148, 163, 184),
        "fact_bg": RGBColor(24, 35, 58),
    },
    "emerald_nature": {
        "bg": RGBColor(247, 252, 249),
        "card": RGBColor(255, 255, 255),
        "card_alt": RGBColor(236, 253, 245),
        "border": RGBColor(167, 243, 208),
        "accent": RGBColor(5, 150, 105),
        "title": RGBColor(6, 78, 59),
        "text": RGBColor(30, 41, 59),
        "muted": RGBColor(100, 116, 139),
        "fact_bg": RGBColor(236, 253, 245),
    },
    "royal_corporate": {
        "bg": RGBColor(248, 250, 252),
        "card": RGBColor(255, 255, 255),
        "card_alt": RGBColor(239, 246, 255),
        "border": RGBColor(191, 219, 254),
        "accent": RGBColor(37, 99, 235),
        "title": RGBColor(15, 23, 42),
        "text": RGBColor(51, 65, 85),
        "muted": RGBColor(100, 116, 139),
        "fact_bg": RGBColor(239, 246, 255),
    },
    "warm_heritage": {
        "bg": RGBColor(253, 251, 247),
        "card": RGBColor(255, 255, 255),
        "card_alt": RGBColor(245, 240, 230),
        "border": RGBColor(238, 224, 185),
        "accent": RGBColor(180, 120, 35),
        "title": RGBColor(28, 25, 23),
        "text": RGBColor(68, 64, 60),
        "muted": RGBColor(120, 113, 108),
        "fact_bg": RGBColor(254, 249, 235),
    },
    "creative_sunset": {
        "bg": RGBColor(24, 16, 36),
        "card": RGBColor(38, 24, 56),
        "card_alt": RGBColor(52, 32, 74),
        "border": RGBColor(244, 114, 182),
        "accent": RGBColor(251, 146, 60),
        "title": RGBColor(255, 255, 255),
        "text": RGBColor(243, 232, 255),
        "muted": RGBColor(192, 132, 252),
        "fact_bg": RGBColor(49, 30, 72),
    }
}


def get_count_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [
            InlineKeyboardButton(text="5 slayd", callback_data="cnt_5"),
            InlineKeyboardButton(text="8 slayd", callback_data="cnt_8"),
            InlineKeyboardButton(text="12 slayd", callback_data="cnt_12"),
            InlineKeyboardButton(text="15 slayd", callback_data="cnt_15"),
        ]
    ])


def get_theme_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="🤖 AI mavzuga mos tanlasin", callback_data="thm_auto")],
        [
            InlineKeyboardButton(text="🌑 Cyber Dark", callback_data="thm_cyber_dark"),
            InlineKeyboardButton(text="🌿 Nature", callback_data="thm_emerald_nature"),
        ],
        [
            InlineKeyboardButton(text="💼 Corporate", callback_data="thm_royal_corporate"),
            InlineKeyboardButton(text="🏛 Heritage", callback_data="thm_warm_heritage"),
        ],
        [InlineKeyboardButton(text="🌅 Creative Sunset", callback_data="thm_creative_sunset")],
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
    return "\n".join(text_parts)[:12000]


def clean_json_response(raw_text: str) -> dict | list:
    text = raw_text.strip()
    if text.startswith("```json"):
        text = text[7:-3].strip()
    elif text.startswith("```"):
        text = text[3:-3].strip()
    return json.loads(text)


def generate_outline(source_text: str, prompt_lang: str, slide_count: int) -> dict:
    inner_count = max(3, slide_count - 2)
    prompt = f"""
    Asosiy mavzu yoki matn:
    \"\"\"{source_text[:6000]}\"\"\"

    Shu asosda {prompt_lang} {slide_count} ta slayddan iborat taqdimot rejasini (sarlavhalarini) tuz.
    Javobni FAQAT quyidagi JSON formatida qaytar:
    {{
        "short_topic": "Taqdimotning 2-4 so'zli qisqa nomi",
        "main_title": "ASOSIY MUQOVA SARLAVHASI",
        "subtitle": "Qisqa podzagolovok",
        "section_titles": [
            "1-bo'lim sarlavhasi",
            "2-bo'lim sarlavhasi"
        ]
    }}
    Eslatma: "section_titles" ro'yxatida aynan {inner_count} ta sarlavha bo'lsin.
    """
    interaction = client.interactions.create(
        model="gemini-3.5-flash-lite",
        input=prompt,
    )
    return clean_json_response(interaction.output_text)


def generate_full_presentation_data(source_text: str, outline_data: dict, prompt_lang: str, chosen_theme: str) -> dict:
    sections = outline_data.get("section_titles", [])
    prompt = f"""
    Asosiy mavzu/matn:
    \"\"\"{source_text[:8000]}\"\"\"

    Tasdiqlangan reja sarlavhalari: {json.dumps(sections, ensure_ascii=False)}
    1) Agar chosen_theme == "auto" bo'lsa, mavzuga mos bitta dizayn tanla: "cyber_dark", "emerald_nature", "royal_corporate", "warm_heritage" yoki "creative_sunset". Aks holda "{chosen_theme}" ni qaytar.
    2) Har bir tasdiqlangan sarlavha uchun {prompt_lang} batafsil va sifatli slayd ma'lumotlarini tuz.
    Javobni FAQAT quyidagi JSON formatida qaytar:
    {{
        "theme": "tanlangan_theme",
        "main_title": "{outline_data.get('main_title', 'TAQDIMOT')}",
        "subtitle": "{outline_data.get('subtitle', '')}",
        "cover_image": "english 2-3 words keyword for cover photo",
        "slides": [
            {{
                "badge": "01",
                "title": "Bo'lim sarlavhasi",
                "tagline": "Qisqa shior • Kalit so'z 1 • Kalit so'z 2",
                "summary": "2 gapdan iborat aniq va mazmunli tavsif.",
                "stats": [
                    {{"label": "Ko'rsatkich 1", "value": "Qiymat 1"}},
                    {{"label": "Ko'rsatkich 2", "value": "Qiymat 2"}},
                    {{"label": "Ko'rsatkich 3", "value": "Qiymat 3"}},
                    {{"label": "Ko'rsatkich 4", "value": "Qiymat 4"}}
                ],
                "highlights": ["1-muhim jihat", "2-muhim jihat", "3-muhim jihat", "4-muhim jihat"],
                "fun_fact": "Ushbu bo'limga oid 1 ta qiziqarli fakt.",
                "image_query_1": "english 2-3 words photo search query",
                "image_query_2": "different english 2-3 words photo search query"
            }}
        ],
        "conclusion_cards": [
            {{"heading": "1-ustun sarlavhasi", "text": "2 gaplik qisqa xulosa"}},
            {{"heading": "2-ustun sarlavhasi", "text": "2 gaplik qisqa xulosa"}},
            {{"heading": "3-ustun sarlavhasi", "text": "2 gaplik qisqa xulosa"}}
        ],
        "final_quote": "Yakuniy ilhomlantiruvchi fikr yoki xulosa."
    }}
    """
    interaction = client.interactions.create(
        model="gemini-3.5-flash-lite",
        input=prompt,
    )
    return clean_json_response(interaction.output_text)


def add_slide_transition(slide, style: str = "fade"):
    transitions = {
        "fade": '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med"><p:fade/></p:transition>',
        "push": '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med"><p:push dir="r"/></p:transition>',
        "wipe": '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med"><p:wipe dir="d"/></p:transition>',
        "uncover": '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med"><p:uncover dir="l"/></p:transition>',
        "cover": '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med"><p:cover dir="u"/></p:transition>',
        "split": '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med"><p:split orient="vert" dir="out"/></p:transition>',
    }
    slide._element.append(parse_xml(transitions.get(style, transitions["fade"])))


def fetch_cropped_image(query: str, width_px: int, height_px: int, seed: int) -> io.BytesIO | None:
    headers = {"User-Agent": "Mozilla/5.0"}
    encoded = urllib.parse.quote(query)
    urls = [
        f"https://loremflickr.com/{width_px}/{height_px}/{encoded}?lock={seed}",
        f"https://picsum.photos/seed/{seed}/{width_px}/{height_px}"
    ]
    for url in urls:
        try:
            resp = requests.get(url, headers=headers, timeout=10)
            if resp.status_code == 200 and len(resp.content) > 4000:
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
                img.save(out, format="JPEG", quality=88)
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


def add_rounded_card(slide, left, top, width, height, fill_color, border_color=None, border_pt=1):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.adjustments[0] = 0.04
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    return shape


def add_text(slide, left, top, width, height, text, size=14, bold=False, color=RGBColor(30, 41, 59), align=PP_ALIGN.LEFT):
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = align
    p.text = str(text)
    p.font.name = "Calibri"
    p.font.size = Pt(size)
    p.font.bold = bold
    p.font.color.rgb = color
    return tf


def add_fun_fact_box(slide, left, top, width, height, label: str, fact_text: str, th: dict):
    add_rounded_card(slide, left, top, width, height, th["fact_bg"], th["border"], 1)
    tb = slide.shapes.add_textbox(left + Inches(0.25), top + Inches(0.15), width - Inches(0.5), height - Inches(0.3))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r1 = p.add_run()
    r1.text = f"💡 {label} " if label else "✨ "
    r1.font.name = "Calibri"
    r1.font.size = Pt(14)
    r1.font.bold = True
    r1.font.color.rgb = th["accent"]

    r2 = p.add_run()
    r2.text = fact_text
    r2.font.name = "Calibri"
    r2.font.size = Pt(14)
    r2.font.color.rgb = th["text"]


def create_presentation(data: dict, filename: str, cfg: dict, forced_theme: str = "auto"):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    theme_key = forced_theme if forced_theme in THEMES else data.get("theme", "royal_corporate")
    if theme_key not in THEMES:
        theme_key = random.choice(list(THEMES.keys()))
    th = THEMES[theme_key]
    rand_seed = random.randint(100, 900)

    # 1. MUQOVA SLAYDI
    s0 = prs.slides.add_slide(blank)
    add_slide_transition(s0, "fade")
    cover_style = random.choice(["split_right", "full_hero"])

    if cover_style == "split_right":
        set_slide_bg(s0, th["bg"])
        cover_img = fetch_cropped_image(data.get("cover_image", "modern concept"), 700, 900, seed=rand_seed)
        if cover_img:
            s0.shapes.add_picture(cover_img, Inches(8.133), 0, width=Inches(5.2), height=Inches(7.5))

        bar = s0.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.4), Inches(1.8), Inches(1.6), Inches(0.08))
        bar.fill.solid()
        bar.fill.fore_color.rgb = th["accent"]
        bar.line.fill.background()

        add_text(s0, Inches(0.8), Inches(2.1), Inches(6.8), Inches(2.1), data.get("main_title", "").upper(), size=38, bold=True, color=th["title"], align=PP_ALIGN.CENTER)
        add_text(s0, Inches(0.9), Inches(4.3), Inches(6.6), Inches(1.0), data.get("subtitle", cfg["subtitle"]), size=16, color=th["accent"], align=PP_ALIGN.CENTER)
    else:
        cover_img = fetch_cropped_image(data.get("cover_image", "modern concept"), 1600, 900, seed=rand_seed)
        if cover_img:
            s0.shapes.add_picture(cover_img, 0, 0, width=prs.slide_width, height=prs.slide_height)
        else:
            set_slide_bg(s0, th["bg"])

        add_rounded_card(s0, Inches(1.5), Inches(1.8), Inches(10.333), Inches(3.9), th["bg"], th["accent"], 2)
        add_text(s0, Inches(1.9), Inches(2.25), Inches(9.533), Inches(1.8), data.get("main_title", "").upper(), size=40, bold=True, color=th["title"], align=PP_ALIGN.CENTER)
        add_text(s0, Inches(2.1), Inches(4.2), Inches(9.133), Inches(0.9), data.get("subtitle", cfg["subtitle"]), size=18, color=th["accent"], align=PP_ALIGN.CENTER)

    # 2. ICHKI SLAYDLAR
    slides = data.get("slides", [])
    layout_pool = [0, 1, 2, 3, 4]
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
        q2 = item.get("image_query_2", "abstract")

        if layout_type == 0:
            set_slide_bg(slide, th["bg"])
            img = fetch_cropped_image(q1, 680, 900, seed=rand_seed + idx + 1)
            if img:
                slide.shapes.add_picture(img, 0, 0, width=Inches(4.8), height=Inches(7.5))

            add_rounded_card(slide, Inches(5.3), Inches(0.45), Inches(1.0), Inches(0.32), th["card_alt"], th["border"])
            add_text(slide, Inches(5.3), Inches(0.5), Inches(1.0), Inches(0.25), badge, size=11, bold=True, color=th["accent"], align=PP_ALIGN.CENTER)

            add_text(slide, Inches(5.3), Inches(0.85), Inches(7.4), Inches(0.65), title.upper(), size=28, bold=True, color=th["title"])
            add_text(slide, Inches(5.3), Inches(1.5), Inches(7.4), Inches(0.35), tagline, size=14, bold=True, color=th["accent"])
            add_text(slide, Inches(5.3), Inches(1.95), Inches(7.4), Inches(1.1), summary, size=14, color=th["text"])

            add_text(slide, Inches(5.3), Inches(3.25), Inches(3.4), Inches(0.4), cfg["key_facts"], size=16, bold=True, color=th["accent"])
            tf_left = add_text(slide, Inches(5.3), Inches(3.7), Inches(3.4), Inches(2.0), "", size=13, color=th["text"])
            for s_idx, st in enumerate(stats):
                p = tf_left.paragraphs[0] if s_idx == 0 else tf_left.add_paragraph()
                p.text = f"• {st.get('label')}: {st.get('value')}"
                p.font.name = "Calibri"
                p.font.size = Pt(13)
                p.font.color.rgb = th["text"]
                p.space_after = Pt(8)

            add_text(slide, Inches(8.9), Inches(3.25), Inches(3.8), Inches(0.4), cfg["famous_for"], size=16, bold=True, color=th["accent"])
            add_rounded_card(slide, Inches(8.9), Inches(3.7), Inches(3.8), Inches(1.9), th["card_alt"], th["border"])
            tf_right = add_text(slide, Inches(9.1), Inches(3.85), Inches(3.4), Inches(1.6), "", size=13, color=th["text"])
            for h_idx, hl in enumerate(highlights):
                p = tf_right.paragraphs[0] if h_idx == 0 else tf_right.add_paragraph()
                p.text = f"✓ {hl}"
                p.font.name = "Calibri"
                p.font.size = Pt(13)
                p.font.color.rgb = th["text"]
                p.space_after = Pt(8)

            add_fun_fact_box(slide, Inches(5.3), Inches(5.85), Inches(7.4), Inches(1.1), cfg["fun_fact"], fun_fact, th)

        elif layout_type == 1:
            set_slide_bg(slide, th["bg"])
            add_rounded_card(slide, Inches(0.6), Inches(0.45), Inches(1.0), Inches(0.32), th["card_alt"], th["border"])
            add_text(slide, Inches(0.6), Inches(0.5), Inches(1.0), Inches(0.25), badge, size=11, bold=True, color=th["accent"], align=PP_ALIGN.CENTER)

            add_text(slide, Inches(0.6), Inches(0.85), Inches(5.8), Inches(0.9), title, size=28, bold=True, color=th["title"])
            add_text(slide, Inches(0.6), Inches(1.8), Inches(5.8), Inches(0.35), tagline, size=14, bold=True, color=th["accent"])
            add_text(slide, Inches(0.6), Inches(2.25), Inches(5.8), Inches(1.4), summary, size=14, color=th["text"])

            add_fun_fact_box(slide, Inches(0.6), Inches(3.8), Inches(5.8), Inches(1.35), cfg["fun_fact"], fun_fact, th)

            img = fetch_cropped_image(q1, 900, 650, seed=rand_seed + idx + 11)
            if img:
                slide.shapes.add_picture(img, Inches(6.7), Inches(0.5), width=Inches(6.0), height=Inches(4.65))

            card_w = Inches(2.85)
            gap = Inches(0.24)
            for c_idx, st in enumerate(stats):
                c_left = Inches(0.6) + c_idx * (card_w + gap)
                add_rounded_card(slide, c_left, Inches(5.45), card_w, Inches(1.5), th["card"], th["border"])
                add_text(slide, c_left + Inches(0.2), Inches(5.65), card_w - Inches(0.4), Inches(0.35), st.get("label", ""), size=14, bold=True, color=th["accent"])
                add_text(slide, c_left + Inches(0.2), Inches(6.15), card_w - Inches(0.4), Inches(0.5), st.get("value", ""), size=14, color=th["text"])

        elif layout_type == 2:
            set_slide_bg(slide, th["bg"])
            img = fetch_cropped_image(q1, 520, 900, seed=rand_seed + idx + 21)
            if img:
                slide.shapes.add_picture(img, 0, 0, width=Inches(3.6), height=Inches(7.5))

            for c_idx, st in enumerate(stats):
                c_top = Inches(0.6) + c_idx * Inches(1.62)
                add_rounded_card(slide, Inches(3.9), c_top, Inches(2.6), Inches(1.45), th["card"], th["border"])
                add_text(slide, Inches(4.1), c_top + Inches(0.2), Inches(2.2), Inches(0.35), st.get("label", ""), size=13, bold=True, color=th["accent"])
                add_text(slide, Inches(4.1), c_top + Inches(0.65), Inches(2.2), Inches(0.55), st.get("value", ""), size=14, bold=True, color=th["title"])

            add_rounded_card(slide, Inches(6.8), Inches(0.6), Inches(1.0), Inches(0.32), th["card_alt"], th["border"])
            add_text(slide, Inches(6.8), Inches(0.65), Inches(1.0), Inches(0.25), badge, size=11, bold=True, color=th["accent"], align=PP_ALIGN.CENTER)

            add_text(slide, Inches(6.8), Inches(1.0), Inches(5.9), Inches(0.65), title.upper(), size=26, bold=True, color=th["title"])
            add_text(slide, Inches(6.8), Inches(1.65), Inches(5.9), Inches(0.35), tagline, size=14, bold=True, color=th["accent"])
            add_text(slide, Inches(6.8), Inches(2.1), Inches(5.9), Inches(1.1), summary, size=14, color=th["text"])

            add_text(slide, Inches(6.8), Inches(3.35), Inches(5.9), Inches(0.35), cfg["famous_for"], size=15, bold=True, color=th["accent"])
            add_rounded_card(slide, Inches(6.8), Inches(3.75), Inches(5.9), Inches(1.75), th["card_alt"], th["border"])
            tf_hl = add_text(slide, Inches(7.05), Inches(3.9), Inches(5.4), Inches(1.5), "", size=13, color=th["text"])
            for h_idx, hl in enumerate(highlights):
                p = tf_hl.paragraphs[0] if h_idx == 0 else tf_hl.add_paragraph()
                p.text = f"✓  {hl}"
                p.font.name = "Calibri"
                p.font.size = Pt(14)
                p.font.color.rgb = th["text"]
                p.space_after = Pt(6)

            add_fun_fact_box(slide, Inches(6.8), Inches(5.7), Inches(5.9), Inches(1.2), cfg["fun_fact"], fun_fact, th)

        elif layout_type == 3:
            set_slide_bg(slide, th["bg"])
            img1 = fetch_cropped_image(q1, 800, 450, seed=rand_seed + idx + 31)
            img2 = fetch_cropped_image(q2, 800, 450, seed=rand_seed + idx + 41)
            if img1:
                slide.shapes.add_picture(img1, Inches(0.7), Inches(0.5), width=Inches(5.8), height=Inches(2.8))
            if img2:
                slide.shapes.add_picture(img2, Inches(6.8), Inches(0.5), width=Inches(5.8), height=Inches(2.8))

            add_text(slide, Inches(0.7), Inches(3.5), Inches(5.8), Inches(0.5), title.upper(), size=24, bold=True, color=th["title"])
            add_text(slide, Inches(0.7), Inches(4.0), Inches(5.8), Inches(0.3), tagline, size=13, bold=True, color=th["accent"])
            tf_hl = add_text(slide, Inches(0.7), Inches(4.4), Inches(5.8), Inches(1.4), "", size=13, color=th["text"])
            for h_idx, hl in enumerate(highlights[:3]):
                p = tf_hl.paragraphs[0] if h_idx == 0 else tf_hl.add_paragraph()
                p.text = f"✓  {hl}"
                p.font.name = "Calibri"
                p.font.size = Pt(14)
                p.font.color.rgb = th["text"]
                p.space_after = Pt(6)

            add_text(slide, Inches(6.8), Inches(3.5), Inches(5.8), Inches(0.45), cfg["key_facts"], size=18, bold=True, color=th["accent"])
            tf_st = add_text(slide, Inches(6.8), Inches(4.0), Inches(5.8), Inches(1.7), "", size=14, color=th["text"])
            for s_idx, st in enumerate(stats):
                p = tf_st.paragraphs[0] if s_idx == 0 else tf_st.add_paragraph()
                p.text = f"• {st.get('label')}: {st.get('value')}"
                p.font.name = "Calibri"
                p.font.size = Pt(14)
                p.font.color.rgb = th["text"]
                p.space_after = Pt(6)

            add_fun_fact_box(slide, Inches(0.7), Inches(5.9), Inches(11.9), Inches(1.05), cfg["fun_fact"], fun_fact, th)

        else:
            bg_img = fetch_cropped_image(q1, 1600, 900, seed=rand_seed + idx + 51)
            if bg_img:
                slide.shapes.add_picture(bg_img, 0, 0, width=prs.slide_width, height=prs.slide_height)
            else:
                set_slide_bg(slide, th["bg"])

            card_left = Inches(0.65) if idx % 2 == 0 else Inches(6.6)
            inner_left = card_left + Inches(0.4)

            add_rounded_card(slide, card_left, Inches(0.45), Inches(6.1), Inches(6.6), th["bg"], th["accent"], 1.5)
            add_rounded_card(slide, inner_left, Inches(0.75), Inches(1.0), Inches(0.32), th["card_alt"], th["border"])
            add_text(slide, inner_left, Inches(0.8), Inches(1.0), Inches(0.25), badge, size=11, bold=True, color=th["accent"], align=PP_ALIGN.CENTER)

            add_text(slide, inner_left, Inches(1.15), Inches(5.3), Inches(0.6), title.upper(), size=26, bold=True, color=th["title"])
            add_text(slide, inner_left, Inches(1.75), Inches(5.3), Inches(0.35), tagline, size=13, bold=True, color=th["accent"])
            add_text(slide, inner_left, Inches(2.2), Inches(5.3), Inches(1.0), summary, size=13, color=th["text"])

            stat_line = "  |  ".join([f"{s.get('label')}: {s.get('value')}" for s in stats[:2]])
            add_text(slide, inner_left, Inches(3.3), Inches(5.3), Inches(0.35), stat_line, size=12, bold=True, color=th["accent"])

            add_text(slide, inner_left, Inches(3.75), Inches(5.3), Inches(0.35), cfg["famous_for"], size=15, bold=True, color=th["accent"])
            tf_dk = add_text(slide, inner_left, Inches(4.15), Inches(5.3), Inches(1.4), "", size=13, color=th["text"])
            for h_idx, hl in enumerate(highlights[:3]):
                p = tf_dk.paragraphs[0] if h_idx == 0 else tf_dk.add_paragraph()
                p.text = f"✓  {hl}"
                p.font.name = "Calibri"
                p.font.size = Pt(13)
                p.font.color.rgb = th["text"]
                p.space_after = Pt(5)

            add_fun_fact_box(slide, inner_left, Inches(5.65), Inches(5.3), Inches(1.15), cfg["fun_fact"], fun_fact, th)

    # 3. OXIRGI XULOSA SLAYDI
    s_end = prs.slides.add_slide(blank)
    add_slide_transition(s_end, "fade")
    set_slide_bg(s_end, th["bg"])

    add_text(s_end, Inches(1.0), Inches(1.1), Inches(11.333), Inches(0.8), cfg["conclusion_title"], size=34, bold=True, color=th["accent"], align=PP_ALIGN.CENTER)
    add_text(s_end, Inches(1.0), Inches(2.0), Inches(11.333), Inches(0.4), cfg["conclusion_sub"], size=15, color=th["muted"], align=PP_ALIGN.CENTER)

    c_cards = data.get("conclusion_cards", [])[:3]
    col_w = Inches(3.5)
    col_gap = Inches(0.45)
    for idx, card_info in enumerate(c_cards):
        left = Inches(0.95) + idx * (col_w + col_gap)
        add_rounded_card(s_end, left, Inches(2.7), col_w, Inches(2.3), th["card"], th["border"])
        add_text(s_end, left + Inches(0.2), Inches(2.9), col_w - Inches(0.4), Inches(0.45), card_info.get("heading", ""), size=18, bold=True, color=th["accent"])
        add_text(s_end, left + Inches(0.2), Inches(3.45), col_w - Inches(0.4), Inches(1.4), card_info.get("text", ""), size=14, color=th["text"])

    add_fun_fact_box(s_end, Inches(0.95), Inches(5.4), Inches(11.433), Inches(0.95), "", data.get("final_quote", ""), th)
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
        user_sessions[uid] = {"source_text": extracted, "display_topic": os.path.splitext(doc.file_name)[0]}
        await message.answer(cfg["file_read_ok"], reply_markup=get_count_keyboard())
    finally:
        if os.path.exists(temp_file):
            os.remove(temp_file)


@dp.message(F.text)
async def text_handler(message: types.Message):
    uid = message.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    user_sessions[uid] = {"source_text": message.text, "display_topic": message.text[:40]}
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
    await call.message.edit_text(cfg["choose_theme"], parse_mode="Markdown", reply_markup=get_theme_keyboard())


@dp.callback_query(F.data.startswith("thm_"))
async def theme_callback(call: types.CallbackQuery):
    uid = call.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    if uid not in user_sessions:
        await call.answer("Avval mavzu yozing!", show_alert=True)
        return

    theme_choice = call.data.replace("thm_", "")
    user_sessions[uid]["theme"] = theme_choice
    await call.message.edit_text(cfg["making_outline"])

    session = user_sessions[uid]
    try:
        outline_data = await asyncio.to_thread(
            generate_outline, session["source_text"], cfg["prompt_lang"], session.get("slide_count", 8)
        )
        session["outline"] = outline_data
        lines = [f"*{outline_data.get('main_title', '')}*"]
        for i, st in enumerate(outline_data.get("section_titles", []), 1):
            lines.append(f"{i}. {st}")
        outline_str = "\n".join(lines)
        await call.message.edit_text(
            cfg["outline_title"].format(outline=outline_str),
            parse_mode="Markdown",
            reply_markup=get_outline_keyboard(cfg)
        )
    except Exception as e:
        await call.message.edit_text(f"❌ Error / Xatolik: {e}")


@dp.callback_query(F.data == "out_regen")
async def regen_callback(call: types.CallbackQuery):
    uid = call.from_user.id
    cfg = LANG_CONFIG[user_langs.get(uid, "🇺🇿 O'zbekcha")]
    if uid not in user_sessions:
        return

    await call.message.edit_text(cfg["making_outline"])
    session = user_sessions[uid]
    try:
        outline_data = await asyncio.to_thread(
            generate_outline, session["source_text"], cfg["prompt_lang"], session.get("slide_count", 8)
        )
        session["outline"] = outline_data
        lines = [f"*{outline_data.get('main_title', '')}*"]
        for i, st in enumerate(outline_data.get("section_titles", []), 1):
            lines.append(f"{i}. {st}")
        outline_str = "\n".join(lines)
        await call.message.edit_text(
            cfg["outline_title"].format(outline=outline_str),
            parse_mode="Markdown",
            reply_markup=get_outline_keyboard(cfg)
        )
    except Exception as e:
        await call.message.edit_text(f"❌ Error / Xatolik: {e}")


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
            session.get("theme", "auto")
        )
        await asyncio.to_thread(create_presentation, full_data, pptx_path, cfg, session.get("theme", "auto"))

        topic_title = session["outline"].get("short_topic", session["display_topic"])
        safe_name = "".join(c for c in topic_title[:25] if c.isalnum() or c in (" ", "-", "_")).strip() or "presentation"

        doc = FSInputFile(pptx_path, filename=f"{safe_name}.pptx")
        await call.message.answer_document(doc, caption=cfg["done"].format(topic=topic_title), parse_mode="Markdown")

        # Agar LibreOffice mavjud bo'lsa PDF ham yuboriladi
        pdf_path = await asyncio.to_thread(try_convert_to_pdf, pptx_path)
        if pdf_path and os.path.exists(pdf_path):
            pdf_doc = FSInputFile(pdf_path, filename=f"{safe_name}.pdf")
            await call.message.answer_document(pdf_doc, caption=cfg["pdf_caption"])

        await call.message.delete()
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