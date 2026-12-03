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
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.oxml import parse_xml

# Serverda muhit o'zgaruvchilaridan (ENV) oladi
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
        "choose_purpose": "🎯 *2-qadam: Taqdimot maqsadi va chuqurligini tanlang:*",
        "ask_notes": "✍️ *3-qadam: Qo'shimcha talab yoki urg'u beriladigan jihat bormi?*\n\nMasalan: _\"Ko'proq raqamlar va tarixiy faktlar bo'lsin\"_ deb yozing yoki **\"⏭ O'tkazib yuborish\"** tugmasini bosing:",
        "skip_btn": "⏭ O'tkazib yuborish",
        "making_outline": "🧠 Mavzu tahlil qilinib, reja tuzilmoqda...",
        "outline_title": "📋 *Taqdimot rejasi:*\n\n{outline}\n\nTasdiqlaysizmi?",
        "btn_approve": "✅ Tasdiqlash va yaratish",
        "btn_regen": "🔄 Rejani qayta tuzish",
        "wait": "🎨 Gemini noldan noyob dizayn, aniq koordinatalar va HD rasmlar bilan taqdimot chizmoqda (30-50 soniya)...",
        "done": "✅ \"{topic}\" mavzusidagi mutlaqo noyob taqdimotingiz tayyor!\n💡 *Maslahat:* PowerPoint'da ochib *F5* bossangiz, barcha animatsiyalar ishlaydi.",
        "pdf_caption": "📄 Telefon uchun qulay PDF ko'rinishi",
        "file_read_ok": "📎 Fayl o'qildi! Endi slaydlar sonini tanlang:",
        "file_err": "❌ Faylni o'qib bo'lmadi. Iltimos, matnli .docx yoki .pdf yuboring."
    },
    "🇬🇧 English": {
        "prompt_lang": "in English",
        "ask_topic": "Language selected: 🇬🇧 *English*\n\nSend me a topic, long text, or upload a **Word (.docx) / PDF** file:",
        "choose_count": "📊 *Step 1: Choose number of slides:*",
        "choose_purpose": "🎯 *Step 2: Choose presentation purpose & depth:*",
        "ask_notes": "✍️ *Step 3: Any specific focus or instructions?*\n\nType your notes or press **\"⏭ Skip\"**:",
        "skip_btn": "⏭ Skip",
        "making_outline": "🧠 Analyzing topic and generating outline...",
        "outline_title": "📋 *Presentation Outline:*\n\n{outline}\n\nApprove and generate?",
        "btn_approve": "✅ Approve & Generate",
        "btn_regen": "🔄 Regenerate Outline",
        "wait": "🎨 Gemini is custom-designing every layout and fetching HD visuals (30-50 sec)...",
        "done": "✅ Your one-of-a-kind presentation on \"{topic}\" is ready!\n💡 *Tip:* Press *F5* in PowerPoint to view slide transitions.",
        "pdf_caption": "📄 Mobile-friendly PDF version",
        "file_read_ok": "📎 File extracted! Choose number of slides:",
        "file_err": "❌ Could not read file. Please send a valid .docx or .pdf document."
    },
    "🇷🇺 Русский": {
        "prompt_lang": "на русском языке",
        "ask_topic": "Выбран язык: 🇷🇺 *Русский*\n\nНапишите тему, длинный текст или отправьте **Word (.docx) / PDF** файл:",
        "choose_count": "📊 *Шаг 1: Выберите количество слайдов:*",
        "choose_purpose": "🎯 *Шаг 2: Выберите цель и глубину презентации:*",
        "ask_notes": "✍️ *Шаг 3: Есть ли особые пожелания или акценты?*\n\nНапишите уточнения или нажмите **«⏭ Пропустить»**:",
        "skip_btn": "⏭ Пропустить",
        "making_outline": "🧠 Анализирую тему и составляю план...",
        "outline_title": "📋 *План презентации:*\n\n{outline}\n\nПодтвердить и создать?",
        "btn_approve": "✅ Подтвердить и создать",
        "btn_regen": "🔄 Переделать план",
        "wait": "🎨 Gemini с нуля проектирует уникальный дизайн каждого слайда и грузит HD-фото (30-50 сек)...",
        "done": "✅ Ваша уникальная презентация на тему «{topic}» готова!\n💡 *Совет:* Нажмите *F5* в PowerPoint для просмотра анимаций.",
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


def generate_outline(source_text: str, prompt_lang: str, slide_count: int, purpose: str, notes: str) -> dict:
    inner_count = max(4, slide_count - 2)
    prompt = f"""
    Asosiy mavzu yoki matn:
    \"\"\"{source_text[:6000]}\"\"\"

    Taqdimot maqsadi/uslubi: {purpose}
    Qo'shimcha talablar: {notes or "Standart chuqur yoritish"}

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


def generate_autonomous_slides_json(source_text: str, outline_data: dict, prompt_lang: str, purpose: str, notes: str) -> dict:
    sections = outline_data.get("section_titles", [])
    safe_main = outline_data.get("main_title", "TAQDIMOT").replace('"', "'")
    safe_sub = outline_data.get("subtitle", "").replace('"', "'")
    art_direction = random.choice([
        "Swiss Editorial Magazine (asimmetrik ustunlar, ingichka aksent chiziqlar, katta tipografiya)",
        "Bento Modular Grid (turli o'lchamdagi 3-5 ta blok-kartochkalar va yirik raqamlar)",
        "Cinematic Split-Canvas (bir tomonda to'liq rasm, ikkinchi tomonda qatlamli matn bloklari)",
        "Modern Infographic Showcase (katta statistik ko'rsatkichlar, markaziy vizual va tahlil panellari)",
        "Minimalist Gallery Framing (keng havo/bo'shliq, ramkali HD suratlar va toza matn ustunlari)"
    ])

    prompt = f"""
    Sen dunyo darajasidagi Art-Direktor va Taqdimot Arxitektorisan.
    Senga 16:9 o'lchamli bo'sh PowerPoint xolsti berilgan: Kengligi = 13.33 dyuym (x: 0.0 dan 13.33 gacha), Balandligi = 7.5 dyuym (y: 0.0 dan 7.5 gacha).
    HAR BIR SLAYDNING HAR BIR ELEMENTINI (x, y, w, h) SEN O'ZING CHIZASAN!

    Tanlangan badiiy yo'nalish: {art_direction}
    Asosiy mavzu: \"\"\"{source_text[:7500]}\"\"\"
    Maqsad: {purpose}
    Qo'shimcha talablar: {notes or "Yo'q"}
    Muqova: "{safe_main}" — "{safe_sub}"
    Bo'limlar ({len(sections)} ta): {json.dumps(sections, ensure_ascii=False)}

    MATEMATIK VA GEOMETRIK QOIDALAR (HARFLAR USTMA-UST TUSHMASLIGI UCHUN QAT'IY BAJAR):
    1. Slayd chegarasi: har bir element uchun x >= 0.4, y >= 0.35, x + w <= 12.93, y + h <= 7.15 (faqat fon rasmi to'liq 0,0,13.33,7.5 bo'lishi mumkin).
    2. USTMA-UST TUSHMASLIK QOIDASI: Ikkita "text" elementi yoki "text" bilan "image" elementi hech qachon bir xil koordinataga tushmasin! Ikkita vertikal matn bloki orasida kamida 0.35 dyuym bo'sh joy qoldir: yani `keyingi_y >= oldingi_y + oldingi_h + 0.35`.
    3. MATN SIG'IMI VA SHRIFT:
       - Katta sarlavha uchun: `font_size`: 22-26, `h`: kamida 0.75 (agar 2 qator bo'lsa `h`: 1.0).
       - Batafsil tahlil matni (200-280 belgi) uchun: `font_size`: 12 yoki 13, `w`: kamida 5.5, `h`: kamida 1.8.
       - Ro'yxatlar (3-4 ta punkt) uchun: `font_size`: 11 yoki 12, `w`: kamida 5.0, `h`: kamida 1.8.
       - Kichik kartochka ichidagi matn uchun: matnni 80-110 belgidan oshirma va `font_size`: 11-12 qo'y.
    4. Har bir slayd ({len(sections) + 2} ta slayd) O'ZIGA XOS KOMPOZITSIYADA bo'lsin, oldingi slaydni takrorlama!
    5. Element turlari ("elements"):
       - "shape": Fon bezagi yoki karta ("shape_type": "rect" | "round_rect", "x", "y", "w", "h", "fill_rgb", "border_rgb", "radius"). Eslatma: agar matn karta ichida bo'lsa, matn koordinatasi karta ichida 0.2 dyuym ichkarida bo'lsin!
       - "image": HD rasm ("query": inglizcha 2-3 so'z, "x", "y", "w", "h").
       - "text": Matn ("content": {prompt_lang}, "x", "y", "w", "h", "font_size", "bold", "color_rgb", "align", "font_name").

    MUHIM: Javobni FAQAT yaroqli JSON formatida qaytar. Matn ("content") ichida ASLO ikkitalik qo'shtirnoq (") ishlatma, yakka tirnoq (') yoki « » ishlat!
    {{
        "slides": [
            {{
                "bg_rgb": [15, 23, 42],
                "transition": "fade",
                "elements": [
                    {{"type": "image", "query": "english search query", "x": 7.5, "y": 0.4, "w": 5.4, "h": 6.7}},
                    {{"type": "shape", "shape_type": "rect", "x": 0.6, "y": 1.6, "w": 0.14, "h": 4.2, "fill_rgb": [56, 189, 248], "border_rgb": null, "radius": 0}},
                    {{"type": "text", "content": "SARLAVHA", "x": 1.0, "y": 1.6, "w": 6.0, "h": 1.8, "font_size": 32, "bold": true, "color_rgb": [255, 255, 255], "align": "left", "font_name": "Georgia"}},
                    {{"type": "text", "content": "Podzagolovok matni", "x": 1.0, "y": 3.8, "w": 6.0, "h": 1.4, "font_size": 15, "bold": false, "color_rgb": [148, 163, 184], "align": "left", "font_name": "Calibri"}}
                ]
            }}
        ]
    }}
    """
    for _ in range(2):
        try:
            raw = call_gemini_with_retry(prompt)
            data = clean_json_response(raw)
            if isinstance(data, dict) and len(data.get("slides", [])) >= 2:
                return data
        except Exception:
            time.sleep(1.5)
    return clean_json_response(call_gemini_with_retry(prompt))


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


def clamp_box(x, y, w, h) -> tuple[float, float, float, float]:
    x = max(0.0, min(12.8, float(x)))
    y = max(0.0, min(7.0, float(y)))
    w = max(0.05, min(13.333 - x, float(w)))
    h = max(0.05, min(7.5 - y, float(h)))
    return x, y, w, h


def boxes_overlap(b1: tuple[float, float, float, float], b2: tuple[float, float, float, float], pad: float = 0.08) -> bool:
    x1, y1, w1, h1 = b1
    x2, y2, w2, h2 = b2
    return not (
        x1 + w1 + pad <= x2 or
        x2 + w2 + pad <= x1 or
        y1 + h1 + pad <= y2 or
        y2 + h2 + pad <= y1
    )


def estimate_text_height_and_font(content: str, w: float, h: float, requested_size: int) -> tuple[int, float]:
    """Matn qutiga sig'ishi uchun shrift o'lchamini avtomatik moslaydi va real balandlikni hisoblaydi."""
    size = max(9, min(42, requested_size))
    lines = content.split("\n")
    while size > 9:
        chars_per_line = max(12, int((w * 72) / (size * 0.56)))
        total_visual_lines = 0
        for line in lines:
            total_visual_lines += max(1, (len(line) + chars_per_line - 1) // chars_per_line)
        needed_h = total_visual_lines * (size * 1.38 / 72.0)
        if needed_h <= h * 0.96:
            return size, needed_h
        size -= 1
    chars_per_line = max(12, int((w * 72) / (9 * 0.56)))
    total_visual_lines = sum(max(1, (len(l) + chars_per_line - 1) // chars_per_line) for l in lines)
    return 9, total_visual_lines * (9 * 1.38 / 72.0)


def add_slide_transition(slide, style: str = "fade"):
    ns = "http://" + "schemas.openxmlformats.org/presentationml/2006/main"
    effects = {
        "fade": "<p:fade/>",
        "push": '<p:push dir="r"/>',
        "wipe": '<p:wipe dir="d"/>',
        "uncover": '<p:uncover dir="l"/>',
        "cover": '<p:cover dir="u"/>',
        "split": '<p:split orient="vert" dir="out"/>',
    }
    effect_tag = effects.get(style, "<p:fade/>")
    xml_str = f'<p:transition xmlns:p="{ns}" spd="med">{effect_tag}</p:transition>'
    slide._element.append(parse_xml(xml_str))


def search_wikimedia_image(query: str) -> str | None:
    headers = {"User-Agent": "SlaydAIAgent/3.1 (Educational Presentation Bot)"}
    try:
        api_url = "https://" + "commons.wikimedia.org/w/api.php"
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
                if thumb_url and w >= 500 and h >= 350 and not thumb_url.lower().endswith((".svg", ".tif", ".tiff")):
                    candidates.append(thumb_url)
            if candidates:
                return random.choice(candidates[:3])
    except Exception:
        pass
    return None


def fetch_cropped_image(query: str, width_px: int, height_px: int, seed: int) -> io.BytesIO | None:
    headers = {"User-Agent": "SlaydAIAgent/3.1 (Educational Presentation Bot)"}
    urls = []

    wiki_url = search_wikimedia_image(query)
    if wiki_url:
        urls.append(wiki_url)

    encoded = urllib.parse.quote(query)
    base_lorem = "https://" + "loremflickr.com"
    base_picsum = "https://" + "picsum.photos"
    urls.extend([
        f"{base_lorem}/{width_px}/{height_px}/{encoded}?lock={seed}",
        f"{base_picsum}/seed/{seed}/{width_px}/{height_px}"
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


def render_autonomous_presentation(data: dict, filename: str):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    align_map = {
        "left": PP_ALIGN.LEFT,
        "center": PP_ALIGN.CENTER,
        "right": PP_ALIGN.RIGHT,
        "justify": PP_ALIGN.JUSTIFY
    }
    shape_map = {
        "rect": MSO_SHAPE.RECTANGLE,
        "round_rect": MSO_SHAPE.ROUNDED_RECTANGLE,
        "oval": MSO_SHAPE.OVAL
    }

    rand_seed = random.randint(100, 9999)
    slides_spec = data.get("slides", [])

    for s_idx, s_spec in enumerate(slides_spec):
        slide = prs.slides.add_slide(blank)
        add_slide_transition(slide, s_spec.get("transition", "fade"))

        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
        bg.fill.solid()
        bg.fill.fore_color.rgb = parse_rgb(s_spec.get("bg_rgb"), (248, 250, 252))
        bg.line.fill.background()

        elements = s_spec.get("elements", [])
        placed_text_boxes: list[tuple[float, float, float, float]] = []

        for e_idx, el in enumerate(elements):
            el_type = el.get("type", "")
            x, y, w, h = clamp_box(
                el.get("x", 0.5),
                el.get("y", 0.5),
                el.get("w", 4.0),
                el.get("h", 1.5)
            )

            if el_type == "shape":
                st = shape_map.get(el.get("shape_type", "round_rect"), MSO_SHAPE.ROUNDED_RECTANGLE)
                shp = slide.shapes.add_shape(st, Inches(x), Inches(y), Inches(w), Inches(h))
                if st == MSO_SHAPE.ROUNDED_RECTANGLE:
                    shp.adjustments[0] = max(0.0, min(0.2, float(el.get("radius", 0.04))))
                shp.fill.solid()
                shp.fill.fore_color.rgb = parse_rgb(el.get("fill_rgb"), (255, 255, 255))
                border_rgb = el.get("border_rgb")
                if border_rgb:
                    shp.line.color.rgb = parse_rgb(border_rgb, (200, 200, 200))
                    shp.line.width = Pt(1.2)
                else:
                    shp.line.fill.background()

            elif el_type == "image":
                query = el.get("query", "modern concept")
                px_w = max(300, int(w * 120))
                px_h = max(250, int(h * 120))
                img_stream = fetch_cropped_image(query, px_w, px_h, seed=rand_seed + s_idx * 10 + e_idx)
                if img_stream:
                    slide.shapes.add_picture(img_stream, Inches(x), Inches(y), width=Inches(w), height=Inches(h))

            elif el_type == "text":
                content = str(el.get("content", "")).strip()
                if not content:
                    continue

                # Ustma-ust tushishni tekshirish va kerak bo'lsa pastga surish
                for prev_box in placed_text_boxes:
                    if boxes_overlap((x, y, w, h), prev_box, pad=0.1):
                        new_y = prev_box[1] + prev_box[3] + 0.18
                        if new_y + 0.4 <= 7.35:
                            y = new_y
                            h = max(0.4, min(h, 7.35 - y))

                req_size = int(el.get("font_size", 14))
                fitted_size, real_h = estimate_text_height_and_font(content, w, h, req_size)
                effective_h = max(h, min(real_h + 0.1, 7.4 - y))
                placed_text_boxes.append((x, y, w, effective_h))

                tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(effective_h))
                tf = tb.text_frame
                tf.word_wrap = True
                tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
                tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0

                f_bold = bool(el.get("bold", False))
                f_color = parse_rgb(el.get("color_rgb"), (30, 41, 59))
                f_align = align_map.get(str(el.get("align", "left")).lower(), PP_ALIGN.LEFT)
                f_name = str(el.get("font_name", "Calibri"))

                lines = content.split("\n")
                for l_idx, line in enumerate(lines):
                    p = tf.paragraphs[0] if l_idx == 0 else tf.add_paragraph()
                    p.alignment = f_align
                    p.text = line
                    p.font.name = f_name
                    p.font.size = Pt(fitted_size)
                    p.font.bold = f_bold
                    p.font.color.rgb = f_color
                    if len(lines) > 1:
                        p.space_after = Pt(4)

    prs.save(filename)


def try_convert_to_pdf(pptx_path: str) -> str | None:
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
        autonomous_data = await asyncio.to_thread(
            generate_autonomous_slides_json,
            session["source_text"],
            session["outline"],
            cfg["prompt_lang"],
            session.get("purpose", "Zamonaviy ekspert sharhi"),
            session.get("notes", "")
        )
        await asyncio.to_thread(render_autonomous_presentation, autonomous_data, pptx_path)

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
