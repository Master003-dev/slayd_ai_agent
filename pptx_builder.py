import os
import io
import random
import subprocess
import urllib.parse
import requests
from PIL import Image

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.oxml import parse_xml

from preview_gen import DESIGN_STYLES


def rgb(t: tuple[int, int, int]) -> RGBColor:
    return RGBColor(t[0], t[1], t[2])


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
    headers = {"User-Agent": "SlaydAIAgent/5.0 (Educational Presentation Bot)"}
    try:
        api_url = "https://" + "commons.wikimedia.org/w/api.php"
        params = {
            "action": "query",
            "format": "json",
            "generator": "search",
            "gsrsearch": f"filetype:bitmap {query}",
            "gsrnamespace": 6,
            "gsrlimit": 8,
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
                if thumb_url and w >= 500 and h >= 350 and not thumb_url.lower().endswith((".svg", ".tif", ".tiff", ".pdf")):
                    candidates.append(thumb_url)
            if candidates:
                return random.choice(candidates[:4])
    except Exception:
        pass
    return None


def fetch_cropped_image(query: str, width_px: int, height_px: int, seed: int) -> io.BytesIO | None:
    headers = {"User-Agent": "SlaydAIAgent/5.0 (Educational Presentation Bot)"}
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


def set_bg(slide, color_tuple: tuple[int, int, int]):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = rgb(color_tuple)
    bg.line.fill.background()


def add_card(slide, x, y, w, h, fill_t, border_t=None, rad=0.05):
    st = MSO_SHAPE.RECTANGLE if rad == 0.0 else MSO_SHAPE.ROUNDED_RECTANGLE
    shp = slide.shapes.add_shape(st, Inches(x), Inches(y), Inches(w), Inches(h))
    if rad > 0.0:
        shp.adjustments[0] = rad
    shp.fill.solid()
    shp.fill.fore_color.rgb = rgb(fill_t)
    if border_t:
        shp.line.color.rgb = rgb(border_t)
        shp.line.width = Pt(1.2)
    else:
        shp.line.fill.background()
    return shp


def add_box_text(slide, x, y, w, h, text, size=13, bold=False, color_t=(255, 255, 255), align=PP_ALIGN.LEFT, font_name="Calibri"):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0

    lines = str(text).split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.text = line
        p.font.name = font_name
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = rgb(color_t)
        if len(lines) > 1:
            p.space_after = Pt(4)
    return tf


def add_bottom_insight(slide, x, y, w, h, label: str, text: str, pal: dict):
    add_card(slide, x, y, w, h, pal["card2"], pal["accent"], 0.05)
    tb = slide.shapes.add_textbox(Inches(x + 0.22), Inches(y + 0.1), Inches(w - 0.44), Inches(h - 0.2))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    p = tf.paragraphs[0]
    r1 = p.add_run()
    r1.text = f"💡 {label} " if label else "✨ "
    r1.font.name = "Calibri"
    r1.font.size = Pt(12)
    r1.font.bold = True
    r1.font.color.rgb = rgb(pal["accent"])

    r2 = p.add_run()
    r2.text = str(text)
    r2.font.name = "Calibri"
    r2.font.size = Pt(12)
    r2.font.color.rgb = rgb(pal["text"])


def build_gamma_presentation(data: dict, filename: str, cfg: dict, style_key: str = "style_1"):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    pal = DESIGN_STYLES.get(style_key, DESIGN_STYLES["style_1"])
    rand_seed = random.randint(100, 9999)
    tf_name = random.choice(["Georgia", "Trebuchet MS", "Arial", "Calibri"])
    bf_name = "Calibri"
    rad = 0.05

    # 1. MUQOVA (4 XIL VARIANT)
    s0 = prs.slides.add_slide(blank)
    add_slide_transition(s0, "fade")
    cover_style = random.randint(1, 4)
    q_cov1 = data.get("cover_query_1", "modern technology")
    q_cov2 = data.get("cover_query_2", "science innovation")
    m_title = data.get("main_title", "TAQDIMOT").upper()
    s_title = data.get("subtitle", cfg["subtitle"])

    if cover_style == 1:
        set_bg(s0, pal["bg"])
        im1 = fetch_cropped_image(q_cov1, 700, 480, rand_seed)
        im2 = fetch_cropped_image(q_cov2, 700, 480, rand_seed + 1)
        if im1:
            s0.shapes.add_picture(im1, Inches(7.4), Inches(0.45), width=Inches(5.45), height=Inches(3.2))
        if im2:
            s0.shapes.add_picture(im2, Inches(7.4), Inches(3.85), width=Inches(5.45), height=Inches(3.2))

        add_card(s0, 0.65, 1.4, 0.14, 4.6, pal["accent"], None, 0.0)
        add_box_text(s0, 1.05, 1.45, 6.0, 2.7, m_title, size=34, bold=True, color_t=pal["title"], font_name=tf_name)
        add_box_text(s0, 1.05, 4.35, 6.0, 1.6, s_title, size=15, color_t=pal["accent2"], font_name=bf_name)

    elif cover_style == 2:
        im1 = fetch_cropped_image(q_cov1, 1600, 900, rand_seed)
        if im1:
            s0.shapes.add_picture(im1, 0, 0, width=prs.slide_width, height=prs.slide_height)
        else:
            set_bg(s0, pal["bg"])
        add_card(s0, 1.3, 1.6, 10.733, 4.3, pal["bg"], pal["accent"], rad)
        add_box_text(s0, 1.7, 2.0, 9.933, 2.2, m_title, size=36, bold=True, color_t=pal["title"], align=PP_ALIGN.CENTER, font_name=tf_name)
        add_box_text(s0, 2.0, 4.35, 9.333, 1.1, s_title, size=16, color_t=pal["accent"], align=PP_ALIGN.CENTER, font_name=bf_name)

    elif cover_style == 3:
        set_bg(s0, pal["bg"])
        add_card(s0, 0.55, 0.55, 7.1, 6.4, pal["card"], pal["accent"], rad)
        add_card(s0, 1.05, 1.2, 1.8, 0.1, pal["accent2"], None, 0.0)
        add_box_text(s0, 1.05, 1.55, 6.1, 2.8, m_title, size=33, bold=True, color_t=pal["title"], font_name=tf_name)
        add_box_text(s0, 1.05, 4.55, 6.1, 1.7, s_title, size=15, color_t=pal["text"], font_name=bf_name)
        im1 = fetch_cropped_image(q_cov1, 750, 950, rand_seed)
        if im1:
            s0.shapes.add_picture(im1, Inches(7.95), Inches(0.55), width=Inches(4.83), height=Inches(6.4))

    else:
        set_bg(s0, pal["bg"])
        im1 = fetch_cropped_image(q_cov1, 600, 450, rand_seed)
        im2 = fetch_cropped_image(q_cov2, 600, 450, rand_seed + 2)
        if im1:
            s0.shapes.add_picture(im1, Inches(0.55), Inches(0.45), width=Inches(6.0), height=Inches(3.2))
        if im2:
            s0.shapes.add_picture(im2, Inches(6.78), Inches(0.45), width=Inches(6.0), height=Inches(3.2))
        add_box_text(s0, 0.8, 3.95, 11.733, 1.8, m_title, size=35, bold=True, color_t=pal["title"], align=PP_ALIGN.CENTER, font_name=tf_name)
        add_box_text(s0, 1.4, 5.85, 10.533, 1.0, s_title, size=16, color_t=pal["accent2"], align=PP_ALIGN.CENTER, font_name=bf_name)

    # 2. ICHKI SLAYDLAR (8 XIL TO'LA-TO'KIS MAKET)
    slides = data.get("slides", [])
    layout_order = [0, 1, 2, 3, 4, 5, 6, 7]
    random.shuffle(layout_order)
    transitions = ["push", "wipe", "uncover", "cover", "split", "fade"]

    for idx, item in enumerate(slides):
        slide = prs.slides.add_slide(blank)
        add_slide_transition(slide, transitions[(idx + rand_seed) % len(transitions)])
        set_bg(slide, pal["bg"])
        l_type = layout_order[idx % len(layout_order)]

        badge = f"{idx + 1:02d}"
        title = item.get("title", "")
        tagline = item.get("tagline", "")
        summary = item.get("summary", "")
        stats = item.get("stats", [])[:4]
        cards = item.get("cards", [])[:3]
        highlights = item.get("highlights", [])[:4]
        timeline = item.get("timeline", [])[:3]
        fun_fact = item.get("fun_fact", "")
        q1 = item.get("image_query_1", "history artifact")
        q2 = item.get("image_query_2", "science museum")

        if l_type == 0:
            im1 = fetch_cropped_image(q1, 650, 950, rand_seed + idx + 1)
            if im1:
                slide.shapes.add_picture(im1, Inches(0.45), Inches(0.45), width=Inches(4.1), height=Inches(6.6))

            add_card(slide, 4.85, 0.45, 0.85, 0.32, pal["card2"], pal["accent"], rad)
            add_box_text(slide, 4.85, 0.48, 0.85, 0.28, badge, size=11, bold=True, color_t=pal["accent"], align=PP_ALIGN.CENTER, font_name=bf_name)
            add_box_text(slide, 5.85, 0.42, 7.0, 0.65, title.upper(), size=22, bold=True, color_t=pal["title"], font_name=tf_name)
            add_box_text(slide, 4.85, 1.12, 8.0, 0.3, tagline, size=12, bold=True, color_t=pal["accent2"], font_name=bf_name)
            add_box_text(slide, 4.85, 1.48, 8.0, 1.25, summary, size=12, color_t=pal["text"], font_name=bf_name)

            for s_i, st in enumerate(stats):
                cx = 4.85 + (s_i % 2) * 1.95
                cy = 2.88 + (s_i // 2) * 1.35
                add_card(slide, cx, cy, 1.85, 1.22, pal["card"], pal["card2"], rad)
                add_box_text(slide, cx + 0.12, cy + 0.1, 1.6, 0.38, st.get("label", ""), size=10, bold=True, color_t=pal["accent"], font_name=bf_name)
                add_box_text(slide, cx + 0.12, cy + 0.5, 1.6, 0.62, st.get("value", ""), size=12, bold=True, color_t=pal["title"], font_name=bf_name)

            add_card(slide, 8.85, 2.88, 4.0, 2.57, pal["card"], pal["accent2"], rad)
            add_box_text(slide, 9.05, 2.98, 3.6, 0.32, cfg["famous_for"], size=13, bold=True, color_t=pal["accent2"], font_name=tf_name)
            hl_str = "\n".join([f"✓ {h}" for h in highlights])
            add_box_text(slide, 9.05, 3.35, 3.6, 2.0, hl_str, size=11, color_t=pal["text"], font_name=bf_name)

            add_bottom_insight(slide, 4.85, 5.65, 8.0, 1.4, cfg["fun_fact"], fun_fact, pal)

        elif l_type == 1:
            add_box_text(slide, 0.5, 0.4, 8.1, 0.65, f"{badge} | {title.upper()}", size=22, bold=True, color_t=pal["title"], font_name=tf_name)
            add_box_text(slide, 0.5, 1.08, 8.1, 0.3, tagline, size=12, bold=True, color_t=pal["accent2"], font_name=bf_name)
            add_box_text(slide, 0.5, 1.45, 8.1, 1.15, summary, size=12, color_t=pal["text"], font_name=bf_name)

            im1 = fetch_cropped_image(q1, 650, 800, rand_seed + idx + 11)
            if im1:
                slide.shapes.add_picture(im1, Inches(8.85), Inches(0.45), width=Inches(3.98), height=Inches(4.85))

            for c_i, cd in enumerate(cards):
                cx = 0.5 + c_i * 2.75
                add_card(slide, cx, 2.75, 2.6, 2.55, pal["card"], pal["accent"], rad)
                add_box_text(slide, cx + 0.15, 2.88, 2.3, 0.45, cd.get("heading", ""), size=13, bold=True, color_t=pal["accent"], font_name=tf_name)
                add_box_text(slide, cx + 0.15, 3.38, 2.3, 1.8, cd.get("body", ""), size=11, color_t=pal["text"], font_name=bf_name)

            for s_i, st in enumerate(stats):
                sx = 0.5 + s_i * 3.12
                add_card(slide, sx, 5.5, 2.95, 1.55, pal["card2"], pal["accent2"], rad)
                add_box_text(slide, sx + 0.15, 5.62, 2.65, 0.4, st.get("label", ""), size=11, bold=True, color_t=pal["accent2"], font_name=bf_name)
                add_box_text(slide, sx + 0.15, 6.05, 2.65, 0.85, st.get("value", ""), size=13, bold=True, color_t=pal["title"], font_name=bf_name)

        elif l_type == 2:
            im1 = fetch_cropped_image(q1, 800, 420, rand_seed + idx + 21)
            im2 = fetch_cropped_image(q2, 800, 420, rand_seed + idx + 22)
            if im1:
                slide.shapes.add_picture(im1, Inches(0.5), Inches(0.42), width=Inches(6.05), height=Inches(2.55))
            if im2:
                slide.shapes.add_picture(im2, Inches(6.78), Inches(0.42), width=Inches(6.05), height=Inches(2.55))

            add_box_text(slide, 0.5, 3.1, 12.33, 0.55, f"{badge}. {title.upper()}", size=22, bold=True, color_t=pal["title"], font_name=tf_name)
            add_box_text(slide, 0.5, 3.68, 12.33, 0.85, summary, size=12, color_t=pal["text"], font_name=bf_name)

            for c_i, cd in enumerate(cards):
                cx = 0.5 + c_i * 4.18
                add_card(slide, cx, 4.65, 3.98, 1.55, pal["card"], pal["accent"], rad)
                add_box_text(slide, cx + 0.16, 4.75, 3.66, 0.35, cd.get("heading", ""), size=13, bold=True, color_t=pal["accent"], font_name=tf_name)
                add_box_text(slide, cx + 0.16, 5.12, 3.66, 1.0, cd.get("body", ""), size=11, color_t=pal["text"], font_name=bf_name)

            add_bottom_insight(slide, 0.5, 6.32, 12.33, 0.82, cfg["fun_fact"], fun_fact, pal)

        elif l_type == 3:
            add_box_text(slide, 0.5, 0.42, 7.6, 0.65, title.upper(), size=23, bold=True, color_t=pal["title"], font_name=tf_name)
            add_box_text(slide, 0.5, 1.1, 7.6, 1.1, summary, size=12, color_t=pal["text"], font_name=bf_name)

            add_box_text(slide, 0.5, 2.3, 7.6, 0.35, f"⏳ {cfg['timeline_lbl']}", size=14, bold=True, color_t=pal["accent"], font_name=tf_name)
            for t_i, tm in enumerate(timeline):
                ty = 2.72 + t_i * 1.05
                add_card(slide, 0.5, ty, 1.95, 0.9, pal["accent"], None, rad)
                add_box_text(slide, 0.58, ty + 0.15, 1.8, 0.6, tm.get("step", ""), size=12, bold=True, color_t=pal["bg"], align=PP_ALIGN.CENTER, font_name=tf_name)
                add_card(slide, 2.6, ty, 5.5, 0.9, pal["card"], pal["card2"], rad)
                add_box_text(slide, 2.78, ty + 0.12, 5.15, 0.68, tm.get("desc", ""), size=11, color_t=pal["text"], font_name=bf_name)

            im1 = fetch_cropped_image(q1, 650, 650, rand_seed + idx + 31)
            if im1:
                slide.shapes.add_picture(im1, Inches(8.4), Inches(0.45), width=Inches(4.43), height=Inches(3.4))

            add_card(slide, 8.4, 4.02, 4.43, 1.85, pal["card"], pal["accent2"], rad)
            st_lines = "\n".join([f"▪ {s.get('label')}: {s.get('value')}" for s in stats])
            add_box_text(slide, 8.58, 4.15, 4.08, 1.6, st_lines, size=11, bold=True, color_t=pal["text"], font_name=bf_name)

            add_bottom_insight(slide, 0.5, 6.02, 12.33, 1.05, cfg["fun_fact"], fun_fact, pal)

        elif l_type == 4:
            add_card(slide, 0.5, 0.45, 0.85, 0.32, pal["accent"], None, rad)
            add_box_text(slide, 0.5, 0.48, 0.85, 0.28, badge, size=11, bold=True, color_t=pal["bg"], align=PP_ALIGN.CENTER, font_name=bf_name)
            add_box_text(slide, 1.5, 0.42, 6.6, 0.65, title.upper(), size=22, bold=True, color_t=pal["title"], font_name=tf_name)
            add_box_text(slide, 0.5, 1.15, 7.6, 1.25, summary, size=12, color_t=pal["text"], font_name=bf_name)

            add_card(slide, 0.5, 2.52, 7.6, 2.15, pal["card"], pal["accent"], rad)
            add_box_text(slide, 0.72, 2.62, 7.16, 0.35, cfg["famous_for"], size=14, bold=True, color_t=pal["accent"], font_name=tf_name)
            hl_str = "\n".join([f"✓ {h}" for h in highlights])
            add_box_text(slide, 0.72, 3.02, 7.16, 1.55, hl_str, size=11, color_t=pal["text"], font_name=bf_name)

            for s_i, st in enumerate(stats):
                sx = 0.5 + s_i * 1.93
                add_card(slide, sx, 4.82, 1.82, 1.1, pal["card2"], pal["accent2"], rad)
                add_box_text(slide, sx + 0.1, 4.9, 1.62, 0.35, st.get("label", ""), size=10, bold=True, color_t=pal["accent2"], font_name=bf_name)
                add_box_text(slide, sx + 0.1, 5.28, 1.62, 0.55, st.get("value", ""), size=11, bold=True, color_t=pal["title"], font_name=bf_name)

            im1 = fetch_cropped_image(q1, 650, 480, rand_seed + idx + 41)
            im2 = fetch_cropped_image(q2, 650, 480, rand_seed + idx + 42)
            if im1:
                slide.shapes.add_picture(im1, Inches(8.35), Inches(0.45), width=Inches(4.48), height=Inches(3.2))
            if im2:
                slide.shapes.add_picture(im2, Inches(8.35), Inches(3.85), width=Inches(4.48), height=Inches(3.2))

            add_bottom_insight(slide, 0.5, 6.08, 7.6, 0.98, cfg["fun_fact"], fun_fact, pal)

        elif l_type == 5:
            add_box_text(slide, 0.5, 0.4, 12.33, 0.6, f"{badge} • {title.upper()}", size=23, bold=True, color_t=pal["title"], font_name=tf_name)
            add_box_text(slide, 0.5, 1.05, 12.33, 0.85, summary, size=12, color_t=pal["text"], font_name=bf_name)

            for s_i, st in enumerate(stats):
                sy = 2.05 + s_i * 1.25
                add_card(slide, 0.5, sy, 3.3, 1.12, pal["card"], pal["accent"], rad)
                add_box_text(slide, 0.66, sy + 0.12, 2.98, 0.35, st.get("label", ""), size=11, bold=True, color_t=pal["accent"], font_name=bf_name)
                add_box_text(slide, 0.66, sy + 0.48, 2.98, 0.55, st.get("value", ""), size=13, bold=True, color_t=pal["title"], font_name=bf_name)

            im1 = fetch_cropped_image(q1, 600, 800, rand_seed + idx + 51)
            if im1:
                slide.shapes.add_picture(im1, Inches(4.02), Inches(2.05), width=Inches(4.15), height=Inches(4.88))

            for c_i, cd in enumerate(cards):
                cy = 2.05 + c_i * 1.66
                add_card(slide, 8.38, cy, 4.45, 1.52, pal["card2"], pal["accent2"], rad)
                add_box_text(slide, 8.55, cy + 0.12, 4.1, 0.35, cd.get("heading", ""), size=12, bold=True, color_t=pal["accent2"], font_name=tf_name)
                add_box_text(slide, 8.55, cy + 0.48, 4.1, 0.95, cd.get("body", ""), size=11, color_t=pal["text"], font_name=bf_name)

        elif l_type == 6:
            im1 = fetch_cropped_image(q1, 1600, 900, rand_seed + idx + 61)
            if im1:
                slide.shapes.add_picture(im1, 0, 0, width=prs.slide_width, height=prs.slide_height)

            px = 0.5 if idx % 2 == 0 else 5.23
            add_card(slide, px, 0.4, 7.6, 6.7, pal["bg"], pal["accent"], rad)
            add_box_text(slide, px + 0.3, 0.55, 7.0, 0.65, f"{badge}. {title.upper()}", size=22, bold=True, color_t=pal["title"], font_name=tf_name)
            add_box_text(slide, px + 0.3, 1.25, 7.0, 1.25, summary, size=12, color_t=pal["text"], font_name=bf_name)

            for c_i, cd in enumerate(cards[:2]):
                cx = px + 0.3 + c_i * 3.55
                add_card(slide, cx, 2.62, 3.4, 1.85, pal["card"], pal["accent2"], rad)
                add_box_text(slide, cx + 0.15, 2.72, 3.1, 0.38, cd.get("heading", ""), size=12, bold=True, color_t=pal["accent2"], font_name=tf_name)
                add_box_text(slide, cx + 0.15, 3.12, 3.1, 1.25, cd.get("body", ""), size=11, color_t=pal["text"], font_name=bf_name)

            st_line = "   |   ".join([f"{s.get('label')}: {s.get('value')}" for s in stats[:3]])
            add_box_text(slide, px + 0.3, 4.65, 7.0, 0.45, st_line, size=11, bold=True, color_t=pal["accent"], font_name=bf_name)
            add_bottom_insight(slide, px + 0.3, 5.25, 7.0, 1.55, cfg["fun_fact"], fun_fact, pal)

        else:
            add_card(slide, 0.5, 0.4, 12.33, 1.25, pal["card"], pal["accent"], rad)
            add_box_text(slide, 0.75, 0.52, 11.8, 0.55, f"{badge} — {title.upper()}", size=22, bold=True, color_t=pal["title"], font_name=tf_name)
            add_box_text(slide, 0.75, 1.12, 11.8, 0.4, tagline, size=12, bold=True, color_t=pal["accent"], font_name=bf_name)

            add_box_text(slide, 0.5, 1.82, 7.8, 1.25, summary, size=12, color_t=pal["text"], font_name=bf_name)

            add_card(slide, 0.5, 3.2, 3.75, 2.5, pal["card"], pal["card2"], rad)
            add_box_text(slide, 0.68, 3.3, 3.4, 0.35, cfg["key_facts"], size=13, bold=True, color_t=pal["accent"], font_name=tf_name)
            st_str = "\n".join([f"▪ {s.get('label')}: {s.get('value')}" for s in stats])
            add_box_text(slide, 0.68, 3.7, 3.4, 1.9, st_str, size=11, color_t=pal["text"], font_name=bf_name)

            add_card(slide, 4.45, 3.2, 3.85, 2.5, pal["card"], pal["card2"], rad)
            add_box_text(slide, 4.63, 3.3, 3.5, 0.35, cfg["famous_for"], size=13, bold=True, color_t=pal["accent2"], font_name=tf_name)
            hl_str = "\n".join([f"✓ {h}" for h in highlights])
            add_box_text(slide, 4.63, 3.7, 3.5, 1.9, hl_str, size=11, color_t=pal["text"], font_name=bf_name)

            im1 = fetch_cropped_image(q1, 650, 750, rand_seed + idx + 71)
            if im1:
                slide.shapes.add_picture(im1, Inches(8.55), Inches(1.82), width=Inches(4.28), height=Inches(3.88))

            add_bottom_insight(slide, 0.5, 5.88, 12.33, 1.18, cfg["fun_fact"], fun_fact, pal)

    # 3. OXIRGI XULOSA SLAYDI
    s_end = prs.slides.add_slide(blank)
    add_slide_transition(s_end, "fade")
    set_bg(s_end, pal["bg"])

    add_box_text(s_end, 0.8, 0.7, 11.733, 0.75, cfg["conclusion_title"], size=30, bold=True, color_t=pal["accent"], align=PP_ALIGN.CENTER, font_name=tf_name)
    add_box_text(s_end, 1.2, 1.5, 10.933, 0.4, cfg["conclusion_sub"], size=14, color_t=pal["muted"], align=PP_ALIGN.CENTER, font_name=bf_name)

    c_cards = data.get("conclusion_cards", [])[:3]
    for idx, c_info in enumerate(c_cards):
        cx = 0.65 + idx * 4.1
        add_card(s_end, cx, 2.15, 3.85, 3.2, pal["card"], pal["accent"], rad)
        add_box_text(s_end, cx + 0.22, 2.35, 3.4, 0.55, c_info.get("heading", ""), size=16, bold=True, color_t=pal["accent"], font_name=tf_name)
        add_box_text(s_end, cx + 0.22, 3.0, 3.4, 2.15, c_info.get("text", ""), size=12, color_t=pal["text"], font_name=bf_name)

    add_bottom_insight(s_end, 0.65, 5.65, 12.05, 1.2, "", data.get("final_quote", ""), pal)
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
