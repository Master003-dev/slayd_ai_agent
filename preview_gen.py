import os
from PIL import Image, ImageDraw, ImageFont

# 6 ta mukammal Gamma-darajasidagi dizayn uslubi
DESIGN_STYLES = {
    "style_1": {
        "name": "1️⃣ Cyber Neon Dark",
        "desc": "To'q ko'k-qora fon, yorqin moviy aksentlar va zamonaviy texnologik kartochkalar.",
        "bg": (11, 16, 30),
        "card": (22, 32, 56),
        "card2": (30, 44, 74),
        "accent": (56, 189, 248),
        "accent2": (244, 114, 182),
        "title": (255, 255, 255),
        "text": (203, 213, 225),
    },
    "style_2": {
        "name": "2️⃣ Swiss Editorial Light",
        "desc": "Oq-krem rangli jurnal uslubi, qat'iy chiziqlar va nafis tipografiya.",
        "bg": (250, 248, 245),
        "card": (255, 255, 255),
        "card2": (242, 237, 229),
        "accent": (194, 65, 12),
        "accent2": (15, 118, 110),
        "title": (24, 24, 27),
        "text": (82, 82, 91),
    },
    "style_3": {
        "name": "3️⃣ Royal Indigo Bento",
        "desc": "Toza oq-moviy fon, yumaloq Bento-kartochkalar va yirik raqamli infografikalar.",
        "bg": (241, 245, 254),
        "card": (255, 255, 255),
        "card2": (224, 231, 255),
        "accent": (67, 56, 202),
        "accent2": (219, 39, 119),
        "title": (15, 23, 42),
        "text": (51, 65, 85),
    },
    "style_4": {
        "name": "4️⃣ Emerald Executive",
        "desc": "To'q zumrad rangli biznes uslubi, oltin aksentlar va ishonchli tuzilma.",
        "bg": (12, 28, 24),
        "card": (20, 44, 38),
        "card2": (28, 60, 52),
        "accent": (52, 211, 153),
        "accent2": (251, 191, 36),
        "title": (248, 250, 252),
        "text": (209, 250, 229),
    },
    "style_5": {
        "name": "5️⃣ Crimson & Velvet",
        "desc": "To'q binafsha-qirmizi palitra, kreativ bloklar va yuqori kontrast.",
        "bg": (26, 14, 34),
        "card": (42, 22, 54),
        "card2": (58, 30, 74),
        "accent": (251, 113, 133),
        "accent2": (192, 132, 252),
        "title": (255, 255, 255),
        "text": (243, 232, 255),
    },
    "style_6": {
        "name": "6️⃣ Nordic Minimalist",
        "desc": "Sokin kulrang-havorang ohanglar, keng bo'shliq va tartibli ustunlar.",
        "bg": (248, 250, 252),
        "card": (255, 255, 255),
        "card2": (226, 232, 240),
        "accent": (2, 132, 199),
        "accent2": (16, 185, 129),
        "title": (15, 23, 42),
        "text": (71, 85, 105),
    }
}


def _get_font(size: int):
    for path in [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "C:\\Windows\\Fonts\\arialbd.ttf",
    ]:
        if os.path.exists(path):
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def generate_style_previews(style_key: str, out_dir: str = "previews") -> list[str]:
    """Tanlangan dizayn uslubi uchun 4 xil slayd ko'rinishi rasmini (PNG) yaratadi."""
    os.makedirs(out_dir, exist_ok=True)
    st = DESIGN_STYLES[style_key]
    paths = []
    W, H = 960, 540
    f_big = _get_font(28)
    f_med = _get_font(18)
    f_sm = _get_font(13)

    # 1-RASM: MUQOVA SLAYDI KO'RINISHI
    p1 = os.path.join(out_dir, f"{style_key}_1.png")
    if not os.path.exists(p1):
        img = Image.new("RGB", (W, H), st["bg"])
        d = ImageDraw.Draw(img)
        d.rounded_rectangle([540, 40, 920, 500], radius=18, fill=st["card2"], outline=st["accent"], width=3)
        d.text((660, 250), "HD VISUAL", fill=st["accent"], font=f_med)
        d.rectangle([50, 130, 62, 410], fill=st["accent"])
        d.text((85, 145), st["name"].upper(), fill=st["title"], font=f_big)
        d.text((85, 205), "1-Slayd: Muqova ko'rinishi", fill=st["accent2"], font=f_med)
        d.rounded_rectangle([85, 260, 480, 390], radius=12, fill=st["card"])
        d.text((105, 285), "Katta sarlavha, aksent chiziq va\no'ng tomonda HD rasm bloki", fill=st["text"], font=f_sm)
        img.save(p1)
    paths.append(p1)

    # 2-RASM: BENTO-GRID VA KPI METRIKALAR SLAYDI
    p2 = os.path.join(out_dir, f"{style_key}_2.png")
    if not os.path.exists(p2):
        img = Image.new("RGB", (W, H), st["bg"])
        d = ImageDraw.Draw(img)
        d.text((40, 30), "01 | BENTO INFOGRAFIKA VA METRIKALAR", fill=st["title"], font=f_med)
        for i in range(3):
            x = 40 + i * 200
            d.rounded_rectangle([x, 85, x + 185, 340], radius=14, fill=st["card"], outline=st["accent"], width=2)
            d.text((x + 18, 105), f"0{i+1}-Blok", fill=st["accent"], font=f_med)
            d.text((x + 18, 145), "Chuqur tahlil va\nraqamli faktlar\nbloki", fill=st["text"], font=f_sm)
        d.rounded_rectangle([650, 85, 920, 340], radius=14, fill=st["card2"], outline=st["accent2"], width=2)
        d.text((730, 200), "HD RASM", fill=st["accent2"], font=f_med)
        for i in range(4):
            x = 40 + i * 223
            d.rounded_rectangle([x, 365, x + 208, 500], radius=12, fill=st["card2"])
            d.text((x + 18, 385), f"+{25*(i+1)}% KPI", fill=st["accent2"], font=f_med)
            d.text((x + 18, 425), "Statistik ko'rsatkich", fill=st["text"], font=f_sm)
        img.save(p2)
    paths.append(p2)

    # 3-RASM: TIMELINE VA RIVOJLANISH BOSQICHLARI
    p3 = os.path.join(out_dir, f"{style_key}_3.png")
    if not os.path.exists(p3):
        img = Image.new("RGB", (W, H), st["bg"])
        d = ImageDraw.Draw(img)
        d.text((40, 30), "02 | RIVOJLANISH BOSQICHLARI (TIMELINE)", fill=st["title"], font=f_med)
        for i in range(3):
            y = 90 + i * 105
            d.rounded_rectangle([40, y, 200, y + 85], radius=12, fill=st["accent"])
            d.text((75, y + 30), f"BOSQICH {i+1}", fill=st["bg"], font=f_sm)
            d.rounded_rectangle([220, y, 610, y + 85], radius=12, fill=st["card"], outline=st["card2"], width=2)
            d.text((240, y + 25), "Tarixiy yoki mantiqiy bosqich tavsifi", fill=st["text"], font=f_sm)
        d.rounded_rectangle([640, 90, 920, 385], radius=14, fill=st["card2"], outline=st["accent"], width=2)
        d.text((730, 225), "FOTO", fill=st["accent"], font=f_med)
        d.rounded_rectangle([40, 415, 920, 505], radius=12, fill=st["card"], outline=st["accent2"], width=2)
        d.text((65, 448), "Muhim ekspert xulosasi va qiziqarli fakt banneri", fill=st["accent2"], font=f_sm)
        img.save(p3)
    paths.append(p3)

    # 4-RASM: XULOSA VA 3 USTUNLI YAKUN SLAYDI
    p4 = os.path.join(out_dir, f"{style_key}_4.png")
    if not os.path.exists(p4):
        img = Image.new("RGB", (W, H), st["bg"])
        d = ImageDraw.Draw(img)
        d.text((310, 35), "XULOSA VA YAKUNIY TAHLIL", fill=st["accent"], font=f_med)
        for i in range(3):
            x = 45 + i * 300
            d.rounded_rectangle([x, 100, x + 275, 380], radius=16, fill=st["card"], outline=st["accent"], width=2)
            d.text((x + 25, 130), f"0{i+1}. Strategik xulosa", fill=st["accent2"], font=f_med)
            d.text((x + 25, 180), "Asosiy natijalar va\nkelajak istiqbollari\nhaqida batafsil blok.", fill=st["text"], font=f_sm)
        d.rounded_rectangle([45, 410, 915, 500], radius=12, fill=st["card2"])
        d.text((260, 445), "Yakuniy ilhomlantiruvchi xulosa iqtibosi", fill=st["title"], font=f_sm)
        img.save(p4)
    paths.append(p4)

    return paths
