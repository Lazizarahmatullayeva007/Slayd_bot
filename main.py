import asyncio
import json
import logging
import os
import re
import uuid

from dotenv import load_dotenv
from groq import Groq

from aiogram import Bot, Dispatcher, F
from aiogram.filters import CommandStart, Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (
    Message,
    InlineKeyboardMarkup,
    InlineKeyboardButton,
    CallbackQuery,
    FSInputFile,
)

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.enum.shapes import MSO_SHAPE

# ============================================================
# 1) KONFIGURATSIYA
# ============================================================

load_dotenv()

TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "")
GROQ_API_KEY = os.getenv("GROQ_API_KEY", "")
GROQ_MODEL = os.getenv("GROQ_MODEL", "llama-3.3-70b-versatile")

if not TELEGRAM_BOT_TOKEN:
    raise RuntimeError("TELEGRAM_BOT_TOKEN muhit o'zgaruvchisi topilmadi.")
if not GROQ_API_KEY:
    raise RuntimeError("GROQ_API_KEY muhit o'zgaruvchisi topilmadi.")

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

groq_client = Groq(api_key=GROQ_API_KEY)

# ============================================================
# 2) GROQ ORQALI KONTENT GENERATSIYASI
# ============================================================

SYSTEM_PROMPT = """Sen chuqur bilimga ega, tajribali tahliliy prezentatsiya muallifisan. Foydalanuvchi \
bergan mavzu bo'yicha real, mazmundor va faktlarga boy prezentatsiya tuzasan — sen soha bo'yicha \
ekspert sifatida yozasan, shunchaki mavzu bo'limlarini sanab o'tuvchi kotib sifatida emas.

ENG MUHIM QOIDA — BULLET NIMA EMASLIGI:
Bullet — bu mavzu nomi yoki kategoriya YORLIG'I emas. Masalan "IT maktablar", "Onlayn kurslar", \
"Universitet dasturlari" — bular NOTO'G'RI, chunki ular hech narsa aytmaydi, faqat sarlavhani \
takrorlaydi. Buning o'rniga har bir bullet ICHIDA aniq FAKT, RAQAM, MISOL, SABAB-OQIBAT yoki \
TUGALLANGAN FIKR bo'lishi SHART. Masalan:
- NOTO'G'RI: "Onlayn kurslar"
- TO'G'RI: "Coursera va Udemy kabi platformalarda IT kurslariga talab so'nggi yillarda keskin oshdi"
- NOTO'G'RI: "Universitet dasturlari"
- TO'G'RI: "Yetakchi universitetlar sun'iy intellekt va kiberxavfsizlik bo'yicha yangi yo'nalishlar ochmoqda"

Agar mavzu bo'yicha aniq statistik ma'lumotingiz bo'lmasa, mavzuga oid real mexanizm, sabab, \
tendensiya yoki amaliy misol yoz — lekin baribir HAR DOIM tugallangan, ma'lumot beruvchi fikr \
bo'lsin, hech qachon 1-3 so'zlik yorliq emas.

QOIDALAR:
- Faqat va faqat JSON qaytar. Hech qanday izoh, markdown belgilari (```), yoki qo'shimcha matn bo'lmasin.
- Til: foydalanuvchi mavzuni qaysi tilda yozgan bo'lsa, javobni ham o'sha tilda ber \
(odatda o'zbek tilida).
- Har bir slayd uchun sarlavha qisqa (5-8 so'z) bo'lsin.
- HAR BIR KONTENT SLAYDDA KAMIDA 4 TA, KO'PI BILAN 6 TA BULLET bo'lishi SHART.
- Har bir bullet 8 DAN 16 TAGACHA SO'Z bo'lsin va albatta konkret ma'lumot tashisin (yuqoridagi \
qoidaga qarang). 7 so'zdan qisqa yoki mazmunsiz umumiy bullet qaytarish qattiq taqiqlanadi.
- HAR BIR SLAYD BOSHQA-BOSHQA MAVZU QIRRASINI YORITSIN — hech qachon bir xil gapni yoki bir xil fikrni \
boshqa slaydda takrorlama. Har bir slayd o'ziga xos, aniq va mavzuning boshqa jihatini ochib bersin, \
haqiqiy tahlil, sabab-oqibat yoki amaliy tafsilot bilan.
- Kirish (title) slaydi va yakuniy xulosa slaydini ham qo'sh (ular alohida, slides ro'yxatiga kiritilmaydi).

JSON FORMATI:
{
  "title": "Prezentatsiya sarlavhasi",
  "subtitle": "Qisqa subtitle yoki izoh",
  "slides": [
    {
      "title": "Slayd sarlavhasi",
      "bullets": [
        "Mazmunli, faktga asoslangan tugallangan fikr (8-16 so'z)",
        "Yana bir konkret, ma'lumot beruvchi fikr",
        "Sabab-oqibat yoki misol bilan boyitilgan fikr",
        "To'rtinchi aniq va mazmunli fikr"
      ],
      "notes": "Spiker uchun qisqa izoh (ixtiyoriy, 1-2 gap)"
    }
  ]
}
"""


class ContentGenerationError(Exception):
    pass


def _extract_json(text: str) -> dict:
    text = text.strip()
    text = re.sub(r"^```json\s*|^```\s*|```$", "", text, flags=re.MULTILINE).strip()
    match = re.search(r"\{.*\}", text, flags=re.DOTALL)
    if not match:
        raise ContentGenerationError("Modeldan JSON topilmadi")
    return json.loads(match.group(0))


def _call_groq_sync(topic: str, num_slides: int) -> str:
    user_prompt = (
        f"Mavzu: {topic}\n\n"
        f"Jami {num_slides} ta kontent slaydi bo'lsin (title slaydidan tashqari). "
        f"Har bir slaydda 4 dan 6 tagacha bullet bo'lsin. "
        f"HAR BIR BULLET 8-16 so'zdan iborat, KONKRET FAKT/MISOL/SABAB-OQIBAT tashiydigan tugallangan "
        f"fikr bo'lsin — hech qachon shunchaki mavzu nomi yoki 2-3 so'zlik yorliq (masalan 'Onlayn "
        f"kurslar' kabi) qaytarma. Har bir slayd mavzuning BOSHQA jihatini yoritsin, takrorlanmasin. "
        f"Faqat JSON qaytar."
    )
    completion = groq_client.chat.completions.create(
        model=GROQ_MODEL,
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {"role": "user", "content": user_prompt},
        ],
        temperature=0.65,
        max_tokens=5000,
        response_format={"type": "json_object"},
    )
    return completion.choices[0].message.content


def _validate_content(data: dict, expected_slides: int):
    """Model ba'zan bo'sh, juda qisqa yoki bullet-siz javob qaytarishi mumkin — buni ushlab qolamiz."""
    slides = data.get("slides", [])
    if len(slides) < max(3, expected_slides // 2):
        raise ContentGenerationError(
            f"Model juda kam slayd qaytardi ({len(slides)} ta). Qayta urinib ko'ring."
        )
    short_bullet_count = 0
    total_bullet_count = 0
    for s in slides:
        if not s.get("bullets"):
            raise ContentGenerationError("Ba'zi slaydlarda bullet-lar bo'sh qaytdi.")
        if len(s["bullets"]) < 2:
            raise ContentGenerationError(
                "Model ba'zi slaydlarga juda kam bullet qaytardi (2 tadan kam). Qayta urinib ko'ring."
            )
        for bullet in s["bullets"]:
            total_bullet_count += 1
            # "IT maktablar" kabi 1-4 so'zlik yorliqlarni mazmunsiz deb hisoblaymiz
            if len(str(bullet).split()) <= 4:
                short_bullet_count += 1

    if total_bullet_count and (short_bullet_count / total_bullet_count) > 0.3:
        raise ContentGenerationError(
            "Model ko'p sonli qisqa, mazmunsiz bullet (yorliq-uslub) qaytardi. Qayta urinib ko'ring."
        )


async def generate_presentation_content(topic: str, num_slides: int = 8) -> dict:
    last_error = None
    for attempt in range(3):  # bir necha marta qayta urinish, model ba'zan bo'sh/qisqa javob qaytarsa
        try:
            raw_text = await asyncio.to_thread(_call_groq_sync, topic, num_slides)
            data = _extract_json(raw_text)
            if "title" not in data or "slides" not in data:
                raise ContentGenerationError("Model javobi noto'g'ri formatda")
            _validate_content(data, num_slides)
            return data
        except (json.JSONDecodeError, ContentGenerationError) as e:
            last_error = e
            logger.warning("Urinish %d muvaffaqiyatsiz: %s", attempt + 1, e)
            continue
        except Exception as e:
            logger.exception("Groq API so'rovida xatolik")
            raise ContentGenerationError(f"Groq API xatosi: {e}") from e

    raise ContentGenerationError(str(last_error) if last_error else "Kontent yaratib bo'lmadi")


# ============================================================
# 3) PPTX QURUVCHI — professional dizayn (python-pptx)
# ============================================================

PALETTES = {
    "midnight": {
        "label": "🌌 Midnight Executive",
        "dark": RGBColor(0x1E, 0x27, 0x61),
        "dark_soft": RGBColor(0x2B, 0x37, 0x7E),
        "content_bg": RGBColor(0xF5, 0xF7, 0xFD),
        "accent": RGBColor(0x1E, 0x27, 0x61),
        "accent_light": RGBColor(0xCA, 0xDC, 0xFC),
        "text": RGBColor(0x1A, 0x1A, 0x1A),
    },
    "forest": {
        "label": "🌲 Forest & Moss",
        "dark": RGBColor(0x2C, 0x5F, 0x2D),
        "dark_soft": RGBColor(0x3D, 0x77, 0x3E),
        "content_bg": RGBColor(0xF4, 0xF8, 0xF0),
        "accent": RGBColor(0x2C, 0x5F, 0x2D),
        "accent_light": RGBColor(0x97, 0xBC, 0x62),
        "text": RGBColor(0x1A, 0x1A, 0x1A),
    },
    "ocean": {
        "label": "🌊 Ocean Gradient",
        "dark": RGBColor(0x21, 0x29, 0x5C),
        "dark_soft": RGBColor(0x06, 0x5A, 0x82),
        "content_bg": RGBColor(0xEE, 0xF6, 0xFA),
        "accent": RGBColor(0x06, 0x5A, 0x82),
        "accent_light": RGBColor(0x1C, 0x72, 0x93),
        "text": RGBColor(0x1A, 0x1A, 0x1A),
    },
    "teal": {
        "label": "🩵 Teal Trust",
        "dark": RGBColor(0x02, 0x80, 0x90),
        "dark_soft": RGBColor(0x00, 0xA8, 0x96),
        "content_bg": RGBColor(0xEA, 0xF8, 0xF6),
        "accent": RGBColor(0x02, 0x80, 0x90),
        "accent_light": RGBColor(0x02, 0xC3, 0x9A),
        "text": RGBColor(0x1A, 0x1A, 0x1A),
    },
    "cherry": {
        "label": "🍒 Cherry Bold",
        "dark": RGBColor(0x99, 0x00, 0x11),
        "dark_soft": RGBColor(0x2F, 0x3C, 0x7E),
        "content_bg": RGBColor(0xFD, 0xF3, 0xF3),
        "accent": RGBColor(0x99, 0x00, 0x11),
        "accent_light": RGBColor(0x2F, 0x3C, 0x7E),
        "text": RGBColor(0x1A, 0x1A, 0x1A),
    },
    "sunset": {
        "label": "🌇 Sunset Amber",
        "dark": RGBColor(0x7A, 0x28, 0x0E),
        "dark_soft": RGBColor(0xB5, 0x4A, 0x1A),
        "content_bg": RGBColor(0xFD, 0xF6, 0xEE),
        "accent": RGBColor(0xB5, 0x4A, 0x1A),
        "accent_light": RGBColor(0xF2, 0x9E, 0x4C),
        "text": RGBColor(0x1A, 0x1A, 0x1A),
    },
    "royal": {
        "label": "👑 Royal Violet",
        "dark": RGBColor(0x3B, 0x1E, 0x5C),
        "dark_soft": RGBColor(0x5B, 0x33, 0x8A),
        "content_bg": RGBColor(0xF7, 0xF2, 0xFC),
        "accent": RGBColor(0x5B, 0x33, 0x8A),
        "accent_light": RGBColor(0xC4, 0xA6, 0xE8),
        "text": RGBColor(0x1A, 0x1A, 0x1A),
    },
    "slate": {
        "label": "⚫ Slate Mono",
        "dark": RGBColor(0x27, 0x2B, 0x30),
        "dark_soft": RGBColor(0x44, 0x4A, 0x52),
        "content_bg": RGBColor(0xF3, 0xF4, 0xF5),
        "accent": RGBColor(0x27, 0x2B, 0x30),
        "accent_light": RGBColor(0xB0, 0xB6, 0xBD),
        "text": RGBColor(0x1A, 0x1A, 0x1A),
    },
}

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)


def _set_background(slide, color: RGBColor):
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = color


def _add_textbox(slide, left, top, width, height, anchor=None, shrink_to_fit=False):
    box = slide.shapes.add_textbox(left, top, width, height)
    box.text_frame.word_wrap = True
    if anchor:
        box.text_frame.vertical_anchor = anchor
    if shrink_to_fit:
        # Bullet matni uzunroq bo'lsa ham qutidan chiqib ketmasligi uchun
        box.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    return box


def _add_circle_motif(slide, cx, cy, diameter, color: RGBColor):
    """Dekorativ doira — slayd chetidan chiqib turishi mumkin, motiv sifatida ishlatiladi."""
    shp = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, cx - diameter // 2, cy - diameter // 2, diameter, diameter
    )
    shp.fill.solid()
    shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def _style_title(paragraph, text, size, color, bold=True, align=None):
    paragraph.text = text
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = color
    paragraph.font.name = "Calibri"
    if align:
        paragraph.alignment = align


def _build_title_slide(prs, blank_layout, data, palette):
    slide = prs.slides.add_slide(blank_layout)
    _set_background(slide, palette["dark"])

    _add_circle_motif(slide, Emu(int(SLIDE_W * 0.92)), Emu(int(SLIDE_H * 1.05)), Inches(5.5), palette["dark_soft"])
    _add_circle_motif(slide, Emu(int(SLIDE_W * 0.06)), Emu(int(SLIDE_H * -0.05)), Inches(2.2), palette["dark_soft"])

    title_box = _add_textbox(slide, Inches(1.0), Inches(2.6), Inches(11.3), Inches(1.8))
    _style_title(title_box.text_frame.paragraphs[0], data.get("title", "Prezentatsiya"),
                 46, RGBColor(0xFF, 0xFF, 0xFF))

    if data.get("subtitle"):
        sub_box = _add_textbox(slide, Inches(1.0), Inches(4.15), Inches(10.5), Inches(0.9))
        sp = sub_box.text_frame.paragraphs[0]
        sp.text = data["subtitle"]
        sp.font.size = Pt(20)
        sp.font.color.rgb = palette["accent_light"]
        sp.font.name = "Calibri"


def _build_end_slide(prs, blank_layout, palette):
    slide = prs.slides.add_slide(blank_layout)
    _set_background(slide, palette["dark"])
    _add_circle_motif(slide, Emu(int(SLIDE_W * 0.08)), Emu(int(SLIDE_H * 1.02)), Inches(4.5), palette["dark_soft"])
    _add_circle_motif(slide, Emu(int(SLIDE_W * 0.95)), Emu(int(SLIDE_H * 0.0)), Inches(2.5), palette["dark_soft"])

    box = _add_textbox(slide, Inches(1.0), Inches(3.15), Inches(11.3), Inches(1.2))
    p = box.text_frame.paragraphs[0]
    p.text = "E'tiboringiz uchun rahmat!"
    p.font.size = Pt(38)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    p.alignment = PP_ALIGN.CENTER


def _slide_header(slide, idx, title, palette, total):
    """Har bir kontent slaydda takrorlanadigan izchil motiv: raqamli doira + sarlavha."""
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.7), Inches(0.6), Inches(0.6), Inches(0.6))
    circle.fill.solid()
    circle.fill.fore_color.rgb = palette["accent"]
    circle.line.fill.background()
    circle.shadow.inherit = False
    ncp = circle.text_frame.paragraphs[0]
    ncp.text = str(idx)
    ncp.alignment = PP_ALIGN.CENTER
    ncp.font.size = Pt(20)
    ncp.font.bold = True
    ncp.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    title_box = _add_textbox(slide, Inches(1.55), Inches(0.55), Inches(10.5), Inches(0.9))
    tp = title_box.text_frame.paragraphs[0]
    tp.text = title
    tp.font.size = Pt(30)
    tp.font.bold = True
    tp.font.color.rgb = palette["text"]
    tp.font.name = "Calibri"

    page_box = _add_textbox(slide, Inches(12.4), Inches(7.1), Inches(0.7), Inches(0.3))
    pp = page_box.text_frame.paragraphs[0]
    pp.text = f"{idx + 1}/{total}"
    pp.font.size = Pt(10)
    pp.font.color.rgb = RGBColor(0xAA, 0xAA, 0xAA)
    pp.alignment = PP_ALIGN.RIGHT


# ------------------------------------------------------------
# LAYOUT 1 — Vertikal ro'yxat (dot + matn)
# ------------------------------------------------------------
def _layout_rows(slide, bullets, palette):
    top = 2.1
    row_h = min(0.95, 4.9 / max(len(bullets), 1))
    for bullet in bullets:
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1.5), Inches(top + row_h / 2 - 0.09), Inches(0.18), Inches(0.18))
        dot.fill.solid()
        dot.fill.fore_color.rgb = palette["accent"]
        dot.line.fill.background()
        dot.shadow.inherit = False

        tb = _add_textbox(slide, Inches(1.95), Inches(top), Inches(10.0), Inches(row_h), shrink_to_fit=True)
        p = tb.text_frame.paragraphs[0]
        p.text = bullet
        p.font.size = Pt(17)
        p.font.color.rgb = palette["text"]
        p.font.name = "Calibri"
        top += row_h


# ------------------------------------------------------------
# LAYOUT 2 — Ikki ustun
# ------------------------------------------------------------
def _layout_two_column(slide, bullets, palette):
    _add_circle_motif(slide, Inches(12.6), Inches(7.3), Inches(3.2), palette["accent_light"])

    mid = (len(bullets) + 1) // 2
    left_items, right_items = bullets[:mid], bullets[mid:]

    for col_items, left_x in ((left_items, 1.5), (right_items, 7.1)):
        top = 2.1
        for bullet in col_items:
            dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(left_x), Inches(top + 0.05), Inches(0.16), Inches(0.16))
            dot.fill.solid()
            dot.fill.fore_color.rgb = palette["accent"]
            dot.line.fill.background()
            dot.shadow.inherit = False

            tb = _add_textbox(slide, Inches(left_x + 0.4), Inches(top - 0.12), Inches(5.0), Inches(1.2), shrink_to_fit=True)
            p = tb.text_frame.paragraphs[0]
            p.text = bullet
            p.font.size = Pt(15)
            p.font.color.rgb = palette["text"]
            p.font.name = "Calibri"
            top += 1.25


# ------------------------------------------------------------
# LAYOUT 3 — Highlight (birinchi fikr katta, qolgani ro'yxat)
# ------------------------------------------------------------
def _layout_highlight(slide, bullets, palette):
    if not bullets:
        return
    highlight, rest = bullets[0], bullets[1:]

    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.5), Inches(1.95), Inches(10.3), Inches(1.6))
    card.fill.solid()
    card.fill.fore_color.rgb = palette["content_bg"]
    card.line.color.rgb = palette["accent_light"]
    card.line.width = Pt(1.5)
    card.shadow.inherit = False
    tf = card.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    tf.margin_left = Inches(0.35)
    tf.margin_right = Inches(0.35)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.text = highlight
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.italic = True
    p.font.color.rgb = palette["accent"]
    p.font.name = "Calibri"

    top = 4.0
    for bullet in rest:
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1.6), Inches(top + 0.08), Inches(0.14), Inches(0.14))
        dot.fill.solid()
        dot.fill.fore_color.rgb = palette["accent"]
        dot.line.fill.background()
        dot.shadow.inherit = False

        tb = _add_textbox(slide, Inches(1.95), Inches(top - 0.08), Inches(9.8), Inches(0.75), shrink_to_fit=True)
        tp = tb.text_frame.paragraphs[0]
        tp.text = bullet
        tp.font.size = Pt(15)
        tp.font.color.rgb = palette["text"]
        tp.font.name = "Calibri"
        top += 0.85


# ------------------------------------------------------------
# LAYOUT 4 — Kartalar grid (2 ustunli, raqamli kartalar)
# ------------------------------------------------------------
def _layout_cards(slide, bullets, palette):
    cols = 2
    rows_count = (len(bullets) + 1) // cols
    card_w, card_h = 5.15, min(2.3, 4.9 / max(rows_count, 1))
    gap_x, gap_y = 0.6, 0.25
    start_x, start_y = 1.3, 1.95

    for i, bullet in enumerate(bullets):
        col = i % cols
        row = i // cols
        x = start_x + col * (card_w + gap_x)
        y = start_y + row * (card_h + gap_y)

        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(card_w), Inches(card_h))
        card.fill.solid()
        card.fill.fore_color.rgb = palette["content_bg"]
        card.line.color.rgb = palette["accent_light"]
        card.line.width = Pt(1.0)
        card.shadow.inherit = False

        num_badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + 0.18), Inches(y + card_h / 2 - 0.22), Inches(0.44), Inches(0.44))
        num_badge.fill.solid()
        num_badge.fill.fore_color.rgb = palette["accent"]
        num_badge.line.fill.background()
        num_badge.shadow.inherit = False
        nbp = num_badge.text_frame.paragraphs[0]
        nbp.text = str(i + 1)
        nbp.alignment = PP_ALIGN.CENTER
        nbp.font.size = Pt(15)
        nbp.font.bold = True
        nbp.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

        tb = _add_textbox(slide, Inches(x + 0.8), Inches(y + 0.08), Inches(card_w - 1.0), Inches(card_h - 0.16),
                           anchor=MSO_ANCHOR.MIDDLE, shrink_to_fit=True)
        p = tb.text_frame.paragraphs[0]
        p.text = bullet
        p.font.size = Pt(13)
        p.font.color.rgb = palette["text"]
        p.font.name = "Calibri"


# ------------------------------------------------------------
# LAYOUT 5 — Timeline (gorizontal bosqichlar)
# ------------------------------------------------------------
def _layout_timeline(slide, bullets, palette):
    n = max(len(bullets), 1)
    usable_w = 10.6
    start_x = 1.35
    step_x = usable_w / n
    line_y = 3.6

    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(start_x), Inches(line_y), Inches(usable_w), Pt(3))
    line.fill.solid()
    line.fill.fore_color.rgb = palette["accent_light"]
    line.line.fill.background()
    line.shadow.inherit = False

    for i, bullet in enumerate(bullets):
        cx = start_x + step_x * i + step_x / 2
        node = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 0.22), Inches(line_y - 0.19), Inches(0.44), Inches(0.44))
        node.fill.solid()
        node.fill.fore_color.rgb = palette["accent"]
        node.line.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        node.line.width = Pt(2)
        node.shadow.inherit = False
        np_ = node.text_frame.paragraphs[0]
        np_.text = str(i + 1)
        np_.alignment = PP_ALIGN.CENTER
        np_.font.size = Pt(14)
        np_.font.bold = True
        np_.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

        text_top = line_y + 0.55 if i % 2 == 0 else line_y - 1.75
        tb = _add_textbox(slide, Inches(cx - step_x / 2 + 0.05), Inches(text_top), Inches(step_x - 0.1), Inches(1.65),
                           shrink_to_fit=True)
        p = tb.text_frame.paragraphs[0]
        p.text = bullet
        p.font.size = Pt(12)
        p.font.color.rgb = palette["text"]
        p.font.name = "Calibri"
        p.alignment = PP_ALIGN.CENTER


# ------------------------------------------------------------
# LAYOUT 6 — Taqqoslash (chap/o'ng panel)
# ------------------------------------------------------------
def _layout_comparison(slide, bullets, palette):
    mid = (len(bullets) + 1) // 2
    left_items, right_items = bullets[:mid], bullets[mid:]

    left_panel = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(1.75), Inches(6.4), Inches(5.75))
    left_panel.fill.solid()
    left_panel.fill.fore_color.rgb = palette["accent"]
    left_panel.line.fill.background()
    left_panel.shadow.inherit = False

    right_panel = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.4), Inches(1.75), Inches(6.933), Inches(5.75))
    right_panel.fill.solid()
    right_panel.fill.fore_color.rgb = palette["content_bg"]
    right_panel.line.fill.background()
    right_panel.shadow.inherit = False

    badge = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(6.1), Inches(3.9), Inches(0.6), Inches(0.6))
    badge.fill.solid()
    badge.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    badge.line.color.rgb = palette["accent"]
    badge.line.width = Pt(2)
    badge.shadow.inherit = False
    bp = badge.text_frame.paragraphs[0]
    bp.text = "VS"
    bp.alignment = PP_ALIGN.CENTER
    bp.font.size = Pt(14)
    bp.font.bold = True
    bp.font.color.rgb = palette["accent"]

    left_row_h = min(1.15, 5.4 / max(len(left_items), 1))
    top = 2.1
    for bullet in left_items:
        tb = _add_textbox(slide, Inches(0.55), Inches(top), Inches(5.4), Inches(left_row_h), shrink_to_fit=True)
        p = tb.text_frame.paragraphs[0]
        p.text = f"• {bullet}"
        p.font.size = Pt(14)
        p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        p.font.name = "Calibri"
        top += left_row_h

    right_row_h = min(1.15, 5.4 / max(len(right_items), 1))
    top = 2.1
    for bullet in right_items:
        tb = _add_textbox(slide, Inches(7.0), Inches(top), Inches(5.9), Inches(right_row_h), shrink_to_fit=True)
        p = tb.text_frame.paragraphs[0]
        p.text = f"• {bullet}"
        p.font.size = Pt(14)
        p.font.color.rgb = palette["text"]
        p.font.name = "Calibri"
        top += right_row_h


# ------------------------------------------------------------
# LAYOUT 7 — Katta iqtibos paneli (chapda rangli panel, o'ngda ro'yxat)
# ------------------------------------------------------------
def _layout_quote(slide, bullets, palette):
    if not bullets:
        return
    main, rest = bullets[0], bullets[1:]

    panel = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(1.75), Inches(4.6), Inches(5.75))
    panel.fill.solid()
    panel.fill.fore_color.rgb = palette["dark"]
    panel.line.fill.background()
    panel.shadow.inherit = False

    quote_mark = _add_textbox(slide, Inches(0.35), Inches(2.0), Inches(1.2), Inches(1.2))
    qp = quote_mark.text_frame.paragraphs[0]
    qp.text = "“"
    qp.font.size = Pt(60)
    qp.font.bold = True
    qp.font.color.rgb = palette["accent_light"]

    main_box = _add_textbox(slide, Inches(0.4), Inches(3.1), Inches(3.8), Inches(3.6), shrink_to_fit=True)
    mp = main_box.text_frame.paragraphs[0]
    mp.text = main
    mp.font.size = Pt(20)
    mp.font.bold = True
    mp.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    mp.font.name = "Calibri"

    top = 2.15
    for bullet in rest:
        dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(5.1), Inches(top + 0.08), Inches(0.14), Inches(0.14))
        dot.fill.solid()
        dot.fill.fore_color.rgb = palette["accent"]
        dot.line.fill.background()
        dot.shadow.inherit = False

        tb = _add_textbox(slide, Inches(5.45), Inches(top - 0.08), Inches(7.4), Inches(0.95), shrink_to_fit=True)
        tp = tb.text_frame.paragraphs[0]
        tp.text = bullet
        tp.font.size = Pt(15)
        tp.font.color.rgb = palette["text"]
        tp.font.name = "Calibri"
        top += 1.05


# ------------------------------------------------------------
# Layout tanlash — bullet soniga qarab mos dizaynlarni aylantirib beradi
# ------------------------------------------------------------
def _pick_layout(idx: int, bullets: list):
    n = len(bullets)
    if n <= 1:
        candidates = [_layout_quote, _layout_highlight]
    elif n == 2:
        candidates = [_layout_comparison, _layout_highlight, _layout_quote]
    elif n in (3, 4):
        candidates = [_layout_timeline, _layout_cards, _layout_comparison, _layout_rows, _layout_two_column]
    elif n == 5:
        candidates = [_layout_cards, _layout_comparison, _layout_rows, _layout_two_column]
    else:
        candidates = [_layout_cards, _layout_two_column, _layout_rows]
    return candidates[(idx - 1) % len(candidates)]


def _sanitize_filename(name: str, fallback: str = "prezentatsiya") -> str:
    name = (name or "").strip()
    name = re.sub(r'[\\/:*?"<>|]+', "", name)
    name = re.sub(r"\s+", " ", name).strip()
    if not name:
        name = fallback
    return name[:80]


def build_presentation(data: dict, palette_name: str = "midnight", output_path: str = "output.pptx") -> str:
    palette = PALETTES.get(palette_name, PALETTES["midnight"])

    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank_layout = prs.slide_layouts[6]

    _build_title_slide(prs, blank_layout, data, palette)

    slides = data.get("slides", [])
    total = len(slides) + 2

    for idx, item in enumerate(slides, start=1):
        s = prs.slides.add_slide(blank_layout)
        _set_background(s, palette["content_bg"])

        bullets = item.get("bullets", [])
        layout_fn = _pick_layout(idx, bullets)

        # taqqoslash/iqtibos kabi to'liq-fon layout-lar o'z fonini o'zi chizadi;
        # bunday holda header pastroq va oq rangda chiziladi.
        if layout_fn in (_layout_comparison, _layout_quote):
            layout_fn(s, bullets, palette)
            title_box = _add_textbox(s, Inches(0.5), Inches(0.55), Inches(12.3), Inches(1.0))
            tp = title_box.text_frame.paragraphs[0]
            tp.text = item.get("title", "")
            tp.font.size = Pt(28)
            tp.font.bold = True
            tp.font.color.rgb = palette["text"]
            tp.font.name = "Calibri"
        else:
            _slide_header(s, idx, item.get("title", ""), palette, total)
            layout_fn(s, bullets, palette)

        if item.get("notes"):
            s.notes_slide.notes_text_frame.text = item["notes"]

    _build_end_slide(prs, blank_layout, palette)

    prs.save(output_path)
    return output_path


# ============================================================
# 4) TELEGRAM BOT (aiogram 3)
# ============================================================

bot = Bot(token=TELEGRAM_BOT_TOKEN)
dp = Dispatcher(storage=MemoryStorage())

TMP_DIR = "tmp_presentations"
os.makedirs(TMP_DIR, exist_ok=True)


class PresoStates(StatesGroup):
    waiting_topic = State()
    waiting_slide_count = State()
    waiting_palette = State()


def slide_count_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="5 ta", callback_data="count_5"),
                InlineKeyboardButton(text="8 ta", callback_data="count_8"),
                InlineKeyboardButton(text="12 ta", callback_data="count_12"),
            ]
        ]
    )


def palette_keyboard() -> InlineKeyboardMarkup:
    buttons = [
        InlineKeyboardButton(text=PALETTES[k]["label"], callback_data=f"palette_{k}")
        for k in PALETTES
    ]
    rows = [buttons[i:i + 2] for i in range(0, len(buttons), 2)]
    return InlineKeyboardMarkup(inline_keyboard=rows)


@dp.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "Salom! 👋 Men mavzu asosida PowerPoint (.pptx) taqdimot tayyorlab beraman.\n\n"
        "Prezentatsiya qanday mavzuda bo'lishini yozing.\n"
        "Masalan: <i>«O'zbekistonda IT sohasining rivojlanishi»</i>\n\n"
        "Istalgan vaqtda /cancel bilan bekor qilishingiz mumkin.",
        parse_mode="HTML",
    )
    await state.set_state(PresoStates.waiting_topic)


@dp.message(Command("help"))
async def cmd_help(message: Message):
    await message.answer(
        "/start — yangi prezentatsiya boshlash\n"
        "/cancel — joriy jarayonni bekor qilish\n"
        "Shunchaki mavzuni yozing, keyin slaydlar sonini va rang sxemasini tanlaysiz."
    )


@dp.message(Command("cancel"))
async def cmd_cancel(message: Message, state: FSMContext):
    current = await state.get_state()
    if current is None:
        await message.answer("Bekor qilinadigan jarayon yo'q. /start bilan boshlashingiz mumkin.")
        return
    await state.clear()
    await message.answer("Bekor qilindi. Yangidan boshlash uchun /start yuboring.")


@dp.message(PresoStates.waiting_topic, F.text)
async def handle_topic(message: Message, state: FSMContext):
    topic = message.text.strip()
    if len(topic) < 3:
        await message.answer("Mavzuni biroz batafsilroq yozing 🙂")
        return
    if len(topic) > 300:
        await message.answer("Mavzu juda uzun ekan, biroz qisqartiring 🙂")
        return

    await state.update_data(topic=topic)
    await message.answer("Nechta slayd bo'lsin?", reply_markup=slide_count_keyboard())
    await state.set_state(PresoStates.waiting_slide_count)


@dp.message(PresoStates.waiting_slide_count)
async def handle_slide_count_wrong_input(message: Message):
    await message.answer("Iltimos, yuqoridagi tugmalardan birini tanlang 👆")


@dp.message(PresoStates.waiting_palette)
async def handle_palette_wrong_input(message: Message):
    await message.answer("Iltimos, yuqoridagi rang tugmalaridan birini tanlang 👆")


@dp.callback_query(PresoStates.waiting_slide_count, F.data.startswith("count_"))
async def handle_slide_count(callback: CallbackQuery, state: FSMContext):
    count = int(callback.data.split("_")[1])
    await state.update_data(num_slides=count)
    await callback.message.edit_text("Rang sxemasini tanlang:")
    await callback.message.answer("👇", reply_markup=palette_keyboard())
    await state.set_state(PresoStates.waiting_palette)
    await callback.answer()


@dp.callback_query(PresoStates.waiting_palette, F.data.startswith("palette_"))
async def handle_palette(callback: CallbackQuery, state: FSMContext):
    palette = callback.data.split("_")[1]
    data = await state.get_data()
    topic = data.get("topic")
    num_slides = data.get("num_slides", 8)

    if not topic:
        await callback.answer()
        await callback.message.edit_text("Sessiya eskirgan ko'rinadi. /start bilan qaytadan boshlang.")
        await state.clear()
        return

    await callback.answer()
    await callback.message.edit_text("⏳ Tayyorlanmoqda... Bu bir necha soniya vaqt oladi.")

    output_path = os.path.join(TMP_DIR, f"{uuid.uuid4().hex}.pptx")
    try:
        content = await generate_presentation_content(topic, num_slides=num_slides)
        build_presentation(content, palette_name=palette, output_path=output_path)

        safe_name = _sanitize_filename(content.get("title"))
        file = FSInputFile(output_path, filename=f"{safe_name}.pptx")
        await callback.message.answer_document(
            file, caption=f"✅ «{content.get('title')}» tayyor!"
        )
    except ContentGenerationError as e:
        logger.error("Kontent generatsiya xatosi: %s", e)
        await callback.message.answer(
            "❌ Kontent yaratishda xatolik yuz berdi. Birozdan so'ng qayta urinib ko'ring."
        )
    except Exception:
        logger.exception("Kutilmagan xatolik")
        await callback.message.answer("❌ Kutilmagan xatolik yuz berdi. Qayta urinib ko'ring.")
    finally:
        if os.path.exists(output_path):
            os.remove(output_path)
        await state.clear()


@dp.message()
async def fallback(message: Message, state: FSMContext):
    current = await state.get_state()
    if current is None:
        await message.answer("Boshlash uchun /start buyrug'ini yuboring.")


async def main():
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
