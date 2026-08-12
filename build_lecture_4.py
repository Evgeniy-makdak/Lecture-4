#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Лекция 4 (внеплановая): Свет как поток фотонов — энергия, длина волны и выбор лазера.
Источник: «Лекция_4_Свет как поток фотонов.docx»
"""

import os
import re
from datetime import datetime

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib.enums import TA_JUSTIFY
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Image as RLImage, KeepTogether
from reportlab.lib.colors import darkgray, gray
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

from PIL import Image, ImageDraw, ImageFont


BASE = os.path.dirname(os.path.abspath(__file__))
PPTX_PATH = os.path.join(BASE, "Лекция_4_Свет_как_поток_фотонов.pptx")
PDF_PATH = os.path.join(BASE, "Лекция_4_Раскадровка_для_лектора.pdf")


def _detect_font():
    for p in [
        os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "arial.ttf"),
        os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "segoeui.ttf"),
    ]:
        if os.path.exists(p):
            bold = p.replace("arial.ttf", "arialbd.ttf").replace("segoeui.ttf", "segoeuib.ttf")
            return p, bold if os.path.exists(bold) else p
    return None, None


def _detect_math_font():
    windir = os.environ.get("WINDIR", r"C:\Windows")
    for p in [
        os.path.join(windir, "Fonts", "timesi.ttf"),
        os.path.join(windir, "Fonts", "cambriai.ttf"),
        os.path.join(windir, "Fonts", "times.ttf"),
    ]:
        if os.path.exists(p):
            return p
    return None


FONT_PATH, FONT_BOLD_PATH = _detect_font()
MATH_FONT_PATH = _detect_math_font()
if FONT_PATH:
    pdfmetrics.registerFont(TTFont("CyrFont", FONT_PATH))
    pdfmetrics.registerFont(TTFont("CyrFontBold", FONT_BOLD_PATH or FONT_PATH))
    PDF_FONT, PDF_FONT_BOLD = "CyrFont", "CyrFontBold"
else:
    PDF_FONT, PDF_FONT_BOLD = "Helvetica", "Helvetica-Bold"

if MATH_FONT_PATH:
    pdfmetrics.registerFont(TTFont("MathFont", MATH_FONT_PATH))
    PDF_MATH = "MathFont"
else:
    PDF_MATH = PDF_FONT


def _pil_font(size=14, bold=False):
    cands = []
    if bold:
        cands += [
            os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "arialbd.ttf"),
            os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "segoeuib.ttf"),
        ]
    cands += [FONT_PATH, os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "arial.ttf")]
    for p in cands:
        if p and os.path.exists(p):
            try:
                return ImageFont.truetype(p, size=size)
            except OSError:
                pass
    return ImageFont.load_default()


def _tw(d, text, font):
    try:
        return int(d.textlength(text, font=font))
    except Exception:
        return len(text) * 7


def _draw_sup(d, x, y, base, sup, font, color="#333"):
    fs = _pil_font(max(8, getattr(font, "size", 12) - 3))
    d.text((x, y), base, fill=color, font=font)
    ox = x + _tw(d, base, font)
    d.text((ox, y - 4), sup, fill=color, font=fs)
    return ox + _tw(d, sup, fs)


def pretty_math(text):
    """Безопасные замены для PPTX: избегаем символов, которые дают квадратики в части шрифтов."""
    if not text:
        return text
    t = text
    t = t.replace("lambda", "λ").replace("Lambda", "λ")
    t = t.replace("Delta E", "ΔE")
    # степени через unicode, где Calibri/Cambria обычно справляются
    def _to_sup(m):
        s = m.group(1)
        table = str.maketrans("0123456789+-", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻")
        return s.translate(table)
    t = re.sub(r"\^(-?\d+)", _to_sup, t)
    return t


def pdf_sub(text):
    """Кириллица + индексы/степени для ReportLab; греческие — MathFont."""
    if not text:
        return text

    def math_ch(ch):
        return f'<font name="{PDF_MATH}"><i>{ch}</i></font>'

    t = text
    t = t.replace("CO₂", "CO<sub>2</sub>").replace("CO2", "CO<sub>2</sub>")
    t = t.replace("M²", "M<sup>2</sup>").replace("M^2", "M<sup>2</sup>")
    t = t.replace("−", "-")
    t = t.replace("·", "&middot;")
    # Научная запись 10^-19 / 10⁻¹⁹
    t = re.sub(r"10\^(-?\d+)", r"10<sup>\1</sup>", t)
    uni_sup = str.maketrans({
        "⁰": "<sup>0</sup>", "¹": "<sup>1</sup>", "²": "<sup>2</sup>", "³": "<sup>3</sup>",
        "⁴": "<sup>4</sup>", "⁵": "<sup>5</sup>", "⁶": "<sup>6</sup>", "⁷": "<sup>7</sup>",
        "⁸": "<sup>8</sup>", "⁹": "<sup>9</sup>", "⁺": "<sup>+</sup>", "⁻": "<sup>-</sup>",
    })
    t = t.translate(uni_sup)
    for ch in ("ν", "ω", "π", "λ", "Λ", "ħ", "Δ"):
        t = t.replace(ch, math_ch(ch))
    # HTML уже вставленные теги не трогаем
    return t


def save_pil_image(draw_fn, path):
    img = draw_fn()
    img.save(path, "PNG")
    return path


# ── Диаграммы ─────────────────────────────────────────────────────────────

def draw_photon_energy_pil():
    """E = hc/λ: сравнение 1070 нм и 355 нм."""
    img = Image.new("RGB", (580, 400), "white")
    d = ImageDraw.Draw(img)
    fh, f, fs = _pil_font(14, True), _pil_font(12), _pil_font(10)

    d.text((12, 8), "Энергия фотона и длина волны", fill="#333", font=fh)
    d.text((12, 36), "E = h * nu = h * c / lambda", fill="#1565c0", font=f)
    d.text((12, 58), "h ~ 6.63e-34 J*s;  1 eV ~ 1.6e-19 J", fill="#666", font=fs)

    # Две колонки
    d.rectangle([(20, 100), (270, 340)], outline="#1565c0", width=2)
    d.rectangle([(300, 100), (550, 340)], outline="#e64a19", width=2)

    d.text((40, 115), "Волоконный лазер", fill="#1565c0", font=f)
    d.text((40, 145), "lambda = 1070 nm  (NIR)", fill="#333", font=fs)
    d.text((40, 175), "E ~ 1.16 eV", fill="#1565c0", font=fh)
    d.text((40, 210), "Тепловое взаимодействие", fill="#666", font=fs)
    d.text((40, 235), "SLM / металлы", fill="#666", font=fs)

    d.text((320, 115), "UV-лазер (SLA)", fill="#e64a19", font=f)
    d.text((320, 145), "lambda = 355 nm  (UV)", fill="#333", font=fs)
    d.text((320, 175), "E ~ 3.5 eV", fill="#e64a19", font=fh)
    d.text((320, 210), "Фотохимия / разрыв связей", fill="#666", font=fs)
    d.text((320, 235), "SLA / фотополимеры", fill="#666", font=fs)

    d.text((140, 360), "Короче lambda  =>  больше энергия фотона", fill="#c62828", font=fs)
    return img


def draw_em_spectrum_pil():
    """Шкала УФ / видимый / ИК + маркеры лазеров."""
    img = Image.new("RGB", (580, 400), "white")
    d = ImageDraw.Draw(img)
    fh, f, fs = _pil_font(14, True), _pil_font(11), _pil_font(9)

    d.text((12, 8), "Шкала излучений (технологический взгляд)", fill="#333", font=fh)

    # Полоса спектра
    y0, y1 = 90, 150
    # UV
    d.rectangle([(30, y0), (140, y1)], fill="#7b1fa2", outline="#4a148c", width=1)
    d.text((55, y0 + 18), "UV", fill="white", font=f)
    # Visible rainbow-ish
    colors = ["#9c27b0", "#3f51b5", "#03a9f4", "#4caf50", "#ffeb3b", "#ff9800", "#f44336"]
    x = 140
    w = 180 // len(colors)
    for c in colors:
        d.rectangle([(x, y0), (x + w, y1)], fill=c, outline=c)
        x += w
    d.text((175, y0 + 18), "Visible", fill="white", font=f)
    # IR
    d.rectangle([(320, y0), (550, y1)], fill="#bf360c", outline="#870000", width=1)
    d.text((400, y0 + 18), "IR", fill="white", font=f)

    d.text((40, 160), "<380 nm", fill="#7b1fa2", font=fs)
    d.text((175, 160), "380-700 nm", fill="#333", font=fs)
    d.text((400, 160), ">700 nm", fill="#bf360c", font=fs)

    # Markers
    d.ellipse([(55, 200), (70, 215)], fill="#7b1fa2")
    d.text((80, 198), "UV SLA ~355 nm", fill="#333", font=fs)
    d.ellipse([(200, 230), (215, 245)], fill="#4caf50")
    d.text((225, 228), "Green ~515-532 nm (Al/Cu)", fill="#333", font=fs)
    d.ellipse([(360, 200), (375, 215)], fill="#e64a19")
    d.text((385, 198), "Fiber ~1070 nm", fill="#333", font=fs)
    d.ellipse([(470, 230), (485, 245)], fill="#870000")
    d.text((40, 268), "CO2 ~10.6 um (10600 nm) — дальний IR", fill="#333", font=fs)

    d.rectangle([(30, 300), (550, 370)], outline="#ccc", width=1)
    d.text((40, 310), "Волоконный (Yb): ~1070 nm |  CO2: 10.6 um |  UV SLA: ~355 nm", fill="#1565c0", font=fs)
    d.text((40, 338), "Выбор диапазона = выбор механизма взаимодействия с материалом", fill="#c62828", font=fs)
    return img


def draw_two_mechanisms_pil():
    """Фотохимия vs тепловой механизм."""
    img = Image.new("RGB", (580, 400), "white")
    d = ImageDraw.Draw(img)
    fh, f, fs = _pil_font(13, True), _pil_font(11), _pil_font(9)

    d.text((12, 6), "Два механизма: фотохимия и тепло", fill="#333", font=fh)

    # Left: photochemical barrier
    d.rectangle([(15, 40), (285, 380)], outline="#7b1fa2", width=2)
    d.text((35, 50), "1. Фотохимический (UV)", fill="#7b1fa2", font=f)
    # barrier
    d.line([(50, 280), (50, 120), (120, 120), (120, 200), (220, 200), (220, 280)], fill="#7b1fa2", width=2)
    d.text((125, 95), "барьер", fill="#7b1fa2", font=fs)
    # photon arrow over barrier
    d.line([(80, 260), (160, 90)], fill="#e64a19", width=2)
    d.polygon([(155, 100), (168, 85), (148, 88)], fill="#e64a19")
    d.text((150, 70), "1 UV-фотон", fill="#e64a19", font=fs)
    d.text((35, 300), "E_ph >= E_активации", fill="#333", font=fs)
    d.text((35, 322), "разрыв связи -> радикалы", fill="#666", font=fs)
    d.text((35, 344), "полимеризация (SLA)", fill="#666", font=fs)

    # Right: thermal heating
    d.rectangle([(295, 40), (565, 380)], outline="#e64a19", width=2)
    d.text((315, 50), "2. Тепловой (IR)", fill="#e64a19", font=f)
    # T(t) rising curve
    pts = [(330, 260), (370, 240), (410, 200), (450, 160), (500, 120), (540, 100)]
    d.line(pts, fill="#e64a19", width=2)
    d.line([(330, 280), (540, 280)], fill="#999", width=1)
    d.line([(330, 280), (330, 90)], fill="#999", width=1)
    d.text((535, 270), "t", fill="#666", font=fs)
    d.text((310, 85), "T", fill="#666", font=fs)
    d.text((400, 300), "много IR-фотонов", fill="#e64a19", font=fs)
    d.text((315, 322), "фононы / нагрев решётки", fill="#666", font=fs)
    d.text((315, 344), "плавление (SLM)", fill="#666", font=fs)
    return img


def draw_absorption_curves_pil():
    """Качественные кривые A(λ) для Al, стали, Ti."""
    img = Image.new("RGB", (580, 400), "white")
    d = ImageDraw.Draw(img)
    fh, f, fs = _pil_font(13, True), _pil_font(11), _pil_font(9)

    d.text((12, 6), "Спектральная поглощательная способность A(lambda)", fill="#333", font=fh)

    # axes
    ox, oy = 60, 320
    d.line([(ox, oy), (540, oy)], fill="#333", width=2)
    d.line([(ox, oy), (ox, 50)], fill="#333", width=2)
    d.text((545, 310), "lambda", fill="#333", font=fs)
    d.text((30, 40), "A", fill="#333", font=fs)
    d.text((100, 335), "0.2 um", fill="#666", font=fs)
    d.text((280, 335), "1.07 um", fill="#666", font=fs)
    d.text((470, 335), "10.6 um", fill="#666", font=fs)

    # vertical markers at ~1.07 and 10.6
    x1070 = 300
    x10600 = 500
    d.line([(x1070, 50), (x1070, oy)], fill="#bbb", width=1)
    d.line([(x10600, 50), (x10600, oy)], fill="#bbb", width=1)

    # Steel - medium
    steel = [(80, 180), (150, 160), (220, 170), (x1070, 150), (400, 170), (x10600, 200)]
    d.line(steel, fill="#1565c0", width=2)
    # Ti - higher
    ti = [(80, 140), (150, 120), (220, 130), (x1070, 110), (400, 140), (x10600, 180)]
    d.line(ti, fill="#2e7d32", width=2)
    # Al - low
    al = [(80, 280), (150, 270), (220, 275), (x1070, 285), (400, 290), (x10600, 300)]
    d.line(al, fill="#c62828", width=2)

    # legend boxes
    d.text((70, 360), "Ti (зелёный)", fill="#2e7d32", font=fs)
    d.text((180, 360), "Сталь (синий)", fill="#1565c0", font=fs)
    d.text((310, 360), "Al (красный, низкое A)", fill="#c62828", font=fs)

    d.text((70, 55), "A(1 um): Ti 40-60% | Steel 30-50% | Al 5-10%", fill="#333", font=fs)
    return img


def draw_laser_choice_pil():
    """Критерии выбора + стратегии для Al."""
    img = Image.new("RGB", (580, 400), "white")
    d = ImageDraw.Draw(img)
    fh, f, fs = _pil_font(13, True), _pil_font(11), _pil_font(9)

    d.text((12, 6), "Выбор лазера и обход проблемы алюминия", fill="#333", font=fh)

    d.rectangle([(15, 40), (280, 200)], outline="#1565c0", width=2)
    d.text((25, 50), "SLM (металлы)", fill="#1565c0", font=f)
    d.text((25, 80), "Волоконный ~1 um", fill="#333", font=fs)
    d.text((25, 105), "- A достаточно для Fe/Ti/Ni", fill="#666", font=fs)
    d.text((25, 128), "- M2 ~ 1.2-1.5 (качество пучка)", fill="#666", font=fs)
    d.text((25, 151), "- волокно, компактность", fill="#666", font=fs)

    d.rectangle([(300, 40), (565, 200)], outline="#7b1fa2", width=2)
    d.text((310, 50), "SLA (полимеры)", fill="#7b1fa2", font=f)
    d.text((310, 80), "UV ~355 nm", fill="#333", font=fs)
    d.text((310, 105), "- фотоинициация", fill="#666", font=fs)
    d.text((310, 128), "- не нагрев, а химия", fill="#666", font=fs)

    d.rectangle([(15, 220), (565, 380)], outline="#e64a19", width=2)
    d.text((25, 230), "Алюминий при 1 um: низкое A + высокая теплопроводность", fill="#e64a19", font=f)
    d.text((25, 265), "1) Зелёный лазер 515-532 nm (выше A)", fill="#333", font=fs)
    d.text((25, 290), "2) Подогрев платформы 150-200 C", fill="#333", font=fs)
    d.text((25, 315), "3) Выше плотность мощности", fill="#333", font=fs)
    d.text((25, 340), "4) Ниже скорость сканирования", fill="#333", font=fs)
    return img


# ── Раскадровка ───────────────────────────────────────────────────────────

READING_WPM = 130

SECTION_STAGE = {
    "1. ТИТУЛЬНЫЙ": (0.0, "Пауза на вход: слайд титула."),
    "2. ПЛАН ЛЕКЦИИ": (0.0, "Показать пять пунктов плана на слайде."),
    "3. ЧАСТОТА, ДЛИНА ВОЛНЫ И ЭНЕРГИЯ ФОТОНА": (
        0.0,
        "Доска: E = h*nu = h*c/lambda; примеры 1070 нм (~1.16 эВ) и 355 нм (~3.5 эВ).",
    ),
    "4. ШКАЛА ЭЛЕКТРОМАГНИТНЫХ ИЗЛУЧЕНИЙ": (
        0.0,
        "Доска: UV / Visible / IR; маркеры 355 нм, 1070 нм, 10.6 мкм.",
    ),
    "5. ДВА МЕХАНИЗМА: ФОТОХИМИЧЕСКИЙ И ТЕПЛОВОЙ": (
        0.0,
        "Доска: барьер + один UV-фотон; график T(t) от многих IR-фотонов; SLA vs SLM.",
    ),
    "6. СПЕКТРАЛЬНАЯ ПОГЛОЩАТЕЛЬНАЯ СПОСОБНОСТЬ": (
        0.0,
        "Доска: качественные A(lambda) для Al / стали / Ti; точки 1.07 и 10.6 мкм.",
    ),
    "7. ПРАКТИЧЕСКИЕ КРИТЕРИИ ВЫБОРА ЛАЗЕРА": (
        0.0,
        "Доска: четыре стратегии для алюминия.",
    ),
    "8. ИТОГИ ЛЕКЦИИ": (0.0, "Четыре тезиса; закрытие."),
    "9. БОНУС / ВОПРОСЫ": (0.0, "Вопрос про зелёный лазер 532 нм."),
}


def _count_words(text):
    return len(re.findall(r"[A-Za-zА-Яа-яЁё0-9]+(?:[-'][A-Za-zА-Яа-яЁё0-9]+)*", text))


def _fmt_clock(minutes):
    sec = max(0, int(round(minutes * 60)))
    return f"{sec // 60:02d}:{sec % 60:02d}"


def _fmt_duration(minutes):
    sec = max(0, int(round(minutes * 60)))
    if sec < 60:
        return f"{sec} сек"
    half = round(minutes * 2) / 2
    if half == int(half):
        return f"{int(half)} мин"
    return f"{str(half).replace('.', ',')} мин"


def _time_script(blocks):
    out = []
    cum = 0.0
    total_words = 0
    total_read = 0.0
    total_pause = 0.0
    for title, timing, paragraphs in blocks:
        words = sum(_count_words(p) for p in paragraphs)
        total_words += words
        pause_min, cue = SECTION_STAGE.get(title, (0.0, ""))
        if timing != "auto":
            m = re.search(r"(\d\d:\d\d)\s*[–-]\s*(\d\d:\d\d)", timing)
            wall_min = None
            if m:
                def _to_min(x):
                    hh, mm = x.split(":")
                    return int(hh) * 60 + int(mm)
                wall_min = max(0.0, float(_to_min(m.group(2)) - _to_min(m.group(1))))
            if wall_min is None:
                wall_min = words / READING_WPM + float(pause_min)
            read_min = words / READING_WPM
            total_read += float(read_min)
            total_pause += max(0.0, float(wall_min) - float(read_min))
            out.append((title, timing, paragraphs, cue))
            cum += float(wall_min)
        else:
            read_min = words / READING_WPM
            wall_min = read_min + pause_min
            total_read += read_min
            total_pause += pause_min
            start, end = cum, cum + wall_min
            label = (
                f"{_fmt_clock(start)} – {_fmt_clock(end)} "
                f"(стенка {_fmt_duration(wall_min)} = чтение {_fmt_duration(read_min)}"
                f" + доска/паузы {_fmt_duration(pause_min)})"
            )
            out.append((title, label, paragraphs, cue))
            cum = end
    return out, total_words, cum, total_read, total_pause


SCRIPT = [
    ("1. ТИТУЛЬНЫЙ", "00:00 – 01:00", [
        "Добрый день, коллеги. Мы продолжаем наш курс. На прошлых занятиях мы разобрались, что свет — это особый объект, который в одних случаях ведёт себя как волна, а в других — как поток частиц. Мы выяснили, как устроен лазер и за счёт чего возникает когерентное излучение.",
        "Сегодня мы переходим к вопросу, который лежит в основе любого технологического решения: как цвет лазера, то есть длина волны его излучения, определяет, с какими материалами он может работать, а с какими — нет.",
        "Тема нашей лекции: «Свет как поток фотонов: энергия, длина волны и выбор лазера под материал».",
        "Мы перейдём от общих принципов физики лазеров к конкретным цифрам, которые вы будете видеть в технических спецификациях и которые напрямую влияют на режимы печати. Мы ответим на вопрос: почему для обработки алюминия и стали часто нужны разные лазеры, и почему стереолитография (SLA) принципиально отличается от селективного лазерного плавления (SLM) с физической точки зрения.",
    ]),
    ("2. ПЛАН ЛЕКЦИИ", "01:00 – 02:00", [
        "План сегодняшней лекции будет следующим.",
        "Первое. Мы дадим строгое определение фотону как кванту электромагнитного поля, но без излишней математики, и вспомним фундаментальную связь между его энергией и длиной волны.",
        "Второе. Мы перейдём к шкале электромагнитного излучения как к инструменту инженера-технолога: что значит «инфракрасный», «видимый» и «ультрафиолетовый» для процесса обработки.",
        "Третье. Мы разберём два ключевых механизма взаимодействия фотонов с веществом — фотохимический и тепловой. Это центральный момент лекции: именно он определяет выбор технологии печати.",
        "Четвёртое. Мы рассмотрим спектральную поглощательную способность: почему один и тот же материал по-разному откликается на разные длины волн.",
        "Пятое. На этой основе сформулируем практические критерии выбора лазерного источника для задач аддитивного производства и кратко подведём итоги.",
    ]),
    ("3. ЧАСТОТА, ДЛИНА ВОЛНЫ И ЭНЕРГИЯ ФОТОНА", "02:00 – 07:00", [
        "Начнём с базы, которую сейчас рассмотрим под новым углом.",
        "Энергия фотона — фундаментальная характеристика, определяющая, насколько «агрессивным» будет свет по отношению к веществу. В квантовой физике связь задаётся соотношением: E = h·ν, где h — постоянная Планка (~6,63×10⁻³⁴ Дж·с), а ν — частота.",
        "На практике инженеры оперируют длиной волны λ. Связь со скоростью света: λ·ν = c. Отсюда: E = h·c / λ.",
        "Смысл формулы критически важен: чем короче длина волны, тем больше энергия одного фотона.",
        "Удобная единица — электрон-вольт: 1 эВ ≈ 1,6×10⁻¹⁹ Дж.",
        "Волоконный лазер λ = 1070 нм (ближний ИК): E ≈ 1,16 эВ. УФ-лазер для SLA λ = 355 нм: E ≈ 3,5 эВ. Фотон УФ несёт примерно в три раза больше энергии. Для атомов и молекул это разница между нагревом и разрывом химических связей.",
    ]),
    ("4. ШКАЛА ЭЛЕКТРОМАГНИТНЫХ ИЗЛУЧЕНИЙ", "07:00 – 11:00", [
        "Посмотрим на шкалу электромагнитных волн как на карту технологических возможностей.",
        "Инфракрасное излучение (ИК): от 700 нм до десятков и сотен микрометров — тепловое излучение.",
        "Видимое: узкая полоса 380–700 нм.",
        "Ультрафиолетовое (УФ): короче 380 нм; может запускать химические реакции.",
        "Волоконные лазеры на иттербии: ~1070 нм (ИК). CO₂-лазеры: 10,6 мкм (дальний ИК). УФ-лазеры для SLA: ~355 нм.",
        "Почему именно эти длины волн закрепились в промышленности? Ответ — в физике взаимодействия этих фотонов с конкретными материалами.",
    ]),
    ("5. ДВА МЕХАНИЗМА: ФОТОХИМИЧЕСКИЙ И ТЕПЛОВОЙ", "11:00 – 22:00", [
        "Когда фотон попадает в материал, есть два принципиально разных способа передать энергию. Выбор зависит от того, превышает ли энергия фотона энергию активации (для фотохимии) или работу выхода (для фотоэффекта).",
        "Механизм №1 — фотохимический. Доминирует, когда энергии одного фотона достаточно, чтобы изменить электронную структуру молекулы. В SLA фотоинициаторы поглощают УФ-фотоны (~3,5 эВ), рвут слабую связь и дают свободные радикалы. Радикалы запускают полимеризацию: жидкая смола становится твёрдым пластиком.",
        "Ключ фотохимии: важен не суммарный нагрев, а количество фотонов с достаточной энергией. Слабый фотон реакцию не запустит, даже если таких фотонов будет миллиард.",
        "Механизм №2 — тепловой. Для ИК (например, 1,16 эВ у волоконного лазера) энергии обычно недостаточно, чтобы напрямую разорвать связи (связь C–C ~3,6 эВ). Энергия уходит в колебания решётки — фононы: это нагрев. В металлах сначала возбуждаются электроны проводимости, затем энергия передаётся решётке.",
        "Ключ теплового процесса: важна суммарная мощность и то, как энергия распределяется по объёму.",
        "Практический вывод: SLA нужен УФ, чтобы инициировать химию, а не кипятить смолу. SLM/DMLS нужен ИК-волоконный лазер, чтобы расплавить металл — сообщить решётке энергию перехода в жидкое состояние.",
    ]),
    ("6. СПЕКТРАЛЬНАЯ ПОГЛОЩАТЕЛЬНАЯ СПОСОБНОСТЬ", "22:00 – 32:00", [
        "Почему алюминий сложно обрабатывать волоконным лазером, а сталь — проще? Почему CO₂-лазер почти бесполезен для алюминия?",
        "Ответ — спектральная поглощательная способность A(λ): доля падающей энергии, поглощаемая материалом на данной длине волны.",
        "Металлы имеют свободные электроны (электронная плазма). Если частота света близка к собственной частоте электронов — резонанс и сильное поглощение; иначе — отражение. Поэтому металлы блестят.",
        "На λ = 1070 нм: сталь A ≈ 30–50%; титан A ≈ 40–60% (плюс низкая теплопроводность — удобно для SLM); алюминий A ≈ 5–10%, плюс высокая теплопроводность. Плохое поглощение + быстрый отвод тепла — одна из самых сложных комбинаций.",
        "На λ = 10,6 мкм у Al и Cu поглощение ещё хуже (~2–3%). Поэтому CO₂-лазер почти не используют для плавления этих металлов в SLM; его ниша — неметаллы и ряд сталей.",
    ]),
    ("7. ПРАКТИЧЕСКИЕ КРИТЕРИИ ВЫБОРА ЛАЗЕРА", "32:00 – 39:00", [
        "Для SLM металлов выбор сегодня почти однозначен: волоконный лазер ~1 мкм.",
        "Почему: приемлемое поглощение для стали, титана, Ni- и CoCr-сплавов; хорошее качество пучка (M² < 1,2–1,5); надёжность и передача по волокну.",
        "Для алюминия — физическое ограничение. Стратегии обхода: (1) зелёные/диодные лазеры 515–532 нм с более высоким A; (2) подогрев платформы 150–200 °C; (3) увеличение плотности мощности; (4) снижение скорости сканирования.",
        "Это инженерный обход ограничений, а не отмена законов физики.",
    ]),
    ("8. ИТОГИ ЛЕКЦИИ", "39:00 – 41:00", [
        "Энергия фотона обратно пропорциональна длине волны: выбирая лазер, мы выбираем энергию каждого «кирпичика» света.",
        "Механизмы различны: фотохимия (УФ, SLA) vs тепло (ИК, SLM).",
        "Спектральная поглощательная способность задаёт окно возможностей материала. Для стали и титана ИК подходит хорошо; для алюминия — плохо и требует технологических ухищрений.",
        "Выбор лазера — выбор правильной длины волны под задачу: металлы SLM — волокно ~1 мкм; фотополимеры — УФ ~355 нм.",
        "На следующей лекции — геометрическая оптика: как линзы собирают луч в пятно и как рассчитать его размер.",
    ]),
    ("9. БОНУС / ВОПРОСЫ", "41:00 – 43:00", [
        "Вопрос к следующей лекции. Для алюминия ИК-лазер неэффективен. Допустим, есть зелёный лазер λ = 532 нм. Как изменится оценка эффективности? Подумайте об этом; на следующем занятии обсудим в контексте фокусировки.",
    ]),
]


def _full_script():
    timed, *_rest = _time_script(SCRIPT)
    return timed


# ── PPTX ──────────────────────────────────────────────────────────────────

def build_pptx():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    ACCENT = RGBColor(0x00, 0x96, 0x88)
    ACCENT2 = RGBColor(0xE6, 0x4A, 0x19)
    LT = RGBColor(0xEE, 0xEE, 0xEE)
    GT = RGBColor(0x75, 0x75, 0x75)

    def abg(s):
        f = s.background.fill
        f.solid()
        f.fore_color.rgb = RGBColor(0x1A, 0x1A, 0x2E)

    def _font_for(tx):
        if any(ch in tx for ch in "νλτωħΔπ"):
            return "Cambria Math"
        return "Calibri"

    def at(s, l, t, w, h, tx, sz=18, b=False, c=LT, a=PP_ALIGN.LEFT):
        tx = pretty_math(tx)
        tb = s.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = tx
        p.font.size = Pt(sz)
        p.font.bold = b
        p.font.color.rgb = c
        p.font.name = _font_for(tx)
        p.alignment = a
        if any(ch in tx for ch in "νλ"):
            p.font.italic = True

    def bullets(s, items, left=1.5, top=1.55, w=6.2, sz=17):
        tb = s.shapes.add_textbox(Inches(left), Inches(top), Inches(w), Inches(5.5))
        tf = tb.text_frame
        tf.word_wrap = True
        for i, it in enumerate(items):
            it = pretty_math(it)
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = it
            p.font.size = Pt(sz)
            p.font.color.rgb = LT
            p.font.name = _font_for(it)
            if any(ch in it for ch in "νλ"):
                p.font.italic = True
            p.space_after = Pt(12 if w >= 10 else 6)

    def hdr(s, title, accent=ACCENT, sz=26):
        abg(s)
        at(s, 1.5, 0.30, 10.3, 0.9, pretty_math(title), sz, True)
        ln = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.5), Inches(1.22), Inches(10.3), Pt(3))
        ln.fill.solid()
        ln.fill.fore_color.rgb = accent
        ln.line.fill.background()

    tmpdir = os.path.join(BASE, "_diagrams_tmp_lecture4")
    os.makedirs(tmpdir, exist_ok=True)

    slide_defs = [
        (None, [
            ("hdr", ("1. ТИТУЛЬНЫЙ", 28)),
            ("at", (1.5, 2.0, 10.3, 1.0, "Лекция 4: свет как поток фотонов", 22)),
            ("at", (1.5, 3.0, 10.3, 1.2, "Энергия, длина волны и выбор лазера под материал", 18, False, GT)),
            ("at", (1.5, 4.4, 10.3, 1.0, "SLA vs SLM: почему нужны разные λ", 17)),
        ]),
        (None, [
            ("hdr", ("2. ПЛАН ЛЕКЦИИ", 30)),
            ("bullets", ([
                "1. Энергия фотона: E = h·ν = h·c/λ",
                "2. Шкала излучений (технологический взгляд)",
                "3. Фотохимия vs теплофизика",
                "4. Спектральная поглощательная способность A(λ)",
                "5. Выбор лазера под материал",
            ], 1.5, 1.55, 10.3, 18)),
        ]),
        (draw_photon_energy_pil, [
            ("hdr", ("3. ЭНЕРГИЯ ФОТОНА\nИ ДЛИНА ВОЛНЫ", 24), ACCENT2),
            ("bullets", ([
                "E = h·ν = h·c / λ",
                "Короче λ → больше E",
                "1070 нм → ~1,16 эВ",
                "355 нм → ~3,5 эВ",
            ], 1.5, 1.55, 5.5, 16)),
        ]),
        (draw_em_spectrum_pil, [
            ("hdr", ("4. ШКАЛА ИЗЛУЧЕНИЙ", 26), ACCENT2),
            ("bullets", ([
                "UV < 380 нм",
                "Visible 380–700 нм",
                "IR > 700 нм",
                "Fiber ~1070 нм; CO₂ 10,6 мкм; SLA ~355 нм",
            ], 1.5, 1.55, 5.5, 15)),
        ]),
        (draw_two_mechanisms_pil, [
            ("hdr", ("5. ДВА МЕХАНИЗМА", 26), ACCENT2),
            ("bullets", ([
                "UV: разрыв связи → SLA",
                "IR: нагрев решётки → SLM",
                "Нужен правильный квант энергии",
            ], 1.5, 1.55, 5.5, 16)),
        ]),
        (draw_absorption_curves_pil, [
            ("hdr", ("6. ПОГЛОЩЕНИЕ A(λ)", 26), ACCENT2),
            ("bullets", ([
                "Сталь: 30–50% @ 1 мкм",
                "Титан: 40–60% @ 1 мкм",
                "Al: 5–10% @ 1 мкм",
                "Al @ 10,6 мкм: ещё хуже",
            ], 1.5, 1.55, 5.5, 15)),
        ]),
        (draw_laser_choice_pil, [
            ("hdr", ("7. ВЫБОР ЛАЗЕРА", 26), ACCENT2),
            ("bullets", ([
                "SLM: волокно ~1 мкм",
                "SLA: UV ~355 нм",
                "Al: green / подогрев / мощность / скорость",
            ], 1.5, 1.55, 5.5, 15)),
        ]),
        (None, [
            ("hdr", ("8. ИТОГИ", 30), ACCENT2),
            ("bullets", ([
                "Выбор λ = выбор энергии фотона",
                "UV = химия (SLA); IR = тепло (SLM)",
                "A(λ) задаёт окно материала",
                "Инструмент подбирается под задачу",
            ], 1.5, 1.55, 10.3, 18)),
        ]),
        (None, [
            ("hdr", ("9. ВОПРОС К СЛЕДУЮЩЕЙ ЛЕКЦИИ", 24), ACCENT2),
            ("bullets", ([
                "Для Al ИК неэффективен",
                "Что изменит зелёный лазер 532 нм?",
                "Дальше: фокусировка и размер пятна",
            ], 1.5, 1.55, 10.3, 18)),
        ]),
    ]

    for i, (draw_fn, actions) in enumerate(slide_defs):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for act in actions:
            kind = act[0]
            if kind == "hdr":
                args = act[1]
                accent = act[2] if len(act) > 2 else ACCENT
                hdr(s, args[0], accent, args[1] if len(args) > 1 else 26)
            elif kind == "at":
                at(s, *act[1])
            elif kind == "bullets":
                a = act[1]
                if isinstance(a, tuple) and len(a) >= 5:
                    bullets(s, a[0], a[1], a[2], a[3], a[4])
                else:
                    bullets(s, a[0])
        if draw_fn:
            png = save_pil_image(draw_fn, os.path.join(tmpdir, f"diag_{i}.png"))
            s.shapes.add_picture(png, Inches(7.0), Inches(1.45), width=Inches(5.6))

    prs.save(PPTX_PATH)
    print(f"OK: {PPTX_PATH}")


def build_pdf():
    doc = SimpleDocTemplate(
        PDF_PATH, pagesize=A4,
        leftMargin=1.8 * cm, rightMargin=1.8 * cm,
        topMargin=1.3 * cm, bottomMargin=1.3 * cm,
    )
    styles = getSampleStyleSheet()
    sh2 = ParagraphStyle("H2", parent=styles["Heading2"], fontName=PDF_FONT_BOLD, fontSize=13, leading=17)
    sh3 = ParagraphStyle("H3", parent=styles["Heading3"], fontName=PDF_FONT_BOLD, fontSize=11, leading=14)
    body = ParagraphStyle("B", parent=styles["Normal"], fontName=PDF_FONT, fontSize=10, leading=13, alignment=TA_JUSTIFY)
    hint = ParagraphStyle("H", parent=styles["Normal"], fontName=PDF_FONT, fontSize=9, leading=12, textColor=darkgray, alignment=TA_JUSTIFY)
    stage = ParagraphStyle(
        "Stage", parent=styles["Normal"], fontName=PDF_FONT, fontSize=9,
        leading=12, textColor=darkgray, alignment=TA_JUSTIFY, leftIndent=6,
    )

    pdf_tmp = os.path.join(BASE, "_diagrams_tmp_lecture4_pdf")
    os.makedirs(pdf_tmp, exist_ok=True)

    diagram_for_slide = {
        "3. ЧАСТОТА, ДЛИНА ВОЛНЫ И ЭНЕРГИЯ ФОТОНА": draw_photon_energy_pil,
        "4. ШКАЛА ЭЛЕКТРОМАГНИТНЫХ ИЗЛУЧЕНИЙ": draw_em_spectrum_pil,
        "5. ДВА МЕХАНИЗМА: ФОТОХИМИЧЕСКИЙ И ТЕПЛОВОЙ": draw_two_mechanisms_pil,
        "6. СПЕКТРАЛЬНАЯ ПОГЛОЩАТЕЛЬНАЯ СПОСОБНОСТЬ": draw_absorption_curves_pil,
        "7. ПРАКТИЧЕСКИЕ КРИТЕРИИ ВЫБОРА ЛАЗЕРА": draw_laser_choice_pil,
    }

    script = _full_script()
    total_words = sum(sum(_count_words(p) for p in paras) for _, _, paras, _ in script)

    elements = []
    elements.append(Paragraph(pdf_sub("ЛЕКЦИЯ 4: СВЕТ КАК ПОТОК ФОТОНОВ"), sh2))
    elements.append(Paragraph(
        f"Раскадровка • (9 слайдов) • ~{total_words} слов • {datetime.now().strftime('%d.%m.%Y')}",
        hint,
    ))
    elements.append(Paragraph(
        "Тайминг «стенка» = произнесение текста + работа у доски/со схемой. "
        "Строки «Доска / пауза:» — ремарки лектору, не читаются вслух.",
        hint,
    ))
    elements.append(Spacer(1, 8))

    for si, (title, timing, paragraphs, cue) in enumerate(script):
        block = []
        block.append(Paragraph(pdf_sub(f"СЛАЙД: {title} | {timing}"), sh3))
        if cue:
            block.append(Paragraph(pdf_sub(f"Доска / пауза: {cue}"), stage))
        for para in paragraphs:
            block.append(Paragraph(pdf_sub(para), body))
        block.append(Spacer(1, 5))

        draw_fn = diagram_for_slide.get(title)
        if draw_fn:
            img = draw_fn()
            safe = re.sub(r"[^\w\-]+", "_", title)[:40]
            png = os.path.join(pdf_tmp, f"pdf_{safe}.png")
            img.save(png, "PNG")
            w_px, h_px = img.size
            img_w = 13 * cm
            block.append(RLImage(png, width=img_w, height=img_w * (h_px / w_px)))
            block.append(Spacer(1, 6))

        if si == len(script) - 1:
            elements.append(KeepTogether(block))
        else:
            elements.extend(block)

    def _page_num(canvas, _doc):
        canvas.saveState()
        canvas.setFont(PDF_FONT, 10)
        canvas.setFillColor(gray)
        canvas.drawCentredString(A4[0] / 2, 0.85 * cm, str(canvas.getPageNumber()))
        canvas.restoreState()

    doc.build(elements, onFirstPage=_page_num, onLaterPages=_page_num)
    print(f"OK: {PDF_PATH} (~{total_words} слов)")


if __name__ == "__main__":
    print("=" * 70)
    print("СБОРКА ЛЕКЦИИ 4")
    print("=" * 70)
    build_pptx()
    build_pdf()
    print("=" * 70)
    print("ГОТОВО")
    print("=" * 70)
