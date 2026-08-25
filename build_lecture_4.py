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
DOCX_PATH = os.path.join(BASE, "Лекция_4_Свет как поток фотонов.docx")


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
    text = _pil_safe(text)
    try:
        return int(d.textlength(text, font=font))
    except Exception:
        return len(text) * 7


def _draw_text(d, xy, text, fill, font):
    """Единая точка вывода текста на PIL-схемах (безопасная кодировка)."""
    d.text(xy, _pil_safe(text), fill=fill, font=font)


def _draw_sup(d, x, y, base, sup, font, color="#333"):
    fs = _pil_font(max(6, getattr(font, "size", 12) - 5))
    d.text((x, y), base, fill=color, font=font)
    ox = x + _tw(d, base, font)
    d.text((ox, y - 4), sup, fill=color, font=fs)
    return ox + _tw(d, sup, fs)


def _pil_greek_font(size=12):
    windir = os.environ.get("WINDIR", r"C:\Windows")
    for name in ("seguisym.ttf", "segoeui.ttf", "arial.ttf"):
        path = os.path.join(windir, "Fonts", name)
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size=size)
            except OSError:
                continue
    return _pil_font(size)


def _draw_greek(d, x, y, ch, font, color):
    """λ и др. — Segoe Symbol; ν рисуем отдельно (иначе путается с v)."""
    if ch in ("\u03bd", "ν"):
        return _draw_greek_nu(d, x, y, int(getattr(font, "size", 12) or 12), color)
    g = _pil_greek_font(int(getattr(font, "size", 12) or 12))
    d.text((x, y), ch, fill=color, font=g)
    return x + _tw(d, ch, g)


def _draw_greek_nu(d, x, y, size, color):
    """Греческая ν через supersample Segoe UI Symbol."""
    s = max(12, int(size) + 2)
    scale = 6
    path = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "seguisym.ttf")
    if not os.path.exists(path):
        path = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "arial.ttf")
    big = ImageFont.truetype(path, s * scale)
    tmp = Image.new("RGBA", (s * scale * 2, s * scale * 2), (0, 0, 0, 0))
    td = ImageDraw.Draw(tmp)
    if isinstance(color, str) and color.startswith("#"):
        hx = color[1:]
        if len(hx) == 3:
            hx = "".join(c * 2 for c in hx)
        fill = tuple(int(hx[i:i + 2], 16) for i in (0, 2, 4)) + (255,)
    else:
        fill = (0, 0, 0, 255)
    td.text((scale, scale), "\U0001D708", fill=fill, font=big)
    bbox = tmp.getbbox()
    if not bbox:
        return x + s
    glyph = tmp.crop(bbox)
    tw = max(8, glyph.width // scale)
    th = max(8, glyph.height // scale)
    glyph = glyph.resize((tw, th), Image.Resampling.LANCZOS)
    host = getattr(d, "_image", None)
    if host is not None:
        host.paste(glyph, (int(x), int(y)), glyph)
    else:
        d.bitmap((x, y), glyph.convert("L"), fill=color)
    return x + tw + 1


def pretty_math(text):
    """Безопасные замены для PPTX: избегаем символов, которые дают квадратики в части шрифтов."""
    if not text:
        return text
    t = text
    t = t.replace("lambda", "λ").replace("Lambda", "λ")
    t = t.replace("Delta E", "ΔE")
    # Индексы/степени Unicode часто дают □ в Calibri на слайдах — пишем ASCII
    t = t.replace("CO₂", "CO2").replace("CO₂", "CO2")
    t = t.replace("M²", "M2").replace("M²", "M2")
    t = t.translate(str.maketrans("₀₁₂₃₄₅₆₇₈₉", "0123456789"))
    t = t.translate(str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻", "0123456789+-"))
    # степени через ^ оставляем как есть или упрощаем
    def _to_plain(m):
        return m.group(1)
    t = re.sub(r"\^(-?\d+)", _to_plain, t)
    return t


def _pil_safe(text):
    """Текст для PIL-схем: без Unicode-индексов (иначе □ в части TTF)."""
    if not text:
        return text
    t = str(text).replace("CO₂", "CO2").replace("M²", "M2")
    t = t.translate(str.maketrans("₀₁₂₃₄₅₆₇₈₉", "0123456789"))
    t = t.translate(str.maketrans("⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻", "0123456789+-"))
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

    _draw_text(d, (12, 8), "Энергия фотона и длина волны", fill="#333", font=fh)
    # E = h·ν = h·c / λ
    x = 12
    _draw_text(d, (x, 36), "E = h·", fill="#1565c0", font=f)
    x += _tw(d, "E = h·", f)
    x = _draw_greek(d, x, 36, "\u03bd", f, "#1565c0")
    _draw_text(d, (x, 36), " = h·c / ", fill="#1565c0", font=f)
    x += _tw(d, " = h·c / ", f)
    _draw_greek(d, x, 36, "\u03bb", f, "#1565c0")
    # h ≈ 6,63×10⁻³⁴ Дж·с; 1 эВ ≈ 1,6×10⁻¹⁹ Дж
    x = 12
    _draw_text(d, (x, 58), "h ≈ 6,63×", fill="#666", font=fs)
    x += _tw(d, "h ≈ 6,63×", fs)
    x = _draw_sup(d, x, 58, "10", "-34", fs, "#666")
    _draw_text(d, (x, 58), " Дж·с;  1 эВ ≈ 1,6×", fill="#666", font=fs)
    x += _tw(d, " Дж·с;  1 эВ ≈ 1,6×", fs)
    x = _draw_sup(d, x, 58, "10", "-19", fs, "#666")
    _draw_text(d, (x, 58), " Дж", fill="#666", font=fs)

    # Две колонки: ИК — «тёплый» красный, УФ — «холодный» синий
    d.rectangle([(20, 100), (270, 340)], outline="#e64a19", width=2)
    d.rectangle([(300, 100), (550, 340)], outline="#1565c0", width=2)

    _draw_text(d, (40, 115), "Волоконный лазер", fill="#e64a19", font=f)
    x = 40
    x = _draw_greek(d, x, 145, "\u03bb", fs, "#333")
    _draw_text(d, (x, 145), " = 1070 нм  (ближний ИК)", fill="#333", font=fs)
    _draw_text(d, (40, 175), "E ≈ 1,16 эВ", fill="#e64a19", font=fh)
    _draw_text(d, (40, 210), "Тепловое взаимодействие", fill="#666", font=fs)
    _draw_text(d, (40, 235), "плавление металлов (СЛП)", fill="#666", font=fs)

    _draw_text(d, (320, 115), "УФ-лазер (стереолитография)", fill="#1565c0", font=f)
    x = 320
    x = _draw_greek(d, x, 145, "\u03bb", fs, "#333")
    _draw_text(d, (x, 145), " = 355 нм  (УФ)", fill="#333", font=fs)
    _draw_text(d, (320, 175), "E ≈ 3,5 эВ", fill="#1565c0", font=fh)
    _draw_text(d, (320, 210), "Фотохимия / разрыв связей", fill="#666", font=fs)
    _draw_text(d, (320, 235), "стереолитография / смолы", fill="#666", font=fs)

    x = 140
    _draw_text(d, (x, 360), "Короче ", fill="#c62828", font=fs)
    x += _tw(d, "Короче ", fs)
    x = _draw_greek(d, x, 360, "\u03bb", fs, "#c62828")
    _draw_text(d, (x, 360), ": больше энергия фотона", fill="#c62828", font=fs)
    return img


def draw_em_spectrum_pil():
    """Шкала УФ / видимый / ИК + маркеры лазеров."""
    img = Image.new("RGB", (580, 400), "white")
    d = ImageDraw.Draw(img)
    fh, f, fs = _pil_font(14, True), _pil_font(11), _pil_font(9)

    _draw_text(d, (12, 8), "Шкала излучений (технологический взгляд)", fill="#333", font=fh)

    # Полоса спектра
    y0, y1 = 90, 150
    # UV — «холодный» синий
    d.rectangle([(30, y0), (140, y1)], fill="#1565c0", outline="#0d47a3", width=1)
    _draw_text(d, (55, y0 + 18), "УФ", fill="white", font=f)
    # Visible rainbow-ish
    colors = ["#9c27b0", "#3f51b5", "#03a9f4", "#4caf50", "#ffeb3b", "#ff9800", "#f44336"]
    x = 140
    w = 180 // len(colors)
    for c in colors:
        d.rectangle([(x, y0), (x + w, y1)], fill=c, outline=c)
        x += w
    _draw_text(d, (165, y0 + 18), "видимый", fill="white", font=f)
    # IR — «тёплый» красный
    d.rectangle([(320, y0), (550, y1)], fill="#bf360c", outline="#870000", width=1)
    _draw_text(d, (400, y0 + 18), "ИК", fill="white", font=f)

    _draw_text(d, (40, 160), "<380 нм", fill="#1565c0", font=fs)
    _draw_text(d, (175, 160), "380–700 нм", fill="#333", font=fs)
    _draw_text(d, (400, 160), ">700 нм", fill="#bf360c", font=fs)

    # Markers
    d.ellipse([(55, 200), (70, 215)], fill="#1565c0")
    _draw_text(d, (80, 198), "УФ стереолитография ~355 нм", fill="#1565c0", font=fs)
    d.ellipse([(200, 230), (215, 245)], fill="#4caf50")
    _draw_text(d, (225, 228), "Зелёный ~515–532 нм (Al/Cu)", fill="#2e7d32", font=fs)
    d.ellipse([(360, 200), (375, 215)], fill="#e64a19")
    _draw_text(d, (385, 198), "Волокно ~1070 нм", fill="#e64a19", font=fs)
    d.ellipse([(470, 230), (485, 245)], fill="#870000")
    _draw_text(d, (40, 268), "CO₂ ~10,6 мкм (10600 нм) — дальний ИК", fill="#bf360c", font=fs)

    d.rectangle([(30, 300), (550, 370)], outline="#ccc", width=1)
    # ИК-источники — красным, УФ — синим (не одной строкой одним цветом)
    x = 40
    y = 310
    _draw_text(d, (x, y), "Волоконный (Yb): ~1070 нм", fill="#e64a19", font=fs)
    x += _tw(d, "Волоконный (Yb): ~1070 нм", fs)
    _draw_text(d, (x, y), "  |  ", fill="#666", font=fs)
    x += _tw(d, "  |  ", fs)
    _draw_text(d, (x, y), "CO₂: 10,6 мкм", fill="#e64a19", font=fs)
    x += _tw(d, "CO₂: 10,6 мкм", fs)
    _draw_text(d, (x, y), "  |  ", fill="#666", font=fs)
    x += _tw(d, "  |  ", fs)
    _draw_text(d, (x, y), "УФ стереолитография: ~355 нм", fill="#1565c0", font=fs)
    _draw_text(d, (40, 338), "Выбор диапазона = выбор механизма взаимодействия с материалом", fill="#555", font=fs)
    return img


def draw_two_mechanisms_pil():
    """Фотохимия vs тепловой механизм — с подписанными осями и смыслом панелей."""
    img = Image.new("RGB", (640, 440), "white")
    d = ImageDraw.Draw(img)
    fh, f, fs, fxs = _pil_font(13, True), _pil_font(11, True), _pil_font(9), _pil_font(8)

    _draw_text(d, (12, 6), "Два механизма взаимодействия фотона с веществом", fill="#333", font=fh)

    # ── Left: potential barrier along reaction coordinate ──
    d.rectangle([(12, 32), (310, 420)], outline="#1565c0", width=2)
    _draw_text(d, (22, 40), "Слева: фотохимический канал (УФ)", fill="#1565c0", font=f)

    # axes
    ox, oy = 55, 245
    d.line([(ox, oy), (290, oy)], fill="#666", width=1)
    d.line([(ox, oy), (ox, 78)], fill="#666", width=1)
    _draw_text(d, (248, 250), "координата\nреакции", fill="#666", font=fxs)
    _draw_text(d, (28, 78), "E", fill="#666", font=fs)

    # barrier curve
    y_ground = oy - 22
    y_barrier = oy - 150
    y_prod = oy - 48
    barrier = [
        (ox + 15, y_ground), (ox + 50, y_ground - 8),
        (ox + 85, y_barrier + 40), (ox + 115, y_barrier),
        (ox + 145, y_barrier + 40), (ox + 185, y_prod + 10),
        (ox + 225, y_prod),
    ]
    d.line(barrier, fill="#1565c0", width=2)
    # E_act horizontal
    d.line([(ox + 2, y_barrier), (ox + 115, y_barrier)], fill="#90caf9", width=1)
    _draw_text(d, (ox + 4, y_barrier - 16), "E_акт", fill="#1565c0", font=fxs)
    _draw_text(d, (ox + 18, y_ground + 4), "исходное", fill="#555", font=fxs)
    _draw_text(d, (ox + 195, y_prod + 4), "продукты", fill="#555", font=fxs)

    # Ясная вертикальная шкала энергии фотона (не «треугольник в воздухе»)
    x_ph = ox + 70
    d.line([(x_ph, y_ground), (x_ph, y_barrier - 8)], fill="#1565c0", width=2)
    # наконечники вверх/вниз = величина E_ph
    d.polygon([(x_ph, y_barrier - 10), (x_ph - 6, y_barrier + 2), (x_ph + 6, y_barrier + 2)], fill="#1565c0")
    d.polygon([(x_ph, y_ground), (x_ph - 6, y_ground - 10), (x_ph + 6, y_ground - 10)], fill="#1565c0")
    _draw_text(d, (x_ph + 10, (y_ground + y_barrier) // 2 - 18), "E_ph", fill="#1565c0", font=fs)
    _draw_text(d, (x_ph + 10, (y_ground + y_barrier) // 2 - 2), "одного", fill="#1565c0", font=fxs)
    _draw_text(d, (x_ph + 10, (y_ground + y_barrier) // 2 + 12), "УФ-фотона", fill="#1565c0", font=fxs)
    _draw_text(d, (x_ph + 10, (y_ground + y_barrier) // 2 + 26), "E_ph ≥ E_акт", fill="#1565c0", font=fxs)

    # дуга «переход через барьер» над вершиной
    d.arc([(ox + 95, y_barrier - 28), (ox + 155, y_barrier + 25)], start=200, end=340, fill="#1565c0", width=2)
    _draw_text(d, (ox + 125, y_barrier - 42), "переход", fill="#1565c0", font=fxs)

    _draw_text(d, (22, 278), "Смысл рисунка:", fill="#333", font=fs)
    for i, line in enumerate([
        "профиль энергии вдоль координаты реакции;",
        "синяя вертикаль — энергия одного УФ-фотона;",
        "если E_ph ≥ E_акт, система переходит",
        "через барьер → радикалы →",
        "полимеризация (стереолитография).",
    ]):
        _draw_text(d, (22, 296 + i * 14), line, fill="#555", font=fxs)

    # ── Right: T(t) thermal accumulation ──
    d.rectangle([(322, 32), (628, 420)], outline="#e64a19", width=2)
    _draw_text(d, (332, 40), "Справа: тепловой канал (ИК)", fill="#e64a19", font=f)

    rx, ry = 355, 245
    d.line([(rx, ry), (600, ry)], fill="#666", width=1)
    d.line([(rx, ry), (rx, 78)], fill="#666", width=1)
    _draw_text(d, (585, 250), "t", fill="#666", font=fs)
    _draw_text(d, (332, 78), "T", fill="#666", font=fs)

    d.line([(rx, 135), (600, 135)], fill="#ef9a9a", width=1)
    _draw_text(d, (520, 118), "T_пл", fill="#c62828", font=fxs)

    pts = [(rx + 5, ry - 15), (rx + 40, ry - 35), (rx + 80, ry - 70),
           (rx + 120, ry - 110), (rx + 170, ry - 145), (rx + 230, ry - 165)]
    d.line(pts, fill="#e64a19", width=2)
    _draw_text(d, (rx + 95, ry - 22), "много ИК-фотонов", fill="#e64a19", font=fxs)

    _draw_text(d, (332, 278), "Смысл рисунка:", fill="#333", font=fs)
    for i, line in enumerate([
        "зависимость температуры от времени T(t);",
        "слабые ИК-фотоны накапливают энергию",
        "в решётке (фононы); при T ≥ T_пл —",
        "расплав (селективное лазерное",
        "плавление, СЛП).",
    ]):
        _draw_text(d, (332, 296 + i * 14), line, fill="#555", font=fxs)
    return img


def _wrap_lines(d, text, font, max_w):
    """Простой перенос по словам под ширину ячейки."""
    words = _pil_safe(text).split()
    if not words:
        return [""]
    lines, cur = [], words[0]
    for w in words[1:]:
        trial = f"{cur} {w}"
        if _tw(d, trial, font) <= max_w:
            cur = trial
        else:
            lines.append(cur)
            cur = w
    lines.append(cur)
    return lines


def draw_absorption_scenarios_pil():
    """A(λ) + таблица сценариев: крупные шрифты, перенос по словам, читаемый масштаб."""
    # Цель: при печати на ширине ~16 см кегль тела ≈ 9–10 pt
    W = 1000
    margin = 10
    fh = _pil_font(26, True)
    f_form = _pil_font(19, True)
    f_note = _pil_font(17)
    f_head = _pil_font(18, True)
    f_body = _pil_font(18)
    f_accent = _pil_font(18, True)

    headers = ["№", "Лазер (λ, E)", "Материал", "A(λ)", "Что происходит?", "Почему?"]
    col_frac = [0.05, 0.17, 0.12, 0.12, 0.27, 0.27]
    rows = [
        (
            "1",
            "УФ 355 нм\n~3,5 эВ",
            "Сталь",
            "Низкая\n~10–20%\n+ плазма",
            "Неустойчивое плавление: локальный перегрев, экранирование плазмой, низкий КПД нагрева",
            "E фотона сравнима с работой выхода → фотоэффект и ионизация вместо стабильного нагрева",
            "#1565c0",
        ),
        (
            "2",
            "Волокно 1070 нм\n~1,16 эВ",
            "Сталь",
            "Средняя\n30–50%",
            "Устойчивое плавление (СЛП): стабильная ванна расплава без плазмы",
            "E ниже работы выхода → нет фотоэффекта, энергия идёт в тепло (электроны → решётка)",
            "#e64a19",
        ),
        (
            "3",
            "CO₂ 10,6 мкм\n~0,12 эВ",
            "Полимер,\nдерево, ткань",
            "Высокая\n80–95%",
            "Резка / абляция: нагрев, плавление, испарение или горение",
            "Резонанс с колебаниями связей (C–O, C–H): энергия напрямую в молекулярную решётку",
            "#2e7d32",
        ),
        (
            "4",
            "CO₂ 10,6 мкм\n~0,12 эВ",
            "Сталь",
            "Очень низкая\n~5–10%",
            "Практически непригодно для СЛП: отражает ~90%, нужны десятки кВт",
            "Свободные электроны эффективно переизлучают медленную волну 10,6 мкм",
            "#bf360c",
        ),
    ]

    table_w = W - 2 * margin
    col_w = [max(40, int(table_w * f)) for f in col_frac]
    col_w[-1] += table_w - sum(col_w)
    pad = 7
    line_h = 22
    header_h = 46

    tmp = Image.new("RGB", (10, 10), "white")
    td = ImageDraw.Draw(tmp)

    def cell_lines(text, font, width):
        lines = []
        for chunk in str(text).split("\n"):
            lines.extend(_wrap_lines(td, chunk, font, width))
        return lines

    row_layouts = []
    for row in rows:
        *cells, accent = row
        cell_data = []
        max_lines = 1
        for ci, cell in enumerate(cells):
            font = f_accent if ci in (0, 1) else f_body
            lines = cell_lines(cell, font, col_w[ci] - 2 * pad)
            cell_data.append((lines, font, accent if ci in (0, 1) else "#333"))
            max_lines = max(max_lines, len(lines))
        rh = max(88, 20 + max_lines * line_h)
        row_layouts.append((cell_data, accent, rh))

    formula_h = 86
    title_h = 44
    footer_h = 32
    H = title_h + formula_h + header_h + sum(r[2] for r in row_layouts) + footer_h + 12

    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)

    _draw_text(d, (margin, 8), "A(λ) и сценарии: лазер → материал → результат", fill="#333", font=fh)

    d.rectangle([(margin, title_h), (W - margin, title_h + formula_h - 8)], outline="#1565c0", width=2)
    _draw_text(d, 
        (margin + 10, title_h + 12),
        "A(λ) = P_поглощённая / P_падающая   (0…1 или 0…100%)",
        fill="#1565c0",
        font=f_form,
    )
    note_lines = _wrap_lines(
        d,
        "1 − A(λ): для металлов — в основном отражение; для прозрачных сред — также пропускание",
        f_note,
        table_w - 20,
    )
    for i, line in enumerate(note_lines):
        _draw_text(d, (margin + 10, title_h + 44 + i * 20), line, fill="#555", font=f_note)

    y0 = title_h + formula_h
    x = margin
    for i, h in enumerate(headers):
        d.rectangle([(x, y0), (x + col_w[i], y0 + header_h)], fill="#eceff1", outline="#78909c", width=1)
        hl = _wrap_lines(d, h, f_head, col_w[i] - 2 * pad)
        yy = y0 + max(4, (header_h - len(hl) * 20) // 2)
        for line in hl:
            _draw_text(d, (x + pad, yy), line, fill="#333", font=f_head)
            yy += 20
        x += col_w[i]

    y = y0 + header_h
    for cell_data, accent, rh in row_layouts:
        d.rectangle([(margin, y), (margin + 6, y + rh)], fill=accent)
        x = margin
        for ci, (lines, font, color) in enumerate(cell_data):
            d.rectangle([(x, y), (x + col_w[ci], y + rh)], outline="#90a4ae", width=1)
            yy = y + max(6, (rh - len(lines) * line_h) // 2)
            for line in lines:
                _draw_text(d, (x + pad, yy), line, fill=color, font=font)
                yy += line_h
            x += col_w[ci]
        y += rh

    _draw_text(d, 
        (margin, H - 24),
        "Опорная таблица: четыре сценария взаимодействия лазерного излучения с материалом",
        fill="#555",
        font=f_note,
    )
    return img


def draw_absorption_curves_pil():
    """Обратная совместимость: прежнее имя → таблица сценариев."""
    return draw_absorption_scenarios_pil()


def draw_laser_choice_pil():
    """Критерии выбора + стратегии для Al."""
    img = Image.new("RGB", (580, 400), "white")
    d = ImageDraw.Draw(img)
    fh, f, fs = _pil_font(13, True), _pil_font(11), _pil_font(9)

    _draw_text(d, (12, 6), "Выбор лазера и обход проблемы алюминия", fill="#333", font=fh)

    # СЛП / волоконный ИК — красный; стереолитография / УФ — синий
    d.rectangle([(15, 40), (280, 200)], outline="#e64a19", width=2)
    _draw_text(d, (25, 50), "СЛП (металлы)", fill="#e64a19", font=f)
    _draw_text(d, (25, 80), "Волоконный ~1 мкм", fill="#e64a19", font=fs)
    _draw_text(d, (25, 105), "— A достаточно для Fe/Ti/Ni", fill="#666", font=fs)
    _draw_text(d, (25, 128), "— M² ~ 1,2–1,5 (качество пучка)", fill="#666", font=fs)
    _draw_text(d, (25, 151), "— волокно, компактность", fill="#666", font=fs)

    d.rectangle([(300, 40), (565, 200)], outline="#1565c0", width=2)
    _draw_text(d, (310, 50), "стереолитография (полимеры)", fill="#1565c0", font=f)
    _draw_text(d, (310, 80), "УФ ~355 нм", fill="#1565c0", font=fs)
    _draw_text(d, (310, 105), "— фотоинициация", fill="#666", font=fs)
    _draw_text(d, (310, 128), "— не нагрев, а химия", fill="#666", font=fs)

    d.rectangle([(15, 220), (565, 380)], outline="#bf360c", width=2)
    _draw_text(d, (25, 230), "Алюминий при 1 мкм: низкое A + высокая теплопроводность", fill="#bf360c", font=f)
    _draw_text(d, (25, 265), "1) Зелёный лазер 515–532 нм (выше A)", fill="#333", font=fs)
    _draw_text(d, (25, 290), "2) Подогрев платформы 150–200 °C", fill="#333", font=fs)
    _draw_text(d, (25, 315), "3) Выше плотность мощности", fill="#333", font=fs)
    _draw_text(d, (25, 340), "4) Ниже скорость сканирования", fill="#333", font=fs)
    return img


# ── Раскадровка ───────────────────────────────────────────────────────────

READING_WPM = 130

SECTION_STAGE = {
    "1. ТИТУЛЬНЫЙ": (0.15, "Пауза на вход: слайд титула, контакт со аудиторией."),
    "2. ПЛАН ЛЕКЦИИ": (0.15, "Показать пять пунктов плана на слайде, не задерживаясь."),
    "3. ЧАСТОТА, ДЛИНА ВОЛНЫ И ЭНЕРГИЯ ФОТОНА": (
        1.7,
        "Доска: E = h·ν = h·c/λ; правило 1240/λ; примеры 1070 нм (~1,16 эВ) и 355 нм (~3,5 эВ); рядом C–C ~3,6 эВ.",
    ),
    "4. ШКАЛА ЭЛЕКТРОМАГНИТНЫХ ИЗЛУЧЕНИЙ": (
        1.0,
        "Доска: полосы УФ / видимый / ИК; маркеры 355 нм, 450 нм, 515–532 нм, 1070 нм, 10,6 мкм.",
    ),
    "5. ДВА МЕХАНИЗМА: ФОТОХИМИЧЕСКИЙ И ТЕПЛОВОЙ": (
        3.0,
        "Схема: слева — профиль E вдоль координаты реакции; синяя вертикаль = энергия одного УФ-фотона E_ph (≥ E_акт); справа — T(t) и изотерма T_пл.",
    ),
    "6. СПЕКТРАЛЬНАЯ ПОГЛОЩАТЕЛЬНАЯ СПОСОБНОСТЬ И СЦЕНАРИИ": (
        3.0,
        "Доска: пишем определение A(λ) = P_погл / P_пад; вертикальная шкала от 0 до 1 (или %); справа таблица «Лазер → Материал → Что будет?».",
    ),
    "7. ПРАКТИЧЕСКИЕ КРИТЕРИИ ВЫБОРА ЛАЗЕРА": (
        1.5,
        "Доска: чек-лист выбора + четыре стратегии для алюминия (зелёный-синий лазер / подогрев / плотность мощности / скорость).",
    ),
    "8. ИТОГИ ЛЕКЦИИ": (0.25, "Четыре тезиса на слайде; короткая пауза перед вопросами."),
    "9. БОНУС / ВОПРОСЫ": (1.2, "Вопрос про зелёный лазер 532 нм; буфер на вопросы аудитории."),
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
    # Округляем до 0,5 мин, но сохраняем точность для 1,7 / 2,5 и т.п.
    half = round(minutes * 2) / 2
    if abs(half - minutes) > 0.05:
        # если исходное значение между шагами (напр. 1,7), показываем один знак
        return f"{minutes:.1f}".replace(".", ",") + " мин"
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
                    # Раскадровка использует MM:SS (минуты:секунды лекции)
                    mm, ss = x.split(":")
                    return int(mm) + int(ss) / 60.0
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
    ("1. ТИТУЛЬНЫЙ", "auto", [
        "Добрый день, коллеги. Мы продолжаем курс. На прошлых занятиях разобрали двойственную природу света и устройство лазера: за счёт чего излучение становится когерентным, направленным и узкополосным.",
        "Сегодня — переход от физики источника к технологическому решению: как длина волны определяет, с какими материалами лазер взаимодействует эффективно, а с какими — практически неэффективно.",
        "Тема лекции: «Свет как поток фотонов: энергия, длина волны и выбор лазера под материал».",
        "Мы перейдём к величинам из спецификаций станков и режимов печати. Разберём, почему алюминий и сталь часто требуют разной стратегии и почему стереолитография физически не сводится к «тому же плавлению, только пластика», в отличие от селективного лазерного плавления.",
    ]),
    ("2. ПЛАН ЛЕКЦИИ", "auto", [
        "План — пять связанных шагов. Каждый следующий опирается на предыдущий.",
        "Первое. Фотон как квант электромагнитного поля: связь энергии с частотой и длиной волны.",
        "Второе. Шкала электромагнитных излучений как карта технологических окон: ультрафиолет, видимый диапазон и инфракрасный, включая различие ближнего и дальнего ИК.",
        "Третье. Два механизма взаимодействия фотона с веществом — фотохимический и тепловой. Это центр лекции: отсюда развилка стереолитографии и селективного лазерного плавления.",
        "Четвёртое. Спектральная поглощательная способность A(λ) и четыре сценария «лазер → материал».",
        "Пятое. Практические критерии выбора источника и обход ограничений для алюминия. Затем — сжатые итоги и вопрос на следующее занятие.",
    ]),
    ("3. ЧАСТОТА, ДЛИНА ВОЛНЫ И ЭНЕРГИЯ ФОТОНА", "auto", [
        "Начнём с базового соотношения, но сразу в технологическом контексте: нужна не формальная запись, а критерий, насколько энергия кванта достаточна для данного электронного или молекулярного процесса.",
        "Фотон — порция энергии электромагнитного поля. Энергия задаётся соотношением Планка–Эйнштейна: E = h·ν, где h ≈ 6,63×10⁻³⁴ Дж·с — постоянная Планка, ν — частота. Постоянная мала, частоты велики, поэтому энергия одного фотона мала в бытовых джоулях — но именно она разрешает или запрещает квантовый акт: возбуждение уровня, разрыв связи, ионизацию.",
        "Исторически это разделило классическую волновую картину и квантовую: интенсивность сама по себе не восполняет недостающую энергию кванта. Для технологии следствие формулируется так: большое число «слабых» фотонов не эквивалентно одному «сильному», если речь о пороговом электронном процессе.",
        "В паспортах лазеров указывают длину волны λ, реже частоту. Связь через скорость света в вакууме: λ·ν = c. Отсюда рабочая формула: E = h·c / λ. Чем короче длина волны, тем больше энергия одного фотона. Увеличение λ вдвое уменьшает E вдвое. Мощность источника при этом независима: это поток фотонов в единицу времени, а не энергия каждого кванта.",
        "Для атомов, молекул и твёрдого тела удобен электрон-вольт: 1 эВ ≈ 1,6×10⁻¹⁹ Дж — энергия, которую приобретает электрон при разности потенциалов 1 В. В электрон-вольтах удобно сравнивать лазерный квант с энергиями связей и работой выхода.",
        "Практическое правило: E(эВ) ≈ 1240 / λ(нм). Для 1070 нм — примерно 1,16 эВ; для 532 нм — примерно 2,33 эВ; для 355 нм — примерно 3,49 эВ, то есть около 3,5 эВ. Разница между ближним ИК и УФ — почти втрое. Это смена класса взаимодействия, а не малая перестройка режима.",
        "Ориентиры по энергиям. Типичная одинарная связь C–C лежит около 3,6 эВ, C–H — около 4,3 эВ. Слабые связи в молекулах промышленных фотоинициаторов часто рассчитаны на разрыв в районе 3–4 эВ при поглощении УФ. Работа выхода многих металлов — порядка нескольких электрон-вольт; поэтому порог фотоэффекта лежит в УФ/фиолетовой области, а не в дальнем ИК.",
        "Фотон волоконного лазера с энергией 1,16 эВ не разрывает связь C–C в одном акте. Фотон с энергией 3,5 эВ может это сделать, если молекула его поглотила и канал диссоциации открыт. Выбирая λ, вы задаёте верхний предел энергии одного кванта. Регулятором мощности меняется число квантов в единицу времени, но не энергия одного кванта — пока не сменена длина волны или не использована генерация гармоник.",
        "В станке можно установить два источника одной λ разной мощности — это масштабирование потока. Превратить 1070 нм в 355 нм программно нельзя. Поэтому длина волны — архитектурное решение машины, сопоставимое по важности с кинематикой сканатора.",
        "Отделим мощность источника от энергии фотона ещё одним сравнением. Мощность — скорость подвода энергии (сколько энергии в единицу времени). Энергия фотона — величина одной порции и её достаточность для порогового акта. Увеличение мощности при недостаточной энергии кванта меняет скорость нагрева, но не открывает запрещённый однофотонный канал. Это различие снимает типичную путаницу в спецификациях.",
        "Пример выбора машины. Если процесс требует разрыва связей инициатора около 3,5 эВ, источник на 1070 нм не является носителем нужного кванта — даже при киловаттной мощности. Если процесс — плавление стали, УФ с высокой энергией кванта не обязан быть наилучшим нагревателем: важны поглощение, мощность и теплоотвод. Энергия фотона — фильтр допустимости сценария, а не единственный параметр режима.",
        "Сейчас на доске: E = h·c/λ, правило 1240/λ, два примера 1070 нм и 355 нм, рядом отметка C–C ≈ 3,6 эВ. Эти числа — опорные величины всей лекции.",
    ]),
    ("4. ШКАЛА ЭЛЕКТРОМАГНИТНЫХ ИЗЛУЧЕНИЙ", "auto", [
        "Перенесём формулу на шкалу длин волн — как на карту технологических окон.",
        "Условно выделим три полосы, важные для аддитивных процессов. Инфракрасная: длиннее примерно 700 нм, вплоть до десятков и сотен микрометров. Глаз её не воспринимает; тепловое ощущение кожи соответствует именно этому диапазону. Видимая: примерно 380–700 нм. Ультрафиолетовая: короче примерно 380 нм. УФ инициирует фотохимию и повреждает биомолекулы — отсюда и применение в стереолитографии, и требования к защите глаз, кожухам и блокировкам.",
        "Внутри ИК нельзя смешивать ближний и дальний диапазоны. Ближний ИК около 1 мкм и дальний ИК 10,6 мкм взаимодействуют с веществом по-разному. Около 1 мкм излучение часто связано с электронной подсистемой металлов. На 10,6 мкм сильнее проявляются взаимодействия с колебательными модами многих молекул — поэтому CO₂-лазер эффективен на органике, дереве, тканях, оргстекле.",
        "Промышленные источники. Волоконные лазеры на иттербии: типично 1030–1080 нм, чаще около 1070 нм. Это основной класс источников для селективного лазерного плавления металлов по сталям, титану, никелевым и кобальт-хромовым сплавам: высокий КПД генерации, доставка волокном, приемлемое поглощение у широкого класса порошков. CO₂: 10,6 мкм — инструмент резки и обработки неметаллов и ряда сталей, но практически непригоден для плавления алюминия и меди в логике СЛП.",
        "УФ для фотополимеров: часто около 355 нм в лазерной стереолитографии (третья гармоника твердотельных систем). В проекционных, жидкокристаллических и светодиодных системах устройство источника иное, но требование то же — попадание в спектр поглощения фотоинициатора в ближнем УФ/фиолетовой области. Если спектр источника не совпадает со спектром инициатора, слой не отверждается корректно, даже при высокой измеренной мощности.",
        "На шкале отметим также зелёный 515–532 нм и синий около 450 нм. Они нужны потому, что у алюминия и меди поглощение там заметно выше, чем в ближнем ИК. Такие системы пока дороже и реже как стандарт каждой металлической установки, но направление следует из физики A(λ).",
        "Безопасность и сопутствующие эффекты. УФ опасен для глаз и кожи даже при умеренной средней мощности. Ближний ИК почти невидим, а отражение от металла может повреждать оптику и стенки камеры. Дальний ИК CO₂ сильно поглощается многими материалами оптики видимого диапазона — поэтому там иные окна, линзы и практика юстировки.",
        "Сводка окон. 355 нм — окно фотохимии полимеров. 450 и 515–532 нм — окна повышенного поглощения для Cu/Al. Около 1070 нм — основное окно СЛП металлов. 10,6 мкм — окно многих неметаллов и отдельных задач по сталям. Если задача не попадает в окно, сначала меняют λ или материал, и только затем наращивают мощность.",
        "Итого: промышленные λ — компромисс между тем, что надёжно генерируется, и тем, что материал реально поглощает. Далее — два механизма, которыми поглощённая энергия распоряжается внутри вещества.",
    ]),
    ("5. ДВА МЕХАНИЗМА: ФОТОХИМИЧЕСКИЙ И ТЕПЛОВОЙ", "auto", [
        "Центральный раздел лекции. После поглощения фотона энергия может пойти качественно разными путями. Развилка задаётся сравнением энергии кванта с порогами вещества: энергией активации или диссоциации для фотохимии и, в родственных случаях, работой выхода для фотоэффекта. Если порог одним квантом не достигается, тепловой канал всё равно возможен — но это уже другая физика и другие параметры управления.",
        "Обратимся к схеме на слайде. На левой панели показан качественный профиль потенциальной энергии вдоль координаты реакции: исходное состояние, барьер активации E_акт и продукты. Синяя вертикаль с подписью E_ph — это не «движение по графику», а шкала энергии одного УФ-фотона: если E_ph ≥ E_акт, система может перейти через барьер (дуга «переход»). На правой панели — зависимость температуры от времени T(t) при тепловом нагреве; горизонталь T_пл — температура плавления. Кривая растёт за счёт накопления энергии многих слабых ИК-фотонов; при пересечении T_пл появляется расплав.",
        "Механизм №1 — фотохимический. Он доминирует, когда одного фотона достаточно, чтобы изменить электронную структуру молекулы: перевести её на возбуждённый терм, разорвать слабую связь, открыть канал образования радикала или иона. Классический эталон порога — фотоэффект: ниже работы выхода электрон не вылетает, выше — вылетает. Интенсивность ниже порога не восполняет недостающие электрон-вольты.",
        "В аддитивном производстве рабочий аналог — фотоинициация в стереолитографии. В смолу вводят фотоинициаторы. Они поглощают УФ-кванты порядка 3–3,5 эВ и распадаются с появлением свободных радикалов. Радикал инициирует цепную полимеризацию мономера или олигомера; растёт сетка, жидкость становится твёрдым слоем заданной геометрии.",
        "Полезная работа здесь — химическое превращение, а не нагрев ванны до высокой температуры. Рост температуры может сопутствовать, но не является целью. Нагрев смолы ИК-источником снижает вязкость и может привести к кипению или деструкции, однако без фотоинициации полимерная сетка стереолитографии не образуется. Отсюда жёсткая привязка процесса к спектральному совпадению источника и инициатора.",
        "Ключ фотохимии — порог по энергии кванта и число полезных поглощений. Доза (энергия на площадь), концентрация инициатора, ингибирование кислородом у поверхности, коэффициент ослабления смолы — уже инженерия проявления. Корень же — квантовое условие: фотон нужной энергии либо есть, либо его нет. Глубина отверждения растёт с экспозицией не как простой нагрев объёма, а по закону, связанному с порогом гелеобразования и ослаблением потока с глубиной.",
        "Типовые ошибки: выбрать λ «примерно в УФ», но вне пика инициатора; завысить дозу и получить пропечатывание насквозь и огрубление тонких элементов; занизить дозу и получить недоотверждённый слой. Рычаги — спектр, доза, состав смолы, стратегия экспозиции; их не следует смешивать с тепловым языком P/v металлопечати.",
        "Механизм №2 — тепловой. Для ближнего ИК волоконного лазера E ≈ 1,16 эВ. Этого недостаточно, чтобы одним актом разорвать типичные связи порядка 3–4 эВ. Энергия уходит в возбуждение электронов и далее в колебания кристаллической решётки. Коллективные колебания атомов — фононы — макроскопически соответствуют температуре. При нагреве выше солидуса/ликвидуса образуется расплав — это и показано правой панелью схемы как пересечение T(t) и T_пл.",
        "В металлах полезна двухступенчатая картина: сначала излучение взаимодействует со свободными электронами проводимости, электроны обмениваются энергией, затем передают её ионной решётке. На фемто- и пикосекундах это отдельная область; в типичном СЛП с непрерывным или модулированным волоконным лазером на масштабах микро- и миллисекунд мы имеем тепловую задачу с движущейся ванной расплава.",
        "Параметры теплового процесса — мощность, время воздействия, доля поглощения и теплоотвод: сколько мощности пришло в пятно, какая часть вошла в материал, как быстро тепло ушло в порошок, подложку и уже построенные стенки. Отсюда язык СЛП: линейная энергия P/v, объёмная плотность энергии, диаметр пятна, шаг штриховки, толщина слоя, температура платформы, атмосфера камеры. Увеличение мощности иногда устраняет несплавление, а иногда приводит к порам режима глубокого проплавления: знак эффекта не универсален.",
        "Отказные сценарии диагностируют механизм. В стереолитографии: недоотверждение, избыточная глубина, усадка и коробление, липкость поверхности из-за кислородного ингибирования. В СЛП: несплавление, сферические поры, режим глубокого проплавления, остаточные напряжения, вынос частиц, нестабильность ванны. Разные дефекты требуют разных корректировок.",
        "Практический вывод. Для стереолитографии нужен УФ (или иной спектр под инициатор), чтобы инициировать химию. Для СЛП нужен источник, эффективно нагревающий металл до расплава, — чаще ближний ИК волоконный лазер, — поскольку задача состоит в сообщении решётке энтальпии фазового перехода и управлении тепловым полем. На схеме слева — барьерный профиль и один УФ-фотон; справа — T(t) от потока ИК-фотонов.",
        "Количественный язык технологов. В стереолитографии оперируют экспозицией и глубиной отверждения. В СЛП — линейной энергией P/v и объёмной плотностью энергии, связывая мощность, скорость, шаг и толщину слоя. Формулы различны, потому что различны объекты управления: химическая конверсия против теплового поля ванны.",
        "Роль атмосферы. В стереолитографии кислород у поверхности может ингибировать радикальную полимеризацию. В СЛП металлов атмосфера (аргон или азот) ограничивает окисление порошка и ванны; для титана чистота газа критична. Одинаковые слова «среда процесса» — разная физика.",
        "Масштаб времени. Фотохимический акт и первичная термализация электронов — быстрые микроскопические стадии. Макроскопическая полимеризация слоя и движение ванны — миллисекунды и секунды сканирования. Оператор не управляет фемтосекундами напрямую, но обязан понимать, какой канал открыт выбором λ, иначе настройка сводится к несистематическому перебору параметров.",
        "Одинаковые слова «мощность», «скорость», «фокус» в стереолитографии и в СЛП имеют разный смысл. В фотохимии мощность — путь к дозе при уже выбранном спектре. В тепловом процессе мощность — член энергобаланса против теплоотвода. Интуицию одного процесса нельзя переносить на другой без смены словаря.",
        "Краткий вывод: в фотохимии решают энергия кванта и число успешных актов; в тепловом процессе — баланс мощности и теплоотвода. Далее — третий множитель: какую долю мощности материал поглощает на выбранной λ.",
    ]),
    ("6. СПЕКТРАЛЬНАЯ ПОГЛОЩАТЕЛЬНАЯ СПОСОБНОСТЬ И СЦЕНАРИИ", "auto", [
        "Даже при правильно выбранном механизме процесс неэффективен, если материал почти не поглощает данную длину волны. На одном волоконном лазере сталь обрабатывается относительно устойчиво, алюминий — значительно труднее, а CO₂, эффективно режущий оргстекло, для плавления стали в логике СЛП практически непригоден. Поэтому следующий параметр — спектральная поглощательная способность A(λ).",
        "Определение. Спектральная поглощательная способность A(λ) — безразмерная величина от 0 до 1 (или от 0% до 100%), равная доле мощности, упавшей на поверхность и реально вошедшей в материал, где она может быть использована для нагрева или фотохимии: A(λ) = P_поглощённая / P_падающая. Величина 1 − A(λ) для металлов соответствует в основном отражению, для прозрачных сред — также пропусканию.",
        "Физический смысл. A(λ) задаёт долю энергии, доступную для полезного взаимодействия в объёме или на поверхности материала. При малом A(λ) даже высокая мощность источника не обеспечивает нужного энергоподвода в зону обработки: значительная часть излучения отражается и может нагружать оптику и стенки камеры, не участвуя в нагреве или химии.",
        "Почему A(λ) различна у разных материалов? У металлов основной механизм потерь — отражение: свободные электроны переизлучают падающую волну. Но A(λ) не константа. В ближнем ИК около 1 мкм типичные ориентиры: сталь 30–50%, титан 40–60%, алюминий 5–10%, медь часто ниже 5%. Отсюда относительная пригодность волокна для стали и титана и трудности для Al/Cu.",
        "Отдельный случай — УФ на металле. На ~355 нм энергия фотона сравнима с работой выхода. Вместо устойчивого нагрева усиливаются фотоэффект, ионизация воздуха и образование плазмы у поверхности. Плазма экранирует луч: при высокой мощности источника стабильное плавление может отсутствовать. Для металлов УФ — иной режим взаимодействия с низким КПД полезного нагрева, а не «более сильный нагреватель».",
        "У неметаллов и полимеров основной канал — резонансное поглощение на колебательных модах молекул. CO₂-лазер на 10,6 мкм попадает в такие окна у органики: A(λ) часто 80–95%. Материал нагревается, плавится, испаряется или горит. Та же λ на стали даёт обратную картину: отражение порядка 90%, и для прецизионного плавления порошка источник практически непригоден без крайне высоких мощностей.",
        "Связь со слайдом механизмов. Механизм отвечает на вопрос: как распорядиться поглощённой энергией — разорвать связь или нагреть решётку. A(λ) отвечает: какая доля энергии вошла. Совместно они определяют пригодность пары «лазер–материал».",
        "Разберём четыре ключевых сценария — опорную таблицу «Лазер → Материал → Результат».",
        "Сценарий 1. УФ 355 нм, энергия фотона около 3,5 эВ, материал — сталь. A(λ) низкая, порядка 10–20%, плюс плазма. Результат: неустойчивое плавление. Поверхность может локально перегреваться, но значительная часть энергии уходит на фотоэффект, ионизацию и экранирование. КПД нагрева низкий. Причина: энергия фотона сравнима с работой выхода.",
        "Сценарий 2. Волоконный лазер 1070 нм, около 1,16 эВ, та же сталь. A(λ) средняя, 30–50%. Результат: устойчивое плавление в логике СЛП. Энергия передаётся электронам, затем решётке; нагрев стабилен, без плазменного экрана. Причина: энергия фотона ниже работы выхода — доминирует тепловой канал.",
        "Сценарий 3. CO₂ 10,6 мкм, около 0,12 эВ, материал — полимер, дерево, ткань. A(λ) высокая, 80–95%. Результат: резка и абляция. Фотоны резонансно возбуждают колебания связей C–O, C–H; энергия передаётся молекулярной решётке.",
        "Сценарий 4. Тот же CO₂ 10,6 мкм, материал — сталь. A(λ) очень низкая, порядка 5–10%. Результат: практически непригодно для СЛП. Сталь отражает около 90% излучения; для плавления объёма потребовались бы десятки киловатт. Причина: свободные электроны эффективно переизлучают медленную волну 10,6 мкм.",
        "Контрасты. Одна и та же сталь: волокно — рабочий режим СЛП; УФ — режим с плазмой и фотоэффектом; CO₂ — высокое отражение. Один и тот же CO₂: органика — эффективный партнёр, сталь — нет. Сначала оценивают пару «λ + материал» и A(λ), затем мощность и скорость.",
        "На доске: определение A(λ) = P_погл / P_пад, шкала 0…1 и таблица из четырёх строк. Это опора к следующему слайду — выбору источника и стратегиям для алюминия.",
    ]),
    ("7. ПРАКТИЧЕСКИЕ КРИТЕРИИ ВЫБОРА ЛАЗЕРА", "auto", [
        "Сформулируем правило выбора. Сначала класс задачи: фотоинициация полимера или плавление металлического порошка? Если фотохимия — выбирают спектр под инициатор и назначают дозу. Если плавление — оценивают A(λ), теплопроводность, доступную мощность, качество пучка, атмосферу и стоимость владения источником.",
        "Для большинства платформ СЛП металлов стандарт сегодня — волоконный лазер около 1 мкм. Поглощение приемлемо для сталей, титана, Ni-суперсплавов, CoCr. Качество пучка высокое: M² часто порядка 1,1–1,5, что позволяет малое пятно и высокую плотность мощности. Излучение доставляется волокном; источник компактен, КПД и ресурс обычно выше, чем у старых газовых схем.",
        "Стандарт не универсален. Полимеры, органические композиты, резка тканей и оргстекла часто требуют иных λ. Керамики и специальные сплавы могут нуждаться в отдельных спектральных окнах. Медь и алюминий показывают: ближний ИК выбран индустрией как компромисс по совокупности факторов, а не как решение для всех порошков.",
        "Качество пучка и пятно — мост к следующей лекции. Высокий M² близок к идеальной гауссовой моде и позволяет сфокусировать энергию в малую площадь. При плохом пучке мощность распределяется по большей площади, снижая пиковую плотность при тех же ваттах. Выбор лазера только по номинальной мощности недостаточен: нужны λ, M², диапазон фокусировки и реальный диаметр в рабочей плоскости.",
        "Если машина уже с волоконным ~1 мкм, а материал — алюминий, отражение кнопкой не отменить: меняют стратегию. Первое: сдвиг длины волны в зелёный 515–532 нм или синий ~450 нм, где у Al и Cu поглощение выше. Это воздействует на причину, но дороже в интеграции. Второе: подогрев платформы — часто 150–200 °C и выше, если конструкция позволяет. Снижаются градиенты, ванну проще удерживать.",
        "Третье: повысить плотность мощности — увеличить мощность и/или уменьшить пятно, контролируя переход в режим глубокого проплавления. Четвёртое: снизить скорость сканирования, изменить шаг штриховки, контуры, толщину слоя. Иногда помогает атмосфера и контроль кислорода, иногда — конструкция порошка и сплава. Логика одна: увеличить вход энергии и/или уменьшить скорость её отвода.",
        "Чек-лист перед выбором источника: (1) нужен квантовый порог или нагрев до расплава? (2) каково A(λ) у материала на кандидатных длинах волн? (3) достаточны ли мощность и качество пучка против теплоотвода? (4) какие риски — отражение, дым, усадка, поры, повреждение оптики? (5) стоимость владения и сервис? Согласованность ответов и определяет выбор λ.",
        "Формулировка для экзамена и практики: это инженерный обход ограничений материала, а не отмена оптики и теплофизики. Увеличение мощности без учёта A(λ) и механизма часто ведёт к браку.",
        "Критерий остановки перебора параметров. Если мощность уже повышена, скорость снижена и платформа подогрета, а алюминий по-прежнему даёт нестабильное сплавление при высоком отражении, дальнейший перебор без смены λ или материала чаще ухудшает качество (поры, перегрев), чем улучшает его. Окно процесса конечно; физика A(λ) задаёт его границы раньше интерфейса станка.",
        "Дерево решений. Ветка A: полимер + фотоинициатор → спектр инициатора → УФ/фиолет → доза и стратегия экспозиции → усадка и пост-отверждение. Ветка B: металл + плавление → A(λ) на 1 мкм и альтернативах → теплопроводность и температура плавления → достаточность мощности/M² → P, v, шаг штриховки, слой, подогрев → контроль пор и напряжений. Если ветка B на 1 мкм не закрывается — смена λ или сплава/порошка.",
        "Экономика входит в выбор. Зелёный или синий источник может обеспечить процесс на Cu/Al, но повышает стоимость владения. Иногда рациональнее остаться на 1 мкм и сузить окно параметров, иногда — сменить сплав, иногда — иную технологию. Решение согласует физику, качество и стоимость.",
        "Контроль качества. Если брак — недоотверждение полимера, анализируют спектр и дозу, а не добавляют ИК. Если брак — несплавление алюминия, анализируют A, теплоотвод и плотность мощности. Классификация дефекта начинается с механизма и A(λ).",
        "На доске зафиксируем: чек-лист из пяти вопросов и четыре рычага для алюминия — зелёный/синий лазер, подогрев, плотность мощности, скорость/стратегия.",
    ]),
    ("8. ИТОГИ ЛЕКЦИИ", "auto", [
        "Сфиксируем четыре тезиса.",
        "Первое. Энергия фотона E = h·c/λ обратно пропорциональна длине волны. Выбор лазера задаёт энергию каждого кванта — верхний предел одноактного взаимодействия с электронными степенями свободы.",
        "Второе. Механизмы различны. Фотохимия в стереолитографии опирается на порог и число полезных фотонов. Тепловой путь в СЛП — на мощность, время воздействия и теплоотвод.",
        "Третье. A(λ) определяет долю мощности, входящую в материал. Сталь и титан на ~1 мкм относительно удобны; алюминий и медь — нет, без смены λ или жёсткой адаптации режима.",
        "Четвёртое. Выбор лазера — выбор инструмента под задачу, а не поиск источника с максимальной номинальной мощностью. Металлы при СЛП: чаще волокно ~1 мкм; фотополимеры: УФ ~355 нм или иной спектр строго под инициатор.",
        "Проверочный порядок вопросов для новой пары «порошок–лазер»: сначала λ и E фотона, затем механизм, затем A(λ) и теплоотвод, затем мощность и пятно, затем экономика.",
        "На следующей лекции — геометрическая оптика: как линзы собирают луч в пятно и как оценить его размер. После выбора λ это следующий рычаг плотности мощности.",
    ]),
    ("9. БОНУС / ВОПРОСЫ", "auto", [
        "Бонусный вопрос связывает сегодняшнюю тему с фокусировкой, которой займёмся дальше.",
        "Для алюминия ближний ИК часто неэффективен из-за низкого A и сильного теплоотвода. Допустим, доступен зелёный лазер с λ = 532 нм. Пересчитайте энергию фотона правилом 1240/λ и сравните с 1,16 эВ на 1070 нм. В какую сторону, качественно, сдвинется поглощение у Al? Если пятно сфокусировать мельче, как вырастет плотность мощности и какой новый риск для режима ванны появится?",
        "Сформулируйте гипотезу четырьмя метками: λ, E, A, плотность мощности. Важна причинная цепочка. На следующем занятии разберём её вместе с геометрией пучка.",
        "Подсказка: рост энергии фотона при переходе 1070 → 532 нм сам по себе не превращает процесс в фотохимию алюминия; для металла по-прежнему доминирует тепловой канал. Но изменение λ может существенно изменить A и допустимую плотность мощности.",
        "Если есть вопросы по сегодняшнему материалу — формулам, механизмам, цифрам A(λ) или стратегиям для алюминия — задайте их сейчас. Если вопросов нет, повторим опорные величины: 1,16 эВ против 3,5 эВ; фотохимия против тепла; A(λ) как доля вошедшей мощности.",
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
            ("at", (1.5, 4.4, 10.3, 1.0, "Стереолитография и СЛП: почему нужны разные λ", 17)),
        ]),
        (None, [
            ("hdr", ("2. ПЛАН ЛЕКЦИИ", 30)),
            ("bullets", ([
                "1. Энергия фотона: E = h·ν = h·c/λ",
                "2. Шкала излучений (технологический взгляд)",
                "3. Фотохимия vs теплофизика",
                "4. A(λ) и сценарии лазер → материал",
                "5. Выбор лазера под материал",
            ], 1.5, 1.55, 10.3, 18)),
        ]),
        (draw_photon_energy_pil, [
            ("hdr", ("3. ЭНЕРГИЯ ФОТОНА\nИ ДЛИНА ВОЛНЫ", 24), ACCENT2),
            ("bullets", ([
                "E = h·ν = h·c / λ",
                "E(эВ) ≈ 1240 / λ(нм)",
                "Короче λ → больше E",
                "1070 нм → ~1,16 эВ",
                "355 нм → ~3,5 эВ",
                "C–C ~3,6 эВ — ориентир",
            ], 1.5, 1.55, 5.5, 15)),
        ]),
        (draw_em_spectrum_pil, [
            ("hdr", ("4. ШКАЛА ИЗЛУЧЕНИЙ", 26), ACCENT2),
            ("bullets", ([
                "УФ < 380 нм — фотохимия",
                "Видимый 380–700 нм",
                "ИК > 700 нм — тепловой канал",
                "Волокно ~1070 | зелёный 515–532 | CO2 10,6 мкм | стереолитография ~355",
            ], 1.5, 1.55, 5.5, 14)),
        ]),
        (draw_two_mechanisms_pil, [
            ("hdr", ("5. ДВА МЕХАНИЗМА", 26), ACCENT2),
            ("bullets", ([
                "Слева: профиль E, барьер E_акт",
                "Синяя вертикаль = E_ph одного УФ-фотона",
                "Если E_ph ≥ E_акт → стереолитография",
                "Справа: T(t) и изотерма T_пл",
                "ИК: накопление энергии → расплав (СЛП)",
                "Слабый фотон ≠ замена сильного",
            ], 1.5, 1.45, 5.5, 14)),
        ]),
        (draw_absorption_scenarios_pil, [
            ("hdr", ("6. A(λ) И СЦЕНАРИИ", 24), ACCENT2),
            ("bullets", ([
                "A(λ) = P_погл / P_пад",
                "Металлы: отражение",
                "Органика: резонанс (CO2)",
                "УФ×сталь — плазма",
                "Волокно×сталь — СЛП",
                "CO2×органика — резка",
                "CO2×сталь — высокое отражение",
            ], 0.35, 1.45, 3.5, 13)),
        ], {"left": 4.0, "top": 1.25, "width": 9.0}),
        (draw_laser_choice_pil, [
            ("hdr", ("7. ВЫБОР ЛАЗЕРА", 26), ACCENT2),
            ("bullets", ([
                "Сначала механизм, потом A(λ), потом P/v",
                "СЛП: волокно ~1 мкм (обычно)",
                "Стереолитография: УФ ~355 нм под инициатор",
                "Al: зелёный-синий лазер / подогрев / P / скорость",
            ], 1.5, 1.55, 5.5, 14)),
        ]),
        (None, [
            ("hdr", ("8. ИТОГИ", 30), ACCENT2),
            ("bullets", ([
                "Выбор λ = выбор энергии фотона",
                "УФ = химия (стереолитография); ИК = тепло (СЛП)",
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

    for i, entry in enumerate(slide_defs):
        if len(entry) == 3:
            draw_fn, actions, pic = entry
        else:
            draw_fn, actions = entry
            pic = {"left": 7.0, "top": 1.45, "width": 5.6}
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
            s.shapes.add_picture(
                png,
                Inches(pic["left"]),
                Inches(pic["top"]),
                width=Inches(pic["width"]),
            )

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
        "6. СПЕКТРАЛЬНАЯ ПОГЛОЩАТЕЛЬНАЯ СПОСОБНОСТЬ И СЦЕНАРИИ": draw_absorption_scenarios_pil,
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
        "Тайминг «стенка» = произнесение текста (~130 слов/мин) + работа у доски/со схемой. "
        "Строки «Доска / пауза:» — ремарки лектору, не читаются вслух. Целевой хронометраж лекции: 40–45 минут.",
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
            img_w = 16.5 * cm if w_px >= 900 else 13 * cm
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


def build_docx():
    """Пересобрать DOCX-раскадровку из SCRIPT (единый источник с методичкой)."""
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Pt, Cm
    from docx.oxml.ns import qn

    script = _full_script()
    total_words = sum(sum(_count_words(p) for p in paras) for _, _, paras, _ in script)
    wall = sum(
        # parse timing string roughly not needed; report words
        0 for _ in script
    )

    doc = Document()
    section = doc.sections[0]
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(1.5)
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    style.font.size = Pt(11)

    def add(text, *, bold=False, size=11, space_after=6):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.space_before = Pt(0)
        run = p.add_run(text)
        run.bold = bold
        run.font.size = Pt(size)
        run.font.name = "Times New Roman"
        return p

    add("ЛЕКЦИЯ 4: СВЕТ КАК ПОТОК ФОТОНОВ: ЭНЕРГИЯ, ДЛИНА ВОЛНЫ И ВЫБОР ЛАЗЕРА", bold=True, size=14, space_after=8)
    add(
        f"Раскадровка для лектора • ~{total_words} слов • "
        f"{datetime.now().strftime('%d.%m.%Y')} • "
        "текст синхронизирован с главой 4 методички (русская терминология)",
        size=10, space_after=10,
    )
    add(
        "Тайминг «стенка» = произнесение текста (~130 слов/мин) + работа у доски/со схемой. "
        "Строки «Доска / пауза:» — ремарки лектору, не читаются вслух. Целевой хронометраж: 40–45 минут.",
        size=9, space_after=12,
    )

    for title, timing, paragraphs, cue in script:
        add(f"СЛАЙД: {title}", bold=True, size=12, space_after=2)
        add(timing, size=10, space_after=4)
        if cue:
            add(f"Доска / пауза: {cue}", size=10, space_after=6)
        for para in paragraphs:
            add(para, size=11, space_after=6)

    doc.save(DOCX_PATH)
    print(f"OK: {DOCX_PATH}")


if __name__ == "__main__":
    print("=" * 70)
    print("СБОРКА ЛЕКЦИИ 4")
    print("=" * 70)
    build_pptx()
    build_pdf()
    build_docx()
    print("=" * 70)
    print("ГОТОВО")
    print("=" * 70)
