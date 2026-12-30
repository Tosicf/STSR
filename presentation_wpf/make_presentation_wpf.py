#!/usr/bin/env python3
"""Сборка презентации «Ответы на вопросы к экзамену» по лекциям STSR (1–12)."""
import os, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
import copy

from content_wpf_a import SECTIONS_A   # Лекции 1–4
from content_wpf_b import SECTIONS_B   # Лекции 5–7
from content_wpf_c import SECTIONS_C   # Лекции 8-9 и 10
from content_wpf_d import SECTIONS_D   # Лекции 12–13

SECTIONS = SECTIONS_A + SECTIONS_B + SECTIONS_C + SECTIONS_D
OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   "WPF_Ответы_на_вопросы_к_экзамену.pptx")

W, H = Inches(13.333), Inches(7.5)
NAVY = RGBColor(0x0F, 0x1E, 0x3A)
NAVY2 = RGBColor(0x16, 0x2B, 0x52)
INK = RGBColor(0x1E, 0x29, 0x3B)
MUTED = RGBColor(0x5B, 0x6B, 0x82)
LIGHT_BG = RGBColor(0xF4, 0xF6, 0xFA)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
CODE_BG = RGBColor(0x12, 0x22, 0x3E)
CODE_FG = RGBColor(0xE6, 0xED, 0xF7)
CODE_MUTED = RGBColor(0x93, 0xAC, 0xCC)
GOLD = RGBColor(0xF5, 0xB8, 0x2E)

FONT = "Calibri"
MONO = "Consolas"

prs = Presentation()
prs.slide_width = W
prs.slide_height = H
prs.core_properties.title = "Визуальные средства разработки программных приложений (WinForms и WPF) — ответы на вопросы к экзамену"
prs.core_properties.subject = "Вопросы сгруппированы по темам лекций WPF P1/P2 (1–10, 12, 13), один вопрос — один слайд"
prs.core_properties.author = "По материалам лекций WPF P1/P2"
BLANK = prs.slide_layouts[6]

slide_no = [0]

def rgb(hexs):
    return RGBColor(int(hexs[0:2],16), int(hexs[2:4],16), int(hexs[4:6],16))

def add_slide(bg=WHITE):
    s = prs.slides.add_slide(BLANK)
    slide_no[0] += 1
    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, W, H)
    r.fill.solid(); r.fill.fore_color.rgb = bg
    r.line.fill.background()
    r.shadow.inherit = False
    return s

def rect(slide, x, y, w, h, fill, line=None, radius=None):
    shp_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shp = slide.shapes.add_shape(shp_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if radius:
        try: shp.adjustments[0] = radius
        except Exception: pass
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid(); shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line; shp.line.width = Pt(1)
    shp.shadow.inherit = False
    return shp

def txbox(slide, x, y, w, h):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    return tf

def rich(par, text, size=17, color=INK, bold=False, italic=False, font=FONT, space_after=6, line_spacing=1.08, align=PP_ALIGN.LEFT, bullet=False, space_before=0):
    par.alignment = align
    par.space_after = Pt(space_after)
    par.space_before = Pt(space_before)
    par.line_spacing = line_spacing
    if bullet:
        par.level = 0
        text = "•  " + text
    # parse **bold**
    parts = text.split("**")
    for i, part in enumerate(parts):
        if part == "": continue
        run = par.add_run()
        run.text = part
        f = run.font
        f.name = font; f.size = Pt(size); f.color.rgb = color
        f.bold = bold or (i % 2 == 1)
        f.italic = italic
    return par

def para(tf, first=False):
    return tf.paragraphs[0] if first else tf.add_paragraph()

def bullets_box(slide, x, y, w, h, items, size=17, color=INK, accent=None, spacing=10, line_spacing=1.12):
    tf = txbox(slide, x, y, w, h)
    for i, it in enumerate(items):
        p = para(tf, i == 0)
        pPr = p._pPr
        if pPr is None:
            p._p.get_or_add_pPr(); pPr = p._pPr
        pPr.set('marL', '228600'); pPr.set('indent', '-228600')
        rich(p, it, size=size, color=color, space_after=spacing, line_spacing=line_spacing, bullet=True)
    return tf

def footer(slide, accent, left_text, right_text=""):
    rect(slide, 0, 7.18, 13.333, 0.32, LIGHT_BG)
    rect(slide, 0, 7.18, 13.333, 0.03, accent)
    tf = txbox(slide, 0.45, 7.25, 8.5, 0.22)
    rich(para(tf, True), left_text, size=9.5, color=MUTED, space_after=0)
    tf2 = txbox(slide, 10.2, 7.25, 2.65, 0.22)
    rich(para(tf2, True), f"{right_text}   •   {slide_no[0]}", size=9.5, color=MUTED, space_after=0, align=PP_ALIGN.RIGHT)

def pill(slide, x, y, w, text, fill, fg=WHITE, size=11):
    shp = rect(slide, x, y, w, 0.34, fill, radius=0.5)
    tf = shp.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = Inches(0.05); tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    rich(para(tf, True), text, size=size, color=fg, bold=True, space_after=0, align=PP_ALIGN.CENTER)
    return shp

def style_cell(cell, text, size=13, bold=False, fill=None, color=INK, align=PP_ALIGN.LEFT):
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.09); cell.margin_right = Inches(0.09)
    cell.margin_top = Inches(0.03); cell.margin_bottom = Inches(0.03)
    if fill is not None:
        cell.fill.solid(); cell.fill.fore_color.rgb = fill
    tf = cell.text_frame; tf.word_wrap = True
    # clear default
    tf.clear()
    p = tf.paragraphs[0]
    rich(p, text, size=size, color=color, bold=bold, space_after=0, line_spacing=1.05, align=align)
    # borders
    tc = cell._tc; tcPr = tc.get_or_add_tcPr()
    for edge in ("a:lnL","a:lnR","a:lnT","a:lnB"):
        pass

def add_table(slide, x, y, w, headers, rows, widths, accent, header_size=13, body_size=12.5, row_h=0.52):
    nrows = len(rows) + 1; ncols = len(headers)
    total_h = row_h * nrows
    gf = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(w), Inches(total_h))
    table = gf.table
    # remove default style banding influence by explicit fills
    for j, wd in enumerate(widths):
        table.columns[j].width = Inches(wd)
    table.rows[0].height = Inches(row_h + 0.06)
    for i in range(1, nrows):
        table.rows[i].height = Inches(row_h)
    for j, htxt in enumerate(headers):
        style_cell(table.cell(0, j), htxt, size=header_size, bold=True, fill=accent, color=WHITE)
    for i, row in enumerate(rows):
        fill = WHITE if i % 2 == 0 else RGBColor(0xEE, 0xF2, 0xF7)
        for j, val in enumerate(row):
            bold = (j == 0)
            style_cell(table.cell(i+1, j), str(val), size=body_size, bold=bold, fill=fill, color=INK)
    return gf

def code_panel(slide, x, y, w, h, title, code):
    rect(slide, x, y, w, h, CODE_BG, radius=0.045)
    # dots
    for i, c in enumerate([RGBColor(0xF8,0x71,0x71), RGBColor(0xFB,0xBF,0x24), RGBColor(0x34,0xD3,0x99)]):
        d = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x+0.22+i*0.24), Inches(y+0.16), Inches(0.13), Inches(0.13))
        d.fill.solid(); d.fill.fore_color.rgb = c; d.line.fill.background(); d.shadow.inherit = False
    tf = txbox(slide, x+0.85, y+0.11, w-1.0, 0.3)
    rich(para(tf, True), title, size=11.5, color=CODE_MUTED, bold=True, space_after=0, font=MONO)
    tf2 = txbox(slide, x+0.28, y+0.52, w-0.5, h-0.68)
    # Автоперенос длинных строк кода под ширину панели (~52 символа Consolas 12.5pt)
    import textwrap as _tw
    physical = []
    for raw in code.strip("\n").split("\n"):
        if len(raw) <= 52 or not raw.strip():
            physical.append(raw)
        else:
            indent = raw[:len(raw) - len(raw.lstrip())]
            wrapped = _tw.wrap(raw.strip(), width=52 - len(indent), subsequent_indent="  ",
                               break_long_words=False, break_on_hyphens=False)
            for k, seg in enumerate(wrapped):
                physical.append((indent if k == 0 else indent + "  ") + seg if k else indent + seg)
    # Если физических строк много — уменьшаем кегль, чтобы всё помещалось в панель
    code_size = 12.5
    while code_size > 10 and len(physical) * (code_size / 72 * 1.18) > h - 0.72:
        code_size -= 0.5
    first = True
    for line in physical:
        p = para(tf2, first); first = False
        col = CODE_MUTED if line.strip().startswith("//") or line.strip().startswith("#") else CODE_FG
        run = p.add_run(); run.text = line if line else " "
        run.font.name = MONO; run.font.size = Pt(code_size); run.font.color.rgb = col
        p.space_after = Pt(1); p.line_spacing = 1.12
    return tf2

def note_box(slide, x, y, w, h, text, accent):
    fill = RGBColor(0xFF, 0xF6, 0xE0) if accent == rgb("D97706") else None
    # light tint derived: use pale grey-blue with accent left bar
    shp = rect(slide, x, y, w, h, RGBColor(0xEE,0xF3,0xF9), radius=0.08)
    rect(slide, x, y, 0.09, h, accent)
    tf = txbox(slide, x+0.28, y+0.12, w-0.5, h-0.24)
    nsize = 14.5 if len(text.replace("**", "")) <= 190 else 13
    rich(para(tf, True), text, size=nsize, color=INK, space_after=0, line_spacing=1.15)
    return shp

# ---------------- Title ----------------
def title_slide():
    s = add_slide(NAVY)
    rect(s, 0, 0, 13.333, 0.12, GOLD)
    # decorative circles
    for (x,y,d,col) in [(10.6,-1.4,4.2,rgb("1E4A7A")),(11.9,4.9,3.0,rgb("2563EB")),( -0.9,5.6,2.6,rgb("1D3A5F"))]:
        o = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(d), Inches(d))
        o.fill.solid(); o.fill.fore_color.rgb = col; o.line.fill.background(); o.shadow.inherit = False
    tf = txbox(s, 0.75, 0.85, 8.6, 0.45)
    rich(para(tf, True), "ВИЗУАЛЬНЫЕ СРЕДСТВА РАЗРАБОТКИ  •  WPF P1 + WPF P2", size=13, color=GOLD, bold=True, space_after=0)
    tf = txbox(s, 0.72, 1.55, 9.2, 2.4)
    rich(para(tf, True), "Ответы на вопросы", size=54, color=WHITE, bold=True, space_after=2, line_spacing=1.0)
    rich(para(tf), "к экзамену", size=54, color=WHITE, bold=True, space_after=0, line_spacing=1.0)
    tf = txbox(s, 0.75, 3.95, 8.8, 1.2)
    rich(para(tf, True), "60 вопросов сгруппированы по темам лекций из папок WPF P1 и WPF P2.  На каждый вопрос — отдельный слайд: ключевые положения, примеры XAML и C# и таблицы-сравнения по материалам презентаций лекций.", size=18, color=rgb("C7D2E4"), space_after=0, line_spacing=1.25)
    # stats pills bottom
    stats = [("60", "вопросов"), ("11", "файлов лекций"), ("1 вопрос", "= 1 слайд"), ("WinForms + WPF", "обе технологии")]
    x = 0.75
    for num, lab in stats:
        shp = rect(s, x, 5.55, 2.05, 1.05, WHITE, radius=0.08)
        tf = txbox(s, x+0.18, 5.68, 1.7, 0.85)
        rich(para(tf, True), num, size=22, color=NAVY, bold=True, space_after=1, align=PP_ALIGN.LEFT)
        rich(para(tf), lab, size=12, color=MUTED, space_after=0)
        x += 2.25
    tf = txbox(s, 0.75, 6.95, 11.8, 0.3)
    rich(para(tf, True), "WinForms  •  WPF  •  XAML  •  Компоновка  •  Стили и ресурсы  •  Data Binding  •  MVVM / ICommand  •  Окна  •  Шаблоны  •  Мультимедиа", size=12, color=rgb("8FA3BE"), space_after=0)
    footer(s, GOLD, "Презентация подготовлена по лекциям WPF P1 и WPF P2", "")

def contents_slide():
    accent = rgb("2563EB")
    s = add_slide(WHITE)
    rect(s, 0, 0, 13.333, 1.02, NAVY)
    rect(s, 0, 1.02, 13.333, 0.06, accent)
    tf = txbox(s, 0.55, 0.22, 9.5, 0.65)
    rich(para(tf, True), "Карта презентации: вопросы по темам лекций", size=27, color=WHITE, bold=True, space_after=2)
    rich(para(tf), "Номер вопроса сохранён из исходного перечня — так удобно сверяться со списком к экзамену.", size=13, color=rgb("B9C7DE"), space_after=0)
    pill(s, 11.35, 0.32, 1.45, "60 вопросов", GOLD, fg=NAVY, size=12)
    headers = ["Лекция", "Тема", "Вопросы", "Кол-во"]
    rows = []
    for sec in SECTIONS:
        nums = ", ".join(str(q["num"]) for q in sec["questions"])
        rows.append([f"Лекция {sec['lec']}  ({sec['term']})", sec["short"], nums, str(len(sec["questions"]))])
    add_table(s, 0.55, 1.32, 12.23, headers, rows, [2.15, 4.35, 4.55, 1.18], accent, header_size=12.5, body_size=11, row_h=0.40)
    tf = txbox(s, 0.55, 6.72, 12.23, 0.4)
    rich(para(tf, True), "**Обратите внимание:** лекции 11 (анимации) в папках нет — № 24–26, 48 собраны из Л6 и Л12. Routed Events (№ 55–56) упомянуты лишь в Л1 — дополнены стандартным механизмом WPF.", size=13, color=MUTED, space_after=0)
    footer(s, accent, "Визуальные средства разработки программных приложений • карта вопросов", "Содержание")

# ---------------- Section divider ----------------
def divider(sec):
    accent = rgb(sec["accent"])
    s = add_slide(NAVY)
    rect(s, 0, 0, 0.22, 7.5, accent)
    # big ghost number
    tf = txbox(s, 8.7, 0.15, 4.3, 3.2)
    rich(para(tf, True), str(sec["lec"]), size=150, color=rgb("1E3A5F"), bold=True, space_after=0, align=PP_ALIGN.RIGHT)
    pill(s, 0.75, 0.65, 2.5, f"ЛЕКЦИЯ {sec['lec']}  •  {sec['term']}", accent, size=12)
    tf = txbox(s, 0.72, 1.35, 9.3, 2.45)
    tsize = 38 if len(sec["title"]) <= 48 else (33 if len(sec["title"]) <= 58 else 28)
    rich(para(tf, True), sec["title"], size=tsize, color=WHITE, bold=True, space_after=10, line_spacing=1.08)
    if sec.get("subtitle"):
        rich(para(tf), sec["subtitle"], size=17, color=rgb("B9C7DE"), space_after=0, line_spacing=1.25)
    # question list card
    rect(s, 0.75, 3.70, 11.83, 2.98, WHITE, radius=0.055)
    tf = txbox(s, 1.05, 3.86, 11.2, 2.68)
    nq = len(sec["questions"])
    qsize = 16 if nq <= 4 else (15 if nq <= 6 else (13.5 if nq <= 8 else 12))
    qspace = 5 if nq <= 6 else (3 if nq <= 10 else 1)
    hspace = 8 if nq <= 8 else 5
    rich(para(tf, True), "В этом разделе — ответы на вопросы:", size=15 if nq <= 8 else 13.5, color=MUTED, bold=True, space_after=hspace)
    if nq > 8:
        import math as _m
        def _est(sz, sp):
            cpl = 11.2 / (sz * 0.0082)
            lines = sum(max(1, _m.ceil(len(f"Вопрос {q['num']} — {q['title']}") * 1.08 / cpl)) for q in sec["questions"])
            head = (13.5 / 72 * 1.12) + hspace / 72
            return head + lines * (sz / 72 * 1.08) + nq * (sp / 72)
        while qsize > 9.5 and _est(qsize, qspace) > 2.58:
            qsize -= 0.5
    for q in sec["questions"]:
        p = tf.add_paragraph()
        rich(p, f"**Вопрос {q['num']}**  —  {q['title']}", size=qsize, color=INK, space_after=qspace, line_spacing=1.08)
    if sec.get("also"):
        p = tf.add_paragraph(); p.space_before = Pt(10)
        rich(p, "**Также в лекции (контекст вопроса):**", size=13.5, color=MUTED, bold=True, space_after=4)
        for t in sec["also"]:
            p = tf.add_paragraph()
            rich(p, t, size=13.5, color=INK, space_after=3, bullet=True)
    y = 6.72
    tf = txbox(s, 0.75, y, 11.8, 0.35)
    rich(para(tf, True), sec.get("extra", ""), size=13, color=rgb("8FA3BE"), italic=True, space_after=0)
    footer(s, accent, f"Лекция {sec['lec']}: {sec['short']}", f"Раздел {sec['lec']}")

def fit_bullet_size(items, width_in, max_size, min_size, avail_h, spacing_pt=10):
    """Подобрать кегль пунктов списка, чтобы текст помещался в avail_h дюймов (оценка переносов)."""
    import math
    size = max_size
    while size >= min_size:
        cpl = max(20, width_in / (size * 0.0077))  # символов в строке (консервативная оценка, шире Calibri)
        lines = sum(max(1, math.ceil(len(str(b).replace("**", "")) / cpl)) for b in items)
        h = lines * (size / 72 * 1.14) + len(items) * (spacing_pt / 72)
        if h <= avail_h:
            return size, h, lines
        size -= 0.5
    cpl = max(20, width_in / (min_size * 0.0077))
    lines = sum(max(1, math.ceil(len(str(b).replace("**", "")) / cpl)) for b in items)
    h = lines * (min_size / 72 * 1.14) + len(items) * (spacing_pt / 72)
    return min_size, h, lines

# ---------------- Question slide ----------------
def question_slide(sec, q, idx_in_sec, total_in_sec):
    accent = rgb(sec["accent"])
    s = add_slide(WHITE)
    # header band
    rect(s, 0, 0, 13.333, 1.32, NAVY)
    rect(s, 0, 1.32, 13.333, 0.06, accent)
    pill(s, 0.45, 0.18, 2.15, f"ЛЕКЦИЯ {sec['lec']} • {sec['term']}", accent, size=10.5)
    pill(s, 2.75, 0.18, 2.15, f"ВОПРОС {q['num']} ИЗ 60", WHITE, fg=NAVY, size=10.5)
    tf = txbox(s, 0.45, 0.62, 12.4, 0.68)
    rich(para(tf, True), q["title"], size=25, color=WHITE, bold=True, space_after=0, line_spacing=1.05)
    # subtle progress: dots/segment
    seg_w = 12.43
    rect(s, 0.45, 1.52, seg_w, 0.07, RGBColor(0xE2,0xE8,0xF0))
    frac = (idx_in_sec + 1) / total_in_sec
    rect(s, 0.45, 1.52, seg_w * frac, 0.07, accent)

    bullets = q.get("bullets", [])
    table = q.get("table")
    code = q.get("code")
    note = q.get("note")

    content_y = 1.78
    if table:
        # optional intro bullets (max 2)
        ty = content_y
        if bullets:
            intro = bullets[:2]
            bullets_box(s, 0.45, ty, 12.43, 0.95, intro, size=15.5, spacing=4)
            # грубая оценка числа строк: ~108 символов в строке при 15.5 pt на ширине 12.43"
            lines = 0
            for b in intro:
                import math as _m
                lines += max(1, _m.ceil(len(b.replace("**", "")) / 105))
            ty += lines * 0.27 + 0.22
        rows = table["rows"]; headers = table["headers"]
        n = len(rows) + 1
        # fit table between ty and ~6.55 (or 6.05 if note)
        avail_bottom = 6.02 if note else 6.95
        row_h = min(0.62, max(0.38, (avail_bottom - ty) / n))
        body = 13 if row_h >= 0.52 else 12
        add_table(s, 0.45, ty, 12.43, headers, rows, table["widths"], accent, body_size=body, header_size=13, row_h=row_h)
        if note:
            note_box(s, 0.45, 6.18, 12.43, 0.82, note, accent)
    elif code:
        sz, est_h, est_lines = fit_bullet_size(bullets, 6.85, 16.5, 12.5, 4.05, spacing_pt=10)
        if est_h > 4.05:
            print(f"WARNING Q{q['num']}: bullets не влезают даже при {sz} pt (оценка {est_h:.2f}\" > 4.05\")")
        bullets_box(s, 0.45, content_y, 6.85, 4.4, bullets, size=sz, spacing=10)
        code_panel(s, 7.55, content_y, 5.33, 4.25, q.get("code_title", "Код / пример"), code)
        if note:
            note_box(s, 0.45, 6.18, 12.43, 0.82, note, accent)
    else:
        avail = 3.95 if note else 4.8
        sz, est_h, est_lines = fit_bullet_size(bullets, 12.43, 17.5, 13.5, avail, spacing_pt=11)
        if est_h > avail:
            print(f"WARNING Q{q['num']}: bullets не влезают даже при {sz} pt (оценка {est_h:.2f}\" > {avail}\")")
        bullets_box(s, 0.45, content_y, 12.43, avail + 0.15, bullets, size=sz, spacing=11)
        if note:
            note_box(s, 0.45, 6.18, 12.43, 0.82, note, accent)

    footer(s, accent, f"Вопрос {q['num']} • Лекция {sec['lec']}: {sec['short']}", q.get("source", f"Лекция {sec['lec']}"))
    # notes for presenter (speaker notes) - full answer text
    notes = []
    if bullets:
        notes.append("Ключевые положения:\n" + "\n".join("• " + b.replace("**","") for b in bullets))
    if code:
        notes.append("\nКод / пример:\n" + code)
    if table:
        notes.append("\nТаблица:\n" + " | ".join(table["headers"]) + "\n" + "\n".join(" | ".join(str(c) for c in r) for r in table["rows"]))
    if note:
        notes.append("\n" + note.replace("**",""))
    try:
        ns = s.notes_slide
        tf = ns.placeholders[1].text_frame
        tf.text = "\n".join(notes)
    except Exception:
        pass
    return s

def final_slide():
    accent = rgb("2563EB")
    s = add_slide(NAVY)
    rect(s, 0, 1.02, 13.333, 0.06, accent)
    tf = txbox(s, 0.55, 0.25, 12.2, 0.7)
    rich(para(tf, True), "Как использовать эту презентацию перед экзаменом", size=28, color=WHITE, bold=True, space_after=0)
    items = [
        ("**Идите по разделам лекций.**", "Каждый раздел открывается слайдом темы, где перечислены её вопросы — удобно повторять блоками по 4–8 вопросов."),
        ("**Один вопрос — один слайд.**", "Номер вопроса сохранён из исходного перечня. В заметках докладчика под слайдом — тот же ответ текстом, его можно читать как шпаргалку."),
        ("**Сверяйтесь с источниками.**", "В подвале каждого слайда указаны лекция и номера слайдов исходной презентации, из которых собран ответ."),
        ("**Сначала — таблицы и схемы, потом — детали.**", "Сравнения (WinForms/WPF, панели компоновки, режимы привязки, компоненты MVVM) лучше всего воспроизводятся по таблицам на слайдах."),
        ("**Кодовые примеры минимальны.**", "Они показывают конструкцию, а не готовый проект: на экзамене достаточно объяснить, что делает каждая строка."),
    ]
    y = 1.45
    for head, rest in items:
        rect(s, 0.55, y, 12.23, 0.92, WHITE, radius=0.07)
        rect(s, 0.55, y, 0.09, 0.92, accent)
        tf = txbox(s, 0.9, y+0.14, 11.6, 0.7)
        rich(para(tf, True), f"{head}  {rest}", size=15.5, color=INK, space_after=0, line_spacing=1.18)
        y += 1.06
    tf = txbox(s, 0.55, y+0.08, 12.23, 0.5)
    rich(para(tf, True), "Удачи на экзамене!  •  Источники: презентации лекций из папок «WPF P1» и «WPF P2».", size=16, color=GOLD, bold=True, space_after=0, align=PP_ALIGN.CENTER)
    footer(s, GOLD, "Визуальные средства разработки программных приложений", "Финал")

def main():
    title_slide()
    contents_slide()
    count = 0
    for sec in SECTIONS:
        divider(sec)
        for i, q in enumerate(sec["questions"]):
            question_slide(sec, q, i, len(sec["questions"]))
            count += 1
    final_slide()
    assert count == 60, f"Ожидалось 60 вопросов, получено {count}"
    prs.save(OUT)
    print(f"Сохранено: {OUT}")
    print(f"Слайдов всего: {len(prs.slides)} (вопросов: {count})")

if __name__ == "__main__":
    main()
