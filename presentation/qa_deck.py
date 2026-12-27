#!/usr/bin/env python3
"""Структурная и метрическая проверка сгенерированной презентации (DejaVu шире Calibri -> запас)."""
import math, re, sys
from pptx import Presentation
from pptx.util import Emu
from PIL import ImageFont

SANS = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
SANSB = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
MONO = "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf"
_fonts = {}
def font(size_pt, mono=False, bold=False):
    key = (round(size_pt*4), mono, bold)
    if key not in _fonts:
        path = MONO if mono else (SANSB if bold else SANS)
        _fonts[key] = ImageFont.truetype(path, int(round(size_pt*4)))
    return _fonts[key]

def text_w_in(text, size_pt, mono=False, bold=False):
    f = font(size_pt, mono, bold)
    return f.getlength(text) / 4 / 72.0  # pt -> inch (font loaded at 4x pt)

def wrap_lines(text, size_pt, width_in, mono=False, bold=False, first_indent=0.0):
    words = text.split()
    if not words: return 1
    lines = 1; cur = ""
    avail = width_in - first_indent
    for w in words:
        trial = (cur + " " + w).strip()
        if text_w_in(trial, size_pt, mono, bold) <= avail or not cur:
            cur = trial
        else:
            lines += 1; cur = w
    return lines

prs = Presentation("STSR_Ответы_на_вопросы_к_экзамену.pptx")
print(f"Слайдов: {len(prs.slides)}  размер: {prs.slide_width/914400:.2f}x{prs.slide_height/914400:.2f} in")
issues = []
all_text = []
for si, slide in enumerate(prs.slides, 1):
    slide_texts = []
    for shape in slide.shapes:
        # выход за границы
        try:
            l, t, w, h = shape.left/914400, shape.top/914400, shape.width/914400, shape.height/914400
        except Exception:
            continue
        if l < -0.05 or t < -0.05 or l + w > 13.39 or t + h > 7.56:
            # декоративные круги на титуле имеют отрицательные координаты сознательно
            if si == 1 and shape.shape_type == 9:
                pass
            else:
                issues.append((si, "за границами слайда", f"{shape.shape_type} l={l:.2f} t={t:.2f} w={w:.2f} h={h:.2f}"))
        if shape.has_table:
            tbl = shape.table
            for ri, row in enumerate(tbl.rows):
                rh = row.height/914400
                for ci, cell in enumerate(row.cells):
                    cw = tbl.columns[ci].width/914400 - 0.18
                    txt = cell.text.strip()
                    if not txt: continue
                    sizes = [r.font.size.pt if r.font.size else 12 for p in cell.text_frame.paragraphs for r in p.runs]
                    sz = max(sizes) if sizes else 12
                    bold = cell.text_frame.paragraphs[0].runs[0].font.bold if cell.text_frame.paragraphs[0].runs else False
                    lines = wrap_lines(txt, sz, cw, bold=bool(bold))
                    need = lines * sz/72 * 1.08 + 0.10
                    if need > rh + 0.06:
                        issues.append((si, f"таблица строка{ri+1} столбец{ci+1} нужна высота {need:.2f} > {rh:.2f}", txt[:60]))
                    slide_texts.append(txt)
            continue
        if not shape.has_text_frame: continue
        tf = shape.text_frame
        txt_all = tf.text.strip()
        if not txt_all: continue
        slide_texts.append(txt_all.replace("\n", " ")[:120])
        # оценка высоты блока
        bw, bh = w, h
        total_h = 0.0
        for p in tf.paragraphs:
            txt = "".join(r.text for r in p.runs).strip()
            if not txt: continue
            sizes = [r.font.size.pt if r.font.size else 14 for r in p.runs]
            sz = max(sizes) if sizes else 14
            mono = any((r.font.name or "") == "Consolas" for r in p.runs)
            # hanging indent у буллетов: marL 228600 EMU = 0.25in
            indent = 0.25 if txt.startswith("•") else 0.0
            lines = wrap_lines(txt, sz, bw - indent, mono=mono)
            ls = p.line_spacing if p.line_spacing else 1.12
            total_h += lines * sz/72 * float(ls)
            if p.space_after: total_h += p.space_after.pt/72
            if p.space_before: total_h += p.space_before.pt/72
        if total_h > bh + 0.18:
            issues.append((si, f"текст может переполниться: оценка {total_h:.2f}in > блока {bh:.2f}in", txt_all.replace(chr(10)," ")[:90]))
    all_text.append(" | ".join(slide_texts))

joined = "\n".join(all_text)
for pat in ["**", "�", "非", "instance рассылает", "широк('')"]:
    if pat in joined:
        print(f"!! Найден артефакт: {pat!r}")
# вопросы 1..60 ровно по одному заголовку «ВОПРОС N ИЗ 60»
found = {}
for m in re.finditer(r"ВОПРОС (\d+) ИЗ 60", joined):
    found[int(m.group(1))] = found.get(int(m.group(1)), 0) + 1
missing = [n for n in range(1, 61) if n not in found]
dups = [n for n, c in found.items() if c != 1]
print(f"Вопросов найдено: {len(found)}  пропущено: {missing}  дублей: {dups}")

print(f"\nПроблем: {len(issues)}")
for si, kind, detail in issues:
    print(f"  слайд {si}: {kind} :: {detail}")
