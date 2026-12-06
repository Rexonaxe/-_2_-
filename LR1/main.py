# -*- coding: utf-8 -*-
"""
Расчёт параметров сеанса связи с навигационным КА (ГЛОНАСС)
и экспорт отчёта в .docx с оформлением по ГОСТ 7.32-2017.
"""

import math
from docx import Document
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ----------------------------- ИСХОДНЫЕ ДАННЫЕ -----------------------------
VARIANT = 8                      # <-- номер варианта
R3 = 6371.0                      # км
G3 = 3.86e5                      # км^3/с^2
ALPHA_DEG = 10.0                 # град
THETA_DEG = 20.0                 # град

H1 = 19000.0 + 50.0 * VARIANT    # км
r_orb = R3 + H1                  # км  ← переименовано, чтобы не конфликтовать с run
alpha = math.radians(ALPHA_DEG)


# ----------------------------- РАСЧЁТЫ -------------------------------------
Omega = math.sqrt(G3 / r_orb**3)

R_t = -R3 * math.sin(alpha) + math.sqrt(
    (R3 * math.sin(alpha))**2 + r_orb**2 - R3**2
)

beta = math.acos(R_t * math.cos(alpha) / r_orb) - alpha
beta_max = math.acos(R3 / r_orb)
print(R3, r_orb)

R_ob = R3 * beta_max
T_C = 2.0 * beta / Omega
S_ob = 2.0 * math.pi * R3**2 * (1.0 - math.cos(beta_max))
S_3  = 4.0 * math.pi * R3**2
eta  = S_ob / S_3 * 100.0

beta_deg     = math.degrees(beta)
beta_max_deg = math.degrees(beta_max)


# ----------------------------- ФУНКЦИИ DOCX --------------------------------
def set_gost_style(doc: Document):
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(14)
    style.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    pf = style.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.first_line_indent = Mm(12.5)
    pf.space_after = Pt(0)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    for section in doc.sections:
        section.left_margin   = Mm(30)
        section.right_margin  = Mm(10)
        section.top_margin    = Mm(20)
        section.bottom_margin = Mm(20)


def add_page_number_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_fld = p.add_run()
    fldChar1 = OxmlElement("w:fldChar"); fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText"); instrText.text = "PAGE"
    fldChar2 = OxmlElement("w:fldChar"); fldChar2.set(qn("w:fldCharType"), "end")
    run_fld._r.append(fldChar1)
    run_fld._r.append(instrText)
    run_fld._r.append(fldChar2)


def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Mm(0)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    run_h = p.add_run(text)          # ← run_h вместо r
    run_h.bold = True
    run_h.font.size = Pt(14 if level == 1 else 12)
    return p


def add_formula(doc, text, note=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Mm(0)
    run_f = p.add_run(text)          # ← run_f вместо r
    run_f.italic = True
    if note:
        run_n = p.add_run(f"    {note}")
        run_n.italic = False
    return p


def add_table(doc, headers, rows):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = ""
        p = hdr[i].paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run_th = p.add_run(h)        # ← run_th вместо r
        run_th.bold = True
        run_th.font.size = Pt(12)
        p.paragraph_format.first_line_indent = Mm(0)
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_td = p.add_run(str(val))   # ← run_td вместо r
            run_td.font.size = Pt(12)
            p.paragraph_format.first_line_indent = Mm(0)
    return table


# ----------------------------- ДОКУМЕНТ ------------------------------------
doc = Document()
set_gost_style(doc)
add_page_number_footer(doc.sections[0])

p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Mm(0)
run_title = p.add_run("ПРАКТИЧЕСКОЕ ЗАНЯТИЕ №1")
run_title.bold = True
run_title.font.size = Pt(16)

p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Mm(0)
p.add_run("Расчёт параметров сеанса связи\nс навигационным КА").font.size = Pt(14)

p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Mm(0)
p.add_run(f"Вариант № {VARIANT}").bold = True

doc.add_page_break()

# 1. Исходные данные
add_heading(doc, "1 Исходные данные")
add_table(
    doc,
    ["Параметр", "Обозначение", "Значение"],
    [
        ["Номер варианта", "l", VARIANT],
        ["Высота орбиты КА", "H₁, км", f"{H1:.0f}"],
        ["Радиус Земли", "R₃, км", f"{R3:.0f}"],
        ["Гравитационный параметр Земли", "G₃, км³/с²", f"{G3:.2e}"],
        ["Минимальный угол места", "α, °", f"{ALPHA_DEG:.0f}"],
        ["Ширина ДН антенны", "θ, °", f"{THETA_DEG:.0f}"],
    ],
)
doc.add_paragraph()

# 2. Расчёт
add_heading(doc, "2 Расчёт параметров сеанса связи")

add_heading(doc, "2.1 Угловая скорость движения КА", level=2)
doc.add_paragraph(
    "Угловая скорость КА на круговой орбите радиусом r = R₃ + H₁ "
    "определяется по формуле:"
)
add_formula(doc, "Ω_КА = √(G₃ / r³),", "(1)")
doc.add_paragraph(
    f"где r = {r_orb:.0f} км. Подстановка даёт:"   # ← r_orb, не r
)
add_formula(doc, f"Ω_КА = {Omega:.4e} рад/с.")

add_heading(doc, "2.2 Наклонная дальность в точке входа в зону радиовидимости", level=2)
add_formula(doc, "R(t) = −R₃·sin α + √(R₃²·sin²α + r² − R₃²),", "(2)")
doc.add_paragraph(f"R(t) = {R_t:.2f} км.")

add_heading(doc, "2.3 Центральный угол радиовидимости", level=2)
add_formula(doc, "β = arccos( R(t)·cos α / r ) − α,", "(3)")
doc.add_paragraph(f"β = {beta:.4f} рад = {beta_deg:.2f}°.")
add_formula(doc, "β_max = arccos(R₃ / r),", "(4)")
doc.add_paragraph(f"β_max = {beta_max:.4f} рад = {beta_max_deg:.2f}°.")

add_heading(doc, "2.4 Радиус зоны обзора", level=2)
add_formula(doc, "R_об = R₃ · β_max,", "(5)")
doc.add_paragraph(f"R_об = {R_ob:.2f} км.")

add_heading(doc, "2.5 Максимальная длительность сеанса связи", level=2)
add_formula(doc, "T_C = 2·β / Ω_КА,", "(6)")
doc.add_paragraph(f"T_C = {T_C:.1f} с ≈ {T_C/60:.2f} мин.")

add_heading(doc, "2.6 Площадь зоны обзора и коэффициент покрытия", level=2)
add_formula(doc, "S_об = 2π·R₃²·(1 − cos β_max),", "(7)")
doc.add_paragraph(f"S_об = {S_ob:.3e} км².")
add_formula(doc, "S₃ = 4π·R₃²,", "(8)")
doc.add_paragraph(f"S₃ = {S_3:.3e} км².")
add_formula(doc, "η = (S_об / S₃)·100 %.", "(9)")
doc.add_paragraph(f"η = {eta:.2f} %.")

# 3. Результаты
add_heading(doc, "3 Результаты расчёта")
add_table(
    doc,
    ["Величина", "Обозначение", "Значение"],
    [
        ["Угловая скорость КА", "Ω_КА, рад/с", f"{Omega:.4e}"],
        ["Наклонная дальность", "R(t), км", f"{R_t:.2f}"],
        ["Центральный угол радиовидимости", "β, рад (°)", f"{beta:.4f} ({beta_deg:.2f}°)"],
        ["Максимальный угол радиовидимости", "β_max, рад (°)", f"{beta_max:.4f} ({beta_max_deg:.2f}°)"],
        ["Радиус зоны обзора", "R_об, км", f"{R_ob:.2f}"],
        ["Длительность сеанса связи", "T_C, с (мин)", f"{T_C:.1f} ({T_C/60:.2f})"],
        ["Площадь зоны обзора", "S_об, км²", f"{S_ob:.3e}"],
        ["Площадь поверхности Земли", "S₃, км²", f"{S_3:.3e}"],
        ["Коэффициент покрытия", "η, %", f"{eta:.2f}"],
    ],
)
doc.add_paragraph()

# 4. Вывод
add_heading(doc, "4 Вывод")
doc.add_paragraph(
    f"В результате расчёта для варианта № {VARIANT} (H₁ = {H1:.0f} км) "
    f"получена максимальная длительность сеанса связи с навигационным КА "
    f"T_C ≈ {T_C:.1f} с (≈ {T_C/60:.2f} мин). Радиус зоны обзора составляет "
    f"R_об ≈ {R_ob:.0f} км, коэффициент покрытия поверхности Земли η ≈ {eta:.1f} %. "
    f"Ширина ДН антенны θ = {THETA_DEG:.0f}° в геометрической модели зоны "
    f"радиовидимости не ограничивает сеанс, поскольку определяет энергетику "
    f"линии связи, а не геометрию видимости."
)

OUT = f"Отчет_ПЗ1_вариант_{VARIANT}.docx"
doc.save(OUT)
print(f"Готово: {OUT}")