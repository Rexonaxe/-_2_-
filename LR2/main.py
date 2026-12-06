# -*- coding: utf-8 -*-
"""
Практическое занятие №2.
Расчёт требований к параметрам угловой скорости вращения антенны КИС.
Экспорт отчёта в .docx (ГОСТ 7.32-2017).
"""

import math
from docx import Document
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ----------------------------- ИСХОДНЫЕ ДАННЫЕ -----------------------------
VARIANT = 8
R3 = 6371.0          # км
G3 = 3.86e5          # км^3/с^2
ALPHA_DEG = 0.0      # град (по условию задачи 2)

H1 = 19000.0 + 50.0 * VARIANT   # км
r_orb = R3 + H1                 # км


# ----------------------------- РАСЧЁТЫ -------------------------------------
# 1. Линейная скорость КА на круговой орбите
V_KA = math.sqrt(G3 / r_orb)                    # км/с

# 2. Максимальная угловая скорость вращения антенны (в точке 2)
Omega_A = V_KA / H1                             # рад/с
Omega_A_deg = math.degrees(Omega_A)             # °/с
Omega_A_deg_min = Omega_A_deg * 60.0            # °/мин

# 3. Для сравнения — угловая скорость КА на орбите
Omega_KA = math.sqrt(G3 / r_orb**3)             # рад/с
Omega_KA_deg = math.degrees(Omega_KA)           # °/с

# Период обращения КА (справочно)
T_orbit = 2.0 * math.pi / Omega_KA              # с
T_orbit_min = T_orbit / 60.0                    # мин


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
    run_h = p.add_run(text)
    run_h.bold = True
    run_h.font.size = Pt(14 if level == 1 else 12)
    return p


def add_formula(doc, text, note=None):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Mm(0)
    run_f = p.add_run(text)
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
        run_th = p.add_run(h)
        run_th.bold = True
        run_th.font.size = Pt(12)
        p.paragraph_format.first_line_indent = Mm(0)
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            cells[i].text = ""
            p = cells[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_td = p.add_run(str(val))
            run_td.font.size = Pt(12)
            p.paragraph_format.first_line_indent = Mm(0)
    return table


# ----------------------------- ДОКУМЕНТ ------------------------------------
doc = Document()
set_gost_style(doc)
add_page_number_footer(doc.sections[0])

p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Mm(0)
run_title = p.add_run("ПРАКТИЧЕСКОЕ ЗАНЯТИЕ №2")
run_title.bold = True
run_title.font.size = Pt(16)

p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Mm(0)
p.add_run("Расчёт требований к параметрам угловой скорости\n"
          "вращения антенны КИС").font.size = Pt(14)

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
    ],
)
doc.add_paragraph()

# 2. Расчёт
add_heading(doc, "2 Расчёт параметров")

add_heading(doc, "2.1 Линейная скорость КА", level=2)
doc.add_paragraph(
    "Так как орбита КА круговая, линейная скорость постоянна и равна:"
)
add_formula(doc, "V_КА = √(G₃ / (R₃ + H₁)),", "(1)")
doc.add_paragraph(
    f"V_КА = √({G3:.2e} / {r_orb:.0f}) = {V_KA:.4f} км/с."
)

add_heading(doc, "2.2 Максимальная угловая скорость вращения антенны", level=2)
doc.add_paragraph(
    "В точке 2 (прохождение КА над КИС) наклонная дальность минимальна "
    "и равна R = H₁, а трансверсальная составляющая скорости V_T = V_КА. "
    "Угловая скорость вращения антенны:"
)
add_formula(doc, "Ω_A = Ω_max = V_T / R = V_КА / H₁,", "(2)")
doc.add_paragraph(
    f"Ω_A = {V_KA:.4f} / {H1:.0f} = {Omega_A:.4e} рад/с."
)
doc.add_paragraph(
    f"В градусах: Ω_A = {Omega_A_deg:.4e} °/с ≈ {Omega_A_deg_min:.4f} °/мин."
)

add_heading(doc, "2.3 Справочно: угловая скорость КА на орбите", level=2)
add_formula(doc, "Ω_КА = √(G₃ / (R₃ + H₁)³),", "(3)")
doc.add_paragraph(
    f"Ω_КА = {Omega_KA:.4e} рад/с = {Omega_KA_deg:.4e} °/с. "
    f"Период обращения T ≈ {T_orbit_min:.1f} мин."
)
doc.add_paragraph(
    f"Отношение Ω_A / Ω_КА ≈ {Omega_A/Omega_KA:.2f} — антенна вращается "
    f"быстрее, чем КА движется по орбите в угловых единицах относительно "
    f"центра Земли, поскольку спутник находится близко к станции."
)

# 3. Результаты
add_heading(doc, "3 Результаты расчёта")
add_table(
    doc,
    ["Величина", "Обозначение", "Значение"],
    [
        ["Линейная скорость КА", "V_КА, км/с", f"{V_KA:.4f}"],
        ["Максимальная угловая скорость антенны", "Ω_A, рад/с", f"{Omega_A:.4e}"],
        ["То же в градусах", "Ω_A, °/с", f"{Omega_A_deg:.4e}"],
        ["То же в градусах в минуту", "Ω_A, °/мин", f"{Omega_A_deg_min:.4f}"],
        ["Угловая скорость КА на орбите (справочно)", "Ω_КА, рад/с", f"{Omega_KA:.4e}"],
        ["Период обращения КА (справочно)", "T, мин", f"{T_orbit_min:.1f}"],
    ],
)
doc.add_paragraph()

# 4. Вывод
add_heading(doc, "4 Вывод")
doc.add_paragraph(
    f"Для варианта № {VARIANT} (H₁ = {H1:.0f} км) максимальная угловая "
    f"скорость вращения антенны КИС, необходимая для сопровождения КА "
    f"по углу места в течение сеанса связи, составляет "
    f"Ω_A ≈ {Omega_A:.4e} рад/с (≈ {Omega_A_deg:.4e} °/с, "
    f"≈ {Omega_A_deg_min:.4f} °/мин). Это значение достигается в точке "
    f"прохождения КА над станцией (точка 2), где наклонная дальность "
    f"минимальна и равна H₁. Требования к приводу антенны должны "
    f"обеспечивать как минимум эту угловую скорость."
)

OUT = f"Отчет_ПЗ2_вариант_{VARIANT}.docx"
print(OUT)
doc.save(OUT)
print(f"Готово: {OUT}")