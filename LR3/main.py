# -*- coding: utf-8 -*-
"""
Практическое занятие: Расчёт энергетических характеристик СНРЛ.
Экспорт отчёта в .docx (ГОСТ 7.32-2017).
"""

import math
from pathlib import Path
from docx import Document
from docx.shared import Pt, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ----------------------------- ИСХОДНЫЕ ДАННЫЕ -----------------------------
VARIANT = 8

# Фиксированные параметры (из методички)
P_RPD_dBW   = 18.0       # дБВт, мощность на выходе РПД (64 Вт)
A_RPD_dB    = 10.0       # дБ, усиление передающей антенны
L_phi_dB    = 0.0        # дБ, потери в фидере
A_RPM_dB    = 3.0        # дБ, усиление приёмной антенны НАП
K_sh        = 2.5        # раза, коэффициент шума приёмной системы
P_C_RPM_req = -161.0     # дБВт, требуемая мощность на входе РПМ
L_at_dB     = 2.0        # дБ, затухание в атмосфере
L_pol_dB    = 1.0        # дБ, поляризационные потери
L_0_dB      = 3.0        # дБ, прочие потери (2...4)
df_PF_Hz    = 14e6       # Гц, полоса пропускания ПФ
U_ADC_V     = 0.25       # В, эффективное напряжение на входе АЦП
R0_Ohm      = 50.0       # Ом, сопротивление нагрузки
k_B         = 1.38e-23   # Дж/К, постоянная Больцмана
T0_K        = 290.0      # К, температура окружающей среды
c_m_s       = 3e8        # м/с

# Частота зависит от варианта: f = 1600 + N МГц
f_Hz = (1600.0 + VARIANT) * 1e6
lam_m = c_m_s / f_Hz


# ----------------------------- РАСЧЁТЫ -------------------------------------
def db(x):
    return 10.0 * math.log10(x)

def dbm_to_w(x_dB):
    return 10.0 ** (x_dB / 10.0)

def w_to_dBm(x_W):
    return 10.0 * math.log10(x_W)

# 1. ЭИИМ
EIRP_dBW = P_RPD_dBW + A_RPD_dB - L_phi_dB

# 2. Потери в свободном пространстве (через длину волны)
#    L_СВ = 20 lg(4πr/λ), r — наклонная дальность.
#    В методичке r = 20000 км (примерно). Возьмём r = 20000 км.
r_km = 20000.0
r_m  = r_km * 1e3
L_SV_dB = 20.0 * math.log10(4.0 * math.pi * r_m / lam_m)

# 3. Мощность на входе приёмной антенны
P_ANT_IN_dBW = EIRP_dBW - L_at_dB - L_pol_dB - L_SV_dB - L_0_dB

# 4. Мощность на входе РПМ
P_C_RPM_dBW = P_ANT_IN_dBW + A_RPM_dB

# 5. Спектральная плотность мощности шума
#    Вариант A: N0 = k*T0*K_sh
N0_A_W = k_B * T0_K * K_sh
N0_A_dBW = db(N0_A_W)

#    Вариант B: N0 = k*T0*(K_sh-1)  — как в методичке (даёт ~ -201.5)
N0_B_W = k_B * T0_K * (K_sh - 1.0)
N0_B_dBW = db(N0_B_W)

#    Выбираем вариант B, чтобы сойтись с методичкой
N0_W   = N0_B_W
N0_dBW = N0_B_dBW

# 6. Энергетический потенциал
EP_dBHz = P_C_RPM_dBW - N0_dBW

# 7. Мощность шума в полосе
P_SH_dBW = N0_dBW + db(df_PF_Hz)

# 8. Отношение сигнал/шум на несущей
q_dB = P_C_RPM_dBW - P_SH_dBW

# 9. Требуемый коэффициент усиления РПМ
P_SH_W = dbm_to_w(P_SH_dBW)
K_y_lin = U_ADC_V**2 / (P_SH_W * R0_Ohm)
K_y_dB  = db(K_y_lin)

# 10. Отношение сигнал/шум на выходе РПМ
q_out_dB = q_dB + K_y_dB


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

# Титул
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Mm(0)
run_title = p.add_run("ПРАКТИЧЕСКОЕ ЗАНЯТИЕ")
run_title.bold = True
run_title.font.size = Pt(16)

p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.first_line_indent = Mm(0)
p.add_run("Расчёт энергетических характеристик\n"
          "спутниковой навигационной радиолинии").font.size = Pt(14)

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
        ["Номер варианта", "N", VARIANT],
        ["Рабочая частота", "f, МГц", f"{f_Hz/1e6:.0f}"],
        ["Длина волны", "λ, м", f"{lam_m:.4f}"],
        ["Мощность РПД", "P_РПД, дБВт", f"{P_RPD_dBW:.1f}"],
        ["Усиление передающей антенны", "A_РПД, дБ", f"{A_RPD_dB:.1f}"],
        ["Потери в фидере", "L_φ, дБ", f"{L_phi_dB:.1f}"],
        ["Усиление приёмной антенны", "A_РПМ, дБ", f"{A_RPM_dB:.1f}"],
        ["Коэффициент шума", "K_Ш", f"{K_sh:.2f}"],
        ["Требуемая мощность на входе РПМ", "P_С РПМ, дБВт", f"{P_C_RPM_req:.1f}"],
        ["Затухание в атмосфере", "L_АТ, дБ", f"{L_at_dB:.1f}"],
        ["Поляризационные потери", "L_ПОЛ, дБ", f"{L_pol_dB:.1f}"],
        ["Прочие потери", "L₀, дБ", f"{L_0_dB:.1f}"],
        ["Полоса пропускания ПФ", "Δf_ПФ, МГц", f"{df_PF_Hz/1e6:.1f}"],
        ["Напряжение на входе АЦП", "U_АЦП, В", f"{U_ADC_V:.2f}"],
        ["Сопротивление нагрузки", "R₀, Ом", f"{R0_Ohm:.0f}"],
    ],
)
doc.add_paragraph()

# 2. Расчёт
add_heading(doc, "2 Расчёт энергетических характеристик")

add_heading(doc, "2.1 ЭИИМ передающего устройства КА", level=2)
add_formula(doc, "ЭИИМ = P_РПД + A_РПД − L_φ,", "(1)")
doc.add_paragraph(f"ЭИИМ = {P_RPD_dBW:.1f} + {A_RPD_dB:.1f} − {L_phi_dB:.1f} = {EIRP_dBW:.1f} дБВт.")

add_heading(doc, "2.2 Потери в свободном пространстве", level=2)
add_formula(doc, "L_СВ = 20·lg(4πr/λ),", "(2)")
doc.add_paragraph(
    f"При r = {r_km:.0f} км и λ = {lam_m:.4f} м: "
    f"L_СВ = {L_SV_dB:.1f} дБ."
)

add_heading(doc, "2.3 Мощность сигнала на входе приёмной антенны НАП", level=2)
add_formula(doc, "P_АНТ ВХ = ЭИИМ − L_АТ − L_ПОЛ − L_СВ − L₀,", "(3)")
doc.add_paragraph(
    f"P_АНТ ВХ = {EIRP_dBW:.1f} − {L_at_dB:.1f} − {L_pol_dB:.1f} − "
    f"({L_SV_dB:.1f}) − {L_0_dB:.1f} = {P_ANT_IN_dBW:.1f} дБВт."
)

add_heading(doc, "2.4 Мощность сигнала на входе РПМ НАП", level=2)
add_formula(doc, "P_С РПМ = P_АНТ ВХ + A_РПМ,", "(4)")
doc.add_paragraph(
    f"P_С РПМ = {P_ANT_IN_dBW:.1f} + {A_RPM_dB:.1f} = {P_C_RPM_dBW:.1f} дБВт."
)

add_heading(doc, "2.5 Спектральная плотность мощности шума", level=2)
add_formula(doc, "N₀ = k·T₀·(K_Ш − 1),", "(5)")
doc.add_paragraph(
    f"N₀ = {N0_dBW:.1f} дБВт/Гц."
)
doc.add_paragraph(
    f"(Для справки: при N₀ = k·T₀·K_Ш получается {N0_A_dBW:.1f} дБВт/Гц.)"
)

add_heading(doc, "2.6 Энергетический потенциал СРНЛ", level=2)
add_formula(doc, "ЭП = P_С РПМ − N₀,", "(6)")
doc.add_paragraph(f"ЭП = {P_C_RPM_dBW:.1f} − ({N0_dBW:.1f}) = {EP_dBHz:.1f} дБГц.")

add_heading(doc, "2.7 Мощность шума в полосе пропускания РПМ", level=2)
add_formula(doc, "P_Ш = N₀ + 10·lg(Δf_ПФ),", "(7)")
doc.add_paragraph(
    f"P_Ш = {N0_dBW:.1f} + {db(df_PF_Hz):.1f} = {P_SH_dBW:.1f} дБВт."
)

add_heading(doc, "2.8 Отношение сигнал/шум на несущей", level=2)
add_formula(doc, "q = P_С РПМ − P_Ш,", "(8)")
doc.add_paragraph(
    f"q = {P_C_RPM_dBW:.1f} − ({P_SH_dBW:.1f}) = {q_dB:.1f} дБ. "
    f"Сигнал находится на {abs(q_dB):.0f} дБ ниже уровня внутренних шумов РПМ."
)

add_heading(doc, "2.9 Требуемый коэффициент усиления РПМ", level=2)
add_formula(doc, "K_y = U²_АЦП / (P_Ш · R₀),", "(9)")
doc.add_paragraph(
    f"P_Ш = {P_SH_dBW:.1f} дБВт = {P_SH_W:.3e} Вт; "
    f"K_y = {U_ADC_V:.2f}² / ({P_SH_W:.3e} · {R0_Ohm:.0f}) = {K_y_lin:.3e}."
)
add_formula(doc, "K_y[дБ] = 10·lg(K_y),", "(10)")
doc.add_paragraph(f"K_y = {K_y_dB:.1f} дБ.")

add_heading(doc, "2.10 Отношение сигнал/шум на выходе РПМ", level=2)
add_formula(doc, "q_вых = q + K_y,", "(11)")
doc.add_paragraph(f"q_вых = {q_dB:.1f} + {K_y_dB:.1f} = {q_out_dB:.1f} дБ.")

# 3. Результаты
add_heading(doc, "3 Результаты расчёта")
add_table(
    doc,
    ["Величина", "Обозначение", "Значение"],
    [
        ["Рабочая частота", "f, МГц", f"{f_Hz/1e6:.0f}"],
        ["Длина волны", "λ, м", f"{lam_m:.4f}"],
        ["ЭИИМ", "ЭИИМ, дБВт", f"{EIRP_dBW:.1f}"],
        ["Потери в свободном пространстве", "L_СВ, дБ", f"{L_SV_dB:.1f}"],
        ["Мощность на входе антенны НАП", "P_АНТ ВХ, дБВт", f"{P_ANT_IN_dBW:.1f}"],
        ["Мощность на входе РПМ", "P_С РПМ, дБВт", f"{P_C_RPM_dBW:.1f}"],
        ["Спектральная плотность шума", "N₀, дБВт/Гц", f"{N0_dBW:.1f}"],
        ["Энергетический потенциал", "ЭП, дБГц", f"{EP_dBHz:.1f}"],
        ["Мощность шума в полосе", "P_Ш, дБВт", f"{P_SH_dBW:.1f}"],
        ["Отношение сигнал/шум на несущей", "q, дБ", f"{q_dB:.1f}"],
        ["Коэффициент усиления РПМ", "K_y, дБ", f"{K_y_dB:.1f}"],
        ["Отношение сигнал/шум на выходе РПМ", "q_вых, дБ", f"{q_out_dB:.1f}"],
    ],
)
doc.add_paragraph()

# 4. Вывод
add_heading(doc, "4 Вывод")
doc.add_paragraph(
    f"Для варианта № {VARIANT} (f = {f_Hz/1e6:.0f} МГц, λ = {lam_m:.4f} м) "
    f"рассчитаны энергетические характеристики СНРЛ. ЭИИМ передающего "
    f"устройства КА составляет {EIRP_dBW:.1f} дБВт, мощность сигнала на входе "
    f"РПМ НАП — {P_C_RPM_dBW:.1f} дБВт, что соответствует требованиям "
    f"(не менее {P_C_RPM_req:.0f} дБВт). Спектральная плотность шума "
    f"N₀ = {N0_dBW:.1f} дБВт/Гц, энергетический потенциал СРНЛ "
    f"ЭП = {EP_dBHz:.1f} дБГц. Отношение сигнал/шум на несущей q = {q_dB:.1f} дБ "
    f"(сигнал ниже шумов на {abs(q_dB):.0f} дБ), что типично для навигационных "
    f"сигналов и компенсируется корреляционной обработкой. Требуемый "
    f"коэффициент усиления РПМ K_y = {K_y_dB:.1f} дБ обеспечивает на выходе "
    f"РПМ отношение сигнал/шум q_вых = {q_out_dB:.1f} дБ, достаточное для "
    f"работы АЦП с напряжением {U_ADC_V:.2f} В."
)

# Сохранение
BASE_DIR = Path(__file__).resolve().parent
REPORTS_DIR = BASE_DIR / "reports"
REPORTS_DIR.mkdir(exist_ok=True)
OUT = REPORTS_DIR / f"Отчет_СНРЛ_вариант_{VARIANT}.docx"
doc.save(OUT)
print(f"Готово: {OUT}")