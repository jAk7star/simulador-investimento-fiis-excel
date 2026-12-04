import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import PieChart, BarChart, Reference
from openpyxl.chart.label import DataLabelList


def create_workbook():
    wb = openpyxl.Workbook()

    # =========================================================================
    # 1. ABA DE APOIO: Base_Perfis
    # =========================================================================
    ws_base = wb.active
    ws_base.title = "Base_Perfis"
    ws_base.views.sheetView[0].showGridLines = True

    # Cores e estilos
    navy_fill = PatternFill("solid", fgColor="1E3A8A")
    slate_fill = PatternFill("solid", fgColor="334155")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=11, color="1E293B")
    bold_font = Font(name="Calibri", size=11, bold=True, color="1E293B")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    ws_base["A1"] = "Chave_Composta"
    ws_base["B1"] = "Perfil"
    ws_base["C1"] = "Tipo_FII"
    ws_base["D1"] = "Percentual"

    for col in range(1, 5):
        cell = ws_base.cell(1, col)
        cell.fill = navy_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    perfis_data = [
        # Conservador (soma = 100%)
        ("Conservador", "Papel - CRI / Recebíveis", 0.35),
        ("Conservador", "Tijolo - Logística", 0.25),
        ("Conservador", "Tijolo - Shoppings", 0.15),
        ("Conservador", "Fundo de Fundos (FOF)", 0.15),
        ("Conservador", "Tijolo - Lajes Corporativas", 0.05),
        ("Conservador", "Fiagro / Híbrido", 0.05),
        # Moderado (soma = 100%)
        ("Moderado", "Tijolo - Logística", 0.25),
        ("Moderado", "Papel - CRI / Recebíveis", 0.25),
        ("Moderado", "Tijolo - Shoppings", 0.20),
        ("Moderado", "Fundo de Fundos (FOF)", 0.10),
        ("Moderado", "Tijolo - Lajes Corporativas", 0.10),
        ("Moderado", "Fiagro / Híbrido", 0.10),
        # Arrojado (soma = 100%)
        ("Arrojado", "Tijolo - Logística", 0.25),
        ("Arrojado", "Tijolo - Lajes Corporativas", 0.20),
        ("Arrojado", "Tijolo - Shoppings", 0.20),
        ("Arrojado", "Fiagro / Híbrido", 0.15),
        ("Arrojado", "Papel - CRI / Recebíveis", 0.10),
        ("Arrojado", "Fundo de Fundos (FOF)", 0.10),
    ]

    for idx, (perfil, tipo, pct) in enumerate(perfis_data, start=2):
        ws_base.cell(idx, 1, f'=B{idx}&"|"&C{idx}').font = body_font
        ws_base.cell(idx, 2, perfil).font = body_font
        ws_base.cell(idx, 3, tipo).font = body_font
        c_pct = ws_base.cell(idx, 4, pct)
        c_pct.font = body_font
        c_pct.number_format = "0%"
        for c in range(1, 5):
            ws_base.cell(idx, c).border = thin_border
            ws_base.cell(idx, c).alignment = Alignment(
                horizontal="center" if c in (2, 4) else "left", vertical="center"
            )

    # Lista única de perfis para validação de dados (F2:F4)
    ws_base["F1"] = "Perfis_Disponiveis"
    ws_base["F1"].fill = slate_fill
    ws_base["F1"].font = header_font
    ws_base["F1"].alignment = Alignment(horizontal="center", vertical="center")
    for i, p in enumerate(["Conservador", "Moderado", "Arrojado"], start=2):
        c = ws_base.cell(i, 6, p)
        c.font = body_font
        c.border = thin_border

    ws_base.column_dimensions["A"].width = 36
    ws_base.column_dimensions["B"].width = 16
    ws_base.column_dimensions["C"].width = 28
    ws_base.column_dimensions["D"].width = 14
    ws_base.column_dimensions["F"].width = 20

    # =========================================================================
    # 2. ABA PRINCIPAL: Simulador_FIIs
    # =========================================================================
    ws = wb.create_sheet("Simulador_FIIs", 0)
    ws.views.sheetView[0].showGridLines = False

    # Paleta de cores (App-like)
    bg_app = PatternFill("solid", fgColor="F8FAFC")
    banner_fill = PatternFill("solid", fgColor="0F172A")
    card_header_fill = PatternFill("solid", fgColor="1E3A8A")
    input_fill = PatternFill("solid", fgColor="FFFFFF")
    calc_fill = PatternFill("solid", fgColor="E2E8F0")  # Cinza para células calculadas
    accent_green_fill = PatternFill("solid", fgColor="DCFCE7")
    sub_header_fill = PatternFill("solid", fgColor="334155")

    font_banner = Font(name="Calibri", size=18, bold=True, color="FFFFFF")
    font_subbanner = Font(name="Calibri", size=11, italic=True, color="CBD5E1")
    font_section = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    font_label = Font(name="Calibri", size=11, bold=True, color="1E293B")
    font_input = Font(name="Calibri", size=12, bold=True, color="0F172A")
    font_calc = Font(name="Calibri", size=12, bold=True, color="334155")
    font_kpi = Font(name="Calibri", size=14, bold=True, color="166534")

    input_border = Border(
        left=Side(style="medium", color="2563EB"),
        right=Side(style="medium", color="2563EB"),
        top=Side(style="medium", color="2563EB"),
        bottom=Side(style="medium", color="2563EB"),
    )
    calc_border = Border(
        left=Side(style="thin", color="94A3B8"),
        right=Side(style="thin", color="94A3B8"),
        top=Side(style="thin", color="94A3B8"),
        bottom=Side(style="thin", color="94A3B8"),
    )

    # Fundo geral da área visível (A1:M40)
    for r in range(1, 41):
        for c in range(1, 14):
            ws.cell(r, c).fill = bg_app

    # Banner superior (B2:L3)
    ws.merge_cells("B2:L2")
    ws["B2"] = "SIMULADOR DE INVESTIMENTO EM FUNDOS IMOBILIÁRIOS (FIIs)"
    ws["B2"].font = font_banner
    ws["B2"].alignment = Alignment(horizontal="center", vertical="center")
    ws["B2"].fill = banner_fill

    ws.merge_cells("B3:L3")
    ws["B3"] = "Planejamento de Patrimônio, Renda Passiva Mensal e Alocação por Perfil de Investidor"
    ws["B3"].font = font_subbanner
    ws["B3"].alignment = Alignment(horizontal="center", vertical="center")
    ws["B3"].fill = banner_fill
    ws.row_dimensions[2].height = 30
    ws.row_dimensions[3].height = 20

    # -------------------------------------------------------------------------
    # BLOCO 1: AS 5 PERGUNTAS DE NEGÓCIO (B5:E11)
    # -------------------------------------------------------------------------
    ws.merge_cells("B5:E5")
    ws["B5"] = "1. SIMULADOR PRINCIPAL (5 PERGUNTAS DE NEGÓCIO)"
    ws["B5"].fill = card_header_fill
    ws["B5"].font = font_section
    ws["B5"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[5].height = 24

    perguntas = [
        ("Quanto investir por mês? (Aporte)", 1500.00, "R$ #,##0.00", True),
        ("Por quantos anos?", 10, '0" anos"', True),
        ("Qual a taxa de rendimento mensal?", "=H8", "0.00%", False),
        ("Quanto de patrimônio vai acumular?", "=FV(taxa_mensal, prazo_anos*12, -aporte)", "R$ #,##0.00", False),
        ("Quanto vai receber de dividendos/mês?", "=D9*taxa_mensal", "R$ #,##0.00", False),
    ]

    for idx, (label, val, num_fmt, is_input) in enumerate(perguntas, start=6):
        ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=3)
        c_lbl = ws.cell(idx, 2, label)
        c_lbl.font = font_label
        c_lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c_lbl.fill = bg_app
        c_lbl.border = calc_border
        ws.cell(idx, 3).border = calc_border

        ws.merge_cells(start_row=idx, start_column=4, end_row=idx, end_column=5)
        c_val = ws.cell(idx, 4, val)
        c_val.number_format = num_fmt
        c_val.alignment = Alignment(horizontal="right", vertical="center")
        if is_input:
            c_val.fill = input_fill
            c_val.font = font_input
            c_val.border = input_border
            ws.cell(idx, 5).border = input_border
        else:
            c_val.fill = accent_green_fill if idx in (9, 10) else calc_fill
            c_val.font = font_kpi if idx in (9, 10) else font_calc
            c_val.border = calc_border
            ws.cell(idx, 5).border = calc_border
        ws.row_dimensions[idx].height = 24

    # -------------------------------------------------------------------------
    # BLOCO 2: CONFIGURAÇÕES / VARIÁVEIS GLOBAIS (G5:L10)
    # -------------------------------------------------------------------------
    ws.merge_cells("G5:L5")
    ws["G5"] = "2. CONFIGURAÇÕES GLOBAIS & SUGESTÃO DE APORTE"
    ws["G5"].fill = card_header_fill
    ws["G5"].font = font_section
    ws["G5"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    configs = [
        ("Salário Mensal (Exemplo)", 5000.00, "R$ #,##0.00", True),
        ("Sugestão de Aporte (30% do Salário)", "=J6*0.30", "R$ #,##0.00", False),
        ("Rendimento Médio da Carteira (a.m.)", 0.0085, "0.00%", True),
        ("Patrimônio com Aporte Sugerido (30%)", "=FV(taxa_mensal, prazo_anos*12, -sugestao_aporte)", "R$ #,##0.00", False),
        ("Dividendos/mês com Aporte Sugerido", "=J9*taxa_mensal", "R$ #,##0.00", False),
    ]

    for idx, (label, val, num_fmt, is_input) in enumerate(configs, start=6):
        ws.merge_cells(start_row=idx, start_column=7, end_row=idx, end_column=9)
        c_lbl = ws.cell(idx, 7, label)
        c_lbl.font = font_label
        c_lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c_lbl.border = calc_border
        ws.cell(idx, 8).border = calc_border
        ws.cell(idx, 9).border = calc_border

        ws.merge_cells(start_row=idx, start_column=10, end_row=idx, end_column=12)
        c_val = ws.cell(idx, 10, val)
        c_val.number_format = num_fmt
        c_val.alignment = Alignment(horizontal="right", vertical="center")
        if is_input:
            c_val.fill = input_fill
            c_val.font = font_input
            c_val.border = input_border
            ws.cell(idx, 11).border = input_border
            ws.cell(idx, 12).border = input_border
        else:
            c_val.fill = calc_fill
            c_val.font = font_calc
            c_val.border = calc_border
            ws.cell(idx, 11).border = calc_border
            ws.cell(idx, 12).border = calc_border

    # Fix: D8 points to J8 (taxa_mensal)
    ws["D8"] = "=taxa_mensal"

    # -------------------------------------------------------------------------
    # BLOCO 3: PROJEÇÃO DE CENÁRIOS (2 A 30 ANOS) (B13:E19)
    # -------------------------------------------------------------------------
    ws.merge_cells("B13:E13")
    ws["B13"] = "3. PROJEÇÃO DE CENÁRIOS (2 A 30 ANOS)"
    ws["B13"].fill = card_header_fill
    ws["B13"].font = font_section
    ws["B13"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[13].height = 24

    cen_headers = ["Prazo (Anos)", "Total Investido", "Patrimônio Acumulado", "Dividendos / Mês"]
    for c_idx, h in enumerate(cen_headers, start=2):
        c = ws.cell(14, c_idx, h)
        c.fill = sub_header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = calc_border
    ws.row_dimensions[14].height = 22

    anos_cenarios = [2, 5, 10, 20, 30]
    for idx, ano in enumerate(anos_cenarios, start=15):
        c_ano = ws.cell(idx, 2, ano)
        c_ano.number_format = '0" anos"'
        c_ano.alignment = Alignment(horizontal="center", vertical="center")
        c_ano.fill = calc_fill
        c_ano.font = font_calc
        c_ano.border = calc_border

        c_inv = ws.cell(idx, 3, f"=aporte*$B{idx}*12")
        c_inv.number_format = "R$ #,##0.00"
        c_inv.alignment = Alignment(horizontal="right", vertical="center")
        c_inv.fill = calc_fill
        c_inv.font = font_calc
        c_inv.border = calc_border

        c_pat = ws.cell(idx, 4, f"=FV(taxa_mensal, $B{idx}*12, -aporte)")
        c_pat.number_format = "R$ #,##0.00"
        c_pat.alignment = Alignment(horizontal="right", vertical="center")
        c_pat.fill = calc_fill
        c_pat.font = font_calc
        c_pat.border = calc_border

        c_div = ws.cell(idx, 5, f"=D{idx}*taxa_mensal")
        c_div.number_format = "R$ #,##0.00"
        c_div.alignment = Alignment(horizontal="right", vertical="center")
        c_div.fill = accent_green_fill
        c_div.font = font_label
        c_div.border = calc_border
        ws.row_dimensions[idx].height = 21

    # -------------------------------------------------------------------------
    # BLOCO 4: DIVISÃO DO APORTE POR PERFIL DE INVESTIDOR (B21:E29)
    # -------------------------------------------------------------------------
    ws.merge_cells("B21:E21")
    ws["B21"] = "4. DIVISÃO DO APORTE POR PERFIL DE INVESTIDOR"
    ws["B21"].fill = card_header_fill
    ws["B21"].font = font_section
    ws["B21"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[21].height = 24

    ws["B22"] = "Perfil Escolhido:"
    ws["B22"].font = font_label
    ws["B22"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws["B22"].border = calc_border

    ws.merge_cells("C22:E22")
    ws["C22"] = "Moderado"
    ws["C22"].font = font_input
    ws["C22"].fill = input_fill
    ws["C22"].alignment = Alignment(horizontal="center", vertical="center")
    ws["C22"].border = input_border
    ws["D22"].border = input_border
    ws["E22"].border = input_border
    ws.row_dimensions[22].height = 24

    # Validação de dados (Lista de Perfis)
    dv = DataValidation(type="list", formula1="=Base_Perfis!$F$2:$F$4", allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("C22")

    fii_headers = ["Tipo de Fundo Imobiliário", "Chave (oculta/apoio)", "% Alocação", "Valor do Aporte"]
    for c_idx, h in enumerate(fii_headers, start=2):
        c = ws.cell(23, c_idx, h)
        c.fill = sub_header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = calc_border
    ws.row_dimensions[23].height = 22

    tipos_fii = [
        "Tijolo - Logística",
        "Tijolo - Shoppings",
        "Tijolo - Lajes Corporativas",
        "Papel - CRI / Recebíveis",
        "Fundo de Fundos (FOF)",
        "Fiagro / Híbrido",
    ]

    for idx, tipo in enumerate(tipos_fii, start=24):
        c_tipo = ws.cell(idx, 2, tipo)
        c_tipo.font = font_label
        c_tipo.fill = calc_fill
        c_tipo.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c_tipo.border = calc_border

        c_chave = ws.cell(idx, 3, f'=perfil_escolhido&"|"&B{idx}')
        c_chave.font = Font(name="Calibri", size=9, color="64748B")
        c_chave.fill = calc_fill
        c_chave.alignment = Alignment(horizontal="center", vertical="center")
        c_chave.border = calc_border

        c_pct = ws.cell(idx, 4, f"=VLOOKUP(C{idx}, tabela_perfis, 4, FALSE)")
        c_pct.number_format = "0%"
        c_pct.font = font_calc
        c_pct.fill = calc_fill
        c_pct.alignment = Alignment(horizontal="center", vertical="center")
        c_pct.border = calc_border

        c_val = ws.cell(idx, 5, f"=aporte*D{idx}")
        c_val.number_format = "R$ #,##0.00"
        c_val.font = font_calc
        c_val.fill = calc_fill
        c_val.alignment = Alignment(horizontal="right", vertical="center")
        c_val.border = calc_border
        ws.row_dimensions[idx].height = 21

    # Linha Total (B30:E30)
    ws["B30"] = "TOTAL ALOCADO"
    ws["B30"].font = bold_font
    ws["B30"].fill = accent_green_fill
    ws["B30"].border = calc_border
    ws["C30"].fill = accent_green_fill
    ws["C30"].border = calc_border
    ws["D30"] = "=SUM(D24:D29)"
    ws["D30"].number_format = "0%"
    ws["D30"].font = bold_font
    ws["D30"].fill = accent_green_fill
    ws["D30"].alignment = Alignment(horizontal="center", vertical="center")
    ws["D30"].border = calc_border
    ws["E30"] = "=SUM(E24:E29)"
    ws["E30"].number_format = "R$ #,##0.00"
    ws["E30"].font = bold_font
    ws["E30"].fill = accent_green_fill
    ws["E30"].alignment = Alignment(horizontal="right", vertical="center")
    ws["E30"].border = calc_border
    ws.row_dimensions[30].height = 22

    # -------------------------------------------------------------------------
    # BLOCO 5: REINVESTIMENTO AUTOMÁTICO VS. SAQUE DOS DIVIDENDOS (B32:E37)
    # -------------------------------------------------------------------------
    ws.merge_cells("B32:E32")
    ws["B32"] = "5. REINVESTIMENTO AUTOMÁTICO VS. SAQUE DOS DIVIDENDOS"
    ws["B32"].fill = card_header_fill
    ws["B32"].font = font_section
    ws["B32"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[32].height = 24

    comp_headers = ["Estratégia no Prazo", "Patrimônio Final", "Dividendos/Mês (Final)", "Total Sacado no Período"]
    for c_idx, h in enumerate(comp_headers, start=2):
        c = ws.cell(33, c_idx, h)
        c.fill = sub_header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = calc_border
    ws.row_dimensions[33].height = 22

    # Linha 34: Com Reinvestimento Automático
    ws.cell(34, 2, "Com Reinvestimento (Juros Compostos)").font = font_label
    ws.cell(34, 2).fill = accent_green_fill
    ws.cell(34, 2).border = calc_border

    ws.cell(34, 3, "=D9").number_format = "R$ #,##0.00"
    ws.cell(34, 3).font = font_kpi
    ws.cell(34, 3).fill = accent_green_fill
    ws.cell(34, 3).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(34, 3).border = calc_border

    ws.cell(34, 4, "=D10").number_format = "R$ #,##0.00"
    ws.cell(34, 4).font = font_kpi
    ws.cell(34, 4).fill = accent_green_fill
    ws.cell(34, 4).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(34, 4).border = calc_border

    ws.cell(34, 5, 0).number_format = "R$ #,##0.00"
    ws.cell(34, 5).font = font_calc
    ws.cell(34, 5).fill = calc_fill
    ws.cell(34, 5).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(34, 5).border = calc_border
    ws.row_dimensions[34].height = 22

    # Linha 35: Sem Reinvestimento (Saque Mensal dos Dividendos)
    ws.cell(35, 2, "Sem Reinvestimento (Saque Mensal)").font = font_label
    ws.cell(35, 2).fill = calc_fill
    ws.cell(35, 2).border = calc_border

    ws.cell(35, 3, "=aporte*prazo_anos*12").number_format = "R$ #,##0.00"
    ws.cell(35, 3).font = font_calc
    ws.cell(35, 3).fill = calc_fill
    ws.cell(35, 3).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(35, 3).border = calc_border

    ws.cell(35, 4, "=C35*taxa_mensal").number_format = "R$ #,##0.00"
    ws.cell(35, 4).font = font_calc
    ws.cell(35, 4).fill = calc_fill
    ws.cell(35, 4).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(35, 4).border = calc_border

    ws.cell(35, 5, "=aporte*taxa_mensal*(prazo_anos*12)*((prazo_anos*12)+1)/2").number_format = "R$ #,##0.00"
    ws.cell(35, 5).font = font_calc
    ws.cell(35, 5).fill = calc_fill
    ws.cell(35, 5).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(35, 5).border = calc_border
    ws.row_dimensions[35].height = 22

    # Linha 36: Diferença (Ganho por Reinvestir)
    ws.cell(36, 2, "Diferença (Efeito Juros Compostos)").font = bold_font
    ws.cell(36, 2).fill = bg_app
    ws.cell(36, 2).border = calc_border

    ws.cell(36, 3, "=C34-C35").number_format = "R$ #,##0.00"
    ws.cell(36, 3).font = bold_font
    ws.cell(36, 3).fill = bg_app
    ws.cell(36, 3).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(36, 3).border = calc_border

    ws.cell(36, 4, "=D34-D35").number_format = "R$ #,##0.00"
    ws.cell(36, 4).font = bold_font
    ws.cell(36, 4).fill = bg_app
    ws.cell(36, 4).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(36, 4).border = calc_border

    ws.cell(36, 5, "=E34-E35").number_format = "R$ #,##0.00"
    ws.cell(36, 5).font = bold_font
    ws.cell(36, 5).fill = bg_app
    ws.cell(36, 5).alignment = Alignment(horizontal="right", vertical="center")
    ws.cell(36, 5).border = calc_border
    ws.row_dimensions[36].height = 22

    # -------------------------------------------------------------------------
    # INTERVALOS NOMEADOS (DEFINED NAMES)
    # -------------------------------------------------------------------------
    named_ranges = {
        "aporte": "Simulador_FIIs!$D$6",
        "prazo_anos": "Simulador_FIIs!$D$7",
        "taxa_mensal": "Simulador_FIIs!$J$8",
        "salario": "Simulador_FIIs!$J$6",
        "sugestao_aporte": "Simulador_FIIs!$J$7",
        "perfil_escolhido": "Simulador_FIIs!$C$22",
        "tabela_perfis": "Base_Perfis!$A$2:$D$19",
    }
    for name, ref in named_ranges.items():
        wb.defined_names.add(DefinedName(name, attr_text=ref))

    # -------------------------------------------------------------------------
    # GRÁFICOS (EVOLUÇÃO)
    # -------------------------------------------------------------------------
    # 1. Gráfico de Barras: Patrimônio Acumulado por Cenário (G13:L20)
    bar = BarChart()
    bar.type = "col"
    bar.title = "Patrimônio Acumulado por Cenário (2 a 30 Anos)"
    bar.y_axis.title = "Patrimônio (R$)"
    bar.x_axis.title = "Prazo"
    bar.legend = None
    data_bar = Reference(ws, min_col=4, min_row=14, max_row=19)
    cats_bar = Reference(ws, min_col=2, min_row=15, max_row=19)
    bar.add_data(data_bar, titles_from_data=True)
    bar.set_categories(cats_bar)
    bar.width = 16
    bar.height = 8
    ws.add_chart(bar, "G13")

    # 2. Gráfico de Pizza: Divisão do Aporte por Tipo de FII (G22:L30)
    pie = PieChart()
    pie.title = "Divisão do Aporte por Tipo de FII"
    data_pie = Reference(ws, min_col=5, min_row=23, max_row=29)
    cats_pie = Reference(ws, min_col=2, min_row=24, max_row=29)
    pie.add_data(data_pie, titles_from_data=True)
    pie.set_categories(cats_pie)
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.width = 16
    pie.height = 9
    ws.add_chart(pie, "G22")

    # Ajuste de larguras de coluna
    col_widths = {
        "A": 3,
        "B": 28,
        "C": 22,
        "D": 22,
        "E": 20,
        "F": 3,
        "G": 18,
        "H": 14,
        "I": 14,
        "J": 16,
        "K": 14,
        "L": 14,
        "M": 3,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    # Configurar impressão em página única (paisagem) para exportação contínua
    ws.print_area = "B2:L36"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1

    wb.save("simulador_fiis.xlsx")
    print("Planilha simulador_fiis.xlsx gerada com sucesso!")


if __name__ == "__main__":
    create_workbook()
