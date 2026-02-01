import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import PieChart, Reference, BarChart, DoughnutChart
from openpyxl.worksheet.datavalidation import DataValidation
import datetime

def create_pro_budget_spreadsheet():
    wb = openpyxl.Workbook()
    
    # Color Palette (Clean Professional Light Mode)
    BG_WHITE = "FFFFFF"
    HEADER_BG = "F5F5F5"
    ACCENT_BLUE = "007ACC"
    ACCENT_GREEN = "00AA55"
    TEXT_DARK = "333333"
    BORDER_GREY = "CCCCCC"
    ALERT_RED = "FF4444"

    # Common Styles
    font_main = Font(name='Inter', size=11, color=TEXT_DARK)
    font_header = Font(name='Inter', size=14, bold=True, color=ACCENT_BLUE)
    fill_header = PatternFill(start_color=HEADER_BG, end_color=HEADER_BG, fill_type="solid")
    
    border_subtle = Border(left=Side(style='thin', color=BORDER_GREY),
                          right=Side(style='thin', color=BORDER_GREY),
                          top=Side(style='thin', color=BORDER_GREY),
                          bottom=Side(style='thin', color=BORDER_GREY))

    # 1. Sheet: Configuração
    ws_config = wb.active
    ws_config.title = "Configuração"
    ws_config.sheet_properties.tabColor = "555555"
    
    # Removed dark mode loop

    ws_config['B2'] = "CONFIGURAÇÕES PRO 2026"
    ws_config['B2'].font = font_header
    
    ws_config['B4'] = "Receita Mensal (Salário)"
    ws_config['C4'] = 5000
    ws_config['C4'].font = font_main
    
    ws_config['B6'] = "CATEGORIAS"
    ws_config['B6'].font = Font(bold=True, color=ACCENT_GREEN)
    
    categories = [
        "Aluguel/Parcela Casa", "Água", "Luz", "Internet/TV", "Gás",
        "Ração Pet", "Veterinário/PetShop", "Gasolina/Etanol", "Manutenção Carro",
        "Mercado", "Lazer/Delivery", "Saúde/Farmácia", "Assinaturas (Netflix/iCloud)",
        "Reserva Emergência", "Metas", "Outros"
    ]
    
    for i, cat in enumerate(categories, start=7):
        cell = ws_config[f'B{i}']
        cell.value = cat
        cell.font = font_main

    # 2. Sheet: Metas (was Sinking Funds)
    ws_sinking = wb.create_sheet("Metas")
    ws_sinking.sheet_properties.tabColor = ACCENT_GREEN
    
    sinking_headers = ["Objetivo", "Meta Total", "Guardado", "Restante", "Mensal Sugerido"]
    for col, header in enumerate(sinking_headers, start=2):
        cell = ws_sinking.cell(row=2, column=col)
        cell.value = header
        cell.font = Font(bold=True, color=ACCENT_BLUE)
        cell.fill = fill_header
        cell.border = border_subtle

    # 3. Sheet: Lançamentos
    ws_input = wb.create_sheet("Lançamentos")
    ws_input.sheet_properties.tabColor = ACCENT_BLUE

    headers = ["Data", "Descrição", "Categoria", "Valor"]
    for col, header in enumerate(headers, start=2):
        cell = ws_input.cell(row=2, column=col)
        cell.value = header
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = Alignment(horizontal="center")
        cell.border = border_subtle

    # Data Validation
    dv = DataValidation(type="list", formula1=f"=Configuração!$B$7:$B${len(categories)+6}", allow_blank=True)
    ws_input.add_data_validation(dv)
    dv.add(f"D3:D1000")

    # 4. Sheet: Painel (was Dashboard)
    ws_dash = wb.create_sheet("Painel")
    ws_dash.sheet_properties.tabColor = ACCENT_BLUE

    ws_dash['B2'] = "PAINEL FINANCEIRO 2026"
    ws_dash['B2'].font = Font(name='Inter', size=20, bold=True, color=TEXT_DARK)

    # Summary Cards
    # Corrected Formula logic: Subtracting VALUES (C4-C5), not Labels (B4-B5) - Assuming C5 will calculate Expense Total
    cards = [("RECEITA TOTAL", "C4", ACCENT_BLUE), ("DESPESA TOTAL", "SUM(Lançamentos!E3:E1000)", ACCENT_GREEN), ("SALDO LIVRE", "CALCULATED", ALERT_RED)]
    
    # We need to place these values somewhere to refer to them easily or just use direct formulas in cells
    # Let's put the card titles in B4, B5, B6 and values in C4, C5, C6 for structure in Dashboard
    
    ws_dash['B4'] = "RECEITA TOTAL"
    ws_dash['C4'] = "=Configuração!C4"
    ws_dash['B4'].font = Font(bold=True, color=TEXT_DARK)
    ws_dash['C4'].font = Font(bold=True, color=ACCENT_BLUE, size=14)

    ws_dash['B5'] = "DESPESA TOTAL"
    ws_dash['C5'] = "=SUM(Lançamentos!E3:E1000)"
    ws_dash['B5'].font = Font(bold=True, color=TEXT_DARK)
    ws_dash['C5'].font = Font(bold=True, color=ACCENT_GREEN, size=14)

    ws_dash['B6'] = "SALDO LIVRE"
    ws_dash['C6'] = "=C4-C5" # Corrected formula
    ws_dash['B6'].font = Font(bold=True, color=TEXT_DARK)
    ws_dash['C6'].font = Font(bold=True, color=ALERT_RED, size=14)


    # Doughnut Chart for Categories
    ws_dash['H2'] = "Distribuição por Categoria"
    ws_dash['H2'].font = font_main
    
    # Starting data from row 3
    for i, cat in enumerate(categories, start=3):
        ws_dash[f'H{i}'] = cat
        ws_dash[f'I{i}'] = f'=SUMIF(Lançamentos!D:D, H{i}, Lançamentos!E:E)'
        ws_dash[f'H{i}'].font = Font(color=TEXT_DARK, size=9)

    chart = DoughnutChart()
    # Corrected ranges: Start from row 3 where data actually begins
    labels = Reference(ws_dash, min_col=8, min_row=3, max_row=len(categories)+2)
    data = Reference(ws_dash, min_col=9, min_row=3, max_row=len(categories)+2)
    chart.add_data(data, titles_from_data=False) # Titles False because we selected data only
    chart.set_categories(labels)
    chart.title = "Gastos por Categoria"
    ws_dash.add_chart(chart, "K3")

    # Final adjustments
    for ws in wb.worksheets:
        ws.column_dimensions['A'].width = 2
        for col in ['B', 'C', 'D', 'E', 'F']:
            ws.column_dimensions[col].width = 22

    filename = "Planilha_Financeira_Pro_2026.xlsx"
    wb.save(filename)
    print(f"Planilha Pro '{filename}' gerada com sucesso!")

if __name__ == "__main__":
    create_pro_budget_spreadsheet()
