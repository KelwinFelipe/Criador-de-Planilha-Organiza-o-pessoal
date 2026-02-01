"""
Planilha Financeira Premium v3
Design profissional inspirado em planilhas premium vendidas online.
Estrutura simplificada: Dashboard, Lançamentos, Configuração
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.chart import PieChart, BarChart, Reference, DoughnutChart
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.utils import get_column_letter
from openpyxl.drawing.fill import GradientFillProperties
import datetime


class PremiumFinanceSpreadsheet:
    """
    Creates a premium, professionally designed financial spreadsheet.
    Inspired by high-end spreadsheets sold online.
    """

    def __init__(self, filename="Planilha_Financeira_Premium_2026.xlsx"):
        self.filename = filename
        self.wb = openpyxl.Workbook()
        self.year = 2026
        
        # ═══════════════════════════════════════════════════════════════
        # PREMIUM COLOR PALETTE - Green Finance Theme
        # ═══════════════════════════════════════════════════════════════
        self.COLORS = {
            # Primary Colors
            'PRIMARY': "1E5631",        # Deep Forest Green
            'PRIMARY_LIGHT': "2E7D4A",  # Medium Green
            'ACCENT': "A4DE02",         # Lime Green (highlights)
            
            # Status Colors
            'SUCCESS': "27AE60",         # Emerald Green
            'WARNING': "F39C12",         # Golden Orange
            'DANGER': "E74C3C",          # Coral Red
            'INFO': "3498DB",            # Sky Blue
            
            # Neutral Colors
            'WHITE': "FFFFFF",
            'BG_LIGHT': "F8F9FA",        # Light Gray Background
            'BG_ALT': "E9ECEF",          # Alternate Row
            'TEXT_DARK': "2C3E50",       # Dark Text
            'TEXT_MUTED': "6C757D",      # Muted Text
            'BORDER': "DEE2E6",          # Soft Border
            'BORDER_DARK': "ADB5BD",     # Darker Border
            
            # Chart Colors (Vibrant Palette)
            'CHART_1': "1E5631",  # Deep Green
            'CHART_2': "F39C12",  # Gold
            'CHART_3': "E74C3C",  # Red
            'CHART_4': "3498DB",  # Blue
            'CHART_5': "9B59B6",  # Purple
            'CHART_6': "1ABC9C",  # Teal
        }
        
        # ═══════════════════════════════════════════════════════════════
        # FONT DEFINITIONS
        # ═══════════════════════════════════════════════════════════════
        self.fonts = {
            'title': Font(name='Calibri', size=24, bold=True, color=self.COLORS['WHITE']),
            'subtitle': Font(name='Calibri', size=12, color=self.COLORS['WHITE']),
            'header': Font(name='Calibri', size=11, bold=True, color=self.COLORS['WHITE']),
            'subheader': Font(name='Calibri', size=11, bold=True, color=self.COLORS['TEXT_DARK']),
            'normal': Font(name='Calibri', size=11, color=self.COLORS['TEXT_DARK']),
            'kpi_value': Font(name='Calibri', size=28, bold=True, color=self.COLORS['PRIMARY']),
            'kpi_label': Font(name='Calibri', size=10, color=self.COLORS['TEXT_MUTED']),
            'instruction': Font(name='Calibri', size=10, italic=True, color=self.COLORS['TEXT_MUTED']),
            'money_positive': Font(name='Calibri', size=11, bold=True, color=self.COLORS['SUCCESS']),
            'money_negative': Font(name='Calibri', size=11, bold=True, color=self.COLORS['DANGER']),
        }
        
        # ═══════════════════════════════════════════════════════════════
        # FILL STYLES
        # ═══════════════════════════════════════════════════════════════
        self.fills = {
            'primary': PatternFill(start_color=self.COLORS['PRIMARY'], end_color=self.COLORS['PRIMARY'], fill_type="solid"),
            'primary_light': PatternFill(start_color=self.COLORS['PRIMARY_LIGHT'], end_color=self.COLORS['PRIMARY_LIGHT'], fill_type="solid"),
            'white': PatternFill(start_color=self.COLORS['WHITE'], end_color=self.COLORS['WHITE'], fill_type="solid"),
            'bg_light': PatternFill(start_color=self.COLORS['BG_LIGHT'], end_color=self.COLORS['BG_LIGHT'], fill_type="solid"),
            'bg_alt': PatternFill(start_color=self.COLORS['BG_ALT'], end_color=self.COLORS['BG_ALT'], fill_type="solid"),
            'success': PatternFill(start_color=self.COLORS['SUCCESS'], end_color=self.COLORS['SUCCESS'], fill_type="solid"),
            'warning': PatternFill(start_color=self.COLORS['WARNING'], end_color=self.COLORS['WARNING'], fill_type="solid"),
            'danger': PatternFill(start_color=self.COLORS['DANGER'], end_color=self.COLORS['DANGER'], fill_type="solid"),
            'accent': PatternFill(start_color=self.COLORS['ACCENT'], end_color=self.COLORS['ACCENT'], fill_type="solid"),
        }
        
        # ═══════════════════════════════════════════════════════════════
        # BORDER STYLES
        # ═══════════════════════════════════════════════════════════════
        thin_border = Side(style='thin', color=self.COLORS['BORDER'])
        self.borders = {
            'thin': Border(left=thin_border, right=thin_border, top=thin_border, bottom=thin_border),
            'bottom_only': Border(bottom=Side(style='thin', color=self.COLORS['BORDER_DARK'])),
        }
        
        # ═══════════════════════════════════════════════════════════════
        # CATEGORIES (Default)
        # ═══════════════════════════════════════════════════════════════
        self.expense_categories = [
            "🏠 Moradia", "💡 Contas (Luz/Água/Gás)", "🛒 Mercado/Alimentação",
            "🚗 Transporte", "📱 Internet/Telefone", "🏥 Saúde/Farmácia",
            "🎓 Educação", "🎮 Lazer/Entretenimento", "👔 Vestuário",
            "📦 Assinaturas", "🐕 Pets", "💳 Outros"
        ]
        
        self.income_categories = [
            "💼 Salário", "💰 Freelance/Extra", "📈 Investimentos",
            "🎁 Bônus/13º", "🏦 Rendimentos", "📦 Outros"
        ]

    def _apply_print_settings(self, ws):
        """Configures the worksheet for professional printing."""
        ws.page_setup.orientation = 'landscape'
        ws.page_setup.paperSize = 9  # A4
        ws.page_margins.left = 0.5
        ws.page_margins.right = 0.5
        ws.page_margins.top = 0.75
        ws.page_margins.bottom = 0.75
        ws.print_options.horizontalCentered = True

    def _create_header_bar(self, ws, title, subtitle="", start_row=1, end_col=10):
        """Creates the premium header bar with title."""
        # Merge cells for header
        ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row + 1, end_column=end_col)
        
        # Fill header area
        for col in range(1, end_col + 1):
            for row in range(start_row, start_row + 2):
                ws.cell(row=row, column=col).fill = self.fills['primary']
        
        # Title
        title_cell = ws.cell(row=start_row, column=1)
        title_cell.value = title
        title_cell.font = self.fonts['title']
        title_cell.alignment = Alignment(horizontal='left', vertical='center', indent=1)

    def _create_instruction_box(self, ws, text, row, start_col=1, end_col=10):
        """Creates an instruction box with helpful text."""
        ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=end_col)
        cell = ws.cell(row=row, column=start_col)
        cell.value = f"💡 {text}"
        cell.font = self.fonts['instruction']
        cell.fill = self.fills['bg_light']
        cell.alignment = Alignment(horizontal='left', vertical='center', indent=1)
        cell.border = self.borders['thin']

    def _create_kpi_card(self, ws, row, col, label, formula, color_key='PRIMARY'):
        """Creates a KPI card with label and value."""
        # Card background (3 rows x 2 cols)
        for r in range(row, row + 3):
            for c in range(col, col + 2):
                ws.cell(row=r, column=c).fill = self.fills['white']
                ws.cell(row=r, column=c).border = self.borders['thin']
        
        # Merge for value display
        ws.merge_cells(start_row=row, start_column=col, end_row=row + 1, end_column=col + 1)
        
        # Value
        value_cell = ws.cell(row=row, column=col)
        value_cell.value = formula
        value_cell.font = Font(name='Calibri', size=24, bold=True, color=self.COLORS[color_key])
        value_cell.alignment = Alignment(horizontal='center', vertical='center')
        value_cell.number_format = 'R$ #,##0.00'
        
        # Label
        ws.merge_cells(start_row=row + 2, start_column=col, end_row=row + 2, end_column=col + 1)
        label_cell = ws.cell(row=row + 2, column=col)
        label_cell.value = label
        label_cell.font = self.fonts['kpi_label']
        label_cell.alignment = Alignment(horizontal='center', vertical='center')

    # ═══════════════════════════════════════════════════════════════════════
    # ABA 1: CONFIGURAÇÃO
    # ═══════════════════════════════════════════════════════════════════════
    def create_config_sheet(self):
        """Creates the Configuration sheet - User edits this ONCE."""
        ws = self.wb.active
        ws.title = "⚙️ Configuração"
        ws.sheet_properties.tabColor = self.COLORS['PRIMARY']
        
        # Set column widths
        ws.column_dimensions['A'].width = 3
        ws.column_dimensions['B'].width = 30
        ws.column_dimensions['C'].width = 20
        ws.column_dimensions['D'].width = 5
        ws.column_dimensions['E'].width = 30
        ws.column_dimensions['F'].width = 20
        
        # Header
        self._create_header_bar(ws, "⚙️ CONFIGURAÇÃO", end_col=6)
        
        # Instruction
        self._create_instruction_box(ws, 
            "Configure suas categorias e orçamentos APENAS UMA VEZ. Depois, use apenas a aba Lançamentos.", 
            row=4, end_col=6)
        
        # ─── RECEITA MENSAL ───
        ws['B6'] = "📊 RECEITA MENSAL ESPERADA"
        ws['B6'].font = self.fonts['subheader']
        
        ws['B7'] = "Seu salário líquido:"
        ws['B7'].font = self.fonts['normal']
        ws['C7'] = 5000
        ws['C7'].number_format = 'R$ #,##0.00'
        ws['C7'].font = Font(name='Calibri', size=14, bold=True, color=self.COLORS['SUCCESS'])
        ws['C7'].fill = self.fills['bg_light']
        ws['C7'].border = self.borders['thin']
        
        # ─── CATEGORIAS DE DESPESA ───
        ws['B10'] = "📤 CATEGORIAS DE DESPESA"
        ws['B10'].font = self.fonts['subheader']
        
        ws['B11'] = "Categoria"
        ws['C11'] = "Orçamento Mensal"
        for cell in [ws['B11'], ws['C11']]:
            cell.font = self.fonts['header']
            cell.fill = self.fills['primary']
            cell.alignment = Alignment(horizontal='center')
        
        for i, cat in enumerate(self.expense_categories, start=12):
            ws[f'B{i}'] = cat
            ws[f'C{i}'] = 500  # Default budget
            ws[f'B{i}'].font = self.fonts['normal']
            ws[f'C{i}'].number_format = 'R$ #,##0.00'
            ws[f'C{i}'].fill = self.fills['bg_light'] if i % 2 == 0 else self.fills['white']
            ws[f'B{i}'].fill = self.fills['bg_light'] if i % 2 == 0 else self.fills['white']
            ws[f'B{i}'].border = self.borders['thin']
            ws[f'C{i}'].border = self.borders['thin']
        
        # ─── CATEGORIAS DE RECEITA ───
        ws['E10'] = "📥 CATEGORIAS DE RECEITA"
        ws['E10'].font = self.fonts['subheader']
        
        ws['E11'] = "Categoria"
        ws['E11'].font = self.fonts['header']
        ws['E11'].fill = self.fills['primary']
        ws['E11'].alignment = Alignment(horizontal='center')
        
        for i, cat in enumerate(self.income_categories, start=12):
            ws[f'E{i}'] = cat
            ws[f'E{i}'].font = self.fonts['normal']
            ws[f'E{i}'].fill = self.fills['bg_light'] if i % 2 == 0 else self.fills['white']
            ws[f'E{i}'].border = self.borders['thin']
        
        self._apply_print_settings(ws)

    # ═══════════════════════════════════════════════════════════════════════
    # ABA 2: LANÇAMENTOS
    # ═══════════════════════════════════════════════════════════════════════
    def create_transactions_sheet(self):
        """Creates the Transactions sheet - Where user enters ALL data."""
        ws = self.wb.create_sheet("💰 Lançamentos")
        ws.sheet_properties.tabColor = self.COLORS['WARNING']
        
        # Set column widths
        ws.column_dimensions['A'].width = 3
        ws.column_dimensions['B'].width = 14  # Data
        ws.column_dimensions['C'].width = 12  # Tipo
        ws.column_dimensions['D'].width = 25  # Categoria
        ws.column_dimensions['E'].width = 35  # Descrição
        ws.column_dimensions['F'].width = 16  # Valor
        ws.column_dimensions['G'].width = 12  # Status
        ws.column_dimensions['H'].width = 12  # Mês
        
        # Header
        self._create_header_bar(ws, "💰 LANÇAMENTOS", end_col=8)
        
        # Instruction
        self._create_instruction_box(ws,
            "INSIRA SEUS DADOS AQUI! Use os dropdowns para facilitar. Receitas e Despesas no mesmo lugar.",
            row=4, end_col=8)
        
        # Table Headers
        headers = ["DATA", "TIPO", "CATEGORIA", "DESCRIÇÃO", "VALOR", "STATUS", "MÊS"]
        for col, header in enumerate(headers, start=2):
            cell = ws.cell(row=6, column=col)
            cell.value = header
            cell.font = self.fonts['header']
            cell.fill = self.fills['primary']
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = self.borders['thin']
        
        # Set row height for header
        ws.row_dimensions[6].height = 25
        
        # Freeze panes
        ws.freeze_panes = "B7"
        
        # Data rows setup (pre-format 500 rows)
        for row in range(7, 507):
            for col in range(2, 9):
                cell = ws.cell(row=row, column=col)
                cell.font = self.fonts['normal']
                cell.border = self.borders['thin']
                # Alternate row colors
                if row % 2 == 0:
                    cell.fill = self.fills['bg_alt']
                else:
                    cell.fill = self.fills['white']
            
            # Date format
            ws.cell(row=row, column=2).number_format = 'DD/MM/YYYY'
            # Value format
            ws.cell(row=row, column=6).number_format = 'R$ #,##0.00'
            # Month formula
            ws.cell(row=row, column=8).value = f'=IF(B{row}="","",TEXT(B{row},"MMMM"))'
        
        # ─── DATA VALIDATIONS ───
        # Type dropdown
        type_dv = DataValidation(
            type="list",
            formula1='"💵 Receita,💸 Despesa"',
            allow_blank=True
        )
        type_dv.error = "Selecione: Receita ou Despesa"
        type_dv.errorTitle = "Tipo Inválido"
        ws.add_data_validation(type_dv)
        type_dv.add("C7:C506")
        
        # Category dropdown (combines income + expense categories)
        all_categories = self.expense_categories + self.income_categories
        cat_formula = f"='⚙️ Configuração'!$B$12:$B${11+len(self.expense_categories)}"
        cat_dv = DataValidation(
            type="list",
            formula1=cat_formula,
            allow_blank=True
        )
        ws.add_data_validation(cat_dv)
        cat_dv.add("D7:D506")
        
        # Status dropdown
        status_dv = DataValidation(
            type="list",
            formula1='"✅ Pago,⏳ Pendente,📅 Agendado"',
            allow_blank=True
        )
        ws.add_data_validation(status_dv)
        status_dv.add("G7:G506")
        
        # Auto-filter
        ws.auto_filter.ref = "B6:H506"
        
        # ─── EXAMPLE DATA ───
        example_data = [
            (datetime.date(2026, 1, 5), "💵 Receita", "💼 Salário", "Salário Janeiro", 5000, "✅ Pago"),
            (datetime.date(2026, 1, 10), "💸 Despesa", "🏠 Moradia", "Aluguel", 1500, "✅ Pago"),
            (datetime.date(2026, 1, 12), "💸 Despesa", "🛒 Mercado/Alimentação", "Compras do mês", 800, "✅ Pago"),
            (datetime.date(2026, 1, 15), "💸 Despesa", "💡 Contas (Luz/Água/Gás)", "Conta de luz", 180, "⏳ Pendente"),
        ]
        
        for row, data in enumerate(example_data, start=7):
            ws.cell(row=row, column=2).value = data[0]  # Data
            ws.cell(row=row, column=3).value = data[1]  # Tipo
            ws.cell(row=row, column=4).value = data[2]  # Categoria
            ws.cell(row=row, column=5).value = data[3]  # Descrição
            ws.cell(row=row, column=6).value = data[4]  # Valor
            ws.cell(row=row, column=7).value = data[5]  # Status
        
        # ─── TOTALS SECTION ───
        ws['B3'] = "TOTAL RECEITAS:"
        ws['B3'].font = Font(name='Calibri', size=11, bold=True, color=self.COLORS['SUCCESS'])
        ws['C3'] = '=SUMIF(C7:C506,"💵 Receita",F7:F506)'
        ws['C3'].number_format = 'R$ #,##0.00'
        ws['C3'].font = Font(name='Calibri', size=12, bold=True, color=self.COLORS['SUCCESS'])
        
        ws['E3'] = "TOTAL DESPESAS:"
        ws['E3'].font = Font(name='Calibri', size=11, bold=True, color=self.COLORS['DANGER'])
        ws['F3'] = '=SUMIF(C7:C506,"💸 Despesa",F7:F506)'
        ws['F3'].number_format = 'R$ #,##0.00'
        ws['F3'].font = Font(name='Calibri', size=12, bold=True, color=self.COLORS['DANGER'])
        
        self._apply_print_settings(ws)

    # ═══════════════════════════════════════════════════════════════════════
    # ABA 3: DASHBOARD
    # ═══════════════════════════════════════════════════════════════════════
    def create_dashboard_sheet(self):
        """Creates the Dashboard - Visual overview (read-only)."""
        ws = self.wb.create_sheet("📊 Dashboard")
        ws.sheet_properties.tabColor = self.COLORS['SUCCESS']
        
        # Set column widths
        for col in range(1, 15):
            ws.column_dimensions[get_column_letter(col)].width = 12
        ws.column_dimensions['A'].width = 3
        
        # Header
        self._create_header_bar(ws, f"📊 DASHBOARD FINANCEIRO {self.year}", end_col=14)
        
        # Instruction
        self._create_instruction_box(ws,
            "Este painel é AUTOMÁTICO! Os dados são calculados a partir da aba Lançamentos. NÃO EDITE.",
            row=4, end_col=14)
        
        # ─── KPI CARDS ───
        # Card 1: Total Receitas
        self._create_kpi_card(ws, row=6, col=2, 
            label="📥 RECEITAS", 
            formula="='💰 Lançamentos'!C3",
            color_key='SUCCESS')
        
        # Card 2: Total Despesas
        self._create_kpi_card(ws, row=6, col=5,
            label="📤 DESPESAS",
            formula="='💰 Lançamentos'!F3",
            color_key='DANGER')
        
        # Card 3: Saldo
        self._create_kpi_card(ws, row=6, col=8,
            label="💰 SALDO",
            formula="='💰 Lançamentos'!C3-'💰 Lançamentos'!F3",
            color_key='PRIMARY')
        
        # Card 4: % Economizado
        ws.merge_cells(start_row=6, start_column=11, end_row=7, end_column=12)
        pct_cell = ws.cell(row=6, column=11)
        pct_cell.value = "=IF('💰 Lançamentos'!C3=0,0,('💰 Lançamentos'!C3-'💰 Lançamentos'!F3)/'💰 Lançamentos'!C3)"
        pct_cell.font = Font(name='Calibri', size=24, bold=True, color=self.COLORS['INFO'])
        pct_cell.alignment = Alignment(horizontal='center', vertical='center')
        pct_cell.number_format = '0%'
        pct_cell.fill = self.fills['white']
        pct_cell.border = self.borders['thin']
        
        ws.merge_cells(start_row=8, start_column=11, end_row=8, end_column=12)
        pct_label = ws.cell(row=8, column=11)
        pct_label.value = "📈 % ECONOMIZADO"
        pct_label.font = self.fonts['kpi_label']
        pct_label.alignment = Alignment(horizontal='center')
        pct_label.fill = self.fills['white']
        pct_label.border = self.borders['thin']
        
        # ─── DATA TABLE FOR CHARTS (Hidden columns) ───
        # Summary by category
        ws['P1'] = "Categoria"
        ws['Q1'] = "Gasto"
        
        for i, cat in enumerate(self.expense_categories, start=2):
            ws[f'P{i}'] = cat
            ws[f'Q{i}'] = f"=SUMIF('💰 Lançamentos'!D:D,P{i},'💰 Lançamentos'!F:F)"
        
        # Monthly summary
        months_pt = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
                     "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
        
        ws['S1'] = "Mês"
        ws['T1'] = "Despesas"
        ws['U1'] = "Receitas"
        
        for i, month in enumerate(months_pt, start=2):
            ws[f'S{i}'] = month
            ws[f'T{i}'] = f'=SUMIFS(\'💰 Lançamentos\'!F:F,\'💰 Lançamentos\'!H:H,S{i},\'💰 Lançamentos\'!C:C,"💸 Despesa")'
            ws[f'U{i}'] = f'=SUMIFS(\'💰 Lançamentos\'!F:F,\'💰 Lançamentos\'!H:H,S{i},\'💰 Lançamentos\'!C:C,"💵 Receita")'
        
        # ─── CHARTS ───
        # 1. Donut Chart - Expenses by Category
        donut = DoughnutChart()
        donut.title = "Despesas por Categoria"
        donut.style = 26
        
        labels = Reference(ws, min_col=16, min_row=2, max_row=len(self.expense_categories)+1)
        data = Reference(ws, min_col=17, min_row=2, max_row=len(self.expense_categories)+1)
        donut.add_data(data)
        donut.set_categories(labels)
        donut.width = 15
        donut.height = 10
        
        # Add data labels
        donut.dataLabels = DataLabelList()
        donut.dataLabels.showPercent = True
        donut.dataLabels.showCatName = False
        donut.dataLabels.showVal = False
        
        ws.add_chart(donut, "B11")
        
        # 2. Bar Chart - Monthly Overview
        bar = BarChart()
        bar.title = "Evolução Mensal"
        bar.style = 10
        bar.type = "col"
        
        bar_categories = Reference(ws, min_col=19, min_row=2, max_row=13)
        bar_expenses = Reference(ws, min_col=20, min_row=1, max_row=13)
        bar_income = Reference(ws, min_col=21, min_row=1, max_row=13)
        
        bar.add_data(bar_expenses, titles_from_data=True)
        bar.add_data(bar_income, titles_from_data=True)
        bar.set_categories(bar_categories)
        bar.width = 18
        bar.height = 10
        
        ws.add_chart(bar, "H11")
        
        # Hide data columns
        for col in ['P', 'Q', 'R', 'S', 'T', 'U']:
            ws.column_dimensions[col].hidden = True
        
        self._apply_print_settings(ws)

    # ═══════════════════════════════════════════════════════════════════════
    # GENERATE
    # ═══════════════════════════════════════════════════════════════════════
    def generate(self):
        """Generates the complete workbook."""
        print("[*] Criando planilha premium...")
        
        self.create_config_sheet()
        print("   [OK] Aba Configuracao criada")
        
        self.create_transactions_sheet()
        print("   [OK] Aba Lancamentos criada")
        
        self.create_dashboard_sheet()
        print("   [OK] Aba Dashboard criada")
        
        # Set Dashboard as default view
        self.wb.active = self.wb["📊 Dashboard"]
        
        # Save
        self.wb.save(self.filename)
        print(f"\n[SUCESSO] Planilha '{self.filename}' gerada com sucesso!")
        print("   Abra no Excel ou Google Sheets para visualizar.")


if __name__ == "__main__":
    spreadsheet = PremiumFinanceSpreadsheet()
    spreadsheet.generate()
