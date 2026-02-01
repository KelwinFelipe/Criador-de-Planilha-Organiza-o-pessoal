"""
Planilha Financeira Profissional v5 - Business Premium
Equilíbrio entre design moderno e facilidade de uso.
Inclui Menu de Navegação, Dashboards e Dados de Exemplo.
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import PieChart, BarChart, Reference, DoughnutChart
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
import datetime

class BusinessPremiumFinanceManager:
    def __init__(self, filename="Planilha_Financeira_Premium_2026.xlsx"):
        self.filename = filename
        self.year = 2026
        self.wb = openpyxl.Workbook()
        
        # ═══════════════════════════════════════════════════════════════
        # BUSINESS PREMIUM PALETTE
        # ═══════════════════════════════════════════════════════════════
        self.COLORS = {
            'NAVY': "1E293B",        # Azul Escuro Executivo (Menu/Cabeçalhos)
            'PRIMARY': "3B82F6",     # Azul Royal (Destaques)
            'SUCCESS': "22C55E",     # Verde Sucesso
            'DANGER': "EF4444",      # Vermelho Alerta
            'BG': "F8FAFC",           # Fundo Cinza Claro
            'WHITE': "FFFFFF",
            'BORDER': "CBD5E1",       # Cinza de Borda
            'TEXT_PRIMARY': "0F172A", 
            'TEXT_MUTED': "64748B",
        }
        
        self.fonts = {
            'nav': Font(name='Segoe UI', size=11, bold=True, color="FFFFFF"),
            'title': Font(name='Segoe UI', size=20, bold=True, color=self.COLORS['TEXT_PRIMARY']),
            'header': Font(name='Segoe UI', size=10, bold=True, color="FFFFFF"),
            'normal': Font(name='Segoe UI', size=10, color=self.COLORS['TEXT_PRIMARY']),
            'kpi_label': Font(name='Segoe UI', size=10, color=self.COLORS['TEXT_MUTED']),
            'kpi_val': Font(name='Segoe UI', size=24, bold=True, color=self.COLORS['TEXT_PRIMARY']),
        }

    def _apply_layout(self, ws):
        ws.sheet_view.showGridLines = False
        # Background branco suave
        for r in range(1, 100):
            for c in range(1, 30):
                ws.cell(row=r, column=c).fill = PatternFill(start_color=self.COLORS['BG'], end_color=self.COLORS['BG'], fill_type="solid")

    def _create_navigation(self, ws, active_tab):
        """Cria o menu de navegação no topo."""
        tabs = [("🏠 DASHBOARD", "Dashboard"), ("📝 LANÇAMENTOS", "Movimentações"), ("⚙️ AJUSTES", "Configuração")]
        
        # Barra de fundo do menu
        for col in range(2, 20):
            ws.cell(row=1, column=col).fill = PatternFill(start_color=self.COLORS['NAVY'], end_color=self.COLORS['NAVY'], fill_type="solid")
        
        for i, (label, name) in enumerate(tabs):
            col = 2 + (i * 3)
            ws.merge_cells(start_row=1, start_column=col, end_row=1, end_column=col+2)
            cell = ws.cell(row=1, column=col)
            cell.value = label
            cell.font = self.fonts['nav']
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Destacar aba ativa
            if name == active_tab:
                cell.fill = PatternFill(start_color=self.COLORS['PRIMARY'], end_color=self.COLORS['PRIMARY'], fill_type="solid")
        
        ws.row_dimensions[1].height = 30

    def create_dashboard(self):
        ws = self.wb.active
        ws.title = "Dashboard"
        self._apply_layout(ws)
        self._create_navigation(ws, "Dashboard")
        
        # Cabeçalho do Dashboard
        ws['B3'] = f"Resumo Financeiro {self.year}"
        ws['B3'].font = self.fonts['title']
        
        # Cards de KPI
        # Layout: Label na linha 5, Valor na linha 6
        kpis = [
            ("💰 SALDO TOTAL", "='Movimentações'!C3", "B5", self.COLORS['PRIMARY']),
            ("📈 TOTAL RECEITAS", "='Movimentações'!C4", "E5", self.COLORS['SUCCESS']),
            ("📉 TOTAL DESPESAS", "='Movimentações'!F4", "H5", self.COLORS['DANGER']),
        ]
        
        for label, formula, pos, color in kpis:
            col_letter = pos[0]
            row_num = int(pos[1:])
            
            # Card Background
            for r in range(row_num, row_num + 3):
                for c in range(ord(col_letter)-64, ord(col_letter)-64 + 2):
                    ws.cell(row=r, column=c).fill = PatternFill(start_color=self.COLORS['WHITE'], end_color=self.COLORS['WHITE'], fill_type="solid")
                    ws.cell(row=r, column=c).border = Border(left=Side(style='thin', color=self.COLORS['BORDER']), 
                                                             right=Side(style='thin', color=self.COLORS['BORDER']), 
                                                             top=Side(style='thin', color=self.COLORS['BORDER']), 
                                                             bottom=Side(style='thin', color=self.COLORS['BORDER']))
            
            # Label
            ws[pos] = label
            ws[pos].font = self.fonts['kpi_label']
            
            # Value
            val_pos = col_letter + str(row_num + 1)
            ws[val_pos] = formula
            ws[val_pos].font = Font(name='Segoe UI', size=22, bold=True, color=color)
            ws[val_pos].number_format = '"R$ " #,##0'

        # Largura das colunas para os cards
        ws.column_dimensions['B'].width = 15
        ws.column_dimensions['C'].width = 15
        ws.column_dimensions['D'].width = 5
        ws.column_dimensions['E'].width = 15
        ws.column_dimensions['F'].width = 15
        ws.column_dimensions['G'].width = 5
        ws.column_dimensions['H'].width = 15
        ws.column_dimensions['I'].width = 15

    def create_transactions(self):
        ws = self.wb.create_sheet("Movimentações")
        self._apply_layout(ws)
        self._create_navigation(ws, "Movimentações")
        
        ws['B3'] = "Registro de Entradas e Saídas"
        ws['B3'].font = Font(name='Segoe UI', size=16, bold=True, color=self.COLORS['TEXT_PRIMARY'])
        
        # Cabeçalho da Tabela
        headers = ["DATA", "TIPO", "CATEGORIA", "DESCRIÇÃO", "VALOR", "STATUS"]
        for i, text in enumerate(headers):
            col = 2 + i
            cell = ws.cell(row=5, column=col)
            cell.value = text
            cell.font = self.fonts['header']
            cell.fill = PatternFill(start_color=self.COLORS['NAVY'], end_color=self.COLORS['NAVY'], fill_type="solid")
            cell.alignment = Alignment(horizontal='center')
        
        # Dados de Exemplo (Placeholders)
        examples = [
            (datetime.date(2026, 1, 5), "Receita", "Salário", "Pagamento Mensal", 5000, "Pago"),
            (datetime.date(2026, 1, 10), "Despesa", "Moradia", "Aluguel", 1500, "Pago"),
            (datetime.date(2026, 1, 12), "Despesa", "Alimentação", "Supermercado", 600, "Pendente"),
        ]
        
        for r_idx, (dt, tp, cat, desc, val, st) in enumerate(examples, start=6):
            ws.cell(row=r_idx, column=2).value = dt
            ws.cell(row=r_idx, column=3).value = tp
            ws.cell(row=r_idx, column=4).value = cat
            ws.cell(row=r_idx, column=5).value = desc
            ws.cell(row=r_idx, column=6).value = val
            ws.cell(row=r_idx, column=7).value = st
            
        # Formatação das linhas de dados
        for r in range(6, 50):
            for c in range(2, 8):
                cell = ws.cell(row=r, column=c)
                cell.fill = PatternFill(start_color=self.COLORS['WHITE'], end_color=self.COLORS['WHITE'], fill_type="solid")
                cell.border = Border(bottom=Side(style='thin', color=self.COLORS['BORDER']))
                cell.font = self.fonts['normal']
                if r <= 8: # Destacar exemplos com itálico leve
                    cell.font = Font(name='Segoe UI', size=10, italic=True, color=self.COLORS['TEXT_MUTED'])
            
            ws.cell(row=r, column=2).number_format = 'DD/MM/YYYY'
            ws.cell(row=r, column=6).number_format = '"R$ " #,##0.00'

        # Totais para o Dashboard
        ws['C4'] = '=SUMIF(C6:C500, "Receita", F6:F500)'
        ws['F4'] = '=SUMIF(C6:C500, "Despesa", F6:F500)'
        ws['C3'] = '=C4-F4' # Saldo Central
        
        # Ocultar linha de cálculos
        ws.row_dimensions[4].visible = False
        
        ws.column_dimensions['B'].width = 12
        ws.column_dimensions['C'].width = 12
        ws.column_dimensions['D'].width = 15
        ws.column_dimensions['E'].width = 30
        ws.column_dimensions['F'].width = 15
        ws.column_dimensions['G'].width = 12

    def create_settings(self):
        ws = self.wb.create_sheet("Configuração")
        self._apply_layout(ws)
        self._create_navigation(ws, "Configuração")
        
        ws['B3'] = "Configurações de Categorias"
        ws['B3'].font = Font(name='Segoe UI', size=16, bold=True, color=self.COLORS['TEXT_PRIMARY'])
        
        ws['B5'] = "Edite suas categorias abaixo para que apareçam nos lançamentos."
        ws['B5'].font = Font(name='Segoe UI', size=10, italic=True, color=self.COLORS['TEXT_MUTED'])
        
        cats = ["Salário", "Freelance", "Moradia", "Alimentação", "Transporte", "Lazer", "Saúde", "Educação"]
        ws['B7'] = "SUAS CATEGORIAS"
        ws['B7'].font = self.fonts['header']
        ws['B7'].fill = PatternFill(start_color=self.COLORS['NAVY'], end_color=self.COLORS['NAVY'], fill_type="solid")
        
        for i, cat in enumerate(cats, start=8):
            ws[f'B{i}'] = cat
            ws[f'B{i}'].font = self.fonts['normal']
            ws[f'B{i}'].fill = PatternFill(start_color=self.COLORS['WHITE'], end_color=self.COLORS['WHITE'], fill_type="solid")
            ws[f'B{i}'].border = Border(bottom=Side(style='thin', color=self.COLORS['BORDER']))

        ws.column_dimensions['B'].width = 30

    def generate(self):
        print("[*] Gerando Planilha Business Premium V5...")
        self.create_dashboard()
        self.create_transactions()
        self.create_settings()
        self.wb.active = self.wb["Dashboard"]
        self.wb.save(self.filename)
        print(f"[OK] Planilha '{self.filename}' gerada com sucesso.")

if __name__ == "__main__":
    manager = BusinessPremiumFinanceManager()
    manager.generate()
