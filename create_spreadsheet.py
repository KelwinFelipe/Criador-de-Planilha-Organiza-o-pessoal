"""
Planilha Financeira Minimalista Ultra-Premium v4
Design focado em limpeza visual, minimalismo e estética Fintech.
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import PieChart, BarChart, Reference, DoughnutChart, LineChart
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
import datetime

class UltraPremiumFinanceManager:
    def __init__(self, filename="Planilha_Financeira_Premium_2026.xlsx"):
        self.filename = filename
        self.wb = openpyxl.Workbook()
        
        # ═══════════════════════════════════════════════════════════════
        # SLATE & EMERALD MINIMALIST PALETTE
        # ═══════════════════════════════════════════════════════════════
        self.COLORS = {
            'PRIMARY': "0F172A",      # Slate 900 (Textos/Títulos)
            'SECONDARY': "64748B",    # Slate 500 (Textos secundários)
            'SUCCESS': "10B981",      # Emerald 500 (Receitas/Atalhos)
            'DANGER': "F43F5E",       # Rose 500 (Despesas)
            'BG': "F8FAFC",           # Fundo Geral
            'WHITE': "FFFFFF",
            'BORDER': "E2E8F0",       # Slate 200
            'HEADER_BG': "F1F5F9",    # Slate 100
        }
        
        self.fonts = {
            'title': Font(name='Segoe UI', size=18, bold=True, color=self.COLORS['PRIMARY']),
            'kpi_val': Font(name='Segoe UI', size=24, bold=True, color=self.COLORS['PRIMARY']),
            'kpi_label': Font(name='Segoe UI', size=10, color=self.COLORS['SECONDARY']),
            'header': Font(name='Segoe UI', size=9, bold=True, color=self.COLORS['SECONDARY']),
            'normal': Font(name='Segoe UI', size=10, color=self.COLORS['PRIMARY']),
            'tiny': Font(name='Segoe UI', size=8, color=self.COLORS['SECONDARY']),
        }

    def _apply_base_style(self, ws):
        # Limpa as linhas de grade para parecer um app
        ws.sheet_view.showGridLines = False
        # Cor de fundo sólida para toda a área
        for row in range(1, 100):
            for col in range(1, 30):
                ws.cell(row=row, column=col).fill = PatternFill(start_color=self.COLORS['BG'], end_color=self.COLORS['BG'], fill_type="solid")

    def create_dashboard(self):
        ws = self.wb.active
        ws.title = "Visão Geral"
        self._apply_base_style(ws)
        
        # Título Minimalista
        ws['B2'] = "Finance Dashboard 2026"
        ws['B2'].font = self.fonts['title']
        
        # Cards de KPI (Estilo Flutuante)
        kpis = [
            ("RECEITA TOTAL", "='Movimentações'!C3", "B4"),
            ("DESPESA TOTAL", "='Movimentações'!F3", "E4"),
            ("SALDO LÍQUIDO", "=B5-E5", "H4"),
        ]
        
        for label, formula, pos in kpis:
            # Estilo do Card
            cell_label = ws[pos]
            cell_label.value = label
            cell_label.font = self.fonts['kpi_label']
            
            # Valor (Célula abaixo do label)
            target_pos = pos[0] + str(int(pos[1:]) + 1)
            cell_val = ws[target_pos]
            cell_val.value = formula
            cell_val.font = self.fonts['kpi_val']
            cell_val.number_format = 'R$ #,##0'
            
        # Área de Gráficos
        # ( Placeholder para o script saber onde colocar )
        ws.column_dimensions['B'].width = 25
        ws.column_dimensions['E'].width = 25
        ws.column_dimensions['H'].width = 25

    def create_transactions(self):
        ws = self.wb.create_sheet("Movimentações")
        self._apply_base_style(ws)
        
        ws['B2'] = "Lançamentos Recentes"
        ws['B2'].font = Font(name='Segoe UI', size=14, bold=True, color=self.COLORS['PRIMARY'])
        
        headers = ["DATA", "TIPO", "CATEGORIA", "DESCRIÇÃO", "VALOR", "STATUS"]
        for col, text in enumerate(headers, start=2):
            cell = ws.cell(row=4, column=col)
            cell.value = text
            cell.font = self.fonts['header']
            cell.alignment = Alignment(horizontal='left')
            cell.border = Border(bottom=Side(style='thin', color=self.COLORS['BORDER']))
            
        # Formatação de Tabela "Invisível"
        for row in range(5, 50):
            for col in range(2, 8):
                cell = ws.cell(row=row, column=col)
                cell.fill = PatternFill(start_color=self.COLORS['WHITE'], end_color=self.COLORS['WHITE'], fill_type="solid")
                cell.border = Border(bottom=Side(style='thin', color="F1F5F9"))
                cell.font = self.fonts['normal']
            ws.cell(row=row, column=6).number_format = 'R$ #,##0.00'

        # Totais ocultos para o Dashboard
        ws['C3'] = f'=SUMIF(C5:C500, "Receita", F5:F500)'
        ws['F3'] = f'=SUMIF(C5:C500, "Despesa", F5:F500)'
        
        ws.column_dimensions['B'].width = 12
        ws.column_dimensions['D'].width = 20
        ws.column_dimensions['E'].width = 30
        ws.column_dimensions['F'].width = 15

    def create_settings(self):
        ws = self.wb.create_sheet("Preferências")
        self._apply_base_style(ws)
        ws['B2'] = "Personalização"
        ws['B2'].font = self.fonts['title']
        
        ws['B4'] = "Categorias"
        ws['B4'].font = self.fonts['header']
        
        cats = ["🏠 Moradia", "🛒 Alimentação", "🚗 Transporte", "🎮 Lazer", "🏥 Saúde"]
        for i, cat in enumerate(cats, start=5):
            ws[f'B{i}'] = cat
            ws[f'B{i}'].font = self.fonts['normal']
            ws[f'B{i}'].fill = PatternFill(start_color=self.COLORS['WHITE'], end_color=self.COLORS['WHITE'], fill_type="solid")

    def generate(self):
        print("[*] Gerando Planilha Minimalista...")
        self.create_dashboard()
        self.create_transactions()
        self.create_settings()
        self.wb.active = self.wb["Visão Geral"]
        self.wb.save(self.filename)
        print(f"[OK] Planilha '{self.filename}' gerada.")

if __name__ == "__main__":
    manager = UltraPremiumFinanceManager()
    manager.generate()
