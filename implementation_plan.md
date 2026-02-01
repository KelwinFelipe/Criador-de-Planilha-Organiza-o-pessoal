# Plano de Implementação - Planilha Financeira Profissional (V2)

Este documento detalha a estrutura e as funcionalidades da planilha de organização financeira pessoal, focando na implementação das funcionalidades que faltam.

## 1. Visão Geral
A planilha será compatível com Excel e Google Sheets, focada em automação de cálculos e visualização clara de gastos fixos, variáveis e "invisíveis", com uma estética "Dark Mode Fintech".

## User Review Required
> [!IMPORTANT]
> A planilha usará o ano de 2026 como base, dado o contexto atual.
> As cores serão alteradas para um esquema de cores Dark Mode (Cinza Escuro, Azul Neon, Verde Esmeralda).

## Proposed Changes

### [Core Management]
#### [MODIFY] [create_spreadsheet.py](file:///c:/Users/Kelwin/Pictures/repositório/Planilias/create_spreadsheet.py)
- **Atualização da Paleta de Cores**: Alterar `self.COLORS` para tons mais escuros.
- **Implementação da Aba "Metas & Sinking Funds"**: Adicionar método `create_goals_sheet`.
- **Implementação da Aba "Calculadora de Dívidas"**: Adicionar método `create_debt_snowball_sheet`.
- **Melhoria do Dashboard**: Adicionar novos KPIs e melhorar a disposição dos gráficos.

## Verification Plan

### Automated Tests
- Executar `python create_spreadsheet.py` e verificar se o arquivo é gerado sem erros.

### Manual Verification
- Abrir o arquivo `Planilha_Financeira_Executiva_2026.xlsx` no Excel ou Google Sheets.
- Verificar se todas as abas foram criadas corretamente.
- Testar os dropdowns na aba "Lançamentos".
- Verificar se as fórmulas do Dashboard estão funcionando (atualizar um valor em Lançamentos e ver o gráfico mudar).

