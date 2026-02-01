# Plano de Implementação - Planilha Financeira Profissional

Este documento detalha a estrutura e as funcionalidades da planilha de organização financeira pessoal.

## 1. Visão Geral
A planilha será compatível com Excel e Google Sheets, focada em automação de cálculos e visualização clara de gastos fixos, variáveis e "invisíveis".

## 2. Estrutura de Abas

### Aba: Dashboard (Design Premium)
- **Tema Escuro (Dark Mode)**: Fundo escuro com cores vibrantes para os dados.
- **Efeito Glassmorphism**: Cards de resumo com bordas leves e visual translúcido.
- **KPIs Dinâmicos**: Receita, Despesas Totais, Saldo Livre e % de Progresso da Poupança.
- **Gráficos Avançados**: Gráfico de Rosca (Donut) para gastos e Barras para Orçado vs. Real.

### Aba: Lançamentos (Uso Diário)
- Interface limpa com dropdowns inteligentes.
- Categorias detalhadas, incluindo:
  - **Dívidas**: Estratégia de Debt Snowball (Bola de Neve).
  - **Sinking Funds**: Reservas para gastos futuros (Viagens, Manutenção Corretiva).

### Aba: Metas e Sinking Funds (Novo)
- Acompanhamento de objetivos específicos (ex: Troca de Carro, Reserva de Emergência).
- Cálculo automático de quanto guardar por mês para atingir a meta.

### Aba: Configurações
- Definição do Salário.
- Configuração de metas de economia.

## 3. Design de Saída e Estética
- **Paleta de Cores**: Tons de cinza escuro, azul neon e verde esmeralda para um visual "Fintech".
- **Fontes**: Uso de fontes modernas (Inter ou Roboto, se disponível; Calibri/Arial como fallback).
- **Interatividade**: Segmentadores de dados (Slicers) para filtrar meses ou categorias no Dashboard.

## 4. Recursos Avançados Incluídos
- **Calculadora de Dívidas (Snowball)**: Ajuda a priorizar qual conta pagar primeiro.
- **Sinking Funds**: Gestão de reservas para que você nunca seja pego de surpresa por gastos anuais (IPVA, IPTU).

## 4. Próximos Passos
1. Geração do arquivo `.xlsx`.
2. Criação do arquivo `README.md` com instruções de uso.
