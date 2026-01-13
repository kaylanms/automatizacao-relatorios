# 📊 Preview do Relatório:

![Preview Relatorio](images/preview.gif)

# 🤖 Sistema de Automação de Relatórios

Neste projeto fiz a automoção do processamento de múltiplas planilhas Excel gerando relatórios gerenciais completos, reduzindo o tempo de execução de uma demanda que levaria em média **2 horas** para **5 minutos**, aumentando em **95%** o ganho de **produtividade**.

## 📌 Problema Resolvido

Antes da automação, o processo manual envolvia:

- Abrir cada planilha individual
- Copiar e colar dados manualmente
- Criar tabelas dinâmicas
- Gerar gráficos um por um
- Formatar relatórios
- **Tempo total: ~2 horas**

Com a automação:

- Execução de um único comando
- Processamento automático de todos os arquivos
- Geração de relatórios formatados e planilha EXCEL com KPI's estratégicos
- **Tempo total: ~5 minutos**

## 🚀 Funcionalidades

- Leitura automática de múltiplas planilhas Excel
- Consolidação e limpeza de dados
- Cálculo de KPIs (faturamento, ticket médio, rankings)
- Geração de gráficos
- Exportação em Excel formatado
- Relatório HTML interativo
- Análises por vendedor, produto e período

## 🛠️ Tecnologias Utilizadas

- **Python**
- **Pandas** - Manipulação de dados
- **OpenPyXL** - Processamento de Excel
- **Matplotlib & Seaborn** - Visualizações
- **HTML/CSS** - Relatório web

## 📂 Estrutura do Projeto

```
automacao-relatorios/
├── dados_entrada/          # Planilhas
│   ├── vendas_janeiro.xlsx
│   ├── vendas_fevereiro.xlsx
│   └── vendas_marco.xlsx
├── dados_saida/           # Relatórios gerados
│   ├── relatorio_vendas.xlsx
│   ├── relatorio_vendas.html
│   └── graficos (PNG)
├── scripts/
│   └── gerar_relatorio.py
└── README.md
```

## 📊 Exemplo de Saída

![Table Preview](images/table.png)

### KPIs Gerados:

- Faturamento Total
- Total de Vendas
- Ticket Médio
- Produto Mais Vendido
- Melhor Vendedor

### Análises:

- Ranking de vendedores
- Top produtos
- Evolução temporal
- Comparativos mensais
