"""
SISTEMA DE AUTOMAÇÃO DE RELATÓRIOS
Autor: Kaylan Izaac <3
Descrição: Automatiza processamento de planilhas e geração de relatórios gerenciais
"""

import pandas as pd
import os
from datetime import datetime
import matplotlib.pyplot as plt
import seaborn as sns
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, Reference
import warnings
warnings.filterwarnings('ignore')

sns.set_style("whitegrid")
plt.rcParams['figure.figsize'] = (12, 6)

print("=" * 70)
print("SISTEMA DE AUTOMAÇÃO DE RELATÓRIOS".center(70))
print("=" * 70)

print("\n[1] Configurando caminhos...")

base_dir = os.path.dirname(os.path.abspath(__file__))
pasta_entrada = os.path.join(base_dir, '..', 'dados_entrada')
pasta_saida = os.path.join(base_dir, '..', 'dados_saida')

os.makedirs(pasta_saida, exist_ok=True)

print(f"> Pasta entrada: {pasta_entrada}")
print(f"> Pasta saída: {pasta_saida}")

# ============================================================================
# 2. CARREGAR E CONSOLIDAR PLANILHAS
# ============================================================================
print("\n[2] Carregando planilhas...")

dados_consolidados = []

total_arquivos = 0

for arquivo in os.listdir(pasta_entrada):
    if arquivo.endswith('.xlsx') or arquivo.endswith('.xls'):
        caminho_completo = os.path.join(pasta_entrada, arquivo)
        
        try:
            df = pd.read_excel(caminho_completo)
            
            df['Arquivo_Origem'] = arquivo
            
            dados_consolidados.append(df)
            
            print(f"> {arquivo}: {len(df)} registros carregados")
            total_arquivos += 1
            
        except Exception as e:
            print(f"X Erro ao processar {arquivo}: {str(e)}")

if dados_consolidados:
    df_completo = pd.concat(dados_consolidados, ignore_index=True)
    print(f"\n> Total consolidado: {len(df_completo)} registros de {total_arquivos} arquivos")
else:
    print("\nX Nenhum arquivo encontrado!")
    exit()

# ============================================================================
# 3. PROCESSAR E LIMPAR DADOS
# ============================================================================
print("\n[3] Processando dados...")

df_completo['Data'] = pd.to_datetime(df_completo['Data'], format='%d/%m/%Y', errors='coerce')

df_completo['Mes'] = df_completo['Data'].dt.month
df_completo['Ano'] = df_completo['Data'].dt.year
df_completo['Mes_Nome'] = df_completo['Data'].dt.strftime('%B')

df_completo = df_completo.dropna(subset=['Data', 'Total'])

ticket_medio = df_completo['Total'].sum() / len(df_completo)

print(f"> Dados processados e limpos")
print(f"> Período: {df_completo['Data'].min().date()} até {df_completo['Data'].max().date()}")

# ============================================================================
# 4. GERAR ANÁLISES
# ============================================================================
print("\n[4] Gerando análises...")

vendas_por_vendedor = df_completo.groupby('Vendedor').agg({
    'Total': ['sum', 'count', 'mean']
}).round(2)
vendas_por_vendedor.columns = ['Faturamento_Total', 'Num_Vendas', 'Ticket_Medio']
vendas_por_vendedor = vendas_por_vendedor.sort_values('Faturamento_Total', ascending=False)

vendas_por_produto = df_completo.groupby('Produto').agg({
    'Quantidade': 'sum',
    'Total': 'sum'
}).round(2)
vendas_por_produto.columns = ['Quantidade_Total', 'Faturamento_Total']
vendas_por_produto = vendas_por_produto.sort_values('Faturamento_Total', ascending=False)

vendas_por_mes = df_completo.groupby(['Ano', 'Mes', 'Mes_Nome']).agg({
    'Total': 'sum',
    'Quantidade': 'sum'
}).reset_index().sort_values(['Ano', 'Mes'])

total_faturamento = df_completo['Total'].sum()
total_vendas = len(df_completo)
produto_mais_vendido = vendas_por_produto['Quantidade_Total'].idxmax()
melhor_vendedor = vendas_por_vendedor['Faturamento_Total'].idxmax()

print(f"\n> RESUMO:")
print(f"   - Faturamento Total: R$ {total_faturamento:,.2f}")
print(f"   - Total de Vendas: {total_vendas}")
print(f"   - Ticket Médio: R$ {ticket_medio:,.2f}")
print(f"   - Produto Mais Vendido: {produto_mais_vendido}")
print(f"   - Melhor Vendedor: {melhor_vendedor}")

# ============================================================================
# 5. GERAR GRÁFICOS
# ============================================================================
print("\n[5] Gerando visualizações...")

plt.figure(figsize=(10, 6))
vendas_por_vendedor['Faturamento_Total'].plot(kind='barh', color='steelblue', alpha=0.8)
plt.title('Faturamento por Vendedor', fontsize=14, fontweight='bold')
plt.xlabel('Faturamento (R$)')
plt.ylabel('Vendedor')
plt.grid(axis='x', alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(pasta_saida, 'grafico_vendedores.png'), dpi=300, bbox_inches='tight')
plt.close()
print("> Gráfico 1 salvo: grafico_vendedores.png")

plt.figure(figsize=(10, 6))
vendas_por_produto.head(5)['Faturamento_Total'].plot(kind='bar', color='coral', alpha=0.8)
plt.title('Top 5 Produtos por Faturamento', fontsize=14, fontweight='bold')
plt.xlabel('Produto')
plt.ylabel('Faturamento (R$)')
plt.xticks(rotation=45, ha='right')
plt.grid(axis='y', alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(pasta_saida, 'grafico_produtos.png'), dpi=300, bbox_inches='tight')
plt.close()
print("> Gráfico 2 salvo: grafico_produtos.png")

plt.figure(figsize=(12, 6))
plt.plot(range(len(vendas_por_mes)), vendas_por_mes['Total'], 
         marker='o', linewidth=2, markersize=8, color='seagreen')
plt.title('Evolução do Faturamento Mensal', fontsize=14, fontweight='bold')
plt.xlabel('Mês')
plt.ylabel('Faturamento (R$)')
plt.xticks(range(len(vendas_por_mes)), vendas_por_mes['Mes_Nome'], rotation=45)
plt.grid(alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(pasta_saida, 'grafico_evolucao.png'), dpi=300, bbox_inches='tight')
plt.close()
print("> Gráfico 3 salvo: grafico_evolucao.png")

# ============================================================================
# 6. EXPORTAR RELATÓRIO EM EXCEL
# ============================================================================
print("\n[6] Gerando relatório Excel...")

timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
nome_relatorio = f'relatorio_vendas_{timestamp}.xlsx'
caminho_relatorio = os.path.join(pasta_saida, nome_relatorio)

with pd.ExcelWriter(caminho_relatorio, engine='openpyxl') as writer:
    resumo = pd.DataFrame({
        'KPI': ['Faturamento Total', 'Total de Vendas', 'Ticket Médio', 
                'Produto Mais Vendido', 'Melhor Vendedor'],
        'Valor': [
            f'R$ {total_faturamento:,.2f}',
            total_vendas,
            f'R$ {ticket_medio:,.2f}',
            produto_mais_vendido,
            melhor_vendedor
        ]
    })
    resumo.to_excel(writer, sheet_name='Resumo', index=False)
    
    vendas_por_vendedor.to_excel(writer, sheet_name='Por Vendedor')
    
    vendas_por_produto.to_excel(writer, sheet_name='Por Produto')
    
    vendas_por_mes.to_excel(writer, sheet_name='Evolucao Mensal', index=False)
    
    df_completo.to_excel(writer, sheet_name='Dados Completos', index=False)

print("> Formatando relatório...")
wb = load_workbook(caminho_relatorio)

ws_resumo = wb['Resumo']
for cell in ws_resumo[1]:
    cell.font = Font(bold=True, size=12)
    cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    cell.font = Font(bold=True, color="FFFFFF")
    cell.alignment = Alignment(horizontal='center')

for sheet in wb.sheetnames:
    ws = wb[sheet]
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(cell.value)
            except:
                pass
        adjusted_width = (max_length + 2) * 1.2
        ws.column_dimensions[column_letter].width = adjusted_width

wb.save(caminho_relatorio)
print(f"✓ Relatório salvo: {nome_relatorio}")

# ============================================================================
# 7. GERAR RELATÓRIO HTML
# ============================================================================
print("\n[7] Gerando relatório HTML...")

from datetime import datetime

html_content = f"""
<!DOCTYPE html>
<html lang="pt-br">
<head>
<meta charset="UTF-8">
<title>Relatório de Vendas</title>
<meta name="viewport" content="width=device-width, initial-scale=1.0">

<!-- ICONS -->
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.0/css/all.min.css">

<!-- GOOGLE FONT -->
<link href="https://fonts.googleapis.com/css2?family=Poppins:wght@300;400;600;700&display=swap" rel="stylesheet">

<style>
:root {{
    --bg:#0f172a;
    --card:#111827;
    --primary:#38bdf8;
    --secondary:#6366f1;
    --text:#e5e7eb;
    --muted:#9ca3af;
}}

*{{margin:0;padding:0;box-sizing:border-box;font-family:'Poppins',sans-serif;}}

body{{
    background:radial-gradient(circle at top,#1e293b,#020617);
    color:var(--text);
    padding:40px;
}}

.container{{
    max-width:1300px;
    margin:auto;
    background:linear-gradient(145deg,#020617,#020617);
    padding:40px;
    border-radius:20px;
    box-shadow:0 0 60px rgba(56,189,248,.25);
    animation:fadeIn 1s ease;
}}

@keyframes fadeIn{{
    from{{opacity:0;transform:translateY(20px)}}
    to{{opacity:1;transform:translateY(0)}}
}}

h1{{
    text-align:center;
    font-size:2.8em;
    background:linear-gradient(90deg,var(--primary),var(--secondary));
    -webkit-background-clip:text;
    color:transparent;
}}

.timestamp{{
    text-align:center;
    margin-top:8px;
    color:var(--muted);
}}

.kpi-grid{{
    display:grid;
    grid-template-columns:repeat(auto-fit,minmax(220px,1fr));
    gap:25px;
    margin:50px 0;
}}

.kpi-card{{
    background:linear-gradient(145deg,#020617,#111827);
    border:1px solid #1f2933;
    padding:30px;
    border-radius:18px;
    text-align:center;
    transition:.4s;
    position:relative;
    overflow:hidden;
}}

.kpi-card:hover{{
    transform:translateY(-6px) scale(1.02);
    box-shadow:0 0 30px rgba(56,189,248,.4);
}}

.kpi-card i{{
    font-size:32px;
    color:var(--primary);
    margin-bottom:10px;
}}

.kpi-label{{
    font-size:.9em;
    color:var(--muted);
}}

.kpi-value{{
    font-size:2.2em;
    font-weight:700;
    margin-top:8px;
}}

.chart-section{{
    margin-top:60px;
}}

.chart-section h2{{
    font-size:1.6em;
    color:var(--primary);
    border-left:5px solid var(--primary);
    padding-left:15px;
}}

.chart-grid{{
    margin-top:25px;
    display:grid;
    grid-template-columns:repeat(auto-fit,minmax(350px,1fr));
    gap:25px;
}}

.chart-grid img{{
    width:100%;
    border-radius:14px;
    transition:.4s;
}}

.chart-grid img:hover{{
    transform:scale(1.03);
    box-shadow:0 0 25px rgba(56,189,248,.5);
}}

table{{
    width:100%;
    margin-top:25px;
    border-collapse:collapse;
}}

th{{
    background:#020617;
    color:var(--primary);
    padding:15px;
    text-align:left;
}}

td{{
    padding:14px;
    border-bottom:1px solid #1f2933;
}}

tr:hover{{
    background:#020617;
}}

.footer{{
    text-align:center;
    margin-top:70px;
    padding-top:30px;
    border-top:1px solid #1f2933;
    color:var(--muted);
}}

/* LOADER */
.loader{{
    position:fixed;
    inset:0;
    background:#020617;
    display:flex;
    align-items:center;
    justify-content:center;
    z-index:999;
}}

.loader div{{
    width:60px;
    height:60px;
    border:6px solid #1f2933;
    border-top:6px solid var(--primary);
    border-radius:50%;
    animation:spin 1s linear infinite;
}}

@keyframes spin{{
    to{{transform:rotate(360deg)}}
}}
</style>
</head>

<body>

<div class="loader" id="loader"><div></div></div>

<div class="container" style="display:none" id="content">

<h1><i class="fa-solid fa-chart-line"></i> Relatório de Vendas</h1>
<p class="timestamp">Gerado em: {datetime.now().strftime('%d/%m/%Y às %H:%M')}</p>

<div class="kpi-grid">

<div class="kpi-card">
<i class="fa-solid fa-sack-dollar"></i>
<div class="kpi-label">Faturamento Total</div>
<div class="kpi-value" data-value="{total_faturamento}">0</div>
</div>

<div class="kpi-card">
<i class="fa-solid fa-cart-shopping"></i>
<div class="kpi-label">Total de Vendas</div>
<div class="kpi-value" data-value="{total_vendas}">0</div>
</div>

<div class="kpi-card">
<i class="fa-solid fa-receipt"></i>
<div class="kpi-label">Ticket Médio</div>
<div class="kpi-value" data-value="{ticket_medio}">0</div>
</div>

<div class="kpi-card">
<i class="fa-solid fa-trophy"></i>
<div class="kpi-label">Melhor Vendedor</div>
<div class="kpi-value" style="font-size:1.3em">{melhor_vendedor}</div>
</div>

</div>

<div class="chart-section">
<h2>📈 Análises Visuais</h2>
<div class="chart-grid">
<img src="grafico_vendedores.png">
<img src="grafico_produtos.png">
<img src="grafico_evolucao.png">
</div>
</div>

<div class="chart-section">
<h2>👥 Ranking de Vendedores</h2>
<table>
<thead>
<tr>
<th>Vendedor</th>
<th>Faturamento</th>
<th>Nº Vendas</th>
<th>Ticket Médio</th>
</tr>
</thead>
<tbody>
"""

for vendedor, row in vendas_por_vendedor.iterrows():
    html_content += f"""
<tr>
<td><i class="fa-solid fa-user"></i> {vendedor}</td>
<td>R$ {row['Faturamento_Total']:,.2f}</td>
<td>{int(row['Num_Vendas'])}</td>
<td>R$ {row['Ticket_Medio']:,.2f}</td>
</tr>
"""

html_content += """
</tbody>
</table>
</div>

<div class="footer">
<p><strong>Relatório gerado automaticamente</strong></p>
<p>Sistema de Automação de Relatórios</p>
<p>Desenvolvido por <b>Kaylan Izaac</b></p>
</div>

</div>

<script>
window.addEventListener('load', () => {
    const loader = document.getElementById('loader');
    const content = document.getElementById('content');
    loader.style.display = 'none';
    content.style.display = 'block';

    // Contadores animados apenas para números
    document.querySelectorAll('.kpi-value[data-value]').forEach(el => {
        let target = parseFloat(el.dataset.value);
        if(isNaN(target)) target = 0;
        let count = 0;
        let step = target / 60;
        let interval = setInterval(() => {
            count += step;
            if(count >= target){
                el.innerText = target.toLocaleString('pt-BR',{minimumFractionDigits:0});
                clearInterval(interval);
            } else {
                el.innerText = Math.floor(count).toLocaleString('pt-BR');
            }
        }, 25);
    });
});
</script>

</body>
</html>
"""

caminho_html = os.path.join(pasta_saida, f'relatorio_vendas_{timestamp}.html')
with open(caminho_html, 'w', encoding='utf-8') as f:
    f.write(html_content)

print(f"> Relatório HTML salvo: relatorio_vendas_{timestamp}.html")

# ============================================================================
# 8. RESUMO FINAL
# ============================================================================
print("\n" + "=" * 70)
print("PROCESSAMENTO CONCLUÍDO COM SUCESSO!".center(70))
print("=" * 70)

print(f"\n> Arquivos gerados em: {pasta_saida}")
print(f"   - {nome_relatorio}")
print(f"   - relatorio_vendas_{timestamp}.html")
print("   - grafico_vendedores.png")
print("   - grafico_produtos.png")
print("   - grafico_evolucao.png")

print(f"\n> Tempo economizado: ~2 horas → ~5 minutos")
print(f"> Total processado: {total_arquivos} arquivos | {len(df_completo)} registros")

print("\n" + "=" * 70)