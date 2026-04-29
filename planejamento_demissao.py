import pandas as pd
from datetime import datetime
import numpy as np
import os
import re
import json

# ============================================================
# CONFIGURAÇÕES
# ============================================================
ARQUIVO_BASE = "Folha_Final_Corrigida.xlsx"
ARQUIVO_SAIDA_EXCEL = "Planejamento_Demissao_v3.xlsx"
ARQUIVO_SAIDA_HTML = "Dashboard_Demissao.html"
DATA_DEMISSAO = datetime(2026, 4, 30)

# ============================================================
# CARREGA DADOS
# ============================================================
arquivos_tentativa = ["Folha_Final_Corrigida.xlsx", "Folha_Final_Organizada.xlsx", "Relatorio_Folha_Completo.xlsx"]
df = None

for arquivo in arquivos_tentativa:
    if os.path.exists(arquivo):
        try:
            df_temp = pd.read_excel(arquivo)
            colunas_str = " ".join(df_temp.columns).lower()
            if "centro de custo" in colunas_str and ("sal" in colunas_str) and ("admiss" in colunas_str):
                df = df_temp
                print(f"[{arquivo}] carregado com sucesso como base de dados.")
                break
        except Exception as e:
            continue

if df is None:
    print("Erro: Nenhum arquivo de base válido foi encontrado na pasta.")
    exit(1)

# Normalizando os nomes das colunas pelo problema de encoding
col_cc = [c for c in df.columns if "centro de custo" in c.lower()][0]
col_nome = [c for c in df.columns if "nome" in c.lower()][0]
col_sal = [c for c in df.columns if "sal" in c.lower()][0]
col_adm = [c for c in df.columns if "admiss" in c.lower()][0]

# Tenta pegar coluna de Cargo se existir
col_cargo = None
cargo_cols = [c for c in df.columns if "cargo" in c.lower()]
if cargo_cols:
    col_cargo = cargo_cols[0]

# ============================================================
# FUNÇÕES AUXILIARES
# ============================================================
def converter_salario(valor_str):
    if pd.isna(valor_str): return 0.0
    if isinstance(valor_str, (int, float)): return float(valor_str)
    
    val = str(valor_str)
    val = re.sub(r'[^\d,.]', '', val)
    if not val:
        return 0.0
        
    if ',' in val and '.' in val:
        val = val.replace('.', '').replace(',', '.')
    elif ',' in val:
        val = val.replace(',', '.')
        
    try:
        return float(val)
    except:
        return 0.0

# ============================================================
# CÁLCULOS DE RESCISÃO
# ============================================================
dados = []

for index, row in df.iterrows():
    nome = row[col_nome]
    if pd.isna(nome): continue
    
    cc = row[col_cc]
    salario_base = converter_salario(row[col_sal])
    admissao_str = row[col_adm]
    cargo = row[col_cargo] if col_cargo else "Não informado"
    if pd.isna(cargo): cargo = "Não informado"
    
    try:
        if isinstance(admissao_str, datetime):
            dt_adm = admissao_str
        else:
            dt_adm = pd.to_datetime(admissao_str, format="%d/%m/%Y", errors='coerce')
            if pd.isna(dt_adm):
                dt_adm = pd.to_datetime(admissao_str, format="%Y-%m-%d", errors='coerce')
    except:
        continue
        
    if pd.isna(dt_adm):
        continue
    
    # Se salário é 0, pula (provavelmente dado corrompido)
    if salario_base <= 0:
        print(f"  AVISO: {nome} com salário R$ 0,00 — ignorado.")
        continue
        
    # Cálculos de tempo
    dias_trabalhados = (DATA_DEMISSAO - dt_adm).days
    anos_completos = max(0, dias_trabalhados // 365)
    meses_trabalhados_total = max(1, dias_trabalhados / 30.416)
    
    # Aviso Prévio Indenizado
    dias_aviso = 30 + (3 * anos_completos)
    if dias_aviso > 90: dias_aviso = 90
    aviso_previo_valor = (salario_base / 30) * dias_aviso
    
    data_projetada = DATA_DEMISSAO + pd.Timedelta(days=dias_aviso)
    
    # 13º Salário Proporcional (avos no ano de 2026 contando com projeção)
    avos_13 = data_projetada.month
    if data_projetada.day < 15:
        avos_13 = max(0, avos_13 - 1)
    
    decimo_terceiro = (salario_base / 12) * avos_13
    
    # Férias 
    meses_desde_aniversario = ((data_projetada - dt_adm).days % 365) / 30.416
    avos_ferias = int(round(meses_desde_aniversario))
        
    ferias_proporcionais = (salario_base / 12) * avos_ferias
    
    ferias_vencidas = 0
    if anos_completos >= 1:
        ferias_vencidas = salario_base
        
    terco_ferias = (ferias_vencidas + ferias_proporcionais) / 3
    
    # FGTS 
    estimativa_saldo_fgts = salario_base * 0.08 * meses_trabalhados_total
    multa_40_fgts = estimativa_saldo_fgts * 0.40
    
    # Multa Artigo 477 (Atraso na Rescisão)
    multa_art_477 = salario_base
    
    total_rescisao = (aviso_previo_valor + decimo_terceiro + ferias_vencidas + 
                     ferias_proporcionais + terco_ferias + multa_40_fgts + multa_art_477)
                     
    dados.append({
        "Centro de Custo": cc,
        "Nome": nome,
        "Cargo": cargo,
        "Data Admissão": dt_adm.strftime("%d/%m/%Y"),
        "Data Admissão (dt)": dt_adm,
        "Tempo de Casa (anos)": round(dias_trabalhados / 365, 1),
        "Aviso (Dias)": dias_aviso,
        "Salário Base (R$)": round(salario_base, 2),
        "Aviso Prévio Ind. (R$)": round(aviso_previo_valor, 2),
        "13º Prop. (R$)": round(decimo_terceiro, 2),
        "Férias Vencidas (R$)": round(ferias_vencidas, 2),
        "Férias Prop. (R$)": round(ferias_proporcionais, 2),
        "1/3 Férias (R$)": round(terco_ferias, 2),
        "Multa 40% FGTS (Est.) (R$)": round(multa_40_fgts, 2),
        "Multa Art. 477 (R$)": round(multa_art_477, 2),
        "Custo Total Estimado (R$)": round(total_rescisao, 2)
    })

df_output = pd.DataFrame(dados)
print(f"\n{len(df_output)} funcionários processados com sucesso.")

# ============================================================
# GERA PLANILHA EXCEL
# ============================================================
try:
    with pd.ExcelWriter(ARQUIVO_SAIDA_EXCEL, engine='openpyxl') as writer:
        
        # --- ABA RESUMO (ordenada por data de admissão, mais recente primeiro) ---
        cols_resumo = ["Centro de Custo", "Nome", "Cargo", "Data Admissão", "Data Admissão (dt)",
                       "Tempo de Casa (anos)", "Salário Base (R$)", "Custo Total Estimado (R$)"]
        df_resumo = df_output[cols_resumo].copy()
        df_resumo = df_resumo.sort_values("Data Admissão (dt)", ascending=False)
        df_resumo = df_resumo.drop(columns=["Data Admissão (dt)"])
        df_resumo.to_excel(writer, sheet_name="Resumo", index=False)
        
        # --- PREPARA DASHBOARD ---
        dash_cc = df_output.groupby("Centro de Custo")["Custo Total Estimado (R$)"].sum().reset_index()
        dash_cc.rename(columns={"Custo Total Estimado (R$)": "Total (R$)"}, inplace=True)
        dash_cc = dash_cc.sort_values("Total (R$)", ascending=False)
        
        verbas_cols = ["Aviso Prévio Ind. (R$)", "13º Prop. (R$)", "Férias Vencidas (R$)", 
                       "Férias Prop. (R$)", "1/3 Férias (R$)", "Multa 40% FGTS (Est.) (R$)", "Multa Art. 477 (R$)"]
        verbas_dict = {col: round(df_output[col].sum(), 2) for col in verbas_cols}
        dash_verbas = pd.DataFrame(list(verbas_dict.items()), columns=["Verba Rescisória", "Total (R$)"])
        dash_verbas = dash_verbas.sort_values("Total (R$)", ascending=False)
        
        try:
            df_output['Quartil Salarial'] = pd.qcut(df_output['Salário Base (R$)'], q=4, labels=['1º Quartil (Menor)', '2º Quartil', '3º Quartil', '4º Quartil (Maior)'])
        except ValueError:
            df_output['Quartil Salarial'] = pd.qcut(df_output['Salário Base (R$)'].rank(method='first'), q=4, labels=['1º Quartil (Menor)', '2º Quartil', '3º Quartil', '4º Quartil (Maior)'])
            
        dash_quartis = df_output.groupby('Quartil Salarial', observed=True).agg(
            Qtd_Funcionarios=('Nome', 'count'),
            Custo_Total=('Custo Total Estimado (R$)', 'sum')
        ).reset_index()

        # 20 menores e 20 maiores custos
        dash_20_menores = df_output[["Nome", "Centro de Custo", "Salário Base (R$)", "Custo Total Estimado (R$)"]].sort_values("Custo Total Estimado (R$)").head(20)
        dash_20_maiores = df_output[["Nome", "Centro de Custo", "Salário Base (R$)", "Custo Total Estimado (R$)"]].sort_values("Custo Total Estimado (R$)", ascending=False).head(20)

        dash_sheet = "Dashboard"
        pd.DataFrame().to_excel(writer, sheet_name=dash_sheet)
        ws = writer.sheets[dash_sheet]
        
        def write_df_to_ws(df_to_write, start_r, start_c, title):
            ws.cell(row=start_r, column=start_c, value=title)
            for c_idx, col_name in enumerate(df_to_write.columns, start=start_c):
                ws.cell(row=start_r+1, column=c_idx, value=col_name)
            for r_idx, row_vals in enumerate(df_to_write.values, start=start_r+2):
                for c_idx, val in enumerate(row_vals, start=start_c):
                    ws.cell(row=r_idx, column=c_idx, value=val)
        
        write_df_to_ws(dash_cc, 2, 2, "CUSTO TOTAL POR CENTRO DE CUSTO")
        write_df_to_ws(dash_verbas, 2, 6, "VALOR POR VERBA RESCISÓRIA")
        write_df_to_ws(dash_quartis, 2, 10, "CUSTO POR QUARTIL SALARIAL")
        
        linha_offset = 2 + max(len(dash_cc), len(dash_verbas), len(dash_quartis)) + 4
        write_df_to_ws(dash_20_maiores, linha_offset, 2, "20 MAIORES CUSTOS DE DEMISSÃO")
        write_df_to_ws(dash_20_menores, linha_offset, 8, "20 MENORES CUSTOS DE DEMISSÃO")

        # --- ABAS POR CENTRO DE CUSTO ---
        cols_aba = [c for c in df_output.columns if c not in ['Quartil Salarial', 'Data Admissão (dt)']]
        centros_custo = df_output['Centro de Custo'].dropna().unique()
        for cc in sorted(centros_custo):
            df_cc = df_output[df_output['Centro de Custo'] == cc][cols_aba]
            
            nome_aba = str(cc).replace(':', '').replace('/', '-').replace('\\', '-').replace('?', '').replace('*', '').replace('[', '').replace(']', '')
            nome_aba = nome_aba.replace("Verificar PDF", "Sem CC")
            
            if len(nome_aba) > 31:
                nome_aba = nome_aba[:31]
                
            df_cc.to_excel(writer, sheet_name=nome_aba, index=False)
            
    print(f"Excel gerado: '{ARQUIVO_SAIDA_EXCEL}'")

except PermissionError:
    print(f"ERRO: Feche o arquivo {ARQUIVO_SAIDA_EXCEL} se estiver aberto no Excel e rode o script novamente.")
    exit(1)
except Exception as e:
    print(f"Erro ao gerar Excel: {e}")
    import traceback
    traceback.print_exc()
    exit(1)

# ============================================================
# GERA DASHBOARD HTML INTERATIVO
# ============================================================
print("Gerando dashboard interativo...")

# Prepara dados JSON para os gráficos
cc_data = df_output.groupby("Centro de Custo").agg(
    total=("Custo Total Estimado (R$)", "sum"),
    qtd=("Nome", "count"),
    salario_med=("Salário Base (R$)", "mean")
).reset_index()
cc_data = cc_data.sort_values("total", ascending=False)

# Dados para gráfico de barras por CC
cc_labels = cc_data["Centro de Custo"].tolist()
cc_values = [round(v, 2) for v in cc_data["total"].tolist()]
cc_qtd = cc_data["qtd"].tolist()

# Dados para donut de verbas
verbas_labels = list(verbas_dict.keys())
verbas_labels_clean = [l.replace(" (R$)", "") for l in verbas_labels]
verbas_values = [round(v, 2) for v in verbas_dict.values()]

# Dados para quartis
q_labels = dash_quartis["Quartil Salarial"].astype(str).tolist()
q_qtd = dash_quartis["Qtd_Funcionarios"].tolist()
q_custo = [round(v, 2) for v in dash_quartis["Custo_Total"].tolist()]

# Resumo por funcionário (ordenado por data admissão, mais recente primeiro)
df_resumo_html = df_output.sort_values("Data Admissão (dt)", ascending=False)
funcionarios_json = []
for _, row in df_resumo_html.iterrows():
    funcionarios_json.append({
        "nome": row["Nome"],
        "cc": row["Centro de Custo"],
        "cargo": row["Cargo"],
        "admissao": row["Data Admissão"],
        "tempo": row["Tempo de Casa (anos)"],
        "salario": round(row["Salário Base (R$)"], 2),
        "aviso": round(row["Aviso Prévio Ind. (R$)"], 2),
        "decimo": round(row["13º Prop. (R$)"], 2),
        "ferias_v": round(row["Férias Vencidas (R$)"], 2),
        "ferias_p": round(row["Férias Prop. (R$)"], 2),
        "terco": round(row["1/3 Férias (R$)"], 2),
        "fgts": round(row["Multa 40% FGTS (Est.) (R$)"], 2),
        "art477": round(row["Multa Art. 477 (R$)"], 2),
        "total": round(row["Custo Total Estimado (R$)"], 2)
    })

# Totais gerais
total_geral = round(df_output["Custo Total Estimado (R$)"].sum(), 2)
total_funcionarios = len(df_output)
media_rescisao = round(total_geral / total_funcionarios, 2) if total_funcionarios > 0 else 0
maior_rescisao = round(df_output["Custo Total Estimado (R$)"].max(), 2)
menor_rescisao = round(df_output["Custo Total Estimado (R$)"].min(), 2)

# Top 10 maiores e menores
top10_maiores = df_output.nlargest(10, "Custo Total Estimado (R$)")[["Nome", "Centro de Custo", "Custo Total Estimado (R$)"]].values.tolist()
top10_menores = df_output.nsmallest(10, "Custo Total Estimado (R$)")[["Nome", "Centro de Custo", "Custo Total Estimado (R$)"]].values.tolist()

# Tempo de casa distribution
tempo_bins = {"< 1 ano": 0, "1-2 anos": 0, "2-3 anos": 0, "3-5 anos": 0, "5+ anos": 0}
for t in df_output["Tempo de Casa (anos)"]:
    if t < 1: tempo_bins["< 1 ano"] += 1
    elif t < 2: tempo_bins["1-2 anos"] += 1
    elif t < 3: tempo_bins["2-3 anos"] += 1
    elif t < 5: tempo_bins["3-5 anos"] += 1
    else: tempo_bins["5+ anos"] += 1

html_content = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Dashboard de Planejamento de Demissão</title>
    <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.7/dist/chart.umd.min.js"></script>
    <link rel="preconnect" href="https://fonts.googleapis.com">
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap" rel="stylesheet">
    <style>
        * {{
            margin: 0;
            padding: 0;
            box-sizing: border-box;
        }}
        
        :root {{
            --bg-primary: #0a0e1a;
            --bg-secondary: #111827;
            --bg-card: rgba(17, 24, 39, 0.8);
            --bg-card-hover: rgba(30, 41, 59, 0.9);
            --border: rgba(99, 102, 241, 0.15);
            --border-hover: rgba(99, 102, 241, 0.4);
            --text-primary: #f1f5f9;
            --text-secondary: #94a3b8;
            --text-muted: #64748b;
            --accent-1: #6366f1;
            --accent-2: #8b5cf6;
            --accent-3: #a78bfa;
            --accent-gradient: linear-gradient(135deg, #6366f1, #8b5cf6, #a78bfa);
            --danger: #ef4444;
            --success: #10b981;
            --warning: #f59e0b;
            --info: #3b82f6;
        }}
        
        body {{
            font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
            background: var(--bg-primary);
            color: var(--text-primary);
            min-height: 100vh;
            overflow-x: hidden;
        }}
        
        /* Background gradient orbs */
        body::before {{
            content: '';
            position: fixed;
            top: -40%;
            left: -20%;
            width: 80%;
            height: 80%;
            background: radial-gradient(circle, rgba(99,102,241,0.08) 0%, transparent 70%);
            pointer-events: none;
            z-index: 0;
        }}
        body::after {{
            content: '';
            position: fixed;
            bottom: -30%;
            right: -20%;
            width: 70%;
            height: 70%;
            background: radial-gradient(circle, rgba(139,92,246,0.06) 0%, transparent 70%);
            pointer-events: none;
            z-index: 0;
        }}
        
        .container {{
            max-width: 1600px;
            margin: 0 auto;
            padding: 24px;
            position: relative;
            z-index: 1;
        }}
        
        /* Header */
        .header {{
            text-align: center;
            padding: 40px 0 32px;
            position: relative;
        }}
        .header h1 {{
            font-size: 2.2rem;
            font-weight: 800;
            background: var(--accent-gradient);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
            background-clip: text;
            margin-bottom: 8px;
            letter-spacing: -0.02em;
        }}
        .header .subtitle {{
            color: var(--text-secondary);
            font-size: 1rem;
            font-weight: 400;
        }}
        .header .date-badge {{
            display: inline-block;
            margin-top: 12px;
            padding: 6px 16px;
            background: rgba(239, 68, 68, 0.15);
            border: 1px solid rgba(239, 68, 68, 0.3);
            border-radius: 20px;
            color: #fca5a5;
            font-size: 0.85rem;
            font-weight: 600;
        }}
        
        /* KPI Cards */
        .kpi-grid {{
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
            gap: 16px;
            margin-bottom: 32px;
        }}
        .kpi-card {{
            background: var(--bg-card);
            backdrop-filter: blur(20px);
            border: 1px solid var(--border);
            border-radius: 16px;
            padding: 24px;
            transition: all 0.3s ease;
            position: relative;
            overflow: hidden;
        }}
        .kpi-card::before {{
            content: '';
            position: absolute;
            top: 0;
            left: 0;
            right: 0;
            height: 3px;
            background: var(--accent-gradient);
            opacity: 0;
            transition: opacity 0.3s ease;
        }}
        .kpi-card:hover {{
            border-color: var(--border-hover);
            transform: translateY(-2px);
            box-shadow: 0 8px 32px rgba(99,102,241,0.1);
        }}
        .kpi-card:hover::before {{
            opacity: 1;
        }}
        .kpi-label {{
            color: var(--text-secondary);
            font-size: 0.8rem;
            font-weight: 500;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            margin-bottom: 8px;
        }}
        .kpi-value {{
            font-size: 1.8rem;
            font-weight: 700;
            color: var(--text-primary);
            line-height: 1.2;
        }}
        .kpi-value.danger {{ color: var(--danger); }}
        .kpi-value.success {{ color: var(--success); }}
        .kpi-value.accent {{ color: var(--accent-3); }}
        .kpi-sub {{
            color: var(--text-muted);
            font-size: 0.78rem;
            margin-top: 4px;
        }}
        
        /* Tab Navigation */
        .tab-nav {{
            display: flex;
            gap: 4px;
            margin-bottom: 24px;
            background: var(--bg-secondary);
            border-radius: 12px;
            padding: 4px;
            border: 1px solid var(--border);
            overflow-x: auto;
        }}
        .tab-btn {{
            padding: 10px 20px;
            background: transparent;
            border: none;
            color: var(--text-secondary);
            font-family: 'Inter', sans-serif;
            font-size: 0.85rem;
            font-weight: 500;
            border-radius: 8px;
            cursor: pointer;
            transition: all 0.2s ease;
            white-space: nowrap;
        }}
        .tab-btn:hover {{
            color: var(--text-primary);
            background: rgba(99,102,241,0.1);
        }}
        .tab-btn.active {{
            background: var(--accent-1);
            color: white;
            font-weight: 600;
        }}
        
        .tab-content {{
            display: none;
        }}
        .tab-content.active {{
            display: block;
            animation: fadeIn 0.3s ease;
        }}
        @keyframes fadeIn {{
            from {{ opacity: 0; transform: translateY(8px); }}
            to {{ opacity: 1; transform: translateY(0); }}
        }}
        
        /* Chart Cards */
        .chart-grid {{
            display: grid;
            grid-template-columns: repeat(2, 1fr);
            gap: 20px;
            margin-bottom: 24px;
        }}
        .chart-grid.full {{
            grid-template-columns: 1fr;
        }}
        .chart-card {{
            background: var(--bg-card);
            backdrop-filter: blur(20px);
            border: 1px solid var(--border);
            border-radius: 16px;
            padding: 24px;
            transition: border-color 0.3s ease;
        }}
        .chart-card:hover {{
            border-color: var(--border-hover);
        }}
        .chart-card h3 {{
            font-size: 1rem;
            font-weight: 600;
            margin-bottom: 16px;
            color: var(--text-primary);
        }}
        .chart-card h3 span {{
            font-weight: 400;
            color: var(--text-muted);
            font-size: 0.82rem;
            margin-left: 8px;
        }}
        .chart-container {{
            position: relative;
            width: 100%;
        }}
        
        /* Tables */
        .table-wrapper {{
            overflow-x: auto;
            border-radius: 12px;
            border: 1px solid var(--border);
        }}
        table {{
            width: 100%;
            border-collapse: collapse;
            font-size: 0.82rem;
        }}
        thead th {{
            background: rgba(99,102,241,0.12);
            color: var(--accent-3);
            font-weight: 600;
            text-transform: uppercase;
            font-size: 0.72rem;
            letter-spacing: 0.05em;
            padding: 12px 14px;
            text-align: left;
            white-space: nowrap;
            cursor: pointer;
            user-select: none;
            transition: background 0.2s;
            position: sticky;
            top: 0;
            z-index: 2;
        }}
        thead th:hover {{
            background: rgba(99,102,241,0.2);
        }}
        thead th.sorted-asc::after {{ content: ' ▲'; color: var(--accent-1); }}
        thead th.sorted-desc::after {{ content: ' ▼'; color: var(--accent-1); }}
        tbody td {{
            padding: 10px 14px;
            border-top: 1px solid rgba(99,102,241,0.06);
            color: var(--text-secondary);
            white-space: nowrap;
        }}
        tbody tr {{
            transition: background 0.15s;
        }}
        tbody tr:hover {{
            background: rgba(99,102,241,0.06);
        }}
        tbody tr:hover td {{
            color: var(--text-primary);
        }}
        .text-right {{
            text-align: right;
        }}
        .text-center {{
            text-align: center;
        }}
        .highlight-total {{
            color: var(--accent-3) !important;
            font-weight: 600;
        }}
        
        /* Search / Filter */
        .controls {{
            display: flex;
            gap: 12px;
            margin-bottom: 16px;
            flex-wrap: wrap;
        }}
        .search-box {{
            flex: 1;
            min-width: 250px;
            padding: 10px 16px;
            background: var(--bg-secondary);
            border: 1px solid var(--border);
            border-radius: 10px;
            color: var(--text-primary);
            font-family: 'Inter', sans-serif;
            font-size: 0.85rem;
            outline: none;
            transition: border-color 0.2s;
        }}
        .search-box:focus {{
            border-color: var(--accent-1);
        }}
        .search-box::placeholder {{
            color: var(--text-muted);
        }}
        .filter-select {{
            padding: 10px 16px;
            background: var(--bg-secondary);
            border: 1px solid var(--border);
            border-radius: 10px;
            color: var(--text-primary);
            font-family: 'Inter', sans-serif;
            font-size: 0.85rem;
            outline: none;
            cursor: pointer;
            min-width: 200px;
        }}
        .filter-select option {{
            background: var(--bg-secondary);
        }}
        
        /* Rankings */
        .ranking-grid {{
            display: grid;
            grid-template-columns: repeat(2, 1fr);
            gap: 20px;
        }}
        .ranking-item {{
            display: flex;
            align-items: center;
            padding: 10px 0;
            border-bottom: 1px solid rgba(99,102,241,0.06);
        }}
        .ranking-pos {{
            width: 28px;
            height: 28px;
            border-radius: 8px;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 0.75rem;
            font-weight: 700;
            margin-right: 12px;
            flex-shrink: 0;
        }}
        .ranking-pos.gold {{ background: rgba(245,158,11,0.15); color: #fbbf24; }}
        .ranking-pos.silver {{ background: rgba(148,163,184,0.15); color: #cbd5e1; }}
        .ranking-pos.bronze {{ background: rgba(180,83,9,0.15); color: #d97706; }}
        .ranking-pos.normal {{ background: rgba(99,102,241,0.1); color: var(--accent-3); }}
        .ranking-info {{
            flex: 1;
            min-width: 0;
        }}
        .ranking-name {{
            font-size: 0.82rem;
            font-weight: 500;
            color: var(--text-primary);
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }}
        .ranking-cc {{
            font-size: 0.72rem;
            color: var(--text-muted);
        }}
        .ranking-value {{
            font-weight: 600;
            font-size: 0.85rem;
            color: var(--accent-3);
            margin-left: 8px;
            white-space: nowrap;
        }}
        
        /* Footer */
        .footer {{
            text-align: center;
            padding: 32px 0 16px;
            color: var(--text-muted);
            font-size: 0.78rem;
        }}
        
        /* Responsive */
        @media (max-width: 1024px) {{
            .chart-grid, .ranking-grid {{
                grid-template-columns: 1fr;
            }}
        }}
        @media (max-width: 640px) {{
            .container {{ padding: 12px; }}
            .header h1 {{ font-size: 1.5rem; }}
            .kpi-grid {{ grid-template-columns: repeat(2, 1fr); }}
            .kpi-value {{ font-size: 1.3rem; }}
        }}
        
        /* Scroll bar */
        ::-webkit-scrollbar {{
            width: 6px;
            height: 6px;
        }}
        ::-webkit-scrollbar-track {{
            background: transparent;
        }}
        ::-webkit-scrollbar-thumb {{
            background: rgba(99,102,241,0.3);
            border-radius: 3px;
        }}
        .table-scroll {{
            max-height: 600px;
            overflow-y: auto;
        }}
    </style>
</head>
<body>
    <div class="container">
        <!-- HEADER -->
        <header class="header">
            <h1>Planejamento de Demissão</h1>
            <p class="subtitle">Centro Médico do Vale do Sapucaí — Análise de custos rescisórios</p>
            <div class="date-badge">📅 Data-base da demissão: 30/04/2026</div>
        </header>
        
        <!-- KPI CARDS -->
        <div class="kpi-grid">
            <div class="kpi-card">
                <div class="kpi-label">Custo Total Estimado</div>
                <div class="kpi-value danger" id="kpi-total">R$ {total_geral:,.2f}</div>
                <div class="kpi-sub">Soma de todas as rescisões</div>
            </div>
            <div class="kpi-card">
                <div class="kpi-label">Total de Funcionários</div>
                <div class="kpi-value accent">{total_funcionarios}</div>
                <div class="kpi-sub">Em {len(cc_labels)} centros de custo</div>
            </div>
            <div class="kpi-card">
                <div class="kpi-label">Custo Médio por Rescisão</div>
                <div class="kpi-value">R$ {media_rescisao:,.2f}</div>
                <div class="kpi-sub">Média por funcionário</div>
            </div>
            <div class="kpi-card">
                <div class="kpi-label">Maior Rescisão</div>
                <div class="kpi-value danger">R$ {maior_rescisao:,.2f}</div>
                <div class="kpi-sub">Custo individual mais alto</div>
            </div>
            <div class="kpi-card">
                <div class="kpi-label">Menor Rescisão</div>
                <div class="kpi-value success">R$ {menor_rescisao:,.2f}</div>
                <div class="kpi-sub">Custo individual mais baixo</div>
            </div>
        </div>
        
        <!-- TABS -->
        <div class="tab-nav">
            <button class="tab-btn active" onclick="switchTab('graficos')">📊 Gráficos</button>
            <button class="tab-btn" onclick="switchTab('ranking')">🏆 Rankings</button>
            <button class="tab-btn" onclick="switchTab('resumo')">📋 Resumo Geral</button>
            <button class="tab-btn" onclick="switchTab('centros')">🏢 Por Centro de Custo</button>
            <button class="tab-btn" onclick="switchTab('simulacao')" style="border-left: 2px solid var(--accent-3);">🎯 Simulação Exata</button>
        </div>
        
        <!-- TAB: GRÁFICOS -->
        <div id="tab-graficos" class="tab-content active">
            <div class="chart-grid full">
                <div class="chart-card">
                    <h3>Custo Total por Centro de Custo <span>(clique nas barras para filtrar)</span></h3>
                    <div class="chart-container" style="height: 420px;">
                        <canvas id="chartCC"></canvas>
                    </div>
                </div>
            </div>
            <div class="chart-grid">
                <div class="chart-card">
                    <h3>Composição das Verbas Rescisórias</h3>
                    <div class="chart-container" style="height: 350px;">
                        <canvas id="chartVerbas"></canvas>
                    </div>
                </div>
                <div class="chart-card">
                    <h3>Distribuição por Quartil Salarial</h3>
                    <div class="chart-container" style="height: 350px;">
                        <canvas id="chartQuartis"></canvas>
                    </div>
                </div>
            </div>
            <div class="chart-grid">
                <div class="chart-card">
                    <h3>Distribuição por Tempo de Casa</h3>
                    <div class="chart-container" style="height: 300px;">
                        <canvas id="chartTempo"></canvas>
                    </div>
                </div>
                <div class="chart-card">
                    <h3>Salário vs Custo de Rescisão <span>(cada ponto = 1 funcionário)</span></h3>
                    <div class="chart-container" style="height: 300px;">
                        <canvas id="chartScatter"></canvas>
                    </div>
                </div>
            </div>
        </div>
        
        <!-- TAB: RANKINGS -->
        <div id="tab-ranking" class="tab-content">
            <div class="ranking-grid">
                <div class="chart-card">
                    <h3>🔺 10 Maiores Custos de Demissão</h3>
                    <div id="ranking-maiores"></div>
                </div>
                <div class="chart-card">
                    <h3>🔻 10 Menores Custos de Demissão</h3>
                    <div id="ranking-menores"></div>
                </div>
            </div>
        </div>
        
        <!-- TAB: RESUMO GERAL -->
        <div id="tab-resumo" class="tab-content">
            <div class="controls">
                <input type="text" class="search-box" id="searchInput" placeholder="🔍 Buscar por nome, cargo ou centro de custo..." oninput="filterTable()">
                <select class="filter-select" id="ccFilter" onchange="filterTable()">
                    <option value="">Todos os Centros de Custo</option>
                </select>
            </div>
            <div class="chart-card" style="padding: 0; overflow: hidden;">
                <div class="table-scroll">
                    <table id="resumoTable">
                        <thead>
                            <tr>
                                <th onclick="sortTable(0)">Nome</th>
                                <th onclick="sortTable(1)">Centro de Custo</th>
                                <th onclick="sortTable(2)">Cargo</th>
                                <th onclick="sortTable(3)">Admissão</th>
                                <th onclick="sortTable(4)" class="text-right">Tempo (anos)</th>
                                <th onclick="sortTable(5)" class="text-right">Salário Base</th>
                                <th onclick="sortTable(6)" class="text-right">Aviso Prévio</th>
                                <th onclick="sortTable(7)" class="text-right">13º Prop.</th>
                                <th onclick="sortTable(8)" class="text-right">Férias Venc.</th>
                                <th onclick="sortTable(9)" class="text-right">Férias Prop.</th>
                                <th onclick="sortTable(10)" class="text-right">1/3 Férias</th>
                                <th onclick="sortTable(11)" class="text-right">Multa FGTS</th>
                                <th onclick="sortTable(12)" class="text-right">Art. 477</th>
                                <th onclick="sortTable(13)" class="text-right highlight-total">Total</th>
                            </tr>
                        </thead>
                        <tbody id="resumoBody"></tbody>
                    </table>
                </div>
            </div>
        </div>
        
        <!-- TAB: POR CENTRO DE CUSTO -->
        <div id="tab-centros" class="tab-content">
            <div class="controls">
                <select class="filter-select" id="ccDetailFilter" onchange="showCCDetail()" style="min-width: 350px;">
                    <option value="">Selecione um Centro de Custo</option>
                </select>
            </div>
            <div id="ccDetail"></div>
        </div>
        
        <!-- TAB: SIMULAÇÃO -->
        <div id="tab-simulacao" class="tab-content">
            <div class="controls">
                <input type="text" class="search-box" id="simSearchInput" placeholder="🔍 Buscar para selecionar..." oninput="renderSimTable()">
                <select class="filter-select" id="simCCFilter" onchange="renderSimTable()">
                    <option value="">Todos os Centros de Custo</option>
                </select>
                <button class="tab-btn" onclick="selecionarTodosSim()" style="background: rgba(99,102,241,0.15); color: var(--text-primary); border: 1px solid var(--border);">Marcar Visíveis</button>
                <button class="tab-btn" onclick="limparSelecaoSim()" style="background: rgba(239,68,68,0.15); color: var(--text-primary); border: 1px solid rgba(239,68,68,0.3);">Desmarcar Todos</button>
            </div>
            
            <div class="kpi-grid" style="margin-top: 16px; margin-bottom: 16px;">
                <div class="kpi-card" style="border-color: var(--accent-3);">
                    <div class="kpi-label" style="color: var(--accent-3);">Total Selecionado</div>
                    <div class="kpi-value warning" id="simSelecionadoTotal">R$ 0,00</div>
                    <div class="kpi-sub" id="simSelecionadoQtd">0 funcionários selecionados</div>
                </div>
            </div>
            
            <div class="chart-card" style="padding: 0; overflow: hidden;">
                <div class="table-scroll">
                    <table>
                        <thead>
                            <tr>
                                <th style="width: 40px; text-align: center;">☑️</th>
                                <th>Nome</th>
                                <th>Centro de Custo</th>
                                <th>Cargo</th>
                                <th class="text-right">Salário Base</th>
                                <th class="text-right highlight-total">Custo Rescisão</th>
                            </tr>
                        </thead>
                        <tbody id="simTableBody"></tbody>
                    </table>
                </div>
            </div>
        </div>
        
        <footer class="footer">
            Gerado automaticamente em {datetime.now().strftime("%d/%m/%Y às %H:%M")} · Dados baseados na folha de pagamento 03/2026
        </footer>
    </div>
    
    <script>
        // ============================================================
        // DADOS
        // ============================================================
        const ccLabels = {json.dumps(cc_labels, ensure_ascii=False)};
        const ccValues = {json.dumps(cc_values)};
        const ccQtd = {json.dumps(cc_qtd)};
        const verbasLabels = {json.dumps(verbas_labels_clean, ensure_ascii=False)};
        const verbasValues = {json.dumps(verbas_values)};
        const qLabels = {json.dumps(q_labels, ensure_ascii=False)};
        const qQtd = {json.dumps(q_qtd)};
        const qCusto = {json.dumps(q_custo)};
        const tempoBins = {json.dumps(tempo_bins, ensure_ascii=False)};
        const funcionarios = {json.dumps(funcionarios_json, ensure_ascii=False)};
        const top10Maiores = {json.dumps(top10_maiores, ensure_ascii=False)};
        const top10Menores = {json.dumps(top10_menores, ensure_ascii=False)};
        
        const fmt = v => 'R$ ' + v.toLocaleString('pt-BR', {{minimumFractionDigits: 2, maximumFractionDigits: 2}});
        
        // ============================================================
        // TABS
        // ============================================================
        function switchTab(tab) {{
            document.querySelectorAll('.tab-content').forEach(t => t.classList.remove('active'));
            document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
            document.getElementById('tab-' + tab).classList.add('active');
            event.target.classList.add('active');
        }}
        
        // ============================================================
        // CHART DEFAULTS
        // ============================================================
        Chart.defaults.color = '#94a3b8';
        Chart.defaults.font.family = "'Inter', sans-serif";
        Chart.defaults.plugins.tooltip.backgroundColor = 'rgba(15, 23, 42, 0.95)';
        Chart.defaults.plugins.tooltip.borderColor = 'rgba(99,102,241,0.3)';
        Chart.defaults.plugins.tooltip.borderWidth = 1;
        Chart.defaults.plugins.tooltip.cornerRadius = 8;
        Chart.defaults.plugins.tooltip.padding = 12;
        Chart.defaults.plugins.tooltip.titleFont = {{ weight: '600' }};
        
        const gradientColors = [
            '#6366f1', '#8b5cf6', '#a78bfa', '#c084fc', '#e879f9',
            '#f472b6', '#fb7185', '#f87171', '#fbbf24', '#34d399',
            '#2dd4bf', '#22d3ee', '#38bdf8', '#60a5fa', '#818cf8'
        ];
        
        // ============================================================
        // CHART: CUSTO POR CC (Bar horizontal)
        // ============================================================
        const ctxCC = document.getElementById('chartCC').getContext('2d');
        const gradCC = ctxCC.createLinearGradient(0, 0, ctxCC.canvas.width, 0);
        gradCC.addColorStop(0, 'rgba(99,102,241,0.8)');
        gradCC.addColorStop(1, 'rgba(139,92,246,0.8)');
        
        new Chart(ctxCC, {{
            type: 'bar',
            data: {{
                labels: ccLabels,
                datasets: [{{
                    label: 'Custo Total (R$)',
                    data: ccValues,
                    backgroundColor: ccLabels.map((_, i) => `rgba(${{99 + i*5}}, ${{102 + i*3}}, 241, 0.7)`),
                    borderColor: ccLabels.map((_, i) => `rgba(${{99 + i*5}}, ${{102 + i*3}}, 241, 1)`),
                    borderWidth: 1,
                    borderRadius: 4,
                    hoverBackgroundColor: 'rgba(139,92,246,0.9)',
                }}]
            }},
            options: {{
                indexAxis: 'y',
                responsive: true,
                maintainAspectRatio: false,
                plugins: {{
                    legend: {{ display: false }},
                    tooltip: {{
                        callbacks: {{
                            label: ctx => fmt(ctx.raw),
                            afterLabel: ctx => `Funcionários: ${{ccQtd[ctx.dataIndex]}}`
                        }}
                    }}
                }},
                scales: {{
                    x: {{
                        grid: {{ color: 'rgba(99,102,241,0.06)' }},
                        ticks: {{ callback: v => 'R$ ' + (v/1000).toFixed(0) + 'k', font: {{ size: 11 }} }}
                    }},
                    y: {{
                        grid: {{ display: false }},
                        ticks: {{ font: {{ size: 11 }}, padding: 8 }}
                    }}
                }}
            }}
        }});
        
        // ============================================================
        // CHART: VERBAS (Donut)
        // ============================================================
        new Chart(document.getElementById('chartVerbas'), {{
            type: 'doughnut',
            data: {{
                labels: verbasLabels,
                datasets: [{{
                    data: verbasValues,
                    backgroundColor: gradientColors.slice(0, verbasLabels.length),
                    borderColor: 'rgba(10,14,26,0.8)',
                    borderWidth: 2,
                    hoverOffset: 8
                }}]
            }},
            options: {{
                responsive: true,
                maintainAspectRatio: false,
                cutout: '55%',
                plugins: {{
                    legend: {{
                        position: 'right',
                        labels: {{ padding: 12, usePointStyle: true, pointStyleWidth: 10, font: {{ size: 11 }} }}
                    }},
                    tooltip: {{
                        callbacks: {{
                            label: ctx => `${{ctx.label}}: ${{fmt(ctx.raw)}} (${{(ctx.raw / verbasValues.reduce((a,b)=>a+b,0) * 100).toFixed(1)}}%)`
                        }}
                    }}
                }}
            }}
        }});
        
        // ============================================================
        // CHART: QUARTIS (Bar + Line)
        // ============================================================
        new Chart(document.getElementById('chartQuartis'), {{
            type: 'bar',
            data: {{
                labels: qLabels,
                datasets: [
                    {{
                        label: 'Custo Total (R$)',
                        data: qCusto,
                        backgroundColor: ['rgba(16,185,129,0.6)', 'rgba(59,130,246,0.6)', 'rgba(245,158,11,0.6)', 'rgba(239,68,68,0.6)'],
                        borderColor: ['#10b981', '#3b82f6', '#f59e0b', '#ef4444'],
                        borderWidth: 1,
                        borderRadius: 6,
                        yAxisID: 'y'
                    }},
                    {{
                        label: 'Funcionários',
                        data: qQtd,
                        type: 'line',
                        borderColor: '#a78bfa',
                        backgroundColor: 'rgba(167,139,250,0.1)',
                        pointBackgroundColor: '#a78bfa',
                        pointRadius: 6,
                        pointHoverRadius: 8,
                        tension: 0.3,
                        fill: true,
                        yAxisID: 'y1'
                    }}
                ]
            }},
            options: {{
                responsive: true,
                maintainAspectRatio: false,
                plugins: {{
                    legend: {{ labels: {{ usePointStyle: true, padding: 16 }} }},
                    tooltip: {{
                        callbacks: {{
                            label: ctx => ctx.dataset.label === 'Custo Total (R$)' ? fmt(ctx.raw) : `${{ctx.raw}} funcionários`
                        }}
                    }}
                }},
                scales: {{
                    y: {{
                        grid: {{ color: 'rgba(99,102,241,0.06)' }},
                        ticks: {{ callback: v => 'R$ ' + (v/1000).toFixed(0) + 'k' }}
                    }},
                    y1: {{
                        position: 'right',
                        grid: {{ display: false }},
                        ticks: {{ stepSize: 5 }}
                    }},
                    x: {{ grid: {{ display: false }} }}
                }}
            }}
        }});
        
        // ============================================================
        // CHART: TEMPO DE CASA (Polar Area)
        // ============================================================
        new Chart(document.getElementById('chartTempo'), {{
            type: 'polarArea',
            data: {{
                labels: Object.keys(tempoBins),
                datasets: [{{
                    data: Object.values(tempoBins),
                    backgroundColor: [
                        'rgba(16,185,129,0.6)', 'rgba(59,130,246,0.6)',
                        'rgba(139,92,246,0.6)', 'rgba(245,158,11,0.6)', 'rgba(239,68,68,0.6)'
                    ],
                    borderColor: ['#10b981', '#3b82f6', '#8b5cf6', '#f59e0b', '#ef4444'],
                    borderWidth: 1
                }}]
            }},
            options: {{
                responsive: true,
                maintainAspectRatio: false,
                plugins: {{
                    legend: {{
                        position: 'right',
                        labels: {{ usePointStyle: true, padding: 12, font: {{ size: 11 }} }}
                    }},
                    tooltip: {{
                        callbacks: {{
                            label: ctx => `${{ctx.label}}: ${{ctx.raw}} funcionários (${{(ctx.raw / {total_funcionarios} * 100).toFixed(1)}}%)`
                        }}
                    }}
                }},
                scales: {{
                    r: {{
                        grid: {{ color: 'rgba(99,102,241,0.08)' }},
                        ticks: {{ display: false }}
                    }}
                }}
            }}
        }});
        
        // ============================================================
        // CHART: SCATTER (Salário vs Custo)
        // ============================================================
        const scatterData = funcionarios.map(f => ({{ x: f.salario, y: f.total, nome: f.nome, cc: f.cc }}));
        new Chart(document.getElementById('chartScatter'), {{
            type: 'scatter',
            data: {{
                datasets: [{{
                    label: 'Funcionários',
                    data: scatterData,
                    backgroundColor: 'rgba(99,102,241,0.5)',
                    borderColor: 'rgba(99,102,241,0.8)',
                    pointRadius: 5,
                    pointHoverRadius: 8,
                    pointHoverBackgroundColor: '#a78bfa'
                }}]
            }},
            options: {{
                responsive: true,
                maintainAspectRatio: false,
                plugins: {{
                    legend: {{ display: false }},
                    tooltip: {{
                        callbacks: {{
                            title: ctx => ctx[0].raw.nome,
                            label: ctx => [`Salário: ${{fmt(ctx.raw.x)}}`, `Custo: ${{fmt(ctx.raw.y)}}`, ctx.raw.cc]
                        }}
                    }}
                }},
                scales: {{
                    x: {{
                        title: {{ display: true, text: 'Salário Base (R$)', color: '#64748b' }},
                        grid: {{ color: 'rgba(99,102,241,0.06)' }},
                        ticks: {{ callback: v => 'R$ ' + (v/1000).toFixed(1) + 'k' }}
                    }},
                    y: {{
                        title: {{ display: true, text: 'Custo Rescisão (R$)', color: '#64748b' }},
                        grid: {{ color: 'rgba(99,102,241,0.06)' }},
                        ticks: {{ callback: v => 'R$ ' + (v/1000).toFixed(0) + 'k' }}
                    }}
                }}
            }}
        }});
        
        // ============================================================
        // RANKINGS
        // ============================================================
        function renderRanking(containerId, data, ascending) {{
            const container = document.getElementById(containerId);
            container.innerHTML = data.map((item, i) => {{
                const posClass = i === 0 ? 'gold' : i === 1 ? 'silver' : i === 2 ? 'bronze' : 'normal';
                return `<div class="ranking-item">
                    <div class="ranking-pos ${{posClass}}">${'#'}${{i+1}}</div>
                    <div class="ranking-info">
                        <div class="ranking-name">${{item[0]}}</div>
                        <div class="ranking-cc">${{item[1]}}</div>
                    </div>
                    <div class="ranking-value">${{fmt(item[2])}}</div>
                </div>`;
            }}).join('');
        }}
        renderRanking('ranking-maiores', top10Maiores);
        renderRanking('ranking-menores', top10Menores);
        
        // ============================================================
        // TABELA RESUMO
        // ============================================================
        const tbody = document.getElementById('resumoBody');
        const ccFilterEl = document.getElementById('ccFilter');
        const ccDetailFilterEl = document.getElementById('ccDetailFilter');
        
        // Popula filtros de CC
        const uniqueCCs = [...new Set(funcionarios.map(f => f.cc))].sort();
        uniqueCCs.forEach(cc => {{
            ccFilterEl.innerHTML += `<option value="${{cc}}">${{cc}}</option>`;
            ccDetailFilterEl.innerHTML += `<option value="${{cc}}">${{cc}}</option>`;
        }});
        
        function renderTable(data) {{
            tbody.innerHTML = data.map(f => `<tr>
                <td>${{f.nome}}</td>
                <td>${{f.cc}}</td>
                <td>${{f.cargo}}</td>
                <td class="text-center">${{f.admissao}}</td>
                <td class="text-right">${{f.tempo}}</td>
                <td class="text-right">${{fmt(f.salario)}}</td>
                <td class="text-right">${{fmt(f.aviso)}}</td>
                <td class="text-right">${{fmt(f.decimo)}}</td>
                <td class="text-right">${{fmt(f.ferias_v)}}</td>
                <td class="text-right">${{fmt(f.ferias_p)}}</td>
                <td class="text-right">${{fmt(f.terco)}}</td>
                <td class="text-right">${{fmt(f.fgts)}}</td>
                <td class="text-right">${{fmt(f.art477)}}</td>
                <td class="text-right highlight-total">${{fmt(f.total)}}</td>
            </tr>`).join('');
        }}
        renderTable(funcionarios);
        
        function filterTable() {{
            const search = document.getElementById('searchInput').value.toLowerCase();
            const ccVal = ccFilterEl.value;
            const filtered = funcionarios.filter(f => {{
                const matchSearch = !search || f.nome.toLowerCase().includes(search) || f.cargo.toLowerCase().includes(search) || f.cc.toLowerCase().includes(search);
                const matchCC = !ccVal || f.cc === ccVal;
                return matchSearch && matchCC;
            }});
            renderTable(filtered);
        }}
        
        // Sort
        let sortCol = -1, sortAsc = true;
        function sortTable(col) {{
            if (sortCol === col) sortAsc = !sortAsc;
            else {{ sortCol = col; sortAsc = true; }}
            
            // Update header classes
            document.querySelectorAll('#resumoTable thead th').forEach((th, i) => {{
                th.classList.remove('sorted-asc', 'sorted-desc');
                if (i === col) th.classList.add(sortAsc ? 'sorted-asc' : 'sorted-desc');
            }});
            
            const keys = ['nome','cc','cargo','admissao','tempo','salario','aviso','decimo','ferias_v','ferias_p','terco','fgts','art477','total'];
            const key = keys[col];
            const numericCols = [4,5,6,7,8,9,10,11,12,13];
            
            const sorted = [...funcionarios].sort((a, b) => {{
                let va = a[key], vb = b[key];
                if (col === 3) {{
                    // Date sort dd/mm/yyyy
                    const pa = va.split('/'); const pb = vb.split('/');
                    va = new Date(pa[2], pa[1]-1, pa[0]);
                    vb = new Date(pb[2], pb[1]-1, pb[0]);
                }} else if (numericCols.includes(col)) {{
                    va = parseFloat(va) || 0;
                    vb = parseFloat(vb) || 0;
                }} else {{
                    va = va.toLowerCase(); vb = vb.toLowerCase();
                }}
                if (va < vb) return sortAsc ? -1 : 1;
                if (va > vb) return sortAsc ? 1 : -1;
                return 0;
            }});
            renderTable(sorted);
        }}
        
        // ============================================================
        // DETALHE POR CC
        // ============================================================
        function showCCDetail() {{
            const cc = ccDetailFilterEl.value;
            const container = document.getElementById('ccDetail');
            if (!cc) {{ container.innerHTML = ''; return; }}
            
            const ccFuncs = funcionarios.filter(f => f.cc === cc);
            const totalCC = ccFuncs.reduce((sum, f) => sum + f.total, 0);
            const avgCC = totalCC / ccFuncs.length;
            
            let html = `
                <div class="kpi-grid" style="margin-top: 16px; margin-bottom: 16px;">
                    <div class="kpi-card">
                        <div class="kpi-label">Funcionários</div>
                        <div class="kpi-value accent">${{ccFuncs.length}}</div>
                    </div>
                    <div class="kpi-card">
                        <div class="kpi-label">Custo Total</div>
                        <div class="kpi-value danger">${{fmt(totalCC)}}</div>
                    </div>
                    <div class="kpi-card">
                        <div class="kpi-label">Custo Médio</div>
                        <div class="kpi-value">${{fmt(avgCC)}}</div>
                    </div>
                </div>
                <div class="chart-card" style="padding: 0; overflow: hidden;">
                    <div class="table-scroll">
                        <table>
                            <thead>
                                <tr>
                                    <th>Nome</th><th>Cargo</th><th>Admissão</th>
                                    <th class="text-right">Salário</th>
                                    <th class="text-right">Aviso Prévio</th>
                                    <th class="text-right">13º</th>
                                    <th class="text-right">Férias</th>
                                    <th class="text-right">FGTS 40%</th>
                                    <th class="text-right">Art. 477</th>
                                    <th class="text-right highlight-total">Total</th>
                                </tr>
                            </thead>
                            <tbody>`;
            
            ccFuncs.sort((a,b) => b.total - a.total).forEach(f => {{
                html += `<tr>
                    <td>${{f.nome}}</td>
                    <td>${{f.cargo}}</td>
                    <td class="text-center">${{f.admissao}}</td>
                    <td class="text-right">${{fmt(f.salario)}}</td>
                    <td class="text-right">${{fmt(f.aviso)}}</td>
                    <td class="text-right">${{fmt(f.decimo)}}</td>
                    <td class="text-right">${{fmt(f.ferias_v + f.ferias_p + f.terco)}}</td>
                    <td class="text-right">${{fmt(f.fgts)}}</td>
                    <td class="text-right">${{fmt(f.art477)}}</td>
                    <td class="text-right highlight-total">${{fmt(f.total)}}</td>
                </tr>`;
            }});
            
            html += `</tbody></table></div></div>`;
            container.innerHTML = html;
        }}
        
        // ============================================================
        // SIMULAÇÃO
        // ============================================================
        const simSelection = new Set();
        const simTableBody = document.getElementById('simTableBody');
        const simSearchInput = document.getElementById('simSearchInput');
        const simCCFilter = document.getElementById('simCCFilter');
        
        uniqueCCs.forEach(cc => {{
            simCCFilter.innerHTML += `<option value="${{cc}}">${{cc}}</option>`;
        }});
        
        function toggleSim(index) {{
            const cb = document.getElementById(`simCB_${{index}}`);
            if (cb.checked) {{
                simSelection.add(index);
            }} else {{
                simSelection.delete(index);
            }}
            updateSimTotals();
        }}
        
        function updateSimTotals() {{
            let sum = 0;
            simSelection.forEach(idx => {{
                sum += funcionarios[idx].total;
            }});
            document.getElementById('simSelecionadoTotal').innerText = fmt(sum);
            document.getElementById('simSelecionadoQtd').innerText = `${{simSelection.size}} funcionários selecionados`;
        }}
        
        function getVisibleSimIndexes() {{
            const search = simSearchInput.value.toLowerCase();
            const ccVal = simCCFilter.value;
            return funcionarios.map((f, i) => {{
                const matchSearch = !search || f.nome.toLowerCase().includes(search) || f.cargo.toLowerCase().includes(search) || f.cc.toLowerCase().includes(search);
                const matchCC = !ccVal || f.cc === ccVal;
                return (matchSearch && matchCC) ? i : -1;
            }}).filter(i => i !== -1);
        }}
        
        function selecionarTodosSim() {{
            getVisibleSimIndexes().forEach(i => {{
                simSelection.add(i);
                const cb = document.getElementById(`simCB_${{i}}`);
                if(cb) cb.checked = true;
            }});
            updateSimTotals();
        }}
        
        function limparSelecaoSim() {{
            simSelection.clear();
            renderSimTable();
            updateSimTotals();
        }}
        
        function renderSimTable() {{
            const indexes = getVisibleSimIndexes();
            simTableBody.innerHTML = indexes.map(i => {{
                const f = funcionarios[i];
                const checked = simSelection.has(i) ? 'checked' : '';
                return `<tr>
                    <td class="text-center">
                        <input type="checkbox" id="simCB_${{i}}" ${{checked}} onchange="toggleSim(${{i}})" style="width: 18px; height: 18px; cursor: pointer;">
                    </td>
                    <td>${{f.nome}}</td>
                    <td>${{f.cc}}</td>
                    <td>${{f.cargo}}</td>
                    <td class="text-right">${{fmt(f.salario)}}</td>
                    <td class="text-right highlight-total">${{fmt(f.total)}}</td>
                </tr>`;
            }}).join('');
        }}
        renderSimTable();
    </script>
</body>
</html>"""

with open(ARQUIVO_SAIDA_HTML, 'w', encoding='utf-8') as f:
    f.write(html_content)

print(f"Dashboard interativo gerado: '{ARQUIVO_SAIDA_HTML}'")
print(f"\nAbra o arquivo '{ARQUIVO_SAIDA_HTML}' no navegador para visualizar o dashboard completo!")

# Limpa arquivo temporário se existir
if os.path.exists("check_marcela.py"):
    os.remove("check_marcela.py")
