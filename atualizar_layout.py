import re
import os

# Caminho do arquivo
caminho_html = "Dashboard_Demissao.html"

with open(caminho_html, "r", encoding="utf-8") as f:
    html = f.read()

# 1. ATUALIZAR CSS (Paleta de Cores Light Mode e Estilo Profissional)
css_novo = """
        :root {
            --bg-primary: #f8fafc;
            --bg-secondary: #ffffff;
            --bg-card: #ffffff;
            --bg-card-hover: #f1f5f9;
            --border: #e2e8f0;
            --border-hover: #cbd5e1;
            --text-primary: #0f172a;
            --text-secondary: #475569;
            --text-muted: #94a3b8;
            --accent-1: #2563eb;
            --accent-2: #4f46e5;
            --accent-3: #6366f1;
            --accent-gradient: linear-gradient(135deg, #2563eb, #4f46e5);
            --danger: #ef4444;
            --success: #22c55e;
            --warning: #f59e0b;
            --info: #0ea5e9;
        }
        
        body {
            font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
            background: var(--bg-primary);
            color: var(--text-primary);
            min-height: 100vh;
            overflow-x: hidden;
            line-height: 1.5;
        }
        
        /* Remover background orbs escuros */
        body::before, body::after { display: none; }
        
        .container {
            max-width: 1400px;
            margin: 0 auto;
            padding: 32px 24px;
        }
        
        /* Header Profissional */
        .header {
            text-align: left;
            padding-bottom: 32px;
            border-bottom: 1px solid var(--border);
            margin-bottom: 32px;
            display: flex;
            justify-content: space-between;
            align-items: flex-end;
        }
        .header-info h1 {
            font-size: 1.875rem;
            font-weight: 700;
            color: var(--text-primary);
            margin-bottom: 4px;
            letter-spacing: -0.025em;
        }
        .header-info .subtitle {
            color: var(--text-secondary);
            font-size: 0.95rem;
        }
        .date-badge {
            display: inline-flex;
            align-items: center;
            padding: 6px 12px;
            background: #fef2f2;
            border: 1px solid #fee2e2;
            border-radius: 6px;
            color: #991b1b;
            font-size: 0.8125rem;
            font-weight: 600;
        }
        
        /* KPI Cards Clean */
        .kpi-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(240px, 1fr));
            gap: 20px;
            margin-bottom: 32px;
        }
        .kpi-card {
            background: var(--bg-card);
            border: 1px solid var(--border);
            border-radius: 12px;
            padding: 24px;
            box-shadow: 0 1px 3px 0 rgb(0 0 0 / 0.1), 0 1px 2px -1px rgb(0 0 0 / 0.1);
            transition: all 0.2s ease;
        }
        .kpi-card:hover {
            box-shadow: 0 4px 6px -1px rgb(0 0 0 / 0.1), 0 2px 4px -2px rgb(0 0 0 / 0.1);
            border-color: var(--border-hover);
        }
        .kpi-label {
            color: var(--text-muted);
            font-size: 0.75rem;
            font-weight: 600;
            text-transform: uppercase;
            letter-spacing: 0.05em;
            margin-bottom: 8px;
        }
        .kpi-value {
            font-size: 1.5rem;
            font-weight: 700;
            color: var(--text-primary);
        }
        .kpi-value.danger { color: var(--danger); }
        .kpi-value.success { color: var(--success); }
        .kpi-value.accent { color: var(--accent-1); }
        .kpi-sub {
            color: var(--text-muted);
            font-size: 0.75rem;
            margin-top: 6px;
        }
        
        /* Tab Navigation Business */
        .tab-nav {
            display: flex;
            gap: 8px;
            margin-bottom: 24px;
            border-bottom: 1px solid var(--border);
            padding-bottom: 1px;
            overflow-x: auto;
        }
        .tab-btn {
            padding: 12px 16px;
            background: transparent;
            border: none;
            border-bottom: 2px solid transparent;
            color: var(--text-secondary);
            font-size: 0.875rem;
            font-weight: 500;
            cursor: pointer;
            transition: all 0.2s ease;
            white-space: nowrap;
            margin-bottom: -1px;
        }
        .tab-btn:hover {
            color: var(--accent-1);
        }
        .tab-btn.active {
            color: var(--accent-1);
            border-bottom-color: var(--accent-1);
            font-weight: 600;
        }
        
        /* Chart & Content Cards */
        .chart-card {
            background: var(--bg-card);
            border: 1px solid var(--border);
            border-radius: 12px;
            padding: 24px;
            margin-bottom: 20px;
            box-shadow: 0 1px 2px 0 rgb(0 0 0 / 0.05);
        }
        .chart-card h3 {
            font-size: 1rem;
            font-weight: 600;
            margin-bottom: 20px;
            color: var(--text-primary);
            display: flex;
            align-items: center;
            gap: 8px;
        }
        
        /* Tables Professional */
        .table-wrapper {
            border-radius: 8px;
            border: 1px solid var(--border);
            overflow: hidden;
        }
        table {
            width: 100%;
            border-collapse: collapse;
            font-size: 0.8125rem;
        }
        thead th {
            background: #f8fafc;
            color: var(--text-primary);
            font-weight: 600;
            text-align: left;
            padding: 12px 16px;
            border-bottom: 1px solid var(--border);
        }
        tbody td {
            padding: 12px 16px;
            border-bottom: 1px solid var(--border);
            color: var(--text-secondary);
        }
        tbody tr:last-child td { border-bottom: none; }
        tbody tr:hover { background: #f1f5f9; }
        
        /* Rankings */
        .ranking-item {
            display: flex;
            align-items: center;
            padding: 12px 0;
            border-bottom: 1px solid var(--border);
        }
        .ranking-pos {
            width: 24px;
            height: 24px;
            border-radius: 4px;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 0.75rem;
            font-weight: 700;
            margin-right: 12px;
            background: #f1f5f9;
            color: var(--text-secondary);
        }
        .ranking-pos.gold { background: #fef3c7; color: #92400e; }
        .ranking-value { font-weight: 600; color: var(--text-primary); }
        
        /* Search/Filters */
        .search-box, .filter-select {
            padding: 8px 12px;
            border: 1px solid var(--border);
            border-radius: 6px;
            font-size: 0.875rem;
            color: var(--text-primary);
            outline: none;
        }
        .search-box:focus { border-color: var(--accent-1); box-shadow: 0 0 0 2px rgba(37,99,235,0.1); }
"""

# Substituir o bloco de estilo antigo
html = re.sub(r'<style>.*?</style>', f"<style>{css_novo}</style>", html, flags=re.DOTALL)

# Atualizar a estrutura do Header para o novo layout lateral
header_novo = """
        <!-- HEADER -->
        <header class="header">
            <div class="header-info">
                <h1>Painel de Gestão de RH</h1>
                <p class="subtitle">Centro Médico do Vale do Sapucaí — Planejamento de Custos 2026</p>
            </div>
            <div class="date-badge">📅 Data-base: 30/04/2026</div>
        </header>
"""
html = re.sub(r'<header class="header">.*?</header>', header_novo, html, flags=re.DOTALL)

# Atualizar cores padrão do Chart.js no script
html = html.replace("Chart.defaults.color = '#94a3b8';", "Chart.defaults.color = '#475569';")
html = html.replace("'#6366f1'", "'#2563eb'")

with open(caminho_html, "w", encoding="utf-8") as f:
    f.write(html)

print("Layout Premium Light Mode aplicado com sucesso.")
