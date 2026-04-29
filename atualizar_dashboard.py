import pdfplumber
import re
import pandas as pd
import os

def extrair_dados(caminho_pdf):
    dados = {}
    cc_atual = ""
    with pdfplumber.open(caminho_pdf) as pdf:
        for pagina in pdf.pages:
            texto = pagina.extract_text()
            if not texto: continue
            linhas = texto.split('\n')
            i = 0
            while i < len(linhas):
                linha = linhas[i]
                if "C.Custo:" in linha: cc_atual = linha.split("C.Custo:")[1].strip()
                if "Empr.:" in linha:
                    match_empr = re.search(r'Empr\.:\s*(\d+)(.*?)\s+Situa', linha)
                    if match_empr:
                        matricula = match_empr.group(1).strip()
                        nome = match_empr.group(2).strip()
                        situacao = "Não encontrada"
                        match_sit = re.search(r'Situa.*?:\s*(\w+)', linha)
                        if match_sit: situacao = match_sit.group(1).strip()
                        cargo = "Não informado"; salario = 0.0
                        for j in range(1, 6):
                            if i + j < len(linhas):
                                proxima = linhas[i+j]
                                if "Cargo:" in proxima:
                                    m_c = re.search(r'Cargo:\s*\d+(.*?)\s+C[E.]?\.?[SB]\.?[B.]?\.?O:', proxima)
                                    if m_c: cargo = m_c.group(1).strip()
                                    m_s = re.search(r'Sal.rio:\s*([\d.,]+)', proxima)
                                    if m_s: salario = float(m_s.group(1).replace('.', '').replace(',', '.'))
                                    break
                        tem_f = "Férias" in situacao or "Ferias" in situacao
                        tem_a = False
                        if situacao not in ["Trabalhando", "Férias", "Ferias", "Demitido"]: tem_a = True
                        for j in range(1, 15):
                            if i + j < len(linhas):
                                l = linhas[i+j]
                                if "Empr.:" in l or "C.Custo:" in l: break
                                if "DIAS FERIAS" in l: tem_f = True
                                if any(x in l for x in ["AFAST", "AUXILIO DOENCA", "LICENCA"]): tem_a = True
                        dados[nome] = {"cc": cc_atual, "cargo": cargo, "salario": salario, "situacao": situacao, "ferias": tem_f, "afastamento": tem_a}
                i += 1
    return dados

print("Extraindo dados...")
dados_03 = extrair_dados("Extrato Folha por CC_Centro Médico 032026.pdf")
dados_04 = extrair_dados("Previa Centro Médico 042026.pdf")

demitidos = [{"Nome": n, "CC": dados_03[n]['cc']} for n in dados_03 if n not in dados_04]
contratados = [{"Nome": n, "CC": dados_04[n]['cc']} for n in dados_04 if n not in dados_03]
mudancas = []
for n, info in dados_04.items():
    if n in dados_03:
        s3, s4 = dados_03[n]['salario'], info['salario']
        if s4 != s3 and s4 > 0 and s3 > 0: mudancas.append({"Nome": n, "Anterior": s3, "Novo": s4})
ferias = [{"Nome": n, "CC": info['cc']} for n, info in dados_04.items() if info['ferias']]
afastamentos = [{"Nome": n, "Situacao": info['situacao']} for n, info in dados_04.items() if info['afastamento']]

# Excel
with pd.ExcelWriter("Relatorio_Comparativo_03_04_2026.xlsx") as writer:
    pd.DataFrame(demitidos).to_excel(writer, sheet_name="Demitidos", index=False)
    pd.DataFrame(contratados).to_excel(writer, sheet_name="Contratados", index=False)
    pd.DataFrame(mudancas).to_excel(writer, sheet_name="Mudanças Salário", index=False)
    pd.DataFrame(ferias).to_excel(writer, sheet_name="Férias", index=False)
    pd.DataFrame(afastamentos).to_excel(writer, sheet_name="Afastamentos", index=False)

# Dashboard
with open("Dashboard_Demissao.html", "r", encoding="utf-8") as f: html = f.read()

# Limpar blocos de comparação anteriores
html = re.sub(r'<!-- TAB: COMPARAÇÃO -->.*?<!-- FIM TAB COMPARAÇÃO -->', '', html, flags=re.DOTALL)

# Gerar HTML da tab
rows_d = "".join([f"<tr><td>{d['Nome']}</td><td>{d['CC']}</td></tr>" for d in demitidos])
rows_c = "".join([f"<tr><td>{c['Nome']}</td><td>{c['CC']}</td></tr>" for c in contratados])
rows_m = "".join([f"<tr><td>{m['Nome']}</td><td>{m['Anterior']:,.2f}</td><td>{m['Novo']:,.2f}</td></tr>" for m in mudancas])
rows_f = "".join([f"<tr><td>{f['Nome']}</td><td>{f['CC']}</td></tr>" for f in ferias])
rows_a = "".join([f"<tr><td>{a['Nome']}</td><td>{a['Situacao']}</td></tr>" for a in afastamentos])

novo_tab = f"""<!-- TAB: COMPARAÇÃO -->
        <div id="tab-comparacao" class="tab-content">
            <div class="kpi-grid">
                <div class="kpi-card"><div class="kpi-label">Demitidos</div><div class="kpi-value danger">{len(demitidos)}</div></div>
                <div class="kpi-card"><div class="kpi-label">Contratados</div><div class="kpi-value success">{len(contratados)}</div></div>
                <div class="kpi-card"><div class="kpi-label">Alt. Salariais</div><div class="kpi-value info">{len(mudancas)}</div></div>
                <div class="kpi-card"><div class="kpi-label">Em Férias</div><div class="kpi-value success">{len(ferias)}</div></div>
                <div class="kpi-card"><div class="kpi-label">Afastados</div><div class="kpi-value warning">{len(afastamentos)}</div></div>
            </div>
            <div class="chart-grid">
                <div class="chart-card"><h3>❌ Demissões (Saíram em Abril)</h3><div class="table-wrapper" style="max-height:250px; overflow-y:auto;"><table><thead><tr><th>Nome</th><th>CC</th></tr></thead><tbody>{rows_d}</tbody></table></div></div>
                <div class="chart-card"><h3>✅ Contratações (Entraram em Abril)</h3><div class="table-wrapper" style="max-height:250px; overflow-y:auto;"><table><thead><tr><th>Nome</th><th>CC</th></tr></thead><tbody>{rows_c}</tbody></table></div></div>
            </div>
            <div class="chart-grid">
                <div class="chart-card"><h3>💰 Alterações de Salário</h3><div class="table-wrapper" style="max-height:250px; overflow-y:auto;"><table><thead><tr><th>Nome</th><th>De</th><th>Para</th></tr></thead><tbody>{rows_m}</tbody></table></div></div>
                <div class="chart-card"><h3>🏖️ Colaboradores em Férias</h3><div class="table-wrapper" style="max-height:250px; overflow-y:auto;"><table><thead><tr><th>Nome</th><th>CC</th></tr></thead><tbody>{rows_f}</tbody></table></div></div>
            </div>
            <div class="chart-grid">
                <div class="chart-card"><h3>🏥 Afastamentos</h3><div class="table-wrapper" style="max-height:250px; overflow-y:auto;"><table><thead><tr><th>Nome</th><th>Motivo</th></tr></thead><tbody>{rows_a}</tbody></table></div></div>
            </div>
        </div><!-- FIM TAB COMPARAÇÃO -->"""

# Inserir antes do footer
html = html.replace('<footer class="footer">', novo_tab + '\n        <footer class="footer">')

# Garantir que o botão da tab existe
if 'switchTab(\'comparacao\')' not in html:
    btn = '<button class="tab-btn" onclick="switchTab(\'comparacao\')">🔄 Comparativo 03 vs 04</button>'
    html = html.replace('<button class="tab-btn" onclick="switchTab(\'simulacao\')"', btn + '\n            <button class="tab-btn" onclick="switchTab(\'simulacao\')"')

with open("Dashboard_Demissao.html", "w", encoding="utf-8") as f: f.write(html)
print("Sucesso!")
