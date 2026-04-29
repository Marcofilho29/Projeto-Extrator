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
            if not texto:
                continue
            
            linhas = texto.split('\n')
            i = 0
            while i < len(linhas):
                linha = linhas[i]
                
                # Centro de Custo
                if "C.Custo:" in linha:
                    cc_atual = linha.split("C.Custo:")[1].strip()
                
                # Empregado
                if "Empr.:" in linha:
                    # Extrair Matrícula e Nome
                    # Ex: Empr.: 1027ALINE RODRIGUES VIEIRA Situao: Trabalhando ...
                    match_empr = re.search(r'Empr\.:\s*(\d+)(.*?)\s+Situa', linha)
                    if match_empr:
                        matricula = match_empr.group(1).strip()
                        nome = match_empr.group(2).strip()
                        
                        # Situacao
                        situacao = "Não encontrada"
                        match_sit = re.search(r'Situa.*?:\s*(\w+)', linha)
                        if match_sit:
                            situacao = match_sit.group(1).strip()
                        
                        # Procurar Cargo e Salário nas próximas linhas
                        cargo = "Não informado"
                        salario = 0.0
                        
                        # Olhar até 5 linhas para baixo para achar Cargo/Salário
                        for j in range(1, 6):
                            if i + j < len(linhas):
                                proxima = linhas[i+j]
                                if "Cargo:" in proxima:
                                    # Cargo
                                    match_cargo = re.search(r'Cargo:\s*\d+(.*?)\s+C[E.]?\.?[SB]\.?[B.]?\.?O:', proxima)
                                    if match_cargo:
                                        cargo = match_cargo.group(1).strip()
                                    
                                    # Salário
                                    match_sal = re.search(r'Sal.rio:\s*([\d.,]+)', proxima)
                                    if match_sal:
                                        sal_str = match_sal.group(1).replace('.', '').replace(',', '.')
                                        try:
                                            salario = float(sal_str)
                                        except:
                                            salario = 0.0
                                    break
                        
                        # Verificar se há férias ou afastamento nos itens da folha
                        tem_ferias = "Férias" in situacao or "Ferias" in situacao
                        tem_afastamento = False
                        if situacao not in ["Trabalhando", "Férias", "Ferias", "Demitido"]:
                            tem_afastamento = True
                            
                        # Scan next lines for DIAS FERIAS or AFASTAMENTO until next Empr.: or next Page
                        for j in range(1, 15):
                            if i + j < len(linhas):
                                l = linhas[i+j]
                                if "Empr.:" in l or "C.Custo:" in l:
                                    break
                                if "DIAS FERIAS" in l:
                                    tem_ferias = True
                                if "AFAST" in l or "AUXILIO DOENCA" in l or "LICENCA" in l:
                                    tem_afastamento = True
                        
                        dados[nome] = {
                            "matricula": matricula,
                            "cc": cc_atual,
                            "cargo": cargo,
                            "salario": salario,
                            "situacao": situacao,
                            "ferias": tem_ferias,
                            "afastamento": tem_afastamento
                        }
                i += 1
    return dados

# Arquivos
arq_03 = "Extrato Folha por CC_Centro Médico 032026.pdf"
arq_04 = "Previa Centro Médico 042026.pdf"

print("Extraindo dados de Março...")
dados_03 = extrair_dados(arq_03)
print(f"Março: {len(dados_03)} funcionários.")

print("Extraindo dados de Abril...")
dados_04 = extrair_dados(arq_04)
print(f"Abril: {len(dados_04)} funcionários.")

# Comparação
mudancas_salario = []
demitidos = []
ferias = []
afastamentos = []

# 1. Demitidos (Estão em 03 mas não em 04)
for nome in dados_03:
    if nome not in dados_04:
        demitidos.append(nome)

# 2. Mudanças de Salário, Férias e Afastamentos em Abril
for nome, info in dados_04.items():
    # Salário
    if nome in dados_03:
        sal_03 = dados_03[nome]['salario']
        sal_04 = info['salario']
        if sal_04 != sal_03 and sal_04 > 0 and sal_03 > 0:
            mudancas_salario.append({
                "Nome": nome,
                "Anterior": sal_03,
                "Novo": sal_04,
                "Aumento": sal_04 - sal_03
            })
    
    # Férias
    if info['ferias']:
        ferias.append(nome)
        
    # Afastamento
    if info['afastamento']:
        afastamentos.append(nome)

# Relatório
print("\n=== COMPARATIVO DE FOLHA (03/2026 vs 04/2026) ===")

print(f"\n[DEMISSÕES] ({len(demitidos)} pessoas)")
for d in sorted(demitidos):
    print(f"- {d}")

print(f"\n[MUDANÇAS DE SALÁRIO] ({len(mudancas_salario)} pessoas)")
for m in mudancas_salario:
    print(f"- {m['Nome']}: R$ {m['Anterior']:.2f} -> R$ {m['Novo']:.2f} (Dif: R$ {m['Aumento']:.2f})")

print(f"\n[FÉRIAS EM ABRIL] ({len(ferias)} pessoas)")
for f in sorted(ferias):
    print(f"- {f}")

print(f"\n[AFASTAMENTOS EM ABRIL] ({len(afastamentos)} pessoas)")
for a in sorted(afastamentos):
    print(f"- {a}")
