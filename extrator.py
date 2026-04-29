import pdfplumber
import re
import pandas as pd
import os

# Configurações
ARQUIVO_PDF = "Extrato Folha por CC_Centro Médico 032026.pdf"
ARQUIVO_EXCEL_FINAL = "Folha_Final_Corrigida.xlsx"

# Faxina: Se o Excel já existir, deleta antes de começar
if os.path.exists(ARQUIVO_EXCEL_FINAL):
    try:
        os.remove(ARQUIVO_EXCEL_FINAL)
    except PermissionError:
        print(f"ERRO: Feche o arquivo {ARQUIVO_EXCEL_FINAL} no Excel antes de rodar!")
        exit(1)

dados_finais = []
cc_atual = ""
nome_atual = ""
adm_atual = ""
cargo_atual = ""
salario_atual = ""

def limpar_nome(linha):
    """Extrai o nome limpo da linha Empr.: removendo matrícula e tudo após 'Situa'."""
    # Primeiro tenta pegar entre o número e 'Situa'
    match = re.search(r'Empr\.:\s*\d+(.*?)Situa', linha)
    if match:
        return match.group(1).strip()
    # Fallback: pega entre o número e o fim, removendo lixo
    match = re.search(r'Empr\.:\s*\d+(.+)', linha)
    if match:
        nome = match.group(1).strip()
        # Remove CPF, Adm, etc se ficaram colados
        nome = re.split(r'\s+CPF:', nome)[0]
        nome = re.split(r'\s+Adm:', nome)[0]
        return nome.strip()
    return ""

def limpar_cargo(linha):
    """Extrai o cargo limpo da linha Cargo: removendo código e C.B.O (ou variações OCR como CE.SB.O)."""
    # Padrão flexível: C.B.O ou CE.SB.O ou outras variações OCR
    match = re.search(r'Cargo:\s*\d+(.*?)C[E.]?\.?[SB]\.?[B.]?\.?O:', linha)
    if match:
        return match.group(1).strip()
    # Fallback
    match = re.search(r'Cargo:\s*\d+(.+)', linha)
    if match:
        cargo = match.group(1).strip()
        cargo = re.split(r'C[E.]?\.?[SB]\.?[B.]?\.?O:', cargo)[0]
        return cargo.strip()
    return ""

def extrair_salario(linha):
    """Extrai o salário da linha Cargo/Salário com tolerância a encoding quebrado."""
    # Usa curinga para 'Salário' (pode vir como Sal?rio, Salário, etc.)
    match = re.search(r'Sal.rio:\s*([\d.,]+)', linha)
    if match:
        return match.group(1)
    return ""

def salvar_funcionario():
    """Salva o funcionário atual na lista de dados."""
    global nome_atual, cargo_atual, salario_atual, adm_atual
    if nome_atual:
        dados_finais.append({
            "Centro de Custo": cc_atual,
            "Nome do Empregado": nome_atual,
            "Cargo": cargo_atual if cargo_atual else "Não informado",
            "Salário": salario_atual if salario_atual else "0",
            "Data de Admissão": adm_atual
        })
        # Limpa dados do funcionário para o próximo (mantém o CC)
        nome_atual = cargo_atual = salario_atual = adm_atual = ""

print(f"Processando: {ARQUIVO_PDF}")

with pdfplumber.open(ARQUIVO_PDF) as pdf:
    for num_pagina, pagina in enumerate(pdf.pages):
        texto = pagina.extract_text()
        if not texto:
            continue

        for linha in texto.split('\n'):
            # 1. Centro de Custo
            if "C.Custo:" in linha:
                cc_atual = linha.split("C.Custo:")[1].strip()

            # 2. Nome e Admissão (estão na MESMA linha no PDF)
            #    Formato: Empr.: 1027ALINE RODRIGUES VIEIRA Situação: ... Adm: 04/12/2025
            if "Empr.:" in linha:
                # Se já tem um funcionário pendente sem Cargo (edge case de
                # Empr sem Cargo na sequência), salva o anterior primeiro
                if nome_atual and not cargo_atual:
                    # Funcionário anterior não teve linha Cargo - salva mesmo assim
                    salvar_funcionario()

                nome_limpo = limpar_nome(linha)
                if nome_limpo:
                    nome_atual = nome_limpo

                # Admissão: está nesta mesma linha
                adm_match = re.search(r'Adm:\s*(\d{2}/\d{2}/\d{4})', linha)
                if adm_match:
                    adm_atual = adm_match.group(1)

            # 3. Cargo e Salário (estão na MESMA linha no PDF)
            #    Formato: Cargo: 7AUXILIAR ADMINISTRATIVO C.B.O:411005 Filial:1 Salário: 1.700,00
            #    Variação OCR: CE.SB.O: em vez de C.B.O:
            if "Cargo:" in linha and ("B.O:" in linha or "S.O:" in linha):
                cargo_atual = limpar_cargo(linha)
                sal = extrair_salario(linha)
                if sal:
                    salario_atual = sal

                # A linha do Cargo/Salário é o ÚLTIMO dado do bloco do funcionário.
                # Hora de salvar o registro.
                salvar_funcionario()

# Salva o último funcionário se ficou pendente
salvar_funcionario()

# Salva o arquivo Excel
df = pd.DataFrame(dados_finais)
df.to_excel(ARQUIVO_EXCEL_FINAL, index=False)

print(f"Sucesso! {len(dados_finais)} registros salvos em '{ARQUIVO_EXCEL_FINAL}'.")
print(f"\nResumo:")
print(f"  Total de funcionários: {len(dados_finais)}")
print(f"  Centros de custo: {df['Centro de Custo'].nunique()}")
print(f"  Salários não encontrados: {len(df[df['Salário'] == '0'])}")
print(f"  Admissões não encontradas: {len(df[df['Data de Admissão'] == ''])}")
