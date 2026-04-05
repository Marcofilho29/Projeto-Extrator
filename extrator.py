import pdfplumber
import re
import pandas as pd

# Nome exato do seu arquivo
pdf_path = "Extrato Folha por CC_Centro Médico 022026.pdf"
dados_finais = []

print(f"Iniciando a leitura do arquivo: {pdf_path}...")

with pdfplumber.open(pdf_path) as pdf:
    for i, pagina in enumerate(pdf.pages):
        texto = pagina.extract_text()
        
        if texto:
            # Encontramos todos os blocos de dados na página
            # Usamos findall ou finditer para capturar todas as ocorrências
            ccs = re.findall(r"C\.Custo:\s*(.*)", texto)
            nomes = re.findall(r"Empr\.:\s*(.*)", texto)
            cargos = re.findall(r"Cargo:\s*(.*)", texto)
            salarios = re.findall(r"Salário:\s*([\d.,]+)", texto)
            admissoes = re.findall(r"Adm:\s*(\d{2}/\d{2}/\d{4})", texto)

            # Criamos as linhas baseadas na quantidade de nomes encontrados
            for j in range(len(nomes)):
                dados_finais.append({
                    "Centro de Custo": ccs[j].strip() if j < len(ccs) else "Verificar PDF",
                    "Nome do Empregado": nomes[j].strip() if j < len(nomes) else "Não encontrado",
                    "Cargo": cargos[j].strip() if j < len(cargos) else "Não encontrado",
                    "Salário": salarios[j].strip() if j < len(salarios) else "0,00",
                    "Data de Admissão": admissoes[j] if j < len(admissoes) else "00/00/0000"
                })
            print(f"Página {i+1} processada. Encontrados {len(nomes)} funcionários.")

# Gerar o Excel
df = pd.DataFrame(dados_finais)
df.to_excel("Relatorio_Folha_Completo.xlsx", index=False)

print("\nSucesso! Planilha 'Relatorio_Folha_Completo.xlsx' gerada.")
import pdfplumber
import re
import pandas as pd

pdf_path = "Extrato Folha por CC_Centro Médico 022026.pdf"
dados_finais = []
cc_atual = "Não identificado" # Variável para guardar o CC atual

print(f"Iniciando processamento de {pdf_path}...")

with pdfplumber.open(pdf_path) as pdf:
    for i, pagina in enumerate(pdf.pages):
        texto = pagina.extract_text()
        
        if texto:
            # Dividimos o texto em linhas para processar uma a uma
            linhas = texto.split('\n')
            
            for linha in linhas:
                # 1. Verifica se a linha atual define um NOVO Centro de Custo
                busca_cc = re.search(r"C\.Custo:\s*(.*)", linha)
                if busca_cc:
                    cc_atual = busca_cc.group(1).strip()
                
                # 2. Verifica se a linha atual contém um funcionário (usando Empr. como gatilho)
                if "Empr.:" in linha:
                    # Capturamos os dados daquela linha específica ou das próximas
                    # Nota: O RegEx abaixo busca os padrões dentro da mesma linha ou contexto
                    nome = re.search(r"Empr\.:\s*(.*?)(?=Cargo:|Salário:|Adm:|$)", linha)
                    cargo = re.search(r"Cargo:\s*(.*?)(?=Salário:|Adm:|$)", linha)
                    salario = re.search(r"Salário:\s*([\d.,]+)", linha)
                    admissao = re.search(r"Adm:\s*(\d{2}/\d{2}/\d{4})", linha)

                    dados_finais.append({
                        "Centro de Custo": cc_atual, # Usa o último CC encontrado
                        "Nome do Empregado": nome.group(1).strip() if nome else "Não encontrado",
                        "Cargo": cargo.group(1).strip() if cargo else "Não encontrado",
                        "Salário": salario.group(1).strip() if salario else "0,00",
                        "Data de Admissão": admissao.group(1) if admissao else "00/00/0000"
                    })

# Gerar o Excel
df = pd.DataFrame(dados_finais)
df.to_excel("Relatorio_Folha_Por_CC.xlsx", index=False)

print(f"\nConcluído! {len(dados_finais)} registros organizados por Centro de Custo.")
import pdfplumber
import re
import pandas as pd

pdf_path = "Extrato Folha por CC_Centro Médico 022026.pdf"
dados_finais = []

# Variáveis temporárias para guardar os dados enquanto "varremos" o PDF
cc_atual = ""
nome_atual = ""
cargo_atual = ""
salario_atual = ""
adm_atual = ""

print(f"Processando arquivo...")

with pdfplumber.open(pdf_path) as pdf:
    for pagina in pdf.pages:
        texto = pagina.extract_text()
        if not texto: continue
        
        for linha in texto.split('\n'):
            # 1. Identifica o Centro de Custo (Cabeçalho)
            if "C.Custo:" in linha:
                cc_atual = linha.split("C.Custo:")[1].strip()
                continue # Pula para a próxima linha

            # 2. Identifica o Nome do Empregado
            if "Empr.:" in linha:
                nome_atual = linha.split("Empr.:")[1].strip()
            
            # 3. Identifica o Cargo
            if "Cargo:" in linha:
                cargo_atual = linha.split("Cargo:")[1].strip()

            # 4. Identifica o Salário
            if "Salário:" in linha:
                # Pega apenas os números e pontos/vírgulas
                busca_sal = re.search(r"Salário:\s*([\d.,]+)", linha)
                salario_atual = busca_sal.group(1) if busca_sal else "0,00"

            # 5. Identifica a Admissão (Geralmente é o último dado do bloco)
            if "Adm:" in linha:
                busca_adm = re.search(r"Adm:\s*(\d{2}/\d{2}/\d{4})", linha)
                adm_atual = busca_adm.group(1) if busca_adm else ""
                
                # AGORA SIM: Quando achamos a Admissão, entendemos que o bloco do funcionário acabou
                # e salvamos tudo o que coletamos até aqui na lista final.
                if nome_atual:
                    dados_finais.append({
                        "Centro de Custo": cc_atual,
                        "Nome do Empregado": nome_atual,
                        "Cargo": cargo_atual,
                        "Salário": salario_atual,
                        "Data de Admissão": adm_atual
                    })
                    # Limpamos os dados temporários para o próximo funcionário (exceto o CC)
                    nome_atual = cargo_atual = salario_atual = adm_atual = ""

# Salva no Excel
df = pd.DataFrame(dados_finais)
df.to_excel("Folha_Final_Organizada.xlsx", index=False)

print(f"Sucesso! Gerados {len(dados_finais)} registros no Excel.")
import pdfplumber
import re
import pandas as pd

pdf_path = "Extrato Folha por CC_Centro Médico 022026.pdf"
dados_finais = []

cc_atual = ""
nome_atual = ""
cargo_atual = ""
salario_atual = ""
adm_atual = ""

print(f"Processando e limpando dados...")

with pdfplumber.open(pdf_path) as pdf:
    for pagina in pdf.pages:
        texto = pagina.extract_text()
        if not texto: continue
        
        for linha in texto.split('\n'):
            # 1. Centro de Custo
            if "C.Custo:" in linha:
                cc_atual = linha.split("C.Custo:")[1].strip()

            # 2. Nome do Empregado (Para antes de 'Situação')
            if "Empr.:" in linha:
                parte_nome = linha.split("Empr.:")[1]
                # Se a palavra 'Situação' existir na linha, corta o que vem depois dela
                nome_atual = parte_nome.split("Situação")[0].strip()
            
            # 3. Cargo (Para antes de 'C.B.O:')
            if "Cargo:" in linha:
                parte_cargo = linha.split("Cargo:")[1]
                # Se a palavra 'C.B.O:' existir na linha, corta o que vem depois dela
                cargo_atual = parte_cargo.split("C.B.O:")[0].strip()

            # 4. Salário
            if "Salário:" in linha:
                busca_sal = re.search(r"Salário:\s*([\d.,]+)", linha)
                salario_atual = busca_sal.group(1) if busca_sal else "0,00"

            # 5. Admissão (Gatilho para salvar o funcionário)
            if "Adm:" in linha:
                busca_adm = re.search(r"Adm:\s*(\d{2}/\d{2}/\d{4})", linha)
                adm_atual = busca_adm.group(1) if busca_adm else ""
                
                if nome_atual:
                    dados_finais.append({
                        "Centro de Custo": cc_atual,
                        "Nome do Empregado": nome_atual,
                        "Cargo": cargo_atual,
                        "Salário": salario_atual,
                        "Data de Admissão": adm_atual
                    })
                    # Limpa apenas os dados do funcionário, mantém o CC
                    nome_atual = cargo_atual = salario_atual = adm_atual = ""

# Salva no Excel
df = pd.DataFrame(dados_finais)
df.to_excel("Folha_Limpa_Final.xlsx", index=False)

print(f"Sucesso! Planilha 'Folha_Limpa_Final.xlsx' gerada com os nomes e cargos filtrados.")
import pdfplumber
import re
import pandas as pd

pdf_path = "Extrato Folha por CC_Centro Médico 022026.pdf"
dados_finais = []

cc_atual = ""
nome_atual = ""
cargo_atual = ""

with pdfplumber.open(pdf_path) as pdf:
    for pagina in pdf.pages:
        texto = pagina.extract_text()
        if not texto: continue
        
        for linha in texto.split('\n'):
            # 1. Centro de Custo
            if "C.Custo:" in linha:
                cc_atual = linha.split("C.Custo:")[1].strip()

            # 2. Nome do Empregado (Corte em 'Situação')
            if "Empr.:" in linha:
                # Pega o que está depois de 'Empr.:' e antes de 'Situação'
                conteudo_nome = linha.split("Empr.:")[1]
                nome_atual = conteudo_nome.split("Situação")[0].strip()
            
            # 3. Cargo (Corte em 'C.B.O:')
            if "Cargo:" in linha:
                # Pega o que está depois de 'Cargo:' e antes de 'C.B.O:'
                conteudo_cargo = linha.split("Cargo:")[1]
                cargo_atual = conteudo_cargo.split("C.B.O:")[0].strip()

            # 4. Salário e Admissão
            if "Salário:" in linha:
                sal_match = re.search(r"Salário:\s*([\d.,]+)", linha)
                salario_atual = sal_match.group(1) if sal_match else "0,00"
                
                adm_match = re.search(r"Adm:\s*(\d{2}/\d{2}/\d{4})", linha)
                if adm_match:
                    dados_finais.append({
                        "Centro de Custo": cc_atual,
                        "Nome do Empregado": nome_atual,
                        "Cargo": cargo_atual,
                        "Salário": salario_atual,
                        "Data de Admissão": adm_match.group(1)
                    })
                    # Limpa para o próximo
                    nome_atual = cargo_atual = ""

# Salva o arquivo (Lembre-se de fechar o Excel antes!)
df = pd.DataFrame(dados_finais)
df.to_excel("Folha_Final_Corrigida.xlsx", index=False)
print("Arquivo 'Folha_Final_Corrigida.xlsx' gerado com sucesso!")
import pdfplumber
import re
import pandas as pd

pdf_path = "Extrato Folha por CC_Centro Médico 022026.pdf"
dados_finais = []

cc_atual = ""
nome_atual = ""
cargo_atual = ""

print(f"Limpando e processando: {pdf_path}")

with pdfplumber.open(pdf_path) as pdf:
    for pagina in pdf.pages:
        texto = pagina.extract_text()
        if not texto: continue
        
        for linha in texto.split('\n'):
            # 1. Captura e limpa o Centro de Custo
            if "C.Custo:" in linha:
                cc_atual = linha.split("C.Custo:")[1].strip()

            # 2. Nome: Pega o que está entre 'Empr.:' e 'Situação:'
            if "Empr.:" in linha:
                # Divide em 'Empr.:', pega a segunda parte, e depois corta na 'Situação:'
                conteudo_apos_empr = linha.split("Empr.:")[1]
                nome_atual = conteudo_apos_empr.split("Situação:")[0].strip()
            
            # 3. Cargo: Pega o que está entre 'Cargo:' e 'C.B.O:'
            if "Cargo:" in linha:
                # Divide em 'Cargo:', pega a segunda parte, e depois corta no 'C.B.O:'
                conteudo_apos_cargo = linha.split("Cargo:")[1]
                cargo_atual = conteudo_apos_cargo.split("C.B.O:")[0].strip()

            # 4. Salário e Admissão (Gatilho para salvar a linha)
            if "Salário:" in linha:
                sal_match = re.search(r"Salário:\s*([\d.,]+)", linha)
                salario_atual = sal_match.group(1) if sal_match else "0,00"
                
                adm_match = re.search(r"Adm:\s*(\d{2}/\d{2}/\d{4})", linha)
                
                if nome_atual:
                    dados_finais.append({
                        "Centro de Custo": cc_atual,
                        "Nome do Empregado": nome_atual,
                        "Cargo": cargo_atual,
                        "Salário": salario_atual,
                        "Data de Admissão": adm_match.group(1) if adm_match else "Não encontrada"
                    })
                    # Limpa apenas dados do funcionário para o próximo
                    nome_atual = cargo_atual = ""

# Gera o novo arquivo
df = pd.DataFrame(dados_finais)
df.to_excel("Folha_Final_Limpa.xlsx", index=False)

print(f"Sucesso! {len(dados_finais)} registros limpos foram salvos em 'Folha_Final_Limpa.xlsx'.")
import pdfplumber
import re
import pandas as pd
import os

# Configurações de nomes
ARQUIVO_PDF = "Extrato Folha por CC_Centro Médico 022026.pdf"
ARQUIVO_EXCEL_FINAL = "Folha_Final_Unica.xlsx"

# 1. FAXINA: Se o Excel já existir, o Python tenta deletar antes de começar
if os.path.exists(ARQUIVO_EXCEL_FINAL):
    try:
        os.remove(ARQUIVO_EXCEL_FINAL)
    except PermissionError:
        print(f"ERRO: Feche o arquivo {ARQUIVO_EXCEL_FINAL} no Excel antes de rodar!")

dados_finais = []
cc_atual = ""

print(f"Processando...")

with pdfplumber.open(ARQUIVO_PDF) as pdf:
    for pagina in pdf.pages:
        texto = pagina.extract_text()
        if not texto: continue
        
        for linha in texto.split('\n'):
            # Centro de Custo
            if "C.Custo:" in linha:
                cc_atual = linha.split("C.Custo:")[1].strip()

            # Nome (Corta entre 'Empr.:' e 'Situação:')
            if "Empr.:" in linha:
                nome_bruto = linha.split("Empr.:")[1]
                nome_limpo = nome_bruto.split("Situação:")[0].strip()
                
            # Cargo (Corta entre 'Cargo:' e 'C.B.O:')
            if "Cargo:" in linha:
                cargo_bruto = linha.split("Cargo:")[1]
                cargo_limpo = cargo_bruto.split("C.B.O:")[0].strip()

            # Salário e Admissão (Gatilho de salvamento)
            if "Salário:" in linha:
                sal_match = re.search(r"Salário:\s*([\d.,]+)", linha)
                adm_match = re.search(r"Adm:\s*(\d{2}/\d{2}/\d{4})", linha)
                
                if 'nome_limpo' in locals():
                    dados_finais.append({
                        "Centro de Custo": cc_atual,
                        "Nome": nome_limpo,
                        "Cargo": cargo_limpo,
                        "Salário": sal_match.group(1) if sal_match else "0,00",
                        "Admissão": adm_match.group(1) if adm_match else ""
                    })

# Salva apenas UM arquivo
df = pd.DataFrame(dados_finais)
df.to_excel(ARQUIVO_EXCEL_FINAL, index=False)

print(f"Pronto! Agora você tem apenas o arquivo: {ARQUIVO_EXCEL_FINAL}")
import pdfplumber
import re
import pandas as pd
import os

# Configurações de nomes
ARQUIVO_PDF = "Extrato Folha por CC_Centro Médico 022026.pdf"
ARQUIVO_EXCEL_FINAL = "Folha_Final_Unica.xlsx"

# 1. FAXINA: Se o Excel já existir, o Python tenta deletar antes de começar
if os.path.exists(ARQUIVO_EXCEL_FINAL):
    try:
        os.remove(ARQUIVO_EXCEL_FINAL)
    except PermissionError:
        print(f"ERRO: Feche o arquivo {ARQUIVO_EXCEL_FINAL} no Excel antes de rodar!")

dados_finais = []
cc_atual = ""

print(f"Processando...")

with pdfplumber.open(ARQUIVO_PDF) as pdf:
    for pagina in pdf.pages:
        texto = pagina.extract_text()
        if not texto: continue
        
        for linha in texto.split('\n'):
            # Centro de Custo
            if "C.Custo:" in linha:
                cc_atual = linha.split("C.Custo:")[1].strip()

            # Nome (Corta entre 'Empr.:' e 'Situação:')
            if "Empr.:" in linha:
                nome_bruto = linha.split("Empr.:")[1]
                nome_limpo = nome_bruto.split("Situação:")[0].strip()
                
            # Cargo (Corta entre 'Cargo:' e 'C.B.O:')
            if "Cargo:" in linha:
                cargo_bruto = linha.split("Cargo:")[1]
                cargo_limpo = cargo_bruto.split("C.B.O:")[0].strip()

            # Salário e Admissão (Gatilho de salvamento)
            if "Salário:" in linha:
                sal_match = re.search(r"Salário:\s*([\d.,]+)", linha)
                adm_match = re.search(r"Adm:\s*(\d{2}/\d{2}/\d{4})", linha)
                
                if 'nome_limpo' in locals():
                    dados_finais.append({
                        "Centro de Custo": cc_atual,
                        "Nome": nome_limpo,
                        "Cargo": cargo_limpo,
                        "Salário": sal_match.group(1) if sal_match else "0,00",
                        "Admissão": adm_match.group(1) if adm_match else ""
                    })

# Salva apenas UM arquivo
df = pd.DataFrame(dados_finais)
df.to_excel(ARQUIVO_EXCEL_FINAL, index=False)

print(f"Pronto! Agora você tem apenas o arquivo: {ARQUIVO_EXCEL_FINAL}"
      import pdfplumber
import re
import pandas as pd

pdf_path = "Extrato Folha por CC_Centro Médico 022026.pdf"
dados_finais = []

cc_atual = ""
nome_atual = ""
cargo_atual = ""

with pdfplumber.open(pdf_path) as pdf:
    for pagina in pdf.pages:
        texto = pagina.extract_text()
        if not texto: continue
        
        for linha in texto.split('\n'):
            # 1. Centro de Custo
            if "C.Custo:" in linha:
                cc_atual = linha.split("C.Custo:")[1].strip()

            # 2. Nome do Empregado (Corte em 'Situação')
            if "Empr.:" in linha:
                # Pega o que está depois de 'Empr.:' e antes de 'Situação'
                conteudo_nome = linha.split("Empr.:")[1]
                nome_atual = conteudo_nome.split("Situação")[0].strip()
            
            # 3. Cargo (Corte em 'C.B.O:')
            if "Cargo:" in linha:
                # Pega o que está depois de 'Cargo:' e antes de 'C.B.O:'
                conteudo_cargo = linha.split("Cargo:")[1]
                cargo_atual = conteudo_cargo.split("C.B.O:")[0].strip()

            # 4. Salário e Admissão
            if "Salário:" in linha:
                sal_match = re.search(r"Salário:\s*([\d.,]+)", linha)
                salario_atual = sal_match.group(1) if sal_match else "0,00"
                
                adm_match = re.search(r"Adm:\s*(\d{2}/\d{2}/\d{4})", linha)
                if adm_match:
                    dados_finais.append({
                        "Centro de Custo": cc_atual,
                        "Nome do Empregado": nome_atual,
                        "Cargo": cargo_atual,
                        "Salário": salario_atual,
                        "Data de Admissão": adm_match.group(1)
                    })
                    # Limpa para o próximo
                    nome_atual = cargo_atual = ""

# Salva o arquivo (Lembre-se de fechar o Excel antes!)
df = pd.DataFrame(dados_finais)
df.to_excel("Folha_Final_Corrigida.xlsx", index=False)
print("Arquivo 'Folha_Final_Corrigida.xlsx' gerado com sucesso!")
