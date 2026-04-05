# 📄 Automação de Extração: Folha de Pagamento (PDF para Excel)

Este projeto automatiza a leitura de relatórios de folha de pagamento em formato PDF, organizando dados espalhados em uma planilha Excel estruturada por Centro de Custo.

## 🚀 Funcionalidades
- **Leitura inteligente de PDF:** Identifica blocos de dados de funcionários mesmo com múltiplos registros por página.
- **Persistência de Contexto:** Associa corretamente cada funcionário ao seu respectivo Centro de Custo (C.Custo).
- **Limpeza de Dados:** Filtra textos indesejados como "Situação:" e "C.B.O:" para entregar nomes e cargos limpos.
- **Exportação Direta:** Gera um arquivo `.xlsx` pronto para análise.

## 🛠️ Tecnologias Utilizadas
- **Python 3**
- **Pandas:** Para manipulação de dados e criação do Excel.
- **pdfplumber:** Para extração precisa de texto de arquivos PDF.
- **Re (Regular Expressions):** Para busca e filtragem de padrões específicos no texto.

## 📋 Campos Extraídos
- Centro de Custo
- Nome do Empregado
- Cargo
- Salário
- Data de Admissão

## 🔧 Como usar
1. Coloque o arquivo PDF na mesma pasta do script.
2. Certifique-se de ter as bibliotecas instaladas:
   ```bash
   pip install pdfplumber pandas openpyxl
