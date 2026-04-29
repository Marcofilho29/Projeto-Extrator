# 2. Comparativo Mensal da Folha

Este projeto automatiza a comparação entre dois meses de folha de pagamento para identificar demissões, contratações, alterações salariais e afastamentos.

## 🛠️ Como Usar
1. Coloque os arquivos PDF da folha de pagamento na pasta `relatorios_pdf/`.
2. O sistema comparará automaticamente os **dois últimos arquivos** (em ordem alfabética).
3. Execute o script `comparativo_mensal.py`:
   ```bash
   python comparativo_mensal.py
   ```
4. O sistema extrairá os dados dos PDFs e gerará o comparativo.

## 🌐 Publicação na Vercel
Este projeto está configurado para ser um Dashboard standalone.
1. Conecte esta pasta (`2_Comparativo_Mensal_Folha`) a um novo projeto na Vercel.
2. O arquivo `index.html` será servido automaticamente.

## 📂 Estrutura de Arquivos

- `relatorios_pdf/`: Pasta para inserir os arquivos mensais.
- `comparativo_mensal.py`: Script principal de processamento.
- `extrator.py`: Motor de extração de dados de PDFs.
- `index.html`: Dashboard de visualização do comparativo.
