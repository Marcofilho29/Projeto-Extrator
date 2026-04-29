# Documentação & Contexto do Projeto "Extrator"

## 🎯 Objetivo Geral
O Projeto Extrator nasceu com o foco de **automatizar a leitura de relatórios de folha de pagamento em formato PDF**, depurar os dados corrompidos por falhas de reconhecimento (OCR) e entregar **ferramentas valiosas e visuais para a gestão do RH** do Centro Médico 032026. O objetivo principal atual foi auxiliar na estimativa de custos para o **planejamento de desligamentos**, transformando PDFs difíceis de ler em Excel e posteriormente em um Painel Web 100% interativo.

---

## 🛠️ Tecnologias Utilizadas
* **Backend e Cálculos Básicos:** Python (bibliotecas: `pandas`, `pdfplumber`, `openpyxl`, `numpy`, `re`).
* **Frontend Web Dashboard:** HTML5, CSS Nativo UI (Vibrant Layout), e Javascript embarcado no Python.
* **Gráficos e Visualizações:** Bibliotecas `Chart.js` gerenciadas via CDN.
* **Publicação Padrão:** Nuvem com Hospedagem Vercel através de repositórios do Git.

---

## 🏗️ Arquitetura dos Arquivos

### 1. Extrator (`extrator.py`)
Esse é o passo número um do projeto, atua como "Trator de Limpeza de Dados".
* **Fonte:** Lê o documento raiz original chamado `Extrato Folha por CC_Centro Médico 032026.pdf`.
* **Desafios Vencidos:** Foi construído um sistema de expressões regulares adaptativo para desviar de erros crônicos de reconhecimento de texto do PDF - por exemplo quebras indevidas do C.B.O (que aparecia como `CE.SB.O:`, `C.B.O:`, etc.).
* **Saída:** Após organizar Funcionários atrelados corretamente aos seus respectivos "Centros de Custo", gera um banco de dados limpo chamado `Folha_Final_Corrigida.xlsx`.

### 2. Motor Legal e Financeiro (`planejamento_demissao.py`)
Este é o "Cérebro do Produto". Ele consome a folha limpa e executa a base lógica.
* **Cálculos:** Estima as verbas rescisórias conforme as leis (CLT - Artigo 477), projetando custos para saídas ao final do mês atual contendo (Aviso Prévio 30+d, 13º Proporcional, Férias Vencidas+Proporcionais, 1/3 Abono Constitucional, 40% da Multa FGTS Base).
* **Painel Web Frontend:** Ele *cria do zero* o código HTML responsável pela apresentação visual. As variáveis processadas pelo Python (em Dicionários, Listas e JSON) são conectadas usando uma string formatação interpolada complexa para gerar um arquivo Web real contendo JS puro e tabelas flexíveis.
* **Saída A:** Planilha corporativa do projeto: `Planejamento_Demissao_v3.xlsx`.
* **Saída B:** Interface Web App pronta: `Dashboard_Demissao.html`.

---

## 🌐 Funcionalidades do Dashboard Final (HR Panel App)
O Painel gerado (`Dashboard_Demissao.html`) comporta as seguintes guias inteligentes e ferramentas gerenciais, permitindo a autonomia dos diretores na tomada de decisão sem contato direto com planilhas duras.
1. **📊 Gráficos Analíticos:** Plotagem por quadrante salarial, gráficos de impacto dos custos totais por rescisão versus CC, composição gráfica em donuts das médias de multas a recair por funcionário e cruzamento Tempo vs Base Salarial.
2. **🏆 Ranking de Riscos:** Exposição em formato Card dos funcionários Top 10 mais caros e previsões dos tickets mais baixos.
3. **📋 Resumo Geral Filtrável:** Uma ampla lista base permitindo categorização instantânea via texto com tabela sortável em tempo real.
4. **🏢 Recortes Setoriais:** Ferramenta dedicada a "isolar e somar a média total" selecionando caixas com centros de custo individuais da companhia.
5. **🎯 Simulação Exata:** Criação vital desenhada após pedidos do gestor, a ferramenta de simulação permite marcar e desmarcar no `checkbox` múltiplos empregados, calculando em tempo real por baixo dos panos e piscando o **"Total Selecionado"**, agilizando simulações de reestruturação isoladas (ex: fechar parte do setor específico).

---

## 🚀 Publicação & Nuvem
Embora a base do sistema tenha sido desenhada de forma autônoma para Windows local num único clique, foi estendida uma ponte de implantação contínua (Deploy CI/CD Simplificado):
*  **O Desdobramento (`Web_Dashboard/`)**: Repositório gerado e limpo apenas com o Frontend Estático contido na raiz para subir pra nuvem leve, separando códigos operacionais como base e `pdfplumber` no sistema pai.
*  **Segurança Flexível**: Embora tenha sido concebida uma arquitetura inicial com Basic-Auth Python usando Serverless Functions, o pipeline obedeceu ordens estritas para exposição aberta na malha pública via GitHub-to-Vercel perante a responsabilidade do cliente final, operando 100% de forma estável e transparente como um App Frontend sem servidor.
