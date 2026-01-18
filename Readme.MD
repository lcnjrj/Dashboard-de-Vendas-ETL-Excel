# 🎮 Xbox Sales Analytics: Do Manual à Automação com Python

![Python](https://img.shields.io/badge/Python-3.10%2B-blue?style=for-the-badge&logo=python&logoColor=white)
![Pandas](https://img.shields.io/badge/Pandas-ETL-150458?style=for-the-badge&logo=pandas&logoColor=white)
![Excel](https://img.shields.io/badge/Excel-Automation-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![AI Powered](https://img.shields.io/badge/AI-Gemini%20Assisted-orange?style=for-the-badge&logo=google-gemini&logoColor=white)

## 📋 Sobre o Projeto
Este projeto foi desenvolvido como parte do bootcamp **Santander 2025 - Ciência de Dados com Python**. O desafio original consistia em criar um Dashboard de Vendas do Xbox utilizando Excel, a partir do arquivo base.xlsx fornecido pelo curso.

Meu dashboard exibe um relatório executivo com design "Dark/Cyberpunk", analisando métricas de **Faturamento**, **Volume de Assinantes** e **Tendências Temporais**.

---
![dashboard-cyberpunk](/assets/dashboard-cyberpunk.png)

## 💡 Estudo de Caso: A Jornada de Otimização

> *"Comecei manualmente utilizando a base fornecida pelo curso e o Excel para Web (Microsoft 365). O processo estava incrivelmente lento, especialmente a parte de design e ajuste fino dos gráficos."*

Diante desse gargalo, decidi aplicar conceitos de **Engenharia de Dados e Automação**. Em vez de arrastar células manualmente, criei um pipeline em Python.

### A Solução com IA Generativa
Utilizei o **Google Gemini** como ferramenta.  Através de engenharia de prompt iterativa, construí um script que gera o Dashboard completo do zero:
1.  **Iteração 1:** Script básico de leitura de dados.
2.  **Iteração 2:** Definição do Design System (Cores, Fontes, Layout).
3.  **Iteração 3:** Inclusão de lógicas complexas (Faturamento vs. Volume).
4.  **Versão Final:** Adição de **Timeline (Time Series)** para trazer realismo à análise de crescimento.

**Resultado:** O que levava horas no Excel manual agora é gerado em **minutos** pelo script./

--->
### 🕵️‍♂️ Auditoria de Qualidade de Dados (Data QA)

Durante a fase de análise exploratória, identifiquei um desafio interessante: visualmente, a base de dados bruta parecia conter **apenas o plano Ultimate**.

Isso gerou uma hipótese de viés nos dados. Utilizando Python (`pandas.value_counts()`) para investigar a fundo, descobri que se tratava de uma ilusão visual causada pela ordenação original do Excel (baseada em valor monetário) e pelo preenchimento denso das colunas do plano Ultimate.

O script revelou a verdadeira distribuição equilibrada da base (295 registros):
* **Core:** 101 assinaturas (~34%)
* **Ultimate:** 98 assinaturas (~33%)
* **Standard:** 96 assinaturas (~33%)

**📍 Prova de Dados (Coordenadas para Validação):**
Para garantir a integridade do relatório, o script mapeou as coordenadas exatas onde os planos de menor valor estavam "escondidos" entre os registros Ultimate na planilha bruta (`base.xlsx`):

| Linha Excel | Assinante | Plano | Valor |
| :--- | :--- | :--- | :--- |
| **3** | Maria Oliveira | **Core** | R$ 5,00 |
| **4** | Lucas Fernandes | **Standard** | R$ 20,00 |
| **6** | Pedro Gonçalves | **Core** | R$ 4,00 |
| **7** | Felipe Costa | **Standard** | R$ 28,00 |

*Essa validação cruzada garantiu que o Dashboard final refletisse a realidade do negócio, e não apenas uma percepção visual inicial.*

## 📊 Funcionalidades do Dashboard (V6)

O script `criarExcel.py` gera um arquivo `.xlsx` contendo:

* **📈 Visão Financeira (Revenue):** Gráficos de barras focados no valor monetário (R$) arrecadado por categoria (Xbox, EA Play, Minecraft).
* **👥 Visão de Volume (Headcount):** Análise da quantidade física de assinaturas vendidas, independente do valor.
* **⏳ Linha do Tempo (Time Series):** Um gráfico de área no rodapé demonstrando a curva de novos assinantes mês a mês.
* **🎨 Design Automatizado:** Aplicação automática de paleta de cores (Navy Blue, Cyan, White), remoção de grades e formatação de células via código (`XlsxWriter`).

---

## 🛠️ Tecnologias Utilizadas

* **Python 3:** Linguagem base.
* **Pandas:** Para manipulação de dados (ETL), limpeza e cálculos de agregação (`groupby`, `resample`).
* **XlsxWriter:** Engine para criação programática de arquivos Excel com formatação rica.
* **OpenPyXL:** Leitura e interpretação dos arquivos de dados originais.

---

## ⚙️ Como Executar o Projeto

1. **Clone o repositório:**
   ```bash
   git clone [https://github.com/SEU-USUARIO/xbox-sales-dashboard.git](https://github.com/SEU-USUARIO/xbox-sales-dashboard.git)

  2. Instale as dependências do projeto com um comando. No terminal (com venv ativado):

Bash

pip freeze > requirements.txt

3. Coloque seu arquivo de dados (base.xlsx) na pasta raiz e execute:

Bash

4. python criarExcel.py

O arquivo Xbox_Dashboard_V6_Timeline.xlsx será gerado automaticamente.

** Desenvolvido como parte de um desafio técnico de análise de dados e automação.
