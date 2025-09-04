# Bot de Automação para Relatórios em Excel

Este projeto contém um bot em Python para automatizar a geração de relatórios em Excel a partir de dados CSV. Ele inclui funcionalidades de coleta, processamento, formatação e exportação de dados, além da adição de gráficos.

## 🚀 Funcionalidades

- **Coleta de Dados**: Lê dados de um arquivo CSV.
- **Processamento de Dados**: Calcula uma nova coluna (e.g., 'Total' a partir de 'Quantidade' e 'Preco_Unitario').
- **Formatação de Dados**: Renomeia colunas para um formato mais amigável no Excel.
- **Filtragem de Colunas**: Permite selecionar quais colunas serão incluídas no relatório final.
- **Exportação para Excel**: Salva os dados processados e formatados em um arquivo `.xlsx`.
- **Geração de Gráficos**: Adiciona um gráfico de barras ao relatório Excel para visualização dos dados.
- **Tratamento de Erros**: Inclui blocos `try-except` para lidar com erros comuns como arquivos não encontrados ou colunas ausentes.

## 📖 Como Usar

### Pré-requisitos

Certifique-se de ter o Python 3.x instalado em sua máquina.

### 🛠️ Instalação

1. **Clone o repositório (se aplicável):**
```
https://github.com/coderlucianasena/excel-report-bot.git

```

2. **Navegue até o diretório do projeto no terminal:**
```
cd excel-report-bot
```
3. **Crie um ambiente virtual (recomendado):**
   ```bash
   python3.11 -m venv venv
   ```
4. **Ative o ambiente virtual:**
   - No Linux/macOS:
     ```bash
     source venv/bin/activate
     ```
   - No Windows:
     ```bash
     .\venv\Scripts\activate
     ```
5. **Instale as dependências:**
   ```bash
   pip install -r requirements.txt
   ```

### 🚀 Execução

1. Certifique-se de ter um arquivo CSV chamado `data.csv` no mesmo diretório do script `main.py` com as colunas `Produto`, `Quantidade` e `Preco_Unitario`.
   Um arquivo `data.csv` de exemplo será gerado automaticamente na primeira execução se não existir.
2. Execute o script:
   ```bash
   python3.11 main.py
   ```
3. Um arquivo `relatorio_vendas.xlsx` será gerado no diretório do projeto, contendo os dados processados e um gráfico de vendas.

## Estrutura do Projeto

```
excel_report_bot/
├── venv/
├── main.py
├── data.csv (gerado automaticamente na primeira execução)
├── relatorio_vendas.xlsx (gerado após a execução)
└── requirements.txt
```

## 🛠️ Tecnologias Utilizadas

- Python 3.11
- pandas (para manipulação de dados)
- openpyxl (para interação com arquivos Excel)


## 📝 Licença

Este projeto foi criado como exemplo educacional e pode ser modificado conforme necessário.

## 👩🏻‍💻 Criado por:

- Luciana Sena 
- 2025

