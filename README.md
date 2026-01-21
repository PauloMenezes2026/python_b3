# Análise B3 - Scripts de Processamento e Regressão

Este repositório contém scripts Python para análise de demonstrações financeiras padronizadas (DFP) da B3, cálculo de beta das ações e análises estatísticas de regressão.

---

## 📋 Índice

1. [Scripts Disponíveis](#scripts-disponíveis)
2. [Ambiente Python](#ambiente-python)
3. [Estrutura de Pastas](#estrutura-de-pastas)
4. [Execução dos Scripts](#execução-dos-scripts)

---

## 📂 Scripts Disponíveis

### SCRIPT 01: Análise de PDFs da B3

**Arquivo:** `analise_pdf_b3.py`

**Descrição:** Extrai e processa informações de demonstrações financeiras em formato PDF.

**Como executar:**
1. Colocar todos os PDFs na pasta `pdf/`, nomeados de forma padronizada
2. Executar o script:
   ```bash
   python analise_pdf_b3.py
   ```

**Resultado:**
- Será gerado o arquivo `analise_dfp_<timestamp>.xlsx`

---

### SCRIPT 02: Cálculo de Beta das Ações

**Arquivo:** `calculo_beta_acoes.py`

**Descrição:** Calcula o beta (risco sistemático) das ações listadas na B3 utilizando dados históricos de cotações e o índice Ibovespa.

**Como executar:**
1. Colocar o arquivo gerado na etapa 01 (`analise_dfp_<timestamp>.xlsx`) na pasta `NE/`
2. Criar a pasta `dados_b3/` (armazenará os arquivos COTAHIST que serão baixados automaticamente)
3. Criar a pasta `dfp_dados/` (armazenará os arquivos `dfp_cia_aberta.zip` de cada ano)
4. Executar o script:
   ```bash
   python calculo_beta_acoes.py
   ```

**Resultado:**
- Será gerado o arquivo `beta_regressao_<timestamp>.xlsx`

---

### SCRIPT 03: Regressão Hipótese H1

**Arquivo:** `regressao_hipotese_h1.py`

**Descrição:** Realiza análise estatística de regressão para testar a hipótese H1 sobre a relação entre nível de evidenciação (disclosure) e risco sistemático (beta).

**Como executar:**
1. Colocar o arquivo `regressao.xlsx` na pasta `regressao_h1/` (arquivo consolidado com todas as informações necessárias)
2. Executar o script:
   ```bash
   python regressao_h1/regressao_hipotese_h1.py
   ```

**Resultado:**
- Será gerado o arquivo `resultado_regressao_h1_<timestamp>.xlsx`

---

## 🐍 Ambiente Python

### 1. Baixar o Python

Baixe o Python através do site oficial: [https://www.python.org/downloads/](https://www.python.org/downloads/)

Salve o arquivo `python-3.x.x-amd64.exe` no seu computador.

### 2. Instalar o Python

Execute o arquivo baixado (duplo clique):
- ⚠️ **IMPORTANTE:** Marque a opção **"Add Python to PATH"** na primeira tela

### 3. Verificar a Instalação

1. Pressione `Windows + R`
2. Digite `cmd` e pressione Enter
3. No terminal que abrir, digite:
   ```cmd
   python --version
   ```
   Deve retornar algo como: `Python 3.12.x`

### 4. Criar Pasta do Projeto

1. Abra o **Explorador de Arquivos**
2. Navegue até "Documentos"
3. Clique com botão direito → "Novo" → "Pasta"
4. Nomeie como `analise-b3`

### 5. Organizar Arquivos

1. Baixe os arquivos dos scripts e coloque-os dentro da pasta `analise-b3`
2. Baixe o arquivo `requirements.txt` e coloque-o dentro da pasta `analise-b3`

### 6. Criar Ambiente Virtual

Abra o **Prompt de Comando** e execute:

```cmd
cd %USERPROFILE%\Documents\analise-b3
python -m venv venv
```

### 7. Ativar o Ambiente Virtual

```cmd
venv\Scripts\activate.bat
```

Você verá `(venv)` aparecer antes do caminho no terminal.

### 8. Instalar Dependências

```cmd
pip install -r requirements.txt
```

Aguarde o download e instalação de todas as bibliotecas necessárias.

### 9. Executar os Scripts

Com o ambiente virtual ativado, execute os scripts conforme necessário:

```cmd
python analise_pdf_b3.py
python calculo_beta_acoes.py
python regressao_h1/regressao_hipotese_h1.py
```

---

## 📁 Estrutura de Pastas

```
analise-b3/
├── venv/                          # Ambiente virtual Python
├── pdf/                           # PDFs das demonstrações financeiras
├── NE/                            # Arquivos intermediários (analise_dfp_*.xlsx)
├── dados_b3/                      # Arquivos COTAHIST baixados
├── dfp_dados/                     # Arquivos DFP compactados por ano
├── regressao_h1/                  # Scripts de regressão
│   └── regressao_hipotese_h1.py
├── analise_pdf_b3.py
├── calculo_beta_acoes.py
├── calculo_volatilidade_acoes.py
├── requirements.txt
└── README.md
```

---

## 📦 Dependências Principais

- `pandas` - Manipulação de dados
- `numpy` - Computação numérica
- `openpyxl` - Leitura/escrita de arquivos Excel
- `statsmodels` - Modelos estatísticos e testes
- `scipy` - Funções científicas
- `requests` - Download de arquivos
- `PyPDF2` / `pdfplumber` - Processamento de PDFs

---

## 📝 Notas Importantes

- **Arquivos de saída** são gerados com timestamp para evitar sobrescrever dados anteriores
- **Logs de execução** são exibidos no terminal durante o processamento
- **Erros comuns:** Verifique se todas as pastas necessárias foram criadas antes da execução
- **Performance:** O script 02 pode levar alguns minutos devido ao download e processamento de dados históricos


---

## 🔧 Suporte

Para dúvidas ou problemas:
1. Verifique se o ambiente virtual está ativado (`(venv)` visível no terminal)
2. Confirme que todas as dependências foram instaladas corretamente
3. Verifique se as pastas necessárias existem antes de executar cada script
4. Consulte os logs de execução no terminal para identificar erros específicos

---

## 📄 Licença

Este projeto é destinado para fins acadêmicos e de pesquisa.
