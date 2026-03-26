#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SCRIPT DE CÁLCULO DE BETA E REGRESSÃO MÚLTIPLA COM DADOS CONTÁBEIS - B3
=============================================================================

Versão: Beta(t) × NE(t-1)
--------------------------------------
Nesta versão o dataset principal para AB GMM é:
    Beta(t) = α + γ·Beta(t-1) + β·NE(t-1) + FE
onde a variável dependente é o beta corrente e NE é defasada de um período.

Comparar com calculo_beta_acoes_v9__ne-1.py que usa Beta(t-1) × NE(t).
"""

import os
import sys
import zipfile
import requests
import json
import base64
import re
import io
import difflib
from datetime import datetime
from pathlib import Path
from collections import defaultdict
from typing import Dict, List, Tuple, Optional
import warnings

warnings.filterwarnings('ignore')

# Verificar dependências
try:
    import pandas as pd
    import numpy as np
    from scipy import stats
    import statsmodels.api as sm
    from statsmodels.stats.outliers_influence import variance_inflation_factor
except ImportError as e:
    print(f"❌ Erro: Bibliotecas necessárias não encontradas: {e}")
    print("   Execute: pip install pandas numpy scipy statsmodels requests openpyxl")
    sys.exit(1)

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("⚠️  openpyxl não encontrado. Instalando...")
    os.system("pip install openpyxl")
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter

# Biblioteca para leitura de PDFs
PDF_DISPONIVEL = False
try:
    from PyPDF2 import PdfReader
    PDF_DISPONIVEL = True
except ImportError:
    print("⚠️  PyPDF2 não encontrado. A extração de PL dos PDFs será desabilitada.")
    print("   Para habilitar, execute: pip install PyPDF2")

# Estimador Arellano-Bond GMM
# Monkey-patch: NumPy 2.x removeu np.in1d → garantir compatibilidade com pydynpd
import numpy as _np_patch
if not hasattr(_np_patch, 'in1d'):
    _np_patch.in1d = _np_patch.isin  # type: ignore[attr-defined]

PYDYNPD_DISPONIVEL = False
try:
    from pydynpd import regression as pydynpd_reg
    PYDYNPD_DISPONIVEL = True
except ImportError:
    print("⚠️  pydynpd não encontrado. AB GMM será desabilitado.")
    print("   Para habilitar, execute: pip install pydynpd")


# ============================================================================
# CONFIGURAÇÕES
# ============================================================================

# Anos para análise (inclui 2019 para cálculo do beta defasado)
ANOS = [2019, 2020, 2021, 2022, 2023, 2024]

# Anos com dados de NE disponíveis (inclui 2019 pois NE 2019 existe nesta versão)
# Nesta versão Beta(t) × NE(t-1): pares NE(2019)×Beta(2020), NE(2020)×Beta(2021), etc.
ANOS_NE = [2019, 2020, 2021, 2022, 2023, 2024]

# Diretórios
DATA_DIR = Path("dados_b3")
DFP_DIR = Path("dfp_dados")  # DFPs baixadas
NE_DIR = Path("NE")  # Nível de Evidenciação
PDF_DIR = Path("b3-pdf/pdf")  # PDFs de relatórios anuais

# URLs da B3
BASE_URL_COTAHIST = "https://bvmf.bmfbovespa.com.br/InstDados/SerHist/COTAHIST_A{ano}.ZIP"
BASE_URL_DFP = "https://dados.cvm.gov.br/dados/CIA_ABERTA/DOC/DFP/DADOS/dfp_cia_aberta_{ano}.zip"

# Composição IBRA (amostra de ações)
ACOES_IBRA = [
    "ABCB4", "ABEV3", "AGRO3", "ALPA4", "ALUP11", "ANIM3", "ARML3", "ASAI3",
    "B3SA3", "BBAS3", "BBSE3", "BEEF3", "BLAU3", "BMOB3", "BPAC11", "BPAN4",
    "BRAP4", "BRBI11", "CAML3", "CASH3", "CBAV3", "CEAB3", "CMIG4", "CMIN3",
    "COGN3", "CPFE3", "CPLE3", "CSAN3", "CSMG3", "CSNA3", "CURY3", "CVCB3",
    "CXSE3", "CYRE3", "DIRR3", "DXCO3", "ECOR3", "EGIE3", "EMBR3", "ENEV3",
    "ENGI11", "EQTL3", "EVEN3", "EZTC3", "FESA4", "FLRY3", "FRAS3", "GFSA3",
    "GGBR4", "GGPS3", "GMAT3", "GRND3", "GUAR3", "HAPV3", "HBSA3", "HYPE3",
    "IGTI11", "INTB3", "IRBR3", "ITSA4", "JALL3", "JHSF3", "JSLG3", "KEPL3",
    "KLBN11", "LAVV3", "LEVE3", "LJQQ3", "LOGG3", "LREN3", "LWSA3", "MDIA3",
    "MDNE3", "MGLU3", "MILS3", "MRFG3", "MOVI3", "MRVE3", "MULT3", "MYPK3",
    "NEOE3", "NTCO3", "ODPV3", "ONCO3", "ORVR3", "PCAR3", "PETR3", "PETZ3",
    "PGMN3", "PLPL3", "PNVL3", "POMO4", "POSI3", "PRIO3", "PRNR3", "PSSA3",
    "QUAL3", "RADL3", "RAIL3", "RAIZ4", "RANI3", "RAPT4", "RCSL3", "RDOR3",
    "RECV3", "RENT3", "SAPR11", "SBFG3", "SBSP3", "SEER3", "SIMH3", "SLCE3",
    "SMFT3", "SMTO3", "SOJA3", "SUZB3", "SYNE3", "TAEE11", "TEND3", "TFCO4",
    "TGMA3", "TIMS3", "TOTS3", "TTEN3", "TUPY3", "UGPA3", "VALE3", "VAMO3",
    "VBBR3", "VIVA3", "VIVT3", "VLID3", "VULC3", "VVEO3", "WEGE3", "YDUQ3",
]


# ============================================================================
# FUNÇÕES AUXILIARES
# ============================================================================

def criar_diretorios():
    """Cria diretórios necessários."""
    DATA_DIR.mkdir(exist_ok=True)
    DFP_DIR.mkdir(exist_ok=True)
    NE_DIR.mkdir(exist_ok=True)
    print(f"📁 Diretórios: {DATA_DIR}, {DFP_DIR}, {NE_DIR}")


# ============================================================================
# EXTRAÇÃO DE PATRIMÔNIO LÍQUIDO (PL) DE PDFs DE RELATÓRIOS ANUAIS
# ============================================================================

def converter_valor_brasileiro(valor_str: str) -> Optional[float]:
    """
    Converte um valor no formato brasileiro para float.
    Exemplos:
        "1.234.567,89" -> 1234567.89
        "1.234.567" -> 1234567.0
        "69.556.764" -> 69556764.0
        "1,234,567.89" (formato americano) -> 1234567.89
        "6.746.92" -> 674692.0 (valor malformado, trata como milhar)
        "1.097." -> 1097.0 (valor com ponto no final)
    """
    if not valor_str:
        return None
    
    # Remover espaços e pontos/vírgulas no final
    valor_str = valor_str.strip().rstrip('.,')
    
    if not valor_str:
        return None
    
    try:
        # Contar ocorrências de ponto e vírgula
        n_pontos = valor_str.count('.')
        n_virgulas = valor_str.count(',')
        
        # Determinar formato
        if n_virgulas == 1 and n_pontos >= 1:
            # Formato brasileiro: 1.234.567,89
            # Pontos são separadores de milhar, vírgula é decimal
            valor = float(valor_str.replace('.', '').replace(',', '.'))
        elif n_virgulas == 0 and n_pontos >= 1:
            # Pode ser formato brasileiro sem decimal: 1.234.567
            # ou formato americano com decimal: 1234567.89
            # Verificar se o último ponto tem exatamente 3 dígitos depois (milhar) ou menos (decimal)
            ultimo_ponto = valor_str.rfind('.')
            digitos_apos = len(valor_str) - ultimo_ponto - 1
            
            if digitos_apos == 3 and n_pontos >= 1:
                # Provavelmente formato brasileiro: 1.234.567 -> pontos são milhares
                valor = float(valor_str.replace('.', ''))
            elif digitos_apos == 2 and n_pontos >= 2:
                # Formato malformado como 6.746.92 - tratar todos pontos como milhar
                valor = float(valor_str.replace('.', ''))
            else:
                # Formato americano: 1234567.89 ou valor com ponto decimal
                valor = float(valor_str.replace(',', ''))
        elif n_pontos == 0 and n_virgulas >= 1:
            # Formato com vírgulas como separador de milhar (americano invertido ou erro)
            # ou vírgula como decimal único: 1234,56
            if n_virgulas == 1:
                # Vírgula como decimal
                valor = float(valor_str.replace(',', '.'))
            else:
                # Múltiplas vírgulas - provavelmente separador de milhar
                valor = float(valor_str.replace(',', ''))
        else:
            # Sem separadores
            valor = float(valor_str)
        
        return valor
        
    except ValueError:
        return None


def extrair_patrimonio_liquido_pdf(pdf_path: Path) -> Optional[float]:
    """
    Extrai o valor do Patrimônio Líquido de um PDF de relatório anual.
    
    Args:
        pdf_path: Caminho para o arquivo PDF
        
    Returns:
        Valor do PL em milhares de reais ou None se não encontrado
    """
    try:
        reader = PdfReader(pdf_path)
        
        # Procurar em todas as páginas
        for page in reader.pages:
            text = page.extract_text()
            if not text:
                continue
            
            # Padrão 1: "Total do patrimônio líquido" seguido do valor
            match = re.search(
                r'Total do patrim[oô]nio l[ií]quido\s+([\d.,]+)', 
                text, 
                re.IGNORECASE
            )
            if match:
                valor_str = match.group(1)
                return converter_valor_brasileiro(valor_str)
            
            # Padrão 2: "Patrimônio líquido" com valor numérico grande (pelo menos 1.000)
            match = re.search(
                r'Patrim[oô]nio l[ií]quido\s+([\d]{1,3}(?:[.,]\d{3})+)', 
                text, 
                re.IGNORECASE
            )
            if match:
                valor_str = match.group(1)
                return converter_valor_brasileiro(valor_str)
                
    except Exception as e:
        print(f"⚠️  Erro ao ler PDF {pdf_path}: {e}")
    
    return None


def extrair_pl_de_todos_pdfs(diretorio_pdf: Path = PDF_DIR) -> pd.DataFrame:
    """
    Extrai o Patrimônio Líquido de todos os PDFs no diretório.
    
    Args:
        diretorio_pdf: Caminho para o diretório com os PDFs
        
    Returns:
        DataFrame com colunas: Ticker, Ano, PL
    """
    resultados = []
    
    if not diretorio_pdf.exists():
        print(f"⚠️  Diretório de PDFs não encontrado: {diretorio_pdf}")
        return pd.DataFrame(columns=['Ticker', 'Ano', 'PL'])
    
    # Listar todos os PDFs
    pdfs = list(diretorio_pdf.glob("*.pdf"))
    print(f"\n📄 Extraindo PL de {len(pdfs)} PDFs...")
    
    for pdf_path in pdfs:
        # Extrair ticker e ano do nome do arquivo
        # Padrão: "TICKER YYYY.pdf" (ex: "ABCB4 2024.pdf")
        nome = pdf_path.stem  # Remove extensão
        partes = nome.rsplit(' ', 1)  # Divide pelo último espaço
        
        if len(partes) != 2:
            continue
            
        ticker, ano_str = partes
        
        try:
            ano = int(ano_str)
        except ValueError:
            continue
        
        if ano not in ANOS:
            continue
        
        # Normalizar ticker
        ticker = normalizar_ticker(ticker.upper())
        
        # Extrair PL do PDF
        pl = extrair_patrimonio_liquido_pdf(pdf_path)
        
        if pl is not None:
            resultados.append({
                'Ticker': ticker,
                'Ano': ano,
                'PL': pl
            })
    
    df = pd.DataFrame(resultados)
    
    if not df.empty:
        # Ordenar por ticker e ano
        df = df.sort_values(['Ticker', 'Ano']).reset_index(drop=True)
        print(f"✅ PL extraído de {len(df)} PDFs ({df['Ticker'].nunique()} tickers)")
    else:
        print("⚠️  Nenhum PL encontrado nos PDFs")
    
    return df


def criar_df_pl_por_ano(df_pl: pd.DataFrame) -> pd.DataFrame:
    """
    Transforma o DataFrame de PL em formato pivotado (ticker nas linhas, anos nas colunas).
    
    Args:
        df_pl: DataFrame com colunas Ticker, Ano, PL
        
    Returns:
        DataFrame pivotado com colunas: Ticker, 2020, 2021, ..., 2024, Média
    """
    if df_pl.empty:
        return pd.DataFrame(columns=['Ticker'] + [str(ano) for ano in ANOS_NE] + ['Média'])
    
    # Pivotar
    df_pivot = df_pl.pivot_table(
        index='Ticker',
        columns='Ano',
        values='PL',
        aggfunc='first'
    ).reset_index()
    
    # Renomear colunas de anos para string
    df_pivot.columns = ['Ticker'] + [str(col) if col != 'Ticker' else col for col in df_pivot.columns[1:]]
    
    # Garantir que todas as colunas de anos existam (apenas ANOS_NE para PL de PDFs)
    for ano in ANOS_NE:
        col = str(ano)
        if col not in df_pivot.columns:
            df_pivot[col] = np.nan
    
    # Reordenar colunas
    cols_anos = [str(ano) for ano in ANOS_NE]
    df_pivot = df_pivot[['Ticker'] + cols_anos]
    
    # Calcular média (ignorando NaN)
    df_pivot['Média'] = df_pivot[cols_anos].mean(axis=1)
    
    # Ordenar por ticker
    df_pivot = df_pivot.sort_values('Ticker').reset_index(drop=True)
    
    return df_pivot


# ============================================================================
# MAPEAMENTO DE TICKERS (ALIASES/CORREÇÕES)
# ============================================================================

# Mapeamento de tickers antigos/incorretos para tickers atuais
# Formato: {ticker_errado_ou_antigo: ticker_correto}
TICKER_ALIASES = {
    # Correções de typos na planilha NE
    'EMBJ3': 'EMBR3',   # Embraer - typo
    'MBRF3': 'MRFG3',   # Marfrig - typo
    'MOTV3': 'MOVI3',   # Movida - typo (corrigido no IBRA, mas pode estar errado no NE)
    
    # Tickers antigos → atuais
    'NATU3': 'NTCO3',   # Natura → Natura&Co
    'PETR': 'PETR3',    # Petrobras - falta número
    'VIIA3': 'BHIA3',   # Via → Casas Bahia
    'VVAR3': 'BHIA3',   # Via Varejo → Casas Bahia
    'RRRP3': 'BRAV3',   # 3R Petroleum → Brava Energia
    'ENAT3': 'BRAV3',   # Enauta → Brava Energia
    'SOMA3': 'AZZA3',   # Grupo Soma → Azzas 2154
    'ISAE4': 'TRPL4',   # ISA CTEEP - código diferente
    'ALSO3': 'ALOS3',   # Aliansce Sonae - typo ou código antigo
}


def normalizar_ticker(ticker: str) -> str:
    """
    Normaliza um ticker usando o mapeamento de aliases.
    Retorna o ticker correto se houver mapeamento, caso contrário retorna o original.
    """
    if pd.isna(ticker):
        return ticker
    ticker_upper = str(ticker).strip().upper()
    return TICKER_ALIASES.get(ticker_upper, ticker_upper)


# ============================================================================
# EXTRAÇÃO DE DADOS DE NE (NÍVEL DE EVIDENCIAÇÃO)
# ============================================================================

def buscar_arquivo_ne_mais_recente(diretorio: Path = NE_DIR) -> Optional[Path]:
    """
    Busca o arquivo Excel (.xlsx) mais recente na pasta de NE.
    """
    if not diretorio.exists():
        print(f"   ⚠️ Diretório NE não encontrado: {diretorio}")
        return None
    
    # Buscar todos os arquivos .xlsx no diretório
    arquivos_xlsx = list(diretorio.glob("*.xlsx"))
    
    if not arquivos_xlsx:
        print(f"   ⚠️ Nenhum arquivo .xlsx encontrado em: {diretorio}")
        return None
    
    # Ordenar por data de modificação (mais recente primeiro)
    arquivo_mais_recente = max(arquivos_xlsx, key=lambda f: f.stat().st_mtime)
    
    print(f"   📁 Arquivo NE encontrado: {arquivo_mais_recente.name}")
    
    return arquivo_mais_recente


def extrair_ne_da_planilha(arquivo: Path) -> pd.DataFrame:
    """
    Extrai os dados de NE (Nível de Evidenciação) da planilha de análise DFP.
    """
    print(f"   📊 Extraindo dados de NE...")
    
    if not arquivo.exists():
        print(f"   ❌ Arquivo não encontrado: {arquivo}")
        return pd.DataFrame()
    
    try:
        xlsx = pd.ExcelFile(arquivo)
        registros = []
        tickers_normalizados = 0  # Contador de tickers corrigidos
        
        # Pular a primeira aba (Referência de Categorias)
        abas_empresas = [aba for aba in xlsx.sheet_names if aba != 'Referência de Categorias']
        
        print(f"   📋 Processando {len(abas_empresas)} empresas...", end=" ", flush=True)
        
        for ticker_original in abas_empresas:
            try:
                df = pd.read_excel(xlsx, sheet_name=ticker_original, header=None)
                
                # Normalizar o ticker (corrigir typos e nomes antigos)
                ticker = normalizar_ticker(ticker_original)
                if ticker != ticker_original:
                    tickers_normalizados += 1
                
                # Extrair dados de NE (linhas 108-112 do Excel = índices 107-111 no pandas)
                for i in range(107, 112):
                    if i < len(df):
                        ano = df.iloc[i, 0]
                        ne_total_qtd = df.iloc[i, 1]
                        ne_total_pos = df.iloc[i, 2]
                        ne_pct_str = df.iloc[i, 3]
                        
                        # Converter NE% de string para float
                        if pd.notna(ne_pct_str):
                            if isinstance(ne_pct_str, str):
                                ne_pct = float(ne_pct_str.replace('%', '').replace(',', '.'))
                            else:
                                ne_pct = float(ne_pct_str)
                        else:
                            ne_pct = np.nan
                        
                        # Verificar se ano é válido
                        try:
                            ano_int = int(float(str(ano).strip())) if pd.notna(ano) else 0
                        except:
                            ano_int = 0
                        
                        if ano_int in ANOS_NE:
                            registros.append({
                                'ticker': ticker,  # Usar ticker normalizado
                                'ticker_original': ticker_original,  # Manter original para referência
                                'ano': ano_int,
                                'ne_total_qtd': ne_total_qtd,
                                'ne_total_pos': ne_total_pos,
                                'ne_percentual': ne_pct
                            })
            except Exception:
                continue
        
        df_ne = pd.DataFrame(registros)
        print(f"✓ ({len(df_ne)} registros)")
        
        if tickers_normalizados > 0:
            print(f"      ℹ️  {tickers_normalizados} tickers normalizados (aliases aplicados)")
        
        return df_ne
        
    except Exception as e:
        print(f"   ❌ Erro ao ler planilha: {e}")
        return pd.DataFrame()


def baixar_arquivo(url: str, destino: Path, descricao: str = "") -> bool:
    """Baixa um arquivo da internet."""
    if destino.exists():
        print(f"   ✓ {descricao} já existe")
        return True
    
    print(f"   ⬇️  Baixando {descricao}...", end=" ", flush=True)
    
    try:
        response = requests.get(url, stream=True, timeout=120)
        response.raise_for_status()
        
        with open(destino, 'wb') as f:
            for chunk in response.iter_content(chunk_size=8192):
                f.write(chunk)
        
        print("✓")
        return True
        
    except requests.exceptions.RequestException as e:
        print(f"❌ Erro: {e}")
        return False


def extrair_zip(arquivo_zip: Path, destino: Path) -> List[Path]:
    """Extrai arquivos de um ZIP."""
    arquivos_extraidos = []
    
    try:
        with zipfile.ZipFile(arquivo_zip, 'r') as zip_ref:
            for nome in zip_ref.namelist():
                arquivo_destino = destino / nome
                if not arquivo_destino.exists():
                    zip_ref.extract(nome, destino)
                arquivos_extraidos.append(arquivo_destino)
        return arquivos_extraidos
        
    except Exception as e:
        print(f"   ❌ Erro ao extrair {arquivo_zip}: {e}")
        return []


# ============================================================================
# CARGA DE DADOS COTAHIST (DO V4)
# ============================================================================

def parse_cotahist_line(linha: str) -> Optional[dict]:
    """Parseia uma linha do COTAHIST."""
    if len(linha) < 245:
        return None
    
    tipo_registro = linha[0:2]
    if tipo_registro not in ['00', '01']:
        return None
    
    try:
        codigo_bdi = linha[10:12].strip()
        tipo_mercado = linha[24:27].strip()
        
        if tipo_mercado != '010' or codigo_bdi != '02':
            return None
        
        data_str = linha[2:10]
        ticker = linha[12:24].strip()
        nome_resumido = linha[27:39].strip()
        
        if not ticker or ticker not in ACOES_IBRA:
            return None
        
        preco_fechamento = int(linha[108:121].strip()) / 100.0
        volume = int(linha[170:188].strip()) / 100.0
        
        if preco_fechamento <= 0.01 or volume < 1000:
            return None
        
        return {
            'data': datetime.strptime(data_str, '%Y%m%d'),
            'ticker': ticker,
            'nome_resumido': nome_resumido,
            'preco_fechamento': preco_fechamento,
            'volume': volume
        }
        
    except (ValueError, IndexError):
        return None


def carregar_cotahist(arquivo: Path) -> pd.DataFrame:
    """Carrega arquivo COTAHIST."""
    print(f"   📖 {arquivo.name}...", end=" ", flush=True)
    
    registros = []
    encodings = ['latin-1', 'iso-8859-1', 'cp1252', 'utf-8']
    
    for encoding in encodings:
        try:
            with open(arquivo, 'r', encoding=encoding) as f:
                for linha in f:
                    registro = parse_cotahist_line(linha)
                    if registro:
                        registros.append(registro)
            break
        except UnicodeDecodeError:
            continue
    
    df = pd.DataFrame(registros)
    print(f"✓ ({len(df):,})")
    return df


def calcular_retornos_mensais(df_cotahist: pd.DataFrame) -> pd.DataFrame:
    """Calcula retornos mensais."""
    print("   📈 Retornos mensais...", end=" ", flush=True)
    
    df = df_cotahist.copy()
    df['ano_mes'] = df['data'].dt.to_period('M')
    df['ano'] = df['data'].dt.year
    
    df_mensal = df.groupby(['ticker', 'ano_mes', 'ano']).agg({
        'preco_fechamento': 'last',
        'volume': 'sum'
    }).reset_index()
    
    df_mensal = df_mensal.sort_values(['ticker', 'ano_mes'])
    df_mensal['retorno'] = df_mensal.groupby('ticker')['preco_fechamento'].pct_change()
    
    df_mensal = df_mensal[
        df_mensal['retorno'].notna() & 
        np.isfinite(df_mensal['retorno']) &
        (df_mensal['retorno'].abs() < 2)
    ]
    
    print(f"✓ ({df_mensal['ticker'].nunique()})")
    return df_mensal


def calcular_ibra_sintetico(df_cotahist: pd.DataFrame, ano: int) -> pd.DataFrame:
    """Calcula IBRA sintético."""
    df_periodo = df_cotahist[
        (df_cotahist['data'].dt.year == ano) | 
        ((df_cotahist['data'].dt.year == ano - 1) & (df_cotahist['data'].dt.month == 12))
    ].copy()
    
    if df_periodo.empty:
        return pd.DataFrame()
    
    df_periodo['ano_mes'] = df_periodo['data'].dt.to_period('M')
    
    df_ano = df_periodo[df_periodo['data'].dt.year == ano]
    volume_total = df_ano.groupby('ticker')['volume'].sum()
    top_acoes = volume_total.nlargest(100).index.tolist()
    
    df_top = df_periodo[df_periodo['ticker'].isin(top_acoes)].copy()
    
    df_mensal = df_top.groupby(['ticker', 'ano_mes']).agg({
        'preco_fechamento': 'last',
        'volume': 'sum'
    }).reset_index()
    
    df_mensal = df_mensal.sort_values(['ticker', 'ano_mes'])
    df_mensal['retorno'] = df_mensal.groupby('ticker')['preco_fechamento'].pct_change()
    df_mensal = df_mensal[df_mensal['ano_mes'].dt.year == ano]
    
    def calc_retorno_mercado(grupo):
        valid = grupo[grupo['retorno'].notna() & np.isfinite(grupo['retorno'])]
        if valid.empty:
            return np.nan
        pesos = valid['volume'] / valid['volume'].sum()
        return (valid['retorno'] * pesos).sum()
    
    retorno_mercado = df_mensal.groupby('ano_mes').apply(calc_retorno_mercado)
    
    indice = pd.DataFrame({
        'ano_mes': retorno_mercado.index,
        'retorno_ibra': retorno_mercado.values
    })
    
    return indice


def calcular_beta(retornos_acao: np.ndarray, retornos_mercado: np.ndarray) -> Tuple[float, float, float]:
    """Calcula beta via regressão linear."""
    if len(retornos_acao) < 10:
        return np.nan, np.nan, np.nan
    
    try:
        slope, intercept, r_value, p_value, std_err = stats.linregress(
            retornos_mercado, retornos_acao
        )
        return slope, r_value**2, p_value
    except Exception:
        return np.nan, np.nan, np.nan


def calcular_betas_por_ano(df_retornos: pd.DataFrame, df_ibra: pd.DataFrame, ano: int) -> pd.DataFrame:
    """Calcula betas para um ano."""
    print(f"   🧮 Betas {ano}...", end=" ", flush=True)
    
    retornos_ano = df_retornos[df_retornos['ano'] == ano].copy()
    ibra_ano = df_ibra[df_ibra['ano_mes'].dt.year == ano].copy()
    
    if retornos_ano.empty or ibra_ano.empty:
        print("❌")
        return pd.DataFrame()
    
    retornos_ano['ano_mes_str'] = retornos_ano['ano_mes'].astype(str)
    ibra_ano['ano_mes_str'] = ibra_ano['ano_mes'].astype(str)
    
    resultados = []
    
    for ticker in retornos_ano['ticker'].unique():
        ret_acao = retornos_ano[retornos_ano['ticker'] == ticker][['ano_mes_str', 'retorno']]
        merged = ret_acao.merge(ibra_ano[['ano_mes_str', 'retorno_ibra']], on='ano_mes_str', how='inner')
        
        if len(merged) < 10:
            continue
        
        beta, r2, p_value = calcular_beta(merged['retorno'].values, merged['retorno_ibra'].values)
        
        if pd.notna(beta):
            resultados.append({
                'ticker': ticker,
                'ano': ano,
                'beta': round(beta, 4),
                'r_squared': round(r2, 4),
                'p_value': round(p_value, 4)
            })
    
    print(f"✓ ({len(resultados)})")
    return pd.DataFrame(resultados)


# ============================================================================
# BETA DEFASADO: Beta(t-1) vs NE(t)
# ============================================================================

def criar_dataset_beta_defasado(df_betas: pd.DataFrame, df_ne: pd.DataFrame) -> pd.DataFrame:
    """
    Cria dataset defasado: emparelha Beta do ano anterior (t-1) com NE do ano corrente (t).

    Lógica:
        Beta 2019 → NE 2020
        Beta 2020 → NE 2021
        Beta 2021 → NE 2022
        Beta 2022 → NE 2023
        Beta 2023 → NE 2024

    Args:
        df_betas: DataFrame com colunas [ticker, ano, beta, r_squared, p_value]
                  deve conter dados de 2019 a 2023
        df_ne: DataFrame com colunas [ticker, ano, ne_percentual, ...]
               deve conter dados de 2020 a 2024

    Returns:
        DataFrame com colunas:
            ticker, ano_ne (ano do NE), ano_beta (ano do Beta = ano_ne - 1),
            beta_lag1, ne_percentual, r_squared, p_value
    """
    print("\n🔄 CRIANDO DATASET BETA DEFASADO (Beta t-1 × NE t)")
    print("-" * 50)

    if df_betas.empty or df_ne.empty:
        print("   ⚠️  Dados insuficientes para criar dataset defasado")
        return pd.DataFrame()

    # Criar cópia do beta com o campo 'ano_ne' = ano + 1
    df_betas_lag = df_betas.copy()
    df_betas_lag['ano_ne'] = df_betas_lag['ano'] + 1   # Beta 2019 → usado no ano 2020
    df_betas_lag = df_betas_lag.rename(columns={
        'ano': 'ano_beta',
        'beta': 'beta_lag1',
    })

    # Filtrar apenas os pares que têm NE disponível (anos 2020-2024)
    df_betas_lag = df_betas_lag[df_betas_lag['ano_ne'].isin(ANOS_NE)]

    # Selecionar colunas relevantes do NE
    cols_ne = ['ticker', 'ano']
    if 'ne_percentual' in df_ne.columns:
        cols_ne.append('ne_percentual')
    if 'ne_total_qtd' in df_ne.columns:
        cols_ne.append('ne_total_qtd')
    if 'ne_total_pos' in df_ne.columns:
        cols_ne.append('ne_total_pos')

    df_ne_sel = df_ne[cols_ne].copy()
    df_ne_sel = df_ne_sel.rename(columns={'ano': 'ano_ne'})

    # Fazer o merge: Beta(t-1) com NE(t)
    df_defasado = pd.merge(
        df_betas_lag[['ticker', 'ano_beta', 'ano_ne', 'beta_lag1', 'r_squared', 'p_value']],
        df_ne_sel,
        on=['ticker', 'ano_ne'],
        how='inner'
    )

    df_defasado = df_defasado.sort_values(['ticker', 'ano_ne']).reset_index(drop=True)

    print(f"   ✓ Pares encontrados: {len(df_defasado)} observações")
    print(f"   ✓ Empresas únicas: {df_defasado['ticker'].nunique()}")

    anos_pares = df_defasado.groupby('ano_ne')['ticker'].count()
    for ano_ne, n in anos_pares.items():
        ano_beta = ano_ne - 1
        print(f"      Beta {ano_beta} × NE {ano_ne}: {n} empresas")

    return df_defasado


def analisar_correlacao_ne_beta_defasado(df_defasado: pd.DataFrame) -> dict:
    """
    Analisa a correlação entre Beta(t-1) e NE(t) no dataset defasado.
    Mesma lógica de analisar_correlacao_ne_beta, mas usando beta defasado.
    """
    print("\n📈 ANÁLISE DE CORRELAÇÃO DEFASADA: Beta(t-1) × NE(t)")
    print("-" * 50)

    if df_defasado.empty or 'ne_percentual' not in df_defasado.columns:
        print("   ⚠️  Dados insuficientes")
        return {'erro': 'Sem dados para correlação defasada'}

    df_clean = df_defasado.dropna(subset=['beta_lag1', 'ne_percentual']).copy()

    if len(df_clean) < 10:
        print("   ⚠️  Observações insuficientes (< 10)")
        return {'erro': 'Observações insuficientes'}

    print(f"   ✓ Observações válidas: {len(df_clean)}")

    # Estatísticas descritivas
    resultados = {
        'n_observacoes': len(df_clean),
        'n_acoes': df_clean['ticker'].nunique(),
        'anos_ne': sorted(df_clean['ano_ne'].unique()),
        'df_merged': df_clean,
        'estatisticas': {
            'ne_mean': df_clean['ne_percentual'].mean(),
            'ne_median': df_clean['ne_percentual'].median(),
            'ne_std': df_clean['ne_percentual'].std(),
            'ne_min': df_clean['ne_percentual'].min(),
            'ne_max': df_clean['ne_percentual'].max(),
            'beta_mean': df_clean['beta_lag1'].mean(),
            'beta_median': df_clean['beta_lag1'].median(),
            'beta_std': df_clean['beta_lag1'].std(),
            'beta_min': df_clean['beta_lag1'].min(),
            'beta_max': df_clean['beta_lag1'].max(),
        }
    }

    # Correlações gerais
    corr_pearson, p_pearson = stats.pearsonr(df_clean['ne_percentual'], df_clean['beta_lag1'])
    corr_spearman, p_spearman = stats.spearmanr(df_clean['ne_percentual'], df_clean['beta_lag1'])

    resultados['correlacao_geral'] = {
        'pearson_r': corr_pearson,
        'pearson_p': p_pearson,
        'spearman_r': corr_spearman,
        'spearman_p': p_spearman,
    }

    # Regressão simples: NE(t) = α + β₁·Beta(t-1) + ε
    slope, intercept, r_value, p_value, std_err = stats.linregress(
        df_clean['beta_lag1'], df_clean['ne_percentual']
    )
    resultados['regressao'] = {
        'intercept': intercept,
        'slope': slope,
        'r_squared': r_value ** 2,
        'p_value': p_value,
        'std_err': std_err,
    }

    # Correlação por par de anos
    resultados['correlacao_por_par'] = {}
    for ano_ne in sorted(df_clean['ano_ne'].unique()):
        df_par = df_clean[df_clean['ano_ne'] == ano_ne]
        if len(df_par) >= 5:
            corr_ano, p_ano = stats.pearsonr(df_par['ne_percentual'], df_par['beta_lag1'])
            resultados['correlacao_por_par'][ano_ne] = {
                'ano_beta': ano_ne - 1,
                'pearson_r': corr_ano,
                'pearson_p': p_ano,
                'n': len(df_par),
            }

    # Conclusão H1
    if corr_pearson > 0 and p_pearson < 0.05:
        conclusao = "✓ H1 SUPORTADA: Correlação positiva e significativa (Beta t-1 → NE t)"
        h1_suportada = True
    elif corr_pearson > 0 and p_pearson >= 0.05:
        conclusao = "◐ H1 PARCIAL: Correlação positiva, mas não significativa"
        h1_suportada = False
    else:
        conclusao = "✗ H1 NÃO SUPORTADA: Sem efeito positivo de Beta(t-1) sobre NE(t)"
        h1_suportada = False

    resultados['h1'] = {
        'suportada': h1_suportada,
        'conclusao': conclusao,
        'significancia': p_pearson < 0.05,
    }

    print(f"   Pearson r = {corr_pearson:.4f}, p = {p_pearson:.4f}")
    print(f"   {conclusao}")

    return resultados


# ============================================================================
# NE DEFASADO: NE(t-1) vs Beta(t)
# ============================================================================

def criar_dataset_ne_defasado(df_betas: pd.DataFrame, df_ne: pd.DataFrame) -> pd.DataFrame:
    """
    Cria dataset defasado: emparelha NE do ano anterior (t-1) com Beta do ano corrente (t).

    Lógica (inversa ao beta defasado):
        NE 2020 → Beta 2021
        NE 2021 → Beta 2022
        NE 2022 → Beta 2023
        NE 2023 → Beta 2024

    Args:
        df_betas: DataFrame com colunas [ticker, ano, beta, r_squared, p_value]
        df_ne: DataFrame com colunas [ticker, ano, ne_percentual, ...]

    Returns:
        DataFrame com colunas:
            ticker, ano_beta (ano do Beta = t), ano_ne (ano do NE = t-1),
            beta, ne_lag1 (NE do ano anterior), r_squared, p_value
    """
    print("\n🔄 CRIANDO DATASET NE DEFASADO (NE t-1 × Beta t)")
    print("-" * 50)

    if df_betas.empty or df_ne.empty:
        print("   ⚠️  Dados insuficientes para criar dataset NE defasado")
        return pd.DataFrame()

    # Preparar NE com ano do Beta = ano_ne + 1
    cols_ne = ['ticker', 'ano']
    if 'ne_percentual' in df_ne.columns:
        cols_ne.append('ne_percentual')
    if 'ne_total_qtd' in df_ne.columns:
        cols_ne.append('ne_total_qtd')
    if 'ne_total_pos' in df_ne.columns:
        cols_ne.append('ne_total_pos')

    df_ne_lag = df_ne[cols_ne].copy()
    df_ne_lag['ano_beta'] = df_ne_lag['ano'] + 1   # NE 2020 → Beta 2021
    df_ne_lag = df_ne_lag.rename(columns={
        'ano': 'ano_ne',
        'ne_percentual': 'ne_lag1',
    })

    # Filtrar apenas anos de Beta disponíveis (2021-2024)
    anos_beta_disponiveis = sorted(df_betas['ano'].unique())
    df_ne_lag = df_ne_lag[df_ne_lag['ano_beta'].isin(anos_beta_disponiveis)]

    # Preparar betas
    df_betas_sel = df_betas[['ticker', 'ano', 'beta', 'r_squared', 'p_value']].copy()
    df_betas_sel = df_betas_sel.rename(columns={'ano': 'ano_beta'})

    # Merge: NE(t-1) com Beta(t)
    df_defasado = pd.merge(
        df_ne_lag[['ticker', 'ano_ne', 'ano_beta', 'ne_lag1']
                  + [c for c in ['ne_total_qtd', 'ne_total_pos'] if c in df_ne_lag.columns]],
        df_betas_sel,
        on=['ticker', 'ano_beta'],
        how='inner'
    )

    df_defasado = df_defasado.sort_values(['ticker', 'ano_beta']).reset_index(drop=True)

    print(f"   ✓ Pares encontrados: {len(df_defasado)} observações")
    print(f"   ✓ Empresas únicas: {df_defasado['ticker'].nunique()}")

    anos_pares = df_defasado.groupby('ano_beta')['ticker'].count()
    for ano_beta, n in anos_pares.items():
        ano_ne = ano_beta - 1
        print(f"      NE {ano_ne} × Beta {ano_beta}: {n} empresas")

    return df_defasado


def analisar_correlacao_beta_ne_defasado(df_defasado: pd.DataFrame) -> dict:
    """
    Analisa a correlação entre NE(t-1) e Beta(t) no dataset NE defasado.
    Modelo: Beta(t) = α + β₁·NE(t-1) + ε
    """
    print("\n📈 ANÁLISE DE CORRELAÇÃO NE DEFASADA: NE(t-1) × Beta(t)")
    print("-" * 55)

    if df_defasado.empty or 'ne_lag1' not in df_defasado.columns:
        print("   ⚠️  Dados insuficientes")
        return {'erro': 'Sem dados para correlação NE defasada'}

    df_clean = df_defasado.dropna(subset=['beta', 'ne_lag1']).copy()

    if len(df_clean) < 10:
        print("   ⚠️  Observações insuficientes (< 10)")
        return {'erro': 'Observações insuficientes'}

    print(f"   ✓ Observações válidas: {len(df_clean)}")

    # Estatísticas descritivas
    resultados = {
        'n_observacoes': len(df_clean),
        'n_acoes': df_clean['ticker'].nunique(),
        'anos_beta': sorted(df_clean['ano_beta'].unique()),
        'df_merged': df_clean,
        'estatisticas': {
            'ne_mean': df_clean['ne_lag1'].mean(),
            'ne_median': df_clean['ne_lag1'].median(),
            'ne_std': df_clean['ne_lag1'].std(),
            'ne_min': df_clean['ne_lag1'].min(),
            'ne_max': df_clean['ne_lag1'].max(),
            'beta_mean': df_clean['beta'].mean(),
            'beta_median': df_clean['beta'].median(),
            'beta_std': df_clean['beta'].std(),
            'beta_min': df_clean['beta'].min(),
            'beta_max': df_clean['beta'].max(),
        }
    }

    # Correlações gerais
    corr_pearson, p_pearson = stats.pearsonr(df_clean['ne_lag1'], df_clean['beta'])
    corr_spearman, p_spearman = stats.spearmanr(df_clean['ne_lag1'], df_clean['beta'])

    resultados['correlacao_geral'] = {
        'pearson_r': corr_pearson,
        'pearson_p': p_pearson,
        'spearman_r': corr_spearman,
        'spearman_p': p_spearman,
    }

    # Regressão simples: Beta(t) = α + β₁·NE(t-1) + ε
    slope, intercept, r_value, p_value, std_err = stats.linregress(
        df_clean['ne_lag1'], df_clean['beta']
    )
    resultados['regressao'] = {
        'intercept': intercept,
        'slope': slope,
        'r_squared': r_value ** 2,
        'p_value': p_value,
        'std_err': std_err,
    }

    # Correlação por par de anos
    resultados['correlacao_por_par'] = {}
    for ano_beta in sorted(df_clean['ano_beta'].unique()):
        df_par = df_clean[df_clean['ano_beta'] == ano_beta]
        if len(df_par) >= 5:
            corr_ano, p_ano = stats.pearsonr(df_par['ne_lag1'], df_par['beta'])
            resultados['correlacao_por_par'][ano_beta] = {
                'ano_ne': ano_beta - 1,
                'pearson_r': corr_ano,
                'pearson_p': p_ano,
                'n': len(df_par),
            }

    # Conclusão H1 (direção invertida: NE → Beta)
    if corr_pearson < 0 and p_pearson < 0.05:
        conclusao = "✓ H1 SUPORTADA: Correlação negativa e significativa (NE t-1 → Beta t) — maior evidenciação reduz risco"
        h1_suportada = True
    elif corr_pearson < 0 and p_pearson >= 0.05:
        conclusao = "◐ H1 PARCIAL: Correlação negativa, mas não significativa"
        h1_suportada = False
    elif corr_pearson > 0 and p_pearson < 0.05:
        conclusao = "✗ H1 NÃO SUPORTADA: Correlação positiva (NE t-1 eleva Beta t)"
        h1_suportada = False
    else:
        conclusao = "✗ H1 NÃO SUPORTADA: Sem efeito significativo de NE(t-1) sobre Beta(t)"
        h1_suportada = False

    resultados['h1'] = {
        'suportada': h1_suportada,
        'conclusao': conclusao,
        'significancia': p_pearson < 0.05,
    }

    print(f"   Pearson r = {corr_pearson:.4f}, p = {p_pearson:.4f}")
    print(f"   {conclusao}")

    return resultados


def analisar_arellano_bond(df_beta_defasado: pd.DataFrame) -> dict:
    """
    Estima o modelo Arellano-Bond GMM dois passos para H1 defasada.

    Modelo dinâmico de painel:
        Beta(t) = α + γ·Beta(t-1) + β·NE(t-1) + u_i + ε_it

    O estimador AB elimina efeitos fixos (u_i) por primeiras diferenças e
    usa lags de Beta como instrumentos, corrigindo endogeneidade de L1.Beta.
    Erro padrão corrigido via Windmeijer (2005).

    Referência: Arellano & Bond (1991). Rev. Economic Studies, 58(2), 277-297.
    """
    print("\n🔬 ARELLANO-BOND GMM: Beta(t) ~ Beta(t-1) + NE(t-1)")
    print("-" * 55)

    if not PYDYNPD_DISPONIVEL:
        print("   ⚠️  pydynpd não disponível")
        return {'erro': 'pydynpd não instalado (pip install pydynpd)'}

    if df_beta_defasado.empty:
        return {'erro': 'Dataset vazio'}

    cols_req = ['ticker', 'ano_ne', 'ne_percentual', 'beta_lag1']
    if not all(c in df_beta_defasado.columns for c in cols_req):
        return {'erro': f'Colunas necessárias ausentes: {cols_req}'}

    df_ab = df_beta_defasado[cols_req].dropna().copy()
    df_ab = df_ab.sort_values(['ticker', 'ano_ne']).reset_index(drop=True)

    # Remover duplicatas (mesmo ticker+ano_ne com NE diferente): usar média
    dups = df_ab.duplicated(subset=['ticker', 'ano_ne'], keep=False)
    if dups.any():
        n_dups = dups.sum()
        print(f"   ℹ️  {n_dups} linhas duplicadas (ticker+ano_ne) → agregando pela média")
        df_ab = df_ab.groupby(['ticker', 'ano_ne'], as_index=False).agg(
            ne_percentual=('ne_percentual', 'mean'),
            beta_lag1=('beta_lag1', 'first'),
        )
        df_ab = df_ab.sort_values(['ticker', 'ano_ne']).reset_index(drop=True)

    n_firms = df_ab['ticker'].nunique()
    n_periods = df_ab['ano_ne'].nunique()
    n_obs = len(df_ab)

    print(f"   ✓ Amostra: {n_obs} obs | {n_firms} empresas | {n_periods} períodos")

    if n_firms < 10:
        return {'erro': f'N de grupos insuficiente ({n_firms} < 10) para AB GMM'}
    if n_periods < 3:
        return {'erro': f'N de períodos insuficiente ({n_periods} < 3) para AB GMM'}

    # Fórmula AB (sintaxe pydynpd):
    #   dep L1.dep regressor | gmm(instrumentos, lag_min:lag_max) iv(regressores_exógenos)
    formula = 'ne_percentual L1.ne_percentual beta_lag1 | gmm(ne_percentual, 2:4) iv(beta_lag1)'

    # Executar pydynpd em sub-processo isolado para evitar conflitos de estado
    # com numpy/scipy já carregados no processo principal
    import subprocess, tempfile, json, csv as _csv

    script_ab = r"""
import sys, json, warnings, traceback
import numpy as _np
if not hasattr(_np, 'in1d'):
    _np.in1d = _np.isin

import pandas as pd
from pydynpd import regression as pydynpd_reg

csv_path  = sys.argv[1]
json_path = sys.argv[2]
formula   = sys.argv[3]

try:
    df = pd.read_csv(csv_path)
    df['ano_ne']        = df['ano_ne'].astype(int)
    df['ne_percentual'] = df['ne_percentual'].astype(float)
    df['beta_lag1']     = df['beta_lag1'].astype(float)

    with warnings.catch_warnings():
        warnings.simplefilter('ignore')
        mdl = pydynpd_reg.abond(formula, df, ['ticker', 'ano_ne'])
    m = mdl.models[0]

    coef_dict = {}
    for _, r in m.regression_table.iterrows():
        coef_dict[r['variable']] = {
            'coef':    float(r['coefficient']),
            'std_err': float(r['std_err']),
            'z':       float(r['z_value']),
            'p_value': float(r['p_value']),
            'sig':     str(r['sig']),
        }

    hansen_info = {}
    if hasattr(m, 'hansen') and m.hansen:
        h = m.hansen
        hansen_info = {
            'stat':    float(h.test_value),
            'df':      int(h.df),
            'p_value': float(h.p_value),
        }

    ar_tests = {}
    if hasattr(m, 'AR_list') and m.AR_list:
        for ar in m.AR_list:
            ar_tests[str(int(ar.lag))] = {
                'z':       float(ar.AR),
                'p_value': float(ar.P_value),
            }

    result = {
        'coeficientes': coef_dict,
        'hansen':       hansen_info,
        'ar_tests':     ar_tests,
    }
    with open(json_path, 'w') as f:
        json.dump(result, f)
    sys.exit(0)

except Exception as e:
    with open(json_path, 'w') as f:
        json.dump({'erro': str(e), 'traceback': traceback.format_exc()}, f)
    sys.exit(1)
"""

    try:
        with tempfile.TemporaryDirectory() as tmp:
            csv_path  = os.path.join(tmp, 'df_ab.csv')
            json_path = os.path.join(tmp, 'resultado.json')
            py_path   = os.path.join(tmp, 'run_abgmm.py')

            df_ab.to_csv(csv_path, index=False)
            with open(py_path, 'w') as f:
                f.write(script_ab)

            python_exec = sys.executable
            proc = subprocess.run(
                [python_exec, py_path, csv_path, json_path, formula],
                capture_output=True, text=True, timeout=120,
            )

            if not os.path.exists(json_path):
                raise RuntimeError(
                    f"Sub-processo não gerou resultado.\n"
                    f"STDOUT: {proc.stdout[-500:]}\n"
                    f"STDERR: {proc.stderr[-500:]}"
                )

            with open(json_path) as f:
                raw = json.load(f)

            if 'erro' in raw:
                tb = raw.get('traceback', '')
                print(f"   ❌ Erro no sub-processo AB GMM: {raw['erro']}")
                if tb:
                    print(tb[-1000:])
                return {'erro': raw['erro']}

        coef_dict   = raw['coeficientes']
        hansen_info = raw.get('hansen', {})
        ar_tests    = {int(k): v for k, v in raw.get('ar_tests', {}).items()}

        ar2_ok   = ar_tests.get(2, {}).get('p_value', 0) >= 0.05
        bc       = coef_dict.get('beta_lag1', {})
        beta_pos = bc.get('coef', 0) > 0
        beta_sig = bc.get('p_value', 1.0) < 0.05

        if beta_pos and beta_sig:
            conclusao = "✓ H1 SUPORTADA (AB-GMM): β > 0 e significativo — Beta(t-1) eleva NE(t)"
        elif beta_pos and not beta_sig:
            conclusao = "◐ H1 PARCIAL (AB-GMM): β > 0, porém não significativo"
        else:
            conclusao = "✗ H1 NÃO SUPORTADA (AB-GMM): β não positivo ou não significativo"

        # Reconstruir reg_table como DataFrame para adicionar_aba_arellano_bond
        reg_table = pd.DataFrame([
            {
                'variable':    var,
                'coefficient': info['coef'],
                'std_err':     info['std_err'],
                'z_value':     info['z'],
                'p_value':     info['p_value'],
                'sig':         info['sig'],
            }
            for var, info in coef_dict.items()
        ])

        print(f"   β_beta(t-1) = {bc.get('coef', float('nan')):.4f}  "
              f"p = {bc.get('p_value', float('nan')):.4f}  {bc.get('sig', '')}")
        if hansen_info:
            print(f"   Hansen: χ²({hansen_info['df']}) = {hansen_info['stat']:.3f}  "
                  f"p = {hansen_info['p_value']:.3f}")
        for lag, ar in sorted(ar_tests.items()):
            print(f"   AR({lag}): z = {ar['z']:.3f}  p = {ar['p_value']:.3f}")
        print(f"   {conclusao}")

        return {
            'n_obs':      n_obs,
            'n_firms':    n_firms,
            'n_periods':  n_periods,
            'formula':    formula,
            'reg_table':  reg_table,
            'coeficientes': coef_dict,
            'hansen':     hansen_info,
            'ar_tests':   ar_tests,
            'ar2_valido': ar2_ok,
            'conclusao':  conclusao,
            'h1_suportada': beta_pos and beta_sig,
        }

    except Exception as e:
        import traceback
        print(f"   ❌ Erro AB GMM: {e}")
        traceback.print_exc()
        return {'erro': str(e)}


# ============================================================================
# COLETA DE DADOS CONTÁBEIS DAS DFPs
# ============================================================================

def baixar_dfp_cvm(ano: int) -> Optional[Path]:
    """Baixa arquivo DFP da CVM."""
    url = BASE_URL_DFP.format(ano=ano)
    destino = DFP_DIR / f"dfp_cia_aberta_{ano}.zip"
    
    if baixar_arquivo(url, destino, f"DFP {ano}"):
        return destino
    return None


def extrair_dados_contabeis_dfp(ano: int) -> pd.DataFrame:
    """
    Extrai dados contábeis das DFPs da CVM.
    
    Dados extraídos:
    - Ativo Circulante
    - Ativo Imobilizado
    - Ativo Total
    - Passivo Circulante
    - Passivo Não Circulante
    - Patrimônio Líquido
    - Lucro Líquido
    """
    print(f"   📊 Extraindo DFP {ano}...", end=" ", flush=True)
    
    arquivo_zip = DFP_DIR / f"dfp_cia_aberta_{ano}.zip"
    
    if not arquivo_zip.exists():
        print("❌ Arquivo não encontrado")
        return pd.DataFrame()
    
    try:       
        with zipfile.ZipFile(arquivo_zip, 'r') as zip_ref:
            # Função auxiliar para ler consolidado OU individual se consolidado não tiver a empresa
            def ler_csv_com_fallback_individual(tipo_arquivo):
                """Lê arquivo consolidado e complementa com individual para empresas faltantes"""
                try:
                    # Ler consolidado
                    with zip_ref.open(f'dfp_cia_aberta_{tipo_arquivo}_con_{ano}.csv') as f:
                        df_con = pd.read_csv(f, encoding='latin-1', sep=';', decimal=',')
                    cnpjs_con = set(df_con['CNPJ_CIA'].str.replace(r'\D', '', regex=True).unique())
                except:
                    df_con = pd.DataFrame()
                    cnpjs_con = set()
                
                try:
                    # Ler individual
                    with zip_ref.open(f'dfp_cia_aberta_{tipo_arquivo}_ind_{ano}.csv') as f:
                        df_ind = pd.read_csv(f, encoding='latin-1', sep=';', decimal=',')
                    # Filtrar apenas empresas que NÃO estão no consolidado
                    df_ind['cnpj_limpo'] = df_ind['CNPJ_CIA'].str.replace(r'\D', '', regex=True)
                    df_ind_faltantes = df_ind[~df_ind['cnpj_limpo'].isin(cnpjs_con)]
                    df_ind_faltantes = df_ind_faltantes.drop(columns=['cnpj_limpo'])
                except:
                    df_ind_faltantes = pd.DataFrame()
                
                # Combinar: consolidado + individual (apenas faltantes)
                if not df_con.empty and not df_ind_faltantes.empty:
                    return pd.concat([df_con, df_ind_faltantes], ignore_index=True)
                elif not df_con.empty:
                    return df_con
                elif not df_ind_faltantes.empty:
                    return df_ind_faltantes
                else:
                    return pd.DataFrame()
            
            # Balanço Patrimonial Ativo (BPA) - Consolidado + Individual (faltantes)
            df_bpa = ler_csv_com_fallback_individual('BPA')
            
            # Balanço Patrimonial Passivo (BPP) - Consolidado + Individual (faltantes)
            df_bpp = ler_csv_com_fallback_individual('BPP')
            
            # Demonstração do Resultado (DRE) - Consolidado + Individual (faltantes)
            df_dre = ler_csv_com_fallback_individual('DRE')
        
        # Processar dados
        registros = []
        
        # Função auxiliar para extrair valor por código ou descrição
        def get_valor_conta(df_empresa, codigos, descricoes):
            def to_float(series):
                """Converte série para float, tratando strings com vírgula/ponto."""
                try:
                    num = pd.to_numeric(series, errors='coerce')
                    if num.isna().all() and series.dtype == object:
                        # Tenta remover pontos de milhar e trocar vírgula decimal
                        num = pd.to_numeric(
                            series.astype(str).str.replace('.', '', regex=False)
                                             .str.replace(',', '.', regex=False),
                            errors='coerce'
                        )
                    return float(num.sum())
                except Exception:
                    return 0.0

            # Tentar por código exato (mais robusto)
            if 'CD_CONTA' in df_empresa.columns:
                for codigo in codigos:
                    subset = df_empresa[df_empresa['CD_CONTA'] == codigo]['VL_CONTA']
                    val = to_float(subset)
                    if val != 0: return val

            # Fallback: Tentar por descrição (menos robusto)
            for desc in descricoes:
                subset = df_empresa[
                    df_empresa['DS_CONTA'].str.contains(desc, case=False, na=False)
                ]['VL_CONTA']
                val = to_float(subset)
                if val != 0: return val

            return 0.0
        
        # Função específica para PL que busca por descrição exata primeiro
        def get_patrimonio_liquido(df_empresa):
            # Primeiro: buscar por descrição exata "Patrimônio Líquido"
            if 'DS_CONTA' in df_empresa.columns:
                pl_exato = df_empresa[df_empresa['DS_CONTA'].str.strip() == 'Patrimônio Líquido']
                if not pl_exato.empty:
                    return float(pd.to_numeric(pl_exato['VL_CONTA'], errors='coerce').sum())

            # Segundo: tentar conta 2.03 (empresas não-financeiras)
            if 'CD_CONTA' in df_empresa.columns:
                # Verificar se 2.03 é realmente PL (não provisões)
                conta_203 = df_empresa[df_empresa['CD_CONTA'] == '2.03']
                if not conta_203.empty:
                    if conta_203['DS_CONTA'].iloc[0].strip() == 'Patrimônio Líquido':
                        return float(pd.to_numeric(conta_203['VL_CONTA'], errors='coerce').sum())

                # Tentar conta 2.07 (instituições financeiras - padrão IFRS)
                conta_207 = df_empresa[df_empresa['CD_CONTA'] == '2.07']
                if not conta_207.empty:
                    desc_207 = conta_207['DS_CONTA'].iloc[0].strip()
                    if 'Patrimônio' in desc_207:
                        return float(pd.to_numeric(conta_207['VL_CONTA'], errors='coerce').sum())

                # Tentar conta 2.08 (algumas instituições financeiras consolidadas)
                conta_208 = df_empresa[df_empresa['CD_CONTA'] == '2.08']
                if not conta_208.empty:
                    desc_208 = conta_208['DS_CONTA'].iloc[0].strip()
                    if 'Patrimônio' in desc_208:
                        return float(pd.to_numeric(conta_208['VL_CONTA'], errors='coerce').sum())

            # Fallback: buscar por descrição contendo "Patrimônio Líquido"
            pl_parcial = df_empresa[df_empresa['DS_CONTA'].str.contains('Patrimônio Líquido', case=False, na=False)]
            if not pl_parcial.empty:
                return float(pd.to_numeric(pl_parcial['VL_CONTA'], errors='coerce').sum())

            return 0.0

        def forcar_vl_conta_numerico(df):
            """Converte VL_CONTA para float independentemente do dtype original."""
            if df.empty or 'VL_CONTA' not in df.columns:
                return df
            col = df['VL_CONTA']
            if col.dtype == object:
                # Tenta direto
                num = pd.to_numeric(col, errors='coerce')
                if num.isna().mean() > 0.5:
                    # Muitos NaN → provavelmente usa ponto como milhar e vírgula como decimal
                    num = pd.to_numeric(
                        col.astype(str).str.replace('.', '', regex=False)
                                       .str.replace(',', '.', regex=False),
                        errors='coerce'
                    )
                df = df.copy()
                df['VL_CONTA'] = num
            return df

        if not df_bpa.empty:
            # Garantir que VL_CONTA é numérico (dados CVM usam ponto/vírgula como separador)
            df_bpa = forcar_vl_conta_numerico(df_bpa)
            
            # Filtrar apenas dados consolidados do último exercício
            df_bpa_filtrado = df_bpa[
                (df_bpa['ORDEM_EXERC'] == 'ÚLTIMO') & 
                (df_bpa['DT_FIM_EXERC'].astype(str).str.contains(str(ano)))
            ]
            
            for cnpj in df_bpa_filtrado['CNPJ_CIA'].unique():
                dados_empresa = df_bpa_filtrado[df_bpa_filtrado['CNPJ_CIA'] == cnpj]
                
                # Extrair contas específicas usando códigos CVM padrão e fallback para descrição
                ativo_circulante = get_valor_conta(dados_empresa, ['1.01'], ['Ativo Circulante'])
                ativo_imobilizado = get_valor_conta(dados_empresa, ['1.02.03', '1.02.02'], ['Imobilizado'])
                ativo_total = get_valor_conta(dados_empresa, ['1'], ['Ativo Total'])
                
                if ativo_total > 0:
                    # Obter nome da empresa para matching futuro
                    denom_cia = dados_empresa['DENOM_CIA'].iloc[0] if not dados_empresa.empty and 'DENOM_CIA' in dados_empresa.columns else ""
                    
                    registros.append({
                        'cnpj': cnpj,
                        'denom_cia': denom_cia,
                        'ano': ano,
                        'ativo_circulante': ativo_circulante,
                        'ativo_imobilizado': ativo_imobilizado,
                        'ativo_total': ativo_total
                    })
        
        # Processar passivo
        if not df_bpp.empty:
            df_bpp = forcar_vl_conta_numerico(df_bpp)

            df_bpp_filtrado = df_bpp[
                (df_bpp['ORDEM_EXERC'] == 'ÚLTIMO') & 
                (df_bpp['DT_FIM_EXERC'].astype(str).str.contains(str(ano)))
            ]
            
            for i, reg in enumerate(registros):
                dados_empresa = df_bpp_filtrado[df_bpp_filtrado['CNPJ_CIA'] == reg['cnpj']]
                
                registros[i]['passivo_circulante'] = get_valor_conta(dados_empresa, ['2.01'], ['Passivo Circulante'])
                registros[i]['passivo_nao_circulante'] = get_valor_conta(dados_empresa, ['2.02'], ['Passivo Não Circulante'])
                # PL: Usar função específica que trata empresas financeiras e não-financeiras
                registros[i]['patrimonio_liquido'] = get_patrimonio_liquido(dados_empresa)
        
        # Processar DRE
        if not df_dre.empty:
            df_dre = forcar_vl_conta_numerico(df_dre)

            df_dre_filtrado = df_dre[
                (df_dre['ORDEM_EXERC'] == 'ÚLTIMO') & 
                (df_dre['DT_FIM_EXERC'].astype(str).str.contains(str(ano)))
            ]
            
            for i, reg in enumerate(registros):
                dados_empresa = df_dre_filtrado[df_dre_filtrado['CNPJ_CIA'] == reg['cnpj']]
                
                registros[i]['lucro_liquido'] = get_valor_conta(dados_empresa, ['3.11', '3.09'], ['Lucro/Prejuízo', 'Lucro Líquido'])
        
        # Processar Composição de Capital (quantidade de ações para cálculo do MB)
        with zipfile.ZipFile(arquivo_zip, 'r') as zip_ref:
            try:
                with zip_ref.open(f'dfp_cia_aberta_composicao_capital_{ano}.csv') as f:
                    df_capital = pd.read_csv(f, encoding='latin-1', sep=';')
                    
                    for i, reg in enumerate(registros):
                        dados_empresa = df_capital[df_capital['CNPJ_CIA'] == reg['cnpj']]
                        
                        if not dados_empresa.empty:
                            # Quantidade total de ações = Capital Integralizado - Tesouraria
                            qt_total = dados_empresa['QT_ACAO_TOTAL_CAP_INTEGR'].iloc[0]
                            qt_tesouraria = dados_empresa['QT_ACAO_TOTAL_TESOURO'].iloc[0]
                            registros[i]['qt_acoes_circulacao'] = qt_total - qt_tesouraria
                        else:
                            registros[i]['qt_acoes_circulacao'] = np.nan
            except Exception as e:
                # Se não encontrar arquivo de composição de capital, preencher com NaN
                for i in range(len(registros)):
                    registros[i]['qt_acoes_circulacao'] = np.nan
        
        df_resultado = pd.DataFrame(registros)
        print(f"✓ ({len(df_resultado)} empresas)")
        return df_resultado
        
    except Exception as e:
        print(f"❌ Erro: {e}")
        return pd.DataFrame()


def mapear_cnpj_para_ticker(df_contabil: pd.DataFrame, df_cotahist: pd.DataFrame = None) -> pd.DataFrame:
    """
    Mapeia CNPJ para Ticker
    """
    print("   🔍 Mapeando CNPJ para Ticker...")
    
    # 1. Dicionário Hardcoded (Principais empresas do IBRA)
    cnpj_ticker_map = {
        "12528708000107": ["AERI3"], # AERIS IND. E COM. DE EQUIP. PARA GER. DE ENG. S.A.
        "21240146000184": ["AGXY3"], # AGROGALAXY PARTICIPAÇÕES S.A. - EM RECUPERAÇÃO JUDICIAL
        "42771949000135": ["AALR3"], # ALLIANÇA SAÚDE E PARTICIPAÇÕES S.A.
        "20247322000147": ["ALLD3"], # ALLIED TECNOLOGIA S.A.
        "05878397000132": ["ALOS3", "ALSO3"], # ALLOS S.A.
        "61079117000105": ["ALPA4"], # ALPARGATAS S.A.
        "11721921000160": ["APER3"], # ALPER CONSULTORIA E CORRETORA DE SEGUROS S.A.
        "08364948000138": ["ALUP11"], # ALUPAR INVESTIMENTO S/A
        "07526557000100": ["ABEV3"], # AMBEV S.A.
        "12648266000124": ["AMBP3"], # AMBIPAR PARTICIPAÇÕES E EMPREENDIMENTOS S.A.
        "00776574000156": ["AMER3"], # AMERICANAS S.A. - EM RECUPERAÇÃO JUDICIAL
        "09288252000132": ["ANIM3"], # ANIMA HOLDING S.A.
        "75315333000109": ["CRFB3"], # ATACADÃO S.A.
        "07857093000114": ["AURA33"], # AURA MINERALS INC.
        "28594234000123": ["AURE3"], # AUREN ENERGIA S.A.
        "09305994000129": ["AZUL4"], # AZUL S.A.
        "16590234000176": ["AZZA3", "ARZZ3", "SOMA3"], # AZZAS 2154 S.A.
        "09346601000125": ["B3SA3"], # B3 S.A. - BRASIL, BOLSA, BALCÃO
        "61186680000174": ["BMGB4"], # BANCO BMG S/A
        "28127603000178": ["BEES3", "BEES4"], # BANESTES S.A. - BCO EST ESPIRITO SANTO
        "17344597000194": ["BBSE3"], # BB SEGURIDADE PARTICIPAÇÕES S.A.
        "28195667000106": ["ABCB4"], # BCO ABC BRASIL S.A.
        "60746948000112": ["BBDC3", "BBDC4"], # BCO BRADESCO S.A.
        "00000000000191": ["BBAS3"], # BCO BRASIL S.A.
        "30306294000145": ["BPAC11"], # BCO BTG PACTUAL S.A.
        "92702067000196": ["BRSR6"], # BCO ESTADO DO RIO GRANDE DO SUL S.A.
        "59285411000113": ["BPAN4"], # BCO PAN S.A.
        "62144175000120": ["PINE4"], # BCO PINE S.A
        "90400888000142": ["SANB11"], # BCO SANTANDER (BRASIL) S.A.
        "09042817000105": ["BMOB3"], # BEMOBI MOBILE TECH S.A.
        "58430828000160": ["BLAU3"], # BLAU FARMACÊUTICA S.A.
        "10807374000177": ["SOJA3"], # BOA SAFRA SEMENTES S.A.
        "03847461000192": ["BRAP4"], # BRADESPAR S.A.
        "07628528000159": ["AGRO3"], # BRASILAGRO - CIA BRAS DE PROP AGRICOLAS
        "42150391000170": ["BRKM5"], # BRASKEM S.A.
        "12091809000155": ["BRAV3", "RRRP3"], # BRAVA ENERGIA S.A.
        "00000208000100": ["BSLI3", "BSLI4"], # BRB BANCO DE BRASILIA S.A.
        "10739356000103": ["BRBI11"], # BRBI BR PARTNERS S.A
        "01838723000127": ["BRFS3"], # BRF S.A.
        "19796586000170": ["BRIT3"], # BRISANET PARTICIPAÇÕES S.A.
        "45242914000105": ["CEAB3"], # C&A MODAS S.A.
        "22543331000100": ["CXSE3"], # CAIXA SEGURIDADE PARTICIPAÇÕES S.A.
        "61088894000108": ["CAMB3"], # CAMBUCI S.A.
        "64904295000103": ["CAML3"], # CAMIL ALIMENTOS S.A.
        "00001180000126": ["ELET3", "ELET6"], # CENTRAIS ELET BRAS S.A. - ELETROBRAS
        "83878892000155": ["CELE3"], # CENTRAIS ELET DE SANTA CATARINA S.A.
        "60933603000178": ["CESP6"], # CESP - CIA ENERGETICA DE SAO PAULO
        "47508411000156": ["PCAR3"], # CIA BRASILEIRA DE DISTRIBUICAO
        "17155730000164": ["CMIG3", "CMIG4"], # CIA ENERGETICA DE MINAS GERAIS - CEMIG
        "15141799000103": ["FESA4"], # CIA FERRO LIGAS DA BAHIA - FERBASA
        "76483817000120": ["CPLE3", "CPLE6", "CPLE5"], # CIA PARANAENSE DE ENERGIA - COPEL
        "43776517000180": ["SBSP3"], # CIA SANEAMENTO BASICO EST SAO PAULO
        "17281106000103": ["CSMG3"], # CIA SANEAMENTO DE MINAS GERAIS-COPASA MG
        "33042730000104": ["CSNA3"], # CIA SIDERURGICA NACIONAL
        "01027058000191": ["CIEL3"], # CIELO S.A. -  INSTITUIÇÃO DE PAGAMENTO
        "03802115000198": ["CLSA3"], # CLEAR SALE S.A.
        "02800026000140": ["COGN3"], # COGNA EDUCAÇÃO S.A.
        "61409892000173": ["CBAV3"], # COMPANHIA BRASILEIRA DE ALUMÍNIO
        "10215988000160": ["LCAM3"], # COMPANHIA DE LOCAÇÃO DAS AMÉRICAS
        "71476527000135": ["TEND3"], # CONSTRUTORA TENDA S.A.
        "50746577000115": ["CSAN3"], # COSAN S.A.
        "02429144000193": ["CPFE3"], # CPFL ENERGIA S.A.
        "62984091000102": ["CSED3"], # CRUZEIRO DO SUL EDUCACIONAL S.A.
        "08902291000115": ["CMIN3"], # CSN MINERAÇÃO S.A.
        "08797760000183": ["CURY3"], # CURY CONSTRUTORA E INCORPORADORA S.A.
        "10760260000119": ["CVCB3"], # CVC BRASIL OPERADORA E AGÊNCIA DE VIAGENS S.A.
        "73178600000118": ["CYRE3"], # CYRELA BRAZIL REALTY S.A.EMPREEND E PART
        "12108897000150": ["DMVF3"], # D1000 VAREJO FARMA PARTICIPAÇÕES S.A.
        "08170849000115": ["DESK3"], # DESKTOP S.A.
        "97837181000147": ["DXCO3"], # DEXCO S.A.
        "61486650000183": ["DASA3"], # DIAGNOSTICOS DA AMERICA S.A.
        "92665611000177": ["PNVL3"], # DIMED S.A. DISTRIBUIDORA DE MEDICAMENTOS
        "16614075000100": ["DIRR3"], # DIRECIONAL ENGENHARIA S.A.
        "04149454000180": ["ECOR3"], # ECORODOVIAS INFRAESTRUTURA E LOGÍSTICA S.A.
        "03983431000103": ["ENBR3"], # EDP - ENERGIAS DO BRASIL S.A.
        "09347516000181": ["ELMD3"], # ELETROMIDIA S.A.
        "07689002000189": ["EMBR3"], # EMBRAER S.A.
        "06626253000151": ["PGMN3"], # EMPREENDIMENTOS PAGUE MENOS S.A.
        "11669021000110": ["ENAT3"], # ENAUTA PARTICIPAÇÕES S.A.
        "00864214000106": ["ENGI11"], # ENERGISA S.A.
        "04423567000121": ["ENEV3"], # ENEVA S.A
        "02474103000119": ["EGIE3"], # ENGIE BRASIL ENERGIA S.A.
        "16922038000151": ["ENJU3"], # ENJOEI S.A.
        "03220438000173": ["EQTL3"], # EQUATORIAL S.A.
        "61092037000181": ["ETER3"], # ETERNIT S.A.
        "56643018000166": ["EUCA4"], # EUCATEX S.A. INDUSTRIA E COMERCIO
        "43470988000165": ["EVEN3"], # EVEN CONSTRUTORA E INCORPORADORA S.A.
        "08312229000173": ["EZTC3"], # EZ TEC EMPREEND. E PARTICIPACOES S.A.
        "60840055000131": ["FLRY3"], # FLEURY S.A.
        "88610126000129": ["FRAS3"], # FRAS-LE S.A.
        "01545826000107": ["GFSA3"], # GAFISA S.A.
        "33611500000119": ["GGBR4", "GOAU4"], # GERDAU S.A.
        "06164253000187": ["GOLL4"], # GOL LINHAS AEREAS INTELIGENTES S.A.
        "09229201000130": ["GGPS3"], # GPS PARTICIPAÇÕES E EMPREENDIMENTOS S.A.
        "89850341000160": ["GRND3"], # GRENDENE S.A.
        "33041260065290": ["BHIA3", "VIIA3", "VVAR3"], # GRUPO CASAS BAHIA S.A.
        "10285590000108": ["SOMA3"], # GRUPO DE MODA SOMA S.A.
        "24990777000109": ["GMAT3"], # GRUPO MATEUS S.A.
        "13217485000111": ["SBFG3"], # GRUPO SBF S.A.
        "08402943000152": ["GUAR3"], # GUARARAPES CONFECCOES S.A.
        "05197443000138": ["HAPV3"], # HAPVIDA PARTICIPAÇÕES E INVESTIMENTOS S.A.
        "12648327000153": ["HBSA3"], # HIDROVIAS DO BRASIL S.A.
        "02932074000191": ["HYPE3"], # HYPERA S.A.
        "60543816000193": ["IGTI11"], # IGUATEMI S.A.
        "82901000000127": ["INTB3"], # INTELBRAS S.A. IND. DE TELECOMUNICAÇÃO ELETRÔNICA BRASILEIRA
        "42737954000121": ["INBR32"], # INTER & CO, INC.
        "17314329000120": ["MEAL3"], # INTERNATIONAL MEAL COMPANY ALIMENTACAO S.A.
        "61156113000175": ["MYPK3"], # IOCHPE MAXION S.A.
        "92791243000103": ["RANI3"], # IRANI PAPEL E EMBALAGEM S.A.
        "33376989000191": ["IRBR3"], # IRB - BRASIL RESSEGUROS S.A.
        "02998611000104": ["TRPL4"], # ISA ENERGIA BRASIL
        "60872504000123": ["ITUB3", "ITUB4"], # ITAU UNIBANCO HOLDING S.A.
        "61532644000115": ["ITSA4"], # ITAÚSA S.A.
        "14998371000119": ["JMCD3"], # J. MACEDO S.A.
        "02635522000195": ["JALL3"], # JALLES MACHADO S.A.
        "02916265000160": ["JBSS3"], # JBS S.A.
        "08294224000165": ["JHSF3"], # JHSF PARTICIPACOES S.A.
        "52548435000179": ["JSLG3"], # JSL S.A.
        "91983056000169": ["KEPL3"], # KEPLER WEBER S.A.
        "89637490000145": ["KLBN11"], # KLABIN S.A.
        "13270520000166": ["KRSA3"], # KORA SAÚDE PARTICIPAÇÕES S.A.
        "26462693000128": ["LAVV3"], # LAVVI EMPREENDIMENTOS IMOBILIÁRIOS S.A.
        "03378521000175": ["LIGT3"], # LIGHT S.A. - EM RECUPERAÇÃO JUDICIAL
        "16670085000155": ["RENT3"], # LOCALIZA RENT A CAR S.A.
        "09041168000110": ["LOGG3"], # LOG COMMERCIAL PROPERTIES E PARTICIPAÇÕES
        "42278291000124": ["LOGN3"], # LOG-IN LOGISTICA INTERMODAL S.A.
        "96418264021802": ["LJQQ3"], # LOJAS QUERO QUERO S.A.
        "92754738000162": ["LREN3"], # LOJAS RENNER S.A.
        "89463822000112": ["LUPA3"], # LUPATECH S.A
        "02351877000152": ["LWSA3"], # LWSA S/A
        "07206816000115": ["MDIA3"], # M.DIAS BRANCO S.A. IND COM DE ALIMENTOS
        "47960950000121": ["MGLU3"], # MAGAZINE LUIZA S.A.
        "60476884000187": ["LEVE3"], # MAHLE METAL LEVE S.A.
        "88611835000129": ["POMO4"], # MARCOPOLO S.A.
        "03853896000140": ["MRFG3"], # MARFRIG GLOBAL FOODS S.A.
        "61189288000189": ["AMAR3"], # MARISA LOJAS S.A.
        "12181987000177": ["MELK3"], # MELNICK DESENVOLVIMENTO IMOBILIÁRIO S.A.
        "92690783000109": ["GOAU4"], # METALURGICA GERDAU S.A.
        "27093558000115": ["MILS3"], # MILLS LOCAÇÃO, SERVIÇOS E LOGÍSTICA S.A.
        "67620377000114": ["BEEF3"], # MINERVA S.A.
        "07882930000165": ["MTRE3"], # MITRE REALTY EMPREENDIMENTOS E PARTICIPAÇÕES S.A.
        "12049631000184": ["MDNE3"], # MOURA DUBEUX ENGENHARIA S/A
        "21314559000166": ["MOVI3"], # MOVIDA PARTICIPACOES SA
        "08343492000120": ["MRVE3"], # MRV ENGENHARIA E PARTICIPACOES S.A.
        "07816890000153": ["MULT3"], # MULTIPLAN - EMPREEND IMOBILIARIOS S.A.
        "14110585000107": ["CASH3"], # MÉLIUZ S.A.
        "32785497000197": ["NTCO3"], # NATURA &CO HOLDING S.A.
        "01083200000118": ["NEOE3"], # NEOENERGIA S.A.
        "10139870000108": ["NGRD3"], # NEOGRID PARTICIPAÇÕES S.A.
        "58119199000151": ["ODPV3"], # ODONTOPREV S.A.
        "76535764000143": ["OIBR3", "OIBR4"], # OI S.A. - EM RECUPERAÇÃO JUDICIAL
        "12104241000402": ["ONCO3"], # ONCOCLÍNICAS DO BRASIL SERVIÇOS MÉDICOS S.A.
        "11421994000136": ["ORVR3"], # ORIZON VALORIZAÇÃO DE RESÍDUOS S.A.
        "02365069000144": ["PDTC3"], # PADTEC HOLDING S.A.
        "60398369000479": ["PMAM3"], # PARANAPANEMA S.A. - EM RECUPERAÇÃO JUDICIAL
        "18328118000109": ["PETZ3"], # PET CENTER COMÉRCIO E PARTICIPAÇÕES S.A.
        "33000167000101": ["PETR3", "PETR4"], # PETROLEO BRASILEIRO S.A. PETROBRAS
        "03342704000130": ["RECV3"], # PETRORECÔNCAVO S.A.
        "24230275000180": ["PLPL3"], # PLANO & PLANO DESENVOLVIMENTO IMOBILIÁRIO S.A.
        "02149205000169": ["PSSA3"], # PORTO SEGURO S.A.
        "81243735000148": ["POSI3"], # POSITIVO TECNOLOGIA S.A.
        "18593815000197": ["PRNR3"], # PRINER SERVIÇOS INDUSTRIAIS S.A.
        "10629105000168": ["PRIO3"], # PRIO S.A.
        "11992680000193": ["QUAL3"], # QUALICORP CONSULTORIA E CORRETORA DE SEGUROS S.A.
        "61585865000151": ["RADL3"], # RAIA DROGASIL S.A.
        "89086144000116": ["RAPT4"], # RANDONCORP S.A.
        "33453598000123": ["RAIZ4"], # RAÍZEN S.A.
        "91333666000117": ["RCSL3", "RCSL4"], # RECRUSUL S.A.
        "06047087000139": ["RDOR3"], # REDE D'OR SÃO LUIZ S.A.
        "56720428000163": ["ROMI3"], # ROMI S.A.
        "61065751000180": ["RSID3"], # ROSSI RESIDENCIAL S.A. - EM RECUPERAÇÃO JUDICIAL
        "02387241000160": ["RAIL3"], # RUMO S.A.
        "02762121000104": ["STBP3"], # SANTOS BRASIL PARTICIPACOES S.A.
        "29780061000109": ["SCAR3"], # SAO CARLOS EMPREEND E PARTICIPACOES S.A.
        "51466860000156": ["SMTO3"], # SAO MARTINHO S.A.
        "06347409000165": ["SBFG3"], # SBF COMÉRCIO DE PRODUTOS ESPORTIVOS S.A.
        "84693183000168": ["SHUL4"], # SCHULZ S.A.
        "01599101000193": ["SEQL3"], # SEQUOIA LOGÍSTICA E TRANSPORTES S.A.
        "04986320000113": ["SEER3"], # SER EDUCACIONAL S.A.
        "42500384000151": ["SRNA3"], # SERENA ENERGIA S.A.
        "07415333000120": ["SIMH3"], # SIMPAR S.A.
        "89096457000155": ["SLCE3"], # SLC AGRICOLA S.A.
        "07594978000178": ["SMFT3"], # SMARTFIT ESCOLA DE GINÁSTICA E DANÇA S.A.
        "16404287000155": ["SUZB3"], # SUZANO S.A.
        "08801621000186": ["SYNE3"], # SYN PROP & TECH S.A.
        "92781335000102": ["TASA4"], # TAURUS ARMAS S.A.
        "26345998000150": ["TRAD3"], # TC S.A.
        "09295063000197": ["TECN3"], # TECHNOS S.A.
        "08065557000112": ["TCSA3"], # TECNISA S.A.
        "02351144000118": ["TGMA3"], # TEGMA GESTAO LOGISTICA S.A.
        "30213493000109": ["TEGA3"], # TEGRA INCORPORADORA S.A.
        "02558157000162": ["VIVT3"], # TELEFÔNICA BRASIL S.A
        "02421421000111": ["TIMS3"], # TIM S.A.
        "53113791000122": ["TOTS3"], # TOTVS S.A.
        "59418806000147": ["TFCO4"], # TRACK & FIELD CO S.A.
        "07859971000130": ["TAEE11"], # TRANSMISSORA ALIANÇA DE ENERGIA ELÉTRICA S.A.
        "08811643000127": ["TRIS3"], # TRISUL S.A.
        "94813102000170": ["TTEN3"], # TRÊS TENTOS AGROINDUSTRIAL S/A
        "84683374000149": ["TUPY3"], # TUPY S.A.
        "33256439000139": ["UGPA3"], # ULTRAPAR PARTICIPACOES S.A.
        "90441460000148": ["UCAS3"], # UNICASA INDÚSTRIA DE MÓVEIS S.A.
        "02255187000108": ["FIQE3"], # UNIFIQUE TELECOMUNICAÇÕES S.A.
        "33958695000178": ["UNIP6"], # UNIPAR CARBOCLORO S.A.
        "60894730000105": ["USIM5"], # USINAS SID DE MINAS GERAIS S.A.-USIMINAS
        "33592510000154": ["VALE3"], # VALE S.A.
        "33113309000147": ["VLID3"], # VALID SOLUÇÕES S.A.
        "23373000000132": ["VAMO3"], # VAMOS LOCAÇÃO DE CAMINHÕES, MÁQUINAS E EQUIPAMENTOS S.A.
        "34274233000102": ["VBBR3"], # VIBRA ENERGIA S/A
        "45365558000109": ["VITT3"], # VITTIA S.A.
        "33839910000111": ["VIVA3"], # VIVARA PARTICIPAÇÕES S.A.
        "67571414000141": ["VIVR3"], # VIVER INCORPORADORA E CONSTRUTORA S.A.
        "50926955000142": ["VULC3"], # VULCABRAS S.A.
        "84429695000111": ["WEGE3"], # WEG S.A.
        "33130691000105": ["PORT3"], # WILSON SONS S.A.
        "42278473000103": ["WIZC3"], # WIZ CO PARTICIPAÇÕES E CORRETAGEM DE SEGUROS S.A.
        "08807432000110": ["YDUQ3"], # YDUQS PARTICIPACOES S.A.
        "13574594000196": ["ZAMP3"], # ZAMP SA
        "13574594000196": ["ARML3"], # ARMAC LOCAÇÃO, LOGÍSTICA E SERVIÇOS S.A. (CNPJ ZAMP? Não, vou corrigir)
        # === Empresas adicionadas para completar mapeamento ===
        "06057223000171": ["ASAI3"], # SENDAS DISTRIBUIDORA S.A. (ASSAÍ)
        "76484013000145": ["SAPR11", "SAPR3", "SAPR4"], # CIA SANEAMENTO DO PARANA - SANEPAR
        "45453214000151": ["VVEO3"], # PROFARMA DISTRIB PROD FARMACEUTICOS S.A. (VIVEO)
    }
    
    # Normalizar CNPJ no dataframe (remover pontuação)
    df_contabil['cnpj_limpo'] = df_contabil['cnpj'].str.replace(r'\D', '', regex=True)
    
    # Criar DataFrame de mapeamento (explodindo duplicatas)
    map_data = []
    for cnpj, tickers in cnpj_ticker_map.items():
        for ticker in tickers:
            map_data.append({'cnpj_limpo': cnpj, 'ticker': ticker})
    
    df_map = pd.DataFrame(map_data)
    
    # Merge df_contabil com df_map
    df_mapeado_direto = pd.merge(df_contabil, df_map, on='cnpj_limpo', how='left')
    
    # Separar mapeados e não mapeados
    df_mapped = df_mapeado_direto.dropna(subset=['ticker']).copy()
    df_unmapped = df_mapeado_direto[df_mapeado_direto['ticker'].isna()].copy()
    
    # 2. Fuzzy Matching (se df_cotahist disponível)
    if not df_unmapped.empty and df_cotahist is not None and 'nome_resumido' in df_cotahist.columns:
        # Criar mapa de nomes do COTAHIST
        mapa_nomes_cotahist = df_cotahist[['ticker', 'nome_resumido']].drop_duplicates().set_index('nome_resumido')['ticker'].to_dict()
        nomes_cotahist = list(mapa_nomes_cotahist.keys())
        
        print(f"   ⚠️ Tentando matching fuzzy para {len(df_unmapped)} empresas restantes...")
        
        registros_fuzzy = []
        indices_para_remover = []
        
        for idx, row in df_unmapped.iterrows():
            nome_cvm = row['denom_cia']
            if not nome_cvm: continue
            
            # Tentar encontrar melhor match
            matches = difflib.get_close_matches(nome_cvm, nomes_cotahist, n=1, cutoff=0.6)
            
            if matches:
                match = matches[0]
                ticker_match = mapa_nomes_cotahist[match]
                
                # Atualizar ticker
                df_unmapped.at[idx, 'ticker'] = ticker_match
    
    # Recombinar
    df_mapeado = pd.concat([df_mapped, df_unmapped], ignore_index=True)
    
    # Filtrar apenas empresas com Ticker identificado (ignorar as que não estão no IBRA/Mapa)
    registros_antes = len(df_mapeado)
    df_mapeado = df_mapeado.dropna(subset=['ticker']).copy()
    removidos = registros_antes - len(df_mapeado)
    
    if removidos > 0:
        print(f"   ℹ️  {removidos} empresas ignoradas (não mapeadas para tickers do IBRA).")

    print(f"   ✓ Mapeados: {len(df_mapeado)} registros de {len(df_contabil)} originais")
    
    return df_mapeado


# ============================================================================
# DADOS QUALITATIVOS (NOVAS VARIÁVEIS)
# ============================================================================

def gerar_template_dados_qualitativos(df_betas: pd.DataFrame, arquivo_saida: str = "dados_qualitativos_template.xlsx"):
    """
    Gera um template Excel para preenchimento manual de dados qualitativos.
    Colunas: ticker, ano, DS, AGE, GOV, COMAUD, DJSI, FIN_P, MB
    """
    path_saida = Path(arquivo_saida)
    if path_saida.exists():
        return # Não sobrescrever se já existir

    print(f"   📝 Gerando template de dados qualitativos: {arquivo_saida}...", end=" ", flush=True)
    
    # Criar DataFrame base com Ticker e Ano dos betas calculados
    df_base = df_betas[['ticker', 'ano']].drop_duplicates().sort_values(['ticker', 'ano'])
    
    # Adicionar colunas vazias
    colunas_extras = ['DS', 'AGE', 'GOV', 'COMAUD', 'DJSI', 'FIN_P', 'MB']
    for col in colunas_extras:
        df_base[col] = np.nan
        
    # Salvar Excel
    try:
        df_base.to_excel(path_saida, index=False)
        print("✓")
        print(f"      ⚠️  Preencha este arquivo com os dados faltantes e salve como 'dados_qualitativos.xlsx'")
    except Exception as e:
        print(f"❌ Erro: {e}")

def carregar_dados_qualitativos(arquivo: Path) -> pd.DataFrame:
    """Carrega o arquivo de dados qualitativos preenchido pelo usuário."""
    if not arquivo.exists():
        return pd.DataFrame()
        
    print(f"   📖 Carregando dados qualitativos: {arquivo.name}...", end=" ", flush=True)
    try:
        df = pd.read_excel(arquivo)
        # Garantir colunas chave
        if 'ticker' not in df.columns or 'ano' not in df.columns:
            print("❌ Erro: Colunas 'ticker' e 'ano' obrigatórias.")
            return pd.DataFrame()
            
        print(f"✓ ({len(df)} registros)")
        return df
    except Exception as e:
        print(f"❌ Erro: {e}")
        return pd.DataFrame()


# ============================================================================
# CÁLCULO DE VARIÁVEIS FINANCEIRAS
# ============================================================================

def calcular_variaveis_financeiras(df_betas: pd.DataFrame, df_contabil: pd.DataFrame, df_cotahist: pd.DataFrame, df_retornos: pd.DataFrame, df_ne: pd.DataFrame = None, df_qualitativo: pd.DataFrame = None) -> pd.DataFrame:
    """
    Calcula variáveis financeiras combinando dados de mercado (Beta) e contábeis (DFP).
    """
    print("\n📊 CALCULANDO VARIÁVEIS FINANCEIRAS")
    print("-" * 50)
    
    # Merge OUTER para manter todos os registros (com ou sem Beta, com ou sem Contábil)
    df_completo = pd.merge(df_betas, df_contabil, on=['ticker', 'ano'], how='outer')
    
    # Filtrar apenas ações do IBRA (remover empresas mapeadas que não estão no escopo)
    df_completo = df_completo[df_completo['ticker'].isin(ACOES_IBRA)]
    
    resultados = []
    
    # Otimização: Criar índices para busca rápida
    if not df_retornos.empty:
        df_retornos_idx = df_retornos.set_index(['ticker', 'ano'])
    else:
        df_retornos_idx = pd.DataFrame()
        
    if not df_cotahist.empty:
        # Criar coluna ano para indexação
        df_cotahist_temp = df_cotahist.copy()
        df_cotahist_temp['ano'] = df_cotahist_temp['data'].dt.year
        # Agrupar por ticker/ano para calcular volume médio
        vol_medio = df_cotahist_temp.groupby(['ticker', 'ano'])['volume'].mean()
        
        # Calcular preço de fechamento no último dia do ano (para cálculo do MB)
        # Ordenar por data e pegar o último preço de cada ticker/ano
        preco_fim_ano = df_cotahist_temp.sort_values('data').groupby(['ticker', 'ano'])['preco_fechamento'].last()
    else:
        vol_medio = pd.Series()
        preco_fim_ano = pd.Series()
        
    # Indexar NE para busca rápida
    ne_map = {}
    if df_ne is not None and not df_ne.empty:
        ne_map = df_ne.set_index(['ticker', 'ano'])['ne_percentual'].to_dict()

    # Indexar Dados Qualitativos
    qual_map = {}
    if df_qualitativo is not None and not df_qualitativo.empty:
        qual_map = df_qualitativo.set_index(['ticker', 'ano']).to_dict('index')

    for _, row in df_completo.iterrows():
        ticker = row['ticker']
        ano = row['ano']
        beta = row['beta']
        
        # Inicializar variáveis
        liq = np.nan
        vol = np.nan
        ne_val = np.nan
        
        # Variáveis qualitativas
        ds = np.nan
        age = np.nan
        gov = np.nan
        comaud = np.nan
        djsi = np.nan
        fin_p = np.nan
        mb = np.nan
        
        # Buscar NE (Nível de Evidenciação)
        if (ticker, ano) in ne_map:
            ne_val = ne_map[(ticker, ano)]
            
        # Buscar Dados Qualitativos
        if (ticker, ano) in qual_map:
            q_data = qual_map[(ticker, ano)]
            ds = q_data.get('DS', np.nan)
            age = q_data.get('AGE', np.nan)
            gov = q_data.get('GOV', np.nan)
            comaud = q_data.get('COMAUD', np.nan)
            djsi = q_data.get('DJSI', np.nan)
            fin_p = q_data.get('FIN_P', np.nan)
            mb = q_data.get('MB', np.nan)
        
        # Calcular variáveis de mercado se Ticker for válido
        if pd.notna(ticker) and not str(ticker).startswith("SEM_TICKER"):
            # VOL
            try:
                dados_ticker = df_retornos[(df_retornos['ticker'] == ticker) & (df_retornos['ano'] == ano)]
                if not dados_ticker.empty:
                    vol = dados_ticker['retorno'].std()
            except:
                pass
                
            # LIQ
            try:
                if (ticker, ano) in vol_medio.index:
                    liq = vol_medio.loc[(ticker, ano)]
            except:
                pass
        
        # Variáveis contábeis (já presentes no row devido ao merge)
        ativo_total = row.get('ativo_total', np.nan)
        passivo_total = row.get('passivo_circulante', 0) + row.get('passivo_nao_circulante', 0)
        lucro_liquido = row.get('lucro_liquido', np.nan)
        ativo_circulante = row.get('ativo_circulante', np.nan)
        passivo_circulante = row.get('passivo_circulante', np.nan)
        patrimonio_liquido = row.get('patrimonio_liquido', np.nan)
        ativo_imobilizado = row.get('ativo_imobilizado', np.nan)
        qt_acoes_circulacao = row.get('qt_acoes_circulacao', np.nan)
        
        # Calcular Market-to-Book (MB) = Valor de Mercado / Patrimônio Líquido
        # Valor de Mercado = Preço de Fechamento × Quantidade de Ações em Circulação
        valor_mercado = np.nan
        mb_calculado = np.nan
        
        if pd.notna(ticker) and not str(ticker).startswith("SEM_TICKER"):
            try:
                if (ticker, ano) in preco_fim_ano.index:
                    preco = preco_fim_ano.loc[(ticker, ano)]
                    if pd.notna(qt_acoes_circulacao) and qt_acoes_circulacao > 0 and pd.notna(patrimonio_liquido) and patrimonio_liquido > 0:
                        # Valor de mercado em milhares (para compatibilidade com PL que está em milhares)
                        valor_mercado = preco * qt_acoes_circulacao / 1000
                        mb_calculado = valor_mercado / patrimonio_liquido
                        
                        # CORREÇÃO DE ESCALA: Alguns arquivos da CVM reportam ações em milhares
                        # Se MB < 0.01, provavelmente qt_acoes está em milhares e precisa ser multiplicado por 1000
                        if mb_calculado < 0.01:
                            # Tentar corrigir multiplicando por 1000
                            mb_corrigido = mb_calculado * 1000
                            # Validar se valor corrigido está em range razoável (0.05 a 100)
                            if 0.05 <= mb_corrigido <= 100:
                                mb_calculado = mb_corrigido
                                valor_mercado = valor_mercado * 1000
            except:
                pass
        
        # Determinar Motivo da Falha (se houver dados faltantes)
        motivo = row.get('motivo_falha', None) # Pode vir do mapeamento
        
        if pd.isna(motivo):
            if str(ticker).startswith("SEM_TICKER"):
                 motivo = f"Empresa não mapeada (CNPJ: {row.get('cnpj_limpo', 'N/A')})"
            elif pd.isna(ativo_total) and pd.notna(beta):
                 motivo = "Sem dados contábeis (DFP não processada ou CNPJ não encontrado)"
            elif pd.isna(beta) and pd.notna(ativo_total):
                 motivo = "Sem dados de mercado (Cotações não encontradas ou liquidez insuficiente)"
        
        # Calcular variáveis
        registro = {
            'ticker': ticker,
            'ano': ano,
            'beta': beta,
            'LIQ': liq,
            'VOL': vol,
            'SIZE': np.log(ativo_total) if pd.notna(ativo_total) and ativo_total > 0 else np.nan,
            'LEV': passivo_total / ativo_total if pd.notna(ativo_total) and ativo_total > 0 else np.nan,
            'ROA': lucro_liquido / ativo_total if pd.notna(ativo_total) and ativo_total > 0 else np.nan,
            'LC': ativo_circulante / passivo_circulante if pd.notna(passivo_circulante) and passivo_circulante > 0 else np.nan,
            'CT': passivo_total / patrimonio_liquido if pd.notna(patrimonio_liquido) and patrimonio_liquido > 0 else np.nan,
            'IMOB': ativo_imobilizado / ativo_total if pd.notna(ativo_total) and ativo_total > 0 else np.nan,
            'NE': ne_val, # Nível de Evidenciação
            'DS': ds,     # Disclosure Score
            'motivo_falha': motivo,
            
            # Variáveis qualitativas
            'GOV': gov,
            'COMAUD': comaud,
            'DJSI': djsi,
            'AGE': age,
            'FIN_P': fin_p,
            # MB: Usar calculado (preço × ações / PL) ou qualitativo se não disponível
            'MB': mb_calculado if pd.notna(mb_calculado) else mb,
            'valor_mercado': valor_mercado,  # Adicionar valor de mercado para referência
            'patrimonio_liquido_raw': patrimonio_liquido,  # PL bruto para referência
        }
        
        resultados.append(registro)
    
    df_variaveis = pd.DataFrame(resultados)
    print(f"   ✓ Variáveis calculadas: {len(df_variaveis)} observações")

    # Adicionar beta defasado (Beta do ano anterior) como variável extra
    df_beta_lag = df_betas[['ticker', 'ano', 'beta']].copy()
    df_beta_lag['ano'] = df_beta_lag['ano'] + 1   # Beta 2019 → disponível em 2020
    df_beta_lag = df_beta_lag.rename(columns={'beta': 'beta_lag1'})
    df_variaveis = pd.merge(df_variaveis, df_beta_lag, on=['ticker', 'ano'], how='left')
    n_lag = df_variaveis['beta_lag1'].notna().sum()
    print(f"   ✓ Beta defasado (t-1) adicionado: {n_lag} observações com beta_lag1")

    return df_variaveis


# ============================================================================
# REGRESSÃO MÚLTIPLA
# ============================================================================

def executar_regressao_multipla(df_variaveis: pd.DataFrame) -> dict:
    """
    Executa regressão múltipla: BETA ~ variáveis independentes
    """
    print("\n📈 EXECUTANDO REGRESSÃO MÚLTIPLA")
    print("-" * 50)
    
    # Adicionado NE (Nível de Evidenciação) e variáveis externas
    variaveis_independentes = [
        'SIZE', 'LIQ', 'VOL', 'LEV', 'ROA', 'LC', 'CT', 'IMOB', 
        'NE', 'DS', 'AGE', 'GOV', 'COMAUD', 'DJSI', 'FIN_P', 'MB'
    ]
    
    # Preparar dados
    vars_para_remover = []
    for var in variaveis_independentes:
        if var not in df_variaveis.columns:
            vars_para_remover.append(var)
        elif df_variaveis[var].notna().sum() < 30:
            print(f"   ⚠️ Variável {var} com poucos dados ({df_variaveis[var].notna().sum()}), removendo da regressão")
            vars_para_remover.append(var)
            
    for var in vars_para_remover:
        if var in variaveis_independentes:
            variaveis_independentes.remove(var)
            
    if not variaveis_independentes:
        print("   ❌ Nenhuma variável independente válida encontrada.")
        return {'erro': 'Sem variáveis'}

    print(f"   ℹ️  Variáveis incluídas no modelo: {', '.join(variaveis_independentes)}")
            
    df_reg = df_variaveis[['beta'] + variaveis_independentes].dropna()
    
    if len(df_reg) < 30:
        print(f"   ⚠️ Dados insuficientes para regressão: {len(df_reg)} observações")
        return {'erro': 'Dados insuficientes'}
    
    print(f"   ✓ Observações válidas: {len(df_reg)}")
    
    # Variável dependente e independentes
    y = df_reg['beta']
    X = df_reg[variaveis_independentes]
    
    # Adicionar constante
    X = sm.add_constant(X)
    
    # Executar regressão OLS
    try:
        modelo = sm.OLS(y, X).fit()
        
        print(f"\n   📊 Resultados da Regressão:")
        print(f"      R²: {modelo.rsquared:.4f}")
        print(f"      R² Ajustado: {modelo.rsquared_adj:.4f}")
        print(f"      F-statistic: {modelo.fvalue:.4f} (p-valor: {modelo.f_pvalue:.4f})")
        print(f"      Observações: {modelo.nobs}")
        
        print(f"\n   📊 Coeficientes:")
        for var in ['const'] + variaveis_independentes:
            if var in modelo.params.index:
                coef = modelo.params[var]
                pval = modelo.pvalues[var]
                sig = "***" if pval < 0.01 else ("**" if pval < 0.05 else ("*" if pval < 0.10 else ""))
                print(f"      {var:8s}: {coef:8.4f} (p={pval:.4f}) {sig}")
        
        # VIF (Multicolinearidade)
        print(f"\n   📊 VIF (Variance Inflation Factor):")
        vif_data = pd.DataFrame()
        vif_data["Variável"] = X.columns[1:]  # Excluir constante
        vif_data["VIF"] = [variance_inflation_factor(X.values, i) for i in range(1, len(X.columns))]
        
        for _, row_vif in vif_data.iterrows():
            vif_val = row_vif['VIF']
            alerta = " ⚠️ ALTO" if vif_val > 10 else ""
            print(f"      {row_vif['Variável']:8s}: {vif_val:.2f}{alerta}")
        
        resultados = {
            'modelo': modelo,
            'r_squared': modelo.rsquared,
            'r_squared_adj': modelo.rsquared_adj,
            'f_statistic': modelo.fvalue,
            'f_pvalue': modelo.f_pvalue,
            'n_obs': modelo.nobs,
            'coeficientes': modelo.params.to_dict(),
            'pvalues': modelo.pvalues.to_dict(),
            'vif': vif_data.to_dict('records'),
            'summary': modelo.summary()
        }
        
        return resultados
        
    except Exception as e:
        print(f"   ❌ Erro na regressão: {e}")
        return {'erro': str(e)}


# ============================================================================
# GERAÇÃO DE RELATÓRIOS EXCEL
# ============================================================================

def criar_estilos():
    """Cria dicionário com estilos para o Excel """
    estilos = {
        'titulo': {
            'fill': PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid"),
            'font': Font(name='Calibri', size=14, bold=True, color="FFFFFF"),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        },
        'header': {
            'fill': PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid"),
            'font': Font(name='Calibri', size=11, bold=True, color="FFFFFF"),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        },
        'subheader': {
            'fill': PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid"),
            'font': Font(name='Calibri', size=10, bold=True),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        },
        'dado_par': {
            'fill': PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"),
            'font': Font(name='Calibri', size=10),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        },
        'dado_impar': {
            'fill': PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid"),
            'font': Font(name='Calibri', size=10),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        },
        'ticker': {
            'fill': PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
            'font': Font(name='Calibri', size=10, bold=True),
            'alignment': Alignment(horizontal='left', vertical='center'),
            'border': Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        },
        'beta_alto': {
            'fill': PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid"),
            'font': Font(name='Calibri', size=10),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        },
        'beta_baixo': {
            'fill': PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),
            'font': Font(name='Calibri', size=10),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        },
        'media': {
            'fill': PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
            'font': Font(name='Calibri', size=10, bold=True),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        },
        'estatistica_label': {
            'fill': PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid"),
            'font': Font(name='Calibri', size=10),
            'alignment': Alignment(horizontal='left', vertical='center'),
            'border': Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        },
        'estatistica_valor': {
            'fill': PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"),
            'font': Font(name='Calibri', size=10, bold=True),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
        }
    }
    return estilos


def aplicar_estilo(cell, estilo):
    """Aplica um estilo a uma célula."""
    cell.fill = estilo['fill']
    cell.font = estilo['font']
    cell.alignment = estilo['alignment']
    cell.border = estilo['border']


def get_estilo_beta(beta_valor, estilos):
    """Retorna o estilo apropriado baseado no valor do beta."""
    if pd.isna(beta_valor):
        return estilos['dado_par']
    elif beta_valor > 1.5:
        return estilos['beta_alto']
    elif beta_valor < 0.8:
        return estilos['beta_baixo']
    else:
        return estilos['dado_par']


# ============================================================================
# FUNÇÕES AUXILIARES PARA RELATÓRIO
# ============================================================================

def analisar_correlacao_ne_beta(df_betas: pd.DataFrame, df_ne: pd.DataFrame) -> dict:
    """
    Analisa a correlação entre NE (Nível de Evidenciação) e Beta.
    """
    print("\n📈 ANÁLISE DE CORRELAÇÃO: NE x BETA")
    print("-" * 50)
    
    # Merge dos dados de beta com NE
    df_merged = pd.merge(
        df_betas[['ticker', 'ano', 'beta']],
        df_ne[['ticker', 'ano', 'ne_percentual', 'ne_total_qtd', 'ne_total_pos']],
        on=['ticker', 'ano'],
        how='inner'
    )
    
    if df_merged.empty:
        print("   ⚠️ Nenhum dado em comum entre NE e Beta")
        return {'erro': 'Sem dados para correlação'}
    
    print(f"   ✓ Dados pareados: {len(df_merged)} observações")
    
    resultados = {
        'n_observacoes': len(df_merged),
        'n_acoes': df_merged['ticker'].nunique(),
        'anos': sorted(df_merged['ano'].unique()),
        'df_merged': df_merged
    }
    
    # Estatísticas descritivas
    resultados['estatisticas'] = {
        'ne_mean': df_merged['ne_percentual'].mean(),
        'ne_median': df_merged['ne_percentual'].median(),
        'ne_std': df_merged['ne_percentual'].std(),
        'ne_min': df_merged['ne_percentual'].min(),
        'ne_max': df_merged['ne_percentual'].max(),
        'beta_mean': df_merged['beta'].mean(),
        'beta_median': df_merged['beta'].median(),
        'beta_std': df_merged['beta'].std(),
        'beta_min': df_merged['beta'].min(),
        'beta_max': df_merged['beta'].max()
    }
    
    # Correlação de Pearson (geral)
    corr_pearson, p_pearson = stats.pearsonr(df_merged['ne_percentual'], df_merged['beta'])
    
    # Correlação de Spearman (geral)
    corr_spearman, p_spearman = stats.spearmanr(df_merged['ne_percentual'], df_merged['beta'])
    
    resultados['correlacao_geral'] = {
        'pearson_r': corr_pearson,
        'pearson_p': p_pearson,
        'spearman_r': corr_spearman,
        'spearman_p': p_spearman
    }
    
    # Regressão Linear: Beta = α + β₁*NE + ε
    slope, intercept, r_value, p_value, std_err = stats.linregress(
        df_merged['ne_percentual'], df_merged['beta']
    )
    
    resultados['regressao'] = {
        'intercept': intercept,
        'slope': slope,
        'r_squared': r_value**2,
        'p_value': p_value,
        'std_err': std_err
    }
    
    # Correlação por ano
    resultados['correlacao_por_ano'] = {}
    for ano in sorted(df_merged['ano'].unique()):
        df_ano = df_merged[df_merged['ano'] == ano]
        if len(df_ano) >= 5:
            corr_ano, p_ano = stats.pearsonr(df_ano['ne_percentual'], df_ano['beta'])
            resultados['correlacao_por_ano'][ano] = {
                'pearson_r': corr_ano,
                'pearson_p': p_ano,
                'n': len(df_ano)
            }
    
    # Teste da hipótese H1
    if corr_pearson < 0 and p_pearson < 0.05:
        conclusao = "✓ H1 SUPORTADA: Correlação negativa e significativa"
        h1_suportada = True
    elif corr_pearson < 0 and p_pearson >= 0.05:
        conclusao = "◐ H1 PARCIAL: Correlação negativa, mas não significativa"
        h1_suportada = False
    elif corr_pearson >= 0:
        conclusao = "✗ H1 NÃO SUPORTADA: Correlação não-negativa"
        h1_suportada = False
    else:
        conclusao = "? Inconclusivo"
        h1_suportada = False
        
    resultados['h1'] = {
        'suportada': h1_suportada,
        'conclusao': conclusao,
        'significancia': p_pearson < 0.05
    }
    
    return resultados


def adicionar_aba_ne_beta(wb, df_merged: pd.DataFrame, resultados: dict, estilos: dict):
    """Adiciona a aba NE x Beta ao relatório Excel."""
    ws = wb.create_sheet(title="NE x Beta")
    row = 1
    
    # Título
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws.cell(row, 1)
    cell.value = "ANÁLISE: NÍVEL DE EVIDENCIAÇÃO (NE) x BETA"
    aplicar_estilo(cell, estilos['titulo'])
    row += 2
    
    # Hipótese
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws.cell(row, 1)
    cell.value = "H1: Quanto maior é o nível de disclosure, menor é o risco (beta)"
    cell.font = Font(name='Calibri', size=11, italic=True)
    row += 2
    
    # Estatísticas
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws.cell(row, 1)
    cell.value = "ESTATÍSTICAS DESCRITIVAS"
    aplicar_estilo(cell, estilos['subheader'])
    row += 1
    
    headers = ['Variável', 'Média', 'Mediana', 'Desvio', 'Mínimo', 'Máximo']
    for col, val in enumerate(headers, 1):
        cell = ws.cell(row, col)
        cell.value = val
        aplicar_estilo(cell, estilos['header'])
    row += 1
    
    stats = resultados['estatisticas']
    
    # NE
    cell = ws.cell(row, 1)
    cell.value = "NE (%)"
    aplicar_estilo(cell, estilos['estatistica_label'])
    vals_ne = [stats['ne_mean'], stats['ne_median'], stats['ne_std'], stats['ne_min'], stats['ne_max']]
    for col, val in enumerate(vals_ne, 2):
        cell = ws.cell(row, col)
        cell.value = f"{val:.2f}%"
        aplicar_estilo(cell, estilos['estatistica_valor'])
    row += 1
    
    # Beta
    cell = ws.cell(row, 1)
    cell.value = "Beta"
    aplicar_estilo(cell, estilos['estatistica_label'])
    vals_beta = [stats['beta_mean'], stats['beta_median'], stats['beta_std'], stats['beta_min'], stats['beta_max']]
    for col, val in enumerate(vals_beta, 2):
        cell = ws.cell(row, col)
        cell.value = f"{val:.4f}"
        aplicar_estilo(cell, estilos['estatistica_valor'])
    row += 2
    
    # Correlações
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws.cell(row, 1)
    cell.value = "CORRELAÇÕES"
    aplicar_estilo(cell, estilos['subheader'])
    row += 1
    
    headers = ['Método', 'Coeficiente', 'p-valor', 'Significativo?', '', '']
    for col, val in enumerate(headers, 1):
        cell = ws.cell(row, col)
        cell.value = val
        aplicar_estilo(cell, estilos['header'])
    row += 1
    
    corr = resultados['correlacao_geral']
    
    # Pearson
    cell = ws.cell(row, 1)
    cell.value = "Pearson (r)"
    aplicar_estilo(cell, estilos['estatistica_label'])
    ws.cell(row, 2).value = f"{corr['pearson_r']:.4f}"
    ws.cell(row, 3).value = f"{corr['pearson_p']:.4f}"
    ws.cell(row, 4).value = "Sim" if corr['pearson_p'] < 0.05 else "Não"
    row += 1
    
    # Spearman
    cell = ws.cell(row, 1)
    cell.value = "Spearman (ρ)"
    aplicar_estilo(cell, estilos['estatistica_label'])
    ws.cell(row, 2).value = f"{corr['spearman_r']:.4f}"
    ws.cell(row, 3).value = f"{corr['spearman_p']:.4f}"
    ws.cell(row, 4).value = "Sim" if corr['spearman_p'] < 0.05 else "Não"
    row += 2
    
    # Seção: Regressão Linear
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws.cell(row, 1)
    cell.value = "REGRESSÃO LINEAR: Beta = α + β₁×NE + ε"
    aplicar_estilo(cell, estilos['subheader'])
    row += 1
    
    reg = resultados['regressao']
    regressao_dados = [
        ("Intercepto (α)", f"{reg['intercept']:.4f}"),
        ("Coeficiente NE (β₁)", f"{reg['slope']:.6f}"),
        ("R² (Coef. Determinação)", f"{reg['r_squared']:.4f}"),
        ("p-valor", f"{reg['p_value']:.4f}"),
        ("Erro Padrão", f"{reg['std_err']:.6f}"),
    ]
    
    for label, valor in regressao_dados:
        cell = ws.cell(row, 1)
        cell.value = label
        aplicar_estilo(cell, estilos['estatistica_label'])
        
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
        cell = ws.cell(row, 2)
        cell.value = valor
        aplicar_estilo(cell, estilos['estatistica_valor'])
        row += 1
    
    row += 1
    
    # Seção: Correlação por Ano
    if resultados.get('correlacao_por_ano'):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        cell = ws.cell(row, 1)
        cell.value = "CORRELAÇÃO POR ANO"
        aplicar_estilo(cell, estilos['subheader'])
        row += 1
        
        headers_ano = ['Ano', 'Pearson (r)', 'p-valor', 'N', 'Significativo?', '']
        for col_idx, header in enumerate(headers_ano, 1):
            cell = ws.cell(row, col_idx)
            cell.value = header
            aplicar_estilo(cell, estilos['header'])
        row += 1
        
        for ano, dados in sorted(resultados['correlacao_por_ano'].items()):
            cell = ws.cell(row, 1)
            cell.value = ano
            aplicar_estilo(cell, estilos['estatistica_label'])
            
            cell = ws.cell(row, 2)
            cell.value = f"{dados['pearson_r']:.4f}"
            aplicar_estilo(cell, estilos['estatistica_valor'])
            
            cell = ws.cell(row, 3)
            cell.value = f"{dados['pearson_p']:.4f}"
            aplicar_estilo(cell, estilos['estatistica_valor'])
            
            cell = ws.cell(row, 4)
            cell.value = dados['n']
            aplicar_estilo(cell, estilos['estatistica_valor'])
            
            cell = ws.cell(row, 5)
            cell.value = "Sim" if dados['pearson_p'] < 0.05 else "Não"
            cell.font = Font(name='Calibri', size=10, bold=True,
                             color="006400" if dados['pearson_p'] < 0.05 else "8B0000")
            row += 1
        
        row += 1
    
    # Conclusão
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws.cell(row, 1)
    cell.value = resultados['h1']['conclusao']
    cell.font = Font(name='Calibri', size=12, bold=True, 
                     color="006400" if resultados['h1']['suportada'] else "8B0000")
    
    # Ajustar larguras
    for col in range(1, 7):
        ws.column_dimensions[get_column_letter(col)].width = 15


def _removida_adicionar_aba_dados_pareados(wb, df_merged: pd.DataFrame, estilos: dict):
    """Adiciona aba com dados pareados NE-Beta."""
    ws = wb.create_sheet(title="Dados NE-Beta")
    row = 1
    
    # Título
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws.cell(row, 1)
    cell.value = "DADOS PAREADOS: NE x BETA"
    aplicar_estilo(cell, estilos['titulo'])
    row += 2
    
    headers = ['Ação', 'Ano', 'NE (%)', 'NE Qtd', 'NE Pos', 'Beta']
    for col, val in enumerate(headers, 1):
        cell = ws.cell(row, col)
        cell.value = val
        aplicar_estilo(cell, estilos['header'])
    row += 1
    
    df_sorted = df_merged.sort_values(['ticker', 'ano'])
    
    for idx, linha in df_sorted.iterrows():
        estilo = estilos['dado_par'] if row % 2 == 0 else estilos['dado_impar']
        
        ws.cell(row, 1).value = linha['ticker']
        aplicar_estilo(ws.cell(row, 1), estilos['ticker'])
        
        ws.cell(row, 2).value = linha['ano']
        aplicar_estilo(ws.cell(row, 2), estilo)
        
        ws.cell(row, 3).value = f"{linha['ne_percentual']:.2f}%"
        aplicar_estilo(ws.cell(row, 3), estilo)
        
        ws.cell(row, 4).value = linha.get('ne_total_qtd', '-')
        aplicar_estilo(ws.cell(row, 4), estilo)
        
        ws.cell(row, 5).value = linha.get('ne_total_pos', '-')
        aplicar_estilo(ws.cell(row, 5), estilo)
        
        ws.cell(row, 6).value = round(linha['beta'], 4)
        aplicar_estilo(ws.cell(row, 6), get_estilo_beta(linha['beta'], estilos))
        
        row += 1
        
    for col in range(1, 7):
        ws.column_dimensions[get_column_letter(col)].width = 12


def _removida_adicionar_aba_ne_geral(wb, df_variaveis: pd.DataFrame, estilos: dict):
    """
    Adiciona uma aba com a análise de correlação e regressão simples entre
    NE e TODAS as outras variáveis financeiras.
    """
    print("   📊 Adicionando aba NE x Variáveis...", end=" ", flush=True)
    ws = wb.create_sheet(title="NE x Variáveis")
    row = 1
    
    # Título
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    cell = ws.cell(row, 1)
    cell.value = "ANÁLISE: IMPACTO DO DISCLOSURE (NE) NAS VARIÁVEIS FINANCEIRAS"
    aplicar_estilo(cell, estilos['titulo'])
    row += 2
    
    # Explicação
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    cell = ws.cell(row, 1)
    cell.value = "Regressão Linear Simples: Variável = α + β₁ × NE + ε"
    cell.font = Font(name='Calibri', size=11, italic=True)
    row += 2
    
    # Cabeçalhos
    headers = ['Variável Dependente (Y)', 'Correlação (r)', 'Coeficiente NE (β₁)', 'R²', 'p-valor', 'Significativo?', 'Interpretação']
    for col, val in enumerate(headers, 1):
        cell = ws.cell(row, col)
        cell.value = val
        aplicar_estilo(cell, estilos['header'])
    row += 1
    
    # Lista de variáveis para analisar (excluindo DS e strings)
    vars_analise = ['SIZE', 'LIQ', 'VOL', 'LEV', 'ROA', 'LC', 'CT', 'IMOB']
    
    # Garantir que NE está presente
    if 'NE' not in df_variaveis.columns:
        ws.cell(row, 1).value = "Erro: Variável NE não encontrada."
        return

    for var in vars_analise:
        if var not in df_variaveis.columns: continue
        
        # Preparar dados (remover NaNs)
        df_clean = df_variaveis[['NE', var]].dropna()
        
        if len(df_clean) < 10:
            continue
            
        # Correlação
        corr, _ = stats.pearsonr(df_clean['NE'], df_clean[var])
        
        # Regressão
        slope, intercept, r_value, p_value, std_err = stats.linregress(df_clean['NE'], df_clean[var])
        
        # Estilo
        estilo = estilos['dado_par'] if row % 2 == 0 else estilos['dado_impar']
        
        # Preencher linha
        ws.cell(row, 1).value = var
        aplicar_estilo(ws.cell(row, 1), estilos['ticker'])
        
        ws.cell(row, 2).value = f"{corr:.4f}"
        aplicar_estilo(ws.cell(row, 2), estilo)
        
        ws.cell(row, 3).value = f"{slope:.4f}"
        aplicar_estilo(ws.cell(row, 3), estilo)
        
        ws.cell(row, 4).value = f"{r_value**2:.4f}"
        aplicar_estilo(ws.cell(row, 4), estilo)
        
        ws.cell(row, 5).value = f"{p_value:.4f}"
        aplicar_estilo(ws.cell(row, 5), estilo)
        
        # Significância
        sig = "Sim" if p_value < 0.05 else "Não"
        cell_sig = ws.cell(row, 6)
        cell_sig.value = sig
        aplicar_estilo(cell_sig, estilo)
        cell_sig.font = Font(bold=True, color="006400" if p_value < 0.05 else "8B0000")
        
        # Interpretação
        interp = ""
        if p_value < 0.05:
            if slope > 0: interp = "Positiva (Mais NE = Maior Valor)"
            else: interp = "Negativa (Mais NE = Menor Valor)"
        else:
            interp = "Sem relação estatística"
            
        ws.cell(row, 7).value = interp
        aplicar_estilo(ws.cell(row, 7), estilo)
        
        row += 1
        
    # Ajustar larguras
    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 15
    ws.column_dimensions['C'].width = 18
    ws.column_dimensions['D'].width = 10
    ws.column_dimensions['E'].width = 12
    ws.column_dimensions['F'].width = 12
    ws.column_dimensions['G'].width = 30
    
    print("✓")


def adicionar_aba_beta_defasado(wb, resultados_defasado: dict, estilos: dict):
    """
    Adiciona a aba 'Beta Defasado' com a análise Beta(t-1) × NE(t).
    """
    ws = wb.create_sheet(title="Beta (t-1)")
    row = 1

    # Título
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    cell = ws.cell(row, 1)
    cell.value = "ANÁLISE: BETA (t-1) × NÍVEL DE EVIDENCIAÇÃO (t)"
    aplicar_estilo(cell, estilos['titulo'])
    row += 2

    # Hipótese
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    cell = ws.cell(row, 1)
    cell.value = "H1 (Defasada): Empresas com maior Beta no ano anterior (t-1) têm maior NE no ano corrente (t)"
    cell.font = Font(name='Calibri', size=11, italic=True)
    row += 2

    if resultados_defasado.get('erro'):
        ws.cell(row, 1).value = f"❌ {resultados_defasado['erro']}"
        return

    # Estatísticas descritivas
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    aplicar_estilo(ws.cell(row, 1, "ESTATÍSTICAS DESCRITIVAS"), estilos['subheader'])
    row += 1

    headers = ['Variável', 'N', 'Média', 'Mediana', 'Desvio', 'Mínimo', 'Máximo']
    for col, val in enumerate(headers, 1):
        aplicar_estilo(ws.cell(row, col, val), estilos['header'])
    row += 1

    s = resultados_defasado['estatisticas']
    n = resultados_defasado['n_observacoes']

    for label, vals in [
        ("NE (%)", [n, s['ne_mean'], s['ne_median'], s['ne_std'], s['ne_min'], s['ne_max']]),
        ("Beta (t-1)", [n, s['beta_mean'], s['beta_median'], s['beta_std'], s['beta_min'], s['beta_max']]),
    ]:
        aplicar_estilo(ws.cell(row, 1, label), estilos['estatistica_label'])
        for col, val in enumerate(vals, 2):
            aplicar_estilo(ws.cell(row, col, f"{val:.4f}" if isinstance(val, float) else val), estilos['estatistica_valor'])
        row += 1
    row += 1

    # Correlações
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    aplicar_estilo(ws.cell(row, 1, "CORRELAÇÕES: NE(t) × Beta(t-1)"), estilos['subheader'])
    row += 1

    for col, val in enumerate(['Método', 'Coeficiente', 'p-valor', 'Significativo?', '', '', ''], 1):
        aplicar_estilo(ws.cell(row, col, val), estilos['header'])
    row += 1

    corr = resultados_defasado['correlacao_geral']
    for metodo, r, p in [
        ("Pearson (r)", corr['pearson_r'], corr['pearson_p']),
        ("Spearman (ρ)", corr['spearman_r'], corr['spearman_p']),
    ]:
        aplicar_estilo(ws.cell(row, 1, metodo), estilos['estatistica_label'])
        ws.cell(row, 2, f"{r:.4f}")
        ws.cell(row, 3, f"{p:.4f}")
        cell_sig = ws.cell(row, 4, "Sim" if p < 0.05 else "Não")
        cell_sig.font = Font(bold=True, color="006400" if p < 0.05 else "8B0000")
        row += 1
    row += 1

    # Regressão
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    aplicar_estilo(ws.cell(row, 1, "REGRESSÃO: NE(t) = α + β₁·Beta(t-1) + ε"), estilos['subheader'])
    row += 1

    reg = resultados_defasado['regressao']
    for label, val in [
        ("Intercepto (α)", f"{reg['intercept']:.4f}"),
        ("Coeficiente Beta(t-1) [β₁]", f"{reg['slope']:.6f}"),
        ("R²", f"{reg['r_squared']:.4f}"),
        ("p-valor", f"{reg['p_value']:.4f}"),
        ("Erro Padrão", f"{reg['std_err']:.6f}"),
    ]:
        aplicar_estilo(ws.cell(row, 1, label), estilos['estatistica_label'])
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
        ws.cell(row, 2, val)
        row += 1
    row += 1

    # Correlação por par de anos
    if resultados_defasado.get('correlacao_por_par'):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
        aplicar_estilo(ws.cell(row, 1, "CORRELAÇÃO POR PAR DE ANOS"), estilos['subheader'])
        row += 1

        for col, val in enumerate(['Par', 'Ano Beta (t-1)', 'Ano NE (t)', 'Pearson (r)', 'p-valor', 'N', 'Significativo?'], 1):
            aplicar_estilo(ws.cell(row, col, val), estilos['header'])
        row += 1

        for ano_ne, dados in sorted(resultados_defasado['correlacao_por_par'].items()):
            estilo = estilos['dado_par'] if row % 2 == 0 else estilos['dado_impar']
            for col, val in enumerate([
                f"Beta {dados['ano_beta']} × NE {ano_ne}",
                dados['ano_beta'], ano_ne,
                f"{dados['pearson_r']:.4f}", f"{dados['pearson_p']:.4f}", dados['n'],
                "Sim" if dados['pearson_p'] < 0.05 else "Não"
            ], 1):
                cell = ws.cell(row, col, val)
                aplicar_estilo(cell, estilo)
                if col == 7:
                    cell.font = Font(bold=True, color="006400" if dados['pearson_p'] < 0.05 else "8B0000")
            row += 1
        row += 1

    # Dados pareados
    df_merged = resultados_defasado.get('df_merged')
    if df_merged is not None and not df_merged.empty:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
        aplicar_estilo(ws.cell(row, 1, "DADOS PAREADOS"), estilos['subheader'])
        row += 1

        for col, val in enumerate(['Ticker', 'Ano Beta (t-1)', 'Ano NE (t)', 'Beta(t-1)', 'NE(t) %', 'R²', 'p-val Beta'], 1):
            aplicar_estilo(ws.cell(row, col, val), estilos['header'])
        row += 1

        df_sorted = df_merged.sort_values(['ticker', 'ano_ne'])
        for idx, linha in df_sorted.iterrows():
            estilo = estilos['dado_par'] if row % 2 == 0 else estilos['dado_impar']
            vals = [
                linha['ticker'], linha['ano_beta'], linha['ano_ne'],
                round(linha['beta_lag1'], 4),
                f"{linha['ne_percentual']:.2f}%" if pd.notna(linha.get('ne_percentual')) else '-',
                round(linha.get('r_squared', np.nan), 4) if pd.notna(linha.get('r_squared')) else '-',
                round(linha.get('p_value', np.nan), 4) if pd.notna(linha.get('p_value')) else '-',
            ]
            for col, val in enumerate(vals, 1):
                aplicar_estilo(ws.cell(row, col, val), estilo)
            row += 1

    # Conclusão
    row += 1
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    h1 = resultados_defasado['h1']
    cell = ws.cell(row, 1, h1['conclusao'])
    cell.font = Font(name='Calibri', size=12, bold=True,
                     color="006400" if h1['suportada'] else "8B0000")

    for col in range(1, 8):
        ws.column_dimensions[get_column_letter(col)].width = 18


def adicionar_aba_ne_defasado(wb, resultados_ne_def: dict, estilos: dict):
    """
    Adiciona a aba 'NE (t-1)' com a análise Beta(t) × NE(t-1).
    Modelo: Beta(t) = α + β₁·NE(t-1) + ε
    """
    ws = wb.create_sheet(title="NE (t-1)")
    row = 1

    # Título
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    cell = ws.cell(row, 1)
    cell.value = "ANÁLISE: NÍVEL DE EVIDENCIAÇÃO (t-1) × BETA (t)"
    aplicar_estilo(cell, estilos['titulo'])
    row += 2

    # Hipótese
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    cell = ws.cell(row, 1)
    cell.value = "H1 (NE Defasada): Empresas com maior NE no ano anterior (t-1) têm menor Beta no ano corrente (t)"
    cell.font = Font(name='Calibri', size=11, italic=True)
    row += 2

    if resultados_ne_def.get('erro'):
        ws.cell(row, 1).value = f"❌ {resultados_ne_def['erro']}"
        return

    # Estatísticas descritivas
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    aplicar_estilo(ws.cell(row, 1, "ESTATÍSTICAS DESCRITIVAS"), estilos['subheader'])
    row += 1

    headers = ['Variável', 'N', 'Média', 'Mediana', 'Desvio', 'Mínimo', 'Máximo']
    for col, val in enumerate(headers, 1):
        aplicar_estilo(ws.cell(row, col, val), estilos['header'])
    row += 1

    s = resultados_ne_def['estatisticas']
    n = resultados_ne_def['n_observacoes']

    for label, vals in [
        ("NE (t-1) (%)", [n, s['ne_mean'], s['ne_median'], s['ne_std'], s['ne_min'], s['ne_max']]),
        ("Beta (t)",     [n, s['beta_mean'], s['beta_median'], s['beta_std'], s['beta_min'], s['beta_max']]),
    ]:
        aplicar_estilo(ws.cell(row, 1, label), estilos['estatistica_label'])
        for col, val in enumerate(vals, 2):
            aplicar_estilo(ws.cell(row, col, f"{val:.4f}" if isinstance(val, float) else val), estilos['estatistica_valor'])
        row += 1
    row += 1

    # Correlações
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    aplicar_estilo(ws.cell(row, 1, "CORRELAÇÕES: NE(t-1) × Beta(t)"), estilos['subheader'])
    row += 1

    for col, val in enumerate(['Método', 'Coeficiente', 'p-valor', 'Significativo?', '', '', ''], 1):
        aplicar_estilo(ws.cell(row, col, val), estilos['header'])
    row += 1

    corr = resultados_ne_def['correlacao_geral']
    for metodo, r, p in [
        ("Pearson (r)", corr['pearson_r'], corr['pearson_p']),
        ("Spearman (ρ)", corr['spearman_r'], corr['spearman_p']),
    ]:
        aplicar_estilo(ws.cell(row, 1, metodo), estilos['estatistica_label'])
        ws.cell(row, 2, f"{r:.4f}")
        ws.cell(row, 3, f"{p:.4f}")
        cell_sig = ws.cell(row, 4, "Sim" if p < 0.05 else "Não")
        cell_sig.font = Font(bold=True, color="006400" if p < 0.05 else "8B0000")
        row += 1
    row += 1

    # Regressão simples
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    aplicar_estilo(ws.cell(row, 1, "REGRESSÃO: Beta(t) = α + β₁·NE(t-1) + ε"), estilos['subheader'])
    row += 1

    reg = resultados_ne_def['regressao']
    for label, val in [
        ("Intercepto (α)",        f"{reg['intercept']:.4f}"),
        ("Coeficiente NE(t-1) [β₁]", f"{reg['slope']:.6f}"),
        ("R²",                    f"{reg['r_squared']:.4f}"),
        ("p-valor",               f"{reg['p_value']:.4f}"),
        ("Erro Padrão",           f"{reg['std_err']:.6f}"),
    ]:
        aplicar_estilo(ws.cell(row, 1, label), estilos['estatistica_label'])
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
        ws.cell(row, 2, val)
        row += 1
    row += 1

    # Correlação por par de anos
    if resultados_ne_def.get('correlacao_por_par'):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
        aplicar_estilo(ws.cell(row, 1, "CORRELAÇÃO POR PAR DE ANOS"), estilos['subheader'])
        row += 1

        for col, val in enumerate(['Par', 'Ano NE (t-1)', 'Ano Beta (t)', 'Pearson (r)', 'p-valor', 'N', 'Significativo?'], 1):
            aplicar_estilo(ws.cell(row, col, val), estilos['header'])
        row += 1

        for ano_beta, dados in sorted(resultados_ne_def['correlacao_por_par'].items()):
            estilo = estilos['dado_par'] if row % 2 == 0 else estilos['dado_impar']
            for col, val in enumerate([
                f"NE {dados['ano_ne']} × Beta {ano_beta}",
                dados['ano_ne'], ano_beta,
                f"{dados['pearson_r']:.4f}", f"{dados['pearson_p']:.4f}", dados['n'],
                "Sim" if dados['pearson_p'] < 0.05 else "Não"
            ], 1):
                cell = ws.cell(row, col, val)
                aplicar_estilo(cell, estilo)
                if col == 7:
                    cell.font = Font(bold=True, color="006400" if dados['pearson_p'] < 0.05 else "8B0000")
            row += 1
        row += 1

    # Dados pareados
    df_merged = resultados_ne_def.get('df_merged')
    if df_merged is not None and not df_merged.empty:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
        aplicar_estilo(ws.cell(row, 1, "DADOS PAREADOS"), estilos['subheader'])
        row += 1

        for col, val in enumerate(['Ticker', 'Ano NE (t-1)', 'Ano Beta (t)', 'NE(t-1) %', 'Beta(t)', 'R²', 'p-val Beta'], 1):
            aplicar_estilo(ws.cell(row, col, val), estilos['header'])
        row += 1

        df_sorted = df_merged.sort_values(['ticker', 'ano_beta'])
        for idx, linha in df_sorted.iterrows():
            estilo = estilos['dado_par'] if row % 2 == 0 else estilos['dado_impar']
            vals = [
                linha['ticker'], linha['ano_ne'], linha['ano_beta'],
                f"{linha['ne_lag1']:.2f}%" if pd.notna(linha.get('ne_lag1')) else '-',
                round(linha['beta'], 4),
                round(linha.get('r_squared', np.nan), 4) if pd.notna(linha.get('r_squared')) else '-',
                round(linha.get('p_value', np.nan), 4) if pd.notna(linha.get('p_value')) else '-',
            ]
            for col, val in enumerate(vals, 1):
                aplicar_estilo(ws.cell(row, col, val), estilo)
            row += 1

    # Conclusão
    row += 1
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    h1 = resultados_ne_def['h1']
    cell = ws.cell(row, 1, h1['conclusao'])
    cell.font = Font(name='Calibri', size=12, bold=True,
                     color="006400" if h1['suportada'] else "8B0000")

    for col in range(1, 8):
        ws.column_dimensions[get_column_letter(col)].width = 18


def adicionar_aba_arellano_bond(wb, resultados_ab: dict, estilos: dict):
    """
    Adiciona aba 'AB GMM' com resultados do estimador Arellano-Bond dois passos.
    """
    ws = wb.create_sheet(title="AB GMM")
    row = 1

    # Título
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws.cell(row, 1)
    cell.value = "ESTIMADOR ARELLANO-BOND GMM: Beta(t) = α + γ·Beta(t-1) + β·NE(t-1) + FE"
    aplicar_estilo(cell, estilos['titulo'])
    row += 2

    # Hipótese
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws.cell(row, 1)
    cell.value = (
        "H1 (AB-GMM): Empresas com maior NE(t-1) apresentam menor Beta(t), "
        "controlando Beta(t-1) e efeitos fixos individuais"
    )
    cell.font = Font(name='Calibri', size=11, italic=True)
    row += 2

    if resultados_ab.get('erro'):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        ws.cell(row, 1).value = f"❌ Erro: {resultados_ab['erro']}"
        ws.cell(row, 1).font = Font(bold=True, color="8B0000")
        return

    # Informações do modelo
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    aplicar_estilo(ws.cell(row, 1, "INFORMAÇÕES DO MODELO"), estilos['subheader'])
    row += 1

    for label, val in [
        ("Estimador", "AB GMM dois passos (Arellano & Bond, 1991); Windmeijer (2005)"),
        ("Número de observações", resultados_ab.get('n_obs', '-')),
        ("Número de grupos (empresas)", resultados_ab.get('n_firms', '-')),
        ("Número de períodos", resultados_ab.get('n_periods', '-')),
        ("Variável dependente", "Beta — Risco Sistemático"),
        ("Fórmula", resultados_ab.get('formula', '-')),
    ]:
        aplicar_estilo(ws.cell(row, 1, label), estilos['estatistica_label'])
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
        ws.cell(row, 2, val)
        row += 1
    row += 1

    # Tabela de coeficientes
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    aplicar_estilo(ws.cell(row, 1, "COEFICIENTES (erro padrão corrigido Windmeijer)"), estilos['subheader'])
    row += 1

    for col, val in enumerate(['Variável', 'Coeficiente', 'Erro Padrão', 'z', 'p-valor', 'Sig.'], 1):
        aplicar_estilo(ws.cell(row, col, val), estilos['header'])
    row += 1

    labels_var = {
        'L1.beta': 'Beta(t-1) [γ — persistência dinâmica]',
        'ne_lag1': 'NE(t-1)   [β — hipótese H1]',
        '_con':   'Constante [α]',
    }
    coefs = resultados_ab.get('coeficientes', {})
    for var, info in coefs.items():
        estilo = estilos['dado_par'] if row % 2 == 0 else estilos['dado_impar']
        var_label = labels_var.get(var, var)
        aplicar_estilo(ws.cell(row, 1, var_label), estilos['estatistica_label'])
        ws.cell(row, 2, f"{info['coef']:.6f}")
        ws.cell(row, 3, f"{info['std_err']:.6f}")
        ws.cell(row, 4, f"{info['z']:.4f}")
        p = info['p_value']
        cell_p = ws.cell(row, 5, f"{p:.4f}")
        ws.cell(row, 6, info['sig'])
        if p < 0.05:
            cell_p.font = Font(bold=True, color="006400")
        for col in [2, 3, 4, 6]:
            aplicar_estilo(ws.cell(row, col), estilo)
        row += 1
    row += 1

    # Hansen test
    hansen = resultados_ab.get('hansen', {})
    if hansen:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        aplicar_estilo(ws.cell(row, 1, "TESTE DE SOBREIDENTIFICAÇÃO (HANSEN)"), estilos['subheader'])
        row += 1

        for col, val in enumerate(['Teste', 'Estatística', 'Graus lib.', 'p-valor', 'Interpretação', ''], 1):
            aplicar_estilo(ws.cell(row, col, val), estilos['header'])
        row += 1

        h_ok = hansen.get('p_value', 0) >= 0.05
        interp = "Instrumentos válidos (p ≥ 0.05)" if h_ok else "⚠️ Sobreidentificação suspeita"
        for col, val in enumerate([
            f"Hansen χ²({hansen.get('df', '?')})",
            f"{hansen.get('stat', 0):.3f}",
            str(hansen.get('df', '-')),
            f"{hansen.get('p_value', 0):.4f}",
            interp, ''
        ], 1):
            cell = ws.cell(row, col, val)
            if col in [1, 5]:
                cell.font = Font(bold=True, color="006400" if h_ok else "8B0000")
        row += 2

    # AR tests
    ar_tests = resultados_ab.get('ar_tests', {})
    if ar_tests:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        aplicar_estilo(ws.cell(row, 1, "TESTE ARELLANO-BOND PARA AUTOCORRELAÇÃO"), estilos['subheader'])
        row += 1

        for col, val in enumerate(['Teste', 'z', 'p-valor', 'Esperado', 'OK?', ''], 1):
            aplicar_estilo(ws.cell(row, col, val), estilos['header'])
        row += 1

        ar_esperados = {
            1: 'Significativo (p < 0.05)',
            2: 'Não significativo (p ≥ 0.05)',
        }
        for lag, ar in sorted(ar_tests.items()):
            p_ar = ar['p_value']
            ok = (p_ar < 0.05) if lag == 1 else (p_ar >= 0.05)
            ok_txt = "✓" if ok else "⚠️"
            for col, val in enumerate([
                f"AR({lag})", f"{ar['z']:.4f}", f"{p_ar:.4f}",
                ar_esperados.get(lag, ''), ok_txt, ''
            ], 1):
                cell = ws.cell(row, col, val)
                if col == 5:
                    cell.font = Font(bold=True, color="006400" if ok else "8B0000")
            row += 1

        row += 1
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
        ar2_ok = resultados_ab.get('ar2_valido', False)
        nota = (
            "✓ AR(2) não significativo: ausência de autocorrelação de 2ª ordem confirma validade dos instrumentos."
            if ar2_ok else
            "⚠️ AR(2) significativo: possível autocorrelação de 2ª ordem. Verifique a especificação."
        )
        cell = ws.cell(row, 1, nota)
        cell.font = Font(name='Calibri', size=10, italic=True,
                         color="006400" if ar2_ok else "8B0000")
        row += 2

    # Conclusão
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    h1 = resultados_ab.get('h1_suportada', False)
    cell = ws.cell(row, 1, resultados_ab.get('conclusao', ''))
    cell.font = Font(name='Calibri', size=12, bold=True,
                     color="006400" if h1 else "8B0000")

    for col in range(1, 7):
        ws.column_dimensions[get_column_letter(col)].width = 24


def gerar_relatorio_excel_v5(df_betas: pd.DataFrame, df_variaveis: pd.DataFrame,
                              resultados_regressao: dict, nome_arquivo: str, df_ne: pd.DataFrame = None,
                              df_pl_pdf: pd.DataFrame = None, df_beta_defasado: pd.DataFrame = None,
                              df_ne_defasado: pd.DataFrame = None):
    """
    Gera relatório Excel completo
    """
    print(f"\n📊 Gerando relatório Excel V9 (Formato Aprimorado)...")
    
    estilos = criar_estilos()
    wb = openpyxl.Workbook()
    
    # =========================================================================
    # ABA 1: BETAS POR ANO (PIVOT TABLE)
    # =========================================================================
    ws = wb.active
    ws.title = "Betas por Ano"
    
    # Preparar dados pivotados
    anos_disponiveis = sorted(df_betas['ano'].unique())
    pivot = df_betas.pivot_table(
        index='ticker', 
        columns='ano', 
        values='beta',
        aggfunc='first'
    ).round(4)
    
    pivot['Média'] = pivot.mean(axis=1).round(4)
    pivot = pivot.reset_index().sort_values('ticker')
    
    # Título
    row = 1
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(anos_disponiveis) + 2)
    cell = ws.cell(row, 1)
    cell.value = "CÁLCULO DE BETA DAS AÇÕES - B3 (V9)"
    aplicar_estilo(cell, estilos['titulo'])
    
    row += 1
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(anos_disponiveis) + 2)
    cell = ws.cell(row, 1)
    cell.value = f"Período: {min(anos_disponiveis)} a {max(anos_disponiveis)} | Índice: IBRA | Gerado em: {datetime.now().strftime('%d/%m/%Y')}"
    cell.font = Font(name='Calibri', size=10, italic=True)
    cell.alignment = Alignment(horizontal='center')
    
    row += 2
    
    # Cabeçalhos
    headers = ['Ação'] + [f'Beta {ano}' for ano in anos_disponiveis] + ['Média']
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row, col_idx)
        cell.value = header
        aplicar_estilo(cell, estilos['header'])
    
    row += 1
    
    # Dados
    for idx, (_, linha) in enumerate(pivot.iterrows()):
        # Ticker
        cell = ws.cell(row, 1)
        cell.value = linha['ticker']
        aplicar_estilo(cell, estilos['ticker'])
        
        # Betas
        for col_idx, ano in enumerate(anos_disponiveis, 2):
            cell = ws.cell(row, col_idx)
            val = linha.get(ano, np.nan)
            if pd.notna(val):
                cell.value = val
                aplicar_estilo(cell, get_estilo_beta(val, estilos))
            else:
                cell.value = "-"
                aplicar_estilo(cell, estilos['dado_par'] if idx % 2 == 0 else estilos['dado_impar'])
        
        # Média
        cell = ws.cell(row, len(anos_disponiveis) + 2)
        val = linha.get('Média', np.nan)
        cell.value = val if pd.notna(val) else "-"
        aplicar_estilo(cell, estilos['media'])
        
        row += 1
        
    # Ajustar larguras
    ws.column_dimensions['A'].width = 12
    for col in range(2, len(anos_disponiveis) + 3):
        ws.column_dimensions[get_column_letter(col)].width = 12
    
    # =========================================================================
    # ABA 2: ESTATÍSTICAS POR ANO
    # =========================================================================
    ws_stats = wb.create_sheet(title="Estatísticas por Ano")
    
    row = 1
    ws_stats.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(anos_disponiveis) + 1)
    cell = ws_stats.cell(row, 1)
    cell.value = "ESTATÍSTICAS DE BETA POR ANO (IBRA)"
    aplicar_estilo(cell, estilos['titulo'])
    
    row += 2
    
    # Cabeçalhos
    headers_stats = ['Métrica'] + [str(ano) for ano in anos_disponiveis]
    for col_idx, header in enumerate(headers_stats, 1):
        cell = ws_stats.cell(row, col_idx)
        cell.value = header
        aplicar_estilo(cell, estilos['header'])
    
    row += 1
    
    # Calcular estatísticas por ano
    metricas = [
        ('Qtd. Ações', lambda df: df['ticker'].nunique()),
        ('Beta Médio', lambda df: round(df['beta'].mean(), 4)),
        ('Beta Mediano', lambda df: round(df['beta'].median(), 4)),
        ('Desvio Padrão', lambda df: round(df['beta'].std(), 4)),
        ('Beta Mínimo', lambda df: round(df['beta'].min(), 4)),
        ('Beta Máximo', lambda df: round(df['beta'].max(), 4)),
        ('Ações Beta > 1', lambda df: (df['beta'] > 1).sum()),
        ('Ações Beta < 1', lambda df: ((df['beta'] > 0) & (df['beta'] < 1)).sum()),
        ('Ações Beta < 0', lambda df: (df['beta'] < 0).sum()),
    ]
    
    for metrica_nome, metrica_func in metricas:
        cell = ws_stats.cell(row, 1)
        cell.value = metrica_nome
        aplicar_estilo(cell, estilos['estatistica_label'])
        
        for col_idx, ano in enumerate(anos_disponiveis, 2):
            cell = ws_stats.cell(row, col_idx)
            df_ano = df_betas[df_betas['ano'] == ano]
            if not df_ano.empty:
                cell.value = metrica_func(df_ano)
            else:
                cell.value = "-"
            aplicar_estilo(cell, estilos['estatistica_valor'])
        
        row += 1
    
    # Ajustar largura das colunas
    ws_stats.column_dimensions['A'].width = 22
    for col_idx in range(2, len(anos_disponiveis) + 2):
        ws_stats.column_dimensions[get_column_letter(col_idx)].width = 12
        
    # =========================================================================
    # ABA 3: TOP BETAS
    # =========================================================================
    ws_top = wb.create_sheet(title="Top Betas")
    
    row = 1
    ws_top.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    cell = ws_top.cell(row, 1)
    cell.value = "TOP 20 AÇÕES COM MAIOR BETA MÉDIO"
    aplicar_estilo(cell, estilos['titulo'])
    
    row += 2
    
    # Calcular média e ordenar
    media_betas = df_betas.groupby('ticker').agg({
        'beta': ['mean', 'std', 'count']
    }).round(4)
    media_betas.columns = ['Beta Médio', 'Desvio Padrão', 'Anos com Dados']
    media_betas = media_betas.reset_index()
    media_betas = media_betas.sort_values('Beta Médio', ascending=False).head(20)
    
    # Cabeçalhos
    headers_top = ['Ranking', 'Ação', 'Beta Médio', 'Desvio Padrão', 'Anos']
    for col_idx, header in enumerate(headers_top, 1):
        cell = ws_top.cell(row, col_idx)
        cell.value = header
        aplicar_estilo(cell, estilos['header'])
    
    row += 1
    
    for ranking, (_, linha) in enumerate(media_betas.iterrows(), 1):
        cell = ws_top.cell(row, 1)
        cell.value = ranking
        aplicar_estilo(cell, estilos['dado_par'] if ranking % 2 == 0 else estilos['dado_impar'])
        
        cell = ws_top.cell(row, 2)
        cell.value = linha['ticker']
        aplicar_estilo(cell, estilos['ticker'])
        
        cell = ws_top.cell(row, 3)
        cell.value = linha['Beta Médio']
        aplicar_estilo(cell, get_estilo_beta(linha['Beta Médio'], estilos))
        
        cell = ws_top.cell(row, 4)
        cell.value = linha['Desvio Padrão'] if pd.notna(linha['Desvio Padrão']) else "-"
        aplicar_estilo(cell, estilos['dado_par'] if ranking % 2 == 0 else estilos['dado_impar'])
        
        cell = ws_top.cell(row, 5)
        cell.value = int(linha['Anos com Dados'])
        aplicar_estilo(cell, estilos['dado_par'] if ranking % 2 == 0 else estilos['dado_impar'])
        
        row += 1
    
    # Ajustar largura
    ws_top.column_dimensions['A'].width = 10
    ws_top.column_dimensions['B'].width = 12
    ws_top.column_dimensions['C'].width = 14
    ws_top.column_dimensions['D'].width = 16
    ws_top.column_dimensions['E'].width = 10
    
    # =========================================================================
    # ABA Beta (t-1): Beta(t-1) × NE(t)
    # =========================================================================
    if df_beta_defasado is not None and not df_beta_defasado.empty:
        print("   📊 Adicionando aba Beta (t-1)...", end=" ", flush=True)
        resultados_defasado = analisar_correlacao_ne_beta_defasado(df_beta_defasado)
        if not resultados_defasado.get('erro'):
            adicionar_aba_beta_defasado(wb, resultados_defasado, estilos)
            print("✓")
        else:
            print(f"⚠️  {resultados_defasado['erro']}")  

    # =========================================================================
    # ABA NE (t-1): NE(t-1) × Beta(t)    ← direção inversa para robustez
    # =========================================================================
    if df_ne_defasado is not None and not df_ne_defasado.empty:
        print("   📊 Adicionando aba NE (t-1)...", end=" ", flush=True)
        resultados_ne_def = analisar_correlacao_beta_ne_defasado(df_ne_defasado)
        if not resultados_ne_def.get('erro'):
            adicionar_aba_ne_defasado(wb, resultados_ne_def, estilos)
            print("✓")
        else:
            print(f"⚠️  {resultados_ne_def['erro']}")

    # =========================================================================
    # ABA ARELLANO-BOND GMM → gerada via gerar_aba_ab_gmm.py após salvar o Excel
    # =========================================================================

    # =========================================================================
    # ABAS DE VARIÁVEIS FINANCEIRAS (UMA POR VARIÁVEL)
    # =========================================================================

    variaveis_para_abas = [
        ('SIZE', 'Tamanho (Log Ativo)', '0.00'),
        ('LIQ', 'Liquidez (Vol. Médio)', '#,##0'),
        ('VOL', 'Volatilidade', '0.00%'),
        ('LEV', 'Alavancagem', '0.00'),
        ('ROA', 'Retorno s/ Ativo', '0.00%'),
        ('LC', 'Liquidez Corrente', '0.00'),
        ('CT', 'Cap. Terceiros', '0.00'),
        ('IMOB', 'Imobilização', '0.00000000'),
        ('MB', 'Market-to-Book', '0.00'),
        ('GOV', 'Governança', '0'),
        ('DS', 'Disclosure Score', '0.00')
    ]
    
    if not df_variaveis.empty:
        # Criar mapa de motivos de falha
        motivos_map = df_variaveis.groupby('ticker')['motivo_falha'].first().to_dict()
        
        for var_cod, var_nome, var_fmt in variaveis_para_abas:
            # Criar aba
            titulo_aba = f"Var {var_cod}"
            ws_var = wb.create_sheet(title=titulo_aba)
            
            # Pivotar dados
            pivot_var = df_variaveis.pivot_table(
                index='ticker', 
                columns='ano', 
                values=var_cod,
                aggfunc='first'
            )
            
            # Calcular média se houver dados
            if not pivot_var.empty:
                pivot_var['Média'] = pivot_var.mean(axis=1)
                pivot_var = pivot_var.reset_index().sort_values('ticker')
            
            # Título
            row = 1
            ws_var.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(anos_disponiveis) + 2)
            cell = ws_var.cell(row, 1)
            cell.value = f"VARIÁVEL: {var_cod} - {var_nome}"
            aplicar_estilo(cell, estilos['titulo'])
            
            row += 2
            
            # Cabeçalhos
            headers = ['Ação'] + [f'{ano}' for ano in anos_disponiveis] + ['Média']
            for col_idx, header in enumerate(headers, 1):
                cell = ws_var.cell(row, col_idx)
                cell.value = header
                aplicar_estilo(cell, estilos['header'])
            
            row += 1
            
            # Dados
            if not pivot_var.empty:
                for idx, (_, linha) in enumerate(pivot_var.iterrows()):
                    ticker = linha['ticker']
                    
                    # Ticker
                    cell = ws_var.cell(row, 1)
                    cell.value = ticker
                    aplicar_estilo(cell, estilos['ticker'])
                    
                    # Verificar se a linha está vazia (sem dados para nenhum ano)
                    tem_dados = False
                    for ano in anos_disponiveis:
                        if pd.notna(linha.get(ano, np.nan)):
                            tem_dados = True
                            break
                    
                    if not tem_dados:
                        # Escrever motivo
                        motivo = motivos_map.get(ticker, "Sem dados disponíveis")
                        if pd.isna(motivo): motivo = "Sem dados disponíveis"
                        
                        cell = ws_var.cell(row, 2)
                        cell.value = f"⚠️ {motivo}"
                        ws_var.merge_cells(start_row=row, start_column=2, end_row=row, end_column=len(anos_disponiveis) + 2)
                        cell.font = Font(italic=True, color="FF0000")
                        cell.alignment = Alignment(horizontal='left')
                    else:
                        # Valores Anuais
                        for col_idx, ano in enumerate(anos_disponiveis, 2):
                            cell = ws_var.cell(row, col_idx)
                            val = linha.get(ano, np.nan)
                            
                            if pd.notna(val):
                                cell.value = val
                                cell.number_format = var_fmt
                                aplicar_estilo(cell, estilos['dado_par'] if idx % 2 == 0 else estilos['dado_impar'])
                            else:
                                cell.value = "-"
                                aplicar_estilo(cell, estilos['dado_par'] if idx % 2 == 0 else estilos['dado_impar'])
                        
                        # Média
                        cell = ws_var.cell(row, len(anos_disponiveis) + 2)
                        val = linha.get('Média', np.nan)
                        if pd.notna(val):
                            cell.value = val
                            cell.number_format = var_fmt
                        else:
                            cell.value = "-"
                        aplicar_estilo(cell, estilos['media'])
                    
                    row += 1
            else:
                ws_var.cell(row, 1).value = "Sem dados para esta variável."
            
            # Ajustar larguras
            ws_var.column_dimensions['A'].width = 25 # Aumentar para caber SEM_TICKER...
            for col in range(2, len(anos_disponiveis) + 3):
                ws_var.column_dimensions[get_column_letter(col)].width = 15
    else:
        # Criar aba de aviso se não houver variáveis
        ws_aviso = wb.create_sheet(title="Sem Dados Variáveis")
        ws_aviso.cell(1, 1).value = "Não foi possível calcular as variáveis financeiras (verifique mapeamento)."

    # =========================================================================
    # ABA 3: RESULTADOS DA REGRESSÃO
    # =========================================================================
    ws_reg = wb.create_sheet(title="Regressão")
    
    row = 1
    ws_reg.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    cell = ws_reg.cell(row, 1)
    cell.value = "RESULTADOS DA REGRESSÃO MÚLTIPLA"
    aplicar_estilo(cell, estilos['titulo'])
    
    row += 2
    
    if not resultados_regressao.get('erro'):
        # Estatísticas Gerais
        ws_reg.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
        cell = ws_reg.cell(row, 1)
        cell.value = "Estatísticas do Modelo"
        aplicar_estilo(cell, estilos['subheader'])
        row += 1
        
        stats_list = [
            ('R² (Explicação)', resultados_regressao['r_squared']),
            ('R² Ajustado', resultados_regressao['r_squared_adj']),
            ('F-statistic', resultados_regressao['f_statistic']),
            ('p-valor (Modelo)', resultados_regressao['f_pvalue']),
            ('Observações', resultados_regressao['n_obs'])
        ]
        
        for label, val in stats_list:
            cell = ws_reg.cell(row, 1)
            cell.value = label
            aplicar_estilo(cell, estilos['dado_par'])
            
            cell = ws_reg.cell(row, 2)
            cell.value = val
            cell.number_format = '0.0000' if isinstance(val, float) else '0'
            aplicar_estilo(cell, estilos['dado_par'])
            row += 1
            
        row += 2
        
        # Coeficientes
        ws_reg.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        cell = ws_reg.cell(row, 1)
        cell.value = "Coeficientes das Variáveis"
        aplicar_estilo(cell, estilos['subheader'])
        row += 1
        
        headers_coef = ['Variável', 'Coeficiente', 'p-valor', 'Significância', 'VIF (Multicolinearidade)']
        for col_idx, header in enumerate(headers_coef, 1):
            cell = ws_reg.cell(row, col_idx)
            cell.value = header
            aplicar_estilo(cell, estilos['header'])
        row += 1
        
        # Mapear VIF para fácil acesso
        vif_dict = {item['Variável']: item['VIF'] for item in resultados_regressao.get('vif', [])}
        
        for var, coef in resultados_regressao['coeficientes'].items():
            pval = resultados_regressao['pvalues'][var]
            
            # Determinar significância e cor
            if pval < 0.01:
                sig = "*** (1%)"
                cor_fonte = "006400" # Verde escuro
            elif pval < 0.05:
                sig = "** (5%)"
                cor_fonte = "008000" # Verde
            elif pval < 0.10:
                sig = "* (10%)"
                cor_fonte = "DAA520" # Dourado
            else:
                sig = "NS"
                cor_fonte = "808080" # Cinza
            
            # Variável
            cell = ws_reg.cell(row, 1)
            cell.value = var
            aplicar_estilo(cell, estilos['dado_par'])
            
            # Coeficiente
            cell = ws_reg.cell(row, 2)
            cell.value = coef
            cell.number_format = '0.0000'
            aplicar_estilo(cell, estilos['dado_par'])
            
            # p-valor
            cell = ws_reg.cell(row, 3)
            cell.value = pval
            cell.number_format = '0.0000'
            aplicar_estilo(cell, estilos['dado_par'])
            
            # Significância
            cell = ws_reg.cell(row, 4)
            cell.value = sig
            aplicar_estilo(cell, estilos['dado_par'])
            cell.font = Font(name='Calibri', size=10, bold=True, color=cor_fonte)
            
            # VIF
            cell = ws_reg.cell(row, 5)
            vif_val = vif_dict.get(var, '-')
            cell.value = vif_val
            if isinstance(vif_val, (int, float)) and vif_val > 10:
                cell.font = Font(color="FF0000", bold=True)
            aplicar_estilo(cell, estilos['dado_par'])
            
            row += 1
            
        # Legenda
        row += 2
        cell = ws_reg.cell(row, 1)
        cell.value = "Legenda: *** p<0.01, ** p<0.05, * p<0.10. VIF > 10 indica alta multicolinearidade."
        cell.font = Font(italic=True, size=9)
        
    else:
        cell = ws_reg.cell(row, 1)
        cell.value = f"Não foi possível realizar a regressão: {resultados_regressao.get('erro')}"
        cell.font = Font(color="FF0000", bold=True)

    # Ajustar larguras
    ws_reg.column_dimensions['A'].width = 20
    for col in range(2, 6):
        ws_reg.column_dimensions[get_column_letter(col)].width = 18

    # =========================================================================
    # ABA 4: DIAGNÓSTICO
    # =========================================================================
    ws_diag = wb.create_sheet(title="Diagnóstico")
    
    row = 1
    ws_diag.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    cell = ws_diag.cell(row, 1)
    cell.value = "DIAGNÓSTICO DE DADOS"
    aplicar_estilo(cell, estilos['titulo'])
    
    row += 2
    headers_diag = ['Métrica', 'Valor', 'Descrição']
    for col_idx, header in enumerate(headers_diag, 1):
        cell = ws_diag.cell(row, col_idx)
        cell.value = header
        aplicar_estilo(cell, estilos['header'])
    
    row += 1
    
    metricas = [
        ('Total de Betas Calculados', len(df_betas), 'Total de observações de beta (Ticker x Ano)'),
        ('Ações Únicas (Beta)', df_betas['ticker'].nunique(), 'Quantidade de empresas com beta calculado'),
        ('Dados Contábeis Encontrados', len(df_variaveis), 'Observações com dados contábeis pareados'),
        ('Empresas na Regressão', df_variaveis['ticker'].nunique() if not df_variaveis.empty else 0, 'Empresas com dados completos para o modelo'),
        ('Perda de Dados', f"{100 - (len(df_variaveis)/len(df_betas)*100):.1f}%" if len(df_betas) > 0 else "0%", 'Percentual de betas sem dados contábeis correspondentes')
    ]
    
    for metrica, valor, desc in metricas:
        cell = ws_diag.cell(row, 1)
        cell.value = metrica
        aplicar_estilo(cell, estilos['dado_par'])
        
        cell = ws_diag.cell(row, 2)
        cell.value = valor
        aplicar_estilo(cell, estilos['media'])
        
        cell = ws_diag.cell(row, 3)
        cell.value = desc
        aplicar_estilo(cell, estilos['dado_par'])
        cell.alignment = Alignment(horizontal='left')
        
        row += 1
        
    ws_diag.column_dimensions['A'].width = 30
    ws_diag.column_dimensions['B'].width = 15
    ws_diag.column_dimensions['C'].width = 50

    # =========================================================================
    # ABA: PL (PATRIMÔNIO LÍQUIDO) EXTRAÍDO DE PDFs
    # =========================================================================
    if df_pl_pdf is not None and not df_pl_pdf.empty:
        ws_pl = wb.create_sheet(title="Var PL (PDF)")
        
        row = 1
        ws_pl.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(ANOS) + 2)
        cell = ws_pl.cell(row, 1)
        cell.value = "VARIÁVEL: PL - Patrimônio Líquido (Extraído de PDFs)"
        aplicar_estilo(cell, estilos['titulo'])
        
        row += 1
        cell = ws_pl.cell(row, 1)
        cell.value = f"Fonte: PDFs de relatórios anuais ({PDF_DIR})"
        cell.font = Font(italic=True, size=10)
        
        row += 2
        
        # Cabeçalhos
        headers_pl = ['Ação'] + [str(ano) for ano in ANOS] + ['Média']
        for col_idx, header in enumerate(headers_pl, 1):
            cell = ws_pl.cell(row, col_idx)
            cell.value = header
            aplicar_estilo(cell, estilos['header'])
        
        row += 1
        
        # Dados
        for idx, (_, linha) in enumerate(df_pl_pdf.iterrows()):
            # Ticker
            cell = ws_pl.cell(row, 1)
            cell.value = linha['Ticker']
            aplicar_estilo(cell, estilos['ticker'])
            
            # Valores por ano
            for col_idx, ano in enumerate(ANOS, 2):
                cell = ws_pl.cell(row, col_idx)
                col_name = str(ano)
                val = linha.get(col_name, np.nan) if col_name in linha.index else np.nan
                
                if pd.notna(val):
                    cell.value = val
                    cell.number_format = '#,##0'
                    aplicar_estilo(cell, estilos['dado_par'] if idx % 2 == 0 else estilos['dado_impar'])
                else:
                    cell.value = "-"
                    aplicar_estilo(cell, estilos['dado_par'] if idx % 2 == 0 else estilos['dado_impar'])
            
            # Média
            cell = ws_pl.cell(row, len(ANOS) + 2)
            val = linha.get('Média', np.nan)
            if pd.notna(val):
                cell.value = val
                cell.number_format = '#,##0'
            else:
                cell.value = "-"
            aplicar_estilo(cell, estilos['media'])
            
            row += 1
        
        # Rodapé com estatísticas
        row += 1
        cell = ws_pl.cell(row, 1)
        cell.value = f"Total: {len(df_pl_pdf)} empresas com PL extraído de PDFs"
        cell.font = Font(italic=True, size=9, color="666666")
        
        # Ajustar larguras
        ws_pl.column_dimensions['A'].width = 12
        for col in range(2, len(ANOS) + 3):
            ws_pl.column_dimensions[get_column_letter(col)].width = 15
        
        print(f"   ✓ Aba 'Var PL (PDF)' criada com {len(df_pl_pdf)} empresas")
    else:
        print("   ⚠️ Nenhum dado de PL extraído de PDFs para incluir")

    wb.save(nome_arquivo)
    print(f"   ✓ Salvo: {nome_arquivo}")


# ============================================================================
# FUNÇÃO PRINCIPAL
# ============================================================================

def main():
    """Função principal"""
    print("\n" + "="*70)
    print("CÁLCULO DE BETA E REGRESSÃO MÚLTIPLA COM DADOS CONTÁBEIS - B3 (V9)")
    print("="*70)
    
    criar_diretorios()
    
    # =========================================================================
    # ETAPA 1: CARREGAR COTAHIST E CALCULAR BETAS
    # =========================================================================
    print("\n📥 ETAPA 1: Carregando COTAHIST")
    print("-" * 50)
    
    todos_cotahist = []
    
    for ano in ANOS:
        print(f"\n📅 Ano {ano}:")
        arquivo_zip = DATA_DIR / f"COTAHIST_A{ano}.ZIP"
        
        if not arquivo_zip.exists():
            url = BASE_URL_COTAHIST.format(ano=ano)
            baixar_arquivo(url, arquivo_zip, f"COTAHIST {ano}")
        
        if arquivo_zip.exists():
            print(f"   📦 Extraindo...", end=" ", flush=True)
            arquivos = extrair_zip(arquivo_zip, DATA_DIR)
            print("✓")
            
            for arq in arquivos:
                if arq.suffix.upper() == '.TXT':
                    df = carregar_cotahist(arq)
                    if not df.empty:
                        todos_cotahist.append(df)
                    break
    
    if not todos_cotahist:
        print("\n❌ Nenhum COTAHIST carregado")
        return
    
    df_cotahist = pd.concat(todos_cotahist, ignore_index=True)
    print(f"\n   ✓ Total: {len(df_cotahist):,} registros, {df_cotahist['ticker'].nunique()} ações")
    
    # =========================================================================
    # ETAPA 2: CALCULAR BETAS
    # =========================================================================
    print("\n📈 ETAPA 2: Calculando Betas")
    print("-" * 50)
    
    df_retornos = calcular_retornos_mensais(df_cotahist)
    
    todos_ibra = []
    todos_betas = []
    
    for ano in ANOS:
        print(f"\n📅 Ano {ano}:")
        print(f"   📊 IBRA...", end=" ", flush=True)
        df_ibra_ano = calcular_ibra_sintetico(df_cotahist, ano)
        if not df_ibra_ano.empty:
            todos_ibra.append(df_ibra_ano)
            print("✓")
        
        df_betas_ano = calcular_betas_por_ano(df_retornos, df_ibra_ano, ano)
        if not df_betas_ano.empty:
            todos_betas.append(df_betas_ano)
    
    if not todos_betas:
        print("\n❌ Nenhum beta calculado")
        return
    
    df_betas = pd.concat(todos_betas, ignore_index=True)
    df_ibra = pd.concat(todos_ibra, ignore_index=True)
    
    print(f"\n   ✓ Betas calculados: {len(df_betas)}")
    
    # =========================================================================
    # ETAPA 3: BAIXAR E PROCESSAR DFPs
    # =========================================================================
    print("\n📥 ETAPA 3: Processando DFPs (Dados Contábeis)")
    print("-" * 50)
    
    todos_contabil = []
    
    for ano in ANOS:
        print(f"\n📅 Ano {ano}:")
        
        # Baixar DFP
        arquivo_dfp = DFP_DIR / f"dfp_cia_aberta_{ano}.zip"
        if not arquivo_dfp.exists():
            baixar_dfp_cvm(ano)
        
        # Extrair dados contábeis
        if arquivo_dfp.exists():
            df_contabil_ano = extrair_dados_contabeis_dfp(ano)
            if not df_contabil_ano.empty:
                df_contabil_ano = mapear_cnpj_para_ticker(df_contabil_ano, df_cotahist)
                if not df_contabil_ano.empty:
                    todos_contabil.append(df_contabil_ano)
                    print(f"      ✓ Dados mapeados: {len(df_contabil_ano)} empresas")
    
    if not todos_contabil:
        print("\n⚠️ Nenhum dado contábil processado")
        print("   NOTA: A extração de DFPs requer mapeamento CNPJ→Ticker")
        print("   Prosseguindo apenas com análise de betas...")
        df_contabil = pd.DataFrame()
    else:
        df_contabil = pd.concat(todos_contabil, ignore_index=True)
        print(f"\n   ✓ Total: {len(df_contabil)} registros contábeis")
    
    # =========================================================================
    # ETAPA 4: CALCULAR VARIÁVEIS FINANCEIRAS
    # =========================================================================
    df_ne = pd.DataFrame()  # Inicializar antes de qualquer bloco

    # Carregar NE SEMPRE (independente dos dados contábeis)
    # Necessário para o Beta Defasado mesmo sem DFPs
    print("\n📊 ETAPA 4: Calculando Variáveis Financeiras")
    print("-" * 50)
    arquivo_ne = buscar_arquivo_ne_mais_recente()
    if arquivo_ne:
        df_ne = extrair_ne_da_planilha(arquivo_ne)

    if not df_contabil.empty:
        # Carregar dados qualitativos (se houver)
        arquivo_qual = Path("dados_qualitativos.xlsx")
        df_qualitativo = carregar_dados_qualitativos(arquivo_qual)
        
        # Gerar template se não existir
        gerar_template_dados_qualitativos(df_betas)
        
        df_variaveis = calcular_variaveis_financeiras(
            df_betas, df_contabil, df_cotahist, df_retornos, df_ne, df_qualitativo
        )
        
        # =========================================================================
        # ETAPA 5: REGRESSÃO MÚLTIPLA
        # =========================================================================
        if not df_variaveis.empty:
            resultados_regressao = executar_regressao_multipla(df_variaveis)
        else:
            print("\n⚠️ Dados insuficientes para regressão")
            resultados_regressao = {'erro': 'Sem dados'}
    else:
        print("\n⚠️ Pulando cálculo de variáveis (sem dados contábeis)")
        df_variaveis = pd.DataFrame()
        resultados_regressao = {'erro': 'Sem dados contábeis'}
    
    # =========================================================================
    # ETAPA 5.5: EXTRAÇÃO DE PL DE PDFs E BETA DEFASADO (NOVO NO V9)
    # =========================================================================
    print("\n📄 ETAPA 5.5: Extração de PL de PDFs")
    print("-" * 50)
    
    df_pl_raw = extrair_pl_de_todos_pdfs()
    df_pl_pdf = criar_df_pl_por_ano(df_pl_raw)

    # Beta Defasado: Beta(t-1) × NE(t)
    df_beta_defasado = pd.DataFrame()
    if not df_ne.empty:
        df_beta_defasado = criar_dataset_beta_defasado(df_betas, df_ne)

    # NE Defasada: NE(t-1) × Beta(t)  ← direção inversa para robustez
    df_ne_defasado = pd.DataFrame()
    if not df_ne.empty:
        df_ne_defasado = criar_dataset_ne_defasado(df_betas, df_ne)
    
    # =========================================================================
    # ETAPA 6: RELATÓRIOS
    # =========================================================================
    print("\n📊 ETAPA 6: Gerando Relatórios")
    print("-" * 50)
    
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    nome_excel = f"beta_regressao_v9_beta_t_{timestamp}.xlsx"
    
    gerar_relatorio_excel_v5(df_betas, df_variaveis, resultados_regressao, nome_excel, df_ne, df_pl_pdf, df_beta_defasado, df_ne_defasado)

    # =========================================================================
    # ABA AB GMM — script standalone em processo isolado
    # =========================================================================
    print("\n   🔬 Gerando aba 'AB GMM' (processo isolado)...")
    import subprocess as _sp
    _ab_script     = Path(__file__).parent / 'gerar_aba_ab_gmm_beta_t.py'
    _nome_completo = str(Path(__file__).parent / nome_excel)
    # Usar explicitamente o Python do venv (mesmo que sys.executable já seja ele)
    _venv_python = str(Path(__file__).parent / '.venv' / 'bin' / 'python')
    if not Path(_venv_python).exists():
        _venv_python = sys.executable  # fallback
    _proc = _sp.run(
        [_venv_python, str(_ab_script), _nome_completo],
        capture_output=False,
        timeout=180,
    )
    if _proc.returncode != 0:
        print("   ⚠️  gerar_aba_ab_gmm_beta_t.py retornou erro (verifique acima)")

    # =========================================================================
    # RESUMO FINAL
    # =========================================================================
    print("\n" + "="*70)
    print("✅ PROCESSAMENTO CONCLUÍDO!")
    print("="*70)
    
    print(f"\n📊 Resumo:")
    print(f"   - Betas calculados: {len(df_betas)} (anos {ANOS[0]}-{ANOS[-1]})")
    print(f"   - Ações únicas: {df_betas['ticker'].nunique()}")
    print(f"   - Beta médio: {df_betas['beta'].mean():.4f}")
    
    if not df_beta_defasado.empty:
        print(f"   - Pares Beta(t-1) × NE(t): {len(df_beta_defasado)} observações")
    
    if not df_variaveis.empty:
        print(f"   - Variáveis calculadas: {len(df_variaveis)} observações")
    
    if not resultados_regressao.get('erro'):
        print(f"   - R² da regressão: {resultados_regressao['r_squared']:.4f}")
    
    if not df_pl_pdf.empty:
        print(f"   - PL extraído de PDFs: {len(df_pl_pdf)} empresas")
    
    print(f"\n📁 Arquivo gerado: {nome_excel}")

if __name__ == "__main__":
    main()
