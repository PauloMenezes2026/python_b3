#!/usr/bin/env python3
"""
SCRIPT DE ANÁLISE DE RELATÓRIOS B3 - VERSAO 4
=============================================================

Análise de Informações Positivas em PDFs de Relatórios Anuais
Filtragem por 10 Categorias e 52 Subcategorias
Geração de Relatório Excel com Nível de Evidenciação


Padrões suportados:
- NomeDaEmpresa-2020.pdf
- ABC 4T22.pdf (4T = 4º trimestre, 22 = 2022)
- ABC 2T25 PT.pdf
"""

import re
import os
import sys
from pathlib import Path
from collections import defaultdict
from typing import Dict, List, Tuple
import json
from datetime import datetime

# Tenta importar bibliotecas necessárias
try:
    import pandas as pd
    import numpy as np
except ImportError:
    print("Erro: Instale pandas e numpy")
    print("pip install pandas numpy openpyxl")
    sys.exit(1)

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("Erro: Instale openpyxl")
    print("pip install openpyxl")
    sys.exit(1)

# Tenta importar bibliotecas PDF
PDF_AVAILABLE = False
USAR_PDFPLUMBER = False

try:
    from PyPDF2 import PdfReader
    PDF_AVAILABLE = True
    USAR_PDFPLUMBER = False
except ImportError:
    try:
        import pdfplumber
        PDF_AVAILABLE = True
        USAR_PDFPLUMBER = True
    except ImportError:
        PDF_AVAILABLE = False
        USAR_PDFPLUMBER = False
        print("Aviso: Nenhuma biblioteca PDF disponível")
        print("Instale PyPDF2 ou pdfplumber:")
        print("pip install PyPDF2")


# ============================================================================
# REGISTRO DE ERROS DE LEITURA
# ============================================================================

# Lista global para armazenar erros de leitura
ERROS_LEITURA = []


def registrar_erro_leitura(arquivo: str, motivo: str):
    """Registra um erro de leitura de arquivo."""
    ERROS_LEITURA.append({
        "arquivo": arquivo,
        "motivo": motivo
    })


def exibir_resumo_erros():
    """Exibe um resumo dos erros de leitura no terminal."""
    if not ERROS_LEITURA:
        return
    
    print("\n" + "="*70)
    print("⚠️  RESUMO DE ARQUIVOS NÃO PROCESSADOS")
    print("="*70)
    
    for idx, erro in enumerate(ERROS_LEITURA, 1):
        print(f"\n{idx}. 📄 Arquivo: {erro['arquivo']}")
        print(f"   ❌ Motivo: {erro['motivo']}")
    
    print("\n" + "-"*70)
    print(f"Total de arquivos com erro: {len(ERROS_LEITURA)}")
    print("-"*70)


# ============================================================================
# DEFINIÇÃO DE CATEGORIAS E SUBCATEGORIAS
# ============================================================================

CATEGORIES = {
    1: {
        "nome": "Desempenho econômico-financeiro",
        "subcategorias": [
            "Resultado do exercício",
            "Composição do resultado e EBITDA",
            "Crescimento econômico",
            "Capital de giro",
            "Endividamento",
            "Investimento"
        ],
        "palavras_chave": {
            "Resultado do exercício": [
                "lucro", "resultado", "receita", "faturamento", "ganho", 
                "resultado líquido", "net income", "earnings"
            ],
            "Composição do resultado e EBITDA": [
                "ebitda", "margem", "composição", "análise de resultado",
                "margem operacional", "lucro bruto"
            ],
            "Crescimento econômico": [
                "crescimento", "expansão", "aumento", "performance", 
                "desenvolvimento", "cresceu", "crescimento foi"
            ],
            "Capital de giro": [
                "capital de giro", "ciclo operacional", "caixa", 
                "fluxo de caixa", "working capital"
            ],
            "Endividamento": [
                "endividamento", "dívida", "capital de terceiros", 
                "leverage", "empréstimo", "financiamento"
            ],
            "Investimento": [
                "investimento", "capex", "capex", "aplicação", 
                "alocação de recursos", "investiu"
            ]
        }
    },
    2: {
        "nome": "Desempenho operacional",
        "subcategorias": [
            "Capacidade instalada",
            "Capacidade utilizada",
            "Evolução da produção",
            "Investimentos"
        ],
        "palavras_chave": {
            "Capacidade instalada": [
                "capacidade instalada", "parque produtivo", "planta industrial",
                "unidades produtivas", "capacity"
            ],
            "Capacidade utilizada": [
                "utilização", "taxa de ocupação", "aproveitamento", 
                "capacity utilization", "taxa de utilização"
            ],
            "Evolução da produção": [
                "produção", "volume produzido", "manufatura", "output",
                "produziu", "produção de"
            ],
            "Investimentos": [
                "investimento operacional", "manutenção", "equipamentos",
                "investimento em operações"
            ]
        }
    },
    3: {
        "nome": "Desempenho vendas",
        "subcategorias": [
            "Mercado interno",
            "Mercado externo",
            "Por segmento",
            "Crescimento das vendas",
            "Investimentos"
        ],
        "palavras_chave": {
            "Mercado interno": [
                "mercado interno", "mercado doméstico", "vendas nacionais",
                "brasil", "vendas domésticas"
            ],
            "Mercado externo": [
                "mercado externo", "exportação", "internacional", 
                "overseas", "exportou"
            ],
            "Por segmento": [
                "segmento", "linha de negócio", "unidade de negócio",
                "divisão", "negócio", "business unit"
            ],
            "Crescimento das vendas": [
                "crescimento de vendas", "aumento de vendas", 
                "crescimento comercial", "vendas cresceram"
            ],
            "Investimentos": [
                "investimento comercial", "marketing", "promoção", "publicidade"
            ]
        }
    },
    4: {
        "nome": "Estratégias e perspectiva",
        "subcategorias": [
            "Cadeia de valor",
            "Dificuldades",
            "Oportunidades",
            "Metas",
            "Investimentos"
        ],
        "palavras_chave": {
            "Cadeia de valor": [
                "cadeia de valor", "value chain", "relacionamento com fornecedores",
                "integração", "supply chain"
            ],
            "Dificuldades": [
                "dificuldade", "desafio", "obstáculo", "impedimento",
                "desafiador", "adversidade"
            ],
            "Oportunidades": [
                "oportunidade", "potencial", "perspectiva", "possibilidade",
                "promissor", "atrativo"
            ],
            "Metas": [
                "meta", "objetivo", "alvo", "target", "ambição",
                "visão"
            ],
            "Investimentos": [
                "investimento estratégico", "planejamento de investimentos",
                "investimento estratégico"
            ]
        }
    },
    5: {
        "nome": "Mercado de capitais",
        "subcategorias": [
            "Rentabilidade por ação",
            "Comportamento da ação",
            "Composição acionária",
            "Pagamento de dividendos",
            "Relacionamento com investidor"
        ],
        "palavras_chave": {
            "Rentabilidade por ação": [
                "eps", "earnings per share", "lucro por ação", 
                "rentabilidade ação", "earnings"
            ],
            "Comportamento da ação": [
                "ação", "cotação", "preço da ação", "valorização",
                "performance da ação", "preço"
            ],
            "Composição acionária": [
                "acionista", "controlador", "bloco de ações", "free float",
                "composição acionária"
            ],
            "Pagamento de dividendos": [
                "dividendo", "juros sobre capital", "distribuição de resultados",
                "distribuição", "payout"
            ],
            "Relacionamento com investidor": [
                "investidor", "ir", "relacionamento investidor", 
                "comunicação", "assembleia"
            ]
        }
    },
    6: {
        "nome": "Governança corporativa",
        "subcategorias": [
            "Estrutura organizacional",
            "Transparência e igualdade",
            "Monitoramento das atividades",
            "Normas internacionais",
            "Nível de governança na Bovespa"
        ],
        "palavras_chave": {
            "Estrutura organizacional": [
                "estrutura organizacional", "organograma", "conselho administrativo",
                "diretoria", "governance"
            ],
            "Transparência e igualdade": [
                "transparência", "igualdade acionária", "divulgação",
                "divulgar", "transparente"
            ],
            "Monitoramento das atividades": [
                "auditoria", "controle interno", "compliance", "monitoramento",
                "auditado"
            ],
            "Normas internacionais": [
                "norma internacional", "ifrs", "sarbanes-oxley", 
                "governança internacional", "coso"
            ],
            "Nível de governança na Bovespa": [
                "nível 1", "nível 2", "novo mercado", "b3",
                "bovespa", "listagem"
            ]
        }
    },
    7: {
        "nome": "Recursos intangíveis",
        "subcategorias": [
            "Marca",
            "Capital humano",
            "Tecnologia",
            "Meio ambiente",
            "Indicador de qualidade",
            "Investimentos"
        ],
        "palavras_chave": {
            "Marca": [
                "marca", "brand", "reputação", "imagem", "branding",
                "posicionamento de marca"
            ],
            "Capital humano": [
                "capital humano", "recursos humanos", "rh", "colaborador",
                "funcionário", "talento", "equipe", "pessoas"
            ],
            "Tecnologia": [
                "tecnologia", "inovação", "sistema", "software", "digital",
                "transformação digital", "dados", "ai"
            ],
            "Meio ambiente": [
                "sustentabilidade", "meio ambiente", "ambiental", "esg",
                "sustentável", "carbono", "emissões"
            ],
            "Indicador de qualidade": [
                "qualidade", "certificação", "norma iso", "padrão",
                "controle de qualidade"
            ],
            "Investimentos": [
                "investimento em tecnologia", "investimento em pessoas",
                "investimento ambiental"
            ]
        }
    },
    8: {
        "nome": "Gestão riscos",
        "subcategorias": [
            "Área de atuação",
            "Objetivos",
            "Método",
            "Tipos de riscos"
        ],
        "palavras_chave": {
            "Área de atuação": [
                "risco operacional", "risco financeiro", "risco de mercado",
                "área de atuação"
            ],
            "Objetivos": [
                "objetivo do gerenciamento", "política de risco",
                "controle de risco", "gestão de risco"
            ],
            "Método": [
                "metodologia de risco", "modelo de risco", "matriz de risco",
                "framework de risco"
            ],
            "Tipos de riscos": [
                "risco cambial", "risco de crédito", "risco de liquidez",
                "risco operacional", "risco reputacional"
            ]
        }
    },
    9: {
        "nome": "Demonstrações financeiras",
        "subcategorias": [
            "Balanços patrimoniais",
            "Resultado",
            "Mutação do patrimônio líquido",
            "Fluxo de caixa",
            "Valor adicionado",
            "Notas explicativas",
            "Parecer dos auditores independentes",
            "Parecer do Conselho Fiscal",
            "ESG"
        ],
        "palavras_chave": {
            "Balanços patrimoniais": [
                "balanço patrimonial", "ativo", "passivo", "patrimônio líquido",
                "balance sheet"
            ],
            "Resultado": [
                "demonstração de resultado", "dre", "resultado do exercício",
                "income statement"
            ],
            "Mutação do patrimônio líquido": [
                "mutação patrimônio líquido", "capital social",
                "statement of changes"
            ],
            "Fluxo de caixa": [
                "fluxo de caixa", "cash flow", "fluxo operacional",
                "cash flow statement"
            ],
            "Valor adicionado": [
                "demonstração do valor adicionado", "dva",
                "value added"
            ],
            "Notas explicativas": [
                "nota explicativa", "notas às demonstrações",
                "explanatory notes"
            ],
            "Parecer dos auditores independentes": [
                "parecer dos auditores", "auditoria", "auditor",
                "independent auditors"
            ],
            "Parecer do Conselho Fiscal": [
                "parecer conselho fiscal", "conselho fiscal",
                "fiscal council"
            ],
            "ESG": [
                "esg", "sustentabilidade", "ambiental", "social",
                "governança", "environmental", "sustainability"
            ]
        }
    },
    10: {
        "nome": "Análise do ambiente externo",
        "subcategorias": [
            "Condições macroeconômicas",
            "Inflação",
            "Taxa SELIC"
        ],
        "palavras_chave": {
            "Condições macroeconômicas": [
                "macroeconomia", "economia", "pib", "ambiente econômico",
                "condições econômicas", "cenário econômico"
            ],
            "Inflação": [
                "inflação", "ipca", "igpm", "preços", "inflacionário",
                "inflação de preços"
            ],
            "Taxa SELIC": [
                "selic", "taxa de juros", "cdi", "taxa selic",
                "taxa básica de juros"
            ]
        }
    }
}


# ============================================================================
# FUNÇÕES AUXILIARES
# ============================================================================

def extrair_texto_pdf(caminho_pdf):
    """Extrai texto do PDF com tratamento detalhado de erros."""
    texto = ""
    
    try:
        if USAR_PDFPLUMBER:
            import pdfplumber
            with pdfplumber.open(caminho_pdf) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        texto += page_text + "\n"
        else:
            from PyPDF2 import PdfReader
            reader = PdfReader(caminho_pdf)
            
            # Verifica se o PDF está criptografado
            if reader.is_encrypted:
                try:
                    reader.decrypt("")
                except Exception:
                    registrar_erro_leitura(
                        caminho_pdf, 
                        "PDF criptografado com senha - não foi possível descriptografar"
                    )
                    return ""
            
            for page in reader.pages:
                page_text = page.extract_text()
                if page_text:
                    texto += page_text + "\n"
                    
    except ImportError as e:
        erro_msg = str(e)
        if "PyCryptodome" in erro_msg or "Crypto" in erro_msg:
            registrar_erro_leitura(
                caminho_pdf,
                "PDF criptografado - biblioteca PyCryptodome não instalada. "
                "Execute: pip install pycryptodome"
            )
        else:
            registrar_erro_leitura(caminho_pdf, f"Erro de importação: {erro_msg}")
        return ""
        
    except PermissionError:
        registrar_erro_leitura(
            caminho_pdf,
            "Permissão negada - arquivo pode estar aberto em outro programa"
        )
        return ""
        
    except FileNotFoundError:
        registrar_erro_leitura(caminho_pdf, "Arquivo não encontrado")
        return ""
        
    except Exception as e:
        erro_tipo = type(e).__name__
        erro_msg = str(e)
        
        # Mensagens para erros comuns
        if "EOF" in erro_msg or "end of file" in erro_msg.lower():
            registrar_erro_leitura(caminho_pdf, "Arquivo PDF corrompido ou incompleto")
        elif "password" in erro_msg.lower() or "decrypt" in erro_msg.lower():
            registrar_erro_leitura(caminho_pdf, "PDF protegido por senha")
        elif "invalid" in erro_msg.lower():
            registrar_erro_leitura(caminho_pdf, "Formato de PDF inválido ou não suportado")
        else:
            registrar_erro_leitura(caminho_pdf, f"{erro_tipo}: {erro_msg}")
        return ""
    
    if not texto.strip():
        registrar_erro_leitura(
            caminho_pdf,
            "PDF não contém texto extraível (pode ser um PDF de imagens/escaneado)"
        )
        return ""
    
    return texto.lower()


def analisar_sentimento_simples(texto):
    """Análise simples de sentimento baseada em palavras positivas e negativas."""
    palavras_positivas = [
        "crescimento", "aumento", "melhoria", "sucesso", "positivo",
        "lucratividade", "rentabilidade", "expansão", "inovação",
        "eficiência", "ganho", "vantagem", "fortaleza", "oportunidade",
        "potencial", "promissor", "excelente", "ótimo", "bom",
        "performan", "resultado positivo", "desempenho positivo",
        "resultado satisfatório", "atingimos", "alcançamos", "superamos",
        "record", "melhor", "melhorou", "aprimoramento", "redução de custos"
    ]
    
    palavras_negativas = [
        "redução", "queda", "piora", "problema", "negativo", "prejuízo",
        "perda", "declínio", "retração", "adverso", "dificuldade",
        "obstáculo", "desafio complexo", "fraqueza", "vulnerabilidade",
        "ameaça", "insolvência", "inadimplência", "atraso", "atraso no",
        "cancelamento", "suspensão", "encerramento", "fechamento",
        "demissão", "crise", "colapso", "fracasso", "falha",
        "insuficiente", "inadequado", "inapropriado", "abaixo"
    ]
    
    contador_positivo = sum(texto.count(palavra) for palavra in palavras_positivas)
    contador_negativo = sum(texto.count(palavra) for palavra in palavras_negativas)
    
    if contador_positivo + contador_negativo == 0:
        return 0
    
    if contador_positivo > contador_negativo:
        return 1
    elif contador_negativo > contador_positivo:
        return -1
    else:
        return 0


def buscar_ocorrencias_subcategoria(texto, palavras_chave_lista):
    """Busca ocorrências de palavras-chave."""
    count = 0
    sentimentos = []
    
    for palavra_chave in palavras_chave_lista:
        pattern = r'\b' + re.escape(palavra_chave) + r'\b'
        matches = re.finditer(pattern, texto, re.IGNORECASE)
        
        for match in matches:
            count += 1
            start = max(0, match.start() - 50)
            end = min(len(texto), match.end() + 50)
            contexto = texto[start:end]
            
            sentimento = analisar_sentimento_simples(contexto)
            sentimentos.append(sentimento)
    
    return count, sentimentos


def calcular_estatisticas_subcategoria(count, sentimentos):
    """Calcula estatísticas de positividade para uma subcategoria."""
    if count == 0:
        return 0, 0, 0, 0.0, 0
    
    positivos = sum(1 for s in sentimentos if s == 1)
    negativos = sum(1 for s in sentimentos if s == -1)
    
    percentual = positivos / count if count > 0 else 0.0
    pontos = 1 if percentual >= 0.5 else 0
    
    return count, positivos, negativos, percentual, pontos


def analisar_pdf(caminho_pdf, empresa, ano):
    """Analisa um PDF e retorna os dados estruturados."""
    print(f"📄 Analisando {empresa} - {ano}...", end=" ")
    
    texto = extrair_texto_pdf(caminho_pdf)
    if not texto:
        print("❌")
        return None
    
    resultado = {
        "empresa": empresa,
        "ano": ano,
        "categorias": {}
    }
    
    for num_cat, categoria in CATEGORIES.items():
        resultado["categorias"][num_cat] = {
            "nome": categoria["nome"],
            "subcategorias": {}
        }
        
        for subcategoria in categoria["subcategorias"]:
            if subcategoria in categoria["palavras_chave"]:
                palavras_chave = categoria["palavras_chave"][subcategoria]
                count, sentimentos = buscar_ocorrencias_subcategoria(texto, palavras_chave)
                count_sub, positivos, negativos, percentual, pontos = calcular_estatisticas_subcategoria(
                    count, sentimentos
                )
                
                resultado["categorias"][num_cat]["subcategorias"][subcategoria] = {
                    "quantidade": count_sub,
                    "positivos": positivos,
                    "negativos": negativos,
                    "percentual": percentual,
                    "pontos": pontos
                }
    
    print("✓")
    return resultado


# ============================================================================
# EXTRAÇÃO DE EMPRESA E ANO DO NOME DO ARQUIVO
# ============================================================================

def extrair_empresa_ano(nome_arquivo):
    """Extrai empresa e ano do nome do arquivo."""
    nome_sem_ext = Path(nome_arquivo).stem
    
    # PADRÃO 1: Trimestre (4T22, 2T25, etc)
    trimestre_match = re.search(r'(\d)T(\d{2})', nome_sem_ext)
    if trimestre_match:
        trimestre = trimestre_match.group(1)
        ano_2dig = trimestre_match.group(2)
        
        ano_2dig_int = int(ano_2dig)
        if ano_2dig_int >= 0 and ano_2dig_int <= 30:
            ano = f"20{ano_2dig}"
        else:
            ano = f"19{ano_2dig}"
        
        empresa = nome_sem_ext[:trimestre_match.start()].strip()
        return empresa, ano
    
    # PADRÃO 2: Ano com hífen (NomeDaEmpresa-2020.pdf)
    hifen_match = re.search(r'-(202\d|201\d|19\d\d)', nome_sem_ext)
    if hifen_match:
        ano = hifen_match.group(1)
        empresa = nome_sem_ext[:hifen_match.start()].strip()
        return empresa, ano
    
    # PADRÃO 3: Ano em qualquer lugar
    ano_match = re.search(r'(202\d|201\d|19\d\d)', nome_sem_ext)
    if ano_match:
        ano = ano_match.group(1)
        empresa = nome_sem_ext.replace(ano, "").strip("-_ ")
        return empresa, ano
    
    return None, None


# ============================================================================
# DETECÇÃO DE MODO E BUSCA DE PDFS
# ============================================================================

def detectar_modo_e_coletar_pdfs():
    """Detecta o modo de operação e coleta arquivos PDF."""
    base_path = Path(".")
    
    pastas_com_pdf = []
    for pasta in base_path.iterdir():
        if pasta.is_dir() and not pasta.name.startswith("."):
            pdfs_na_pasta = list(pasta.glob("*.pdf"))
            if pdfs_na_pasta:
                pastas_com_pdf.append(pasta)
    
    pdf_files = {}
    
    if pastas_com_pdf:
        print("🔍 Modo detectado: PASTAS POR EMPRESA")
        for pasta in pastas_com_pdf:
            for pdf in pasta.glob("*.pdf"):
                pdf_files[str(pdf)] = pdf.name
        return 'pastas_por_empresa', pdf_files
    else:
        pdfs_raiz = list(base_path.glob("*.pdf"))
        if pdfs_raiz:
            print("🔍 Modo detectado: TUDO NA MESMA PASTA")
            for pdf in pdfs_raiz:
                pdf_files[str(pdf)] = pdf.name
            return 'mesma_pasta', pdf_files
        else:
            return None, {}


# ============================================================================
# ESTILOS E FORMATAÇÃO
# ============================================================================

def criar_estilos():
    """Cria dicionário com estilos para o Excel."""
    estilos = {
        'categoria_header': {
            'fill': PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid"),
            'font': Font(name='Calibri', size=11, bold=True, color="FFFFFF"),
            'alignment': Alignment(horizontal='center', vertical='center', wrap_text=True),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        },
        'ano_header_cinza': {
            'fill': PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid"),
            'font': Font(name='Calibri', size=10, bold=True),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        },
        'ano_header_branco': {
            'fill': PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"),
            'font': Font(name='Calibri', size=10, bold=True),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        },
        'dado_cinza': {
            'fill': PatternFill(start_color="E8E8E8", end_color="E8E8E8", fill_type="solid"),
            'font': Font(name='Calibri', size=10),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        },
        'dado_branco': {
            'fill': PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"),
            'font': Font(name='Calibri', size=10),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        },
        'total': {
            'fill': PatternFill(start_color="FFFFE0", end_color="FFFFE0", fill_type="solid"),
            'font': Font(name='Calibri', size=10, bold=True),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        },
        'ne_header': {
            'fill': PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),
            'font': Font(name='Calibri', size=11, bold=True),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        },
        'ne_dado': {
            'fill': PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid"),
            'font': Font(name='Calibri', size=10),
            'alignment': Alignment(horizontal='center', vertical='center'),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        },
        'text_label': {
            'font': Font(name='Calibri', size=10),
            'alignment': Alignment(horizontal='left', vertical='center'),
            'border': Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
        }
    }
    return estilos


# ============================================================================
# CÁLCULO DO NÍVEL DE EVIDENCIAÇÃO (CORRIGIDO)
# ============================================================================

def calcular_nivel_evidenciacao(dados_ano: dict) -> Tuple[int, int, float]:
    """
    Calcula o Nível de Evidenciação para um ano específico.
    
    Retorna:
        - total_qtd: soma de todas as quantidades encontradas
        - total_pos: soma de todas as ocorrências positivas
        - percentual: (total_pos / total_qtd) * 100
    """
    total_qtd = 0
    total_pos = 0
    
    if "categorias" not in dados_ano:
        return 0, 0, 0.0
    
    for num_cat in CATEGORIES.keys():
        if num_cat in dados_ano["categorias"]:
            categoria = dados_ano["categorias"][num_cat]
            for subcategoria, dados_subcat in categoria["subcategorias"].items():
                total_qtd += dados_subcat.get("quantidade", 0)
                total_pos += dados_subcat.get("positivos", 0)
    
    percentual = (total_pos / total_qtd * 100) if total_qtd > 0 else 0.0
    
    return total_qtd, total_pos, percentual


# ============================================================================
# GERAÇÃO DE EXCEL - POR EMPRESA (COM FORMATAÇÃO)
# ============================================================================

def criar_excel_por_empresa(dados_por_empresa, nome_arquivo="analise_dfp.xlsx"):
    wb = openpyxl.Workbook()
    ws_info = wb.active
    ws_info.title = "Referência de Categorias"
    
    # Preencher aba de referência (sem formatação elaborada)
    row = 1
    ws_info[f'A{row}'] = "Variáveis de interesse – 10 categorias e 52 subcategorias"
    row += 2
    ws_info[f'A{row}'] = "Categorias"
    ws_info[f'B{row}'] = "Variáveis de desempenho"
    ws_info[f'C{row}'] = "Subcategorias"
    row += 1
    
    for num_cat, categoria in CATEGORIES.items():
        ws_info[f'A{row}'] = f"{num_cat}ª categoria"
        ws_info[f'B{row}'] = categoria["nome"]
        ws_info[f'C{row}'] = len(categoria["subcategorias"])
        row += 1
    
    estilos = criar_estilos()
    
    empresas_ordenadas = sorted(dados_por_empresa.keys(), key=str.lower)
    
    # Cria uma aba para cada empresa (em ordem alfabética)
    for empresa_nome in empresas_ordenadas:
        dados_anos = dados_por_empresa[empresa_nome]
        nome_sheet = empresa_nome[:31]
        ws = wb.create_sheet(title=nome_sheet)
        
        anos_ordenados = sorted(dados_anos.keys())
        
        # Cabeçalho principal
        row = 1
        cell = ws.cell(row, 1)
        cell.value = f"Empresa: {empresa_nome}"
        cell.font = Font(name='Calibri', size=12, bold=True)
        row += 1
        
        cell = ws.cell(row, 1)
        cell.value = f"Período de análise: {anos_ordenados[0]} a {anos_ordenados[-1]}"
        cell.font = Font(name='Calibri', size=11)
        row += 2
        
        # Para cada categoria
        for num_cat in sorted(CATEGORIES.keys()):
            categoria = CATEGORIES[num_cat]
            
            # Linha de cabeçalho da categoria
            cell = ws.cell(row, 1)
            cell.value = f"{num_cat}° {categoria['nome']}"
            cell.font = Font(name='Calibri', size=11, bold=True, color="FFFFFF")
            cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            for col in range(1, len(anos_ordenados) * 3 + 2):
                cell = ws.cell(row, col)
                cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                cell.font = Font(name='Calibri', size=11, bold=True, color="FFFFFF")
            row += 1
            
            # Cabeçalho de colunas (Subcategoria | Ano1 Qtd | Ano1 Pos | Ano1 % | Ano2 Qtd | ...)
            col = 1
            ws.cell(row, col).value = "Subcategoria"
            ws.cell(row, col).font = Font(bold=True)
            ws.cell(row, col).alignment = Alignment(horizontal='center')
            col += 1
            
            # Cria cabeçalhos para cada ano
            for idx, ano in enumerate(anos_ordenados):
                estilo = estilos['ano_header_cinza'] if idx % 2 == 0 else estilos['ano_header_branco']
                
                for offset in range(3):
                    cell = ws.cell(row, col + offset)
                    if offset == 0:
                        cell.value = f"{ano} - Qtd"
                    elif offset == 1:
                        cell.value = f"{ano} - Pos"
                    else:
                        cell.value = f"{ano} - %"
                    
                    cell.fill = estilo['fill']
                    cell.font = estilo['font']
                    cell.alignment = estilo['alignment']
                    cell.border = estilo['border']
                
                col += 3
            
            row += 1
            
            # Dados de subcategorias
            for subcategoria in categoria["subcategorias"]:
                col = 1
                cell = ws.cell(row, col)
                cell.value = subcategoria
                cell.font = Font(name='Calibri', size=10)
                cell.alignment = Alignment(horizontal='left', wrap_text=True)
                col += 1
                
                # Para cada ano
                for idx, ano in enumerate(anos_ordenados):
                    estilo = estilos['dado_cinza'] if idx % 2 == 0 else estilos['dado_branco']
                    
                    if ano in dados_anos and num_cat in dados_anos[ano]["categorias"]:
                        subcat_data = dados_anos[ano]["categorias"][num_cat]["subcategorias"].get(
                            subcategoria, 
                            {"quantidade": 0, "positivos": 0, "negativos": 0, "percentual": 0, "pontos": 0}
                        )
                        
                        ws.cell(row, col).value = subcat_data["quantidade"]
                        ws.cell(row, col + 1).value = subcat_data["positivos"]
                        ws.cell(row, col + 2).value = round(subcat_data["percentual"] * 100, 1)
                    else:
                        ws.cell(row, col).value = 0
                        ws.cell(row, col + 1).value = 0
                        ws.cell(row, col + 2).value = 0
                    
                    # Aplica estilos
                    for offset in range(3):
                        cell = ws.cell(row, col + offset)
                        cell.fill = estilo['fill']
                        cell.font = estilo['font']
                        cell.alignment = estilo['alignment']
                        cell.border = estilo['border']
                    
                    col += 3
                
                row += 1
            
            # Linha de TOTAL da categoria
            col = 1
            cell = ws.cell(row, col)
            cell.value = "TOTAL"
            cell.font = Font(name='Calibri', size=10, bold=True)
            cell.fill = PatternFill(start_color="FFFFE0", end_color="FFFFE0", fill_type="solid")
            cell.border = estilos['total']['border']
            col += 1
            
            for ano in anos_ordenados:
                total_quantidade = 0
                total_positivos = 0
                
                if ano in dados_anos and num_cat in dados_anos[ano]["categorias"]:
                    for subcategoria in categoria["subcategorias"]:
                        subcat_data = dados_anos[ano]["categorias"][num_cat]["subcategorias"].get(
                            subcategoria,
                            {"quantidade": 0, "positivos": 0, "percentual": 0, "pontos": 0}
                        )
                        total_quantidade += subcat_data["quantidade"]
                        total_positivos += subcat_data["positivos"]
                
                percentual_total = (total_positivos / total_quantidade * 100) if total_quantidade > 0 else 0
                
                ws.cell(row, col).value = total_quantidade
                ws.cell(row, col + 1).value = total_positivos
                ws.cell(row, col + 2).value = round(percentual_total, 1)
                
                # Aplica estilo TOTAL
                for offset in range(3):
                    cell = ws.cell(row, col + offset)
                    cell.fill = estilos['total']['fill']
                    cell.font = estilos['total']['font']
                    cell.alignment = estilos['total']['alignment']
                    cell.border = estilos['total']['border']
                
                col += 3
            
            row += 3
        
        cell = ws.cell(row, 1)
        cell.value = "NÍVEL DE EVIDENCIAÇÃO (N.E.)"
        cell.font = Font(name='Calibri', size=11, bold=True)
        row += 1
        
        col = 1
        for header in ["Ano", "Total Qtd", "Total Pos", "N.E. %"]:
            cell = ws.cell(row, col)
            cell.value = header
            cell.fill = estilos['ne_header']['fill']
            cell.font = estilos['ne_header']['font']
            cell.alignment = estilos['ne_header']['alignment']
            cell.border = estilos['ne_header']['border']
            col += 1
        
        row += 1
        
        for ano in anos_ordenados:
            if ano in dados_anos:
                total_qtd, total_pos, ne_percentual = calcular_nivel_evidenciacao(dados_anos[ano])
            else:
                total_qtd, total_pos, ne_percentual = 0, 0, 0.0
            
            ws.cell(row, 1).value = ano
            ws.cell(row, 2).value = total_qtd
            ws.cell(row, 3).value = total_pos
            ws.cell(row, 4).value = f"{round(ne_percentual, 1)}%"
            
            for col_idx in range(1, 5):
                cell = ws.cell(row, col_idx)
                cell.fill = estilos['ne_dado']['fill']
                cell.font = estilos['ne_dado']['font']
                cell.alignment = estilos['ne_dado']['alignment']
                cell.border = estilos['ne_dado']['border']
            
            row += 1
        
        ws.column_dimensions['A'].width = 30
        for col_idx in range(2, len(anos_ordenados) * 3 + 2):
            ws.column_dimensions[get_column_letter(col_idx)].width = 12
    
    wb.save(nome_arquivo)
    print(f"\n✓ Arquivo salvo: {nome_arquivo}")
    return nome_arquivo


# ============================================================================
# FUNÇÃO PRINCIPAL
# ============================================================================

def main():
    """Função principal."""
    print("\n" + "="*70)
    print("SISTEMA DE ANÁLISE DE RELATÓRIOS B3")
    print("="*70)
    
    # Limpa erros anteriores
    ERROS_LEITURA.clear()
    
    modo, pdf_files = detectar_modo_e_coletar_pdfs()
    
    if not modo:
        print("\n❌ Nenhum arquivo PDF encontrado!")
        print("📝 Opção 1: Coloque os PDFs na mesma pasta do script")
        print("📝 Opção 2: Organize em subpastas por empresa")
        print("\nExemplos de padrão de nome suportados:")
        print("   - 3Tentos-2020.pdf")
        print("   - ABC 4T22.pdf")
        print("   - ABC 2T25 PT.pdf")
        return
    
    print(f"\n📄 Encontrados {len(pdf_files)} arquivo(s) PDF:")
    for pdf_path in sorted(pdf_files.keys()):
        print(f"   - {pdf_files[pdf_path]}")
    
    dados_por_empresa = {}
    arquivos_invalidos = []
    
    print("\n🔍 Processando arquivos...")
    for pdf_path, nome_arquivo in pdf_files.items():
        empresa, ano = extrair_empresa_ano(nome_arquivo)
        
        if not empresa or not ano:
            arquivos_invalidos.append(nome_arquivo)
            registrar_erro_leitura(
                nome_arquivo,
                "Padrão de nome não reconhecido. Use: 'Empresa-2020.pdf' ou 'Empresa 4T22.pdf'"
            )
            continue
        
        if empresa not in dados_por_empresa:
            dados_por_empresa[empresa] = {}
        
        analise = analisar_pdf(pdf_path, empresa, ano)
        
        if analise:
            dados_por_empresa[empresa][ano] = analise
    
    exibir_resumo_erros()
    
    if arquivos_invalidos:
        print(f"\n⚠️  {len(arquivos_invalidos)} arquivo(s) com padrão de nome inválido")
    
    if not dados_por_empresa or all(len(v) == 0 for v in dados_por_empresa.values()):
        print("\n❌ Nenhum PDF pôde ser analisado!")
        return
    
    print(f"\n✓ Encontradas {len(dados_por_empresa)} empresa(s) (ordem alfabética):")
    for empresa_nome in sorted(dados_por_empresa.keys(), key=str.lower):
        anos = dados_por_empresa[empresa_nome]
        anos_str = ", ".join(sorted(anos.keys()))
        print(f"   - {empresa_nome}: {anos_str}")
    
    print("\n📊 Gerando arquivo Excel com formatação visual...")
    nome_saida = f"analise_dfp_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    criar_excel_por_empresa(dados_por_empresa, nome_saida)
    
    print("\n" + "="*70)
    print("✓ ANÁLISE CONCLUÍDA COM SUCESSO!")
    print("✨ Arquivo gerado com formatação visual automática!")
    
    # Resumo final
    total_empresas = len(dados_por_empresa)
    total_arquivos_ok = sum(len(anos) for anos in dados_por_empresa.values())
    total_erros = len(ERROS_LEITURA)
    
    print(f"\n📊 Resumo:")
    print(f"   - Empresas processadas: {total_empresas}")
    print(f"   - Arquivos analisados: {total_arquivos_ok}")
    print(f"   - Arquivos com erro: {total_erros}")
    
    print("="*70 + "\n")


if __name__ == "__main__":
    main()