#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SCRIPT DE REGRESSÃO PARA TESTE DA HIPÓTESE H1 - VERSÃO 4 (DADOS EM PAINEL)
=========================================================================

Hipótese de Pesquisa:
H1: Empresas listadas na B3 com maior sensibilidade ao mercado — medida pelo
    coeficiente Beta — tendem a apresentar níveis mais elevados de disclosure
    financeiro, mensurado pelo Nível de Evidenciação (NE) nas Demonstrações
    Financeiras Padronizadas (DFP), como mecanismo de redução da assimetria
    informacional.

Modelo de Regressão (Dados em Painel):
    NE_i,t = α_i + β0·BETA_i,t + β1·VOL_i,t + β2·FIN_P_i,t + β3·SIZE_i,t
             + β4·LIQ_i,t + β5·AGE_i,t + β6·DS_i,t + β7·GOV_i,t + β8·DJSI_i,t
             + β9·LEV_i,t + β10·ROA_i,t + β11·LC_i,t + β12·CT_i,t + β13·IMOB_i,t + ε_i,t

Procedimentos:
1. Modelo de Efeitos Fixos (FE)
2. Modelo de Efeitos Aleatórios (RE)
3. Teste de Hausman para escolha entre FE e RE
4. Modelo Pooled OLS para comparação

Variáveis:
- Dependente: NE (Nível de Evidenciação)
- Independente Principal: BETA (Risco Sistemático)
- Controles: VOL, FIN_P, SIZE, LIQ, AGE, DS, GOV, DJSI, LEV, ROA, LC, CT, IMOB
"""

import os
import warnings
from datetime import datetime

import numpy as np
import openpyxl
import pandas as pd
import statsmodels.api as sm
from linearmodels.panel import PanelOLS, RandomEffects, PooledOLS
from linearmodels.panel import compare
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from scipy import stats
from scipy.stats import jarque_bera, shapiro
from statsmodels.stats.diagnostic import (
    acorr_breusch_godfrey,
    het_breuschpagan,
)
from statsmodels.stats.outliers_influence import variance_inflation_factor
from statsmodels.stats.stattools import durbin_watson

warnings.filterwarnings("ignore")

# =============================================================================
# CONFIGURAÇÕES
# =============================================================================

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
ARQUIVO_EXCEL = os.path.join(SCRIPT_DIR, "regressao.xlsx")

MAPA_COLUNAS = {
    0: "ID",
    1: "Ticker",
    2: "Ano",
    3: "BETA",   # Independente principal
    4: "VOL",    # Controle
    5: "NE",     # Dependente
    6: "Disclosure",
    7: "FIN_P",
    8: "SIZE",
    9: "LIQ",
    10: "AGE",
    11: "DS",
    12: "COMAUD",
    13: "GOV",
    14: "DJSI",
    15: "LEV",
    16: "ROA",
    17: "LC",
    18: "CT",
    19: "IMOB",
    20: "ERRO",
}

# Variáveis de controle (sem COMAUD conforme especificado)
VARIAVEIS_CONTROLE = [
    "VOL",
    "FIN_P",
    "SIZE",
    "LIQ",
    "AGE",
    "DS",
    "GOV",
    "DJSI",
    "LEV",
    "ROA",
    "LC",
    "CT",
    "IMOB",
]


# =============================================================================
# CARREGAMENTO DE DADOS
# =============================================================================

def carregar_dados(arquivo: str) -> pd.DataFrame:
    """Carrega e prepara os dados do Excel (aba 'Regressão')."""
    print(f"\n📂 Carregando dados de: {arquivo}")

    df = pd.read_excel(arquivo, sheet_name="Regressão", header=None, skiprows=2)
    df = df.rename(columns={k: v for k, v in MAPA_COLUNAS.items() if k < len(df.columns)})

    # Limpeza de texto/percentuais em NE
    if "NE" in df.columns:
        df["NE"] = df["NE"].astype(str).str.strip()
        df["NE"] = df["NE"].replace(["-", "--", "- ", "-  ", "", "nan", "None"], np.nan)
        df["NE"] = df["NE"].str.replace("%", "").str.replace(",", ".")
        df["NE"] = pd.to_numeric(df["NE"], errors="coerce")

    # Converter numéricos
    variaveis_usadas = ["BETA", "NE"] + VARIAVEIS_CONTROLE
    for col in variaveis_usadas:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    df = df.drop(columns=["ERRO", "Disclosure", "COMAUD"], errors="ignore")

    # Converter Ano
    if "Ano" in df.columns:
        df["Ano"] = pd.to_numeric(df["Ano"], errors="coerce")

    # Remover linhas sem dados essenciais
    df = df.dropna(subset=["Ticker", "Ano", "BETA", "NE"])

    print(f"   ✓ {len(df)} observações carregadas")
    if "Ano" in df.columns:
        anos = sorted([int(a) for a in df["Ano"].dropna().unique()])
        print(f"   ✓ Anos: {anos}")
    print(f"   ✓ Tickers únicos: {df['Ticker'].nunique()}")

    return df


def preparar_painel(df: pd.DataFrame) -> pd.DataFrame:
    """Prepara o DataFrame para análise de dados em painel."""
    # Criar índice multi-nível (entidade, tempo)
    df_painel = df.copy()
    df_painel = df_painel.set_index(["Ticker", "Ano"])
    df_painel = df_painel.sort_index()
    
    # Remover observações com missing nas variáveis do modelo
    vars_modelo = ["NE", "BETA"] + [c for c in VARIAVEIS_CONTROLE if c in df_painel.columns]
    df_painel = df_painel.dropna(subset=vars_modelo)
    
    return df_painel


# =============================================================================
# MODELOS DE PAINEL
# =============================================================================

def estimar_pooled_ols(df_painel: pd.DataFrame, vars_controle: list) -> dict:
    """Estima modelo Pooled OLS."""
    y = df_painel["NE"]
    X = df_painel[["BETA"] + vars_controle]
    X = sm.add_constant(X)
    
    modelo = PooledOLS(y, X).fit(cov_type='clustered', cluster_entity=True)
    return modelo


def estimar_efeitos_fixos(df_painel: pd.DataFrame, vars_controle: list) -> dict:
    """Estima modelo de Efeitos Fixos (Within Estimator)."""
    y = df_painel["NE"]
    X = df_painel[["BETA"] + vars_controle]
    
    # EntityEffects absorve os efeitos fixos individuais
    # drop_absorbed=True para remover variáveis time-invariant que são perfeitamente colineares
    modelo = PanelOLS(y, X, entity_effects=True, drop_absorbed=True).fit(cov_type='clustered', cluster_entity=True)
    return modelo


def estimar_efeitos_aleatorios(df_painel: pd.DataFrame, vars_controle: list) -> dict:
    """Estima modelo de Efeitos Aleatórios."""
    y = df_painel["NE"]
    X = df_painel[["BETA"] + vars_controle]
    X = sm.add_constant(X)
    
    modelo = RandomEffects(y, X).fit(cov_type='clustered', cluster_entity=True)
    return modelo


def teste_hausman(modelo_fe, modelo_re) -> dict:
    """
    Realiza o Teste de Hausman para escolher entre FE e RE.
    
    H0: Diferença nos coeficientes não é sistemática (RE é consistente e eficiente)
    H1: Diferença é sistemática (FE é preferível)
    
    Se p < 0.05: Rejeita H0 → usar Efeitos Fixos
    Se p >= 0.05: Não rejeita H0 → pode usar Efeitos Aleatórios
    """
    # Obter coeficientes (excluindo constante do RE)
    b_fe = modelo_fe.params
    b_re = modelo_re.params
    
    # Alinhar os coeficientes (mesmas variáveis)
    common_vars = b_fe.index.intersection(b_re.index)
    common_vars = [v for v in common_vars if v != 'const']
    
    b_fe = b_fe[common_vars]
    b_re = b_re[common_vars]
    
    # Diferença dos coeficientes
    b_diff = b_fe - b_re
    
    # Covariâncias
    cov_fe = modelo_fe.cov.loc[common_vars, common_vars]
    cov_re = modelo_re.cov.loc[common_vars, common_vars]
    
    # Diferença das covariâncias
    cov_diff = cov_fe - cov_re
    
    # Estatística de Hausman: (b_fe - b_re)' * (Var_fe - Var_re)^-1 * (b_fe - b_re)
    try:
        cov_diff_inv = np.linalg.inv(cov_diff.values)
        hausman_stat = float(b_diff.values @ cov_diff_inv @ b_diff.values)
        df = len(common_vars)
        p_value = 1 - stats.chi2.cdf(hausman_stat, df)
    except np.linalg.LinAlgError:
        # Se a matriz não for inversível, usar pseudo-inversa
        cov_diff_pinv = np.linalg.pinv(cov_diff.values)
        hausman_stat = float(b_diff.values @ cov_diff_pinv @ b_diff.values)
        df = len(common_vars)
        p_value = 1 - stats.chi2.cdf(hausman_stat, df)
    
    conclusao = "Efeitos Fixos (FE)" if p_value < 0.05 else "Efeitos Aleatórios (RE)"
    
    return {
        "estatistica": hausman_stat,
        "graus_liberdade": df,
        "p_valor": p_value,
        "conclusao": conclusao,
        "rejeita_h0": p_value < 0.05
    }


# =============================================================================
# DIAGNÓSTICOS
# =============================================================================

def teste_normalidade(residuos: np.ndarray) -> dict:
    """Testes de normalidade dos resíduos."""
    residuos = np.array(residuos).flatten()
    jb_stat, jb_pvalue = jarque_bera(residuos)
    
    if len(residuos) > 5000:
        sample = np.random.choice(residuos, 5000, replace=False)
        sw_stat, sw_pvalue = shapiro(sample)
    else:
        sw_stat, sw_pvalue = shapiro(residuos)
    
    return {
        "jarque_bera_stat": jb_stat,
        "jarque_bera_pvalue": jb_pvalue,
        "shapiro_stat": sw_stat,
        "shapiro_pvalue": sw_pvalue,
    }


def calcular_vif(df_painel: pd.DataFrame, vars_independentes: list) -> pd.DataFrame:
    """Calcula VIF para detectar multicolinearidade."""
    X = df_painel[vars_independentes].dropna()
    X = sm.add_constant(X)
    
    vif_data = pd.DataFrame()
    vif_data["Variável"] = vars_independentes
    vif_data["VIF"] = [
        variance_inflation_factor(X.values, i+1)  # +1 porque const está no índice 0
        for i in range(len(vars_independentes))
    ]
    return vif_data.sort_values("VIF", ascending=False)


def executar_diagnosticos_painel(modelo, df_painel: pd.DataFrame, vars_controle: list) -> dict:
    """Executa diagnósticos para modelo de painel."""
    residuos = modelo.resids.values
    
    diagnosticos = {
        "normalidade": teste_normalidade(residuos),
        "vif": calcular_vif(df_painel, ["BETA"] + vars_controle),
        "metricas": {
            "r2": modelo.rsquared,
            "r2_within": getattr(modelo, 'rsquared_within', modelo.rsquared),
            "r2_between": getattr(modelo, 'rsquared_between', None),
            "r2_overall": getattr(modelo, 'rsquared_overall', modelo.rsquared),
            "f_stat": modelo.f_statistic.stat if hasattr(modelo.f_statistic, 'stat') else modelo.f_statistic,
            "f_pvalue": modelo.f_statistic.pval if hasattr(modelo.f_statistic, 'pval') else None,
            "nobs": modelo.nobs,
            "n_entidades": modelo.entity_info.total if hasattr(modelo, 'entity_info') else df_painel.index.get_level_values(0).nunique(),
            "n_periodos": df_painel.index.get_level_values(1).nunique(),
        },
    }
    
    return diagnosticos


# =============================================================================
# EXCEL - FUNÇÕES DE FORMATAÇÃO
# =============================================================================

def criar_estilos():
    """Cria dicionário de estilos para o Excel."""
    return {
        "titulo": {
            "font": Font(bold=True, size=14, color="FFFFFF"),
            "fill": PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid"),
            "alignment": Alignment(horizontal="center", vertical="center"),
        },
        "subtitulo": {
            "font": Font(bold=True, size=12, color="FFFFFF"),
            "fill": PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid"),
            "alignment": Alignment(horizontal="center", vertical="center"),
        },
        "header": {
            "font": Font(bold=True, size=11, color="FFFFFF"),
            "fill": PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid"),
            "alignment": Alignment(horizontal="center", vertical="center"),
            "border": Border(
                left=Side(style="thin"),
                right=Side(style="thin"),
                top=Side(style="thin"),
                bottom=Side(style="thin"),
            ),
        },
        "dado_par": {
            "fill": PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"),
            "border": Border(
                left=Side(style="thin", color="D3D3D3"),
                right=Side(style="thin", color="D3D3D3"),
                top=Side(style="thin", color="D3D3D3"),
                bottom=Side(style="thin", color="D3D3D3"),
            ),
        },
        "dado_impar": {
            "fill": PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid"),
            "border": Border(
                left=Side(style="thin", color="D3D3D3"),
                right=Side(style="thin", color="D3D3D3"),
                top=Side(style="thin", color="D3D3D3"),
                bottom=Side(style="thin", color="D3D3D3"),
            ),
        },
        "destaque_positivo": {
            "fill": PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),
            "font": Font(bold=True, color="006100"),
        },
        "destaque_negativo": {
            "fill": PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"),
            "font": Font(bold=True, color="9C0006"),
        },
    }


def aplicar_estilo(cell, estilo_dict):
    """Aplica estilos a uma célula."""
    for prop, val in estilo_dict.items():
        setattr(cell, prop, val)


# =============================================================================
# EXCEL - GERAÇÃO DO RELATÓRIO
# =============================================================================

def salvar_resultados_excel(
    modelo_pooled,
    modelo_fe,
    modelo_re,
    hausman,
    df_painel: pd.DataFrame,
    diagnosticos_fe: dict,
    diagnosticos_re: dict,
    arquivo_saida: str
):
    """Salva todos os resultados em um arquivo Excel formatado."""
    print(f"\n💾 Salvando resultados em: {os.path.abspath(arquivo_saida)}")

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    estilos = criar_estilos()

    # =========================================================================
    # ABA 1: RESUMO EXECUTIVO
    # =========================================================================
    ws_resumo = wb.create_sheet("Resumo Executivo")
    row = 1
    
    # Título
    ws_resumo.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws_resumo.cell(row, 1)
    cell.value = "REGRESSÃO H1 - VERSÃO 4 (DADOS EM PAINEL: BETA → NE)"
    aplicar_estilo(cell, estilos["titulo"])
    ws_resumo.row_dimensions[row].height = 30
    row += 2

    # Hipótese
    ws_resumo.cell(row, 1, "HIPÓTESE DE PESQUISA").font = Font(bold=True, size=12)
    row += 1
    hipotese_texto = (
        "H1: Empresas com maior sensibilidade ao mercado (BETA) tendem a apresentar "
        "níveis mais elevados de disclosure financeiro (NE) como mecanismo de redução "
        "da assimetria informacional."
    )
    ws_resumo.cell(row, 1, hipotese_texto)
    ws_resumo.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    row += 2

    # Modelo
    ws_resumo.cell(row, 1, "MODELO ECONOMÉTRICO").font = Font(bold=True, size=12)
    row += 1
    modelo_texto = "NE_i,t = α_i + β₀·BETA_i,t + Σβ_k·Controles_k,i,t + ε_i,t"
    ws_resumo.cell(row, 1, modelo_texto).font = Font(italic=True)
    row += 2

    # Informações do painel
    ws_resumo.cell(row, 1, "ESTRUTURA DO PAINEL").font = Font(bold=True, size=12)
    row += 1
    n_entidades = df_painel.index.get_level_values(0).nunique()
    n_periodos = df_painel.index.get_level_values(1).nunique()
    n_obs = len(df_painel)
    
    info_painel = [
        ("N Observações", n_obs),
        ("N Empresas (entidades)", n_entidades),
        ("N Períodos (anos)", n_periodos),
        ("Painel", "Desbalanceado" if n_obs != n_entidades * n_periodos else "Balanceado"),
    ]
    for label, val in info_painel:
        ws_resumo.cell(row, 1, label).font = Font(bold=True)
        ws_resumo.cell(row, 2, val)
        row += 1
    row += 1

    # Resultado do Teste de Hausman
    ws_resumo.cell(row, 1, "TESTE DE HAUSMAN").font = Font(bold=True, size=12)
    row += 1
    ws_resumo.cell(row, 1, "Estatística χ²").font = Font(bold=True)
    ws_resumo.cell(row, 2, f"{hausman['estatistica']:.4f}")
    row += 1
    ws_resumo.cell(row, 1, "Graus de liberdade").font = Font(bold=True)
    ws_resumo.cell(row, 2, hausman['graus_liberdade'])
    row += 1
    ws_resumo.cell(row, 1, "p-valor").font = Font(bold=True)
    ws_resumo.cell(row, 2, f"{hausman['p_valor']:.4f}")
    row += 1
    ws_resumo.cell(row, 1, "Conclusão").font = Font(bold=True)
    conclusao_cell = ws_resumo.cell(row, 2, hausman['conclusao'])
    if hausman['rejeita_h0']:
        aplicar_estilo(conclusao_cell, estilos["destaque_positivo"])
    else:
        aplicar_estilo(conclusao_cell, estilos["destaque_negativo"])
    row += 2

    # Modelo escolhido
    modelo_escolhido = modelo_fe if hausman['rejeita_h0'] else modelo_re
    nome_modelo = "Efeitos Fixos (FE)" if hausman['rejeita_h0'] else "Efeitos Aleatórios (RE)"
    
    ws_resumo.cell(row, 1, f"MODELO ESCOLHIDO: {nome_modelo}").font = Font(bold=True, size=12, color="1F4E78")
    row += 1
    
    # Coeficiente BETA do modelo escolhido
    beta_coef = modelo_escolhido.params["BETA"]
    beta_se = modelo_escolhido.std_errors["BETA"]
    beta_t = modelo_escolhido.tstats["BETA"]
    beta_p = modelo_escolhido.pvalues["BETA"]
    
    signif = "***" if beta_p < 0.01 else "**" if beta_p < 0.05 else "*" if beta_p < 0.10 else "NS"
    
    ws_resumo.cell(row, 1, "Coeficiente BETA").font = Font(bold=True)
    ws_resumo.cell(row, 2, f"{beta_coef:.6f}")
    row += 1
    ws_resumo.cell(row, 1, "Erro Padrão (clustered)").font = Font(bold=True)
    ws_resumo.cell(row, 2, f"{beta_se:.6f}")
    row += 1
    ws_resumo.cell(row, 1, "t-value").font = Font(bold=True)
    ws_resumo.cell(row, 2, f"{beta_t:.4f}")
    row += 1
    ws_resumo.cell(row, 1, "p-valor").font = Font(bold=True)
    ws_resumo.cell(row, 2, f"{beta_p:.4f} {signif}")
    row += 2

    # Interpretação
    ws_resumo.cell(row, 1, "INTERPRETAÇÃO").font = Font(bold=True, size=12)
    row += 1
    if beta_coef > 0:
        direcao = "POSITIVA"
        interpretacao = (
            f"Empresas com maior BETA (sensibilidade ao mercado) apresentam níveis "
            f"mais elevados de disclosure (NE). Um aumento de 1 unidade no BETA está "
            f"associado a um aumento de {abs(beta_coef):.4f} pontos no NE."
        )
    else:
        direcao = "NEGATIVA"
        interpretacao = (
            f"Empresas com maior BETA (sensibilidade ao mercado) apresentam níveis "
            f"mais baixos de disclosure (NE). Um aumento de 1 unidade no BETA está "
            f"associado a uma redução de {abs(beta_coef):.4f} pontos no NE."
        )
    
    ws_resumo.cell(row, 1, f"Relação: {direcao}").font = Font(bold=True)
    row += 1
    ws_resumo.cell(row, 1, interpretacao)
    ws_resumo.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    row += 1
    
    if beta_p < 0.05:
        ws_resumo.cell(row, 1, "✅ H1 SUPORTADA estatisticamente (p < 0.05)").font = Font(bold=True, color="006100")
    elif beta_p < 0.10:
        ws_resumo.cell(row, 1, "⚠️ H1 MARGINALMENTE SUPORTADA (p < 0.10)").font = Font(bold=True, color="9C5700")
    else:
        ws_resumo.cell(row, 1, "❌ H1 NÃO SUPORTADA estatisticamente (p ≥ 0.10)").font = Font(bold=True, color="9C0006")

    ws_resumo.column_dimensions["A"].width = 30
    ws_resumo.column_dimensions["B"].width = 50

    # =========================================================================
    # ABA 2: COMPARAÇÃO DOS MODELOS
    # =========================================================================
    ws_comp = wb.create_sheet("Comparação Modelos")
    row = 1
    
    ws_comp.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    cell = ws_comp.cell(row, 1, "COMPARAÇÃO DOS MODELOS DE PAINEL")
    aplicar_estilo(cell, estilos["titulo"])
    ws_comp.row_dimensions[row].height = 28
    row += 2

    # Headers
    headers = ["Variável", "Pooled OLS", "Efeitos Fixos (FE)", "Efeitos Aleatórios (RE)"]
    for c, h in enumerate(headers, 1):
        aplicar_estilo(ws_comp.cell(row, c, h), estilos["header"])
    row += 1

    # Obter todas as variáveis
    all_vars = ["BETA"] + [v for v in VARIAVEIS_CONTROLE if v in df_painel.columns]
    if "const" in modelo_pooled.params.index:
        all_vars = ["const"] + all_vars
    
    for idx, var in enumerate(all_vars):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        
        ws_comp.cell(row, 1, var)
        aplicar_estilo(ws_comp.cell(row, 1), estilo)
        
        # Pooled OLS
        if var in modelo_pooled.params.index:
            coef = modelo_pooled.params[var]
            pval = modelo_pooled.pvalues[var]
            sig = "***" if pval < 0.01 else "**" if pval < 0.05 else "*" if pval < 0.10 else ""
            ws_comp.cell(row, 2, f"{coef:.4f}{sig}")
        else:
            ws_comp.cell(row, 2, "-")
        aplicar_estilo(ws_comp.cell(row, 2), estilo)
        
        # Efeitos Fixos
        if var in modelo_fe.params.index:
            coef = modelo_fe.params[var]
            pval = modelo_fe.pvalues[var]
            sig = "***" if pval < 0.01 else "**" if pval < 0.05 else "*" if pval < 0.10 else ""
            ws_comp.cell(row, 3, f"{coef:.4f}{sig}")
        else:
            ws_comp.cell(row, 3, "-")
        aplicar_estilo(ws_comp.cell(row, 3), estilo)
        
        # Efeitos Aleatórios
        if var in modelo_re.params.index:
            coef = modelo_re.params[var]
            pval = modelo_re.pvalues[var]
            sig = "***" if pval < 0.01 else "**" if pval < 0.05 else "*" if pval < 0.10 else ""
            ws_comp.cell(row, 4, f"{coef:.4f}{sig}")
        else:
            ws_comp.cell(row, 4, "-")
        aplicar_estilo(ws_comp.cell(row, 4), estilo)
        
        row += 1

    # Métricas de ajuste
    row += 1
    ws_comp.cell(row, 1, "MÉTRICAS DE AJUSTE").font = Font(bold=True)
    row += 1
    
    metricas = [
        ("R²", modelo_pooled.rsquared, modelo_fe.rsquared, modelo_re.rsquared),
        ("R² Within", "-", getattr(modelo_fe, 'rsquared_within', modelo_fe.rsquared), getattr(modelo_re, 'rsquared_within', '-')),
        ("N Observações", modelo_pooled.nobs, modelo_fe.nobs, modelo_re.nobs),
    ]
    
    for label, pool, fe, re in metricas:
        ws_comp.cell(row, 1, label).font = Font(bold=True)
        ws_comp.cell(row, 2, f"{pool:.4f}" if isinstance(pool, float) else pool)
        ws_comp.cell(row, 3, f"{fe:.4f}" if isinstance(fe, float) else fe)
        ws_comp.cell(row, 4, f"{re:.4f}" if isinstance(re, float) else re)
        row += 1

    # Legenda
    row += 1
    ws_comp.cell(row, 1, "Legenda: *** p<0.01, ** p<0.05, * p<0.10").font = Font(italic=True)
    ws_comp.cell(row + 1, 1, "Erros padrão clusterizados por entidade").font = Font(italic=True)

    for col in range(1, 5):
        ws_comp.column_dimensions[get_column_letter(col)].width = 22

    # =========================================================================
    # ABA 3: MODELO EFEITOS FIXOS (DETALHADO)
    # =========================================================================
    ws_fe = wb.create_sheet("Efeitos Fixos (FE)")
    row = 1
    
    ws_fe.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    cell = ws_fe.cell(row, 1, "MODELO DE EFEITOS FIXOS - COEFICIENTES DETALHADOS")
    aplicar_estilo(cell, estilos["titulo"])
    ws_fe.row_dimensions[row].height = 28
    row += 2

    headers = ["Variável", "Coeficiente", "Erro Padrão", "t-stat", "p-valor", "IC 95% Inf", "IC 95% Sup"]
    for c, h in enumerate(headers, 1):
        aplicar_estilo(ws_fe.cell(row, c, h), estilos["header"])
    row += 1

    conf_int = modelo_fe.conf_int()
    for idx, var in enumerate(modelo_fe.params.index):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        
        ws_fe.cell(row, 1, var)
        ws_fe.cell(row, 2, modelo_fe.params[var]).number_format = "0.000000"
        ws_fe.cell(row, 3, modelo_fe.std_errors[var]).number_format = "0.000000"
        ws_fe.cell(row, 4, modelo_fe.tstats[var]).number_format = "0.0000"
        ws_fe.cell(row, 5, modelo_fe.pvalues[var]).number_format = "0.0000"
        ws_fe.cell(row, 6, conf_int.loc[var, 'lower']).number_format = "0.000000"
        ws_fe.cell(row, 7, conf_int.loc[var, 'upper']).number_format = "0.000000"
        
        for c in range(1, 8):
            aplicar_estilo(ws_fe.cell(row, c), estilo)
        row += 1

    # Métricas
    row += 1
    ws_fe.cell(row, 1, "R² Within:").font = Font(bold=True)
    ws_fe.cell(row, 2, f"{modelo_fe.rsquared_within:.4f}" if hasattr(modelo_fe, 'rsquared_within') else f"{modelo_fe.rsquared:.4f}")
    row += 1
    ws_fe.cell(row, 1, "F-statistic:").font = Font(bold=True)
    f_stat = modelo_fe.f_statistic.stat if hasattr(modelo_fe.f_statistic, 'stat') else modelo_fe.f_statistic
    ws_fe.cell(row, 2, f"{f_stat:.4f}")
    row += 1
    ws_fe.cell(row, 1, "N Observações:").font = Font(bold=True)
    ws_fe.cell(row, 2, modelo_fe.nobs)

    for col in range(1, 8):
        ws_fe.column_dimensions[get_column_letter(col)].width = 15

    # =========================================================================
    # ABA 4: MODELO EFEITOS ALEATÓRIOS (DETALHADO)
    # =========================================================================
    ws_re = wb.create_sheet("Efeitos Aleatórios (RE)")
    row = 1
    
    ws_re.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    cell = ws_re.cell(row, 1, "MODELO DE EFEITOS ALEATÓRIOS - COEFICIENTES DETALHADOS")
    aplicar_estilo(cell, estilos["titulo"])
    ws_re.row_dimensions[row].height = 28
    row += 2

    headers = ["Variável", "Coeficiente", "Erro Padrão", "t-stat", "p-valor", "IC 95% Inf", "IC 95% Sup"]
    for c, h in enumerate(headers, 1):
        aplicar_estilo(ws_re.cell(row, c, h), estilos["header"])
    row += 1

    conf_int_re = modelo_re.conf_int()
    for idx, var in enumerate(modelo_re.params.index):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        
        ws_re.cell(row, 1, var)
        ws_re.cell(row, 2, modelo_re.params[var]).number_format = "0.000000"
        ws_re.cell(row, 3, modelo_re.std_errors[var]).number_format = "0.000000"
        ws_re.cell(row, 4, modelo_re.tstats[var]).number_format = "0.0000"
        ws_re.cell(row, 5, modelo_re.pvalues[var]).number_format = "0.0000"
        ws_re.cell(row, 6, conf_int_re.loc[var, 'lower']).number_format = "0.000000"
        ws_re.cell(row, 7, conf_int_re.loc[var, 'upper']).number_format = "0.000000"
        
        for c in range(1, 8):
            aplicar_estilo(ws_re.cell(row, c), estilo)
        row += 1

    # Métricas
    row += 1
    ws_re.cell(row, 1, "R²:").font = Font(bold=True)
    ws_re.cell(row, 2, f"{modelo_re.rsquared:.4f}")
    row += 1
    ws_re.cell(row, 1, "N Observações:").font = Font(bold=True)
    ws_re.cell(row, 2, modelo_re.nobs)

    for col in range(1, 8):
        ws_re.column_dimensions[get_column_letter(col)].width = 15

    # =========================================================================
    # ABA 5: TESTE DE HAUSMAN
    # =========================================================================
    ws_hausman = wb.create_sheet("Teste de Hausman")
    row = 1
    
    ws_hausman.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    cell = ws_hausman.cell(row, 1, "TESTE DE HAUSMAN - FE vs RE")
    aplicar_estilo(cell, estilos["titulo"])
    ws_hausman.row_dimensions[row].height = 28
    row += 2

    # Explicação
    ws_hausman.cell(row, 1, "OBJETIVO DO TESTE").font = Font(bold=True, size=12)
    row += 1
    explicacao = (
        "O teste de Hausman verifica se os efeitos individuais são correlacionados "
        "com as variáveis explicativas. Se houver correlação, o modelo de Efeitos Fixos "
        "é preferível; caso contrário, Efeitos Aleatórios pode ser utilizado."
    )
    ws_hausman.cell(row, 1, explicacao)
    ws_hausman.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    row += 2

    # Hipóteses
    ws_hausman.cell(row, 1, "HIPÓTESES DO TESTE").font = Font(bold=True, size=12)
    row += 1
    ws_hausman.cell(row, 1, "H₀:").font = Font(bold=True)
    ws_hausman.cell(row, 2, "Efeitos individuais não correlacionados com regressores (RE consistente)")
    row += 1
    ws_hausman.cell(row, 1, "H₁:").font = Font(bold=True)
    ws_hausman.cell(row, 2, "Efeitos individuais correlacionados com regressores (FE preferível)")
    row += 2

    # Resultados
    ws_hausman.cell(row, 1, "RESULTADOS").font = Font(bold=True, size=12)
    row += 1
    
    resultados = [
        ("Estatística χ²", f"{hausman['estatistica']:.4f}"),
        ("Graus de Liberdade", hausman['graus_liberdade']),
        ("p-valor", f"{hausman['p_valor']:.4f}"),
    ]
    for label, val in resultados:
        ws_hausman.cell(row, 1, label).font = Font(bold=True)
        ws_hausman.cell(row, 2, val)
        row += 1
    row += 1

    # Decisão
    ws_hausman.cell(row, 1, "DECISÃO").font = Font(bold=True, size=12)
    row += 1
    
    if hausman['rejeita_h0']:
        decisao = "REJEITA H₀ (p < 0.05) → Usar EFEITOS FIXOS"
        cor = "006100"
    else:
        decisao = "NÃO REJEITA H₀ (p ≥ 0.05) → Pode usar EFEITOS ALEATÓRIOS"
        cor = "9C5700"
    
    ws_hausman.cell(row, 1, decisao).font = Font(bold=True, size=11, color=cor)
    row += 2

    # Interpretação adicional
    ws_hausman.cell(row, 1, "INTERPRETAÇÃO").font = Font(bold=True, size=12)
    row += 1
    if hausman['rejeita_h0']:
        interp = (
            "O teste indica que há correlação entre os efeitos individuais das empresas "
            "e as variáveis explicativas. Isso sugere que características não observadas "
            "das empresas (como cultura organizacional, qualidade da gestão) estão "
            "correlacionadas com BETA e outras variáveis. O modelo de Efeitos Fixos "
            "controla essas características e fornece estimativas consistentes."
        )
    else:
        interp = (
            "O teste não encontrou evidência de correlação entre os efeitos individuais "
            "e as variáveis explicativas. O modelo de Efeitos Aleatórios pode ser utilizado, "
            "pois é mais eficiente quando os efeitos individuais são verdadeiramente aleatórios."
        )
    ws_hausman.cell(row, 1, interp)
    ws_hausman.merge_cells(start_row=row, start_column=1, end_row=row+2, end_column=4)

    ws_hausman.column_dimensions["A"].width = 20
    ws_hausman.column_dimensions["B"].width = 60

    # =========================================================================
    # ABA 6: DIAGNÓSTICOS
    # =========================================================================
    ws_diag = wb.create_sheet("Diagnósticos")
    row = 1
    
    ws_diag.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    cell = ws_diag.cell(row, 1, "DIAGNÓSTICOS DO MODELO ESCOLHIDO")
    aplicar_estilo(cell, estilos["titulo"])
    ws_diag.row_dimensions[row].height = 28
    row += 2

    diagnosticos = diagnosticos_fe if hausman['rejeita_h0'] else diagnosticos_re

    # Normalidade
    ws_diag.cell(row, 1, "NORMALIDADE DOS RESÍDUOS").font = Font(bold=True)
    row += 1
    headers_diag = ["Teste", "Estatística", "p-valor", "Resultado"]
    for c, h in enumerate(headers_diag, 1):
        aplicar_estilo(ws_diag.cell(row, c, h), estilos["header"])
    row += 1
    
    norm_rows = [
        ("Jarque-Bera", diagnosticos["normalidade"]["jarque_bera_stat"], 
         diagnosticos["normalidade"]["jarque_bera_pvalue"], 
         "Normal" if diagnosticos["normalidade"]["jarque_bera_pvalue"] > 0.05 else "Não-normal"),
        ("Shapiro-Wilk", diagnosticos["normalidade"]["shapiro_stat"], 
         diagnosticos["normalidade"]["shapiro_pvalue"], 
         "Normal" if diagnosticos["normalidade"]["shapiro_pvalue"] > 0.05 else "Não-normal"),
    ]
    for idx, vals in enumerate(norm_rows):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        for c, v in enumerate(vals, 1):
            cell = ws_diag.cell(row, c, v)
            if isinstance(v, float):
                cell.number_format = "0.0000"
            aplicar_estilo(cell, estilo)
        row += 1
    row += 1

    # Métricas
    ws_diag.cell(row, 1, "MÉTRICAS DO MODELO").font = Font(bold=True)
    row += 1
    metricas_list = [
        ("R²", f"{diagnosticos['metricas']['r2']:.4f}"),
        ("N Observações", diagnosticos['metricas']['nobs']),
        ("N Entidades", diagnosticos['metricas']['n_entidades']),
        ("N Períodos", diagnosticos['metricas']['n_periodos']),
    ]
    for label, val in metricas_list:
        ws_diag.cell(row, 1, label).font = Font(bold=True)
        ws_diag.cell(row, 2, val)
        row += 1

    for col in range(1, 5):
        ws_diag.column_dimensions[get_column_letter(col)].width = 18

    # =========================================================================
    # ABA 7: VIF
    # =========================================================================
    ws_vif = wb.create_sheet("VIF")
    row = 1
    
    ws_vif.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    aplicar_estilo(ws_vif.cell(row, 1, "VARIANCE INFLATION FACTOR (VIF)"), estilos["titulo"])
    row += 2
    
    for c, h in enumerate(["Variável", "VIF", "Status"], 1):
        aplicar_estilo(ws_vif.cell(row, c, h), estilos["header"])
    row += 1
    
    vif_df = diagnosticos_fe["vif"]
    for idx, (_, r) in enumerate(vif_df.iterrows()):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        ws_vif.cell(row, 1, r["Variável"])
        ws_vif.cell(row, 2, r["VIF"]).number_format = "0.00"
        status = "ALTO" if r["VIF"] > 10 else "Moderado" if r["VIF"] > 5 else "OK"
        ws_vif.cell(row, 3, status)
        for c in range(1, 4):
            aplicar_estilo(ws_vif.cell(row, c), estilo)
        row += 1

    ws_vif.column_dimensions["A"].width = 15
    ws_vif.column_dimensions["B"].width = 12
    ws_vif.column_dimensions["C"].width = 12

    # =========================================================================
    # ABA 8: MATRIZ CORRELAÇÃO
    # =========================================================================
    ws_corr = wb.create_sheet("Matriz Correlação")
    row = 1
    
    df_reset = df_painel.reset_index()
    cols_corr = ["NE", "BETA"] + [c for c in VARIAVEIS_CONTROLE if c in df_reset.columns]
    corr_matrix = df_reset[cols_corr].corr()
    
    ws_corr.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(cols_corr)+1)
    aplicar_estilo(ws_corr.cell(row, 1, "MATRIZ DE CORRELAÇÃO"), estilos["titulo"])
    row += 2
    
    aplicar_estilo(ws_corr.cell(row, 1, ""), estilos["header"])
    for c_idx, var in enumerate(cols_corr, 2):
        aplicar_estilo(ws_corr.cell(row, c_idx, var), estilos["header"])
    row += 1
    
    for r_idx, var_row in enumerate(cols_corr):
        aplicar_estilo(ws_corr.cell(row, 1, var_row), estilos["header"])
        for c_idx, var_col in enumerate(cols_corr, 2):
            val = corr_matrix.loc[var_row, var_col]
            cell = ws_corr.cell(row, c_idx, val)
            cell.number_format = "0.0000"
            if abs(val) > 0.7 and var_row != var_col:
                cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            elif abs(val) > 0.5 and var_row != var_col:
                cell.fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        row += 1
    
    for c in range(1, len(cols_corr) + 2):
        ws_corr.column_dimensions[get_column_letter(c)].width = 10

    # =========================================================================
    # ABA 9: ESTATÍSTICAS DESCRITIVAS
    # =========================================================================
    ws_stats = wb.create_sheet("Estatísticas Descritivas")
    row = 1
    
    ws_stats.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    aplicar_estilo(ws_stats.cell(row, 1, "ESTATÍSTICAS DESCRITIVAS"), estilos["titulo"])
    row += 2
    
    df_reset = df_painel.reset_index()
    vars_stats = ["NE", "BETA", "VOL", "FIN_P", "SIZE", "LIQ", "AGE", "DS", "GOV", "DJSI", "LEV", "ROA", "LC", "CT", "IMOB"]
    vars_disp = [v for v in vars_stats if v in df_reset.columns]
    stats_df = df_reset[vars_disp].describe().T.reset_index()
    stats_df.columns = ["Variável", "N", "Média", "Desvio Padrão", "Mínimo", "25%", "50%", "75%", "Máximo"]
    
    for c_idx, h in enumerate(stats_df.columns, 1):
        aplicar_estilo(ws_stats.cell(row, c_idx, h), estilos["header"])
    row += 1
    
    for idx, (_, r) in enumerate(stats_df.iterrows()):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        for c_idx, val in enumerate(r, 1):
            cell = ws_stats.cell(row, c_idx, val if pd.notna(val) else "-")
            if c_idx == 1:
                cell.font = Font(bold=True)
            elif c_idx == 2:
                cell.value = int(val)
            else:
                cell.number_format = "0.0000"
            aplicar_estilo(cell, estilo)
        row += 1

    ws_stats.column_dimensions["A"].width = 12
    for col in range(2, 10):
        ws_stats.column_dimensions[get_column_letter(col)].width = 14

    # =========================================================================
    # ABA 10: DADOS POR EMPRESA
    # =========================================================================
    ws_emp = wb.create_sheet("Dados por Empresa")
    row = 1
    
    ws_emp.merge_cells(start_row=row, start_column=1, end_row=row, end_column=18)
    aplicar_estilo(ws_emp.cell(row, 1, "DADOS AGREGADOS POR EMPRESA (MÉDIAS)"), estilos["titulo"])
    row += 2
    
    df_reset = df_painel.reset_index()
    colunas_numericas = ["NE", "BETA", "VOL", "FIN_P", "SIZE", "LIQ", "AGE", "DS", "GOV", "DJSI", "LEV", "ROA", "LC", "CT", "IMOB"]
    cols_disp = [c for c in colunas_numericas if c in df_reset.columns]
    df_medias = df_reset.groupby("Ticker")[cols_disp].mean().reset_index()
    
    anos = df_reset.groupby("Ticker")["Ano"].agg(["min", "max", "count"]).reset_index()
    anos.columns = ["Ticker", "Ano_Inicio", "Ano_Fim", "N_Anos"]
    df_medias = df_medias.merge(anos, on="Ticker", how="left")
    
    headers_emp = ["Ticker", "Ano Início", "Ano Fim", "N Anos"] + [f"{c} (média)" for c in cols_disp]
    for c_idx, h in enumerate(headers_emp, 1):
        aplicar_estilo(ws_emp.cell(row, c_idx, h), estilos["header"])
    row += 1
    
    for idx, (_, r) in enumerate(df_medias.iterrows()):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        c = 1
        ws_emp.cell(row, c, r["Ticker"]).font = Font(bold=True)
        aplicar_estilo(ws_emp.cell(row, c), estilo)
        c += 1
        ws_emp.cell(row, c, int(r["Ano_Inicio"]) if pd.notna(r.get("Ano_Inicio")) else "-")
        aplicar_estilo(ws_emp.cell(row, c), estilo)
        c += 1
        ws_emp.cell(row, c, int(r["Ano_Fim"]) if pd.notna(r.get("Ano_Fim")) else "-")
        aplicar_estilo(ws_emp.cell(row, c), estilo)
        c += 1
        ws_emp.cell(row, c, int(r["N_Anos"]) if pd.notna(r.get("N_Anos")) else "-")
        aplicar_estilo(ws_emp.cell(row, c), estilo)
        c += 1
        for var in cols_disp:
            ws_emp.cell(row, c, r[var] if pd.notna(r[var]) else "-").number_format = "0.0000"
            aplicar_estilo(ws_emp.cell(row, c), estilo)
            c += 1
        row += 1

    ws_emp.column_dimensions["A"].width = 12

    # Salvar
    wb.save(arquivo_saida)
    print("   ✓ Arquivo salvo com sucesso!")
    print(f"   ✓ Abas criadas: {len(wb.sheetnames)}")


# =============================================================================
# MAIN
# =============================================================================

def main():
    print("\n" + "=" * 80)
    print("🔬 ANÁLISE DE REGRESSÃO - H1 (VERSÃO 4) - DADOS EM PAINEL")
    print("=" * 80)
    print("""
HIPÓTESE:
H1: Empresas com maior sensibilidade ao mercado (BETA) tendem a apresentar
    níveis mais elevados de disclosure financeiro (NE).

MODELO:
    NE_i,t = α_i + β₀·BETA_i,t + Σβ_k·Controles + ε_i,t

CONTROLES: VOL, FIN_P, SIZE, LIQ, AGE, DS, GOV, DJSI, LEV, ROA, LC, CT, IMOB

PROCEDIMENTO:
    1. Estimar Pooled OLS
    2. Estimar Efeitos Fixos (FE)
    3. Estimar Efeitos Aleatórios (RE)
    4. Teste de Hausman (FE vs RE)
""")

    # Carregar dados
    df = carregar_dados(ARQUIVO_EXCEL)
    
    # Preparar painel
    print("\n" + "=" * 80)
    print("📊 PREPARANDO DADOS EM PAINEL")
    print("=" * 80)
    
    df_painel = preparar_painel(df)
    vars_controle = [c for c in VARIAVEIS_CONTROLE if c in df_painel.columns]
    
    n_entidades = df_painel.index.get_level_values(0).nunique()
    n_periodos = df_painel.index.get_level_values(1).nunique()
    n_obs = len(df_painel)
    
    print(f"\n   Estrutura do Painel:")
    print(f"      N Observações: {n_obs}")
    print(f"      N Entidades (empresas): {n_entidades}")
    print(f"      N Períodos (anos): {n_periodos}")
    print(f"      Tipo: {'Balanceado' if n_obs == n_entidades * n_periodos else 'Desbalanceado'}")
    print(f"      Variáveis de controle: {len(vars_controle)}")

    # Estimar modelos
    print("\n" + "=" * 80)
    print("📈 ESTIMANDO MODELOS")
    print("=" * 80)
    
    print("\n   1. Pooled OLS...")
    modelo_pooled = estimar_pooled_ols(df_painel, vars_controle)
    print(f"      R²: {modelo_pooled.rsquared:.4f}")
    
    print("\n   2. Efeitos Fixos (FE)...")
    modelo_fe = estimar_efeitos_fixos(df_painel, vars_controle)
    print(f"      R² Within: {modelo_fe.rsquared_within:.4f}" if hasattr(modelo_fe, 'rsquared_within') else f"      R²: {modelo_fe.rsquared:.4f}")
    
    print("\n   3. Efeitos Aleatórios (RE)...")
    modelo_re = estimar_efeitos_aleatorios(df_painel, vars_controle)
    print(f"      R²: {modelo_re.rsquared:.4f}")

    # Teste de Hausman
    print("\n" + "=" * 80)
    print("🧪 TESTE DE HAUSMAN")
    print("=" * 80)
    
    hausman = teste_hausman(modelo_fe, modelo_re)
    
    print(f"\n   Estatística χ²: {hausman['estatistica']:.4f}")
    print(f"   Graus de liberdade: {hausman['graus_liberdade']}")
    print(f"   p-valor: {hausman['p_valor']:.4f}")
    print(f"\n   Decisão: ", end="")
    if hausman['rejeita_h0']:
        print("REJEITA H₀ → Usar EFEITOS FIXOS")
    else:
        print("NÃO REJEITA H₀ → Pode usar EFEITOS ALEATÓRIOS")

    # Resultados do modelo escolhido
    print("\n" + "=" * 80)
    print("📊 RESULTADOS DO MODELO ESCOLHIDO")
    print("=" * 80)
    
    modelo_escolhido = modelo_fe if hausman['rejeita_h0'] else modelo_re
    nome_modelo = "Efeitos Fixos (FE)" if hausman['rejeita_h0'] else "Efeitos Aleatórios (RE)"
    
    print(f"\n   Modelo: {nome_modelo}")
    print(f"   R²: {modelo_escolhido.rsquared:.4f}")
    
    beta_coef = modelo_escolhido.params["BETA"]
    beta_p = modelo_escolhido.pvalues["BETA"]
    signif = "***" if beta_p < 0.01 else "**" if beta_p < 0.05 else "*" if beta_p < 0.10 else "NS"
    
    print(f"\n   Coeficiente BETA: {beta_coef:.6f}")
    print(f"   p-valor: {beta_p:.4f} {signif}")
    
    if beta_p < 0.05:
        print("\n   ✅ H1 SUPORTADA: BETA afeta significativamente NE")
    elif beta_p < 0.10:
        print("\n   ⚠️  H1 MARGINALMENTE SUPORTADA (p < 0.10)")
    else:
        print("\n   ❌ H1 NÃO SUPORTADA estatisticamente")

    # Diagnósticos
    diagnosticos_fe = executar_diagnosticos_painel(modelo_fe, df_painel, vars_controle)
    diagnosticos_re = executar_diagnosticos_painel(modelo_re, df_painel, vars_controle)

    # Salvar Excel
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    arquivo_saida = os.path.join(SCRIPT_DIR, f"resultado_regressao_h1_v4_{timestamp}.xlsx")
    
    salvar_resultados_excel(
        modelo_pooled,
        modelo_fe,
        modelo_re,
        hausman,
        df_painel,
        diagnosticos_fe,
        diagnosticos_re,
        arquivo_saida
    )

    print("\n" + "=" * 80)
    print("✅ ANÁLISE CONCLUÍDA!")
    print("=" * 80)


if __name__ == "__main__":
    main()
