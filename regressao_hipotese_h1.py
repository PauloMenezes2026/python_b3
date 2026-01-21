#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SCRIPT DE REGRESSÃO PARA TESTE DA HIPÓTESE H1 
=============================================

Hipótese de Pesquisa:
H1: Quanto maior o nível de disclosure financeiro (N.E.), maior é o risco
    sistemático (BETA) das ações das companhias listadas na B3, devido à maior
    integração informacional ao mercado.

Modelo de Regressão (único):
    BETA = α + β0·NE + β1·VOL + β2·FIN_P + β3·SIZE + β4·LIQ + β5·AGE + β6·DS
           + β7·COMAUD + β8·GOV + β9·DJSI + β10·LEV + β11·ROA + β12·LC
           + β13·CT + β14·IMOB + ε
"""

import os
import warnings
from datetime import datetime

import numpy as np
import openpyxl
import pandas as pd
import statsmodels.api as sm
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from scipy.stats import jarque_bera, shapiro
from statsmodels.stats.diagnostic import (
    acorr_breusch_godfrey,
    het_breuschpagan,
    het_white,
)
from statsmodels.stats.outliers_influence import reset_ramsey, variance_inflation_factor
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
    3: "BETA", 
    4: "VOL",   
    5: "NE",   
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

VARIAVEIS_CONTROLE = [
    "VOL",
    "FIN_P",
    "SIZE",
    "LIQ",
    "AGE",
    "DS",
    "COMAUD",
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

    df = df.drop(columns=["ERRO", "Disclosure"], errors="ignore")

    df = df.dropna(subset=[c for c in variaveis_usadas if c in df.columns])

    if "Ano" in df.columns:
        df["Ano"] = pd.to_numeric(df["Ano"], errors="coerce")

    print(f"   ✓ {len(df)} observações carregadas")
    if "Ano" in df.columns:
        anos = sorted([int(a) for a in df["Ano"].dropna().unique()])
        print(f"   ✓ Anos: {anos}")
    print(f"   ✓ Tickers únicos: {df['Ticker'].nunique()}")

    return df


# =============================================================================
# DIAGNÓSTICOS
# =============================================================================

def teste_normalidade(residuos: np.ndarray) -> dict:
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


def teste_heterocedasticidade(modelo_ols) -> dict:
    bp_stat, bp_pvalue, _, _ = het_breuschpagan(modelo_ols.resid, modelo_ols.model.exog)
    white = {"estatistica": None, "p_valor": None, "erro": None}
    try:
        w_stat, w_pvalue, _, _ = het_white(modelo_ols.resid, modelo_ols.model.exog)
        white.update({"estatistica": w_stat, "p_valor": w_pvalue})
    except Exception as exc:
        white["erro"] = str(exc)
    return {
        "breusch_pagan": {"estatistica": bp_stat, "p_valor": bp_pvalue},
        "white": white,
    }


def teste_autocorrelacao(modelo_ols) -> dict:
    dw_stat = durbin_watson(modelo_ols.resid)
    bg_stat, bg_pvalue, _, _ = acorr_breusch_godfrey(modelo_ols, nlags=1)
    return {
        "durbin_watson": dw_stat,
        "breusch_godfrey": {"estatistica": bg_stat, "p_valor": bg_pvalue},
    }


def teste_reset(modelo_ols) -> dict:
    reset_result = reset_ramsey(modelo_ols, degree=2)
    return {"estatistica": reset_result.statistic, "p_valor": reset_result.pvalue}


def calcular_vif(modelo_ols) -> pd.DataFrame:
    X_df = pd.DataFrame(modelo_ols.model.exog, columns=modelo_ols.model.exog_names)
    if "const" in X_df.columns:
        X_df = X_df.drop(columns=["const"])
    vif_data = pd.DataFrame()
    vif_data["Variável"] = X_df.columns
    vif_data["VIF"] = [variance_inflation_factor(X_df.values, i) for i in range(X_df.shape[1])]
    return vif_data.sort_values("VIF", ascending=False)


def executar_diagnosticos(modelo_ols) -> dict:
    return {
        "normalidade": teste_normalidade(modelo_ols.resid),
        "heterocedasticidade": teste_heterocedasticidade(modelo_ols),
        "autocorrelacao": teste_autocorrelacao(modelo_ols),
        "reset": teste_reset(modelo_ols),
        "vif": calcular_vif(modelo_ols),
        "metricas": {
            "r2": modelo_ols.rsquared,
            "r2_adj": modelo_ols.rsquared_adj,
            "f_stat": modelo_ols.fvalue,
            "f_pvalue": modelo_ols.f_pvalue,
            "aic": modelo_ols.aic,
            "bic": modelo_ols.bic,
            "nobs": modelo_ols.nobs,
        },
    }


# =============================================================================
# EXCEL
# =============================================================================

def criar_estilos():
    return {
        "titulo": {
            "font": Font(bold=True, size=14, color="FFFFFF"),
            "fill": PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid"),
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
    }


def salvar_resultados_excel(modelo_ols, modelo_robust, df: pd.DataFrame, diagnosticos: dict, arquivo_saida: str):
    print(f"\n💾 Salvando resultados em: {os.path.abspath(arquivo_saida)}")

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    estilos = criar_estilos()

    def aplicar_estilo(cell, estilo_dict):
        for prop, val in estilo_dict.items():
            setattr(cell, prop, val)

    # ---------------------------------------------------------------------
    # ABA 1: RESUMO
    ws_resumo = wb.create_sheet("Resumo do Modelo")
    row = 1
    ws_resumo.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    cell = ws_resumo.cell(row, 1)
    cell.value = "REGRESSÃO H1 - VERSÃO 3 (NE → BETA)"
    aplicar_estilo(cell, estilos["titulo"])
    ws_resumo.row_dimensions[row].height = 28
    row += 2

    info = [
        ("Variável Dependente", "BETA (Risco Sistemático)"),
        ("Variável Independente", "NE (Nível de Evidenciação)"),
        ("Controles", ", ".join(VARIAVEIS_CONTROLE)),
        ("N Observações", int(modelo_ols.nobs)),
        ("R²", f"{modelo_ols.rsquared:.4f}"),
        ("R² Ajustado", f"{modelo_ols.rsquared_adj:.4f}"),
        ("F-statistic", f"{modelo_ols.fvalue:.4f}"),
        ("Prob(F)", f"{modelo_ols.f_pvalue:.4e}"),
        ("AIC", f"{modelo_ols.aic:.2f}"),
        ("BIC", f"{modelo_ols.bic:.2f}"),
    ]
    for label, val in info:
        ws_resumo.cell(row, 1, label).font = Font(bold=True)
        ws_resumo.cell(row, 2, val)
        row += 1

    row += 1
    ws_resumo.cell(row, 1, "Coeficiente NE (robusto)").font = Font(bold=True, size=12)
    row += 1
    ne_coef = modelo_robust.params["NE"]
    ne_se = modelo_robust.bse["NE"]
    ne_p = modelo_robust.pvalues["NE"]
    ne_t = modelo_robust.tvalues["NE"]
    ws_resumo.cell(row, 1, "Coeficiente").font = Font(bold=True)
    ws_resumo.cell(row, 2, f"{ne_coef:.6f}")
    row += 1
    ws_resumo.cell(row, 1, "Erro Padrão (HC3)").font = Font(bold=True)
    ws_resumo.cell(row, 2, f"{ne_se:.6f}")
    row += 1
    ws_resumo.cell(row, 1, "t-value").font = Font(bold=True)
    ws_resumo.cell(row, 2, f"{ne_t:.4f}")
    row += 1
    ws_resumo.cell(row, 1, "p-valor").font = Font(bold=True)
    signif = "***" if ne_p < 0.01 else "**" if ne_p < 0.05 else "*" if ne_p < 0.10 else "NS"
    ws_resumo.cell(row, 2, f"{ne_p:.4f} {signif}")
    row += 1
    ci_low, ci_high = modelo_robust.conf_int().loc["NE"]
    ws_resumo.cell(row, 1, "IC 95%").font = Font(bold=True)
    ws_resumo.cell(row, 2, f"[{ci_low:.6f}, {ci_high:.6f}]")

    ws_resumo.column_dimensions["A"].width = 28
    ws_resumo.column_dimensions["B"].width = 40

    # ---------------------------------------------------------------------
    # ABA 2: COEFICIENTES
    ws_coef = wb.create_sheet("Coeficientes")
    row = 1
    ws_coef.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    cell = ws_coef.cell(row, 1)
    cell.value = "COEFICIENTES (ERROS ROBUSTOS HC3)"
    aplicar_estilo(cell, estilos["titulo"])
    ws_coef.row_dimensions[row].height = 28
    row += 2

    headers = ["Variável", "Coef", "Erro Padrão", "t", "p", "IC Inf", "IC Sup"]
    for c, h in enumerate(headers, 1):
        cell = ws_coef.cell(row, c, h)
        aplicar_estilo(cell, estilos["header"])
    row += 1

    conf_int = modelo_robust.conf_int()
    for idx, var in enumerate(modelo_robust.params.index):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        ws_coef.cell(row, 1, var)
        ws_coef.cell(row, 2, modelo_robust.params[var]).number_format = "0.000000"
        ws_coef.cell(row, 3, modelo_robust.bse[var]).number_format = "0.000000"
        ws_coef.cell(row, 4, modelo_robust.tvalues[var]).number_format = "0.0000"
        pval = modelo_robust.pvalues[var]
        ws_coef.cell(row, 5, pval).number_format = "0.0000"
        ws_coef.cell(row, 6, conf_int.loc[var, 0]).number_format = "0.000000"
        ws_coef.cell(row, 7, conf_int.loc[var, 1]).number_format = "0.000000"
        for col in range(1, 8):
            aplicar_estilo(ws_coef.cell(row, col), estilo)
        row += 1

    for col in range(1, 8):
        ws_coef.column_dimensions[get_column_letter(col)].width = 15

    # ---------------------------------------------------------------------
    # ABA 3: DIAGNÓSTICOS
    ws_diag = wb.create_sheet("Diagnósticos")
    row = 1
    ws_diag.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    cell = ws_diag.cell(row, 1)
    cell.value = "DIAGNÓSTICOS"
    aplicar_estilo(cell, estilos["titulo"])
    ws_diag.row_dimensions[row].height = 28
    row += 2

    # Normalidade
    ws_diag.cell(row, 1, "NORMALIDADE").font = Font(bold=True)
    ws_diag.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    row += 1
    norm_rows = [
        ("Jarque-Bera", diagnosticos["normalidade"]["jarque_bera_stat"], diagnosticos["normalidade"]["jarque_bera_pvalue"], "Normal" if diagnosticos["normalidade"]["jarque_bera_pvalue"] > 0.05 else "Não-normal"),
        ("Shapiro-Wilk", diagnosticos["normalidade"]["shapiro_stat"], diagnosticos["normalidade"]["shapiro_pvalue"], "Normal" if diagnosticos["normalidade"]["shapiro_pvalue"] > 0.05 else "Não-normal"),
    ]
    headers_diag = ["Teste", "Estatística", "p-valor", "Resultado"]
    for c, h in enumerate(headers_diag, 1):
        aplicar_estilo(ws_diag.cell(row, c, h), estilos["header"])
    row += 1
    for idx, vals in enumerate(norm_rows):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        for c, v in enumerate(vals, 1):
            cell = ws_diag.cell(row, c, v)
            if isinstance(v, (int, float)):
                cell.number_format = "0.0000"
            aplicar_estilo(cell, estilo)
        row += 1

    row += 1
    # Heterocedasticidade
    ws_diag.cell(row, 1, "HETEROCEDASTICIDADE").font = Font(bold=True)
    ws_diag.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    row += 1
    het_rows = [
        ("Breusch-Pagan", diagnosticos["heterocedasticidade"]["breusch_pagan"]["estatistica"], diagnosticos["heterocedasticidade"]["breusch_pagan"]["p_valor"], "Homocedasticidade" if diagnosticos["heterocedasticidade"]["breusch_pagan"]["p_valor"] > 0.05 else "Heterocedasticidade"),
    ]
    if diagnosticos["heterocedasticidade"]["white"]["erro"] is None:
        het_rows.append(
            (
                "White",
                diagnosticos["heterocedasticidade"]["white"]["estatistica"],
                diagnosticos["heterocedasticidade"]["white"]["p_valor"],
                "Homocedasticidade" if diagnosticos["heterocedasticidade"]["white"]["p_valor"] > 0.05 else "Heterocedasticidade",
            )
        )
    for c, h in enumerate(headers_diag, 1):
        aplicar_estilo(ws_diag.cell(row, c, h), estilos["header"])
    row += 1
    for idx, vals in enumerate(het_rows):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        for c, v in enumerate(vals, 1):
            cell = ws_diag.cell(row, c, v)
            if isinstance(v, (int, float)):
                cell.number_format = "0.0000"
            aplicar_estilo(cell, estilo)
        row += 1

    row += 1
    # Autocorrelação
    ws_diag.cell(row, 1, "AUTOCORRELAÇÃO").font = Font(bold=True)
    ws_diag.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    row += 1
    auto_rows = [
        ("Durbin-Watson", diagnosticos["autocorrelacao"]["durbin_watson"], "-", "Sem autocorrelação" if 1.5 <= diagnosticos["autocorrelacao"]["durbin_watson"] <= 2.5 else "Possível autocorrelação"),
        ("Breusch-Godfrey", diagnosticos["autocorrelacao"]["breusch_godfrey"]["estatistica"], diagnosticos["autocorrelacao"]["breusch_godfrey"]["p_valor"], "Sem autocorrelação" if diagnosticos["autocorrelacao"]["breusch_godfrey"]["p_valor"] > 0.05 else "Autocorrelação"),
    ]
    for c, h in enumerate(headers_diag, 1):
        aplicar_estilo(ws_diag.cell(row, c, h), estilos["header"])
    row += 1
    for idx, vals in enumerate(auto_rows):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        for c, v in enumerate(vals, 1):
            cell = ws_diag.cell(row, c, v)
            if isinstance(v, (int, float)) and v != "-":
                cell.number_format = "0.0000"
            aplicar_estilo(cell, estilo)
        row += 1

    row += 1
    # RESET
    ws_diag.cell(row, 1, "ESPECIFICAÇÃO (RESET)").font = Font(bold=True)
    ws_diag.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
    row += 1
    reset_rows = [
        ("Ramsey RESET", diagnosticos["reset"]["estatistica"], diagnosticos["reset"]["p_valor"], "Adequado" if diagnosticos["reset"]["p_valor"] > 0.05 else "Má especificação"),
    ]
    for c, h in enumerate(headers_diag, 1):
        aplicar_estilo(ws_diag.cell(row, c, h), estilos["header"])
    row += 1
    for idx, vals in enumerate(reset_rows):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        for c, v in enumerate(vals, 1):
            cell = ws_diag.cell(row, c, v)
            if isinstance(v, (int, float)):
                cell.number_format = "0.0000"
            aplicar_estilo(cell, estilo)
        row += 1

    for col in range(1, 5):
        ws_diag.column_dimensions[get_column_letter(col)].width = 18

    # ---------------------------------------------------------------------
    # ABA 4: VIF
    ws_vif = wb.create_sheet("VIF")
    row = 1
    ws_vif.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
    aplicar_estilo(ws_vif.cell(row, 1, "VARIANCE INFLATION FACTOR"), estilos["titulo"])
    row += 2
    for c, h in enumerate(["Variável", "VIF", "Status"], 1):
        aplicar_estilo(ws_vif.cell(row, c, h), estilos["header"])
    row += 1
    vif_df = diagnosticos["vif"]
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

    # ---------------------------------------------------------------------
    # ABA 5: MATRIZ CORRELAÇÃO
    ws_corr = wb.create_sheet("Matriz Correlação")
    row = 1
    cols_corr = ["BETA", "NE"] + VARIAVEIS_CONTROLE
    cols_corr = [c for c in cols_corr if c in df.columns]
    corr_matrix = df[cols_corr].corr()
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
            aplicar_estilo(cell, estilos["dado_par"] if r_idx % 2 == 0 else estilos["dado_impar"])
        row += 1
    for c in range(1, len(cols_corr) + 2):
        ws_corr.column_dimensions[get_column_letter(c)].width = 10

    # ---------------------------------------------------------------------
    # ABA 6: DADOS POR EMPRESA (MÉDIAS)
    ws_emp = wb.create_sheet("Dados por Empresa")
    row = 1
    ws_emp.merge_cells(start_row=row, start_column=1, end_row=row, end_column=18)
    aplicar_estilo(ws_emp.cell(row, 1, "DADOS AGREGADOS POR EMPRESA (MÉDIAS)"), estilos["titulo"])
    row += 2
    colunas_numericas = ["BETA", "VOL", "NE", "FIN_P", "SIZE", "LIQ", "AGE", "DS", "COMAUD", "GOV", "DJSI", "LEV", "ROA", "LC", "CT", "IMOB"]
    cols_disp = [c for c in colunas_numericas if c in df.columns]
    df_medias = df.groupby("Ticker")[cols_disp].mean().reset_index()
    if "Ano" in df.columns:
        anos = df.groupby("Ticker")["Ano"].agg(["min", "max", "count"]).reset_index()
        anos.columns = ["Ticker", "Ano_Inicio", "Ano_Fim", "N_Anos"]
        df_medias = df_medias.merge(anos, on="Ticker", how="left")
    headers_emp = ["Ticker"]
    if "Ano" in df.columns:
        headers_emp += ["Ano Início", "Ano Fim", "N Anos"]
    headers_emp += [f"{c} (média)" for c in cols_disp]
    for c_idx, h in enumerate(headers_emp, 1):
        aplicar_estilo(ws_emp.cell(row, c_idx, h), estilos["header"])
    row += 1
    for idx, (_, r) in enumerate(df_medias.iterrows()):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        c = 1
        ws_emp.cell(row, c, r["Ticker"]).font = Font(bold=True); aplicar_estilo(ws_emp.cell(row, c), estilo); c += 1
        if "Ano" in df.columns:
            ws_emp.cell(row, c, int(r["Ano_Inicio"]) if pd.notna(r.get("Ano_Inicio")) else "-"); aplicar_estilo(ws_emp.cell(row, c), estilo); c += 1
            ws_emp.cell(row, c, int(r["Ano_Fim"]) if pd.notna(r.get("Ano_Fim")) else "-"); aplicar_estilo(ws_emp.cell(row, c), estilo); c += 1
            ws_emp.cell(row, c, int(r["N_Anos"]) if pd.notna(r.get("N_Anos")) else "-"); aplicar_estilo(ws_emp.cell(row, c), estilo); c += 1
        for var in cols_disp:
            ws_emp.cell(row, c, r[var] if pd.notna(r[var]) else "-").number_format = "0.0000"
            aplicar_estilo(ws_emp.cell(row, c), estilo)
            c += 1
        row += 1
    ws_emp.column_dimensions["A"].width = 12

    # ---------------------------------------------------------------------
    # ABA 7: DADOS POR EMPRESA-ANO
    ws_det = wb.create_sheet("Dados por Empresa-Ano")
    row = 1
    ws_det.merge_cells(start_row=row, start_column=1, end_row=row, end_column=18)
    aplicar_estilo(ws_det.cell(row, 1, "DADOS DETALHADOS POR EMPRESA E ANO"), estilos["titulo"])
    row += 2
    cols_export = ["Ticker", "Ano", "BETA", "NE", "VOL", "FIN_P", "SIZE", "LIQ", "AGE", "DS", "COMAUD", "GOV", "DJSI", "LEV", "ROA", "LC", "CT", "IMOB"]
    cols_export = [c for c in cols_export if c in df.columns]
    for c_idx, h in enumerate(cols_export, 1):
        aplicar_estilo(ws_det.cell(row, c_idx, h), estilos["header"])
    row += 1
    df_export = df[cols_export].sort_values(["Ticker"] + (["Ano"] if "Ano" in cols_export else []))
    for idx, (_, r) in enumerate(df_export.iterrows()):
        estilo = estilos["dado_par"] if idx % 2 == 0 else estilos["dado_impar"]
        for c_idx, col in enumerate(cols_export, 1):
            val = r[col]
            cell = ws_det.cell(row, c_idx, val if pd.notna(val) else "-")
            if col not in ["Ticker", "Ano"]:
                cell.number_format = "0.0000"
            aplicar_estilo(cell, estilo)
        row += 1
    ws_det.column_dimensions["A"].width = 12

    # ---------------------------------------------------------------------
    # ABA 8: ESTATÍSTICAS DESCRITIVAS
    ws_stats = wb.create_sheet("Estatísticas Descritivas")
    row = 1
    ws_stats.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    aplicar_estilo(ws_stats.cell(row, 1, "ESTATÍSTICAS DESCRITIVAS"), estilos["titulo"])
    row += 2
    vars_stats = ["BETA", "NE", "VOL", "FIN_P", "SIZE", "LIQ", "AGE", "DS", "COMAUD", "GOV", "DJSI", "LEV", "ROA", "LC", "CT", "IMOB"]
    vars_disp = [v for v in vars_stats if v in df.columns]
    stats_df = df[vars_disp].describe().T.reset_index()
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

    wb.save(arquivo_saida)
    print("   ✓ Arquivo salvo com sucesso!")
    print(f"   ✓ Abas criadas: {len(wb.sheetnames)}")


# =============================================================================
# MAIN
# =============================================================================

def main():
    print("\n" + "=" * 80)
    print("🔬 ANÁLISE DE REGRESSÃO - H1 (VERSÃO 3)")
    print("=" * 80)
    print(
        """
Modelo: BETA = α + β0·NE + controles
Controles: VOL, FIN_P, SIZE, LIQ, AGE, DS, COMAUD, GOV, DJSI, LEV, ROA, LC, CT, IMOB
"""
    )

    df = carregar_dados(ARQUIVO_EXCEL)

    # Preparar dados
    vars_modelo = ["BETA", "NE"] + [c for c in VARIAVEIS_CONTROLE if c in df.columns]
    df_model = df[vars_modelo].dropna()
    print(f"\n   Observações com dados completos: {len(df_model)}")
    y = df_model["BETA"]
    X = sm.add_constant(df_model.drop(columns=["BETA"]))

    # Estimar
    modelo_ols = sm.OLS(y, X).fit()
    modelo_robust = sm.OLS(y, X).fit(cov_type="HC3")

    print("\n" + "=" * 80)
    print("📊 RESULTADOS DO MODELO")
    print("=" * 80)
    print(f"R²: {modelo_ols.rsquared:.4f} | R² Ajustado: {modelo_ols.rsquared_adj:.4f}")
    print(f"F-statistic: {modelo_ols.fvalue:.4f} | Prob(F): {modelo_ols.f_pvalue:.4e}")
    ne_p = modelo_robust.pvalues["NE"]
    signif = "***" if ne_p < 0.01 else "**" if ne_p < 0.05 else "*" if ne_p < 0.10 else "NS"
    print(f"Coef NE (robusto): {modelo_robust.params['NE']:.6f} | p={ne_p:.4f} {signif}")

    diagnosticos = executar_diagnosticos(modelo_ols)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    arquivo_saida = os.path.join(SCRIPT_DIR, f"resultado_regressao_h1_v3_{timestamp}.xlsx")
    salvar_resultados_excel(modelo_ols, modelo_robust, df, diagnosticos, arquivo_saida)

    print("\n✅ ANÁLISE CONCLUÍDA!")

if __name__ == "__main__":
    main()
