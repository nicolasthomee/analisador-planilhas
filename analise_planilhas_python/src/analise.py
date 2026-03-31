"""
analise.py — Núcleo de análise dos dados
==========================================
Responsável por: detectar problemas, calcular métricas,
identificar outliers e variações de digitação.
"""

import pandas as pd
import numpy as np
from typing import Dict, List, Any, Optional, Tuple
import logging

from utils import configurar_logger, formatar_numero

logger = configurar_logger()


# ─────────────────────────────────────────
# Funções auxiliares internas
# ─────────────────────────────────────────

def _detectar_coluna(df: pd.DataFrame, candidatos: List[str]) -> Optional[str]:
    """
    Procura, sem diferenciar maiúsculas/minúsculas, a primeira coluna
    cujo nome corresponda a um dos candidatos fornecidos.
    """
    colunas_lower = {c.lower(): c for c in df.columns}
    for candidato in candidatos:
        if candidato.lower() in colunas_lower:
            return colunas_lower[candidato.lower()]
    return None


def _colunas_numericas(df: pd.DataFrame) -> List[str]:
    """Retorna lista de colunas com dtype numérico."""
    return df.select_dtypes(include=[np.number]).columns.tolist()


# ─────────────────────────────────────────
# Análise básica
# ─────────────────────────────────────────

def contar_registros(df: pd.DataFrame) -> int:
    """Retorna o total de linhas do DataFrame."""
    return len(df)


def listar_colunas(df: pd.DataFrame) -> List[str]:
    """Retorna a lista de nomes de colunas."""
    return df.columns.tolist()


def detectar_nulos(df: pd.DataFrame) -> Dict[str, int]:
    """
    Detecta valores nulos (NaN, None) por coluna.

    Returns:
        Dicionário {coluna: quantidade_nulos} apenas para colunas com nulos.
    """
    nulos = df.isnull().sum()
    return {col: int(qtd) for col, qtd in nulos.items() if qtd > 0}


def detectar_duplicatas(df: pd.DataFrame) -> Tuple[int, pd.DataFrame]:
    """
    Detecta registros completamente duplicados.

    Returns:
        Tupla (quantidade_duplicatas, DataFrame_com_duplicatas).
    """
    duplicatas = df[df.duplicated(keep=False)]
    return len(df[df.duplicated()]), duplicatas


def detectar_negativos(df: pd.DataFrame) -> Dict[str, int]:
    """
    Detecta valores negativos em colunas numéricas.

    Returns:
        Dicionário {coluna: quantidade_negativos}.
    """
    resultado: Dict[str, int] = {}
    for col in _colunas_numericas(df):
        qtd = int((df[col] < 0).sum())
        if qtd > 0:
            resultado[col] = qtd
    return resultado


# ─────────────────────────────────────────
# Cálculos e agregações
# ─────────────────────────────────────────

def criar_coluna_total(
    df: pd.DataFrame,
    col_quantidade: Optional[str] = None,
    col_preco: Optional[str] = None
) -> Tuple[pd.DataFrame, str]:
    """
    Cria (ou recalcula) a coluna 'total' = quantidade * preco.

    Args:
        df: DataFrame de entrada.
        col_quantidade: Nome da coluna de quantidade (autodetectado se None).
        col_preco: Nome da coluna de preço (autodetectado se None).

    Returns:
        Tupla (DataFrame com coluna 'total', mensagem de status).
    """
    df = df.copy()

    if col_quantidade is None:
        col_quantidade = _detectar_coluna(df, ["quantidade", "qty", "qtd", "amount"])
    if col_preco is None:
        col_preco = _detectar_coluna(df, ["preco", "price", "valor", "value", "custo"])

    if col_quantidade and col_preco:
        df["total"] = pd.to_numeric(df[col_quantidade], errors="coerce") * \
                      pd.to_numeric(df[col_preco], errors="coerce")
        logger.info(f"   💰 Coluna 'total' calculada: {col_quantidade} × {col_preco}")
        return df, f"total = {col_quantidade} × {col_preco}"
    else:
        faltando = []
        if not col_quantidade:
            faltando.append("quantidade")
        if not col_preco:
            faltando.append("preco")
        msg = f"Colunas não encontradas: {', '.join(faltando)}"
        logger.warning(f"   ⚠️  {msg}")
        return df, msg


def calcular_total_vendas(df: pd.DataFrame) -> float:
    """Retorna a soma da coluna 'total' (se existir)."""
    if "total" in df.columns:
        return float(df["total"].sum(skipna=True))
    return 0.0


def agrupar_por_produto(
    df: pd.DataFrame,
    col_produto: Optional[str] = None
) -> Optional[pd.DataFrame]:
    """
    Agrupa as vendas por produto calculando total de vendas e quantidade.

    Args:
        df: DataFrame com coluna 'total'.
        col_produto: Nome da coluna de produto (autodetectado se None).

    Returns:
        DataFrame agrupado ou None se coluna não encontrada.
    """
    if col_produto is None:
        col_produto = _detectar_coluna(
            df, ["produto", "product", "item", "descricao", "nome", "name"]
        )

    if col_produto is None:
        logger.warning("   ⚠️  Coluna de produto não encontrada para agrupamento.")
        return None

    agg: Dict[str, Any] = {}
    if "total" in df.columns:
        agg["total"] = "sum"

    col_qty = _detectar_coluna(df, ["quantidade", "qty", "qtd"])
    if col_qty:
        agg[col_qty] = "sum"

    if not agg:
        return None

    agrupado = (
        df.groupby(col_produto, as_index=False)
        .agg(agg)
        .sort_values("total", ascending=False)
        .reset_index(drop=True)
    )
    agrupado.columns = [col_produto, "total_vendas"] + (
        ["total_quantidade"] if col_qty else []
    )
    return agrupado


# ─────────────────────────────────────────
# Detecção inteligente
# ─────────────────────────────────────────

def detectar_outliers(df: pd.DataFrame, desvios: float = 3.0) -> Dict[str, List[int]]:
    """
    Detecta outliers usando o critério de Z-score (|z| > desvios).

    Args:
        df: DataFrame a analisar.
        desvios: Número de desvios-padrão para considerar outlier (padrão: 3).

    Returns:
        Dicionário {coluna: [índices_dos_outliers]}.
    """
    resultado: Dict[str, List[int]] = {}

    for col in _colunas_numericas(df):
        serie = pd.to_numeric(df[col], errors="coerce").dropna()
        if len(serie) < 4:  # Mínimo para ter sentido estatístico
            continue

        media = serie.mean()
        desvio = serie.std()

        if desvio == 0:
            continue  # Todos os valores iguais, sem outliers

        z_scores = (serie - media) / desvio
        indices = z_scores[z_scores.abs() > desvios].index.tolist()

        if indices:
            resultado[col] = indices
            logger.info(f"   🔍 Outliers em '{col}': {len(indices)} registros")

    return resultado


def detectar_erros_digitacao(
    df: pd.DataFrame,
    col_produto: Optional[str] = None
) -> Dict[str, List[str]]:
    """
    Detecta possíveis erros de digitação: valores que diferem apenas em
    maiúsculas/minúsculas ou espaços extras (ex: 'camisa', 'Camisa', 'CAMISA').

    Args:
        df: DataFrame a analisar.
        col_produto: Coluna a verificar (autodetectada se None).

    Returns:
        Dicionário {valor_normalizado: [variações_encontradas]}.
    """
    if col_produto is None:
        col_produto = _detectar_coluna(
            df, ["produto", "product", "item", "descricao", "nome", "name"]
        )

    if col_produto is None or col_produto not in df.columns:
        return {}

    # Agrupa variações pela versão normalizada (lower + strip)
    variações: Dict[str, set] = {}
    for valor in df[col_produto].dropna().unique():
        chave = str(valor).strip().lower()
        if chave not in variações:
            variações[chave] = set()
        variações[chave].add(str(valor))

    # Retorna apenas grupos com mais de uma variação
    return {
        chave: sorted(lista)
        for chave, lista in variações.items()
        if len(lista) > 1
    }


# ─────────────────────────────────────────
# Análise completa (orquestra tudo)
# ─────────────────────────────────────────

def analisar_planilha(df: pd.DataFrame, config: dict) -> dict:
    """
    Executa a análise completa de um DataFrame.

    Args:
        df: DataFrame a analisar.
        config: Configurações do projeto (de config.json).

    Returns:
        Dicionário com todos os resultados da análise.
    """
    logger.info("   🔬 Iniciando análise...")

    # 1. Criar coluna total
    df, msg_total = criar_coluna_total(df)

    # 2. Coletar todos os resultados
    resultado = {
        # Metadados
        "total_registros": contar_registros(df),
        "colunas": listar_colunas(df),

        # Problemas de qualidade
        "nulos": detectar_nulos(df),
        "duplicatas_qtd": detectar_duplicatas(df)[0],
        "duplicatas_df": detectar_duplicatas(df)[1],
        "negativos": detectar_negativos(df),

        # Cálculos
        "df_tratado": df,
        "msg_total": msg_total,
        "total_vendas": calcular_total_vendas(df),
        "agrupado_produto": agrupar_por_produto(df),

        # Detecção inteligente
        "outliers": detectar_outliers(df, config.get("outlier_desvios", 3)),
        "erros_digitacao": detectar_erros_digitacao(df),
    }

    # Resumo de alertas
    alertas = _gerar_alertas(resultado)
    resultado["alertas"] = alertas

    logger.info(f"   ✅ Análise concluída. {len(alertas)} alerta(s) gerado(s).")
    return resultado


def _gerar_alertas(resultado: dict) -> List[str]:
    """Gera lista de alertas com base nos problemas detectados."""
    alertas: List[str] = []

    if resultado["nulos"]:
        total_nulos = sum(resultado["nulos"].values())
        alertas.append(f"⚠️  {total_nulos} valor(es) nulo(s) encontrado(s) em {len(resultado['nulos'])} coluna(s).")

    if resultado["duplicatas_qtd"] > 0:
        alertas.append(f"⚠️  {resultado['duplicatas_qtd']} registro(s) duplicado(s) detectado(s).")

    if resultado["negativos"]:
        for col, qtd in resultado["negativos"].items():
            alertas.append(f"⚠️  {qtd} valor(es) negativo(s) na coluna '{col}'.")

    if resultado["outliers"]:
        for col, indices in resultado["outliers"].items():
            alertas.append(f"🔍 {len(indices)} outlier(s) na coluna '{col}' (índices: {indices[:5]}{'...' if len(indices) > 5 else ''}).")

    if resultado["erros_digitacao"]:
        for chave, variacoes in resultado["erros_digitacao"].items():
            alertas.append(f"✏️  Possível erro de digitação: {variacoes} (variações de '{chave}').")

    if not alertas:
        alertas.append("✅ Nenhum problema crítico encontrado.")

    return alertas
