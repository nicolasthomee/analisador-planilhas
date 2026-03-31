"""
leitor.py — Leitura de arquivos Excel
======================================
Responsável por: localizar arquivos .xlsx na pasta 'dados'
e carregá-los como DataFrames do pandas.
"""

import pandas as pd
from pathlib import Path
from typing import List, Dict, Optional, Tuple
import logging

from utils import get_dados_dir, configurar_logger

logger = configurar_logger()


# ─────────────────────────────────────────
# Localização de arquivos
# ─────────────────────────────────────────

def listar_arquivos_xlsx(pasta: Optional[Path] = None) -> List[Path]:
    """
    Lista todos os arquivos .xlsx dentro da pasta especificada.
    
    Args:
        pasta: Caminho da pasta. Se None, usa a pasta 'dados' padrão.
    
    Returns:
        Lista de objetos Path apontando para cada arquivo .xlsx encontrado.
    """
    if pasta is None:
        pasta = get_dados_dir()

    pasta = Path(pasta)

    if not pasta.exists():
        logger.warning(f"Pasta '{pasta}' não encontrada. Criando...")
        pasta.mkdir(parents=True, exist_ok=True)
        return []

    arquivos = sorted(pasta.glob("*.xlsx"))
    logger.info(f"📂 {len(arquivos)} arquivo(s) .xlsx encontrado(s) em '{pasta}'")
    return arquivos


# ─────────────────────────────────────────
# Carregamento de planilhas
# ─────────────────────────────────────────

def carregar_planilha(caminho: Path) -> Tuple[Optional[pd.DataFrame], str]:
    """
    Carrega um arquivo .xlsx como DataFrame do pandas.

    Args:
        caminho: Caminho completo do arquivo .xlsx.

    Returns:
        Tupla (DataFrame ou None, mensagem de status).
    """
    try:
        logger.info(f"📄 Lendo arquivo: {caminho.name}")
        df = pd.read_excel(caminho, engine="openpyxl")

        if df.empty:
            return None, f"Arquivo '{caminho.name}' está vazio."

        # Normaliza nomes de colunas: remove espaços extras
        df.columns = df.columns.str.strip()

        logger.info(f"   ✅ {len(df)} registros | {len(df.columns)} colunas")
        return df, "ok"

    except FileNotFoundError:
        msg = f"Arquivo não encontrado: {caminho}"
        logger.error(msg)
        return None, msg

    except Exception as e:
        msg = f"Erro ao ler '{caminho.name}': {e}"
        logger.error(msg)
        return None, msg


def carregar_todas_planilhas(pasta: Optional[Path] = None) -> Dict[str, pd.DataFrame]:
    """
    Carrega todos os arquivos .xlsx de uma pasta.

    Args:
        pasta: Caminho da pasta. Se None, usa 'dados/'.

    Returns:
        Dicionário {nome_arquivo: DataFrame}.
        Arquivos com erro são ignorados (com log de aviso).
    """
    arquivos = listar_arquivos_xlsx(pasta)

    if not arquivos:
        logger.warning("Nenhum arquivo .xlsx para processar.")
        return {}

    planilhas: Dict[str, pd.DataFrame] = {}

    for arquivo in arquivos:
        df, status = carregar_planilha(arquivo)
        if df is not None:
            planilhas[arquivo.name] = df
        else:
            logger.warning(f"⚠️  Ignorando '{arquivo.name}': {status}")

    logger.info(f"📊 {len(planilhas)}/{len(arquivos)} planilha(s) carregada(s) com sucesso.")
    return planilhas


# ─────────────────────────────────────────
# Preview rápido (útil para debug)
# ─────────────────────────────────────────

def preview_dataframe(df: pd.DataFrame, linhas: int = 5) -> str:
    """Retorna uma representação textual das primeiras linhas do DataFrame."""
    return df.head(linhas).to_string(index=False)
