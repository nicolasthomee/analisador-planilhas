"""
utils.py — Funções utilitárias do projeto
==========================================
Responsável por: logging, configuração, caminhos e helpers gerais.
"""

import os
import json
import logging
from datetime import datetime
from pathlib import Path
from typing import Optional

# ─────────────────────────────────────────
# Caminhos base do projeto
# ─────────────────────────────────────────

def get_base_dir() -> Path:
    """Retorna o diretório raiz do projeto, compatível com PyInstaller."""
    if getattr(__import__("sys"), "frozen", False):
        # Executando como .exe gerado pelo PyInstaller
        import sys
        return Path(sys.executable).parent
    else:
        # Executando como script Python normal
        return Path(__file__).resolve().parent.parent


def get_dados_dir() -> Path:
    """Retorna o caminho da pasta 'dados'."""
    return get_base_dir() / "dados"


def get_relatorios_dir() -> Path:
    """Retorna o caminho da pasta 'relatorios', criando-a se necessário."""
    path = get_base_dir() / "relatorios"
    path.mkdir(parents=True, exist_ok=True)
    return path


def get_logs_dir() -> Path:
    """Retorna o caminho da pasta 'logs', criando-a se necessário."""
    path = get_base_dir() / "logs"
    path.mkdir(parents=True, exist_ok=True)
    return path


# ─────────────────────────────────────────
# Sistema de logging
# ─────────────────────────────────────────

def configurar_logger(nome: str = "analisador") -> logging.Logger:
    """
    Configura e retorna um logger que escreve tanto no console
    quanto em arquivo de log com timestamp.
    """
    logger = logging.getLogger(nome)
    logger.setLevel(logging.DEBUG)

    # Evita duplicar handlers se o logger já existe
    if logger.handlers:
        return logger

    formatter = logging.Formatter(
        fmt="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S"
    )

    # Handler para o console
    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)
    logger.addHandler(console_handler)

    # Handler para arquivo
    log_file = get_logs_dir() / f"execucao_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
    file_handler = logging.FileHandler(log_file, encoding="utf-8")
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    return logger


# ─────────────────────────────────────────
# Configuração (config.json)
# ─────────────────────────────────────────

CONFIGURACAO_PADRAO = {
    "pasta_dados": "dados",
    "pasta_relatorios": "relatorios",
    "colunas_numericas": ["quantidade", "preco", "total", "valor", "price", "qty"],
    "colunas_produto": ["produto", "product", "item", "descricao", "nome"],
    "outlier_desvios": 3,
    "gerar_graficos": True,
    "encoding_txt": "utf-8"
}


def carregar_config(caminho_config: Optional[str] = None) -> dict:
    """
    Carrega configurações do arquivo config.json.
    Se não existir, retorna e salva o padrão.
    """
    if caminho_config is None:
        caminho_config = get_base_dir() / "config.json"

    try:
        with open(caminho_config, "r", encoding="utf-8") as f:
            config = json.load(f)
            # Mescla com padrão para garantir todas as chaves
            return {**CONFIGURACAO_PADRAO, **config}
    except FileNotFoundError:
        # Arquivo não existe: salva o padrão e retorna
        salvar_config(CONFIGURACAO_PADRAO, caminho_config)
        return CONFIGURACAO_PADRAO.copy()
    except json.JSONDecodeError as e:
        print(f"[AVISO] config.json inválido ({e}). Usando configuração padrão.")
        return CONFIGURACAO_PADRAO.copy()


def salvar_config(config: dict, caminho: Optional[str] = None) -> None:
    """Salva o dicionário de configuração como JSON formatado."""
    if caminho is None:
        caminho = get_base_dir() / "config.json"
    with open(caminho, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=4, ensure_ascii=False)


# ─────────────────────────────────────────
# Helpers gerais
# ─────────────────────────────────────────

def timestamp_arquivo() -> str:
    """Retorna timestamp formatado para usar em nomes de arquivo."""
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def formatar_numero(valor: float, casas: int = 2) -> str:
    """Formata número com separador de milhar e decimais."""
    try:
        return f"{valor:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except (ValueError, TypeError):
        return str(valor)


def nome_sem_extensao(caminho: str) -> str:
    """Retorna o nome do arquivo sem extensão."""
    return Path(caminho).stem
