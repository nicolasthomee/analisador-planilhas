"""
relatorio.py — Geração de relatórios
======================================
Responsável por: gerar arquivos .txt e .xlsx com os resultados
da análise, além de gráficos automáticos (matplotlib).
"""

import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime
from typing import Optional
import logging

from utils import (
    get_relatorios_dir, configurar_logger,
    formatar_numero, nome_sem_extensao
)

# Importações condicionais (opcionais)
try:
    from openpyxl import Workbook
    from openpyxl.styles import (
        Font, PatternFill, Alignment, Border, Side
    )
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, Reference
    OPENPYXL_OK = True
except ImportError:
    OPENPYXL_OK = False

try:
    import matplotlib
    matplotlib.use("Agg")  # Backend sem janela (necessário para PyInstaller)
    import matplotlib.pyplot as plt
    MATPLOTLIB_OK = True
except ImportError:
    MATPLOTLIB_OK = False

logger = configurar_logger()


# ─────────────────────────────────────────
# Relatório .txt
# ─────────────────────────────────────────

def gerar_relatorio_txt(
    nome_arquivo: str,
    resultado: dict,
    pasta_saida: Optional[Path] = None
) -> Path:
    """
    Gera um arquivo .txt com o resumo completo da análise.

    Args:
        nome_arquivo: Nome do arquivo original (ex: 'vendas.xlsx').
        resultado: Dicionário retornado por analise.analisar_planilha().
        pasta_saida: Onde salvar. Se None, usa 'relatorios/'.

    Returns:
        Caminho do arquivo .txt gerado.
    """
    if pasta_saida is None:
        pasta_saida = get_relatorios_dir()

    base = nome_sem_extensao(nome_arquivo)
    caminho_txt = pasta_saida / f"relatorio_{base}.txt"

    linhas = [
        "=" * 60,
        f"  RELATÓRIO DE ANÁLISE — {nome_arquivo}",
        f"  Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}",
        "=" * 60,
        "",
        f"📊 RESUMO GERAL",
        f"   Total de registros : {resultado['total_registros']}",
        f"   Total de colunas   : {len(resultado['colunas'])}",
        f"   Colunas            : {', '.join(resultado['colunas'])}",
        f"   Total de vendas    : R$ {formatar_numero(resultado['total_vendas'])}",
        f"   Cálculo aplicado   : {resultado['msg_total']}",
        "",
        "─" * 60,
        "🔎 QUALIDADE DOS DADOS",
        "",
    ]

    # Nulos
    if resultado["nulos"]:
        linhas.append("   Valores nulos por coluna:")
        for col, qtd in resultado["nulos"].items():
            linhas.append(f"     • {col}: {qtd} nulo(s)")
    else:
        linhas.append("   ✅ Nenhum valor nulo encontrado.")

    linhas.append("")

    # Duplicatas
    linhas.append(f"   Registros duplicados: {resultado['duplicatas_qtd']}")

    # Negativos
    if resultado["negativos"]:
        linhas.append("")
        linhas.append("   Valores negativos por coluna:")
        for col, qtd in resultado["negativos"].items():
            linhas.append(f"     • {col}: {qtd} negativo(s)")

    linhas += [
        "",
        "─" * 60,
        "🔍 DETECÇÃO INTELIGENTE",
        "",
    ]

    # Outliers
    if resultado["outliers"]:
        linhas.append("   Outliers detectados (Z-score > 3σ):")
        for col, indices in resultado["outliers"].items():
            amostra = str(indices[:5]) + ("..." if len(indices) > 5 else "")
            linhas.append(f"     • {col}: {len(indices)} ocorrência(s) — índices: {amostra}")
    else:
        linhas.append("   ✅ Nenhum outlier significativo detectado.")

    linhas.append("")

    # Erros de digitação
    if resultado["erros_digitacao"]:
        linhas.append("   Possíveis erros de digitação / variações:")
        for chave, variacoes in resultado["erros_digitacao"].items():
            linhas.append(f"     • '{chave}': encontradas variações {variacoes}")
    else:
        linhas.append("   ✅ Nenhum erro de digitação detectado.")

    # Agrupamento por produto
    agrupado = resultado.get("agrupado_produto")
    if agrupado is not None and not agrupado.empty:
        linhas += [
            "",
            "─" * 60,
            "🛒 VENDAS POR PRODUTO (Top 10)",
            "",
        ]
        for _, row in agrupado.head(10).iterrows():
            produto = row.iloc[0]
            total = row.get("total_vendas", 0)
            linhas.append(f"   • {produto}: R$ {formatar_numero(total)}")

    # Alertas
    linhas += [
        "",
        "─" * 60,
        "⚠️  ALERTAS",
        "",
    ]
    for alerta in resultado["alertas"]:
        linhas.append(f"   {alerta}")

    linhas += ["", "=" * 60, "  FIM DO RELATÓRIO", "=" * 60]

    # Escreve o arquivo
    with open(caminho_txt, "w", encoding="utf-8") as f:
        f.write("\n".join(linhas))

    logger.info(f"   📝 Relatório .txt salvo: {caminho_txt.name}")
    return caminho_txt


# ─────────────────────────────────────────
# Estilos openpyxl (helpers)
# ─────────────────────────────────────────

def _estilo_cabecalho():
    """Retorna estilo de cabeçalho (fundo azul escuro, texto branco, negrito)."""
    return {
        "font": Font(bold=True, color="FFFFFF", size=11),
        "fill": PatternFill("solid", start_color="1F4E79"),
        "alignment": Alignment(horizontal="center", vertical="center", wrap_text=True),
    }


def _estilo_titulo():
    """Retorna estilo de título da aba (fundo azul claro, texto escuro)."""
    return {
        "font": Font(bold=True, size=13, color="1F4E79"),
        "alignment": Alignment(horizontal="left"),
    }


def _aplicar_estilo(celula, **estilos):
    """Aplica dicionário de estilos a uma célula openpyxl."""
    for attr, val in estilos.items():
        setattr(celula, attr, val)


def _auto_largura(ws, min_largura: int = 12, max_largura: int = 45):
    """Ajusta largura das colunas automaticamente."""
    for col_cells in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col_cells[0].column)
        for cell in col_cells:
            try:
                max_len = max(max_len, len(str(cell.value or "")))
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, min_largura), max_largura)


def _escrever_dataframe(ws, df: pd.DataFrame, linha_inicio: int = 1):
    """Escreve um DataFrame em uma aba do openpyxl com cabeçalho formatado."""
    if not OPENPYXL_OK:
        return

    cab_estilo = _estilo_cabecalho()

    # Cabeçalho
    for col_idx, nome_col in enumerate(df.columns, start=1):
        cell = ws.cell(row=linha_inicio, column=col_idx, value=str(nome_col))
        _aplicar_estilo(cell, **cab_estilo)

    # Dados
    cor_par = PatternFill("solid", start_color="EBF3FB")
    for row_idx, row_data in enumerate(df.itertuples(index=False), start=linha_inicio + 1):
        for col_idx, valor in enumerate(row_data, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=valor)
            if row_idx % 2 == 0:
                cell.fill = cor_par
            cell.alignment = Alignment(vertical="center")


# ─────────────────────────────────────────
# Relatório .xlsx
# ─────────────────────────────────────────

def gerar_relatorio_xlsx(
    nome_arquivo: str,
    resultado: dict,
    pasta_saida: Optional[Path] = None
) -> Optional[Path]:
    """
    Gera um arquivo .xlsx com três abas:
      - Aba 1: Resumo geral
      - Aba 2: Dados tratados
      - Aba 3: Problemas encontrados

    Returns:
        Caminho do arquivo salvo ou None em caso de erro.
    """
    if not OPENPYXL_OK:
        logger.warning("openpyxl não disponível. Pulando relatório .xlsx.")
        return None

    if pasta_saida is None:
        pasta_saida = get_relatorios_dir()

    base = nome_sem_extensao(nome_arquivo)
    caminho_xlsx = pasta_saida / f"relatorio_{base}.xlsx"

    try:
        wb = Workbook()

        # Remove aba padrão
        if "Sheet" in wb.sheetnames:
            del wb["Sheet"]

        # ── ABA 1: Resumo Geral ───────────────────────────────────────
        ws_resumo = wb.create_sheet("📊 Resumo Geral")
        _preencher_aba_resumo(ws_resumo, nome_arquivo, resultado)

        # ── ABA 2: Dados Tratados ────────────────────────────────────
        ws_dados = wb.create_sheet("📋 Dados Tratados")
        df_tratado = resultado.get("df_tratado")
        if df_tratado is not None and not df_tratado.empty:
            ws_dados["A1"] = f"Dados Tratados — {nome_arquivo}"
            _aplicar_estilo(ws_dados["A1"], **_estilo_titulo())
            ws_dados.row_dimensions[1].height = 22
            _escrever_dataframe(ws_dados, df_tratado, linha_inicio=3)
            _auto_largura(ws_dados)

        # ── ABA 3: Problemas Encontrados ─────────────────────────────
        ws_prob = wb.create_sheet("⚠️ Problemas")
        _preencher_aba_problemas(ws_prob, resultado)

        wb.save(caminho_xlsx)
        logger.info(f"   📊 Relatório .xlsx salvo: {caminho_xlsx.name}")
        return caminho_xlsx

    except Exception as e:
        logger.error(f"   ❌ Erro ao gerar .xlsx: {e}")
        return None


def _preencher_aba_resumo(ws, nome_arquivo: str, resultado: dict):
    """Preenche a aba de resumo geral."""
    titulo_estilo = _estilo_titulo()
    cab_estilo = _estilo_cabecalho()

    # Título
    ws["A1"] = f"Relatório de Análise — {nome_arquivo}"
    _aplicar_estilo(ws["A1"], **titulo_estilo)
    ws["A2"] = f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}"
    ws["A2"].font = Font(italic=True, color="888888")

    ws.row_dimensions[1].height = 25

    # Métricas principais
    metricas = [
        ("Métrica", "Valor"),
        ("Total de Registros", resultado["total_registros"]),
        ("Total de Colunas", len(resultado["colunas"])),
        ("Total de Vendas (R$)", round(resultado["total_vendas"], 2)),
        ("Registros Duplicados", resultado["duplicatas_qtd"]),
        ("Colunas com Nulos", len(resultado["nulos"])),
        ("Total de Nulos", sum(resultado["nulos"].values())),
        ("Colunas com Negativos", len(resultado["negativos"])),
        ("Colunas com Outliers", len(resultado["outliers"])),
        ("Erros de Digitação Detectados", len(resultado["erros_digitacao"])),
    ]

    linha = 4
    for i, (metrica, valor) in enumerate(metricas):
        cell_m = ws.cell(row=linha + i, column=1, value=metrica)
        cell_v = ws.cell(row=linha + i, column=2, value=valor)
        if i == 0:
            _aplicar_estilo(cell_m, **cab_estilo)
            _aplicar_estilo(cell_v, **cab_estilo)
        else:
            if i % 2 == 0:
                fill = PatternFill("solid", start_color="EBF3FB")
                cell_m.fill = fill
                cell_v.fill = fill
            cell_v.alignment = Alignment(horizontal="right")

    # Vendas por produto
    agrupado = resultado.get("agrupado_produto")
    if agrupado is not None and not agrupado.empty:
        linha_prod = linha + len(metricas) + 2
        ws.cell(row=linha_prod, column=1, value="Vendas por Produto")
        _aplicar_estilo(ws.cell(row=linha_prod, column=1), **_estilo_titulo())
        _escrever_dataframe(ws, agrupado, linha_inicio=linha_prod + 1)

    _auto_largura(ws)


def _preencher_aba_problemas(ws, resultado: dict):
    """Preenche a aba de problemas encontrados."""
    cab_estilo = _estilo_cabecalho()
    fill_alerta = PatternFill("solid", start_color="FFF2CC")
    fill_erro = PatternFill("solid", start_color="FCE4D6")

    linha = 1

    def escrever_secao(titulo: str, dados: list, cor_fill=None):
        nonlocal linha
        ws.cell(row=linha, column=1, value=titulo)
        _aplicar_estilo(ws.cell(row=linha, column=1), **cab_estilo)
        linha += 1
        if dados:
            for item in dados:
                cell = ws.cell(row=linha, column=1, value=item)
                if cor_fill:
                    cell.fill = cor_fill
                linha += 1
        else:
            ws.cell(row=linha, column=1, value="✅ Nenhum problema nesta categoria.")
            linha += 1
        linha += 1  # Espaço entre seções

    # Alertas gerais
    escrever_secao("⚠️ ALERTAS GERAIS", resultado["alertas"], fill_alerta)

    # Nulos
    nulos_lista = [f"{col}: {qtd} nulo(s)" for col, qtd in resultado["nulos"].items()]
    escrever_secao("🔴 VALORES NULOS", nulos_lista, fill_erro)

    # Negativos
    neg_lista = [f"{col}: {qtd} valor(es) negativo(s)" for col, qtd in resultado["negativos"].items()]
    escrever_secao("🔴 VALORES NEGATIVOS", neg_lista, fill_erro)

    # Outliers
    out_lista = [
        f"{col}: {len(idx)} outlier(s) — índices {idx[:5]}{'...' if len(idx) > 5 else ''}"
        for col, idx in resultado["outliers"].items()
    ]
    escrever_secao("🔍 OUTLIERS DETECTADOS", out_lista, fill_alerta)

    # Erros de digitação
    dig_lista = [
        f"'{chave}' → variações: {variacoes}"
        for chave, variacoes in resultado["erros_digitacao"].items()
    ]
    escrever_secao("✏️ POSSÍVEIS ERROS DE DIGITAÇÃO", dig_lista, fill_alerta)

    # Duplicatas
    df_dup = resultado.get("duplicatas_df")
    if df_dup is not None and not df_dup.empty:
        ws.cell(row=linha, column=1, value="📋 REGISTROS DUPLICADOS")
        _aplicar_estilo(ws.cell(row=linha, column=1), **cab_estilo)
        linha += 1
        _escrever_dataframe(ws, df_dup.head(20), linha_inicio=linha)
        linha += len(df_dup.head(20)) + 2

    _auto_largura(ws)


# ─────────────────────────────────────────
# Gráficos (matplotlib)
# ─────────────────────────────────────────

def gerar_graficos(
    nome_arquivo: str,
    resultado: dict,
    pasta_saida: Optional[Path] = None
) -> list:
    """
    Gera gráficos automáticos de vendas por produto.

    Returns:
        Lista de caminhos dos arquivos PNG gerados.
    """
    if not MATPLOTLIB_OK:
        logger.warning("matplotlib não disponível. Pulando gráficos.")
        return []

    if pasta_saida is None:
        pasta_saida = get_relatorios_dir()

    base = nome_sem_extensao(nome_arquivo)
    arquivos_gerados = []

    agrupado = resultado.get("agrupado_produto")
    if agrupado is None or agrupado.empty:
        return []

    try:
        # Gráfico de barras: Top 10 produtos por vendas
        top10 = agrupado.head(10)
        produtos = top10.iloc[:, 0].tolist()
        vendas = top10["total_vendas"].tolist()

        fig, ax = plt.subplots(figsize=(12, 6))
        bars = ax.barh(produtos[::-1], vendas[::-1], color="#1F4E79", edgecolor="white")

        # Labels nas barras
        for bar, valor in zip(bars, vendas[::-1]):
            ax.text(
                bar.get_width() + max(vendas) * 0.01,
                bar.get_y() + bar.get_height() / 2,
                f"R$ {formatar_numero(valor)}",
                va="center", ha="left", fontsize=9, color="#333333"
            )

        ax.set_title(f"Top 10 Produtos por Vendas — {nome_arquivo}", fontsize=13, pad=15)
        ax.set_xlabel("Total de Vendas (R$)", fontsize=10)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        plt.tight_layout()

        caminho_grafico = pasta_saida / f"grafico_vendas_{base}.png"
        fig.savefig(caminho_grafico, dpi=150, bbox_inches="tight")
        plt.close(fig)

        arquivos_gerados.append(caminho_grafico)
        logger.info(f"   📈 Gráfico salvo: {caminho_grafico.name}")

    except Exception as e:
        logger.error(f"   ❌ Erro ao gerar gráfico: {e}")

    return arquivos_gerados
