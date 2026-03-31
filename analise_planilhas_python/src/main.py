"""
main.py — Ponto de entrada do Analisador de Planilhas
======================================================
Orquestra o fluxo completo:
  1. Carrega configuração
  2. Lê todos os .xlsx da pasta 'dados'
  3. Analisa cada planilha
  4. Gera relatórios (.txt e .xlsx) e gráficos
  5. Exibe ou lança a interface gráfica (GUI)

Uso via terminal:
    python src/main.py              → interface gráfica
    python src/main.py --cli        → modo linha de comando
    python src/main.py --cli --pasta ./meus_dados
"""

import sys
import argparse
from pathlib import Path

# ── Garante que a pasta 'src' esteja no PYTHONPATH ─────────────────────────
# Necessário tanto ao rodar diretamente quanto via PyInstaller
sys.path.insert(0, str(Path(__file__).resolve().parent))

from utils import carregar_config, configurar_logger, get_dados_dir, get_relatorios_dir
from leitor import carregar_todas_planilhas
from analise import analisar_planilha
from relatorio import gerar_relatorio_txt, gerar_relatorio_xlsx, gerar_graficos

logger = configurar_logger()


# ─────────────────────────────────────────
# Processamento principal (core)
# ─────────────────────────────────────────

def processar_todas(pasta: Path = None, callback=None) -> dict:
    """
    Fluxo completo: lê → analisa → gera relatórios.

    Args:
        pasta: Caminho da pasta com os arquivos .xlsx.
               Se None, usa a pasta padrão 'dados/'.
        callback: Função opcional para reportar progresso (usada pela GUI).
                  Assinatura: callback(mensagem: str)

    Returns:
        Dicionário {nome_arquivo: resultado_analise}
    """
    def log(msg: str):
        logger.info(msg)
        if callback:
            callback(msg)

    config = carregar_config()

    if pasta is None:
        pasta = get_dados_dir()

    log(f"\n{'='*50}")
    log(f"🚀 Iniciando Analisador de Planilhas")
    log(f"📂 Pasta de dados: {pasta}")
    log(f"📁 Relatórios em: {get_relatorios_dir()}")
    log(f"{'='*50}\n")

    planilhas = carregar_todas_planilhas(pasta)

    if not planilhas:
        msg = "❌ Nenhuma planilha encontrada. Coloque arquivos .xlsx na pasta 'dados/'."
        log(msg)
        return {}

    resultados = {}

    for nome_arquivo, df in planilhas.items():
        log(f"\n{'─'*45}")
        log(f"📄 Processando: {nome_arquivo}")
        log(f"{'─'*45}")

        # Análise
        resultado = analisar_planilha(df, config)
        resultados[nome_arquivo] = resultado

        # Relatório .txt
        gerar_relatorio_txt(nome_arquivo, resultado)

        # Relatório .xlsx
        gerar_relatorio_xlsx(nome_arquivo, resultado)

        # Gráficos
        if config.get("gerar_graficos", True):
            gerar_graficos(nome_arquivo, resultado)

        # Log dos alertas
        log(f"\n⚠️  Alertas para '{nome_arquivo}':")
        for alerta in resultado["alertas"]:
            log(f"   {alerta}")

    log(f"\n{'='*50}")
    log(f"✅ Processamento concluído!")
    log(f"   {len(resultados)} arquivo(s) analisado(s).")
    log(f"   Relatórios salvos em: {get_relatorios_dir()}")
    log(f"{'='*50}\n")

    return resultados


# ─────────────────────────────────────────
# Modo CLI (linha de comando)
# ─────────────────────────────────────────

def modo_cli(pasta: str = None):
    """Executa o analisador no terminal, sem interface gráfica."""
    caminho = Path(pasta) if pasta else None
    processar_todas(caminho)


# ─────────────────────────────────────────
# Interface Gráfica (Tkinter)
# ─────────────────────────────────────────

def modo_gui():
    """Lança a interface gráfica Tkinter."""
    try:
        import tkinter as tk
        from tkinter import filedialog, scrolledtext, ttk
    except ImportError:
        print("Tkinter não disponível. Usando modo CLI.")
        modo_cli()
        return

    # ── Janela principal ────────────────────────────────────────────
    root = tk.Tk()
    root.title("🗂️  Analisador Inteligente de Planilhas")
    root.geometry("820x620")
    root.resizable(True, True)
    root.configure(bg="#F0F4F8")

    # ── Estilos ──────────────────────────────────────────────────────
    AZUL = "#1F4E79"
    AZUL_CLARO = "#2E75B6"
    CINZA = "#F0F4F8"
    BRANCO = "#FFFFFF"

    style = ttk.Style()
    style.theme_use("clam")
    style.configure("Accent.TButton",
                    background=AZUL, foreground=BRANCO,
                    font=("Arial", 11, "bold"), padding=8)
    style.map("Accent.TButton",
              background=[("active", AZUL_CLARO)])

    # ── Header ───────────────────────────────────────────────────────
    frame_header = tk.Frame(root, bg=AZUL, pady=12)
    frame_header.pack(fill="x")
    tk.Label(
        frame_header,
        text="🗂️  Analisador Inteligente de Planilhas",
        bg=AZUL, fg=BRANCO,
        font=("Arial", 16, "bold")
    ).pack()
    tk.Label(
        frame_header,
        text="Lê, analisa e gera relatórios de arquivos Excel automaticamente",
        bg=AZUL, fg="#BDD7EE",
        font=("Arial", 10)
    ).pack()

    # ── Seleção de pasta ─────────────────────────────────────────────
    frame_pasta = tk.Frame(root, bg=CINZA, pady=10, padx=15)
    frame_pasta.pack(fill="x")

    pasta_var = tk.StringVar(value=str(get_dados_dir()))

    tk.Label(frame_pasta, text="📂 Pasta de dados:",
             bg=CINZA, font=("Arial", 10, "bold")).pack(anchor="w")

    frame_input = tk.Frame(frame_pasta, bg=CINZA)
    frame_input.pack(fill="x", pady=4)

    entry_pasta = tk.Entry(frame_input, textvariable=pasta_var,
                           font=("Arial", 10), width=65)
    entry_pasta.pack(side="left", padx=(0, 8), ipady=4, fill="x", expand=True)

    def selecionar_pasta():
        pasta = filedialog.askdirectory(title="Selecione a pasta com os arquivos .xlsx")
        if pasta:
            pasta_var.set(pasta)

    ttk.Button(frame_input, text="📁 Escolher...",
               command=selecionar_pasta).pack(side="left")

    # ── Botão analisar ────────────────────────────────────────────────
    frame_btn = tk.Frame(root, bg=CINZA, pady=5)
    frame_btn.pack()

    barra_progresso = ttk.Progressbar(root, mode="indeterminate", length=400)

    def iniciar_analise():
        area_saida.config(state="normal")
        area_saida.delete("1.0", tk.END)
        barra_progresso.pack(pady=4)
        barra_progresso.start(10)
        btn_analisar.config(state="disabled")

        def callback_gui(msg: str):
            area_saida.config(state="normal")
            area_saida.insert(tk.END, msg + "\n")
            area_saida.see(tk.END)
            area_saida.config(state="disabled")
            root.update_idletasks()

        def tarefa():
            try:
                pasta = Path(pasta_var.get())
                processar_todas(pasta, callback=callback_gui)
            finally:
                barra_progresso.stop()
                barra_progresso.pack_forget()
                btn_analisar.config(state="normal")

        # Roda em thread para não travar a GUI
        import threading
        threading.Thread(target=tarefa, daemon=True).start()

    btn_analisar = ttk.Button(
        frame_btn,
        text="▶  Analisar Planilhas",
        style="Accent.TButton",
        command=iniciar_analise
    )
    btn_analisar.pack(pady=6)

    # ── Área de saída ─────────────────────────────────────────────────
    frame_saida = tk.Frame(root, bg=CINZA, padx=15, pady=5)
    frame_saida.pack(fill="both", expand=True)

    tk.Label(frame_saida, text="📋 Log de execução:",
             bg=CINZA, font=("Arial", 10, "bold"), anchor="w").pack(fill="x")

    area_saida = scrolledtext.ScrolledText(
        frame_saida,
        font=("Courier New", 9),
        bg="#1E1E1E", fg="#D4D4D4",
        insertbackground="white",
        wrap="word", state="disabled",
        relief="flat", borderwidth=0
    )
    area_saida.pack(fill="both", expand=True, pady=(4, 0))

    # ── Botão abrir relatórios ─────────────────────────────────────────
    frame_rodape = tk.Frame(root, bg=CINZA, pady=8, padx=15)
    frame_rodape.pack(fill="x")

    def abrir_relatorios():
        import subprocess, platform
        caminho = str(get_relatorios_dir())
        if platform.system() == "Windows":
            subprocess.Popen(f'explorer "{caminho}"')
        elif platform.system() == "Darwin":
            subprocess.Popen(["open", caminho])
        else:
            subprocess.Popen(["xdg-open", caminho])

    ttk.Button(
        frame_rodape,
        text="📁 Abrir pasta de relatórios",
        command=abrir_relatorios
    ).pack(side="right")

    tk.Label(
        frame_rodape,
        text=f"Relatórios em: {get_relatorios_dir()}",
        bg=CINZA, fg="#666666", font=("Arial", 9)
    ).pack(side="left")

    root.mainloop()


# ─────────────────────────────────────────
# Ponto de entrada
# ─────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Analisador Inteligente de Planilhas Excel"
    )
    parser.add_argument(
        "--cli", action="store_true",
        help="Executar em modo linha de comando (sem GUI)"
    )
    parser.add_argument(
        "--pasta", type=str, default=None,
        help="Caminho da pasta com os arquivos .xlsx"
    )

    args = parser.parse_args()

    if args.cli:
        modo_cli(args.pasta)
    else:
        modo_gui()


if __name__ == "__main__":
    main()
