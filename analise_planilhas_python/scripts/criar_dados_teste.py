"""Script para gerar planilhas de teste com problemas intencionais."""
import pandas as pd
import numpy as np
from pathlib import Path

Path("dados").mkdir(exist_ok=True)

# ── Planilha 1: vendas_janeiro.xlsx ─────────────────────────────────────────
np.random.seed(42)
produtos = [
    "Camisa", "camisa", "CAMISA",   # erros de digitação intencionais
    "Calça", "Tênis", "Mochila",
    "Boné", "Meias", "Casaco", "Vestido"
]
n = 50
dados1 = {
    "produto":    np.random.choice(produtos, n),
    "quantidade": np.random.randint(1, 20, n).astype(float),
    "preco":      np.round(np.random.uniform(20, 300, n), 2),
}
# Introduz problemas intencionais
dados1["quantidade"][5]  = np.nan          # valor nulo
dados1["preco"][12]      = np.nan          # valor nulo
dados1["quantidade"][20] = -3              # valor negativo
dados1["preco"][33]      = 9999.99         # outlier
# Duplicata intencional (linha 0 = linha 49)
dados1["produto"][49]    = dados1["produto"][0]
dados1["quantidade"][49] = dados1["quantidade"][0]
dados1["preco"][49]      = dados1["preco"][0]

df1 = pd.DataFrame(dados1)
df1.to_excel("dados/vendas_janeiro.xlsx", index=False)
print("✅ dados/vendas_janeiro.xlsx criado")

# ── Planilha 2: vendas_fevereiro.xlsx ────────────────────────────────────────
produtos2 = ["Notebook", "Mouse", "Teclado", "Monitor", "Headset",
             "Webcam", "notebook", "NOTEBOOK"]  # variações de digitação
m = 40
dados2 = {
    "produto":    np.random.choice(produtos2, m),
    "quantidade": np.random.randint(1, 15, m).astype(float),
    "preco":      np.round(np.random.uniform(50, 2000, m), 2),
}
dados2["quantidade"][8]  = np.nan
dados2["preco"][15]      = -50.0
dados2["preco"][22]      = 15000.0   # outlier extremo

df2 = pd.DataFrame(dados2)
df2.to_excel("dados/vendas_fevereiro.xlsx", index=False)
print("✅ dados/vendas_fevereiro.xlsx criado")
print("\n📂 Arquivos de teste criados na pasta 'dados/'")
