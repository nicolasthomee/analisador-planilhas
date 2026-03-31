# 🗂️ Analisador Inteligente de Planilhas

[![Python](https://img.shields.io/badge/Python-3.9%2B-blue)](https://python.org)
[![License](https://img.shields.io/badge/License-MIT-green)](LICENSE)

Ferramenta profissional em Python que **lê automaticamente** arquivos Excel de uma pasta,
**detecta problemas** nos dados e **gera relatórios detalhados** em `.txt` e `.xlsx`,
com gráficos automáticos e interface gráfica opcional.

---

## ✨ Funcionalidades

| Categoria | O que faz |
|-----------|-----------|
| **Leitura** | Processa todos os `.xlsx` da pasta `dados/` automaticamente |
| **Análise** | Conta registros, lista colunas, calcula total de vendas |
| **Qualidade** | Detecta nulos, duplicatas e valores negativos |
| **Inteligência** | Identifica outliers (Z-score) e erros de digitação (ex: "camisa"/"Camisa"/"CAMISA") |
| **Relatórios** | Gera `.txt` e `.xlsx` (3 abas: Resumo, Dados Tratados, Problemas) |
| **Gráficos** | Top 10 produtos por vendas (PNG automático) |
| **Interface** | GUI com Tkinter (botões, log ao vivo, barra de progresso) |
| **Logs** | Arquivo de log com timestamp em `logs/` |
| **Config** | Personalizável via `config.json` |

---

## 📁 Estrutura do Projeto

```
analise_planilhas_python/
│
├── dados/                      ← Coloque seus .xlsx aqui
│   ├── vendas_janeiro.xlsx
│   └── vendas_fevereiro.xlsx
│
├── relatorios/                 ← Gerado automaticamente
│   ├── relatorio_vendas_janeiro.txt
│   ├── relatorio_vendas_janeiro.xlsx
│   └── grafico_vendas_vendas_janeiro.png
│
├── logs/                       ← Logs de execução
│   └── execucao_20240101_120000.log
│
├── src/
│   ├── main.py        ← Ponto de entrada + GUI Tkinter
│   ├── leitor.py      ← Leitura dos arquivos Excel
│   ├── analise.py     ← Análise e detecção de problemas
│   ├── relatorio.py   ← Geração de relatórios e gráficos
│   └── utils.py       ← Utilitários, config, logging, paths
│
├── scripts/
│   └── criar_dados_teste.py   ← Gera planilhas de exemplo
│
├── config.json          ← Configurações do sistema
├── requirements.txt     ← Dependências Python
└── README.md
```

---

## 🚀 Como Usar

### 1. Instalar dependências

```bash
pip install -r requirements.txt
```

### 2. Colocar arquivos na pasta `dados/`

```bash
# Ou gerar dados de teste automaticamente:
python scripts/criar_dados_teste.py
```

### 3. Executar

**Com interface gráfica (recomendado):**
```bash
python src/main.py
```

**Via linha de comando:**
```bash
python src/main.py --cli
```

**Especificando pasta personalizada:**
```bash
python src/main.py --cli --pasta ./minha_pasta
```

---

## ⚙️ Configuração (`config.json`)

```json
{
    "pasta_dados": "dados",
    "pasta_relatorios": "relatorios",
    "colunas_numericas": ["quantidade", "preco", "total", "valor"],
    "colunas_produto": ["produto", "product", "item", "descricao"],
    "outlier_desvios": 3,
    "gerar_graficos": true,
    "encoding_txt": "utf-8"
}
```

| Chave | Descrição |
|-------|-----------|
| `outlier_desvios` | Sensibilidade do detector de outliers (padrão: 3σ) |
| `gerar_graficos` | `true/false` — ativa/desativa geração de PNG |
| `colunas_numericas` | Nomes alternativos aceitos para colunas de valor |
| `colunas_produto` | Nomes alternativos aceitos para colunas de produto |

---

## 📊 Exemplo de Saída

O sistema detecta automaticamente problemas como:

```
⚠️  4 valor(es) nulo(s) em 3 coluna(s)
⚠️  1 registro(s) duplicado(s) detectado(s)
⚠️  1 valor(es) negativo(s) na coluna 'quantidade'
🔍 1 outlier(s) na coluna 'preco' (índice: [33])
✏️  Possível erro de digitação: ['CAMISA', 'Camisa', 'camisa']
```

E gera relatórios `.xlsx` com 3 abas:

| Aba | Conteúdo |
|-----|----------|
| 📊 Resumo Geral | Métricas + Top 10 produtos |
| 📋 Dados Tratados | DataFrame completo com coluna `total` calculada |
| ⚠️ Problemas | Alertas, nulos, negativos, outliers, erros de digitação |

---

## 📦 Gerar Executável (.exe)

### Pré-requisito
```bash
pip install pyinstaller
```

### Comando básico
```bash
pyinstaller --onefile src/main.py
```

### Comando completo (recomendado para Windows)
```bash
pyinstaller ^
  --onefile ^
  --windowed ^
  --name "AnalisadorPlanilhas" ^
  --add-data "config.json;." ^
  --hidden-import openpyxl ^
  --hidden-import matplotlib ^
  --hidden-import pandas ^
  src/main.py
```

> **Linux/macOS:** troque `^` por `\` e `;` por `:`

### Resultado
O executável será criado em `dist/AnalisadorPlanilhas.exe`.

### Distribuição
Para distribuir o programa, copie junto:
```
AnalisadorPlanilhas.exe   ← executável
dados/                    ← pasta para os arquivos do usuário
config.json               ← configurações (editável)
```

> O programa cria automaticamente as pastas `relatorios/` e `logs/` na primeira execução.

---

## 🏗️ Arquitetura dos Módulos

```
main.py
  └─ Orquestra o fluxo + GUI Tkinter
        ├─ leitor.py      → listar_arquivos_xlsx(), carregar_planilha()
        ├─ analise.py     → analisar_planilha() → detectar_nulos/duplicatas/outliers...
        ├─ relatorio.py   → gerar_relatorio_txt/xlsx/graficos()
        └─ utils.py       → config, paths, logger, helpers
```

---

## 🔍 Lógica de Detecção

### Outliers (Z-score)
Um valor é considerado outlier quando:
```
|valor - média| / desvio_padrão > outlier_desvios (padrão: 3)
```

### Erros de Digitação
Valores são comparados após normalização (`.strip().lower()`).
Se a mesma palavra aparece com grafias diferentes → alerta gerado.

### Cálculo de Total
O sistema detecta automaticamente as colunas de `quantidade` e `preço`
por nome (suportando variações como `qty`, `price`, `valor`) e calcula
`total = quantidade × preço`.

---

## 🛠️ Tecnologias

| Biblioteca | Uso |
|-----------|-----|
| `pandas` | Leitura e manipulação dos DataFrames |
| `openpyxl` | Geração dos relatórios `.xlsx` formatados |
| `matplotlib` | Geração automática dos gráficos PNG |
| `numpy` | Cálculo estatístico (Z-score para outliers) |
| `tkinter` | Interface gráfica (incluso no Python) |
| `pyinstaller` | Empacotamento como `.exe` |

---

## 📄 Licença

MIT — livre para uso, modificação e distribuição.
