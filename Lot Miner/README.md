<p align="center">
  <img src="../assets/mod-lot-miner.svg" alt="Lot Miner — Fluxo de extração paralela SSRS e complemento SAP MB52" width="100%" />
</p>

[← Voltar à suíte FLOW](../README.md)

---

## Visão Geral

- **Problema:** Consultas manuais repetitivas de lotes em relatórios SSRS tornavam a conferência e a investigação de divergências lentas e sujeitas a erro.
- **Solução:** Aplicação desktop em Python que paraleliza consultas a relatórios SSRS via **Selenium/Edge**, oferece complemento opcional de estoque via SAP (`MB52`) e exporta relatórios consolidados em Excel.

---

## Resultados Observados *(Métricas Separadas)*

Para evitar ambiguidade entre ganho unitário e tempo total de lote, os resultados históricos aproximados observados no processo original são apresentados separadamente:

| Dimensão | Referência Manual | Com Lot Miner | Observação |
| :--- | :--- | :--- | :--- |
| **Tempo médio por lote** | `~10–15 segundos / lote` | `~2 segundos / lote` | Medição aproximada por consulta individual em execução paralela |
| **Tempo total de execução** | `~1 hora` *(rotina de alto volume)* | `< 10 minutos` | Depende diretamente da quantidade total de lotes na fila |
| **Variação conforme volume** | Crescimento linear alto | Escala proporcional ao total de lotes | Filas pequenas encerram em poucos segundos; lotes extensos variam conforme resposta do SSRS |
| **Impacto da paralelização** | 1 consulta por vez | Múltiplas instâncias/abas Edge simultâneas | A redução de tempo depende do grau de paralelismo configurado e da capacidade do servidor SSRS |

---

## Como Funciona

1. Lê a lista ou planilha de lotes informada na interface `Tkinter`.
2. Abre múltiplas instâncias/abas em paralelo no **Microsoft Edge** via Selenium para consultar e extrair tabelas do servidor SSRS.
3. Opcionalmente, consulta estoque na transação **SAP MB52** via SAP GUI Scripting.
4. Trata os dados com `pandas` e exporta planilhas formatadas com alertas via `openpyxl` / `xlwings`.

---

## Tecnologias

`Python 3` · `Selenium (WebDriver / Edge)` · `SAP GUI Scripting (opcional)` · `pandas` · `openpyxl` · `xlwings` · `pywin32` · `Tkinter`

---

## Pré-requisitos

- **Windows** com **Python 3** e `pip`.
- **Microsoft Edge** com WebDriver compatível e acesso autorizado ao servidor SSRS (`reports.example.com` no código é ilustrativo).
- **Microsoft Excel desktop** para os fluxos que utilizam `xlwings`/COM.
- *(Opcional)* **SAP GUI for Windows** com scripting habilitado para enriquecimento via `MB52`.
- **Dependências Python** ([`requirements.txt`](./requirements.txt)): `selenium>=4.0`, `pandas>=1.5`, `openpyxl>=3.0`, `xlwings>=0.27`, `pywin32>=300`.

---

## Instalação e Execução

No terminal do Windows, dentro da pasta `Lot Miner`:

```powershell
py -m venv .venv
.\.venv\Scripts\activate
python -m pip install -r requirements.txt
python lot_miner.py
```

### Fluxo de Uso
1. Informe a planilha/lista de lotes e os parâmetros de consulta.
2. Ajuste o grau de paralelismo e habilite a etapa SAP (`MB52`) se necessário.
3. Execute a extração e acompanhe o progresso por lote.
4. Revise os relatórios Excel e alertas gerados.

---

## Estrutura dos Arquivos

- [`lot_miner.py`](./lot_miner.py) — aplicação principal.
- [`requirements.txt`](./requirements.txt) — dependências Python.
- [`LICENSE`](./LICENSE) — licença do módulo.

---

## Contexto e Limitações

- Versão pública adaptada para portfólio: URLs internas, credenciais e dados corporativos foram omitidos ou substituídos.
- Requer acesso ao servidor SSRS (e SAP GUI, se a etapa opcional for ativada); não constitui demonstração independente.
- Métricas de desempenho são históricas e aproximadas, variando conforme número de lotes, grau de paralelismo e latência de rede.
