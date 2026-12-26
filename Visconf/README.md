<p align="center">
  <img src="../assets/mod-visconf.svg" alt="VISCONF Engine — Fluxo de explosão de BOM e planejamento de insumos" width="100%" />
</p>

[← Voltar à suíte FLOW](../README.md)

---

## Visão Geral

- **Desafio:** Conferir produção, estoques e listas técnicas (BOM) para calcular necessidades de insumos e organizar reservas exigia cruzamentos repetitivos entre planilhas e consultas SAP.
- **Solução:** Aplicação desktop em Python com interface `Tkinter` que lê e cruza dados SAP/Excel, executa a explosão de listas técnicas (BOM), calcula necessidades de materiais e pallets e gera relatórios formatados.
- **Resultado observado:** **`~40 minutos → ~2 minutos`** no processo original *(redução aproximada de 95%)*.

---

## Como Funciona

1. Lê e cruza planilhas de planejamento, produção e estoque.
2. Consulta dados no SAP via **SAP GUI Scripting** (`pywin32` / COM).
3. Realiza **explosão de BOM** e cálculo de necessidades de insumos e pallets com `pandas`.
4. Gera e formata os relatórios finais em Excel com `openpyxl` e `xlwings`, mantendo a interface responsiva com processamento em segundo plano.

---

## Tecnologias

`Python 3` · `SAP GUI Scripting` · `pywin32 (Windows COM)` · `pandas` · `openpyxl` · `xlwings` · `Tkinter`

---

## Pré-requisitos

- **Windows** com **Python 3** e `pip`.
- **Microsoft Excel desktop** e arquivos-base no layout esperado.
- **SAP GUI for Windows** com scripting habilitado e acesso às transações necessárias (`SAP_CONNECTION_NAME` no código é um placeholder).
- **Dependências Python** ([`requirements.txt`](./requirements.txt)): `xlwings>=0.27`, `openpyxl>=3.0`, `pywin32>=300`, `pandas>=1.5` *(Tkinter acompanha o Python padrão no Windows)*.

---

## Instalação e Execução

No terminal do Windows, dentro da pasta `Visconf`:

```powershell
py -m venv .venv
.\.venv\Scripts\activate
python -m pip install -r requirements.txt
python visconf.py
```

### Fluxo de Uso
1. Selecione as planilhas e demais entradas necessárias na interface.
2. Configure período e parâmetros disponíveis.
3. Execute a coleta e o cálculo de necessidades.
4. Revise os relatórios Excel gerados antes de qualquer decisão operacional.

---

## Arquivos do Módulo

- [`visconf.py`](./visconf.py) — aplicação principal.
- [`requirements.txt`](./requirements.txt) — dependências Python.
- [`LICENSE`](./LICENSE) — licença do módulo.

---

## Contexto e Limitações

- Versão pública adaptada para portfólio: dados corporativos, endereços internos e identificadores foram substituídos ou omitidos.
- Depende do ambiente SAP GUI e das planilhas no layout original; não opera como demonstração independente.
- Os resultados são históricos e aproximados, variando conforme volume de dados e condições de rede/ambiente.
