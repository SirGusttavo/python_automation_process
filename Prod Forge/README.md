<p align="center">
  <img src="../assets/mod-prod-forge.svg" alt="Prod Forge — Fluxo de atualização de controles de produção via SAP e Excel" width="100%" />
</p>

[← Voltar à suíte FLOW](../README.md)

---

## Visão Geral

- **Desafio:** Atualizações periódicas de controles de produção exigiam consultas repetidas no SAP e manutenção manual de planilhas com tabelas dinâmicas e segmentadores.
- **Solução:** Ferramenta em Python com interface `Tkinter` e terminal de logs que consulta transações SAP (`MB51`, `COR3`, `MM03`), consolida os dados e atualiza automaticamente o arquivo Excel de controle.
- **Resultado observado:** **`~10 minutos → ~2 minutos por atualização`** *(redução aproximada de 80% no processo original)*.

---

## Como Funciona

1. Extrai e confere registros operacionais no SAP via **SAP GUI Scripting** (`MB51`, `COR3`, `MM03`).
2. Trata e consolida os dados em `pandas` e `openpyxl`.
3. Atualiza tabelas dinâmicas, segmentadores e estruturas da planilha Excel via **Windows COM (`pywin32`)**.
4. Exibe cada etapa de execução em um painel de logs na interface gráfica.

---

## Tecnologias

`Python 3` · `SAP GUI Scripting` · `pywin32 (Windows COM)` · `pandas` · `openpyxl` · `Tkinter`

---

## Pré-requisitos

- **Windows** com **Python 3** e `pip`.
- **SAP GUI for Windows** com scripting habilitado e permissões para as transações utilizadas.
- **Microsoft Excel desktop** com suporte à automação COM e planilha-base compatível.
- Conexão SAP e caminhos locais configurados para o ambiente de destino.
- **Dependências Python** ([`requirements.txt`](./requirements.txt)): `pandas>=1.5`, `openpyxl>=3.0`, `pywin32>=300`.

---

## Instalação e Execução

No terminal do Windows, dentro da pasta `Prod Forge`:

```powershell
py -m venv .venv
.\.venv\Scripts\activate
python -m pip install -r requirements.txt
python prod_forge.py
```

### Fluxo de Uso
1. Selecione a base de produção esperada pela aplicação.
2. Configure período, arquivos e pasta de saída.
3. Execute a atualização e acompanhe os logs etapa a etapa.
4. Valide os dados e tabelas dinâmicas na planilha gerada.

---

## Arquivos do Módulo

- [`prod_forge.py`](./prod_forge.py) — aplicação principal.
- [`requirements.txt`](./requirements.txt) — dependências Python.
- [`LICENSE`](./LICENSE) — licença do módulo.

---

## Contexto e Limitações

- Versão pública adaptada para portfólio: conexões SAP, caminhos e dados corporativos foram substituídos ou omitidos.
- Requer ambiente SAP GUI e planilha de produção no layout esperado; não opera como demonstração independente.
- Os resultados são históricos e aproximados, variando conforme volume de movimentações e ambiente.
