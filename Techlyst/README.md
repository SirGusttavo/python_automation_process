<p align="center">
  <img src="../assets/mod-techlyst.svg" alt="Techlyst — Fluxo de extração paralela de listas técnicas BOM no SAP" width="100%" />
</p>

[← Voltar à suíte FLOW](../README.md)

---

## Visão Geral

- **Desafio:** Consultar listas técnicas (*Bill of Materials* — BOM) material por material no SAP e classificá-las em planilhas demandava esforço manual elevado para grandes lotes.
- **Solução:** Aplicação desktop em Python que paraleliza consultas às transações SAP **`C203`** e **`MM03`** em múltiplas sessões simultâneas, classifica os materiais e exporta os resultados em `.xlsx`.
- **Resultado observado:** **`Mais de 180 materiais processados em ~1 hora`** utilizando **4 sessões SAP** no cenário original.

---

## Como Funciona

1. Recebe a lista de materiais e a configuração de sessões simultâneas pela interface `Tkinter`.
2. Distribui as consultas às transações **`C203`** e **`MM03`** em múltiplas sessões via **SAP GUI Scripting / `pywin32`** com sincronização entre trabalhadores.
3. Trata e classifica os componentes com `pandas`, salvando preferências auxiliares em JSON.
4. Exporta as listas técnicas estruturadas em Excel (`.xlsx`) com `openpyxl`.

---

## Tecnologias

`Python 3` · `SAP GUI Scripting` · `pywin32 (Windows COM)` · `pandas` · `openpyxl` · `Tkinter`

---

## Pré-requisitos

- **Windows** com **Python 3** e `pip`.
- **SAP GUI for Windows** com scripting habilitado, acesso às transações `C203` e `MM03` e permissão para abertura simultânea de múltiplas sessões (`SAP_CONNECTION_NAME` é um placeholder).
- Lista de materiais válida e permissão de escrita na pasta de saída.
- **Dependências Python** ([`requirements.txt`](./requirements.txt)): `pandas>=1.5`, `openpyxl>=3.0`, `pywin32>=300`.

---

## Instalação e Execução

No terminal do Windows, dentro da pasta `Techlyst`:

```powershell
py -m venv .venv
.\.venv\Scripts\activate
python -m pip install -r requirements.txt
python techlyst.py
```

### Fluxo de Uso
1. Informe os materiais e os parâmetros de extração na interface.
2. Defina a quantidade de sessões simultâneas suportada pelo ambiente.
3. Inicie o processamento e acompanhe os logs de status.
4. Revise as classificações e o arquivo `.xlsx` exportado.

---

## Arquivos do Módulo

- [`techlyst.py`](./techlyst.py) — aplicação principal.
- [`requirements.txt`](./requirements.txt) — dependências Python.
- [`LICENSE`](./LICENSE) — licença do módulo.

---

## Contexto e Limitações

- Versão pública adaptada para portfólio: conexões SAP, identificadores e dados corporativos foram substituídos ou omitidos.
- Requer acesso autorizado ao SAP GUI e suporte a múltiplas sessões; não funciona como demonstração independente.
- A produtividade informada (`180+ materiais/h`) é histórica e aproximada, dependendo do tamanho das BOMs e latência do ambiente SAP.
