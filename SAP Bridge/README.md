<p align="center">
  <img src="../assets/mod-sap-bridge.svg" alt="SAP Bridge — Fluxo de extração paralela SAP para planilha mestre" width="100%" />
</p>

[← Voltar à suíte FLOW](../README.md)

---

## Visão Geral

- **Desafio:** A extração manual de diversos relatórios no SAP e a consolidação em uma planilha mestre consumiam tempo operacional elevado.
- **Solução:** Ferramenta desktop em Python (`Tkinter` + `tkcalendar`) que paraleliza extrações em **1 a 4 sessões SAP** e consolida os resultados automaticamente em Excel.
- **Resultado observado:** **`~1h30 → menos de 15 minutos`** no fluxo original *(redução superior a 83%)*.

---

## Como Funciona

1. Recebe pasta de destino, planilha mestre, período e quantidade de sessões (1 a 4) pela interface gráfica, persistindo preferências em JSON.
2. Executa extrações em paralelo via **SAP GUI Scripting / `win32com`** para os relatórios compatíveis.
3. Trata os dados com `pandas` e `openpyxl` e atualiza a planilha mestre via automação Excel COM.
4. Exibe progresso em tempo real até a conferência final.

---

## Tecnologias

`Python 3` · `SAP GUI Scripting` · `pywin32 (Windows COM)` · `pandas` · `openpyxl` · `Tkinter` · `tkcalendar`

---

## Pré-requisitos

- **Windows** com **Python 3** e `pip`.
- **SAP GUI for Windows** com scripting habilitado e permissões para as transações necessárias (`SAP_CONNECTION_NAME` é um placeholder).
- **Microsoft Excel desktop** com a planilha mestre no layout esperado.
- **Dependências Python** ([`requirements.txt`](./requirements.txt)): `pandas>=1.5`, `openpyxl>=3.0`, `pywin32>=300`, `tkcalendar>=1.6`.

---

## Instalação e Execução

No terminal do Windows, dentro da pasta `SAP Bridge`:

```powershell
py -m venv .venv
.\.venv\Scripts\activate
python -m pip install -r requirements.txt
python sap_bridge.py
```

### Fluxo de Uso
1. Selecione a pasta de destino e a planilha mestre.
2. Defina o período e o número de sessões simultâneas.
3. Escolha os relatórios desejados e inicie a execução.
4. Acompanhe o progresso e valide a consolidação no Excel.

---

## Arquivos do Módulo

- [`sap_bridge.py`](./sap_bridge.py) — aplicação principal.
- [`requirements.txt`](./requirements.txt) — dependências Python.
- [`LICENSE`](./LICENSE) — licença do módulo.

---

## Contexto e Limitações

- Versão pública adaptada para portfólio: conexões, caminhos e dados corporativos foram substituídos ou omitidos.
- Requer acesso autorizado ao ambiente SAP GUI e planilha mestre compatível; não funciona de modo independente.
- Os ganhos de tempo são históricos e aproximados, sujeitos ao volume de registros e desempenho da infraestrutura.
