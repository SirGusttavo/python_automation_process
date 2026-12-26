<p align="center">
  <img src="../assets/mod-pgr-orchestrator.svg" alt="PGR Orchestrator — Fluxo de lançamento automatizado de indicadores em portal web" width="100%" />
</p>

[← Voltar à suíte FLOW](../README.md)

---

## Visão Geral

- **Desafio:** Indicadores operacionais já calculados em planilhas precisavam ser lançados manualmente e de forma repetitiva em um portal web corporativo.
- **Solução:** Aplicação desktop em Python (`Tkinter` + `tkcalendar`) que lê os indicadores diretamente do Excel via `xlwings`/COM e automatiza o lançamento paralelo no portal web usando **Selenium WebDriver + Microsoft Edge**.
- **Resultado observado:** **`~2min30 → ~15 segundos por execução`** *(redução aproximada de 90% no cenário original)*.

---

## Como Funciona

1. Lê os valores da planilha-base diretamente pelo Excel desktop via `xlwings` / Windows COM.
2. Valida o período e as categorias de indicadores selecionadas na interface.
3. Executa o lançamento automatizado em paralelo no portal web com **Selenium / Microsoft Edge**.
4. Exibe barras de progresso e estimativa de tempo até a conferência final.

---

## Tecnologias

`Python 3` · `Selenium (WebDriver / Edge)` · `xlwings (Excel COM)` · `pywin32` · `Tkinter` · `tkcalendar`

---

## Pré-requisitos

- **Windows** com **Python 3** e `pip`.
- **Microsoft Excel desktop** e planilha-base no layout esperado.
- **Microsoft Edge** e WebDriver compatível (gerenciado automaticamente por versões recentes do Selenium).
- Acesso autorizado ao portal web de destino (`portal.example.com` no código é demonstrativo).
- **Dependências Python** ([`requirements.txt`](./requirements.txt)): `selenium>=4.0`, `xlwings>=0.27`, `pywin32>=300`, `tkcalendar>=1.6`.

---

## Instalação e Execução

No terminal do Windows, dentro da pasta `PGR Orchestrator`:

```powershell
py -m venv .venv
.\.venv\Scripts\activate
python -m pip install -r requirements.txt
python pgr_orchestrator.py
```

### Fluxo de Uso
1. Selecione a planilha-base e defina o período.
2. Escolha as categorias de indicadores a processar.
3. Inicie o lançamento e acompanhe as barras de progresso.
4. Confira os valores registrados no portal web.

---

## Arquivos do Módulo

- [`pgr_orchestrator.py`](./pgr_orchestrator.py) — aplicação principal.
- [`requirements.txt`](./requirements.txt) — dependências Python.
- [`LICENSE`](./LICENSE) — licença do módulo.

---

## Contexto e Limitações

- Versão pública adaptada para portfólio: URLs do portal, credenciais e dados corporativos foram omitidos ou substituídos.
- Requer acesso autorizado ao portal web corporativo e planilha compatível; não funciona fora desse ambiente.
- Os tempos informados são históricos e aproximados, variando conforme quantidade de indicadores e resposta do portal.
