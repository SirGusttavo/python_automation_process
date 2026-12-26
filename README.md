<p align="center">
  <img src="assets/hero-flow.svg" alt="FLOW — Suíte Animada de Automação Operacional em Python" width="100%" />
</p>

<p align="center">
  <a href="#o-problema">Problema</a> ·
  <a href="#arquitetura-e-relação-entre-os-módulos">Arquitetura</a> ·
  <a href="#módulos-e-resultados-observados">Módulos</a> ·
  <a href="#tecnologias">Tecnologias</a> ·
  <a href="#instalação-e-execução-individual">Execução</a> ·
  <a href="#limitações">Limitações</a>
</p>

---

## O Problema

Rotinas industriais e de planejamento operacional frequentemente dependem de múltiplas consultas repetitivas no **SAP GUI**, portais web (**SSRS** e portais internos) e consolidações manuais em **Microsoft Excel**. Além do tempo elevado de execução, esse trabalho manual aumenta o risco de erros de digitação, divergências entre planilhas e atrasos na tomada de decisão.

O **FLOW** reúne **6 ferramentas desktop independentes em Python** construídas para automatizar essas etapas ponta a ponta — da extração paralela à consolidação formatada em planilhas e lançamento em portais.

---

## Arquitetura e Relação entre os Módulos

<p align="center">
  <img src="assets/pipeline-flow.svg" alt="Mapa Animado dos 6 módulos da suíte FLOW" width="100%" />
</p>

Cada módulo é uma aplicação desktop isolada (com sua própria interface `Tkinter`, `requirements.txt` e `LICENSE`), compartilhando o mesmo padrão arquitetural de integração com sistemas legados no Windows:

```mermaid
flowchart LR
  subgraph Fontes["Fontes Corporativas"]
    SAP["SAP GUI Scripting<br/>(MB51 / MB52 / COR3 / MM03 / C203)"]
    WEB["Portais Web & SSRS<br/>(Selenium + Edge)"]
    XLS["Planilhas-Base Excel<br/>(openpyxl / xlwings COM)"]
  end

  subgraph Modulos["Suíte FLOW (6 Aplicações Desktop em Python)"]
    M1["VISCONF Engine<br/>Explosão de BOM & Insumos"]
    M2["SAP Bridge<br/>Extração Paralela (1–4 sessões)"]
    M3["Lot Miner<br/>SSRS Paralelo + SAP MB52"]
    M4["PGR Orchestrator<br/>Excel → Portal Web"]
    M5["Prod Forge<br/>Controles & Tabelas Dinâmicas"]
    M6["Techlyst<br/>BOM em Lote (4 sessões SAP)"]
  end

  SAP --> M1 & M2 & M3 & M5 & M6
  WEB --> M3
  XLS --> M1 & M2 & M4 & M5
  M4 --> WEB
```

---

## Módulos e Resultados Observados

| Módulo | Integrações | Resultado Observado *(histórico / aprox.)* | Documentação |
| :--- | :--- | :--- | :---: |
| **VISCONF Engine** | SAP GUI · `openpyxl` · `xlwings` | `~40 min → ~2 min` *(redução aprox. de 95%)* | [README](./Visconf/README.md) |
| **SAP Bridge** | SAP GUI (1–4 sessões) · `pandas` · Excel COM | `~1h30 → <15 min` *(redução superior a 83%)* | [README](./SAP%20Bridge/README.md) |
| **Lot Miner** | Selenium/Edge (SSRS) · SAP `MB52` *(opcional)* | `~10–15s → ~2s/lote` · rotinas de `~1h → <10 min` | [README](./Lot%20Miner/README.md) |
| **PGR Orchestrator** | Excel COM (`xlwings`) · Selenium/Edge | `~2m30 → ~15s` por execução *(redução aprox. de 90%)* | [README](./PGR%20Orchestrator/README.md) |
| **Prod Forge** | SAP GUI (`MB51`/`COR3`/`MM03`) · Excel COM | `~10 min → ~2 min` por atualização *(redução aprox. de 80%)* | [README](./Prod%20Forge/README.md) |
| **Techlyst** | SAP GUI (`C203`/`MM03`, 4 sessões) · `pandas` | `180+ materiais` processados em `~1h` | [README](./Techlyst/README.md) |

> **Evidências e contexto das métricas:** Os tempos listados representam medições históricas aproximadas registradas durante a operação no ambiente original, comparando o fluxo manual anterior com a execução automatizada. Os valores variam conforme volume de dados, latência da rede e número de sessões paralelas configuradas — não representam garantias fixas nem projeções financeiras.

---

## Tecnologias

`Python 3` · `SAP GUI Scripting` · `pywin32 (Windows COM)` · `Selenium / Microsoft Edge` · `pandas` · `openpyxl` · `xlwings` · `Tkinter` · `tkcalendar`

---

## Instalação e Execução Individual

**Pré-requisitos:** Windows, Python 3 (`pip`) e, conforme o módulo escolhido, **SAP GUI for Windows** (scripting habilitado), **Microsoft Excel desktop** e **Microsoft Edge**.

```powershell
git clone https://github.com/SirGusttavo/python_automation_process.git
cd python_automation_process
```

Para executar qualquer módulo isoladamente, entre na respectiva pasta, crie um ambiente virtual e instale o `requirements.txt` local:

| Módulo | Pasta | Script Principal |
| :--- | :--- | :--- |
| **VISCONF Engine** | `Visconf` | `python visconf.py` |
| **SAP Bridge** | `SAP Bridge` | `python sap_bridge.py` |
| **Lot Miner** | `Lot Miner` | `python lot_miner.py` |
| **PGR Orchestrator** | `PGR Orchestrator` | `python pgr_orchestrator.py` |
| **Prod Forge** | `Prod Forge` | `python prod_forge.py` |
| **Techlyst** | `Techlyst` | `python techlyst.py` |

Exemplo de instalação e execução (módulo `Visconf`):

```powershell
cd "Visconf"
py -m venv .venv
.\.venv\Scripts\activate
python -m pip install -r requirements.txt
python visconf.py
```

---

## Limitações

- **Versão pública de portfólio:** conexões SAP, URLs internas (SSRS/portais), caminhos locais e dados corporativos foram omitidos ou substituídos por placeholders ilustrativos.
- **Dependência de ambiente corporativo:** os módulos requerem acesso autorizado ao SAP GUI, Excel desktop e/ou sistemas web no layout original; não operam como demonstração independente fora desse contexto.
- **Licenciamento e dependências:** cada pasta contém seu próprio `requirements.txt` e arquivo `LICENSE`.
