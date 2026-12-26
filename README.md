<p align="center">
  <img src="assets/hero-flow.svg" alt="FLOW — Suíte Animada de Automação Operacional em Python" width="100%" />
</p>

<p align="center">
  <a href="#módulos">Módulos</a> ·
  <a href="#tecnologias">Tecnologias</a> ·
  <a href="#execução">Execução</a> ·
  <a href="#limitações">Limitações</a>
</p>

---

## Módulos

<p align="center">
  <img src="assets/pipeline-flow.svg" alt="Mapa Animado dos 6 módulos da suíte FLOW" width="100%" />
</p>

| Módulo | Integrações | Resultado Observado *(aprox.)* | Docs |
| :--- | :--- | :--- | :---: |
| **VISCONF Engine** | SAP GUI · `openpyxl` · `xlwings` | `~40 min → ~2 min` *(~95%)* | [README](./Visconf/README.md) |
| **SAP Bridge** | SAP GUI (1–4 sessões) · `pandas` · COM | `~1h30 → <15 min` *(>83%)* | [README](./SAP%20Bridge/README.md) |
| **Lot Miner** | Selenium/Edge (SSRS) · SAP MB52 | `~10–15s → ~2s/lote` *(~1h → <10m)* | [README](./Lot%20Miner/README.md) |
| **PGR Orchestrator** | Excel COM (`xlwings`) · Selenium/Edge | `~2m30 → ~15s` *(~90%)* | [README](./PGR%20Orchestrator/README.md) |
| **Prod Forge** | SAP GUI (`MB51`/`COR3`/`MM03`) · COM | `~10 min → ~2 min` *(~80%)* | [README](./Prod%20Forge/README.md) |
| **Techlyst** | SAP GUI (`C203`/`MM03`, 4x) · `pandas` | `180+ materiais / ~1h` | [README](./Techlyst/README.md) |

---

## Tecnologias

`Python 3` · `SAP GUI Scripting` · `pywin32 (COM)` · `Selenium / Edge` · `pandas` · `openpyxl` · `xlwings` · `Tkinter` · `tkcalendar`

---

## Execução

**Pré-requisitos:** Windows, Python 3 e, conforme o módulo, SAP GUI (scripting ativo), Excel desktop e Microsoft Edge.

```powershell
git clone https://github.com/SirGusttavo/python_automation_process.git
cd python_automation_process\Visconf
py -m venv .venv
.\.venv\Scripts\activate
python -m pip install -r requirements.txt
python visconf.py
```

---

## Limitações

Versão pública de portfólio: conexões, URLs e dados corporativos foram omitidos/substituídos. Os módulos dependem do ambiente corporativo (SAP/SSRS/Portal/Excel) para execução real e cada pasta possui sua `LICENSE` e `requirements.txt`.
