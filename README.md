# Audit Report Builder — Monthly External-Audit Report

![Before and after](docs/portada.png)

> Builds the monthly report for an external auditor: sorts dozens of system downloads, reconciles every total, draws the audit sample and fills the report tables.

## Impact

| KPI | Before | After |
|---|---|---|
| Time to build the monthly report | 3 h | **20 min (−89 %)** |
| Cross-checks between detail and summary | manual / partial | **automatic, every month** |
| Figures re-typed from PDF/Excel | dozens | **0** |
| Third-party evidence requests | after the reports arrived | **day 1 of the month** |
| Audit sample | picked by eye | **seeded, reproducible draw** |
| Re-run of a past month | not possible | **reproduces the delivered figures** |

## What it does
- **Request third-party evidence first** (day 1): picks the sample from master data and drafts the e-mails, so external
  copies arrive while reports are still being downloaded.
- **Create the month's folder layout** and **sort every download** into place by its content, not by its name.
- **Reconcile:** detail file = summary report, urban + rural = total; stops with "DIFFERENCES FOUND" if not.
- **Fill the report tables** in a copy (originals untouched); anything uncertain is highlighted with a note.
- Rules were verified against previously delivered months and against the auditor's own counts.

```mermaid
flowchart LR
  A[Day 1: sample + evidence requests] --> B[Downloads in one folder]
  B --> C[Auto-sort by content]
  C --> D{Reconcile totals}
  D -->|OK| E[Fill table copies]
  D -->|differences| F[Stop + report]
```

## KPIs this unlocks
Active accounts by segment and month · new accounts · data-completeness indicators · billed vs. reported totals ·
audit observations closed.

## Run it
```bat
instalar.bat          :: creates an isolated virtual environment (first time only)
menu.bat              :: opens the menu
```
Copy `config_ejemplo.py` to `config.py` and point it to your folders.
Tests: `python -m pytest -q`

---

## About this repository
Built by **Andrés Felipe Galvis** (Industrial Engineer · Data Analyst & Automation Lead) for the commercial area of a
regulated public-services company, and published in **sanitized form with the employer's permission**: no company names,
no customer data, no credentials. Every account number, e-mail and figure in the code is synthetic. Code comments and
the console menu are in Spanish (the team's language); a Spanish write-up is in [`docs/README.es.md`](docs/README.es.md).

**Design principles used across all my tools:** drafts, never auto-send · never edit the original files ·
every run leaves an audit trail · doubtful values are flagged for a human, not guessed.

📫 [LinkedIn](https://linkedin.com/in/andresgalvis99) · [All projects](https://github.com/afgalvis29)
