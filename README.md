# Municipal Subsidy Reports — Report & Letter Package

![Before and after](docs/portada.png)

> Builds each municipality's monthly subsidy/contribution report, the cover letters and checks that every supporting document is still valid.

## Impact

| KPI | Before | After |
|---|---|---|
| Monthly time | ~6 h (est.) | **~45 min (−87 %)** |
| Expired documents reaching filing | possible | **0 (date read inside each PDF)** |
| E-mails per entity | manual, many attachments | **1 per entity, attachments verified** |
| Data changed without a person | — | **0: tool flags, person decides** |

## What it does
Reads the billing export, builds the report by concept with a recalculated balance sheet and a validation sheet,
generates the Word/PDF letters and a checklist, and drafts one e-mail per entity.

## KPIs this unlocks
Subsidies vs. contributions by municipality · balance trend · supporting-document expiry calendar.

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
