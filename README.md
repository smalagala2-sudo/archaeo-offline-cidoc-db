# archaeo-offline-cidoc-db

Open-Source, Offline-First, CIDOC-CRM Aligned Software Architecture for High-Volume Archaeological Collections.

An offline desktop application (Python / Tkinter / SQLite) for registering and managing archaeological artifacts at the trench-to-museum level, with CIDOC-CRM (ISO 21127) JSON/XML export, QR labels, annual/progress reports (PDF/PPTX), seriation tools and legacy Excel import.

> **Data notice:** This repository contains **synthetic demonstration data only** (`sample_data/demo.db`). Real institutional records are not published, in line with institutional data-governance policy.

## Requirements
Python 3.10+ (Windows recommended; Sinhala PDF output uses a Windows font).

```bash
pip install -r requirements.txt
```

## Run with demo data
```bash
mkdir data
copy sample_data\demo.db data\archaeology.db      # Windows
python app.py
```
On first run the app creates one `admin` account with a **random one-time password**, written to `data/FIRST_RUN_CREDENTIALS.txt`. Log in, change the password, then delete that file.

## Optional AI assistant
Set your own Anthropic API key as an environment variable (never commit keys):
```powershell
setx ANTHROPIC_API_KEY "your-key"
```

## CIDOC-CRM export
Menu: **CIDOC-CRM Export (JSON/XML)** maps internal database columns to CIDOC-CRM classes and properties (see `export_cidoc_crm` in `app.py`).

## Citation
See `CITATION.cff`. A Zenodo DOI is issued for each tagged release.

## Licence
MIT, see `LICENSE`.
