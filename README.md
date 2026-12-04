# Industrial Data Automation Portfolio

Small, working demos of the kind of work I do: turning raw process data into clean, automated reports with **PI System, Python, VBA and Excel**.

> All data in this repo is **simulated**. Nothing here comes from a client or a real plant.

| Demo | What it shows | Stack |
|---|---|---|
| [vba-report-automation](vba-report-automation/) | One click turns a raw CSV of sensor readings into a multi-sheet Excel report with charts | Excel VBA |
| [python-data-pipeline](python-data-pipeline/) | Clean, flag outliers, aggregate and export a formatted Excel report from the command line | Python, pandas |
| [pi-web-api-demo](pi-web-api-demo/) | Pull a tag's recorded values from PI Web API (or simulated data) and build a report | Python, requests, PI Web API |

`profile/` holds my Upwork profile text and proposal templates.

## Quick start (Python demos)

```bash
cd python-data-pipeline
pip install -r requirements.txt
python generate_sample_data.py
python pipeline.py sample_data/process_data.csv -o report.xlsx
```

## Status
- Python pipeline: run and checked on the sample data.
- PI Web API demo: mock mode run and checked. Live mode follows the documented PI Web API endpoints but has **not** been tested against a real server yet.
- VBA macro: written but needs a test run in desktop Excel before it is shown to clients (see its README).
