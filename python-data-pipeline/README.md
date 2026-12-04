# Process data cleaning pipeline

CSV in, formatted Excel report out.

Steps: drop bad-quality readings → flag outliers (robust median/MAD z-score, per tag) → interpolate short gaps → daily min/max/mean per tag → Excel with a data-quality sheet.

```bash
pip install -r requirements.txt
python generate_sample_data.py                 # simulated data, with injected gaps, spikes, bad flags
python pipeline.py sample_data/process_data.csv -o report.xlsx
python pipeline.py --help
```

Sample run (seed 42): 3,024 rows, 24 bad-quality points, 12 outliers removed, 54 gaps filled.

Input columns: `Timestamp, Tag, Value, Unit, Quality`.
