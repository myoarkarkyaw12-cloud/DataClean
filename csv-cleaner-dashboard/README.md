# DataPulse — Automated Data Cleaning & Analytics Studio

A full-stack web application built with **Python (Flask)**, **SQLite**, and **Chart.js** that transforms raw `.csv` and `.xlsx` spreadsheets into sanitized, analysis-ready datasets with interactive visualizations, data quality scoring, and downloadable PDF/Excel reports.

## Key Features

- **Zero-Dependency File Engine:** Custom pure-Python `.csv` and OpenXML (`.xlsx`) parsers and writers—runs without external native DLL dependencies (`pandas`/`numpy`).
- **Configurable Cleaning Pipeline:** Toggle exact duplicate removal, `snake_case` header normalization, `YYYY-MM-DD` ISO date standardization, title-case text formatting, IQR outlier capping, and missing-value strategies (Median, Mean, or Drop Rows).
- **Data Quality & EDA Profiling:** Computes an automated Data Health Score (`0–100%`) alongside column-level completeness bars, null counts, unique cardinality, and summary statistics (Min, Max, Mean, Median).
- **Before & After Diff Comparison:** Interactive searchable and paginated data table highlighting imputed cells and standardized values against raw input.
- **Interactive Data Visualization:** Multi-axis Chart.js explorer supporting Bar, Line, Doughnut, and Polar Area charts across any categorical and numeric columns.
- **Multi-Format Exports:** One-click downloads for cleaned `.csv`, styled `.xlsx` (auto-fitted column widths and formatted headers), and pure-Python `.pdf` Data Quality Reports.
- **User Authentication & Private Audit Trail:** Sign up, sign in, or use one-click **Demo Guest** access with per-user SQLite run history isolation and dark/light studio themes.

## Tech Stack

- **Backend:** Python 3, Flask, SQLite3, Werkzeug Security
- **Frontend:** HTML5, CSS3 (Dark/Light Studio Theme), Vanilla JavaScript, Chart.js
- **File & Report Generation:** Pure-Python OpenXML (`.xlsx`) & PDF 1.4 (`zipfile`, `xml.etree.ElementTree`)

## Project Structure

```text
csv-cleaner-dashboard/
├── app.py                  # Flask routes, cleaning engine, EDA profiler, XLSX & PDF generators
├── requirements.txt        # Python dependencies (Flask, Gunicorn)
├── .gitignore              # Excludes local SQLite DB and temporary uploads
├── static/
│   ├── style.css           # Dark/Light studio UI, diff highlights, responsive grid
│   └── script.js           # Drag-and-drop upload, Chart.js explorer, table search/pagination
└── templates/
    ├── index.html          # Main analytics & cleaning workspace
    └── auth.html           # Login, registration & demo guest accessgit clone [https://github.com/myoarkarkyaw12-cloud/csv-cleaner-dashboard.git](https://github.com/myoarkarkyaw12-cloud/csv-cleaner-dashboard.git)
cd csv-cleaner-dashboard