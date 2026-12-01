# DataClean — Auto Data Cleaning & Analytics Workspace

A full-stack web application built with **Python (Flask)**, **SQLite**, and **Chart.js** that transforms raw `.csv` and `.xlsx` spreadsheets into clean, analysis-ready datasets with interactive visualizations, data quality scoring, before-and-after diff tables, and downloadable `.csv`, `.xlsx`, and `.pdf` reports[cite: 6, 7, 8].

## Key Features

- **Bright Pastel Analytics UI & DC Brand Identity:** Crisp light-mode workspace featuring a soft mint frame (`#A7C8C2`), off-white canvas (`#F7F9FB`), white cards (`#FFFFFF`), pastel teal (`#7AC7C4`), indigo (`#5B5BD6`), and coral (`#F49B9B`) accents, paired with a custom **DC** monogram mark (`static/dc-logo.png`) and favicon.
- **Zero-DLL Pure-Python File Engine:** Custom `.csv` and OpenXML (`.xlsx`) readers and writers built on Python's standard library (`csv`, `zipfile`, `xml.etree.ElementTree`, `statistics`) with zero external native DLL dependencies[cite: 7, 8].
- **Automated Cleaning Pipeline:** Standardizes headers to `snake_case`, trims whitespace and missing-value tokens (`NULL`, `nan`, `None`, `N/A`, blanks), deduplicates rows, normalizes common date formats to `YYYY-MM-DD`, imputes missing numeric/text values, and caps numeric outliers using IQR bounds[cite: 8].
- **Data Health Score & EDA Profiling:** Calculates a data health score alongside column-level completeness bars, null counts, unique cardinality, and summary statistics (Min, Max, Mean, Median)[cite: 8].
- **Before & After Diff Comparison:** Interactive searchable and paginated comparison table highlighting imputed and standardized cells against raw input[cite: 8].
- **Interactive Chart.js Explorer:** Switch X-Axis categories, Y-Axis metrics, row ranges, and chart views (`Bar`, `Line`, `Doughnut`) dynamically in the browser[cite: 8].
- **Multi-Format Exports & User Isolation:** Download cleaned `.csv`, styled `.xlsx`, and `.pdf` reports with per-user authentication, profile/password management, and private SQLite audit logs[cite: 8].

## Tech Stack

- **Backend:** Python 3, Flask, SQLite3, Werkzeug Security[cite: 8]
- **Frontend:** HTML5, CSS3, JavaScript, Chart.js[cite: 8]
- **File & Report Generation:** Pure-Python OpenXML (`.xlsx`) & PDF 1.4 (`zipfile`, `xml.etree.ElementTree`)[cite: 8]

## Project Structure

```text
DataClean/
├── app.py                  # Flask routes, cleaning engine, EDA profiler, XLSX & PDF exporters
├── requirements.txt        # Python dependencies (Flask, Gunicorn)
├── .gitignore              # Excludes cleaning_logs.db, uploads/, and __pycache__/
├── static/
│   ├── style.css           # Pastel light-mode UI stylesheet
│   ├── script.js           # Charts, sparklines, drag-and-drop, table search/pagination & tabs
│   └── dc-logo.png         # DataClean DC monogram logo & favicon
└── templates/
    ├── index.html          # Main DataClean workspace & analytics dashboard
    └── auth.html           # Sign In & Create Account pages
