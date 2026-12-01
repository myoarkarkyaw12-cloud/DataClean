# DataClean — Auto Data Cleaning & Analytics Workspace

**DataClean** is a full-stack web application built with **Python (Flask)**, **SQLite**, and **Chart.js** that transforms raw `.csv` and `.xlsx` spreadsheets into sanitized, analysis-ready datasets with interactive visualizations, data quality scoring, cell-level diff previews, and downloadable `.csv`, `.xlsx`, and `.pdf` reports.

---

## Key Features

- **Zero-DLL Pure-Python File Engine:** Parses and exports `.csv` and OpenXML `.xlsx` files using only Python's standard library (`csv`, `zipfile`, `xml.etree.ElementTree`)—eliminating native C-extension/DLL blockers on restricted Windows environments.
- **Automated Data Cleaning Pipeline:**
  - Standardizes messy column headers to clean `snake_case`
  - Trims whitespace and normalizes missing-value tokens (`NULL`, `nan`, `None`, `N/A`, blanks)
  - Removes exact duplicate records
  - Normalizes common date formats to ISO `YYYY-MM-DD`
  - Imputes missing numeric cells with column medians and text cells with `"Unknown"`
  - Caps numeric outliers via the Interquartile Range (`1.5 × IQR`) rule
- **1-to-1 Frosted-Glass Workspace:** Dedicated sidebar panels for **Upload File**, **Quality KPIs**, **Visualisation**, **Before & After Diff**, **Column Profile (EDA)**, **Final Import (SQL Audit Trail)**, and **Settings**.
- **Interactive Visual Explorer:** Dynamically switch X-axis categories, Y-axis aggregations, and chart types (*Bar*, *Line*, *Doughnut*, *Polar Area*) powered by **Chart.js**.
- **Before vs. After Cell Diff & Search:** Toggle between **Cleaned** (with highlighted imputed and modified cells) and **Raw Input**, complete with live row search and pagination.
- **Multi-Format Exports:** Download cleaned `.csv` datasets, styled OpenXML `.xlsx` workbooks, and pure-Python `.pdf` data quality reports.
- **User Authentication & Account Settings:** Secure registration and login (`werkzeug.security` password hashing), per-user isolated SQLite audit logs, and in-app profile/password management.

---

## Tech Stack

- **Backend:** Python 3, Flask, SQLite3, Werkzeug Security
- **Frontend:** HTML5, CSS3 (Frosted-Glass Dark Theme), Vanilla JavaScript, Chart.js
- **File Processing:** Pure-Python CSV, OpenXML (`.xlsx`), and PDF 1.4 generators

---

## Project Structure

```text
DataClean/
├── app.py                  # Flask backend, ETL cleaning engine, auth, SQLite, XLSX & PDF exporters
├── requirements.txt        # Python dependencies (Flask, Gunicorn)
├── static/
│   ├── style.css           # Frosted-glass UI styling & responsive layout
│   └── script.js           # 1-to-1 panel switcher, drag-and-drop upload, Chart.js & table controls
└── templates/
    ├── index.html          # Main DataClean workspace dashboard
    └── auth.html           # Sign In & Create Account pages (with Dark/Light toggle)
