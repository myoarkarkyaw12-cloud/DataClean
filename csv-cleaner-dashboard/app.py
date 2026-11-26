import csv
import io
import json
import os
import re
import sqlite3
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from functools import wraps
from html import escape
from statistics import mean, median
from flask import (
    Flask, render_template, request, send_from_directory,
    flash, redirect, url_for, session, Response, abort
)
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "datapulse_dev_secret_key_2026")
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024  # 5 MB upload cap

UPLOAD_FOLDER = "uploads"
DB_NAME = "cleaning_logs.db"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)


def init_db():
    """Creates users and user-scoped cleaning_history tables with safe schema migration."""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            email TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            created_at TEXT NOT NULL
        )
    """)
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS cleaning_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER,
            original_filename TEXT NOT NULL,
            cleaned_filename TEXT NOT NULL,
            cleaned_xlsx TEXT,
            rows_before INTEGER,
            rows_after INTEGER,
            duplicates_removed INTEGER,
            missing_values_filled INTEGER,
            outliers_capped INTEGER DEFAULT 0,
            quality_score INTEGER DEFAULT 100,
            report_json TEXT,
            processed_at TEXT,
            FOREIGN KEY (user_id) REFERENCES users(id)
        )
    """)

    cols = [r[1] for r in cursor.execute("PRAGMA table_info(cleaning_history)").fetchall()]
    migrations = {
        "user_id": "INTEGER",
        "cleaned_xlsx": "TEXT",
        "outliers_capped": "INTEGER DEFAULT 0",
        "quality_score": "INTEGER DEFAULT 100",
        "report_json": "TEXT",
    }
    for col_name, col_type in migrations.items():
        if col_name not in cols:
            cursor.execute(f"ALTER TABLE cleaning_history ADD COLUMN {col_name} {col_type}")

    conn.commit()
    conn.close()


init_db()


def login_required(view_func):
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if "user_id" not in session:
            flash("Please sign in or click Demo Workspace to continue.")
            return redirect(url_for("login"))
        return view_func(*args, **kwargs)
    return wrapped


@app.errorhandler(413)
def file_too_large(_e):
    flash("Upload failed: File exceeds the 5 MB size limit.")
    return redirect(url_for("index"))


def cleanup_old_uploads(max_files=40):
    files = [
        os.path.join(UPLOAD_FOLDER, f)
        for f in os.listdir(UPLOAD_FOLDER)
        if os.path.isfile(os.path.join(UPLOAD_FOLDER, f))
    ]
    if len(files) > max_files:
        files.sort(key=os.path.getmtime)
        for old_file in files[:-max_files]:
            try:
                os.remove(old_file)
            except OSError:
                pass


# ==================== PURE-PYTHON HELPERS (XLSX, PDF, STATS) ====================

def _try_float(val):
    try:
        return float(val)
    except (ValueError, TypeError):
        return None


def _try_parse_date(val):
    s = str(val).strip()
    if not s or len(s) < 6 or len(s) > 25:
        return None
    formats = (
        "%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y",
        "%d-%m-%Y", "%m-%d-%Y", "%b %d, %Y", "%B %d, %Y", "%d %b %Y"
    )
    for fmt in formats:
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def _percentile(sorted_vals, pct):
    n = len(sorted_vals)
    if n == 0:
        return 0.0
    if n == 1:
        return float(sorted_vals[0])
    k = (n - 1) * pct
    f = int(k)
    c = min(f + 1, n - 1)
    return sorted_vals[f] + (k - f) * (sorted_vals[c] - sorted_vals[f])


def _col_letter_to_idx(cell_ref):
    letters = "".join(ch for ch in cell_ref if ch.isalpha()).upper()
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _col_to_excel_letter(n):
    letters = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def read_xlsx_rows(file_stream):
    """Reads the first worksheet of any .xlsx file using pure Python."""
    data = file_stream.read()
    if not zipfile.is_zipfile(io.BytesIO(data)):
        raise ValueError("Invalid .xlsx file (save older .xls files as .xlsx first).")

    with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
        names_map = {name.lstrip("/"): name for name in zf.namelist()}

        shared_strings = []
        if "xl/sharedStrings.xml" in names_map:
            ss_root = ET.fromstring(zf.read(names_map["xl/sharedStrings.xml"]))
            for si in ss_root.findall(".//{*}si"):
                shared_strings.append("".join(t.text or "" for t in si.findall(".//{*}t")))

        sheet_path = None
        if "xl/workbook.xml" in names_map and "xl/_rels/workbook.xml.rels" in names_map:
            wb_root = ET.fromstring(zf.read(names_map["xl/workbook.xml"]))
            rels_root = ET.fromstring(zf.read(names_map["xl/_rels/workbook.xml.rels"]))

            rel_targets = {}
            for rel in rels_root.findall(".//{*}Relationship"):
                r_id = rel.attrib.get("Id")
                target = rel.attrib.get("Target", "").lstrip("/")
                if target and not target.startswith("xl/"):
                    target = f"xl/{target}"
                rel_targets[r_id] = target

            first_sheet = wb_root.find(".//{*}sheets/{*}sheet")
            if first_sheet is not None:
                for attr_k, attr_v in first_sheet.attrib.items():
                    if attr_k.endswith("}id") and attr_v in rel_targets:
                        sheet_path = names_map.get(rel_targets[attr_v])
                        break

        if not sheet_path:
            sheet_files = sorted(
                (orig for norm, orig in names_map.items() if re.match(r"^xl/worksheets/sheet\d*\.xml$", norm)),
                key=lambda s: [int(p) if p.isdigit() else p for p in re.split(r"(\d+)", s)]
            )
            if not sheet_files:
                raise ValueError("No worksheet found inside the uploaded Excel file.")
            sheet_path = sheet_files[0]

        sheet_root = ET.fromstring(zf.read(sheet_path))
        raw_rows = []

        for row_el in sheet_root.findall(".//{*}sheetData/{*}row"):
            row_dict = {}
            max_col = -1
            for c_el in row_el.findall("{*}c"):
                ref = c_el.attrib.get("r", "")
                c_idx = _col_letter_to_idx(ref) if ref else (max_col + 1)
                max_col = max(max_col, c_idx)

                cell_type = c_el.attrib.get("t", "")
                val = ""
                if cell_type == "s":
                    v_el = c_el.find("{*}v")
                    if v_el is not None and v_el.text is not None:
                        s_idx = int(v_el.text)
                        val = shared_strings[s_idx] if s_idx < len(shared_strings) else ""
                elif cell_type == "inlineStr":
                    val = "".join(t.text or "" for t in c_el.findall(".//{*}t"))
                elif cell_type == "b":
                    v_el = c_el.find("{*}v")
                    val = "TRUE" if (v_el is not None and v_el.text == "1") else "FALSE"
                else:
                    v_el = c_el.find("{*}v")
                    if v_el is not None and v_el.text is not None:
                        val = v_el.text
                row_dict[c_idx] = val

            if max_col >= 0:
                row_list = [row_dict.get(i, "") for i in range(max_col + 1)]
                while row_list and str(row_list[-1]).strip() == "":
                    row_list.pop()
                if row_list:
                    raw_rows.append(row_list)

        return raw_rows


def save_as_xlsx(headers, rows, filepath):
    """Writes a clean OpenXML .xlsx spreadsheet using pure Python."""
    num_cols = max(len(headers), 1)
    num_rows = len(rows) + 1
    end_col_letter = _col_to_excel_letter(num_cols)
    span_attr = f"1:{num_cols}"

    sheet_rows = []
    header_cells = [
        f'<c r="{_col_to_excel_letter(c_idx)}1" t="inlineStr" s="1"><is><t xml:space="preserve">{escape(str(h))}</t></is></c>'
        for c_idx, h in enumerate(headers, start=1)
    ]
    sheet_rows.append(f'<row r="1" spans="{span_attr}">{"".join(header_cells)}</row>')

    for r_idx, row in enumerate(rows, start=2):
        cells = []
        for c_idx, val in enumerate(row, start=1):
            ref = f"{_col_to_excel_letter(c_idx)}{r_idx}"
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                cells.append(f'<c r="{ref}" s="0"><v>{val}</v></c>')
            else:
                cells.append(f'<c r="{ref}" t="inlineStr" s="0"><is><t xml:space="preserve">{escape(str(val))}</t></is></c>')
        sheet_rows.append(f'<row r="{r_idx}" spans="{span_attr}">{"".join(cells)}</row>')

    cols_xml = []
    for c_idx, h in enumerate(headers, start=1):
        max_len = max([len(str(h))] + [len(str(r[c_idx - 1])) for r in rows if c_idx - 1 < len(r)])
        cols_xml.append(f'<col min="{c_idx}" max="{c_idx}" width="{min(max_len + 5, 45)}" customWidth="1"/>')

    worksheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="A1:{end_col_letter}{num_rows}"/>'
        f'<cols>{"".join(cols_xml)}</cols>'
        f'<sheetData>{"".join(sheet_rows)}</sheetData>'
        '</worksheet>'
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>'
        '<fills count="3"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF4F46E5"/></patternFill></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>'
        '</styleSheet>'
    )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styleSheet+xml"/>'
        '</Types>'
    )

    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="Cleaned Data" sheetId="1" r:id="rId1"/></sheets>'
        '</workbook>'
    )

    workbook_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>'
    )

    with zipfile.ZipFile(filepath, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", rels_xml)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", worksheet_xml)


def generate_pdf_bytes(report):
    """Generates a valid multi-line PDF 1.4 Data Quality Report using pure Python (zero DLLs)."""
    def pdf_escape(text):
        ascii_text = str(text).encode("latin-1", "replace").decode("latin-1")
        return ascii_text.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")

    stats = report["stats"]
    opts = report["options"]
    profile = report["profile"]

    lines = [
        ("F2", 16, "DATAPULSE - DATA QUALITY & PREPROCESSING REPORT"),
        ("F1", 10, f"Generated: {report['processed_at']}   |   Analyst: {report['username']}"),
        ("F1", 10, f"Source File: {report['original_filename']}   |   Run ID: #{report['run_id']}"),
        ("F1", 10, "-" * 86),
        ("F2", 12, "1. EXECUTIVE DATA QUALITY SUMMARY"),
        ("F1", 10, f"Overall Data Quality Score : {stats['quality_score']}% (Before: {stats['raw_quality_score']}% -> After: 100%)"),
        ("F1", 10, f"Row Retention              : {stats['rows_before']} input rows -> {stats['rows_after']} clean rows"),
        ("F1", 10, f"Duplicates Removed         : {stats['duplicates_removed']}"),
        ("F1", 10, f"Missing Values Imputed     : {stats['missing_values_filled']}"),
        ("F1", 10, f"IQR Outliers Capped        : {stats['outliers_capped']}"),
        ("F1", 10, f"Active Schema Columns      : {stats['columns_count']}"),
        ("F1", 10, ""),
        ("F2", 12, "2. CONFIGURED CLEANING PIPELINE RULES"),
        ("F1", 10, f"- Remove Exact Duplicates : {'Enabled' if opts['remove_duplicates'] else 'Disabled'}"),
        ("F1", 10, f"- Snake-Case Headers      : {'Enabled' if opts['snake_headers'] else 'Disabled'}"),
        ("F1", 10, f"- ISO-8601 Date Standard  : {'Enabled' if opts['normalize_dates'] else 'Disabled'}"),
        ("F1", 10, f"- Title-Case Text Values  : {'Enabled' if opts['title_case_text'] else 'Disabled'}"),
        ("F1", 10, f"- Cap Numeric Outliers    : {'Enabled' if opts['cap_outliers'] else 'Disabled'}"),
        ("F1", 10, f"- Missing Value Strategy  : {opts['missing_strategy'].upper()}"),
        ("F1", 10, ""),
        ("F2", 12, "3. COLUMN-LEVEL DATA QUALITY & EDA PROFILE"),
        ("F2", 9, f"{'COLUMN':<22} {'TYPE':<10} {'NULLS':<7} {'UNIQUE':<8} {'MIN':<10} {'MAX':<10} {'MEDIAN':<10}"),
        ("F1", 9, "-" * 86),
    ]

    for col in profile[:26]:
        lines.append((
            "F1", 9,
            f"{str(col['name'])[:21]:<22} {str(col['dtype'])[:9]:<10} {str(col['nulls']):<7} "
            f"{str(col['unique']):<8} {str(col['min'])[:9]:<10} {str(col['max'])[:9]:<10} {str(col['median'])[:9]:<10}"
        ))

    content_ops = ["BT"]
    y = 755
    for font_tag, size, text in lines:
        if y < 45:
            break
        content_ops.append(f"/{font_tag} {size} Tf 1 0 0 1 42 {y} Tm ({pdf_escape(text)}) Tj")
        y -= (size + 6)
    content_ops.append("ET")
    stream_data = "\n".join(content_ops).encode("latin-1")

    objects = [
        b"1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n",
        b"2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n",
        b"3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> >> endobj\n",
        f"4 0 obj << /Length {len(stream_data)} >> stream\n".encode("latin-1") + stream_data + b"\nendstream endobj\n",
        b"5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Courier >> endobj\n",
        b"6 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Courier-Bold >> endobj\n",
    ]

    pdf = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objects:
        offsets.append(len(pdf))
        pdf.extend(obj)

    xref_pos = len(pdf)
    pdf.extend(f"xref\n0 {len(objects) + 1}\n0000000000 65535 f \n".encode("latin-1"))
    for off in offsets[1:]:
        pdf.extend(f"{off:010d} 00000 n \n".encode("latin-1"))
    pdf.extend(f"trailer << /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF".encode("latin-1"))
    return bytes(pdf)


# ==================== CLEANING, QUALITY & DIFF ENGINE ====================

def clean_dataset(raw_rows, options):
    """Cleans messy CSV/XLSX data, computes Data Quality Score, and tracks Before/After cell diffs."""
    if not raw_rows or len(raw_rows) < 2:
        raise ValueError("The uploaded file must contain a header row and at least one data row.")

    raw_headers = [col.strip() for col in raw_rows[0]]
    headers = [re.sub(r"\s+", "_", col.lower()) for col in raw_headers] if options["snake_headers"] else raw_headers

    data_rows = raw_rows[1:]
    rows_before = len(data_rows)
    total_cells_before = max(rows_before * len(headers), 1)

    trimmed_rows = []
    initial_nulls = 0
    for row in data_rows:
        padded = (row + [""] * len(headers))[:len(headers)]
        cleaned_row = []
        for cell in padded:
            val = str(cell).strip()
            if val in ("", "nan", "NaN", "None", "NULL", "null", "N/A"):
                cleaned_row.append(None)
                initial_nulls += 1
            else:
                cleaned_row.append(val)
        trimmed_rows.append(cleaned_row)

    duplicates_removed = 0
    if options["remove_duplicates"]:
        seen = set()
        unique_rows = []
        for row in trimmed_rows:
            row_tuple = tuple(row)
            if row_tuple in seen:
                duplicates_removed += 1
            else:
                seen.add(row_tuple)
                unique_rows.append(row)
    else:
        unique_rows = trimmed_rows

    # Compute raw Data Quality Score (completeness + uniqueness)
    completeness_pct = max(0.0, 1.0 - (initial_nulls / total_cells_before))
    uniqueness_pct = max(0.0, 1.0 - (duplicates_removed / max(rows_before, 1)))
    raw_quality_score = round((completeness_pct * 0.6 + uniqueness_pct * 0.4) * 100)

    num_col_indices = set()
    date_col_indices = set()
    col_fill_values = {}
    col_iqr_bounds = {}
    raw_null_counts = [0] * len(headers)

    for c_idx in range(len(headers)):
        raw_null_counts[c_idx] = sum(1 for r in unique_rows if r[c_idx] is None)
        non_null = [r[c_idx] for r in unique_rows if r[c_idx] is not None]
        if not non_null:
            continue

        parsed_nums = [_try_float(v) for v in non_null]
        if all(p is not None for p in parsed_nums):
            num_col_indices.add(c_idx)
            stat_val = mean(parsed_nums) if options["missing_strategy"] == "mean" else median(parsed_nums)
            col_fill_values[c_idx] = int(stat_val) if float(stat_val).is_integer() else round(stat_val, 2)

            if len(parsed_nums) >= 4:
                s_nums = sorted(parsed_nums)
                q1 = _percentile(s_nums, 0.25)
                q3 = _percentile(s_nums, 0.75)
                iqr = q3 - q1
                if iqr > 0:
                    col_iqr_bounds[c_idx] = (q1 - 1.5 * iqr, q3 + 1.5 * iqr)
        else:
            parsed_dates = [_try_parse_date(v) for v in non_null]
            if all(d is not None for d in parsed_dates):
                date_col_indices.add(c_idx)

    missing_values_filled = 0
    outliers_capped = 0
    final_rows = []
    cell_statuses = []

    for row in unique_rows:
        has_null = any(cell is None for cell in row)
        if options["missing_strategy"] == "drop" and has_null:
            continue

        new_row = []
        row_status = []
        for c_idx, cell in enumerate(row):
            if cell is None:
                missing_values_filled += 1
                new_row.append(col_fill_values[c_idx] if c_idx in num_col_indices else "Unknown")
                row_status.append("imputed")
            elif c_idx in num_col_indices:
                num_val = float(cell)
                status = "unchanged"
                if options["cap_outliers"] and c_idx in col_iqr_bounds:
                    low, high = col_iqr_bounds[c_idx]
                    if num_val < low:
                        num_val = low
                        outliers_capped += 1
                        status = "modified"
                    elif num_val > high:
                        num_val = high
                        outliers_capped += 1
                        status = "modified"
                formatted_num = int(num_val) if float(num_val).is_integer() else round(num_val, 2)
                new_row.append(formatted_num)
                row_status.append(status)
            elif c_idx in date_col_indices and options["normalize_dates"]:
                iso_date = _try_parse_date(cell) or cell
                new_row.append(iso_date)
                row_status.append("modified" if iso_date != cell else "unchanged")
            else:
                val_str = cell.title() if options["title_case_text"] else cell
                new_row.append(val_str)
                row_status.append("modified" if val_str != cell else "unchanged")

        final_rows.append(new_row)
        cell_statuses.append(row_status)

    stats = {
        "rows_before": rows_before,
        "rows_after": len(final_rows),
        "duplicates_removed": duplicates_removed,
        "missing_values_filled": missing_values_filled,
        "outliers_capped": outliers_capped,
        "columns_count": len(headers),
        "raw_quality_score": raw_quality_score,
        "quality_score": 100 if final_rows else 0,
    }
    return headers, final_rows, stats, num_col_indices, raw_null_counts, cell_statuses


def build_column_profile(headers, rows, num_col_indices, raw_null_counts):
    profile = []
    total_rows = max(len(rows), 1)
    for c_idx, col_name in enumerate(headers):
        col_vals = [r[c_idx] for r in rows]
        unique_count = len(set(col_vals))
        nulls_found = raw_null_counts[c_idx]
        completeness = round(max(0.0, 1.0 - (nulls_found / total_rows)) * 100)

        if c_idx in num_col_indices and col_vals:
            nums = [float(v) for v in col_vals]
            c_min, c_max = min(nums), max(nums)
            c_mean, c_med = round(mean(nums), 2), round(median(nums), 2)
            profile.append({
                "name": col_name,
                "dtype": "Numeric",
                "completeness": completeness,
                "nulls": nulls_found,
                "unique": unique_count,
                "min": int(c_min) if c_min.is_integer() else round(c_min, 2),
                "max": int(c_max) if c_max.is_integer() else round(c_max, 2),
                "mean": int(c_mean) if float(c_mean).is_integer() else c_mean,
                "median": int(c_med) if float(c_med).is_integer() else c_med,
            })
        else:
            profile.append({
                "name": col_name,
                "dtype": "Text / Date",
                "completeness": completeness,
                "nulls": nulls_found,
                "unique": unique_count,
                "min": "—",
                "max": "—",
                "mean": "—",
                "median": "—",
            })
    return profile


def build_interactive_chart_payload(headers, rows, num_col_indices):
    cat_cols = [headers[i] for i in range(len(headers)) if i not in num_col_indices]
    num_cols = [headers[i] for i in sorted(num_col_indices)]
    return {
        "headers": headers,
        "cat_cols": cat_cols if cat_cols else headers,
        "num_cols": num_cols,
        "default_x": cat_cols[0] if cat_cols else headers[0],
        "default_y": num_cols[0] if num_cols else "__count__",
        "records": [dict(zip(headers, row)) for row in rows],
    }


def build_diff_tables(raw_rows, headers, cleaned_rows, cell_statuses):
    """Builds Cleaned & Raw preview tables (up to 50 rows for client-side search & pagination)."""
    th_clean = "".join(f"<th>{escape(str(h))}</th>" for h in headers)
    tr_clean = []
    for r_idx, row in enumerate(cleaned_rows[:50]):
        tds = []
        for c_idx, cell in enumerate(row):
            st = cell_statuses[r_idx][c_idx]
            cls = f' class="cell-{st}"' if st != "unchanged" else ""
            title = f' title="{st.capitalize()} value"' if st != "unchanged" else ""
            tds.append(f"<td{cls}{title}>{escape(str(cell))}</td>")
        tr_clean.append("<tr>" + "".join(tds) + "</tr>")
    cleaned_html = (
        f'<table id="cleanedDataTable" class="data-table">'
        f'<thead><tr>{th_clean}</tr></thead><tbody>{"".join(tr_clean)}</tbody></table>'
    )

    raw_h = raw_rows[0]
    th_raw = "".join(f"<th>{escape(str(h))}</th>" for h in raw_h)
    tr_raw = []
    for row in raw_rows[1:51]:
        padded = (row + [""] * len(raw_h))[:len(raw_h)]
        tds = []
        for cell in padded:
            val = str(cell).strip()
            if val in ("", "nan", "NaN", "None", "NULL", "null", "N/A"):
                tds.append('<td class="cell-null">NULL</td>')
            else:
                tds.append(f"<td>{escape(str(cell))}</td>")
        tr_raw.append("<tr>" + "".join(tds) + "</tr>")
    raw_html = (
        f'<table id="rawDataTable" class="data-table">'
        f'<thead><tr>{th_raw}</tr></thead><tbody>{"".join(tr_raw)}</tbody></table>'
    )

    return cleaned_html, raw_html


# ==================== AUTHENTICATION ROUTES ====================

@app.route("/register", methods=["GET", "POST"])
def register():
    if "user_id" in session:
        return redirect(url_for("index"))

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if len(username) < 3 or "@" not in email or len(password) < 6:
            flash("Use a username (3+ chars), valid email, and password (6+ chars).")
            return redirect(url_for("register"))

        conn = sqlite3.connect(DB_NAME)
        cursor = conn.cursor()
        try:
            cursor.execute(
                "INSERT INTO users (username, email, password_hash, created_at) VALUES (?, ?, ?, ?)",
                (username, email, generate_password_hash(password), datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
            )
            conn.commit()
            session["user_id"] = cursor.lastrowid
            session["username"] = username
            return redirect(url_for("index"))
        except sqlite3.IntegrityError:
            flash("That username or email is already registered.")
            return redirect(url_for("register"))
        finally:
            conn.close()

    return render_template("auth.html", mode="register")


@app.route("/login", methods=["GET", "POST"])
def login():
    if "user_id" in session:
        return redirect(url_for("index"))

    if request.method == "POST":
        login_id = request.form.get("login_id", "").strip()
        password = request.form.get("password", "")

        conn = sqlite3.connect(DB_NAME)
        conn.row_factory = sqlite3.Row
        user = conn.execute(
            "SELECT * FROM users WHERE username = ? OR email = ?",
            (login_id, login_id.lower())
        ).fetchone()
        conn.close()

        if user and check_password_hash(user["password_hash"], password):
            session["user_id"] = user["id"]
            session["username"] = user["username"]
            return redirect(url_for("index"))

        flash("Invalid username/email or password.")
        return redirect(url_for("login"))

    return render_template("auth.html", mode="login")


@app.route("/demo-login", methods=["POST"])
def demo_login():
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    cursor = conn.cursor()
    demo_user = conn.execute("SELECT * FROM users WHERE username = 'demo_guest'").fetchone()

    if not demo_user:
        cursor.execute(
            "INSERT INTO users (username, email, password_hash, created_at) VALUES (?, ?, ?, ?)",
            ("demo_guest", "demo@datapulse.local", generate_password_hash("demo1234"), datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        )
        conn.commit()
        user_id = cursor.lastrowid
    else:
        user_id = demo_user["id"]

    conn.close()
    session["user_id"] = user_id
    session["username"] = "demo_guest"
    return redirect(url_for("index"))


@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    return redirect(url_for("login"))


# ==================== WORKSPACE & EXPORT ROUTES ====================

@app.route("/", methods=["GET", "POST"])
@login_required
def index():
    stats = None
    chart_payload = None
    cleaned_table = None
    raw_table = None
    column_profile = None
    cleaned_csv = None
    cleaned_xlsx = None
    current_run_id = None
    options = {
        "remove_duplicates": True,
        "snake_headers": True,
        "title_case_text": False,
        "normalize_dates": True,
        "cap_outliers": False,
        "missing_strategy": "median",
    }

    if request.method == "POST":
        use_sample = request.form.get("use_sample") == "1"
        options = {
            "remove_duplicates": request.form.get("remove_duplicates") == "on",
            "snake_headers": request.form.get("snake_headers") == "on",
            "title_case_text": request.form.get("title_case_text") == "on",
            "normalize_dates": request.form.get("normalize_dates") == "on",
            "cap_outliers": request.form.get("cap_outliers") == "on",
            "missing_strategy": request.form.get("missing_strategy", "median"),
        }

        try:
            if use_sample:
                original_name = "sample_dirty_sales.csv"
                sample_csv = (
                    "Order Date , Product Category , Units Sold , Unit Revenue , Customer Region , Order Status\n"
                    "11/20/2026 ,   electronics , 12 , 450.50 , north america , completed\n"
                    "11/20/2026 ,   electronics , 12 , 450.50 , north america , completed\n"
                    "2026-11-21 , Home & Kitchen , 8 ,  , Europe , shipped\n"
                    "21/11/2026 , Apparel , 25 , 35.00 ,  , completed\n"
                    "2026/11/22 ,   books ,  , 18.99 , asia pacific , pending\n"
                    "11-23-2026 , Sports & Outdoors , 5 , 120.00 , North America , NULL\n"
                    "21/11/2026 , Apparel , 25 , 35.00 ,  , completed\n"
                    "2026-11-24 , Electronics , 4 , nan , Europe , completed\n"
                    "11/25/2026 , Home & Kitchen , 15 , 89.99 , Latin America , \n"
                    "2026-11-26 , Beauty & Health , 30 , 9850.00 , Asia Pacific , completed\n"
                )
                raw_rows = list(csv.reader(io.StringIO(sample_csv)))
            else:
                if "data_file" not in request.files:
                    flash("No file uploaded.")
                    return redirect(url_for("index"))

                file = request.files["data_file"]
                original_name = secure_filename(file.filename)
                ext = os.path.splitext(original_name)[1].lower()

                if original_name == "" or ext not in (".csv", ".xlsx"):
                    flash("Please upload a valid .csv or .xlsx file.")
                    return redirect(url_for("index"))

                if ext == ".csv":
                    content = file.stream.read().decode("utf-8-sig")
                    raw_rows = list(csv.reader(io.StringIO(content)))
                else:
                    raw_rows = read_xlsx_rows(file.stream)

            headers, cleaned_rows, stats, num_col_indices, raw_null_counts, cell_statuses = clean_dataset(raw_rows, options)

            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            base_name = os.path.splitext(original_name)[0]
            cleaned_csv = f"cleaned_{timestamp}_{base_name}.csv"
            cleaned_xlsx = f"cleaned_{timestamp}_{base_name}.xlsx"

            with open(os.path.join(UPLOAD_FOLDER, cleaned_csv), "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(headers)
                writer.writerows(cleaned_rows)

            save_as_xlsx(headers, cleaned_rows, os.path.join(UPLOAD_FOLDER, cleaned_xlsx))
            cleanup_old_uploads(max_files=40)

            processed_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            column_profile = build_column_profile(headers, cleaned_rows, num_col_indices, raw_null_counts)

            report_payload = {
                "username": session["username"],
                "original_filename": original_name,
                "processed_at": processed_at,
                "stats": stats,
                "options": options,
                "profile": column_profile,
            }

            conn = sqlite3.connect(DB_NAME)
            cursor = conn.cursor()
            cursor.execute("""
                INSERT INTO cleaning_history (
                    user_id, original_filename, cleaned_filename, cleaned_xlsx, rows_before, rows_after,
                    duplicates_removed, missing_values_filled, outliers_capped, quality_score, report_json, processed_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                session["user_id"],
                original_name,
                cleaned_csv,
                cleaned_xlsx,
                stats["rows_before"],
                stats["rows_after"],
                stats["duplicates_removed"],
                stats["missing_values_filled"],
                stats["outliers_capped"],
                stats["raw_quality_score"],
                json.dumps(report_payload),
                processed_at,
            ))
            current_run_id = cursor.lastrowid
            conn.commit()
            conn.close()

            chart_payload = build_interactive_chart_payload(headers, cleaned_rows, num_col_indices)
            cleaned_table, raw_table = build_diff_tables(raw_rows, headers, cleaned_rows, cell_statuses)

        except Exception as e:
            flash(f"Error processing file: {str(e)}")
            return redirect(url_for("index"))

    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    history = conn.execute(
        "SELECT * FROM cleaning_history WHERE user_id = ? ORDER BY id ASC",
        (session["user_id"],)
    ).fetchall()
    conn.close()

    return render_template(
        "index.html",
        stats=stats,
        chart_payload=chart_payload,
        cleaned_table=cleaned_table,
        raw_table=raw_table,
        column_profile=column_profile,
        cleaned_csv=cleaned_csv,
        cleaned_xlsx=cleaned_xlsx,
        current_run_id=current_run_id,
        options=options,
        history=history,
    )


@app.route("/download/<filename>")
@login_required
def download_file(filename):
    safe_name = secure_filename(filename)
    conn = sqlite3.connect(DB_NAME)
    owner = conn.execute(
        "SELECT id FROM cleaning_history WHERE user_id = ? AND (cleaned_filename = ? OR cleaned_xlsx = ?)",
        (session["user_id"], safe_name, safe_name)
    ).fetchone()
    conn.close()

    if not owner:
        abort(403)

    return send_from_directory(UPLOAD_FOLDER, safe_name, as_attachment=True)


@app.route("/export-pdf/<int:run_id>")
@login_required
def export_pdf(run_id):
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    row = conn.execute(
        "SELECT * FROM cleaning_history WHERE id = ? AND user_id = ?",
        (run_id, session["user_id"])
    ).fetchone()
    conn.close()

    if not row or not row["report_json"]:
        abort(404)

    report = json.loads(row["report_json"])
    report["run_id"] = run_id
    pdf_bytes = generate_pdf_bytes(report)

    return Response(
        pdf_bytes,
        mimetype="application/pdf",
        headers={"Content-Disposition": f"attachment;filename=DataPulse_Quality_Report_Run_{run_id}.pdf"}
    )


@app.route("/clear-history", methods=["POST"])
@login_required
def clear_history():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    rows = cursor.execute(
        "SELECT cleaned_filename, cleaned_xlsx FROM cleaning_history WHERE user_id = ?",
        (session["user_id"],)
    ).fetchall()
    cursor.execute("DELETE FROM cleaning_history WHERE user_id = ?", (session["user_id"],))
    conn.commit()
    conn.close()

    for csv_name, xlsx_name in rows:
        for fname in (csv_name, xlsx_name):
            if fname:
                fpath = os.path.join(UPLOAD_FOLDER, fname)
                if os.path.isfile(fpath):
                    os.remove(fpath)

    flash("Your audit logs and exported files have been cleared.")
    return redirect(url_for("index"))


if __name__ == "__main__":
    app.run(debug=True)