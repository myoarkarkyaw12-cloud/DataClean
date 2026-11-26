import csv
import io
import os
import re
import sqlite3
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import datetime
from html import escape
from statistics import median
from xml.sax.saxutils import escape as xml_escape
from flask import Flask, render_template, request, send_from_directory, flash, redirect, url_for

app = Flask(__name__)
app.secret_key = "super_secret_internship_key"

UPLOAD_FOLDER = "uploads"
DB_NAME = "cleaning_logs.db"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)


def init_db():
    """Creates the SQLite database table to log every file cleaning session."""
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS cleaning_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            original_filename TEXT NOT NULL,
            cleaned_filename TEXT NOT NULL,
            rows_before INTEGER,
            rows_after INTEGER,
            duplicates_removed INTEGER,
            missing_values_filled INTEGER,
            processed_at TEXT
        )
    """)
    conn.commit()
    conn.close()


def _col_letter_to_idx(col_ref):
    """Converts Excel column letters (e.g. 'A', 'C', 'AA') to 0-based index."""
    letters = "".join(ch for ch in col_ref if ch.isalpha())
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def _col_to_excel_letter(n):
    """Converts 1-based column index (1 -> A, 2 -> B, 27 -> AA)."""
    letters = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def read_xlsx_rows(file_stream):
    """Reads the first worksheet of any .xlsx file using pure Python (zero external DLLs)."""
    data = file_stream.read()
    if not zipfile.is_zipfile(io.BytesIO(data)):
        raise ValueError("Invalid .xlsx file (if this is an older .xls file, save it as .xlsx in Excel first).")

    with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
        names_map = {name.lstrip("/"): name for name in zf.namelist()}

        # 1. Load sharedStrings if present
        shared_strings = []
        if "xl/sharedStrings.xml" in names_map:
            ss_root = ET.fromstring(zf.read(names_map["xl/sharedStrings.xml"]))
            for si in ss_root.findall(".//{*}si"):
                text_parts = [t.text or "" for t in si.findall(".//{*}t")]
                shared_strings.append("".join(text_parts))

        # 2. Resolve the first worksheet path from workbook.xml & workbook.xml.rels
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

        # Fallback if rels lookup didn't match
        if not sheet_path:
            sheet_files = sorted(
                (orig for norm, orig in names_map.items() if re.match(r"^xl/worksheets/sheet\d*\.xml$", norm)),
                key=lambda s: [int(p) if p.isdigit() else p for p in re.split(r"(\d+)", s)]
            )
            if not sheet_files:
                raise ValueError("No worksheet found inside the uploaded Excel file.")
            sheet_path = sheet_files[0]

        # 3. Parse rows and trim trailing empty cells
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
                    t_parts = [t.text or "" for t in c_el.findall(".//{*}t")]
                    val = "".join(t_parts)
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
    """Writes a 100% OpenXML-compliant Excel .xlsx file using pure Python."""
    num_cols = max(len(headers), 1)
    num_rows = len(rows) + 1
    end_col_letter = _col_to_excel_letter(num_cols)
    span_attr = f"1:{num_cols}"

    sheet_rows = []

    # Header row (Row 1) with bold indigo fill (s="1")
    header_cells = []
    for c_idx, h in enumerate(headers, start=1):
        ref = f"{_col_to_excel_letter(c_idx)}1"
        header_cells.append(
            f'<c r="{ref}" t="inlineStr" s="1"><is><t xml:space="preserve">{xml_escape(str(h))}</t></is></c>'
        )
    sheet_rows.append(f'<row r="1" spans="{span_attr}">{"".join(header_cells)}</row>')

    # Data rows (Row 2+)
    for r_idx, row in enumerate(rows, start=2):
        cells = []
        for c_idx, val in enumerate(row, start=1):
            ref = f"{_col_to_excel_letter(c_idx)}{r_idx}"
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                cells.append(f'<c r="{ref}" s="0"><v>{val}</v></c>')
            else:
                cells.append(
                    f'<c r="{ref}" t="inlineStr" s="0"><is><t xml:space="preserve">{xml_escape(str(val))}</t></is></c>'
                )
        sheet_rows.append(f'<row r="{r_idx}" spans="{span_attr}">{"".join(cells)}</row>')

    # Auto-fit column widths
    cols_xml = []
    for c_idx, h in enumerate(headers, start=1):
        max_len = len(str(h))
        for row in rows:
            if c_idx - 1 < len(row):
                max_len = max(max_len, len(str(row[c_idx - 1])))
        width = min(max_len + 5, 45)
        cols_xml.append(f'<col min="{c_idx}" max="{c_idx}" width="{width}" customWidth="1"/>')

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
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
        '</fonts>'
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF4F46E5"/></patternFill></fill>'
        '</fills>'
        '<borders count="1">'
        '<border><left/><right/><top/><bottom/><diagonal/></border>'
        '</borders>'
        '<cellStyleXfs count="1">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
        '</cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        '</cellXfs>'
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


def _try_float(val):
    try:
        return float(val)
    except (ValueError, TypeError):
        return None


def clean_dataset(raw_rows):
    """Cleans messy CSV or Excel data using Python's built-in modules."""
    if not raw_rows:
        raise ValueError("The uploaded file is empty.")

    # 1. Standardize column names
    headers = [str(col).strip().lower().replace(" ", "_") for col in raw_rows[0]]
    data_rows = [r for r in raw_rows[1:] if any(str(c).strip() != "" for c in r)]
    rows_before = len(data_rows)

    # 2. Trim whitespace & normalize missing markers
    trimmed_rows = []
    for row in data_rows:
        padded = (row + [""] * len(headers))[:len(headers)]
        cleaned_row = []
        for cell in padded:
            val = str(cell).strip()
            cleaned_row.append(None if val in ("", "nan", "None", "NULL", "null") else val)
        trimmed_rows.append(cleaned_row)

    # 3. Remove exact duplicate rows
    seen = set()
    unique_rows = []
    duplicates_removed = 0
    for row in trimmed_rows:
        row_tuple = tuple(row)
        if row_tuple in seen:
            duplicates_removed += 1
        else:
            seen.add(row_tuple)
            unique_rows.append(row)

    # 4. Detect numeric vs text columns and impute missing values
    missing_values_filled = sum(1 for row in unique_rows for cell in row if cell is None)
    num_col_indices = set()
    col_medians = {}

    for c_idx in range(len(headers)):
        non_null = [r[c_idx] for r in unique_rows if r[c_idx] is not None]
        parsed = [_try_float(v) for v in non_null]
        if non_null and all(p is not None for p in parsed):
            num_col_indices.add(c_idx)
            med = median(parsed)
            col_medians[c_idx] = int(med) if med.is_integer() else round(med, 2)

    final_rows = []
    for row in unique_rows:
        new_row = []
        for c_idx, cell in enumerate(row):
            if cell is None:
                new_row.append(col_medians[c_idx] if c_idx in num_col_indices else "Unknown")
            elif c_idx in num_col_indices:
                num_val = float(cell)
                new_row.append(int(num_val) if num_val.is_integer() else num_val)
            else:
                new_row.append(cell)
        final_rows.append(new_row)

    stats = {
        "rows_before": rows_before,
        "rows_after": len(final_rows),
        "duplicates_removed": duplicates_removed,
        "missing_values_filled": missing_values_filled,
        "columns_count": len(headers),
    }
    return headers, final_rows, stats, num_col_indices


def build_chart_data(headers, rows, num_col_indices):
    """Extracts summary data from the first categorical and numeric columns for Chart.js."""
    cat_indices = [i for i in range(len(headers)) if i not in num_col_indices]
    num_indices = sorted(num_col_indices)

    if cat_indices and num_indices:
        g_idx = cat_indices[0]
        v_idx = num_indices[0]
        totals = defaultdict(float)
        for row in rows:
            totals[str(row[g_idx])] += float(row[v_idx])
        items = list(totals.items())[:8]
        return {
            "labels": [k for k, _ in items],
            "values": [round(v, 2) for _, v in items],
            "label_title": f"Total {headers[v_idx].replace('_', ' ').title()} by {headers[g_idx].replace('_', ' ').title()}",
        }
    elif cat_indices:
        g_idx = cat_indices[0]
        counts = defaultdict(int)
        for row in rows:
            counts[str(row[g_idx])] += 1
        items = list(counts.items())[:8]
        return {
            "labels": [k for k, _ in items],
            "values": [v for _, v in items],
            "label_title": f"Record Count by {headers[g_idx].replace('_', ' ').title()}",
        }
    return {"labels": [], "values": [], "label_title": "Dataset Summary"}


def build_html_table(headers, rows):
    """Builds the HTML preview table."""
    th_html = "".join(f"<th>{escape(str(h))}</th>" for h in headers)
    tr_html = "".join(
        "<tr>" + "".join(f"<td>{escape(str(cell))}</td>" for cell in row) + "</tr>"
        for row in rows[:10]
    )
    return f'<table class="data-table"><thead><tr>{th_html}</tr></thead><tbody>{tr_html}</tbody></table>'


@app.route("/", methods=["GET", "POST"])
def index():
    stats = None
    chart_data = None
    preview_table = None
    cleaned_csv_filename = None
    cleaned_xlsx_filename = None

    if request.method == "POST":
        if "data_file" not in request.files:
            flash("No file uploaded.")
            return redirect(url_for("index"))

        file = request.files["data_file"]
        filename_lower = file.filename.lower()

        if file.filename == "" or not (filename_lower.endswith(".csv") or filename_lower.endswith(".xlsx")):
            flash("Please upload a valid .csv or .xlsx Excel file.")
            return redirect(url_for("index"))

        try:
            if filename_lower.endswith(".csv"):
                content = file.stream.read().decode("utf-8-sig")
                raw_rows = list(csv.reader(io.StringIO(content)))
            else:
                raw_rows = read_xlsx_rows(file.stream)

            headers, cleaned_rows, stats, num_col_indices = clean_dataset(raw_rows)

            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            base_name = os.path.splitext(file.filename)[0]

            # Save BOTH cleaned CSV and cleaned Excel (.xlsx)
            cleaned_csv_filename = f"cleaned_{timestamp}_{base_name}.csv"
            cleaned_xlsx_filename = f"cleaned_{timestamp}_{base_name}.xlsx"

            csv_path = os.path.join(UPLOAD_FOLDER, cleaned_csv_filename)
            xlsx_path = os.path.join(UPLOAD_FOLDER, cleaned_xlsx_filename)

            with open(csv_path, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(headers)
                writer.writerows(cleaned_rows)

            save_as_xlsx(headers, cleaned_rows, xlsx_path)

            # Deduplicate log by original_filename and insert new run
            conn = sqlite3.connect(DB_NAME)
            cursor = conn.cursor()
            cursor.execute("DELETE FROM cleaning_history WHERE original_filename = ?", (file.filename,))
            cursor.execute("""
                INSERT INTO cleaning_history (
                    original_filename, cleaned_filename, rows_before, rows_after,
                    duplicates_removed, missing_values_filled, processed_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (
                file.filename,
                cleaned_xlsx_filename,
                stats["rows_before"],
                stats["rows_after"],
                stats["duplicates_removed"],
                stats["missing_values_filled"],
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            ))
            conn.commit()
            conn.close()

            chart_data = build_chart_data(headers, cleaned_rows, num_col_indices)
            preview_table = build_html_table(headers, cleaned_rows)

        except Exception as e:
            flash(f"Error processing file: {str(e)}")
            return redirect(url_for("index"))

    # Fetch unique logs ordered ascending (#1 to #N, oldest to newest)
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    history = conn.execute("SELECT * FROM cleaning_history ORDER BY id ASC LIMIT 10").fetchall()
    conn.close()

    return render_template(
        "index.html",
        stats=stats,
        chart_data=chart_data,
        preview_table=preview_table,
        cleaned_csv_filename=cleaned_csv_filename,
        cleaned_xlsx_filename=cleaned_xlsx_filename,
        history=history,
    )


@app.route("/clear-history", methods=["POST"])
def clear_history():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("DELETE FROM cleaning_history")
    cursor.execute("DELETE FROM sqlite_sequence WHERE name='cleaning_history'")
    conn.commit()
    conn.close()

    for fname in os.listdir(UPLOAD_FOLDER):
        file_path = os.path.join(UPLOAD_FOLDER, fname)
        if os.path.isfile(file_path):
            os.remove(file_path)

    flash("All audit history and uploaded files have been cleared.")
    return redirect(url_for("index"))


@app.route("/download/<filename>")
def download_file(filename):
    return send_from_directory(UPLOAD_FOLDER, filename, as_attachment=True)


if __name__ == "__main__":
    init_db()
    app.run(debug=True)