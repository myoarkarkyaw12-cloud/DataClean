import csv
import io
import os
import re
import sqlite3
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from datetime import datetime
from functools import wraps
from html import escape
from statistics import mean, median
from xml.sax.saxutils import escape as xml_escape

from flask import Flask, flash, redirect, render_template, request, send_from_directory, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dataclean_dev_secret_key_2026")
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024  # 5 MB upload limit

UPLOAD_FOLDER = "uploads"
DB_NAME = "cleaning_logs.db"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)


def init_db():
    """Creates users and user-isolated cleaning_history tables in SQLite."""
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
            processed_at TEXT,
            FOREIGN KEY (user_id) REFERENCES users(id)
        )
    """)
    cols = [row[1] for row in cursor.execute("PRAGMA table_info(cleaning_history)").fetchall()]
    if "user_id" not in cols:
        cursor.execute("ALTER TABLE cleaning_history ADD COLUMN user_id INTEGER")
    if "cleaned_xlsx" not in cols:
        cursor.execute("ALTER TABLE cleaning_history ADD COLUMN cleaned_xlsx TEXT")
    if "outliers_capped" not in cols:
        cursor.execute("ALTER TABLE cleaning_history ADD COLUMN outliers_capped INTEGER DEFAULT 0")
    conn.commit()
    conn.close()


init_db()


def login_required(view_func):
    @wraps(view_func)
    def wrapped(*args, **kwargs):
        if "user_id" not in session:
            flash("Please log in to access your workspace.")
            return redirect(url_for("login"))
        return view_func(*args, **kwargs)
    return wrapped


@app.errorhandler(413)
def file_too_large(e):
    flash("Uploaded file exceeds the 5 MB size limit.")
    return redirect(url_for("index"))


def _col_letter_to_idx(col_ref):
    letters = "".join(ch for ch in col_ref if ch.isalpha())
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx - 1


def _col_to_excel_letter(n):
    letters = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters = chr(65 + rem) + letters
    return letters


def read_xlsx_rows(file_stream):
    """Reads the first worksheet of an .xlsx file using pure Python (zero external DLLs)."""
    data = file_stream.read()
    with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
        shared_strings = []
        if "xl/sharedStrings.xml" in zf.namelist():
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.findall(".//{*}si"):
                text_parts = [t.text or "" for t in si.findall(".//{*}t")]
                shared_strings.append("".join(text_parts))

        sheet_files = sorted(
            f for f in zf.namelist()
            if re.match(r"^xl/worksheets/sheet\d+\.xml$", f)
        )
        if not sheet_files:
            raise ValueError("No worksheet found inside the uploaded Excel file.")

        sheet_root = ET.fromstring(zf.read(sheet_files[0]))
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
                raw_rows.append([row_dict.get(i, "") for i in range(max_col + 1)])

        return raw_rows


def save_as_xlsx(headers, rows, filepath):
    """Writes a 100% OpenXML-compliant Excel .xlsx file using pure Python."""
    num_cols = max(len(headers), 1)
    num_rows = len(rows) + 1
    end_col_letter = _col_to_excel_letter(num_cols)
    span_attr = f"1:{num_cols}"

    sheet_rows = []
    header_cells = []
    for c_idx, h in enumerate(headers, start=1):
        ref = f"{_col_to_excel_letter(c_idx)}1"
        header_cells.append(
            f'<c r="{ref}" t="inlineStr" s="1"><is><t xml:space="preserve">{xml_escape(str(h))}</t></is></c>'
        )
    sheet_rows.append(f'<row r="1" spans="{span_attr}">{"".join(header_cells)}</row>')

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
        '<fill><patternFill patternType="solid"><fgColor rgb="FF2563EB"/></patternFill></fill>'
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


def generate_pdf_report(run_row):
    """Generates a lightweight pure-Python PDF 1.4 summary report."""
    lines = [
        "DataClean — Automated Data Quality Report",
        f"Run ID: #{run_row['id']} | Processed: {run_row['processed_at']}",
        f"Source File: {run_row['original_filename']}",
        "------------------------------------------------------------",
        f"Rows Before Cleaning: {run_row['rows_before']}",
        f"Rows After Cleaning:  {run_row['rows_after']}",
        f"Duplicates Purged:    {run_row['duplicates_removed']}",
        f"Missing Values Fixed: {run_row['missing_values_filled']}",
        f"Outliers Capped:      {run_row['outliers_capped'] or 0}",
        "------------------------------------------------------------",
        "Rules Applied: Deduplication, snake_case headers, ISO dates,",
        "median imputation, and IQR outlier capping.",
    ]

    text_ops = ["BT", "/F1 12 Tf", "50 760 Td", "18 TL"]
    for idx, line in enumerate(lines):
        safe_line = line.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        if idx == 0:
            text_ops.append(f"({safe_line}) Tj")
        else:
            text_ops.append(f"T* ({safe_line}) Tj")
    text_ops.append("ET")
    stream_bytes = "\n".join(text_ops).encode("latin-1", errors="replace")

    objects = [
        b"1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n",
        b"2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n",
        b"3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >> endobj\n",
        f"4 0 obj << /Length {len(stream_bytes)} >> stream\n".encode("ascii") + stream_bytes + b"\nendstream endobj\n",
        b"5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n",
    ]

    pdf = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objects:
        offsets.append(len(pdf))
        pdf.extend(obj)

    xref_pos = len(pdf)
    pdf.extend(f"xref\n0 {len(objects) + 1}\n".encode("ascii"))
    pdf.extend(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        pdf.extend(f"{off:010d} 00000 n \n".encode("ascii"))

    pdf.extend(
        f"trailer << /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF".encode("ascii")
    )
    return bytes(pdf)


def _try_float(val):
    try:
        return float(val)
    except (ValueError, TypeError):
        return None


def _normalize_date(val):
    """Normalizes common date strings (MM/DD/YYYY, DD-MM-YYYY, YYYY/MM/DD) to ISO YYYY-MM-DD."""
    s = str(val).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%m/%d/%Y", "%d/%m/%Y", "%m-%d-%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def clean_dataset(raw_rows):
    """Automated cleaning: snake_case headers, deduplication, ISO dates, median imputation, IQR capping."""
    if not raw_rows:
        raise ValueError("The uploaded file is empty.")

    raw_headers = [str(c).strip() for c in raw_rows[0]]
    headers = [re.sub(r"\W+", "_", h.lower()).strip("_") or f"col_{i+1}" for i, h in enumerate(raw_headers)]
    data_rows = [r for r in raw_rows[1:] if any(str(c).strip() != "" for c in r)]
    rows_before = len(data_rows)

    trimmed_rows = []
    raw_null_counts = [0] * len(headers)
    total_raw_cells = max(rows_before * len(headers), 1)
    total_raw_nulls = 0

    for row in data_rows:
        padded = (row + [""] * len(headers))[:len(headers)]
        cleaned_row = []
        for c_idx, cell in enumerate(padded):
            val = str(cell).strip()
            if val in ("", "nan", "None", "NULL", "null", "N/A"):
                cleaned_row.append(None)
                raw_null_counts[c_idx] += 1
                total_raw_nulls += 1
            else:
                cleaned_row.append(val)
        trimmed_rows.append(cleaned_row)

    # Deduplicate rows
    seen = set()
    unique_rows = []
    duplicates_removed = 0
    for row in trimmed_rows:
        t = tuple(row)
        if t in seen:
            duplicates_removed += 1
        else:
            seen.add(t)
            unique_rows.append(row)

    # Detect numeric columns, medians, and IQR bounds
    num_col_indices = set()
    col_medians = {}
    iqr_bounds = {}

    for c_idx in range(len(headers)):
        non_null = [r[c_idx] for r in unique_rows if r[c_idx] is not None]
        parsed = [_try_float(v) for v in non_null]
        if non_null and all(p is not None for p in parsed):
            num_col_indices.add(c_idx)
            med = median(parsed)
            col_medians[c_idx] = int(med) if med.is_integer() else round(med, 2)
            sorted_vals = sorted(parsed)
            if len(sorted_vals) >= 4:
                q1 = sorted_vals[len(sorted_vals) // 4]
                q3 = sorted_vals[(3 * len(sorted_vals)) // 4]
                iqr = q3 - q1
                if iqr > 0:
                    iqr_bounds[c_idx] = (q1 - 1.5 * iqr, q3 + 1.5 * iqr)

    final_rows = []
    cell_states = []
    missing_values_filled = 0
    outliers_capped = 0

    for row in unique_rows:
        new_row = []
        row_states = []
        for c_idx, cell in enumerate(row):
            if cell is None:
                missing_values_filled += 1
                new_row.append(col_medians[c_idx] if c_idx in num_col_indices else "Unknown")
                row_states.append("imputed")
            elif c_idx in num_col_indices:
                num_val = float(cell)
                state = "normal"
                if c_idx in iqr_bounds:
                    low, high = iqr_bounds[c_idx]
                    if num_val < low:
                        num_val = round(low, 2)
                        outliers_capped += 1
                        state = "modified"
                    elif num_val > high:
                        num_val = round(high, 2)
                        outliers_capped += 1
                        state = "modified"
                new_row.append(int(num_val) if float(num_val).is_integer() else num_val)
                row_states.append(state)
            else:
                iso_date = _normalize_date(cell)
                if iso_date and iso_date != cell:
                    new_row.append(iso_date)
                    row_states.append("modified")
                else:
                    new_row.append(cell)
                    row_states.append("normal")
        final_rows.append(new_row)
        cell_states.append(row_states)

    raw_completeness = max(0.0, 1.0 - (total_raw_nulls / total_raw_cells))
    raw_uniqueness = max(0.0, 1.0 - (duplicates_removed / max(rows_before, 1)))
    raw_quality_score = round((raw_completeness * 0.6 + raw_uniqueness * 0.4) * 100, 1)

    stats = {
        "rows_before": rows_before,
        "rows_after": len(final_rows),
        "duplicates_removed": duplicates_removed,
        "missing_values_filled": missing_values_filled,
        "outliers_capped": outliers_capped,
        "columns_count": len(headers),
        "raw_quality_score": raw_quality_score,
        "quality_score": 100.0 if final_rows else 0.0,
    }
    return headers, final_rows, trimmed_rows, cell_states, stats, num_col_indices, raw_null_counts


def build_column_profile(headers, rows, num_col_indices, raw_null_counts):
    profile = []
    for c_idx, name in enumerate(headers):
        col_vals = [r[c_idx] for r in rows]
        unique_cnt = len(set(str(v) for v in col_vals))
        if c_idx in num_col_indices and col_vals:
            nums = [float(v) for v in col_vals]
            profile.append({
                "name": name,
                "dtype": "Numeric",
                "nulls": raw_null_counts[c_idx],
                "unique": unique_cnt,
                "min": round(min(nums), 2),
                "max": round(max(nums), 2),
                "mean": round(mean(nums), 2),
                "median": round(median(nums), 2),
            })
        else:
            profile.append({
                "name": name,
                "dtype": "Text",
                "nulls": raw_null_counts[c_idx],
                "unique": unique_cnt,
                "min": "—",
                "max": "—",
                "mean": "—",
                "median": "—",
            })
    return profile


def build_interactive_chart_payload(headers, rows, num_col_indices):
    cat_cols = [headers[i] for i in range(len(headers)) if i not in num_col_indices]
    num_cols = [headers[i] for i in sorted(num_col_indices)]
    records = [{headers[i]: row[i] for i in range(len(headers))} for row in rows[:200]]

    return {
        "headers": headers,
        "cat_cols": cat_cols,
        "num_cols": num_cols,
        "default_x": cat_cols[0] if cat_cols else (headers[0] if headers else ""),
        "default_y": num_cols[0] if num_cols else "__count__",
        "records": records,
    }


def build_html_table(headers, rows, cell_states=None, is_raw=False):
    th_html = "".join(f"<th>{escape(str(h))}</th>" for h in headers)
    body_rows = []
    for r_idx, row in enumerate(rows[:100]):
        cells = []
        for c_idx, val in enumerate(row):
            if is_raw and val is None:
                cells.append('<td class="cell-null">NULL</td>')
            else:
                cls = ""
                if cell_states and r_idx < len(cell_states):
                    st = cell_states[r_idx][c_idx]
                    if st == "imputed":
                        cls = ' class="cell-imputed"'
                    elif st == "modified":
                        cls = ' class="cell-modified"'
                cells.append(f"<td{cls}>{escape(str(val))}</td>")
        body_rows.append(f"<tr>{''.join(cells)}</tr>")
    return f'<table class="data-table"><thead><tr>{th_html}</tr></thead><tbody>{"".join(body_rows)}</tbody></table>'


def cleanup_old_uploads(max_files=40):
    files = sorted(
        [os.path.join(UPLOAD_FOLDER, f) for f in os.listdir(UPLOAD_FOLDER)],
        key=os.path.getmtime,
    )
    for old_file in files[:-max_files]:
        if os.path.isfile(old_file):
            os.remove(old_file)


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
                (username, email, generate_password_hash(password), datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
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
            (login_id, login_id.lower()),
        ).fetchone()
        conn.close()

        if user and check_password_hash(user["password_hash"], password):
            session["user_id"] = user["id"]
            session["username"] = user["username"]
            return redirect(url_for("index"))

        flash("Invalid username/email or password.")
        return redirect(url_for("login"))

    return render_template("auth.html", mode="login")


@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/settings/profile", methods=["POST"])
@login_required
def update_profile():
    new_username = request.form.get("username", "").strip()
    new_email = request.form.get("email", "").strip().lower()

    if len(new_username) < 3 or "@" not in new_email:
        flash("Username must be at least 3 characters and email must be valid.")
        return redirect(url_for("index", tab="settings"))

    conn = sqlite3.connect(DB_NAME)
    try:
        conn.execute(
            "UPDATE users SET username = ?, email = ? WHERE id = ?",
            (new_username, new_email, session["user_id"]),
        )
        conn.commit()
        session["username"] = new_username
        flash("Profile updated successfully.")
    except sqlite3.IntegrityError:
        flash("That username or email is already taken by another account.")
    finally:
        conn.close()

    return redirect(url_for("index", tab="settings"))


@app.route("/settings/password", methods=["POST"])
@login_required
def change_password():
    current_pw = request.form.get("current_password", "")
    new_pw = request.form.get("new_password", "")
    confirm_pw = request.form.get("confirm_password", "")

    if len(new_pw) < 6:
        flash("New password must be at least 6 characters.")
        return redirect(url_for("index", tab="settings"))

    if new_pw != confirm_pw:
        flash("New password and confirmation do not match.")
        return redirect(url_for("index", tab="settings"))

    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    user = conn.execute("SELECT * FROM users WHERE id = ?", (session["user_id"],)).fetchone()

    if not user or not check_password_hash(user["password_hash"], current_pw):
        conn.close()
        flash("Current password is incorrect.")
        return redirect(url_for("index", tab="settings"))

    conn.execute(
        "UPDATE users SET password_hash = ? WHERE id = ?",
        (generate_password_hash(new_pw), session["user_id"]),
    )
    conn.commit()
    conn.close()

    flash("Password changed successfully.")
    return redirect(url_for("index", tab="settings"))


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

    if request.method == "POST":
        if "data_file" not in request.files:
            flash("No file uploaded.")
            return redirect(url_for("index"))

        file = request.files["data_file"]
        original_name = secure_filename(file.filename)
        ext = os.path.splitext(original_name)[1].lower()

        if original_name == "" or ext not in (".csv", ".xlsx"):
            flash("Please upload a valid .csv or .xlsx file.")
            return redirect(url_for("index"))

        try:
            if ext == ".csv":
                content = file.stream.read().decode("utf-8-sig")
                raw_rows = list(csv.reader(io.StringIO(content)))
            else:
                raw_rows = read_xlsx_rows(file.stream)

            (
                headers,
                cleaned_rows,
                trimmed_rows,
                cell_states,
                stats,
                num_col_indices,
                raw_null_counts,
            ) = clean_dataset(raw_rows)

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

            conn = sqlite3.connect(DB_NAME)
            cursor = conn.cursor()
            cursor.execute(
                "DELETE FROM cleaning_history WHERE user_id = ? AND original_filename = ?",
                (session["user_id"], original_name),
            )
            cursor.execute("""
                INSERT INTO cleaning_history (
                    user_id, original_filename, cleaned_filename, cleaned_xlsx, rows_before, rows_after,
                    duplicates_removed, missing_values_filled, outliers_capped, processed_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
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
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            ))
            current_run_id = cursor.lastrowid
            conn.commit()
            conn.close()

            column_profile = build_column_profile(headers, cleaned_rows, num_col_indices, raw_null_counts)
            chart_payload = build_interactive_chart_payload(headers, cleaned_rows, num_col_indices)
            cleaned_table = build_html_table(headers, cleaned_rows, cell_states=cell_states, is_raw=False)
            raw_table = build_html_table(headers, trimmed_rows, is_raw=True)

        except Exception as e:
            flash(f"Error processing file: {str(e)}")
            return redirect(url_for("index"))

    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    history = conn.execute(
        "SELECT * FROM cleaning_history WHERE user_id = ? ORDER BY id ASC",
        (session["user_id"],),
    ).fetchall()
    current_user = conn.execute(
        "SELECT id, username, email, created_at FROM users WHERE id = ?",
        (session["user_id"],),
    ).fetchone()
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
        history=history,
        current_user=current_user,
    )


@app.route("/download/<filename>")
@login_required
def download_file(filename):
    safe_name = secure_filename(filename)
    conn = sqlite3.connect(DB_NAME)
    row = conn.execute(
        "SELECT id FROM cleaning_history WHERE user_id = ? AND (cleaned_filename = ? OR cleaned_xlsx = ?)",
        (session["user_id"], safe_name, safe_name),
    ).fetchone()
    conn.close()

    if not row:
        flash("File not found or unauthorized.")
        return redirect(url_for("index"))

    return send_from_directory(UPLOAD_FOLDER, safe_name, as_attachment=True)


@app.route("/export-pdf/<int:run_id>")
@login_required
def export_pdf(run_id):
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    run_row = conn.execute(
        "SELECT * FROM cleaning_history WHERE id = ? AND user_id = ?",
        (run_id, session["user_id"]),
    ).fetchone()
    conn.close()

    if not run_row:
        flash("Audit report not found.")
        return redirect(url_for("index"))

    pdf_bytes = generate_pdf_report(run_row)
    return app.response_class(
        pdf_bytes,
        mimetype="application/pdf",
        headers={"Content-Disposition": f"attachment; filename=quality_report_run_{run_id}.pdf"},
    )


@app.route("/clear-history", methods=["POST"])
@login_required
def clear_history():
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    rows = cursor.execute(
        "SELECT cleaned_filename, cleaned_xlsx FROM cleaning_history WHERE user_id = ?",
        (session["user_id"],),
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

    flash("All audit history and uploaded files have been cleared.")
    return redirect(url_for("index"))


if __name__ == "__main__":
    app.run(debug=True)