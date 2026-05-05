import os
import io
import json
import re
from flask import Flask, request, jsonify, send_file, render_template
from werkzeug.utils import secure_filename
import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.config["UPLOAD_FOLDER"] = "uploads"
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50MB limit

ALLOWED_EXTENSIONS = {"pdf"}


def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def extract_key_value_pairs(text):
    """Extract key: value patterns from text."""
    pairs = []
    patterns = [
        r"^([A-Za-z][A-Za-z\s\-\/]{1,40}?)\s*:\s*(.+)$",
        r"^([A-Za-z][A-Za-z\s\-\/]{1,40}?)\s*–\s*(.+)$",
    ]
    for line in text.split("\n"):
        line = line.strip()
        if not line:
            continue
        for pattern in patterns:
            match = re.match(pattern, line, re.MULTILINE)
            if match:
                key = match.group(1).strip()
                value = match.group(2).strip()
                if len(key) > 2 and len(value) > 0:
                    pairs.append({"key": key, "value": value})
                break
    return pairs


def extract_pdf_data(filepath):
    """Extract all useful data from a PDF."""
    result = {
        "metadata": {},
        "pages": [],
        "tables": [],
        "key_value_pairs": [],
        "summary": {},
    }

    with pdfplumber.open(filepath) as pdf:
        # Metadata
        if pdf.metadata:
            for k, v in pdf.metadata.items():
                if v and str(v).strip():
                    result["metadata"][k] = str(v)

        result["summary"]["total_pages"] = len(pdf.pages)
        total_tables = 0
        total_words = 0

        for page_num, page in enumerate(pdf.pages, 1):
            page_data = {"page": page_num, "text": "", "tables": []}

            # Extract text
            text = page.extract_text() or ""
            page_data["text"] = text
            total_words += len(text.split())

            # Extract key-value pairs from this page
            kvs = extract_key_value_pairs(text)
            result["key_value_pairs"].extend(kvs)

            # Extract tables
            tables = page.extract_tables()
            for t_idx, table in enumerate(tables):
                if not table:
                    continue
                clean_table = []
                for row in table:
                    clean_row = [str(cell).strip() if cell is not None else "" for cell in row]
                    if any(cell for cell in clean_row):
                        clean_table.append(clean_row)
                if clean_table:
                    table_entry = {
                        "page": page_num,
                        "table_index": t_idx + 1,
                        "rows": clean_table,
                        "row_count": len(clean_table),
                        "col_count": max(len(r) for r in clean_table),
                    }
                    page_data["tables"].append(table_entry)
                    result["tables"].append(table_entry)
                    total_tables += 1

            result["pages"].append(page_data)

        # Deduplicate key-value pairs
        seen = set()
        unique_kvs = []
        for kv in result["key_value_pairs"]:
            key = kv["key"].lower()
            if key not in seen:
                seen.add(key)
                unique_kvs.append(kv)
        result["key_value_pairs"] = unique_kvs

        result["summary"]["total_tables"] = total_tables
        result["summary"]["total_words"] = total_words
        result["summary"]["key_value_count"] = len(result["key_value_pairs"])

    return result


def build_excel(data, filename="extracted_data.xlsx"):
    """Build a styled Excel workbook from extracted PDF data."""
    wb = openpyxl.Workbook()

    # Color palette
    HEADER_FILL = PatternFill("solid", fgColor="2563EB")
    SUBHEADER_FILL = PatternFill("solid", fgColor="DBEAFE")
    ALT_ROW_FILL = PatternFill("solid", fgColor="F0F9FF")
    HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
    SUBHEADER_FONT = Font(bold=True, color="1E3A5F", size=10)
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def style_header_row(ws, row, ncols):
        for col in range(1, ncols + 1):
            cell = ws.cell(row=row, column=col)
            cell.fill = HEADER_FILL
            cell.font = HEADER_FONT
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            cell.border = border

    def style_subheader_row(ws, row, ncols):
        for col in range(1, ncols + 1):
            cell = ws.cell(row=row, column=col)
            cell.fill = SUBHEADER_FILL
            cell.font = SUBHEADER_FONT
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = border

    def style_data_row(ws, row, ncols, alt=False):
        for col in range(1, ncols + 1):
            cell = ws.cell(row=row, column=col)
            if alt:
                cell.fill = ALT_ROW_FILL
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            cell.border = border

    def autofit_columns(ws, max_width=60):
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max_len + 4, max_width)

    # ── Sheet 1: Summary ──────────────────────────────────────────────────────
    ws_summary = wb.active
    ws_summary.title = "Summary"
    ws_summary.row_dimensions[1].height = 28

    ws_summary.append(["PDF Data Extraction Report"])
    style_header_row(ws_summary, 1, 3)
    ws_summary.merge_cells("A1:C1")
    ws_summary["A1"].alignment = Alignment(horizontal="center", vertical="center")

    ws_summary.append(["Property", "Value", ""])
    style_subheader_row(ws_summary, 2, 3)

    summary_rows = [
        ("Source File", data.get("source_filename", ""), ""),
        ("Total Pages", data["summary"]["total_pages"], ""),
        ("Tables Found", data["summary"]["total_tables"], ""),
        ("Key-Value Pairs", data["summary"]["key_value_count"], ""),
        ("Total Words", data["summary"]["total_words"], ""),
    ]
    for i, row in enumerate(summary_rows):
        ws_summary.append(list(row))
        style_data_row(ws_summary, 3 + i, 3, alt=(i % 2 == 1))

    if data["metadata"]:
        offset = 3 + len(summary_rows) + 1
        ws_summary.append([])
        ws_summary.append(["PDF Metadata", "", ""])
        style_subheader_row(ws_summary, offset + 1, 3)
        for i, (k, v) in enumerate(data["metadata"].items()):
            ws_summary.append([k, v, ""])
            style_data_row(ws_summary, offset + 2 + i, 3, alt=(i % 2 == 1))

    ws_summary.column_dimensions["A"].width = 22
    ws_summary.column_dimensions["B"].width = 48
    ws_summary.column_dimensions["C"].width = 10

    # ── Sheet 2: Key-Value Pairs ──────────────────────────────────────────────
    if data["key_value_pairs"]:
        ws_kv = wb.create_sheet("Key-Value Pairs")
        ws_kv.row_dimensions[1].height = 28
        ws_kv.append(["Key", "Value"])
        style_header_row(ws_kv, 1, 2)
        for i, kv in enumerate(data["key_value_pairs"]):
            ws_kv.append([kv["key"], kv["value"]])
            style_data_row(ws_kv, 2 + i, 2, alt=(i % 2 == 1))
        ws_kv.column_dimensions["A"].width = 30
        ws_kv.column_dimensions["B"].width = 55

    # ── Sheet 3+: Tables ──────────────────────────────────────────────────────
    for t_idx, table in enumerate(data["tables"]):
        sheet_name = f"Table {t_idx + 1} (p{table['page']})"
        ws_table = wb.create_sheet(sheet_name[:31])
        ws_table.row_dimensions[1].height = 28

        label = f"Table {t_idx + 1} — Page {table['page']}  ({table['row_count']} rows × {table['col_count']} cols)"
        ws_table.append([label])
        ncols = table["col_count"]
        style_header_row(ws_table, 1, max(ncols, 1))
        if ncols > 1:
            ws_table.merge_cells(f"A1:{get_column_letter(ncols)}1")
        ws_table["A1"].alignment = Alignment(horizontal="left", vertical="center")

        for r_idx, row in enumerate(table["rows"]):
            # Pad row to consistent width
            padded = row + [""] * (ncols - len(row))
            ws_table.append(padded)
            actual_row = r_idx + 2
            if r_idx == 0:
                style_subheader_row(ws_table, actual_row, ncols)
            else:
                style_data_row(ws_table, actual_row, ncols, alt=(r_idx % 2 == 1))

        autofit_columns(ws_table)

    # ── Sheet: Full Text ──────────────────────────────────────────────────────
    ws_text = wb.create_sheet("Full Text")
    ws_text.row_dimensions[1].height = 28
    ws_text.append(["Page", "Text Content"])
    style_header_row(ws_text, 1, 2)
    ws_text.column_dimensions["A"].width = 8
    ws_text.column_dimensions["B"].width = 100

    for i, page in enumerate(data["pages"]):
        text = page["text"].strip()
        if text:
            ws_text.append([page["page"], text])
            style_data_row(ws_text, 2 + i, 2, alt=(i % 2 == 1))
            ws_text.row_dimensions[2 + i].height = min(len(text) // 3, 200) or 15

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/extract", methods=["POST"])
def extract():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    file = request.files["file"]
    if file.filename == "":
        return jsonify({"error": "No file selected"}), 400
    if not allowed_file(file.filename):
        return jsonify({"error": "Only PDF files are accepted"}), 400

    filename = secure_filename(file.filename)
    filepath = os.path.join(app.config["UPLOAD_FOLDER"], filename)
    file.save(filepath)

    try:
        data = extract_pdf_data(filepath)
        data["source_filename"] = filename
        # Store data as JSON for the download step
        json_path = filepath + ".json"
        with open(json_path, "w") as f:
            json.dump(data, f)
        return jsonify({"success": True, "data": data, "token": filename})
    except Exception as e:
        return jsonify({"error": str(e)}), 500
    finally:
        # Keep file for download step; cleaned up after download
        pass


@app.route("/download/<token>")
def download(token):
    safe_token = secure_filename(token)
    json_path = os.path.join(app.config["UPLOAD_FOLDER"], safe_token + ".json")
    if not os.path.exists(json_path):
        return jsonify({"error": "Session expired or file not found"}), 404

    with open(json_path) as f:
        data = json.load(f)

    excel_buffer = build_excel(data)
    base = os.path.splitext(safe_token)[0]
    download_name = f"{base}_extracted.xlsx"

    # Cleanup
    try:
        os.remove(json_path)
        os.remove(os.path.join(app.config["UPLOAD_FOLDER"], safe_token))
    except OSError:
        pass

    return send_file(
        excel_buffer,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=download_name,
    )


if __name__ == "__main__":
    os.makedirs("uploads", exist_ok=True)
    app.run(debug=True, port=5000)
