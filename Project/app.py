from flask import Flask, render_template, request, send_file, session
from werkzeug.utils import secure_filename
import os
import uuid
import io
import pdfplumber
import pandas as pd

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

app = Flask(__name__)

app.secret_key = os.environ.get(
    "FLASK_SECRET_KEY",
    "pdf-excel-project-development-key"
)

app.config["UPLOAD_FOLDER"] = "uploads"
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024

extracted_tables_by_session = {}
page_reports_by_session = {}


@app.route("/")
def home():
    return render_template("index.html")


@app.route("/upload", methods=["POST"])
def upload():

    if "pdf_file" not in request.files:
        return "Error: No PDF file selected."

    file = request.files["pdf_file"]

    if file.filename == "":
        return "Error: Please select a PDF file."

    if not file.filename.lower().endswith(".pdf"):
        return "Error: Only PDF files are allowed."

    os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)

    filename = secure_filename(file.filename)

    if not filename:
        return "Error: Invalid filename."

    filepath = os.path.join(
        app.config["UPLOAD_FOLDER"],
        str(uuid.uuid4()) + "_" + filename
    )

    file.save(filepath)

    tables = []
    page_reports = []

    try:
        with pdfplumber.open(filepath) as pdf:

            for page_number, page in enumerate(pdf.pages, start=1):

                page_text = page.extract_text()
                page_tables = page.extract_tables()

                valid_tables = []

                if page_tables:
                    for table in page_tables:
                        if table and len(table) > 1:
                            valid_tables.append(table)

                if valid_tables:

                    for table in valid_tables:
                        tables.append({
                            "page": page_number,
                            "data": table
                        })

                    page_reports.append({
                        "page": page_number,
                        "status": "Table detected"
                    })

                else:

                    if not page_text or not page_text.strip():
                        status = "Possibly scanned PDF page - OCR required"
                    else:
                        status = "No table detected"

                    page_reports.append({
                        "page": page_number,
                        "status": status
                    })

    except Exception:
        return (
            "Error: Unable to read this PDF. "
            "It may be damaged, encrypted or invalid."
        )

    finally:
        if os.path.exists(filepath):
            os.remove(filepath)

    session_id = session.get("session_id")

    if not session_id:
        session_id = str(uuid.uuid4())
        session["session_id"] = session_id

    extracted_tables_by_session[session_id] = tables
    page_reports_by_session[session_id] = page_reports

    return render_template(
        "result.html",
        tables=tables,
        page_reports=page_reports
    )


@app.route("/download", methods=["POST"])
def download():

    session_id = session.get("session_id")

    tables = extracted_tables_by_session.get(
        session_id, []
    )

    selected_indexes = request.form.getlist("selected_tables")

    if not selected_indexes:
        return "Please select at least one table to export."

    selected_tables = []

    for index in selected_indexes:
        try:
            index = int(index)

            if 0 <= index < len(tables):
                selected_tables.append((index, tables[index]))

        except ValueError:
            continue

    if not selected_tables:
        return "No valid tables selected."

    output = io.BytesIO()

    try:

        with pd.ExcelWriter(
            output,
            engine="openpyxl"
        ) as writer:

            for sheet_number, (original_index, item) in enumerate(
                selected_tables, start=1
            ):

                table = item["data"]
                page_number = item["page"]

                headers = list(table[0])
                rows = table[1:]

                max_columns = max(
                    len(headers),
                    max((len(row) for row in rows), default=0)
                )

                headers += [
                    f"Column_{i}"
                    for i in range(
                        len(headers) + 1,
                        max_columns + 1
                    )
                ]

                headers = [
                    str(header).strip()
                    if header and str(header).strip()
                    else f"Column_{i+1}"
                    for i, header in enumerate(headers)
                ]

                clean_rows = []

                for row in rows:
                    row = list(row)

                    row += [
                        None
                    ] * (max_columns - len(row))

                    clean_rows.append(row[:max_columns])

                df = pd.DataFrame(
                    clean_rows,
                    columns=headers
                )

                sheet_name = f"Table_{sheet_number}"

                df.to_excel(
                    writer,
                    sheet_name=sheet_name,
                    index=False,
                    startrow=2
                )

                worksheet = writer.sheets[sheet_name]

                worksheet["A1"] = f"Source PDF Page: {page_number}"
                worksheet["A1"].font = Font(bold=True, size=12)

                # Format header row (row 3)
                for cell in worksheet[3]:

                    cell.font = Font(
                        bold=True,
                        color="FFFFFF"
                    )

                    cell.fill = PatternFill(
                        start_color="2457A7",
                        end_color="2457A7",
                        fill_type="solid"
                    )

                    cell.alignment = Alignment(
                        horizontal="center"
                    )

                # Adjust column widths
                for column in worksheet.columns:

                    max_length = 0
                    column_letter = get_column_letter(
                        column[0].column
                    )

                    for cell in column:
                        if cell.value is not None:
                            max_length = max(
                                max_length,
                                len(str(cell.value))
                            )

                    worksheet.column_dimensions[
                        column_letter
                    ].width = min(max_length + 3, 40)

                worksheet.freeze_panes = "A4"
                worksheet.auto_filter.ref = (
                    f"A3:{get_column_letter(max_columns)}"
                    f"{worksheet.max_row}"
                )

        output.seek(0)

        return send_file(
            output,
            as_attachment=True,
            download_name="extracted_tables.xlsx",
            mimetype=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            )
        )

    except Exception:
        return "Error: Unable to generate the Excel file."


@app.errorhandler(413)
def file_too_large(error):
    return "Error: PDF file is too large. Maximum size is 16 MB."


if __name__ == "__main__":
    app.run(debug=True)