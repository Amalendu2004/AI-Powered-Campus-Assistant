import csv
import io
import re
import posixpath
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from pathlib import Path
from zipfile import BadZipFile, ZipFile

import joblib
from flask import Flask, jsonify, request, send_from_directory


BASE_DIR = Path(__file__).resolve().parent
MODEL_PATH = BASE_DIR / "campus_intent_model.pkl"
ALLOWED_EXTENSIONS = {".csv", ".docx", ".gif", ".jpeg", ".jpg", ".pdf", ".png", ".txt", ".webp", ".xlsx"}
DATE_PATTERN = re.compile(
    r"\b(?:"
    r"\d{4}[/-]\d{1,2}[/-]\d{1,2}"
    r"|\d{1,2}[/-]\d{1,2}[/-]\d{2,4}"
    r"|(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|"
    r"Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|Oct(?:ober)?|Nov(?:ember)?|"
    r"Dec(?:ember)?)\s+\d{1,2}(?:st|nd|rd|th)?(?:,?\s+\d{4})?"
    r"|\d{1,2}(?:st|nd|rd|th)?\s+(?:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|"
    r"Apr(?:il)?|May|Jun(?:e)?|Jul(?:y)?|Aug(?:ust)?|Sep(?:tember)?|"
    r"Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)(?:,?\s+\d{4})?"
    r")\b",
    re.IGNORECASE,
)
EXAM_PATTERN = re.compile(r"\b(?:exam(?:ination)?s?|midterms?|finals?|tests?)\b", re.IGNORECASE)
QUERY_STOP_WORDS = {
    "are", "exam", "exams", "find", "for", "give", "is", "me", "my", "of",
    "show", "tell", "the", "what", "when", "where", "which",
    "date", "dates", "subject", "course", "paper", "please",
}

RESPONSES = {
    "exam": "Upload your exam timetable or notice and I can look for the dates in it.",
    "events": "Upload a campus notice or event schedule and I can look for its details.",
    "timetable": "Upload your class timetable and I can look for the relevant schedule details.",
    "facilities": "Upload a campus document and I can look for the relevant information in it.",
    "student_info": "Upload a student document and I can look for the relevant information in it.",
    "faculty": "Upload a faculty document and I can look for the relevant information in it.",
}


def extract_text(filename: str, data: bytes) -> str:
    extension = Path(filename).suffix.lower()
    if extension not in ALLOWED_EXTENSIONS:
        raise ValueError(f"Unsupported file type: {extension or 'unknown'}. This version supports .xlsx workbooks; save older .xls files as .xlsx in Excel.")

    try:
        if extension in {".txt", ".csv"}:
            decoded = data.decode("utf-8-sig")
            if extension == ".csv":
                return "\n".join(
                    ", ".join(cell.strip() for cell in row)
                    for row in csv.reader(io.StringIO(decoded))
                )
            return decoded

        if extension == ".docx":
            from docx import Document
            from docx.opc.exceptions import PackageNotFoundError
            from zipfile import BadZipFile

            try:
                document = Document(io.BytesIO(data))
            except (BadZipFile, PackageNotFoundError) as error:
                raise ValueError(f"{filename} is not a readable DOCX file.") from error
            paragraphs = [paragraph.text for paragraph in document.paragraphs]
            table_rows = [
                " | ".join(cell.text.strip() for cell in row.cells)
                for table in document.tables
                for row in table.rows
            ]
            return "\n".join(part for part in paragraphs + table_rows if part.strip())

        if extension == ".pdf":
            from pypdf import PdfReader
            from pypdf.errors import PdfReadError

            try:
                reader = PdfReader(io.BytesIO(data))
                pages = [page.extract_text() or "" for page in reader.pages]
            except PdfReadError as error:
                raise ValueError(f"{filename} is not a readable PDF file.") from error
            missing_text_pages = [index for index, page in enumerate(pages) if not page.strip()]
            if missing_text_pages:
                import pymupdf
                import pytesseract
                from PIL import Image

                with pymupdf.open(stream=data, filetype="pdf") as pdf:
                    for index in missing_text_pages:
                        pixmap = pdf[index].get_pixmap()
                        image = Image.open(io.BytesIO(pixmap.tobytes("png")))
                        pages[index] = _run_ocr(image, pytesseract)
            return "\n".join(pages)

        import pytesseract
        from PIL import Image, ImageOps, UnidentifiedImageError

        try:
            image = ImageOps.exif_transpose(Image.open(io.BytesIO(data)))
        except UnidentifiedImageError as error:
            raise ValueError(f"{filename} is not a readable image.") from error
        return _run_ocr(image, pytesseract)
    except UnicodeDecodeError as error:
        raise ValueError(f"{filename} is not valid UTF-8 text.") from error
    except ImportError as error:
        raise RuntimeError(
            "A document-reading dependency is missing. Install the packages in requirements.txt."
        ) from error


def _run_ocr(image, pytesseract) -> str:
    try:
        return pytesseract.image_to_string(image)
    except pytesseract.TesseractNotFoundError as error:
        raise RuntimeError(
            "Image OCR needs Tesseract installed and available on PATH. See README.md for setup."
        ) from error
    except pytesseract.TesseractError as error:
        raise ValueError(f"Image OCR failed: {error}") from error



# Excel .xlsx parsing below uses only Python's standard library. This avoids
# pandas/numpy/openpyxl compiled DLLs, which can be blocked by Windows policies.
XLSX_NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pkgrel": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def _xlsx_column_index(cell_reference: str) -> int:
    letters = re.match(r"([A-Z]+)", cell_reference.upper())
    if not letters:
        return 0
    number = 0
    for char in letters.group(1):
        number = number * 26 + ord(char) - 64
    return number - 1


def read_xlsx_sheets(data: bytes) -> list[dict]:
    """Read worksheets from an .xlsx file without third-party Excel packages."""
    try:
        archive = ZipFile(io.BytesIO(data))
    except BadZipFile as error:
        raise ValueError("This is not a valid .xlsx workbook.") from error

    with archive:
        names = set(archive.namelist())
        if "xl/workbook.xml" not in names:
            raise ValueError("The uploaded file is not a supported .xlsx workbook.")

        shared_strings = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            for item in root.findall("main:si", XLSX_NS):
                shared_strings.append("".join(t.text or "" for t in item.findall(".//main:t", XLSX_NS)))

        # Identify date-formatted cells so Excel serial dates become readable dates.
        date_style_ids = set()
        if "xl/styles.xml" in names:
            styles = ET.fromstring(archive.read("xl/styles.xml"))
            custom_formats = {}
            numfmts = styles.find("main:numFmts", XLSX_NS)
            if numfmts is not None:
                for fmt in numfmts.findall("main:numFmt", XLSX_NS):
                    custom_formats[int(fmt.attrib.get("numFmtId", "0"))] = fmt.attrib.get("formatCode", "")
            xfs = styles.find("main:cellXfs", XLSX_NS)
            if xfs is not None:
                builtin_date_ids = set(range(14, 23)) | {27, 28, 29, 30, 31, 32, 33, 34, 35, 36, 50, 51, 52, 53, 54, 55, 56, 57, 58}
                for style_index, xf in enumerate(xfs):
                    fmt_id = int(xf.attrib.get("numFmtId", "0"))
                    code = custom_formats.get(fmt_id, "").lower()
                    if fmt_id in builtin_date_ids or (code and any(token in code for token in ("yy", "dd", "mmm"))):
                        date_style_ids.add(style_index)

        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        relationships = {}
        if "xl/_rels/workbook.xml.rels" in names:
            rel_root = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
            for rel in rel_root.findall("pkgrel:Relationship", XLSX_NS):
                relationships[rel.attrib.get("Id")] = rel.attrib.get("Target", "")

        result = []
        sheets_node = workbook.find("main:sheets", XLSX_NS)
        if sheets_node is None:
            return result
        for sheet in sheets_node.findall("main:sheet", XLSX_NS):
            sheet_name = sheet.attrib.get("name", "Sheet")
            rel_id = sheet.attrib.get(f"{{{XLSX_NS['rel']}}}id")
            target = relationships.get(rel_id, "")
            if not target:
                continue
            sheet_path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("xl", target))
            if sheet_path not in names:
                continue
            sheet_root = ET.fromstring(archive.read(sheet_path))
            sheet_rows = []
            for row_node in sheet_root.findall(".//main:sheetData/main:row", XLSX_NS):
                values = {}
                max_col = -1
                for cell in row_node.findall("main:c", XLSX_NS):
                    col = _xlsx_column_index(cell.attrib.get("r", ""))
                    max_col = max(max_col, col)
                    cell_type = cell.attrib.get("t", "")
                    value_node = cell.find("main:v", XLSX_NS)
                    value = value_node.text if value_node is not None else ""
                    if cell_type == "s" and value != "":
                        try:
                            value = shared_strings[int(value)]
                        except (ValueError, IndexError):
                            value = ""
                    elif cell_type == "inlineStr":
                        value = "".join(t.text or "" for t in cell.findall(".//main:t", XLSX_NS))
                    elif cell_type == "b":
                        value = "Yes" if value == "1" else "No"
                    elif value and cell.attrib.get("s", "").isdigit() and int(cell.attrib["s"]) in date_style_ids:
                        try:
                            value = (datetime(1899, 12, 30) + timedelta(days=float(value))).strftime("%d %B %Y")
                        except (ValueError, OverflowError):
                            pass
                    values[col] = str(value).strip() if value is not None else ""
                if max_col >= 0:
                    sheet_rows.append([values.get(i, "") for i in range(max_col + 1)])

            if not sheet_rows:
                continue
            headers = [str(value).strip() or f"Column {i+1}" for i, value in enumerate(sheet_rows[0])]
            records = []
            for row in sheet_rows[1:]:
                row = row + [""] * max(0, len(headers) - len(row))
                record = {headers[i]: row[i] for i in range(len(headers))}
                if any(str(value).strip() for value in record.values()):
                    records.append(record)
            result.append({"sheet": sheet_name, "headers": headers, "rows": records})
        return result


def _norm(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(value).lower()).strip()


def search_excel_sheets(sheets: list[dict], query: str) -> str:
    """Find one person's requested field; never dump the whole workbook."""
    q = _norm(query)
    field_aliases = {
        "email": ("email", "email id", "e mail", "mail id"),
        "phone": ("phone", "phone number", "mobile", "contact number", "mobile number"),
        "address": ("address", "residential address", "home address"),
        "admission date": ("admission date", "date of admission", "admitted", "admission"),
        "department": ("department", "dept"),
        "roll number": ("roll number", "roll no", "roll"),
        "designation": ("designation", "position", "role"),
    }
    requested_field = next((field for field, aliases in field_aliases.items() if any(alias in q for alias in aliases)), None)
    if not requested_field:
        return "Please specify which detail you need, such as email, phone number, address, department, or admission date."

    name_headers = {"name", "student name", "faculty name", "full name", "employee name", "staff name"}
    value_aliases = {
        "email": {"email", "email id", "e mail", "mail", "mail id"},
        "phone": {"phone", "phone number", "mobile", "mobile number", "contact", "contact number"},
        "address": {"address", "residential address", "home address"},
        "admission date": {"admission date", "date of admission", "admitted", "admission"},
        "department": {"department", "dept"},
        "roll number": {"roll number", "roll no", "roll"},
        "designation": {"designation", "position", "role"},
    }
    matches = []
    for sheet in sheets:
        name_columns = [h for h in sheet["headers"] if _norm(h) in name_headers]
        if not name_columns:
            name_columns = [h for h in sheet["headers"] if _norm(h).endswith(" name") or _norm(h) == "name"]
        target_columns = [h for h in sheet["headers"] if _norm(h) in value_aliases[requested_field]]
        if not target_columns:
            target_columns = [h for h in sheet["headers"] if any(alias in _norm(h) for alias in value_aliases[requested_field])]
        if not name_columns or not target_columns:
            continue
        for record in sheet["rows"]:
            for name_col in name_columns:
                person = str(record.get(name_col, "")).strip()
                person_norm = _norm(person)
                if not person_norm:
                    continue
                # Match a full name or a single name token supplied by the user.
                tokens = person_norm.split()
                if person_norm in q or any(re.search(rf"\b{re.escape(token)}\b", q) for token in tokens):
                    value = next((str(record.get(col, "")).strip() for col in target_columns if str(record.get(col, "")).strip()), "")
                    if value:
                        matches.append((person, value, sheet["sheet"]))
                    break
    # Deduplicate rows which can be exposed through multiple name columns.
    unique = list(dict.fromkeys(matches))
    if not unique:
        return f"I couldn't find a matching person or {requested_field} in the uploaded Excel file. Check the name and column headings."
    if len(unique) > 1:
        details = "\n".join(f"- {person}: {value}" for person, value, _ in unique[:10])
        return f"I found multiple matching records for that name. Please use the full name:\n{details}"
    person, value, sheet_name = unique[0]
    return f"{requested_field.title()} of {person}: {value}"


def find_date_details(text: str, query: str = "") -> list[str]:
    """Return dates relevant to the requested subject, not every date in the file."""
    lines = [re.sub(r"\s+", " ", line).strip() for line in text.splitlines()]
    lines = [line for line in lines if line]

    query_terms = {
        term.lower()
        for term in re.findall(r"[A-Za-z0-9]{3,}", query)
        if term.lower() not in QUERY_STOP_WORDS
    }
    matches = []

    for index, line in enumerate(lines):
        if not DATE_PATTERN.search(line):
            continue

        line_terms = {
            term.lower()
            for term in re.findall(r"[A-Za-z0-9]{3,}", line)
        }
        context = line

        # Prefer matching the subject on the same row as the date. This avoids
        # accidentally matching the previous/next subject in a timetable.
        if query_terms:
            if not query_terms.intersection(line_terms):
                # Some plain-text files put the subject and date on separate
                # lines. In that case, inspect only adjacent lines without dates.
                subject_line = None
                # In a line-by-line timetable, the subject normally precedes
                # its date. Do not inspect the following line: it may be the
                # next subject and would create a false match.
                neighbor_index = index - 1
                if neighbor_index >= 0:
                    neighbor = lines[neighbor_index]
                    neighbor_terms = {
                        term.lower()
                        for term in re.findall(r"[A-Za-z0-9]{3,}", neighbor)
                    }
                    if not DATE_PATTERN.search(neighbor) and query_terms.intersection(neighbor_terms):
                        subject_line = neighbor
                if subject_line is None:
                    continue
                context = f"{subject_line} | {line}"

        if context not in matches:
            matches.append(context)

    return matches[:12]


def create_app() -> Flask:
    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024

    if not MODEL_PATH.is_file():
        raise FileNotFoundError(
            f"Missing {MODEL_PATH.name}; run `python train_model.py` before starting the app."
        )
    model = joblib.load(MODEL_PATH)

    @app.get("/")
    def home():
        return send_from_directory(BASE_DIR, "index.html")

    @app.post("/api/analyze")
    def analyze():
        query = request.form.get("query", "").strip()
        files = request.files.getlist("files")
        if not query and not files:
            return jsonify(error="Enter a question or attach a supported file."), 400
        if len(query) > 400:
            return jsonify(error="Questions must be 400 characters or fewer."), 400

        classification_query = query or "When are my exams?"
        intent = str(model.predict([classification_query])[0])
        confidence = float(max(model.predict_proba([classification_query])[0]))

        if not files:
            return jsonify(
                answer=RESPONSES.get(intent, "I couldn't identify a campus question."),
                confidence=confidence,
                intent=intent,
            )

        extracted = []
        for uploaded in files:
            filename = Path(uploaded.filename or "").name
            if not filename:
                return jsonify(error="An attached file is missing its filename."), 400
            file_bytes = uploaded.read()
            if Path(filename).suffix.lower() == ".xlsx":
                try:
                    sheets = read_xlsx_sheets(file_bytes)
                except (RuntimeError, ValueError, ET.ParseError, KeyError) as error:
                    return jsonify(error=f"Could not read {filename}: {error}"), 422
                if not sheets:
                    return jsonify(error=f"No readable worksheet data was found in {filename}."), 422
                answer = search_excel_sheets(sheets, query)
                return jsonify(answer=answer, confidence=confidence, files=[filename], intent=intent)
            try:
                content = extract_text(filename, file_bytes)
            except (RuntimeError, ValueError) as error:
                return jsonify(error=str(error)), 422
            if not content.strip():
                return jsonify(error=f"No readable text was found in {filename}.") , 422
            extracted.append((filename, content))

        combined_text = "\n".join(text for _, text in extracted)
        date_details = find_date_details(combined_text, query or classification_query)
        if date_details:
            answer = "Dates found in your uploaded file:\n" + "\n".join(
                f"- {detail}" for detail in date_details
            )
        elif intent == "exam" or EXAM_PATTERN.search(combined_text):
            answer = (
                "I couldn't identify an exam date in the readable text of the uploaded file. "
                "Please check that the timetable is clear and includes its date column."
            )
        else:
            excerpt = re.sub(r"\s+", " ", combined_text).strip()
            answer = (
                "I couldn't find a matching dated schedule entry. "
                f"Text read from your file: {excerpt[:1200]}"
            )
            if len(excerpt) > 1200:
                answer += "?"

        return jsonify(
            answer=answer,
            confidence=confidence,
            files=[filename for filename, _ in extracted],
            intent=intent,
        )

    @app.errorhandler(413)
    def file_too_large(_error):
        return jsonify(error="The upload is too large. Keep the total request under 16 MB."), _error.code

    return app


app = create_app()


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)
