## Run the campus assistant

Install the Python dependencies:

```powershell
python -m pip install -r requirements.txt
```

Train the logistic-regression intent classifier if `campus_intent_model.pkl` is missing or you changed `queries.csv`:

```powershell
python train_model.py
```

Start the local app and open <http://127.0.0.1:5000>:

```powershell
python app.py
```

The app uses the trained logistic-regression model to classify questions. Uploaded PDFs, images, TXT, DOCX, and CSV files are read locally; exam dates in answers are quoted from the uploaded schedule, not predicted. Scanned PDFs and images require Tesseract OCR to be installed separately and available on `PATH`. Legacy `.doc` files are not supported; save them as `.docx` first. Uploads are limited to 16 MB per request.

To run the interactive command-line model test:

```powershell
python test_model.py
```

## Excel workbook support

The updated application accepts `.xlsx` workbooks and reads them with Python's standard library (`zipfile` and `xml.etree`). It does not use pandas, NumPy, or openpyxl for Excel lookups. The first row of each worksheet should contain column headings such as `Student Name`, `Email`, `Phone`, `Admission Date`, `Department`, or `Roll Number`. Ask for one person's field, for example: `What is Ram's email address?` or `When was Shyam admitted?`.

Older `.xls` files are not supported by this standard-library reader. Open them in Excel and save them as `.xlsx` first.
