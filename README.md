# Standalone Extractor

Self-contained invoice and bank-statement extractor with a FastAPI upload UI. Accepts `.txt`, `.csv`, `.pdf`, `.docx`, and `.xlsx` files locally, extracts supplier/buyer details, GSTIN (with Luhn mod-36 check-character validation), PAN (with `gstin[2:12]` fallback), dates, line items, and tax totals, and renders a self-contained HTML report (`output.html`).

## One-command startup

Start the web server directly using the local virtual environment:

```powershell
.venv\Scripts\python.exe -m uvicorn app:app --host 127.0.0.1 --port 8000
```

Or run directly with `uv` without activating a virtual environment:

```powershell
uv run --with-requirements requirements.txt uvicorn app:app --host 127.0.0.1 --port 8000
```

Then open http://127.0.0.1:8000 in a browser and upload a file (`samples/sample_invoice.txt` or `samples/sample_invoice.pdf`).

## CLI usage

```powershell
.venv\Scripts\python.exe extractor.py samples/sample_invoice.txt --json
```

## Running tests

```powershell
.venv\Scripts\pytest.exe -v
```
