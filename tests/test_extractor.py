"""Unit tests for extractor.py and integration tests for app.py."""

from __future__ import annotations

import io
import sys
import zipfile
from datetime import date
from decimal import Decimal
from pathlib import Path

import pytest
from fastapi.testclient import TestClient

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import app as web_app  # noqa: E402
import extractor  # noqa: E402


def _make_docx_bytes(paragraphs: list[str]) -> bytes:
    body = "".join(
        f"<w:p><w:r><w:t>{p}</w:t></w:r></w:p>" for p in paragraphs
    )
    xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body>{body}</w:body></w:document>"
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("word/document.xml", xml)
    return buf.getvalue()


def _make_xlsx_bytes(rows: list[list[str]]) -> bytes:
    row_xml = []
    for r_idx, row in enumerate(rows, start=1):
        cells = []
        for c_idx, val in enumerate(row):
            col = chr(ord("A") + c_idx)
            cells.append(f'<c r="{col}{r_idx}" t="inlineStr"><is><t>{val}</t></is></c>')
        row_xml.append(f'<row r="{r_idx}">{"".join(cells)}</row>')
    sheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(row_xml)}</sheetData></worksheet>'
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("xl/worksheets/sheet1.xml", sheet)
    return buf.getvalue()


def test_gstin_check_character_and_validation() -> None:
    assert extractor.gstin_check_character("27AAAAP1339F1T") == "5"
    assert extractor.gstin_check_character("29ABCDE1457P2Z") == "1"
    assert extractor.gstin_check_character("27AAAAP1339F1Z") == "T"
    assert extractor.gstin_check_character("SHORT") is None

    assert extractor.is_valid_gstin("27AAAAP1339F1T5")
    assert extractor.is_valid_gstin("27-aaaap1339f-1t5")
    assert not extractor.is_valid_gstin("27AAAAP1339F1ZV")
    assert not extractor.is_valid_gstin("29ABCDE1457P2Z03")


def test_pan_from_gstin_and_fallback() -> None:
    assert extractor.pan_from_gstin("27AAAAP1339F1T5") == "AAAAP1339F"
    assert extractor.pan_from_gstin("bad") is None
    assert extractor.clean_pan(" aaaap1339f ") == "AAAAP1339F"
    assert extractor.clean_pan("invalid") is None

    # Explicit PAN takes precedence over gstin[2:12] when both are printed
    explicit_invoice = (
        "Acme Services LLP\n"
        "GSTIN: 27AAAAP1339F1T5\n"
        "PAN: BBBBP9999K\n"
        "Invoice No: INV-8\n"
        "Audit Fee  1  1000.00  1000.00\n"
        "Total: 1000.00\n"
    )
    explicit_res = extractor.extract(explicit_invoice.encode("utf-8"), "explicit.txt")
    assert explicit_res.supplier.pan == "BBBBP9999K"

    # Fallback to gstin[2:12] when PAN is omitted
    invoice = (
        "Acme Services LLP\n"
        "GSTIN: 27AAAAP1339F1T5\n"
        "Invoice No: INV-9\n"
        "Invoice Date: 05-03-2026\n"
        "Bill To: Beta Corp\n"
        "GSTIN: 29ABCDE1457P2Z1\n"
        "Audit Fee  1  1000.00  1000.00\n"
        "Total: 1000.00\n"
    )
    res = extractor.extract(invoice.encode("utf-8"), "inv.txt")
    assert res.supplier.pan == "AAAAP1339F"
    assert res.buyer.pan == "ABCDE1457P"


def test_date_and_money_normalization() -> None:
    assert extractor.parse_date("15/01/2026") == date(2026, 1, 15)
    assert extractor.parse_date("15-Jan-2026") == date(2026, 1, 15)
    assert extractor.parse_date("2026-01-15") == date(2026, 1, 15)
    assert extractor.parse_date("15 January 2026") == date(2026, 1, 15)
    assert extractor.parse_date("not-a-date") is None
    assert extractor.parse_date(None) is None

    assert extractor._number("1,250.50") == Decimal("1250.50")
    assert extractor._number("bad") is None
    assert extractor._money(Decimal("12")) == Decimal("12.00")
    assert extractor._money(Decimal("12.345")) == Decimal("12.35")
    assert extractor._money(Decimal("12.346")) == Decimal("12.35")


def test_line_item_parsing_filters_summary_and_handles_variants() -> None:
    text = (
        "Description   Qty   Rate   Amount\n"
        "Consulting Service   2   500.00   1000.00\n"
        "Support Retainer     1   250.00\n"
        "Round Off -0.50\n"
        "Subtotal 1250.00\n"
        "CGST 9% 112.50\n"
        "SGST 9% 112.50\n"
        "Grand Total 1475.00\n"
    )
    items = extractor._parse_line_items(text)
    assert len(items) == 2
    assert items[0] == extractor.LineItem(
        description="Consulting Service",
        quantity=Decimal("2"),
        rate=Decimal("500.00"),
        amount=Decimal("1000.00"),
    )
    assert items[1] == extractor.LineItem(
        description="Support Retainer",
        amount=Decimal("250.00"),
    )


def test_buyer_does_not_inherit_supplier_pan() -> None:
    invoice = (
        "Acme Services LLP\n"
        "PAN: AAAAP1339F\n"
        "Invoice No: INV-10\n"
        "Bill To: Walk-in Customer\n"
        "Widget  1  100.00  100.00\n"
        "Total: 100.00\n"
    )
    res = extractor.extract(invoice.encode("utf-8"), "walkin.txt")
    assert res.supplier.pan == "AAAAP1339F"
    assert res.buyer.pan is None


def test_extract_sample_txt() -> None:
    res = extractor.extract_file(SAMPLES / "sample_invoice.txt")
    assert res.doc_type == "invoice"
    assert res.supplier.name == "COMPUTER SOFT WARE PVT LTD"
    assert res.supplier.gstin == "27AAAAP1339F1T5"
    assert res.supplier.pan == "AAAAP1339F"
    assert res.buyer.name == "Northwind Traders Pvt Ltd"
    assert res.buyer.gstin == "29ABCDE1457P2Z1"
    assert res.buyer.pan == "ABCDE1457P"
    assert res.invoice_no == "INV-2026-1042"
    assert res.invoice_date == date(2026, 1, 15)
    assert res.due_date == date(2026, 2, 15)
    assert res.subtotal == Decimal("4149.00")
    assert res.cgst == Decimal("186.71")
    assert res.sgst == Decimal("186.71")
    assert res.igst is None
    assert res.total == Decimal("4522.42")
    assert res.warnings == []
    assert len(res.lines) == 3
    assert [(li.description, li.quantity, li.rate, li.amount) for li in res.lines] == [
        ("Wireless Keyboard", Decimal("2"), Decimal("1250.00"), Decimal("2500.00")),
        ("USB-C Cable 2m", Decimal("3"), Decimal("250.00"), Decimal("750.00")),
        ("Laptop Sleeve 15 inch", Decimal("1"), Decimal("899.00"), Decimal("899.00")),
    ]


def test_extract_sample_pdf() -> None:
    res = extractor.extract_file(SAMPLES / "sample_invoice.pdf")
    assert res.doc_type == "invoice"
    assert res.supplier.name == "COMPUTER SOFT WARE PVT LTD"
    assert res.supplier.gstin == "27AAAAP1339F1ZV"
    assert res.supplier.pan == "AAAAP1339F"
    assert res.buyer.name == "Northwind Traders Pvt Ltd"
    assert res.buyer.gstin is None
    assert res.buyer.pan == "ABCDE1457P"
    assert res.invoice_no == "INV-2026-1042"
    assert res.invoice_date == date(2026, 1, 15)
    assert res.due_date == date(2026, 2, 15)
    assert res.total == Decimal("4522.42")
    assert len(res.lines) == 3
    assert [li.description for li in res.lines] == [
        "Wireless Keyboard",
        "USB-C Cable 2m",
        "Laptop Sleeve 15 inch",
    ]
    assert any("27AAAAP1339F1ZV" in w for w in res.warnings)
    assert any("29ABCDE1457P2Z03" in w for w in res.warnings)


def test_extract_csv_docx_xlsx_and_bank_statement() -> None:
    csv_bytes = (
        "Supplier: Delta Systems\n"
        "GSTIN: 27AAAAP1339F1T5\n"
        "Invoice No,INV-55\n"
        "Description,Qty,Rate,Amount\n"
        "Cloud Hosting,2,500.00,1000.00\n"
        "IGST,180.00\n"
        "Grand Total,1180.00\n"
    ).encode("utf-8")
    csv_res = extractor.extract(csv_bytes, "inv.csv")
    assert csv_res.invoice_no == "INV-55"
    assert csv_res.igst == Decimal("180.00")
    assert csv_res.total == Decimal("1180.00")
    assert len(csv_res.lines) == 1
    assert csv_res.lines[0].description == "Cloud Hosting"

    docx_bytes = _make_docx_bytes(
        [
            "Supplier: Gamma Labs",
            "GSTIN: 27AAAAP1339F1T5",
            "Invoice Date: 2026-04-01",
            "Setup Fee  1  2000.00  2000.00",
            "Total  2000.00",
        ]
    )
    docx_res = extractor.extract(docx_bytes, "inv.docx")
    assert docx_res.supplier.name == "Gamma Labs"
    assert docx_res.invoice_date == date(2026, 4, 1)
    assert docx_res.total == Decimal("2000.00")

    xlsx_bytes = _make_xlsx_bytes(
        [
            ["Supplier", "Omega Works"],
            ["GSTIN", "27AAAAP1339F1T5"],
            ["Description", "Qty", "Rate", "Amount"],
            ["Bracket", "4", "150.00", "600.00"],
            ["Total", "600.00"],
        ]
    )
    xlsx_res = extractor.extract(xlsx_bytes, "inv.xlsx")
    assert xlsx_res.supplier.name == "Omega Works"
    assert len(xlsx_res.lines) == 1
    assert xlsx_res.lines[0].amount == Decimal("600.00")

    bank_txt = (
        "BANK ACCOUNT STATEMENT\n"
        "Account Holder: Northwind Traders\n"
        "Account Number: 123456789012\n"
        "IFSC: HDFC0001234\n"
        "Statement Period: Jan 2026\n"
        "05/01/2026  NEFT RECEIVED   10000.00   50000.00\n"
        "10/01/2026  ATM WITHDRAWAL   2000.00    0.00   48000.00\n"
    ).encode("utf-8")
    bank_res = extractor.extract(bank_txt, "statement.txt")
    assert bank_res.doc_type == "bank_statement"
    assert bank_res.bank is not None
    assert bank_res.bank.ifsc == "HDFC0001234"
    assert bank_res.bank.account_number == "123456789012"
    assert bank_res.bank.account_holder == "Northwind Traders"
    assert bank_res.bank.period == "Jan 2026"
    assert len(bank_res.lines) == 2
    assert "[credit]" in bank_res.lines[0].description
    assert "[debit]" in bank_res.lines[1].description
    bank_html = extractor.render_report(bank_res)
    assert "HDFC0001234" in bank_html
    assert "123456789012" in bank_html
    assert "Jan 2026" in bank_html


def test_errors_and_xss_escaping() -> None:
    with pytest.raises(extractor.UnsupportedFormat):
        extractor.extract(b"hello", "payload.exe")
    with pytest.raises(extractor.UnreadableFile):
        extractor.extract(b"   ", "empty.txt")

    res = extractor.extract(
        b"Bad <script>alert(1)</script> Corp\nItem <img onerror=x>  1  10.00  10.00\nTotal  10.00\n",
        "<evil>.txt",
    )
    rendered = extractor.render_report(res)
    assert "<script>alert(1)</script>" not in rendered
    assert "&lt;script&gt;alert(1)&lt;/script&gt;" in rendered


def test_app_get_and_post_upload(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    output_target = tmp_path / "output.html"
    monkeypatch.setattr(web_app, "OUTPUT_FILE", output_target)
    client = TestClient(web_app.app)

    home = client.get("/")
    assert home.status_code == 200
    assert 'action="/upload"' in home.text
    assert 'enctype="multipart/form-data"' in home.text

    sample_bytes = (SAMPLES / "sample_invoice.txt").read_bytes()
    resp = client.post(
        "/upload",
        files={"file": ("sample_invoice.txt", sample_bytes, "text/plain")},
    )
    assert resp.status_code == 200
    assert "text/html" in resp.headers["content-type"]
    assert output_target.exists()
    assert output_target.read_bytes() == resp.content
    assert "COMPUTER SOFT WARE PVT LTD" in resp.text
    assert "27AAAAP1339F1T5" in resp.text
    assert "29ABCDE1457P2Z1" in resp.text
    assert "INV-2026-1042" in resp.text
    assert "4,522.42" in resp.text

    pdf_bytes = (SAMPLES / "sample_invoice.pdf").read_bytes()
    pdf_resp = client.post(
        "/upload",
        files={"file": ("sample_invoice.pdf", pdf_bytes, "application/pdf")},
    )
    assert pdf_resp.status_code == 200
    assert "Wireless Keyboard" in pdf_resp.text

    bad_resp = client.post(
        "/upload",
        files={"file": ("bad.exe", b"binary", "application/octet-stream")},
    )
    assert bad_resp.status_code == 422

def test_image_ocr_and_html_error(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    import io
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGB", (32, 32), (255, 255, 255)).save(buf, format="PNG")
    png = buf.getvalue()
    rows = [
        ([[10,10],[200,10],[200,25],[10,25]], "ACME LOGISTICS PVT LTD", 0.99),
        ([[10,35],[200,35],[200,50],[10,50]], "GSTIN: 27AAAAP1339F1T5", 0.98),
        ([[10,60],[200,60],[200,75],[10,75]], "Invoice No: INV-9001", 0.98),
        ([[10,85],[200,85],[200,100],[10,100]], "Invoice Date: 15/01/2026", 0.98),
        ([[10,115],[140,115],[140,130],[10,130]], "Freight Charges", 0.97),
        ([[160,115],[180,115],[180,130],[160,130]], "1", 0.97),
        ([[200,115],[250,115],[250,130],[200,130]], "1000.00", 0.97),
        ([[270,115],[320,115],[320,130],[270,130]], "1000.00", 0.97),
        ([[10,145],[250,145],[250,160],[10,160]], "Total Rs. 1000.00", 0.99),
    ]
    monkeypatch.setattr(extractor, "_get_ocr_engine", lambda: (lambda _a: (rows, None)))
    res = extractor.extract(png, "invoice.png")
    assert res.supplier.gstin == "27AAAAP1339F1T5" and "INV-9001" in extractor.render_report(res)
    monkeypatch.setattr(web_app, "OUTPUT_FILE", tmp_path / "output.html")
    client = TestClient(web_app.app)
    r = client.post("/upload", files={"file": ("invoice.png", png, "image/png")})
    assert r.status_code == 200 and "text/html" in r.headers["content-type"] and "INV-9001" in r.text
    bad = client.post("/upload", files={"file": ("bad.exe", b"x", "application/octet-stream")})
    assert bad.status_code == 422 and "text/html" in bad.headers["content-type"]
