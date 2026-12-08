"""Standalone file extraction: invoice and bank-statement text to a structured report.

Zero imports or data dependencies on the ``all-db`` backend. Field rules follow
the patterns used there: a GSTIN is validated by shape plus its Luhn mod-36
check character, a PAN is derived from ``gstin[2:12]`` when it is not printed,
GST/CGST/SGST/IGST and round-off summary rows are never billed lines, and any
value that is not printed stays null with a warning instead of a guess.
"""

from __future__ import annotations
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation

import csv
import html
import io
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

SUPPORTED_SUFFIXES = {".txt", ".text", ".csv", ".pdf", ".docx", ".xlsx"}
IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp"}
SUPPORTED_SUFFIXES = set(SUPPORTED_SUFFIXES) | IMAGE_SUFFIXES
MAX_BYTES = 10 * 1024 * 1024

GSTIN_PATTERN = re.compile(r"^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z][1-9A-Z][A-Z][0-9A-Z]$")
PAN_RE = re.compile(r"^[A-Z]{5}[0-9]{4}[A-Z]$")
IFSC_RE = re.compile(r"^[A-Z]{4}0[A-Z0-9]{6}$")
CIN_RE = re.compile(r"^[A-Z]{5}[0-9]{12}[0-9]$")

_CHARS = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
_GSTIN_TOKEN = re.compile(r"\b[0-9][0-9A-Za-z]{10,18}[0-9A-Za-z]\b")
_PAN_TOKEN = re.compile(r"\b[A-Z]{5}[0-9]{4}[A-Z]\b")
_IFSC_TOKEN = re.compile(r"\b[A-Z]{4}0[A-Z0-9]{6}\b")

_DATE_FORMATS = (
    "%d/%m/%Y",
    "%d-%m-%Y",
    "%d.%m.%Y",
    "%d/%m/%y",
    "%d-%m-%y",
    "%d-%b-%Y",
    "%d-%b-%y",
    "%d %b %Y",
    "%d %B %Y",
    "%d/%b/%Y",
    "%Y-%m-%d",
)

_SUMMARY_LABEL = re.compile(
    r"^(?:sub\s*total|total(?:\s*amount)?(?:\s*due)?|grand\s*total|cgst|sgst|igst|utgst|cess|tax|"
    r"round(?:\s*off)?|rounding(?:\s*adjustment)?|amount\s*payable)\b",
    re.IGNORECASE,
)
_LINE_TAX_LABEL = re.compile(r"\b(?:[CSIU]?GST|CESS|TAX)\b", re.IGNORECASE)
_NUMBER = re.compile(r"\d[\d,]*(?:\.\d+)?")
_NUMBER_FULL = re.compile(r"^-?\d[\d,]*(?:\.\d+)?$")
_DATE_AT_START = re.compile(
    r"^\s*(\d{1,2}[/\-.]\d{1,2}[/\-.]\d{2,4}|\d{1,2}\s+[A-Za-z]{3,9}\s+\d{2,4})\s+"
)
_LABEL_AMOUNT = re.compile(
    r"^\s*(?P<label>sub\s*total|total(?:\s*amount)?(?:\s*due)?|grand\s*total|"
    r"cgst|sgst|igst|utgst|cess|tax|round(?:\s*off)?|amount\s*payable)\b"
    r"\s*(?P<amount>-?[\d,]+(?:\.\d+)?)\s*$",
    re.IGNORECASE,
)
_TABLE_HEADER = re.compile(r"\b(?:description|particulars|item)\b", re.IGNORECASE)
_BUYER_HEADING = re.compile(
    r"^\s*(?:bill\s*to|billed\s*to|buyer|customer|client|ship\s*to)\b",
    re.IGNORECASE,
)
_NON_ITEM_LINE = re.compile(
    r"^\s*(?:gstin|pan|cin|ifsc|phone|tel|mobile|mob|fax|email|"
    r"invoice\s*(?:no|number|id|date)|due\s*date|bill\s*(?:to|no|number)|"
    r"ship\s*to|a/c\s*no|account)\b",
    re.IGNORECASE,
)
_LABELLED_GSTIN = re.compile(r"^\s*gstin\b\s*[:\-]?\s*([0-9A-Za-z\- ]{8,25})", re.IGNORECASE)


class ExtractionError(Exception):
    """The file could not be read or is not a supported format."""


class UnsupportedFormat(ExtractionError):
    pass


class UnreadableFile(ExtractionError):
    pass


@dataclass(frozen=True)
class LineItem:
    description: str
    quantity: Decimal | None = None
    rate: Decimal | None = None
    amount: Decimal | None = None
    date: date | None = None


@dataclass
class Party:
    name: str | None = None
    gstin: str | None = None
    pan: str | None = None
    address: str | None = None


@dataclass
class BankDetails:
    account_holder: str | None = None
    account_number: str | None = None
    ifsc: str | None = None
    period: str | None = None


@dataclass
class DocumentResult:
    filename: str
    doc_type: str
    supplier: Party = field(default_factory=Party)
    buyer: Party = field(default_factory=Party)
    invoice_no: str | None = None
    invoice_date: date | None = None
    due_date: date | None = None
    subtotal: Decimal | None = None
    cgst: Decimal | None = None
    sgst: Decimal | None = None
    igst: Decimal | None = None
    total: Decimal | None = None
    lines: list[LineItem] = field(default_factory=list)
    bank: BankDetails | None = None
    warnings: list[str] = field(default_factory=list)
    text: str = ""

    @property
    def is_invoice(self) -> bool:
        return self.doc_type == "invoice"

    def to_dict(self) -> dict[str, Any]:
        def money(value: Decimal | None) -> str | None:
            return None if value is None else format(value, "f")

        def iso(value: date | None) -> str | None:
            return None if value is None else value.isoformat()

        return {
            "filename": self.filename,
            "doc_type": self.doc_type,
            "supplier": {
                "name": self.supplier.name,
                "gstin": self.supplier.gstin,
                "pan": self.supplier.pan,
                "address": self.supplier.address,
            },
            "buyer": {
                "name": self.buyer.name,
                "gstin": self.buyer.gstin,
                "pan": self.buyer.pan,
                "address": self.buyer.address,
            },
            "invoice_no": self.invoice_no,
            "invoice_date": iso(self.invoice_date),
            "due_date": iso(self.due_date),
            "subtotal": money(self.subtotal),
            "cgst": money(self.cgst),
            "sgst": money(self.sgst),
            "igst": money(self.igst),
            "total": money(self.total),
            "lines": [
                {
                    "description": line.description,
                    "quantity": None if line.quantity is None else format(line.quantity, "f"),
                    "rate": None if line.rate is None else format(line.rate, "f"),
                    "amount": None if line.amount is None else format(line.amount, "f"),
                    "date": iso(line.date),
                }
                for line in self.lines
            ],
            "bank": None
            if self.bank is None
            else {
                "account_holder": self.bank.account_holder,
                "account_number": self.bank.account_number,
                "ifsc": self.bank.ifsc,
                "period": self.bank.period,
            },
            "warnings": list(self.warnings),
        }


def _number(value: str | None) -> Decimal | None:
    if not value:
        return None
    try:
        number = Decimal(value.replace(",", "").strip())
    except InvalidOperation:
        return None
    return number if number.is_finite() else None


def _as_decimal(value: Any) -> Decimal | None:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, Decimal):
        return value if value.is_finite() else None
    if isinstance(value, (int, float, str)):
        try:
            number = Decimal(str(value).replace(",", "").strip())
        except InvalidOperation:
            return None
        return number if number.is_finite() else None
    return None


def _money(value: Decimal) -> Decimal:
    return value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def normalise_gstin(value: str | None) -> str:
    """Upper-case and drop printed spaces and hyphens only."""
    return re.sub(r"[\s\-]", "", value or "").upper()


def gstin_check_character(first_14: str) -> str | None:
    """The 15th character a GSTIN beginning with ``first_14`` must end with."""
    if len(first_14) != 14 or any(char not in _CHARS for char in first_14):
        return None
    total = sum(
        sum(divmod(_CHARS.index(char) * (1 + index % 2), len(_CHARS)))
        for index, char in enumerate(first_14)
    )
    return _CHARS[(len(_CHARS) - total % len(_CHARS)) % len(_CHARS)]


def is_valid_gstin(value: str | None) -> bool:
    gstin = normalise_gstin(value)
    if not GSTIN_PATTERN.match(gstin):
        return False
    return gstin_check_character(gstin[:14]) == gstin[14]


def pan_from_gstin(gstin: str | None) -> str | None:
    """Derive the 10-character PAN held inside a 15-character GSTIN."""
    gstin = normalise_gstin(gstin)
    if len(gstin) == 15:
        candidate = gstin[2:12]
        if candidate.isascii() and candidate.isalnum():
            return candidate if PAN_RE.match(candidate) else None
    return None


def clean_pan(value: str | None) -> str | None:
    if not isinstance(value, str):
        return None
    normalized = value.strip().upper()
    return normalized if PAN_RE.fullmatch(normalized) else None


def parse_date(value: str | None) -> date | None:
    if not value:
        return None
    text = " ".join(value.split())
    for fmt in _DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _decode_text(data: bytes, filename: str) -> str:
    for encoding in ("utf-8-sig", "utf-8", "cp1252"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise UnreadableFile(f"Could not decode {filename}: no known text encoding worked.")


def _extract_csv(data: bytes, filename: str) -> str:
    text = _decode_text(data, filename)
    try:
        rows = list(csv.reader(io.StringIO(text)))
    except csv.Error as exc:
        raise UnreadableFile("The CSV file is malformed.") from exc
    if not rows:
        raise UnreadableFile("The CSV file contains no rows.")
    return "\n".join(" | ".join(cell.strip() for cell in row) for row in rows)


def _extract_pdf(data: bytes) -> str:
    try:
        from pypdf import PdfReader
    except ImportError as exc:  # pragma: no cover - dependency error path
        raise ExtractionError("pypdf is required to read PDF files.") from exc
    try:
        reader = PdfReader(io.BytesIO(data))
        if reader.is_encrypted:
            raise UnreadableFile("The PDF is password protected.")
        pages = [page.extract_text() or "" for page in reader.pages]
    except ExtractionError:
        raise
    except Exception as exc:
        raise UnreadableFile("The PDF could not be read.") from exc
    if not pages or not any(text.strip() for text in pages):
        raise UnreadableFile("The PDF contains no extractable text.")
    return "\n".join(pages)


def _extract_docx(data: bytes) -> str:
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            if "word/document.xml" not in archive.namelist():
                raise UnreadableFile("The .docx file has no document part.")
            raw = archive.read("word/document.xml")
    except zipfile.BadZipFile as exc:
        raise UnreadableFile("The .docx file is not a valid Office document.") from exc
    try:
        root = ET.fromstring(raw)
    except ET.ParseError as exc:
        raise UnreadableFile("The .docx document XML is malformed.") from exc
    paragraphs: list[str] = []
    for paragraph in root.iter():
        if not paragraph.tag.endswith("}p"):
            continue
        text = "".join(node.text or "" for node in paragraph.iter() if node.tag.endswith("}t"))
        if text.strip():
            paragraphs.append(text)
    if not paragraphs:
        raise UnreadableFile("The .docx file contains no text.")
    return "\n".join(paragraphs)


def _extract_xlsx(data: bytes) -> str:
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            names = archive.namelist()
            shared: list[str] = []
            if "xl/sharedStrings.xml" in names:
                root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
                for item in root:
                    if not item.tag.endswith("}si"):
                        continue
                    shared.append("".join(node.text or "" for node in item.iter() if node.tag.endswith("}t")))
            sheet = next(
                (name for name in sorted(names) if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name)), None
            )
            if sheet is None:
                raise UnreadableFile("The .xlsx file has no worksheet.")
            root = ET.fromstring(archive.read(sheet))
    except zipfile.BadZipFile as exc:
        raise UnreadableFile("The .xlsx file is not a valid Office document.") from exc
    rows: list[list[str]] = []
    for row in root.iter():
        if not row.tag.endswith("}row"):
            continue
        values: dict[int, str] = {}
        for cell in row:
            if not cell.tag.endswith("}c"):
                continue
            column = re.match(r"([A-Z]+)", cell.get("r", ""))
            if not column:
                continue
            index = 0
            for char in column.group(1):
                index = index * 26 + (ord(char) - 64)
            index -= 1
            kind = cell.get("t")
            if kind == "inlineStr":
                value = "".join(node.text or "" for node in cell.iter() if node.tag.endswith("}t"))
            else:
                number = next((node for node in cell if node.tag.endswith("}v")), None)
                value = number.text if number is not None and number.text is not None else ""
                if kind == "s" and value != "":
                    try:
                        value = shared[int(value)]
                    except (ValueError, IndexError):
                        value = ""
            values[index] = value
        if values:
            width = max(values) + 1
            rows.append([values.get(i, "") for i in range(width)])
    if not rows:
        raise UnreadableFile("The .xlsx file contains no cells.")
    return "\n".join(" | ".join(cell for cell in row if cell != "") for row in rows)


_OCR_ENGINE = None

def _get_ocr_engine():
    global _OCR_ENGINE
    if _OCR_ENGINE is None:
        from rapidocr_onnxruntime import RapidOCR
        _OCR_ENGINE = RapidOCR()
    return _OCR_ENGINE

def _extract_image(data: bytes) -> str:
    import io, numpy as np
    from PIL import Image, UnidentifiedImageError
    try:
        with Image.open(io.BytesIO(data)) as img:
            arr = np.array(img.convert("RGB"))
    except (UnidentifiedImageError, OSError) as exc:
        raise UnreadableFile("The image file could not be decoded.") from exc
    result, _ = _get_ocr_engine()(arr)
    if not result:
        raise UnreadableFile("No readable text was detected in the image.")
    items = []
    for box, text, _score in result:
        cleaned = (text or "").strip()
        if cleaned:
            xs, ys = [p[0] for p in box], [p[1] for p in box]
            items.append(((min(ys)+max(ys))/2.0, min(xs), max(max(ys)-min(ys), 1.0), cleaned))
    if not items:
        raise UnreadableFile("No readable text was detected in the image.")
    items.sort(key=lambda it: (it[0], it[1]))
    lines, lys, lhs = [], [], []
    for ym, xm, h, txt in items:
        for i, ly in enumerate(lys):
            if abs(ym - ly) <= max(lhs[i], h) * 0.55:
                lines[i].append((xm, txt)); lys[i] = (ly + ym) / 2.0; break
        else:
            lines.append([(xm, txt)]); lys.append(ym); lhs.append(h)
    return "\n".join("  ".join(t for _, t in sorted(r)) for r in lines)

def _normalise_text(data: bytes, filename: str) -> str:
    suffix = Path(filename).suffix.lower()
    if suffix == ".pdf":
        return _extract_pdf(data)
    if suffix == ".docx":
        return _extract_docx(data)
    if suffix == ".xlsx":
        return _extract_xlsx(data)
    if suffix == ".csv":
        return _extract_csv(data, filename)
    if suffix in IMAGE_SUFFIXES:
        return _extract_image(data)
    return _decode_text(data, filename)


def extract_text(data: bytes, filename: str) -> str:
    suffix = Path(filename).suffix.lower()
    if suffix not in SUPPORTED_SUFFIXES:
        raise UnsupportedFormat(
            f"Unsupported file type '{suffix or 'none'}'. Supported: "
            + ", ".join(sorted(SUPPORTED_SUFFIXES))
        )
    if len(data) > MAX_BYTES:
        raise UnreadableFile(f"File is larger than the {MAX_BYTES // (1024 * 1024)} MB limit.")
    if not data.strip():
        raise UnreadableFile("The file is empty.")
    return _normalise_text(data, filename)


def _find_label(text: str, *labels: str) -> str | None:
    pattern = r"^\s*(?:" + "|".join(re.escape(label) for label in labels) + r")\b\s*[:|\-]?\s*(.+?)\s*$"
    for line in text.splitlines():
        match = re.match(pattern, line, re.IGNORECASE)
        if match:
            return match.group(1).strip(" :|")
    return None


def _find_label_amount(text: str, *labels: str) -> Decimal | None:
    value = _find_label(text, *labels)
    if not value:
        return None
    numbers = _NUMBER.findall(value.replace(",", " "))
    return _number(numbers[-1]) if numbers else None


def _find_gstin(text: str) -> str | None:
    for token in _GSTIN_TOKEN.findall(text):
        candidate = normalise_gstin(token)
        if GSTIN_PATTERN.match(candidate) and is_valid_gstin(candidate):
            return candidate
    return None


def _find_any_gstin(text: str) -> str | None:
    for token in _GSTIN_TOKEN.findall(text):
        candidate = normalise_gstin(token)
        if GSTIN_PATTERN.match(candidate):
            return candidate
    return None


def _find_pan(text: str) -> str | None:
    for token in _PAN_TOKEN.findall(text.upper()):
        if PAN_RE.fullmatch(token):
            return token
    return None


def _find_ifsc(text: str) -> str | None:
    for token in _IFSC_TOKEN.findall(text.upper()):
        if IFSC_RE.match(token):
            return token
    return None


def _party_name(text: str, labels: tuple[str, ...]) -> str | None:
    for line in text.splitlines():
        stripped = line.strip()
        for label in labels:
            match = re.match(rf"^\s*{label}\b\s*[:|\-]?\s*(.+?)\s*$", stripped, re.IGNORECASE)
            if match:
                value = match.group(1).strip(" ,|")
                if value and not _SUMMARY_LABEL.match(value) and not _LINE_TAX_LABEL.match(value[:12]):
                    return value
    return None


def _address_after(text: str, labels: tuple[str, ...]) -> str | None:
    for line in text.splitlines():
        stripped = line.strip()
        for label in labels:
            match = re.match(rf"^\s*{label}\b\s*[:|\-]\s*(.+?)\s*$", stripped, re.IGNORECASE)
            if match:
                value = match.group(1).strip(" ,|")
                if value:
                    return value
    return None


def _split_numbers(line: str) -> tuple[str, list[str]]:
    """Split up to three trailing standalone numeric tokens from a row.

    Only tokens separated by whitespace or pipe delimiters at the end of the
    line are treated as numbers, so digits inside a GSTIN, PAN, date, PIN
    code mid-address, or phone number are never mistaken for amounts.
    """
    tokens = [
        (match.start(), match.end(), match.group(0))
        for match in re.finditer(r"[^\s|]+", line)
    ]
    trailing: list[tuple[int, int, str]] = []
    for start, end, token in reversed(tokens):
        if _NUMBER_FULL.fullmatch(token):
            trailing.append((start, end, token))
            if len(trailing) == 3:
                break
        else:
            break
    if not trailing:
        return line.strip(), []
    trailing.reverse()
    prefix = line[: trailing[0][0]].rstrip(" |\t")
    if len(trailing) == 1 and prefix.endswith("-"):
        prefix = prefix[:-1].rstrip(" |\t")
        return prefix, [f"-{trailing[0][2]}"]
    return prefix, [token for _, _, token in trailing]


def _parse_line_items(text: str) -> list[LineItem]:
    """Read a description table: optional date, then description, quantity, rate, amount.

    A row must carry at least two numbers after the description so a header row or a
    bare total can never be mistaken for a billed item.
    """
    items: list[LineItem] = []
    for line in text.splitlines():
        stripped = line.strip()
        if (
            not stripped
            or _SUMMARY_LABEL.match(stripped)
            or _LABEL_AMOUNT.match(stripped)
            or _NON_ITEM_LINE.match(stripped)
        ):
            continue
        if stripped.lower().startswith(
            ("description", "particulars", "item", "sl no", "s.no", "sr no", "line")
        ) and _TABLE_HEADER.search(stripped):
            continue
        date_match = _DATE_AT_START.match(stripped)
        remainder = stripped[date_match.end():] if date_match else stripped
        prefix, numbers = _split_numbers(remainder)
        if len(numbers) == 2:
            amount = _number(numbers[-1])
            if amount is None:
                continue
            items.append(
                LineItem(
                    description=prefix or stripped,
                    amount=_money(amount),
                    date=parse_date(date_match.group(1)) if date_match else None,
                )
            )
            continue
        if len(numbers) != 3:
            continue
        quantity = _number(numbers[-3])
        rate = _number(numbers[-2])
        amount = _number(numbers[-1])
        if quantity is None or rate is None or amount is None:
            continue
        items.append(
            LineItem(
                description=prefix or stripped,
                quantity=quantity,
                rate=rate,
                amount=_money(amount),
                date=parse_date(date_match.group(1)) if date_match else None,
            )
        )
    return items


def _parse_bank_rows(text: str) -> list[LineItem]:
    rows: list[LineItem] = []
    for line in text.splitlines():
        stripped = line.strip()
        date_match = _DATE_AT_START.match(stripped)
        if not date_match:
            continue
        parsed_date = parse_date(date_match.group(1))
        if parsed_date is None:
            continue
        remainder = stripped[date_match.end():]
        prefix, numbers = _split_numbers(remainder)
        values = [_number(value) for value in numbers]
        if len(values) >= 3 and values[-1] is not None:
            debit, credit, balance = values[-3], values[-2], values[-1]
            if debit and credit:
                continue
            amount = debit if debit else credit
            direction = "debit" if debit else "credit"
            if balance is None:
                continue
        elif len(values) == 2 and values[0] is not None and values[1] is not None:
            amount = values[0]
            balance = values[1]
            upper = prefix.upper()
            direction = "credit" if any(w in upper for w in ("CREDIT", "DEPOSIT", "RECEIVED")) else "debit"
        else:
            continue
        rows.append(
            LineItem(
                description=f"{prefix or stripped} [{direction}]",
                amount=_money(amount),
                date=parsed_date,
            )
        )
    return rows


def _extract_bank(text: str) -> BankDetails | None:
    ifsc = _find_ifsc(text)
    account = None
    holder = None
    for line in text.splitlines():
        stripped = line.strip()
        if account is None:
            match = re.match(
                r"^\s*(?:a/c\s*no\.?|account\s*(?:number)?)\s*[:\-]?\s*(\d{9,18})",
                stripped,
                re.IGNORECASE,
            )
            if match:
                account = match.group(1)
        if holder is None:
            match = re.match(
                r"^\s*(?:account\s*holder|holder|customer)\s*[:\-]\s*(.+)$",
                stripped,
                re.IGNORECASE,
            )
            if match:
                holder = match.group(1).strip(" ,")
    period = _find_label(text, "statement period", "period")
    if account is None and ifsc is None and holder is None:
        return None
    return BankDetails(account_holder=holder, account_number=account, ifsc=ifsc, period=period)


def _extract_totals(text: str) -> tuple[Decimal | None, Decimal | None, Decimal | None, Decimal | None, Decimal | None]:
    return (
        _find_label_amount(text, "subtotal", "sub total"),
        _find_label_amount(text, "cgst"),
        _find_label_amount(text, "sgst"),
        _find_label_amount(text, "igst"),
        _find_label_amount(text, "grand total", "total amount due", "total amount")
        or _find_label_amount(text, "total"),
    )


def _looks_like_bank_statement(text: str) -> bool:
    head = "\n".join(text.splitlines()[:15]).upper()
    return "STATEMENT" in head and "INVOICE" not in head


def _invoice_no(text: str) -> str | None:
    return _find_label(
        text, "invoice no", "invoice number", "invoice id", "bill no", "bill number"
    )


def _document_type(text: str) -> str:
    return "bank_statement" if _looks_like_bank_statement(text) else "invoice"


def extract(data: bytes, filename: str) -> DocumentResult:
    """Extract structured fields from file bytes and render-ready text."""
    return _build(filename, extract_text(data, filename))


def extract_file(path: str | Path) -> DocumentResult:
    source = Path(path)
    try:
        data = source.read_bytes()
    except OSError as exc:
        raise UnreadableFile(f"Could not read {source}: {exc.strerror or exc}") from exc
    return extract(data, source.name)


def _split_party_sections(text: str) -> tuple[str, str | None]:
    lines = text.splitlines()
    for index, line in enumerate(lines):
        if _BUYER_HEADING.match(line):
            supplier_text = "\n".join(lines[:index])
            buyer_text = "\n".join(lines[index:])
            return (supplier_text if supplier_text.strip() else text), buyer_text
    return text, None


def _labelled_gstin_candidate(text: str) -> str | None:
    for line in text.splitlines():
        match = _LABELLED_GSTIN.match(line)
        if match:
            candidate = normalise_gstin(match.group(1).split()[0])
            if candidate:
                return candidate
    return None


def _build(filename: str, text: str) -> DocumentResult:
    warnings: list[str] = []
    doc_type = _document_type(text)
    supplier_text, buyer_text = _split_party_sections(text)

    gstin = _find_gstin(supplier_text) or _find_any_gstin(supplier_text)
    if gstin and not is_valid_gstin(gstin):
        warnings.append(f"GSTIN {gstin} is not a valid GSTIN (shape or check character).")
    elif not gstin:
        bad_gstin = _labelled_gstin_candidate(supplier_text)
        if bad_gstin:
            warnings.append(f"GSTIN {bad_gstin} is not a valid GSTIN (shape or check character).")

    supplier = Party(
        gstin=gstin,
        pan=_find_pan(supplier_text) or pan_from_gstin(gstin),
    )

    result = DocumentResult(
        filename=filename,
        doc_type=doc_type,
        supplier=supplier,
        buyer=Party(),
        invoice_no=_invoice_no(text),
        invoice_date=parse_date(_find_label(text, "invoice date", "date of invoice", "date")),
        due_date=parse_date(_find_label(text, "due date", "payment due date")),
        bank=_extract_bank(text) if doc_type == "bank_statement" else None,
        warnings=warnings,
        text=text,
    )

    subtotal, cgst, sgst, igst, total = _extract_totals(text)
    result.subtotal, result.cgst, result.sgst, result.igst, result.total = (
        subtotal,
        cgst,
        sgst,
        igst,
        total,
    )

    if doc_type == "bank_statement":
        result.lines = _parse_bank_rows(text)
    else:
        result.lines = _parse_line_items(text)
        if not result.lines:
            warnings.append("No invoice line items were recognised from the text.")
        if result.total is None and result.lines:
            amounts = [line.amount for line in result.lines if line.amount is not None]
            if amounts:
                result.total = _money(sum(amounts, Decimal(0)))
                warnings.append("Total was not printed; the sum of the recognised rows is shown instead.")

    result.supplier.name = _party_name(text, ("from", "seller", "supplier", "manufacturer", "issued by"))
    if not result.supplier.name:
        first = text.splitlines()[0].strip(" ,") if text.splitlines() else ""
        if first and not _SUMMARY_LABEL.match(first) and not _LINE_TAX_LABEL.match(first[:20]):
            result.supplier.name = first

    result.buyer.name = _party_name(text, ("bill to", "billed to", "buyer", "customer", "client"))
    if not result.buyer.name:
        result.buyer.name = _party_name(text, ("ship to",))

    if buyer_text is not None:
        other_gstin = _find_gstin(buyer_text) or _find_any_gstin(buyer_text)
        if other_gstin == result.supplier.gstin:
            other_gstin = None
        if other_gstin and is_valid_gstin(other_gstin):
            result.buyer.gstin = other_gstin
        elif other_gstin:
            warnings.append(f"Buyer GSTIN {other_gstin} is not a valid GSTIN (shape or check character).")
        else:
            bad_buyer_gstin = _labelled_gstin_candidate(buyer_text)
            if bad_buyer_gstin and bad_buyer_gstin != result.supplier.gstin:
                warnings.append(
                    f"Buyer GSTIN {bad_buyer_gstin} is not a valid GSTIN (shape or check character)."
                )
        result.buyer.pan = _find_pan(buyer_text) or pan_from_gstin(result.buyer.gstin or other_gstin)
    else:
        other_gstin = None
        for token in _GSTIN_TOKEN.findall(text):
            candidate = normalise_gstin(token)
            if GSTIN_PATTERN.match(candidate) and candidate != result.supplier.gstin:
                other_gstin = candidate
                break
        if other_gstin and is_valid_gstin(other_gstin):
            result.buyer.gstin = other_gstin
            result.buyer.pan = pan_from_gstin(other_gstin)

    result.supplier.address = _address_after(text, ("supplier address", "registered address"))
    result.buyer.address = _address_after(text, ("bill to address", "billed to address", "buyer address"))

    if result.doc_type == "bank_statement" and not result.lines:
        warnings.append("No bank statement rows were recognised from the text.")
    return result


def _p(value: Any) -> str:
    return html.escape("" if value is None else str(value), quote=True)


def _money_text(value: Decimal | None) -> str:
    if value is None:
        return "&mdash;"
    return f"{value:,.2f}"


def _party_card(caption: str, party: Party) -> str:
    return (
        "<div class='card'>"
        f"<h2>{caption}</h2>"
        f"<p><strong>Name</strong><span>{_p(party.name) or '&mdash;'}</span></p>"
        f"<p><strong>GSTIN</strong><span>{_p(party.gstin) or '&mdash;'}</span></p>"
        f"<p><strong>PAN</strong><span>{_p(party.pan) or '&mdash;'}</span></p>"
        "</div>"
    )


def _line_rows(lines: list[LineItem]) -> str:
    rows: list[str] = []
    for index, line in enumerate(lines, start=1):
        rows.append(
            "<tr>"
            f"<td class='num'>{index}</td>"
            f"<td>{_p(line.description)}</td>"
            f"<td class='num'>{_p(None if line.quantity is None else format(line.quantity, 'f'))}</td>"
            f"<td class='num'>{_p(None if line.rate is None else format(line.rate, 'f'))}</td>"
            f"<td class='num'>{_p(None if line.amount is None else format(line.amount, 'f'))}</td>"
            f"<td class='num'>{_p(None if line.date is None else line.date.isoformat())}</td>"
            "</tr>"
        )
    return "\n".join(rows) or "<tr><td colspan='6'>No line items recognised.</td></tr>"


def render_report(result: DocumentResult) -> str:
    """Render a self-contained, XSS-safe HTML report for a DocumentResult."""
    warnings = "".join(f"<li>{_p(warning)}</li>" for warning in result.warnings) or "<li>None</li>"
    bank_html = ""
    if result.bank:
        bank_html = (
            "<div class='card'><h2>Bank details</h2>"
            f"<p><strong>Account holder</strong><span>{_p(result.bank.account_holder) or '&mdash;'}</span></p>"
            f"<p><strong>Account number</strong><span>{_p(result.bank.account_number) or '&mdash;'}</span></p>"
            f"<p><strong>IFSC</strong><span>{_p(result.bank.ifsc) or '&mdash;'}</span></p>"
            f"<p><strong>Statement period</strong><span>{_p(result.bank.period) or '&mdash;'}</span></p>"
            "</div>"
        )
    return (
        "<!DOCTYPE html>\n<html lang='en'>\n<head>\n<meta charset='utf-8'>\n"
        "<meta name='viewport' content='width=device-width, initial-scale=1'>\n"
        f"<title>{_p(result.filename)}</title>\n"
        "<style>\n"
        ":root { color-scheme: light; }\n"
        "body { font-family: system-ui, -apple-system, 'Segoe UI', sans-serif; margin: 0; background: #f5f6f8; color: #16181d; }\n"
        "main { max-width: 980px; margin: 0 auto; padding: 28px 20px 64px; }\n"
        "h1 { font-size: 20px; margin: 0 0 4px; }\n"
        "h2 { font-size: 14px; margin: 0 0 12px; text-transform: uppercase; letter-spacing: .04em; color: #4b5563; }\n"
        ".sub { color: #5b6270; font-size: 13px; margin: 0 0 20px; }\n"
        ".badge { display: inline-block; background: #dbeafe; color: #1e40af; border-radius: 999px; padding: 3px 10px; font-size: 12px; font-weight: 600; }\n"
        ".grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(230px, 1fr)); gap: 14px; margin-bottom: 18px; }\n"
        ".card { background: #fff; border: 1px solid #e2e5ea; border-radius: 10px; padding: 14px 16px; }\n"
        ".card p { display: flex; justify-content: space-between; gap: 12px; margin: 5px 0; font-size: 13px; }\n"
        ".card p strong { color: #4b5563; font-weight: 600; }\n"
        ".card p span { text-align: right; }\n"
        "table { width: 100%; border-collapse: collapse; background: #fff; border: 1px solid #e2e5ea; border-radius: 10px; overflow: hidden; font-size: 13px; }\n"
        "th, td { padding: 8px 10px; text-align: left; border-bottom: 1px solid #eceef2; vertical-align: top; }\n"
        "th { background: #f1f3f6; color: #374151; font-size: 12px; text-transform: uppercase; letter-spacing: .03em; }\n"
        "tr:last-child td { border-bottom: 0; }\n"
        "td.num, th.num { text-align: right; font-variant-numeric: tabular-nums; }\n"
        "ul.warnings { background: #fff8e6; border: 1px solid #f0dfae; border-radius: 10px; padding: 12px 12px 12px 30px; font-size: 13px; }\n"
        "details { margin-top: 18px; background: #fff; border: 1px solid #e2e5ea; border-radius: 10px; padding: 12px 16px; }\n"
        "summary { cursor: pointer; font-weight: 600; font-size: 13px; }\n"
        "pre { white-space: pre-wrap; word-break: break-word; font-size: 12px; background: #fafbfc; border: 1px solid #eceef2; border-radius: 8px; padding: 12px; max-height: 340px; overflow: auto; }\n"
        "</style>\n</head>\n<body>\n<main>\n"
        f"<h1>{_p(result.filename)}</h1>\n"
        f"<p class='sub'><span class='badge'>{_p(result.doc_type.replace('_', ' '))}</span></p>\n"
        "<div class='grid'>\n"
        "<div class='card'><h2>Invoice</h2>"
        f"<p><strong>Number</strong><span>{_p(result.invoice_no) or '&mdash;'}</span></p>"
        f"<p><strong>Date</strong><span>{_p(result.invoice_date.isoformat() if result.invoice_date else None) or '&mdash;'}</span></p>"
        f"<p><strong>Due date</strong><span>{_p(result.due_date.isoformat() if result.due_date else None) or '&mdash;'}</span></p></div>\n"
        "<div class='card'><h2>Totals</h2>"
        f"<p><strong>Subtotal</strong><span>{_money_text(result.subtotal)}</span></p>"
        f"<p><strong>CGST</strong><span>{_money_text(result.cgst)}</span></p>"
        f"<p><strong>SGST</strong><span>{_money_text(result.sgst)}</span></p>"
        f"<p><strong>IGST</strong><span>{_money_text(result.igst)}</span></p>"
        f"<p><strong>Grand total</strong><span>{_money_text(result.total)}</span></p></div>\n"
        "</div>\n"
        f"<div class='grid'>\n{_party_card('Supplier', result.supplier)}\n{_party_card('Buyer', result.buyer)}\n</div>\n"
        f"{bank_html}\n"
        "<h2>Line items</h2>\n"
        "<table>\n<thead><tr><th class='num'>#</th><th>Description</th><th class='num'>Qty</th>"
        "<th class='num'>Rate</th><th class='num'>Amount</th><th class='num'>Date</th></tr></thead>\n"
        f"<tbody>\n{_line_rows(result.lines)}\n</tbody>\n</table>\n"
        "<h2>Warnings</h2>\n<ul class='warnings'>\n" + warnings + "\n</ul>\n"
        "<details><summary>Extracted text</summary>\n<pre>"
        f"{html.escape(result.text, quote=True)}</pre>\n</details>\n"
        "</main>\n</body>\n</html>\n"
    )


if __name__ == "__main__":
    import argparse
    import json
    import sys

    parser = argparse.ArgumentParser(description="Extract invoice or bank-statement fields from a file.")
    parser.add_argument("path", help="Path to a .txt, .csv, .pdf, .docx or .xlsx file")
    parser.add_argument("--json", action="store_true", help="Print the extracted data as JSON")
    args = parser.parse_args()
    try:
        result = extract_file(args.path)
    except ExtractionError as exc:
        print(f"error: {exc}", file=sys.stderr)
        raise SystemExit(2)
    print(json.dumps(result.to_dict(), indent=2) if args.json else render_report(result))