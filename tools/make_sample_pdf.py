"""Generate the standalone sample invoice PDF with one page and one font."""

import sys

from pypdf import PdfReader, PdfWriter


def _escape(line: str) -> str:
    out = []
    for char in line:
        if char == "\\":
            out.append("\\\\")
        elif char == "(":
            out.append("\\(")
        elif char == ")":
            out.append("\\)")
        else:
            out.append(char)
    return "".join(out)


def make_pdf(pages: list[str], path: str) -> None:
    """Write a minimal single-font PDF. Keep each page to one content stream."""
    contents = []
    for page_text in pages:
        body = "BT\n/F1 9 Tf\n60 760 Td\n13 TL\n"
        for line in page_text.splitlines():
            body += f"({_escape(line)}) Tj\nT*\n"
        body += "ET\n"
        contents.append(body.encode("latin-1", errors="replace"))

    count = len(contents)
    objects = {
        1: b"<< /Type /Catalog /Pages 2 0 R >>",
        2: f"<< /Type /Pages /Count {count} /Kids [ {' '.join(f'{3 + i * 2} 0 R' for i in range(count))} ] >>".encode(),
        5: b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    }
    for index, stream in enumerate(contents):
        objects[3 + index * 2] = (
            f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            f"/Resources << /Font << /F1 5 0 R >> >> /Contents {4 + index * 2} 0 R >>"
        ).encode()
        objects[4 + index * 2] = f"<< /Length {len(stream)} >>\nstream\n".encode() + stream + b"endstream"

    out = b"%PDF-1.4\n"
    offsets = {}
    for number in sorted(objects):
        offsets[number] = len(out)
        out += f"{number} 0 obj\n".encode() + objects[number] + b"\nendobj\n"
    xref = len(out)
    out += f"xref\n0 {len(objects) + 1}\n".encode()
    out += b"0000000000 65535 f \n"
    for number in range(1, len(objects) + 1):
        out += f"{offsets[number]:010d} 00000 n \n".encode()
    out += (
        f"trailer\n<< /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n"
    ).encode()
    with open(path, "wb") as handle:
        handle.write(out)


if __name__ == "__main__":
    text = """COMPUTER SOFT WARE PVT LTD
Plot 42, IT Park, Mumbai 400051
GSTIN 27AAAAP1339F1ZV
PAN AAAAP1339F

Invoice No: INV-2026-1042
Invoice Date: 15/01/2026
Due Date: 15/02/2026

Bill To: Northwind Traders Pvt Ltd
GSTIN 29ABCDE1457P2Z03
PAN ABCDE1457P

Description                          Qty  Rate        Amount
Wireless Keyboard                    2    1250.00     2500.00
USB-C Cable 2m                       3    250.00      750.00
Laptop Sleeve 15 inch                1    899.00      899.00

Subtotal                                              4149.00
CGST 9%                                               186.71
SGST 9%                                               186.71
Total                                    Rs. 4522.42

Thank you for your business."""

    path = sys.argv[1] if len(sys.argv) > 1 else "sample_invoice.pdf"
    make_pdf([text], path)
    reader = PdfReader(path)
    print("pages:", len(reader.pages))
    print(repr((reader.pages[0].extract_text() or "")[:80]))