"""FastAPI web app: upload a file, extract it, return and save the HTML report."""

from __future__ import annotations

from pathlib import Path
from typing import Annotated

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import HTMLResponse

import extractor

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_FILE = BASE_DIR / "output.html"
MAX_UPLOAD_BYTES = 10 * 1024 * 1024
READ_CHUNK = 64 * 1024

app = FastAPI(title="Standalone Extractor", version="1.0.0")

UI = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Standalone Extractor</title>
<style>
  :root { color-scheme: light; }
  * { box-sizing: border-box; }
  body { margin: 0; min-height: 100vh; display: grid; place-items: center;
         background: #f5f6f8; color: #16181d;
         font-family: system-ui, -apple-system, 'Segoe UI', sans-serif; }
  main { width: min(520px, 92vw); background: #fff; border: 1px solid #e2e5ea;
         border-radius: 14px; padding: 28px; box-shadow: 0 10px 30px rgba(20, 24, 32, .06); }
  h1 { font-size: 20px; margin: 0 0 6px; }
  p { margin: 0 0 18px; color: #5b6270; font-size: 14px; }
  form { display: grid; gap: 14px; }
  label { font-size: 13px; font-weight: 600; color: #374151; }
  input[type=file] { font-size: 14px; padding: 10px; border: 1px dashed #b9c0cc;
                     border-radius: 10px; background: #fafbfc; }
  button { font: inherit; font-weight: 600; color: #fff; background: #1d4ed8;
           border: 0; border-radius: 10px; padding: 12px 16px; cursor: pointer; }
  button:hover { background: #1a45bd; }
  .hint { font-size: 12px; color: #6b7280; }
</style>
</head>
<body>
<main>
  <h1>Standalone Extractor</h1>
  <p>Upload a supplier invoice or a bank statement. The file is read locally and the extracted
     fields are returned as an HTML report, also saved next to this server as <code>output.html</code>.</p>
  <form method="post" action="/upload" enctype="multipart/form-data">
    <label for="file">Choose a file (.txt, .csv, .pdf, .docx, .xlsx, .jpg, .png, .webp)</label>
    <input id="file" type="file" name="file" required>
    <button type="submit">Extract and show report</button>
  </form>
  <p class="hint">Up to 10 MB per upload. Text is extracted locally; nothing leaves this machine.</p>
</main>
</body>
</html>
"""


async def _read_upload(file: UploadFile) -> bytes:
    chunks: list[bytes] = []
    total = 0
    while True:
        chunk = await file.read(READ_CHUNK)
        if not chunk:
            break
        total += len(chunk)
        if total > MAX_UPLOAD_BYTES:
            raise HTTPException(status_code=413, detail="File is larger than the 10 MB limit.")
        chunks.append(chunk)
    return b"".join(chunks)


@app.get("/", response_class=HTMLResponse)
def index() -> str:
    return UI


@app.post("/upload", response_class=HTMLResponse)
async def upload(file: Annotated[UploadFile, File(...)]) -> HTMLResponse:
    data = await _read_upload(file)
    filename = file.filename or "upload"
    try:
        result = extractor.extract(data, filename)
    except extractor.ExtractionError as exc:
        import html as _html
        msg = _html.escape(str(exc))
        body = f"<!DOCTYPE html><html><head><meta charset=utf-8><title>Extraction Error</title><style>body{{font-family:system-ui,sans-serif;background:#f5f6f8;display:grid;place-items:center;min-height:100vh;margin:0}}main{{width:min(520px,92vw);background:#fff;border:1px solid #fecaca;border-radius:14px;padding:28px}}h1{{color:#b91c1c;font-size:19px;margin:0 0 8px}}p{{color:#374151;font-size:14px;margin:0 0 18px}}a{{display:inline-block;padding:10px 14px;background:#1d4ed8;color:#fff;text-decoration:none;border-radius:8px;font-weight:600;font-size:14px}}</style></head><body><main><h1>Could not extract document</h1><p>{msg}</p><a href=/>&larr; Upload another file</a></main></body></html>"
        return HTMLResponse(content=body, status_code=422, media_type="text/html; charset=utf-8")
    report_html = extractor.render_report(result)
    OUTPUT_FILE.write_bytes(report_html.encode("utf-8"))
    return HTMLResponse(content=report_html, media_type="text/html; charset=utf-8")


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="127.0.0.1", port=8000)