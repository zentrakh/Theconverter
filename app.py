from __future__ import annotations

import io
import os
import re
import shutil
import sqlite3
import subprocess
import uuid
import zipfile
import time
from datetime import datetime, timedelta
from pathlib import Path

from flask import Flask, Response, abort, jsonify, render_template, request, send_file, send_from_directory
from werkzeug.utils import secure_filename

from config import ACCESS_PASSWORD, DATABASE, MAX_CONTENT_LENGTH, OUTPUT_DIR, SECRET_KEY, UPLOAD_DIR

app = Flask(__name__)
app.config.update(MAX_CONTENT_LENGTH=MAX_CONTENT_LENGTH, SECRET_KEY=SECRET_KEY)
for folder in (UPLOAD_DIR, OUTPUT_DIR, DATABASE.parent):
    folder.mkdir(parents=True, exist_ok=True)

ALLOWED = {"pdf", "doc", "docx", "xls", "xlsx", "ppt", "pptx", "png", "jpg", "jpeg", "webp", "bmp", "tif", "tiff"}


def db():
    con = sqlite3.connect(DATABASE)
    con.row_factory = sqlite3.Row
    return con


_last_cleanup = 0.0


@app.before_request
def protect_hosted_app():
    # Render's health probes must succeed without browser credentials.
    if request.path == "/health":
        return None
    if os.environ.get("APP_MODE") != "hosted":
        return None
    if not ACCESS_PASSWORD:
        return "Hosted app is missing ACCESS_PASSWORD configuration.", 503
    auth = request.authorization
    import hmac
    if not auth or not hmac.compare_digest(auth.password or "", ACCESS_PASSWORD):
        return Response("Sign in with your app access password.", 401, {"WWW-Authenticate": 'Basic realm="ZenTra DocConvert"'})
    cleanup_expired_files()
    return None


def cleanup_expired_files():
    global _last_cleanup
    now = time.time()
    if now - _last_cleanup < 300:
        return
    _last_cleanup = now
    cutoff = datetime.now() - timedelta(hours=24)
    cutoff_ts = cutoff.timestamp()
    for folder in OUTPUT_DIR.iterdir():
        if folder.is_dir() and folder.stat().st_mtime < cutoff_ts:
            shutil.rmtree(folder, ignore_errors=True)
    with db() as con:
        con.execute("DELETE FROM jobs WHERE created < ?", (cutoff.isoformat(timespec="seconds"),))


with db() as con:
    con.execute("CREATE TABLE IF NOT EXISTS jobs (id TEXT PRIMARY KEY, name TEXT, kind TEXT, status TEXT, created TEXT, files TEXT)")


def safe_name(name):
    return secure_filename(Path(name).name) or "file"


def convert_pdf(path: Path, folder: Path, dpi: int, fmt: str):
    try:
        import fitz
    except ImportError as exc:
        raise RuntimeError("Install PyMuPDF first: pip install PyMuPDF") from exc
    doc = fitz.open(path)
    outputs = []
    for i, page in enumerate(doc, 1):
        pix = page.get_pixmap(matrix=fitz.Matrix(dpi / 72, dpi / 72), alpha=False)
        target = folder / f"{path.stem}-page-{i:03d}.{fmt}"
        pix.save(target, jpg_quality=92)
        outputs.append(target.name)
    doc.close()
    return outputs


def office_pdf(path: Path, folder: Path):
    if os.name != "nt":
        target = folder / f"{path.stem}.pdf"
        profile = Path("/tmp") / f"lo-profile-{uuid.uuid4().hex}"
        command = [
            "libreoffice", "--headless", "--nologo", "--nodefault", "--nolockcheck",
            f"-env:UserInstallation={profile.as_uri()}", "--convert-to", "pdf",
            "--outdir", str(folder.resolve()), str(path.resolve()),
        ]
        try:
            result = subprocess.run(command, capture_output=True, text=True, timeout=180, check=False)
        except FileNotFoundError as exc:
            raise RuntimeError("LibreOffice is not installed on the conversion server") from exc
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError("Office conversion timed out after 3 minutes") from exc
        if result.returncode != 0 or not target.is_file():
            detail = (result.stderr or result.stdout or "Unknown LibreOffice error").strip()
            raise RuntimeError(f"LibreOffice could not convert this document: {detail[-500:]}")
        return target
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("Install pywin32: pip install pywin32") from exc
    pythoncom.CoInitialize()
    app_obj = None
    target = folder / f"{path.stem}.pdf"
    ext = path.suffix.lower()
    try:
        if ext in (".doc", ".docx"):
            app_obj = win32com.client.DispatchEx("Word.Application")
            app_obj.Visible = False
            doc = app_obj.Documents.Open(str(path.resolve()), ReadOnly=True)
            doc.ExportAsFixedFormat(str(target), 17)
            doc.Close(False)
        elif ext in (".xls", ".xlsx"):
            app_obj = win32com.client.DispatchEx("Excel.Application")
            app_obj.Visible = False
            app_obj.DisplayAlerts = False
            doc = app_obj.Workbooks.Open(str(path.resolve()), ReadOnly=True)
            doc.ExportAsFixedFormat(0, str(target))
            doc.Close(False)
        elif ext in (".ppt", ".pptx"):
            app_obj = win32com.client.DispatchEx("PowerPoint.Application")
            doc = app_obj.Presentations.Open(str(path.resolve()), WithWindow=False, ReadOnly=True)
            doc.SaveAs(str(target), 32)
            doc.Close()
        else:
            raise RuntimeError("Unsupported Office document")
        return target
    finally:
        if app_obj:
            app_obj.Quit()
        pythoncom.CoUninitialize()


def process_upload(file, kind, dpi, fmt, folder):
    name = safe_name(file.filename)
    ext = Path(name).suffix.lower()
    if ext.lstrip(".") not in ALLOWED:
        raise RuntimeError(f"Unsupported file type: {ext}")
    src = folder / name
    file.save(src)
    if kind == "image-pdf":
        from PIL import Image
        imgs = []
        for p in ([src] if ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff") else []):
            with Image.open(p) as im:
                imgs.append(im.convert("RGB"))
        if not imgs:
            raise RuntimeError("Image to PDF accepts image files")
        out = folder / f"{Path(name).stem}.pdf"
        imgs[0].save(out, save_all=True, append_images=imgs[1:])
        return [out.name]
    if kind == "to-pdf":
        if ext != ".pdf":
            pdf = office_pdf(src, folder)
        else:
            pdf = src
        return [pdf.name]
    if ext == ".pdf":
        return convert_pdf(src, folder, dpi, fmt)
    if ext in (".doc", ".docx", ".xls", ".xlsx", ".ppt", ".pptx"):
        pdf = office_pdf(src, folder)
        if kind == "to-pdf":
            return [pdf.name]
        return convert_pdf(pdf, folder, dpi, fmt)
    if ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff") and kind == "to-image":
        if fmt == "jpg" and ext not in (".jpg", ".jpeg"):
            from PIL import Image
            out = folder / f"{Path(name).stem}.jpg"
            with Image.open(src) as im:
                im.convert("RGB").save(out, quality=92)
            return [out.name]
        return [src.name]
    raise RuntimeError("This conversion is not supported for that file type")


@app.get("/")
def home():
    return render_template(
        "index.html",
        hosted=os.environ.get("APP_MODE") == "hosted",
        ephemeral=os.environ.get("STORAGE_MODE") == "ephemeral",
    )


@app.get("/health")
def health():
    return jsonify(status="ok")


@app.get("/api/history")
def history():
    cleanup_expired_files()
    with db() as con:
        rows = con.execute("SELECT id,name,kind,status,created,files FROM jobs ORDER BY created DESC LIMIT 40").fetchall()
    return jsonify([dict(r) for r in rows])


@app.post("/api/convert")
def convert():
    cleanup_expired_files()
    files = request.files.getlist("files")
    if not files or not any(f.filename for f in files):
        return jsonify(error="Choose one or more files first."), 400
    kind = request.form.get("kind", "to-image")
    dpi = min(600, max(72, int(request.form.get("dpi", 150))))
    fmt = request.form.get("format", "png").lower()
    if fmt not in ("png", "jpg") or kind not in ("to-image", "to-pdf", "image-pdf"):
        return jsonify(error="Invalid conversion options."), 400
    job_id = uuid.uuid4().hex[:12]
    folder = OUTPUT_DIR / job_id
    folder.mkdir()
    made, errors = [], []
    for f in files:
        try:
            made.extend(process_upload(f, kind, dpi, fmt, folder))
        except Exception as exc:
            errors.append(f"{safe_name(f.filename)}: {exc}")
    with db() as con:
        con.execute("INSERT INTO jobs VALUES(?,?,?,?,?,?)", (job_id, ", ".join(safe_name(f.filename) for f in files), kind, "complete" if made else "failed", datetime.now().isoformat(timespec="seconds"), ",".join(made)))
    if not made:
        return jsonify(error="\n".join(errors) or "Conversion failed."), 400
    return jsonify(job_id=job_id, files=[{"name": n, "url": f"/files/{job_id}/{n}"} for n in made], errors=errors)


@app.get("/files/<job_id>/<path:filename>")
def get_file(job_id, filename):
    folder = OUTPUT_DIR / job_id
    if not folder.is_dir() or not re.fullmatch(r"[a-f0-9]{12}", job_id):
        abort(404)
    return send_from_directory(folder, filename, as_attachment=False)


@app.post("/api/zip")
def zip_files():
    data = request.get_json(force=True)
    job_id, names = data.get("job_id", ""), data.get("files", [])
    folder = OUTPUT_DIR / job_id
    if not re.fullmatch(r"[a-f0-9]{12}", job_id) or not folder.is_dir():
        return jsonify(error="Job not found"), 404
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name in names:
            p = folder / Path(name).name
            if p.is_file():
                z.write(p, p.name)
    buf.seek(0)
    return send_file(buf, mimetype="application/zip", as_attachment=True, download_name="zentra-selected.zip")


@app.post("/api/telegram")
def telegram():
    import urllib.request
    data = request.get_json(force=True)
    token, chat = os.environ.get("TELEGRAM_BOT_TOKEN"), os.environ.get("TELEGRAM_CHAT_ID")
    if not token or not chat:
        return jsonify(error="Set TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID environment variables, then restart the app."), 400
    mode, job_id = data.get("mode", "document"), data.get("job_id", "")
    if mode not in ("photo", "document") or not re.fullmatch(r"[a-f0-9]{12}", job_id):
        return jsonify(error="Invalid Telegram request."), 400
    folder = OUTPUT_DIR / job_id
    sent = 0
    for name in data.get("files", []):
        path = folder / Path(name).name
        if not path.is_file():
            continue
        boundary = "----ZenTra" + uuid.uuid4().hex
        field = "photo" if mode == "photo" else "document"
        mime = "image/jpeg" if path.suffix.lower() in (".jpg", ".jpeg") else "image/png" if path.suffix.lower() == ".png" else "application/octet-stream"
        body = bytearray()
        def add_field(key, value):
            body.extend(f"--{boundary}\r\nContent-Disposition: form-data; name=\"{key}\"\r\n\r\n{value}\r\n".encode())
        add_field("chat_id", chat)
        body.extend(f"--{boundary}\r\nContent-Disposition: form-data; name=\"{field}\"; filename=\"{path.name}\"\r\nContent-Type: {mime}\r\n\r\n".encode())
        body.extend(path.read_bytes())
        body.extend(f"\r\n--{boundary}--\r\n".encode())
        req = urllib.request.Request(f"https://api.telegram.org/bot{token}/send{field.title()}", data=bytes(body), headers={"Content-Type": f"multipart/form-data; boundary={boundary}"}, method="POST")
        try:
            with urllib.request.urlopen(req, timeout=30) as response:
                if response.status != 200:
                    raise RuntimeError("Telegram rejected the upload")
            sent += 1
        except Exception as exc:
            return jsonify(error=f"Telegram could not send {path.name}: {exc}"), 502
    return jsonify(sent=sent)


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)
