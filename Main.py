import mailbox, hashlib, csv, sys, re
from pathlib import Path
from email import policy
from email.parser import BytesParser
from jinja2 import Template
import pdfkit

# ========== CONFIG ==========
MBOX_PATH = Path(r"C:\Users\pazev\OneDrive\Escritorio\Phytom\MBOX a PDF\MBOX\Resuelta.mbox")

BASE_DIR = Path(__file__).resolve().parent
OUT_DIR  = BASE_DIR / "exportados" / "pdf"
OUT_DIR.mkdir(parents=True, exist_ok=True)

WKHTMLTOPDF_EXE = r"C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe"
config = pdfkit.configuration(wkhtmltopdf=WKHTMLTOPDF_EXE)

# Opciones recomendadas para minimizar ContentNotFoundError
WKHTML_OPTS = {
    "enable-local-file-access": "",  # por si algún HTML trae rutas locales
    "encoding": "UTF-8",
    "allow": [str(OUT_DIR)],
    "load-error-handling": "ignore", # IGNORAR errores de recursos faltantes
    "disable-external-links": "",    # no intentes seguir enlaces externos
    "disable-javascript": "",        # evita JS que pueda romper el render
    "no-images": "",                 # desactiva carga de imágenes (usamos listado de adjuntos)
    "quiet": ""                      # silencia la salida de wkhtmltopdf
}

HTML_TMPL = Template("""
<!doctype html><html><head><meta charset="utf-8"><title>Correo</title>
<style>
body{font-family:Arial, sans-serif; font-size:12px; margin:16px;}
h1{font-size:16px;margin:0 0 8px}
pre{white-space:pre-wrap;word-wrap:break-word}
.block{border:1px solid #999;padding:8px;margin:8px 0}
.label{color:#555}
</style></head><body>
<h1>Correo electrónico (copia para lectura)</h1>
<div class="block"><b class="label">Message-ID:</b> {{ mid or '' }}</div>
<div class="block">
  <b class="label">From:</b> {{ hdr.get('from','') }}<br>
  <b class="label">To:</b> {{ hdr.get('to','') }}<br>
  <b class="label">Cc:</b> {{ hdr.get('cc','') }}<br>
  <b class="label">Date:</b> {{ hdr.get('date','') }}<br>
  <b class="label">Subject:</b> {{ hdr.get('subject','') }}
</div>
<div class="block"><b class="label">Cabeceras completas:</b>
<pre>{{ raw_headers }}</pre></div>
<div class="block"><b class="label">Cuerpo (texto/HTML saneado):</b>
<div>{{ body_html|safe }}</div></div>
<div class="block"><b class="label">Adjuntos:</b>
<pre>{% for a in attachments %}{{a}}
{% endfor %}</pre></div>
<div class="block"><i>Nota: Este PDF es una representación para lectura. El archivo .eml asociado y sus hashes garantizan integridad.</i></div>
</body></html>
""")
# ===========================

def sha256_bytes(b: bytes) -> str:
    h = hashlib.sha256()
    h.update(b)
    return h.hexdigest()

def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()

def message_to_eml_bytes(msg) -> bytes:
    return msg.as_bytes(policy=policy.default)

def sanitize_html(html: str) -> str:
    """Quita recursos problemáticos: <script>, <link rel=stylesheet>, <img>, y src/href con cid:, file:, data: grandes."""
    if not html:
        return ""
    # quita <script>...</script>
    html = re.sub(r"(?is)<script[^>]*>.*?</script>", "", html)
    # quita <link ...> (css externos)
    html = re.sub(r"(?is)<link[^>]*>", "", html)
    # quita <img ...> (evitamos cargar recursos remotos/cid)
    html = re.sub(r"(?is)<img[^>]*>", "", html)
    # elimina atributos src/href con esquemas no deseados
    html = re.sub(r'(?is)\s(src|href)\s*=\s*"(cid:|file:|data:)[^"]*"', r"", html)
    html = re.sub(r"(?is)\s(src|href)\s*=\s*'(cid:|file:|data:)[^']*'", r"", html)
    return html

def get_body_html(msg):
    """Devuelve HTML (prefiere text/html; si no, envuelve text/plain en <pre>), luego sanea."""
    def _sanitize(s: str) -> str:
        try:
            return sanitize_html(s)
        except Exception:
            return "<pre>(cuerpo no disponible)</pre>"

    if msg.is_multipart():
        html_parts, text_parts = [], []
        for part in msg.walk():
            if part.get_content_disposition() == 'attachment':
                continue
            ctype = part.get_content_type()
            try:
                if ctype == "text/html":
                    html_parts.append(part.get_content())
                elif ctype == "text/plain":
                    text_parts.append(part.get_content())
            except Exception:
                continue
        if html_parts:
            return _sanitize("".join(html_parts))
        return _sanitize("<pre>" + (text_parts[0] if text_parts else "") + "</pre>")
    else:
        ctype = msg.get_content_type()
        try:
            if ctype == "text/html":
                return _sanitize(msg.get_content())
            return _sanitize("<pre>" + (msg.get_content() or "") + "</pre>")
        except Exception:
            return "<pre>(cuerpo no disponible)</pre>"

def list_attachments(msg):
    files = []
    for part in msg.walk():
        if part.get_content_disposition() == 'attachment':
            fname = part.get_filename() or "(sin_nombre)"
            try:
                size = len(part.get_content())
            except Exception:
                size = 0
            files.append(f"{fname} ({size} bytes, {part.get_content_type()})")
    return files

def print_progress(i: int, total: int, prefix="Procesando"):
    pct = (i / total) * 100 if total else 0
    bar_len = 30
    filled = int(bar_len * i / total) if total else 0
    bar = "█" * filled + "-" * (bar_len - filled)
    msg = f"\r{prefix} [{bar}] {i}/{total} ({pct:5.1f}%)"
    sys.stdout.write(msg)
    sys.stdout.flush()

def println_done():
    sys.stdout.write("\n")
    sys.stdout.flush()

def main():
    if not MBOX_PATH.exists():
        print(f"❌ No se encontró el MBOX: {MBOX_PATH}")
        return

    # 0) Hash del MBOX completo (cadena de custodia)
    print("Calculando SHA-256 del MBOX...")
    mbox_hash = sha256_file(MBOX_PATH)
    (OUT_DIR / "HASH_MBOX.txt").write_text(f"{mbox_hash}  {MBOX_PATH}\n", encoding="utf-8")
    print(f"✔ HASH guardado en: {OUT_DIR / 'HASH_MBOX.txt'}")

    # 1) Abrir MBOX y preparar CSV
    mbox = mailbox.mbox(str(MBOX_PATH))
    total = len(mbox)
    csv_path = OUT_DIR / "evidencia.csv"

    with csv_path.open("w", newline="", encoding="utf-8") as fcsv:
        w = csv.writer(fcsv)
        w.writerow(["idx", "pdf", "eml", "sha256_eml", "message_id", "date", "subject"])

        print(f"Convirtiendo {total} mensajes a PDF (wkhtmltopdf)...")
        for idx, msg in enumerate(mbox, start=1):
            # 2) EML + hash
            raw = message_to_eml_bytes(msg)
            parsed = BytesParser(policy=policy.default).parsebytes(raw)
            mid   = (parsed.get("Message-ID") or "").strip()
            date  = (parsed.get("Date") or "").strip()
            subj  = (parsed.get("Subject") or "").strip()

            eml_path = OUT_DIR / f"{idx:06d}.eml"
            with eml_path.open("wb") as fe:
                fe.write(raw)
            h_eml = sha256_bytes(raw)

            # 3) HTML (cabeceras + cuerpo saneado + adjuntos)
            try:
                raw_str = parsed.as_string()
            except Exception:
                raw_str = ""
            raw_headers = raw_str.split("\n\n", 1)[0] if raw_str else "(no disponible)"

            body_html   = get_body_html(parsed)
            attachments = list_attachments(parsed)

            html = HTML_TMPL.render(
                mid=mid, hdr=parsed, raw_headers=raw_headers,
                body_html=body_html, attachments=attachments
            )

            # 4) HTML → PDF (desde string) con tolerancia a recursos faltantes
            pdf_path = OUT_DIR / f"{idx:06d}.pdf"
            try:
                pdfkit.from_string(html, str(pdf_path),
                                   configuration=config,
                                   options=WKHTML_OPTS)
            except OSError as e:
                print(f"\n[WARN] No se pudo generar PDF para idx {idx:06d}: {e}")

            # 5) Registrar en CSV
            w.writerow([idx, str(pdf_path), str(eml_path), h_eml, mid, date, subj])

            # 6) Avance en consola
            print_progress(idx, total)

    println_done()
    print(f"✅ Listo. PDFs y EML: {OUT_DIR}")
    print(f"📄 CSV de evidencia: {csv_path}")

if __name__ == "__main__":
    main()
