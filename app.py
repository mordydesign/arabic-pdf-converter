#!/usr/bin/env python3
"""Arabic PDF->Word converter web app. Free-server ready (Render/HF Spaces).
SEO + ads: set env SITE_URL (canonical), ADSENSE_CLIENT (ca-pub-XXXX) and
ADSENSE_SLOT_TOP / ADSENSE_SLOT_BOTTOM to activate real ads; without them the
page shows clean placeholder slots and /ads.txt stays empty of fake IDs."""
import base64, io, os, secrets, time
from flask import Flask, request, render_template, send_file, abort, Response
import engine

app = Flask(__name__)
# Merge/images tools sum several files, so the request cap must fit a
# batch (60 MB of files + multipart overhead). The single-file converter
# keeps its own 20 MB cap below (OCR memory on the free box); tools that
# take one file may use the larger cap.
app.config["MAX_CONTENT_LENGTH"] = 64 * 1024 * 1024
CONVERT_MAX_BYTES = 20 * 1024 * 1024


@app.errorhandler(413)
def too_large(e):
    # JSON + Arabic, never Flask's HTML page: the frontend parses JSON and
    # an HTML 413 used to surface as a misleading "connection failed".
    return {"ok": False, "error": "حجم الملفات أكبر من الحد المسموح "
            "(٦٠ ميجا مجموعًا) — قسّمها على مرتين أو صغّرها بأداة الضغط"}, 413
STORE = {}  # token -> (bytes, filename, expiry); capped below so a busy
# hour cannot OOM the 0.5GB free box and take every tool down with it.
STORE_MAX_ITEMS = 40
STORE_MAX_BYTES = 120 * 1024 * 1024
BOOT = time.time()

def store_put(token, data, name):
    now = time.time()
    for k in [k for k, v in STORE.items() if v[2] < now]:
        STORE.pop(k, None)
    STORE[token] = (data, name, now + 1800)
    # Evict oldest first until under both caps (newest download survives).
    while len(STORE) > STORE_MAX_ITEMS or \
            sum(len(v[0]) for v in STORE.values()) > STORE_MAX_BYTES:
        oldest = min(STORE, key=lambda k: STORE[k][2])
        if oldest == token:
            break
        STORE.pop(oldest, None)

SITE_URL = os.environ.get("SITE_URL", "").rstrip("/")
ADSENSE_CLIENT = os.environ.get("ADSENSE_CLIENT", "").strip()
ADSENSE_SLOT_TOP = os.environ.get("ADSENSE_SLOT_TOP", "").strip()
ADSENSE_SLOT_BOTTOM = os.environ.get("ADSENSE_SLOT_BOTTOM", "").strip()
GOOGLE_SITE_VERIFICATION = os.environ.get("GOOGLE_SITE_VERIFICATION", "").strip()


@app.context_processor
def seo_context():
    return {
        "site_url": SITE_URL or request.url_root.rstrip("/"),
        "adsense_client": ADSENSE_CLIENT,
        "adsense_slot_top": ADSENSE_SLOT_TOP,
        "adsense_slot_bottom": ADSENSE_SLOT_BOTTOM,
        "google_site_verification": GOOGLE_SITE_VERIFICATION,
    }


def public_base():
    """Absolute base URL as the visitor sees it. Behind Railway's proxy
    Flask sees plain http, and an http:// download_url is blocked as
    mixed content by browsers on the https frontend (download silently
    dies) — so honour X-Forwarded-* and force https off localhost."""
    host = (request.headers.get("X-Forwarded-Host") or request.host or "").split(",")[0].strip()
    proto = (request.headers.get("X-Forwarded-Proto") or request.scheme or "https").split(",")[0].strip()
    if host and not host.startswith(("localhost", "127.0.0.1")):
        proto = "https"
    return f"{proto}://{host}" if host else request.url_root.rstrip("/")


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/privacy")
def privacy():
    return render_template("privacy.html")


@app.get("/robots.txt")
def robots():
    base = SITE_URL or public_base()
    return Response(
        f"User-agent: *\nAllow: /\nDisallow: /download/\nDisallow: /convert\nSitemap: {base}/sitemap.xml\n",
        mimetype="text/plain")


@app.get("/sitemap.xml")
def sitemap():
    base = SITE_URL or public_base()
    urls = "".join(
        f"<url><loc>{base}{p}</loc><changefreq>weekly</changefreq></url>"
        for p in ("/", "/privacy"))
    return Response(
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">'
        f"{urls}</urlset>",
        mimetype="application/xml")


@app.get("/ads.txt")
def ads_txt():
    if ADSENSE_CLIENT.startswith("ca-pub-"):
        pub = ADSENSE_CLIENT.replace("ca-", "", 1)
        return Response(f"google.com, {pub}, DIRECT, f08c47fec0942fa0\n",
                        mimetype="text/plain")
    return Response("# ads.txt: set ADSENSE_CLIENT env after AdSense approval\n",
                    mimetype="text/plain")


@app.get("/health")
def health():
    return {"ok": True, "ocr": bool(engine._tessdata()), "version": "2.3",
            "uptime_s": int(time.time() - BOOT), "downloads_held": len(STORE)}


@app.errorhandler(404)
def not_found(e):
    if request.path.startswith(("/api/", "/download/")):
        return {"ok": False, "error": "الرابط غير موجود أو انتهت صلاحية التنزيل — أعد العملية"}, 404
    return e

@app.errorhandler(500)
def server_error(e):
    # Never leak an HTML stack page to the JSON frontend.
    if request.path.startswith(("/api/", "/download/", "/health")):
        return {"ok": False, "error": "حدث خطأ مؤقت في المحرك — حاول مرة أخرى بعد لحظات"}, 500
    return e

# --- API for the static Cloudflare frontend (hybrid hosting) ---
# The public site lives on Cloudflare (never sleeps, unlimited bandwidth);
# this service is only the conversion engine. CORS is open because the API
# is public and stateless apart from the 30-minute download token.
@app.after_request
def cors(resp):
    if (request.path.startswith("/api/") or request.path == "/health"
            or request.path.startswith("/download/")):
        resp.headers["Access-Control-Allow-Origin"] = "*"
        resp.headers["Access-Control-Allow-Methods"] = "GET, POST, OPTIONS"
        resp.headers["Access-Control-Allow-Headers"] = "Content-Type"
        # Let the static frontend fetch the file as a blob and save it
        # itself; a plain cross-origin link silently fails on some phones.
        resp.headers["Access-Control-Expose-Headers"] = "Content-Disposition, Content-Length"
    resp.headers.setdefault("X-Content-Type-Options", "nosniff")
    resp.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
    return resp


import tools_api
tools_api.register(app, STORE, public_base)

@app.route("/api/convert", methods=["OPTIONS"])
def api_convert_preflight():
    return Response(status=204)


@app.get("/api/health")
def api_health():
    return health()


@app.post("/api/convert")
def api_convert():
    f = request.files.get("pdf")
    mode = request.form.get("mode", "design")
    fmt = request.form.get("format", "word")
    password = request.form.get("password", "")
    pages = request.form.get("pages", "")
    if not f or not f.filename.lower().endswith(".pdf"):
        return {"ok": False, "error": "اختر ملف PDF صحيحًا"}, 400
    data = f.read()
    if len(data) > CONVERT_MAX_BYTES:
        return {"ok": False, "error": "ملف التحويل أكبر من ٢٠ ميجا — "
                "صغّره أولًا بأداة «ضغط PDF» ثم حوّله"}, 413
    try:
        previews, npages = engine.preview_pngs(data)
        docx, report, ext = engine.convert_format(data, fmt, mode, password=password, pages=pages)
    except Exception as e:
        return {"ok": False, "error": f"تعذر تحويل الملف: {e}"}, 422
    token = secrets.token_urlsafe(16)
    name = os.path.splitext(os.path.basename(f.filename))[0] + f"-{fmt if fmt!='word' else mode}.{ext}"
    store_put(token, docx, name)
    # Download must point at this engine host, not SITE_URL (which may be
    # the Cloudflare frontend domain), and must be https or the browser
    # blocks it as mixed content from the https frontend.
    base = public_base()
    return {
        "ok": True,
        "token": token,
        "download_url": f"{base}/download/{token}",
        "filename": name,
        "mode": mode, "format": fmt,
        "pages": npages,
        "report": {k: v for k, v in report.items() if k != "texts"},
        "previews": [base64.b64encode(p).decode() for p in previews],
        "texts": report.get("texts", [])[:60],
    }


@app.post("/convert")
def convert():
    f = request.files.get("pdf")
    mode = request.form.get("mode", "design")
    fmt = request.form.get("format", "word")
    password = request.form.get("password", "")
    pages = request.form.get("pages", "")
    if not f or not f.filename.lower().endswith(".pdf"):
        return render_template("index.html", error="اختر ملف PDF صحيحًا"), 400
    data = f.read()
    if len(data) > CONVERT_MAX_BYTES:
        return render_template("index.html", error="ملف التحويل أكبر من ٢٠ ميجا — صغّره أولًا بأداة «ضغط PDF» ثم حوّله"), 413
    try:
        previews, npages = engine.preview_pngs(data)
        docx, report, ext = engine.convert_format(data, fmt, mode, password=password, pages=pages)
    except Exception as e:
        return render_template("index.html", error=f"تعذر تحويل الملف: {e}"), 422
    token = secrets.token_urlsafe(16)
    name = os.path.splitext(os.path.basename(f.filename))[0] + f"-{fmt if fmt!='word' else mode}.{ext}"
    store_put(token, docx, name)
    return render_template(
        "index.html", done=True, token=token, mode=mode, pages=npages, report=report,
        previews=[base64.b64encode(p).decode() for p in previews],
        texts=report.get("texts", [])[:60])


@app.get("/download/<token>")
def download(token):
    item = STORE.get(token)
    if not item or item[2] < time.time():
        abort(404)
    return send_file(io.BytesIO(item[0]), as_attachment=True,
                     download_name=item[1],
                     mimetype={"docx":"application/vnd.openxmlformats-officedocument.wordprocessingml.document","pptx":"application/vnd.openxmlformats-officedocument.presentationml.presentation","xlsx":"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet","pdf":"application/pdf","zip":"application/zip","png":"image/png","jpg":"image/jpeg","jpeg":"image/jpeg","txt":"text/plain; charset=utf-8"}.get(item[1].rsplit(".",1)[-1].lower(),"application/octet-stream"))


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
