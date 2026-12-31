# Converter trial link (free, temporary)

- Live trial URL (health + index verified 2026-12-31 04:26 EET after fresh server+tunnel restart; real-file design/editable convert verified 2026-12-30 17:20 EET on same v2.0 build; earlier URLs died when background processes were terminated or the tunnel service restarted, and were replaced): https://0k7goc-ip-87-81-230-15-free.tunnelmole.net
- Hosting: local Flask server (port 5057) exposed through a free Tunnelmole tunnel. No payment, no account.
- Expiry: no fixed expiry date. The link lives only while both the Flask server and the tunnel process keep running on this machine; if either stops (restart, process kill, tunnel drop), the URL dies and a new random URL must be generated. Download tokens inside the app expire after 30 minutes.
- Verified through the public link with Mohamed's real file `upload-4a974699.pdf`:
  - `GET /health` → `{"ok":true}`
  - `GET /` → 200, title «محول PDF إلى Word بالعربي»
  - `POST /convert` mode=design → 200, download 349,276 bytes, valid DOCX zip, Arabic text runs present, zero broken lam-alef forms (`اال`/`األ`/`اإل`)
  - `POST /convert` mode=editable → 200 with download token
- Restart if dead:
  1. Server: `cd ~/workspace/your_files/arabic-converter-server && PORT=5057 ~/workspace/your_files/converter-test-2026-12-26/venv/bin/python app.py`
  2. Tunnel: `~/workspace/tools/tunnel/node_modules/.bin/tmole 5057` (client patched to use the egress proxy agent; a new random tunnelmole.net URL is printed)
- This is a trial link only, not the final published hosting (Render sign-in still pending for permanent hosting).

## v2 (2026-12-30)
- OCR عربي/إنجليزي مجاني (Tesseract) للصفحات الممسوحة، نطاق صفحات، كلمة مرور PDF، تقرير جودة (لام ألف قبل/بعد، جداول، صور، تنبيهات)، صور وعناوين وقوائم في وضع التحرير، فقرات إنجليزية LTR، أقسام لكل صفحة.
- Verified: real file design+editable broken lam-alef 4->0, both render 1 page (LibreOffice); scanned image-only version OCR'd (41 texts); encrypted PDF blocked without password, converts with it.
- Permanent hosting: Dockerfile (with tesseract-ocr-ara/eng) + render.yaml docker free plan ready; still needs Mohamed Render sign-in. Trial tunnel link temporary as above.
