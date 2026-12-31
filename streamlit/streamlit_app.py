#!/usr/bin/env python3
"""Backup engine on Streamlit Community Cloud (free, no card).
Same engine.py as the Railway service; deploy from the GitHub repo
mordydesign/arabic-pdf-converter, entry file streamlit/streamlit_app.py.
System packages (tesseract + ara/eng) come from /packages.txt at repo root.
Note: no custom domain / ads.txt here, so this is a backup engine only;
the public SEO+ads site is the Cloudflare frontend."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import streamlit as st  # noqa: E402
import engine  # noqa: E402

st.set_page_config(page_title="محول PDF إلى Word بالعربي", layout="centered")
st.title("محول PDF إلى Word بالعربي")
st.write("إصلاح «لا» واللام ألف، الحفاظ على التنسيق والجداول RTL، وOCR عربي للصفحات الممسوحة.")

uploaded = st.file_uploader("اختر ملف PDF (حتى ٢٠ ميجابايت)", type=["pdf"])
mode_label = st.radio(
    "وضع التحويل",
    ["نفس التصميم", "قابل للتحرير"],
    captions=["الشكل كما هو بالظبط، والنص قابل للتحرير في مكانه.",
              "فقرات وجداول Word حقيقية سهلة التعديل."],
)
mode = "design" if mode_label == "نفس التصميم" else "editable"
pages = st.text_input("صفحات محددة (اختياري)", placeholder="مثال: 1-3,5")
password = st.text_input("كلمة مرور PDF (إن وجدت)", type="password")

if uploaded is not None and st.button("حوّل الملف الآن", type="primary"):
    data = uploaded.getvalue()
    if len(data) > 20 * 1024 * 1024:
        st.error("الملف أكبر من ٢٠ ميجابايت")
        st.stop()
    try:
        with st.spinner("جاري التحويل..."):
            previews, npages = engine.preview_pngs(data)
            docx, report = engine.convert(data, mode, password=password, pages=pages)
    except Exception as e:
        st.error(f"تعذر تحويل الملف: {e}")
        st.stop()
    st.subheader(f"معاينة صفحات الأصل قبل التنزيل ({npages} صفحة)")
    for p in previews:
        st.image(p)
    st.info(
        f"تقرير الجودة: صفحات محولة {report.get('pages_selected')} من {report.get('pages_total')} — "
        f"لام ألف مكسورة قبل الإصلاح {report.get('broken_lam_alef_before')} "
        f"وبعده {report.get('broken_lam_alef_after')} — "
        f"جداول {report.get('tables', 0)} — صور {report.get('images')}"
    )
    for w in report.get("warnings", []):
        st.warning(w)
    st.subheader("النص المستخرج بعد إصلاح العربي — راجعه قبل التنزيل")
    for t in report.get("texts", [])[:60]:
        st.write("- " + t)
    name = os.path.splitext(os.path.basename(uploaded.name))[0] + f"-{mode}.docx"
    st.download_button(
        "تنزيل ملف Word",
        data=docx,
        file_name=name,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )
