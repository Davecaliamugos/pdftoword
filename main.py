import streamlit as st
from pdf2docx import Converter
from docx import Document
import tempfile
import os
import io

from reportlab.platypus import SimpleDocTemplate, Paragraph
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont


# --------------------------------------------------
# PAGE CONFIG
# --------------------------------------------------
st.set_page_config(
    page_title="PDF-Word Transformer Pro",
    page_icon="🔄",
    layout="centered"
)

# --------------------------------------------------
# CUSTOM CSS
# --------------------------------------------------
st.markdown("""
<style>
.main { background-color: #ffffff; }

.stButton>button {
    width: 100%;
    border-radius: 8px;
    height: 3.5em;
    background-color: #2563eb;
    color: white;
    font-weight: bold;
    border: none;
}

.stButton>button:hover {
    background-color: #1d4ed8;
}

.stDownloadButton>button {
    width: 100%;
    border-radius: 8px;
    height: 3.5em;
    background-color: #059669;
    color: white;
    font-weight: bold;
}

.stTabs [data-baseweb="tab-list"] {
    gap: 24px;
}
</style>
""", unsafe_allow_html=True)

# --------------------------------------------------
# HEADER
# --------------------------------------------------
st.title("📄 PDF ↔️ Word Transformer")
st.markdown("Fast, secure, and professional document conversion.")
st.divider()

# --------------------------------------------------
# TABS
# --------------------------------------------------
tab1, tab2 = st.tabs(["📤 PDF to Word", "📥 Word to PDF"])


# ==================================================
# TAB 1: PDF → WORD
# ==================================================
with tab1:
    st.subheader("Convert PDF to editable Word document")

    pdf_file = st.file_uploader(
        "Drop your PDF here",
        type=["pdf"],
        key="pdf_up"
    )

    if pdf_file:
        if st.button("🚀 Start PDF Conversion"):
            with st.spinner("Processing document layout..."):
                try:
                    with tempfile.TemporaryDirectory() as tmpdir:
                        pdf_path = os.path.join(tmpdir, "input.pdf")
                        docx_path = os.path.join(tmpdir, "output.docx")

                        with open(pdf_path, "wb") as f:
                            f.write(pdf_file.getbuffer())

                        cv = Converter(pdf_path)
                        cv.convert(docx_path)
                        cv.close()

                        with open(docx_path, "rb") as f:
                            docx_bytes = f.read()

                        st.success("✅ Conversion Complete!")
                        st.download_button(
                            label="📥 Download Word Document",
                            data=docx_bytes,
                            file_name=f"{pdf_file.name.rsplit('.', 1)[0]}.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        )

                except Exception as e:
                    st.error(f"Error during conversion: {e}")


# ==================================================
# TAB 2: WORD → PDF (FIXED & CLEAN)
# ==================================================
with tab2:
    st.subheader("Convert Word document to PDF")

    word_file = st.file_uploader(
        "Drop your .docx here",
        type=["docx"],
        key="word_up"
    )

    if word_file:
        if st.button("🚀 Start Word Conversion"):
            try:
                with st.spinner("Rendering document layout..."):

                    doc = Document(word_file)
                    buffer = io.BytesIO()

                    # ✅ Unicode font (REQUIRED)
                    pdfmetrics.registerFont(
                        TTFont("DejaVu", "DejaVuSans.ttf")
                    )

                    pdf = SimpleDocTemplate(
                        buffer,
                        pagesize=A4,
                        rightMargin=36,
                        leftMargin=36,
                        topMargin=36,
                        bottomMargin=36
                    )

                    styles = getSampleStyleSheet()
                    styles["Normal"].fontName = "DejaVu"
                    styles["Normal"].fontSize = 11
                    styles["Normal"].leading = 15

                    content = []

                    for para in doc.paragraphs:
                        if para.text.strip():
                            safe_text = (
                                para.text
                                .replace("&", "&amp;")
                                .replace("<", "&lt;")
                                .replace(">", "&gt;")
                            )
                            content.append(
                                Paragraph(safe_text, styles["Normal"])
                            )

                    pdf.build(content)
                    buffer.seek(0)

                    st.success("✅ Conversion Successful!")
                    st.download_button(
                        label="📥 Download PDF",
                        data=buffer,
                        file_name=f"{word_file.name.rsplit('.', 1)[0]}.pdf",
                        mime="application/pdf"
                    )

            except Exception as e:
                st.error(f"Technical error: {e}")

# --------------------------------------------------
st.markdown("---")
st.caption(
    "🔒 Privacy Note: Files are processed in memory and automatically discarded after your session."
)
