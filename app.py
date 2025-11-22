import re
import io
import os
import streamlit as st
from docx import Document

st.set_page_config(page_title="Engagement Letter Generator", page_icon="📄", layout="centered")

TEMPLATE_DIR = "templates"
PLACEHOLDER_PATTERN = re.compile(r"\{\{(.*?)\}\}")

# -----------------------------
# Helpers
# -----------------------------
def ensure_template_dir():
    if not os.path.exists(TEMPLATE_DIR):
        os.makedirs(TEMPLATE_DIR)

def list_templates():
    ensure_template_dir()
    return sorted([f for f in os.listdir(TEMPLATE_DIR) if f.lower().endswith(".docx")])

def save_uploaded_templates(uploaded_files):
    ensure_template_dir()
    saved = []
    for uf in uploaded_files:
        path = os.path.join(TEMPLATE_DIR, uf.name)
        with open(path, "wb") as out:
            out.write(uf.getbuffer())
        saved.append(uf.name)
    return saved

def extract_placeholders(doc: Document):
    placeholders = set()

    def find_in_text(text):
        return PLACEHOLDER_PATTERN.findall(text or "")

    for p in doc.paragraphs:
        placeholders.update(find_in_text(p.text))

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    placeholders.update(find_in_text(p.text))

    return sorted(placeholders)

def replace_placeholders(doc: Document, values: dict):
    """
    Hybrid replacement:
    1) run-level replacement (preserves formatting)
    2) fallback to paragraph.text replacement if placeholders remain
       (fixes split-run placeholders)
    """

    def run_level_replace(paragraph):
        for run in paragraph.runs:
            txt = run.text
            if not txt:
                continue
            for k, v in values.items():
                txt = txt.replace(f"{{{{{k}}}}}", v)
            run.text = txt

    def paragraph_fallback(paragraph):
        txt = paragraph.text
        for k, v in values.items():
            txt = txt.replace(f"{{{{{k}}}}}", v)
        paragraph.text = txt

    def process_paragraph(paragraph):
        run_level_replace(paragraph)
        if PLACEHOLDER_PATTERN.search(paragraph.text or ""):
            paragraph_fallback(paragraph)

    for p in doc.paragraphs:
        process_paragraph(p)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    process_paragraph(p)

def doc_to_bytes(doc: Document):
    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio


# -----------------------------
# UI
# -----------------------------
st.title("📄 Engagement Letter Generator")

# keep a list of latest uploaded names in session
if "recent_uploads" not in st.session_state:
    st.session_state.recent_uploads = []

st.markdown("### Upload placeholder templates (DOCX)")
uploaded_files = st.file_uploader(
    "Upload one or more DOCX templates",
    type=["docx"],
    accept_multiple_files=True
)

if uploaded_files:
    saved_names = save_uploaded_templates(uploaded_files)
    st.session_state.recent_uploads = saved_names  # remember latest uploads
    st.success(f"✅ Uploaded and saved: {', '.join(saved_names)}")

# always read templates fresh from disk AFTER upload
templates = list_templates()

if not templates:
    st.warning("No templates found. Upload DOCX templates above.")
    st.stop()

# If user just uploaded, default selection to first newly uploaded template
default_index = 0
if st.session_state.recent_uploads:
    newest = st.session_state.recent_uploads[0]
    if newest in templates:
        default_index = templates.index(newest)

selected_template = st.selectbox("Select template", templates, index=default_index)

doc_path = os.path.join(TEMPLATE_DIR, selected_template)
doc = Document(doc_path)
placeholders = extract_placeholders(doc)

st.markdown("### Detected placeholders")
if placeholders:
    st.code(", ".join(placeholders))
else:
    st.info("No placeholders found in this template.")
    st.stop()

st.markdown("### Fill values")
values = {}
with st.form("placeholder_form"):
    for ph in placeholders:
        values[ph] = st.text_input(ph, placeholder=f"Enter value for {ph}")
    submitted = st.form_submit_button("Generate Document")

if submitted:
    doc = Document(doc_path)  # reload fresh
    replace_placeholders(doc, values)

    out_bytes = doc_to_bytes(doc)
    out_name = selected_template.replace(".docx", "_FINAL.docx")

    st.success("✅ Document generated!")
    st.download_button(
        label="⬇️ Download DOCX",
        data=out_bytes,
        file_name=out_name,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
