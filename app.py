import streamlit as st
import pandas as pd
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from io import BytesIO
from PIL import Image

# ------------------ Function to read MCQs ------------------
def read_mcqs(file):
    if file.name.endswith(".xlsx"):
        df = pd.read_excel(file)
    elif file.name.endswith(".docx"):
        doc = Document(file)
        data = []
        for para in doc.paragraphs:
            if para.text.strip():
                data.append(para.text.strip())
        df = pd.DataFrame({"MCQs": data})
    else:
        st.error("Only Excel or Word files are supported.")
        return None
    return df

# ------------------ Function to add logos + title ------------------
def add_header_with_logos(doc, uni_name, logo_left, logo_right):
    section = doc.sections[0]
    header = section.header
    table = header.add_table(rows=1, cols=3, width=Inches(6))  # fixed width

    # Left logo
    if logo_left:
        cell = table.cell(0, 0)
        paragraph = cell.paragraphs[0]
        run = paragraph.add_run()
        run.add_picture(logo_left, width=Inches(1))
        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT

    # University name center
    cell = table.cell(0, 1)
    paragraph = cell.paragraphs[0]
    run = paragraph.add_run(uni_name)
    run.font.size = Pt(14)
    run.bold = True
    paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

    # Right logo
    if logo_right:
        cell = table.cell(0, 2)
        paragraph = cell.paragraphs[0]
        run = paragraph.add_run()
        run.add_picture(logo_right, width=Inches(1))
        paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT

# ------------------ Function to create DOCX ------------------
def create_paper_docx(mcqs, title, uni_name, logo_left, logo_right, mcq_count, paper_count):
    buffer = BytesIO()
    for paper_num in range(1, paper_count + 1):
        doc = Document()
        add_header_with_logos(doc, uni_name, logo_left, logo_right)
        doc.add_paragraph("\n" + title, style="Title")

        selected_mcqs = mcqs.sample(min(mcq_count, len(mcqs)), replace=False)

        for idx, row in enumerate(selected_mcqs.itertuples(), start=1):
            doc.add_paragraph(f"{idx}. {row.MCQs}")
            for opt in ['A', 'B', 'C', 'D']:
                doc.add_paragraph(f"   {opt}) ____________________")

        doc.add_page_break()

    doc.save(buffer)
    buffer.seek(0)
    return buffer

# ------------------ Streamlit App ------------------
st.set_page_config(page_title="MCQs Generator", layout="centered")

st.title("📄 MCQs Generator with Logos")
st.write("Upload your file and generate papers instantly!")

# Step 1: Upload file
uploaded_file = st.file_uploader("📂 Drag & Drop your Excel or Word file here", type=["xlsx", "docx"])

if uploaded_file:
    mcqs_df = read_mcqs(uploaded_file)

    if mcqs_df is not None:
        # Step 2: Paper settings
        st.subheader("🛠 Paper Settings")
        paper_title = st.text_input("Paper Title", "Final Examination")
        uni_name = st.text_input("University / College Name", "My University")
        mcq_count = st.number_input("Number of MCQs per paper", min_value=1, max_value=200, value=10)
        paper_count = st.number_input("Number of papers to generate", min_value=1, max_value=20, value=1)

        st.subheader(" Logos")
        logo_left_file = st.file_uploader("Left Logo", type=["png", "jpg", "jpeg"])
        logo_right_file = st.file_uploader("Right Logo", type=["png", "jpg", "jpeg"])

        logo_left_bytes = BytesIO(logo_left_file.read()) if logo_left_file else None
        logo_right_bytes = BytesIO(logo_right_file.read()) if logo_right_file else None

        if st.button("Generate Papers"):
            docx_file = create_paper_docx(mcqs_df, paper_title, uni_name, logo_left_bytes, logo_right_bytes, mcq_count, paper_count)
            st.download_button("📥 Download Paper", data=docx_file, file_name="papers.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
