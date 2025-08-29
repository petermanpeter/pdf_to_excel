import streamlit as st
import pandas as pd
import tabula
import pdfplumber
import tempfile
import io
import os
import requests
import subprocess

st.title("PDF Table Extractor with Engine Choice")

pdf_url = st.text_input("Enter PDF URL (skip if uploading):")
uploaded_file = st.file_uploader("Upload PDF file", type=["pdf"])

engine = st.selectbox("Choose table extraction engine", ["tabula", "pdfplumber", "ocrmypdf + tabula"])

def download_pdf(url):
    resp = requests.get(url)
    if resp.status_code == 200:
        tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".pdf")
        tmp.write(resp.content)
        tmp.close()
        return tmp.name
    else:
        st.error("Failed to download PDF from URL")
        return None

def analyze_pdf_tabula(path):
    file_size_kb = os.path.getsize(path) / 1024
    tables = tabula.read_pdf(path, pages='all', multiple_tables=True)
    num_pages = len(tabula.read_pdf(path, pages='all', multiple_tables=False, guess=False)) or 0
    num_tables = len(tables) if tables else 0
    return num_pages, file_size_kb, num_tables

def extract_tabula(path):
    return tabula.read_pdf(path, pages="all", multiple_tables=True)

def extract_pdfplumber(path):
    tables = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            tbls = page.extract_tables()
            for tbl in tbls:
                df = pd.DataFrame(tbl[1:], columns=tbl)
                tables.append(df)
    return tables

def extract_ocrmypdf_tabula(path):
    # Run OCR to create a searchable PDF then extract with tabula
    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as ocr_pdf:
        ocr_pdf_path = ocr_pdf.name
    # Run ocrmypdf CLI (make sure ocrmypdf is installed in system)
    result = subprocess.run(["ocrmypdf", path, ocr_pdf_path], capture_output=True)
    if result.returncode!= 0:
        st.error(f"OCRmypdf failed: {result.stderr.decode()}")
        return []
    tables = extract_tabula(ocr_pdf_path)
    os.remove(ocr_pdf_path)
    return tables

if uploaded_file or pdf_url:
    if uploaded_file:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
            tmp.write(uploaded_file.read())
            pdf_path = tmp.name
    else:
        pdf_path = download_pdf(pdf_url)
        if pdf_path is None:
            st.stop()

    try:
        if engine == "tabula":
            tables = extract_tabula(pdf_path)
        elif engine == "pdfplumber":
            tables = extract_pdfplumber(pdf_path)
        else:
            tables = extract_ocrmypdf_tabula(pdf_path)

        if not tables:
            st.warning("No tables found.")
        else:
            st.success(f"Extracted {len(tables)} tables")
            output = io.BytesIO()
            num_pages, size_kb, num_tables = analyze_pdf_tabula(pdf_path)
            st.write(f"Pages: {num_pages} [WIP]")
            st.write(f"File size: {size_kb:.2f} KB [WIP]")
            st.write(f"Number of tables: {num_tables}")
            # Create a dataframe of results
            df = pd.DataFrame({
                "Property": ["PDF url","Pages [WIP]", "File Size (KB)[WIP]", "Number of tables"],
                "Value": [pdf_url,num_pages, round(size_kb, 2), num_tables]
            })
            for i, table in enumerate(tables):
                st.subheader(f"Table {i+1}")
                st.dataframe(table)
            with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
                df.to_excel(writer, sheet_name="Summary", index=False)
                for i, table in enumerate(tables):
                    table.to_excel(writer, sheet_name=f"Table_{i+1}", index=False)
            
            output.seek(0)
            st.download_button(
                "Download all tables as Excel",
                data=output,
                file_name="extracted_tables.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            
    except Exception as e:
        st.error(f"Error during extraction: {e}")

else:
    st.info("Upload a PDF file or provide a PDF URL to get started.")