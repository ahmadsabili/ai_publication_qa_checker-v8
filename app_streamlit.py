from __future__ import annotations

import tempfile
from pathlib import Path

import streamlit as st

from qa_checker.pipeline import run_pipeline
from qa_checker.checkers import summarize_findings
from qa_checker.report import publication_status

st.set_page_config(page_title="AI Publication QA Checker", layout="wide")
st.title("AI-Assisted Publication Quality Checker")
st.caption("MVP pemeriksa kualitas publikasi statistik: typo/grammar, data vs narasi, bilingual, dan logika penyampaian.")

with st.sidebar:
    st.header("Upload File")
    id_docx = st.file_uploader("Narasi Bahasa Indonesia (.docx)", type=["docx"])
    en_docx = st.file_uploader("Narasi Bahasa Inggris (.docx)", type=["docx"])
    pdf = st.file_uploader("Publikasi Final (.pdf)", type=["pdf"])
    xlsx = st.file_uploader("Data Sumber (.xlsx)", type=["xlsx"])
    run = st.button("Jalankan QA", type="primary")

if run:
    if not id_docx:
        st.error("Minimal upload narasi Bahasa Indonesia (.docx).")
        st.stop()

    with tempfile.TemporaryDirectory() as td:
        base = Path(td)
        input_dir = base / "input"
        output_dir = base / "output"
        input_dir.mkdir()
        output_dir.mkdir()

        def save_upload(upload, filename):
            if upload is None:
                return None
            path = input_dir / filename
            path.write_bytes(upload.getbuffer())
            return str(path)

        id_path = save_upload(id_docx, id_docx.name)
        en_path = save_upload(en_docx, en_docx.name) if en_docx else None
        pdf_path = save_upload(pdf, pdf.name) if pdf else None
        xlsx_path = save_upload(xlsx, xlsx.name) if xlsx else None

        config_path = Path(__file__).parent / "config" / "terms.json"
        result = run_pipeline(id_path, en_path, pdf_path, xlsx_path, str(config_path), str(output_dir))
        summary = summarize_findings(result["findings"])

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Score", f"{summary['score']}/100")
        c2.metric("High", summary["HIGH"])
        c3.metric("Medium", summary["MEDIUM"])
        c4.metric("Low", summary["LOW"])
        st.info(publication_status(summary["score"], summary["HIGH"]))

        rows = [f.to_dict() for f in result["findings"]]
        st.dataframe(rows, use_container_width=True, hide_index=True)

        st.download_button("Download QA Report Excel", data=Path(result["xlsx_report"]).read_bytes(), file_name="qa_report.xlsx")
        st.download_button("Download QA Report HTML", data=Path(result["html_report"]).read_bytes(), file_name="qa_report.html")
else:
    st.info("Upload file di sidebar lalu klik Jalankan QA.")
