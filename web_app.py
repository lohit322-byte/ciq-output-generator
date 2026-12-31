"""Browser interface for the CIQ workbook generator."""

from pathlib import Path
from tempfile import TemporaryDirectory

import streamlit as st

from ciq_core import generate, output_circle_prefix, read_csv


st.set_page_config(page_title="CIQ Output Generator", page_icon="📊")
st.title("CIQ Output Generator")
st.write("Upload the four input files to generate and download a CIQ workbook.")
st.info("Files are processed for this session and are not added to the GitHub repository.")

uploads = {
    "CSV input": st.file_uploader("CSV input", type=["csv"]),
    "E2E Summary": st.file_uploader("E2E Summary", type=["xlsb", "xlsx"]),
    "RF+2G master": st.file_uploader("RF+2G master", type=["xlsx"]),
    "Output template": st.file_uploader("Output template", type=["xlsx"]),
}

if st.button("Generate CIQ workbook", type="primary", disabled=not all(uploads.values())):
    try:
        with TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            paths = {}
            for label, upload in uploads.items():
                suffix = Path(upload.name).suffix.lower()
                path = root / f"{label.replace(' ', '_')}{suffix}"
                path.write_bytes(upload.getvalue())
                paths[label] = path
            rows = read_csv(paths["CSV input"])
            output = root / f"{output_circle_prefix(rows)}_CIQ_Output.xlsx"
            with st.status("Generating workbook...", expanded=True) as status:
                count, problems = generate(
                    paths["CSV input"], paths["E2E Summary"],
                    paths["RF+2G master"], paths["Output template"], output,
                    progress=lambda message: st.write(message),
                )
                status.update(label="Workbook generated", state="complete")
            st.success(f"Processed {count} site(s).")
            if problems:
                st.warning("Some data was skipped:\n\n" + "\n".join(f"- {item}" for item in problems))
            st.download_button(
                "Download CIQ workbook", output.read_bytes(), file_name=output.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
    except Exception as exc:
        st.error(f"Generation failed: {exc}")
