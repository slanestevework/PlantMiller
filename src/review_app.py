"""Streamlit review app: upload a scanned page, run Document Intelligence, then let the
operator correct any low-confidence handwriting reads before committing to the master workbook.

Run with: streamlit run src/review_app.py
"""
from io import BytesIO
from pathlib import Path
import sys

import pandas as pd
import streamlit as st
from pdf2image import convert_from_bytes

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from src import config, document_intelligence, excel_writer

st.set_page_config(page_title="Plant Log Review", layout="wide")
st.title("Handwritten Form Review")

form_type = st.selectbox("Form type", options=list(config.FORM_CONFIG.keys()))
sheet_names = [s["sheet_name"] for s in config.FORM_CONFIG[form_type]["sheets"]]
sheet_name = st.selectbox("Target sheet", options=sheet_names)

uploaded = st.file_uploader("Upload scanned page (PDF or image)", type=["pdf", "png", "jpg", "jpeg"])

if uploaded is not None:
    file_bytes = uploaded.read()

    if uploaded.type == "application/pdf":
        page_images = convert_from_bytes(file_bytes)
        preview_image = page_images[0]
    else:
        from PIL import Image
        preview_image = Image.open(BytesIO(file_bytes))

    st.image(preview_image, caption=uploaded.name, width="stretch")

    if "rows" not in st.session_state or st.session_state.get("uploaded_name") != uploaded.name:
        with st.spinner("Running OCR..."):
            analysis = document_intelligence.analyze_document(form_type, sheet_name, file_bytes)
            st.session_state.rows = analysis.rows
            st.session_state.remarks = analysis.remarks
            st.session_state.uploaded_name = uploaded.name

    rows = st.session_state.rows
    if not rows:
        st.warning("No data extracted from this document.")
    else:
        st.subheader(f"Extracted rows ({len(rows)})")

        configured_fields = list(config.sheet_config_for(form_type, sheet_name).get("column_overrides", {}).keys())
        normalized_names = {config_name.casefold().replace("_", ""): config_name for config_name in configured_fields}

        def _display_name(name):
            return normalized_names.get(name.casefold().replace("_", ""), name)

        display_rows = [{_display_name(name): field for name, field in row.items()} for row in rows]
        columns = configured_fields + [
            name for row in display_rows for name in row if name not in configured_fields
        ]
        columns = list(dict.fromkeys(columns))

        def _review_prefix(confidence):
            if confidence < 0.5:
                return "[VERY LOW] "
            if confidence < config.REVIEW_CONFIDENCE_THRESHOLD:
                return "[LOW] "
            return ""

        df = pd.DataFrame(
            [
                {
                    name: _review_prefix(row.get(name).confidence if row.get(name) else 1.0)
                    + str(row.get(name).value if row.get(name) and row.get(name).value is not None else "")
                    for name in columns
                }
                for row in display_rows
            ],
            columns=columns,
        )

        st.caption("Edit values directly. [LOW] and [VERY LOW] mark cells below the confidence threshold.")
        edited_df = st.data_editor(df, num_rows="fixed", width="stretch")

        remarks_field = st.session_state.get("remarks")
        remarks_value = st.text_area(
            "Remarks",
            value=remarks_field.value if remarks_field else "",
            help="Page-level handwritten notes captured from the bottom of the scan.",
        )

        if st.button("Commit to Excel", type="primary"):
            try:
                edited_rows = edited_df.astype(str).map(
                    lambda value: value.removeprefix("[VERY LOW] ").removeprefix("[LOW] ")
                ).to_dict(orient="records")
                workbook_bytes, written_rows = excel_writer.build_export(
                    form_type, sheet_name, edited_rows, remarks_value
                )
                st.success(f"Written to '{sheet_name}', rows {written_rows}.")
                workbook_path = config.master_workbook_path(form_type)
                st.download_button(
                    "Download updated workbook",
                    data=workbook_bytes,
                    file_name=workbook_path.name,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            except ValueError as e:
                st.warning(str(e))
            except Exception as e:
                st.error(f"Failed to write: {e}")
