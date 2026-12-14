# PlantMiller — Handwritten Form Digitization

Scans handwritten "Water Treatment Plant" and "Condenser Tower" log pages, extracts field
values with Azure AI Document Intelligence, and writes them into the master Excel workbooks
after a quick human review of low-confidence handwriting reads.

## Why Document Intelligence, not Custom Vision

Custom Vision is an image classifier/object detector, not an OCR/handwriting extraction
service. Azure AI Document Intelligence (formerly Form Recognizer) is purpose-built for
extracting labeled fields and tables from fixed-layout forms, including handwritten text,
and its custom neural model can be trained on your specific form + handwriting with a
handful of labeled samples.

## One-time setup

1. **Rotate any key that has been shared/pasted anywhere outside a secrets store.**
   Never commit real keys — `.env` is git-ignored.
2. Copy `.env.example` to `.env` and fill in your Document Intelligence endpoint/key.
3. `python -m venv .venv && .venv\Scripts\activate`
4. `pip install -r requirements.txt`
5. Install [Poppler](https://github.com/oschwartz10612/poppler-windows/releases) and add its
   `bin` folder to PATH (required by `pdf2image` for PDF uploads).
6. Convert your `.xls` Cooling Towers master to `.xlsx` (openpyxl only writes `.xlsx`) and
   place both master workbooks in `data/master/`.
7. Run `python -m src.inspect_workbook "data/master/<file>.xlsx"` for each master workbook
   and use the printed sheet names / header rows to correct `form_config.json`
   (`sheet_name`, `header_rows`, `date_field`) so they match reality — the values currently
   in that file are placeholders based on the sample images.

## Training the two custom models (one-time, per form type)

1. Go to [Document Intelligence Studio](https://documentintelligence.ai.azure.com/), connect
   your resource, and create a **Custom extraction model**.
2. Upload 5–15 representative scanned pages per form type.
3. Label each handwritten cell with a field name — **name each field to exactly match the
   corresponding Excel header text** (normalized: case/spacing/punctuation-insensitive), so
   `excel_writer.py` can map it automatically.
4. Train, review scores, and copy the resulting model ID into `.env`
   (`DOC_INTEL_MODEL_WATER_TREATMENT`, `DOC_INTEL_MODEL_CONDENSER_TOWER`).
5. Re-train periodically as you add more labeled samples/corrections.

## Day-to-day use

```
streamlit run src/review_app.py
```

1. Pick form type + target sheet + date, upload the scanned page.
2. Review extracted fields — anything below the confidence threshold is flagged (⚠️).
3. Correct any values, then click **Commit to Excel** to prepare a fresh workbook export.
   The selected sheet is cleared back to its headers and date rows before the reviewed
   values are written, so the master workbook remains unchanged between downloads.

## Project layout

```
form_config.json        Sheet/column/date mapping per form type (verify against real files)
src/config.py            Loads .env + form_config.json
src/document_intelligence.py  Calls the trained custom model
src/excel_writer.py       Maps extracted fields into the master workbook by header + date
src/inspect_workbook.py   Dumps sheet names/headers to help fix form_config.json
src/review_app.py         Streamlit review/correction UI
data/master/              Master .xlsx workbooks (git-ignored)
```
