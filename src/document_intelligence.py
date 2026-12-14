"""Calls the trained Azure Document Intelligence custom model and returns field values + confidence."""
from dataclasses import dataclass

from azure.ai.documentintelligence import DocumentIntelligenceClient
from azure.core.credentials import AzureKeyCredential

from . import config


@dataclass
class ExtractedField:
    name: str
    value: str
    confidence: float


@dataclass
class AnalysisResult:
    rows: list[dict[str, ExtractedField]]
    remarks: ExtractedField | None = None


def _to_extracted(name: str, field: dict) -> ExtractedField:
    value = field.get("content") or field.get("valueString") or field.get("valueNumber")
    confidence = field.get("confidence") or 0.0
    return ExtractedField(name=name, value=str(value) if value is not None else "", confidence=confidence)


def analyze_document(form_type: str, sheet_name: str, file_bytes: bytes) -> AnalysisResult:
    """Runs the custom model trained for this specific sheet's layout against a scanned page.

    Returns a list of rows (one per day-of-month found on the page), each row being a dict of
    field name -> ExtractedField. Sheets modeled as a dynamic table (e.g. CTST12/CTST34, which
    have one row per day on a single page) return multiple rows; a sheet modeled with only
    scalar fields returns a single row.
    """
    client = DocumentIntelligenceClient(
        endpoint=config.DOC_INTEL_ENDPOINT,
        credential=AzureKeyCredential(config.DOC_INTEL_KEY),
    )
    model_id = config.model_id_for(form_type, sheet_name)

    poller = client.begin_analyze_document(model_id, body=file_bytes)
    result = poller.result()

    if not result.documents:
        return AnalysisResult(rows=[])

    fields = result.documents[0].fields or {}

    remarks = None
    for name, field in fields.items():
        if name.casefold() == "remarks":
            remarks = _to_extracted(name, field)

    table_rows = None
    for field in fields.values():
        if field.get("valueArray") is not None:
            table_rows = field.get("valueArray")
            break

    if table_rows is not None:
        rows = [
            {name: _to_extracted(name, col_field) for name, col_field in (row.get("valueObject") or {}).items()}
            for row in table_rows
        ]
        return AnalysisResult(rows=rows, remarks=remarks)

    return AnalysisResult(
        rows=[{name: _to_extracted(name, field) for name, field in fields.items() if name.casefold() != "remarks"}],
        remarks=remarks,
    )
