"""Loads environment settings and the form_config.json mapping."""
import json
import os
from pathlib import Path
from dotenv import load_dotenv

ROOT = Path(__file__).resolve().parent.parent
load_dotenv(ROOT / ".env")

DOC_INTEL_ENDPOINT = os.environ.get("DOC_INTEL_ENDPOINT", "")
DOC_INTEL_KEY = os.environ.get("DOC_INTEL_KEY", "")
REVIEW_CONFIDENCE_THRESHOLD = float(os.environ.get("REVIEW_CONFIDENCE_THRESHOLD", "0.85"))

with open(ROOT / "form_config.json", encoding="utf-8") as f:
    FORM_CONFIG = json.load(f)


def sheet_config_for(form_type: str, sheet_name: str) -> dict:
    return next(s for s in FORM_CONFIG[form_type]["sheets"] if s["sheet_name"] == sheet_name)


def model_id_for(form_type: str, sheet_name: str) -> str:
    """Each sheet has a distinct layout, so it needs its own trained model."""
    env_var = sheet_config_for(form_type, sheet_name)["model_id_env"]
    model_id = os.environ.get(env_var)
    if not model_id:
        raise RuntimeError(f"Set {env_var} in .env once the '{sheet_name}' model is trained.")
    return model_id


def master_workbook_path(form_type: str) -> Path:
    return ROOT / FORM_CONFIG[form_type]["master_workbook"]
