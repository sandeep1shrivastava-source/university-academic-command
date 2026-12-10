from fastapi import FastAPI, UploadFile, File, Form
from pydantic import BaseModel
from core.logic import (
    extract_from_bytes_and_name,
    run_calendar_extraction,
    parse_outcome_date_and_variance,
    fetch_public_google_sheet_or_doc,
)

app = FastAPI(title="Academic Command Python Computation Service", version="1.0.0")


class HodOutcomeRequest(BaseModel):
    outcome_text: str
    planned_end_date: str


@app.get("/health")
def health_check():
    return {"status": "healthy", "service": "python-computation-engine"}


@app.post("/api/v1/extract-calendar")
async def extract_calendar_v1(
    file: UploadFile = File(None),
    raw_text: str = Form(""),
    gdrive_url: str = Form(""),
    university: str = Form(""),
    admission_batch: str = Form("July 2026"),
    semester: str = Form("Sem 1"),
):
    file_text = ""
    source_label = "Manual Calendar Text"

    if file is not None:
        raw_bytes = await file.read()
        file_text = extract_from_bytes_and_name(file.filename, raw_bytes)
        source_label = file.filename
    elif gdrive_url.strip():
        ok_drive, fetched = fetch_public_google_sheet_or_doc(gdrive_url)
        if ok_drive:
            file_text = fetched
        source_label = gdrive_url

    combined = "\n".join([t for t in [file_text, raw_text] if t.strip()])
    meta = {
        "university": university,
        "admissionBatch": admission_batch,
        "semester": semester,
        "auto_detect_program": True,
    }
    milestones = run_calendar_extraction(combined, meta, source_label)
    return {"count": len(milestones), "milestones": milestones}


@app.post("/api/v1/evaluate-hod-outcome")
def evaluate_hod_outcome_v1(payload: HodOutcomeRequest):
    result = parse_outcome_date_and_variance(payload.outcome_text, payload.planned_end_date)
    return result or {
        "formattedDate": "Unparsed",
        "timeliness": "On Time",
        "varianceLabel": "Manual verification required",
    }