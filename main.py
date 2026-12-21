"""
main.py - FastAPI Application for VMS Submissions Cleaner
=========================================================
Provides REST API endpoints for uploading, cleaning, and downloading
VMS Excel workbooks under strict write whitelist rules.
"""

import os
import json
import uuid
from typing import Optional, Dict, Any
from pathlib import Path

from fastapi import FastAPI, File, UploadFile, Form, HTTPException, BackgroundTasks
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse, Response, JSONResponse

from cleaner_engine import process_vms_workbook, normalize_name

BASE_DIR = Path(__file__).resolve().parent
MAPPINGS_FILE = BASE_DIR / "mappings.json"
TEMP_STORAGE_DIR = BASE_DIR / "processed_downloads"
TEMP_STORAGE_DIR.mkdir(exist_ok=True)

app = FastAPI(
    title="VMS Submissions Data Cleanser API",
    description="Automated cleaning and normalization for VMS employee submissions with strict write whitelist.",
    version="1.0.0"
)

# Enable CORS for flexible usage
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# In-memory session download cache
DOWNLOAD_CACHE: Dict[str, Dict[str, Any]] = {}


def load_persistent_mappings() -> Dict[str, Any]:
    if MAPPINGS_FILE.exists():
        try:
            with open(MAPPINGS_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {
        "marketers": [
            {"name": "Fenil Dave", "email": "fenil.dave@technmanconsulting.com"},
            {"name": "Urvashi", "email": "urvashi@technmanconsulting.com"}
        ],
        "consultants": [
            {"name": "Khushbu Patel", "email": "khushbu.patel@technmanconsulting.com"}
        ]
    }


def save_persistent_mappings(data: Dict[str, Any]):
    with open(MAPPINGS_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2)


@app.get("/api/sample")
def download_sample_file():
    """Download a sample VMS Submissions Excel file for testing."""
    sample_path = BASE_DIR / "sample_vms_submissions.xlsx"
    if not sample_path.exists():
        raise HTTPException(status_code=404, detail="Sample file not found. Run generate_sample.py first.")
    return FileResponse(
        path=str(sample_path),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=sample_vms_submissions.xlsx"}
    )


@app.get("/api/health")
def health_check():
    return {"status": "ok", "service": "vms-cleaner-fastapi"}


@app.get("/api/mappings")
def get_mappings():
    return load_persistent_mappings()


@app.post("/api/mappings")
def update_mappings(payload: Dict[str, Any]):
    if "marketers" not in payload or "consultants" not in payload:
        raise HTTPException(status_code=400, detail="Payload must contain 'marketers' and 'consultants' lists.")
    save_persistent_mappings(payload)
    return {"status": "success", "message": "Mappings saved successfully."}


@app.post("/api/clean")
async def clean_submissions_file(
    file: UploadFile = File(...),
    mappings_json: Optional[str] = Form(None),
    sheet_name: Optional[str] = Form(None)
):
    """
    Upload an Excel file (.xlsx) and clean strictly the 4 allowed columns:
    1. Marketer Email
    2. Consultant Email
    3. Employer (Technman)
    4. Rate (Numeric Integer)
    """
    if not file.filename.lower().endswith((".xlsx", ".xls")):
        raise HTTPException(status_code=400, detail="Uploaded file must be an Excel workbook (.xlsx or .xls).")

    file_bytes = await file.read()
    if not file_bytes:
        raise HTTPException(status_code=400, detail="Uploaded file is empty.")

    # Parse mappings
    if mappings_json:
        try:
            mapping_data = json.loads(mappings_json)
        except Exception as e:
            raise HTTPException(status_code=400, detail=f"Invalid mappings JSON: {str(e)}")
    else:
        mapping_data = load_persistent_mappings()

    marketer_map = {item["name"]: item["email"] for item in mapping_data.get("marketers", [])}
    consultant_map = {item["name"]: item["email"] for item in mapping_data.get("consultants", [])}

    try:
        cleaned_bytes, audit = process_vms_workbook(
            file_bytes=file_bytes,
            marketer_map=marketer_map,
            consultant_map=consultant_map,
            sheet_name=sheet_name
        )
    except ValueError as ve:
        raise HTTPException(status_code=422, detail=str(ve))
    except (PermissionError, RuntimeError) as pe:
        raise HTTPException(status_code=403, detail=f"Security Whitelist Violation: {str(pe)}")
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to process workbook: {str(e)}")

    task_id = str(uuid.uuid4())
    original_stem = Path(file.filename).stem
    cleaned_filename = f"{original_stem}_cleaned.xlsx"

    # Store for download
    DOWNLOAD_CACHE[task_id] = {
        "bytes": cleaned_bytes,
        "filename": cleaned_filename
    }

    return {
        "status": "success",
        "task_id": task_id,
        "filename": cleaned_filename,
        "download_url": f"/api/download/{task_id}/{cleaned_filename}",
        "audit": audit
    }


@app.get("/api/download/{task_id}/{filename}")
def download_cleaned_file(task_id: str, filename: str):
    """Download endpoint — filename is embedded in the URL path so browsers save it correctly."""
    if task_id not in DOWNLOAD_CACHE:
        raise HTTPException(status_code=404, detail="Requested download expired or not found.")

    item = DOWNLOAD_CACHE[task_id]
    safe_name = item["filename"]  # always use server-verified name
    return Response(
        content=item["bytes"],
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f'attachment; filename="{safe_name}"',
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        }
    )


# Serve Static frontend files
@app.get("/")
def read_root():
    return FileResponse(BASE_DIR / "index.html")

app.mount("/", StaticFiles(directory=BASE_DIR, html=True), name="static")


if __name__ == "__main__":
    import uvicorn
    print("Starting FastAPI Server at http://127.0.0.1:8000 ...")
    uvicorn.run("main:app", host="127.0.0.1", port=8000, reload=True)
