"""
DRHP-to-Deck Agent — FastAPI Application.

Endpoints:
  POST /api/upload        Upload a DRHP PDF and start extraction
  GET  /api/status/{id}   Check extraction progress
  GET  /api/data/{id}     Retrieve extracted data
  PUT  /api/data/{id}     Edit a data point (analyst review)
  GET  /api/export/pptx/{id}  Download PowerPoint deck
  GET  /api/export/xlsx/{id}  Download Excel databook
  GET  /api/demo          Load demo dataset + generate deck
"""

from __future__ import annotations
import json
import uuid
import asyncio
import logging
from pathlib import Path

from fastapi import FastAPI, UploadFile, File, HTTPException, BackgroundTasks
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse

from app.config import UPLOAD_DIR, EXPORT_DIR, DATA_DIR
from app.extract.schemas import DRHPExtraction
from app.extract.gemini_extractor import load_demo_data, extract_full_drhp
from app.ingest.pdf_mapper import map_drhp, detect_company_name as _shared_detect_company_name
from app.verify.checks import verify_extraction
from app.analyse.metrics import compute_metrics, generate_headlines
from app.render.deck_builder import build_deck
from app.render.excel_export import export_databook

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = FastAPI(
    title="DRHP-to-Deck Agent",
    description="Reads a DRHP PDF and generates an editable PowerPoint deck.",
    version="0.1.0",
)

# CORS — allow the React frontend
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# In-memory job store (swap for Redis/DB in production)
jobs: dict[str, dict] = {}


# ---------------------------------------------------------------------------
# Demo endpoint — no PDF needed
# ---------------------------------------------------------------------------

@app.get("/api/demo")
async def demo():
    """Load illustrative Anmol Industries data and generate outputs."""
    job_id = "demo"
    extraction = load_demo_data()

    # Generate deck
    pptx_path = EXPORT_DIR / f"{job_id}_deck.pptx"
    build_deck(extraction, pptx_path)

    # Generate Excel
    xlsx_path = EXPORT_DIR / f"{job_id}_databook.xlsx"
    export_databook(extraction, xlsx_path)

    # Compute metrics
    metrics = compute_metrics(extraction)
    headlines = generate_headlines(extraction, metrics)

    jobs[job_id] = {
        "status": "done",
        "extraction": extraction.model_dump(),
        "metrics": metrics,
        "headlines": headlines,
        "pptx_path": str(pptx_path),
        "xlsx_path": str(xlsx_path),
    }

    return {
        "job_id": job_id,
        "status": "done",
        "company": extraction.company_name,
        "is_demo": True,
        "slides_count": 14,
        "metrics": metrics,
        "headlines": headlines,
        "verification": extraction.verification_summary,
    }


# ---------------------------------------------------------------------------
# Helper: detect company name & date from PDF cover
# ---------------------------------------------------------------------------

def _detect_company_name(mapper, drhp_map) -> str:
    """Try to extract company name from the cover pages of the DRHP."""
    return _shared_detect_company_name(mapper, drhp_map)


def _detect_drhp_date(mapper) -> str:
    """Try to extract the DRHP filing date from cover page."""
    import re
    for page_idx in range(min(3, mapper.doc.page_count)):
        text = mapper.doc[page_idx].get_text()
        # Look for "Dated: Month Day, Year" or "September 25, 2026"
        match = re.search(
            r'(?:Dated|dated)[:\s]*(\w+\s+\d{1,2},?\s+\d{4})', text
        )
        if match:
            return match.group(1).strip()
        # Also try "DD Month YYYY" pattern
        match = re.search(
            r'(\d{1,2}\s+(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{4})', text
        )
        if match:
            return match.group(1).strip()
    return ""


# ---------------------------------------------------------------------------
# Upload + extraction pipeline
# ---------------------------------------------------------------------------

async def _run_pipeline(job_id: str, pdf_path: Path):
    """Background task: run the full extraction pipeline."""
    try:
        jobs[job_id]["status"] = "mapping"

        # Stage 1: Map the PDF
        mapper, drhp_map = map_drhp(pdf_path)
        jobs[job_id]["status"] = "extracting"

        # Extract section texts
        section_texts = {}
        for section_name in ["INDUSTRY OVERVIEW", "OUR BUSINESS", "RISK FACTORS",
                             "BASIS FOR OFFER PRICE"]:
            text = mapper.get_section_text(section_name, drhp_map)
            if text:
                section_texts[section_name] = text

        # Also get financials
        for key in drhp_map.sections:
            if "FINANCIAL" in key:
                text = mapper.get_section_text(key, drhp_map)
                if text:
                    section_texts[key] = text
                break

        # Stage 2: Extract with Gemini
        extraction = await extract_full_drhp(section_texts)
        # Set metadata dynamically from extraction + PDF
        import re as _re
        cover_name = _detect_company_name(mapper, drhp_map)
        biz_name = " ".join((extraction.business.company_name or "").split())
        if (
            biz_name
            and cover_name != "Company Name"
            and not _re.search(r"\b(?:limited|ltd\.?)$", biz_name, _re.I)
            and cover_name.lower().startswith(biz_name.split()[0].lower())
            and _re.search(r"\b(?:limited|ltd\.?)$", cover_name, _re.I)
        ):
            extraction.company_name = cover_name
        else:
            extraction.company_name = biz_name or cover_name
        extraction.drhp_date = _detect_drhp_date(mapper) or "Date not detected"
        extraction.total_pages = drhp_map.total_pages
        extraction.page_offset = drhp_map.page_offset

        # Stage 3: Verify
        jobs[job_id]["status"] = "verifying"
        extraction = verify_extraction(extraction, mapper)

        # Stage 4+5: Analyse + Generate
        jobs[job_id]["status"] = "generating"
        metrics = compute_metrics(extraction)
        headlines = generate_headlines(extraction, metrics)

        pptx_path = EXPORT_DIR / f"{job_id}_deck.pptx"
        build_deck(extraction, pptx_path)

        xlsx_path = EXPORT_DIR / f"{job_id}_databook.xlsx"
        export_databook(extraction, xlsx_path)

        mapper.close()

        jobs[job_id].update({
            "status": "done",
            "extraction": extraction.model_dump(),
            "metrics": metrics,
            "headlines": headlines,
            "pptx_path": str(pptx_path),
            "xlsx_path": str(xlsx_path),
        })

    except Exception as e:
        logger.exception("Pipeline failed for job %s", job_id)
        jobs[job_id]["status"] = "error"
        jobs[job_id]["error"] = str(e)


@app.post("/api/upload")
async def upload_drhp(background_tasks: BackgroundTasks, file: UploadFile = File(...)):
    """Upload a DRHP PDF and start extraction."""
    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(400, "Only PDF files are accepted.")

    job_id = str(uuid.uuid4())[:8]
    pdf_path = UPLOAD_DIR / f"{job_id}.pdf"

    # Save uploaded file
    content = await file.read()
    pdf_path.write_bytes(content)

    jobs[job_id] = {"status": "uploaded", "filename": file.filename}

    # Start pipeline in background
    background_tasks.add_task(_run_pipeline, job_id, pdf_path)

    return {"job_id": job_id, "status": "uploaded", "message": "Extraction started."}


@app.get("/api/status/{job_id}")
async def get_status(job_id: str):
    """Check extraction progress."""
    if job_id not in jobs:
        raise HTTPException(404, "Job not found.")
    return {
        "job_id": job_id,
        "status": jobs[job_id]["status"],
        "error": jobs[job_id].get("error"),
    }


@app.get("/api/data/{job_id}")
async def get_data(job_id: str):
    """Retrieve extracted data for analyst review."""
    if job_id not in jobs:
        raise HTTPException(404, "Job not found.")
    if jobs[job_id]["status"] != "done":
        raise HTTPException(409, f"Job is still {jobs[job_id]['status']}. Try again later.")

    return {
        "job_id": job_id,
        "extraction": jobs[job_id]["extraction"],
        "metrics": jobs[job_id].get("metrics"),
        "headlines": jobs[job_id].get("headlines"),
    }


@app.put("/api/data/{job_id}")
async def update_data(job_id: str, updates: dict):
    """
    Edit extracted data points (analyst review).
    Accepts a dict of JSON Pointer-like paths to update.
    Example: {"financials.years.0.revenue.value": 1500.0}
    """
    if job_id not in jobs:
        raise HTTPException(404, "Job not found.")
    if jobs[job_id]["status"] != "done":
        raise HTTPException(409, "Job not done yet.")

    extraction_dict = jobs[job_id]["extraction"]

    for path, new_value in updates.items():
        keys = path.split(".")
        obj = extraction_dict
        for key in keys[:-1]:
            if key.isdigit():
                obj = obj[int(key)]
            else:
                obj = obj[key]
        final_key = keys[-1]
        if final_key.isdigit():
            obj[int(final_key)] = new_value
        else:
            obj[final_key] = new_value

    # Regenerate outputs with updated data
    extraction = DRHPExtraction(**extraction_dict)
    metrics = compute_metrics(extraction)
    headlines = generate_headlines(extraction, metrics)

    pptx_path = EXPORT_DIR / f"{job_id}_deck.pptx"
    build_deck(extraction, pptx_path)

    xlsx_path = EXPORT_DIR / f"{job_id}_databook.xlsx"
    export_databook(extraction, xlsx_path)

    jobs[job_id].update({
        "extraction": extraction.model_dump(),
        "metrics": metrics,
        "headlines": headlines,
    })

    return {"status": "updated", "message": "Data updated and outputs regenerated."}


@app.get("/api/export/pptx/{job_id}")
async def export_pptx(job_id: str):
    """Download the generated PowerPoint deck."""
    if job_id not in jobs:
        raise HTTPException(404, "Job not found.")
    if jobs[job_id]["status"] != "done":
        raise HTTPException(409, "Job not done yet.")

    pptx_path = jobs[job_id].get("pptx_path")
    if not pptx_path or not Path(pptx_path).exists():
        raise HTTPException(500, "PPTX file not found. Try regenerating.")

    company = jobs[job_id]["extraction"].get("company_name", "DRHP")
    filename = f"{company}_Deck.pptx"
    return FileResponse(pptx_path, filename=filename, media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation")


@app.get("/api/export/xlsx/{job_id}")
async def export_xlsx(job_id: str):
    """Download the Excel databook."""
    if job_id not in jobs:
        raise HTTPException(404, "Job not found.")
    if jobs[job_id]["status"] != "done":
        raise HTTPException(409, "Job not done yet.")

    xlsx_path = jobs[job_id].get("xlsx_path")
    if not xlsx_path or not Path(xlsx_path).exists():
        raise HTTPException(500, "Excel file not found.")

    company = jobs[job_id]["extraction"].get("company_name", "DRHP")
    filename = f"{company}_Databook.xlsx"
    return FileResponse(xlsx_path, filename=filename, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---------------------------------------------------------------------------
# Health check
# ---------------------------------------------------------------------------

@app.get("/")
async def root():
    return {
        "app": "DRHP-to-Deck Agent",
        "version": "0.1.0",
        "endpoints": [
            "GET  /api/demo",
            "POST /api/upload",
            "GET  /api/status/{job_id}",
            "GET  /api/data/{job_id}",
            "PUT  /api/data/{job_id}",
            "GET  /api/export/pptx/{job_id}",
            "GET  /api/export/xlsx/{job_id}",
        ]
    }
