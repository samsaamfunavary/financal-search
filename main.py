"""
Single entry point serving BOTH extraction pipelines under one Swagger page.

    uvicorn main:app --reload --port 8001

    /docs                    interactive Swagger UI for both versions
    POST /v1/process_report  original pipeline  (financal_search.py)
    POST /v2/process_report  improved pipeline  (financial_serach_update_extraction.py)

Neither pipeline module is modified; this file only exposes them. Each still
defines its own `app`, which is simply unused here.
"""

from typing import Optional

from fastapi import FastAPI, Query

# Both modules define financial_agent(), so import them under distinct names.
from financal_search import financial_agent as run_original
from financial_serach_update_extraction import financial_agent as run_improved

tags_metadata = [
    {
        "name": "v1 - original",
        "description": (
            "v1 pipeline."
        ),
    },
    {
        "name": "v2 - improved",
        "description": (
            "The improved v2 pipeline."
        ),
    },
    {"name": "meta", "description": "Service information."},
]

app = FastAPI(
    title="Financial Report Extraction API",
    version="2.0.0",
    description=(
        "Extracts financial statements from company annual report PDFs.\n\n"
        "Two pipelines are available so their output can be compared on the "
        "same document. **v2** is the recommended one; **v1** is kept for "
        "reference.\n\n"
        "Provide `manual_url` whenever you can - automatic search sometimes "
        "returns the wrong company's report."
    ),
    openapi_tags=tags_metadata,
)


@app.get("/", tags=["meta"])
def read_root():
    return {
        "service": "Financial Report Extraction API",
        "docs": "/docs",
        "endpoints": {
            "v1 (original)": "POST /v1/process_report",
            "v2 (improved, recommended)": "POST /v2/process_report",
        },
    }


@app.post("/v1/process_report", tags=["v1 - original"], summary="Extract using the original pipeline")
async def process_report_v1(
    company: str = Query(..., description="Company name, e.g. 'Sigma Healthcare'"),
    year: str = Query(..., description="Reporting year, e.g. '2024'"),
    manual_url: Optional[str] = Query(
        None, description="Direct PDF link. Strongly recommended - skips web search."
    ),
):
    """
    Original pipeline: table of contents navigation, screenshot-only extraction.

    Returns the four primary statements plus any other statement types the
    model recognises. Requires the PDF to have a table of contents.
    """
    return await run_original(company, year, manual_url)


@app.post("/v2/process_report", tags=["v2 - improved"], summary="Extract using the improved pipeline")
async def process_report_v2(
    company: str = Query(..., description="Company name, e.g. 'Sigma Healthcare'"),
    year: str = Query(..., description="Reporting year, e.g. '2024'"),
    manual_url: Optional[str] = Query(
        None, description="Direct PDF link. Strongly recommended - skips web search."
    ),
):
    """
    Improved pipeline: table of contents with a heading-based fallback,
    screenshot + markdown extraction, nested rows, and arithmetic validation.

    The response carries a `_meta` block recording which pages were read, how
    they were found, and any validation warnings.
    """
    return await run_improved(company, year, manual_url)
