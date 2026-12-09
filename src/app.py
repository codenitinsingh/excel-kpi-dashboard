"""FastAPI backend for Excel-to-KPI Dashboard SaaS, XLSM/VBA export, and WhatsApp bot."""

import json
import os
import re
from pathlib import Path
from typing import Annotated, Any, Optional

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles

from src.excel_exporter import export_dashboard_workbook
from src.kpi_engine import (
    DatasetError,
    analyze_dataset,
    decode_share_token,
    encode_share_token,
)
from src.whatsapp_webhook import format_whatsapp_summary
from src.whatsapp_webhook import router as whatsapp_router

PROJECT_ROOT = Path(__file__).resolve().parent.parent
PUBLIC_DIR = Path(__file__).resolve().parent / "public"
ADDIN_PATH = PROJECT_ROOT / "addin" / "KPI_Builder.xlam"
MACRO_TEMPLATE_PATH = PROJECT_ROOT / "templates" / "kpi_macro_template.xlsm"
MAX_UPLOAD_MB = int(os.environ.get("MAX_UPLOAD_MB", "25"))

SAMPLE_CSV_DATA = b"""Date,Region,Category,Product,Revenue,Units_Sold,Cost
2026-01-05,North,Cloud SaaS,Analytics Pro,$14500,29,4200
2026-01-12,West,Automation,Workflow Bot,$9800,18,3100
2026-01-22,South,Cloud SaaS,Analytics Pro,$16200,32,4800
,,,,,,
2026-02-04,East,Advisory,KPI Audit,$7400,12,2100
2026-02-14,North,Automation,Workflow Bot,$18900,35,5400
2026-02-21,West,Cloud SaaS,Data Sync,$12300,24,3900
2026-03-03,South,Automation,Workflow Bot,$21400,40,6100
2026-03-15,North,Cloud SaaS,Analytics Pro,$24600,46,6900
2026-03-26,East,Advisory,KPI Audit,$11200,19,3200
Total,,,,"$136,300",255,39700
"""


def _safe_stem(filename: Optional[str]) -> str:
    stem = Path(filename or "KPI_Report").stem
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", stem).strip("._-")
    return cleaned or "KPI_Report"


async def _read_upload_bounded(file: UploadFile) -> bytes:
    max_bytes = MAX_UPLOAD_MB * 1024 * 1024
    chunks: list[bytes] = []
    total = 0
    while True:
        chunk = await file.read(1024 * 1024)
        if not chunk:
            break
        total += len(chunk)
        if total > max_bytes:
            raise HTTPException(
                status_code=413,
                detail=f"Uploaded file exceeds the {MAX_UPLOAD_MB} MB limit.",
            )
        chunks.append(chunk)
    return b"".join(chunks)


app = FastAPI(
    title="Excel-to-KPI Dashboard Automation & WhatsApp SaaS",
    version="1.0.0",
    description=(
        "Convert raw Excel/CSV files into editable KPI dashboards, "
        "VBA .xlsm/.xlam workbooks, and WhatsApp reports."
    ),
)

app.mount("/static", StaticFiles(directory=str(PUBLIC_DIR)), name="static")
app.include_router(whatsapp_router)


@app.get("/", include_in_schema=False)
async def serve_index() -> FileResponse:
    """Serve the interactive single-page KPI dashboard builder."""
    return FileResponse(PUBLIC_DIR / "index.html")


@app.get("/health")
async def health_check() -> JSONResponse:
    """Health check reporting runtime readiness for Vercel & CI."""
    return JSONResponse(
        {
            "status": "ok",
            "service": "excel-kpi-dashboard",
            "version": app.version,
            "vbaTemplateReady": MACRO_TEMPLATE_PATH.exists(),
            "addinReady": ADDIN_PATH.exists(),
        }
    )


@app.post("/api/analyze")
async def analyze_endpoint(
    file: Annotated[UploadFile, File(...)],
    sheet_name: Annotated[Optional[str], Form()] = None,
) -> JSONResponse:
    """Parse, clean, auto-detect schema, and return interactive KPI analytics."""
    try:
        raw_bytes = await _read_upload_bounded(file)
        _table, analysis = analyze_dataset(
            raw_bytes,
            filename=file.filename or "dataset.xlsx",
            sheet_name=sheet_name or None,
        )
        analysis["shareToken"] = encode_share_token(analysis)
        return JSONResponse(analysis)
    except DatasetError as exc:
        raise HTTPException(status_code=exc.status_code, detail=exc.message) from exc
    finally:
        await file.close()


@app.get("/api/sample")
async def sample_dataset_endpoint() -> JSONResponse:
    """Return instant sample KPI analysis for 1-click demo exploration."""
    _table, analysis = analyze_dataset(SAMPLE_CSV_DATA, filename="Q1_2026_SaaS_Sales.csv")
    analysis["shareToken"] = encode_share_token(analysis)
    analysis["isSample"] = True
    return JSONResponse(analysis)


@app.get("/api/share/{token}")
async def decode_shared_dashboard(token: str) -> JSONResponse:
    """Decode a stateless shared KPI snapshot URL token."""
    try:
        snapshot = decode_share_token(token)
        snapshot["shareToken"] = token
        snapshot["isSharedSnapshot"] = True
        return JSONResponse(snapshot)
    except Exception as exc:
        raise HTTPException(status_code=400, detail="Invalid or corrupted share link.") from exc


@app.get("/api/sample/export")
async def export_sample_workbook_get(export_format: str = "xlsm") -> Response:
    """Direct GET download link for the sample KPI workbook (.xlsm or .xlsx)."""
    table, analysis = analyze_dataset(SAMPLE_CSV_DATA, filename="Q1_2026_SaaS_Sales.csv")
    fmt = "xlsx" if export_format.lower() == "xlsx" else "xlsm"
    out_bytes = export_dashboard_workbook(table=table, analysis=analysis, export_format=fmt)
    media_type = (
        "application/vnd.ms-excel.sheet.macroEnabled.12"
        if fmt == "xlsm"
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    return Response(
        content=out_bytes,
        media_type=media_type,
        headers={
            "Content-Disposition": f'attachment; filename="Sample_KPI_Dashboard.{fmt}"',
            "X-Export-Format": fmt,
        },
    )


@app.post("/api/export")
async def export_excel_endpoint(
    file: Annotated[Optional[UploadFile], File()] = None,
    branding: Annotated[Optional[str], Form()] = None,
    sheet_name: Annotated[Optional[str], Form()] = None,
    export_format: Annotated[str, Form()] = "xlsm",
    use_sample: Annotated[str, Form()] = "false",
) -> Response:
    """Export formatted Excel dashboard with live formulas, charts, custom headings, and VBA."""
    parsed_branding: Optional[dict[str, Any]] = None
    if branding:
        try:
            parsed_branding = json.loads(branding)
        except json.JSONDecodeError as exc:
            raise HTTPException(status_code=400, detail="Invalid branding JSON payload.") from exc

    try:
        if use_sample.lower() == "true" or file is None:
            raw_bytes = SAMPLE_CSV_DATA
            filename = "Q1_2026_SaaS_Sales.csv"
        else:
            raw_bytes = await _read_upload_bounded(file)
            filename = file.filename or "dataset.xlsx"

        table, analysis = analyze_dataset(
            raw_bytes, filename=filename, sheet_name=sheet_name or None
        )
        fmt = "xlsx" if export_format.lower() == "xlsx" else "xlsm"
        out_bytes = export_dashboard_workbook(
            table=table,
            analysis=analysis,
            branding=parsed_branding,
            export_format=fmt,
        )
    except DatasetError as exc:
        raise HTTPException(status_code=exc.status_code, detail=exc.message) from exc
    finally:
        if file is not None:
            await file.close()

    stem = _safe_stem(filename)
    media_type = (
        "application/vnd.ms-excel.sheet.macroEnabled.12"
        if fmt == "xlsm"
        else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    return Response(
        content=out_bytes,
        media_type=media_type,
        headers={
            "Content-Disposition": f'attachment; filename="{stem}_KPI_Dashboard.{fmt}"',
            "X-Export-Format": fmt,
        },
    )


@app.get("/api/addin/download")
async def download_addin() -> FileResponse:
    """Download the offline shareable Excel Add-in (KPI_Builder.xlam)."""
    if not ADDIN_PATH.exists():
        raise HTTPException(status_code=404, detail="KPI_Builder.xlam not found.")
    return FileResponse(
        path=str(ADDIN_PATH),
        media_type="application/vnd.ms-excel.addin.macroEnabled.12",
        filename="KPI_Builder.xlam",
    )


@app.post("/api/whatsapp/simulate")
async def simulate_whatsapp_pipeline(
    request: Request,
    file: Annotated[Optional[UploadFile], File()] = None,
    use_sample: Annotated[str, Form()] = "false",
) -> JSONResponse:
    """Simulate the WhatsApp ingestion -> KPI summary + Vercel link + XLSM flow."""
    try:
        if use_sample.lower() == "true" or file is None:
            raw_bytes = SAMPLE_CSV_DATA
            filename = "Q1_2026_SaaS_Sales.csv"
        else:
            raw_bytes = await _read_upload_bounded(file)
            filename = file.filename or "dataset.xlsx"

        table, analysis = analyze_dataset(raw_bytes, filename=filename)
        xlsm_bytes = export_dashboard_workbook(table, analysis, export_format="xlsm")
        token = encode_share_token(analysis)
        env_base = os.environ.get("APP_BASE_URL", "").strip().rstrip("/")
        base_url = env_base or str(request.base_url).rstrip("/")
        dashboard_url = f"{base_url}/?s={token}"
        reply_text = format_whatsapp_summary(analysis, dashboard_url=dashboard_url)

        return JSONResponse(
            {
                "status": "ok",
                "replyText": reply_text,
                "dashboardUrl": dashboard_url,
                "xlsmSizeBytes": len(xlsm_bytes),
                "filename": f"{_safe_stem(filename)}_KPI_Dashboard.xlsm",
            }
        )
    except DatasetError as exc:
        raise HTTPException(status_code=exc.status_code, detail=exc.message) from exc
    finally:
        if file is not None:
            await file.close()
