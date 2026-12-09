"""WhatsApp Cloud API & Twilio webhook pipeline for automated Excel-to-KPI replies."""

import hashlib
import hmac
import html
import os
from typing import Any, Optional

import httpx
from fastapi import APIRouter, Header, HTTPException, Query, Request, Response

from src.excel_exporter import export_dashboard_workbook
from src.kpi_engine import DatasetError, analyze_dataset, encode_share_token

router = APIRouter(tags=["whatsapp"])

ALLOWED_EXTENSIONS = (".xlsx", ".xlsm", ".csv")


def _get_base_url(request: Request) -> str:
    configured = os.environ.get("APP_BASE_URL", "").strip().rstrip("/")
    if configured:
        return configured
    return str(request.base_url).rstrip("/")


def format_whatsapp_summary(
    analysis: dict[str, Any],
    dashboard_url: str,
    download_note: str = "",
) -> str:
    """Build a crisp mobile-friendly KPI summary message for WhatsApp replies."""
    branding = analysis.get("branding") or {}
    schema = analysis.get("schema") or {}
    kpis = analysis.get("kpis") or []
    top_rows = (analysis.get("breakdown") or [])[:3]

    active_sheet = analysis.get("activeSheet", "Data")
    cleaned_rows = schema.get("cleanedRows", 0)
    lines = [
        f"*{branding.get('title', 'KPI Report')}*",
        f"Sheet: {active_sheet} ({cleaned_rows} cleaned rows)",
        "",
        "*Key Metrics:*",
    ]
    for kpi in kpis:
        lines.append(f"• {kpi['label']}: *{kpi['formatted']}*")

    if top_rows:
        lines.append("")
        lines.append("*Top Segments:*")
        for item in top_rows:
            lines.append(f"• {item['category']}: {item['total']:,.2f} ({item['sharePct']}%)")

    lines.extend(["", f"Interactive Dashboard: {dashboard_url}"])
    if download_note:
        lines.append(download_note)
    return "\n".join(lines)


def verify_meta_signature(raw_body: bytes, signature_header: Optional[str]) -> bool:
    """Validate Meta X-Hub-Signature-256 HMAC if WHATSAPP_APP_SECRET is configured."""
    secret = os.environ.get("WHATSAPP_APP_SECRET", "").strip()
    if not secret:
        return True
    if not signature_header or not signature_header.startswith("sha256="):
        return False
    expected = hmac.new(secret.encode("utf-8"), raw_body, hashlib.sha256).hexdigest()
    provided = signature_header.split("=", 1)[1].strip()
    return hmac.compare_digest(expected, provided)


async def _download_meta_media(media_id: str, access_token: str, graph_ver: str) -> bytes:
    headers = {"Authorization": f"Bearer {access_token}"}
    async with httpx.AsyncClient(timeout=30.0) as client:
        meta_resp = await client.get(
            f"https://graph.facebook.com/{graph_ver}/{media_id}",
            headers=headers,
        )
        meta_resp.raise_for_status()
        media_url = meta_resp.json()["url"]
        file_resp = await client.get(media_url, headers=headers)
        file_resp.raise_for_status()
        return file_resp.content


async def _send_meta_reply(
    phone_number_id: str,
    access_token: str,
    graph_ver: str,
    to_number: str,
    summary_text: str,
    xlsm_bytes: bytes,
    out_filename: str,
) -> dict[str, Any]:
    headers = {"Authorization": f"Bearer {access_token}"}
    base = f"https://graph.facebook.com/{graph_ver}/{phone_number_id}"
    async with httpx.AsyncClient(timeout=45.0) as client:
        # 1. Send KPI summary + live dashboard URL
        msg_resp = await client.post(
            f"{base}/messages",
            headers=headers,
            json={
                "messaging_product": "whatsapp",
                "to": to_number,
                "type": "text",
                "text": {"preview_url": True, "body": summary_text},
            },
        )
        msg_resp.raise_for_status()

        # 2. Upload processed .xlsm workbook and send as document attachment
        upload_resp = await client.post(
            f"{base}/media",
            headers=headers,
            data={"messaging_product": "whatsapp"},
            files={
                "file": (
                    out_filename,
                    xlsm_bytes,
                    "application/vnd.ms-excel.sheet.macroEnabled.12",
                )
            },
        )
        upload_resp.raise_for_status()
        media_id = upload_resp.json()["id"]

        doc_resp = await client.post(
            f"{base}/messages",
            headers=headers,
            json={
                "messaging_product": "whatsapp",
                "to": to_number,
                "type": "document",
                "document": {
                    "id": media_id,
                    "filename": out_filename,
                    "caption": (
                        "Your automated KPI Dashboard (.xlsm with offline VBA refresh macro)."
                    ),
                },
            },
        )
        doc_resp.raise_for_status()
        return {"textMessageId": msg_resp.json(), "documentMessageId": doc_resp.json()}


@router.get("/webhook/whatsapp")
async def verify_whatsapp_webhook(
    hub_mode: Optional[str] = Query(default=None, alias="hub.mode"),
    hub_verify_token: Optional[str] = Query(default=None, alias="hub.verify_token"),
    hub_challenge: Optional[str] = Query(default=None, alias="hub.challenge"),
) -> Response:
    """Meta WhatsApp Cloud API webhook verification challenge."""
    expected_token = os.environ.get("WHATSAPP_VERIFY_TOKEN", "change-me-verify-token")
    if hub_mode == "subscribe" and hub_verify_token == expected_token and hub_challenge is not None:
        return Response(content=hub_challenge, media_type="text/plain")
    raise HTTPException(status_code=403, detail="Invalid WhatsApp webhook verification token.")


@router.post("/webhook/whatsapp")
async def handle_whatsapp_webhook(
    request: Request,
    x_hub_signature_256: Optional[str] = Header(default=None),
) -> Response:
    """Handle incoming Excel/CSV files from Meta WhatsApp Cloud API or Twilio WhatsApp."""
    content_type = request.headers.get("content-type", "").lower()
    base_url = _get_base_url(request)

    # Branch A: Twilio WhatsApp form-urlencoded webhook
    if "application/x-www-form-urlencoded" in content_type:
        form = await request.form()
        media_url = str(form.get("MediaUrl0") or "").strip()
        if not media_url:
            twiml = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                "<Response><Message>Send an .xlsx or .csv file to generate your KPI dashboard."
                "</Message></Response>"
            )
            return Response(content=twiml, media_type="application/xml")

        sid = os.environ.get("TWILIO_ACCOUNT_SID", "").strip()
        auth_tok = os.environ.get("TWILIO_AUTH_TOKEN", "").strip()
        auth = (sid, auth_tok) if (sid and auth_tok) else None

        async with httpx.AsyncClient(timeout=30.0, follow_redirects=True) as client:
            dl = await client.get(media_url, auth=auth)
            dl.raise_for_status()
            raw_bytes = dl.content

        media_ct = str(form.get("MediaContentType0") or "")
        ext = ".csv" if "csv" in media_ct.lower() else ".xlsx"
        filename = f"whatsapp_data{ext}"
        try:
            _table, analysis = analyze_dataset(raw_bytes, filename)
        except DatasetError as exc:
            err_xml = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                f"<Response><Message>{html.escape(exc.message)}</Message></Response>"
            )
            return Response(content=err_xml, media_type="application/xml")

        token = encode_share_token(analysis)
        dashboard_url = f"{base_url}/?s={token}"
        summary = format_whatsapp_summary(
            analysis,
            dashboard_url=dashboard_url,
            download_note="Open the link above to edit headings and download your .xlsm report.",
        )
        twiml = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            f"<Response><Message>{html.escape(summary)}</Message></Response>"
        )
        return Response(content=twiml, media_type="application/xml")

    # Branch B: Meta WhatsApp Cloud API JSON webhook
    raw_body = await request.body()
    if not verify_meta_signature(raw_body, x_hub_signature_256):
        raise HTTPException(status_code=403, detail="Invalid X-Hub-Signature-256.")

    payload = await request.json()
    processed: list[dict[str, Any]] = []
    access_token = os.environ.get("WHATSAPP_ACCESS_TOKEN", "").strip()
    phone_id = os.environ.get("WHATSAPP_PHONE_NUMBER_ID", "").strip()
    graph_ver = os.environ.get("WHATSAPP_GRAPH_VERSION", "v20.0").strip()

    for entry in payload.get("entry", []):
        for change in entry.get("changes", []):
            value = change.get("value", {})
            for msg in value.get("messages", []):
                if msg.get("type") != "document":
                    continue
                doc = msg.get("document", {})
                filename = doc.get("filename") or "upload.xlsx"
                media_id = doc.get("id")
                sender = msg.get("from")
                if not media_id or not sender:
                    continue
                if not filename.lower().endswith(ALLOWED_EXTENSIONS):
                    continue
                if not access_token or not phone_id:
                    processed.append({"sender": sender, "status": "skipped_missing_token"})
                    continue

                raw_bytes = await _download_meta_media(media_id, access_token, graph_ver)
                table, analysis = analyze_dataset(raw_bytes, filename)
                xlsm_bytes = export_dashboard_workbook(table, analysis, export_format="xlsm")
                token = encode_share_token(analysis)
                dashboard_url = f"{base_url}/?s={token}"
                summary = format_whatsapp_summary(analysis, dashboard_url=dashboard_url)
                out_name = f"{filename.rsplit('.', 1)[0]}_KPI_Dashboard.xlsm"

                delivery = await _send_meta_reply(
                    phone_number_id=phone_id,
                    access_token=access_token,
                    graph_ver=graph_ver,
                    to_number=sender,
                    summary_text=summary,
                    xlsm_bytes=xlsm_bytes,
                    out_filename=out_name,
                )
                processed.append({"sender": sender, "status": "sent", "delivery": delivery})

    return Response(
        content=httpx.Response(200, json={"status": "ok", "processed": processed}).content,
        media_type="application/json",
    )
