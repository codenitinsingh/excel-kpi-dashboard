"""Automated test suite for Excel-to-KPI Dashboard SaaS, XLSM/VBA export, and WhatsApp bot."""

import hashlib
import hmac
import io
import json
import zipfile

import openpyxl
import pytest
from fastapi.testclient import TestClient

from src.app import app


@pytest.fixture()
def client():
    with TestClient(app) as test_client:
        yield test_client


def make_messy_xlsx_bytes() -> bytes:
    """Create a realistic messy Excel workbook with leading blank rows, currency, and totals."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Raw_Sales"
    ws.append([None, None, None])
    ws.append(["Internal Draft Report", None, None])
    ws.append(["OrderDate", "Region", "Revenue", "Units"])
    ws.append(["2026-01-10", "North", "$1,200.50", 12])
    ws.append([None, None, None, None])
    ws.append(["2026-01-18", "South", "$850.00", 8])
    ws.append(["2026-02-05", "North", "$2,400.00", 20])
    ws.append(["Total", None, "$4,450.50", 40])

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def test_health_and_ui_endpoints(client: TestClient) -> None:
    health = client.get("/health")
    assert health.status_code == 200
    body = health.json()
    assert body["status"] == "ok"
    assert body["vbaTemplateReady"] is True
    assert body["addinReady"] is True

    home = client.get("/")
    assert home.status_code == 200
    assert "SheetPulse KPI Studio" in home.text


def test_analyze_messy_xlsx_cleans_rows_and_builds_kpis(client: TestClient) -> None:
    xlsx_bytes = make_messy_xlsx_bytes()
    resp = client.post(
        "/api/analyze",
        files={
            "file": (
                "Q1_Sales.xlsx",
                xlsx_bytes,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        },
    )
    assert resp.status_code == 200
    data = resp.json()
    assert data["schema"]["cleanedRows"] == 3
    assert data["schema"]["droppedRows"] >= 2
    assert data["schema"]["primaryMetric"] == "Revenue"
    assert data["schema"]["primaryCategory"] == "Region"
    assert data["kpis"][0]["value"] == pytest.approx(4450.50)
    assert data["branding"]["title"] != "KPI Dashboard"

    # Verify stateless share link roundtrip
    share_resp = client.get(f"/api/share/{data['shareToken']}")
    assert share_resp.status_code == 200
    assert share_resp.json()["kpis"][0]["value"] == pytest.approx(4450.50)


def test_export_xlsm_embeds_vba_charts_and_custom_headings(client: TestClient) -> None:
    xlsx_bytes = make_messy_xlsx_bytes()
    custom_branding = {
        "title": "Executive North vs South Revenue",
        "subtitle": "Custom Inline Edited Subtitle",
        "trendTitle": "Monthly Trajectory",
        "breakdownTitle": "Regional Share",
        "tableTitle": "Custom Regional Table",
        "kpiLabels": {"kpi_total": "Net Revenue (USD)"},
    }
    resp = client.post(
        "/api/export",
        files={
            "file": (
                "Q1_Sales.xlsx",
                xlsx_bytes,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        },
        data={"branding": json.dumps(custom_branding), "export_format": "xlsm"},
    )
    assert resp.status_code == 200
    assert resp.headers["X-Export-Format"] == "xlsm"

    # Verify compiled vbaProject.bin is embedded inside the exported .xlsm
    with zipfile.ZipFile(io.BytesIO(resp.content)) as zf:
        names = zf.namelist()
        assert "xl/vbaProject.bin" in names

    wb = openpyxl.load_workbook(io.BytesIO(resp.content), keep_vba=True)
    assert wb.sheetnames == ["Dashboard", "Raw_Data"]
    assert wb.calculation.fullCalcOnLoad is True
    dash = wb["Dashboard"]
    assert dash["B2"].value == "Executive North vs South Revenue"
    assert dash["B3"].value == "Custom Inline Edited Subtitle"
    assert dash["B5"].value == "Net Revenue (USD)"
    assert str(dash["B6"].value) == "=SUM(Raw_Data!C2:C4)"
    assert str(dash["D6"].value) == "=AVERAGE(Raw_Data!C2:C4)"
    assert str(dash["F6"].value).startswith("=INDEX(B10:B")
    assert "MATCH(MAX(" in str(dash["F6"].value)
    assert str(dash["C10"].value).startswith("=SUMIFS(Raw_Data!")
    assert str(dash["D10"].value).startswith("=COUNTIFS(Raw_Data!")
    assert str(dash["C15"].value).startswith("=SUMIFS(Raw_Data!")
    assert len(dash._charts) == 2
    wb.close()


def test_addin_download_endpoint(client: TestClient) -> None:
    resp = client.get("/api/addin/download")
    assert resp.status_code == 200
    with zipfile.ZipFile(io.BytesIO(resp.content)) as zf:
        names = zf.namelist()
        assert "xl/vbaProject.bin" in names
        assert "customUI/customUI14.xml" in names


def test_whatsapp_verification_and_simulation(client: TestClient, monkeypatch) -> None:
    monkeypatch.setenv("WHATSAPP_VERIFY_TOKEN", "test-secret-123")

    ok = client.get(
        "/webhook/whatsapp",
        params={
            "hub.mode": "subscribe",
            "hub.verify_token": "test-secret-123",
            "hub.challenge": "998877",
        },
    )
    assert ok.status_code == 200
    assert ok.text == "998877"

    bad = client.get(
        "/webhook/whatsapp",
        params={"hub.mode": "subscribe", "hub.verify_token": "wrong", "hub.challenge": "1"},
    )
    assert bad.status_code == 403

    sim = client.post("/api/whatsapp/simulate", data={"use_sample": "true"})
    assert sim.status_code == 200
    sim_data = sim.json()
    assert "Key Metrics" in sim_data["replyText"]
    assert "/?s=" in sim_data["dashboardUrl"]
    assert sim_data["xlsmSizeBytes"] > 5000


def test_meta_whatsapp_webhook_hmac_and_reply(client: TestClient, monkeypatch) -> None:
    sample_xlsx = make_messy_xlsx_bytes()
    monkeypatch.setenv("WHATSAPP_APP_SECRET", "app-secret-xyz")
    monkeypatch.setenv("WHATSAPP_ACCESS_TOKEN", "meta-token")
    monkeypatch.setenv("WHATSAPP_PHONE_NUMBER_ID", "123456789")

    sent_payloads = []

    async def fake_download(media_id: str, access_token: str, graph_ver: str) -> bytes:
        assert media_id == "media_001"
        return sample_xlsx

    async def fake_send(
        phone_number_id: str,
        access_token: str,
        graph_ver: str,
        to_number: str,
        summary_text: str,
        xlsm_bytes: bytes,
        out_filename: str,
    ):
        sent_payloads.append(
            {
                "to": to_number,
                "summary": summary_text,
                "xlsm_len": len(xlsm_bytes),
                "out_filename": out_filename,
            }
        )
        return {"ok": True}

    monkeypatch.setattr("src.whatsapp_webhook._download_meta_media", fake_download)
    monkeypatch.setattr("src.whatsapp_webhook._send_meta_reply", fake_send)

    event = {
        "entry": [
            {
                "changes": [
                    {
                        "value": {
                            "messages": [
                                {
                                    "from": "919999999999",
                                    "type": "document",
                                    "document": {
                                        "id": "media_001",
                                        "filename": "Monthly_Sales.xlsx",
                                    },
                                }
                            ]
                        }
                    }
                ]
            }
        ]
    }
    raw = json.dumps(event).encode("utf-8")
    sig = "sha256=" + hmac.new(b"app-secret-xyz", raw, hashlib.sha256).hexdigest()

    resp = client.post(
        "/webhook/whatsapp",
        content=raw,
        headers={"Content-Type": "application/json", "X-Hub-Signature-256": sig},
    )
    assert resp.status_code == 200
    assert len(sent_payloads) == 1
    assert sent_payloads[0]["to"] == "919999999999"
    assert sent_payloads[0]["out_filename"] == "Monthly_Sales_KPI_Dashboard.xlsm"
    assert "/?s=" in sent_payloads[0]["summary"]
