# System Architecture

## End-to-End Data Flow
```mermaid
flowchart LR
    WebUser["Web User (Browser UI)"] -->|"POST /api/analyze"| API["FastAPI App on Vercel (api/index.py -> src/app.py)"]
    WhatsApp["WhatsApp User (Meta / Twilio)"] -->|"POST /webhook/whatsapp"| Webhook["WhatsApp Router (src/whatsapp_webhook.py)"]
    API --> Engine["Smart Parser & KPI Engine (src/kpi_engine.py)"]
    Webhook --> Engine
    Engine -->|"Cleaned Table + Schema + KPIs"| API
    Engine -->|"Stateless zlib Share Token"| ShareURL["Shareable Dashboard Link (/?s=token)"]
    WebUser -->|"Inline Edited Branding + File"| Exporter["XLSM/VBA Exporter (src/excel_exporter.py)"]
    Webhook --> Exporter
    Template["Macro Template (templates/kpi_macro_template.xlsm)"] -->|"keep_vba=True"| Exporter
    Exporter -->|"Formatted Dashboard + Charts + VBA"| Output["Downloadable .xlsm Workbook"]
```

## Directory Structure
```text
02_2026-12-09_Excel-KPI-Dashboard/
├── .github/workflows/ci.yml        # Automated ruff + pytest + optional Vercel sync
├── addin/
│   └── KPI_Builder.xlam            # Compiled standalone Excel Add-in with KPI Studio Ribbon
├── api/
│   └── index.py                    # Vercel Python Serverless Function entrypoint
├── config/
│   ├── .env.example                # Environment variable template (WhatsApp/Vercel keys)
│   └── settings.json               # Default app settings
├── scripts/
│   └── build_excel_artifacts.ps1   # Compiles KPI_Builder.xlam & macro template via Excel COM
├── src/
│   ├── public/                     # Zero-dependency HTML5/CSS/Vanilla JS + SVG charts UI
│   ├── app.py                      # FastAPI routes (/api/analyze, /api/export, /api/share, etc.)
│   ├── excel_exporter.py           # openpyxl dashboard + native chart + VBA injector
│   ├── kpi_engine.py               # Excel/CSV cleaner, schema inference, KPI & trend engine
│   ├── server.py                   # Local Uvicorn dev runner
│   └── whatsapp_webhook.py         # Meta Cloud API & Twilio webhook + reply formatter
├── templates/
│   └── kpi_macro_template.xlsm     # Pre-compiled VBA container preserved across Linux/Vercel
├── tests/
│   └── test_kpi_platform.py        # End-to-end API, XLSM/VBA, add-in, and WhatsApp tests
├── vba/
│   ├── KPIBuilder.bas              # Bug-free VBA macro engine (Ribbon + Refresh)
│   └── customUI14.xml              # Office Ribbon XML definition ("KPI Studio" tab)
├── ARCHITECTURE.md                 # System diagrams and module breakdown
├── API_AND_WHATSAPP_SETUP.md       # REST API & Meta/Twilio WhatsApp setup guide
├── pyproject.toml                  # Ruff Python 3.9+ lint rules
├── requirements.txt                # Slim Vercel production dependencies
├── requirements-dev.txt            # Local/CI dev & test dependencies
├── vercel.json                     # Vercel Python routing + bundle includeFiles
└── README.md                       # Overview & user/add-in setup guide
```
