# SheetPulse KPI Studio — Excel-to-KPI Dashboard SaaS & Excel Add-in

Turn any messy `.xlsx`, `.xlsm`, or `.csv` spreadsheet into an interactive KPI dashboard, a formatted macro-enabled Excel report (`.xlsm`), or an automated WhatsApp reply in one click.

## Live App
- **Live Vercel URL:** *(Updated immediately upon Vercel deployment)*
- **GitHub Repository:** https://github.com/codenitinsingh/excel-kpi-dashboard

## Key Features
- **Zero-Confusion 1-Click Dashboard:** Drag & drop any `.xlsx`, `.xlsm`, or `.csv` file (or click **Load Sample Sales Data**) to clean null/total rows and detect date, category, and numeric metric columns automatically.
- **Inline Editable Headings & Labels:** Click directly on the dashboard title, subtitle, KPI card labels, chart titles, or table heading to customize them before exporting.
- **Native Excel + VBA Macro Export (`.xlsm`):** Downloads a formatted Excel workbook (`KPI_Dashboard` + `Cleaned_Data`) containing live `SUM`/`AVERAGE`/`SUMIFS` formulas, native Bar & Line charts, your custom headings, and an embedded VBA refresh macro (`RefreshKPIDashboard`).
- **Offline Shareable Excel Add-in (`KPI_Builder.xlam`):** Install `addin/KPI_Builder.xlam` in Microsoft Excel for a dedicated **KPI Studio** Ribbon tab that works 100% offline with custom heading prompts.
- **WhatsApp Automation Webhook:** Ready for Meta WhatsApp Cloud API and Twilio WhatsApp (`/webhook/whatsapp`) to receive Excel files and reply with KPI summaries, stateless shareable dashboard links, and `.xlsm` attachments.

## 1-Click Web User Guide
1. Open the live Vercel URL.
2. Drag & drop any `.xlsx` or `.csv` file.
3. Click any title, KPI card label, or chart heading to edit it inline.
4. Click **Download Excel + VBA (.xlsm)** or **Copy Share Link**.

## Offline Excel Add-in Setup (`KPI_Builder.xlam`)
1. Download `addin/KPI_Builder.xlam` from this repository (or click **Download Offline Add-in (.xlam)** in the web UI).
2. Open Microsoft Excel → **File → Options → Add-ins**.
3. At the bottom, select **Excel Add-ins** → **Go...** → **Browse...** and choose `KPI_Builder.xlam`.
4. Check **KPI_Builder** and click **OK**.
5. A new **KPI Studio** tab appears on your Excel Ribbon with **Build KPI Dashboard** and **Refresh Metrics**.

## Local Development
```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements-dev.txt
uvicorn src.app:app --reload --host 127.0.0.1 --port 8000
```

Run tests & linter:
```powershell
ruff check src tests
pytest -v
```
