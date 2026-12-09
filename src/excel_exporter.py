"""Excel dashboard workbook exporter (Sheet 1: Dashboard, Sheet 2: Raw_Data)."""

import io
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional

import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.kpi_engine import ParsedTable, _parse_date, _parse_number

PROJECT_ROOT = Path(__file__).resolve().parent.parent
MACRO_TEMPLATE_PATH = PROJECT_ROOT / "templates" / "kpi_macro_template.xlsm"

NAVY_FILL = PatternFill("solid", fgColor="0F172A")
SLATE_FILL = PatternFill("solid", fgColor="1E293B")
INDIGO_FILL = PatternFill("solid", fgColor="4F46E5")
TEAL_FILL = PatternFill("solid", fgColor="0D9488")
INDIGO_ZEBRA = PatternFill("solid", fgColor="EEF2FF")
TEAL_ZEBRA = PatternFill("solid", fgColor="F0FDFA")

CARD_THEMES = [
    (PatternFill("solid", fgColor="059669"), PatternFill("solid", fgColor="ECFDF5")),  # Emerald
    (PatternFill("solid", fgColor="7C3AED"), PatternFill("solid", fgColor="F5F3FF")),  # Violet
    (PatternFill("solid", fgColor="D97706"), PatternFill("solid", fgColor="FFFBEB")),  # Amber
    (PatternFill("solid", fgColor="E11D48"), PatternFill("solid", fgColor="FFF1F2")),  # Rose
]

THIN_BORDER = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)


def _merge_branding(analysis: dict[str, Any], branding: Optional[dict[str, Any]]) -> dict[str, Any]:
    merged = dict(analysis.get("branding") or {})
    kpi_labels: dict[str, str] = {}
    if branding:
        for key in ("title", "subtitle", "trendTitle", "breakdownTitle", "tableTitle"):
            val = branding.get(key)
            if isinstance(val, str) and val.strip():
                merged[key] = val.strip()
        raw_labels = branding.get("kpiLabels")
        if isinstance(raw_labels, dict):
            kpi_labels = {
                str(k): str(v).strip()
                for k, v in raw_labels.items()
                if isinstance(v, str) and v.strip()
            }
    merged["kpiLabels"] = kpi_labels
    return merged


def _build_trend_formula(
    label: str,
    num_ref: str,
    date_ref: str,
    fallback_row: Optional[int] = None,
) -> Any:
    """Create a standard offline Excel SUMIFS+DATE formula linking Trend row to Raw_Data."""
    if len(label) == 10 and label[4] == "-" and label[7] == "-":
        y, m, d = int(label[:4]), int(label[5:7]), int(label[8:10])
        return f"=SUMIFS({num_ref},{date_ref},DATE({y},{m},{d}))"
    if len(label) == 7 and label[4] == "-":
        y, m = int(label[:4]), int(label[5:7])
        next_y, next_m = (y + 1, 1) if m == 12 else (y, m + 1)
        return (
            f'=SUMIFS({num_ref},{date_ref},">="&DATE({y},{m},1),'
            f'{date_ref},"<"&DATE({next_y},{next_m},1))'
        )
    if fallback_row is not None:
        return f"=C{fallback_row}"
    return 0


def export_dashboard_workbook(
    table: ParsedTable,
    analysis: dict[str, Any],
    branding: Optional[dict[str, Any]] = None,
    export_format: str = "xlsm",
) -> bytes:
    """Build a 2-sheet offline Excel workbook (Dashboard + Raw_Data) with dynamic formulas."""
    use_vba = export_format.lower() == "xlsm" and MACRO_TEMPLATE_PATH.exists()
    if use_vba:
        wb = openpyxl.load_workbook(MACRO_TEMPLATE_PATH, keep_vba=True)
        for name in list(wb.sheetnames)[1:]:
            del wb[name]
        dash_ws = wb.active
        dash_ws.title = "Dashboard"
        for row in dash_ws.iter_rows():
            for cell in row:
                cell.value = None
    else:
        wb = openpyxl.Workbook()
        dash_ws = wb.active
        dash_ws.title = "Dashboard"

    # Force full formula recalculation when opened offline in desktop Excel
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True

    raw_ws = wb.create_sheet("Raw_Data")
    dash_ws.views.sheetView[0].showGridLines = False

    # 1. Populate Raw_Data sheet with clean, properly typed values
    headers = table.headers
    schema = analysis.get("schema") or {}
    date_col_name = schema.get("dateCol")
    primary_metric_name = schema.get("primaryMetric")
    primary_cat_name = schema.get("primaryCategory")

    date_col_idx = headers.index(date_col_name) if date_col_name in headers else None
    num_col_idx = headers.index(primary_metric_name) if primary_metric_name in headers else None
    cat_col_idx = headers.index(primary_cat_name) if primary_cat_name in headers else 0

    for c_idx, h_name in enumerate(headers, start=1):
        cell = raw_ws.cell(row=1, column=c_idx, value=h_name)
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = SLATE_FILL
        cell.alignment = Alignment(horizontal="left", vertical="center")
    raw_ws.row_dimensions[1].height = 24
    raw_ws.freeze_panes = "A2"

    for r_offset, row in enumerate(table.rows, start=2):
        for c_idx, val in enumerate(row):
            excel_val: Any = val
            if c_idx == date_col_idx:
                parsed_dt = _parse_date(val)
                if parsed_dt is not None:
                    excel_val = parsed_dt.date() if isinstance(parsed_dt, datetime) else parsed_dt
            elif c_idx == cat_col_idx:
                text_val = str(val).strip() if val is not None else ""
                excel_val = text_val or "Unspecified"
            else:
                parsed_num = _parse_number(val)
                if parsed_num is not None and not isinstance(val, (date, datetime)):
                    excel_val = parsed_num

            cell = raw_ws.cell(row=r_offset, column=c_idx + 1, value=excel_val)
            cell.font = Font(name="Calibri", size=10)
            if isinstance(excel_val, (date, datetime)):
                cell.number_format = "yyyy-mm-dd"
            elif isinstance(excel_val, float):
                cell.number_format = "#,##0.00"

    for c_idx in range(1, len(headers) + 1):
        col_letter = get_column_letter(c_idx)
        max_len = max(
            [len(str(headers[c_idx - 1]))]
            + [len(str(r[c_idx - 1] or "")) for r in table.rows[:50]]
        )
        raw_ws.column_dimensions[col_letter].width = min(40, max(12, max_len + 4))

    # 2. Populate Dashboard banner with user-edited branding
    resolved_brand = _merge_branding(analysis, branding)
    dash_ws.merge_cells("B2:I2")
    title_cell = dash_ws["B2"]
    title_cell.value = resolved_brand.get("title", "Business Performance Overview")
    title_cell.font = Font(name="Calibri", size=20, bold=True, color="FFFFFF")
    title_cell.fill = NAVY_FILL
    title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    dash_ws.row_dimensions[2].height = 36

    dash_ws.merge_cells("B3:I3")
    sub_cell = dash_ws["B3"]
    sub_cell.value = resolved_brand.get("subtitle", "Interactive Offline KPI Summary")
    sub_cell.font = Font(name="Calibri", size=11, color="CBD5E1")
    sub_cell.fill = SLATE_FILL
    sub_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    dash_ws.row_dimensions[3].height = 22

    # Build exact Raw_Data range references
    last_data_row = len(table.rows) + 1
    num_letter = get_column_letter((num_col_idx if num_col_idx is not None else 0) + 1)
    cat_letter = get_column_letter(cat_col_idx + 1)
    num_ref = f"Raw_Data!{num_letter}2:{num_letter}{last_data_row}"
    cat_ref = f"Raw_Data!{cat_letter}2:{cat_letter}{last_data_row}"
    date_ref = (
        f"Raw_Data!{get_column_letter(date_col_idx + 1)}2:"
        f"{get_column_letter(date_col_idx + 1)}{last_data_row}"
        if date_col_idx is not None
        else None
    )

    # 3. Category Breakdown Table (B8:E...)
    dash_ws["B8"].value = resolved_brand.get("tableTitle", "Category Breakdown")
    dash_ws["B8"].font = Font(name="Calibri", size=12, bold=True, color="0F172A")

    tbl_headers = [
        primary_cat_name or "Category",
        f"Total {primary_metric_name or 'Count'}",
        "Record Count",
        "Share %",
    ]
    for offset, th in enumerate(tbl_headers, start=2):
        c = dash_ws.cell(row=9, column=offset, value=th)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = INDIGO_FILL
        c.alignment = Alignment(horizontal="left", vertical="center")
    dash_ws.row_dimensions[9].height = 22

    breakdown = analysis.get("breakdown") or []
    for idx, item in enumerate(breakdown, start=10):
        dash_ws.cell(row=idx, column=2, value=item["category"])
        sumifs_val = (
            f"=SUMIFS({num_ref},{cat_ref},B{idx})"
            if num_col_idx is not None
            else f"=COUNTIFS({cat_ref},B{idx})"
        )
        c_sum = dash_ws.cell(row=idx, column=3, value=sumifs_val)
        c_cnt = dash_ws.cell(row=idx, column=4, value=f"=COUNTIFS({cat_ref},B{idx})")
        c_shr = dash_ws.cell(row=idx, column=5, value=f"=IFERROR(C{idx}/$B$6,0)")

        c_sum.number_format = "#,##0.00"
        c_cnt.number_format = "#,##0"
        c_shr.number_format = "0.0%"
        for col_i in range(2, 6):
            cell = dash_ws.cell(row=idx, column=col_i)
            cell.font = Font(name="Calibri", size=10)
            cell.border = THIN_BORDER
            if idx % 2 == 1:
                cell.fill = INDIGO_ZEBRA

    tbl_end_row = max(10, 9 + len(breakdown))

    # 4. Trend Series Table (linked to Raw_Data via SUMIFS+DATE, or Breakdown table)
    trend = analysis.get("trend") or {}
    trend_labels = trend.get("labels") or []
    trend_start_row = tbl_end_row + 3
    trend_end_row = trend_start_row
    if trend_labels:
        dash_ws.cell(
            row=trend_start_row - 1,
            column=2,
            value=resolved_brand.get("trendTitle", "Trend Analysis"),
        ).font = Font(name="Calibri", size=12, bold=True, color="0F172A")

        h1 = dash_ws.cell(row=trend_start_row, column=2, value="Period / Segment")
        h2 = dash_ws.cell(row=trend_start_row, column=3, value=primary_metric_name or "Value")
        for hc in (h1, h2):
            hc.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            hc.fill = TEAL_FILL
        dash_ws.row_dimensions[trend_start_row].height = 22

        for offset, lbl in enumerate(trend_labels):
            row_num = trend_start_row + 1 + offset
            lbl_cell = dash_ws.cell(row=row_num, column=2, value=lbl)
            lbl_cell.border = THIN_BORDER
            if date_ref is not None and num_col_idx is not None:
                val_expr = _build_trend_formula(lbl, num_ref, date_ref)
            else:
                val_expr = f"=C{10 + offset}" if (10 + offset) <= tbl_end_row else 0
            vc = dash_ws.cell(row=row_num, column=3, value=val_expr)
            vc.number_format = "#,##0.00"
            vc.border = THIN_BORDER
            if row_num % 2 == 1:
                lbl_cell.fill = TEAL_ZEBRA
                vc.fill = TEAL_ZEBRA

        trend_end_row = trend_start_row + len(trend_labels)

    # 5. Multi-Color KPI Cards (ALL formulas dynamically linked to Raw_Data / Dashboard tables)
    kpis = analysis.get("kpis") or []
    custom_labels = resolved_brand.get("kpiLabels", {})
    card_cols = ["B", "D", "F", "H"]

    top_cat_formula = (
        f"=INDEX(B10:B{tbl_end_row},MATCH(MAX(C10:C{tbl_end_row}),C10:C{tbl_end_row},0))"
        if breakdown
        else f"=INDEX({cat_ref},1)"
    )
    if len(trend_labels) >= 2 and date_ref is not None:
        prev_r = trend_end_row - 1
        trend_formula = (
            f"=IFERROR((C{trend_end_row}-C{prev_r})/ABS(C{prev_r}),0)",
            "+0.0%;-0.0%;0.0%",
        )
    else:
        trend_formula = (f"=COUNTA({cat_ref})", "#,##0")

    card_formulas = [
        (f"=SUM({num_ref})" if num_col_idx is not None else f"=COUNTA({cat_ref})", "#,##0.00"),
        (
            f"=AVERAGE({num_ref})" if num_col_idx is not None else "=COUNTA(Raw_Data!1:1)",
            "#,##0.00",
        ),
        (top_cat_formula, "@"),
        trend_formula,
    ]

    for idx, col_let in enumerate(card_cols):
        if idx >= len(kpis):
            break
        kpi = kpis[idx]
        label_text = custom_labels.get(kpi["id"], kpi["label"])
        end_let = get_column_letter(openpyxl.utils.column_index_from_string(col_let) + 1)
        dash_ws.merge_cells(f"{col_let}5:{end_let}5")
        dash_ws.merge_cells(f"{col_let}6:{end_let}6")

        hdr_fill, body_fill = CARD_THEMES[idx]

        lbl_cell = dash_ws[f"{col_let}5"]
        lbl_cell.value = label_text
        lbl_cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        lbl_cell.fill = hdr_fill
        lbl_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        val_cell = dash_ws[f"{col_let}6"]
        val_expr, num_fmt = card_formulas[idx]
        val_cell.value = val_expr
        val_cell.number_format = num_fmt
        val_cell.font = Font(name="Calibri", size=15, bold=True, color="0F172A")
        val_cell.fill = body_fill
        val_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        for r_idx in (5, 6):
            for c_char in (col_let, end_let):
                dash_ws[f"{c_char}{r_idx}"].border = THIN_BORDER

    dash_ws.row_dimensions[5].height = 22
    dash_ws.row_dimensions[6].height = 30

    # 6. Native Multi-Color Breakdown Bar Chart at G8
    if breakdown:
        bar = BarChart()
        bar.type = "col"
        bar.style = 10
        bar.varyColors = True
        bar.title = resolved_brand.get("breakdownTitle", "Category Breakdown")
        bar.y_axis.title = primary_metric_name or "Value"
        bar.legend = None
        data_ref = Reference(dash_ws, min_col=3, min_row=9, max_row=tbl_end_row)
        cats_ref = Reference(dash_ws, min_col=2, min_row=10, max_row=tbl_end_row)
        bar.add_data(data_ref, titles_from_data=True)
        bar.set_categories(cats_ref)
        bar.width = 16
        bar.height = 9.5
        dash_ws.add_chart(bar, "G8")

    # 7. Native Trend Line Chart below Breakdown
    if trend_labels:
        line = LineChart()
        line.style = 10
        line.title = resolved_brand.get("trendTitle", "Trend Analysis")
        line.legend = None
        l_data = Reference(dash_ws, min_col=3, min_row=trend_start_row, max_row=trend_end_row)
        l_cats = Reference(dash_ws, min_col=2, min_row=trend_start_row + 1, max_row=trend_end_row)
        line.add_data(l_data, titles_from_data=True)
        line.set_categories(l_cats)
        if line.series:
            line.series[0].graphicalProperties.line.solidFill = "0D9488"
            line.series[0].graphicalProperties.line.width = 28000
            line.series[0].marker.symbol = "circle"
            line.series[0].marker.size = 6
        line.width = 16
        line.height = 9.5
        dash_ws.add_chart(line, f"G{trend_start_row}")

    col_widths = [
        ("A", 3), ("B", 24), ("C", 18), ("D", 16), ("E", 14),
        ("F", 14), ("G", 16), ("H", 16), ("I", 16),
    ]
    for col_let, width in col_widths:
        dash_ws.column_dimensions[col_let].width = width

    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()
