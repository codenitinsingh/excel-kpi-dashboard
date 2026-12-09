"""Smart Excel/CSV parser, data cleaner, and automatic KPI analytics engine."""

import base64
import csv
import io
import json
import re
import zlib
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Optional

import openpyxl

NUMERIC_CLEAN_RE = re.compile(r"[,$€£¥₹\s%]")
DATE_FORMATS = (
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%d-%m-%Y",
    "%d/%m/%Y",
    "%m/%d/%Y",
    "%m-%d-%Y",
    "%d-%b-%Y",
    "%d %b %Y",
    "%b %d, %Y",
    "%Y-%m-%d %H:%M:%S",
    "%d/%m/%Y %H:%M:%S",
)


class DatasetError(Exception):
    """Raised when an uploaded spreadsheet cannot be parsed or lacks valid rows."""

    def __init__(self, message: str, status_code: int = 400) -> None:
        super().__init__(message)
        self.message = message
        self.status_code = status_code


@dataclass(frozen=True)
class ParsedTable:
    """Cleaned tabular dataset extracted from an Excel sheet or CSV."""

    headers: list[str]
    rows: list[list[Any]]
    sheet_names: list[str]
    active_sheet: str
    raw_row_count: int
    dropped_row_count: int


def _parse_number(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    text = str(val).strip()
    if not text:
        return None
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative = True
        text = text[1:-1].strip()
    cleaned = NUMERIC_CLEAN_RE.sub("", text)
    if not cleaned or cleaned in ("-", "+", "."):
        return None
    try:
        num = float(cleaned)
        return -num if negative else num
    except ValueError:
        return None


def _parse_date(val: Any) -> Optional[datetime]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, datetime):
        return val
    if isinstance(val, date):
        return datetime(val.year, val.month, val.day)
    if isinstance(val, (int, float)):
        return None
    text = str(val).strip()
    if len(text) < 6 or len(text) > 32:
        return None
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def _normalize_cell(val: Any) -> Any:
    if isinstance(val, str):
        return val.strip()
    return val


def _is_summary_row(row: list[Any]) -> bool:
    first_texts = [str(c).strip().lower() for c in row[:2] if c is not None and str(c).strip()]
    return any(t in ("total", "grand total", "subtotal", "sum") for t in first_texts)


def _detect_header_index(raw_rows: list[list[Any]]) -> int:
    for idx, row in enumerate(raw_rows[:15]):
        non_empty = [c for c in row if c is not None and str(c).strip() != ""]
        if len(non_empty) >= 2:
            str_like = sum(1 for c in non_empty if _parse_number(c) is None)
            if str_like >= len(non_empty) / 2:
                return idx
    for idx, row in enumerate(raw_rows):
        if any(c is not None and str(c).strip() != "" for c in row):
            return idx
    return 0


def _clean_rows(
    raw_rows: list[list[Any]], sheet_names: list[str], active_sheet: str
) -> ParsedTable:
    if not raw_rows:
        raise DatasetError("The uploaded file is empty.")

    header_idx = _detect_header_index(raw_rows)
    header_raw = raw_rows[header_idx]

    # Determine active column range
    valid_col_indices = [
        i for i, cell in enumerate(header_raw) if cell is not None and str(cell).strip() != ""
    ]
    if not valid_col_indices:
        raise DatasetError("Could not detect column headers in the uploaded sheet.")

    max_col = max(valid_col_indices) + 1
    seen_names: dict[str, int] = {}
    headers: list[str] = []
    for i in range(max_col):
        raw_name = (
            str(header_raw[i]).strip()
            if i < len(header_raw) and header_raw[i] is not None
            else ""
        )
        base = raw_name or f"Column_{i + 1}"
        count = seen_names.get(base, 0) + 1
        seen_names[base] = count
        headers.append(base if count == 1 else f"{base}_{count}")

    data_candidates = raw_rows[header_idx + 1 :]
    cleaned_rows: list[list[Any]] = []
    dropped = 0
    for row in data_candidates:
        padded = [_normalize_cell(row[i]) if i < len(row) else None for i in range(max_col)]
        non_empty = sum(1 for c in padded if c is not None and str(c) != "")
        if non_empty == 0:
            dropped += 1
            continue
        if [str(c) if c is not None else "" for c in padded] == headers:
            dropped += 1
            continue
        if _is_summary_row(padded):
            dropped += 1
            continue
        cleaned_rows.append(padded)

    if not cleaned_rows:
        raise DatasetError("No valid data rows found after cleaning blank/header rows.")

    return ParsedTable(
        headers=headers,
        rows=cleaned_rows,
        sheet_names=sheet_names,
        active_sheet=active_sheet,
        raw_row_count=len(data_candidates),
        dropped_row_count=dropped,
    )


def _decode_csv_bytes(raw_bytes: bytes) -> str:
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            return raw_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    raise DatasetError("Unable to decode CSV file encoding.")


def parse_spreadsheet(
    raw_bytes: bytes,
    filename: str,
    sheet_name: Optional[str] = None,
) -> ParsedTable:
    """Parse an uploaded .xlsx, .xlsm, or .csv file into a cleaned ParsedTable."""
    if not raw_bytes:
        raise DatasetError("Uploaded file is empty.")

    ext = Path(filename or "").suffix.lower()
    if ext == ".csv":
        text = _decode_csv_bytes(raw_bytes)
        sample = text[:4096]
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel
        reader = csv.reader(io.StringIO(text), dialect)
        raw_rows = [list(row) for row in reader]
        return _clean_rows(raw_rows, sheet_names=["CSV"], active_sheet="CSV")

    if ext in (".xlsx", ".xlsm"):
        try:
            wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True, read_only=True)
        except Exception as exc:
            raise DatasetError(f"Could not read Excel workbook: {exc}") from exc

        try:
            sheets = list(wb.sheetnames)
            if not sheets:
                raise DatasetError("Workbook contains no worksheets.")

            chosen = sheet_name if sheet_name and sheet_name in sheets else None
            if not chosen:
                # Pick first non-dashboard sheet with the most non-empty rows
                best_count = -1
                for name in sheets:
                    if name.lower() in ("dashboard", "kpi_dashboard"):
                        continue
                    ws = wb[name]
                    cnt = sum(1 for r in ws.iter_rows(max_row=25, values_only=True) if any(r))
                    if cnt > best_count:
                        best_count = cnt
                        chosen = name
                chosen = chosen or sheets[0]

            ws = wb[chosen]
            raw_rows = [list(r) for r in ws.iter_rows(values_only=True)]
        finally:
            wb.close()

        return _clean_rows(raw_rows, sheet_names=sheets, active_sheet=chosen)

    raise DatasetError("Unsupported file format. Please upload a .xlsx, .xlsm, or .csv file.")


def _infer_column_types(table: ParsedTable) -> dict[str, Any]:
    n_rows = len(table.rows)
    date_cols: list[int] = []
    numeric_cols: list[int] = []
    category_cols: list[int] = []

    for col_idx, col_name in enumerate(table.headers):
        vals = [r[col_idx] for r in table.rows if r[col_idx] is not None and str(r[col_idx]) != ""]
        if not vals:
            continue

        date_hits = sum(1 for v in vals if _parse_date(v) is not None)
        num_hits = sum(1 for v in vals if _parse_number(v) is not None)

        if date_hits / len(vals) >= 0.6:
            date_cols.append(col_idx)
            continue

        lower_name = col_name.lower()
        looks_like_id = any(tok in lower_name for tok in ("id", "code", "zip", "pin", "phone"))
        if num_hits / len(vals) >= 0.6 and not (looks_like_id and num_hits == len(vals)):
            numeric_cols.append(col_idx)
            continue

        distinct = {str(v) for v in vals}
        if 1 < len(distinct) <= max(30, int(n_rows * 0.65)):
            category_cols.append(col_idx)

    # Fallback: if no category col found, pick first non-numeric/non-date column
    if not category_cols:
        for col_idx in range(len(table.headers)):
            if col_idx not in date_cols and col_idx not in numeric_cols:
                category_cols.append(col_idx)
                break

    # Prioritize meaningful business metrics (revenue/sales/amount/profit/qty)
    priority_terms = (
        "revenue", "sales", "amount", "total", "profit", "value", "price", "units", "qty"
    )
    numeric_cols.sort(
        key=lambda idx: (
            0 if any(t in table.headers[idx].lower() for t in priority_terms) else 1,
            idx,
        )
    )

    return {
        "dateCols": date_cols,
        "numericCols": numeric_cols,
        "categoryCols": category_cols,
    }


def format_compact_number(val: float) -> str:
    """Format numbers cleanly for KPI cards."""
    abs_val = abs(val)
    if abs_val >= 1_000_000_000:
        return f"{val / 1_000_000_000:.2f}B"
    if abs_val >= 1_000_000:
        return f"{val / 1_000_000:.2f}M"
    if abs_val >= 10_000:
        return f"{val:,.0f}"
    if float(val).is_integer():
        return f"{int(val):,}"
    return f"{val:,.2f}"


def _derive_default_title(filename: str, active_sheet: str) -> str:
    stem = Path(filename or "Business_Metrics").stem
    cleaned = re.sub(r"[_-]+", " ", stem).strip()
    title = cleaned.title() if cleaned else "Performance Overview"
    if active_sheet and active_sheet.lower() not in ("csv", "sheet1", "data", cleaned.lower()):
        return f"{title} — {active_sheet}"
    return f"{title} Overview"


def analyze_dataset(
    raw_bytes: bytes,
    filename: str,
    sheet_name: Optional[str] = None,
) -> tuple[ParsedTable, dict[str, Any]]:
    """Parse, clean, auto-detect schema, and compute KPI dashboard analytics."""
    table = parse_spreadsheet(raw_bytes, filename, sheet_name=sheet_name)
    col_types = _infer_column_types(table)

    date_col = col_types["dateCols"][0] if col_types["dateCols"] else None
    primary_num = col_types["numericCols"][0] if col_types["numericCols"] else None
    secondary_num = col_types["numericCols"][1] if len(col_types["numericCols"]) > 1 else None
    primary_cat = col_types["categoryCols"][0] if col_types["categoryCols"] else None

    primary_metric_name = table.headers[primary_num] if primary_num is not None else "Records"
    primary_cat_name = table.headers[primary_cat] if primary_cat is not None else "Segment"

    # Compute numeric aggregations
    primary_values: list[float] = []
    if primary_num is not None:
        for row in table.rows:
            num = _parse_number(row[primary_num])
            if num is not None:
                primary_values.append(num)

    total_val = sum(primary_values) if primary_values else float(len(table.rows))
    avg_val = (total_val / len(primary_values)) if primary_values else 0.0
    max_val = max(primary_values) if primary_values else 0.0

    # Category breakdown
    cat_sums: dict[str, float] = defaultdict(float)
    cat_counts: dict[str, int] = defaultdict(int)
    cat_secondary: dict[str, float] = defaultdict(float)

    for row in table.rows:
        cat_label = (
            str(row[primary_cat]).strip()
            if primary_cat is not None and row[primary_cat] not in (None, "")
            else "Unspecified"
        )
        val = _parse_number(row[primary_num]) if primary_num is not None else 1.0
        val = val if val is not None else 0.0
        cat_sums[cat_label] += val
        cat_counts[cat_label] += 1
        if secondary_num is not None:
            sec = _parse_number(row[secondary_num])
            cat_secondary[cat_label] += sec if sec is not None else 0.0

    sorted_cats = sorted(cat_sums.items(), key=lambda kv: kv[1], reverse=True)
    top_cat_name = sorted_cats[0][0] if sorted_cats else "N/A"
    top_cat_val = sorted_cats[0][1] if sorted_cats else 0.0
    top_share = (top_cat_val / total_val * 100.0) if total_val else 0.0

    breakdown_rows: list[dict[str, Any]] = []
    for cat_label, val in sorted_cats[:12]:
        cnt = cat_counts[cat_label]
        share = (val / total_val * 100.0) if total_val else 0.0
        item: dict[str, Any] = {
            "category": cat_label,
            "total": round(val, 2),
            "count": cnt,
            "average": round(val / cnt, 2) if cnt else 0.0,
            "sharePct": round(share, 1),
        }
        if secondary_num is not None:
            item["secondaryTotal"] = round(cat_secondary[cat_label], 2)
        breakdown_rows.append(item)

    # Trend series (chronological if date column exists; else top categories)
    trend_labels: list[str] = []
    trend_values: list[float] = []
    trend_growth_pct: Optional[float] = None

    if date_col is not None:
        dated_pairs: list[tuple[datetime, float]] = []
        for row in table.rows:
            dt = _parse_date(row[date_col])
            if dt is None:
                continue
            val = _parse_number(row[primary_num]) if primary_num is not None else 1.0
            dated_pairs.append((dt, val if val is not None else 0.0))

        distinct_days = {dt.strftime("%Y-%m-%d") for dt, _ in dated_pairs}
        fmt = "%Y-%m-%d" if len(distinct_days) <= 31 else "%Y-%m"
        buckets: dict[str, float] = defaultdict(float)
        for dt, val in dated_pairs:
            buckets[dt.strftime(fmt)] += val

        for label in sorted(buckets.keys()):
            trend_labels.append(label)
            trend_values.append(round(buckets[label], 2))

        if len(trend_values) >= 2 and trend_values[-2] != 0:
            delta = trend_values[-1] - trend_values[-2]
            trend_growth_pct = (delta / abs(trend_values[-2])) * 100.0
    else:
        for item in breakdown_rows[:10]:
            trend_labels.append(item["category"])
            trend_values.append(item["total"])

    # Build editable KPI Cards
    kpis: list[dict[str, Any]] = [
        {
            "id": "kpi_total",
            "label": f"Total {primary_metric_name}" if primary_num is not None else "Total Records",
            "value": round(total_val, 2),
            "formatted": format_compact_number(total_val),
            "subtext": f"Across {len(table.rows):,} cleaned records",
        },
        {
            "id": "kpi_avg",
            "label": (
                f"Average {primary_metric_name}" if primary_num is not None else "Active Columns"
            ),
            "value": round(avg_val, 2) if primary_num is not None else len(table.headers),
            "formatted": (
                format_compact_number(avg_val)
                if primary_num is not None
                else str(len(table.headers))
            ),
            "subtext": (
                f"Peak single entry: {format_compact_number(max_val)}"
                if primary_num is not None
                else "Detected schema fields"
            ),
        },
        {
            "id": "kpi_top",
            "label": f"Top {primary_cat_name}",
            "value": top_cat_name,
            "formatted": top_cat_name,
            "subtext": f"{top_share:.1f}% share ({format_compact_number(top_cat_val)})",
        },
        {
            "id": "kpi_trend",
            "label": (
                "Latest Period Change"
                if trend_growth_pct is not None
                else "Cleaned Data Health"
            ),
            "value": (
                round(trend_growth_pct, 1) if trend_growth_pct is not None else len(table.rows)
            ),
            "formatted": (
                f"{trend_growth_pct:+.1f}%"
                if trend_growth_pct is not None
                else f"{len(table.rows):,} rows"
            ),
            "subtext": (
                f"vs prior period ({trend_labels[-2]} → {trend_labels[-1]})"
                if trend_growth_pct is not None
                else f"Cleaned {table.dropped_row_count} empty/summary rows"
            ),
        },
    ]

    default_title = _derive_default_title(filename, table.active_sheet)
    trend_title = (
        f"{primary_metric_name} Trend Over Time"
        if date_col is not None
        else f"Top {primary_cat_name} Comparison"
    )

    payload: dict[str, Any] = {
        "filename": filename,
        "sheetNames": table.sheet_names,
        "activeSheet": table.active_sheet,
        "branding": {
            "title": default_title,
            "subtitle": (
                f"Auto-analyzed {len(table.rows):,} rows across "
                f"{len(table.headers)} columns ({table.dropped_row_count} noisy rows cleaned)"
            ),
            "trendTitle": trend_title,
            "breakdownTitle": f"{primary_metric_name} by {primary_cat_name}",
            "tableTitle": f"{primary_cat_name} Performance Breakdown",
        },
        "schema": {
            "headers": table.headers,
            "dateCol": table.headers[date_col] if date_col is not None else None,
            "primaryMetric": primary_metric_name if primary_num is not None else None,
            "secondaryMetric": table.headers[secondary_num] if secondary_num is not None else None,
            "primaryCategory": primary_cat_name if primary_cat is not None else None,
            "rawRows": table.raw_row_count,
            "cleanedRows": len(table.rows),
            "droppedRows": table.dropped_row_count,
        },
        "kpis": kpis,
        "trend": {
            "labels": trend_labels,
            "values": trend_values,
            "metricLabel": primary_metric_name,
        },
        "breakdown": breakdown_rows,
        "previewRows": [
            [
                v.strftime("%Y-%m-%d") if isinstance(v, (datetime, date)) else v
                for v in row
            ]
            for row in table.rows[:15]
        ],
    }
    return table, payload


def encode_share_token(analysis: dict[str, Any]) -> str:
    """Compress a compact KPI snapshot into a URL-safe token for stateless Vercel links."""
    compact = {
        "filename": analysis.get("filename"),
        "activeSheet": analysis.get("activeSheet"),
        "branding": analysis.get("branding"),
        "schema": analysis.get("schema"),
        "kpis": analysis.get("kpis"),
        "trend": analysis.get("trend"),
        "breakdown": analysis.get("breakdown"),
        "previewRows": analysis.get("previewRows", [])[:10],
    }
    raw = json.dumps(compact, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
    compressed = zlib.compress(raw, level=9)
    return base64.urlsafe_b64encode(compressed).decode("ascii").rstrip("=")


def decode_share_token(token: str) -> dict[str, Any]:
    """Decode a URL-safe compressed KPI snapshot token."""
    padded = token + "=" * (-len(token) % 4)
    raw = zlib.decompress(base64.urlsafe_b64decode(padded.encode("ascii")))
    return json.loads(raw.decode("utf-8"))
