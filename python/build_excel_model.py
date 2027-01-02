"""Build a formatted, formula-driven Excel revenue recovery model from MySQL views.

Connects to ``ecommerce_retention`` via ``DB_URI`` in ``.env``, queries:
  - vw_cohort_retention
  - vw_rfm_segments
  - vw_revenue_leakage

Outputs ``excel/revenue_recovery_model.xlsx`` with 4 tabs:
  1. Executive_Summary
  2. Cohort_Matrix
  3. RFM_Summary
  4. Leakage_By_Category

Excel 2019+ compatibility: uses only classic functions (SUM, SUMIF,
INDEX/MATCH, IFERROR, SUMPRODUCT, and basic arithmetic). No dynamic-array
or Excel 365-only functions.
"""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any

import dotenv
import openpyxl
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from sqlalchemy import create_engine, text


# ---------------------------------------------------------------------------
# Paths & Styling Palette
# ---------------------------------------------------------------------------
REPO_ROOT = Path(__file__).resolve().parent.parent
OUTPUT_PATH = REPO_ROOT / "excel" / "revenue_recovery_model.xlsx"

NAVY_DARK = "1B365D"
NAVY_MED = "2C5282"
SLATE_LIGHT = "EAF0F6"
ZEBRA_FILL = "F7FAFC"
TOTAL_FILL = "E2E8F0"
INPUT_FILL = "FFF9E6"
WHITE = "FFFFFF"
BORDER_COLOR = "CBD5E1"
GREEN_LIGHT = "D9EAD3"
GREEN_DARK = "276749"
GREEN_MID = "68D391"
TEXT_DARK = "1A202C"
TEXT_MUTED = "4A5568"

FONT_FAMILY = "Calibri"

FONT_BANNER = Font(name=FONT_FAMILY, size=15, bold=True, color=WHITE)
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color=NAVY_DARK)
FONT_SECTION = Font(name=FONT_FAMILY, size=11, bold=True, color=WHITE)
FONT_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color=WHITE)
FONT_BODY = Font(name=FONT_FAMILY, size=10, color=TEXT_DARK)
FONT_BODY_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color=TEXT_DARK)
FONT_NOTE = Font(name=FONT_FAMILY, size=9, italic=True, color=TEXT_MUTED)
FONT_TOTAL = Font(name=FONT_FAMILY, size=10, bold=True, color=NAVY_DARK)
FONT_KPI_VAL = Font(name=FONT_FAMILY, size=11, bold=True, color=NAVY_DARK)

FILL_BANNER = PatternFill("solid", fgColor=NAVY_DARK)
FILL_SUBTITLE = PatternFill("solid", fgColor=SLATE_LIGHT)
FILL_SECTION = PatternFill("solid", fgColor=NAVY_MED)
FILL_HEADER = PatternFill("solid", fgColor=NAVY_DARK)
FILL_ZEBRA = PatternFill("solid", fgColor=ZEBRA_FILL)
FILL_TOTAL = PatternFill("solid", fgColor=TOTAL_FILL)
FILL_WHITE = PatternFill("solid", fgColor=WHITE)
FILL_PARAM = PatternFill("solid", fgColor=INPUT_FILL)

THIN_SIDE = Side(style="thin", color=BORDER_COLOR)
NAVY_MED_SIDE = Side(style="medium", color=NAVY_DARK)
DOUBLE_SIDE = Side(style="double", color=NAVY_DARK)
TOP_THIN_NAVY = Side(style="thin", color=NAVY_DARK)

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_HEADER = Border(left=THIN_SIDE, right=THIN_SIDE, top=NAVY_MED_SIDE, bottom=NAVY_MED_SIDE)
BORDER_TOTAL = Border(left=THIN_SIDE, right=THIN_SIDE, top=TOP_THIN_NAVY, bottom=DOUBLE_SIDE)

ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_HEADER = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_CURRENCY = "#,##0.00"
FMT_PERCENT = "0.00%"
FMT_INT = "#,##0"
FMT_SCORE = "0.00"


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def weighted_avg(series: pd.Series, weights: pd.Series) -> float | None:
    """Order-weighted average ignoring null values in both numerator & denominator."""
    mask = series.notna() & weights.notna() & (weights > 0)
    if not mask.any():
        return None
    return float((series[mask].astype(float) * weights[mask].astype(float)).sum() / weights[mask].astype(float).sum())


def load_views_from_mysql() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Load the 3 analytical views from MySQL using DB_URI from .env."""
    dotenv.load_dotenv(REPO_ROOT / ".env")
    db_uri = os.environ.get("DB_URI")
    if not db_uri:
        raise RuntimeError("DB_URI not found in environment or .env file.")

    engine = create_engine(db_uri)
    with engine.connect() as conn:
        df_cohort = pd.read_sql(text("SELECT * FROM vw_cohort_retention"), conn)
        df_rfm = pd.read_sql(text("SELECT * FROM vw_rfm_segments"), conn)
        df_leakage = pd.read_sql(text("SELECT * FROM vw_revenue_leakage"), conn)
    engine.dispose()
    return df_cohort, df_rfm, df_leakage


def update_width(widths: dict[int, float], col_idx: int, text_value: Any, min_w: float = 10.0) -> None:
    """Track maximum rendered width per column index (1-based)."""
    if text_value is None:
        return
    length = float(len(str(text_value)))
    current = widths.get(col_idx, min_w)
    if length > current:
        widths[col_idx] = length


def apply_widths(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    widths: dict[int, float],
    min_width: float = 10.0,
    max_width: float = 44.0,
    padding: float = 4.0,
) -> None:
    """Apply tracked auto-fitted widths with sensible bounds."""
    for col_idx, raw_w in widths.items():
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = min(max(raw_w + padding, min_width), max_width)


def style_header_row(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    row: int,
    headers: list[str],
    widths: dict[int, float],
    start_col: int = 1,
    height: float = 28.0,
) -> None:
    """Write and style a dark-navy header row."""
    ws.row_dimensions[row].height = height
    for offset, title in enumerate(headers):
        col = start_col + offset
        cell = ws.cell(row=row, column=col, value=title)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_HEADER
        cell.border = BORDER_HEADER
        # Account for wrapped two-line headers cleanly.
        longest_line = max((len(part) for part in str(title).split("\n")), default=10)
        update_width(widths, col, " " * longest_line, min_w=12.0)


# ---------------------------------------------------------------------------
# Tab Builders
# ---------------------------------------------------------------------------
def build_cohort_matrix_tab(wb: openpyxl.Workbook, df_cohort: pd.DataFrame) -> int:
    """Build Tab 2: Cohort_Matrix. Returns number of cohort rows written."""
    ws = wb.create_sheet(title="Cohort_Matrix")
    widths: dict[int, float] = {}

    df = df_cohort.copy()
    df["cohort_ym"] = pd.to_datetime(df["cohort_month"]).dt.strftime("%Y-%m")
    # Convert 0-100 scale from MySQL to 0-1 decimal for Excel's 0.00% format.
    df["retention_dec"] = df["retention_rate_pct"].astype(float) / 100.0

    cohort_sizes = (
        df.groupby("cohort_ym", as_index=False)["cohort_size"]
        .first()
        .sort_values("cohort_ym")
        .reset_index(drop=True)
    )
    pivot = (
        df[df["months_since_first_purchase"].between(0, 12)]
        .pivot(index="cohort_ym", columns="months_since_first_purchase", values="retention_dec")
        .reindex(columns=list(range(13)))
    )

    headers = ["Cohort Month", "Cohort Size"] + [f"Month {m}" for m in range(13)]
    style_header_row(ws, 1, headers, widths)

    for idx, row_data in cohort_sizes.iterrows():
        r = 2 + idx
        cohort_ym = row_data["cohort_ym"]
        size = int(row_data["cohort_size"])
        fill = FILL_ZEBRA if idx % 2 == 1 else FILL_WHITE
        ws.row_dimensions[r].height = 19.0

        c_month = ws.cell(row=r, column=1, value=cohort_ym)
        c_month.font = FONT_BODY_BOLD
        c_month.fill = fill
        c_month.alignment = ALIGN_CENTER
        c_month.border = BORDER_CELL
        update_width(widths, 1, cohort_ym)

        c_size = ws.cell(row=r, column=2, value=size)
        c_size.font = FONT_BODY
        c_size.fill = fill
        c_size.alignment = ALIGN_RIGHT
        c_size.number_format = FMT_INT
        c_size.border = BORDER_CELL
        update_width(widths, 2, f"{size:,}")

        for m in range(13):
            col = 3 + m
            val = pivot.loc[cohort_ym, m] if cohort_ym in pivot.index else None
            cell = ws.cell(row=r, column=col)
            if pd.notna(val):
                cell.value = float(val)
                cell.number_format = FMT_PERCENT
                update_width(widths, col, "100.00%")
            else:
                cell.value = None
            cell.font = FONT_BODY_BOLD if m == 0 else FONT_BODY
            cell.fill = FILL_SUBTITLE if m == 0 else fill
            cell.alignment = ALIGN_RIGHT
            cell.border = BORDER_CELL

    last_row = 1 + len(cohort_sizes)
    if len(cohort_sizes) > 0:
        # 3-color conditional formatting scale on Months 1–12 (D2:O{last_row}).
        # Uses percentile mid/end points so typical Olist repeat rates (0.1%-0.6%)
        # remain clearly differentiated despite the single-customer 2016-12 outlier.
        scale_rule = ColorScaleRule(
            start_type="min",
            start_color=WHITE,
            mid_type="percentile",
            mid_value=50,
            mid_color=GREEN_LIGHT,
            end_type="percentile",
            end_value=95,
            end_color=GREEN_DARK,
        )
        ws.conditional_formatting.add(f"D2:O{last_row}", scale_rule)

    ws.freeze_panes = "C2"
    ws.sheet_view.showGridLines = True
    apply_widths(ws, widths, min_width=10.5, max_width=18.0, padding=3.0)
    return len(cohort_sizes)


def build_rfm_summary_tab(wb: openpyxl.Workbook, df_rfm: pd.DataFrame) -> tuple[int, int]:
    """Build Tab 3: RFM_Summary. Returns (last_data_row, total_row)."""
    ws = wb.create_sheet(title="RFM_Summary")
    widths: dict[int, float] = {}

    summary = (
        df_rfm.groupby("rfm_segment", as_index=False)
        .agg(
            customer_count=("customer_unique_id", "count"),
            total_revenue=("monetary", "sum"),
        )
        .sort_values("total_revenue", ascending=False)
        .reset_index(drop=True)
    )

    headers = [
        "RFM Segment",
        "Customer Count",
        "% of Customers",
        "Total Revenue (R$)",
        "% of Revenue",
        "Avg Spend (R$)",
    ]
    style_header_row(ws, 1, headers, widths)

    last_data_row = 1 + len(summary)
    total_row = last_data_row + 1

    for idx, row_data in summary.iterrows():
        r = 2 + idx
        fill = FILL_ZEBRA if idx % 2 == 1 else FILL_WHITE
        ws.row_dimensions[r].height = 20.0

        seg = str(row_data["rfm_segment"])
        cust_cnt = int(row_data["customer_count"])
        tot_rev = float(row_data["total_revenue"])

        c_seg = ws.cell(row=r, column=1, value=seg)
        c_seg.font = FONT_BODY_BOLD
        c_seg.fill = fill
        c_seg.alignment = ALIGN_LEFT
        c_seg.border = BORDER_CELL
        update_width(widths, 1, seg)

        c_cnt = ws.cell(row=r, column=2, value=cust_cnt)
        c_cnt.font = FONT_BODY
        c_cnt.fill = fill
        c_cnt.alignment = ALIGN_RIGHT
        c_cnt.number_format = FMT_INT
        c_cnt.border = BORDER_CELL
        update_width(widths, 2, f"{cust_cnt:,}")

        c_cpct = ws.cell(row=r, column=3, value=f"=IFERROR(B{r}/$B${total_row},0)")
        c_cpct.font = FONT_BODY
        c_cpct.fill = fill
        c_cpct.alignment = ALIGN_RIGHT
        c_cpct.number_format = FMT_PERCENT
        c_cpct.border = BORDER_CELL
        update_width(widths, 3, "100.00%")

        c_rev = ws.cell(row=r, column=4, value=tot_rev)
        c_rev.font = FONT_BODY
        c_rev.fill = fill
        c_rev.alignment = ALIGN_RIGHT
        c_rev.number_format = FMT_CURRENCY
        c_rev.border = BORDER_CELL
        update_width(widths, 4, f"{tot_rev:,.2f}")

        c_rpct = ws.cell(row=r, column=5, value=f"=IFERROR(D{r}/$D${total_row},0)")
        c_rpct.font = FONT_BODY
        c_rpct.fill = fill
        c_rpct.alignment = ALIGN_RIGHT
        c_rpct.number_format = FMT_PERCENT
        c_rpct.border = BORDER_CELL
        update_width(widths, 5, "100.00%")

        c_avg = ws.cell(row=r, column=6, value=f"=IFERROR(D{r}/B{r},0)")
        c_avg.font = FONT_BODY
        c_avg.fill = fill
        c_avg.alignment = ALIGN_RIGHT
        c_avg.number_format = FMT_CURRENCY
        c_avg.border = BORDER_CELL
        update_width(widths, 6, f"{tot_rev / max(cust_cnt, 1):,.2f}")

    # Total row
    ws.row_dimensions[total_row].height = 22.0
    total_cells = [
        (1, "Total", ALIGN_LEFT, None),
        (2, f"=SUM(B2:B{last_data_row})", ALIGN_RIGHT, FMT_INT),
        (3, f"=SUM(C2:C{last_data_row})", ALIGN_RIGHT, FMT_PERCENT),
        (4, f"=SUM(D2:D{last_data_row})", ALIGN_RIGHT, FMT_CURRENCY),
        (5, f"=SUM(E2:E{last_data_row})", ALIGN_RIGHT, FMT_PERCENT),
        (6, f"=IFERROR(D{total_row}/B{total_row},0)", ALIGN_RIGHT, FMT_CURRENCY),
    ]
    for col, val, align, num_fmt in total_cells:
        cell = ws.cell(row=total_row, column=col, value=val)
        cell.font = FONT_TOTAL
        cell.fill = FILL_TOTAL
        cell.alignment = align
        cell.border = BORDER_TOTAL
        if num_fmt:
            cell.number_format = num_fmt

    update_width(widths, 2, f"{int(summary['customer_count'].sum()):,}")
    update_width(widths, 4, f"{float(summary['total_revenue'].sum()):,.2f}")

    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = True
    apply_widths(ws, widths, min_width=14.0, max_width=30.0, padding=4.0)
    return last_data_row, total_row


def build_leakage_by_category_tab(wb: openpyxl.Workbook, df_leakage: pd.DataFrame) -> tuple[int, int, list[dict[str, Any]]]:
    """Build Tab 4: Leakage_By_Category. Returns (last_data_row, total_row, top5_preview)."""
    ws = wb.create_sheet(title="Leakage_By_Category")
    widths: dict[int, float] = {}

    df = df_leakage.copy()
    records: list[dict[str, Any]] = []
    for cat, grp in df.groupby("category", dropna=False):
        cat_name = "uncategorized" if pd.isna(cat) else str(cat)
        # Weight monthly percentages/scores by total_orders, excluding null rows from both sides.
        late_rate_pct = weighted_avg(grp["late_delivery_rate_pct"], grp["total_orders"])
        avg_review = weighted_avg(grp["avg_review_score"], grp["total_orders"])
        records.append(
            {
                "category": cat_name,
                "total_orders": int(grp["total_orders"].sum()),
                "gross_gmv": float(grp["gross_gmv"].sum()),
                "realized_revenue": float(grp["realized_revenue"].sum()),
                "canceled_leakage": float(grp["canceled_leakage"].sum()),
                "late_delivery_at_risk_rev": float(grp["late_delivery_at_risk_rev"].sum()),
                "low_review_at_risk_rev": float(grp["low_review_at_risk_rev"].sum()),
                # Divide 0-100 scale by 100.0 for Excel 0.00% format.
                "late_rate_dec": (late_rate_pct / 100.0) if late_rate_pct is not None else None,
                "avg_review_score": avg_review,
            }
        )

    cat_df = (
        pd.DataFrame(records)
        .sort_values("late_delivery_at_risk_rev", ascending=False)
        .reset_index(drop=True)
    )

    headers = [
        "Category",
        "Total Orders",
        "Gross GMV (R$)",
        "Realized Revenue (R$)",
        "Canceled Leakage (R$)",
        "Late-Delivery At-Risk Rev (R$)",
        "Low-Review At-Risk Rev (R$)",
        "Late Rate %",
        "Avg Review Score",
    ]
    style_header_row(ws, 1, headers, widths)

    last_data_row = 1 + len(cat_df)
    total_row = last_data_row + 1

    for idx, row_data in cat_df.iterrows():
        r = 2 + idx
        fill = FILL_ZEBRA if idx % 2 == 1 else FILL_WHITE
        ws.row_dimensions[r].height = 19.0

        row_specs = [
            (1, row_data["category"], ALIGN_LEFT, None, FONT_BODY_BOLD),
            (2, int(row_data["total_orders"]), ALIGN_RIGHT, FMT_INT, FONT_BODY),
            (3, float(row_data["gross_gmv"]), ALIGN_RIGHT, FMT_CURRENCY, FONT_BODY),
            (4, float(row_data["realized_revenue"]), ALIGN_RIGHT, FMT_CURRENCY, FONT_BODY),
            (5, float(row_data["canceled_leakage"]), ALIGN_RIGHT, FMT_CURRENCY, FONT_BODY),
            (6, float(row_data["late_delivery_at_risk_rev"]), ALIGN_RIGHT, FMT_CURRENCY, FONT_BODY),
            (7, float(row_data["low_review_at_risk_rev"]), ALIGN_RIGHT, FMT_CURRENCY, FONT_BODY),
            (8, row_data["late_rate_dec"], ALIGN_RIGHT, FMT_PERCENT, FONT_BODY),
            (9, row_data["avg_review_score"], ALIGN_RIGHT, FMT_SCORE, FONT_BODY),
        ]
        for col, val, align, num_fmt, font in row_specs:
            cell = ws.cell(row=r, column=col, value=val)
            cell.font = font
            cell.fill = fill
            cell.alignment = align
            cell.border = BORDER_CELL
            if num_fmt and val is not None:
                cell.number_format = num_fmt
            if val is not None:
                if num_fmt == FMT_CURRENCY:
                    update_width(widths, col, f"{val:,.2f}")
                elif num_fmt == FMT_INT:
                    update_width(widths, col, f"{val:,}")
                elif num_fmt == FMT_PERCENT:
                    update_width(widths, col, "100.00%")
                elif num_fmt == FMT_SCORE:
                    update_width(widths, col, "5.00")
                else:
                    update_width(widths, col, val)

    # Formula-driven Total row with SUMPRODUCT order-weighted averages.
    # SUMIF(range, ">=0", orders) excludes any blank/null category rows from the denominator.
    ws.row_dimensions[total_row].height = 22.0
    total_specs = [
        (1, "Total", ALIGN_LEFT, None),
        (2, f"=SUM(B2:B{last_data_row})", ALIGN_RIGHT, FMT_INT),
        (3, f"=SUM(C2:C{last_data_row})", ALIGN_RIGHT, FMT_CURRENCY),
        (4, f"=SUM(D2:D{last_data_row})", ALIGN_RIGHT, FMT_CURRENCY),
        (5, f"=SUM(E2:E{last_data_row})", ALIGN_RIGHT, FMT_CURRENCY),
        (6, f"=SUM(F2:F{last_data_row})", ALIGN_RIGHT, FMT_CURRENCY),
        (7, f"=SUM(G2:G{last_data_row})", ALIGN_RIGHT, FMT_CURRENCY),
        (
            8,
            f'=IFERROR(SUMPRODUCT(B2:B{last_data_row},H2:H{last_data_row})/SUMIF(H2:H{last_data_row},">=0",B2:B{last_data_row}),0)',
            ALIGN_RIGHT,
            FMT_PERCENT,
        ),
        (
            9,
            f'=IFERROR(SUMPRODUCT(B2:B{last_data_row},I2:I{last_data_row})/SUMIF(I2:I{last_data_row},">=0",B2:B{last_data_row}),0)',
            ALIGN_RIGHT,
            FMT_SCORE,
        ),
    ]
    for col, val, align, num_fmt in total_specs:
        cell = ws.cell(row=total_row, column=col, value=val)
        cell.font = FONT_TOTAL
        cell.fill = FILL_TOTAL
        cell.alignment = align
        cell.border = BORDER_TOTAL
        if num_fmt:
            cell.number_format = num_fmt

    update_width(widths, 2, f"{int(cat_df['total_orders'].sum()):,}")
    update_width(widths, 3, f"{float(cat_df['gross_gmv'].sum()):,.2f}")
    update_width(widths, 4, f"{float(cat_df['realized_revenue'].sum()):,.2f}")
    update_width(widths, 5, f"{float(cat_df['canceled_leakage'].sum()):,.2f}")
    update_width(widths, 6, f"{float(cat_df['late_delivery_at_risk_rev'].sum()):,.2f}")
    update_width(widths, 7, f"{float(cat_df['low_review_at_risk_rev'].sum()):,.2f}")

    # Exclude Total row from auto-filter so sorting never moves it.
    ws.auto_filter.ref = f"A1:I{last_data_row}"
    ws.freeze_panes = "B2"
    ws.sheet_view.showGridLines = True
    apply_widths(ws, widths, min_width=13.0, max_width=40.0, padding=3.5)

    top5_preview = cat_df.head(5).to_dict(orient="records")
    return last_data_row, total_row, top5_preview


def build_executive_summary_tab(
    wb: openpyxl.Workbook,
    rfm_last_row: int,
    leak_last_row: int,
    top5_count: int,
) -> None:
    """Build Tab 1: Executive_Summary (active sheet, gridlines hidden)."""
    ws = wb.active
    ws.title = "Executive_Summary"
    ws.views.sheetView[0].showGridLines = False

    widths: dict[int, float] = {1: 36, 2: 20, 3: 18, 4: 18, 5: 18, 6: 18}

    # Banner
    ws.merge_cells("A1:F1")
    ws.row_dimensions[1].height = 34.0
    c_title = ws["A1"]
    c_title.value = "E-Commerce Retention & Revenue Recovery Model"
    c_title.font = FONT_BANNER
    c_title.fill = FILL_BANNER
    c_title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, 7):
        ws.cell(row=1, column=col).fill = FILL_BANNER

    ws.merge_cells("A2:F2")
    ws.row_dimensions[2].height = 20.0
    c_sub = ws["A2"]
    c_sub.value = "Olist Brazilian E-Commerce  |  Live Formula-Driven Summary & Recovery Scenarios  |  Currency: R$"
    c_sub.font = FONT_SUBTITLE
    c_sub.fill = FILL_SUBTITLE
    c_sub.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, 7):
        ws.cell(row=2, column=col).fill = FILL_SUBTITLE

    ws.row_dimensions[3].height = 10.0

    # ------------------------------------------------------------------
    # Section 1: Core KPI Summary
    # ------------------------------------------------------------------
    ws.merge_cells("A4:F4")
    ws.row_dimensions[4].height = 24.0
    sec1 = ws["A4"]
    sec1.value = "1. Core Business & Retention KPIs"
    sec1.font = FONT_SECTION
    sec1.fill = FILL_SECTION
    sec1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, 7):
        ws.cell(row=4, column=col).fill = FILL_SECTION

    style_header_row(ws, 5, ["KPI", "Value"], widths, start_col=1, height=24.0)
    ws.merge_cells("C5:F5")
    c_note_hdr = ws["C5"]
    c_note_hdr.value = "Definition / Live Formula Source"
    c_note_hdr.font = FONT_HEADER
    c_note_hdr.fill = FILL_HEADER
    c_note_hdr.alignment = ALIGN_HEADER
    for col in range(3, 7):
        ws.cell(row=5, column=col).fill = FILL_HEADER
        ws.cell(row=5, column=col).border = BORDER_HEADER

    kpi_rows = [
        (
            "Gross GMV (R$)",
            f"=SUM(Leakage_By_Category!C2:C{leak_last_row})",
            FMT_CURRENCY,
            "Total order-item value across all order statuses (Leakage_By_Category)",
        ),
        (
            "Realized Revenue (R$)",
            f"=SUM(Leakage_By_Category!D2:D{leak_last_row})",
            FMT_CURRENCY,
            "Order-item value for delivered orders only (Leakage_By_Category)",
        ),
        (
            "Canceled Leakage (R$)",
            f"=SUM(Leakage_By_Category!E2:E{leak_last_row})",
            FMT_CURRENCY,
            "Order-item value lost to canceled & unavailable orders (Leakage_By_Category)",
        ),
        (
            "Late-Delivery At-Risk Revenue (R$)",
            f"=SUM(Leakage_By_Category!F2:F{leak_last_row})",
            FMT_CURRENCY,
            "Delivered revenue on orders arriving past estimated date (Leakage_By_Category)",
        ),
        (
            "Total Delivered Customers",
            f"=SUM(RFM_Summary!B2:B{rfm_last_row})",
            FMT_INT,
            "Unique customers with >= 1 delivered order (RFM_Summary)",
        ),
        (
            "Repeat Customers (Champions + Loyal Repeat)",
            (
                f'=SUMIF(RFM_Summary!A2:A{rfm_last_row},"Champions",RFM_Summary!B2:B{rfm_last_row})'
                f'+SUMIF(RFM_Summary!A2:A{rfm_last_row},"Loyal Repeat",RFM_Summary!B2:B{rfm_last_row})'
            ),
            FMT_INT,
            "Customers with frequency >= 2 delivered orders (SUMIF on RFM_Summary)",
        ),
        (
            "Repeat Rate %",
            "=IFERROR(B11/B10,0)",
            FMT_PERCENT,
            "Repeat Customers / Total Delivered Customers",
        ),
    ]

    for idx, (label, formula, num_fmt, desc) in enumerate(kpi_rows):
        r = 6 + idx
        fill = FILL_ZEBRA if idx % 2 == 1 else FILL_WHITE
        ws.row_dimensions[r].height = 21.0

        c_lbl = ws.cell(row=r, column=1, value=label)
        c_lbl.font = FONT_BODY_BOLD
        c_lbl.fill = fill
        c_lbl.alignment = ALIGN_LEFT
        c_lbl.border = BORDER_CELL
        update_width(widths, 1, label)

        c_val = ws.cell(row=r, column=2, value=formula)
        c_val.font = FONT_KPI_VAL
        c_val.fill = fill
        c_val.alignment = ALIGN_RIGHT
        c_val.number_format = num_fmt
        c_val.border = BORDER_CELL

        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        c_desc = ws.cell(row=r, column=3, value=desc)
        c_desc.font = FONT_NOTE
        c_desc.fill = fill
        c_desc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for col in range(3, 7):
            ws.cell(row=r, column=col).fill = fill
            ws.cell(row=r, column=col).border = BORDER_CELL

    ws.row_dimensions[13].height = 14.0

    # ------------------------------------------------------------------
    # Section 2: What-If Sensitivity Table 1 — Big-Ticket One-Timer Recovery
    # ------------------------------------------------------------------
    ws.merge_cells("A14:E14")
    ws.row_dimensions[14].height = 24.0
    sec2 = ws["A14"]
    sec2.value = "2. What-If Scenario 1: Big-Ticket One-Timer Recovery (Incremental Revenue, R$)"
    sec2.font = FONT_SECTION
    sec2.fill = FILL_SECTION
    sec2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, 6):
        ws.cell(row=14, column=col).fill = FILL_SECTION

    # Dynamic inputs pulled from RFM_Summary (classic SUMIF & INDEX/MATCH)
    ws.row_dimensions[15].height = 20.0
    c_p1_lbl = ws.cell(row=15, column=1, value="Big-Ticket One-Timers (Customer Count)")
    c_p1_lbl.font = FONT_BODY_BOLD
    c_p1_lbl.fill = FILL_PARAM
    c_p1_lbl.alignment = ALIGN_LEFT
    c_p1_lbl.border = BORDER_CELL

    c_p1_val = ws.cell(
        row=15,
        column=2,
        value=f'=SUMIF(RFM_Summary!A2:A{rfm_last_row},"Big-Ticket One-Timers",RFM_Summary!B2:B{rfm_last_row})',
    )
    c_p1_val.font = FONT_KPI_VAL
    c_p1_val.fill = FILL_PARAM
    c_p1_val.alignment = ALIGN_RIGHT
    c_p1_val.number_format = FMT_INT
    c_p1_val.border = BORDER_CELL

    ws.merge_cells("C15:E15")
    c_p1_note = ws.cell(row=15, column=3, value="Dynamic lookup from RFM_Summary (SUMIF)")
    c_p1_note.font = FONT_NOTE
    c_p1_note.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(3, 6):
        ws.cell(row=15, column=col).border = BORDER_CELL

    ws.row_dimensions[16].height = 20.0
    c_p2_lbl = ws.cell(row=16, column=1, value="Avg Monetary Value (R$)")
    c_p2_lbl.font = FONT_BODY_BOLD
    c_p2_lbl.fill = FILL_PARAM
    c_p2_lbl.alignment = ALIGN_LEFT
    c_p2_lbl.border = BORDER_CELL

    c_p2_val = ws.cell(
        row=16,
        column=2,
        value=(
            f'=IFERROR(INDEX(RFM_Summary!F2:F{rfm_last_row},'
            f'MATCH("Big-Ticket One-Timers",RFM_Summary!A2:A{rfm_last_row},0)),0)'
        ),
    )
    c_p2_val.font = FONT_KPI_VAL
    c_p2_val.fill = FILL_PARAM
    c_p2_val.alignment = ALIGN_RIGHT
    c_p2_val.number_format = FMT_CURRENCY
    c_p2_val.border = BORDER_CELL

    ws.merge_cells("C16:E16")
    c_p2_note = ws.cell(row=16, column=3, value="Dynamic lookup from RFM_Summary (INDEX/MATCH)")
    c_p2_note.font = FONT_NOTE
    c_p2_note.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(3, 6):
        ws.cell(row=16, column=col).border = BORDER_CELL

    ws.row_dimensions[17].height = 8.0

    # Super-header for columns
    ws.row_dimensions[18].height = 20.0
    ws.cell(row=18, column=1, value="").fill = FILL_HEADER
    ws.cell(row=18, column=1).border = BORDER_HEADER
    ws.merge_cells("B18:E18")
    c_aov_hdr = ws.cell(row=18, column=2, value="Repeat AOV Retention Rate")
    c_aov_hdr.font = FONT_HEADER
    c_aov_hdr.fill = FILL_HEADER
    c_aov_hdr.alignment = ALIGN_CENTER
    for col in range(2, 6):
        ws.cell(row=18, column=col).fill = FILL_HEADER
        ws.cell(row=18, column=col).border = BORDER_HEADER

    # Sensitivity axes
    conv_rates = [0.02, 0.05, 0.08, 0.10, 0.15]
    aov_retentions = [0.60, 0.75, 0.90, 1.00]

    ws.row_dimensions[19].height = 23.0
    c_corner = ws.cell(row=19, column=1, value="Conversion Rate \\ AOV Retention")
    c_corner.font = FONT_HEADER
    c_corner.fill = FILL_HEADER
    c_corner.alignment = ALIGN_CENTER
    c_corner.border = BORDER_HEADER

    for j, aov_rate in enumerate(aov_retentions):
        col = 2 + j
        c_col = ws.cell(row=19, column=col, value=aov_rate)
        c_col.font = FONT_HEADER
        c_col.fill = FILL_HEADER
        c_col.alignment = ALIGN_CENTER
        c_col.number_format = FMT_PERCENT
        c_col.border = BORDER_HEADER

    for i, conv in enumerate(conv_rates):
        r = 20 + i
        ws.row_dimensions[r].height = 20.0
        c_row = ws.cell(row=r, column=1, value=conv)
        c_row.font = FONT_BODY_BOLD
        c_row.fill = FILL_SUBTITLE
        c_row.alignment = ALIGN_CENTER
        c_row.number_format = FMT_PERCENT
        c_row.border = BORDER_CELL

        for j in range(len(aov_retentions)):
            col = 2 + j
            col_ltr = get_column_letter(col)
            cell = ws.cell(row=r, column=col, value=f"=$B$15*$B$16*$A{r}*{col_ltr}$19")
            cell.font = FONT_BODY
            cell.alignment = ALIGN_RIGHT
            cell.number_format = FMT_CURRENCY
            cell.border = BORDER_CELL

    ws.conditional_formatting.add(
        "B20:E24",
        ColorScaleRule(
            start_type="min",
            start_color=WHITE,
            mid_type="percentile",
            mid_value=50,
            mid_color=GREEN_LIGHT,
            end_type="max",
            end_color=GREEN_MID,
        ),
    )

    ws.row_dimensions[25].height = 14.0

    # ------------------------------------------------------------------
    # Section 3: What-If Sensitivity Table 2 — Late-Delivery Risk Reduction
    # ------------------------------------------------------------------
    ws.merge_cells("A26:F26")
    ws.row_dimensions[26].height = 24.0
    sec3 = ws["A26"]
    sec3.value = "3. What-If Scenario 2: Late-Delivery Risk Reduction (At-Risk Revenue Protected, R$)"
    sec3.font = FONT_SECTION
    sec3.fill = FILL_SECTION
    sec3.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, 7):
        ws.cell(row=26, column=col).fill = FILL_SECTION

    # Super-header
    ws.row_dimensions[27].height = 20.0
    ws.merge_cells("A27:C27")
    c_top5_hdr = ws.cell(row=27, column=1, value="Top 5 Categories by Late-Delivery At-Risk Revenue")
    c_top5_hdr.font = FONT_HEADER
    c_top5_hdr.fill = FILL_HEADER
    c_top5_hdr.alignment = ALIGN_CENTER
    for col in range(1, 4):
        ws.cell(row=27, column=col).fill = FILL_HEADER
        ws.cell(row=27, column=col).border = BORDER_HEADER

    ws.merge_cells("D27:F27")
    c_red_hdr = ws.cell(row=27, column=4, value="Revenue Protected by % Reduction in Late Deliveries")
    c_red_hdr.font = FONT_HEADER
    c_red_hdr.fill = FILL_HEADER
    c_red_hdr.alignment = ALIGN_CENTER
    for col in range(4, 7):
        ws.cell(row=27, column=col).fill = FILL_HEADER
        ws.cell(row=27, column=col).border = BORDER_HEADER

    # Column headers (numeric reduction percentages in D28:F28)
    ws.row_dimensions[28].height = 24.0
    for col, label in [(1, "Category"), (2, "At-Risk Rev (R$)"), (3, "Late Rate %")]:
        c = ws.cell(row=28, column=col, value=label)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_HEADER
        c.border = BORDER_HEADER

    reductions = [0.25, 0.50, 0.75]
    for j, red in enumerate(reductions):
        col = 4 + j
        c = ws.cell(row=28, column=col, value=red)
        c.font = FONT_HEADER
        c.fill = FILL_HEADER
        c.alignment = ALIGN_CENTER
        c.number_format = FMT_PERCENT
        c.border = BORDER_HEADER

    n_top = min(5, top5_count)
    start_row = 29
    for i in range(n_top):
        r = start_row + i
        src_r = 2 + i
        fill = FILL_ZEBRA if i % 2 == 1 else FILL_WHITE
        ws.row_dimensions[r].height = 20.0

        c_cat = ws.cell(row=r, column=1, value=f"=Leakage_By_Category!A{src_r}")
        c_cat.font = FONT_BODY_BOLD
        c_cat.fill = fill
        c_cat.alignment = ALIGN_LEFT
        c_cat.border = BORDER_CELL

        c_risk = ws.cell(row=r, column=2, value=f"=Leakage_By_Category!F{src_r}")
        c_risk.font = FONT_BODY
        c_risk.fill = fill
        c_risk.alignment = ALIGN_RIGHT
        c_risk.number_format = FMT_CURRENCY
        c_risk.border = BORDER_CELL

        c_rate = ws.cell(row=r, column=3, value=f"=Leakage_By_Category!H{src_r}")
        c_rate.font = FONT_BODY
        c_rate.fill = fill
        c_rate.alignment = ALIGN_RIGHT
        c_rate.number_format = FMT_PERCENT
        c_rate.border = BORDER_CELL

        for j in range(len(reductions)):
            col = 4 + j
            col_ltr = get_column_letter(col)
            c_prot = ws.cell(row=r, column=col, value=f"=$B{r}*{col_ltr}$28")
            c_prot.font = FONT_BODY
            c_prot.fill = fill
            c_prot.alignment = ALIGN_RIGHT
            c_prot.number_format = FMT_CURRENCY
            c_prot.border = BORDER_CELL

    last_top_row = start_row + n_top - 1
    tot_top_row = last_top_row + 1
    ws.row_dimensions[tot_top_row].height = 22.0

    top5_total_specs = [
        (1, f"Top {n_top} Total", ALIGN_LEFT, None),
        (2, f"=SUM(B{start_row}:B{last_top_row})", ALIGN_RIGHT, FMT_CURRENCY),
        (
            3,
            (
                f"=IFERROR(SUMPRODUCT(Leakage_By_Category!B2:B{1 + n_top},"
                f"C{start_row}:C{last_top_row})/SUM(Leakage_By_Category!B2:B{1 + n_top}),0)"
            ),
            ALIGN_RIGHT,
            FMT_PERCENT,
        ),
        (4, f"=SUM(D{start_row}:D{last_top_row})", ALIGN_RIGHT, FMT_CURRENCY),
        (5, f"=SUM(E{start_row}:E{last_top_row})", ALIGN_RIGHT, FMT_CURRENCY),
        (6, f"=SUM(F{start_row}:F{last_top_row})", ALIGN_RIGHT, FMT_CURRENCY),
    ]
    for col, val, align, num_fmt in top5_total_specs:
        c = ws.cell(row=tot_top_row, column=col, value=val)
        c.font = FONT_TOTAL
        c.fill = FILL_TOTAL
        c.alignment = align
        c.border = BORDER_TOTAL
        if num_fmt:
            c.number_format = num_fmt

    ws.freeze_panes = "A4"
    apply_widths(ws, widths, min_width=17.0, max_width=44.0, padding=3.0)
    # Give column A extra breathing room for long KPI labels.
    ws.column_dimensions["A"].width = 43.0
    ws.column_dimensions["B"].width = 21.0
    ws.column_dimensions["C"].width = 18.0
    ws.column_dimensions["D"].width = 18.0
    ws.column_dimensions["E"].width = 18.0
    ws.column_dimensions["F"].width = 18.0


# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------
def main() -> None:
    print("Querying analytical views from MySQL ecommerce_retention...")
    df_cohort, df_rfm, df_leakage = load_views_from_mysql()
    print(
        f"Loaded rows -> vw_cohort_retention: {len(df_cohort):,}, "
        f"vw_rfm_segments: {len(df_rfm):,}, vw_revenue_leakage: {len(df_leakage):,}"
    )

    wb = openpyxl.Workbook()
    # Placeholder Executive_Summary sheet is created by Workbook(); populate data tabs first
    # so we know exact row boundaries for live cross-sheet formulas.
    n_cohorts = build_cohort_matrix_tab(wb, df_cohort)
    rfm_last_row, rfm_total_row = build_rfm_summary_tab(wb, df_rfm)
    leak_last_row, leak_total_row, top5 = build_leakage_by_category_tab(wb, df_leakage)
    build_executive_summary_tab(wb, rfm_last_row, leak_last_row, len(top5))

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT_PATH)

    print(f"Saved Excel workbook: {OUTPUT_PATH}")
    print(f"Tabs: {wb.sheetnames}")
    print(
        f"Data rows -> Cohort_Matrix: {n_cohorts} cohorts, "
        f"RFM_Summary: {rfm_last_row - 1} segments (Total row {rfm_total_row}), "
        f"Leakage_By_Category: {leak_last_row - 1} categories (Total row {leak_total_row})"
    )


if __name__ == "__main__":
    main()
