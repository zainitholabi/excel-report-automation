"""Turn a raw daily-sales CSV into a polished multi-sheet Excel report.

Design principles
-----------------
1. Validate before reporting: missing columns, negative amounts, and rows
   where ``net != gross - discount`` stop the run before anything is written.
2. Control-total gate: every total printed in the workbook (daily, channel,
   outlet) must tie back to the CSV totals exactly. If any sheet would
   disagree with the source, the run fails and no report is produced.
3. Audit trail: each report carries an ``Audit_Log`` sheet with a run id
   derived from the input file hash, so a report can always be traced back
   to the exact input that produced it.
"""

from __future__ import annotations

import argparse
import hashlib
import sys
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

REQUIRED_COLUMNS = [
    "date",
    "outlet",
    "channel",
    "transactions",
    "gross_amount",
    "discount",
    "net_amount",
]
AMOUNT_COLUMNS = ["gross_amount", "discount", "net_amount"]

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=14, color="1F4E79")
SECTION_FONT = Font(bold=True, size=11, color="1F4E79")
TOTAL_FONT = Font(bold=True)
IDR_FORMAT = '#,##0'
IDR_LABEL_FORMAT = '"IDR" #,##0'


class ValidationError(ValueError):
    """Raised when the input CSV fails validation."""


class ControlTotalError(RuntimeError):
    """Raised when report totals do not tie back to the source CSV."""


@dataclass(frozen=True)
class Aggregates:
    """All figures that will appear in the report, computed once."""

    total_transactions: int
    total_gross: int
    total_discount: int
    total_net: int
    by_channel: pd.DataFrame
    by_outlet: pd.DataFrame
    by_day: pd.DataFrame


def load_sales(csv_path: Path) -> pd.DataFrame:
    """Read and validate the raw sales CSV."""
    df = pd.read_csv(csv_path)

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValidationError(f"Missing required columns: {', '.join(missing)}")
    if df.empty:
        raise ValidationError("Input CSV contains no data rows")

    df = df[REQUIRED_COLUMNS].copy()
    df["date"] = pd.to_datetime(df["date"], errors="raise").dt.date

    for column in ["transactions", *AMOUNT_COLUMNS]:
        df[column] = pd.to_numeric(df[column], errors="raise")
        if (df[column] < 0).any():
            raise ValidationError(f"Column '{column}' contains negative values")

    if df["outlet"].isna().any() or df["channel"].isna().any():
        raise ValidationError("Outlet and channel must not be blank")

    mismatch = df[df["net_amount"] != df["gross_amount"] - df["discount"]]
    if not mismatch.empty:
        raise ValidationError(
            f"{len(mismatch)} row(s) where net_amount != gross_amount - discount"
        )

    return df


def aggregate(df: pd.DataFrame) -> Aggregates:
    def grouped(key: str) -> pd.DataFrame:
        result = (
            df.groupby(key, as_index=False)[
                ["transactions", "gross_amount", "discount", "net_amount"]
            ]
            .sum()
            .sort_values("net_amount", ascending=False)
            .reset_index(drop=True)
        )
        return result

    by_day = (
        df.groupby("date", as_index=False)[
            ["transactions", "gross_amount", "discount", "net_amount"]
        ]
        .sum()
        .sort_values("date")
        .reset_index(drop=True)
    )

    return Aggregates(
        total_transactions=int(df["transactions"].sum()),
        total_gross=int(df["gross_amount"].sum()),
        total_discount=int(df["discount"].sum()),
        total_net=int(df["net_amount"].sum()),
        by_channel=grouped("channel"),
        by_outlet=grouped("outlet"),
        by_day=by_day,
    )


def verify_control_totals(df: pd.DataFrame, agg: Aggregates) -> None:
    """Gate: every breakdown must tie back to the CSV totals exactly."""
    expected = {
        "transactions": int(df["transactions"].sum()),
        "gross_amount": int(df["gross_amount"].sum()),
        "discount": int(df["discount"].sum()),
        "net_amount": int(df["net_amount"].sum()),
    }
    breakdowns = {
        "channel": agg.by_channel,
        "outlet": agg.by_outlet,
        "day": agg.by_day,
    }
    for name, frame in breakdowns.items():
        for column, total in expected.items():
            actual = int(frame[column].sum())
            if actual != total:
                raise ControlTotalError(
                    f"Control-total gate FAILED: {name} breakdown sums to "
                    f"{actual:,} for {column}, CSV total is {total:,}"
                )


def _style_header_row(sheet: Worksheet, row: int, columns: int) -> None:
    for col in range(1, columns + 1):
        cell = sheet.cell(row=row, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")


def _write_breakdown_table(
    sheet: Worksheet, title: str, start_row: int, frame: pd.DataFrame, key_label: str
) -> tuple[int, int]:
    """Write a grouped totals table.

    Returns (row after the table, header row) so callers can reference the
    table cells, e.g. for a chart.
    """
    sheet.cell(row=start_row, column=1, value=title).font = SECTION_FONT
    header_row = start_row + 1
    headers = [key_label, "Transactions", "Gross (IDR)", "Discount (IDR)", "Net (IDR)"]
    for col, header in enumerate(headers, start=1):
        sheet.cell(row=header_row, column=col, value=header)
    _style_header_row(sheet, header_row, len(headers))

    row = header_row + 1
    for record in frame.itertuples(index=False):
        sheet.cell(row=row, column=1, value=str(record[0]))
        for col, value in enumerate(record[1:], start=2):
            cell = sheet.cell(row=row, column=col, value=int(value))
            cell.number_format = IDR_FORMAT
        row += 1

    sheet.cell(row=row, column=1, value="TOTAL").font = TOTAL_FONT
    for col in range(2, 6):
        letter = get_column_letter(col)
        cell = sheet.cell(
            row=row, column=col, value=f"=SUM({letter}{header_row + 1}:{letter}{row - 1})"
        )
        cell.font = TOTAL_FONT
        cell.number_format = IDR_FORMAT
    return row + 2, header_row


def _build_summary_sheet(sheet: Worksheet, df: pd.DataFrame, agg: Aggregates) -> None:
    sheet.title = "Summary"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1
    sheet.print_title_rows = "1:2"

    sheet.merge_cells("A1:E1")
    sheet["A1"] = "Daily Sales Report — Summary"
    sheet["A1"].font = TITLE_FONT
    sheet.merge_cells("A2:E2")
    sheet["A2"] = (
        f"Period {df['date'].min()} to {df['date'].max()} · "
        f"{df['outlet'].nunique()} outlets · {df['channel'].nunique()} channels · "
        f"{len(df):,} source rows"
    )

    avg_ticket = agg.total_net // agg.total_transactions if agg.total_transactions else 0
    kpis = [
        ("Total transactions", agg.total_transactions, IDR_FORMAT),
        ("Gross sales", agg.total_gross, IDR_LABEL_FORMAT),
        ("Total discount", agg.total_discount, IDR_LABEL_FORMAT),
        ("Net sales", agg.total_net, IDR_LABEL_FORMAT),
        ("Average net ticket", avg_ticket, IDR_LABEL_FORMAT),
        ("Trading days", int(df["date"].nunique()), IDR_FORMAT),
    ]
    sheet.cell(row=4, column=1, value="Key figures").font = SECTION_FONT
    row = 5
    for label, value, fmt in kpis:
        sheet.cell(row=row, column=1, value=label)
        cell = sheet.cell(row=row, column=2, value=value)
        cell.number_format = fmt
        cell.font = TOTAL_FONT
        row += 1

    row, channel_header = _write_breakdown_table(
        sheet, "Net sales by channel", row + 1, agg.by_channel, "Channel"
    )
    row, _ = _write_breakdown_table(sheet, "Net sales by outlet", row, agg.by_outlet, "Outlet")

    # Native bar chart: net sales by channel, referencing the table above.
    chart = BarChart()
    chart.type = "col"
    chart.title = "Net sales by channel (IDR)"
    chart.y_axis.numFmt = '#,##0'
    chart.legend = None
    chart.height = 7.5
    chart.width = 14
    data = Reference(
        sheet, min_col=5, min_row=channel_header,
        max_row=channel_header + len(agg.by_channel),
    )
    categories = Reference(
        sheet, min_col=1, min_row=channel_header + 1,
        max_row=channel_header + len(agg.by_channel),
    )
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)
    sheet.add_chart(chart, f"A{row + 1}")

    widths = [28, 16, 18, 18, 18]
    for col, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(col)].width = width


def _build_daily_sheet(sheet: Worksheet, agg: Aggregates) -> None:
    sheet.title = "Daily"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "portrait"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "1:1"

    headers = ["Date", "Transactions", "Gross (IDR)", "Discount (IDR)", "Net (IDR)", "Avg net ticket (IDR)"]
    for col, header in enumerate(headers, start=1):
        sheet.cell(row=1, column=col, value=header)
    _style_header_row(sheet, 1, len(headers))

    row = 2
    for record in agg.by_day.itertuples(index=False):
        day, transactions, gross, discount, net = record
        sheet.cell(row=row, column=1, value=day).number_format = "yyyy-mm-dd"
        for col, value in enumerate([transactions, gross, discount, net], start=2):
            cell = sheet.cell(row=row, column=col, value=int(value))
            cell.number_format = IDR_FORMAT
        avg = int(net) // int(transactions) if transactions else 0
        cell = sheet.cell(row=row, column=6, value=avg)
        cell.number_format = IDR_FORMAT
        row += 1

    sheet.cell(row=row, column=1, value="TOTAL").font = TOTAL_FONT
    for col in range(2, 6):
        letter = get_column_letter(col)
        cell = sheet.cell(row=row, column=col, value=f"=SUM({letter}2:{letter}{row - 1})")
        cell.font = TOTAL_FONT
        cell.number_format = IDR_FORMAT

    last_data_row = row - 1
    sheet.auto_filter.ref = f"A1:F{last_data_row}"
    sheet.freeze_panes = "A2"
    sheet.conditional_formatting.add(
        f"E2:E{last_data_row}",
        ColorScaleRule(
            start_type="min", start_color="F8696B",
            mid_type="percentile", mid_value=50, mid_color="FFEB84",
            end_type="max", end_color="63BE7B",
        ),
    )
    sheet.conditional_formatting.add(
        f"B2:B{last_data_row}",
        DataBarRule(start_type="num", start_value=0,
                    end_type="max", color="638EC6"),
    )

    widths = [14, 15, 18, 16, 18, 20]
    for col, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(col)].width = width


def _build_audit_sheet(
    sheet: Worksheet, csv_path: Path, df: pd.DataFrame, agg: Aggregates, run_id: str
) -> None:
    sheet.title = "Audit_Log"
    sheet.merge_cells("A1:B1")
    sheet["A1"] = "Audit Log"
    sheet["A1"].font = TITLE_FONT

    entries: list[tuple[str, object]] = [
        ("Run ID (SHA-256 of input, first 12 chars)", run_id),
        ("Generated at (UTC)", datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")),
        ("Input file", csv_path.name),
        ("Source rows", len(df)),
        ("Period", f"{df['date'].min()} to {df['date'].max()}"),
        ("Outlets", int(df["outlet"].nunique())),
        ("Channels", int(df["channel"].nunique())),
        ("Total transactions", agg.total_transactions),
        ("Total gross (IDR)", agg.total_gross),
        ("Total discount (IDR)", agg.total_discount),
        ("Total net (IDR)", agg.total_net),
        ("Control-total gate", "PASS"),
    ]
    row = 3
    for label, value in entries:
        sheet.cell(row=row, column=1, value=label).font = TOTAL_FONT
        cell = sheet.cell(row=row, column=2, value=value)
        if isinstance(value, int):
            cell.number_format = IDR_FORMAT
        row += 1

    sheet.column_dimensions["A"].width = 44
    sheet.column_dimensions["B"].width = 30


def generate_report(csv_path: Path, output_path: Path) -> Aggregates:
    """Validate, gate-check, and write the Excel report. Returns aggregates."""
    df = load_sales(csv_path)
    agg = aggregate(df)
    verify_control_totals(df, agg)  # gate: nothing is written if this fails

    run_id = hashlib.sha256(csv_path.read_bytes()).hexdigest()[:12]

    workbook = Workbook()
    _build_summary_sheet(workbook.active, df, agg)
    _build_daily_sheet(workbook.create_sheet(), agg)
    _build_audit_sheet(workbook.create_sheet(), csv_path, df, agg, run_id)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return agg


def main(argv: list[str] | None = None) -> int:
    base = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--input", type=Path, default=base / "data" / "sample_sales.csv",
        help="Raw daily-sales CSV (default: data/sample_sales.csv)",
    )
    parser.add_argument(
        "--output", type=Path, default=base / "output" / "sales_report.xlsx",
        help="Excel report to write (default: output/sales_report.xlsx)",
    )
    args = parser.parse_args(argv)

    try:
        agg = generate_report(args.input, args.output)
    except (ValidationError, ControlTotalError) as exc:
        print(f"FAILED: {exc}", file=sys.stderr)
        return 1

    print(f"Report written to {args.output}")
    print(f"  Transactions : {agg.total_transactions:,}")
    print(f"  Gross sales  : IDR {agg.total_gross:,}")
    print(f"  Discount     : IDR {agg.total_discount:,}")
    print(f"  Net sales    : IDR {agg.total_net:,}")
    print("  Control-total gate: PASS")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
