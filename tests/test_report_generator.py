"""Tests for report_generator. Run with: python -m unittest discover tests"""

from __future__ import annotations

import sys
import tempfile
import unittest
from dataclasses import replace
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from openpyxl import load_workbook  # noqa: E402

from report_generator import (  # noqa: E402
    ControlTotalError,
    ValidationError,
    aggregate,
    generate_report,
    load_sales,
    verify_control_totals,
)

SAMPLE_CSV = """date,outlet,channel,transactions,gross_amount,discount,net_amount
2026-01-01,Outlet A,Cash,10,300000,0,300000
2026-01-01,Outlet A,QRIS,20,600000,30000,570000
2026-01-02,Outlet B,Cash,5,150000,7500,142500
2026-01-02,Outlet B,QRIS,8,240000,0,240000
"""


class ReportGeneratorTest(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.csv_path = Path(self.tmp.name) / "sales.csv"
        self.csv_path.write_text(SAMPLE_CSV, encoding="utf-8")
        self.output_path = Path(self.tmp.name) / "report.xlsx"

    def test_report_sheets_and_totals(self) -> None:
        agg = generate_report(self.csv_path, self.output_path)

        self.assertEqual(agg.total_transactions, 43)
        self.assertEqual(agg.total_gross, 1_290_000)
        self.assertEqual(agg.total_discount, 37_500)
        self.assertEqual(agg.total_net, 1_252_500)

        workbook = load_workbook(self.output_path)
        self.assertEqual(workbook.sheetnames, ["Summary", "Daily", "Audit_Log"])

        daily = workbook["Daily"]
        # Header + 2 days + TOTAL row.
        self.assertEqual(daily.max_row, 4)
        self.assertEqual(daily.cell(row=4, column=1).value, "TOTAL")
        self.assertEqual(daily.freeze_panes, "A2")
        self.assertIsNotNone(daily.auto_filter.ref)

        audit = {
            workbook["Audit_Log"].cell(row=r, column=1).value:
            workbook["Audit_Log"].cell(row=r, column=2).value
            for r in range(3, 15)
        }
        self.assertEqual(audit["Control-total gate"], "PASS")
        self.assertEqual(audit["Source rows"], 4)
        self.assertEqual(audit["Total net (IDR)"], 1_252_500)

    def test_summary_has_native_chart(self) -> None:
        generate_report(self.csv_path, self.output_path)
        workbook = load_workbook(self.output_path)
        self.assertEqual(len(workbook["Summary"]._charts), 1)

    def test_control_total_gate_rejects_tampered_breakdown(self) -> None:
        df = load_sales(self.csv_path)
        agg = aggregate(df)
        tampered_channel = agg.by_channel.copy()
        tampered_channel.loc[0, "net_amount"] += 1_000
        tampered = replace(agg, by_channel=tampered_channel)

        with self.assertRaises(ControlTotalError):
            verify_control_totals(df, tampered)

    def test_validation_rejects_missing_column(self) -> None:
        bad = Path(self.tmp.name) / "bad.csv"
        bad.write_text("date,outlet,transactions\n2026-01-01,A,1\n", encoding="utf-8")
        with self.assertRaises(ValidationError):
            load_sales(bad)

    def test_validation_rejects_net_mismatch_and_negative(self) -> None:
        mismatch = Path(self.tmp.name) / "mismatch.csv"
        mismatch.write_text(
            SAMPLE_CSV.replace("300000,0,300000", "300000,0,299000"),
            encoding="utf-8",
        )
        with self.assertRaises(ValidationError):
            load_sales(mismatch)

        negative = Path(self.tmp.name) / "negative.csv"
        negative.write_text(
            SAMPLE_CSV.replace("10,300000,0,300000", "10,-300000,0,-300000"),
            encoding="utf-8",
        )
        with self.assertRaises(ValidationError):
            load_sales(negative)


if __name__ == "__main__":
    unittest.main()
