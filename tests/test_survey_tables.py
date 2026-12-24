"""Tests for survey_tables package."""

import tempfile
import unittest
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

from survey_tables import crosstable_three_line_table, frequency_three_line_table


class SurveyTablesTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.df = pd.DataFrame({
            "yn": [1, 1, 2, 2, 1, 2, 1, 2],
            "gender": [1, 2, 1, 2, 1, 2, 1, 2],
            "degree2": [1, 1, 2, 2, 1, 2, 2, 2],
        })
        cls.labels = {
            "yn": {1: "参加过", 2: "未参与"},
            "gender": {1: "男", 2: "女"},
            "degree2": {1: "本科", 2: "研究生"},
        }

    def test_frequency(self):
        with tempfile.TemporaryDirectory() as tmp:
            freq = frequency_three_line_table(
                self.df, ["gender", "degree2"], tmp,
                value_labels=self.labels, show=False,
            )
            self.assertEqual(list(freq.columns), ["变量", "类别", "频数", "百分比(%)"])
            self.assertEqual(len(freq), 4)
            self.assertEqual(list(freq["类别"]), ["男", "女", "本科", "研究生"])
            self.assertEqual(list(freq["频数"]), [4, 4, 3, 5])
            xlsx = Path(tmp) / "frequency_three_line_table.xlsx"
            self.assertTrue(xlsx.exists())
            ws = load_workbook(xlsx)["三线表"]
            self.assertFalse(ws.sheet_view.showGridLines)
            self.assertEqual(ws.cell(1, 1).border.top.style, "medium")
            self.assertEqual(ws.cell(1, 1).border.bottom.style, "thin")
            self.assertEqual(ws.cell(ws.max_row, 4).border.bottom.style, "medium")
            self.assertTrue(any(str(r) == "A2:A3" for r in ws.merged_cells.ranges))

    def test_crosstab(self):
        with tempfile.TemporaryDirectory() as tmp:
            ct = crosstable_three_line_table(
                self.df, ["gender", "degree2"], "yn", tmp,
                value_labels=self.labels, percent="row", show=False,
            )
            self.assertEqual(
                list(ct.columns),
                ["变量", "类别", "参加过", "未参与", "合计"],
            )
            male = ct[(ct["变量"] == "gender") & (ct["类别"] == "男")].iloc[0]
            self.assertEqual(male["参加过"], "3 (75.00%)")
            self.assertEqual(male["未参与"], "1 (25.00%)")
            self.assertEqual(male["合计"], 4)

            xlsx = Path(tmp) / "crosstable_three_line_table.xlsx"
            self.assertTrue(xlsx.exists())
            ws = load_workbook(xlsx)["三线表"]
            self.assertFalse(ws.sheet_view.showGridLines)
            self.assertEqual(ws.cell(1, 1).border.top.style, "medium")
            self.assertEqual(ws.cell(ws.max_row, ws.max_column).border.bottom.style, "medium")
            self.assertTrue(any(str(r) == "A2:A3" for r in ws.merged_cells.ranges))

            counts = crosstable_three_line_table(
                self.df, ["gender"], "yn", None,
                value_labels=self.labels, percent="none", show=False,
            )
            self.assertEqual(counts.iloc[0]["参加过"], 3)
            self.assertEqual(counts.iloc[0]["未参与"], 1)

    def test_english_labels_and_headers(self):
        labels = {
            "yn": {1: "Participated", 2: "Not participated"},
            "gender": {1: "Male", 2: "Female"},
            "degree2": {1: "Bachelor", 2: "Master"},
        }
        with tempfile.TemporaryDirectory() as tmp:
            freq = frequency_three_line_table(
                self.df, ["gender", "degree2"], tmp,
                value_labels=labels, show=False, language="en",
            )
            self.assertEqual(
                list(freq.columns),
                ["Variable", "Category", "Frequency", "Percent (%)"],
            )
            self.assertEqual(list(freq["Category"]), ["Male", "Female", "Bachelor", "Master"])

            ct = crosstable_three_line_table(
                self.df, ["gender", "degree2"], "yn", tmp,
                value_labels=labels, show=False, language="en",
                percent="row",
            )
            self.assertEqual(
                list(ct.columns),
                ["Variable", "Category", "Participated", "Not participated", "Total"],
            )
            xlsx = Path(tmp) / "crosstable_three_line_table.xlsx"
            wb = load_workbook(xlsx)
            self.assertIn("Three-line Table", wb.sheetnames)

            freq_xlsx = Path(tmp) / "frequency_three_line_table.xlsx"
            wb_freq = load_workbook(freq_xlsx)
            self.assertIn("Three-line Table", wb_freq.sheetnames)

            miss = crosstable_three_line_table(
                pd.DataFrame({"yn": [1, None], "gender": [1, 2]}),
                ["gender"], "yn", None, value_labels=labels,
                show=False, language="en", dropna=False, percent="none",
            )
            self.assertIn("Missing", list(miss.columns))


if __name__ == "__main__":
    unittest.main()
