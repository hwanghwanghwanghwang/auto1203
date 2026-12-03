from __future__ import annotations

from io import BytesIO
import unittest

import pandas as pd

from report_engine import DataValidationError, analyze, load_workbooks


class ProductionAnalysisTests(unittest.TestCase):
    def workbook(self, frame: pd.DataFrame) -> BytesIO:
        output = BytesIO()
        frame.to_excel(output, index=False)
        output.seek(0)
        return output

    def test_exact_duplicates_and_invalid_rows_are_reported_and_excluded(self) -> None:
        valid = {
            "일자": "2026-11-02",
            "생산라인": "A라인",
            "품목": "제품A",
            "계획수량": 100,
            "생산수량": 90,
            "불량수량": 2,
            "정지시간(분)": 5,
        }
        frame = pd.DataFrame(
            [
                valid,
                valid,
                {**valid, "품목": "음수품", "계획수량": -1},
                {**valid, "품목": "불량초과", "생산수량": 2, "불량수량": 3},
                {**valid, "품목": "날짜오류", "일자": "not a date"},
            ]
        )
        data, issues, statuses = load_workbooks([("test.xlsx", self.workbook(frame))])
        self.assertEqual(len(data), 1)
        self.assertEqual(data.iloc[0]["양품수량"], 88)
        self.assertEqual(len(issues), 4)
        self.assertEqual(statuses.iloc[0]["행 수"], 1)
        self.assertEqual(statuses.iloc[0]["제외 행"], 4)

    def test_duplicates_across_workbooks_are_removed(self) -> None:
        row = {
            "일자": "2026-11-02",
            "생산라인": "A라인",
            "품목": "제품A",
            "계획수량": 100,
            "생산수량": 90,
            "불량수량": 2,
            "정지시간(분)": 5,
        }
        data, issues, statuses = load_workbooks(
            [
                ("one.xlsx", self.workbook(pd.DataFrame([row]))),
                ("two.xlsx", self.workbook(pd.DataFrame([row]))),
            ]
        )
        self.assertEqual(len(data), 1)
        self.assertEqual(len(issues), 1)
        self.assertIn("중복", issues.iloc[0]["내용"])
        self.assertEqual(int(statuses["행 수"].sum()), 1)

    def test_missing_required_column_is_a_clear_validation_error(self) -> None:
        frame = pd.DataFrame(
            [{"일자": "2026-11-02", "생산라인": "A라인", "품목": "제품A"}]
        )
        with self.assertRaisesRegex(DataValidationError, "분석 가능한"):
            load_workbooks([("missing.xlsx", self.workbook(frame))])

    def test_aggregate_rates_use_summed_quantities_and_zero_denominators(self) -> None:
        frame = pd.DataFrame(
            [
                {
                    "일자": pd.Timestamp("2026-11-02"),
                    "생산라인": "A라인",
                    "품목": "제품A",
                    "계획수량": 10,
                    "생산수량": 10,
                    "불량수량": 1,
                    "정지시간(분)": 2,
                    "양품수량": 9,
                },
                {
                    "일자": pd.Timestamp("2026-11-02"),
                    "생산라인": "B라인",
                    "품목": "제품A",
                    "계획수량": 90,
                    "생산수량": 0,
                    "불량수량": 0,
                    "정지시간(분)": 3,
                    "양품수량": 0,
                },
            ]
        )
        result = analyze(frame)
        self.assertEqual(result["kpis"]["달성률(%)"], 10.0)
        self.assertEqual(result["kpis"]["불량률(%)"], 10.0)
        self.assertEqual(result["by_line"].loc[0, "불량률(%)"], 10.0)

        frame["계획수량"] = 0
        frame["생산수량"] = 0
        frame["불량수량"] = 0
        frame["양품수량"] = 0
        zero_result = analyze(frame)
        self.assertEqual(zero_result["kpis"]["달성률(%)"], 0)
        self.assertEqual(zero_result["kpis"]["불량률(%)"], 0)


if __name__ == "__main__":
    unittest.main()
