import json
import unittest
from importlib.util import find_spec
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook

from rowing_data import Source, build_report, select_category
from rowing_workbook import workbook_bytes


def source(name, data):
    return Source(name, data.encode("utf-8"))


def race_results():
    return source("DCI - RA Results(1).txt", """Race Results
103

Detailed Results

Place,Lane,Rower Name,,Time,Distance,Avg. Pace,ID,Class
1,1,TEST Athlete,,03:20.0,1000,1:40.0,ABC,
2,2,TEST Reserve,,00:00.0,0,0:00.0,XYZ,
2,3,EMPTY,,00:00.0,0,0:00.0,,
""")


def race_splits():
    return source("DCI - RA Splits Data.txt", """Interval,Boat,Time,Meters,Split_Avg_Pace,Split_Stroke_Rate,Split_Heart_Rate
,TEST Athlete,99.9,500,99.9,35,0
,,100.0,1000,100.0,36,0
,EMPTY,,EMPTY,,TEST Reserve,
""")


class ConnectorTest(unittest.TestCase):
    @unittest.skipUnless(find_spec("streamlit"), "Streamlit required for the UI test")
    def test_preview_can_switch_layout_without_reimporting(self):
        from streamlit.testing.v1 import AppTest

        app = AppTest.from_file(str(Path(__file__).resolve().parents[1] / "app.py"))
        app.session_state["report"] = build_report([race_results(), race_splits()])
        app.run(timeout=20)
        self.assertFalse(app.exception)
        self.assertEqual(app.dataframe[0].value["500 m (spm)"].iloc[0], 35)
        app.checkbox[0].uncheck().run(timeout=20)
        self.assertFalse(app.exception)
        self.assertNotIn("500 m (spm)", app.dataframe[0].value)
        self.assertIn("500 m", app.dataframe[0].value)

    def test_text_splits_attach_without_creating_empty_lanes(self):
        report = build_report([race_results(), race_splits()])
        rows = select_category(report, "DCI")
        self.assertEqual(len(rows), 2)
        self.assertEqual(report.issues, [])
        self.assertEqual(rows[1].result.status, "DNS")
        self.assertIsNone(rows[1].result.seconds)
        self.assertEqual(list(rows[0].timing.splits), [500, 1000])

        book = load_workbook(BytesIO(workbook_bytes(rows, report, "DCI")), data_only=True)
        try:
            self.assertEqual(book.sheetnames, ["Results", "Sources & Checks"])
            self.assertEqual(book["Results"]["I8"].value, 200)
            self.assertEqual(book["Results"]["J8"].value.total_seconds(), 99.9)
            self.assertEqual(book["Results"]["L8"].value.total_seconds(), 100)
            self.assertEqual(book["Results"]["G9"].value, "DNS")
            self.assertIsNone(book["Results"]["H9"].value)
        finally:
            book.close()

    def test_json_and_text_are_deduplicated_by_heat(self):
        timing = {
            "race_name": "DCI - RA", "race_duration_type": "distance", "participants": [
                {"participant": "TEST Athlete", "place": 1, "lane": 1, "affiliation": "ABC",
                 "score": "3:20.0", "distance": 1000, "splits": [
                     {"split_running_distance": 500, "split_time": 999, "split_avg_pace": "1:39.9"},
                     {"split_running_distance": 1000, "split_time": 1000, "split_avg_pace": "1:40.0"},
                 ]},
                {"participant": "TEST Reserve", "place": 2, "lane": 2, "affiliation": "XYZ",
                 "score": "00:00.0", "distance": 0},
            ],
        }
        report = build_report([
            race_results(), race_splits(), source("DCI - RA.json", json.dumps({"results": timing}))
        ])
        self.assertEqual(len(report.rows), 2)
        self.assertEqual(report.issues, [])
        self.assertEqual(report.rows[0].timing.splits[500].rate, 35)

    def test_stroke_rates_follow_each_pace_and_preserve_missing_values(self):
        results = source("DCI - RA Results.txt", """Place,Time Rowed,Meters Rowed,Boat/Team Name,Avg. Pace,ID,Bib Number,Class
1,00:40.0,200,TEST Athlete,1:40.0,ABC,,
2,00:00.0,0,TEST Reserve,0:00.0,XYZ,,
""")
        splits = source("DCI - RA Splits Data.txt", """Interval,Boat,Time,Meters,Split_Avg_Pace,Split_Stroke_Rate,Split_Heart_Rate
,TEST Athlete,19.5,100,97.5,35,0
,,20.5,200,102.5,,0
""")
        report = build_report([results, splits])
        output = workbook_bytes(report.rows, report, "DCI", include_rates=True)
        book = load_workbook(BytesIO(output), data_only=True)
        try:
            sheet = book["Results"]
            self.assertEqual([cell.value for cell in sheet["J7:N7"][0]],
                             ["100 m", "100 m (spm)", "200 m", "200 m (spm)", "Avg. pace / 500 m"])
            self.assertEqual(sheet["K8"].value, 35)
            self.assertIsNone(sheet["M8"].value)
            self.assertEqual(sheet["L8"].value.total_seconds(), 102.5)
            self.assertEqual(sheet["N8"].value.total_seconds(), 100)
            self.assertTrue(all(cell.value is None for cell in sheet["J9:N9"][0]))
        finally:
            book.close()

    def test_json_rate_conflict_is_reported(self):
        race = {"race_name": "DCI - RA", "participants": [
            {"participant": "TEST Athlete", "distance": 1000, "score": "3:20.0", "splits": [
                {"split_running_distance": 500, "split_time": 999, "split_avg_pace": "1:39.9",
                 "split_stroke_rate": 37},
                {"split_running_distance": 1000, "split_time": 1000, "split_avg_pace": "1:40.0"},
            ]},
        ]}
        report = build_report([source("DCI - RA.json", json.dumps({"results": race})), race_splits()])
        self.assertEqual(len(report.issues), 1)
        self.assertIn("Stroke rate differs", report.issues[0][1])
        self.assertEqual([split.rate for split in report.rows[0].timing.splits.values()], [37, 36])

    def test_duplicate_exports_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "Multiple ErgoRace results TXT"):
            build_report([race_results(), race_results()])


if __name__ == "__main__":
    unittest.main()
