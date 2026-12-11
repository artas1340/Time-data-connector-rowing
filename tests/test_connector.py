import json
import unittest
from io import BytesIO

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

    def test_duplicate_exports_are_rejected(self):
        with self.assertRaisesRegex(ValueError, "Multiple ErgoRace results TXT"):
            build_report([race_results(), race_results()])


if __name__ == "__main__":
    unittest.main()
