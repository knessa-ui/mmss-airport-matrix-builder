import unittest
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from openpyxl import load_workbook
import mmss_airport_matrix_builder as m

class MatrixTests(unittest.TestCase):
    def test_transport(self):
        self.assertFalse(m.needs_airport_matrix("Train"))
        self.assertFalse(m.needs_airport_matrix("Automobile - parent or permitted designee"))
        self.assertTrue(m.needs_airport_matrix("Airplane (landing at DTW)"))

    def test_flight_validation(self):
        self.assertEqual(m.clean_flight_number("DL 158", "Delta Airline"), "DL158")
        self.assertEqual(m.clean_flight_number("Southwest 752/2808", "Southwest"), "")
        self.assertEqual(m.flight_number_review_issue("Southwest 752/2808", "", "Southwest"), "Multi-leg flight needs review")
        self.assertEqual(m.flight_number_review_issue("N/A", "", ""), "Missing flight number")
        self.assertEqual(m.flight_number_review_issue("UA23", "UA23", "Delta"), "Carrier and flight number disagree")
        self.assertEqual(m.terminal_for_airline("Delta", "UA23"), "REVIEW")

    def test_end_to_end(self):
        root = Path(__file__).resolve().parents[1]
        rows = m.clean_student_rows(m.read_csv_rows(str(root / "sample_data/demo_travel_responses.csv")))
        self.assertEqual(len(rows), 90)
        for session in m.SESSION_NAMES:
            self.assertEqual(sum(r["Arrival Session"] == session for r in rows), 30)
        with TemporaryDirectory() as tmp:
            out = Path(tmp) / "demo.xlsx"
            m.create_workbook(rows, out)
            wb = load_workbook(out)
            self.assertEqual(len(wb.sheetnames), 12)
            arrivals = list(wb["Session 1 Arrival Matrix"].values)[1:]
            times = [m.combine_date_time(r[5], r[6]) or datetime.max for r in arrivals]
            self.assertEqual(times, sorted(times))
            self.assertTrue(any("7/17/2027" in str(r[7]) for r in list(wb["Session 3 Arrival Matrix"].values)[1:]))
            flags = [r[2] for r in list(wb["Review Flags"].values)[1:]]
            self.assertIn("Multi-leg flight needs review", flags)
            self.assertIn("Carrier and flight number disagree", flags)
            self.assertIn("Missing flight number", flags)
            self.assertIn("Invalid flight number format", flags)
            self.assertTrue(all(r[8] is None for r in list(wb["Session 1 Departure Matrix"].values)[1:]))
            wb.close()

if __name__ == "__main__":
    unittest.main()
