"""Tests for the Data Export Converter. Run from this folder: py -m unittest discover -v"""
import csv
import io
import json
import re
import threading
import time
import unittest
import urllib.error
import urllib.request
import zlib

import export_service


def pdf_page_text(pdf_bytes):
    """Decompress every page content stream and return the drawn text."""
    streams = re.findall(rb"stream\n(.*?)\nendstream", pdf_bytes, re.S)
    content = b"".join(zlib.decompress(stream) for stream in streams)
    return b"".join(re.findall(rb"\((.*?)\) Tj", content)), content


class DataExportConverterTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.server = export_service.build_server("127.0.0.1", 0, quiet=True)
        cls.base_url = f"http://127.0.0.1:{cls.server.server_address[1]}"
        threading.Thread(target=cls.server.serve_forever, daemon=True).start()

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()

    def export(self, payload):
        request = urllib.request.Request(
            self.base_url + "/export",
            data=json.dumps(payload).encode(),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(request, timeout=10) as response:
                return response.status, response.read(), response.headers
        except urllib.error.HTTPError as error:
            with error:
                return error.code, json.loads(error.read()), error.headers

    def test_csv_has_header_of_keys_and_one_row_per_record(self):
        records = [
            {"Make": "Toyota", "Model": "Camry", "Mileage": 62500, "Notes": "Synthetic, 0W-20"},
            {"Model": "Señor \"Civic\"", "Make": "Honda", "Mileage": 28900.0, "Notes": None},
        ]
        status, body, headers = self.export({"format": "CSV", "records": records, "filename": "my vehicles"})
        self.assertEqual(status, 200)
        self.assertEqual(headers["Content-Type"], "text/csv; charset=utf-8")
        self.assertIn('filename="my-vehicles.csv"', headers["Content-Disposition"])
        self.assertTrue(body.startswith(b"\xef\xbb\xbf"), "UTF-8 BOM lets Excel detect the encoding")
        text = body.decode("utf-8-sig")
        self.assertEqual(text.count("\r\n"), 3)
        self.assertEqual(
            list(csv.reader(io.StringIO(text))),
            [
                ["Make", "Model", "Mileage", "Notes"],
                ["Toyota", "Camry", "62500", "Synthetic, 0W-20"],
                ["Honda", 'Señor "Civic"', "28900", ""],
            ],
        )

    def test_csv_neutralizes_spreadsheet_formulas(self):
        status, body, _ = self.export({"format": "csv", "records": [{"Notes": "=HYPERLINK(\"x\")", "Miles": -5}]})
        self.assertEqual(status, 200)
        rows = list(csv.reader(io.StringIO(body.decode("utf-8-sig"))))
        self.assertEqual(rows[1], ["'=HYPERLINK(\"x\")", "-5"])

    def test_csv_rejects_mismatched_or_missing_records(self):
        cases = [
            ({"format": "csv", "records": [{"a": 1}, {"b": 2}]}, "records[1] keys do not match"),
            ({"format": "csv", "records": []}, "at least one record"),
            ({"format": "csv", "records": [1, 2]}, "records[0] must be a JSON object"),
            ({"format": "xlsx", "records": [{"a": 1}]}, "'format' must be one of"),
        ]
        for payload, expected in cases:
            with self.subTest(payload=payload):
                status, body, _ = self.export(payload)
                self.assertEqual(status, 400)
                self.assertIn(expected, body["error"])

    def test_pdf_contains_title_and_every_record(self):
        records = [{"Service": f"Oil change {index}", "Mileage": 1000 + index} for index in range(60)]
        status, body, headers = self.export({"format": "pdf", "records": records, "title": "Camry (2018) History"})
        self.assertEqual(status, 200)
        self.assertEqual(headers["Content-Type"], "application/pdf")
        self.assertTrue(body.startswith(b"%PDF-1.4") and body.rstrip().endswith(b"%%EOF"))
        text, _ = pdf_page_text(body)
        self.assertIn(rb"Camry \(2018\) History", text)
        for index in range(60):
            self.assertIn(b"Oil change %d" % index, text)
        self.assertIn(b"Page 3 of 3", text)
        self.assertEqual(text.count(b"ServiceMileage"), 3, "header row repeats on every page")

    def test_pdf_title_is_optional_and_long_text_wraps(self):
        records = [{"Notes": "word " * 300}]
        status, body, _ = self.export({"format": "pdf", "records": records})
        self.assertEqual(status, 200)
        text, _ = pdf_page_text(body)
        self.assertIn(b"Data Export", text)
        self.assertGreater(text.count(b"word"), 250)

    def test_pdf_with_1000_records_returns_within_3_seconds(self):
        records = [
            {"Date": "2025-08-14", "Vehicle": f"Vehicle {index}", "Mileage": 60000 + index,
             "Service": "Oil change and tire rotation", "Notes": "Full synthetic 0W-20, checked brakes"}
            for index in range(1000)
        ]
        started = time.perf_counter()
        status, body, _ = self.export({"format": "pdf", "records": records, "title": "Load test"})
        elapsed = time.perf_counter() - started
        self.assertEqual(status, 200)
        self.assertLess(elapsed, 3)
        text, _ = pdf_page_text(body)
        self.assertIn(b"Vehicle 999", text)


if __name__ == "__main__":
    unittest.main()
