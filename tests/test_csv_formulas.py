import csv
import email
import os
import re
import tempfile
import unittest

import main


class CsvFormulasTest(unittest.TestCase):
    def report(self, raw):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        path = os.path.join(folder.name, 'report.csv')
        parser = main.EmailExportParser()
        parser.set_status_callback(lambda message: None)
        parser._analyze_email(email.message_from_bytes(raw))
        parser.generate_deletion_report(path)
        return path

    def check(self, raw):
        path = self.report(raw)
        for delimiter in ',;':
            with open(path, newline='', encoding='utf-8') as f:
                rows = list(csv.reader(f, delimiter=delimiter))
            self.assertGreater(len(rows), 1)
            for cell in sum(rows, []):
                self.assertIsNone(re.match(r'\s*[=+\-@]', cell), (raw, delimiter, cell))

    def test_subject(self):
        for subject in (b'=SUM(1+1) promo', b'promo;=SUM(1+1)', b'promo; =SUM(1+1)', b'promo;"=1+1;x',
                        b'=?UTF-8?B?PVNVTSgxKzEpIHByb21v?='):  # "=SUM(1+1) promo"
            self.check(b'From: news@a.example\nSubject: ' + subject + b'\n\npromo newsletter\n')

    def test_sender_name(self):
        self.check(b'From: "=SUM(1+1)" <news@a.example>\n\npromo newsletter\n')

    def test_ordinary_text_is_unchanged(self):
        for text in ("Soldes d'\u00e9t\u00e9 - 20 %", 'https://a.example/u?a=1&b=-2', ''):
            self.assertEqual(main.safe_cell(text), text)


if __name__ == '__main__':
    unittest.main()
