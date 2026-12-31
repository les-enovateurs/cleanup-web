import os
import tempfile
import unittest
import zipfile

import main


class OutlookFormatsTest(unittest.TestCase):
    def test_binary_files_are_reported_not_read(self):
        with tempfile.TemporaryDirectory() as folder:
            for name in ('archive.pst', 'cache.OST', 'message.msg'):
                open(os.path.join(folder, name), 'w').close()
            with zipfile.ZipFile(os.path.join(folder, 'export.zip'), 'w') as z:
                z.writestr('message.msg', '')
                z.writestr('a.eml', 'From: news@a.example\n\nbonjour\n')

            messages = []
            parser = main.EmailExportParser(folder)
            parser.set_status_callback(messages.append)
            parser.parse_export()
            self.assertEqual(parser.total_emails_processed, 1)
            self.assertIn('Found 1 email files to process', messages)
            self.assertIn('Ignored 3 Outlook files (.pst, .ost, .msg): export them to .mbox or .eml, see the README',
                          messages)


if __name__ == '__main__':
    unittest.main()
