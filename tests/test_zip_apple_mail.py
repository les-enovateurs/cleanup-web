import os
import tempfile
import unittest
import zipfile

import main


class ZipAppleMailTest(unittest.TestCase):
    def test_mbox_file_without_extension(self):
        with tempfile.TemporaryDirectory() as folder:
            with zipfile.ZipFile(os.path.join(folder, 'export.zip'), 'w') as z:
                z.writestr('Boite.mbox/mbox', 'From x\nFrom: news@a.example\nList-Unsubscribe: <https://a.example/1>\n\nbonjour\n')
            parser = main.EmailExportParser(folder)
            parser.set_status_callback(lambda message: None)
            self.assertEqual(list(parser.parse_export()), ['a.example'])


if __name__ == '__main__':
    unittest.main()
