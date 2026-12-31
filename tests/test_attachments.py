import os
import mailbox
import tempfile
import unittest
from email.message import EmailMessage

import main


def message(sender, size, date='Tue, 06 Jan 2026 10:00:00 +0100'):
    msg = EmailMessage()
    msg['From'] = sender
    msg['Subject'] = 'Photos'
    msg['Date'] = date
    msg.set_content('Bonjour')
    msg.add_attachment(b'x' * size, maintype='image', subtype='png', filename='photo.png')
    return msg


class AttachmentsTest(unittest.TestCase):
    def test_report_from_mbox_and_eml(self):
        with tempfile.TemporaryDirectory() as folder:
            box = mailbox.mbox(os.path.join(folder, 'mail.mbox'))
            box.add(message('gros@a.example', 2 * 1024 * 1024))
            box.add(message('petit@a.example', 1000))
            box.close()
            with open(os.path.join(folder, 'b.eml'), 'wb') as f:
                f.write(bytes(message('gros@a.example', 3 * 1024 * 1024, 'Wed, 07 Jan 2026 10:00:00 -0000')))

            parser = main.EmailExportParser(folder)
            parser.set_status_callback(lambda text: None)
            parser.parse_export()
            self.assertEqual(list(parser.large_attachments), ['gros@a.example'])

            path = os.path.join(folder, 'report.txt')
            parser.generate_large_attachments_report(path, 'fr', 'Camille')
            with open(path, encoding='utf-8') as f:
                report = f.read()
            self.assertIn('Total: 5.0 MB', report)
            self.assertIn('Camille', report)
            self.assertLess(report.index('2026-01-06'), report.index('2026-01-07'))

    def test_attachments_sent_by_the_user_are_ignored(self):
        with tempfile.TemporaryDirectory() as folder:
            for i, sender in enumerate(('Moi@b.example', 'gros@a.example')):
                with open(os.path.join(folder, f'{i}.eml'), 'wb') as f:
                    f.write(bytes(message(sender, 2 * 1024 * 1024)))
            parser = main.EmailExportParser(folder)
            parser.user_email = 'moi@b.example'
            parser.set_status_callback(lambda text: None)
            parser.parse_export()
            self.assertEqual(list(parser.large_attachments), ['gros@a.example'])


if __name__ == '__main__':
    unittest.main()
