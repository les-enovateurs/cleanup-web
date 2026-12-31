import email
import unittest

import main


class AccentsTest(unittest.TestCase):
    def analyze(self, raw):
        parser = main.EmailExportParser()
        parser._analyze_email(email.message_from_bytes(raw))
        return parser.commercial_emails['a.example']

    def test_encoded_headers(self):
        found = self.analyze(
            b'From: =?UTF-8?B?Qm91dGlxdWUgw6l0w6k=?= <news@a.example>\n'
            b'Subject: =?ISO-8859-1?Q?Soldes_d=27=E9t=E9?=\n\npromo newsletter\n')
        self.assertEqual(found[0]['from_name'], 'Boutique été')
        self.assertEqual(found[0]['subject'], "Soldes d'été")

    def test_body_charset(self):
        for charset in ('iso-8859-1', 'utf-8'):
            raw = ('From: news@a.example\nContent-Type: text/plain; charset=%s\n\n'
                   'Se désabonner, réduction\n' % charset).encode(charset)
            self.assertEqual(len(self.analyze(raw)), 1, charset)

    def test_unknown_charset(self):
        raw = b'From: news@a.example\nSubject: =?x-inconnu?Q?a?=\nContent-Type: text/plain; charset=x-inconnu\n\npromo newsletter\n'
        self.assertEqual(len(self.analyze(raw)), 1)

    def test_malformed_header(self):
        found = self.analyze(b'From: news@a.example\nSubject: =?UTF-8?B?a?=\n\npromo newsletter\n')
        self.assertEqual(found[0]['subject'], '=?UTF-8?B?a?=')


if __name__ == '__main__':
    unittest.main()
