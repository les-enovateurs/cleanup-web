import email
import itertools
import time
import unittest

import main


class UnsubscribeHeaderTest(unittest.TestCase):
    def link(self, header, body='bonjour'):
        parser = main.EmailExportParser()
        raw = f'From: news@a.example\nList-Unsubscribe: {header}\n\n{body}\n'
        parser._analyze_email(email.message_from_bytes(raw.encode()))
        return parser.commercial_emails['a.example'][0]['unsubscribe_url']

    def test_accent_in_header_keeps_the_message(self):
        self.assertEqual(self.link('<https://a.example/1>, "désabonnement"'), 'https://a.example/1')

    def test_mailto_is_used_without_web_link(self):
        self.assertEqual(self.link('<mailto:stop@a.example>'), 'mailto:stop@a.example')
        self.assertEqual(self.link('<mailto:stop@a.example>, <https://a.example/1>'), 'https://a.example/1')
        self.assertEqual(self.link('<mailto:stop@a.example>', 'unsubscribe https://a.example/2'),
                         'https://a.example/2')

    def test_web_link_is_kept_over_a_newer_mailto(self):
        def message(link, date):
            return email.message_from_string(
                f'From: news@a.example\nDate: {date}\nList-Unsubscribe: <{link}>\n\nbonjour\n')

        old_web = message('https://a.example/1', 'Tue, 06 Jan 2026 10:00:00 +0100')
        new_web = message('https://a.example/2', 'Wed, 07 Jan 2026 10:00:00 +0100')
        undated = message('https://a.example/3', 'date illisible')
        newest_mailto = message('mailto:stop@a.example', 'Thu, 08 Jan 2026 10:00:00 +0100')
        for order in itertools.permutations((old_web, new_web, undated, newest_mailto)):
            parser = main.EmailExportParser()
            for msg in order:
                parser._analyze_email(msg)
            self.assertEqual(parser.unsubscribe_urls['a.example']['url'], 'https://a.example/2')

    def test_hostile_header_stays_fast(self):
        start = time.perf_counter()
        self.link('<http://' * 20_000)
        self.assertLess(time.perf_counter() - start, 2)


if __name__ == '__main__':
    unittest.main()
