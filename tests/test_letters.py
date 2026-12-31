import email
import os
import tempfile
import unittest

import main


class LettersTest(unittest.TestCase):
    def letters(self, sender, language):
        parser = main.EmailExportParser()
        parser.commercial_emails['a.example'].append({'from_email': sender, 'date': 'Unknown'})
        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, 'letters.txt')
            parser.generate_deletion_instructions(path, language=language)
            with open(path, encoding='utf-8') as f:
                return f.read()

    def test_recipient_in_each_language(self):
        self.assertIn('To: contact@a.example', self.letters('contact@a.example', 'en'))
        self.assertIn('À: contact@a.example', self.letters('contact@a.example', 'fr'))
        both = self.letters('contact@a.example', 'both')
        self.assertIn('To: contact@a.example', both)
        self.assertIn('À: contact@a.example', both)

    def test_no_reply_address(self):
        for sender in ('noreply@a.example', 'no-reply@a.example', 'do_not_reply@a.example',
                       'donotreply@a.example', 'ne-pas-repondre@a.example',
                       'info-noreply@a.example'):
            letters = self.letters(sender, 'fr')
            self.assertNotIn(sender, letters)
            self.assertIn('politique de confidentialité de a.example', letters)

    def test_similar_address_is_kept(self):
        for sender in ('notifications@a.example', 'casino.reply@a.example'):
            self.assertIn(f'À: {sender}', self.letters(sender, 'fr'))

    def test_most_recent_sender_whatever_the_case(self):
        parser = main.EmailExportParser()
        for sender, date in (('new@A.example', 'Fri, 01 May 2026 10:00:00 +0200'),
                             ('undated@a.example', 'date illisible'),
                             ('old@a.example', 'Wed, 01 Jan 2020 10:00:00 +0100')):
            parser._analyze_email(email.message_from_string(f'From: {sender}\nDate: {date}\n\npromo newsletter\n'))
        self.assertEqual(list(parser.commercial_emails), ['a.example'])

        with tempfile.TemporaryDirectory() as folder:
            path = os.path.join(folder, 'letters.txt')
            parser.generate_deletion_instructions(path)
            with open(path, encoding='utf-8') as f:
                self.assertIn('To: new@A.example\n', f.read())


if __name__ == '__main__':
    unittest.main()
