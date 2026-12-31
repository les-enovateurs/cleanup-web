import email
import os
import tempfile
import unittest

import main


class CommercialTest(unittest.TestCase):
    def domains(self, *messages, user_email=''):
        with tempfile.TemporaryDirectory() as folder:
            for i, raw in enumerate(messages):
                with open(os.path.join(folder, f'{i}.eml'), 'w', encoding='utf-8') as f:
                    f.write(raw)
            parser = main.EmailExportParser(folder)
            parser.user_email = user_email
            parser.set_status_callback(lambda message: None)
            parser.parse_export()
            self.assertEqual(parser.commercial_emails_found,
                             sum(len(found) for found in parser.commercial_emails.values()))
            self.assertLessEqual(set(parser.unsubscribe_urls), set(parser.commercial_emails))
            return sorted(parser.commercial_emails)

    def body(self, text, content_type='text/plain'):
        return self.domains(f'From: x@a.example\nContent-Type: {content_type}; charset=utf-8\n\n{text}\n')

    def test_whole_words_only(self):
        for text in ('Les clés du coffre sont dans le dossier, promotionnelle ou pas', 'Idéal pour samedi, un idealiste'):
            self.assertEqual(self.body(text), [], text)

    def test_two_different_words_are_needed(self):
        self.assertEqual(self.body('Une offre, puis une autre OFFRE, et des offres'), [])
        self.assertEqual(self.body('Une offre spéciale'), [])
        self.assertEqual(self.body('Nos offres et nos soldes'), ['a.example'])

    def test_html_code_is_not_text(self):
        self.assertEqual(self.body('<p class="promo newsletter">Bonjour</p>', 'text/html'), [])
        self.assertEqual(self.body('<style>.promo{} .sale{}</style><p>Bonjour</p>', 'text/html'), [])
        self.assertEqual(self.body('<style>p{}</style>Promo, offre', 'text/html'), ['a.example'])
        self.assertEqual(self.body('<b>Promo</b> - se d&eacute;sabonner', 'text/html'), ['a.example'])

    def test_unsubscribe_header_is_enough(self):
        self.assertEqual(self.domains('From: x@a.example\nList-Unsubscribe: <https://a.example/1>\n\nbonjour\n'),
                         ['a.example'])

    def test_personal_mailboxes_are_ignored(self):
        for sender in ('ami@gmail.com', 'Ami@Orange.fr', 'ami@outlook.com'):
            self.assertEqual(self.domains(f'From: {sender}\nList-Unsubscribe: <https://a.example/1>\n\npromo newsletter\n'),
                             [], sender)

    def test_messages_of_the_user_are_ignored(self):
        sent = 'From: Moi@b.example\nTo: client@c.example\n\npromo newsletter https://b.example/unsubscribe\n'
        received = 'From: news@a.example\nTo: moi@b.example\n\npromo newsletter\n'
        self.assertEqual(self.domains(sent, user_email=' moi@B.example '), [])
        # Without the address, the most frequent recipient is the user
        self.assertEqual(self.domains(sent, received, received), ['a.example'])

    def test_given_address_replaces_the_guess(self):
        # A "Sent" folder: the most frequent recipient is a shop, not the user
        sent = 'From: moi@b.example\nTo: contact@shop.example\n\nbonjour\n'
        received = 'From: contact@shop.example\nTo: moi@b.example\n\npromo newsletter\n'
        self.assertEqual(self.domains(sent, sent, received, user_email='moi@b.example'), ['shop.example'])

    def test_newsletter_sent_to_itself_is_kept(self):
        raw = 'From: news@a.example\nTo: news@a.example\nList-Unsubscribe: <https://a.example/1>\n\nbonjour\n'
        self.assertEqual(self.domains(raw, raw), ['a.example'])

    def test_recipient_is_counted_whatever_the_case(self):
        received = 'From: news@a.example\nTo: {}@b.example\n\npromo newsletter\n'
        sent = 'From: moi@b.example\nTo: contact@shop.example\n\npromo newsletter\n'
        self.assertEqual(self.domains(*[received.format('Moi')] * 2, *[received.format('moi')] * 2, *[sent] * 3),
                         ['a.example'])


if __name__ == '__main__':
    unittest.main()
