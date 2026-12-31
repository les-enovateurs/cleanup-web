import time
import unittest

from main import find_unsubscribe_url


class UnsubscribeUrlTest(unittest.TestCase):
    def check(self, content, expected):
        self.assertEqual(find_unsubscribe_url(content), expected)

    def test_other_link_nearby(self):
        self.check('Suivez-nous https://social.example/a | Unsubscribe https://a.example/unsubscribe?id=1',
                   'https://a.example/unsubscribe?id=1')

    def test_html_link(self):
        self.check('<a href="https://social.example/a">Suivre</a> '
                   '<a class="x" href="https://a.example/u?a=1&amp;b=2">Se <b>d&eacute;sabonner</b></a>',
                   'https://a.example/u?a=1&b=2')

    def test_tracking_attribute_is_ignored(self):
        self.check('<a data-href="https://t.example/x" href="https://a.example/u">Unsubscribe</a>',
                   'https://a.example/u')

    def test_closest_link_in_text(self):
        self.check('https://social.example/a - Pour vous désinscrire : https://a.example/u/1.',
                   'https://a.example/u/1')

    def test_no_unsubscribe_link(self):
        self.check('Bonjour https://a.example/page', None)
        self.check('Unsubscribe', None)

    def test_image_link(self):
        self.check('<a href="https://a.example/u/1"><img alt="Se d&eacute;sabonner"></a>',
                   'https://a.example/u/1')

    def test_cancellation_terms_are_not_an_unsubscribe_link(self):
        self.check('<a href="https://a.example/cgv">Conditions d\'annulation</a> '
                   '<a href="https://a.example/u/1">Se désabonner</a>', 'https://a.example/u/1')
        self.check('<a href="https://a.example/cgv">Conditions d\'annulation</a>', None)
        self.check('<a href="https://a.example/u/1">Annuler mon abonnement</a>', 'https://a.example/u/1')
        self.check("<a href='https://a.example/u/1'>Annulation de l'abonnement</a>", 'https://a.example/u/1')

    def test_hostile_bodies_stay_fast(self):
        for start, part in (('', '<'), ('', '<a '), ('', '<a href="http://x">'),
                            ('<a ', 'href="http://x" '), ('', 'opt out https://a.example/u ')):
            with self.subTest(part=part):
                begin = time.perf_counter()
                find_unsubscribe_url(start + part * (300_000 // len(part)))
                self.assertLess(time.perf_counter() - begin, 2)


if __name__ == '__main__':
    unittest.main()
