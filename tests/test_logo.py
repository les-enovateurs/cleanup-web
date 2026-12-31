import os
import unittest

import gui


class LogoTest(unittest.TestCase):
    def test_logo_is_found_from_any_folder(self):
        self.assertTrue(os.path.isabs(gui.LOGO_PATH))
        self.assertTrue(os.path.isfile(gui.LOGO_PATH))


if __name__ == '__main__':
    unittest.main()
