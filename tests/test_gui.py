import os
import tempfile
import time
import unittest
from unittest.mock import patch

os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
from PyQt6.QtCore import QLocale, Qt
from PyQt6.QtTest import QTest
from PyQt6.QtWidgets import QApplication

import gui


class GuiTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        self.window = gui.EmailParserGUI()
        self.addCleanup(self.window.deleteLater)

    def test_labels_are_linked_to_their_field(self):
        for label, field in (('dir_label', 'dir_edit'), ('out_dir_label', 'out_dir_edit'),
                             ('name_label', 'name_edit'), ('email_label', 'email_edit')):
            self.assertIs(getattr(self.window, label).buddy(), getattr(self.window, field), label)

    def test_logo_opens_the_site_with_the_keyboard(self):
        logo = self.window.logo_btn
        self.assertTrue(logo.focusPolicy() & Qt.FocusPolicy.TabFocus)
        self.assertEqual(logo.accessibleName(), 'Les e-novateurs')
        self.assertFalse(logo.icon().isNull())
        with patch.object(gui.QDesktopServices, 'openUrl') as open_url:
            QTest.keyClick(logo, Qt.Key.Key_Space)
        self.assertEqual(open_url.call_args.args[0].toString(), 'https://les-enovateurs.com')

    def test_analysis_from_the_window(self):
        with tempfile.TemporaryDirectory() as folder:
            with open(os.path.join(folder, 'a.eml'), 'w') as f:
                f.write('From: news@a.example\nList-Unsubscribe: <https://a.example/1>\n\nbonjour\n')
            self.window.dir_edit.setText(folder)
            self.window.name_edit.setText('Camille')
            with patch.object(self.window, 'ask_open_directory') as finished:
                self.window.start_analysis()
                deadline = time.monotonic() + 10
                while not finished.called and time.monotonic() < deadline:
                    self.app.processEvents()
                self.window.worker.wait()
            finished.assert_called_once_with(folder)
            with open(os.path.join(folder, 'deletion_instructions.txt'), encoding='utf-8') as f:
                self.assertIn('Camille', f.read())

    def test_folder_that_cannot_be_used_shows_an_error(self):
        with tempfile.TemporaryDirectory() as folder:
            typo = os.path.join(folder, 'typo')
            file = os.path.join(folder, 'file')
            open(file, 'w').close()
            for export, output in ((typo, ''), (folder, os.path.join(file, 'out'))):
                self.window.dir_edit.setText(export)
                self.window.out_dir_edit.setText(output)
                with patch.object(self.window, 'ask_open_directory') as finished:
                    self.window.start_analysis()
                    deadline = time.monotonic() + 10
                    while not self.window.analyze_btn.isEnabled() and time.monotonic() < deadline:
                        self.app.processEvents()
                    self.window.worker.wait()
                finished.assert_not_called()
                self.assertRegex(self.window.status_text.toPlainText(), r'(Error|Erreur): .*(typo|out)')
            self.assertFalse(os.path.exists(typo))

    def test_language_of_the_system(self):
        for name, language in (('fr_FR', 'fr'), ('de_DE', 'en')):
            with patch('PyQt6.QtCore.QLocale.system', return_value=QLocale(name)):
                self.assertEqual(self.window.detect_system_language(), language)

    def test_open_directory(self):
        with patch.object(gui.QDesktopServices, 'openUrl', return_value=True) as open_url:
            self.window.open_directory('tests')
        self.assertEqual(os.path.normpath(open_url.call_args.args[0].toLocalFile()), os.path.abspath('tests'))


if __name__ == '__main__':
    unittest.main()
