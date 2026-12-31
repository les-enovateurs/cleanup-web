import os
import subprocess
import sys
import tempfile
import unittest
from email.message import EmailMessage

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# Any import of PyQt6 fails, as on a machine without it
WITHOUT_QT = "import sys, runpy; sys.modules['PyQt6'] = None; sys.argv = sys.argv[1:]; " \
             "runpy.run_path(sys.argv[0], run_name='__main__')"


class CliTest(unittest.TestCase):
    def run_cli(self, *options):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        with open(os.path.join(folder.name, 'a.eml'), 'w') as f:
            f.write('From: news@a.example\nTo: moi@b.example\nList-Unsubscribe: <https://a.example/1>\n\nbonjour\n')
        msg = EmailMessage()
        msg['From'] = 'gros@c.example'
        msg.set_content('Photos')
        msg.add_attachment(b'x' * 2 * 1024 * 1024, maintype='image', subtype='png', filename='photo.png')
        with open(os.path.join(folder.name, 'b.eml'), 'wb') as f:
            f.write(bytes(msg))

        out = os.path.join(folder.name, 'out')
        done = subprocess.run(
            [sys.executable, '-c', WITHOUT_QT, os.path.join(ROOT, 'main.py'), folder.name, '--output-dir', out, *options],
            capture_output=True, text=True, encoding='utf-8', env={**os.environ, 'PYTHONIOENCODING': 'utf-8'})
        self.assertEqual(done.returncode, 0, done.stdout + done.stderr)
        self.assertEqual(sorted(os.listdir(out)),
                         ['commercial_emails_report.csv', 'deletion_instructions.txt', 'large_attachments_report.txt'])
        texts = []
        for name in ('deletion_instructions.txt', 'large_attachments_report.txt'):
            self.assertIn(os.path.join(out, name), done.stdout)
            with open(os.path.join(out, name), encoding='utf-8') as f:
                texts.append(f.read())
        return texts

    def test_name_and_email_without_pyqt(self):
        letters, attachments = self.run_cli('--language', 'fr', '--name', 'Camille', '--email', 'camille@b.example')
        self.assertIn('Veuillez désabonner camille@b.example', letters)
        self.assertIn('Cordialement,\nCamille\n', letters)
        self.assertIn('Cordialement,\nCamille\n', attachments)

    def test_missing_name_follows_the_language(self):
        for text in self.run_cli('--language', 'fr'):
            self.assertIn('Votre nom', text)
            self.assertNotIn('Your Name', text)

    def test_both_languages(self):
        letters, attachments = self.run_cli('--language', 'both')
        for text in (letters, attachments):
            self.assertIn('Regards,\nYour Name\n' if text is letters else 'Best regards,\nYour Name\n', text)
            self.assertIn('Cordialement,\nVotre nom\n', text)
        self.assertIn('LARGE ATTACHMENTS REPORT', attachments)
        self.assertIn('RAPPORT DES PIÈCES JOINTES', attachments)

    def test_mistyped_folder_is_an_error(self):
        with tempfile.TemporaryDirectory() as folder:
            typo = os.path.join(folder, 'typo')
            done = subprocess.run([sys.executable, os.path.join(ROOT, 'main.py'), typo], capture_output=True, text=True)
            self.assertEqual(done.returncode, 1)
            self.assertIn('not found', done.stdout)
            self.assertFalse(os.path.exists(typo))

    def test_console_that_cannot_print_a_file_name(self):
        with tempfile.TemporaryDirectory() as folder:
            with open(os.path.join(folder, '🎉.eml'), 'w') as f:
                f.write('From: news@a.example\nList-Unsubscribe: <https://a.example/1>\n\nbonjour\n')
            done = subprocess.run([sys.executable, os.path.join(ROOT, 'main.py'), folder],
                                  capture_output=True, env={**os.environ, 'PYTHONIOENCODING': 'cp1252'})
            self.assertEqual(done.returncode, 0, done.stderr)
            self.assertIn('deletion_instructions.txt', os.listdir(folder))


if __name__ == '__main__':
    unittest.main()
