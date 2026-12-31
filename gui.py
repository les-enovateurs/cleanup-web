"""Graphical interface of the Email Export Parser, the only part that needs PyQt6."""
import os
import sys
from PyQt6.QtWidgets import (QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
                            QLabel, QLineEdit, QPushButton, QProgressBar, QTextEdit,
                            QFileDialog, QMessageBox, QFrame, QRadioButton, QButtonGroup,
                            QGroupBox, QGridLayout)
from PyQt6.QtCore import Qt, QLocale, QSize, QThread, pyqtSignal, QUrl
from PyQt6.QtGui import QDesktopServices, QIcon

from main import EmailExportParser

# Relative to this file, so the logo is found from any folder and inside the packaged app
LOGO_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'assets', 'les-enovateurs-logo.webp')


class AnalysisWorker(QThread):
    """Worker thread for email analysis."""
    status_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int, int)
    finished_signal = pyqtSignal(bool, str)  # Success flag, then output directory or error

    def __init__(self, export_dir, output_dir, language, user_name='', user_email=''):
        super().__init__()
        self.export_dir = export_dir
        self.output_dir = output_dir
        self.language = language
        self.user_name = user_name
        self.user_email = user_email
        self.cancelled = False
        self.thread_parser = EmailExportParser()

    def cancel(self):
        self.cancelled = True
        self.thread_parser.cancelled = True

    def run(self):
        try:
            thread_parser = self.thread_parser
            thread_parser.set_status_callback(lambda msg: self.status_signal.emit(msg))
            thread_parser.set_progress_callback(lambda curr, total: self.progress_signal.emit(curr, total))
            
            thread_parser.export_dir = self.export_dir
            thread_parser.user_email = self.user_email
            thread_parser.parse_export()

            if self.cancelled:
                self.finished_signal.emit(False, "")
                return

            thread_parser.write_reports(self.output_dir, self.language, self.user_name, self.user_email)
            self.finished_signal.emit(True, self.output_dir)

        except Exception as e:
            self.finished_signal.emit(False, str(e))


class EmailParserGUI(QMainWindow):
    """PyQt6-based GUI for the Email Export Parser."""

    def __init__(self):
        super().__init__()
        self.system_language = self.detect_system_language()
        self.current_language = self.system_language

        self.setup_ui()
        self.worker = None

    def detect_system_language(self):
        """Detect the system language."""
        return 'fr' if QLocale.system().name().startswith('fr') else 'en'

    def setup_ui(self):
        """Set up the user interface."""
        self.setWindowTitle("Email Export Parser")
        self.setMinimumSize(800, 700)

        # Create central widget and main layout
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)

        # Language selection
        self.lang_groupLab = QGroupBox(self.get_text('lang_settings'))
        lang_layout = QHBoxLayout()
        self.lang_group = QButtonGroup()

        self.en_radio = QRadioButton("English")
        self.fr_radio = QRadioButton("Français")
        self.lang_group.addButton(self.en_radio)
        self.lang_group.addButton(self.fr_radio)

        if self.current_language == 'fr':
            self.fr_radio.setChecked(True)
        else:
            self.en_radio.setChecked(True)

        self.lang_label = QLabel(self.get_text('language'))

        lang_layout.addWidget(self.lang_label)
        lang_layout.addWidget(self.en_radio)
        lang_layout.addWidget(self.fr_radio)
        lang_layout.addStretch()
        self.lang_groupLab.setLayout(lang_layout)
        main_layout.addWidget(self.lang_groupLab)

        # Directory selection (setBuddy lets screen readers announce the label of a field)
        dir_frame = QFrame()
        dir_layout = QGridLayout()

        self.dir_label = QLabel(self.get_text('export_dir'))
        self.dir_edit = QLineEdit()
        self.dir_label.setBuddy(self.dir_edit)
        self.browse_btn = QPushButton(self.get_text('browse'))

        dir_layout.addWidget(self.dir_label, 0, 0)
        dir_layout.addWidget(self.dir_edit, 0, 1)
        dir_layout.addWidget(self.browse_btn, 0, 2)

        self.out_dir_label = QLabel(self.get_text('output_dir'))
        self.out_dir_edit = QLineEdit()
        self.out_dir_label.setBuddy(self.out_dir_edit)
        self.browse_out_btn = QPushButton(self.get_text('browse'))

        dir_layout.addWidget(self.out_dir_label, 1, 0)
        dir_layout.addWidget(self.out_dir_edit, 1, 1)
        dir_layout.addWidget(self.browse_out_btn, 1, 2)

        dir_frame.setLayout(dir_layout)
        main_layout.addWidget(dir_frame)

        # User information
        self.user_group = QGroupBox(self.get_text('user_info'))
        user_layout = QGridLayout()

        self.name_label = QLabel(self.get_text('your_name'))
        self.name_edit = QLineEdit()
        self.name_label.setBuddy(self.name_edit)
        self.email_label = QLabel(self.get_text('your_email'))
        self.email_edit = QLineEdit()
        self.email_label.setBuddy(self.email_edit)

        user_layout.addWidget(self.name_label, 0, 0)
        user_layout.addWidget(self.name_edit, 0, 1)
        user_layout.addWidget(self.email_label, 1, 0)
        user_layout.addWidget(self.email_edit, 1, 1)

        self.user_group.setLayout(user_layout)
        main_layout.addWidget(self.user_group)

        # Action buttons
        btn_frame = QFrame()
        btn_layout = QHBoxLayout()

        self.analyze_btn = QPushButton(self.get_text('analyze'))
        self.cancel_btn = QPushButton(self.get_text('cancel'))
        self.cancel_btn.setEnabled(False)

        btn_layout.addWidget(self.analyze_btn)
        btn_layout.addWidget(self.cancel_btn)
        btn_layout.addStretch()

        btn_frame.setLayout(btn_layout)
        main_layout.addWidget(btn_frame)

        # Progress bar
        progress_frame = QFrame()
        progress_layout = QHBoxLayout()

        self.progress_label = QLabel(self.get_text('progress'))
        self.progress_bar = QProgressBar()

        progress_layout.addWidget(self.progress_label)
        progress_layout.addWidget(self.progress_bar)

        progress_frame.setLayout(progress_layout)
        main_layout.addWidget(progress_frame)

        # Status log
        self.status_text = QTextEdit()
        self.status_text.setReadOnly(True)
        main_layout.addWidget(self.status_text)

        # Connect signals
        self.browse_btn.clicked.connect(self.browse_directory)
        self.browse_out_btn.clicked.connect(self.browse_output_directory)
        self.analyze_btn.clicked.connect(self.start_analysis)
        self.cancel_btn.clicked.connect(self.cancel_analysis)
        self.en_radio.toggled.connect(self.update_language)
        self.fr_radio.toggled.connect(self.update_language)

        # Set initial status
        self.update_status(self.get_text('ready'))

        # Logo and credits frame
        logo_frame = QFrame()
        logo_layout = QVBoxLayout()

        # Top row with logo and company link
        top_row = QHBoxLayout()

        # A button, so that the keyboard and screen readers reach the logo
        self.logo_btn = QPushButton()
        self.logo_btn.setFlat(True)
        self.logo_btn.setIcon(QIcon(LOGO_PATH))
        self.logo_btn.setIconSize(QSize(200, 50))
        self.logo_btn.setAccessibleName("Les e-novateurs")
        self.logo_btn.setToolTip("https://les-enovateurs.com")
        self.logo_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.logo_btn.clicked.connect(lambda: QDesktopServices.openUrl(QUrl("https://les-enovateurs.com")))

        # Add social links
        social_links = QHBoxLayout()
        social_links.addStretch()

        self.linkedin_label = QLabel(self.get_text('follow_us_linkedin'))
        self.linkedin_label.setOpenExternalLinks(True)

        self.mastodon_label = QLabel(self.get_text('follow_us_mastodon'))
        self.mastodon_label.setOpenExternalLinks(True)

        social_links.addWidget(self.linkedin_label)
        social_links.addWidget(self.mastodon_label)

        top_row.addWidget(self.logo_btn)
        top_row.addStretch()
        top_row.addLayout(social_links)

        # Bottom row with creator credit
        bottom_row = QHBoxLayout()
        self.creator_label = QLabel(self.get_text('creator_credit'))
        self.creator_label.setOpenExternalLinks(True)
        self.creator_label.setAlignment(Qt.AlignmentFlag.AlignRight)
        bottom_row.addStretch()
        bottom_row.addWidget(self.creator_label)

        # Add rows to logo frame
        logo_layout.addLayout(top_row)
        logo_layout.addLayout(bottom_row)

        logo_frame.setLayout(logo_layout)
        main_layout.addWidget(logo_frame)

    def get_text(self, key):
        """Get UI text based on current language."""
        texts = {
            'en': {
                'window_title': "Email Export Parser",
                'export_dir': "Email Export Directory:",
                'output_dir': "Output Directory:",
                'browse': "Browse...",
                'user_info': "User Information (for deletion instructions)",
                'your_name': "Your Name:",
                'your_email': "Your Email:",
                'lang_settings': "Language Settings",
                'language': "Language:",
                'analyze': "Analyze Emails",
                'cancel': "Cancel",
                'progress': "Progress:",
                'ready': "Ready. Select an email export directory and click 'Analyze Emails'.",
                'analysis_complete': "Analysis complete! Open the output directory?",
                'error_select_dir': "Please select an email export directory.",
                'analysis_cancelled': "Analysis cancelled.",
                'analysis_started': "Starting analysis...",
                'error_occurred': "Error: {}",
                'yes': "Yes",
                'no': "No",
                'follow_us_linkedin': "<a href=\"https://www.linkedin.com/company/les-enovateurs\">Follow us on LinkedIn</a>",
                'follow_us_mastodon': "<a href=\"https://mastodon.social/@enovateurs_media\">Follow us on Mastodon</a>",
                'creator_credit': "Created by <a href=\"https://www.linkedin.com/in/jeremy-pastouret\">Jérémy Pastouret</a> for <a href=\"https://les-enovateurs.com\">Les e-novateurs</a>"
            },
            'fr': {
                'window_title': "Analyseur d'Exportation d'Emails",
                'export_dir': "Répertoire d'exportation d'emails:",
                'output_dir': "Répertoire de sortie:",
                'browse': "Parcourir...",
                'user_info': "Informations utilisateur (pour les instructions)",
                'your_name': "Votre nom:",
                'your_email': "Votre email:",
                'lang_settings': "Paramètres de langue",
                'language': "Langue:",
                'analyze': "Analyser les Emails",
                'cancel': "Annuler",
                'progress': "Progression:",
                'ready': "Prêt. Sélectionnez un répertoire d'exportation d'emails et cliquez sur 'Analyser les Emails'.",
                'analysis_complete': "Analyse terminée ! Ouvrir le répertoire de sortie ?",
                'error_select_dir': "Veuillez sélectionner un répertoire d'exportation d'emails.",
                'analysis_cancelled': "Analyse annulée.",
                'analysis_started': "Démarrage de l'analyse...",
                'error_occurred': "Erreur: {}",
                'yes': "Oui",
                'no': "Non",
                'follow_us_linkedin': "<a href=\"https://www.linkedin.com/company/les-enovateurs\">Suivez-nous sur LinkedIn</a>",
                'follow_us_mastodon': "<a href=\"https://mastodon.social/@enovateurs_media\">Suivez-nous sur Mastodon</a>",
                'creator_credit': "Initié par <a href=\"https://www.linkedin.com/in/jeremy-pastouret\">Jérémy Pastouret</a> pour <a href=\"https://les-enovateurs.com\">Les e-novateurs</a>"
            }
        }
        return texts[self.current_language][key]

    def update_language(self):
        """Update the interface language."""
        # Update the current language based on radio button selection
        self.current_language = 'fr' if self.fr_radio.isChecked() else 'en'

        # Update window title
        self.setWindowTitle(self.get_text('window_title'))

        # Update all labels and buttons
        self.dir_label.setText(self.get_text('export_dir'))
        self.out_dir_label.setText(self.get_text('output_dir'))
        self.browse_btn.setText(self.get_text('browse'))
        self.browse_out_btn.setText(self.get_text('browse'))
        self.lang_label.setText(self.get_text('language'))
        self.lang_groupLab.setTitle(self.get_text('lang_settings'))

        # Update user info group box
        self.user_group.setTitle(self.get_text('user_info'))

        self.name_label.setText(self.get_text('your_name'))
        self.email_label.setText(self.get_text('your_email'))
        self.analyze_btn.setText(self.get_text('analyze'))
        self.cancel_btn.setText(self.get_text('cancel'))
        self.progress_label.setText(self.get_text('progress'))

        # Clear and update the status text
        self.status_text.clear()
        self.update_status(self.get_text('ready'))

        # Update the creator credit
        self.creator_label.setText(self.get_text('creator_credit'))

        # Update the social links
        self.linkedin_label.setText(self.get_text('follow_us_linkedin'))
        self.mastodon_label.setText(self.get_text('follow_us_mastodon'))

    def browse_directory(self):
        """Open a directory browser dialog."""
        directory = QFileDialog.getExistingDirectory(self, self.get_text('export_dir'))
        if directory:
            self.dir_edit.setText(directory)
            # Default output to same directory
            if not self.out_dir_edit.text():
                self.out_dir_edit.setText(directory)

    def browse_output_directory(self):
        """Open a directory browser dialog for output."""
        directory = QFileDialog.getExistingDirectory(self, self.get_text('output_dir'))
        if directory:
            self.out_dir_edit.setText(directory)

    def update_status(self, message):
        """Update the status text widget."""
        self.status_text.append(message)

    def update_progress(self, current, total=None):
        """Update the progress bar."""
        if total:
            progress_pct = int((current / total) * 100)
            self.progress_bar.setValue(progress_pct)
        else:
            # Indeterminate progress
            self.progress_bar.setValue(current % 100)

    def start_analysis(self):
        """Start the email analysis in a separate thread."""
        export_dir = self.dir_edit.text()
        output_dir = self.out_dir_edit.text()
        user_name = self.name_edit.text()
        user_email = self.email_edit.text()
        
        if not export_dir:
            QMessageBox.warning(self, self.get_text('window_title'), 
                               self.get_text('error_select_dir'))
            return
        
        if not output_dir:
            output_dir = export_dir
        
        # Reset progress and status
        self.progress_bar.setValue(0)
        self.status_text.clear()
        self.update_status(self.get_text('analysis_started'))
        
        # Update UI state
        self.analyze_btn.setEnabled(False)
        self.cancel_btn.setEnabled(True)
        
        # Create a new worker instance
        if self.worker:
            self.worker.cancel()
            self.worker.wait()
        
        self.worker = AnalysisWorker(
            export_dir, 
            output_dir, 
            self.current_language,
            user_name,  # Pass the user's name
            user_email  # Pass the user's email
        )
        self.worker.status_signal.connect(self.update_status)
        self.worker.progress_signal.connect(self.update_progress)
        self.worker.finished_signal.connect(self.finish_analysis)
        self.worker.start()

    def cancel_analysis(self):
        """Cancel the ongoing analysis."""
        if self.worker and self.worker.isRunning():
            self.worker.cancel()
            self.update_status(self.get_text('analysis_cancelled'))

    def finish_analysis(self, success, result):
        """Reset UI after analysis is complete."""
        self.analyze_btn.setEnabled(True)
        self.cancel_btn.setEnabled(False)

        if success:
            self.update_status(self.get_text('analysis_complete'))
            self.ask_open_directory(result)
        elif not self.worker.cancelled:
            self.update_status(self.get_text('error_occurred').format(result))

    def ask_open_directory(self, directory):
        """Ask if the user wants to open the output directory."""
        msg_box = QMessageBox(self)
        msg_box.setWindowTitle(self.get_text('window_title'))
        msg_box.setText(self.get_text('analysis_complete'))
        msg_box.setStandardButtons(QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No)
        
        # Set translated button text
        yes_button = msg_box.button(QMessageBox.StandardButton.Yes)
        yes_button.setText(self.get_text('yes'))
        
        no_button = msg_box.button(QMessageBox.StandardButton.No)
        no_button.setText(self.get_text('no'))
        
        reply = msg_box.exec()
        
        if reply == QMessageBox.StandardButton.Yes:
            self.open_directory(directory)

    def open_directory(self, directory):
        """Open the specified directory in the file explorer."""
        if not QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.abspath(directory))):
            QMessageBox.warning(self, "Error", f"Could not open directory: {directory}")


def run():
    """Open the window and return the exit code."""
    app = QApplication(sys.argv)
    window = EmailParserGUI()
    window.show()
    return app.exec()
