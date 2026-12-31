import os
import email
import html
import mailbox
import re
import csv
import tempfile
import zipfile
import xml.etree.ElementTree as ET
import sys
import traceback
from email.utils import parseaddr, parsedate_to_datetime
from datetime import datetime, timezone
from collections import defaultdict, Counter
from email.header import decode_header, make_header
import argparse


def decode_text(value):
    """Decode an encoded header such as =?UTF-8?B?...?= into readable text."""
    try:
        return str(make_header(decode_header(value)))
    except Exception:  # Malformed headers raise various errors, keep the raw text
        return str(value)


# Two different words make a message commercial
COMMERCIAL_WORDS = [
    # English
    'unsubscribe', 'marketing', 'newsletter', 'subscription', 'promotional',
    'offer', 'discount', 'sale', 'deal', 'advertisement', 'sponsored',
    'coupon', 'promo', 'limited time', 'special offer',

    # French
    'désabonner', 'désabonnement', 'infolettre', 'bulletin',
    'abonnement', 'promotionnel', 'promotion', 'offre', 'remise', 'solde',
    'réduction', 'vente', 'publicité', 'parrainé',
    'durée limitée', 'offre spéciale', 'annulation'
]
# Longest first, so that "special offer" counts once
COMMERCIAL_REGEX = re.compile(
    r'\b(%s)s?\b' % '|'.join(sorted(COMMERCIAL_WORDS, key=len, reverse=True)), re.IGNORECASE)

# Mailboxes for the general public: companies write from their own domain
PERSONAL_DOMAINS = {
    'gmail.com', 'googlemail.com', 'outlook.com', 'outlook.fr', 'hotmail.com', 'hotmail.fr',
    'hotmail.co.uk', 'live.com', 'live.fr', 'live.co.uk', 'msn.com', 'yahoo.com', 'yahoo.fr',
    'yahoo.co.uk', 'ymail.com', 'icloud.com', 'me.com', 'mac.com', 'aol.com', 'orange.fr',
    'wanadoo.fr', 'free.fr', 'sfr.fr', 'neuf.fr', 'cegetel.net', 'laposte.net', 'bbox.fr',
    'numericable.fr', 'club-internet.fr', 'proton.me', 'protonmail.com', 'pm.me', 'tuta.com',
    'tutanota.com', 'gmx.com', 'gmx.fr', 'gmx.net', 'gmx.de', 'web.de', 'mail.com'
}


# Signature of the letters when the user gives no name
DEFAULT_NAMES = {'en': "Your Name", 'fr': "Votre nom"}


class EmailExportParser:
    def __init__(self, export_dir=None):
        """
        Initialize the parser with the directory containing the email export files.
        
        Args:
            export_dir (str, optional): Path to the directory containing email export files
        """
        self.export_dir = export_dir
        self.commercial_emails = defaultdict(list)
        self.unsubscribe_urls = {}
        self.status_callback = None
        self.progress_callback = None
        self.cancelled = False
        self.file_progress = (0, 1)  # Files already read, files to read
        self.total_emails_processed = 0
        self.commercial_emails_found = 0
        self.recipient_emails = Counter()  # Track recipient email addresses
        self.large_attachments = defaultdict(list)  # {sender_email: [(date, subject, size)]}
        self.user_email = ''  # Optional, to ignore the messages sent by the user

    def set_status_callback(self, callback):
        """Set a callback function to receive status updates."""
        self.status_callback = callback

    def set_progress_callback(self, callback):
        """Set a callback function to receive progress updates."""
        self.progress_callback = callback

    def update_status(self, message):
        """Update status with a message."""
        if self.status_callback:
            self.status_callback(message)
        else:
            print(message)

    def update_progress(self, current, total=None):
        """Update progress."""
        if self.progress_callback:
            self.progress_callback(current, total)

    def parse_export(self):
        """Parse the email export files and identify commercial emails."""
        if not self.export_dir:
            raise ValueError("Export directory not set")

        # Check if the directory exists
        if not os.path.exists(self.export_dir):
            raise FileNotFoundError(f"Export directory {self.export_dir} not found")

        self.update_status(f"Starting to process files in: {self.export_dir}")
        self.commercial_emails.clear()
        self.unsubscribe_urls.clear()
        self.large_attachments.clear()
        self.total_emails_processed = 0
        self.commercial_emails_found = 0

        # Get list of all files to process for progress estimation
        all_files = []
        outlook_files = 0
        for root, _, files in os.walk(self.export_dir):
            for file in files:
                ext = os.path.splitext(file)[1].lower()
                if ext in ['.mbox', '.eml', '.xml', '.zip'] or file == 'mbox':
                    all_files.append(os.path.join(root, file))
                elif ext in ['.pst', '.ost', '.msg']:
                    outlook_files += 1

        total_files = len(all_files)
        self.update_status(f"Found {total_files} email files to process")
        if outlook_files:
            self.update_status(f"Ignored {outlook_files} Outlook files (.pst, .ost, .msg): "
                               "export them to .mbox or .eml, see the README")

        # Process various email export formats
        files_processed = 0
        for file_path in all_files:
            if self.cancelled:
                break
            try:
                file_name = os.path.basename(file_path)
                file_ext = os.path.splitext(file_name)[1].lower()

                # Update progress
                self.file_progress = (files_processed, total_files)
                self.update_progress(files_processed, total_files)
                files_processed += 1
                self.update_status(f"Processing file {files_processed}/{total_files}: {file_name}")

                # Detect file type and process accordingly
                # Apple Mail exports a "Name.mbox" folder that holds a file named "mbox"
                if file_ext == '.mbox' or file_name == 'mbox':
                    self._process_mbox(file_path)
                elif file_ext == '.eml':
                    self._process_eml(file_path)
                elif file_ext == '.xml' and 'outlook' in file_name.lower():
                    self._process_outlook_xml(file_path)
                elif file_ext == '.zip':
                    self._process_zip(file_path)
            except Exception as e:
                self.update_status(f"Error processing {file_path}: {str(e)}")

        self._ignore_user_messages()

        if not self.cancelled:
            self.update_progress(1, 1)
        self.update_status(f"Completed processing {files_processed} files")
        self.update_status(f"Processed {self.total_emails_processed} emails total")
        self.update_status(f"Found {self.commercial_emails_found} commercial emails from {len(self.commercial_emails)} domains")

        return self.commercial_emails

    def _ignore_user_messages(self):
        """Remove the messages sent by the user: the given address, else the main recipient."""
        main_recipient = next((address for address, _ in self.recipient_emails.most_common(1)), '')
        user_email = (self.user_email.strip() or main_recipient).lower()

        for domain, emails in list(self.commercial_emails.items()):
            # Some newsletters are sent to their own address: they are not from the user
            kept = [e for e in emails if e['mailing_list'] or e['from_email'].lower() != user_email]
            self.commercial_emails_found -= len(emails) - len(kept)
            if kept:
                self.commercial_emails[domain] = kept
            else:
                del self.commercial_emails[domain]
                self.unsubscribe_urls.pop(domain, None)

        for sender in list(self.large_attachments):
            if sender.lower() == user_email:
                del self.large_attachments[sender]

    def _process_mbox(self, mbox_path):
        """Process an .mbox file containing multiple emails."""
        self.update_status(f"Processing Gmail mbox file: {os.path.basename(mbox_path)}")

        mbox = mailbox.mbox(mbox_path)
        total_msgs = len(mbox)
        self.update_status(f"Found {total_msgs} messages in mbox file")

        for i, msg in enumerate(mbox):
            if self.cancelled:
                break
            if i % 100 == 0:  # Update progress every 100 emails
                self.update_status(f"Processing email {i+1}/{total_msgs} in {os.path.basename(mbox_path)}")
                done, files = self.file_progress
                self.update_progress(int(100 * (done + i / total_msgs) / files), 100)

            try:
                self._analyze_email(msg)
                self.total_emails_processed += 1
            except Exception as e:
                self.update_status(f"Error processing message {i+1}: {e}")

        mbox.close()

    def _process_eml(self, eml_path):
        """Process a single .eml file."""
        if self.cancelled:  # A ZIP can hold thousands of them
            return
        self.update_status(f"Processing .eml file: {os.path.basename(eml_path)}")
        try:
            with open(eml_path, 'rb') as f:
                msg = email.message_from_binary_file(f)
                self._analyze_email(msg)
                self.total_emails_processed += 1
        except Exception as e:
            self.update_status(f"Error processing {eml_path}: {e}")

    def _process_outlook_xml(self, xml_path):
        """Process Outlook XML export file."""
        self.update_status(f"Processing Outlook XML file: {os.path.basename(xml_path)}")
        try:
            tree = ET.parse(xml_path)
            root = tree.getroot()

            message_elems = root.findall('.//Message')
            total_msgs = len(message_elems)
            self.update_status(f"Found {total_msgs} messages in XML file")

            for i, message_elem in enumerate(message_elems):
                if self.cancelled:
                    break
                if i % 100 == 0:  # Update progress every 100 emails
                    self.update_status(f"Processing email {i+1}/{total_msgs} in {os.path.basename(xml_path)}")

                # Create an email message from XML data
                msg = email.message.EmailMessage()

                # Extract fields from XML
                for field in ['Subject', 'From', 'To', 'Date']:
                    elem = message_elem.find(f'.//{field}')
                    if elem is not None and elem.text:
                        msg[field] = ' '.join(elem.text.split())

                # Get body
                body_elem = message_elem.find('.//Body')
                if body_elem is not None and body_elem.text:
                    msg.set_content(body_elem.text)

                self._analyze_email(msg)
                self.total_emails_processed += 1

        except Exception as e:
            self.update_status(f"Error processing Outlook XML file {xml_path}: {e}")

    def _process_zip(self, zip_path):
        """Process a ZIP export (Google Takeout, Outlook) containing emails."""
        self.update_status(f"Processing ZIP export: {os.path.basename(zip_path)}")
        try:
            with zipfile.ZipFile(zip_path, 'r') as zip_ref:
                # List all files in the zip
                file_list = zip_ref.namelist()
                self.update_status(f"Found {len(file_list)} files in ZIP archive")

                with tempfile.TemporaryDirectory() as temp_dir:
                    # Extract files
                    self.update_status("Extracting files to temporary directory...")
                    zip_ref.extractall(temp_dir)

                    # Process the extracted files
                    extracted_files = []
                    for root, _, files in os.walk(temp_dir):
                        for file in files:
                            file_path = os.path.join(root, file)
                            if file.lower().endswith(('.mbox', '.eml', '.xml')) or file == 'mbox':
                                extracted_files.append(file_path)

                    self.update_status(f"Found {len(extracted_files)} email files in the ZIP archive")

                    # Process each file
                    for i, file_path in enumerate(extracted_files):
                        file_name = os.path.basename(file_path)
                        file_ext = os.path.splitext(file_name)[1].lower()
                        self.update_status(f"Processing extracted file {i+1}/{len(extracted_files)}: {file_name}")

                        if file_ext == '.mbox' or file_name == 'mbox':
                            self._process_mbox(file_path)
                        elif file_ext == '.eml':
                            self._process_eml(file_path)
                        elif file_ext == '.xml':
                            self._process_outlook_xml(file_path)

        except Exception as e:
            self.update_status(f"Error processing ZIP file {zip_path}: {e}")

    def _analyze_email(self, msg):
        """Analyze an email message to determine if it's commercial."""
        # Extract basic information
        from_name, from_email = parseaddr(str(msg.get('From', '')))
        from_name = decode_text(from_name)
        subject = decode_text(msg.get('Subject', ''))
        date_str = msg.get('Date', '')

        # Try to parse the date
        try:
            date = parsedate_to_datetime(date_str)
            # "-0000" gives a date without a timezone, which cannot be compared to the others
            if date.tzinfo is None:
                date = date.replace(tzinfo=timezone.utc)
        except Exception:  # Malformed dates raise various errors, keep the message anyway
            date = None

        # Look for unsubscribe links and commercial indicators
        commercial_words = set()
        unsubscribe_url = None

        # Check headers for List-Unsubscribe
        unsubscribe_header = str(msg.get('List-Unsubscribe', ''))
        if unsubscribe_header:
            url_match = re.search(r'<(https?://[^<>]+)>', unsubscribe_header)
            if url_match:
                unsubscribe_url = url_match.group(1)

        # Check email body for commercial indicators and unsubscribe links
        for part in msg.walk():
            content_type = part.get_content_type()

            if content_type in ('text/plain', 'text/html'):
                try:
                    payload = part.get_payload(decode=True)
                    try:
                        content = payload.decode(part.get_content_charset() or 'utf-8', errors='replace')
                    except LookupError:  # Unknown charset name
                        content = payload.decode('utf-8', errors='replace')

                    # Look for commercial words, outside the HTML code
                    text = content
                    if content_type == 'text/html':
                        text = re.sub(r'<style\b[^<]*(?:<(?!/style)[^<]*)*', ' ', content, flags=re.IGNORECASE)
                        text = html.unescape(re.sub(r'<[^<>]+>', ' ', text))
                    commercial_words.update(word.lower() for word in COMMERCIAL_REGEX.findall(text))

                    # Look for unsubscribe URLs
                    if not unsubscribe_url:
                        unsubscribe_url = find_unsubscribe_url(content)

                except Exception:
                    pass  # Silently continue on content decoding errors

        # Without a web link, keep the address that takes unsubscribe requests by email
        if not unsubscribe_url:
            mailto_match = re.search(r'<(mailto:[^<>]+)>', unsubscribe_header, re.IGNORECASE)
            if mailto_match:
                unsubscribe_url = mailto_match.group(1)

        # If it's a commercial email, add it to our collection
        is_commercial = bool(unsubscribe_header) or len(commercial_words) >= 2
        domain = from_email.split('@')[-1].lower()
        if is_commercial and from_email and domain not in PERSONAL_DOMAINS:
            self.commercial_emails_found += 1
            self.commercial_emails[domain].append({
                'from_name': from_name,
                'from_email': from_email,
                'subject': subject,
                'date': date.strftime("%Y-%m-%d %H:%M:%S") if date else 'Unknown',
                'unsubscribe_url': unsubscribe_url,
                'mailing_list': bool(unsubscribe_header)
            })

            # Keep a web link over an address to write to, then the most recent one
            if unsubscribe_url:
                rank = (not unsubscribe_url.lower().startswith('mailto:'),
                        date or datetime.min.replace(tzinfo=timezone.utc))
                if domain not in self.unsubscribe_urls or rank > self.unsubscribe_urls[domain]['rank']:
                    self.unsubscribe_urls[domain] = {'url': unsubscribe_url, 'rank': rank}

        # Get recipient email(s)
        for header in ['To', 'Delivered-To', 'X-Original-To', 'Envelope-To']:
            if msg.get(header):
                _, recipient_email = parseaddr(msg.get(header, ''))
                if recipient_email and '@' in recipient_email:
                    self.recipient_emails[recipient_email.lower()] += 1

        # Record senders of attachments larger than 1 MB in total
        attachments_size = sum(len(part.get_payload(decode=True) or b'')
                               for part in msg.walk() if part.get_filename())
        if from_email and attachments_size > 1024 * 1024:
            self.large_attachments[from_email].append(
                (date.strftime("%Y-%m-%d %H:%M") if date else "Unknown date", subject, attachments_size))

    def write_reports(self, output_dir, language='en', user_name='', user_email=''):
        """Write all the reports in a directory, then list them."""
        # Not before the analysis: it would create a mistyped export directory
        os.makedirs(output_dir, exist_ok=True)
        paths = [os.path.join(output_dir, 'commercial_emails_report.csv'),
                 os.path.join(output_dir, 'deletion_instructions.txt')]
        self.generate_deletion_report(paths[0])
        self.generate_deletion_instructions(paths[1], language, user_name, user_email)
        if self.large_attachments:
            paths.append(os.path.join(output_dir, 'large_attachments_report.txt'))
            self.generate_large_attachments_report(paths[2], language, user_name)

        self.update_status("\nAnalysis complete!")
        self.update_status(f"Found {self.commercial_emails_found} commercial emails")
        self.update_status(f"From {len(self.commercial_emails)} unique domains")
        self.update_status("\nReports saved to:")
        for path in paths:
            self.update_status(f"- {path}")

    def generate_deletion_report(self, output_file='commercial_emails_report.csv'):
        """Generate a CSV report of commercial emails for deletion."""
        self.update_status(f"Generating CSV report: {output_file}")
        with open(output_file, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(['Domain', 'Email Count', 'First Email Date', 'Last Email Date',
                             'Sender Names', 'Sample Email', 'Unsubscribe URL'])

            for domain, emails in sorted(self.commercial_emails.items(),
                                         key=lambda x: len(x[1]), reverse=True):
                if emails:
                    # Sort emails by date
                    sorted_emails = sorted((e for e in emails if e['date'] != 'Unknown'), key=lambda x: x['date']) or emails
                    first_date = sorted_emails[0]['date'] if sorted_emails else 'Unknown'
                    last_date = sorted_emails[-1]['date'] if sorted_emails else 'Unknown'

                    # Get unique sender names
                    sender_names = set(email['from_name'] for email in emails if email['from_name'])
                    sender_names_str = ', '.join(list(sender_names)[:3])
                    if len(sender_names) > 3:
                        sender_names_str += f", and {len(sender_names) - 3} more"

                    # Get sample email for reference
                    sample_email = sorted_emails[-1]['subject'] if sorted_emails else 'N/A'

                    # Get unsubscribe URL
                    unsubscribe_url = self.unsubscribe_urls.get(domain, {}).get('url', '')

                    writer.writerow([
                        safe_cell(domain),
                        len(emails),
                        first_date,
                        last_date,
                        safe_cell(sender_names_str),
                        safe_cell(sample_email),
                        safe_cell(unsubscribe_url)
                    ])

        self.update_status(f"Report generated: {output_file}")
        return output_file

    def generate_deletion_instructions(self, output_file, language='en', user_name='', user_email=''):
        """
        Generate instructions for deleting commercial emails.
        
        Args:
            output_file (str): Path to the output file
            language (str): Language for instructions ('en', 'fr', or 'both')
            user_name (str): User's name to include in templates
            user_email (str): User's email to include in templates
        """
        # Instructions templates in different languages
        templates = {
            'en': {
                'header': "INSTRUCTIONS FOR DELETING COMMERCIAL EMAILS\n\n",
                'intro': "The following instructions will help you delete commercial emails from your account.\n\n",
                'step1': "1. For each domain below, search for emails from that domain in your email client.\n",
                'step2': "2. Review the emails and delete those you no longer need.\n",
                'step3': "3. Consider unsubscribing from mailing lists you no longer want to receive.\n\n",
                'domain_header': "DOMAIN: {domain} ({count} emails)\n",
                'search_query': "Search query: from:{domain}\n",
                'to': "To",
                'unsubscribe': "Unsubscribe request template:\n\n"
                               "Subject: Unsubscribe request and GDPR data deletion\n\n"
                               "Dear Sir/Madam,\n\n"
                               "I am writing to request the following actions regarding my personal data:\n\n"
                               "1. Please unsubscribe {email} from all your mailing lists and marketing communications.\n"
                               "2. As per my rights under the General Data Protection Regulation (GDPR), please delete all personal data you hold about me from your systems, including but not limited to my contact information, browsing history, purchase history, and any derived data profiles.\n"
                               "3. Please confirm in writing when this deletion has been completed.\n\n"
                               "If I do not receive confirmation within 30 days, I reserve the right to lodge a complaint with the relevant data protection authority.\n\n"
                               "Thank you for your prompt attention to this matter.\n\n"
                               "Regards,\n"
                               "{name}\n\n",
                'footer': "End of instructions. Good luck cleaning up your inbox!"
            },
            'fr': {
                'header': "INSTRUCTIONS POUR SUPPRIMER LES EMAILS COMMERCIAUX\n\n",
                'intro': "Les instructions suivantes vous aideront à supprimer les emails commerciaux de votre compte.\n\n",
                'step1': "1. Pour chaque domaine ci-dessous, recherchez les emails de ce domaine dans votre client de messagerie.\n",
                'step2': "2. Examinez les emails et supprimez ceux dont vous n'avez plus besoin.\n",
                'step3': "3. Envisagez de vous désabonner des listes de diffusion que vous ne souhaitez plus recevoir.\n\n",
                'domain_header': "DOMAINE: {domain} ({count} emails)\n",
                'search_query': "Requête de recherche: from:{domain}\n",
                'to': "À",
                'unsubscribe': "Modèle de demande de désabonnement:\n\n"
                               "Objet: Demande de désabonnement et suppression de données RGPD\n\n"
                               "Madame, Monsieur,\n\n"
                               "Je vous écris pour demander les actions suivantes concernant mes données personnelles :\n\n"
                               "1. Veuillez désabonner {email} de toutes vos listes de diffusion et communications marketing.\n"
                               "2. Conformément à mes droits en vertu du Règlement Général sur la Protection des Données (RGPD), veuillez supprimer toutes les données personnelles que vous détenez à mon sujet de vos systèmes, y compris, mais sans s'y limiter, mes coordonnées, mon historique de navigation, mon historique d'achat, et tous les profils de données dérivés.\n"
                               "3. Veuillez confirmer par écrit lorsque cette suppression aura été effectuée.\n\n"
                               "Si je ne reçois pas de confirmation dans les 30 jours, je me réserve le droit de déposer une plainte auprès de l'autorité de protection des données compétente.\n\n"
                               "Je vous remercie de votre attention concernant ma demande.\n\n"
                               "Cordialement,\n"
                               "{name}\n\n",
                'footer': "Fin des instructions. Bonne chance pour le nettoyage de votre boîte de réception!"
            }
        }

        # Determine the most common recipient email
        most_common_email = None
        if self.recipient_emails:
            most_common_email = self.recipient_emails.most_common(1)[0][0]
        
        # Use provided email, most common detected email, or placeholder
        email_placeholder = user_email if user_email else (most_common_email if most_common_email else "your.email@example.com")
        
        names = {lang: user_name.strip() or DEFAULT_NAMES[lang] for lang in templates}

        languages = ['en', 'fr'] if language == 'both' else [language]

        with open(output_file, 'w', encoding='utf-8') as f:
            f.write("\n\n---\n\n".join(
                ''.join(templates[lang][part] for part in ('header', 'intro', 'step1', 'step2', 'step3'))
                for lang in languages))

            # Write domain-specific instructions
            sorted_domains = sorted(self.commercial_emails.keys(),
                                   key=lambda x: len(self.commercial_emails[x]),
                                   reverse=True)

            for domain in sorted_domains:
                emails = self.commercial_emails[domain]
                count = len(emails)
                
                # Write to the most recent sender of this domain
                latest = max(emails, key=lambda e: '' if e['date'] == 'Unknown' else e['date'])
                contact_email = latest['from_email']

                # Nobody reads replies sent to a no-reply address
                recipients = {'en': contact_email, 'fr': contact_email}
                if re.search(r'(^|[-_.+])(no|do[-_.]?not|ne[-_.]?pas)[-_.]?(reply|repondre)',
                             contact_email.split('@')[0], re.IGNORECASE):
                    recipients = {
                        'en': f"(contact address to find in the privacy policy of {domain})",
                        'fr': f"(adresse de contact à chercher dans la politique de confidentialité de {domain})"
                    }

                f.write("\n" + "-" * 50 + "\n\n")

                f.write("\n---\n\n".join(
                    templates[lang]['domain_header'].format(domain=domain, count=count)
                    + templates[lang]['search_query'].format(domain=domain)
                    + f"{templates[lang]['to']}: {recipients[lang]}\n\n"
                    + templates[lang]['unsubscribe'].format(email=email_placeholder, name=names[lang])
                    for lang in languages))

            # Write footer
            f.write("\n" + "-" * 50 + "\n\n")
            f.write("\n\n---\n\n".join(templates[lang]['footer'] for lang in languages))

    def generate_large_attachments_report(self, output_file, language='en', user_name=''):
        """Generate a report for emails with large attachments."""
        templates = {
            'en': {
                'header': "LARGE ATTACHMENTS REPORT\n\n"
                         "The following users have sent emails with attachments larger than 1MB.\n"
                         "You may want to send them a friendly reminder about using file sharing services.\n\n",
                'email_template': "Email Template:\n\n"
                                "Subject: Regarding Large Email Attachments\n\n"
                                "Hello,\n\n"
                                "I noticed that you've sent me some emails with large attachments. "
                                "While I appreciate you sharing these files, large attachments can quickly fill up "
                                "email storage space and may be blocked by email servers.\n\n"
                                "For future reference, I recommend using file sharing services like:\n"
                                "- SwissTransfer (https://www.swisstransfer.com/)\n"
                                "- WeTransfer (https://wetransfer.com/)\n"
                                "- Google Drive (https://drive.google.com/)\n\n"
                                "These services are free, secure, and much more efficient for sharing large files.\n\n"
                                "Thank you for your understanding!\n\n"
                                "Best regards,\n"
                                "{name}\n\n",
                'sender_header': "\nSender: {}\n",
                'email_details': "  - Date: {}\n    Subject: {}\n    Size: {:.1f} MB\n"
            },
            'fr': {
                'header': "RAPPORT DES PIÈCES JOINTES VOLUMINEUSES\n\n"
                         "Les utilisateurs suivants ont envoyé des emails avec des pièces jointes supérieures à 1MB.\n"
                         "Vous pouvez leur envoyer un rappel amical concernant l'utilisation des services de partage de fichiers.\n\n",
                'email_template': "Modèle d'email:\n\n"
                                "Objet: Concernant les pièces jointes volumineuses\n\n"
                                "Bonjour,\n\n"
                                "J'ai remarqué que vous m'avez envoyé des emails avec des pièces jointes volumineuses. "
                                "Bien que j'apprécie que vous partagiez ces fichiers, les pièces jointes volumineuses peuvent "
                                "rapidement remplir l'espace de stockage des emails et peuvent être bloquées par les serveurs de messagerie.\n\n"
                                "Pour référence future, je recommande d'utiliser des services de partage de fichiers comme:\n"
                                "- SwissTransfer (https://www.swisstransfer.com/)\n"
                                "- WeTransfer (https://wetransfer.com/)\n"
                                "- Google Drive (https://drive.google.com/)\n\n"
                                "Ces services sont gratuits, sécurisés et beaucoup plus efficaces pour partager des fichiers volumineux.\n\n"
                                "Merci de votre compréhension!\n\n"
                                "Cordialement,\n"
                                "{name}\n\n",
                'sender_header': "\nExpéditeur: {}\n",
                'email_details': "  - Date: {}\n    Objet: {}\n    Taille: {:.1f} MB\n"
            }
        }

        # Senders by total attachment size, their messages by date
        senders = sorted(self.large_attachments.items(),
                         key=lambda x: sum(size for _, _, size in x[1]), reverse=True)

        with open(output_file, 'w', encoding='utf-8') as f:
            for i, lang in enumerate(['en', 'fr'] if language == 'both' else [language]):
                if i:
                    f.write("\n\n---\n\n")
                f.write(templates[lang]['header'])
                f.write(templates[lang]['email_template'].format(name=user_name.strip() or DEFAULT_NAMES[lang]))
                f.write("-" * 50 + "\n")
                f.write("\nDetailed Report:\n")

                for sender, attachments in senders:
                    f.write(templates[lang]['sender_header'].format(sender))
                    for date_str, subject, size in sorted(attachments, key=lambda x: x[0]):
                        f.write(templates[lang]['email_details'].format(date_str, subject, size / (1024 * 1024)))
                    total_size = sum(size for _, _, size in attachments)
                    f.write(f"  Total: {total_size / (1024 * 1024):.1f} MB\n")


UNSUBSCRIBE_WORDS = re.compile(
    r'unsubscribe|opt[ -]?out|d[ée]sabonne|d[ée]sinscri'
    r"|annul(?:er|ation) (?:de )?(?:l['’]|mon |votre |cet )?abonnement", re.IGNORECASE)


def find_unsubscribe_url(content):
    """Return the unsubscribe link of a text or HTML body, or None."""
    # HTML links: the address or the link text must mention unsubscribing
    # Tags are read one by one: a single regex up to </a> is very slow on unclosed links
    link = None
    for tag in re.finditer(r'<a\b[^<>]*>|</a>', content, re.IGNORECASE):
        if tag.group(0).startswith('</'):
            if link and UNSUBSCRIBE_WORDS.search(html.unescape(content[link_end:tag.start()])):
                return link
            link = None
            continue
        href = re.search(r'\shref\s*=\s*["\'](https?://[^"\']+)["\']', tag.group(0), re.IGNORECASE)
        link, link_end = html.unescape(href.group(1)) if href else None, tag.end()
        if link and UNSUBSCRIBE_WORDS.search(link):
            return link

    # Plain text: an address that mentions unsubscribing, else the closest one within 50 characters
    text = html.unescape(re.sub(r'<[^<>]+>', ' ', content))
    urls = list(re.finditer(r'https?://[^\s<>"\']+[^\s<>"\'.,)]', text))
    for url in urls:
        if UNSUBSCRIBE_WORDS.search(url.group(0)):
            return url.group(0)

    # In text order, the closest address and word are always next to each other
    spans = sorted([(m.start(), m.end(), m.group(0)) for m in urls]
                   + [(m.start(), m.end(), None) for m in UNSUBSCRIBE_WORDS.finditer(text)],
                   key=lambda span: span[:2])
    distances = [(right[0] - left[1], left[2] or right[2])
                 for left, right in zip(spans, spans[1:]) if bool(left[2]) != bool(right[2])]
    distance, closest = min(distances, default=(51, None))
    return closest if distance <= 50 else None


def safe_cell(value):
    """Prevent spreadsheets from reading the value as a formula."""
    # Excel may split columns on ";" and drop a quote at the start of a cell
    return re.sub(r'(^|[;\t\r\n])((?:[^\S\t\r\n]|")*[=+\-@])', r"\1'\2", str(value))


class EmailParserCLI:
    """Command-line interface for the Email Export Parser."""

    def __init__(self):
        self.parser = EmailExportParser()

    def run(self):
        """Run the command-line interface."""
        # Parse command-line arguments
        arg_parser = argparse.ArgumentParser(
            description='Parse email exports to identify commercial senders'
        )
        arg_parser.add_argument('export_dir', help='Directory containing email export files')
        arg_parser.add_argument(
            '--output-dir',
            help='Directory to save output reports (defaults to export directory)',
            default=None
        )
        arg_parser.add_argument(
            '--language',
            help='Language for deletion instructions: en, fr, or both',
            choices=['en', 'fr', 'both'],
            default='en'
        )

        arg_parser.add_argument('--name', help='Your name, to sign the letters', default='')
        arg_parser.add_argument('--email', help='Your email address, to write in the letters', default='')

        args = arg_parser.parse_args()

        # Set export directory
        self.parser.export_dir = args.export_dir
        self.parser.user_email = args.email

        # Set output directory
        output_dir = args.output_dir if args.output_dir else args.export_dir

        try:
            # Parse export
            print(f"Starting email export analysis from: {args.export_dir}")
            self.parser.parse_export()

            self.parser.write_reports(output_dir, args.language, args.name, args.email)

        except Exception as e:
            print(f"Error: {str(e)}")
            traceback.print_exc()
            return 1

        return 0


def main():
    """Main entry point for the application."""
    if len(sys.argv) > 1:
        # CLI mode
        if sys.stdout:  # None in the Windows executable
            sys.stdout.reconfigure(errors='replace')  # An old console cannot print every file name
        print("\nEmail Export Parser")
        print("Powered by Les E-novateurs (https://les-enovateurs.com)")
        print("-" * 50 + "\n")
        cli = EmailParserCLI()
        sys.exit(cli.run())
    else:
        # GUI mode
        from gui import run  # Here, so that the command line works without PyQt6
        sys.exit(run())


if __name__ == "__main__":
    main()