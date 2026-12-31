# Email Export Parser

🇫🇷 [Version française](README_FR.md)

This tool finds the newsletters and advertising emails in a copy of your mailbox. It then writes letters to unsubscribe and to have your personal data deleted.

![Demo: analyzing a mailbox export and generating the reports](assets/demo.gif)

- **It works on your computer.** The analysis sends nothing over the Internet.
- **It deletes nothing.** It writes reports, and you choose what to do with them.

## 1. Export your emails

| Your mailbox | What to do |
|--------------|------------|
| Gmail | Go to [Google Takeout](https://takeout.google.com), select only "Mail", then download the ZIP file. You do not need to unzip it. |
| Apple Mail | Select a mailbox, then choose Mailbox > Export Mailbox. |
| Outlook and others | Add your account to [Thunderbird](https://www.thunderbird.net). Export your folders in mbox format with the [ImportExportTools NG](https://github.com/thunderbird/import-export-tools-ng) add-on. |

Put the exported files in one folder. The tool reads `.mbox` and `.eml` files, ZIP files that contain them, and Outlook XML exports whose name contains "outlook".

The tool does not read the Outlook `.pst`, `.ost` and `.msg` files. It tells you how many it ignored.

## 2. Install the tool

**The simple way:** download the file for Windows, macOS or Linux from the [releases page](https://github.com/les-enovateurs/cleanup-web/releases). You do not need Python.

**With Python 3.10 or later:**

```bash
git clone https://github.com/les-enovateurs/cleanup-web
cd cleanup-web
pip install -r requirements.txt
python main.py
```

## 3. Analyze your emails

1. Choose the folder that contains your export.
2. Choose the folder for the reports. By default, the tool uses the same one.
3. Enter your name and email address. The tool writes them in the letters, and ignores the messages you sent yourself.
4. Click "Analyze Emails".

## 4. Use the reports

| File | What it contains |
|------|------------------|
| `commercial_emails_report.csv` | One line per sender domain: number of emails, dates, unsubscribe link. Open it in a spreadsheet. |
| `deletion_instructions.txt` | For each domain, the search to run in your mailbox and a letter to send. |
| `large_attachments_report.txt` | The people who sent you more than 1 MB of attachments in one email, with a message to suggest file sharing. The tool writes it only if it finds some. |

**Read the list before you send a letter.** The tool can be wrong. Each letter asks the company to delete all your data, so do not send one to your bank or to a shop where you want to keep your account.

## How the tool recognizes a commercial email

An email is commercial if one of these is true:

- it has an official unsubscribe header (`List-Unsubscribe`), the one behind the unsubscribe button of your mailbox;
- it contains at least two different words from a list, such as "offer" and "newsletter".

The tool ignores the emails you sent, and those from personal mailboxes such as Gmail, Outlook or Orange. You will miss some advertising, but you will not send a letter to a friend by mistake.

You can change both lists at the top of `main.py`: `COMMERCIAL_WORDS` and `PERSONAL_DOMAINS`.

## Command line

The command line writes the same reports, and does not need PyQt6:

```bash
python main.py ~/Downloads/Takeout --output-dir ~/Documents/Reports --language en --name "Alex Martin" --email alex@example.com
```

| Option | Use | Default |
|--------|-----|---------|
| `--output-dir` | Folder for the reports | The export folder |
| `--language` | Language of the letters: `en`, `fr` or `both` | `en` |
| `--name` | Your name, to sign the letters | "Your Name", to replace by hand |
| `--email` | Your email address | The most frequent recipient in the export |

## If something goes wrong

| Problem | Solution |
|---------|----------|
| "Found 0 email files" | Check that the folder contains `.mbox`, `.eml` or `.zip` files. |
| "Ignored … Outlook files" | Export these emails with Thunderbird, as explained in step 1. |
| No commercial emails found | Check that you exported the right folder. |
| A letter has no address | The sender uses a "no-reply" address. Look for a contact in the company's privacy policy. |

For anything else, [open an issue](https://github.com/les-enovateurs/cleanup-web/issues). Do not attach your emails or reports: they contain personal data, and everyone can read the issues.

## Contributing

The code has two files:

- `main.py` reads the emails, writes the reports and handles the command line;
- `gui.py` contains the window.

Run the tests before you open a pull request:

```bash
python -m unittest discover -s tests
```

## License

The source code is under the [European Union Public Licence 1.2 (EUPL-1.2)](LICENSE).

The released executables bundle PyQt6, which is licensed under GPL 3.0: they are therefore distributed under the terms of the GPL 3.0.

## Created by

[Jérémy Pastouret](https://github.com/jenovateurs) created this tool, made with ❤️ by [Les E-novateurs](https://les-enovateurs.com).

![Les E-novateurs](assets/les-enovateurs-logo.webp)

Follow us on [LinkedIn](https://www.linkedin.com/company/les-enovateurs) and [Mastodon](https://mastodon.social/@enovateurs_media).
