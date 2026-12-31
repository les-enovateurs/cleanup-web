# Email Export Parser

🇬🇧 [English version](README.md)

Cet outil repère les newsletters et les publicités dans une copie de votre boîte mail. Il rédige ensuite des lettres pour vous désabonner et faire supprimer vos données personnelles.

![Démonstration : analyse d'un export et création des rapports](assets/demo.gif)

- **Tout se passe sur votre ordinateur.** L'analyse n'envoie rien sur Internet.
- **Il ne supprime rien.** Il écrit des rapports, et vous choisissez quoi en faire.

## 1. Exporter vos e-mails

| Votre messagerie | Ce qu'il faut faire |
|------------------|---------------------|
| Gmail | Allez sur [Google Takeout](https://takeout.google.com), sélectionnez uniquement « Messagerie », puis téléchargez le fichier ZIP. Inutile de le décompresser. |
| Apple Mail | Sélectionnez une boîte, puis choisissez Boîte aux lettres > Exporter la boîte aux lettres. |
| Outlook et les autres | Ajoutez votre compte à [Thunderbird](https://www.thunderbird.net). Exportez vos dossiers au format mbox avec l'extension [ImportExportTools NG](https://github.com/thunderbird/import-export-tools-ng). |

Mettez les fichiers exportés dans un même dossier. L'outil lit les fichiers `.mbox` et `.eml`, les ZIP qui en contiennent, et les exports XML d'Outlook dont le nom contient « outlook ».

L'outil ne lit pas les fichiers Outlook `.pst`, `.ost` et `.msg`. Il vous indique combien il en a ignoré.

## 2. Installer l'outil

**Le plus simple :** téléchargez le fichier pour Windows, macOS ou Linux depuis la [page des versions](https://github.com/les-enovateurs/cleanup-web/releases). Vous n'avez pas besoin de Python.

**Avec Python 3.10 ou plus récent :**

```bash
git clone https://github.com/les-enovateurs/cleanup-web
cd cleanup-web
pip install -r requirements.txt
python main.py
```

## 3. Analyser vos e-mails

1. Choisissez le dossier qui contient votre export.
2. Choisissez le dossier des rapports. Par défaut, l'outil utilise le même.
3. Indiquez votre nom et votre e-mail. L'outil les écrit dans les lettres, et ignore les messages que vous avez envoyés.
4. Cliquez sur « Analyser les Emails ».

## 4. Utiliser les rapports

| Fichier | Contenu |
|---------|---------|
| `commercial_emails_report.csv` | Une ligne par domaine : nombre d'e-mails, dates, lien de désinscription. Ouvrez-le dans un tableur. |
| `deletion_instructions.txt` | Pour chaque domaine, la recherche à faire dans votre messagerie et une lettre à envoyer. |
| `large_attachments_report.txt` | Les personnes qui vous ont envoyé plus de 1 Mo de pièces jointes dans un e-mail, avec un message pour proposer le partage de fichiers. L'outil ne l'écrit que s'il en trouve. |

**Relisez la liste avant d'envoyer une lettre.** L'outil peut se tromper. Chaque lettre demande à l'entreprise de supprimer toutes vos données : n'en envoyez pas à votre banque, ni à une boutique où vous voulez garder votre compte.

## Comment l'outil reconnaît un e-mail commercial

Un e-mail est commercial dans l'un de ces deux cas :

- il a un en-tête officiel de désinscription (`List-Unsubscribe`), celui du bouton de désinscription de votre messagerie ;
- il contient au moins deux mots différents d'une liste, comme « offre » et « newsletter ».

L'outil ignore les e-mails que vous avez envoyés et ceux des messageries personnelles comme Gmail, Outlook ou Orange. Vous manquerez quelques publicités, mais vous n'enverrez pas de lettre à un proche par erreur.

Vous pouvez modifier les deux listes en haut de `main.py` : `COMMERCIAL_WORDS` et `PERSONAL_DOMAINS`.

## Ligne de commande

La ligne de commande écrit les mêmes rapports, et n'a pas besoin de PyQt6 :

```bash
python main.py ~/Downloads/Takeout --output-dir ~/Documents/Rapports --language fr --name "Alex Martin" --email alex@example.com
```

| Option | Rôle | Par défaut |
|--------|------|------------|
| `--output-dir` | Dossier des rapports | Le dossier de l'export |
| `--language` | Langue des lettres : `en`, `fr` ou `both` (les deux) | `en` |
| `--name` | Votre nom, pour signer les lettres | « Votre nom », à remplacer à la main |
| `--email` | Votre adresse e-mail | Le destinataire le plus fréquent de l'export |

## En cas de problème

| Problème | Solution |
|----------|----------|
| « Found 0 email files » | Vérifiez que le dossier contient des fichiers `.mbox`, `.eml` ou `.zip`. |
| « Ignored … Outlook files » | Exportez ces e-mails avec Thunderbird, comme expliqué à l'étape 1. |
| Aucun e-mail commercial trouvé | Vérifiez que vous avez exporté le bon dossier. |
| Une lettre n'a pas d'adresse | L'expéditeur utilise une adresse « no-reply ». Cherchez un contact dans la politique de confidentialité de l'entreprise. |

Pour le reste, [ouvrez une issue](https://github.com/les-enovateurs/cleanup-web/issues). N'y joignez ni vos e-mails ni vos rapports : ils contiennent des données personnelles, et tout le monde peut lire les issues.

## Contribuer

Le code tient en deux fichiers :

- `main.py` lit les e-mails, écrit les rapports et gère la ligne de commande ;
- `gui.py` contient la fenêtre.

Lancez les tests avant d'ouvrir une pull request :

```bash
python -m unittest discover -s tests
```

## Licence

Le code source est sous [licence publique de l'Union européenne 1.2 (EUPL-1.2)](LICENSE).

Les exécutables publiés contiennent PyQt6, sous licence GPL 3.0 : ils sont donc distribués selon les termes de la GPL 3.0.

## Créé par

[Jérémy Pastouret](https://github.com/jenovateurs) a créé cet outil, réalisé avec ❤️ par [Les E-novateurs](https://les-enovateurs.com).

![Les E-novateurs](assets/les-enovateurs-logo.webp)

Suivez-nous sur [LinkedIn](https://www.linkedin.com/company/les-enovateurs) et [Mastodon](https://mastodon.social/@enovateurs_media).
