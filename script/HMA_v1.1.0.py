#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# SPDX-License-Identifier: MIT
# Copyright (c) 2026 HMA contributors
"""
HMA – Harris Matrix Adapter v1.1.0

Read-only data preparer: turns tables (CSV, Excel .xlsx/.xls, LibreOffice Calc .ods, dBase .dbf, Access,
LibreOffice Base, SQLite) or database queries (Airtable, PostgreSQL, MySQL/MariaDB, FileMaker, Google Sheets)
into files that Harris Matrix programs can open: HMC project files (.hmcx) or HME files (.json). The third output,
HMA View, draws the matrix itself and saves it as PDF, PNG or SVG.
The column mapping ("mapping schema") is chosen in the GUI and stored in hma_config.json.
HMA never writes to a database.

Start (GUI):       python HMA_v1.1.0.py      (Windows: HMA.bat, macOS/Linux: HMA.command)
Start (no GUI):    python HMA_v1.1.0.py --cli --schema "Name" [--format hmc|hme|pdf|png|svg]
                   [--out FOLDER] file1.csv [file2.xlsx ...]
Language:          --lang de|en, environment variable HMA_LANG, or the EN | GER switch in the window.

Deutsch: Reiner Datenaufbereiter für Tabellen und Datenbank-Abfragen; erzeugt HMC-Projektdateien (.hmcx) oder
HME-Dateien (.json) oder zeichnet die Matrix selbst (HMA View: PDF, PNG, SVG). HMA schreibt nie in eine Datenbank.

Output: one <name>.hmcx (matrix.xml + project.xml), <name>.json (HME) or picture (HMA View) per table. The base skeleton of the .hmcx
(TEMPLATE_XML) holds only the required basic structure; HMA creates nodes and edges itself. HMA contains no program
code of HMC. For the HME output, the function hme_layout() re-implements the Auto-Layout procedure of HME (MIT
licence, Copyright (c) 2026 oeai-dac); the licence notice is given in front of that function and in the file
THIRD_PARTY_NOTICES.md. The glyph outlines used by HMA View (_HV_FONT_DATA) are derived from the Liberation Sans fonts
(SIL Open Font License 1.1, see THIRD_PARTY_NOTICES.md).

License: MIT (see file LICENSE). No warranty: the software is provided "as is"; check generated matrices before
use. HMA is not affiliated with the makers of HMC, HME, Airtable, FileMaker, Microsoft Access, Google, PostgreSQL
or MySQL; all names mentioned belong to their respective owners.
"""

import base64
import csv
import io
import math
import json
import os
import re
import sys
import textwrap
import traceback
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from xml.sax.saxutils import escape

APP_NAME = "HMA – Harris Matrix Adapter"
APP_SHORT = "HMA"
APP_VERSION = "1.1.0"
SCRIPT_DIR = Path(__file__).resolve().parent

# ---------------------------------------------------------------------------
# Sprache / Language: Quelltexte sind deutsch (msgid); tr() liefert bei "de" den Text unverändert,
# bei "en" die Übersetzung aus _EN (ohne Eintrag: den deutschen Text).
# Reihenfolge: --lang / --lang=xx  >  Umgebungsvariable HMA_LANG  >  Einstellung in hma_config.json (ui.language)
#              >  Systemsprache (deutsch -> de, sonst en).  Ein Wechsel in der Oberfläche gilt ab dem nächsten Start.
# ---------------------------------------------------------------------------
LANGS = ("de", "en")


def _argv_language(argv):
    for i, a in enumerate(argv):
        if a.startswith("--lang="):
            return a.split("=", 1)[1].strip().lower()
        if a == "--lang" and i + 1 < len(argv):
            return argv[i + 1].strip().lower()
    return ""


def _argv_config(argv):
    for i, a in enumerate(argv):
        if a.startswith("--config="):
            return Path(a.split("=", 1)[1])
        if a == "--config" and i + 1 < len(argv):
            return Path(argv[i + 1])
    return None


def _config_language(argv):
    """Liest ui.language aus der Konfiguration (nur lesend; dieselben Orte wie pick_config_path())."""
    in_skript = SCRIPT_DIR.name.lower() in ("skript", "script")
    cands = [_argv_config(argv)]
    cands.append((SCRIPT_DIR.parent / "config" if in_skript else SCRIPT_DIR) / "hma_config.json")
    cands.append(SCRIPT_DIR / "hma_config.json")
    base = os.environ.get("APPDATA") or os.environ.get("XDG_CONFIG_HOME") or str(Path.home() / ".config")
    cands.append(Path(base) / "HMA" / "hma_config.json")
    for p in cands:
        try:
            if p and p.exists():
                v = json.loads(p.read_text(encoding="utf-8")).get("ui", {}).get("language", "")
                return str(v).strip().lower()
        except Exception:
            pass
    return ""


def _system_language():
    try:
        if os.name == "nt":
            import ctypes
            buf = ctypes.create_unicode_buffer(85)
            if ctypes.windll.kernel32.GetUserDefaultLocaleName(buf, 85):
                return buf.value.lower()
    except Exception:
        pass
    for var in ("LC_ALL", "LC_MESSAGES", "LANGUAGE", "LANG"):
        v = os.environ.get(var, "")
        if v:
            return v.lower()
    return ""


def detect_language(argv=None):
    argv = sys.argv[1:] if argv is None else argv
    for cand in (_argv_language(argv), os.environ.get("HMA_LANG", "").strip().lower(), _config_language(argv)):
        if cand in LANGS:
            return cand
    return "de" if _system_language().startswith("de") else "en"


UI_LANG = detect_language()


def tr(text):
    """Übersetzt einen (deutschen) Quelltext in die Sprache der Oberfläche."""
    return text if UI_LANG == "de" else _EN.get(text, text)


_EN = {
    "Kastenform je Kategorie wählen.":
        "Choose the box shape for each category.",
    "Beliebige Spalte, z. B. C14, Münze oder Probe: Der Kasten bekommt eine schwarze Nummer, der Text steht unter der Matrix.":
        "Any column, e.g. C14, coin or sample: the box gets a black number, the text appears below the matrix.",
    "Wie 'Fußnote schwarz', für eine zweite Art von Angaben. In der Liste stehen erst alle schwarzen, dann alle weißen Nummern.":
        "Like 'Footnote black', for a second kind of information. The list shows all black numbers first, then all white ones.",
    "Die Folge der Gruppen widerspricht: {0} liegt über {1}":
        "The order of the groups is contradicted: {0} lies above {1}",
    "Senkrecht gliedern (Feld 'Senkrecht gliedern nach' im Tab 'Spalten').":
        "Divide vertically (field 'Divide vertically by' on the 'Columns' tab).",
    "Rahmenfarbe":
        "Node colour",
    "Fußnote schwarz":
        "Footnote black",
    "Fußnote weiß":
        "Footnote white",
    "Bänder":
        "Bands",
    "Bänder und Farben":
        "Bands and colours",
    "Bänder und Farben…":
        "Bands and colours…",
    "Ohne übergeordnete Gruppe und ohne Verbindung zu einer, nicht gezeichnet ({0}): ":
        "No parent group and no link to one, not drawn ({0}): ",
    "Die übergeordneten Gruppen widersprechen der Stratigraphie. Folge von oben nach unten: {0}\n\n{1} Beziehung(en) verlaufen umgekehrt (oben / unten):\n":
        "The parent groups contradict the stratigraphy. Order from top to bottom: {0}\n\n{1} relation(s) run the other way round (upper / lower):\n",
    "Zeitgleich, aber verschiedene übergeordnete Gruppen: {0}":
        "Contemporary, but different parent groups: {0}",
    "Bänder verschieben, Bänder und Rahmen färben.":
        "Move bands, colour bands and node frames.",
    "Klick auf eine Farbe ändert sie. ▲ ▼ verschiebt ein Band, soweit keine Beziehung dagegen spricht.":
        "Click a colour to change it. ▲ ▼ moves a band as long as no relation contradicts it.",
    "{0} (ohne übergeordnete Gruppe) liegt unter {1} und über {2}":
        "{0} (no parent group) lies below {1} and above {2}",
    "Beliebige Spalte, z. B. Kulturstufe oder Epoche: Jeder Wert bekommt eine Farbe (ändern: Voransicht, 'Bänder und Farben…'). Stehen in der Spalte Farbwerte wie 198,47,47 oder #C62F2F, werden diese verwendet.":
        "Any column, e.g. cultural period or epoch: each value gets a colour (to change: Preview, 'Bands and colours…'). If the column contains colour values such as 198,47,47 or #C62F2F, these are used.",
    "Automatische Reihenfolge":
        "Automatic order",
    "Nicht möglich: Laut den Beziehungen liegt '{0}' über '{1}'.":
        "Not possible: according to the relations '{0}' lies above '{1}'.",
    "Bitte zuerst die Anordnung 'HMA View' anzeigen.":
        "Please show the arrangement 'HMA View' first.",
    "ohne übergeordnete Gruppe, nur relativ eingeordnet":
        "no parent group, placed by relative position only",
    "Perioden-Blöcke: Die Perioden (HME: Phasen) liegen als Blöcke übereinander, innerhalb eines Blocks zählt die stratigraphische Tiefe.\nStrikt nach Tiefe: alle Units nach ihrer Tiefe in der gesamten Matrix.\nAutomatisch: bei HME Blöcke (wie der HME-Auto-Layout), bei HMC strikt nach Tiefe.\nBei HMC und HME dient die Voransicht nur der Kontrolle der Daten; die Anordnung im Zielprogramm kann abweichen.\nHMA View: genau so wird die Matrix gespeichert.":
        "Period blocks: The periods (HME: phases) are stacked as blocks; within a block the stratigraphic depth counts.\nStrictly by depth: all units by their depth in the whole matrix.\nAutomatic: blocks for HME (like the HME auto layout), strictly by depth for HMC.\nFor HMC and HME the preview is only for checking the data; the arrangement in the target program may differ.\nHMA View: the matrix is saved exactly like this.",
    "Senkrecht gliedern nach":
        "Divide vertically by",
    "Beliebige Spalte, z. B. Fläche, Schnitt oder Gebäude: Jeder Wert bekommt in der Matrix eine eigene Spalte.":
        "Any column, e.g. area, trench or building: each value gets its own column in the matrix.",
    "Darstellung in HMA View (alles optional)":
        "Appearance in HMA View (all optional)",
    "Gliederung":
        "Division",
    "ohne Angabe":
        "not specified",
    "ident":
        "identical",
    "Mehrere Werte für die senkrechte Gliederung, nur beim ersten gezeichnet ({0}): ":
        "Several values for the vertical division, drawn only at the first ({0}): ",
    "Mehr als {0} verschiedene Werte für die senkrechte Gliederung: ohne Gliederung gezeichnet.":
        "More than {0} different values for the vertical division: drawn without division.",
    "{0}\nliegen über\n{1}":
        "{0}\nlie above\n{1}",
    "Berechnung abgebrochen. Mit 'Aktualisieren' neu starten.":
        "Calculation cancelled. Restart with 'Refresh'.",
    "Übernehmen und schließen":
        "Apply and close",
    "Die Matrix wird erst beim Schließen dieses Fensters angepasst. Die Auswahl gehört zum Mapping-Schema; mit 'Speichern' beim Schema bleibt sie dauerhaft.":
        "The matrix is only adjusted when this window is closed. The selection belongs to the mapping schema; 'Save' next to the schema keeps it permanently.",
    "Links eine Kategorie wählen, dann rechts auf eine Form klicken.":
        "Select a category on the left, then click a shape on the right.",
    "Die Anordnung ist nicht möglich (innerer Widerspruch).":
        "The arrangement is not possible (internal contradiction).",
    "{0}\nident mit\n{1}":
        "{0}\nidentical to\n{1}",
    "Ident, ohne eigene Verbindungslinie ({0}): ":
        "Identical, without a connecting line of their own ({0}): ",
    "Rahmen der Kästen":
        "Box frames",
    "ohne Kategorie":
        "no category",
    "Formen…":
        "Shapes…",
    "Formen":
        "Shapes",
    "Kastenformen":
        "Box shapes",
    "Kategorien":
        "Categories",
    "Standard":
        "default",
    "HMA View (PDF, PNG, SVG)":
        "HMA View (PDF, PNG, SVG)",
    "Matrix speichern…":
        "Save matrix…",
    "Matrix speichern":
        "Save matrix",
    "von Hand":
        "by hand",
    "Zurücksetzen":
        "Reset",
    "Abbrechen":
        "Cancel",
    "Keine Datei erzeugt – siehe Voransicht":
        "No file created – see preview",
    "Keine Datei erzeugt":
        "No file created",
    "speichere …":
        "saving …",
    "✓ gespeichert: {0}":
        "✓ saved: {0}",
    "wie die Matrix (eine Seite)":
        "same as the matrix (one page)",
    "Format":
        "Format",
    "PDF – Druck, Plotter, Archiv":
        "PDF – print, plotter, archive",
    "PNG – Bild für Word, PowerPoint, E-Mail":
        "PNG – image for Word, PowerPoint, e-mail",
    "SVG – nachbearbeiten in Inkscape, Illustrator":
        "SVG – edit in Inkscape, Illustrator",
    "Seitengröße (PDF):":
        "Page size (PDF):",
    "Weiter…":
        "Continue…",
    "Ausgabe: hmc = Harris Matrix Composer (.hmcx), hme = Harris Matrix Editor (.json); pdf, png, svg = HMA View":
        "Output: hmc = Harris Matrix Composer (.hmcx), hme = Harris Matrix Editor (.json); pdf, png, svg = HMA View",
    "Zirkel: Beziehungen und 'zeitgleich' widersprechen sich ({0}).":
        "Cycle: relations and 'contemporary' contradict each other ({0}).",
    "{0} liegt über {1}, beide gelten aber als zeitgleich.":
        "{0} lies above {1}, but both are recorded as contemporary.",
    "Keine Units vorhanden.":
        "No units available.",
    "Die Anordnungen 'Perioden-Blöcke' und 'Strikt nach Tiefe' zeigen die Matrix trotzdem.":
        "The arrangements 'Period blocks' and 'Strictly by depth' show the matrix anyway.",
    "Hinweis: An {0} Stelle(n) liegen Linien übereinander.":
        "Note: lines overlap in {0} place(s).",
    "ID Teil 1":
        "ID part 1",
    "ID Teil 2":
        "ID part 2",
    "ID Teil 3":
        "ID part 3",
    "ID Teil 4":
        "ID part 4",
    "Funde / Beschreibung":
        "Finds / description",
    "Kategorie":
        "Category",
    "Übergeordnete Gruppe":
        "Parent group",
    "Untergeordnete Gruppe":
        "Sub-group",
    "liegt über":
        "lies above",
    "liegt unter":
        "lies below",
    "zeitgleich mit":
        "contemporary with",
    "ident mit":
        "identical to",
    "Zeilenfilter":
        "Row filter",
    "_FUNDE":
        "_FINDS",
    "Datenbank_Export":
        "Database_Export",
    "DPAPI-Fehler":
        "DPAPI error",
    "Der API-Schlüssel ist ungültig oder abgelaufen. Bitte im Tab 'Datenbank' einen gültigen Personal Access Token eintragen.":
        "The API key is invalid or expired. Please enter a valid personal access token in the 'Database' tab.",
    "Keine Berechtigung. Der Token braucht das Recht 'data.records:read' und muss Zugriff auf diese Base haben (airtable.com/create/tokens).":
        "No permission. The token needs the scope 'data.records:read' and must have access to this base (airtable.com/create/tokens).",
    "Base oder Tabelle nicht gefunden. Bitte Base ID (app…) und Table ID (tbl…) prüfen.":
        "Base or table not found. Please check base ID (app…) and table ID (tbl…).",
    "Airtable lehnt die Anfrage ab (z. B. unbekannter Feldname oder View).":
        "Airtable rejects the request (e.g. unknown field name or view).",
    "Airtable hat die Anfragen begrenzt (Rate Limit). Bitte später erneut versuchen.":
        "Airtable has rate-limited the requests. Please try again later.",
    "Airtable meldet einen Fehler (HTTP {0}).":
        "Airtable reports an error (HTTP {0}).",
    "\n  Antwort von Airtable: {0}":
        "\n  Airtable response: {0}",
    "Tipp (macOS): Im Ordner 'Programme/Python 3.x' die Datei 'Install Certificates.command' doppelklicken und HMA danach neu starten.":
        "Tip (macOS): In the folder 'Applications/Python 3.x' double-click the file 'Install Certificates.command', then restart HMA.",
    "Mögliche Ursachen: Firmen-Proxy oder Virenschutz, der verschlüsselte Verbindungen untersucht, oder eine falsch gehende Systemuhr.":
        "Possible causes: a company proxy or antivirus program that inspects encrypted connections, or a wrong system clock.",
    "Es ist kein API-Schlüssel (Personal Access Token) eingetragen. Bitte im Tab 'Datenbank' eintragen.":
        "No API key (personal access token) has been entered. Please enter it in the 'Database' tab.",
    "Base ID und Table ID sind erforderlich. Bitte im Tab 'Datenbank' eintragen.":
        "Base ID and table ID are required. Please enter them in the 'Database' tab.",
    "Airtable-Rate-Limit erreicht – warte 30 Sekunden …":
        "Airtable rate limit reached – waiting 30 seconds …",
    "Das Sicherheitszertifikat von Airtable konnte nicht geprüft werden: {0}":
        "The security certificate of Airtable could not be verified: {0}",
    "Keine Verbindung zu Airtable möglich: {0}\nBitte Internetverbindung, Proxy/Firewall prüfen.":
        "No connection to Airtable possible: {0}\nPlease check internet connection, proxy/firewall.",
    "Fehler bei der Abfrage von Airtable: {0}":
        "Error querying Airtable: {0}",
    "  {0} Datensätze abgerufen …":
        "  {0} records retrieved …",
    "Die Abfrage hat keine Datensätze geliefert. Bitte Base, Tabelle und View prüfen.":
        "The query returned no records. Please check base, table and view.",
    "Airtable: {0} Datensätze":
        "Airtable: {0} records",
    "; ohne Werte in Airtable (als leere Spalte ergänzt): ":
        "; without values in Airtable (added as an empty column): ",
    ", Verknüpfungen: {0} aufgelöst":
        ", links: {0} resolved",
    ", {0} nicht auflösbar (Verweis in andere Tabelle)":
        ", {0} not resolvable (link to another table)",
    " – Achtung: Verknüpfte Datensätze (recXXXX) konnten nicht aufgelöst werden. Bitte Spalten zuordnen (ID) bzw. unter 'Datenbank' eine Auflösungs-Spalte wählen.":
        " – Warning: linked records (recXXXX) could not be resolved. Please map the columns (ID) or choose a resolution column under 'Database'.",
    "Bsp.: ":
        "e.g.: ",
    "Die Excel-Datei enthält keine Tabellenblätter.":
        "The Excel file contains no sheets.",
    "Zeitüberschreitung bei der Verbindung zu {0} ({1}:{2}). Server nicht erreichbar, Adresse/Port oder Firewall/VPN prüfen.":
        "Timeout while connecting to {0} ({1}:{2}). Server unreachable; check address/port or firewall/VPN.",
    "Der Servername '{0}' wurde nicht gefunden. Bitte Adresse prüfen (und ggf. VPN/Netzwerk).":
        "The server name '{0}' was not found. Please check the address (and VPN/network if applicable).",
    "{0} auf {1}:{2} lehnt die Verbindung ab. Läuft der Server, stimmen Adresse und Port, und erlaubt er Verbindungen von diesem Computer?":
        "{0} at {1}:{2} refuses the connection. Is the server running, are address and port correct, and does it allow connections from this computer?",
    "Die verschlüsselte Verbindung (SSL/TLS) zu {0} ist fehlgeschlagen: {1}":
        "The encrypted connection (SSL/TLS) to {0} failed: {1}",
    "Verbindung zu {0} ({1}:{2}) fehlgeschlagen: {3}":
        "Connection to {0} ({1}:{2}) failed: {3}",
    "Ungültiger Port: '{0}'.":
        "Invalid port: '{0}'.",
    "Die Verbindung zu {0} wurde unterbrochen oder lieferte eine unerwartete Antwort ({1}).":
        "The connection to {0} was interrupted or returned an unexpected response ({1}).",
    "Unerwartete Antwort des Servers ({0}). Ist das wirklich ein PostgreSQL-Server?":
        "Unexpected response from the server ({0}). Is this really a PostgreSQL server?",
    "Verbindung vom Server beendet":
        "Connection closed by the server",
    "Der Server unterstützt keine verschlüsselte Verbindung (SSL), die Einstellung verlangt sie aber. Verschlüsselung auf 'bevorzugt' oder 'aus' stellen.":
        "The server does not support an encrypted connection (SSL), but the setting requires it. Set encryption to 'preferred' or 'off'.",
    "Unerwartete Antwort des Servers. Ist das wirklich ein PostgreSQL-Server?":
        "Unexpected response from the server. Is this really a PostgreSQL server?",
    "Unbekannter Fehler":
        "Unknown error",
    "\nBenutzername oder Passwort stimmen nicht (oder der Server erlaubt diesen Zugang nicht, pg_hba.conf).":
        "\nUsername or password is incorrect (or the server does not allow this access, pg_hba.conf).",
    "\nDie angegebene Datenbank existiert nicht.":
        "\nThe specified database does not exist.",
    "\nDem Benutzer fehlt die Leseberechtigung für diese Tabelle.":
        "\nThe user lacks read permission for this table.",
    "\nDie Tabelle/View wurde nicht gefunden.":
        "\nThe table/view was not found.",
    "Der Server verlangt ein Anmeldeverfahren (SCRAM-SHA-256-PLUS), das HMA nicht kann.":
        "The server requires an authentication method (SCRAM-SHA-256-PLUS) that HMA cannot do.",
    "Ungültige Antwort des Servers bei der Anmeldung.":
        "Invalid response from the server during login.",
    "Der Server konnte sich bei der Anmeldung nicht ausweisen (SCRAM-Prüfung).":
        "The server could not identify itself during login (SCRAM check).",
    "Der Server verlangt ein Anmeldeverfahren, das HMA nicht unterstützt (Code {0}; z. B. Kerberos/SSPI). Bitte einen Benutzer mit Passwort verwenden.":
        "The server requires an authentication method that HMA does not support (code {0}; e.g. Kerberos/SSPI). Please use a user with a password.",
    "Bitte Server und Benutzer eintragen (Tab 'Datenbank').":
        "Please enter server and user (tab 'Database').",
    "Bitte eine Tabelle oder View wählen (Tab 'Datenbank', Knopf 'Tabellen laden').":
        "Please choose a table or view (tab 'Database', button 'Load tables').",
    "PostgreSQL: lese {0} …":
        "PostgreSQL: reading {0} …",
    "PostgreSQL, Tabelle {0}":
        "PostgreSQL, table {0}",
    "Die Abfrage hat keine Datensätze geliefert (leere Tabelle?).":
        "The query returned no records (empty table?).",
    "Unerwartete Antwort des Servers ({0}). Ist das wirklich ein MySQL/MariaDB-Server?":
        "Unexpected response from the server ({0}). Is this really a MySQL/MariaDB server?",
    "\nBenutzername oder Passwort stimmen nicht (oder der Benutzer darf sich von diesem Computer nicht anmelden).":
        "\nUsername or password is incorrect (or the user may not log in from this computer).",
    "MySQL/MariaDB: {0}{1}":
        "MySQL/MariaDB: {0}{1}",
    "Der Server verlangt das Anmeldeverfahren '{0}', das HMA nicht unterstützt. Bitte einen Benutzer mit 'mysql_native_password' oder 'caching_sha2_password' verwenden.":
        "The server requires the authentication method '{0}', which HMA does not support. Please use a user with 'mysql_native_password' or 'caching_sha2_password'.",
    "Unerwartete Antwort des Servers. Ist das wirklich ein MySQL/MariaDB-Server?":
        "Unexpected response from the server. Is this really a MySQL/MariaDB server?",
    "Der Server bietet keine verschlüsselte Verbindung (SSL) an, die Einstellung verlangt sie aber. Verschlüsselung auf 'bevorzugt' oder 'aus' stellen.":
        "The server does not offer an encrypted connection (SSL), but the setting requires it. Set encryption to 'preferred' or 'off'.",
    "Der Server verlangt für diese Anmeldung eine verschlüsselte Verbindung (caching_sha2_password), sie ist aber nicht möglich. SSL am Server aktivieren oder einen Benutzer mit 'mysql_native_password' verwenden.":
        "For this login the server requires an encrypted connection (caching_sha2_password), but it is not possible. Enable SSL on the server or use a user with 'mysql_native_password'.",
    "Unerwartete Antwort bei der Anmeldung.":
        "Unexpected response during login.",
    "MySQL/MariaDB: lese {0} …":
        "MySQL/MariaDB: reading {0} …",
    "MySQL/MariaDB, Tabelle {0}":
        "MySQL/MariaDB, table {0}",
    "Das Zertifikat des Servers wird nicht als vertrauenswürdig erkannt (z. B. selbstsigniert). Wenn du dem Server vertraust, 'Zertifikat nicht prüfen' aktivieren.":
        "The server's certificate is not recognised as trustworthy (e.g. self-signed). If you trust the server, enable 'Do not verify certificate'.",
    "Keine Verbindung möglich: {0}\nBitte Adresse, Internetverbindung, VPN, Proxy/Firewall prüfen.":
        "Connection not possible: {0}\nPlease check address, internet connection, VPN, proxy/firewall.",
    "Fehler bei der Abfrage: {0}":
        "Error during the query: {0}",
    "Bitte die Serveradresse eintragen (z. B. fm.beispiel.at).":
        "Please enter the server address (e.g. fm.example.org).",
    "Eine unverschlüsselte Verbindung (http://) ist nicht erlaubt, weil dabei das Passwort im Klartext übertragen würde. Bitte die Adresse ohne 'http://' angeben (FileMaker verwendet https).":
        "An unencrypted connection (http://) is not allowed because the password would be sent in clear text. Please enter the address without 'http://' (FileMaker uses https).",
    "Bitte den Datenbanknamen eintragen (Name der FileMaker-Datei ohne .fmp12).":
        "Please enter the database name (name of the FileMaker file without .fmp12).",
    "Der Server hat keine gültige FileMaker-Antwort geliefert (HTTP {0}). Stimmen Adresse und Datenbankname, und ist die Data API am Server aktiviert?":
        "The server did not return a valid FileMaker response (HTTP {0}). Are address and database name correct, and is the Data API enabled on the server?",
    "Benutzername oder Passwort stimmen nicht.":
        "Username or password is incorrect.",
    "Das Layout wurde nicht gefunden.":
        "The layout was not found.",
    "Die Datenbank konnte nicht geöffnet werden (Name prüfen).":
        "The database could not be opened (check the name).",
    "Die Data API ist für diese Datenbank/diesen Benutzer nicht aktiviert (Erweiterte Zugriffsrechte 'fmrest' im Rechtesatz des Benutzers).":
        "The Data API is not enabled for this database/user (extended privilege 'fmrest' in the user's privilege set).",
    "Die Sitzung ist ungültig geworden.":
        "The session has become invalid.",
    "Keine Datensätze gefunden.":
        "No records found.",
    "FileMaker (Fehler {0}): {1}":
        "FileMaker (error {0}): {1}",
    "Bitte den Benutzer eintragen.":
        "Please enter the user.",
    "Bitte ein Layout wählen (Tab 'Datenbank', Knopf 'Layouts laden').":
        "Please choose a layout (tab 'Database', button 'Load layouts').",
    "FileMaker: lese {0}, ab Datensatz {1} …":
        "FileMaker: reading {0}, from record {1} …",
    "FileMaker, Layout {0}":
        "FileMaker, layout {0}",
    "Bitte den Link zur Google-Tabelle eintragen.":
        "Please enter the link to the Google spreadsheet.",
    "Aus dem Link konnte keine Google-Tabelle erkannt werden. Bitte die Adresse aus dem Browser kopieren (…/spreadsheets/d/…).":
        "No Google spreadsheet could be recognised from the link. Please copy the address from the browser (…/spreadsheets/d/…).",
    "Google Sheets: lade Tabelle …":
        "Google Sheets: loading table …",
    "Die Google-Tabelle ist nicht öffentlich lesbar. In Google Sheets 'Teilen' → Allgemeiner Zugriff → 'Jeder, der den Link hat' → 'Betrachter' einstellen (oder 'Datei → Im Web veröffentlichen'). Private Tabellen kann HMA nicht abrufen; dort bitte als .xlsx/.csv herunterladen.":
        "The Google spreadsheet is not publicly readable. In Google Sheets set 'Share' → General access → 'Anyone with the link' → 'Viewer' (or 'File → Share → Publish to web'). HMA cannot fetch private spreadsheets; download those as .xlsx/.csv instead.",
    "Die Google-Tabelle wurde nicht gefunden. Bitte den Link prüfen.":
        "The Google spreadsheet was not found. Please check the link.",
    "Google Sheets antwortet mit Fehler {0}.":
        "Google Sheets responded with error {0}.",
    "Unbekannte Datenquelle: {0}":
        "Unknown data source: {0}",
    "API-Schlüssel":
        "API key",
    "Benutzer":
        "User",
    "Tabelle":
        "Table",
    "Datenbank":
        "Database",
    "Die Datei konnte nicht gelesen werden: {0}":
        "The file could not be read: {0}",
    "Die ODS-Datei ist passwortgeschützt und kann nicht gelesen werden.":
        "The ODS file is password-protected and cannot be read.",
    "Die ODS-Datei konnte nicht gelesen werden: {0}":
        "The ODS file could not be read: {0}",
    "Die Datei enthält keine Tabellen.":
        "The file contains no tables.",
    "Die ODS-Datei enthält keine Tabellenblätter.":
        "The ODS file contains no sheets.",
    "Die ODS-Tabelle ist ungewöhnlich groß (über 20 Millionen Zellen) und wird nicht gelesen. Bitte als .csv oder .xlsx speichern.":
        "The ODS table is unusually large (over 20 million cells) and will not be read. Please save as .csv or .xlsx.",
    "Die Excel-Datei (.xls) ist beschädigt oder hat einen nicht lesbaren Aufbau. Bitte in Excel oder LibreOffice öffnen und als .xlsx oder .csv speichern.":
        "The Excel file (.xls) is damaged or has an unreadable structure. Please open it in Excel or LibreOffice and save as .xlsx or .csv.",
    "Das ist kein Excel-Dokument im Format .xls (OLE2). Sehr alte Excel-Versionen (vor 5.0) werden nicht unterstützt – bitte in Excel als .xlsx oder .csv speichern.":
        "This is not an Excel document in .xls format (OLE2). Very old Excel versions (before 5.0) are not supported – please save as .xlsx or .csv in Excel.",
    "In der .xls-Datei wurde kein Tabellenstream gefunden (evtl. ältere Excel-Version oder verschlüsselt). Bitte als .xlsx oder .csv speichern.":
        "No table stream was found in the .xls file (possibly an older Excel version or encrypted). Please save as .xlsx or .csv.",
    "Diese Excel-Datei ist zu alt (vor Excel 5.0). Bitte als .xlsx oder .csv speichern.":
        "This Excel file is too old (before Excel 5.0). Please save as .xlsx or .csv.",
    "Die Excel-Datei ist passwortgeschützt/verschlüsselt und kann nicht gelesen werden.":
        "The Excel file is password-protected/encrypted and cannot be read.",
    "Die DBF-Datei ist leer oder beschädigt: {0}":
        "The DBF file is empty or damaged: {0}",
    "Die DBF-Datei enthält keine Spalten: {0}":
        "The DBF file contains no columns: {0}",
    "In {0} wurde keine Tabelle gefunden.":
        "No table was found in {0}.",
    "Die Datenbank konnte nicht gelesen werden ({0}): {1}":
        "The database could not be read ({0}): {1}",
    "Tabelle '{0}' konnte nicht gelesen werden: {1}":
        "Table '{0}' could not be read: {1}",
    "Access-Dateien können nur unter Windows gelesen werden. Bitte die Tabelle in Access als CSV exportieren.":
        "Access files can only be read on Windows. Please export the table from Access as CSV.",
    "Das Lesen der Access-Datei hat zu lange gedauert (Zeitüberschreitung).":
        "Reading the Access file took too long (timeout).",
    "Exit-Code {0}":
        "Exit code {0}",
    "\n\nDie Access-Datenbank-Engine (OLE DB) wurde nicht gefunden bzw. passt nicht zur Version von Office/Python (32 oder 64 Bit). Mit installiertem Microsoft Office ist sie normalerweise vorhanden; sonst 'Microsoft Access Database Engine 2016 Redistributable' installieren. Alternativ die Tabelle in Access als CSV exportieren (Externe Daten > Exportieren > Textdatei).":
        "\n\nThe Access database engine (OLE DB) was not found or does not match the version of Office/Python (32 or 64 bit). It is normally present when Microsoft Office is installed; otherwise install 'Microsoft Access Database Engine 2016 Redistributable'. Alternatively, export the table from Access as CSV (External Data > Export > Text file).",
    "Die Access-Datei konnte nicht gelesen werden ({0}):\n{1}{2}":
        "The Access file could not be read ({0}):\n{1}{2}",
    "Tabelle '{0}' ist leer.":
        "Table '{0}' is empty.",
    "Die Base-Datei konnte nicht geöffnet werden ({0}): {1}":
        "The Base file could not be opened ({0}): {1}",
    "Diese Base-Datei verwendet die eingebettete Firebird-Datenbank, die ohne Zusatzsoftware nicht gelesen werden kann. Bitte die Tabelle in LibreOffice als CSV exportieren (Tabelle öffnen, Daten kopieren in Calc, als CSV speichern) oder in Base unter Extras > SQL die Daten als Textdatei exportieren.":
        "This Base file uses the embedded Firebird database, which cannot be read without additional software. Please export the table from LibreOffice as CSV (open the table, copy the data into Calc, save as CSV) or export the data as a text file in Base under Tools > SQL.",
    "Diese Base-Datei ist nur eine Verknüpfung auf eine externe Datenbank. Bitte die zugrunde liegende Datenbank-Datei (z. B. Access oder SQLite) direkt auswählen.":
        "This Base file is only a link to an external database. Please select the underlying database file (e.g. Access or SQLite) directly.",
    "In dieser Base-Datei wurde keine lesbare eingebettete Datenbank gefunden.":
        "No readable embedded database was found in this Base file.",
    "In dieser Base-Datei wurden keine Tabellen gefunden.":
        "No tables were found in this Base file.",
    "Diese Base-Datei speichert die Daten in einem Format, das ohne Zusatzsoftware nicht gelesen werden kann (CACHED-Tabellen). Bitte die Tabelle als CSV exportieren.":
        "This Base file stores its data in a format that cannot be read without additional software (CACHED tables). Please export the table as CSV.",
    "Datei ist leer: {0}":
        "File is empty: {0}",
    "Trennzeichen: ":
        "Delimiter: ",
    "DBF-Datei konnte nicht gelesen werden: {0}":
        "The DBF file could not be read: {0}",
    "Tabelle ist leer: {0}":
        "Table is empty: {0}",
    "{0}, Tabelle {1}":
        "{0}, table {1}",
    "{0} ist keine echte Excel-Datei, sondern eine Webseite (HTML) mit der Endung .xls. Bitte in Excel öffnen und als .xlsx oder .csv speichern.":
        "{0} is not a real Excel file but a web page (HTML) with the extension .xls. Please open it in Excel and save as .xlsx or .csv.",
    "Die Datei konnte nicht gelesen werden ({0}): {1}":
        "The file could not be read ({0}): {1}",
    "ID: mindestens Teil 1 wählen":
        "ID: choose at least part 1",
    "'liegt über': Spalte wählen":
        "'lies above': choose a column",
    "Verweise bestehen aus":
        "References consist of",
    "{0} → '{1}' nicht in der Tabelle":
        "{0} → '{1}' not in the table",
    "Die Spalte '{0}' ist mehrfach zugeordnet ({1}) – jede Aufgabe braucht ihre eigene Spalte":
        "The column '{0}' is mapped more than once ({1}) – each task needs its own column",
    " und ":
        " and ",
    "ZIP enthält nicht genau matrix.xml und project.xml":
        "ZIP does not contain exactly matrix.xml and project.xml",
    "Datei nicht lesbar: {0}":
        "File not readable: {0}",
    "hmcnode passt nicht zu node '{0}'":
        "hmcnode does not match node '{0}'",
    "Node ohne ID":
        "Node without ID",
    "{0} doppelte Node-ID(s), z. B. {1}":
        "{0} duplicate node ID(s), e.g. {1}",
    "Kante {0} verweist auf fehlenden Node":
        "Edge {0} refers to a missing node",
    "Knoten-/Kantenzahl im Graph-Kopf stimmt nicht":
        "Node/edge count in the graph header does not match",
    "JSON nicht lesbar: {0}":
        "JSON not readable: {0}",
    "Liste '{0}' fehlt":
        "List '{0}' is missing",
    "doppelte Node-IDs":
        "duplicate node IDs",
    "doppelte Labels":
        "duplicate labels",
    "unbekannter Typ bei {0}":
        "unknown type at {0}",
    "Koordinaten fehlen bei {0}":
        "coordinates missing at {0}",
    "ungültige Kante {0}":
        "invalid edge {0}",
    "doppelte Kanten-ID {0}":
        "duplicate edge ID {0}",
    "Phase von {0} unbekannt":
        "phase of {0} unknown",
    "Objekt {0} verweist auf unbekannte Nodes":
        "object {0} refers to unknown nodes",
    "ohne Periode ":
        "without period ",
    "{0}\nliegt_unter: {1}\nliegt_ueber: {2}\nzeitgleich_mit: {3}\nident_mit: {4}":
        "{0}\nlies_below: {1}\nlies_above: {2}\ncontemporary_with: {3}\nident_with: {4}",
    "Automatisch":
        "Automatic",
    "Perioden-Blöcke":
        "Period blocks",
    "Strikt nach Tiefe":
        "Strictly by depth",
    "Ungültiger regulärer Ausdruck in den erweiterten Einstellungen: {0}":
        "Invalid regular expression in the advanced settings: {0}",
    "Zuordnungsfehler in {0}: ":
        "Mapping error in {0}: ",
    "Der Zeilenfilter lässt keine einzige Zeile übrig. Bitte die Filterwerte prüfen.":
        "The row filter leaves no rows. Please check the filter values.",
    "Die Tabelle enthält {0} verschiedene Projekte/Grabungen (ID-Präfixe)":
        "The table contains {0} different projects/excavations (ID prefixes)",
    "{0}: {1} Zeilen":
        "{0}: {1} rows",
    "Eine Matrix gilt immer für EINE Grabung. SE-Nummern wiederholen sich von Grabung zu Grabung; werden sie vermischt, entstehen doppelte IDs, falsche Verweise und Kreise. Lösung: im Tab 'Werte' beim Zeilenfilter 'Projekt-Präfix der ID' wählen und EIN Projekt anhaken.":
        "A matrix always applies to ONE excavation. SU numbers repeat from excavation to excavation; if they are mixed, duplicate IDs, wrong references and cycles result. Solution: in the 'Values' tab choose 'Project prefix of the ID' under row filter and tick ONE project.",
    "<graph id='g1'> im Template nicht gefunden.":
        "<graph id='g1'> not found in the template.",
    "Parsing-Fehler: Zeile {0} hat zusätzliche Felder (Spaltenverschiebung). Ursache sehr wahrscheinlich: Anführungszeichen im Export oder falsches Trennzeichen. Auszug: {1}":
        "Parsing error: row {0} has additional fields (column shift). Most likely cause: quotation marks in the export or wrong delimiter. Excerpt: {1}",
    "Verweis-Wert '{0}' gehört zu mehreren SEs ({1}, {2})":
        "Reference value '{0}' belongs to several SUs ({1}, {2})",
    "Doppelte IDs: {0} ID(s) kommen mehrfach vor":
        "Duplicate IDs: {0} ID(s) occur more than once",
    "'{0}' in den Zeilen {1}":
        "'{0}' in rows {1}",
    "Häufigste Ursache: die Tabelle enthält mehrere Grabungen/Projekte, und der Projekt-Präfix wurde von der ID entfernt. Lösung: im Tab 'Werte' den Zeilenfilter auf EIN Projekt setzen (oder den ID-Präfix im Tab 'Erweitert' leeren / ein weiteres ID-Feld zuordnen).":
        "Most common cause: the table contains several excavations/projects and the project prefix was removed from the ID. Solution: in the 'Values' tab set the row filter to ONE project (or clear the ID prefix in the 'Advanced' tab / map an additional ID field).",
    "Mehrdeutige Verweise: {0} Verweis-Wert(e) gehören zu mehreren SEs":
        "Ambiguous references: {0} reference value(s) belong to several SUs",
    "Die Spalte, auf die die Beziehungen verweisen, ist nicht eindeutig (z. B. SE-Nummern aus mehreren Grabungen). Lösung: Zeilenfilter auf EIN Projekt setzen.":
        "The column the relations refer to is not unique (e.g. SU numbers from several excavations). Solution: set the row filter to ONE project.",
    "zeitgleich":
        "contemporary",
    "{0} ident {1} (Selbstreferenz) – ignoriert":
        "{0} ident {1} (self-reference) – ignored",
    "{0} ident {1} – Ziel-SE existiert nicht – ignoriert":
        "{0} ident {1} – target SU does not exist – ignored",
    "{0} ident {1}, aber {2} nennt {3} nicht (bitte in der Datenbank prüfen)":
        "{0} ident {1}, but {2} does not mention {3} (please check in the database)",
    "{0} SEs werden als identisch zusammengeführt (ab {1}) – sehr ungewöhnlich, bitte die Spalte 'ident mit' prüfen":
        "{0} SUs are merged as identical (from {1}) – very unusual, please check the column 'identical to'",
    "Ident-Gruppe {0} hat unterschiedliche Perioden: {1} – kleinste ID gewinnt ({2}: {3})":
        "Ident group {0} has different periods: {1} – smallest ID wins ({2}: {3})",
    "Ident-Gruppe {0} hat unterschiedliche Phasen: {1} – kleinste ID gewinnt ({2}: {3})":
        "Ident group {0} has different phases: {1} – smallest ID wins ({2}: {3})",
    "[SE {0}]":
        "[SU {0}]",
    "{0} zeitgleich {1}, aber {2} nicht zeitgleich {3}":
        "{0} contemporary {1}, but {2} not contemporary {3}",
    "{0} ({1}) gibt es im HME nicht – wird für die HME-Ausgabe weggelassen.":
        "{0} ({1}) does not exist in HME – omitted from the HME output.",
    "Eine SE hat die ID '{0}' – das kollidiert mit dem Node '{1}' ({2}). Bitte T/G/U deaktivieren oder die SE-ID ändern.":
        "An SU has the ID '{0}' – this collides with the node '{1}' ({2}). Please deactivate T/G/U or change the SU ID.",
    "{0} ({1}): Die gewählten SE-IDs kommen in der Tabelle nicht vor.":
        "{0} ({1}): The chosen SU IDs do not occur in the table.",
    "{0} 'zeitgleich'-Beziehung(en) gibt es im HME nicht – sie werden für die HME-Ausgabe weggelassen.":
        "{0} 'contemporary' relation(s) do not exist in HME – they are omitted from the HME output.",
    "{0} SEs im Kreis, z. B.: {1}   [betroffen: {2}]":
        "{0} SUs in a cycle, e.g.: {1}   [affected: {2}]",
    "Zyklische Stratigraphie: {0} Kreis-Gruppe(n), insgesamt {1} SEs":
        "Cyclic stratigraphy: {0} cycle group(s), {1} SUs in total",
    "A liegt über B, B über C und C wieder über A ist stratigraphisch unmöglich; HMC kann so eine Matrix nicht öffnen. Ursachen: Fehler in den Daten, falsch zugeordnete Spalten, oder mehrere Grabungen vermischt (Zeilenfilter!).":
        "A lies above B, B above C and C above A again is stratigraphically impossible; HMC cannot open such a matrix. Causes: errors in the data, wrongly mapped columns, or several excavations mixed (row filter!).",
    "Es wurde KEINE {0}-Datei erzeugt, weil die Daten logische Fehler enthalten, mit denen {1} die Datei nicht öffnen könnte:":
        "NO {0} file was created because the data contain logical errors that would prevent {1} from opening the file:",
    "   Hinweis: {0}":
        "   Note: {0}",
    "{0} liegt über {1}, ist aber (direkt oder über Dritte) auch zeitgleich – Widerspruch in den Daten":
        "{0} lies above {1}, but is also contemporary (directly or via third units) – contradiction in the data",
    "{0} Nodes – sehr große Matrix, HMC kann langsam werden. Besser einzeln nach Projekt/Zeitraum filtern.":
        "{0} nodes – very large matrix, HMC may become slow. Better to filter by project/period separately.",
    "  HME-Node-Typen: ":
        "  HME node types: ",
    "  HME: {0} Units ohne übergeordnete Gruppe -> {1} Phase(n) 'unknown-N' (je nach stratigraphischer Lage zwischen den datierten Gruppen)":
        "  HME: {0} units without parent group -> {1} phase(s) 'unknown-N' (depending on stratigraphic position between the dated groups)",
    "{0} Unit(s) ohne Gruppe liegen zwischen Gruppen, die sich stratigraphisch widersprechen; die Zuordnung zu 'unknown-N' ist dort nur ungefähr.":
        "{0} unit(s) without a group lie between groups that contradict each other stratigraphically; the assignment to 'unknown-N' is only approximate there.",
    "Units ohne übergeordnete Gruppe stehen im HME in einem eigenen Band am Ende. Option 'Undatierte Units in unknown-Phasen einordnen' aktivieren.":
        "Units without a parent group appear in HME in a separate band at the end. Enable the option 'Place undated units in unknown phases'.",
    "Die übergeordneten Gruppen (HME: Phasen) überlappen sich stratigraphisch (Zyklus zwischen den Gruppen); die Reihenfolge der Phasen folgt der mittleren stratigraphischen Tiefe. Bitte im HME unter 'Validate' prüfen.":
        "The parent groups (HME: phases) overlap stratigraphically (cycle between groups); the order of the phases follows the mean stratigraphic depth. Please check in HME under 'Validate'.",
    "Die Datei kann nicht in diesem Ordner gespeichert werden:\n  {0}\nGrund: {1}":
        "The file cannot be saved in this folder:\n  {0}\nReason: {1}",
    "Die erzeugte Datei hat die Selbstprüfung nicht bestanden und wurde verworfen:\n  - ":
        "The generated file failed the self-check and was discarded:\n  - ",
    "Template hat nicht die erwartete Struktur (graph g1 / data d3).":
        "Template does not have the expected structure (graph g1 / data d3).",
    "Die Datei kann nicht in diesem Ordner gespeichert werden:\n  {0}\nGrund: {1}\nMeist fehlt die Schreibberechtigung (z. B. Ordner unter 'C:\\Program Files') oder die Datei ist in einem anderen Programm (HMC) geöffnet. Bitte oben bei 'Speicherort (.hmcx)' einen Ordner wählen, in dem du schreiben darfst (z. B. Dokumente oder Desktop).":
        "The file cannot be saved in this folder:\n  {0}\nReason: {1}\nUsually write permission is missing (e.g. a folder under 'C:\\Program Files') or the file is open in another program (HMC). Please choose a folder you may write to (e.g. Documents or Desktop) under 'Save location (.hmcx)' above.",
    "keine Fehler":
        "no errors",
    "{0} Fehler gefunden":
        "{0} error(s) found",
    "Projekt: {0}":
        "Project: {0}",
    "Tabelle: {0}":
        "Table: {0}",
    "Blatt":
        "Sheet",
    "erste":
        "first",
    "Zeitpunkt: {0}":
        "Time: {0}",
    "Erzeugt mit: HMA v{0}":
        "Created with: HMA v{0}",
    "Spaltenzuordnung:":
        "Column mapping:",
    "  ID: ":
        "  ID: ",
    " (mit _ verbunden)":
        " (joined with _)",
    "Funde/Beschreibung":
        "Finds/description",
    "  Beziehungen verweisen auf: Spalte '{0}'":
        "  Relations refer to: column '{0}'",
    "  Interface-Werte (Kategorie): ":
        "  Interface values (category): ",
    "  Ignorierte Werte (übergeordnete Gruppe): ":
        "  Ignored values (parent group): ",
    "  {0} ({1}): aktiv":
        "  {0} ({1}): active",
    ", SEs: {0}":
        ", SUs: {0}",
    " (Standardverbindung)":
        " (default connection)",
    "  Ignorierte Werte (untergeordnete Gruppe): ":
        "  Ignored values (sub-group): ",
    "Projekt-Präfix der ID":
        "Project ID prefix",
    "  Zeilenfilter: {0} = {1}  ({2} von {3} Zeilen)":
        "  Row filter: {0} = {1}  ({2} of {3} rows)",
    "Ergebnis: {0} Nodes, {1} übergeordnete Gruppen, {2} untergeordnete Gruppen, {3} Kanten  ({4})":
        "Result: {0} nodes, {1} parent groups, {2} sub-groups, {3} edges  ({4})",
    "Hinweis: Verweise auf SEs, die nicht in der Tabelle stehen, wurden übersprungen (":
        "Note: references to SUs that are not in the table were skipped (",
    ") – normal bei Teilauszügen.":
        ") – normal for partial extracts.",
    "1. Node-Type Fehler (DEPOSIT / SURFACE)":
        "1. Node type errors (DEPOSIT / SURFACE)",
    "{0} Konflikt(e) gefunden (für jeden Konflikt wurde der Typ der numerisch kleinsten SE übernommen).":
        "{0} conflict(s) found (for each conflict the type of the numerically smallest SU was adopted).",
    "Konflikt {0}":
        "Conflict {0}",
    "Merged Node: {0}":
        "Merged node: {0}",
    "Ident-Gruppe (Base-IDs): {0}":
        "Ident group (base IDs): {0}",
    "Übernommener Typ (kleinste SE): {0}":
        "Adopted type (smallest SU): {0}",
    "Typen je SE:":
        "Types per SU:",
    "2. Gleichsetzung (ident)":
        "2. Equating (ident)",
    "3. Zeitgleich-Setzung":
        "3. Contemporaneity",
    "4. Gruppen (übergeordnet / untergeordnet)":
        "4. Groups (parent / sub-group)",
    "5. Stratigraphie und Größe":
        "5. Stratigraphy and size",
    "  {0} Nodes, {1} + {2} Gruppen, {3} Kanten":
        "  {0} nodes, {1} + {2} groups, {3} edges",
    "(nicht verwenden)":
        "(do not use)",
    "(kein Filter)":
        "(no filter)",
    "(Projekt-Präfix der ID, z. B. XTESTX)":
        "(project prefix of the ID, e.g. XTESTX)",
    "(zusammengesetzte ID)":
        "(combined ID)",
    "(automatisch)":
        "(automatic)",
    "Suchen:":
        "Search:",
    "Auswahl leeren":
        "Clear selection",
    "keine Auswahl":
        "no selection",
    "{0} ausgewählt":
        "{0} selected",
    "ausgewählt: ":
        "selected: ",
    "Quelle und Speicherort":
        "Source and save location",
    "Datenbank / Online":
        "Database / Online",
    "Datei (Tabelle / Datenbank):":
        "File (table / database):",
    "Blatt / Tabelle:":
        "Sheet / table:",
    "Datei wählen…":
        "Choose file…",
    "Speicherort:":
        "Save location:",
    "Ordner wählen…":
        "Choose folder…",
    "leer = neben der Tabelle":
        "empty = next to the table",
    "Mapping-Schema":
        "Mapping schema",
    "Schema:":
        "Schema:",
    "Speichern":
        "Save",
    "Speichern unter…":
        "Save as…",
    "Löschen":
        "Delete",
    "Export…":
        "Export…",
    "Import…":
        "Import…",
    "Gespeichert in: {0}  ·  der zuletzt verwendete Stand wird beim Beenden automatisch gemerkt":
        "Saved in: {0}  ·  the last used state is remembered automatically on exit",
    "Matrix erzeugen":
        "Create matrix",
    "Datei öffnen":
        "Open file",
    "Ordner öffnen":
        "Open folder",
    "Ausgabe:":
        "Output:",
    "HMC – Harris Matrix Composer":
        "HMC – Harris Matrix Composer",
    "HME – Harris Matrix Editor":
        "HME – Harris Matrix Editor",
    "bevorzugt (empfohlen)":
        "preferred (recommended)",
    "erforderlich":
        "required",
    "aus":
        "off",
    "erforderlich, Zertifikat prüfen":
        "required, verify certificate",
    "Datenquelle":
        "Data source",
    "Anbieter:":
        "Provider:",
    "Alle Anbieter werden nur gelesen – HMA verändert nie etwas in der Datenbank.":
        "All providers are read-only – HMA never changes anything in the database.",
    "Ausgabe":
        "Output",
    "Dateiname (ohne Endung):":
        "File name (without extension):",
    "Ordner: siehe 'Speicherort' oben (leer = Dokumente)":
        "Folder: see 'Save location' above (empty = Documents)",
    "Vorhandene Datei ohne Nachfrage überschreiben":
        "Overwrite an existing file without asking",
    "Verbindung testen / Daten abrufen":
        "Test connection / fetch data",
    "Beim Klick auf 'Matrix erzeugen' werden die Daten immer frisch aus der Datenquelle abgerufen. 'Daten abrufen' lädt sie vorab, damit du im Tab 'Spalten' die Zuordnung treffen kannst.":
        "When you click 'Create matrix' the data are always fetched fresh from the data source. 'Fetch data' loads them in advance so that you can make the mapping in the 'Columns' tab.",
    "Airtable-Verbindung":
        "Airtable connection",
    "PostgreSQL-Server":
        "PostgreSQL server",
    "MySQL-/MariaDB-Server":
        "MySQL/MariaDB server",
    "FileMaker-Server (Data API)":
        "FileMaker server (Data API)",
    "Speichern: verschlüsselt auf diesem Computer (nur für dieses Windows-Benutzerkonto lesbar, nicht im Schema)":
        "Save: encrypted on this computer (readable only by this Windows user account, not stored in the schema)",
    "Speichern ist nur unter Windows möglich (wird für diese Sitzung gemerkt)":
        "Saving is only possible on Windows (remembered for this session)",
    "Verschlüsselung:":
        "Encryption:",
    "SSL/TLS; 'bevorzugt' verschlüsselt, wenn der Server es anbietet":
        "SSL/TLS; 'preferred' encrypts if the server offers it",
    "Airtable-Link einfügen:":
        "Paste Airtable link:",
    "Übernehmen":
        "Apply",
    "Adresse aus dem Browser kopieren (…/appXXX/tblXXX/viwXXX): Base, Tabelle und View werden erkannt.":
        "Copy the address from the browser (…/appXXX/tblXXX/viwXXX): base, table and view are recognised.",
    "beginnt mit 'app'":
        "starts with 'app'",
    "beginnt mit 'tbl' (oder Tabellenname)":
        "starts with 'tbl' (or table name)",
    "View ID":
        "View ID",
    "optional, beginnt mit 'viw'; leer = alle Datensätze der Tabelle":
        "optional, starts with 'viw'; empty = all records of the table",
    "Felder":
        "Fields",
    "optional, Namen kommagetrennt wie in Airtable; leer = alle Felder":
        "optional, names separated by commas as in Airtable; empty = all fields",
    "Token erstellen: airtable.com/create/tokens, Berechtigung 'data.records:read', Zugriff auf die Base geben. Der Token wird nur einmal angezeigt.":
        "Create a token: airtable.com/create/tokens, scope 'data.records:read', give access to the base. The token is shown only once.",
    "Verknüpfungen als Text abrufen (Primärfeld der verknüpften Tabelle statt recXXXX)":
        "Fetch links as text (primary field of the linked table instead of recXXXX)",
    "Alle Werte kommen dann so an, wie Airtable sie anzeigt. Andere Spalten der verknüpften Tabelle: Lookup-Feld in Airtable anlegen. Ist das Häkchen aus, werden Verknüpfungen nur über die Auflösungs-Spalte (unten) ersetzt.":
        "All values then arrive as Airtable displays them. For other columns of the linked table, create a lookup field in Airtable. If the box is unticked, links are replaced only via the resolution column (below).",
    "Verknüpfungen auflösen mit:":
        "Resolve links with:",
    "Airtable liefert bei verknüpften Feldern (z. B. 'liegt über') interne Kennungen (recXXXX…). HMA ersetzt sie durch den Wert dieser Spalte. Automatisch = die im Tab 'Spalten' zugeordnete ID (bzw. 'Verweise bestehen aus'). Das funktioniert bei Verknüpfungen innerhalb derselben Tabelle.":
        "For linked fields (e.g. 'lies above') Airtable returns internal identifiers (recXXXX…). HMA replaces them with the value of this column. Automatic = the ID mapped in the 'Columns' tab (or 'References consist of'). This works for links within the same table.",
    "Name oder IP-Adresse, z. B. db.beispiel.at":
        "Name or IP address, e.g. db.example.org",
    "Port":
        "Port",
    "leer = Standard (":
        "empty = default (",
    "Name der Datenbank":
        "Name of the database",
    "am besten ein Benutzer mit reiner Leseberechtigung":
        "preferably a user with read-only permission",
    "Passwort":
        "Password",
    "Tabelle / View":
        "Table / view",
    "Tabellen laden":
        "Load tables",
    "HMA liest ausschließlich (schreibgeschützte Sitzung) und liest die gewählte Tabelle bzw. View vollständig. Für Auswertungen über mehrere Tabellen am besten in der Datenbank eine View anlegen und diese wählen.":
        "HMA only reads (read-only session) and reads the chosen table or view completely. For analyses across several tables it is best to create a view in the database and choose that.",
    "Hinweis: MySQL/MariaDB-Anbindung bisher nur gegen einen Nachbau getestet, nicht gegen einen echten Server.":
        "Note: the MySQL/MariaDB connection has so far only been tested against a mock-up, not against a real server.",
    "z. B. fm.beispiel.at (FileMaker Server mit aktivierter Data API)":
        "e.g. fm.example.org (FileMaker Server with Data API enabled)",
    "leer = Standard (443)":
        "empty = default (443)",
    "Name der FileMaker-Datei, ohne .fmp12":
        "Name of the FileMaker file, without .fmp12",
    "Konto mit dem Zugriffsrecht 'fmrest'":
        "Account with the access privilege 'fmrest'",
    "Layouts laden":
        "Load layouts",
    "Zertifikat des Servers nicht prüfen (bei selbstsigniertem Zertifikat)":
        "Do not verify the server's certificate (for a self-signed certificate)",
    "Gelesen werden die Felder des gewählten Layouts (alle Datensätze). Die Data API muss am Server aktiviert sein. Lokale FileMaker-Dateien (.fmp12) können nicht direkt gelesen werden – dort die Tabelle als CSV/Excel exportieren oder die Datei über FileMaker Server freigeben. Hinweis: bisher nur gegen einen Nachbau der Schnittstelle getestet.":
        "The fields of the chosen layout are read (all records). The Data API must be enabled on the server. Local FileMaker files (.fmp12) cannot be read directly – export the table as CSV/Excel or share the file via FileMaker Server. Note: so far only tested against a mock-up of the interface.",
    "Adresse der Tabelle aus dem Browser kopieren":
        "Copy the table address from the browser",
    "Die Tabelle muss für 'Jeden mit dem Link' lesbar sein (Teilen → Allgemeiner Zugriff → Betrachter) oder im Web veröffentlicht sein. Ist die Adresse mit '#gid=…' kopiert, wird genau dieses Blatt gelesen, sonst das erste. Private Tabellen kann HMA nicht abrufen – dort bitte als .xlsx oder .csv herunterladen.":
        "The spreadsheet must be readable for 'Anyone with the link' (Share → General access → Viewer) or be published to the web. If the address is copied with '#gid=…', exactly that sheet is read, otherwise the first one. HMA cannot fetch private spreadsheets – download those as .xlsx or .csv.",
    "Lese Liste …":
        "Reading list …",
    "Fehler":
        "Error",
    "{0} gefunden – bitte aus der Liste wählen":
        "{0} found – please choose from the list",
    "Spalten":
        "Columns",
    "Spalten automatisch erkennen":
        "Detect columns automatically",
    "Zuordnung leeren":
        "Clear mapping",
    "Noch keine Datei geladen.":
        "No file loaded yet.",
    "Tipps: In die Felder tippen filtert die Spaltenliste (z. B. \"liegt\"), dann Enter oder Pfeil-runter. Mauszeiger über eine Bezeichnung = Erklärung.":
        "Tips: typing into the fields filters the column list (e.g. \"lies\"), then Enter or arrow down. Mouse pointer over a label = explanation.",
    "Knoten":
        "Nodes",
    "Eindeutige ID der Stratigraphischen Einheit. Bis zu vier Spalten werden mit _ verbunden (z. B. SE-Nr + Typ + Datierung → 125_Vf_MA). Teil 1 ist Pflicht; Teil 2 wird erst nach Teil 1 freigeschaltet usw.":
        "Unique ID of the stratigraphic unit. Up to four columns are joined with _ (e.g. SU no. + type + dating → 125_Vf_MA). Part 1 is mandatory; part 2 is unlocked only after part 1, and so on.",
    "Anzeigename des Knotens, z. B. der SE-Typ.":
        "Display name of the node, e.g. the SU type.",
    "Node-Name":
        "Node name",
    "Der Inhalt wird zur Beschreibung (description) des Knotens.":
        "The content becomes the description of the node.",
    "Suffix an ID, wenn gefüllt:":
        "Suffix appended to the ID when filled:",
    "Welche Werte Interface (SURFACE) sind, wählst du im Tab 'Werte'. Alle anderen → DEPOSIT.":
        "Which values are Interface (SURFACE) you choose in the 'Values' tab. All others → DEPOSIT.",
    "Node-Type":
        "Node type",
    "Gruppierung":
        "Grouping",
    "Äußere Gruppe, z. B. Periode oder Phase. Einzelne Werte (z. B. 'unklar') kannst du im Tab 'Werte' ignorieren.":
        "Outer group, e.g. period or phase. You can ignore individual values (e.g. 'unclear') in the 'Values' tab.",
    "Innere Gruppe, z. B. Phase oder Befund; liegt in der übergeordneten Gruppe.":
        "Inner group, e.g. phase or feature; lies within the parent group.",
    "Stratigraphische Beziehungen":
        "Stratigraphic relations",
    "Mehrere Verweise in einer Zelle, getrennt durch , oder ;.":
        "Several references in one cell, separated by , or ;.",
    "ABOVE-Kante":
        "ABOVE edge",
    "Optional, umgekehrte Richtung: 'liegt unter X' ⇒ X liegt über diese SE.":
        "Optional, reverse direction: 'lies below X' ⇒ X lies above this SU.",
    "CONTEMPORARY-Kante":
        "CONTEMPORARY edge",
    "Identische SEs werden zu einem Node zusammengeführt (z. B. 3_Ps=45_Ps). Nicht dieselbe Spalte wie 'zeitgleich mit' verwenden!":
        "Identical SUs are merged into one node (e.g. 3_Ps=45_Ps). Do not use the same column as 'contemporary with'!",
    "Node-Merge":
        "Node merge",
    "Standard: die oben zusammengesetzte ID. Enthalten die Beziehungs-Spalten nur z. B. die SE-Nummer, hier diese Spalte wählen (muss innerhalb der Tabelle eindeutig sein).":
        "Default: the combined ID above. If the relation columns contain only e.g. the SU number, choose that column here (must be unique within the table).",
    "* erforderlich":
        "* required",
    "Werte":
        "Values",
    "Kategorie: welche Werte sind ein Interface (SURFACE)?":
        "Category: which values are an interface (SURFACE)?",
    "Übergeordnete Gruppe: welche Werte werden ignoriert?":
        "Parent group: which values are ignored?",
    "Untergeordnete Gruppe: welche Werte werden ignoriert?":
        "Sub-group: which values are ignored?",
    "Zeilenfilter: nur bestimmte Zeilen verwenden":
        "Row filter: use only certain rows",
    "Filtern nach Spalte:":
        "Filter by column:",
    "Enthält die Tabelle mehrere Grabungen/Projekte, genau EIN Projekt anhaken (sonst sind IDs und Verweise nicht eindeutig). Nichts angehakt = alle Zeilen.":
        "If the table contains several excavations/projects, tick exactly ONE project (otherwise IDs and references are not unique). Nothing ticked = all rows.",
    "Optional: T, G und U einfügen (Top surface, Interface to Geology, Unexcavated)":
        "Optional: insert T, G and U (Top surface, Interface to Geology, Unexcavated)",
    "Standardmäßig aus. Ohne Auswahl von Werten gilt: T über U und U über G.":
        "Off by default. Without choosing values: T above U and U above G.",
    "Top surface (T) einfügen":
        "Insert Top surface (T)",
    "Direkt unter T liegen diese SEs (ID wie in der Knoten-Gruppe):":
        "These SUs lie directly below T (ID as in the node group):",
    "Interface to Geology (G) einfügen":
        "Insert Interface to Geology (G)",
    "Direkt über G liegen diese SEs:":
        "These SUs lie directly above G:",
    "Unexcavated (U) einfügen":
        "Insert Unexcavated (U)",
    "Direkt über U liegen diese SEs:":
        "These SUs lie directly above U:",
    "Erste Zeilen der zugeordneten Spalten (die Matrix siehst du im Tab 'Voransicht')":
        "First rows of the mapped columns (you see the matrix in the 'Preview' tab)",
    "Voransicht":
        "Preview",
    "Aktualisieren":
        "Refresh",
    "Liest die Daten neu ein: bei 'Datenbank / Online' wird die Datenquelle neu abgerufen, bei einer Tabelle wird die Datei neu gelesen. Danach wird die Voransicht neu berechnet.":
        "Re-reads the data: for 'Database / Online' the data source is queried again, for a table the file is re-read. Afterwards the preview is recalculated.",
    "Alles anzeigen":
        "Show all",
    "Anordnung:":
        "Arrangement:",
    "Gruppen":
        "Groups",
    "Units (Klick, Pfeiltasten oder Mausrad)":
        "Units (click, arrow keys or mouse wheel)",
    "Karteikarte":
        "Index card",
    "Scrollen = Verschieben · ⌘ + Scrollen = Zoom · Ziehen = Verschieben · Hover = Beziehungen":
        "Scroll = pan · ⌘ + scroll = zoom · drag = pan · hover = relations",
    "Mausrad = Zoom · Ziehen = Verschieben · Hover = Beziehungen":
        "Mouse wheel = zoom · drag = pan · hover = relations",
    " · Datei hat sich geändert, neu eingelesen ":
        " · file has changed, re-read ",
    "rufe Daten aus der Datenbank ab …":
        "fetching data from the database …",
    " · Datenbank neu abgerufen ":
        " · database queried again ",
    " · Datei neu gelesen ":
        " · file re-read ",
    "Noch keine Tabelle geladen. Bitte im Tab 'Spalten' bzw. 'Datenbank' eine Tabelle laden.":
        "No table loaded yet. Please load a table in the 'Columns' or 'Database' tab.",
    "Die Spaltenzuordnung ist noch nicht vollständig:\n\n":
        "The column mapping is not complete yet:\n\n",
    "berechne …":
        "calculating …",
    "Zu viele Units für die Voransicht ({0}). Bitte im Tab 'Werte' einen Zeilenfilter auf ein Projekt setzen.":
        "Too many units for the preview ({0}). Please set a row filter to one project in the 'Values' tab.",
    "Voransicht nicht möglich:\n\n":
        "Preview not possible:\n\n",
    "Unerwarteter Fehler in der Voransicht:\n\n":
        "Unexpected error in the preview:\n\n",
    " · {0} Beziehung(en) gegen die Reihenfolge (orange)":
        " · {0} relation(s) against the order (orange)",
    " · {0} zeitgleich-Paar(e) widersprechen der Stratigraphie":
        " · {0} contemporary pair(s) contradict the stratigraphy",
    "{0} Units · {1} Beziehungen · {2} · Ausgabe {3}{4}{5}":
        "{0} units · {1} relations · {2} · output {3}{4}{5}",
    "Eine Unit in der Liste oder in der Matrix auswählen.":
        "Select a unit in the list or in the matrix.",
    "Typ":
        "Type",
    "Beschreibung":
        "Description",
    "{0}\nzeitgleich mit\n{1}":
        "{0}\ncontemporary with\n{1}",
    "{0}\nliegt über\n{1}":
        "{0}\nlies above\n{1}",
    "Erweitert":
        "Advanced",
    "CSV-Trennzeichen:":
        "CSV delimiter:",
    "auto = aus der Kopfzeile erkennen":
        "auto = detect from the header row",
    "Zeichenkodierung:":
        "Character encoding:",
    "auto = UTF-8, sonst Windows-1252 (Umlaute/ß/Sonderzeichen)":
        "auto = UTF-8, otherwise Windows-1252 (umlauts/ß/special characters)",
    "ID-Präfix entfernen (Regex):":
        "Remove ID prefix (regex):",
    "Leer = IDs unverändert übernehmen. Beispiele siehe Tabelle unten.":
        "Empty = keep IDs unchanged. See the examples in the table below.",
    "Trenner zwischen Verweisen (Regex):":
        "Separator between references (regex):",
    "Standard [;,]  – mehrere IDs in einer Beziehungszelle":
        "Default [;,]  – several IDs in one relation cell",
    "HME: Units ohne übergeordnete Gruppe in Phasen 'unknown-N' einordnen (nach stratigraphischer Lage)":
        "HME: place units without a parent group into 'unknown-N' phases (by stratigraphic position)",
    "Beispiele für 'ID-Präfix entfernen (Regex)'":
        "Examples for 'Remove ID prefix (regex)'",
    "Regex":
        "Regex",
    "Entfernt":
        "Removes",
    "Beispiel":
        "Example",
    "genau 6 Ziffern + _":
        "exactly 6 digits + _",
    "beliebig viele Ziffern + _":
        "any number of digits + _",
    "Großbuchstaben + _":
        "capital letters + _",
    "alles bis zum ersten _":
        "everything up to the first _",
    "Protokoll":
        "Log",
    "Protokoll speichern…":
        "Save log…",
    "Kopieren":
        "Copy",
    "Leeren":
        "Clear",
    "Tabelle(n) wählen":
        "Choose table(s)",
    "Tabellen und Datenbanken":
        "Tables and databases",
    "CSV / Text":
        "CSV / text",
    "dBase":
        "dBase",
    "Alle Dateien":
        "All files",
    "Speicherort wählen":
        "Choose save location",
    "Datenbank wird gelesen …":
        "Reading database …",
    "Datenbank-Datei":
        "Database file",
    "Excel-Datei":
        "Excel file",
    "Tabellen bzw. Blätter konnten nicht gelesen werden:\n{0}":
        "Tables or sheets could not be read:\n{0}",
    "Datenbank ({0}) – die Daten werden beim Erzeugen abgerufen.":
        "Database ({0}) – the data are retrieved when the matrix is created.",
    "leer = Ordner Dokumente":
        "empty = Documents folder",
    "Airtable-Link":
        "Airtable link",
    "In dem Text wurde keine Base ID (app…) gefunden.":
        "No base ID (app…) was found in the text.",
    "Übernommen: ":
        "Applied: ",
    "Rufe Daten ab …":
        "Fetching data …",
    "OK – {0} Datensätze, {1} Spalten":
        "OK – {0} records, {1} columns",
    "Tabelle konnte nicht gelesen werden":
        "Table could not be read",
    "{0} Zeilen, {1} Spalten":
        "{0} rows, {1} columns",
    " – {0} Zuordnung(en) automatisch erkannt":
        " – {0} mapping(s) detected automatically",
    " – {0} Dateien (gleiche Zuordnung für alle)":
        " – {0} files (same mapping for all)",
    "Konnte die Konfigurationsdatei nicht schreiben (Schreibschutz?).":
        "Could not write the configuration file (write-protected?).",
    "Schema '{0}' gespeichert.":
        "Schema '{0}' saved.",
    "Mapping-Schema speichern unter":
        "Save mapping schema as",
    "Name des Schemas (z. B. Name der Datenbank):":
        "Name of the schema (e.g. name of the database):",
    "Schema überschreiben":
        "Overwrite schema",
    "Schema '{0}' existiert bereits. Überschreiben?":
        "Schema '{0}' already exists. Overwrite?",
    "Schema löschen":
        "Delete schema",
    "Schema '{0}' wirklich löschen?":
        "Really delete schema '{0}'?",
    "Schema exportieren":
        "Export schema",
    "Schema exportiert: {0}":
        "Schema exported: {0}",
    "Schema importieren":
        "Import schema",
    "Import":
        "Import",
    "Datei konnte nicht gelesen werden:\n{0}":
        "File could not be read:\n{0}",
    "Name des Schemas:":
        "Name of the schema:",
    "Automatisch erkennen":
        "Detect automatically",
    "Bitte zuerst eine Datei wählen.":
        "Please choose a file first.",
    "{0} Spalten erkannt – bitte prüfen.":
        "{0} columns detected – please check.",
    "im HME nicht verwendet":
        "not used in HME",
    "Kategorie: jedem Wert einen HME-Node-Typ zuordnen":
        "Category: assign an HME node type to each value",
    "T, G und U einfügen – im HME nicht verwendet":
        "Insert T, G and U – not used in HME",
    "✗ Spalte doppelt vergeben":
        "✗ Column assigned twice",
    "● erforderlich":
        "● required",
    "(keine Datei geladen)":
        "(no file loaded)",
    "✓ gefunden":
        "✓ found",
    "✗ nicht in dieser Tabelle":
        "✗ not in this table",
    "✗ Dieselbe Spalte ist mehrfach als ID-Teil gewählt.":
        "✗ The same column is chosen several times as an ID part.",
    "Beispiel (erste Zeile): ":
        "Example (first row): ",
    "Mindestens Teil 1 wählen; danach wird Teil 2 freigeschaltet usw.":
        "Choose at least part 1; part 2 is unlocked afterwards, and so on.",
    "⚠ Die Tabelle enthält {0} Projekte (ID-Präfixe). Bitte im Tab 'Werte' einen Zeilenfilter auf EIN Projekt setzen.":
        "⚠ The table contains {0} projects (ID prefixes). Please set a row filter to ONE project in the 'Values' tab.",
    "Spalte '{0}': Es befinden sich keine Werte in dieser Spalte.":
        "Column '{0}': there are no values in this column.",
    "Die Spalte '{0}' hat {1} verschiedene Werte – dafür ungeeignet.":
        "The column '{0}' has {1} different values – unsuitable for this.",
    "Spalte '{0}' – {1}":
        "Column '{0}' – {1}",
    "Noch keine Tabelle geladen – gespeicherte Werte werden angezeigt.":
        "No table loaded yet – saved values are shown.",
    "{0}   ({1} Zeilen)":
        "{0}   ({1} rows)",
    "{0}   (nicht in dieser Tabelle)":
        "{0}   (not in this table)",
    "Deposit (Standard)":
        "Deposit (default)",
    "Bitte im Tab 'Spalten' eine Kategorie-Spalte wählen. Ohne Auswahl sind alle Units Deposit.":
        "Please choose a category column in the 'Columns' tab. Without a selection all units are Deposit.",
    "jedem Wert einen HME-Node-Typ zuordnen (nicht zugeordnet = Deposit)":
        "assign an HME node type to each value (unassigned = Deposit)",
    "Bitte im Tab 'Spalten' eine Kategorie-Spalte wählen. Ohne Auswahl sind alle SEs DEPOSIT.":
        "Please choose a category column in the 'Columns' tab. Without a selection all SUs are DEPOSIT.",
    "angehakt = Interface (SURFACE), sonst Deposit":
        "ticked = interface (SURFACE), otherwise Deposit",
    "Bitte im Tab 'Spalten' eine übergeordnete Gruppe wählen.":
        "Please choose a parent group in the 'Columns' tab.",
    "angehakt = ignorieren (z. B. 'unklar'), die SE landet dann in keiner Gruppe":
        "ticked = ignore (e.g. 'unclear'), the SU then ends up in no group",
    "Bitte im Tab 'Spalten' eine untergeordnete Gruppe wählen.":
        "Please choose a sub-group in the 'Columns' tab.",
    "angehakt = ignorieren, die SE landet dann in keiner untergeordneten Gruppe":
        "ticked = ignore, the SU then ends up in no sub-group",
    "Kein Filter gewählt – alle Zeilen werden verwendet.":
        "No filter selected – all rows are used.",
    "angehakt = diese Zeilen verwenden":
        "ticked = use these rows",
    "FEHLER":
        "ERROR",
    "Es wurde KEINE":
        "NO",
    "Noch kein Protokoll vorhanden.":
        "No log available yet.",
    "Protokoll speichern":
        "Save log",
    "Protokoll_{0}.txt":
        "Log_{0}.txt",
    "Textdatei":
        "Text file",
    "Protokoll in die Zwischenablage kopiert.":
        "Log copied to the clipboard.",
    "Öffnen":
        "Open",
    "HMC: Datei wird neu geöffnet …":
        "HMC: file is being reopened …",
    "HMC: Neu öffnen nicht möglich ({0}). Bitte die Datei selbst öffnen.":
        "HMC: reopening not possible ({0}). Please open the file yourself.",
    "Bitte im Tab 'Datenbank' ausfüllen: ":
        "Please fill in the 'Database' tab: ",
    "OK – {0} Datensätze":
        "OK – {0} records",
    "Bitte zuerst eine Tabelle wählen.":
        "Please choose a table first.",
    "Die gewählte Tabelle existiert nicht mehr am gemerkten Ort.\nBitte die Tabelle neu wählen.":
        "The chosen table no longer exists at the remembered location.\nPlease choose the table again.",
    "Keine Daten geladen":
        "No data loaded",
    "Zuordnung prüfen":
        "Check mapping",
    "Datei existiert bereits":
        "File already exists",
    "{0} existiert bereits in\n{1}\nund ist gerade in Harris Matrix Composer geöffnet.\n\nJa = überschreiben; HMC-Fenster wird OHNE Speichern geschlossen und die neue Datei an derselben Stelle wieder geöffnet\nNein = unter neuem Namen speichern\nAbbrechen = diese Datei überspringen":
        "{0} already exists in\n{1}\nand is currently open in Harris Matrix Composer.\n\nYes = overwrite; the HMC window is closed WITHOUT saving and the new file is reopened in the same place\nNo = save under a new name\nCancel = skip this file",
    "{0} existiert bereits in\n{1}\n\nJa = überschreiben\nNein = unter neuem Namen speichern\nAbbrechen = diese Datei überspringen":
        "{0} already exists in\n{1}\n\nYes = overwrite\nNo = save under a new name\nCancel = skip this file",
    "HMC wird geschlossen (ohne Speichern) …":
        "HMC is being closed (without saving) …",
    "HMC konnte nicht automatisch geschlossen werden. Die Datei wird trotzdem erzeugt; bitte in HMC danach schließen und neu öffnen.":
        "HMC could not be closed automatically. The file is created anyway; please close and reopen it in HMC afterwards.",
    "Verarbeite: ":
        "Processing: ",
    "Datenbank ({0})":
        "Database ({0})",
    "→ gespeichert: {0}":
        "→ saved: {0}",
    "FEHLER bei ":
        "ERROR at ",
    "FEHLER bei {0}\n{1}":
        "ERROR at {0}\n{1}",
    "FEHLER (unerwartet):":
        "ERROR (unexpected):",
    "Keine Datei erzeugt für: {0} – Details im Protokoll":
        "No file created for: {0} – see the log for details",
    "Es wurde keine Datei erzeugt, weil die Daten logische Fehler enthalten.\n\nDetails und Lösungsvorschläge stehen im Tab 'Protokoll'.":
        "No file was created because the data contain logical errors.\n\nDetails and suggested solutions are in the 'Log' tab.",
    "✓ {0} von {1} Datei(en) verarbeitet":
        "✓ {0} of {1} file(s) processed",
    " – {0} Warnung(en), siehe Protokoll":
        " – {0} warning(s), see log",
    " – keine Warnungen":
        " – no warnings",
    "Sprache der Meldungen (sonst: Umgebungsvariable HMA_LANG, Konfiguration, Systemsprache)":
        "Language of the messages (otherwise: environment variable HMA_LANG, configuration, system language)",
    "Name eines gespeicherten Mapping-Schemas (sonst: zuletzt verwendeter Stand)":
        "Name of a saved mapping schema (otherwise: last used state)",
    "Speicherordner für die Ausgabedatei":
        "Output folder for the generated file",
    "Schema nicht gefunden. Vorhanden:":
        "Schema not found. Available:",
    "Verarbeite: {0}":
        "Processing: {0}",
    "FEHLER:":
        "ERROR:",
    "Die Oberfläche benötigt tkinter (gehört zur Standard-Python-Installation von python.org).":
        "The user interface requires tkinter (part of the standard Python installation from python.org).",
    "Alternativ: python {0} --cli --help":
        "Alternatively: python {0} --cli --help",
}


# ---------------------------------------------------------------------------
# Grundgerüst der .hmcx (Schlüsseldefinitionen + Resources-Block).
# Der Inhalt von <graph id="g1"> (Knoten, Kanten) wird beim Export vollständig neu erzeugt.
# ---------------------------------------------------------------------------
TEMPLATE_XML = r'''<?xml version="1.0" encoding="UTF-8" standalone="no"?>
<graphml xmlns="http://graphml.graphdrawing.org/xmlns/graphml" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xsi:schemaLocation="http://graphml.graphdrawing.org/xmlns/graphml http://www.yworks.com/xml/schema/graphml/1.0/graphml-attributes.xsd">
  <key extension.type="hmc" for="node" id="d0"/>
  <key extension.type="hmc" for="edge" id="d1"/>
  <key extension.type="hmc" for="graph" id="d2"/>
  <key for="graphml" id="d3" yfiles.type="resources"/>
  <graph edgedefault="directed" id="g1" parse.edges="0" parse.nodes="0" parse.order="free">
    <data key="d2"/>
  </graph>
  <data key="d3">
    <Resources xmlns="http://www.yworks.com/xml/graphml"/>
  </data>
</graphml>
'''

ICON_64_B64 = "iVBORw0KGgoAAAANSUhEUgAAAEAAAABACAYAAACqaXHeAAAMh0lEQVR42u2be3RV1Z3HP/ucc9/JzfOSmASTQIAkQEIwWC1ipfhAqghqxWpb/aMza7R0ZtaMXbNmLVjFyuq0dfUvnXZNx9VZq60MKlarUJRlFYuiAqEkhEDCI4l5QMjj3jzu49x7z9nzxw2RR4Dcm3MtLuf3z13rnr3Pb+/v2b/Xd+8NX3IRyTQuf2RzqRo3aqQirhOInGtpIhLpF6Y8bWhqU/uWDZ2WAVDx6CYvhrIeyYNA3Rfkw/4VwTZU8/kTL24aSREAKWav27xeIDcCvi/oCu9HiKdPbN3wSxByygDUfOdZTzAa/q2A+y21NyEoLS4i25sx6fPAyBidPb1IKa0G4lW33fVY0+9+GLwqADXfedYTioZ2g6i3ehQPrPw6c8pLsSmTL7yYKWk71ckf3n43Hc5uv8vuWn4xCNrFyz4Ue+Y36Zi80+lgTnkZ99T5KPDaJ23TNxJlOwKn00EkolvsJFkSjIZ/C/LB881BOb/R7HWb1yN5KB3G6LAlJu2xq5dtc+7ZubZpWAX3V6x75onz/5sAYN7qn2UKKTd8CUL/popHN3kvAcBw6z9AMCNdWvVYFIBg1Lhsm6BuXNA2TeIjrjx5qQ9I09I/J5GITtupDrYjsSsCoQgUoYAA0zSRpiRqSlpPdlpu/5MYwzeBnwKo5zI8RcqfpnvtBUZHyfR4yMjIwETgHw0SjOiomo1o3KC9q4e9BxsZC4bSPZTCnIUrfuNvfndEA1BNWZsuTaqqMKeslEXV8ygrKSIWi3G49QQHm49ydnAIgNzsbGoq57Coeh6PPbCaM/0DHGpp5cjxk8Ri8bQsAQWjBujSAITkOqtTj2xvJouqK6mtmoPL6WQoMMzuj/dz6GjbJUt8KBBg98f72XvwENUVs1i8oIqVX1vK8ptv5OiJU+xvOsKgP2Dp+ExE8Wc+QEpfcmXRlTK961hUPY+5s8oAaP+0m/1NR8YzvCv3j0ZjHGpp5VBLK4W+fOprqqmpnEtt1Vw6e05zqKWV1vZOpGlOe6yKmXD4GoBUpIZMHQG3y0VNZQV11ZVkeTMJhsLsO9TMweYWRsaCKb3zTP8A2//8F97bu5+FlRXULahizZ3LGQuGaG47ScPhI4xOw1dIRWqTZIJTs+nbv/oV5s66HlVREULgdjkTodQwiUZ12to72bO/AcOY/pcKhsPsbzpCVmYm8+eUk+F2sfSGGpbeUEMoHEFKiWEatJ36lHf2fpK0zqQBqJtfyZKaKm6cnY2YZNGYEtxOOwP+AA2HWyyx17r5lSxZWDmJzqwJnVkZbgYCw0nrTBqAgrxcSn1uqoo8l21zdiRKYX6uZQ4rnTqVFDwdylXchSIS7Syso9OmM3kApMS8ijc3ZaKddaVc+nQmbQJ9g0N09Ido8don/SqmhM7+IH0Dg5bNP506kwbgr0eOkZuVxcjY9WiKhtPpQFEEUkoiEZ2YEaf11KccPHLMOoLvPJ3nRx7TNIlEosTN1HUmDYBhmOza8xF7Dzby0DfuQlFV9hw4yFdqF2K3aeza/QmtpzoszdrO6dy156OJ/8qKi3jg7hUEI2G2bt/FyOhYaglRKp1ys7P57tp78GZ4eHnH2+w71Mz/bPsj/UMB1tz5dW67aQnCSic4iXT09LLlzZ24nC4eu/9eZuTlfD4AFPry+faaVSiqypY3dtJ1ug+AsWCIF/+4g8ajrdxUt5AHV92B02FPKwin+wZ48fUdmFLyyOpVFBX40gvA9UWFfGv1SmLxGFte38HZi5yOYZi89f6HvPX+h5QVF/HYA6vx5aZ3/2TAH+D3r+0gpOt8a/XdlM8sTi6zBchdsPw2ELddXNiUlRRTVlJEoS+fhZVzueOWmwnrOg2HW4gbJsOT2J0QAqfDQSgSYWZRIYsXVOFxu/BmeCj05eN0OCftN50CrNCXz2gwyIz8XOqqK3FPRZ/g/aHm3bsv6wTvv2v5BRS2qiTYG6fm4a6lN16Wwj6/nwAUVWHpogUY4xWc1dT35PrmT1mfZiWF/XlT31boU6yksD9v6tsKfQpfclGspLA/b+rbCn3a1SjsK+3jXUxhp9oPC6j2VPVdNgq8tutdSouKyM7KnPR5YHiUzt7eKfeTUqJHwwwODdLT14OUII0E4ytUDSEFQrWhKDZU1TblsxupjvOqAEiZSDfpSbpypb2rC/1EgFh0hHg8SCwaxDCiiS3KKe7iqaodm92Dpnmw2b04HNkIRbVsnCkXQ5efuEk41E841EdMH0ZePFkhUNxOlEwnwuVI/OW0JfpGYonfsI45GsEM6RiGjhHWgaHx7go2uxe3pwCnKx8hVEvGrVmx7xwM9TI23IFpxifoGa3Eh73UhzYjC7UwByXLjVCnFnSkYWIOhzDO+ImfHSba2U+8e4CoHiCqB1DUU2R6y3G7C5kuna9N82ASgaEWIuFETWArycOxeDaOyhKEI/VXC1VBzc1Azc3AXj0TNyD1OPqxbvSGk8R6Bhn2t6FHhsjJq2I6KEwLgLHhDiLhQRSPA8836nHMKyZdIhwaztoynLVlRI91M7ajgUhogNHhDjKzyq3NA6YMwFg3AN6Hl6V18heLvbKEzIdvSYxhtAfLE6GkXP54iPvbifk3BGBcRrd+QLSl63ObcrSli9GtH1wjUQAwQzojr36E7eM2HItnJZzgeIizLMxGYujHuok0nCTeO2TZey0B4Cf/8n2efeF3+HsGifUMEtxxALU4D3uZD60gB3WGFyU7I7kw6A9inA0Q7wsQ7ezH6BlEjm8O5GZ5+eH3vsu//+L5awOAh+6+nftW3Mqf3v+QV3e9x4Hmo8S7Boh3DVxobxlOFLcT4bEDAuGyjydAUZASGYpiBsOYwUvzdk3TqK+p4pt3rWDlrTfjsNuvHQAAHHY7a+9Yzto7lhMKR/iosZnGY620nerkWHsHfQN+YmMRzLHIVd9l0zQK8nOoLC9j3qwyairncnPtgoldaCtFs4qYzM/J5rPzAk5W3FTPipvqLyiGBgIBBvzDjIyOETeMibNAGR43mqrizcwgPyeL/Ozsq9Lq/X7/tQPA32/8Cc9tfIrighlXJC99OTn4cqbPEnef6ecHz/zcOgCEKeLTOCBCU+tx7v7eP/Lt+1bx8Ko7ub6oMC3hr7PnDFv/9Da/f2Mn4WnyCcIU8QkATIWzYhq5zH23f403/vwXfv3Sa7zwyussmFPBLfW13LhwPlWzy8nLzkrpvYOBYY6ebGdfUzN7DjTSfPwkUkqEEKy5/TZef2d36mFVcOa8FSBPT2c//xf/9s88vvYetrz5Ftt3f0BT63GaWo/zS7YB4MvJYWZRAQV5uRTk5ZLhceNyOnHYE7mCHo0RjkQYC4boGxyib3CI7tN9nB260M5dTgf3Ll/GI/euZMGc2dMCwJSidwIAQ1ObVMOU0ymrFs6t4D/+dT0/Wv937D/cwp6GRhqPtdHa3kG/35+S08r0uJlbXkpt5VyW3VDLkoXVOB0OS/IqoYjDEwC0b9nQWbHux4dI8kqMEApSmkRjMey2xNd0Ohwsq69jWX3dBU7rTH8/ZwYGGfAHCIYjhMJh9PFDkA6bhtvlwuNy4svNoTA/j0Jf3hWdqh6NTowhhfk3nNy6oeuis8LiFYRMCgCbzUM0OsrTz/2ap//pH9DUyVmakkIfJYXW3bqJGwZPP//f42PISOWc6LZLiiGHNJ4D+pJ5jze7AqFovLTzHdY++RS79zVgmumrDE1T8t4nDax54ile3vkOQlHx5lQky+KcRTV+NemVmdnrfrxewHNJVWb6MAF/G0Y8DMDMwhmsvPWrLF1cS/2CqmnbbETXOdB8lA8aGnlrz4d0n+kHQNVcZOfOw273Jvv5nzzx0sZfXebOkBQV6zb/L8h1yRKioWAvwbFejPhnqa6mqpSVFDGvvJTS4kJm5OZSkJ+H2+kg0+NGUZTxL2syGgwRiuj0DQzSP+Sno+c0re2ddHT3Ejc+2/hQNSceTxHujKKk7V/CH06+tPGCKzOTXpoKR8PvSViSCksY1UfQI0PoET/xWPBSdjjpay4CzebB4czB4czF7vCmFqyE3BcKyuW9b24KXfXaXNnjm5xaWH0B5KPTI01N4rEQ8ViQeFxHGgm6W0qJlAZSmhOeXAgVoSgoqgNFsaFpLjSbG83mRkyXt5Fscztcj0/p2tyF5vDME0h+lM6rNGmWPiHZdPzljf+V1MXJ82Xe6p9lGi79+4lrJnLxF2DSEsFBEK84DOM/j7yyacyyy9OzH948U5Gy1pTmdUKhGBMn18Yed0Sa9ChCOW0K0Xguyfl/mYL8H85jsx1NNWgfAAAAAElFTkSuQmCC"

# ---------------------------------------------------------------------------
# Schema: welche Spalte wird wofür verwendet
# ---------------------------------------------------------------------------
# HME-Node-Typen, die zusätzlich zu "interface" (= Kategorie-Werte für SURFACE) wählbar sind; Rest = deposit
HME_EDIT_TYPES = ("layer", "fill", "structure")
HME_TYPES = ("deposit", "interface", "layer", "fill", "structure")

MAP_KEYS = ["id1", "id2", "id3", "id4", "name", "descr", "kategorie", "group_outer", "group_inner",
            "above", "below", "contemp", "ident", "division", "color", "foot_black", "foot_white", "filter_col"]
VIEW_KEYS = ("division", "color", "foot_black", "foot_white")   # Darstellung, nur für HMA View

PREFIX_COL = "@prefix"  # virtuelle Spalte: der von der ID abgeschnittene Projekt-Präfix (z. B. XTESTX)

ROLE_LABELS = {
    "id1": tr("ID Teil 1"), "id2": tr("ID Teil 2"), "id3": tr("ID Teil 3"), "id4": tr("ID Teil 4"), "name": "Name",
    "descr": tr("Funde / Beschreibung"), "kategorie": tr("Kategorie"), "group_outer": tr("Übergeordnete Gruppe"),
    "group_inner": tr("Untergeordnete Gruppe"), "above": tr("liegt über"),
    "below": tr("liegt unter"), "contemp": tr("zeitgleich mit"), "ident": tr("ident mit"), "filter_col": tr("Zeilenfilter"),
    "division": tr("Senkrecht gliedern nach"), "color": tr("Rahmenfarbe"), "foot_black": tr("Fußnote schwarz"),
    "foot_white": tr("Fußnote weiß"),
}
# Innerhalb dieser Gruppen darf keine Spalte doppelt vergeben sein
DISTINCT_GROUPS = [("id1", "id2", "id3", "id4"), ("above", "below", "contemp", "ident"),
                   ("group_outer", "group_inner")]

DEFAULT_SETTINGS = {
    "descr_suffix_on": "1",           # Suffix an Node-ID hängen, wenn Funde/Beschreibung gefüllt
    "descr_suffix": tr("_FUNDE"),
    "ref_key_col": "",                # leer = Beziehungen verweisen auf die zusammengesetzte ID
    "id_prefix_regex": "",            # Regex für einen Präfix, der von IDs entfernt wird (leer = nichts entfernen)
    "list_split_regex": r"[;,]",      # Trenner zwischen mehreren IDs in einer Beziehungszelle
    "delimiter": "auto",              # auto | , | ; | tab | |
    "tug_t_on": "0", "tug_g_on": "0", "tug_u_on": "0",   # T / G / U Nodes (optional, standardmäßig aus)
    "view_groups": "1",               # Voransicht, HMA View: 1 = Rahmen der Gruppen zeigen
    "view_contemp": "1",              # Voransicht, HMA View: 1 = 'zeitgleich' zeigen
    "view_division": "1",             # HMA View: 1 = senkrecht gegliedert
    "view_page": "",                  # HMA View: Seitengröße für PDF ('' = so groß wie die Matrix, A4 … A0)
    "hme_undated": "1",               # HME: Units ohne Periode in Phasen "unknown-N" einordnen
    "out_format": "hmc",              # hmc = Harris Matrix Composer (.hmcx) | hme = Harris Matrix Editor (.json)
    "encoding": "auto",               # auto | utf-8-sig | utf-8 | cp1252 | latin-1 | utf-16
}

# Frühere mitgelieferte Beispiel-Schemata: werden beim Laden einer alten Konfiguration entfernt
REMOVED_SCHEMA_NAMES = ("Beispiel: Grobdatierung", "Beispiel: Detailmatrix", "Airtable-Standard (Grobdatierung)",
                        "Airtable-Standard (Detailmatrix)", "Beispiel: Airtable – Grobdatierung",
                        "Beispiel: Airtable – Detailmatrix")

ASSIGN_ALIASES = {   # deutsche und englische Spaltenbezeichnungen (Auto-Erkennung)
    "id1": ["id", "seid", "suid", "nodeid", "senr", "sunr", "nr", "nummer", "number", "context"],
    "name": ["setyp", "sutype", "typ", "type", "name", "bezeichnung", "label"],
    "descr": ["fundgattung", "funde", "fund", "finds", "find", "beschreibung", "description"],
    "kategorie": ["kategorie", "sekategorie", "category", "sucategory"],
    "group_outer": ["grobdatierung", "periode", "datierung", "period", "dating"],
    "group_inner": ["phase", "bauphase", "grabungsphase", "objekt", "object", "feature"],
    "above": ["liegtueber", "liegtüber", "liesabove", "above", "ueber", "over"],
    "below": ["liegtunter", "liesbelow", "below", "unter", "under"],
    "contemp": ["zeitgleich", "gleichzeitig", "contemporary", "simultaneous"],
    "ident": ["identmit", "identwith", "identical", "ident", "gleichgesetzt"],
    # HMA View: nur bei genau passendem Spaltennamen
    "division": ["fläche", "flaeche", "grabungsfläche", "schnitt", "area", "trench", "excavationarea"],
    "color": ["rahmenfarbe", "nodecolour", "nodecolor", "kulturstufe", "kultur", "culturalperiod", "culture"],
    "foot_black": ["fußnoteschwarz", "fussnoteschwarz", "footnoteblack"],
    "foot_white": ["fußnoteweiß", "fussnoteweiss", "footnotewhite"],
}


class HMAError(Exception):
    """Fehler, der den Export abbricht."""


def default_schema():
    return normalize_schema({})


DEFAULT_DB = {"provider": "airtable", "base_id": "", "table_id": "", "view_id": "", "fields": "",
              "resolve_col": "", "out_name": tr("Datenbank_Export"), "overwrite": "0", "as_text": "1",
              # Server-Datenbanken / FileMaker / Google Sheets (Passwörter stehen nie hier, siehe ConfigStore.set_secret)
              "host": "", "port": "", "dbname": "", "user": "", "sslmode": "prefer", "table": "", "tls_verify": "1",
              "gs_url": ""}


def normalize_schema(p):
    """Bringt ein (evtl. altes) Schema in die aktuelle Form."""
    out = {"mapping": {k: "" for k in MAP_KEYS}, "settings": dict(DEFAULT_SETTINGS),
           "kategorie_interface": [], "group_outer_ignore": [], "group_inner_ignore": [], "filter_values": [],
           "hme_types": {}, "frame_colors": {}, "node_shapes": {}, "band_colors": {}, "band_order": [],
           "tug_t_values": [], "tug_g_values": [], "tug_u_values": [],
           "files": [], "sheet": "", "out_dir": "", "source": "file", "db": dict(DEFAULT_DB)}
    if not isinstance(p, dict):
        return out
    if p.get("source") in ("file", "db"):
        out["source"] = p["source"]
    if isinstance(p.get("db"), dict):
        for k in DEFAULT_DB:
            if k in p["db"]:
                out["db"][k] = str(p["db"][k] if p["db"][k] is not None else "")
        if out["db"]["provider"] not in ("airtable", "postgres", "mysql", "filemaker", "gsheets"):
            out["db"]["provider"] = "airtable"
        if out["db"]["sslmode"] not in ("prefer", "require", "disable", "verify-full"):
            out["db"]["sslmode"] = "prefer"
    if isinstance(p.get("files"), list):
        out["files"] = [str(v) for v in p["files"] if v]
    out["sheet"] = str(p.get("sheet", "") or "")
    out["out_dir"] = str(p.get("out_dir", "") or "")
    m = p.get("mapping") if isinstance(p.get("mapping"), dict) else {}
    s = p.get("settings") if isinstance(p.get("settings"), dict) else {}
    for k in MAP_KEYS:
        out["mapping"][k] = str(m.get(k, "") or "")
    for k in ("kategorie_interface", "group_outer_ignore", "group_inner_ignore", "filter_values", "band_order",
              "tug_t_values", "tug_g_values", "tug_u_values"):
        if isinstance(p.get(k), list):
            out[k] = [str(v) for v in p[k]]
    if isinstance(p.get("hme_types"), dict):
        out["hme_types"] = {str(v): str(t) for v, t in p["hme_types"].items() if t in HME_EDIT_TYPES}
    for k in ("frame_colors", "band_colors"):
        if isinstance(p.get(k), dict):
            out[k] = {str(v): hv_color(str(c)) for v, c in p[k].items() if hv_color(str(c))}
    if isinstance(p.get("node_shapes"), dict):
        out["node_shapes"] = {str(v): c for v, c in p["node_shapes"].items() if c in HV_SHAPES}
    for k in DEFAULT_SETTINGS:
        if k in s:
            out["settings"][k] = str(s[k])
    return out


def _appdata_config():
    base = os.environ.get("APPDATA") or str(Path.home())
    d = Path(base) / "HMA"
    d.mkdir(parents=True, exist_ok=True)
    legacy = Path(base) / "HMCA" / "hmca_config.json"   # Konfiguration der früheren Namensgebung übernehmen
    if not (d / "hma_config.json").exists() and legacy.exists():
        try:
            (d / "hma_config.json").write_bytes(legacy.read_bytes())
        except Exception:
            pass
    return d / "hma_config.json"


def _writable_file(p):
    try:
        with open(p, "a"):
            pass
        return True
    except Exception:
        return False


def _writable_dir(d):
    try:
        probe = d / ".hma_write_test"
        probe.write_text("x")
        probe.unlink()
        return True
    except Exception:
        return False


def pick_config_path():
    """hma_config.json: im HMA-Ordner. Liegt das Skript im Unterordner 'skript', ist das 'config' neben
    diesem (wird bei Bedarf angelegt), sonst der Ordner des Skripts. Nur wenn dort nicht geschrieben werden darf
    (z. B. 'C:\\Program Files' ohne Administratorrechte), wird %APPDATA%\\HMA verwendet; eine vorhandene
    Konfiguration wird dorthin kopiert. Eine Datei hmca_config.json aus der früheren Namensgebung wird beim
    ersten Start als hma_config.json übernommen (kopiert, die alte bleibt für ältere Versionen bestehen)."""
    name, legacy = "hma_config.json", "hmca_config.json"
    in_skript = SCRIPT_DIR.name.lower() in ("skript", "script")
    cfg_dir = SCRIPT_DIR.parent / "config" if in_skript else SCRIPT_DIR
    old = SCRIPT_DIR / name
    if not (cfg_dir / name).exists() and not old.exists():
        for src in (cfg_dir / legacy, SCRIPT_DIR / legacy):
            if src.exists():
                try:
                    cfg_dir.mkdir(parents=True, exist_ok=True)
                    (cfg_dir / name).write_bytes(src.read_bytes())
                except Exception:
                    pass
                break
    if in_skript and old.exists() and not (cfg_dir / name).exists():  # Ablage neben dem Skript übernehmen
        try:
            cfg_dir.mkdir(parents=True, exist_ok=True)
            (cfg_dir / name).write_bytes(old.read_bytes())
            old.unlink()
        except Exception:
            pass
    for cand in (cfg_dir / name, old):
        if cand.exists():
            if _writable_file(cand):
                return cand
            try:
                target = _appdata_config()
                if not target.exists():
                    target.write_bytes(cand.read_bytes())
                return target
            except Exception:
                return cand
    try:
        cfg_dir.mkdir(parents=True, exist_ok=True)
        if _writable_dir(cfg_dir):
            return cfg_dir / name
    except Exception:
        pass
    return _appdata_config()


class ConfigStore:
    def __init__(self, path):
        self.path = Path(path)
        self.data = {"version": 2, "last": {}, "schemas": {}, "secrets": {}, "ui": {}}
        self.load()

    def load(self):
        if self.path.exists():
            try:
                raw = json.loads(self.path.read_text(encoding="utf-8"))
                if isinstance(raw, dict):
                    if isinstance(raw.get("last"), dict):
                        self.data["last"] = raw["last"]
                    if isinstance(raw.get("secrets"), dict):
                        self.data["secrets"] = raw["secrets"]
                    if isinstance(raw.get("ui"), dict):
                        self.data["ui"] = raw["ui"]
                    schemas = raw.get("schemas", raw.get("profiles", {}))  # "profiles" = erste Version
                    if isinstance(schemas, dict):
                        for name, sc in schemas.items():
                            if name in REMOVED_SCHEMA_NAMES:
                                continue
                            self.data["schemas"][name] = normalize_schema(sc)
            except Exception:
                try:
                    self.path.replace(self.path.with_suffix(".json.bak"))
                except Exception:
                    pass

    def get_secret(self, name):
        return secret_decode(self.data.get("secrets", {}).get(name, ""))

    def set_secret(self, name, value):
        """Speichert einen Wert verschlüsselt (Windows-Benutzerkonto). None/leer löscht. False, wenn nicht möglich."""
        if not value:
            self.data.setdefault("secrets", {}).pop(name, None)
            return True
        enc = secret_encode(value)
        if not enc:
            return False
        self.data.setdefault("secrets", {})[name] = enc
        return True

    def _write(self, path):
        tmp = path.with_suffix(".json.tmp")
        tmp.write_text(json.dumps(self.data, ensure_ascii=False, indent=2), encoding="utf-8")
        tmp.replace(path)

    def save(self):
        try:
            self._write(self.path)
            return True
        except Exception:
            try:  # Schreibschutz: auf den Benutzerordner ausweichen
                alt = _appdata_config()
                self._write(alt)
                self.path = alt
                return True
            except Exception:
                return False


# ---------------------------------------------------------------------------
# Geheimnisse (API-Schlüssel): Windows-DPAPI, nur für das aktuelle Benutzerkonto lesbar
# ---------------------------------------------------------------------------
def _dpapi(data, encrypt):
    import ctypes
    from ctypes import wintypes

    class BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    buf = ctypes.create_string_buffer(data, len(data))
    inb = BLOB(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    outb = BLOB()
    crypt32, kernel32 = ctypes.windll.crypt32, ctypes.windll.kernel32
    fn = crypt32.CryptProtectData if encrypt else crypt32.CryptUnprotectData
    if not fn(ctypes.byref(inb), None, None, None, None, 0, ctypes.byref(outb)):
        raise OSError(tr("DPAPI-Fehler"))
    try:
        return ctypes.string_at(outb.pbData, outb.cbData)
    finally:
        kernel32.LocalFree(ctypes.cast(outb.pbData, ctypes.c_void_p))


def wheel_units(e):
    """Mausrad-Ereignis -> Scroll-Einheiten (Windows: Vielfache von 120, macOS: kleine Werte, X11: Button-4/5)."""
    d = getattr(e, "delta", 0)
    if d:
        if sys.platform == "darwin":
            return max(-5, min(5, -int(d)))
        return int(-d / 120) or (-1 if d > 0 else 1)
    return 1 if getattr(e, "num", 0) == 5 else -1


def secret_available():
    return os.name == "nt"


def secret_encode(text):
    if not secret_available() or not text:
        return ""
    try:
        return "dpapi:" + base64.b64encode(_dpapi(text.encode("utf-8"), True)).decode("ascii")
    except Exception:
        return ""


def secret_decode(token):
    if not token or not str(token).startswith("dpapi:") or not secret_available():
        return ""
    try:
        return _dpapi(base64.b64decode(token[6:]), False).decode("utf-8")
    except Exception:
        return ""


# ---------------------------------------------------------------------------
# Datenbank-Anbindung (Airtable-API)
# ---------------------------------------------------------------------------
REC_RE = re.compile(r"^rec[A-Za-z0-9]{14}$")


def parse_airtable_url(text):
    """Liest Base-, Tabellen- und View-ID aus einer Airtable-Adresse."""
    out = {}
    for key, pat in (("base_id", r"\b(app[A-Za-z0-9]{14})\b"), ("table_id", r"\b(tbl[A-Za-z0-9]{14})\b"),
                     ("view_id", r"\b(viw[A-Za-z0-9]{14})\b")):
        mm = re.search(pat, text or "")
        if mm:
            out[key] = mm.group(1)
    return out


def _airtable_error(code, body):
    msg = ""
    try:
        j = json.loads(body)
        e = j.get("error")
        msg = (e.get("message") or e.get("type") or "") if isinstance(e, dict) else str(e or "")
    except Exception:
        msg = (body or "")[:200]
    base = {
        401: tr("Der API-Schlüssel ist ungültig oder abgelaufen. Bitte im Tab 'Datenbank' einen gültigen "
             "Personal Access Token eintragen."),
        403: tr("Keine Berechtigung. Der Token braucht das Recht 'data.records:read' und muss Zugriff auf diese "
             "Base haben (airtable.com/create/tokens)."),
        404: tr("Base oder Tabelle nicht gefunden. Bitte Base ID (app…) und Table ID (tbl…) prüfen."),
        422: tr("Airtable lehnt die Anfrage ab (z. B. unbekannter Feldname oder View)."),
        429: tr("Airtable hat die Anfragen begrenzt (Rate Limit). Bitte später erneut versuchen."),
    }.get(code, tr('Airtable meldet einen Fehler (HTTP {0}).').format(code))
    return base + (tr('\n  Antwort von Airtable: {0}').format(msg) if msg else "")


_SECURITY_BIN = "/usr/bin/security"


def _ssl_ctx():
    """Standard-SSL-Kontext. Auf dem Mac hat Python von python.org oft keine Zertifikate installiert
    ('Install Certificates.command' nicht ausgeführt); dann werden die Wurzelzertifikate des Systems
    (Schlüsselbund) nachgeladen. Nur Standardbibliothek, nur lesend."""
    import ssl
    ctx = ssl.create_default_context()
    if sys.platform == "darwin" and not os.environ.get("SSL_CERT_FILE"):
        try:
            if ctx.cert_store_stats().get("x509_ca", 0) == 0:
                import subprocess
                pem = ""
                for kc in (["/System/Library/Keychains/SystemRootCertificates.keychain"], ["/Library/Keychains/System.keychain"]):
                    r = subprocess.run([_SECURITY_BIN, "find-certificate", "-a", "-p"] + kc, capture_output=True,
                                       text=True, timeout=30)
                    if "BEGIN CERTIFICATE" in r.stdout:
                        pem += r.stdout
                if pem:
                    ctx.load_verify_locations(cadata=pem)
        except Exception:
            pass
    return ctx


def _cert_hint():
    """Zusatzhinweis bei Zertifikatsfehlern (je nach System)."""
    if sys.platform == "darwin":
        return "\n" + tr("Tipp (macOS): Im Ordner 'Programme/Python 3.x' die Datei 'Install Certificates.command' doppelklicken "
                         "und HMA danach neu starten.")
    return "\n" + tr("Mögliche Ursachen: Firmen-Proxy oder Virenschutz, der verschlüsselte Verbindungen untersucht, "
                     "oder eine falsch gehende Systemuhr.")


def airtable_fetch(db, api_key, log=None, timeout=30):
    """Holt alle Datensätze einer Tabelle/eines Views über die Airtable-REST-API (nur Standardbibliothek)."""
    import time
    import urllib.error
    import urllib.parse
    import urllib.request
    api_key = (api_key or "").strip()
    base, table = (db.get("base_id") or "").strip(), (db.get("table_id") or "").strip()
    if not api_key:
        raise HMAError(tr("Es ist kein API-Schlüssel (Personal Access Token) eingetragen. Bitte im Tab 'Datenbank' "
                        "eintragen."))
    if not base or not table:
        raise HMAError(tr("Base ID und Table ID sind erforderlich. Bitte im Tab 'Datenbank' eintragen."))
    url = f"https://api.airtable.com/v0/{urllib.parse.quote(base, safe='')}/{urllib.parse.quote(table, safe='')}"
    params0 = [("fields[]", f.strip()) for f in (db.get("fields") or "").split(",") if f.strip()]
    if (db.get("view_id") or "").strip():
        params0.append(("view", db["view_id"].strip()))
    if db.get("as_text", "1") == "1":  # Verknüpfungen als Text (Primärfeld der Zieltabelle) statt recXXXX
        params0 += [("cellFormat", "string"), ("timeZone", "UTC"), ("userLocale", "de")]
    records, offset, waits = [], None, 0
    while True:
        params = list(params0) + ([("offset", offset)] if offset else [])
        req = urllib.request.Request(url + ("?" + urllib.parse.urlencode(params) if params else ""),
                                     headers={"Authorization": f"Bearer {api_key}", "User-Agent": "HMA"})
        try:
            with urllib.request.urlopen(req, timeout=timeout, context=_ssl_ctx()) as resp:
                data = json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as e:
            try:
                body = e.read().decode("utf-8", errors="replace")
            except Exception:
                body = ""
            if e.code == 429 and waits < 5:
                waits += 1
                if log:
                    log(tr("Airtable-Rate-Limit erreicht – warte 30 Sekunden …"))
                time.sleep(30)
                continue
            raise HMAError(_airtable_error(e.code, body))
        except urllib.error.URLError as e:
            import ssl
            if isinstance(getattr(e, "reason", None), ssl.SSLCertVerificationError):
                raise HMAError(tr("Das Sicherheitszertifikat von Airtable konnte nicht geprüft werden: {0}").format(e.reason) + _cert_hint())
            raise HMAError(tr('Keine Verbindung zu Airtable möglich: {0}\nBitte Internetverbindung, Proxy/Firewall prüfen.').format(getattr(e, 'reason', e)))
        except (OSError, ValueError) as e:
            raise HMAError(tr('Fehler bei der Abfrage von Airtable: {0}').format(e))
        records.extend(data.get("records", []))
        offset = data.get("offset")
        if log:
            log(tr('  {0} Datensätze abgerufen …').format(len(records)))
        if not offset:
            break
        time.sleep(0.22)  # Airtable erlaubt höchstens 5 Anfragen pro Sekunde
    return records


def unquote_items(text):
    """Airtable setzt Werte, die ein Komma enthalten, in Anführungszeichen: '"a (b, c)"' -> 'a (b, c)'; bei mehreren
    Werten in einer Zelle '"a, b", c' -> 'a, b; c'. Alles andere bleibt unverändert."""
    if '"' not in text or not re.fullmatch(r'\s*(?:"(?:[^"]|"")*"|[^",]+)(?:\s*,\s*(?:"(?:[^"]|"")*"|[^",]+))*\s*', text):
        return text
    items = re.findall(r'"((?:[^"]|"")*)"|([^",]+)', text)
    if not any("," in q for q, _p in items):
        return text
    return "; ".join(t for t in (q.replace('""', '"').strip() if q else p.strip() for q, p in items) if t)


def _flat_value(v):
    """Airtable-Wert -> Text bzw. Liste von Texten."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "True" if v else ""
    if isinstance(v, float):
        return str(int(v)) if v == int(v) else str(v)
    if isinstance(v, (int, str)):
        return str(v)
    if isinstance(v, dict):
        for k in ("name", "text", "url", "email", "label", "value", "error"):
            if k in v and isinstance(v[k], (str, int, float)):
                return str(v[k])
        return json.dumps(v, ensure_ascii=False)
    if isinstance(v, list):
        out = []
        for x in v:
            fx = _flat_value(x)
            out.extend(fx if isinstance(fx, list) else [fx])
        return out
    return str(v)


def records_to_table(records, db, schema):
    """Airtable-Datensätze -> (headers, rows, info) im gleichen Format wie load_table."""
    if not records:
        raise HMAError(tr("Die Abfrage hat keine Datensätze geliefert. Bitte Base, Tabelle und View prüfen."))
    cols = [f.strip() for f in (db.get("fields") or "").split(",") if f.strip()]
    if not cols:
        for r in records:
            for k in (r.get("fields") or {}):
                if k not in cols:
                    cols.append(k)
    absent = []
    if not (db.get("fields") or "").strip():
        # Airtable liefert Felder, die in KEINEM Datensatz einen Wert haben, gar nicht mit. Zugeordnete Spalten, die
        # deshalb fehlen, werden als leere Spalten ergänzt (sonst gäbe es einen Zuordnungsfehler, obwohl das Feld existiert).
        for _k, c in used_columns(schema):
            if c not in cols and c not in absent:
                absent.append(c)
        cols = cols + absent
    flat = [{c: _flat_value((r.get("fields") or {}).get(c, "")) for c in cols} for r in records]
    m, st = schema["mapping"], schema["settings"]
    resolve = (db.get("resolve_col") or "").strip()
    if resolve:
        label_cols = [resolve]
    elif st.get("ref_key_col"):
        label_cols = [st["ref_key_col"]]
    else:
        label_cols = [m[k] for k in ("id1", "id2", "id3", "id4") if m.get(k)]
    label_cols = [c for c in label_cols if c in cols]
    has_rec = any(isinstance(v, list) and any(REC_RE.match(x) for x in v) for row in flat for v in row.values())
    n_ok = n_open = 0
    labels = {}
    if has_rec and label_cols:
        for r, row in zip(records, flat):
            parts = [", ".join(v) if isinstance(v, list) else v for v in (row[c] for c in label_cols)]
            labels[r.get("id", "")] = "_".join(p for p in parts if p)
    rows = []
    for i, row in enumerate(flat):
        vals = []
        for c in cols:
            v = row[c]
            if isinstance(v, list):
                items = []
                for x in v:
                    if REC_RE.match(x):
                        if x in labels and labels[x]:
                            items.append(labels[x])
                            n_ok += 1
                        else:
                            items.append(x)
                            n_open += 1
                    else:
                        items.append(x)
                v = ", ".join(items)
            vals.append(unquote_items(v))
        rows.append((i + 2, vals))
    info = tr('Airtable: {0} Datensätze').format(len(records))
    if absent:
        info += (tr("; ohne Werte in Airtable (als leere Spalte ergänzt): ") + ", ".join(absent))
    if has_rec:
        if label_cols:
            info += tr(', Verknüpfungen: {0} aufgelöst').format(n_ok)
            if n_open:
                info += tr(', {0} nicht auflösbar (Verweis in andere Tabelle)').format(n_open)
        else:
            info += (tr(" – Achtung: Verknüpfte Datensätze (recXXXX) konnten nicht aufgelöst werden. "
                     "Bitte Spalten zuordnen (ID) bzw. unter 'Datenbank' eine Auflösungs-Spalte wählen."))
    return cols, rows, info


def example_values(headers, rows, col, limit=40, lead=tr("Bsp.: "), etc="..., etc."):
    """Beispielwerte einer Spalte: verschiedene, nicht leere Werte der Reihe nach, so viele wie in 'limit' Zeichen
    passen; gibt es weitere, folgt 'etc'. Leer, wenn die Spalte fehlt oder keine Werte hat."""
    if col not in headers:
        return ""
    i = headers.index(col)
    out, used, seen, more = [], 0, set(), False
    for _line, vals in rows:
        v = (vals[i] if i < len(vals) else "").strip()
        if not v or v in seen:
            continue
        seen.add(v)
        add = len(v) + (2 if out else 0)
        if used + add > limit:
            if not out:
                out.append(v[:limit - 1] + "…")
            more = True
            break
        out.append(v)
        used += add
    if not out:
        return ""
    return lead + ", ".join(out + ([etc] if more else []))


# ---------------------------------------------------------------------------
# Harris Matrix Composer: offenes Fenster erkennen, schließen, an alter Position neu öffnen (nur Windows)
# ---------------------------------------------------------------------------
HMC_TITLE = "Harris Matrix Composer"


def _top_windows():
    """Alle sichtbaren Top-Level-Fenster als Liste (hwnd, titel, pid)."""
    import ctypes
    from ctypes import wintypes
    u = ctypes.windll.user32
    out = []
    proto = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    def cb(hwnd, _):
        if u.IsWindowVisible(hwnd):
            n = u.GetWindowTextLengthW(hwnd)
            if n:
                buf = ctypes.create_unicode_buffer(n + 1)
                u.GetWindowTextW(hwnd, buf, n + 1)
                pid = wintypes.DWORD()
                u.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                out.append((hwnd, buf.value, pid.value))
        return True

    u.EnumWindows(proto(cb), 0)
    return out


def hmc_find_window(filename):
    """Fenster von HMC, in dem genau diese Datei geöffnet ist (Titel: 'Harris Matrix Composer - <Datei>')."""
    if os.name != "nt":
        return None
    try:
        for hwnd, title, _pid in _top_windows():
            if title.startswith(HMC_TITLE) and filename.lower() in title.lower():
                return hwnd
    except Exception:
        pass
    return None


def _placement_struct():
    import ctypes
    from ctypes import wintypes

    class POINT(ctypes.Structure):
        _fields_ = [("x", wintypes.LONG), ("y", wintypes.LONG)]

    class RECT(ctypes.Structure):
        _fields_ = [("left", wintypes.LONG), ("top", wintypes.LONG), ("right", wintypes.LONG),
                    ("bottom", wintypes.LONG)]

    class WP(ctypes.Structure):
        _fields_ = [("length", wintypes.UINT), ("flags", wintypes.UINT), ("showCmd", wintypes.UINT),
                    ("ptMinPosition", POINT), ("ptMaxPosition", POINT), ("rcNormalPosition", RECT)]

    return WP


def hmc_get_state(hwnd):
    """Merkt Größe und Position des Fensters, wie sie gerade sichtbar sind (auch an Bildschirmkanten
    angedockt/gesnappt), sowie den Maximiert-Zustand. Gibt (rect, maximiert, placement) zurück."""
    import ctypes
    from ctypes import wintypes
    u = ctypes.windll.user32
    wp = _placement_struct()()
    wp.length = ctypes.sizeof(wp)
    if not u.GetWindowPlacement(hwnd, ctypes.byref(wp)):
        return None
    rc = wintypes.RECT()
    u.GetWindowRect(hwnd, ctypes.byref(rc))
    return (rc.left, rc.top, rc.right - rc.left, rc.bottom - rc.top), wp.showCmd == 3, wp


def hmc_set_state(hwnd, state):
    import ctypes
    if not state:
        return False
    rect, maximized, wp = state
    u = ctypes.windll.user32
    if maximized:
        return bool(u.SetWindowPlacement(hwnd, ctypes.byref(wp)))
    x, y, w, h = rect
    # SWP_NOZORDER | SWP_NOACTIVATE: tatsächliche Position/Größe, daher auch bei gesnappten Fenstern korrekt
    return bool(u.SetWindowPos(hwnd, 0, x, y, w, h, 0x0004 | 0x0010))


def _press(vk):
    import ctypes
    u = ctypes.windll.user32
    u.keybd_event(vk, 0, 0, 0)
    u.keybd_event(vk, 0, 2, 0)


def hmc_close(hwnd, timeout=20.0):
    """Schließt das HMC-Fenster ohne zu speichern. HMC fragt je nach Zustand nacheinander
    'Save changes to ...?' (Yes / No / Cancel, Standard Yes) und 'Quit Harris Matrix Composer?' (Yes / No,
    Standard No). In beiden Dialogen führt Tab + Enter zur gewünschten Antwort: 'No' (nicht speichern) bzw.
    'Yes' (beenden). Gibt True zurück, wenn das Fenster danach weg ist."""
    import ctypes
    import time
    u = ctypes.windll.user32
    pid = None
    for h, title, p in _top_windows():
        if h == hwnd:
            pid = p
    u.PostMessageW(hwnd, 0x0010, 0, 0)  # WM_CLOSE
    t0, handled = time.time(), set()
    while time.time() - t0 < timeout:
        time.sleep(0.3)
        if not u.IsWindow(hwnd):
            return True
        for h, title, p in _top_windows():
            if h != hwnd and p == pid and title.strip() == HMC_TITLE and h not in handled and len(handled) < 3:
                handled.add(h)
                u.SetForegroundWindow(h)
                time.sleep(0.4)
                _press(0x09)  # Tab
                time.sleep(0.15)
                _press(0x0D)  # Eingabe
                break
    return not u.IsWindow(hwnd)


# ---------------------------------------------------------------------------
# Tabellen einlesen (CSV / TXT / XLSX)
# ---------------------------------------------------------------------------
def _decode(raw: bytes, encoding: str) -> str:
    if encoding == "auto":
        if raw.startswith(b"\xff\xfe") or raw.startswith(b"\xfe\xff"):
            return raw.decode("utf-16")
        try:
            return raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            return raw.decode("cp1252", errors="replace")
    return raw.decode(encoding, errors="replace")


def _detect_delimiter(text: str) -> str:
    first = text.split("\n", 1)[0]
    counts = {",": first.count(","), ";": first.count(";"), "\t": first.count("\t"), "|": first.count("|")}
    best = max(counts, key=counts.get)
    return best if counts[best] > 0 else ","


def _unique_headers(headers):
    seen = Counter()
    out = []
    for h in headers:
        seen[h] += 1
        out.append(h if seen[h] == 1 else f"{h} [{seen[h]}]")
    return out


_NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def xlsx_sheet_names(path):
    with zipfile.ZipFile(path) as zf:
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        return [s.get("name") for s in wb.iter(_NS_MAIN + "sheet")]


def _xlsx_read(path, sheet):
    with zipfile.ZipFile(path) as zf:
        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        targets = {r.get("Id"): r.get("Target") for r in rels}
        sheets = [(s.get("name"), s.get(_NS_REL + "id")) for s in wb.iter(_NS_MAIN + "sheet")]
        if not sheets:
            raise HMAError(tr("Die Excel-Datei enthält keine Tabellenblätter."))
        rid = next((r for n, r in sheets if n == sheet), sheets[0][1])
        target = targets[rid].lstrip("/")
        sheet_path = target if target.startswith("xl/") else "xl/" + target
        shared = []
        if "xl/sharedStrings.xml" in zf.namelist():
            for si in ET.fromstring(zf.read("xl/sharedStrings.xml")).iter(_NS_MAIN + "si"):
                shared.append("".join(t.text or "" for t in si.iter(_NS_MAIN + "t")))
        root = ET.fromstring(zf.read(sheet_path))
        datexf, date1904 = set(), False
        try:
            pr = wb.find(_NS_MAIN + "workbookPr")
            date1904 = pr is not None and pr.get("date1904") in ("1", "true")
            if "xl/styles.xml" in zf.namelist():
                st = ET.fromstring(zf.read("xl/styles.xml"))
                codes = {int(n.get("numFmtId")): n.get("formatCode", "") for n in st.iter(_NS_MAIN + "numFmt")}
                cx = st.find(_NS_MAIN + "cellXfs")
                for i, xf in enumerate(cx.findall(_NS_MAIN + "xf") if cx is not None else []):
                    fid = int(xf.get("numFmtId", "0"))
                    if fid in _BUILTIN_DATE_FMT or (fid in codes and _is_date_fmt(codes[fid])):
                        datexf.add(i)
        except (ET.ParseError, ValueError, KeyError):
            datexf = set()

    def col_index(ref):
        letters = re.match(r"[A-Z]+", ref).group(0)
        n = 0
        for ch in letters:
            n = n * 26 + (ord(ch) - 64)
        return n - 1

    table = []
    for row in root.iter(_NS_MAIN + "row"):
        vals = {}
        for c in row.findall(_NS_MAIN + "c"):
            t = c.get("t")
            v = c.find(_NS_MAIN + "v")
            if t == "inlineStr":
                txt = "".join(x.text or "" for x in c.iter(_NS_MAIN + "t"))
            elif v is None or v.text is None:
                txt = ""
            elif t == "s":
                txt = shared[int(v.text)]
            elif t in ("str", "e", "d"):
                txt = v.text
            elif t == "b":
                txt = "TRUE" if v.text == "1" else "FALSE"
            else:
                try:
                    f = float(v.text)
                    if c.get("s", "").isdigit() and int(c.get("s")) in datexf:
                        txt = _excel_date(f, date1904)
                    else:
                        txt = str(int(f)) if f.is_integer() else format(f, ".15g")
                except ValueError:
                    txt = v.text
            vals[col_index(c.get("r"))] = txt
        width = (max(vals) + 1) if vals else 0
        table.append((int(row.get("r", len(table) + 1)), [vals.get(i, "") for i in range(width)]))
    return table


# ---------------------------------------------------------------------------
# Datenbank-Server (nur lesend, nur Standardbibliothek): PostgreSQL, MySQL/MariaDB, FileMaker, Google Sheets
# ---------------------------------------------------------------------------
DB_PROVIDERS = [("airtable", "Airtable"), ("postgres", "PostgreSQL"), ("mysql", "MySQL / MariaDB"),
                ("filemaker", "FileMaker (Data API)"), ("gsheets", "Google Sheets")]
DB_PROVIDER_NAME = dict(DB_PROVIDERS)
DB_DEFAULT_PORT = {"postgres": "5432", "mysql": "3306"}


def _net_error(e, what, host, port):
    import socket
    import ssl
    if isinstance(e, socket.timeout) or isinstance(e, TimeoutError):
        return HMAError(tr('Zeitüberschreitung bei der Verbindung zu {0} ({1}:{2}). Server nicht erreichbar, Adresse/Port oder '
                           'Firewall/VPN prüfen.').format(what, host, port))
    if isinstance(e, socket.gaierror):
        return HMAError(tr("Der Servername '{0}' wurde nicht gefunden. Bitte Adresse prüfen (und ggf. VPN/Netzwerk).").format(host))
    if isinstance(e, ConnectionRefusedError):
        return HMAError(tr('{0} auf {1}:{2} lehnt die Verbindung ab. Läuft der Server, stimmen Adresse und Port, und erlaubt er '
                           'Verbindungen von diesem Computer?').format(what, host, port))
    if isinstance(e, ssl.SSLError):
        return HMAError(tr('Die verschlüsselte Verbindung (SSL/TLS) zu {0} ist fehlgeschlagen: {1}').format(what, e))
    return HMAError(tr('Verbindung zu {0} ({1}:{2}) fehlgeschlagen: {3}').format(what, host, port, e))


def _db_port(db, prov):
    p = (db.get("port") or "").strip() or DB_DEFAULT_PORT.get(prov, "")
    if not p.isdigit() or not 0 < int(p) < 65536:
        raise HMAError(tr("Ungültiger Port: '{0}'.").format(p))
    return int(p)


# --- PostgreSQL ---
def _pg_array(s):
    """PostgreSQL-Array-Literal '{a,"b c",NULL}' -> 'a, b c' (leer bei NULL-Elementen)."""
    if not (s.startswith("{") and s.endswith("}")):
        return s
    items, cur, q, esc, depth, was_q = [], [], False, False, 0, False
    for ch in s[1:-1]:
        if esc:
            cur.append(ch)
            esc = False
        elif ch == "\\" and q:
            esc = True
        elif ch == '"':
            q = not q
            was_q = True
        elif not q and ch == "{":
            depth += 1
            cur.append(ch)
        elif not q and ch == "}":
            depth -= 1
            cur.append(ch)
        elif ch == "," and not q and depth == 0:
            items.append(("".join(cur), was_q))
            cur, was_q = [], False
        else:
            cur.append(ch)
    if cur or was_q or items:
        items.append(("".join(cur), was_q))
    return ", ".join("" if (t == "NULL" and not w) else t for t, w in items)


_PG_ARRAY_OIDS = {1000, 1001, 1005, 1006, 1007, 1009, 1014, 1015, 1016, 1021, 1022, 1115, 1182, 1183, 1231, 1270}
_PG_FLOAT_OIDS = {700, 701, 1700}


class _SslFallback(Exception):
    """Interner Hinweis: Verschlüsselung ließ sich nicht aushandeln; bei 'bevorzugt' ohne SSL weitermachen."""


def _guard_query(name):
    """Wandelt Verbindungsabbrüche und Protokollfehler beim Abfragen in verständliche Meldungen um."""
    import functools
    import struct as _st

    def deco(fn):
        @functools.wraps(fn)
        def wrapper(self, *a, **k):
            try:
                return fn(self, *a, **k)
            except HMAError:
                raise
            except OSError as e:
                raise _net_error(e, name, getattr(self, "host", "?"), getattr(self, "port", "?"))
            except (EOFError, ValueError, IndexError, _st.error) as e:
                raise HMAError(tr('Die Verbindung zu {0} wurde unterbrochen oder lieferte eine unerwartete Antwort ({1}).').format(name, e))
        return wrapper
    return deco


class PgConnection:
    """Minimaler PostgreSQL-Client (Protokoll 3.0, Simple Query). Nur lesender Zugriff."""

    def __init__(self, host, port, user, password, database, sslmode="prefer", timeout=20):
        import socket
        self.sock = None
        self.timeout = timeout
        self.host, self.port = host, port
        if sslmode not in ("disable", "prefer", "require", "verify-full"):
            sslmode = "prefer"
        for mode in (["prefer", "disable"] if sslmode == "prefer" else [sslmode]):
            try:
                self.sock = socket.create_connection((host, port), timeout=timeout)
            except OSError as e:
                raise _net_error(e, "PostgreSQL", host, port)
            try:
                self._negotiate_ssl(mode)
                self._startup(user, password, database)
                return
            except _SslFallback:  # "bevorzugt": TLS-Aushandlung scheiterte -> wie libpq ohne Verschlüsselung erneut versuchen
                self.close()
            except HMAError:
                self.close()
                raise
            except OSError as e:
                self.close()
                raise _net_error(e, "PostgreSQL", host, port)
            except (EOFError, ValueError, IndexError) as e:
                self.close()
                raise HMAError(tr('Unerwartete Antwort des Servers ({0}). Ist das wirklich ein PostgreSQL-Server?').format(e))

    # -- Grundfunktionen --
    def _recv(self, n):
        buf = bytearray()
        while len(buf) < n:
            chunk = self.sock.recv(n - len(buf))
            if not chunk:
                raise EOFError(tr("Verbindung vom Server beendet"))
            buf += chunk
        return bytes(buf)

    def _read_msg(self):
        import struct
        t = self._recv(1)
        ln = struct.unpack(">I", self._recv(4))[0]
        return t, self._recv(ln - 4) if ln > 4 else b""

    def _send(self, t, payload=b""):
        import struct
        self.sock.sendall(t + struct.pack(">I", len(payload) + 4) + payload)

    def _negotiate_ssl(self, mode):
        import ssl
        import struct
        if mode == "disable":
            return
        self.sock.sendall(struct.pack(">II", 8, 80877103))
        ans = self._recv(1)
        if ans == b"S":
            if mode == "verify-full":
                ctx = _ssl_ctx()
            else:
                ctx = ssl.create_default_context()
                ctx.check_hostname = False
                ctx.verify_mode = ssl.CERT_NONE
            try:
                self.sock = ctx.wrap_socket(self.sock, server_hostname=self.host)
            except ssl.SSLError as e:
                if mode == "prefer":
                    raise _SslFallback()
                raise _net_error(e, "PostgreSQL", self.host, self.port)
        elif mode in ("require", "verify-full"):
            raise HMAError(tr("Der Server unterstützt keine verschlüsselte Verbindung (SSL), die Einstellung verlangt "
                           "sie aber. Verschlüsselung auf 'bevorzugt' oder 'aus' stellen."))
        elif ans != b"N":
            raise HMAError(tr("Unerwartete Antwort des Servers. Ist das wirklich ein PostgreSQL-Server?"))

    @staticmethod
    def _err(payload):
        f = {}
        for part in payload.split(b"\0"):
            if part:
                f[chr(part[0])] = part[1:].decode("utf-8", errors="replace")
        return f

    def _raise_server_error(self, payload):
        f = self._err(payload)
        code, msg = f.get("C", ""), f.get("M", tr("Unbekannter Fehler"))
        hint = ""
        if code in ("28P01", "28000"):
            hint = tr("\nBenutzername oder Passwort stimmen nicht (oder der Server erlaubt diesen Zugang nicht, pg_hba.conf).")
        elif code == "3D000":
            hint = tr("\nDie angegebene Datenbank existiert nicht.")
        elif code == "42501":
            hint = tr("\nDem Benutzer fehlt die Leseberechtigung für diese Tabelle.")
        elif code == "42P01":
            hint = tr("\nDie Tabelle/View wurde nicht gefunden.")
        raise HMAError(f"PostgreSQL: {msg}{hint}")

    def _startup(self, user, password, database):
        import base64
        import hashlib
        import hmac
        import os
        import struct
        params = b"".join(k.encode() + b"\0" + v.encode("utf-8") + b"\0" for k, v in
                          (("user", user), ("database", database or user), ("client_encoding", "UTF8"),
                           ("application_name", "HMA")))
        body = struct.pack(">I", 196608) + params + b"\0"
        self.sock.sendall(struct.pack(">I", len(body) + 4) + body)
        scram = None
        while True:
            t, p = self._read_msg()
            if t == b"E":
                self._raise_server_error(p)
            elif t == b"R":
                code = struct.unpack(">I", p[:4])[0]
                if code == 0:
                    continue
                if code == 3:
                    self._send(b"p", password.encode("utf-8") + b"\0")
                elif code == 5:
                    inner = hashlib.md5(password.encode("utf-8") + user.encode("utf-8")).hexdigest()
                    self._send(b"p", b"md5" + hashlib.md5(inner.encode() + p[4:8]).hexdigest().encode() + b"\0")
                elif code == 10:
                    if b"SCRAM-SHA-256\0" not in p[4:] and b"SCRAM-SHA-256" not in p[4:]:
                        raise HMAError(tr("Der Server verlangt ein Anmeldeverfahren (SCRAM-SHA-256-PLUS), das HMA nicht kann."))
                    import unicodedata
                    pw = unicodedata.normalize("NFKC", password).encode("utf-8")
                    nonce = base64.b64encode(os.urandom(18)).decode()
                    bare = f"n=,r={nonce}"
                    first = ("n,," + bare).encode()
                    self._send(b"p", b"SCRAM-SHA-256\0" + struct.pack(">I", len(first)) + first)
                    scram = {"pw": pw, "nonce": nonce, "bare": bare}
                elif code == 11 and scram:
                    srv = p[4:].decode()
                    kv = dict(x.split("=", 1) for x in srv.split(","))
                    if not kv["r"].startswith(scram["nonce"]):
                        raise HMAError(tr("Ungültige Antwort des Servers bei der Anmeldung."))
                    salted = hashlib.pbkdf2_hmac("sha256", scram["pw"], base64.b64decode(kv["s"]), int(kv["i"]))
                    ck = hmac.new(salted, b"Client Key", "sha256").digest()
                    final0 = f"c=biws,r={kv['r']}"
                    auth = f"{scram['bare']},{srv},{final0}".encode()
                    sig = hmac.new(hashlib.sha256(ck).digest(), auth, "sha256").digest()
                    proof = base64.b64encode(bytes(a ^ b for a, b in zip(ck, sig))).decode()
                    scram["server_sig"] = hmac.new(hmac.new(salted, b"Server Key", "sha256").digest(), auth,
                                                   "sha256").digest()
                    self._send(b"p", f"{final0},p={proof}".encode())
                elif code == 12 and scram:
                    v = dict(x.split("=", 1) for x in p[4:].decode().split(",")).get("v", "")
                    if base64.b64decode(v) != scram["server_sig"]:
                        raise HMAError(tr("Der Server konnte sich bei der Anmeldung nicht ausweisen (SCRAM-Prüfung)."))
                else:
                    raise HMAError(tr('Der Server verlangt ein Anmeldeverfahren, das HMA nicht unterstützt (Code {0}; z. B. '
                                      'Kerberos/SSPI). Bitte einen Benutzer mit Passwort verwenden.').format(code))
            elif t == b"Z":
                return

    @_guard_query("PostgreSQL")
    def query(self, sql):
        """Führt EINE Abfrage innerhalb einer READ-ONLY-Transaktion aus. Gibt (Spalten, Zeilen) zurück."""
        import struct
        self.sock.sendall(self._msg(b"Q", b"BEGIN READ ONLY\0"))
        self._drain()
        try:
            self._send(b"Q", sql.encode("utf-8") + b"\0")
            cols, oids, rows = [], [], []
            err = None
            while True:
                t, p = self._read_msg()
                if t == b"T":
                    n = struct.unpack(">H", p[:2])[0]
                    off, cols, oids = 2, [], []
                    for _ in range(n):
                        end = p.index(b"\0", off)
                        cols.append(p[off:end].decode("utf-8", errors="replace"))
                        oids.append(struct.unpack(">I", p[end + 7:end + 11])[0])
                        off = end + 19
                elif t == b"D":
                    n = struct.unpack(">H", p[:2])[0]
                    off, vals = 2, []
                    for i in range(n):
                        ln = struct.unpack(">i", p[off:off + 4])[0]
                        off += 4
                        if ln < 0:
                            vals.append("")
                            continue
                        raw = p[off:off + ln].decode("utf-8", errors="replace")
                        off += ln
                        oid = oids[i] if i < len(oids) else 0
                        if oid == 16:
                            raw = "TRUE" if raw == "t" else "FALSE"
                        elif oid in _PG_ARRAY_OIDS:
                            raw = _pg_array(raw)
                        elif oid in _PG_FLOAT_OIDS:
                            try:
                                from decimal import Decimal
                                raw = format(Decimal(raw).normalize(), "f") if raw[-1:].isdigit() else raw
                            except Exception:
                                pass
                        vals.append(raw)
                    rows.append(vals)
                elif t == b"E":
                    err = p
                elif t == b"Z":
                    break
            if err:
                self._raise_server_error(err)
            return cols, rows
        finally:
            try:
                self.sock.sendall(self._msg(b"Q", b"ROLLBACK\0"))
                self._drain()
            except Exception:
                pass

    @staticmethod
    def _msg(t, payload):
        import struct
        return t + struct.pack(">I", len(payload) + 4) + payload

    def _drain(self):
        while True:
            t, p = self._read_msg()
            if t == b"E":
                self._raise_server_error(p)
            if t == b"Z":
                return

    def close(self):
        try:
            if self.sock:
                try:
                    self._send(b"X")
                except Exception:
                    pass
                self.sock.close()
        finally:
            self.sock = None


def _pg_ident(name):
    return '"' + name.replace('"', '""') + '"'


def _pg_connect(db, password):
    host = (db.get("host") or "").strip()
    user = (db.get("user") or "").strip()
    if not host or not user:
        raise HMAError(tr("Bitte Server und Benutzer eintragen (Tab 'Datenbank')."))
    return PgConnection(host, _db_port(db, "postgres"), user, password or "", (db.get("dbname") or "").strip(),
                        (db.get("sslmode") or "prefer").strip())


def pg_list_tables(db, password):
    conn = _pg_connect(db, password)
    try:
        _c, rows = conn.query(
            "SELECT table_schema, table_name FROM information_schema.tables "
            "WHERE table_schema NOT IN ('pg_catalog','information_schema') AND table_schema NOT LIKE 'pg\\_toast%' "
            "UNION SELECT schemaname, matviewname FROM pg_matviews ORDER BY 1, 2")
    finally:
        conn.close()
    return [(a if a != "public" else "") + ("." if a != "public" else "") + b for a, b in rows]


def pg_read_table(db, password, log=None):
    table = (db.get("table") or "").strip()
    if not table:
        raise HMAError(tr("Bitte eine Tabelle oder View wählen (Tab 'Datenbank', Knopf 'Tabellen laden')."))
    if "." in table:
        sch, name = table.split(".", 1)
        ref = _pg_ident(sch) + "." + _pg_ident(name)
    else:
        ref = _pg_ident(table)
    conn = _pg_connect(db, password)
    try:
        if log:
            log(tr('PostgreSQL: lese {0} …').format(table))
        cols, rows = conn.query("SELECT * FROM " + ref)
    finally:
        conn.close()
    return _server_table(cols, rows, tr('PostgreSQL, Tabelle {0}').format(table))


def _server_table(cols, rows, info):
    headers = _unique_headers([str(c).strip() for c in cols])
    out = [(i, (list(r) + [""] * len(headers))[:len(headers)]) for i, r in enumerate(rows, start=2)
           if any(str(x).strip() for x in r)]
    if not out:
        raise HMAError(tr("Die Abfrage hat keine Datensätze geliefert (leere Tabelle?)."))
    return headers, out, info


# --- MySQL / MariaDB ---
class MySqlConnection:
    """Minimaler MySQL/MariaDB-Client (Textprotokoll). Nur lesender Zugriff (START TRANSACTION READ ONLY)."""
    CAP_LONG_PASSWORD, CAP_CONNECT_WITH_DB, CAP_PROTOCOL_41 = 0x1, 0x8, 0x200
    CAP_SSL, CAP_SECURE_CONNECTION, CAP_PLUGIN_AUTH = 0x800, 0x8000, 0x80000
    CAP_PLUGIN_AUTH_LENENC = 0x200000

    def __init__(self, host, port, user, password, database, sslmode="prefer", timeout=20):
        import socket
        self.sock, self.seq, self.host, self.port = None, 0, host, port
        sslmode = sslmode if sslmode in ("disable", "prefer", "require") else "prefer"
        for mode in (["prefer", "disable"] if sslmode == "prefer" else [sslmode]):
            try:
                self.sock = socket.create_connection((host, port), timeout=timeout)
            except OSError as e:
                raise _net_error(e, "MySQL/MariaDB", host, port)
            try:
                self._handshake(user, password, database, mode)
                return
            except _SslFallback:
                self.close()
            except HMAError:
                self.close()
                raise
            except OSError as e:
                self.close()
                raise _net_error(e, "MySQL/MariaDB", host, port)
            except (EOFError, ValueError, IndexError) as e:
                self.close()
                raise HMAError(tr('Unerwartete Antwort des Servers ({0}). Ist das wirklich ein MySQL/MariaDB-Server?').format(e))

    def _recv(self, n):
        buf = bytearray()
        while len(buf) < n:
            c = self.sock.recv(n - len(buf))
            if not c:
                raise EOFError(tr("Verbindung vom Server beendet"))
            buf += c
        return bytes(buf)

    def _read_packet(self):
        out = b""
        while True:
            h = self._recv(4)
            ln = h[0] | (h[1] << 8) | (h[2] << 16)
            self.seq = (h[3] + 1) & 0xFF
            out += self._recv(ln)
            if ln < 0xFFFFFF:
                return out

    def _send_packet(self, payload):
        while True:
            chunk, payload = payload[:0xFFFFFF], payload[0xFFFFFF:]
            n = len(chunk)
            self.sock.sendall(bytes((n & 0xFF, (n >> 8) & 0xFF, (n >> 16) & 0xFF, self.seq)) + chunk)
            self.seq = (self.seq + 1) & 0xFF
            if n < 0xFFFFFF:
                return

    @staticmethod
    def _lenenc(b, off):
        c = b[off]
        if c < 0xFB:
            return c, off + 1
        if c == 0xFC:
            return int.from_bytes(b[off + 1:off + 3], "little"), off + 3
        if c == 0xFD:
            return int.from_bytes(b[off + 1:off + 4], "little"), off + 4
        if c == 0xFE:
            return int.from_bytes(b[off + 1:off + 9], "little"), off + 9
        return None, off + 1  # 0xFB = NULL

    @staticmethod
    def _raise_err(p):
        code = int.from_bytes(p[1:3], "little")
        msg = p[9:].decode("utf-8", errors="replace") if p[3:4] == b"#" else p[3:].decode("utf-8", errors="replace")
        hint = ""
        if code in (1045, 1044):
            hint = tr("\nBenutzername oder Passwort stimmen nicht (oder der Benutzer darf sich von diesem Computer nicht anmelden).")
        elif code == 1049:
            hint = tr("\nDie angegebene Datenbank existiert nicht.")
        elif code in (1142, 1143):
            hint = tr("\nDem Benutzer fehlt die Leseberechtigung für diese Tabelle.")
        elif code == 1146:
            hint = tr("\nDie Tabelle/View wurde nicht gefunden.")
        raise HMAError(tr('MySQL/MariaDB: {0}{1}').format(msg, hint))

    @staticmethod
    def _scramble(plugin, pw, salt):
        import hashlib
        if not pw:
            return b""
        pw = pw.encode("utf-8")
        if plugin == "mysql_native_password":
            s1 = hashlib.sha1(pw).digest()
            s3 = hashlib.sha1(salt[:20] + hashlib.sha1(s1).digest()).digest()
            return bytes(a ^ b for a, b in zip(s1, s3))
        if plugin == "caching_sha2_password":
            s1 = hashlib.sha256(pw).digest()
            s3 = hashlib.sha256(hashlib.sha256(s1).digest() + salt[:20]).digest()
            return bytes(a ^ b for a, b in zip(s1, s3))
        raise HMAError(tr("Der Server verlangt das Anmeldeverfahren '{0}', das HMA nicht unterstützt. Bitte einen Benutzer mit "
                          "'mysql_native_password' oder 'caching_sha2_password' verwenden.").format(plugin))

    def _handshake(self, user, password, database, sslmode):
        import ssl
        import struct
        p = self._read_packet()
        if p[0] == 0xFF:
            self._raise_err(p)
        if p[0] != 10:
            raise HMAError(tr("Unerwartete Antwort des Servers. Ist das wirklich ein MySQL/MariaDB-Server?"))
        off = p.index(b"\0", 1) + 1
        off += 4
        salt = p[off:off + 8]
        off += 9
        caps = struct.unpack_from("<H", p, off)[0]
        off += 5
        caps |= struct.unpack_from("<H", p, off)[0] << 16
        off += 2
        auth_len = p[off]
        off += 11
        salt += p[off:off + max(13, auth_len - 8) - 1]
        off += max(13, auth_len - 8)
        plugin = p[off:].split(b"\0")[0].decode("ascii", errors="ignore") or "mysql_native_password"
        cf = (self.CAP_LONG_PASSWORD | self.CAP_PROTOCOL_41 | self.CAP_SECURE_CONNECTION | self.CAP_PLUGIN_AUTH
              | self.CAP_PLUGIN_AUTH_LENENC | (self.CAP_CONNECT_WITH_DB if database else 0))
        tls = False
        if sslmode != "disable" and caps & self.CAP_SSL:
            cf |= self.CAP_SSL
            self._send_packet(struct.pack("<IIB", cf, 1 << 24, 45) + b"\0" * 23)
            ctx = ssl.create_default_context()
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE
            try:
                self.sock = ctx.wrap_socket(self.sock, server_hostname=self.host)
            except ssl.SSLError as e:
                if sslmode == "prefer":
                    raise _SslFallback()
                raise _net_error(e, "MySQL/MariaDB", self.host, self.port)
            tls = True
        elif sslmode == "require":
            raise HMAError(tr("Der Server bietet keine verschlüsselte Verbindung (SSL) an, die Einstellung verlangt sie "
                           "aber. Verschlüsselung auf 'bevorzugt' oder 'aus' stellen."))
        tok = self._scramble(plugin, password, salt)
        resp = (struct.pack("<IIB", cf, 1 << 24, 45) + b"\0" * 23 + user.encode("utf-8") + b"\0"
                + bytes([len(tok)]) + tok + ((database or "").encode("utf-8") + b"\0" if database else b"")
                + plugin.encode() + b"\0")
        self._send_packet(resp)
        while True:
            p = self._read_packet()
            if p[0] == 0x00:
                return
            if p[0] == 0xFF:
                self._raise_err(p)
            if p[0] == 0xFE:  # Wechsel des Anmeldeverfahrens
                plugin = p[1:].split(b"\0")[0].decode("ascii", errors="ignore")
                salt = p[1 + len(plugin) + 1:].rstrip(b"\0")
                self._send_packet(self._scramble(plugin, password, salt))
            elif p[0] == 0x01:  # AuthMoreData (caching_sha2_password)
                if p[1:2] == b"\x03":
                    continue  # schnelle Anmeldung ok, es folgt OK-Paket
                if p[1:2] == b"\x04":
                    if not tls:
                        raise HMAError(tr("Der Server verlangt für diese Anmeldung eine verschlüsselte Verbindung "
                                       "(caching_sha2_password), sie ist aber nicht möglich. SSL am Server aktivieren "
                                       "oder einen Benutzer mit 'mysql_native_password' verwenden."))
                    self._send_packet(password.encode("utf-8") + b"\0")
                else:
                    raise HMAError(tr("Unerwartete Antwort bei der Anmeldung."))
            else:
                raise HMAError(tr("Unerwartete Antwort bei der Anmeldung."))

    def _cmd(self, sql):
        self.seq = 0
        self._send_packet(b"\x03" + sql.encode("utf-8"))

    def _exec(self, sql):
        """Befehl ohne Ergebnismenge (BEGIN, ROLLBACK …)."""
        self._cmd(sql)
        p = self._read_packet()
        if p[0] == 0xFF:
            self._raise_err(p)

    @_guard_query("MySQL/MariaDB")
    def query(self, sql):
        self._exec("START TRANSACTION READ ONLY")
        try:
            self._cmd(sql)
            p = self._read_packet()
            if p[0] == 0xFF:
                self._raise_err(p)
            if p[0] == 0x00:
                return [], []
            ncol, _o = self._lenenc(p, 0)
            cols, types = [], []
            for _ in range(ncol):
                d = self._read_packet()
                o = 0
                vals = []
                for _i in range(6):  # catalog, schema, table, org_table, name, org_name
                    ln, o = self._lenenc(d, o)
                    vals.append(d[o:o + ln])
                    o += ln
                o += 1  # 0x0c
                o += 2 + 4  # charset, length
                cols.append(vals[4].decode("utf-8", errors="replace"))
                types.append(d[o])
            p = self._read_packet()  # EOF nach den Spalten
            rows = []
            while True:
                p = self._read_packet()
                if p[0] == 0xFE and len(p) < 9:
                    break
                if p[0] == 0xFF:
                    self._raise_err(p)
                o, vals = 0, []
                for t in types:
                    ln, o = self._lenenc(p, o)
                    if ln is None:
                        vals.append("")
                        continue
                    v = p[o:o + ln].decode("utf-8", errors="replace")
                    o += ln
                    if t in (0, 4, 5, 246) and v and v[-1:].isdigit():  # DECIMAL/FLOAT/DOUBLE
                        try:
                            from decimal import Decimal
                            v = format(Decimal(v).normalize(), "f")
                        except Exception:
                            pass
                    elif v.startswith("0000-00-00"):
                        v = ""
                    vals.append(v)
                rows.append(vals)
            return cols, rows
        finally:
            try:
                self._exec("ROLLBACK")
            except Exception:
                pass

    def close(self):
        try:
            if self.sock:
                try:
                    self.seq = 0
                    self._send_packet(b"\x01")
                except Exception:
                    pass
                self.sock.close()
        finally:
            self.sock = None


def _my_connect(db, password):
    host = (db.get("host") or "").strip()
    user = (db.get("user") or "").strip()
    if not host or not user:
        raise HMAError(tr("Bitte Server und Benutzer eintragen (Tab 'Datenbank')."))
    return MySqlConnection(host, _db_port(db, "mysql"), user, password or "", (db.get("dbname") or "").strip(),
                           (db.get("sslmode") or "prefer").strip())


def mysql_list_tables(db, password):
    conn = _my_connect(db, password)
    try:
        _c, rows = conn.query("SHOW FULL TABLES")
    finally:
        conn.close()
    return sorted(r[0] for r in rows)


def mysql_read_table(db, password, log=None):
    table = (db.get("table") or "").strip()
    if not table:
        raise HMAError(tr("Bitte eine Tabelle oder View wählen (Tab 'Datenbank', Knopf 'Tabellen laden')."))
    conn = _my_connect(db, password)
    try:
        if log:
            log(tr('MySQL/MariaDB: lese {0} …').format(table))
        cols, rows = conn.query("SELECT * FROM `" + table.replace("`", "``") + "`")
    finally:
        conn.close()
    return _server_table(cols, rows, tr('MySQL/MariaDB, Tabelle {0}').format(table))


# --- HTTP-Hilfen (FileMaker, Google Sheets) ---
def _http(url, method="GET", headers=None, data=None, timeout=30, verify=True):
    import ssl
    import urllib.error
    import urllib.request
    h = {"User-Agent": "HMA"}
    h.update(headers or {})
    req = urllib.request.Request(url, data=data, headers=h, method=method)
    ctx = None
    if url.lower().startswith("https"):
        ctx = _ssl_ctx()
        if not verify:
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE
    try:
        with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
            return resp.status, resp.headers.get("Content-Type", ""), resp.read()
    except urllib.error.HTTPError as e:
        try:
            body = e.read()
        except Exception:
            body = b""
        return e.code, e.headers.get("Content-Type", "") if e.headers else "", body
    except urllib.error.URLError as e:
        r = getattr(e, "reason", e)
        if isinstance(r, ssl.SSLCertVerificationError):
            raise HMAError(tr("Das Zertifikat des Servers wird nicht als vertrauenswürdig erkannt (z. B. selbstsigniert). "
                           "Wenn du dem Server vertraust, 'Zertifikat nicht prüfen' aktivieren.") + (_cert_hint() if sys.platform == "darwin" else ""))
        raise HMAError(tr('Keine Verbindung möglich: {0}\nBitte Adresse, Internetverbindung, VPN, Proxy/Firewall prüfen.').format(r))
    except (OSError, ValueError) as e:
        raise HMAError(tr('Fehler bei der Abfrage: {0}').format(e))


# --- FileMaker Data API ---
def _fm_base(db):
    host = (db.get("host") or "").strip().rstrip("/")
    if not host:
        raise HMAError(tr("Bitte die Serveradresse eintragen (z. B. fm.beispiel.at)."))
    if not re.match(r"https?://", host, re.I):
        host = "https://" + host
    if host.lower().startswith("http://") and not re.match(r"http://(localhost|127\.0\.0\.1|\[::1\])(:|/|$)", host, re.I):
        raise HMAError(tr("Eine unverschlüsselte Verbindung (http://) ist nicht erlaubt, weil dabei das Passwort im Klartext "
                       "übertragen würde. Bitte die Adresse ohne 'http://' angeben (FileMaker verwendet https)."))
    port = (db.get("port") or "").strip()
    if port:
        if not port.isdigit():
            raise HMAError(tr("Ungültiger Port: '{0}'.").format(port))
        host += ":" + port
    dbn = (db.get("dbname") or "").strip()
    if not dbn:
        raise HMAError(tr("Bitte den Datenbanknamen eintragen (Name der FileMaker-Datei ohne .fmp12)."))
    import urllib.parse
    return f"{host}/fmi/data/vLatest/databases/{urllib.parse.quote(dbn, safe='')}"


def _fm_json(status, body):
    try:
        j = json.loads(body.decode("utf-8", errors="replace"))
    except ValueError:
        raise HMAError(tr('Der Server hat keine gültige FileMaker-Antwort geliefert (HTTP {0}). Stimmen Adresse und '
                          'Datenbankname, und ist die Data API am Server aktiviert?').format(status))
    msgs = j.get("messages") or [{}]
    code = str(msgs[0].get("code", "0"))
    return j, code, msgs[0].get("message", "")


_FM_HINTS = {"212": tr("Benutzername oder Passwort stimmen nicht."), "105": tr("Das Layout wurde nicht gefunden."),
             "802": tr("Die Datenbank konnte nicht geöffnet werden (Name prüfen)."),
             "954": tr("Die Data API ist für diese Datenbank/diesen Benutzer nicht aktiviert (Erweiterte Zugriffsrechte "
                    "'fmrest' im Rechtesatz des Benutzers)."),
             "952": tr("Die Sitzung ist ungültig geworden."), "401": tr("Keine Datensätze gefunden.")}


def _fm_check(code, msg):
    if code not in ("0", "401"):
        raise HMAError(tr('FileMaker (Fehler {0}): {1}').format(code, msg) + ("\n" + _FM_HINTS[code] if code in _FM_HINTS else ""))


class FmSession:
    def __init__(self, db, password):
        import base64
        self.base = _fm_base(db)
        self.verify = (db.get("tls_verify", "1") != "0")
        user = (db.get("user") or "").strip()
        if not user:
            raise HMAError(tr("Bitte den Benutzer eintragen."))
        auth = base64.b64encode((user + ":" + (password or "")).encode("utf-8")).decode()
        st, _ct, body = _http(self.base + "/sessions", "POST", {"Authorization": "Basic " + auth,
                                                                 "Content-Type": "application/json"}, b"{}",
                              verify=self.verify)
        j, code, msg = _fm_json(st, body)
        _fm_check(code, msg)
        self.token = j["response"]["token"]

    def get(self, path):
        st, _ct, body = _http(self.base + path, "GET", {"Authorization": "Bearer " + self.token}, verify=self.verify)
        j, code, msg = _fm_json(st, body)
        _fm_check(code, msg)
        return j, code

    def close(self):
        try:
            _http(self.base + "/sessions/" + self.token, "DELETE", {"Content-Type": "application/json"},
                  verify=self.verify, timeout=10)
        except Exception:
            pass


def fm_list_layouts(db, password):
    s = FmSession(db, password)
    try:
        j, _c = s.get("/layouts")
    finally:
        s.close()
    out = []

    def walk(items):
        for it in items or []:
            if it.get("isFolder"):
                walk(it.get("folderLayoutNames"))
            elif it.get("name"):
                out.append(it["name"])
    walk(j.get("response", {}).get("layouts"))
    return out


def _fm_value(v):
    if v is None:
        return ""
    if isinstance(v, float):
        return _num_text(v)
    return str(v)


def fm_read_layout(db, password, log=None):
    import urllib.parse
    layout = (db.get("table") or "").strip()
    if not layout:
        raise HMAError(tr("Bitte ein Layout wählen (Tab 'Datenbank', Knopf 'Layouts laden')."))
    s = FmSession(db, password)
    cols, recs, offset, page = [], [], 1, 500
    try:
        while True:
            if log:
                log(tr('FileMaker: lese {0}, ab Datensatz {1} …').format(layout, offset))
            j, code = s.get(f"/layouts/{urllib.parse.quote(layout, safe='')}/records?_offset={offset}&_limit={page}")
            data = (j.get("response") or {}).get("data") or []
            for rec in data:
                fd = rec.get("fieldData") or {}
                for k in fd:
                    if k not in cols:
                        cols.append(k)
                recs.append(fd)
            if code == "401" or len(data) < page:
                break
            offset += page
    finally:
        s.close()
    rows = [[_fm_value(fd.get(c)) for c in cols] for fd in recs]
    return _server_table(cols, rows, tr('FileMaker, Layout {0}').format(layout))


# --- Google Sheets (öffentlich per Link) ---
def gsheets_csv_url(link):
    link = (link or "").strip()
    if not link:
        raise HMAError(tr("Bitte den Link zur Google-Tabelle eintragen."))
    gid = re.search(r"[#&?]gid=(\d+)", link)
    m = re.search(r"/spreadsheets/d/e/([\w-]+)", link)
    if m:  # "Im Web veröffentlicht"
        u = f"https://docs.google.com/spreadsheets/d/e/{m.group(1)}/pub?output=csv"
        return u + (f"&gid={gid.group(1)}&single=true" if gid else "")
    m = re.search(r"/spreadsheets/d/([\w-]+)", link) or re.fullmatch(r"([\w-]{20,})", link)
    if not m:
        raise HMAError(tr("Aus dem Link konnte keine Google-Tabelle erkannt werden. Bitte die Adresse aus dem Browser "
                       "kopieren (…/spreadsheets/d/…)."))
    return f"https://docs.google.com/spreadsheets/d/{m.group(1)}/export?format=csv" + (f"&gid={gid.group(1)}" if gid else "")


def gsheets_read(db, settings=None, log=None):
    url = db.get("gs_url_override") or gsheets_csv_url(db.get("gs_url"))
    if log:
        log(tr("Google Sheets: lade Tabelle …"))
    st, ct, body = _http(url)
    head = body[:400].lstrip().lower()
    if st in (401, 403) or "text/html" in ct.lower() or head.startswith((b"<!doctype", b"<html")):
        raise HMAError(tr("Die Google-Tabelle ist nicht öffentlich lesbar. In Google Sheets 'Teilen' → Allgemeiner Zugriff "
                       "→ 'Jeder, der den Link hat' → 'Betrachter' einstellen (oder 'Datei → Im Web veröffentlichen'). "
                       "Private Tabellen kann HMA nicht abrufen; dort bitte als .xlsx/.csv herunterladen."))
    if st == 404:
        raise HMAError(tr("Die Google-Tabelle wurde nicht gefunden. Bitte den Link prüfen."))
    if st != 200:
        raise HMAError(tr('Google Sheets antwortet mit Fehler {0}.').format(st))
    st2 = dict(settings or DEFAULT_SETTINGS)
    st2["delimiter"] = ","
    st2["encoding"] = "auto"
    headers, rows, _i = parse_csv_bytes(body, st2, "Google Sheets")
    return headers, rows, "Google Sheets"


# --- Zentrale Abfrage für den Tab 'Datenbank' ---
def db_load_table(db, secret, schema, log=None):
    """Liest je nach Anbieter die Tabelle. Gibt (headers, rows, info) zurück."""
    prov = (db.get("provider") or "airtable")
    if prov == "airtable":
        return records_to_table(airtable_fetch(db, secret, log=log), db, schema)
    if prov == "postgres":
        return pg_read_table(db, secret, log)
    if prov == "mysql":
        return mysql_read_table(db, secret, log)
    if prov == "filemaker":
        return fm_read_layout(db, secret, log)
    if prov == "gsheets":
        return gsheets_read(db, schema.get("settings"), log)
    raise HMAError(tr('Unbekannte Datenquelle: {0}').format(prov))


def db_list_tables(db, secret):
    prov = db.get("provider")
    if prov == "postgres":
        return pg_list_tables(db, secret)
    if prov == "mysql":
        return mysql_list_tables(db, secret)
    if prov == "filemaker":
        return fm_list_layouts(db, secret)
    return []


def db_ready(db, secret):
    """Fehlende Pflichtangaben für den gewählten Anbieter (leer = vollständig)."""
    prov = db.get("provider") or "airtable"
    missing = []
    if prov == "airtable":
        if not (secret or "").strip():
            missing.append(tr("API-Schlüssel"))
        for k, n in (("base_id", "Base ID"), ("table_id", "Table ID")):
            if not (db.get(k) or "").strip():
                missing.append(n)
    elif prov in ("postgres", "mysql", "filemaker"):
        for k, n in (("host", "Server"), ("user", tr("Benutzer")), ("table", "Layout" if prov == "filemaker" else tr("Tabelle"))):
            if not (db.get(k) or "").strip():
                missing.append(n)
        if prov == "filemaker" and not (db.get("dbname") or "").strip():
            missing.append(tr("Datenbank"))
    elif prov == "gsheets":
        if not (db.get("gs_url") or "").strip():
            missing.append("Link")
    return missing


# ---------------------------------------------------------------------------
# Weitere Tabellenformate: LibreOffice Calc (.ods), altes Excel (.xls, BIFF5/8), dBase/FoxPro (.dbf)
# ---------------------------------------------------------------------------
def _num_text(f):
    if f != f:  # NaN
        return ""
    return str(int(f)) if f.is_integer() and abs(f) < 1e15 else format(f, ".15g")


_BUILTIN_DATE_FMT = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(range(50, 59))


def _is_date_fmt(code):
    """Erkennt, ob ein Excel-Zahlenformat ein Datum/eine Uhrzeit darstellt."""
    c = re.sub(r'"[^"]*"|\\.|\[[^\]]*\]|_.|\*.', "", code or "")
    c = c.split(";")[0].lower()
    return bool(re.search(r"[ymdhs]", c)) and "general" not in c


def _excel_date(f, mode1904=False):
    """Excel-Seriennummer -> ISO-Datum (mit Uhrzeit, wenn vorhanden)."""
    from datetime import datetime as _dt, timedelta as _td
    try:
        base = _dt(1904, 1, 1) if mode1904 else _dt(1899, 12, 30)
        if not mode1904 and f < 61:
            base = _dt(1899, 12, 31)  # 1900-Schaltjahr-Fehler von Excel
        d = base + _td(days=f)
        if f < 1 and f >= 0:
            return d.strftime("%H:%M:%S")
        return d.strftime("%Y-%m-%d") if abs(f - round(f)) < 1e-9 else d.strftime("%Y-%m-%d %H:%M:%S")
    except (OverflowError, ValueError):
        return _num_text(f)


def _xls_kind(path):
    """Erkennt den tatsächlichen Inhalt einer .xls-Datei: 'xls' (echt), 'xlsx' (falsch benannt), 'text' (CSV/HTML)."""
    try:
        head = Path(path).read_bytes()[:16]
    except OSError as e:
        raise HMAError(tr('Die Datei konnte nicht gelesen werden: {0}').format(e))
    if head[:2] == b"PK":
        return "xlsx"
    if head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return "xls"
    return "text"


# --- ODS ---
_ODS_NS = {"office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
           "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
           "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0"}


def _oq(ns, name):
    return "{%s}%s" % (_ODS_NS[ns], name)


_T_P, _T_S, _T_TAB, _T_BR = _oq("text", "p"), _oq("text", "s"), _oq("text", "tab"), _oq("text", "line-break")
_T_CELL, _T_COVERED, _T_ROW = _oq("table", "table-cell"), _oq("table", "covered-table-cell"), _oq("table", "table-row")
_A_VT, _A_VAL, _A_DATE = _oq("office", "value-type"), _oq("office", "value"), _oq("office", "date-value")
_A_TIME, _A_BOOL, _A_STR = _oq("office", "time-value"), _oq("office", "boolean-value"), _oq("office", "string-value")
_A_CREP, _A_RREP, _A_SC = _oq("table", "number-columns-repeated"), _oq("table", "number-rows-repeated"), _oq("text", "c")


def _ods_text(el):
    if not len(el):  # häufigster Fall: reiner Text ohne Unterelemente
        return el.text or ""
    parts = []

    def rec(e):
        if e.text:
            parts.append(e.text)
        for ch in e:
            if ch.tag == _T_S:
                parts.append(" " * int(ch.get(_A_SC, "1")))
            elif ch.tag == _T_TAB:
                parts.append("\t")
            elif ch.tag == _T_BR:
                parts.append("\n")
            else:
                rec(ch)
            if ch.tail:
                parts.append(ch.tail)
    rec(el)
    return "".join(parts)


def _ods_cell_value(c):
    vt = c.get(_A_VT)
    if vt is None:
        ps = c.findall(_T_P)
        return ps[0].text or "" if len(ps) == 1 and not len(ps[0]) else "\n".join(_ods_text(p) for p in ps)
    if vt in ("float", "percentage", "currency"):
        try:
            return _num_text(float(c.get(_A_VAL, "")))
        except ValueError:
            return c.get(_A_VAL, "")
    if vt == "date":
        return c.get(_A_DATE, "").replace("T", " ")
    if vt == "time":
        tv = c.get(_A_TIME, "")  # PT05H06M07S
        m = re.fullmatch(r"P(?:(\d+)D)?T(\d+)H(\d+)M(\d+)(?:\.\d+)?S", tv)
        return "%02d:%02d:%02d" % (int(m.group(2)) + 24 * int(m.group(1) or 0), int(m.group(3)), int(m.group(4))) if m else tv
    if vt == "boolean":
        return "TRUE" if c.get(_A_BOOL) == "true" else "FALSE"
    sv = c.get(_A_STR)
    if sv is not None:
        return sv
    return "\n".join(_ods_text(p) for p in c.findall(_T_P))


def _ods_sheets(path):
    try:
        with zipfile.ZipFile(path) as zf:
            names = zf.namelist()
            if "META-INF/manifest.xml" in names and b"encryption-data" in zf.read("META-INF/manifest.xml"):
                raise HMAError(tr("Die ODS-Datei ist passwortgeschützt und kann nicht gelesen werden."))
            root = ET.fromstring(zf.read("content.xml"))
    except HMAError:
        raise
    except Exception as e:
        raise HMAError(tr('Die ODS-Datei konnte nicht gelesen werden: {0}').format(e))
    ss = root.find(_oq("office", "body") + "/" + _oq("office", "spreadsheet"))
    if ss is None:
        raise HMAError(tr("Die Datei enthält keine Tabellen."))
    return [(t.get(_oq("table", "name")), t) for t in ss.findall(_oq("table", "table"))]


def ods_sheet_names(path):
    return [n for n, _t in _ods_sheets(path)]


def _ods_read(path, sheet):
    sheets = _ods_sheets(path)
    if not sheets:
        raise HMAError(tr("Die ODS-Datei enthält keine Tabellenblätter."))
    tbl = next((t for n, t in sheets if n == sheet), sheets[0][1])
    containers = {_oq("table", "table-header-rows"), _oq("table", "table-row-group"), _oq("table", "table-rows")}

    def walk(e):
        for ch in e:
            if ch.tag == _T_ROW:
                yield ch
            elif ch.tag in containers:
                yield from walk(ch)
    table, rowno, budget = [], 0, 20_000_000
    for row in walk(tbl):
        rep = int(row.get(_A_RREP, "1"))
        vals, gap = [], 0
        for c in row:
            tag = c.tag
            if tag != _T_CELL and tag != _T_COVERED:
                continue
            v = _ods_cell_value(c) if tag == _T_CELL else ""
            rc = c.get(_A_CREP)
            n = int(rc) if rc else 1
            if v == "":
                gap += n  # leere Zellen erst anhängen, wenn danach noch etwas kommt (Spalten bis zum Tabellenende)
            else:
                if gap:
                    vals.extend([""] * min(gap, 4096))
                    gap = 0
                vals.extend([v] * min(n, 100000))
        if not vals:  # leere (evtl. millionenfach wiederholte) Zeilen nicht ausbreiten
            rowno += rep
            continue
        for _ in range(min(rep, 10000)):
            rowno += 1
            budget -= len(vals) + 1
            if budget < 0:
                raise HMAError(tr("Die ODS-Tabelle ist ungewöhnlich groß (über 20 Millionen Zellen) und wird nicht gelesen. "
                               "Bitte als .csv oder .xlsx speichern."))
            table.append((rowno, list(vals)))
    return table


# --- XLS (OLE2-Container + BIFF) ---
_ERR_TXT = {0x00: "#NULL!", 0x07: "#DIV/0!", 0x0F: "#VALUE!", 0x17: "#REF!", 0x1D: "#NAME?", 0x24: "#NUM!",
            0x2A: "#N/A"}


def _xls_guard(fn):
    """Technische Lesefehler bei beschädigten .xls-Dateien in eine verständliche Meldung umwandeln."""
    import functools
    import struct as _st

    @functools.wraps(fn)
    def wrapper(*a, **k):
        try:
            return fn(*a, **k)
        except HMAError:
            raise
        except (_st.error, IndexError, ValueError, KeyError, OverflowError, UnicodeError, TypeError):
            raise HMAError(tr("Die Excel-Datei (.xls) ist beschädigt oder hat einen nicht lesbaren Aufbau. Bitte in Excel "
                           "oder LibreOffice öffnen und als .xlsx oder .csv speichern."))
    return wrapper


def _ole_stream(data, names):
    """Liest einen benannten Stream aus einem OLE2-Container (Compound File)."""
    import struct
    if data[:8] != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise HMAError(tr("Das ist kein Excel-Dokument im Format .xls (OLE2). Sehr alte Excel-Versionen (vor 5.0) werden "
                       "nicht unterstützt – bitte in Excel als .xlsx oder .csv speichern."))
    ssz = 1 << struct.unpack_from("<H", data, 30)[0]
    mssz = 1 << struct.unpack_from("<H", data, 32)[0]
    n_fat, dir_start, _t, cutoff, mf_start, n_mf, dif_start, n_dif = struct.unpack_from("<8I", data, 44)
    END = 0xFFFFFFFA
    difat = list(struct.unpack_from("<109I", data, 76))
    s = dif_start
    for _ in range(n_dif):
        if s >= END:
            break
        off = (s + 1) * ssz
        vals = struct.unpack_from("<%dI" % (ssz // 4), data, off)
        difat.extend(vals[:-1])
        s = vals[-1]
    fat = []
    for s in [x for x in difat if x < END][:n_fat]:
        fat.extend(struct.unpack_from("<%dI" % (ssz // 4), data, (s + 1) * ssz))

    def chain(start, table):
        out, s, guard = [], start, 0
        while s < END and guard < len(table) + 10:
            out.append(s)
            s = table[s] if s < len(table) else END
            guard += 1
        return out

    def sectors(ch):
        return b"".join(data[(s + 1) * ssz:(s + 2) * ssz] for s in ch)
    dirs = sectors(chain(dir_start, fat))
    entries = []
    for i in range(len(dirs) // 128):
        e = dirs[i * 128:(i + 1) * 128]
        nlen = struct.unpack_from("<H", e, 64)[0]
        name = e[:max(0, nlen - 2)].decode("utf-16le", errors="replace")
        size = struct.unpack_from("<Q", e, 120)[0] if ssz == 4096 else struct.unpack_from("<I", e, 120)[0]
        entries.append((name, e[66], struct.unpack_from("<I", e, 116)[0], size))
    target = next((e for e in entries if e[1] == 2 and e[0] in names), None)
    if target is None:
        raise HMAError(tr("In der .xls-Datei wurde kein Tabellenstream gefunden (evtl. ältere Excel-Version oder "
                       "verschlüsselt). Bitte als .xlsx oder .csv speichern."))
    _n, _t2, start, size = target
    if size < cutoff:
        root = next(e for e in entries if e[1] == 5)
        ministream = sectors(chain(root[2], fat))[:root[3]]
        minifat = []
        for s in chain(mf_start, fat):
            minifat.extend(struct.unpack_from("<%dI" % (ssz // 4), data, (s + 1) * ssz))
        return b"".join(ministream[s * mssz:(s + 1) * mssz] for s in chain(start, minifat))[:size]
    return sectors(chain(start, fat))[:size]


class _SegReader:
    """Liest Strings über CONTINUE-Grenzen hinweg (Shared String Table)."""

    def __init__(self, segs):
        self.segs, self.i, self.p = segs, 0, 0

    def left(self):
        return len(self.segs[self.i]) - self.p if self.i < len(self.segs) else 0

    def _next(self):
        self.i += 1
        self.p = 0

    def read(self, n):
        out = self.segs[self.i][self.p:self.p + n]
        self.p += n
        return out

    def skip(self, n):
        while n > 0 and self.i < len(self.segs):
            if self.left() == 0:
                self._next()
                continue
            k = min(n, self.left())
            self.p += k
            n -= k

    def string(self):
        import struct
        if self.left() == 0:
            self._next()
        if self.left() < 3:
            return None
        cch, flags = struct.unpack("<HB", self.read(3))
        runs = struct.unpack("<H", self.read(2))[0] if flags & 8 else 0
        ext = struct.unpack("<I", self.read(4))[0] if flags & 4 else 0
        is16, remaining, out = flags & 1, cch, []
        while remaining > 0:
            if self.left() == 0:
                self._next()
                if self.i >= len(self.segs):
                    break
                is16 = self.read(1)[0] & 1
            width = 2 if is16 else 1
            take = min(remaining, self.left() // width)
            if take <= 0:
                break
            raw = self.read(take * width)
            out.append(raw.decode("utf-16le", errors="replace") if is16 else raw.decode("latin-1"))
            remaining -= take
        self.skip(4 * runs + ext)
        return "".join(out)


def _biff_iter(buf, pos=0):
    import struct
    n = len(buf)
    while pos + 4 <= n:
        rid, ln = struct.unpack_from("<HH", buf, pos)
        yield rid, buf[pos + 4:pos + 4 + ln]
        pos += 4 + ln


def _biff8_string(d, off):
    """XLUnicodeString (16-Bit-Länge) ab off; gibt (Text, Folgeposition) zurück."""
    import struct
    cch, flags = struct.unpack_from("<HB", d, off)
    off += 3
    runs = ext = 0
    if flags & 8:
        runs = struct.unpack_from("<H", d, off)[0]
        off += 2
    if flags & 4:
        ext = struct.unpack_from("<I", d, off)[0]
        off += 4
    if flags & 1:
        txt = d[off:off + 2 * cch].decode("utf-16le", errors="replace")
        off += 2 * cch
    else:
        txt = d[off:off + cch].decode("latin-1")
        off += cch
    return txt, off + 4 * runs + ext


def _rk_value(rk):
    import struct
    if rk & 2:
        v = rk >> 2
        if v & 0x20000000:
            v -= 0x40000000
        f = float(v)
    else:
        f = struct.unpack("<d", struct.pack("<Q", (rk & 0xFFFFFFFC) << 32))[0]
    return f / 100.0 if rk & 1 else f


def _xls_workbook(path):
    """Liest Blattliste und Shared Strings. Gibt (buf, biff8, codepage, sheets, sst) zurück."""
    import struct
    try:
        data = Path(path).read_bytes()
    except OSError as e:
        raise HMAError(tr('Die Datei konnte nicht gelesen werden: {0}').format(e))
    buf = _ole_stream(data, ("Workbook", "Book"))
    biff8, cp, sheets, sst, depth = True, "cp1252", [], [], 0
    fmts, xfs, date1904 = {}, [], False
    recs = list(_biff_iter(buf))
    k = 0
    while k < len(recs):
        rid, d = recs[k]
        k += 1
        if rid in (0x0809, 0x0009):
            ver = struct.unpack_from("<H", d, 0)[0]
            if ver < 0x0500:
                raise HMAError(tr("Diese Excel-Datei ist zu alt (vor Excel 5.0). Bitte als .xlsx oder .csv speichern."))
            biff8 = ver >= 0x0600
            depth += 1
        elif rid == 0x000A:
            break
        elif rid == 0x002F:
            raise HMAError(tr("Die Excel-Datei ist passwortgeschützt/verschlüsselt und kann nicht gelesen werden."))
        elif rid == 0x041E:
            fid = struct.unpack_from("<H", d, 0)[0]
            try:
                fmts[fid] = _biff8_string(d, 2)[0] if biff8 else d[3:3 + d[2]].decode(cp, errors="replace")
            except (struct.error, IndexError):
                pass
        elif rid in (0x00E0, 0x0243, 0x0443, 0x0043) and len(d) >= 4:
            xfs.append(struct.unpack_from("<H", d, 2)[0])
        elif rid == 0x0022:
            date1904 = bool(struct.unpack_from("<H", d, 0)[0])
        elif rid == 0x0042:
            c = struct.unpack_from("<H", d, 0)[0]
            cp = "cp%d" % c if c not in (10000, 65001) else ("mac_roman" if c == 10000 else "utf-8")
        elif rid == 0x0085:
            off, vis, typ = struct.unpack_from("<IBB", d, 0)
            cch = d[6]
            if biff8:
                is16 = d[7] & 1
                name = d[8:8 + cch * (2 if is16 else 1)].decode("utf-16le" if is16 else "latin-1", errors="replace")
            else:
                name = d[7:7 + cch].decode(cp, errors="replace")
            sheets.append((name, off, typ))
        elif rid == 0x00FC and biff8:
            segs = [d[8:]]
            while k < len(recs) and recs[k][0] == 0x003C:
                segs.append(recs[k][1])
                k += 1
            rd = _SegReader(segs)
            total = struct.unpack_from("<I", d, 4)[0]
            for _ in range(total):
                s = rd.string()
                if s is None:
                    break
                sst.append(s)
    datexf = {i for i, f in enumerate(xfs) if f in _BUILTIN_DATE_FMT or (f in fmts and _is_date_fmt(fmts[f]))}
    return buf, biff8, cp, [s for s in sheets if s[2] == 0], sst, (datexf, date1904)


@_xls_guard
def xls_sheet_names(path):
    return [s[0] for s in _xls_workbook(path)[3]]


@_xls_guard
def _xls_read(path, sheet):
    import struct
    buf, biff8, cp, sheets, sst, (datexf, date1904) = _xls_workbook(path)
    if not sheets:
        raise HMAError(tr("Die Excel-Datei enthält keine Tabellenblätter."))
    _name, offset, _t = next((s for s in sheets if s[0] == sheet), sheets[0])
    cells, pending, depth = {}, None, 0

    def put(r, c, v):
        cells[(r, c)] = v

    def num(r, c, xf, f):
        put(r, c, _excel_date(f, date1904) if xf in datexf else _num_text(f))

    def text8(d, off):  # Text eines LABEL/STRING-Records
        if biff8:
            return _biff8_string(d, off)[0]
        n = struct.unpack_from("<H", d, off)[0]
        return d[off + 2:off + 2 + n].decode(cp, errors="replace")
    for rid, d in _biff_iter(buf, offset):
        if rid in (0x0809, 0x0009):
            depth += 1
        elif rid == 0x000A:
            depth -= 1
            if depth <= 0:
                break
        elif depth != 1:
            continue
        elif rid == 0x00FD and biff8:
            r, c, _x, i = struct.unpack_from("<HHHI", d, 0)
            put(r, c, sst[i] if i < len(sst) else "")
        elif rid == 0x0203:
            r, c, xf = struct.unpack_from("<HHH", d, 0)
            num(r, c, xf, struct.unpack_from("<d", d, 6)[0])
        elif rid == 0x027E:
            r, c, xf, rk = struct.unpack_from("<HHHI", d, 0)
            num(r, c, xf, _rk_value(rk))
        elif rid == 0x00BD:
            r, c1 = struct.unpack_from("<HH", d, 0)
            last = struct.unpack_from("<H", d, len(d) - 2)[0]
            for j in range(last - c1 + 1):
                xf, rk = struct.unpack_from("<HI", d, 4 + 6 * j)
                num(r, c1 + j, xf, _rk_value(rk))
        elif rid in (0x0204, 0x00D6):
            r, c, _x = struct.unpack_from("<HHH", d, 0)
            put(r, c, text8(d, 6))
        elif rid == 0x0006:
            r, c, xf = struct.unpack_from("<HHH", d, 0)
            res = d[6:14]
            if res[6:8] == b"\xff\xff":
                t = res[0]
                if t == 0:
                    pending = (r, c)
                elif t == 1:
                    put(r, c, "TRUE" if res[2] else "FALSE")
                elif t == 2:
                    put(r, c, _ERR_TXT.get(res[2], "#ERR"))
                else:
                    put(r, c, "")
            else:
                num(r, c, xf, struct.unpack("<d", res)[0])
        elif rid == 0x0207 and pending:
            put(pending[0], pending[1], text8(d, 0))
            pending = None
        elif rid == 0x0205:
            r, c, _x = struct.unpack_from("<HHH", d, 0)
            put(r, c, (_ERR_TXT.get(d[6], "#ERR")) if d[7] else ("TRUE" if d[6] else "FALSE"))
    if not cells:
        return []
    by_row = {}
    for (r, c), v in cells.items():
        by_row.setdefault(r, {})[c] = v
    table = []
    for r in sorted(by_row):
        width = max(by_row[r]) + 1
        table.append((r + 1, [by_row[r].get(i, "") for i in range(width)]))
    return table


# --- DBF (dBase III/IV, FoxPro, Visual FoxPro) ---
_DBF_LANG = {0x01: "cp437", 0x02: "cp850", 0x03: "cp1252", 0x04: "mac_roman", 0x08: "cp865", 0x09: "cp437",
             0x0A: "cp850", 0x0B: "cp437", 0x0D: "cp437", 0x0E: "cp850", 0x0F: "cp437", 0x10: "cp850", 0x11: "cp437",
             0x12: "cp850", 0x13: "cp932", 0x14: "cp850", 0x15: "cp437", 0x16: "cp850", 0x17: "cp865", 0x18: "cp437",
             0x19: "cp437", 0x1A: "cp850", 0x1B: "cp437", 0x1C: "cp863", 0x1D: "cp850", 0x1F: "cp852", 0x22: "cp852",
             0x23: "cp852", 0x24: "cp860", 0x25: "cp850", 0x26: "cp866", 0x37: "cp850", 0x40: "cp852", 0x4D: "cp936",
             0x4E: "cp949", 0x4F: "cp950", 0x50: "cp874", 0x57: "cp1252", 0x58: "cp1252", 0x59: "cp1252",
             0x64: "cp852", 0x65: "cp866", 0x66: "cp865", 0x67: "cp861", 0x6A: "cp737", 0x6B: "cp857", 0x6C: "cp863",
             0x78: "cp950", 0x79: "cp949", 0x7A: "cp936", 0x7B: "cp932", 0x7C: "cp874", 0x86: "cp737", 0x87: "cp852",
             0x88: "cp857", 0xC8: "cp1250", 0xC9: "cp1251", 0xCA: "cp1254", 0xCB: "cp1253", 0xCC: "cp1257"}


def _sibling(path, exts):
    for e in exts:
        for cand in (path.with_suffix(e), path.with_suffix(e.upper())):
            if cand.exists():
                return cand
    return None


def _codec(name):
    import codecs
    n = (name or "").strip().lower().replace("_", "-")
    if n.isdigit():
        n = "cp" + n
    try:
        return codecs.lookup(n).name
    except LookupError:
        return None


def _dbf_memo_reader(path, vfp):
    mf = _sibling(path, (".fpt", ".dbt") if vfp else (".dbt", ".fpt"))
    if not mf:
        return None
    import struct
    raw = mf.read_bytes()
    is_fpt = mf.suffix.lower() == ".fpt"
    if is_fpt:
        bs = struct.unpack_from(">H", raw, 6)[0] or 64
    else:
        bs = struct.unpack_from("<H", raw, 20)[0] if len(raw) > 22 and raw[16:20] != b"\0\0\0\0" else 0
        bs = bs if bs >= 64 and bs % 64 == 0 else 512

    def read(block):
        pos = block * bs
        if block <= 0 or pos >= len(raw):
            return b""
        if is_fpt:
            _typ, ln = struct.unpack_from(">II", raw, pos)
            return raw[pos + 8:pos + 8 + ln]
        if raw[pos:pos + 4] == b"\xff\xff\x08\x00":  # dBase IV
            ln = struct.unpack_from("<I", raw, pos + 4)[0]
            return raw[pos + 8:pos + ln]
        end = raw.find(b"\x1a", pos)
        return raw[pos:end if end >= 0 else len(raw)]
    return read


def _dbf_read(path, encoding="auto"):
    """Liest eine DBF-Datei. Gibt (Spaltennamen, [(Zeilennummer, Werte)]) zurück."""
    import struct
    from datetime import datetime, timedelta
    path = Path(path)
    raw = path.read_bytes()
    if len(raw) < 33:
        raise HMAError(tr('Die DBF-Datei ist leer oder beschädigt: {0}').format(path.name))
    ver, nrec, hlen, rlen, ldid = raw[0], struct.unpack_from("<I", raw, 4)[0], struct.unpack_from("<H", raw, 8)[0], \
        struct.unpack_from("<H", raw, 10)[0], raw[29]
    vfp = ver in (0x30, 0x31, 0x32)
    fields, pos = [], 32
    while pos + 32 <= len(raw) and raw[pos] != 0x0D:
        d = raw[pos:pos + 32]
        ln, dec = d[16], d[17]
        if chr(d[11]) == "C" and dec and not vfp:  # Clipper/FoxPro 2: Zeichenfelder > 255 Byte
            ln, dec = ln + 256 * dec, 0
        fields.append((d[:11].split(b"\0")[0], chr(d[11]), ln, dec))
        pos += 32
    if not fields or rlen < 2:
        raise HMAError(tr('Die DBF-Datei enthält keine Spalten: {0}').format(path.name))
    start = hlen if hlen >= pos + 1 else pos + 1
    avail = (len(raw) - start) // rlen
    n = nrec if 0 < nrec <= avail else avail
    body = raw[start:start + n * rlen]
    enc = None
    if encoding not in ("auto", "", None):
        enc = _codec(encoding)
    if not enc:
        cpg = _sibling(path, (".cpg",))
        if cpg:
            enc = _codec(cpg.read_text(encoding="ascii", errors="ignore"))
    if not enc and ldid in _DBF_LANG:
        enc = _DBF_LANG[ldid]
    if not enc:
        try:
            body.decode("utf-8")
            enc = "utf-8"
        except UnicodeDecodeError:
            enc = "cp1252"
    memo = _dbf_memo_reader(path, vfp) if any(f[1] in "MGPB" and (f[1] == "M" or f[1] != "B") for f in fields) else None
    names, spec, off = [], [], 1
    for nm, typ, ln, dec in fields:
        if typ == "0" or nm.startswith(b"_NullFlags"):
            off += ln
            continue
        names.append(nm.decode(enc, errors="replace").strip())
        spec.append((typ, off, ln, dec))
        off += ln
    rows = []
    for i in range(n):
        rec = body[i * rlen:(i + 1) * rlen]
        if rec[:1] == b"*":  # als gelöscht markiert
            continue
        vals = []
        for typ, o, ln, dec in spec:
            b = rec[o:o + ln]
            v = ""
            try:
                if typ == "C":
                    v = b.decode(enc, errors="replace").rstrip(" \0")
                elif typ in "NF":
                    s = b.decode("ascii", errors="ignore").strip()
                    if s and not set(s) <= {"*", "."}:
                        f = float(s)
                        v = str(int(f)) if (dec == 0 or f.is_integer()) else format(f, ".15g")
                elif typ == "D":
                    s = b.decode("ascii", errors="ignore").strip()
                    v = f"{s[:4]}-{s[4:6]}-{s[6:8]}" if len(s) == 8 and s.isdigit() and s != "00000000" else s
                elif typ == "L":
                    c = b[:1].decode("ascii", errors="ignore").upper()
                    v = "TRUE" if c in "TY" and c else ("FALSE" if c in "FN" and c else "")
                elif typ in "I+" and ln == 4:
                    v = str(struct.unpack("<i", b)[0])
                elif typ == "2" and ln == 2:
                    v = str(struct.unpack("<h", b)[0])
                elif typ in "BO" and ln == 8:
                    v = _num_text(struct.unpack("<d", b)[0])
                elif typ == "Y" and ln == 8:
                    v = _num_text(struct.unpack("<q", b)[0] / 10000.0)
                elif typ in "T@" and ln == 8:
                    jd, ms = struct.unpack("<II", b)
                    if jd:
                        dt = datetime(1970, 1, 1) + timedelta(days=jd - 2440588, milliseconds=ms)
                        v = dt.strftime("%Y-%m-%d %H:%M:%S")
                elif typ in "MGP":
                    blk = 0
                    if ln == 4:
                        blk = struct.unpack("<I", b)[0]
                    else:
                        s = b.decode("ascii", errors="ignore").strip()
                        blk = int(s) if s.isdigit() else 0
                    if memo and blk and typ == "M":
                        v = memo(blk).decode(enc, errors="replace").rstrip("\0\x1a")
                else:
                    v = b.decode(enc, errors="replace").strip()
            except (ValueError, struct.error, OverflowError):
                v = ""
            vals.append(v)
        rows.append((i + 1, vals))
    return _unique_headers(names), rows


# ---------------------------------------------------------------------------
# Lokale Datenbank-Dateien (nur lesend): Access (.accdb/.mdb), LibreOffice Base (.odb), SQLite
# ---------------------------------------------------------------------------
DB_FILE_EXT = {".accdb": "Access", ".mdb": "Access", ".odb": "LibreOffice Base",
               ".sqlite": "SQLite", ".sqlite3": "SQLite", ".db": "SQLite", ".gpkg": "SQLite"}
SHEET_EXT = (".xlsx", ".xlsm", ".xls", ".ods") + tuple(DB_FILE_EXT)


def output_stem(path, sheet="", n_sheets=0):
    """Name der Ausgabedatei ohne Endung: <Datei>; bei Mappen/Datenbanken mit mehreren Blättern/Tabellen
    <Datei>_<Blatt>, damit die Matrizen verschiedener Blätter einander nicht überschreiben."""
    stem = Path(path).stem
    if sheet and n_sheets > 1:
        safe = re.sub(r'[<>:"/\\|?*\x00-\x1f\s]+', "_", sheet).strip("._")
        if safe:
            stem += "_" + safe
    return stem


def sheet_names(path):
    """Blätter einer Excel-Datei bzw. Tabellen einer Datenbank-Datei."""
    path = Path(path)
    ext = path.suffix.lower()
    if ext in (".xlsx", ".xlsm"):
        return xlsx_sheet_names(path)
    if ext == ".xls":
        kind = _xls_kind(path)
        return xlsx_sheet_names(path) if kind == "xlsx" else (xls_sheet_names(path) if kind == "xls" else [])
    if ext == ".ods":
        return ods_sheet_names(path)
    kind = DB_FILE_EXT.get(ext)
    if kind == "SQLite":
        return _sqlite_tables(path)
    if kind == "Access":
        return _access_tables(path)
    if kind == "LibreOffice Base":
        return list(_odb_load(path))
    return []


def db_file_table(path, table=""):
    """Liest eine Tabelle aus einer Datenbank-Datei. Gibt (Spaltennamen, [Zeilen als Listen], Tabellenname) zurück."""
    path = Path(path)
    kind = DB_FILE_EXT.get(path.suffix.lower())
    names = [table] if (kind == "Access" and table) else sheet_names(path)  # Access: nicht erneut auflisten (langsam)
    if not names:
        raise HMAError(tr('In {0} wurde keine Tabelle gefunden.').format(path.name))
    name = table if table in names else names[0]
    if kind == "SQLite":
        cols, rows = _sqlite_read(path, name)
    elif kind == "Access":
        cols, rows = _access_read(path, name)
    else:
        cols, rows = _odb_load(path)[name]
    return cols, rows, name


def _copy_to_temp(path):
    import shutil
    import tempfile
    import atexit
    d = Path(tempfile.mkdtemp(prefix="hma_"))
    atexit.register(shutil.rmtree, str(d), True)  # Datenkopie beim Beenden wieder löschen
    target = d / path.name
    shutil.copy2(path, target)
    return target


def _sqlite_connect(path):
    import sqlite3
    try:
        con = sqlite3.connect(Path(path).resolve().as_uri() + "?mode=ro", uri=True)
        con.execute("SELECT count(*) FROM sqlite_master").fetchone()
        return con
    except Exception:  # z. B. Datei gesperrt oder WAL: Kopie lesen
        return sqlite3.connect(str(_copy_to_temp(Path(path))))


def _sqlite_tables(path):
    try:
        con = _sqlite_connect(path)
        try:
            rows = con.execute("SELECT name FROM sqlite_master WHERE type IN ('table','view') "
                               "AND name NOT LIKE 'sqlite\\_%' ESCAPE '\\' AND name NOT LIKE 'gpkg\\_%' ESCAPE '\\' "
                               "AND name NOT LIKE 'rtree\\_%' ESCAPE '\\' ORDER BY name").fetchall()
        finally:
            con.close()
    except Exception as e:
        raise HMAError(tr('Die Datenbank konnte nicht gelesen werden ({0}): {1}').format(Path(path).name, e))
    return [r[0] for r in rows]


def _sqlite_read(path, table):
    try:
        con = _sqlite_connect(path)
        try:
            cur = con.execute('SELECT * FROM "' + table.replace('"', '""') + '"')
            cols = [d[0] for d in cur.description]
            data = cur.fetchall()
        finally:
            con.close()
    except Exception as e:
        raise HMAError(tr("Tabelle '{0}' konnte nicht gelesen werden: {1}").format(table, e))

    def txt(v):
        if v is None or isinstance(v, (bytes, bytearray)):
            return ""
        if isinstance(v, float):
            return str(int(v)) if v.is_integer() else format(v, ".15g")
        return str(v)
    return cols, [[txt(v) for v in r] for r in data]


# --- Access über PowerShell/OleDb (benötigt Windows und die Access-Datenbank-Engine, z. B. durch Office) ---
_ACCESS_PS = r'''param([string]$Db, [string]$Out, [string]$Table = "")
$ErrorActionPreference = 'Stop'
$conn = $null; $lastErr = ''
foreach ($p in @('Microsoft.ACE.OLEDB.16.0', 'Microsoft.ACE.OLEDB.12.0', 'Microsoft.Jet.OLEDB.4.0')) {
  try {
    $c = New-Object System.Data.OleDb.OleDbConnection("Provider=$p;Data Source=$Db;Mode=Read;Persist Security Info=False")
    $c.Open(); $conn = $c; break
  } catch { $lastErr = $_.Exception.Message }
}
if (-not $conn) { [Console]::Error.WriteLine("NOCONN: " + $lastErr); exit 3 }
$utf8 = New-Object System.Text.UTF8Encoding($false)
try {
  if ($Table -eq '') {
    $s = $conn.GetOleDbSchemaTable([System.Data.OleDb.OleDbSchemaGuid]::Tables, $null)
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($r in $s.Rows) {
      $t = [string]$r['TABLE_TYPE']; $n = [string]$r['TABLE_NAME']
      if (($t -eq 'TABLE' -or $t -eq 'VIEW') -and -not $n.StartsWith('MSys') -and -not $n.StartsWith('~')) { $names.Add($n) }
    }
    [IO.File]::WriteAllText($Out, (($names | Sort-Object) -join "`n"), $utf8)
  } else {
    $cmd = $conn.CreateCommand()
    $cmd.CommandText = 'SELECT * FROM [' + $Table.Replace(']', ']]') + ']'
    $dt = New-Object System.Data.DataTable
    $ad = New-Object System.Data.OleDb.OleDbDataAdapter $cmd
    [void]$ad.Fill($dt)
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $sb = New-Object System.Text.StringBuilder
    function Q($v) {
      if ($v -eq $null -or $v -is [DBNull] -or $v -is [byte[]]) { return '""' }
      if ($v -is [datetime]) { $t = $v.ToString('yyyy-MM-dd HH:mm:ss', $inv) }
      elseif ($v -is [IFormattable]) { $t = $v.ToString($null, $inv) }
      else { $t = [string]$v }
      return '"' + $t.Replace('"', '""') + '"'
    }
    $hdr = @(); foreach ($col in $dt.Columns) { $hdr += (Q $col.ColumnName) }
    [void]$sb.Append(($hdr -join ';') + "`r`n")
    foreach ($row in $dt.Rows) {
      $cells = @(); foreach ($v in $row.ItemArray) { $cells += (Q $v) }
      [void]$sb.Append(($cells -join ';') + "`r`n")
    }
    [IO.File]::WriteAllText($Out, $sb.ToString(), $utf8)
  }
} catch { [Console]::Error.WriteLine("ERR: " + $_.Exception.Message); exit 4 }
finally { $conn.Close() }
'''


def _access_run(path, table=""):
    import subprocess
    import tempfile
    path = Path(path)
    if os.name != "nt":
        raise HMAError(tr("Access-Dateien können nur unter Windows gelesen werden. Bitte die Tabelle in Access als "
                       "CSV exportieren."))
    import atexit
    import shutil
    tmp = Path(tempfile.mkdtemp(prefix="hma_"))
    atexit.register(shutil.rmtree, str(tmp), True)  # ausgelesene Tabelle beim Beenden wieder löschen
    ps1, out = tmp / "read.ps1", tmp / "out.txt"
    ps1.write_text(_ACCESS_PS, encoding="utf-8-sig")
    root = os.environ.get("SystemRoot", r"C:\Windows")
    exes = ["powershell.exe"] + [p for p in (root + r"\SysWOW64\WindowsPowerShell\v1.0\powershell.exe",
                                             root + r"\Sysnative\WindowsPowerShell\v1.0\powershell.exe")
                                 if os.path.exists(p)]
    last = ""
    for exe in exes:
        try:
            cmd = [exe, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", str(ps1),
                   "-Db", str(path), "-Out", str(out)] + (["-Table", table] if table else [])
            r = subprocess.run(cmd, capture_output=True, timeout=180, creationflags=0x08000000)
        except FileNotFoundError:
            continue
        except subprocess.TimeoutExpired:
            raise HMAError(tr("Das Lesen der Access-Datei hat zu lange gedauert (Zeitüberschreitung)."))
        err = (r.stderr or b"").decode("utf-8", errors="replace").strip()
        if r.returncode == 0 and out.exists():
            return out.read_text(encoding="utf-8-sig")
        last = err or tr('Exit-Code {0}').format(r.returncode)
        if r.returncode != 3:  # nur "Datenbank-Engine nicht gefunden" mit der anderen PowerShell-Variante (32/64 Bit) wiederholen
            break
    hint = ""
    if "NOCONN" in last:
        hint = (tr("\n\nDie Access-Datenbank-Engine (OLE DB) wurde nicht gefunden bzw. passt nicht zur Version von "
                "Office/Python (32 oder 64 Bit). Mit installiertem Microsoft Office ist sie normalerweise vorhanden; "
                "sonst 'Microsoft Access Database Engine 2016 Redistributable' installieren. Alternativ die Tabelle in "
                "Access als CSV exportieren (Externe Daten > Exportieren > Textdatei)."))
    raise HMAError(tr('Die Access-Datei konnte nicht gelesen werden ({0}):\n{1}{2}').format(path.name, last, hint))


def _access_tables(path):
    return [n for n in _access_run(path).splitlines() if n.strip()]


def _access_read(path, table):
    text = _access_run(path, table)
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=";", quotechar='"')
    rows = [r for r in reader]
    if not rows:
        raise HMAError(tr("Tabelle '{0}' ist leer.").format(table))
    return rows[0], rows[1:]


# --- LibreOffice Base: eingebettete HSQLDB (Textskript in der .odb); nur Tabellen, keine gespeicherten Abfragen ---
_ODB_CACHE = {}
_SQL_ID = r'(?:"((?:[^"]|"")+)"|([A-Za-z_][\w$]*))'


def _sql_split_top(s):
    parts, depth, cur, q = [], 0, [], None
    for ch in s:
        if q:
            cur.append(ch)
            if ch == q:
                q = None
        elif ch in "'\"":
            q = ch
            cur.append(ch)
        elif ch == "(":
            depth += 1
            cur.append(ch)
        elif ch == ")":
            depth -= 1
            cur.append(ch)
        elif ch == "," and depth == 0:
            parts.append("".join(cur))
            cur = []
        else:
            cur.append(ch)
    if cur:
        parts.append("".join(cur))
    return parts


def _sql_values(s):
    """Werteliste eines HSQLDB-INSERT: 'Text' (mit '' und \\uXXXX), NULL, Zahlen."""
    out, i, n = [], 0, len(s)
    while i < n:
        while i < n and s[i] in " ,":
            i += 1
        if i >= n:
            break
        if s[i] == "'":
            i += 1
            buf = []
            while i < n:
                if s[i] == "'":
                    if i + 1 < n and s[i + 1] == "'":
                        buf.append("'")
                        i += 2
                        continue
                    i += 1
                    break
                buf.append(s[i])
                i += 1
            txt = "".join(buf)
            out.append(re.sub(r"\\u([0-9a-fA-F]{4})", lambda m: chr(int(m.group(1), 16)), txt))
        else:
            j = i
            while j < n and s[j] != ",":
                j += 1
            tok = s[i:j].strip()
            i = j
            if tok.upper() == "NULL":
                out.append("")
            else:
                m = re.match(r"^[A-Za-z]+\s*'(.*)'$", tok)  # z. B. TIMESTAMP'2020-01-01 00:00:00'
                out.append(m.group(1) if m else tok)
    return out


def _odb_load(path):
    path = Path(path)
    st = path.stat()
    key = (str(path), st.st_mtime_ns, st.st_size)
    if key in _ODB_CACHE:
        return _ODB_CACHE[key]
    try:
        zf = zipfile.ZipFile(path)
    except Exception as e:
        raise HMAError(tr('Die Base-Datei konnte nicht geöffnet werden ({0}): {1}').format(path.name, e))
    with zf:
        names = zf.namelist()
        if "database/script" not in names:
            content = zf.read("content.xml").decode("utf-8", "ignore") if "content.xml" in names else ""
            if any("firebird" in n.lower() for n in names):
                raise HMAError(tr("Diese Base-Datei verwendet die eingebettete Firebird-Datenbank, die ohne Zusatzsoftware "
                               "nicht gelesen werden kann. Bitte die Tabelle in LibreOffice als CSV exportieren "
                               "(Tabelle öffnen, Daten kopieren in Calc, als CSV speichern) oder in Base unter "
                               "Extras > SQL die Daten als Textdatei exportieren."))
            if "connection-resource" in content:
                raise HMAError(tr("Diese Base-Datei ist nur eine Verknüpfung auf eine externe Datenbank. Bitte die "
                               "zugrunde liegende Datenbank-Datei (z. B. Access oder SQLite) direkt auswählen."))
            raise HMAError(tr("In dieser Base-Datei wurde keine lesbare eingebettete Datenbank gefunden."))
        script = zf.read("database/script").decode("utf-8", errors="replace")
        has_data = "database/data" in names and zf.getinfo("database/data").file_size > 0
    tables, order, cached = {}, [], set()
    create = re.compile(r'^CREATE\s+(?:(MEMORY|CACHED|TEXT)\s+)?TABLE\s+(?:PUBLIC\.)?' + _SQL_ID + r'\s*\((.*)\)\s*$', re.I)
    insert = re.compile(r'^INSERT\s+INTO\s+(?:PUBLIC\.)?' + _SQL_ID + r'\s+VALUES\s*\((.*)\)\s*$', re.I)
    for line in script.splitlines():
        line = line.strip()
        m = create.match(line)
        if m:
            name = (m.group(2) or "").replace('""', '"') or m.group(3)
            if (m.group(1) or "").upper() in ("CACHED", "TEXT"):
                cached.add(name)
            cols = []
            for d in _sql_split_top(m.group(4)):
                d = d.strip()
                if re.match(r"^(CONSTRAINT|PRIMARY\s+KEY|FOREIGN\s+KEY|UNIQUE|CHECK)\b", d, re.I):
                    continue
                mc = re.match(_SQL_ID, d)
                if mc:
                    cols.append((mc.group(1) or "").replace('""', '"') or mc.group(2))
            tables[name] = (cols, [])
            order.append(name)
            continue
        m = insert.match(line)
        if m:
            name = (m.group(1) or "").replace('""', '"') or m.group(2)
            if name in tables:
                tables[name][1].append(_sql_values(m.group(3)))
    if not tables:
        raise HMAError(tr("In dieser Base-Datei wurden keine Tabellen gefunden."))
    if cached and has_data and any(t in cached and not tables[t][1] for t in tables):
        raise HMAError(tr("Diese Base-Datei speichert die Daten in einem Format, das ohne Zusatzsoftware nicht gelesen "
                       "werden kann (CACHED-Tabellen). Bitte die Tabelle als CSV exportieren."))
    result = {}
    for name in order:
        cols, rows = tables[name]
        result[name] = (cols, [(r + [""] * len(cols))[:len(cols)] for r in rows])
    _ODB_CACHE.clear()
    _ODB_CACHE[key] = result
    return result


def parse_csv_bytes(raw, settings, name):
    """CSV/Text (Bytes) -> (headers, rows, info); rows = [(zeilennummer, [werte])]."""
    text = _decode(raw, settings.get("encoding", "auto"))
    delim = settings.get("delimiter", "auto")
    delim = {"tab": "\t"}.get(delim, delim)
    if delim == "auto":
        delim = _detect_delimiter(text)

    class _Dialect(csv.Dialect):  # RFC 4180
        delimiter = delim
        quotechar = '"'
        doublequote = True
        escapechar = None
        skipinitialspace = False
        lineterminator = "\n"
        quoting = csv.QUOTE_MINIMAL

    reader = csv.reader(io.StringIO(text, newline=""), dialect=_Dialect)
    try:
        headers = _unique_headers(next(reader))
    except StopIteration:
        raise HMAError(tr('Datei ist leer: {0}').format(name))
    rows = [(reader.line_num, [unquote_items(v) for v in row]) for row in reader if row]
    return headers, rows, tr("Trennzeichen: ") + ("Tab" if delim == "\t" else delim)



def load_table(path, settings, sheet=""):
    """Liest CSV/TXT/XLSX sowie Tabellen aus Access-/Base-/SQLite-Dateien. Gibt (headers, rows, info) zurück; rows = [(zeilennummer, [werte])]."""
    path = Path(path)
    ext = path.suffix.lower()
    if ext == ".dbf":
        try:
            cols, data = _dbf_read(path, settings.get("encoding", "auto"))
        except HMAError:
            raise
        except Exception as e:
            raise HMAError(tr('DBF-Datei konnte nicht gelesen werden: {0}').format(e))
        rows = [(i, (r + [""] * len(cols))[:len(cols)]) for i, r in data if any(str(x).strip() for x in r)]
        if not rows:
            raise HMAError(tr('Tabelle ist leer: {0}').format(path.name))
        return cols, rows, "dBase (DBF)"
    if ext in DB_FILE_EXT:
        cols, data, tname = db_file_table(path, sheet)
        headers = _unique_headers([str(c).strip() for c in cols])
        rows = [(i, (list(r) + [""] * len(headers))[:len(headers)]) for i, r in enumerate(data, start=2)
                if any(str(x).strip() for x in r)]
        if not rows:
            raise HMAError(tr('Tabelle ist leer: {0}').format(tname))
        return headers, rows, tr('{0}, Tabelle {1}').format(DB_FILE_EXT[ext], tname)
    if ext == ".xls":
        kind = _xls_kind(path)
        if kind == "text":
            raw = path.read_bytes()
            if raw.lstrip()[:1] == b"<":
                raise HMAError(tr('{0} ist keine echte Excel-Datei, sondern eine Webseite (HTML) mit der Endung .xls. Bitte in Excel '
                                  'öffnen und als .xlsx oder .csv speichern.').format(path.name))
            return parse_csv_bytes(raw, settings, path.name)
    if ext in (".xlsx", ".xlsm", ".xls", ".ods"):
        reader = {".xlsx": _xlsx_read, ".xlsm": _xlsx_read, ".xls": _xls_read, ".ods": _ods_read}[ext]
        if ext == ".xls" and kind == "xlsx":
            reader = _xlsx_read
        try:
            table = reader(path, sheet)
        except HMAError:
            raise
        except Exception as e:
            raise HMAError(tr('Die Datei konnte nicht gelesen werden ({0}): {1}').format(path.name, e))
        table = [(n, r) for n, r in table if any(str(x).strip() for x in r)]
        if not table:
            raise HMAError(tr('Tabelle ist leer: {0}').format(path.name))
        headers = _unique_headers([str(h).strip() for h in table[0][1]])
        rows = []
        for n, r in table[1:]:
            r = (r + [""] * len(headers))[:len(headers)]
            rows.append((n, r))
        return headers, rows, {".ods": "LibreOffice Calc", ".xls": "Excel (.xls)"}.get(ext, "Excel")

    return parse_csv_bytes(path.read_bytes(), settings, path.name)

def used_columns(schema):
    m, st = schema["mapping"], schema["settings"]
    view = st.get("out_format") == "view"        # die Felder der Darstellung zählen nur für HMA View
    cols = [(k, m[k]) for k in MAP_KEYS if m.get(k) and m[k] != PREFIX_COL and (view or k not in VIEW_KEYS)]
    if st.get("ref_key_col"):
        cols.append(("ref_key_col", st["ref_key_col"]))
    return cols


def check_schema(schema, headers):
    """Gibt (probleme_erforderlich, probleme_optional) zurück."""
    m = schema["mapping"]
    hs = set(headers)
    req, opt = [], []
    if not m.get("id1"):
        req.append(tr("ID: mindestens Teil 1 wählen"))
    if not m.get("above"):
        req.append(tr("'liegt über': Spalte wählen"))
    for k, col in used_columns(schema):
        if col not in hs:
            label = tr("Verweise bestehen aus") if k == "ref_key_col" else ROLE_LABELS.get(k, k)
            (req if k in ("id1", "above") else opt).append(tr("{0} → '{1}' nicht in der Tabelle").format(label, col))
    for group in DISTINCT_GROUPS:  # dieselbe Spalte für zwei Aufgaben ergibt unsinnige Matrizen
        seen = {}
        for k in group:
            col = m.get(k)
            if col:
                seen.setdefault(col, []).append(ROLE_LABELS[k])
        for col, roles in seen.items():
            if len(roles) > 1:
                req.append(tr("Die Spalte '{0}' ist mehrfach zugeordnet ({1}) – jede Aufgabe braucht ihre eigene Spalte").format(col, tr(' und ').join(roles)))
    return req, opt


def distinct_values(headers, rows, col, schema=None):
    if col == PREFIX_COL:
        st = (schema or default_schema())["settings"]
        try:
            pre = re.compile(st["id_prefix_regex"]) if st["id_prefix_regex"] else None
        except re.error:
            pre = None
        mp = (schema or default_schema())["mapping"]
        idxs = [headers.index(mp[k]) for k in ("id1", "id2", "id3", "id4") if mp.get(k) in headers]
        out = Counter()
        for _, r in rows:
            rid = "_".join(p for p in ((r[i] if i < len(r) else "").strip() for i in idxs) if p)
            mm = pre.match(rid) if pre else None
            out[mm.group(0).rstrip("_") if mm else ""] += 1
        return out
    if col not in headers:
        return Counter()
    i = headers.index(col)
    return Counter((r[i] if i < len(r) else "").strip() for _, r in rows)


def _norm(s):
    return re.sub(r"[^0-9a-zäöüß]", "", s.lower())


def suggest_mapping(headers):
    """Schlägt Spalten vor, in der Reihenfolge der Aliase: exakter Treffer, sonst kürzester Teiltreffer."""
    normed = [(h, _norm(h)) for h in headers]
    out = {}
    for key, aliases in ASSIGN_ALIASES.items():
        for a in aliases:
            na = _norm(a)
            hit = next((h for h, n in normed if n == na), None)
            if not hit and len(na) >= 4 and key not in VIEW_KEYS:
                cands = [(len(n), h) for h, n in normed if na in n]
                hit = min(cands)[1] if cands else None
            if hit:
                out[key] = hit
                break
    return out


# ---------------------------------------------------------------------------
# Hilfsfunktionen für den XML-Aufbau (aus den Originalskripten)
# ---------------------------------------------------------------------------
def indent(elem, level=0):
    i = "\n" + level * "  "
    if len(elem):
        if not elem.text or not elem.text.strip():
            elem.text = i + "  "
        for child in elem:
            indent(child, level + 1)
        if not elem.tail or not elem.tail.strip():
            elem.tail = i
    else:
        if not elem.tail or not elem.tail.strip():
            elem.tail = i


def make_hmcnode(node_id, name, description, node_type, open_flag=False, layer="0"):
    data = ET.Element("data", {"key": "d2"})
    attrs = {"bookmarked": "false", "description": description or "", "id": node_id, "index": "0",
             "layer": layer, "name": name or "", "type": node_type, "valid": "true", "x": "0.0", "y": "0.0"}
    if open_flag:
        attrs["open"] = "true"
    h = ET.Element("hmcnode", attrs)
    h.set("xmlns", "")
    data.append(h)
    return data


def make_hmcedge(edge_type):
    h = ET.Element("hmcedge", {"type": edge_type, "valid": "true"})
    h.set("xmlns", "")
    ET.SubElement(h, "source", {"x": "0.0", "y": "0.0"})
    ET.SubElement(h, "target", {"x": "0.0", "y": "0.0"})
    return h


def se_first(base_id):
    return base_id.split("_", 1)[0]


def se_num(base_id):
    try:
        return int(se_first(base_id))
    except Exception:
        return 10 ** 9


class UnionFind:
    def __init__(self):
        self.parent = {}
        self.rank = {}

    def add(self, x):
        if x not in self.parent:
            self.parent[x] = x
            self.rank[x] = 0

    def find(self, x):
        p = self.parent[x]
        if p != x:
            self.parent[x] = self.find(p)
        return self.parent[x]

    def union(self, a, b):
        ra, rb = self.find(a), self.find(b)
        if ra == rb:
            return
        if self.rank[ra] < self.rank[rb]:
            ra, rb = rb, ra
        self.parent[rb] = ra
        if self.rank[ra] == self.rank[rb]:
            self.rank[ra] += 1


def strongly_connected(adj):
    """Iterativer Tarjan: gibt alle starken Zusammenhangskomponenten zurück."""
    index, low, stack, on, out = {}, {}, [], set(), []
    counter = 0
    nodes = set(adj) | {w for ws in adj.values() for w in ws}
    for root in sorted(nodes):
        if root in index:
            continue
        work = [(root, 0)]
        while work:
            v, pi = work.pop()
            if pi == 0:
                index[v] = low[v] = counter
                counter += 1
                stack.append(v)
                on.add(v)
            nbrs = adj.get(v, [])
            descended = False
            for k in range(pi, len(nbrs)):
                w = nbrs[k]
                if w not in index:
                    work.append((v, k + 1))
                    work.append((w, 0))
                    descended = True
                    break
                elif w in on:
                    low[v] = min(low[v], index[w])
            if descended:
                continue
            if low[v] == index[v]:
                comp = []
                while True:
                    w = stack.pop()
                    on.discard(w)
                    comp.append(w)
                    if w == v:
                        break
                out.append(comp)
            if work:
                u = work[-1][0]
                low[u] = min(low[u], low[v])
    return out


def shortest_cycle(adj, comp):
    """Kürzester Kreis durch die kleinste SE der Komponente (als Liste, Start = Ende)."""
    members = set(comp)
    start = sorted(comp, key=lambda x: (se_num(x), x))[0]
    prev = {}
    queue = [start]
    seen = {start}
    while queue:
        v = queue.pop(0)
        for w in adj.get(v, []):
            if w not in members:
                continue
            if w == start:
                path = [v]
                while path[-1] != start:
                    path.append(prev[path[-1]])
                path.reverse()
                return path + [start]
            if w not in seen:
                seen.add(w)
                prev[w] = v
                queue.append(w)
    return [start]


def verify_hmcx(path):
    """Selbstprüfung der erzeugten .hmcx. Gibt eine Liste von Problemen zurück (leer = in Ordnung)."""
    problems = []
    try:
        with zipfile.ZipFile(path) as zf:
            if sorted(zf.namelist()) != ["matrix.xml", "project.xml"]:
                problems.append(tr("ZIP enthält nicht genau matrix.xml und project.xml"))
            root = ET.fromstring(zf.read("matrix.xml"))
            ET.fromstring(zf.read("project.xml"))
    except Exception as e:
        return [tr('Datei nicht lesbar: {0}').format(e)]
    ns = "{http://graphml.graphdrawing.org/xmlns/graphml}"
    ids = []
    for n in root.iter(ns + "node"):
        nid = n.get("id")
        ids.append(nid)
        h = n.find(f"./{ns}data/hmcnode")
        if h is None or h.get("id") != nid:
            problems.append(tr("hmcnode passt nicht zu node '{0}'").format(nid))
    if any(not i for i in ids):
        problems.append(tr("Node ohne ID"))
    dup = [k for k, v in Counter(ids).items() if v > 1]
    if dup:
        problems.append(tr('{0} doppelte Node-ID(s), z. B. {1}').format(len(dup), dup[0]))
    idset = set(ids)
    n_edges = 0
    for e in root.iter(ns + "edge"):
        n_edges += 1
        if e.get("source") not in idset or e.get("target") not in idset:
            problems.append(tr('Kante {0} verweist auf fehlenden Node').format(e.get('id')))
    for g in root.iter(ns + "graph"):
        if g.get("id") == "g1":
            if g.get("parse.nodes") != str(len(ids)) or g.get("parse.edges") != str(n_edges):
                problems.append(tr("Knoten-/Kantenzahl im Graph-Kopf stimmt nicht"))
    return problems


def ascii_xml(text):
    """Nicht-ASCII-Zeichen als numerische Zeichenreferenzen (&#223;) – unabhängig von der Kodierung lesbar."""
    return text.encode("ascii", "xmlcharrefreplace").decode("ascii")


# ---------------------------------------------------------------------------
# Kern: Tabelle → .hmcx
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Harris Matrix Editor (HME): JSON-Ausgabe samt Layout (Portierung von "Auto-Layout" des HME)
# ---------------------------------------------------------------------------
HME_PHASE_COLORS = ["#ef4444", "#f97316", "#22c55e", "#3b82f6", "#a855f7", "#eab308", "#14b8a6", "#ec4899"]
HME_OBJECT_COLORS = ["#10b981", "#8b5cf6", "#06b6d4", "#f43f5e", "#84cc16", "#f59e0b", "#6366f1", "#0ea5e9"]


_PUNCT_ORDER = " _-,;:!?.'\"()[]{}@*/\\&#%`^+<=>|~$"


def _label_key(s):
    """Sortierschlüssel wie JavaScript localeCompare (ICU): Leerzeichen/Satzzeichen < Ziffern < Buchstaben,
    Groß/Klein erst bei Gleichstand (klein vor groß), Akzente ignoriert."""
    prim = []
    for ch in s:
        for c in unicodedata.normalize("NFD", ch):
            if unicodedata.combining(c):
                continue
            if c in _PUNCT_ORDER:
                prim.append((0, _PUNCT_ORDER.index(c), ""))
            elif c.isdigit():
                prim.append((1, int(c) if c.isascii() else 0, ""))
            elif c.isalpha():
                prim.append((2, 0, c.casefold()))
            else:
                prim.append((0, len(_PUNCT_ORDER), c))
    tert = [(1 if ch.isupper() else 0) for ch in s]
    return prim, tert


# ----------------------------------------------------------------------------------------------------------------
# Third-party notice: HME - Harris Matrix Editor
#
# The function hme_layout() below re-implements the "Auto-Layout" procedure of the Harris Matrix Editor (HME,
# https://github.com/oeai-dac/HME-HarrisMatrixEditor), so that the positions written to the .json file are the
# ones HME itself calculates. HME is licensed under the MIT License:
#
#   MIT License
#
#   Copyright (c) 2026 oeai-dac
#
#   Permission is hereby granted, free of charge, to any person obtaining a copy
#   of this software and associated documentation files (the "Software"), to deal
#   in the Software without restriction, including without limitation the rights
#   to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
#   copies of the Software, and to permit persons to whom the Software is
#   furnished to do so, subject to the following conditions:
#
#   The above copyright notice and this permission notice shall be included in all
#   copies or substantial portions of the Software.
#
#   THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
#   IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
#   FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
#   AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
#   LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
#   OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
#   SOFTWARE.
# ----------------------------------------------------------------------------------------------------------------
def hme_layout(nodes, edges, phases, objects, horizontal_gap=20, vertical_gap=50, phase_gap=70):
    """Berechnet x/y-Positionen genau nach dem Verfahren 'Auto-Layout' des HME (nodes: id, label, phase;
    edges: source (oben) / target (unten); phases: Liste in Reihenfolge von oben nach unten; objects: id, nodeIds).
    Gibt {node_id: (x, y)} zurück."""
    node_h, start_y = 28, 50
    object_gap = horizontal_gap * 3
    label = {n["id"]: n["label"] for n in nodes}
    parents, children = {}, {}
    for e in edges:
        children.setdefault(e["source"], []).append(e["target"])
        parents.setdefault(e["target"], []).append(e["source"])

    def width(nid):
        return max(50, len(re.sub(r"^SU\s*", "", label[nid], flags=re.I)) * 9 + 30)

    node_obj = {}
    for o in objects:
        for nid in o["nodeIds"]:
            node_obj.setdefault(nid, []).append(o["id"])
    obj_by_id = {o["id"]: o for o in objects}

    # 1. Ränge innerhalb jeder Phase (topologisch)
    phase_ids = [p["id"] for p in phases]
    phase_ranks = {}
    for pid in phase_ids:
        ids = [n["id"] for n in nodes if n["phase"] == pid]
        if not ids:
            continue
        idset = set(ids)
        indeg = {i: 0 for i in ids}
        adj = {i: [] for i in ids}
        for e in edges:
            if e["source"] in idset and e["target"] in idset:
                indeg[e["target"]] += 1
                adj[e["source"]].append(e["target"])
        rank = {i: 0 for i in ids}
        queue = [i for i in ids if indeg[i] == 0]
        qi = 0
        while qi < len(queue):
            cur = queue[qi]
            qi += 1
            for t in adj[cur]:
                rank[t] = max(rank[t], rank[cur] + 1)
                indeg[t] -= 1
                if indeg[t] == 0:
                    queue.append(t)
        phase_ranks[pid] = rank
    known = set(phase_ids)
    none_ids = [n["id"] for n in nodes if not n["phase"] or n["phase"] not in known]
    if none_ids:
        phase_ranks["__none__"] = {i: 0 for i in none_ids}
    all_ids = phase_ids + (["__none__"] if "__none__" in phase_ranks else [])

    # 2. Spalten pro Phase
    col_data = {}
    for pid in all_ids:
        ranks = phase_ranks.get(pid)
        if not ranks:
            continue
        max_rank = max([0] + list(ranks.values()))
        obj_ids, loose = [], []
        for nid in ranks:
            ol = node_obj.get(nid)
            if ol:
                if ol[0] not in obj_ids:
                    obj_ids.append(ol[0])
            else:
                loose.append(nid)
        loose.sort(key=lambda i: _label_key(label[i]))

        def obj_min(oid):
            ls = sorted(label[i] for i in obj_by_id[oid]["nodeIds"] if i in label)
            return ls[0] if ls else ""
        obj_ids.sort(key=lambda oid: _label_key(obj_min(oid)))
        columns = []
        for oid in obj_ids:
            by_rank = {}
            for nid in obj_by_id[oid]["nodeIds"]:
                if nid in ranks:
                    by_rank.setdefault(ranks[nid], []).append(nid)
            for lst in by_rank.values():
                lst.sort(key=lambda i: _label_key(label[i]))
            max_w = 0
            for r in range(max_rank + 1):
                lst = by_rank.get(r, [])
                rw = sum(width(i) for i in lst) + horizontal_gap * max(0, len(lst) - 1)
                max_w = max(max_w, rw)
            columns.append({"type": "object", "by_rank": by_rank, "max_w": max_w})
        for nid in loose:
            columns.append({"type": "loose", "by_rank": {ranks[nid]: [nid]}, "max_w": width(nid)})
        col_data[pid] = {"columns": columns, "max_rank": max_rank}

    # 3. Positionen aus gegebener Spaltenreihenfolge
    def compute(orders):
        pos = {}
        cur_y = start_y
        for idx, pid in enumerate(all_ids):
            data = col_data.get(pid)
            if not data:
                continue
            if idx > 0:
                cur_y += phase_gap
            cols = orders.get(pid)
            if not cols:
                continue

            def gap(i):
                nxt = cols[i + 1]
                return object_gap if (cols[i]["type"] == "object" or nxt["type"] == "object") else horizontal_gap
            total = sum(c["max_w"] for c in cols) + sum(gap(i) for i in range(len(cols) - 1))
            x = max(50, 400 - total / 2)
            xs = []
            for i, c in enumerate(cols):
                xs.append(x)
                x += c["max_w"] + (gap(i) if i < len(cols) - 1 else 0)
            y0 = cur_y
            for r in range(data["max_rank"] + 1):
                rank_y = y0 + r * (node_h + vertical_gap)
                for ci, c in enumerate(cols):
                    lst = c["by_rank"].get(r, [])
                    rw = sum(width(i) for i in lst) + horizontal_gap * max(0, len(lst) - 1)
                    nx = xs[ci] + (c["max_w"] - rw) / 2
                    for nid in lst:
                        pos[nid] = (nx, rank_y)
                        nx += width(nid) + horizontal_gap
                cur_y = rank_y + node_h
        return pos

    # 4. Lange Kanten (über 2+ Phasen)
    pidx = {n["id"]: (phase_ids.index(n["phase"]) if n["phase"] in known else -1) for n in nodes}
    long_nodes = set()
    for e in edges:
        a, b = pidx.get(e["source"], -1), pidx.get(e["target"], -1)
        if a >= 0 and b >= 0 and abs(b - a) >= 2:
            long_nodes.add(e["source"])
            long_nodes.add(e["target"])

    def col_ids(c):
        return [i for lst in c["by_rank"].values() for i in lst]

    # 5. Spalten nach Median der verbundenen Nodes sortieren
    def sort_by_median(columns, pos, direction):
        items = []
        for ci, c in enumerate(columns):
            ids = col_ids(c)
            conn = []
            for nid in ids:
                for o in (parents.get(nid, []) if direction == "down" else children.get(nid, [])):
                    if o in pos:
                        conn.append(pos[o][0] + width(o) / 2)
            median = ci * 1000
            if conn:
                conn.sort()
                mid = len(conn) // 2
                median = conn[mid] if len(conn) % 2 == 1 else (conn[mid - 1] + conn[mid]) / 2
            items.append((0 if conn else 1, median, ci, c))
        items.sort(key=lambda t: (t[0], t[1]))
        return [t[3] for t in items]

    # 6. Spalten mit langen Kanten nach außen
    def move_long_outer(columns, pos):
        if len(columns) <= 2:
            return columns
        xs_min, xs_max = float("inf"), float("-inf")
        for c in columns:
            for i in col_ids(c):
                if i in pos:
                    xs_min = min(xs_min, pos[i][0])
                    xs_max = max(xs_max, pos[i][0] + width(i))
        center = (xs_min + xs_max) / 2
        left, right, normal = [], [], []
        for c in columns:
            ids = col_ids(c)
            if any(i in long_nodes for i in ids):
                conn = []
                for nid in ids:
                    for o in children.get(nid, []) + parents.get(nid, []):
                        if o in pos:
                            conn.append(pos[o][0] + width(o) / 2)
                avg = sum(conn) / len(conn) if conn else center
                (left if avg < center else right).append((avg, c))
            else:
                normal.append(c)
        if not left and not right:
            return columns
        left.sort(key=lambda t: t[0])
        right.sort(key=lambda t: -t[0])
        return [t[1] for t in left] + normal + [t[1] for t in right]

    # 7. Mehrere Durchläufe (von oben nach unten und zurück)
    orders = {pid: list(col_data[pid]["columns"]) for pid in all_ids if pid in col_data}
    for _ in range(4):
        pos = compute(orders)
        for pid in all_ids:
            if pid in col_data:
                orders[pid] = sort_by_median(orders[pid], pos, "down")
                pos = compute(orders)
        for pid in reversed(all_ids):
            if pid in col_data:
                orders[pid] = sort_by_median(orders[pid], pos, "up")
                pos = compute(orders)
    final = compute(orders)
    for pid in all_ids:
        if pid in orders:
            orders[pid] = move_long_outer(orders[pid], final)
    return compute(orders)


def hme_depths(ids, above_edges):
    """Stratigraphische Tiefe jeder Unit (längster Weg von oben) und eine topologische Reihenfolge.
    above_edges: (oben, unten). Erwartet zyklenfreie Daten (Zyklen wurden vorher als Fehler gemeldet)."""
    parents = {i: [] for i in ids}
    children = {i: [] for i in ids}
    for s, t in above_edges:
        if s in parents and t in parents:
            parents[t].append(s)
            children[s].append(t)
    indeg = {i: len(parents[i]) for i in ids}
    depth = {i: 0 for i in ids}
    topo = [i for i in sorted(ids) if indeg[i] == 0]
    k = 0
    while k < len(topo):
        cur = topo[k]
        k += 1
        for t in children[cur]:
            depth[t] = max(depth[t], depth[cur] + 1)
            indeg[t] -= 1
            if indeg[t] == 0:
                topo.append(t)
    return depth, topo, parents, children


def hme_phase_order(periods, node_period, above_edges, depth=None):
    """Reihenfolge der Phasen (oben = jünger), aus den Beziehungen zwischen den Gruppen abgeleitet.
    Bei Widersprüchen (Gruppen überlappen sich) entscheidet die mittlere stratigraphische Tiefe.
    Gibt (Liste, Konflikt) zurück."""
    depth = depth or {}
    names = sorted(periods)
    mean = {}
    for p in names:
        ds = [depth[s] for s, q in node_period.items() if q == p and s in depth]
        mean[p] = sum(ds) / len(ds) if ds else 0
    out_e = {p: set() for p in names}
    indeg = {p: 0 for p in names}
    for s, t in above_edges:
        a, b = node_period.get(s), node_period.get(t)
        if a and b and a != b and b not in out_e[a]:
            out_e[a].add(b)
            indeg[b] += 1
    weight = Counter()
    for s, t in above_edges:
        a_, b_ = node_period.get(s), node_period.get(t)
        if a_ and b_ and a_ != b_:
            weight[(a_, b_)] += 1
    order, left, conflict = [], set(names), False
    while left:
        ready = sorted((p for p in left if indeg[p] == 0), key=lambda p: (mean[p], p))
        if not ready:  # Zyklus: die im Mittel höchste Gruppe zuerst
            conflict = True
            ready = [min(left, key=lambda p: (mean[p], p))]
        p = ready[0]
        order.append(p)
        left.discard(p)
        for q in out_e[p]:
            indeg[q] -= 1
    return order, conflict


def hme_assign_undated(order, node_period, depth_topo, parents, children):
    """Units ohne Periode werden stratigraphisch eingeordnet und zu möglichst wenigen Gruppen
    ('unknown-1', 'unknown-2', ...) zusammengefasst, die zwischen zwei datierten Perioden liegen.
    Gibt ({unit: slot}, [belegte Slots aufsteigend], Zahl widersprüchlicher Units) zurück;
    slot s = direkt nach der Periode mit Index s (-1 = vor der ersten)."""
    n_per = len(order)
    idx = {p: i for i, p in enumerate(order)}
    lo, hi = {}, {}
    for v in depth_topo:  # größter Periodenindex aller Vorgänger (oben liegende)
        m = -1
        for p in parents[v]:
            m = max(m, lo[p], idx.get(node_period.get(p), -1))
        lo[v] = m
    for v in reversed(depth_topo):  # kleinster Periodenindex aller Nachfolger (unten liegende)
        m = n_per
        for c in children[v]:
            m = min(m, hi[c], idx.get(node_period.get(c), n_per))
        hi[v] = m
    undated = [v for v in depth_topo if not node_period.get(v)]
    iv, contradict = {}, 0
    for v in undated:
        lft, rgt = lo[v], hi[v] - 1
        if lft > rgt:  # Widerspruch zwischen oben/unten liegenden Perioden
            contradict += 1
            rgt = lft
        iv[v] = (lft, rgt)
    chosen, last = [], -2
    for lft, rgt in sorted(set(iv.values()), key=lambda t: (t[1], t[0])):
        if lft > last:  # kleinste Zahl an Punkten, die jedes Intervall trifft
            chosen.append(rgt)
            last = rgt
    slot = {v: min(c for c in chosen if c >= iv[v][0]) for v in undated}
    return slot, sorted(set(slot.values())), contradict


def build_hme(se_nodes, periods, phases, above_edges, undated_groups=True, type_map=None):
    """HME-Datenstruktur aus den fertigen HMA-Daten. Übergeordnete Gruppe -> Phase, untergeordnete -> Objekt.
    Gibt (Daten, Konflikt, Info) zurück."""
    ids = {sid: str(i) for i, sid in enumerate(sorted(se_nodes, key=lambda x: (se_num(x), x)), start=1)}
    node_period = {sid: info["period_id"] for sid, info in se_nodes.items()}
    edges_pairs = [(s, t) for (s, t, _) in above_edges]
    depth, topo, parents, children = hme_depths(list(se_nodes), edges_pairs)
    order, conflict = hme_phase_order(periods, node_period, edges_pairs, depth)
    n_undated = sum(1 for v in se_nodes if not node_period.get(v))

    def plan(order_):
        """Phasenliste (oben -> unten) und Zuordnung jeder Unit zu einer Phase für eine Periodenreihenfolge."""
        plist, uphase = list(order_), dict(node_period)
        inf = {"undated": 0, "unknown_groups": 0, "contradict": 0}
        if undated_groups and n_undated:
            slot, used, contradict = hme_assign_undated(order_, node_period, topo, parents, children)
            used_names = set(order_)
            names = {}
            for k, s in enumerate(used, start=1):
                nm = f"unknown-{k}"
                while nm in used_names:
                    nm += "_"
                used_names.add(nm)
                names[s] = nm
            plist = ([names[-1]] if -1 in names else [])
            for i, p in enumerate(order_):
                plist.append(p)
                if i in names:
                    plist.append(names[i])
            for v, s in slot.items():
                uphase[v] = names[s]
            inf = {"undated": n_undated, "unknown_groups": len(used), "contradict": contradict}
        pos_ = {p: i for i, p in enumerate(plist)}
        back = sum(1 for s, t in edges_pairs
                   if uphase.get(s) in pos_ and uphase.get(t) in pos_ and pos_[uphase[s]] > pos_[uphase[t]])
        return plist, uphase, inf, back

    best = plan(order)
    if conflict and 1 < len(order) <= 7:
        # Zyklus zwischen den Gruppen: die Reihenfolge wählen, bei der am wenigsten Beziehungen "rückwärts" laufen
        from itertools import permutations
        rank = {p: i for i, p in enumerate(order)}
        best_key = (best[3], 0)
        for perm in permutations(order):
            cand = plan(perm)
            key = (cand[3], sum(abs(i - rank[p]) for i, p in enumerate(perm)))
            if key < best_key:
                best, best_key, order = cand, key, list(perm)
    phase_list, unit_phase, info, _back = best
    ph_id = {p: str(i) for i, p in enumerate(phase_list, start=1)}
    hme_phases = []
    for i, p in enumerate(phase_list):
        color = HME_PHASE_COLORS[order.index(p) % len(HME_PHASE_COLORS)] if p in periods else "#9ca3af"
        hme_phases.append({"id": ph_id[p], "name": p, "color": color})
    obj_names = sorted(phases)
    hme_objects = []
    for i, name in enumerate(obj_names):
        members = [ids[s] for s, inf in sorted(se_nodes.items(), key=lambda kv: (se_num(kv[0]), kv[0]))
                   if inf["phase_id"] == name]
        if members:
            hme_objects.append({"id": str(len(hme_objects) + 1), "name": name,
                                "color": HME_OBJECT_COLORS[i % len(HME_OBJECT_COLORS)], "nodeIds": members})
    nodes = []
    for sid, inf in sorted(se_nodes.items(), key=lambda kv: (se_num(kv[0]), kv[0])):
        desc = " – ".join(x for x in (inf["name"], (inf["description"] or "").replace("\r", "").replace("\n", " ")) if x)
        nodes.append({"id": ids[sid], "label": sid, "description": desc,
                      "type": "interface" if inf["node_type"] == "SURFACE" else (type_map or {}).get(inf.get("kat"), "deposit"),
                      "phase": ph_id.get(unit_phase.get(sid), ""), "x": 0, "y": 0})
    edges = [{"id": f"e{ids[s]}-{ids[t]}", "source": ids[s], "target": ids[t]} for (s, t, _) in above_edges]
    pos = hme_layout(nodes, edges, hme_phases, hme_objects)
    for n in nodes:
        x, y = pos.get(n["id"], (0, 0))
        n["x"], n["y"] = int(round(x)), int(round(y))
    data = {"version": "1.0", "exportDate": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z"),
            "nodes": nodes, "edges": edges, "phases": hme_phases, "objects": hme_objects}
    return data, conflict, info


def verify_hme(path):
    """Selbstprüfung der erzeugten HME-Datei (gleiche Struktur wie die Beispieldatei des HME)."""
    problems = []
    try:
        d = json.loads(Path(path).read_text(encoding="utf-8"))
    except Exception as e:
        return [tr('JSON nicht lesbar: {0}').format(e)]
    for k in ("nodes", "edges", "phases", "objects"):
        if not isinstance(d.get(k), list):
            problems.append(tr("Liste '{0}' fehlt").format(k))
    if problems:
        return problems
    ids = [n.get("id") for n in d["nodes"]]
    if len(set(ids)) != len(ids):
        problems.append(tr("doppelte Node-IDs"))
    idset = set(ids)
    labels = [n.get("label") for n in d["nodes"]]
    if len(set(labels)) != len(labels):
        problems.append(tr("doppelte Labels"))
    for n in d["nodes"]:
        if n.get("type") not in ("layer", "deposit", "fill", "structure", "interface"):
            problems.append(tr('unbekannter Typ bei {0}').format(n.get('label')))
        if not isinstance(n.get("x"), (int, float)) or not isinstance(n.get("y"), (int, float)):
            problems.append(tr('Koordinaten fehlen bei {0}').format(n.get('label')))
    eids = set()
    for e in d["edges"]:
        if e.get("source") not in idset or e.get("target") not in idset or e["source"] == e["target"]:
            problems.append(tr('ungültige Kante {0}').format(e.get('id')))
        if e.get("id") in eids:
            problems.append(tr('doppelte Kanten-ID {0}').format(e.get('id')))
        eids.add(e.get("id"))
    pids = {p.get("id") for p in d["phases"]}
    for n in d["nodes"]:
        if n.get("phase") and n["phase"] not in pids:
            problems.append(tr('Phase von {0} unbekannt').format(n.get('label')))
    for o in d["objects"]:
        if any(i not in idset for i in o.get("nodeIds", [])):
            problems.append(tr('Objekt {0} verweist auf unbekannte Nodes').format(o.get('name')))
    return problems[:10]


# ---------------------------------------------------------------------------
# Voransicht: eigenes Layout (Perioden-Blöcke bzw. Schichten nach stratigraphischer Tiefe) und Szene für den Canvas
# ---------------------------------------------------------------------------
PV_NODE_COLORS = {"deposit": "#9ec5f0", "interface": "#8fd19e", "layer": "#f4d27a", "fill": "#d4b3e8",
                  "structure": "#f0a98a", "tug": "#f2b8b8"}
PV_NODE_NAMES = {"deposit": "Deposit", "interface": "Interface", "layer": "Layer", "fill": "Fill",
                 "structure": "Structure", "tug": "T / G / U"}


def preview_graph(model):
    """Vereinheitlichte Sicht für die Voransicht aus dem Modell von convert(model_only=True):
    {"nodes": {id: {label, name, desc, type, outer, inner, block}}, "above": [(oben, unten)], "contemp": [(a, b)],
    "block_order": [Block, ...] (Perioden von oben nach unten), "block_label": {Block: Anzeigename}}.
    Ein Block ist eine Periode (HME: Phase); Units ohne Periode werden wie beim HME-Export zu 'unknown-N' gebündelt."""
    nodes, above, contemp = {}, [], []
    # Reihenfolge der Perioden und Zuordnung undatierter Units wie im HME-Export
    try:
        real_edges = [e for e in model["above_edges"] if e[0] in model["se_nodes"] and e[1] in model["se_nodes"]]
        data, _conf, _info = build_hme(model["se_nodes"], model["periods"], model["phases"], real_edges,
                                       undated_groups=(model["hme_undated"] if model["out_format"] == "hme" else True),
                                       type_map=model["hme_types"])
    except Exception:
        data = None
    block_of, order, label_of = {}, [], {}
    if not data and model["out_format"] != "hme":   # Notfall: Perioden alphabetisch, damit die Übergruppen erhalten bleiben
        order = sorted(model["periods"])
        label_of = {p: p for p in order}
    if data:
        ph = {p["id"]: p["name"] for p in data["phases"]}
        order = [p["name"] for p in data["phases"]]
        for n in data["nodes"]:
            block_of[n["label"]] = ph.get(n["phase"], "")
        for nm in order:
            if nm in model["periods"] or model["out_format"] == "hme":
                label_of[nm] = nm
            else:
                label_of[nm] = tr("ohne Periode ") + nm.rsplit("-", 1)[-1].rstrip("_")
    if model["out_format"] == "hme":
        lab = {n["id"]: n["label"] for n in data["nodes"]}
        obj_of = {}
        for o in data["objects"]:
            for nid in o["nodeIds"]:
                obj_of[nid] = o["name"]
        for n in data["nodes"]:
            nodes[n["label"]] = {"label": n["label"], "name": "", "desc": n["description"], "type": n["type"],
                                 "outer": ph.get(n["phase"], ""), "inner": obj_of.get(n["id"], ""),
                                 "block": ph.get(n["phase"], ""),
                                 "ident": model.get("idents", {}).get(n["label"], [])}
        above = [(lab[e["source"]], lab[e["target"]]) for e in data["edges"]]
        return {"nodes": nodes, "above": above, "contemp": [], "block_order": order, "block_label": label_of,
                "format": "hme"}
    for sid, inf in model["se_nodes"].items():
        nodes[sid] = {"label": sid, "name": inf["name"] or "", "desc": inf["description"] or "",
                      "type": "interface" if inf["node_type"] == "SURFACE" else "deposit",
                      "outer": inf["period_id"] or "", "inner": inf["phase_id"] or "",
                      "block": inf["period_id"] or block_of.get(sid, ""),
                      "ident": model.get("idents", {}).get(sid, [])}
    for k, (_ttype, tname, _layer) in model["tug_nodes"].items():
        nodes[k] = {"label": k, "name": tname, "desc": "", "type": "tug", "outer": "", "inner": "", "block": "@" + k}
    above = [(s, t) for (s, t, _) in model["above_edges"] if s in nodes and t in nodes]
    seen = set()
    for a, b, _ in model["zeitgleich_edges"]:
        key = tuple(sorted((a, b)))
        if a in nodes and b in nodes and key not in seen:
            seen.add(key)
            contemp.append((a, b))
    full_order = (["@T"] if "T" in model["tug_nodes"] else []) + order + \
                 [f"@{k}" for k in "UG" if k in model["tug_nodes"]]
    return {"nodes": nodes, "above": above, "contemp": contemp, "block_order": full_order if order or
            model["tug_nodes"] else [], "block_label": label_of, "format": "hmc"}


def pv_list(items, limit=12):
    items = list(items)
    if not items:
        return "–"
    s = ", ".join(items[:limit])
    return s + (f", … (+{len(items) - limit})" if len(items) > limit else "")


def pv_hover_text(n):
    """Stratigraphische Kurzinfo einer Unit (Hover in der Voransicht)."""
    return (tr('{0}\nliegt_unter: {1}\nliegt_ueber: {2}\nzeitgleich_mit: {3}\nident_mit: {4}').format(n['full'], pv_list(n['under']), pv_list(n['over']), pv_list(n['contemp']), pv_list(n['ident'])))


def pv_common_prefix(labels):
    """Gemeinsamer Anfang der Beschriftungen (bis einschließlich eines Trennzeichens), wenn ihn die meisten haben."""
    labels = [l for l in labels if l]
    if len(labels) < 3:
        return ""
    cnt = Counter()
    for l in labels:
        for m in re.finditer(r"[_\-. /]", l):
            cnt[l[:m.end()]] += 1
    cands = [p for p, c in cnt.items() if c >= 0.6 * len(labels)]
    return max(cands, key=len) if cands else ""


def pv_fit_label(label, width_px, char_px, prefix=""):
    """Kürzt eine Beschriftung, damit sie in die Breite passt: erst den gemeinsamen Anfang (prefix) durch '…'
    ersetzen, dann hinten mit '…' kürzen."""
    maxc = int((width_px - 8) / char_px)
    if maxc < 2:
        return ""
    if len(label) <= maxc:
        return label
    if prefix and label.startswith(prefix) and len(label) > len(prefix):
        label = "…" + label[len(prefix):]
        if len(label) <= maxc:
            return label
    return label[:max(1, maxc - 1)] + "…"


PV_ROW_BLOCK_GAP = 76   # Mindestabstand zwischen zwei Perioden-Blöcken
HV_UI_FONT = "Arial" if sys.platform in ("win32", "darwin") else "Liberation Sans"
PV_MODES = {"auto": tr("Automatisch"), "blocks": tr("Perioden-Blöcke"), "depth": tr("Strikt nach Tiefe"), "bands": "HMA View"}


class _PvBlock:
    """Baustein im Gruppenbaum: Unit (kind 'node') oder Gruppe (kind 'group', level 0 = übergeordnet, 1 = unter)."""
    __slots__ = ("kind", "level", "name", "id", "children", "lo", "hi", "ids", "lanes", "w", "left", "pad_x")

    def __init__(self, kind, level=0, name="", nid=None):
        self.kind, self.level, self.name, self.id = kind, level, name, nid
        self.children, self.lo, self.hi, self.ids = [], 0, 0, []
        self.lanes, self.w, self.left = [], 0.0, 0.0
        self.pad_x = {0: 14, 1: 7}.get(level, 0) if kind == "group" else 0


def _pv_make_rep(ids, pairs, edges=()):
    """Zeitgleiche Units zu Klassen zusammenfassen (Union-Find). Eine zeitgleich-Beziehung wird nur übernommen, wenn
    sie der Stratigraphie nicht widerspricht, d. h. keine der beiden Klassen liegt direkt oder über Dritte über der
    anderen; solche Paare werden übersprungen. Gibt ({unit: Klasse}, Zahl übersprungener Paare) zurück."""
    uf = {i: i for i in ids}

    def find(x):
        while uf[x] != x:
            uf[x] = uf[uf[x]]
            x = uf[x]
        return x
    succ = {i: set() for i in ids}  # Klasse -> Nachfolger (liegt darunter); Einträge werden über find() aufgelöst
    for s, t in edges:
        if s in uf and t in uf and s != t:
            succ[s].add(t)

    def reaches(a, b):
        stack, seen = [a], {a}
        while stack:
            for y in succ[stack.pop()]:
                y = find(y)
                if y == b:
                    return True
                if y not in seen:
                    seen.add(y)
                    stack.append(y)
        return False
    skipped = 0
    todo = sorted({tuple(sorted(p, key=lambda x: (se_num(x), x))) for p in pairs if p[0] in uf and p[1] in uf},
                  key=lambda p: (se_num(p[0]), p[0], se_num(p[1]), p[1]))
    for a, b in todo:
        ra, rb = find(a), find(b)
        if ra == rb:
            continue
        if reaches(ra, rb) or reaches(rb, ra):
            skipped += 1
            continue
        uf[rb] = ra
        succ[ra] |= succ[rb]
        succ[rb] = set()
    return {i: find(i) for i in ids}, skipped


def _pv_rank(ids, edges, contemp):
    """Zeile jeder Unit = längster Weg von oben; zeitgleiche Units auf gleicher Höhe, Quellen dicht an ihren
    Nachfolgern. Zyklen werden toleriert: Kanten, die gegen die gefundene Reihenfolge laufen, zählen nicht
    (werden später als Rückwärtskanten gezeichnet). Gibt ({unit: zeile ab 0}, Zahl Rückwärtskanten, Zahl
    zeitgleich-Paare, die der Stratigraphie widersprechen und deshalb nicht auf gleicher Höhe liegen) zurück."""
    rep, n_skipped = _pv_make_rep(ids, contemp, edges)  # widersprüchliche zeitgleich-Paare werden nicht angeglichen
    classes = sorted(set(rep.values()), key=lambda x: (se_num(x), x))
    succ = {c: set() for c in classes}
    pred = {c: set() for c in classes}
    for s, t in edges:
        a, b = rep[s], rep[t]
        if a != b:
            succ[a].add(b)
            pred[b].add(a)
    deg = {c: len(pred[c]) for c in classes}
    ready = [c for c in classes if deg[c] == 0]
    queued, order, qi = set(ready), [], 0
    while len(order) < len(classes):
        if qi >= len(ready):  # Zyklus: die Klasse mit den wenigsten offenen Vorgängern zuerst
            c = min((c for c in classes if c not in queued), key=lambda c: (deg[c], se_num(c), c))
            ready.append(c)
            queued.add(c)
        c = ready[qi]
        qi += 1
        order.append(c)
        for d in succ[c]:
            deg[d] -= 1
            if deg[d] == 0 and d not in queued:
                ready.append(d)
                queued.add(d)
    pos = {c: k for k, c in enumerate(order)}
    depth = {c: 0 for c in classes}
    n_back = 0
    for c in order:
        for d in succ[c]:
            if pos[d] > pos[c]:
                depth[d] = max(depth[d], depth[c] + 1)
            else:
                n_back += 1
    for c in reversed(order):
        fw = [d for d in succ[c] if pos[d] > pos[c]]
        if fw and not any(pos[p] < pos[c] for p in pred[c]):
            depth[c] = min(depth[d] for d in fw) - 1
    out = {i: depth[rep[i]] for i in ids}
    lo = min(out.values())
    return {i: r - lo for i, r in out.items()}, n_back, n_skipped


def layout_preview(g, mode="auto"):
    """Berechnet die Szene. mode 'blocks': Perioden (Phasen) liegen als Blöcke übereinander (wie im HME bzw. HMC),
    innerhalb eines Blocks gilt die lokale stratigraphische Tiefe. mode 'depth': alle Units strikt nach
    stratigraphischer Tiefe. Gruppen sind überschneidungsfreie Kästen, Kanten verlaufen nur waagerecht/senkrecht."""
    from bisect import bisect_right
    nodes, above, contemp = g["nodes"], g["above"], g["contemp"]
    ids = sorted(nodes, key=lambda x: (se_num(x), x))
    if not ids:
        return {"w": 200, "h": 100, "groups": [], "nodes": [], "edges": [], "types": [], "prefix": "",
                "mode": "depth", "n_back": 0}
    if mode == "auto" or mode not in ("blocks", "depth"):
        # HME stapelt Phasen als Blöcke übereinander; die HMC-Voransicht bleibt standardmäßig strikt nach Tiefe
        mode = "blocks" if g.get("block_order") and g.get("format") == "hme" else "depth"
    if mode == "blocks" and not g.get("block_order"):
        mode = "depth"

    # --- Zeilen (Ränge) ---
    block_starts = set()
    n_skip = 0
    if mode == "blocks":
        keys = list(g["block_order"])
        for i in ids:
            k = nodes[i].get("block")
            if k not in keys:
                keys.append(k)
        used = [k for k in keys if any(nodes[i].get("block") == k for i in ids)]
        rank, off = {}, 0
        for bk in used:
            bids = [i for i in ids if nodes[i].get("block") == bk]
            bset = set(bids)
            rk, _nb, nsk = _pv_rank(bids, [(s, t) for s, t in above if s in bset and t in bset],
                                    [(a, b) for a, b in contemp if a in bset and b in bset])
            n_skip += nsk
            if off:
                block_starts.add(off)
            for i in bids:
                rank[i] = off + rk[i]
            off += max(rk.values()) + 1
        n_skip += sum(1 for a, b in contemp if nodes[a].get("block") != nodes[b].get("block"))  # über Blöcke hinweg
        outer_of = {i: g.get("block_label", {}).get(nodes[i].get("block"), "") for i in ids}
    else:
        rank, _nb, n_skip = _pv_rank(ids, above, contemp)
        outer_of = {i: nodes[i]["outer"] for i in ids}
    n_layers = max(rank.values()) + 1
    n_back = sum(1 for s, t in above if rank[s] >= rank[t])

    width = {i: min(150, max(44, 6.6 * min(len(nodes[i]["label"]), 22) + 16)) for i in ids}
    parents = {i: [] for i in ids}
    children_of = {i: [] for i in ids}
    for s, t in above:
        parents[t].append(s)
        children_of[s].append(t)
    neigh = {i: parents[i] + children_of[i] for i in ids}

    # --- Gruppenbaum ---
    root = _PvBlock("group", level=-1)
    outer_b, inner_b = {}, {}
    for i in ids:
        o, n = outer_of[i], nodes[i]["inner"]
        leaf = _PvBlock("node", nid=i)
        leaf.lo = leaf.hi = rank[i]
        leaf.ids = [i]
        leaf.w = width[i]
        if o and o not in outer_b:
            outer_b[o] = _PvBlock("group", 0, o)
            root.children.append(outer_b[o])
        if o and n:
            if (o, n) not in inner_b:
                inner_b[(o, n)] = _PvBlock("group", 1, n)
                outer_b[o].children.append(inner_b[(o, n)])
            inner_b[(o, n)].children.append(leaf)
        elif o:
            outer_b[o].children.append(leaf)
        elif n:
            if (None, n) not in inner_b:
                inner_b[(None, n)] = _PvBlock("group", 1, n)
                root.children.append(inner_b[(None, n)])
            inner_b[(None, n)].children.append(leaf)
        else:
            root.children.append(leaf)
    all_groups = []

    def measure(b):
        if b.kind == "node":
            return
        for c in b.children:
            measure(c)
        b.lo = min(c.lo for c in b.children)
        b.hi = max(c.hi for c in b.children)
        b.ids = [i for c in b.children for i in c.ids]
        if b.level >= 0:
            all_groups.append(b)
    measure(root)

    def assign_lanes(b):
        """Kinder in Spuren: Kinder in derselben Spur haben getrennte Zeilenbereiche (also nie nebeneinander)."""
        if b.kind == "node":
            return
        lanes, last_hi, where = [], [], {}
        for c in sorted(b.children, key=lambda c: (c.lo, -c.hi, c.name or "", c.id or "")):
            cand = [k for k in range(len(lanes)) if last_hi[k] < c.lo]
            pick = None
            if cand:
                hits = {k: 0 for k in cand}
                for i in c.ids:
                    for p in parents[i]:
                        if where.get(p) in hits:
                            hits[where[p]] += 1
                pick = max(cand, key=lambda k: (hits[k], last_hi[k], -k))
            if pick is None:
                lanes.append([])
                last_hi.append(-1)
                pick = len(lanes) - 1
            lanes[pick].append(c)
            last_hi[pick] = c.hi
            for i in c.ids:
                where[i] = pick
        b.lanes = lanes
        for c in b.children:
            assign_lanes(c)
    assign_lanes(root)

    gap = 12

    def size(b):
        if b.kind == "node":
            return b.w
        lane_w = [max(size(c) for c in lane) for lane in b.lanes]
        b.w = 2 * b.pad_x + sum(lane_w) + gap * (len(lane_w) - 1)
        return b.w
    size(root)

    xc_of = {}
    block_off = {}

    def place(b, left):
        b.left = left
        if b.kind == "node":
            xc_of[b.id] = left + b.w / 2
            return
        x0 = left + b.pad_x
        for lane in b.lanes:
            lw = max(c.w for c in lane)
            for c in lane:
                cl = x0 + (lw - c.w) / 2
                if b is root and mode == "blocks":  # Blöcke zu ihren Nachbarn hin verschieben (im Rahmen der Breite)
                    cl = min(max(cl + block_off.get(id(c), 0.0), x0), x0 + lw - c.w)
                place(c, cl)
            x0 += lw + gap

    def reorder(b):
        """Spuren nach dem Schwerpunkt ihrer Nachbarn (außerhalb der Spur) sortieren."""
        changed = False
        if b.kind == "group" and len(b.lanes) > 1:
            keys = []
            for k, lane in enumerate(b.lanes):
                mine = {i for c in lane for i in c.ids}
                pos = [xc_of[i] for i in mine]
                cur = sum(pos) / len(pos)
                nb = [xc_of[n] for i in mine for n in neigh[i] if n not in mine]
                keys.append((sum(nb) / len(nb) if nb else cur, k))
            order = sorted(range(len(keys)), key=lambda k: keys[k])
            if order != list(range(len(order))):
                b.lanes = [b.lanes[k] for k in order]
                changed = True
        for c in b.children:
            changed = reorder(c) or changed
        return changed

    place(root, 0.0)
    for _ in range(10):
        if not reorder(root):
            break
        place(root, 0.0)
    if mode == "blocks" and len(root.children) > 1:
        for _ in range(8):
            for c in root.children:
                mine = set(c.ids)
                d = [xc_of[n] - xc_of[i] for i in c.ids for n in neigh[i] if n not in mine]
                if d:
                    block_off[id(c)] = block_off.get(id(c), 0.0) + 0.5 * (sum(d) / len(d))
            place(root, 0.0)
            reorder(root)
            place(root, 0.0)

    margin = 30
    shift = margin + 6
    x = {i: xc_of[i] + shift for i in ids}

    # --- Kanten (nur waagerecht/senkrecht): Korridore für lange Kanten ---
    layer_iv = [[] for _ in range(n_layers)]
    for i in ids:
        layer_iv[rank[i]].append((x[i] - width[i] / 2, x[i] + width[i] / 2))
    lefts, rights = [], []
    for r in range(n_layers):
        layer_iv[r].sort()
        lefts.append([a for a, _ in layer_iv[r]])
        rights.append([b for _, b in layer_iv[r]])
    PAD = 5.0

    def blocked(xv, r0, r1):
        for r in range(r0, r1 + 1):
            k = bisect_right(lefts[r], xv + PAD) - 1
            if k >= 0 and rights[r][k] >= xv - PAD:
                return True
        return False

    corr = {}

    def conflict(xv, ru, rl, s, t):
        b0 = int(xv // 6)
        for bk in (b0 - 1, b0, b0 + 1):
            for (cx, a, b, cs, ct) in corr.get(bk, ()):
                if abs(cx - xv) < 6 and a < rl and ru < b and cs != s and ct != t:
                    return True
        return False

    # Geometrie je Kante in "oben -> unten"-Richtung (u = obere, l = untere Unit); Rückwärtskanten (rank[s] > rank[t])
    # werden später umgedreht, Kanten zwischen gleich hohen Units laufen unten herum.
    geo = []
    for (s, t) in above:
        if rank[s] < rank[t]:
            geo.append((s, t, False))
        elif rank[s] > rank[t]:
            geo.append((t, s, True))
        else:
            geo.append((s, t, None))
    xcor = {}
    for k in sorted(range(len(above)), key=lambda k: -abs(rank[above[k][1]] - rank[above[k][0]])):
        u, lo_, rev = geo[k]
        if rev is None:
            continue
        ru, rl = rank[u], rank[lo_]
        if rl - ru <= 1:
            continue
        xs, xt = x[u], x[lo_]
        pick = None
        tried = [xs, xt]
        for d in range(6, 600, 6):
            tried += [xs - d, xs + d, xt - d, xt + d]
        order = sorted(range(len(tried)), key=lambda q: (abs(xs - tried[q]) + abs(xt - tried[q]), q))
        for q in order:
            cx = tried[q]
            if not blocked(cx, ru + 1, rl - 1) and not conflict(cx, ru, rl, u, lo_):
                pick = cx
                break
        if pick is None:
            pick = xs
        xcor[k] = pick
        corr.setdefault(int(pick // 6), []).append((pick, ru, rl, u, lo_))

    segs = {}
    for k, (u, lo_, rev) in enumerate(geo):
        ru, rl = rank[u], rank[lo_]
        xs, xt = x[u], x[lo_]
        if rev is None:                      # gleiche Zeile: unten herum
            segs.setdefault(ru, []).append([min(xs, xt), max(xs, xt), {("s", u), ("s", lo_)}, k, "S", 0])
        elif rl - ru <= 1:
            if xs != xt:
                segs.setdefault(ru, []).append([min(xs, xt), max(xs, xt), {("s", u), ("t", lo_)}, k, "M", 0])
        else:
            xc = xcor[k]
            if xc != xs:
                segs.setdefault(ru, []).append([min(xs, xc), max(xs, xc), {("s", u)}, k, "A", 0])
            if xc != xt:
                segs.setdefault(rl - 1, []).append([min(xc, xt), max(xc, xt), {("t", lo_)}, k, "B", 0])
    gap_tracks = [0] * max(1, n_layers)
    track_of = {}
    for g_, lst in segs.items():
        lst.sort(key=lambda sg: (sg[0], sg[1]))
        tracks = []
        for sg in lst:
            placed = False
            for ti, tr in enumerate(tracks):
                if all(sg[0] > o[1] + 4 or sg[1] < o[0] - 4 or (sg[2] & o[2]) for o in tr):
                    tr.append(sg)
                    track_of[(sg[3], sg[4])] = ti
                    placed = True
                    break
            if not placed:
                tracks.append([sg])
                track_of[(sg[3], sg[4])] = len(tracks) - 1
        gap_tracks[g_] = len(tracks)

    node_h, step, lead = 22, 6, 11
    gap_h = []
    for r in range(max(1, n_layers)):
        h_ = max(44, 2 * lead + step * max(0, gap_tracks[r] - 1))
        if (r + 1) in block_starts:
            h_ = max(h_, PV_ROW_BLOCK_GAP)
        gap_h.append(h_)
    ytop = [margin + 22]
    for r in range(n_layers - 1):
        ytop.append(ytop[-1] + node_h + gap_h[r])

    def track_y(gap_idx, ti):
        return ytop[gap_idx] + node_h + lead + step * ti

    edges = []
    for k, (s, t) in enumerate(above):
        u, lo_, rev = geo[k]
        ru, rl = rank[u], rank[lo_]
        xs, xt = x[u], x[lo_]
        pts = [(xs, ytop[ru] + node_h)]
        if rev is None:
            ya = track_y(ru, track_of[(k, "S")])
            pts += [(xs, ya), (xt, ya), (xt, ytop[rl] + node_h)]
        else:
            if rl - ru <= 1:
                if xs != xt:
                    ya = track_y(ru, track_of[(k, "M")])
                    pts += [(xs, ya), (xt, ya)]
            else:
                xc = xcor[k]
                if xc != xs:
                    ya = track_y(ru, track_of[(k, "A")])
                    pts += [(xs, ya), (xc, ya)]
                if xc != xt:
                    yb = track_y(rl - 1, track_of[(k, "B")])
                    pts += [(xc, yb), (xt, yb)]
            pts.append((xt, ytop[rl]))
        clean = [pts[0]]
        for p in pts[1:]:
            if p != clean[-1]:
                clean.append(p)
        if rev:
            clean.reverse()
        edges.append({"s": s, "t": t, "pts": clean, "kind": "above", "back": rev is not None})
    for a, b in contemp:
        if x[a] > x[b]:
            a, b = b, a
        if rank[a] == rank[b]:
            yy = ytop[rank[a]] + node_h / 2
            pts = [(x[a] + width[a] / 2, yy), (x[b] - width[b] / 2, yy)]
        else:
            pts = [(x[a], ytop[rank[a]] + node_h / 2), (x[b], ytop[rank[b]] + node_h / 2)]
        edges.append({"s": a, "t": b, "pts": pts, "kind": "contemp", "back": False, "clash": rank[a] != rank[b]})

    scene_nodes = []
    for i in ids:
        nd = nodes[i]
        scene_nodes.append({"id": i, "x": x[i] - width[i] / 2, "y": ytop[rank[i]], "w": width[i], "h": node_h,
                            "label": nd["label"], "type": nd["type"], "full": nd["label"], "name": nd["name"],
                            "desc": nd["desc"], "outer": nd["outer"], "inner": nd["inner"],
                            "over": sorted(children_of[i], key=lambda v: (se_num(v), v)),
                            "under": sorted(parents[i], key=lambda v: (se_num(v), v)),
                            "contemp": sorted({b for a, b in contemp if a == i} | {a for a, b in contemp if b == i},
                                              key=lambda v: (se_num(v), v)),
                            "ident": list(nd.get("ident") or [])})
    groups = []
    for b in all_groups:
        ptop, pbot = (20, 10) if b.level == 0 else (15, 6)
        y0, y1 = ytop[b.lo] - ptop, ytop[b.hi] + node_h + pbot
        groups.append({"x": b.left + shift, "y": y0, "w": b.w, "h": y1 - y0, "label": b.name, "level": b.level})
    if mode == "blocks":  # Perioden als durchgehende Bänder gleicher Breite
        l0 = [g_ for g_ in groups if g_["level"] == 0]
        if l0:
            x0_ = min(g_["x"] for g_ in l0)
            x1_ = max(g_["x"] + g_["w"] for g_ in l0)
            for g_ in l0:
                g_["x"], g_["w"] = x0_, x1_ - x0_
    groups.sort(key=lambda g_: g_["level"])
    tot_w = max([n["x"] + n["w"] for n in scene_nodes] + [g_["x"] + g_["w"] for g_ in groups]
                + [p[0] for e in edges for p in e["pts"]]) + margin
    tot_h = max([n["y"] + n["h"] for n in scene_nodes] + [g_["y"] + g_["h"] for g_ in groups]
                + [p[1] for e in edges for p in e["pts"]]) + margin
    used_types = [t for t in PV_NODE_NAMES if any(n["type"] == t for n in scene_nodes)]
    return {"w": tot_w, "h": tot_h, "groups": groups, "nodes": scene_nodes, "edges": edges, "types": used_types,
            "prefix": pv_common_prefix([n["label"] for n in scene_nodes]), "mode": mode, "n_back": n_back, "n_contemp_conflict": n_skip}


# ---------------------------------------------------------------------------
# HMA View: Bänder, Gruppenrahmen, Überspring-Bögen; Ausgabe als PDF, SVG und PNG (nur Standardbibliothek)
# ---------------------------------------------------------------------------
class HvNode:
    def __init__(self, id, lines, phase, kind="deposit", color="#9298a0", undated=False, group="", shape="rect", lane=0):
        self.id, self.lines, self.phase, self.kind, self.color = id, lines, phase, kind, color
        self.undated, self.group, self.shape, self.lane = undated, group, shape, lane
        self.foot = {}                            # Fußnoten: {"foot_black": Nummer, "foot_white": Nummer}


HV_SAME_GAP = 28                                # Abstand zeitgleicher Kästen (Platz für die Verbindung)
HV_LANE_GAP, HV_LANE_HEAD = 30, 34            # Luft neben einer Spaltengrenze, Höhe der Spaltenköpfe
HV_CHAR, HV_LINE, HV_BOX, HV_TRACK, HV_HOP, HV_PORT, HV_PAD = 7.3, 15, 26, 11, 4.5, 12, 8


def _hv_topo(nodes, succ):
    indeg = {n: 0 for n in nodes}
    for n in nodes:
        for m in succ[n]:
            indeg[m] += 1
    todo, out = [n for n in nodes if not indeg[n]], []
    while todo:
        n = todo.pop()
        out.append(n)
        for m in succ[n]:
            indeg[m] -= 1
            if not indeg[m]:
                todo.append(m)
    if len(out) != len(nodes):
        raise HMAError(tr("Zirkel: Beziehungen und 'zeitgleich' widersprechen sich ({0}).").format(
            pv_list(sorted(str(n) for n in set(nodes) - set(out)))))
    return out


def _hv_reduce(ids, edges, rep=None):
    """Redundante 'liegt über'-Beziehungen nur für die Zeichnung entfernen (transitive Reduktion).
    rep: {Unit: Vertreter}; idente Units, die als mehrere Kästen gezeichnet werden, zählen dabei als eine."""
    g = lambda i: (rep or {}).get(i, i)
    ids = list(dict.fromkeys(g(i) for i in ids))
    succ = {n: set() for n in ids}
    for a, b in edges:
        succ[g(a)].add(g(b))
    below = {}
    for n in reversed(_hv_topo(ids, succ)):
        below[n] = set().union(*(below[m] | {m} for m in succ[n])) if succ[n] else set()
    keep = {(a, b) for a in ids for b in succ[a] if not any(b in below[c] for c in succ[a] if c != b)}
    return {(a, b) for a, b in edges if (g(a), g(b)) in keep}


def _hv_pav(want, weight, dist):
    """Lage mit Mindestabständen, die den Wunschlagen am nächsten kommt."""
    off, s = [], 0.0
    for i in range(len(want)):
        if i:
            s += dist[i - 1]
        off.append(s)
    blocks = []
    for i, w in enumerate(want):
        blocks.append([weight[i] * (w - off[i]), weight[i], 1])
        while len(blocks) > 1 and blocks[-2][0] / blocks[-2][1] > blocks[-1][0] / blocks[-1][1]:
            b = blocks.pop()
            for k in range(3):
                blocks[-1][k] += b[k]
    res = []
    for sw, w, n in blocks:
        res += [sw / w] * n
    return [r + o for r, o in zip(res, off)]


def hv_check(lay):
    """Selbstprüfung: Zahl der übereinander liegenden fremden Linien und der Linien durch Kästen."""
    from bisect import bisect_left
    n = 0
    vs, hs = (sorted((q, min(a, b), max(a, b), k) for q, a, b, k in lay[w]) for w in ("vert", "horiz"))
    for L in (vs, hs):
        for i, p in enumerate(L):
            for q in L[i + 1:]:
                if q[0] - p[0] > .8:
                    break
                n += p[3] != q[3] and min(p[2], q[2]) - max(p[1], q[1]) > .8
    for L, a, b in ((vs, 0, 1), (hs, 1, 0)):
        at = [p[0] for p in L]
        for bx in lay["boxes"].values():
            for q in L[bisect_left(at, bx[a] + .5):bisect_left(at, bx[a] + bx[a + 2] - .5)]:
                n += q[0] > bx[a] + .5 and min(q[2], bx[b] + bx[b + 2]) - max(q[1], bx[b]) > .8
    return n


def hv_layout(nodes, above, same, phases, heads=(), ident=()):
    """Anordnung berechnen. ident: Gruppen identer Units, die als mehrere Kästen gezeichnet werden.
    'ident' und 'zeitgleich' verlaufen nur waagrecht. Steht ein fremder Kasten dazwischen, bekommen die verbundenen
    Units eine eigene Reihe. Die Selbstprüfung löst höchstens zwei neue Anläufe aus. Gleiche Daten, gleiches Bild."""
    best, sub, seed, hint = None, {}, 1, None
    for _ in range(14):
        lay = _hv_layout(nodes, above, same, phases, seed, heads, ident, sub, hint)
        lay["overlap"] = hv_check(lay)
        hint = lay.pop("order")
        if best is None or (len(lay["blocked"]), lay["overlap"]) < (len(best["blocked"]), best["overlap"]):
            best = lay
        if lay["blocked"]:
            for free, blocked in lay["blocked"]:  # free: in der Reihe stehen auch andere Kästen
                for c in blocked if free else blocked[1:]:
                    sub[c] = sub.get(c, 0) + 1
        elif lay["overlap"] and seed < 6:
            seed += 1
        else:
            break
    return best


def _hv_layout(nodes, above, same, phases, seed, heads, ident, sub, hint):
    """heads: Mindestbreite je Spalte; sub: {Reihe zeitgleicher Units: Unterreihe}; hint: Reihenfolge des letzten Anlaufs."""
    import random
    from bisect import bisect_left, bisect_right, insort
    N = {n.id: n for n in nodes}
    rep = {m: g[0] for g in ident for m in g}
    above = _hv_reduce(N, above, rep)
    # 1. Gleichzeitige Units bekommen dieselbe Ebene; je Objekt und Spalte bilden sie einen gemeinsamen Baustein
    comp, rows_of, nb = {}, {}, {n: set() for n in N}
    for a, b in set(same) | {(a, b) for g in ident for a, b in zip(g, g[1:])}:
        nb[a].add(b)
        nb[b].add(a)
    order_in = {n.id: i for i, n in enumerate(nodes)}
    for n in N:
        if n in comp:
            continue
        stack, c = [n], []
        comp[n] = n
        while stack:
            m = stack.pop()
            c.append(m)
            for k in sorted(nb[m]):
                if k not in comp:
                    comp[k] = n
                    stack.append(k)
        rows_of[n] = sorted(c, key=order_in.get)
    succ, pred = {c: set() for c in rows_of}, {c: set() for c in rows_of}
    for a, b in sorted(above):
        if comp[a] == comp[b]:
            raise HMAError(tr("{0} liegt über {1}, beide gelten aber als zeitgleich.").format(a, b))
        succ[comp[a]].add(comp[b])
        pred[comp[b]].add(comp[a])
    succ = {c: sorted(v) for c, v in succ.items()}
    topo = _hv_topo(list(rows_of), succ)
    ph = {c: N[c].phase for c in rows_of}
    # 2. Reihen je Band
    row, row_phase = {}, []
    for p in phases:
        inside = [c for c in topo if ph[c] == p]
        if not inside:
            continue
        lev = {}
        for c in reversed(inside):
            lev[c] = max([lev[d] + 1 for d in succ[c] if ph[d] == p], default=0)
        for c in inside:                          # ohne Unterbau in der Phase: gleich unter den Nachbarn
            ups_ = [lev[d] for d in pred[c] if ph[d] == p]
            if ups_ and not any(ph[d] == p for d in succ[c]):
                lev[c] = min(ups_) - 1
        base, keys = len(row_phase), sorted({(-lev[c], sub.get(c, 0)) for c in inside})
        for c in inside:
            row[c] = base + keys.index((-lev[c], sub.get(c, 0)))
        row_phase += [p] * len(keys)
    R = len(row_phase)
    # 3. Netze: Units derselben Spalte mit genau denselben Zielen teilen sich EINE Linie (eindeutig, spart Kreuzungen)
    ids, idx = list(N), {n: i for i, n in enumerate(N)}
    rw, ln = [row[comp[i]] for i in ids], [N[i].lane for i in ids]
    down, group = {}, {}
    for a, b in sorted(above):
        down.setdefault(a, []).append(b)
        if row[comp[b]] <= row[comp[a]]:
            raise HMAError(tr("Die Folge der Gruppen widerspricht: {0} liegt über {1}").format(a, b))
    for s in ids:
        if s in down:
            group.setdefault((N[s].lane, tuple(down[s])), []).append(idx[s])
    nets = [(S, [idx[t] for t in T]) for (_l, T), S in group.items()]
    nb_ = len(ids)                                # Punkte 0 … nb_-1 sind Kästen, danach Stützpunkte durchlaufender Linien
    up, dn, net_of, gaps = [[] for _ in ids], [[] for _ in ids], [-1] * nb_, [{} for _ in range(R)]
    for k, (S, T) in enumerate(nets):
        r0, r1, rt, prev = min(rw[s] for s in S), max(rw[s] for s in S), max(rw[t] for t in T), None
        for r in range(r0, rt):
            tops = [s for s in S if rw[s] == r] + ([prev] if prev is not None else [])
            bots, prev = [t for t in T if rw[t] == r + 1], None
            if r + 1 <= r1 or rt > r + 1:
                prev = len(rw)
                rw.append(r + 1)
                ln.append(ln[S[0]])
                net_of.append(k)
                up.append([])
                dn.append([])
                bots.append(prev)
            gaps[r][k] = (tops, bots)
            for a in tops:
                dn[a] += bots
            for b in bots:
                up[b] += tops
    # 4. Bausteine
    size = []
    for n in nodes:
        ex, et, eb = HV_SHAPES[n.shape][:3]       # Platz, den die Kastenform zusätzlich braucht
        size.append((max(74, max(len(t) for t in n.lines) * HV_CHAR + 18 + ex), HV_BOX + (len(n.lines) - 1) * HV_LINE + et + eb))
    mem, unit, key_u = [], [0] * len(rw), {}
    for i in range(len(rw)):
        key = (comp[ids[i]], N[ids[i]].group, ln[i]) if i < nb_ else i
        if key not in key_u:
            key_u[key] = len(mem)
            mem.append([])
        unit[i] = key_u[key]
        mem[unit[i]].append(i)
    nu = len(mem)
    box = [m[0] < nb_ for m in mem]
    urow, lane = [rw[m[0]] for m in mem], [ln[m[0]] for m in mem]
    clus, cl_mem, cl_key = [-1] * nu, [], {}      # Objekte (Untergruppen) je Band und Spalte; sonst jede Unit für sich
    for u in range(nu):
        if box[u]:
            g = N[ids[mem[u][0]]].group
            key = ("g", row_phase[urow[u]], g, lane[u]) if g else u
            if key not in cl_key:
                cl_key[key] = len(cl_mem)
                cl_mem.append([])
            clus[u] = cl_key[key]
            cl_mem[clus[u]].append(u)
    cl_name = {c: key for key, c in cl_key.items() if isinstance(key, tuple)}
    grouped = sorted(cl_name)
    is_g = [c in cl_name for c in range(len(cl_mem))]
    span = [(min(urow[u] for u in us), max(urow[u] for u in us)) for us in cl_mem]
    rank = [0.0] * len(cl_mem)
    n_lanes = max(ln) + 1

    def turn(i):                                  # Partner links -> negativ, rechts -> positiv; zuerst 'ident', dann 'zeitgleich'
        m, t = ids[i], [0, 0]
        for o in nb[m] | ({q for q in rep if rep[q] == rep[m]} if m in rep else set()):
            d = (N[o].lane > N[m].lane) - (N[o].lane < N[m].lane)
            t[0] += d * (m in rep and rep.get(o) == rep[m])
            t[1] += d
        return t
    turns = {i: turn(i) for m in mem if len(m) > 1 for i in m}
    # 5. Reihenfolge
    layer = [[] for _ in range(R)]
    for u in range(nu):
        layer[urow[u]].append(u)
    P = [0] * len(rw)

    def number(r):
        c = 0
        for u in layer[r]:
            for m in mem[u]:
                P[m] = c
                c += 1

    def near(items, side):
        return sorted([P[x] for m in items for x in side[m]])

    def cross(A, B):                              # Kreuzungen, wenn A links von B steht (sortierte Nachbarlagen)
        if not A or not B or A[-1] <= B[0]:
            return 0
        if len(A) == 1:
            return bisect_left(B, A[0])
        return sum([bisect_left(B, a) for a in A])

    def crossings(rows):
        tot = 0
        for r in rows:
            if 0 <= r < R - 1:
                seen = []
                for u in layer[r]:
                    for m in mem[u]:
                        es = [P[b] for b in dn[m]]
                        for e in es:
                            tot += len(seen) - bisect_right(seen, e)
                        for e in es:
                            insort(seen, e)
        return tot

    def inner(u):                                 # Reihenfolge innerhalb einer zeitgleichen Reihe
        ms = mem[u]
        if len(ms) < 2:
            return
        A, B = {m: near([m], up) for m in ms}, {m: near([m], dn) for m in ms}
        r = urow[u]
        fu, fd = 1 / max(1, len(layer[r - 1])) if r else 1, 1 / max(1, len(layer[r + 1])) if r + 1 < R else 1

        def mid(m):
            v = [q * fu for q in A[m]] + [q * fd for q in B[m]]
            return sum(v) / len(v) if v else .5
        mids = {m: mid(m) for m in ms}
        ms.sort(key=lambda m: (turns[m], mids[m]))
        for _ in range(3):
            moved = False
            for i in range(len(ms) - 1):
                a, b = ms[i], ms[i + 1]
                if turns[a] == turns[b] and (cross(A[a], A[b]) + cross(B[a], B[b]) > cross(A[b], A[a]) + cross(B[b], B[a])):
                    ms[i], ms[i + 1], moved = b, a, True
            if not moved:
                break
        number(r)

    def sift(r, bound):
        """Jeden Baustein einer Reihe an die Stelle mit den wenigsten Kreuzungen setzen; Objekte bleiben zusammen."""
        la = layer[r]
        if len(la) < 2:
            return 0
        A, B = {u: near(mem[u], up) for u in la}, {u: near(mem[u], dn) for u in la}
        won = 0
        for u in la[:]:
            Au, Bu, p = A[u], B[u], la.index(u)
            if not Au and not Bu:
                continue
            best_d, best_p, cu = 0, p, clus[u]
            lock = bound and box[u] and is_g[cu]
            for step in (1, -1):
                d, j, n = 0, p + step, 0
                while 0 <= j < len(la) and lane[la[j]] == lane[u] and n < 40:
                    v = la[j]
                    if lock and box[v] and clus[v] != cu:
                        break
                    fwd, back = cross(Au, A[v]) + cross(Bu, B[v]), cross(A[v], Au) + cross(B[v], Bu)
                    d += (back - fwd) * step
                    n += 1
                    if d < best_d:
                        ok = True
                        if bound and box[u] and not lock:   # nicht mitten in ein fremdes Objekt
                            i1 = j if step > 0 else j - 1
                            l_ = next((clus[la[q]] for q in range(i1, -1, -1) if box[la[q]] and la[q] != u), -1)
                            r_ = next((clus[la[q]] for q in range(i1 + 1, len(la)) if box[la[q]] and la[q] != u), -2)
                            ok = l_ != r_
                        if ok:
                            best_d, best_p = d, j
                    j += step
            if best_p != p:
                la.pop(p)
                la.insert(best_p, u)
                won -= best_d
                if bound and box[u] and not lock:
                    settle(u, r, best_p)
        number(r)
        return won

    def settle(u, r, p):                          # Rang zwischen den Nachbarkästen derselben Spalte
        la = layer[r]
        l_ = next((rank[clus[la[q]]] for q in range(p - 1, -1, -1) if box[la[q]] and lane[la[q]] == lane[u]), None)
        r_ = next((rank[clus[la[q]]] for q in range(p + 1, len(la)) if box[la[q]] and lane[la[q]] == lane[u]), None)
        rank[clus[u]] = ((l_ + r_) / 2 if l_ is not None and r_ is not None else l_ + 1 if l_ is not None
                         else r_ - 1 if r_ is not None else rank[clus[u]])

    def set_ranks():
        k_ = [sum((la_i[u] + .5) / max(1, len(layer[urow[u]])) for u in us) / len(us) for us in cl_mem]
        for i, c in enumerate(sorted(range(len(cl_mem)), key=lambda c: (lane[cl_mem[c][0]], k_[c], c))):
            rank[c] = float(i)

    def enforce(rows):
        for r in rows:
            la = layer[r]
            it = iter(sorted((u for u in la if box[u]), key=lambda u: (lane[u], rank[clus[u]], clus[u], P[mem[u][0]])))
            la[:] = [next(it) if box[u] else u for u in la]
            number(r)
    la_i = [0] * nu
    total, rnd = len(rw), random.Random(seed)     # fester Startwert: gleiche Daten, gleiches Bild
    starts = 1 if hint else 6 if total < 250 else 4 if total < 700 else 2
    best, best_n = None, None
    for start in range(starts):
        if hint:                                  # auf der Reihenfolge des letzten Anlaufs aufbauen
            f = lambda i: hint[ids[i]] if i < nb_ else sum(hint[ids[q]] for q in sum(nets[net_of[i]], [])) / len(sum(nets[net_of[i]], []))
            w_ = [sum(f(i) for i in m) / len(m) for m in mem]
            for r in range(R):
                layer[r].sort(key=lambda u: (lane[u], w_[u], u))
        else:
            for r in range(R):
                layer[r].sort()
                if start or seed > 1:
                    rnd.shuffle(layer[r])
                layer[r].sort(key=lane.__getitem__)
        for r in range(R):
            number(r)
        for s in range(4 if hint else 10):
            side = up if s % 2 == 0 else dn
            for r in (range(1, R) if s % 2 == 0 else range(R - 2, -1, -1)):
                la = layer[r]
                f = len(layer[r - 1 if s % 2 == 0 else r + 1]) / max(1, len(la))
                key = {}
                for i, u in enumerate(la):
                    v = near(mem[u], side)
                    h = len(v) // 2
                    key[u] = i * f if not v else (v[h] if len(v) % 2 else (v[h - 1] + v[h]) / 2) if s % 4 < 2 else sum(v) / len(v)
                la.sort(key=lambda u: (lane[u], key[u]))
                number(r)
                for u in la:
                    inner(u)
        for la in layer:
            for i, u in enumerate(la):
                la_i[u] = i
        if grouped:
            set_ranks()
            enforce(range(R))
        for s in range(8):
            won = 0
            for r in (range(R) if s % 2 == 0 else range(R - 1, -1, -1)):
                won += sift(r, bool(grouped))
                for u in layer[r]:
                    inner(u)
            if won < 2:
                break
        n = crossings(range(R))
        if best_n is None or n < best_n:
            best, best_n = ([la[:] for la in layer], [m[:] for m in mem], rank[:]), n
    layer[:], mem[:], rank[:] = best
    for r in range(R):
        number(r)
    if grouped:                                   # ganze Objekte gegen ihre Nachbarn tauschen
        for _ in range(2):
            better = False
            for p in dict.fromkeys(row_phase):
                rows = [r for r in range(R) if row_phase[r] == p]
                cl = sorted((c for c in range(len(cl_mem)) if row_phase[urow[cl_mem[c][0]]] == p),
                            key=lambda c: (lane[cl_mem[c][0]], rank[c]))
                for i in range(len(cl) - 1):
                    a, b = cl[i], cl[i + 1]
                    if not (is_g[a] or is_g[b]) or lane[cl_mem[a][0]] != lane[cl_mem[b][0]]:
                        continue
                    rs = [r for r in rows if min(span[a][0], span[b][0]) <= r <= max(span[a][1], span[b][1])]
                    now, keep = crossings(range(rs[0] - 1, rs[-1] + 1)), [layer[r][:] for r in rs]
                    rank[a], rank[b] = rank[b], rank[a]
                    enforce(rs)
                    if crossings(range(rs[0] - 1, rs[-1] + 1)) < now:
                        better, cl[i], cl[i + 1] = True, b, a
                    else:
                        rank[a], rank[b] = rank[b], rank[a]
                        for r, k_ in zip(rs, keep):
                            layer[r][:] = k_
                            number(r)
            for r in range(R):
                sift(r, True)
            if not better:
                break
    boxes_in = lambda r, l_: [k for k, u in enumerate(layer[r]) if box[u] and lane[u] == l_]
    for g in ident if grouped else ():            # idente Units nach außen, zeitgleiche derselben Spalte dahinter
        for m in g:
            i = idx[m]
            u, t, r = unit[i], turn(i)[0], rw[i]
            us = [v for v in layer[r] if box[v] and lane[v] == lane[u] and comp[ids[mem[v][0]]] == comp[m]]
            if t and len(us) > 1 and us[-1 if t > 0 else 0] != u:
                rank[clus[u]] = max(rank) + 1 if t > 0 else min(rank) - 1
                enforce([q for q in range(R) if row_phase[q] == row_phase[r]])
    taken = set()
    for c, ms in rows_of.items() if n_lanes > 1 else ():   # verbundene Units an die Spaltengrenze, wenn es kaum Kreuzungen kostet
        r = row[c]
        us = [u for u in layer[r] if box[u] and comp[ids[mem[u][0]]] == c]
        for u, v in zip(us, us[1:]):
            if lane[v] - lane[u] != 1 or (r, lane[u], 1) in taken or (r, lane[v], -1) in taken:
                continue
            keep, now, old = layer[r][:], crossings((r - 1, r)), rank[:]
            for w, s in ((u, 1), (v, -1)):
                la = layer[r]
                if is_g[clus[w]] or la[boxes_in(r, lane[w])[-1 if s > 0 else 0]] == w:
                    continue
                la.remove(w)
                ins_, bx = [k for k, o in enumerate(la) if lane[o] == lane[w]], boxes_in(r, lane[w])
                cost = []
                for k in range(bx[-1] + 1, ins_[-1] + 2) if s > 0 else range(ins_[0], bx[0] + 1):
                    la.insert(k, w)
                    number(r)
                    cost.append((crossings((r - 1, r)), k))
                    la.pop(k)
                la.insert(min(cost)[1], w)
                number(r)
                rank[clus[w]] = max(rank) + 1 if s > 0 else min(rank) - 1
            la = layer[r]
            if la[boxes_in(r, lane[u])[-1]] == u and la[boxes_in(r, lane[v])[0]] == v and crossings((r - 1, r)) <= now + 3:
                taken |= {(r, lane[u], 1), (r, lane[v], -1)}
            else:
                layer[r][:] = keep
                number(r)
                rank[:] = old
    if grouped:
        enforce(range(R))                         # Reihenfolge und Rang der Objekte sicher in Einklang bringen
    best_n = crossings(range(R))
    # 6. x-Lage: Mindestabstände als Netz; durchlaufende Linien sind über alle Reihen EINE Größe und bleiben so gerade
    wid, ins = [1.0] * nu, [0.0] * len(rw)
    for u in range(nu):
        if box[u]:
            wid[u] = sum(size[m][0] for m in mem[u]) + HV_SAME_GAP * (len(mem[u]) - 1)
            q = -wid[u] / 2
            for m in mem[u]:
                ins[m] = q + size[m][0] / 2
                q += size[m][0] + HV_SAME_GAP
    var = list(range(nu))
    length = [0] * len(nets)
    for i in range(nb_, len(rw)):
        length[net_of[i]] += 1
    runs, prio = {}, {}                           # senkrecht ausgerichtete Bausteine: {Größe: [Bausteine von oben nach unten]}
    for r in range(R - 1):
        cand = []
        for k, (tops, bots) in gaps[r].items():
            if tops[-1] >= nb_ and bots[-1] >= nb_:
                cand.append((0, -length[k], P[tops[-1]], P[bots[-1]], unit[tops[-1]], unit[bots[-1]]))
            elif len(tops) == 1 and len(bots) == 1 and len(up[bots[0]]) == 1:   # einfache Kette A über B
                cand.append((1, 0, P[tops[0]], P[bots[0]], unit[tops[0]], unit[bots[0]]))
            else:                                 # sonst nach Möglichkeit unter der mittleren Quelle
                for b in bots[:1]:
                    if len(up[b]) == len(tops):
                        a = sorted(tops, key=P.__getitem__)[(len(tops) - 1) // 2]
                        cand.append((2, 0, P[a], P[b], unit[a], unit[b]))
        kept, used = [], set()
        for w, _l, pa, pb, a, b in sorted(cand):
            if len(mem[a]) == len(mem[b]) == 1 and lane[a] == lane[b] and a not in used \
                    and all((pa - qa) * (pb - qb) > 0 for qa, qb in kept):
                kept.append((pa, pb))
                used.add(a)
                var[b] = var[a]
                runs.setdefault(var[a], [a]).append(b)
                prio[b] = w

    def split(v, u):                              # Ausrichtung vor Baustein u auftrennen
        us = runs.pop(v)
        p = us.index(u)
        for q in (us[:p], us[p:]):
            for o in q:
                var[o] = q[0]
            if len(q) > 1:
                runs[q[0]] = q
    more = .9 * (seed - 1)                        # neuer Anlauf: etwas andere Abstände

    def gap(u, v):
        if box[u] and box[v]:
            return 20 + more if clus[u] == clus[v] else 20 + more + HV_PAD * (is_g[clus[u]] + is_g[clus[v]])
        if box[u] or box[v]:
            return 16 if is_g[clus[u if box[u] else v]] else 12 + more
        return 9 + more
    narrow = [max([sum(wid[u] + (24 if box[u] else 10) for u in la if lane[u] == k) for la in layer]) for k in range(n_lanes)]
    for _ in range(400):
        cons, at_row = {}, {}

        def add(a, b, d, r=None):
            c_ = cons.setdefault(a, {})
            if d > c_.get(b, 0):
                c_[b] = d
                at_row[a, b] = r
            cons.setdefault(b, {})
        for r in range(R):
            la, last = layer[r], None
            for k in range(n_lanes):
                for u in (v for v in la if lane[v] == k):
                    if last is not None:
                        add(var[last] if last >= 0 else last, var[u],
                            (wid[last] + wid[u]) / 2 + gap(last, u) if last >= 0 else wid[u] / 2 + (HV_LANE_GAP if box[u] else 12), r)
                    last = u
                if k < n_lanes - 1:               # Spaltengrenze k hat die Nummer -1-k
                    if last is not None:
                        add(var[last] if last >= 0 else last, -1 - k,
                            wid[last] / 2 + (HV_LANE_GAP if box[last] else 12) if last >= 0 else 20, r)
                    last = -1 - k
        for c in grouped:                         # Rahmen: linke Kante nu+2c, rechte Kante nu+2c+1
            L_, R_ = nu + 2 * c, nu + 2 * c + 1
            for u in cl_mem[c]:
                add(L_, var[u], wid[u] / 2 + HV_PAD)
                add(var[u], R_, wid[u] / 2 + HV_PAD)
            l_ = lane[cl_mem[c][0]]
            if l_:
                add(-l_, L_, 14)
            if l_ < n_lanes - 1:
                add(R_, -1 - l_, 14)
            for o, us in enumerate(cl_mem):
                if o == c or lane[us[0]] != l_ or row_phase[urow[us[0]]] != row_phase[span[c][0]]:
                    continue
                if is_g[o]:
                    if span[o][0] <= span[c][1] and span[c][0] <= span[o][1] and (rank[c], c) < (rank[o], o):
                        add(R_, nu + 2 * o, 12)
                elif span[c][0] <= span[o][0] <= span[c][1]:
                    add(*((var[us[0]], L_) if (rank[o], o) < (rank[c], c) else (R_, var[us[0]])), wid[us[0]] / 2 + 12)
        for u in range(nu):
            cons.setdefault(var[u], {})
        indeg = dict.fromkeys(cons, 0)
        for a in cons:
            for b in cons[a]:
                indeg[b] += 1
        todo, seq = [a for a in cons if not indeg[a]], []
        while todo:
            a = todo.pop()
            seq.append(a)
            for b in cons[a]:
                indeg[b] -= 1
                if not indeg[b]:
                    todo.append(b)
        if len(seq) == len(cons):                 # Breite prüfen: Ausrichtung auftrennen, wo sie eine Spalte unnötig aufbläht
            far, via = {a: 0.0 for a in seq}, {}
            for a in seq:
                for b, d in cons[a].items():
                    if b >= 0 and far[a] + d > far[b]:
                        far[b], via[b] = far[a] + d, a
                    elif b < 0 and far[a] + d > via.get((b, 0), (-1,))[0]:
                        via[b, 0] = (far[a] + d, a)
                if a < 0:
                    far[a] = 0.0
            ends = [via[-1 - k, 0] for k in range(n_lanes - 1) if (-1 - k, 0) in via] + [
                max((far[a], a) for a in seq if a >= 0 and (a >= nu or lane[a] == n_lanes - 1))]
            cuts = set()
            for k, (w, a) in enumerate(ends):
                if w <= narrow[k] * 1.08 + 60 or not runs:
                    continue
                path = [a]
                while path[-1] in via and path[-1] >= 0:
                    path.append(via[path[-1]])
                path.reverse()
                best_c = None
                for q in range(1, len(path)):
                    v = path[q]
                    if v not in runs:
                        continue
                    r0 = at_row.get((path[q - 1], v))
                    r1 = at_row.get((v, path[q + 1])) if q + 1 < len(path) else None
                    us = runs[v]
                    a_, b_ = sorted((urow[us[0]] if r0 is None else r0, urow[us[-1]] if r1 is None else r1))
                    for u in us[1:]:
                        if a_ < urow[u] <= b_:
                            c_ = (-prio[u], len(us), abs(2 * urow[u] - a_ - b_ - 1), u, v)
                            best_c = c_ if best_c is None or c_ < best_c else best_c
                if best_c:
                    cuts.add(best_c[3:])
            if not cuts:
                break
            for u, v in cuts:
                split(var[u], u)
            continue
        left = set(cons) - set(seq)               # Ringschluss: eine ausgerichtete Kette darin wieder auftrennen
        back = {}
        for a in sorted(left):
            for b in cons[a]:
                if b in left:
                    back.setdefault(b, a)
        a, seen = min(back), []
        while a not in seen:
            seen.append(a)
            a = back[a]
        ring = seen[seen.index(a):]
        cut = min((v for v in ring if v in runs), key=lambda v: (-max(prio[u] for u in runs[v][1:]), len(runs[v]), v), default=None)
        if cut is None:
            raise HMAError(tr("Die Anordnung ist nicht möglich (innerer Widerspruch)."))
        us = runs[cut]
        split(cut, max(us[1:], key=lambda u: (prio[u], -abs(2 * us.index(u) - len(us)))))
    pull = {}                                     # Wunschlagen: Nachbarn über und unter jedem Baustein
    for i in range(len(rw)):
        a = var[unit[i]]
        for j in up[i] + dn[i]:
            b = var[unit[j]]
            if a != b:
                pull.setdefault(a, []).append((b, ins[j] - ins[i], 4.0 if i >= nb_ and j >= nb_ else 2.0 if i >= nb_ or j >= nb_ else 1.0))
    INF = float("inf")
    x = dict.fromkeys(cons, 0.0)
    for a in seq:
        for b, d in cons[a].items():
            x[b] = max(x[b], x[a] + d)
    # Spaltengrenzen: jede Spalte so breit wie ihr breitester Weg durch das Netz; auch links und rechts außen eine feste Grenze
    wall, low, tail = {}, {}, {}
    if n_lanes > 1:
        wall[-1] = 0.0
        for k in range(1, n_lanes - 1):
            far = {-k: 0.0}
            for a in seq:
                if a in far:
                    for b, d in cons[a].items():
                        far[b] = max(far.get(b, 0), far[a] + d)
            wall[-1 - k] = wall[-k] + max(far[-1 - k] * 1.04, heads[k] if k < len(heads) else 0)
        for a in reversed(seq):                   # Platz rechts von der letzten Grenze
            tail[a] = max([tail[b] + d for b, d in cons[a].items()], default=0.0)
        lo_edge, hi_edge = -x[-1] * 1.04 - 20, wall[1 - n_lanes] + tail[1 - n_lanes] * 1.04 + 20
    else:
        lo_edge, hi_edge = 0.0, max(x.values()) * 1.04 + 20
    low, high = {a: wall.get(a, lo_edge) for a in seq}, {a: wall.get(a, hi_edge) for a in seq}
    for a in seq:
        for b, d in cons[a].items():
            if b not in wall:
                low[b] = max(low[b], low[a] + d)
    for a in reversed(seq):
        if a not in wall:
            high[a] = min([high[a]] + [high[b] - d for b, d in cons[a].items()])
    x = {a: wall.get(a, (low[a] + high[a]) / 2) for a in seq}
    pulls = [(a, v, sum(w for _b, _o, w in v)) for a, v in pull.items()]
    arcs = [(a, list(cons[a].items())) for a in seq]
    edge_l = [(nu + 2 * c, [(var[u], wid[u] / 2) for u in cl_mem[c]]) for c in grouped]
    rounds = 140 if len(cons) < 900 else 90
    for it in range(rounds):
        want, f = dict(x), .7 if it < rounds - 15 else .35
        for a, v, w in pulls:
            t = 0.0
            for b, o, k in v:
                t += k * (x[b] + o)
            want[a] += (t / w - want[a]) * f
        for L_, us in edge_l:
            want[L_] = min([want[u] - h for u, h in us]) - HV_PAD
            want[L_ + 1] = max([want[u] + h for u, h in us]) + HV_PAD
        for a in want:
            want[a] = min(max(want[a], low[a]), high[a])
        lo_, hi_ = want, dict(want)
        for a, v in arcs:
            t = lo_[a]
            for b, d in v:
                if lo_[b] < t + d:
                    lo_[b] = t + d
        for a, v in reversed(arcs):
            for b, d in v:
                if hi_[a] > hi_[b] - d:
                    hi_[a] = hi_[b] - d
        x = {a: (lo_[a] + hi_[a]) / 2 for a in lo_}
    prev = {}
    for a in cons:
        for b, d in cons[a].items():
            prev.setdefault(b, []).append((a, d))
    for _ in range(4):                        # kleine Knicke beseitigen: genau unter bzw. über einen Nachbarn rücken
        for a, v, _w in sorted(pulls, key=lambda t: (-len(runs.get(t[0], ())), t[0])):
            l_ = max([x[b] + d for b, d in prev.get(a, ())], default=-INF)
            h_ = min([x[b] - d for b, d in cons[a].items()], default=INF)
            lim = INF if a < nu and not box[a] else 14
            c_ = [(abs(x[b] + o - x[a]), x[b] + o) for b, o, _k in v if l_ - 1e-6 <= x[b] + o <= h_ + 1e-6]
            if c_ and min(c_)[0] <= lim:
                x[a] = min(c_)[1]
    X = [x[var[unit[i]]] + ins[i] for i in range(len(rw))]
    left = min([X[i] - size[i][0] / 2 for i in range(nb_)] + [X[i] for i in range(nb_, len(rw))] + [x[nu + 2 * c] - 2 for c in grouped])
    if n_lanes > 1:
        left = min(left, -(heads[0] if heads else 0))
    X = [v - left for v in X]
    # 7. Ein- und Ausgänge an den Kästen: möglichst genau dort, wo die Linie herkommt
    port, exit_ = {}, {}
    for r in range(R):
        inn = {}
        for k, (tops, bots) in gaps[r].items():
            for t in bots:
                if t < nb_:
                    inn.setdefault(t, []).append(k)
                else:
                    port[k, t] = X[t]
        for t, ks in inn.items():
            half = size[t][0] / 2 - 10
            tp = {k: [X[q] for q in gaps[r][k][0]] for k in ks}
            ks.sort(key=lambda k: sum(tp[k]) / len(tp[k]))
            want = [min(max(min(tp[k], key=lambda v: abs(v - X[t])), X[t] - half), X[t] + half) for k in ks]
            st = min(HV_PORT, 2 * half / (len(ks) - 1)) if len(ks) > 1 else 0
            ps = _hv_pav(want, [1] * len(ks), [st] * (len(ks) - 1))
            for j, k in enumerate(ks):
                port[k, t] = min(max(ps[j], X[t] - half + j * st), X[t] + half - (len(ks) - 1 - j) * st)
        for k, (tops, bots) in gaps[r].items():
            for s in tops:
                exit_[k, s] = X[s]
            if len(tops) == len(bots) == 1 and tops[0] >= nb_ and bots[0] < nb_ and abs(X[tops[0]] - port[k, bots[0]]) <= 1.6:
                port[k, bots[0]] = X[tops[0]]     # winzigen Versatz vermeiden
            if len(tops) == len(bots) == 1 and tops[0] < nb_ and abs(port[k, bots[0]] - X[tops[0]]) <= size[tops[0]][0] / 2 - 10:
                exit_[k, tops[0]] = port[k, bots[0]]
    # 8. Spuren: Reihenfolge der waagrechten Stücke mit den wenigsten Kreuzungen
    track, n_tracks = {}, [0] * R
    for r in range(R):
        ns = gaps[r]

        def reach(k):
            v = [exit_[k, s] for s in ns[k][0]] + [port[k, t] for t in ns[k][1]]
            return min(v), max(v)
        iv = {k: reach(k) for k in ns}
        iv = {k: v for k, v in iv.items() if v[1] - v[0] > .02}
        ks = sorted(iv, key=lambda k: (iv[k][1] - iv[k][0], k))
        for _ in range(3):
            cost, forced = {}, set()              # cost[u, v]: Kreuzungen, wenn u über v läuft
            for i, u in enumerate(ks):
                for v in ks[i + 1:]:
                    if iv[u][1] + 7 < iv[v][0] or iv[v][1] + 7 < iv[u][0]:
                        continue
                    for a, b in ((u, v), (v, u)):
                        c_ = 0
                        for s in ns[b][0]:
                            c_ += iv[a][0] < exit_[b, s] < iv[a][1]
                        for t in ns[a][1]:
                            p_ = port[a, t]
                            c_ += iv[b][0] < p_ < iv[b][1]
                            if any(abs(exit_[b, s] - p_) < 4 for s in ns[b][0]):
                                c_ += 10000
                                forced.add((a, b))
                        cost[a, b] = c_
            order = []
            for u in ks:
                d = best_d = best_p = 0
                for j, v in enumerate(order):
                    d += cost.get((v, u), 0) - cost.get((u, v), 0)
                    if d < best_d:
                        best_d, best_p = d, j + 1
                order.insert(best_p, u)
            for _ in range(4):
                moved = False
                for u in ks:
                    p = order.index(u)
                    best_d, best_p = 0, p
                    for step in (1, -1):
                        d, j = 0, p + step
                        while 0 <= j < len(order):
                            v = order[j]
                            d += (cost.get((v, u), 0) - cost.get((u, v), 0)) * step
                            if d < best_d:
                                best_d, best_p = d, j
                            j += step
                    if best_p != p:
                        order.insert(best_p, order.pop(p))
                        moved = True
                if not moved:
                    break
            place = {u: i for i, u in enumerate(order)}
            stuck = [(a, b) for a, b in sorted(forced) if place[a] < place[b]]
            if not stuck:
                break
            for a, b in stuck:                    # gegenseitige Sperre: einen Eingang ein Stück versetzen
                used = [exit_[k, s] for k in ns for s in ns[k][0]] + [port[k, t] for k in ns for t in ns[k][1]]
                for t in ns[a][1]:
                    p_ = port[a, t]
                    if t < nb_ and any(abs(exit_[b, s] - p_) < 4 for s in ns[b][0]):
                        half = size[t][0] / 2 - 10
                        port[a, t] = next((p_ + g for q in range(5, 60) for g in (q, -q) if abs(p_ + g - X[t]) <= half
                                           and all(abs(p_ + g - o) >= 4 for o in used)), p_)
                    elif t >= nb_ and any(abs(exit_[b, s] - p_) < 4 for s in ns[b][0]):
                        walls_ = [(X[m] - (size[m][0] / 2 + 3 if m < nb_ else 4), X[m] + (size[m][0] / 2 + 3 if m < nb_ else 4))
                                  for u in layer[r + 1] for m in mem[u] if m != t]
                        g = next((g for q in range(5, 14) for g in (q, -q) if all(abs(p_ + g - o) >= 4 for o in used)
                                  and not any(v < p_ + g < w for v, w in walls_)), 0)
                        X[t] += g
                        port[a, t] = p_ + g
                        if (a, t) in exit_:
                            exit_[a, t] = p_ + g
                iv[a] = reach(a)
        for i, u in enumerate(order):
            track[r, u] = max([track[r, v] + 1 for v in order[:i] if not (iv[u][1] + 7 < iv[v][0] or iv[v][1] + 7 < iv[u][0])], default=0)
            n_tracks[r] = max(n_tracks[r], track[r, u] + 1)
    # 9. y-Lage
    row_h = [max([size[m][1] for u in la if box[u] for m in mem[u]], default=HV_BOX) for la in layer]
    first = {span[c][0] for c in grouped}
    y, Y, bands = float(HV_LANE_HEAD if n_lanes > 1 else 0), [], []
    for r in range(R):
        if r == 0 or row_phase[r] != row_phase[r - 1]:
            bands.append([row_phase[r], y, 0])
            y += 14
        if r in first:
            y += 15
        Y.append(y)
        y += row_h[r] + 12 + HV_TRACK * max(n_tracks[r], 1) + 12
    for a, b in zip(bands, bands[1:]):
        a[2] = b[1]
    bands[-1][2] = y
    boxes = {ids[i]: (X[i] - size[i][0] / 2, Y[rw[i]], *size[i]) for i in range(nb_)}
    out = {"boxes": boxes, "links": [], "blocked": [], "unlinked": [], "frames": [], "bands": bands, "height": y, "lines": [],
           "hops": 0, "crossings": best_n, "nets": [], "net_of": {}, "vert": [], "horiz": []}
    for c in grouped:
        ms = [ids[m] for u in cl_mem[c] for m in mem[u]]
        bx = [boxes[m] for m in ms]
        out["frames"].append((cl_name[c][2], min(b[0] for b in bx) - HV_PAD, min(b[1] for b in bx) - 18,
                              max(b[0] + b[2] for b in bx) + HV_PAD, max(b[1] + b[3] for b in bx) + 7, cl_name[c][1], ms))

    def hop(hy, a, b, cr, rad):                   # waagrechtes Stück mit Bögen über fremde senkrechte Linien
        gr = []
        for c in sorted(v for v in cr if a + 2 < v < b - 2):
            if gr and c - gr[-1][1] < 2 * rad + 1:
                gr[-1][1] = c
            else:
                gr.append([c, c])
        pts = [(a, hy)]
        for g0, g1 in gr:
            q = min(rad, g0 - a, b - g1)
            pts += [(g0 - q * math.cos(math.radians(t)), hy - q * math.sin(math.radians(t))) for t in range(0, 91, 15)]
            pts += [(g1 + q * math.sin(math.radians(t)), hy - q * math.cos(math.radians(t))) for t in range(0, 91, 15)]
            out["hops"] += 1
        return pts + [(b, hy)]
    # 10. Linien. Netz k: (Quellen, Ziele, {Reihe: (Ausgänge, waagrechtes Stück, Eingänge)}); daraus folgt jeder Weg A -> B
    geo = [{} for _ in nets]
    for r in range(R):
        vs = []
        for k, (tops, bots) in gaps[r].items():
            yt = Y[r] + row_h[r] + 12 + HV_TRACK * track[r, k] if (r, k) in track else None
            a_ = {s: (exit_[k, s], Y[r] + (size[s][1] if s < nb_ else row_h[r])) for s in tops}
            b_ = {t: (port[k, t], Y[r + 1] + (0 if t < nb_ else row_h[r + 1])) for t in bots}
            if yt is None:
                q = next(iter(b_.values()))[0]
                a_ = {s: (q, v[1]) for s, v in a_.items()}
                b_ = {t: (q, v[1]) for t, v in b_.items()}
            geo[k][r] = [a_, yt, b_]
            for q, y0 in a_.values():
                vs.append((q, y0, yt if yt is not None else max(v[1] for v in b_.values()), k))
            for q, y1 in b_.values() if yt is not None else ():
                vs.append((q, yt, y1, k))
        out["vert"] += vs
        for k in gaps[r]:
            a_, yt, b_ = geo[k][r]
            if yt is not None:
                a, b = min(v[0] for v in [*a_.values(), *b_.values()]), max(v[0] for v in [*a_.values(), *b_.values()])
                geo[k][r][1] = hop(yt, a, b, [v[0] for v in vs if v[3] != k and v[1] < yt - 1 and v[2] > yt + 1], HV_HOP)
                out["horiz"].append((yt, a, b, k))
    for k, (S, T) in enumerate(nets):
        name = lambda i: ids[i] if i < nb_ else i
        out["nets"].append(([ids[s] for s in S], [ids[t] for t in T],
                            {r: ({name(s): v for s, v in a_.items()}, hz, {name(t): v for t, v in b_.items()})
                             for r, (a_, hz, b_) in geo[k].items()}))
        out["net_of"].update({ids[s]: k for s in S})
        vs = {}                                   # senkrechte Stücke zusammenfassen, soweit sie dieselben Beziehungen tragen
        for r, (a_, hz, b_) in geo[k].items():
            sr, tr_ = tuple(ids[s] for s in S if rw[s] <= r), tuple(ids[t] for t in T if rw[t] > r)
            yt = hz[0][1] if hz else None
            if hz:
                out["lines"].append((hz, sr, tr_))
            for s, (q, y0) in a_.items():
                src = (ids[s],) if s < nb_ else tuple(ids[v] for v in S if rw[v] < r)
                if hz:
                    vs.setdefault((q, src, tr_), []).append((y0, yt))
                else:
                    t, (q, y1) = next(iter(b_.items()))
                    vs.setdefault((q, src, (ids[t],) if t < nb_ else tr_), []).append((y0, y1))
            for t, (q, y1) in b_.items() if hz else ():
                vs.setdefault((q, sr, (ids[t],) if t < nb_ else tuple(ids[v] for v in T if rw[v] > r + 1)), []).append((yt, y1))
        for (q, src, tgt), ps in vs.items():
            ps.sort()
            run = [ps[0]]
            for a, b in ps[1:]:
                if a <= run[-1][1] + .01:
                    run[-1] = (run[-1][0], max(b, run[-1][1]))
                else:
                    run.append((a, b))
            out["lines"] += [([(q, a), (q, b)], src, tgt) for a, b in run]
    for r in range(R):                            # verbundene Units von links nach rechts verketten
        ls = [m for u in layer[r] if box[u] for m in mem[u]]
        through = [X[mem[u][0]] for u in layer[r] if not box[u]]
        stuck = []
        for c in dict.fromkeys(comp[ids[m]] for m in ls if len(rows_of[comp[ids[m]]]) > 1):
            at = [k for k, m in enumerate(ls) if comp[ids[m]] == c]
            if at[-1] - at[0] >= len(at):
                stuck.append(c)
            done = set()
            for k, l_ in zip(at, at[1:]):
                a, b = ids[ls[k]], ids[ls[l_]]
                kind = "ident" if rep.get(a) and rep.get(a) == rep.get(b) else "contemp"
                if kind == "ident":
                    done |= {a, b}
                out["links"].append((a, b, kind, hop(Y[r] + HV_BOX / 2, boxes[a][0] + boxes[a][2], boxes[b][0], through,
                                                     HV_HOP + (kind == "ident"))))
            out["unlinked"] += [g for g in ident if comp[g[0]] == c and not set(g) <= done]
        if stuck:
            out["blocked"].append((any(comp[ids[m]] not in stuck for m in ls), stuck))
    out["order"] = {ids[i]: P[i] / max(1, len(layer[rw[i]])) for i in range(nb_)}
    out["width"] = max([b[0] + b[2] for b in boxes.values()] + [v[0] for v in out["vert"]] + [f[3] for f in out["frames"]]) + 2
    out["walls"] = [x[-1 - k] - left for k in range(n_lanes - 1)]
    if out["walls"] and heads:
        out["width"] = max(out["width"], out["walls"][-1] + heads[-1])
    return out


def hv_path(lay, s, t):
    """Punkte des gezeichneten Wegs von Unit s zur darunterliegenden Unit t (mit Bögen), sonst None."""
    k = lay["net_of"].get(s)
    if k is None or t not in lay["nets"][k][1]:
        return None
    geo, cur, pts = lay["nets"][k][2], s, []
    r = min(q for q in geo if s in geo[q][0])
    while True:
        tops, hz, bots = geo[r]
        nxt = t if t in bots else next(q for q in bots if isinstance(q, int))
        (xa, ya), (xb, yb) = tops[cur], bots[nxt]
        pts.append((xa, ya))
        if hz and abs(xa - xb) > .01:
            part = [(min(xa, xb), hz[0][1])] + [p for p in hz if min(xa, xb) < p[0] < max(xa, xb)] + [(max(xa, xb), hz[0][1])]
            pts += part if xa < xb else part[::-1]
        pts.append((xb, yb))
        if nxt == t:
            return pts
        cur, r = nxt, r + 1


class HvCancel(Exception):
    """Berechnung vom Benutzer abgebrochen."""


def hv_layout_process(args, cancelled):
    """hv_layout in einem eigenen Prozess: das Fenster bleibt flüssig, und die Berechnung lässt sich abbrechen.
    Klappt das auf einem Rechner nicht, wird im Programm selbst gerechnet."""
    import pickle
    import subprocess
    import tempfile
    import time
    if len(args[0]) < 100:
        return hv_layout(*args)
    try:
        with tempfile.TemporaryDirectory(prefix="hma_") as d:
            a, b = Path(d) / "in", Path(d) / "out"
            a.write_bytes(pickle.dumps(([vars(q) for q in args[0]],) + tuple(args[1:])))
            p = subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "--layout", str(a), str(b)],
                                 stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                                 env={**os.environ, "HMA_LANG": UI_LANG}, creationflags=0x08000000 if sys.platform == "win32" else 0)
            while p.poll() is None:
                if cancelled():
                    p.kill()
                    p.wait()
                    raise HvCancel()
                time.sleep(.04)
            ok, res = pickle.loads(b.read_bytes())
    except HvCancel:
        raise
    except Exception:
        return hv_layout(*args)
    if not ok:
        raise HMAError(res)
    return res


def hv_worker(src, dst):
    """Gegenstück zu hv_layout_process (Aufruf: --layout <Eingabe> <Ausgabe>)."""
    import pickle
    nodes, *rest = pickle.loads(Path(src).read_bytes())
    items = []
    for v in nodes:
        q = HvNode.__new__(HvNode)
        q.__dict__.update(v)
        items.append(q)
    try:
        res = (True, hv_layout(items, *rest))
    except HMAError as e:
        res = (False, str(e))
    Path(dst).write_bytes(pickle.dumps(res))
    return 0


# ----- Farben -----
HV_PALETTE = ["#c62f2f", "#1f5fbf", "#00a0a0", "#5a9a1f", "#ef8a00", "#e0459b", "#6a35b0", "#8a4b12", "#7d7600", "#23272b"]
HV_NONE, HV_GREY = "@none", "#9298a0"            # Rahmen ohne Angabe


def hv_color(text):
    """'#c62f2f', '#c33', '198, 47, 47', '198;47;47' oder 'rgb(198 47 47)' -> '#rrggbb'; sonst None."""
    t = (text or "").strip().lower()
    m = re.fullmatch(r"#([0-9a-f]{6})|#([0-9a-f]{3})", t)
    if m:
        return t if m.group(1) else "#" + "".join(c * 2 for c in m.group(2))
    m = re.fullmatch(r"(\d{1,3})\s*[,;]\s*(\d{1,3})\s*[,;]\s*(\d{1,3})", t) or \
        re.fullmatch(r"rgb\s*\(\s*(\d{1,3})\s*[,; ]\s*(\d{1,3})\s*[,; ]\s*(\d{1,3})\s*\)", t)
    if m and all(int(v) < 256 for v in m.groups()):
        return "#%02x%02x%02x" % tuple(int(v) for v in m.groups())
    return None


def hv_colors(names, manual):
    """{Wert: Farbe}; von Hand gewählt, sonst der Wert selbst, wenn er ein Farbwert ist, sonst automatisch."""
    auto = [n for n in names if n != HV_NONE and not hv_color(n)]
    return {n: manual.get(n) or hv_color(n) or (HV_GREY if n == HV_NONE else HV_PALETTE[auto.index(n) % len(HV_PALETTE)])
            for n in names}


def view_fields(ses):
    """Felder der Darstellung für eine Unit aus einer oder mehreren (identen) SE."""
    vals = {k: list(dict.fromkeys(v[k] for v in ses if v[k])) for k in VIEW_KEYS}
    return {"division": "\n".join(vals["division"]), "color": (vals["color"] or [""])[0],
            "foot_black": "; ".join(vals["foot_black"]), "foot_white": "; ".join(vals["foot_white"])}


HV_BANDS = ("#f4f4f2", "#e9ecef")               # Bänder ohne eigene Farbe, abwechselnd
HV_MAX_LANES = 30


def hv_ink(col):
    """Schwarze oder weiße Schrift, je nachdem, was auf der Farbe besser lesbar ist."""
    v = [int(col[i:i + 2], 16) / 255 for i in (1, 3, 5)]
    v = [c / 12.92 if c <= .04045 else ((c + .055) / 1.055) ** 2.4 for c in v]
    return "#1c1f23" if .2126 * v[0] + .7152 * v[1] + .0722 * v[2] > .2 else "#ffffff"


def hv_divisions(info):
    """({Unit: Wert}, {Unit: alle Werte, wenn es mehrere sind}) für die senkrechte Gliederung.
    Mehrere Angaben zählen nur, wenn jede auch allein vorkommt."""
    split = lambda t: list(dict.fromkeys(p.strip() for p in t.split("\n") if p.strip()))
    known, first, multi = {p for v in info.values() for p in split(v["division"])}, {}, {}
    for i, v in info.items():
        parts = []
        for p in split(v["division"]):
            q = [t.strip() for t in re.split(r"[,;]", p) if t.strip()]
            parts += q if len(q) > 1 and all(t in known for t in q) else [p]
        parts = list(dict.fromkeys(parts))
        first[i] = parts[0] if parts else ""
        if len(parts) > 1:
            multi[i] = parts
    return first, multi


def hv_natural(text):
    """Schlüssel für die natürliche Reihenfolge: 'Schnitt 2' vor 'Schnitt 10'."""
    return [(0, int(p), "") if p.isdigit() else (1, 0, p.lower()) for p in re.split(r"(\d+)", text) if p]


def hv_order(names, pairs, depth, wish=()):
    """Folge der Bänder von oben nach unten. pairs = belegte Paare (oben, unten); sie gehen immer vor. Was sie offen
    lassen, entscheidet die eigene Reihenfolge (wish), sonst der Name ('Phase 3' über 'Phase 2' oder umgekehrt, je
    nachdem, was die belegten Paare zeigen). Passen die Namen nicht dazu, entscheidet die mittlere Tiefe."""
    up = sum(hv_natural(a) > hv_natural(b) for a, b in pairs)
    if max(up, len(pairs) - up) >= .8 * len(pairs):
        seq = sorted(names, key=hv_natural, reverse=2 * up >= len(pairs))
    else:
        seq = sorted(names, key=lambda p: (depth[p], hv_natural(p)))

    def settle(seq):
        above, out = {p: {a for a, b in pairs if b == p} for p in seq}, []
        left = list(seq)
        while left:                               # im Widerspruch (keines frei): der Reihe nach
            p = next((p for p in left if not above[p] & set(left)), left[0])
            left.remove(p)
            out.append(p)
        return out
    order = settle(seq)
    if wish:
        seq = [p for p in wish if p in names]
        for k, p in enumerate(order):             # neue Bänder: unter ihren bisherigen Nachbarn
            if p not in seq:
                seq.insert(seq.index(order[k - 1]) + 1 if k else 0, p)
        order = settle(seq)
    return order


# ----- Szene -----
_HV_LAST = {}                                    # letzte Anordnungen: Farben ändern, ohne neu zu rechnen


def hv_split(model):
    """Idente Units aus verschiedenen Spalten der Gliederung werden je Spalte ein eigener Kasten mit den eigenen Beziehungen.
    Liefert (Modell für die Zeichnung, [Gruppen zusammengehöriger Kästen], {Kasten: alle identen SE})."""
    base, idents = model["base"], model["idents"]
    area = hv_divisions(base)[0]
    if not 2 <= len({a for a in area.values() if a}) <= HV_MAX_LANES:
        return model, [], idents
    part, info, new_id, groups, full = {}, {}, dict(model["base_final"]), [], dict(idents)
    for fin, v in model["se_nodes"].items():
        ms, by = idents.get(fin, []), {}
        for m in ms:
            by.setdefault(area[m], []).append(m)
        if "" in by and len(by) > 1:              # ohne Angabe: zum ersten Kasten
            by[next(a for a in by if a)] += by.pop("")
        if len(by) < 2:
            info[fin] = v
            if ms:
                part[fin] = ms
            continue
        tail, pids = fin[len("=".join(ms)):], []
        for a, q in by.items():
            pid = "=".join(q) + tail
            own = {**view_fields([base[m] for m in q]), "division": a}
            own["color"] = own["color"] or v["color"]   # dieselbe SE, also dieselbe Farbe
            if not base[q[0]]["kat"]:
                own.update(kat=v["kat"], node_type=v["node_type"])
            info[pid] = {**base[q[0]], "period_id": v["period_id"], "phase_id": base[q[0]]["phase_id"] or v["phase_id"],
                         **own}
            pids.append(pid)
            full[pid] = ms
            if len(q) > 1:
                part[pid] = q
            for m in q:
                new_id[m] = pid
        groups.append(tuple(pids))
        full[fin] = pids
    if not groups:
        return model, [], idents
    gone = {f for f in model["se_nodes"] if f not in info}

    def remap(edges, raw, kind):
        out = {(a, b) for a, b, _ in edges if a not in gone and b not in gone}
        out |= {(full[a][0] if a in gone else a, full[b][0] if b in gone else b) for a, b, _ in edges
                if a in model["tug_nodes"] or b in model["tug_nodes"]}
        for a, b in raw:
            if a in new_id and b in new_id and {model["base_final"][a], model["base_final"][b]} & gone \
                    and model["base_final"][a] != model["base_final"][b]:
                p = (new_id[a], new_id[b])
                out.add(p if kind == "ABOVE" else tuple(sorted(p)))
        return [(a, b, kind) for a, b in sorted(out)]
    return ({**model, "se_nodes": info, "idents": part,
             "above_edges": remap(model["above_edges"], model["base_above"], "ABOVE"),
             "zeitgleich_edges": remap(model["zeitgleich_edges"], model["base_same"], "CONTEMPORARY")}, groups, full)


def hv_scene(model, schema, runner=None):
    """Szene für HMA View aus dem Modell von convert(model_only=True). HMAError statt eines falschen Bildes.
    runner: führt hv_layout aus (Oberfläche: in einem eigenen Prozess)."""
    on = {k: schema["settings"]["view_" + k] == "1" for k in ("groups", "contemp", "division")}
    manual, shapes, bands = schema["frame_colors"], schema["node_shapes"], schema["band_colors"]
    model, ident, all_ident = hv_split(model) if on["division"] else (model, [], model["idents"])
    info = model["se_nodes"]
    srt = lambda q: sorted(q or (), key=hv_natural)
    ids = srt(info)
    if not ids:
        raise HMAError(tr("Keine Units vorhanden."))
    tug = [k for k in "TUG" if k in model["tug_nodes"]]
    ab = {(a, b) for a, b, _ in model["above_edges"] if a in info and b in info}
    same = {(a, b) for a, b, _ in model["zeitgleich_edges"] if a in info and b in info}
    ph = {i: info[i]["period_id"] for i in ids}
    # zeitgleiche Units zusammenfassen; eine Unit ohne Phase übernimmt die Lage ihrer zeitgleichen
    uf = UnionFind()
    for i in ids:
        uf.add(i)
    for a, b in same | {(a, b) for g in ident for a, b in zip(g, g[1:])}:
        uf.union(a, b)
    comp = {}
    for i in ids:
        comp.setdefault(uf.find(i), []).append(i)
    cph = {}
    for c, ms in comp.items():
        ps = {ph[m] for m in ms if ph[m]}
        if len(ps) > 1:
            raise HMAError(tr("Zeitgleich, aber verschiedene übergeordnete Gruppen: {0}").format(", ".join(f"{m} ({ph[m] or '–'})" for m in ms)))
        cph[c] = ps.pop() if ps else None
    succ = {c: set() for c in comp}
    for a, b in ab:
        if uf.find(a) == uf.find(b):
            raise HMAError(tr("{0} liegt über {1}, beide gelten aber als zeitgleich.").format(a, b))
        succ[uf.find(a)].add(uf.find(b))
    topo = _hv_topo(list(comp), succ)
    # belegte Folge der Gruppen, auch über Units ohne Gruppe hinweg
    reach, pairs, depth = {}, set(), {}
    for c in reversed(topo):
        reach[c] = set()
        for d in succ[c]:
            reach[c] |= {cph[d]} if cph[d] else reach[d]
        if cph[c]:
            pairs |= {(cph[c], p) for p in reach[c] if p != cph[c]}
    for c in topo:
        depth.setdefault(c, 0)
        for d in succ[c]:
            depth[d] = max(depth.get(d, 0), depth[c] + 1)
    by_group = {}
    for c in topo:
        if cph[c]:
            by_group.setdefault(cph[c], []).append(depth[c])
    mean = {p: sum(v) / len(v) for p, v in by_group.items()}
    order = hv_order(by_group, pairs, mean, schema["band_order"])
    idx, n = {p: k for k, p in enumerate(order)}, len(order)
    lo, hi = {}, {}
    for c in topo:
        lo.setdefault(c, -1)
        for d in succ[c]:
            lo[d] = max(lo.get(d, -1), idx[cph[c]] if cph[c] else lo[c])
    for c in reversed(topo):
        hi[c] = min([idx[cph[d]] if cph[d] else hi[d] for d in succ[c]], default=n)
    bad = []
    for a, b in sorted(ab):
        a_, b_ = uf.find(a), uf.find(b)
        if cph[a_] and cph[b_] and idx[cph[a_]] > idx[cph[b_]]:
            bad.append(f"  {a} ({cph[a_]}) / {b} ({cph[b_]})")
    for c in topo:
        if not cph[c] and lo[c] > hi[c]:
            bad.append("  " + tr("{0} (ohne übergeordnete Gruppe) liegt unter {1} und über {2}").format("=".join(comp[c]), order[lo[c]], order[hi[c]]))
    if bad:
        raise HMAError(tr("Die übergeordneten Gruppen widersprechen der Stratigraphie. Folge von oben nach unten: {0}\n\n"
                          "{1} Beziehung(en) verlaufen umgekehrt (oben / unten):\n").format(" > ".join(order), len(bad))
                       + "\n".join(bad[:20]) + ("\n  …" if len(bad) > 20 else "")
                       + "\n\n" + tr("Die Anordnungen 'Perioden-Blöcke' und 'Strikt nach Tiefe' zeigen die Matrix trotzdem."))
    # Lage der Units ohne Gruppe: Slot s = Zwischenband nach Band s
    slot, iv, loose = {}, {}, []
    for c in topo:
        if cph[c]:
            continue
        if n and lo[c] == -1 and hi[c] == n:
            loose += comp[c]
        elif n and lo[c] == hi[c]:
            slot[c] = ("p", lo[c])
        else:
            iv[c] = (lo[c], lo[c]) if hi[c] == n else (hi[c] - 1, hi[c] - 1) if lo[c] == -1 else (lo[c], hi[c] - 1)
    chosen = []
    for a, b in sorted(set(iv.values()), key=lambda t: (t[1], t[0])):
        if not chosen or a > chosen[-1]:
            chosen.append(b)
    for c, (a, b) in iv.items():
        slot[c] = ("z", max(s for s in chosen if a <= s <= b))
    band = {}
    for c, ms in comp.items():
        for m in ms:
            if m not in loose:
                band[m] = ("p", idx[cph[c]]) if cph[c] else slot[c]
    draw = [i for i in ids if i in band]
    if not draw:
        raise HMAError(tr("Keine Units vorhanden."))
    phases = ([("t", "T")] if "T" in tug else []) + sorted(set(band.values()), key=lambda t: (t[1], t[0] == "z")) + \
             [("t", k) for k in "UG" if k in tug]
    names = sorted({info[i]["color"] or HV_NONE for i in draw}, key=lambda t: (t == HV_NONE, hv_natural(t)))
    colors, nds = hv_colors(names, manual), []
    has_c = names != [HV_NONE]
    for i in draw:
        v = info[i]
        mem = model["idents"].get(i)
        kind = ("interface" if v["node_type"] == "SURFACE" else
                "structure" if model["hme_types"].get(v["kat"]) == "structure" else "deposit")
        nds.append(HvNode(i, [mem[0]] + ["= " + q for q in mem[1:]] if mem else [i], band[i], kind, colors[v["color"] or HV_NONE],
                          undated=not cph[uf.find(i)] or not ph[i], group=(v["phase_id"] or "") if on["groups"] else "",
                          shape=shapes.get(v["kat"]) or ("round" if kind == "interface" else "rect")))
    rel = {(a, b) for a, b in ab if a in band and b in band}
    for k in tug:
        nds.append(HvNode(k, [model["tug_nodes"][k][1]], ("t", k), "tug", "#23272b"))
        rel |= {(a, b) for a, b, _ in model["above_edges"] if k in (a, b) and (a in band or a in tug) and (b in band or b in tug)}
    same = {(a, b) for a, b in same if a in band and b in band}
    # senkrechte Gliederung
    area, multi = hv_divisions(info)
    cols = sorted({area[i] for i in draw}, key=lambda t: (not t, hv_natural(t)))
    many = len(cols) > HV_MAX_LANES
    if not on["division"] or many or len(cols) < 2:
        cols = []
    if cols:
        for q in nds:
            if q.id in area:
                q.lane = cols.index(area[q.id])
        for q in nds:
            if q.id not in area:                  # T, U, G: dort, wo die meisten Beziehungen sind
                c_ = Counter(cols.index(area[t]) for e in rel if q.id in e for t in e if t in area)
                q.lane = min(c_, key=lambda k: (-c_[k], k)) if c_ else 0
    heads = [min(260, 7.8 * len(c_ or tr("ohne Angabe")) + 24) for c_ in cols]
    ident_ = [g for g in ident if all(i in band for i in g)]
    key = repr(([(q.id, q.lines, q.phase, q.group, q.shape, q.lane) for q in nds], sorted(rel), sorted(same), phases, heads, ident_))
    if key not in _HV_LAST:
        while len(_HV_LAST) > 3:
            _HV_LAST.pop(next(iter(_HV_LAST)))
        _HV_LAST[key] = (runner or hv_layout)(nds, rel, same, phases, heads, ident_)
    lay = _HV_LAST[key]
    byid, foot = {q.id: q for q in nds}, []
    for k in ("foot_black", "foot_white"):        # erst alle schwarzen, dann alle weißen, je nach Lage in der Matrix
        for i in sorted((i for i in draw if info[i][k]), key=lambda i: (lay["boxes"][i][1], lay["boxes"][i][0])):
            byid[i].foot[k] = str(len(foot) + 1)
            foot.append((k, byid[i].foot[k], i, " ".join(info[i][k].split())))
    par, chi, con = {}, {}, {}
    for a, b, _ in model["above_edges"]:
        chi.setdefault(a, set()).add(b)
        par.setdefault(b, set()).add(a)
    for a, b, _ in model["zeitgleich_edges"]:
        con.setdefault(a, set()).add(b)
        con.setdefault(b, set()).add(a)
    # Namen der Bänder: so schmal umbrechen, wie es die Höhe der Bänder zulässt
    room = {order[k[1]]: max(1, int((b - a - 12) / 18)) for k, a, b in lay["bands"] if k[0] == "p"}
    for wide in (18, 24, 30, 40, 60):
        titles = {p: textwrap.wrap(p, wide) for p in room}
        if all(len(t) <= room[p] for p, t in titles.items()):
            break
    titles = {p: t if len(t) <= room[p] else t[:room[p] - 1] + [t[room[p] - 1] + " …"] for p, t in titles.items()}
    gx = 24 + max(60, *(int(_hv_text_w(z, 15, True)) for t in titles.values() for z in t)) if order else 20
    nodes = []
    for q in nds:
        x, y, w, h = lay["boxes"][q.id]
        v = info.get(q.id, {})
        nodes.append({"id": q.id, "x": x + gx, "y": y, "w": w, "h": h, "label": q.id, "full": q.id,
                      "type": {"interface": "interface", "structure": "structure", "tug": "tug"}.get(q.kind, "deposit"),
                      "name": v.get("name") or "", "desc": v.get("description") or "", "outer": v.get("period_id") or "",
                      "inner": v.get("phase_id") or "", "over": srt(chi.get(q.id)), "under": srt(par.get(q.id)),
                      "contemp": srt(con.get(q.id)), "ident": list(all_ident.get(q.id, [])), "vn": q})
    edges = []
    for pts, src, tgt in lay["lines"]:
        edges.append({"s": src, "t": tgt, "pts": [(a + gx, b) for a, b in pts], "kind": "above"})
    for a, b, k, pts in lay["links"]:
        edges.append({"s": (a,), "t": (b,), "pts": [(x + gx, y) for x, y in pts], "kind": k})
    notes = []
    if loose:
        notes.append(tr("Ohne übergeordnete Gruppe und ohne Verbindung zu einer, nicht gezeichnet ({0}): ").format(len(loose)) + ", ".join(srt(loose)))
    if cols and multi:
        t_ = [i for i in srt(multi) if i in band]
        if t_:
            notes.append(tr("Mehrere Werte für die senkrechte Gliederung, nur beim ersten gezeichnet ({0}): ").format(len(t_))
                         + "; ".join(f"{i} ({', '.join(multi[i])})" for i in t_))
    if lay["unlinked"]:
        notes.append(tr("Ident, ohne eigene Verbindungslinie ({0}): ").format(len(lay["unlinked"])) + "; ".join(" = ".join(g) for g in lay["unlinked"]))
    if on["division"] and many:
        notes.append(tr("Mehr als {0} verschiedene Werte für die senkrechte Gliederung: ohne Gliederung gezeichnet.").format(HV_MAX_LANES))
    if lay["overlap"]:
        notes.append(tr("Hinweis: An {0} Stelle(n) liegen Linien übereinander.").format(lay["overlap"]))
    cats = {}
    for i in draw:
        c_ = cats.setdefault(info[i]["kat"], {"n": 0, "shape": byid[i].shape,
                                              "auto": "round" if byid[i].kind == "interface" else "rect"})
        c_["n"] += 1
    _hv_clip(nodes, edges)
    auto_bands = {p: HV_BANDS[k % 2] for k, p in enumerate(order)}
    proven = set(pairs)                           # belegte Paare samt allem, was daraus folgt
    for p in order:
        up, down = {a for a, b in proven if b == p}, {b for a, b in proven if a == p}
        proven |= {(a, b) for a in up for b in down}
    edge = [gx - 8] + [v + gx for v in lay["walls"]] + [lay["width"] + gx + 16]
    sc = {"mode": "bands", "w": max(lay["width"] + gx + 24, 640), "gx": gx, "lay": lay, "info": info, "nodes": nodes, "edges": edges,
          "n_rel": len(ab), "cats": dict(sorted(cats.items())), "colors": colors if has_c else {},
          "auto_colors": hv_colors(names, {}) if has_c else {}, "auto_bands": auto_bands, "band_colors": {**auto_bands, **bands},
          "order": order, "auto_order": hv_order(by_group, pairs, mean), "proven": proven, "titles": titles, "foot": foot, "notes": notes, "contemp": on["contemp"],
          "cols": [(c_ or tr("ohne Angabe"), a, b) for c_, a, b in zip(cols, edge, edge[1:])],
          "bands": [(order[k[1]] if k[0] == "p" else "", a, b, k[0]) for k, a, b in lay["bands"]],
          "frames": [(g, a + gx, b, c + gx, d) for g, a, b, c, d, _p, _m in lay["frames"]]}
    sc["prims"] = hv_prims(sc)
    return sc


def _hv_badge(x, y, kind, number, tags=()):
    """Nummer einer Fußnote im schwarzen oder weißen Kreis."""
    fill, ink = ("#1c1f23", "#ffffff") if kind == "foot_black" else ("#ffffff", "#1c1f23")
    pts = [(x + 9 * math.cos(math.radians(t)), y + 9 * math.sin(math.radians(t))) for t in range(0, 360, 15)]
    return [("poly", pts, fill, "#1c1f23", 2, None, tags), ("text", x, y, "c", 11, True, ink, number, tags)]


# Kastenformen: Schlüssel -> (Mehrbreite, Mehrhöhe oben, Mehrhöhe unten)
HV_SHAPES = {
    "rect": (0, 0, 0), "soft": (0, 0, 0), "round": (0, 0, 0),
    "ellipse": (24, 3, 3), "octagon": (6, 0, 0), "hexagon": (16, 0, 0),
    "notch": (10, 0, 0), "double": (8, 2, 2), "bars": (16, 0, 0),
    "battlement": (0, 6, 0), "house": (0, 9, 0),
    "coffin": (26, 3, 3), "pit": (18, 0, 0),
    "mound": (18, 0, 0), "slant": (18, 0, 0),
    "wave": (0, 0, 5), "fold": (10, 0, 0),
}


def _hv_shape(shape, w, h):
    """Umriss der Form im Uhrzeigersinn, von der Mitte oben an; x ab Kastenmitte."""
    a = w / 2
    arc = lambda cx, cy, r, t0, t1: [(cx + r * math.cos(math.radians(t0 + (t1 - t0) * k / 6)),
                                      cy + r * math.sin(math.radians(t0 + (t1 - t0) * k / 6))) for k in range(7)]
    if shape in ("soft", "round"):
        q = min(6 if shape == "soft" else 12, h / 2)
        p = arc(a - q, q, q, -90, 0) + arc(a - q, h - q, q, 0, 90)
    elif shape == "ellipse":
        p = [(a * math.sin(math.radians(t)), h / 2 - h / 2 * math.cos(math.radians(t))) for t in range(8, 180, 8)]
    elif shape == "octagon":
        p = [(a - 8, 0), (a, 8), (a, h - 8), (a - 8, h)]
    elif shape == "hexagon":
        p = [(a - 10, 0), (a, h / 2), (a - 10, h)]
    elif shape == "notch":
        p = arc(a, 0, 7, 180, 90) + arc(a, h, 7, 270, 180)
    elif shape == "battlement":
        u, p = a / 4.5, []
        for k in range(4):
            p += [((k + .5) * u, 0 if k % 2 == 0 else 6), ((k + .5) * u, 6 if k % 2 == 0 else 0)]
        p += [(a, 0), (a, h)]
    elif shape == "house":
        p = [(a, 9), (a, h)]
    elif shape == "pit":
        p = [(a, 0), (a - 10, h)]
    elif shape == "mound":
        p = [(a - 10, 0), (a, h)]
    elif shape == "coffin":
        y0 = .2 * h * .45 / 1.45
        return [(0, y0), (a, .2 * h), (a, .8 * h), (0, h - y0), (-.45 * a, h), (-a, .8 * h), (-a, .2 * h), (-.45 * a, 0)]
    elif shape == "slant":
        return [(0, 0), (a, 0), (a - 10, h), (0, h), (-a, h), (-a + 10, 0)]
    elif shape == "fold":
        return [(0, 0), (a - 9, 0), (a, 9), (a, h), (0, h), (-a, h), (-a, 0)]
    elif shape == "wave":
        f = lambda x: h - 3 + 3 * math.cos(x / a * math.pi * 3)
        return [(0, 0), (a, 0)] + [(a * k / 16, f(a * k / 16)) for k in range(16, -17, -1)] + [(-a, 0)]
    else:
        p = [(a, 0), (a, h)]
    return [(0, 0)] + p + [(0, h)] + [(-x, y) for x, y in reversed(p)]


def hv_ring(q, d):
    """Umriss des Kastens q, um d nach innen (negativ: nach außen) versetzt."""
    shape = q["vn"].shape
    if d < -1 and shape in ("battlement", "notch", "wave"):
        shape = "rect"
    ring = _hv_shape(shape, q["w"], q["h"])
    n, cx, out = len(ring), q["x"] + q["w"] / 2, []

    def normal(i, step):
        (x0, y0), k = ring[i], i
        for _ in range(n):
            k = (k + step) % n
            dx, dy = (ring[k][0] - x0) * step, (ring[k][1] - y0) * step
            g = math.hypot(dx, dy)
            if g > 1e-6:
                return -dy / g, dx / g
        return 0, 0
    for i, (x, y) in enumerate(ring):
        (ax, ay), (bx, by) = normal(i, -1), normal(i, 1)
        k = d / max(.35, 1 + ax * bx + ay * by)
        out.append((cx + x + k * (ax + bx), q["y"] + y + k * (ay + by)))
    return out


def _hv_hit(ring, axis, v, low):
    """Schnitt des Umrisses mit einer senkrechten (axis 0) oder waagrechten (1) Geraden: erster oder letzter Punkt."""
    c = []
    for p, q in zip(ring, ring[1:] + ring[:1]):
        a, b = p[axis], q[axis]
        if min(a, b) <= v <= max(a, b):
            c += [p[1 - axis], q[1 - axis]] if a == b else [p[1 - axis] + (q[1 - axis] - p[1 - axis]) * (v - a) / (b - a)]
    return (min(c) if low else max(c)) if c else None


def _hv_clip(nodes, edges):
    """Linienenden bis an den tatsächlichen Umriss der Form führen (das Raster rechnet mit dem umgebenden Rechteck)."""
    by = {q["id"]: (q, hv_ring(q, .5)) for q in nodes if q["vn"].shape != "rect"}
    for e in edges:
        if e["kind"] != "above":                  # waagrechte Verbindung: links an s, rechts an t
            for i, k, low in ((e["s"][0], 0, False), (e["t"][0], -1, True)):
                if i in by:
                    y = e["pts"][k][1]
                    e["pts"][k] = (_hv_hit(by[i][1], 1, y, low) or e["pts"][k][0], y)
            continue
        for i in {*e["s"], *e["t"]}:
            if i not in by or len(e["pts"]) != 2:
                continue
            q, ring = by[i]
            (xa, ya), (xb, yb) = e["pts"]
            if xa == xb and q["x"] <= xa <= q["x"] + q["w"]:
                if abs(ya - q["y"] - q["h"]) < .6:
                    ya = _hv_hit(ring, 0, xa, False) or ya
                if abs(yb - q["y"]) < .6:
                    yb = _hv_hit(ring, 0, xb, True) or yb
            e["pts"] = [(xa, ya), (xb, yb)]


def hv_box(q, tags=()):
    """Zeichenliste für einen Kasten ohne Text: Fläche, Rahmen und Innenlinien der Form."""
    v = q["vn"]
    P = [("poly", hv_ring(q, .5), {"structure": "#c9d0d7", "tug": "#e4d9c4"}.get(v.kind, "#ffffff"), None, 0, None, tags)]
    ring = hv_ring(q, 1.75)
    P.append(("line", ring + ring[:1], v.color, 3.5, (6, 4), tags) if v.undated else ("poly", ring, None, v.color, 3.5, None, tags))
    x0, y0, x1, y1 = q["x"], q["y"], q["x"] + q["w"], q["y"] + q["h"]
    if v.shape == "double":
        P.append(("poly", hv_ring(q, 5.7), None, v.color, 1.2, None, tags))
    elif v.shape == "bars":
        P += [("line", [(x, y0 + 3.5), (x, y1 - 3.5)], v.color, 2, None, tags) for x in (x0 + 9, x1 - 9)]
    elif v.shape == "fold":
        P.append(("line", [(x1 - 10, y0 + 2), (x1 - 10, y0 + 10), (x1 - 2, y0 + 10)], v.color, 1.5, None, tags))
    return P


def hv_sample(shape, x, y, w=60, h=26, color="#41556d", k=1.0):
    """Kleines Muster einer Form (Legende, Auswahlfenster), mit k skaliert."""
    q = {"x": 0, "y": 0, "w": w, "h": h, "vn": HvNode("", [""], "", shape=shape, color=color)}
    return [(p[0], [(x + a * k, y + b * k) for a, b in p[1]]) + ((p[2], p[3], p[4] * k) if p[0] == "poly" else (p[2], p[3] * k)) + p[-2:]
            for p in hv_box(q)]


def hv_link(kind, pts, tags=()):
    """Waagrechte Verbindung: ident = Doppellinie, zeitgleich = gestrichelt."""
    if kind == "ident":
        return [("line", pts, "#2b3036", 5.4, None, tags), ("line", pts, "#ffffff", 2.4, None, ())]
    P, run, was = [], [pts[0]], True              # gerade Stücke gestrichelt, Bögen durchgezogen
    for a, b in zip(pts, pts[1:]):
        flat = abs(a[1] - pts[0][1]) < .01 and abs(b[1] - a[1]) < .01
        if len(run) > 1 and flat != was:
            P.append(("line", run, "#2b3036", 1.8, (5, 3) if was else None, tags))
            run = [a]
        run.append(b)
        was = flat
    return P + [("line", run, "#2b3036", 1.8, (5, 3) if was else None, tags)]


def hv_prims(sc):
    """Zeichenliste, aus der Bildschirm, PDF, SVG und PNG gleich entstehen:
    ('poly', Punkte, Füllung, Linie, Breite, Strichelung, Tags) | ('line', Punkte, Farbe, Breite, Strichelung, Tags)
    | ('text', x, y, 'w'/'c', Größe, fett, Farbe, Text, Tags). Setzt sc['h']."""
    P, W = [], sc["w"]
    shown = [e for e in sc["edges"] if sc["contemp"] or e["kind"] != "contemp"]
    for name, a, b, kind in sc["bands"]:
        if kind == "p":
            col = sc["band_colors"][name]
            P.append(("poly", [(0, a + 1), (W, a + 1), (W, b - 1), (0, b - 1)], col, None, 0, None, ()))
            for j, t in enumerate(sc["titles"][name]):
                P.append(("text", 12, a + 20 + 18 * j, "w", 15, True, hv_ink(col), t, ()))
    for k, (name, a, b) in enumerate(sc["cols"]):  # Spaltenköpfe und -grenzen
        P.append(("poly", [(a + 4, 5), (b - 4, 5), (b - 4, 27), (a + 4, 27)], "#41556d", None, 0, None, ()))
        t = name if len(name) * 7.8 < b - a - 16 else name[:max(1, int((b - a - 24) / 7.8))] + "…"
        P.append(("text", (a + b) / 2, 16, "c", 13, True, "#ffffff", t, ()))
        if k:
            P.append(("line", [(a, 5), (a, sc["lay"]["height"])], "#a9b4c0", 2, None, ()))
    for g, a, b, c, d in sc["frames"]:
        P.append(("poly", [(a, b), (c, b), (c, d), (a, d)], "#dfe7f0", "#7f93aa", 1, None, ()))
    dark = [(a, b) for name, a, b, kind in sc["bands"] if kind == "p" and hv_ink(sc["band_colors"][name]) != "#1c1f23"]
    for e in shown if dark else ():               # auf dunklen Bändern bekommen die Linien einen hellen Saum
        for a, b in dark:
            (xa, ya), (xb, yb) = e["pts"][0], e["pts"][-1]
            if max(ya, yb) <= a + 1 or min(ya, yb) >= b - 1:
                continue
            pts = [(xa, max(min(ya, yb), a + 1)), (xb, min(max(ya, yb), b - 1))] if len(e["pts"]) == 2 and xa == xb else e["pts"]
            P.append(("line", pts, "#ffffff", 8 if e["kind"] == "ident" else 4.6, None, ()))
    for i, e in enumerate(sc["edges"]):
        if e["kind"] == "contemp" and not sc["contemp"]:
            continue
        tags = ("edge", e["kind"], f"x{i}")
        if e["kind"] != "above":
            P += hv_link(e["kind"], e["pts"], tags)
        else:
            P.append(("line", e["pts"], "#2b3036", 1.3, None, tags))
    for g, a, b, c, d in sc["frames"]:
        t = g if len(g) * 5.6 < c - a - 8 else g[:max(1, int((c - a - 14) / 5.6))] + "…"
        tw = 5.6 * len(t) + 6                     # Beschriftung dorthin, wo keine senkrechte Linie durchläuft
        vx = [e["pts"][0][0] for e in sc["edges"] if len(e["pts"]) == 2 and e["pts"][0][0] == e["pts"][1][0]
              and min(e["pts"][0][1], e["pts"][1][1]) < b + 14 and max(e["pts"][0][1], e["pts"][1][1]) > b + 2]
        spots = [a + 5 + 3 * q for q in range(max(1, int((c - a - tw - 4) / 3)))]
        x = next((q for q in spots if not any(q - 4 < v < q + tw for v in vx)), a + 5)
        P.append(("text", x, b + 9, "w", 10.5, False, "#41556d", t, ()))
    for i, q in enumerate(sc["nodes"]):
        v, tags = q["vn"], ("node", f"n{i}")
        if v.foot:
            P.append(("poly", hv_ring(q, -4), "#ffd23f", None, 0, None, tags))
        P += hv_box(q, tags)
        top = HV_SHAPES[v.shape][1]
        for j, t in enumerate(v.lines):
            P.append(("text", q["x"] + q["w"] / 2, q["y"] + top + 13 + j * HV_LINE, "c", 12, True, "#1c1f23", t, tags))
    for i, q in enumerate(sc["nodes"]):
        for k, number in q["vn"].foot.items():    # schwarz rechts oben, weiß links oben
            P += _hv_badge(q["x"] + (q["w"] if k == "foot_black" else 0), q["y"], k, number, ("node", f"n{i}"))
    y = sc["lay"]["height"] + 16
    if sc["colors"]:
        x = 12
        for nm, col in sc["colors"].items():
            t = tr("ohne Angabe") if nm == HV_NONE else nm
            if x > 12 and x + 36 + 7 * len(t) > W:
                x, y = 12, y + 22
            P.append(("poly", [(x + 1, y + 2), (x + 23, y + 2), (x + 23, y + 14), (x + 1, y + 14)], "#ffffff", col, 3, None, ()))
            P.append(("text", x + 30, y + 8, "w", 12, False, "#1c1f23", t, ()))
            x += 46 + 7 * len(t)
        y += 30
    used = {}
    for c, d in sc["cats"].items():
        used.setdefault(d["shape"], []).append(c or tr("ohne Kategorie"))
    if set(used) - {"rect"}:
        x = 12
        for sh in HV_SHAPES:
            if sh in used:
                t = ", ".join(used[sh])
                if x > 12 and x + 56 + 6.6 * len(t) > W:
                    x, y = 12, y + 26
                P += hv_sample(sh, x + 1, y, k=.68)
                P.append(("text", x + 50, y + 9, "w", 12, False, "#1c1f23", t, ()))
                x += 68 + 6.6 * len(t)
        y += 32
    kinds, x = {e["kind"] for e in shown}, 12
    for k, t in (("ident", tr("ident")), ("contemp", tr("zeitgleich"))):
        if k in kinds:
            P += hv_link(k, [(x + 1, y + 8), (x + 35, y + 8)])
            P.append(("text", x + 42, y + 8, "w", 12, False, "#1c1f23", t, ()))
            x += 62 + 6.6 * len(t)
    if x > 12:
        y += 26
    if any(q["vn"].undated for q in sc["nodes"]):
        P.append(("line", [(13, y + 2), (35, y + 2), (35, y + 14), (13, y + 14), (13, y + 2)], "#55595e", 2.5, (6, 4), ()))
        P.append(("text", 42, y + 8, "w", 12, False, "#1c1f23", tr("ohne übergeordnete Gruppe, nur relativ eingeordnet"), ()))
        y += 28
    n_c = max(20, int((W - 40) / 6.4))
    x = 42 + max([100] + [_hv_text_w(i, 12, True) + 14 for _k, _n, i, _t in sc["foot"]])
    for k, number, i, txt in sc["foot"]:
        P += _hv_badge(22, y + 6, k, number)
        P.append(("text", 42, y + 6, "w", 12, True, "#1c1f23", i, ()))
        for t in textwrap.wrap(txt, max(20, int((W - x - 10) / 6.4))):
            P.append(("text", x, y + 6, "w", 12, False, "#1c1f23", t, ()))
            y += 17
        y += 6
    for s in sc["notes"]:
        for t in textwrap.wrap(s, n_c):
            P.append(("text", 12, y + 8, "w", 12, False, "#555555", t, ()))
            y += 17
        y += 4
    sc["h"] = y + 14
    return P


# ----- Schrift für PNG und Sonderzeichen im PDF (Umrisse, siehe THIRD_PARTY_NOTICES.md) -----
_HV_FONT_DATA = (
    r"""c-ri}2fHjs(kAp*;KRddNS|4Y_uhN7!y=3KEN+3{PQ50ws*jGOd!>;y^G!d`j4E#T>8h;E$jGp7eDQbw>hJoizwt#`?d^*{{Ne4d{_gn47kQ<("""
    r"""e5|+gziF5{+S^PG9~}kMAKtz=iG**;`DcmWq#Kp~fSdl!zdG+)2ku(a@zz#7zb<tJRhDmCOY&`VY5ukc(e}gZ;9ud^f6sa6KGS*U*3SDijHaE>"""
    r"""C>`VN^@-9m&NngD8^>PwZs)(xU+bGZQczjnjmk?--Cwlp$_L~;gX+Trsp&=>gEyY0O2!QG@nZy4iob2=y-l^{Z+ohyT0i`4AMH-Ha!wuYtjFeA"""
    r"""JSM!Vse|8g^8VgEdF8xgK7a7mu+-<vX!YLCTbH!X&olnp{Qt~P)_ObthhHvC1c+J-zL|PpuJf%<esT`IuJaGiXJ>pcPNKHAeqIJ2ThB!vxb#x>"""
    r"""?{U8BalDOl*)!*K_-TVI2Wsk#O1@F}_WXTr{QGv!?dW(y&nI<0yPs^=E7|1y9G{+l-7tUW5Y8#+=P>g**mKFx?|8@a|GGC=C-blBTwIx|(Vs&H"""
    r"""^Yn9)z{2O#s@ST7r3QZ0dnL=`nveJ-pU-ILhzEy(+0!#~@*^KJ`(;n+T-<gtP(CJC>SQ=D7MGU8X!)&7O!2vDtK&7!TbFYZIrtn?w3@%d1eJrV"""
    r"""tNZ11`TYd$!Q)&GPJaQzoz(d{ZE8UppPc8x>C4;>tqhJ8i>y(PQvCao`<w4b=KK3j<~uT&Z=H8690RC)ezwFL=ei#C?Qw38b2%TFqH%8hljtX3"""
    r"""YE@6ZfOx`Hw*Xb^c|H2Mij%*o+z&HrU*fJ373;iP<wW7Z^%O%M3U<+uaL8*&0JLfGGs_4ebuPr@wkdOvs^?3N&iOt6+t24z%CF^5>N#CCH*-nB"""
    r""")6T7s&$04KegHLx{{$nP;Ip_1ULKr(KBn^rO+(O7&Oxn|Vm1>b&pEJl{;uJZdEOe6f~oN2V6UDOHc7?aKBo)6TD<B$pz_I^_!~%f{-~XUIA6A5"""
    r"""w@k{T^Ev1D*$>7KJQU34`ITM(RG)au%pG=q(s1j+SK#$zt|Y2r7f!w=el>a3eMqIuztJwlufXK_WDZ`>JL{7&;%_*PRNg!uGUDHVGU7N-m@mEn"""
    r"""TanGMkspIQyvLR=CqJFj$3*};;-mB5kDR<6K%EOo4m+3W+%D&T!9H5W(kMz>;@=<G?pfPM8|vJ4lt#Gr>`w+ZR6d0vHYFwagp2_<Ck;%Ww3A!0"""
    r"""Dv)zHtO~E4Vucj{<{aFRbUY{|z#Mgo%_OH9cHL;4g7d({`=2rke}k0>7U}1x%lSS%H8LP}-MNP65WqM1H>5WHeGYp<6oBYtr6cz5V?dl?qg(jl"""
    r"""=Y>-}3We9gJ@mGN&n<^O!AK=oN^86subeed5LMWb6mI-|gH(WMoVas4k0bmI=AldYVH_v7cs%FGDC?7+dOi{BfSIV|#&c^HY@d?6z@*N<$>&bs"""
    r"""7J!I{Od7Z!29dBF=kL!`h=V%i`pI*C3i<FKIQbB~d#YZLSk!rNPD%?Zq5Mb<;xGO|s8y%X|Kf|$s77GoIfFSt&<=CvINuCwIi-x$PRcv4E)BNi"""
    r"""5bIb~94e#x6TTS^o#ajRfXu~x9z~M=ygA9(2^_-Gk~hu{N2p={Lwnd|E>00d;nK98tjq0iPA_kR13(WM`w@vFn4F8lf6OtSSC9In_#V_KvVVkk"""
    r"""9iD~rzM2H+F`OW58ZsWn!X3}i4UYLA#+c7(I>%gah|f2P6mUEwXyH+xIHf%ePV*@M7Ef;+F0F$)2Z8MlW;rEs8(L!gTzaE^dTveKtsdNU(&TWm"""
    r""";k#i@DD~ome*~HwhX)R;Qg0!Iq+phd(034(o0v1c+f+ZY?{HE2wqr+Ll%M~0nGMjtG-fCtWWkeooU@h}4)aP4@njOPKAELv84#o((GUIEd8H28"""
    r"""<8t1YPkU?zYJ=;Rptn}B;&G?WFZqjqbdT@Qv3|5Y%6y}A|9@=%H5rWy7kq=yMV)K=@PN`*q@nm#sxF}Nls>hn)1I~iPmR^$)QI!rJjWIVGk(%>"""
    r"""(LJD-o~sNsSb7)^fb-NXYw!wDo^=k-<iEjlq2PKX6tXMs2L&{B3c$`|r$UrMNj>j4BotB;1(B_z3F;KKTg|=?sFLtE=Ni_!f5mqjx-SWx(9Ms="""
    r"""EP61Uw!Eip%E~$~lg3fM5rc~Bp^=L)H}^0b+qzRUhhRwtp+zd!BFSdenRU+J<aXpq#&Z^$1Vzn}DcUlb4DVKErjCdIW^UkmN*L@1h;&Ts`F2nO"""
    r"""T38_sEO1^s%qmgmU(>!wI-M}_*$coEtSnJS=I)nF?Ni2AFNM~g_zQ-E6zfx0u;e@5u?RGMvIw*){tXs$U?k_Y^Be`$R;F$xbsh`_T?Iyobf?Ol"""
    r"""b)Ni~6|O1&3z-X@hMFLxQ^w5onEt#jLhDd(>u~=5Ak&`IdB8wDp}p56;`tWdE9d)@%Fyen*1W;&I-g1*3w@Km2WgMZ6KcKtBrpxK-ymgh%+zd4"""
    r"""3{>f|7kI8yXMh4uqqax_tUE=QK{<~B*@Un-KvBow!oURL>%ivp+81iRumJ`&i)-!EUi&Nx`$+Fi9W>GO!YpAXxxc|2+#9(-Kct|AY~tFNSo<Y`"""
    r"""(eNZ`gXboK-i>Q7%b&C%1F&hN5FHq4U(^hfDOu|H9GoKKLTkq}L#xR(Za24#+$o8CMYFb#ebqPkVGuBB6K6&{8o#<IecPX?^QX|);2}sg);r0a"""
    r"""gZa+1>|kxzf@4}*RN?WSxa&(xc60gZofO}s-?&xZXK7Y>(RU$Z@328Izt65v8mTkCQ4&ywn_cM`z?*|z=L&Ys!LHPC&KW;{-*qiz`4i~E_#0?p"""
    r"""_>oo&oK)wq9?Va2p)k(eClx*i{A~%<gTx9+3QxvGjk4^sG8Nh(?+SSW=R%Y70XlV0v@$9!G|UobzFf08p7wssCeGr6HcZ#%_iP^XgUvs6Z=Fwt"""
    r"""nhF2SO_o;}jOURH#)p>UlX8e6<I^ai`Y-JqE*Nb2^Cf%=7N3U;qE{Oc&bh^Fm9c(qC<y$LB_<_AXli7c9I_liVRO|j>MH#koB*EBmCw_{Vhj|u"""
    r"""P26zu&$$#3x|OB|Sb)?i=&OV-4POae9ao?zijQmqtyDVQXhG3HrEi80qI=g|mds^RdgrxTnAlq4h0a@7{C{%46-hAgLY9qx@*Rw(IqX8Addq7*"""
    r"""*%jNZ&<TYVhRM}9y5%!D2r(j05UZK%#y*{fex}Y2E`<M1+>?ED^vyk?W-b4T4x8pXG@2%Gi&fbdSRvT`t5ZKpqQnK9{RaI})+Gezgs`TjW}%D&"""
    r"""Iqw6xSSZ&ml&6LA+(KD=i>q!!gZ-Rd+`DPhLo0;IxC)P%WQv=wOGM-N);nNUU=ezrz-2h_b*F4IdetzjX`n3{vqRq9Q&4m)CaxtuX^>bjt*SV&"""
    r"""aIa!5B^IE5fr8!Br1n7tqHC2;C%41P-tF%!Q!eS6;;4p+jgiUJE?J*IldehT!IG^@g|hmSzIfnw`N-hLC2t=!{Ho_W_{rp?<Hkvu%$#K?F6`j`"""
    r"""CTH7P_VaA99=dyl)AfzM)ImWCXLpi&yo>3^o1H4!aHj!CQ*UjBI9VZvB^WA0f!mU{vK&p`E$8V`T9^!^Qup!O<e$OJQ#4XvShQ(|l=WHOX$8=("""
    r"""$bcOB@~iizYo-6Al`04C8z_2#APT8r@m*T6-cr0wq)y$oQzOc-UGRH&Rc3rbdjR?`g(DX?>m(N2!dnLlhhUZW2HUbtvsLnVs9kA<T+Y97x9?zL"""
    r"""(89wT$*#Mo^GignE-TRStbC(%R{i78Htmjk{gG{2MbUbUy6>@;8--D0O#j5T^ShK|S@3Jw9`8q3=CpfwuGSi#Wd^)J&B@#SllR*-$zA-f#7#EU"""
    r"""xOcle5&Ww{?*+cQsPjwS_n*4oSI&aur&DjN{z!uavB!PA%lUe|**|?Vu8Si!puknQLE|9^FK5HQa4hnmg|OnzDAE!vFu7@<Us6{ph$&^;a}a11"""
    r"""yPIPuh(zf;!%<x-?VZA>LAxray$AaMTUNe&Zdd4KHQP%}3lWZ>k#_{3^W3b8GaVA44fYrPR2VH-0Y{=^W7s!{oMA_CmndF!(31_HDfa9s%5k(F"""
    r"""x@L}-)GE}5vH#9l!jV+vxy8(I+TgyGHHu?Estq(kzRe{wnq|iF-(U@3qj*&qc@%f!su*y^YHdpU>Yst1Gc_#efo)FV01BJ!D3H;ZnuSHIIF^gV"""
    r"""_&liRO{$cPLXa5eFX^U$`{Nk$f>5D{^BnG!Bxf;QzZ76uqCs96?6blXtxGYIS_!R*rwdLfx<hB;vg;G*&C=9pE>=xUJqOx3`UWeF9A0>Z>sz0U"""
    r"""sh}sQ9@HWCGd4>JD$9mNNOQ=)a>!uPC;1Eu%&IGV7@}78A#~1L<Ki!zCKS?ZNxS5gMgk}(bNJg%wpj^g)Vb8v0{vWUO!dJ4Gp=C2N(x2?=a}ac"""
    r"""bZW)`ryR*yx(U{`4Szx>!MOrl3TXd2_#ZUr!3YnyUQdDXkd}Ww02G$=(Wz~nLgfLA5Pt{5<s9xqk-`e`3#I*l<Cr30KoT=#IYne1JS2IhQ%>Nd"""
    r"""eqe}D5janYQKgkUa>xlR1boR!q0UbK33z(w&@J*0B8n`x^01$9PK=u2IQX(UT(O<IS4<B(%iG}GL5z2Zn<;b~l}VWr9Wr2nJ14JMz9p(-lS+$x"""
    r"""5cn0Xclxqm@zGa>_%mOJHsF#!H`~o9LzR|XmUE?$!W3qznD7}uK8_lSm|`>Y&12@?{%5aP+R_n=tc4=4_9{W8EIHxyi?Hx9dQk&D9a!~@P$+7#"""
    r"""teRr$(TA2aPRJWsAabsYqPD`V0XF2x(&^3SIRCjl&H*ih8Vjj}cukThXiPLv@GHIfeOBA9Mh!bt-2#QHwRgDDrb7JE-eJXni5iapiBCCK`f7G5"""
    r"""VgO|vZypkqFbby_3&L)#SME=1@vuf(3iEv3sYY*UZK5&*exNV{>*j}DRC)@|_o^k5aIe*lpPGEni=t^);en+N+8MHL)RPYXoE|IPkaPaepL0Gb"""
    r"""_Mw>%srT@OLE(o;*2&Wj?g?C_C4yr74Te3#*z__hl&ai{b9EgOEE#W&G?~nijZ-qMPVcF_hITAs2vX_GI;7;&q5CF(_4(&Gb9icZXxx>DLJwa<"""
    r"""QD|u>j9+y$!ttxa64o1i4Y05%4+l0soU~igV-<b+Lb^^xpS-s4<|BJX6UFKK7xwgxBf{CBO1JGskuuKJql^esw<o*BKjh&&&BI6{A`e4>5H}u4"""
    r"""Bhu5r9Smu6#L%+&{W&i^&O34=5+FX{M)3<0w}yEa`~v@hrhxp?C_j~O)EUDqZ+<AJ;9uOk_Wg^Dyl&JeV-H~L?LcX?){Uz4r;@QZMW-Ob)SJ+="""
    r"""|0O)T3@652_pQtm!SY>{6mxugQ6Eizf1-xHF8?wXnsMM~mQ%cQP)jUT-hF6*X1OfCe}^ketbgv#QN66~;M}zE_d_}&Xjvo10Bss9$4%wExx6<k"""
    r"""*G0Z)EPJ*z)hC794x{6#4i^F@d1!Cqj2esDg}j1_<H?((04Uu6bjX!ERT-w4CEX}-%NR@#!tUa1z)X2CA7pQ8Z|{OE2W{%XP2KLBx_MJ`+W(ck"""
    r"""zxvQ};aabSE<d)EWSvd5H2nLEGJE!Mqr_VO>IcEeNV7~gN`L*Y!5lh|Jw>ARx?MsohrY{cQZNKZW|eO+r|`lJtlFUkDhtXAbp$EAh^)d+#kDBB"""
    r"""-Lg3zhr>nLQ(W&<$q^-hyA2jQ4W?Qg{M4BFCja`SEOez;V)1K>Gp5Y+$ulk%;U>`R*6<%9CsE-VXx@7Azp+iqAHVBV>gc!#{r=xPf4@4_hozC@"""
    r"""+N3C*ln$ij^I?q2XdRMbn$(mb)u(#F=|NuMD}|9J|Lu?w4^Q_{Uh2W8i27(&aHmkFCfPsJxP-z74FFy|sjGCkLpPE9r;iLNr04de-?DWFY~gXr"""
    r"""+^9P!GskhGG$;SowSSt_yF3(#(Yti65Z^#P)gO2RB*R%K&S9RV2OfdnsSJxm>W6pKzr981+@fmIQ-OPTdeO8lIC|+}av)5)!TO$VkV1?Uijib7"""
    r"""!h5#2{SZ1{8cpr@y20AI!LV-7$&nIg$g!J9WTfqevBEC%=wTRi2h5m-M>AlB$|UE!LXq!9ciEzQ&^3Z<i0&b$22_2C?n#lr+sG+M{R#txvZF^A"""
    r"""JWPY(RR23qnlv>)DzNZufN85$%_R>BLK(B|4c>lagV&X|aw2x42}*H-Cv?U#_)My<)lUaSRfMYa_f?T9l?Xl<<&aiUz60Ot-~Ay5g8Z8$v=)Yg"""
    r"""7+HF7TfsXFRzK%Rwk2}X9!M@2Jfe8^VyX4n0HLi#aw)2NdK3{A2a7)x9&bk%i8$^f%V8xhU36YQD9O*o!Z?m0I~MyHN!r7aMl$R1m&~mH-X)_}"""
    r"""NZ^A`E;Hn&K4M77Pg{ISy<#fv;A&7M!B}wRF$zis{9?9WmXZiF`-n6wrm};1hkUK@S;*){(6lQ$wPfc}qxy)QDNUJ_?o}S7=qBJua8G9b=qa3u"""
    r"""fB)LHII78IppGfEr3E`v@<k-g@esHXD7|xykY9%Tfhn$&N|utp8!eB~oSe>Lh5V+lT~knoSE?$^l`ndAc`7<%FO%L+s41D|FZ``AARIEH-?hmh"""
    r"""r}RApXc^o)B2bHvEWJ9}Q-YW$4#A_^xw6EkNKP*PHv`G%eo=@Hti-+1<_;)};?X|CW`WZTyGbeym$B|FTpHXFVnh65AbW^eAapg3LJHcnj4<Z?"""
    r"""!Phg3lRiK}9%9ZESHYCyB@h-;-Vuuc&gHN45laP-5(LA)9xC)0^oPUnvqORz&XQSG^A9f)yt~Z&A)CV~c_>3y8S7x00*Na&B6Ix*+g4(VWEoDD"""
    r"""jI6D=T9d37;e$Mt8x?lZe|Y&1c03MJKnFBD^p1S9uA+rw^qi{6bG|U|WQOK~c+EvA3l&tRa@_0)!&E}dV6<GcAu)q{+sO!}TURNpeP?KnOYI-Y"""
    r"""nW><(f#VT$8x0y}s(tBtJHI90{Xg2<wI24Jx$tVgMB3SKDQ&&INQl81rjOtV@sQ>fSO1Sui!pfI^(c3U966OBIU)_FTg@T9W?wZl#GbT08~-I+"""
    r"""NlA3igWP&*Ra6s#qH={W(@F}!e_?+l6=7xiS>YIi5VLAnFZHiP>N9pY+$_h?TThIMQWd^*q-IY{FvB$yMrW0GTsJyK-ShFE+$<9(D<PeRGnk8f"""
    r"""Da9tsq44p&KCK<wN7y5*wv8mDclkU?;ax;PMGO6(UJH$KCwU;3pBUBxTq7!i+F9XO2_4f@Ae?)D$A^5tf428#_w8zli%joPydSAQnFx(M-6({Y"""
    r"""64eKpM=)Czru<@Cv~#C#&l(xDbKIz*EUb}k)FabhrEIE;Jny4&!oRt1Uz{q$fC=x3{k;=)WBdGJ|6s*%R@@q=){WFC*1q~?sMg!m9?5@x-WPTo"""
    r"""wq<jWu^?%i!ha2a)O}@crr3WQ_Kh-D67Fwpv-FYizWf7{nZe=Cl;evmUeo{LN~njzBmWkrI|xQzaSDo}?9E#WCr#3qS2bYTiC0Ck2qschsto*g"""
    r"""P0<`?&Qzw~log4pID`w_^JUqkFRw8vCz386z6{PPe-1$!9`d?6w*=JDT(rW{N#-RhZ7Ipkgv|_3q~nJw0)d&)d*nMygHE()8@-v>9&}{!Xa>cC"""
    r"""vLx@MN@pnA<b6X9%plA6!@N(u3dLw$F6C}t>!b7JRVX*nGQ`=NcYH(UcBOKtGNs{ThUb`O9<kKo+9S**obc!0agJG8iQ^n&RZI)FUAmT1qQ-U1"""
    r"""I1EO&%Mhm=xT-iYMAaOOZc5$YA?|rm8cTJ8*tv46I0FWr0S=FR^VM^PBy+;L`KE3cRpihV=xA}HDzUu8o=ftdGJHvCo00uY$Av`Yn>^od^rkc0"""
    r"""SQ1Jlul-IbM>?}S4R@U6H+?70<Le;tvqU;9v!;3^jb>-+ked*6T*a@~;1<;jM^=+^vEXlFMpSWDAd`ZZbpGJ(b#eC|BO~ERD3C4!zdASofe0po"""
    r"""mNHpGl%l2x=kG9o&2Zx2B{dkX&ez*r$b_jG2~%|P(2`a9KD1IA<jPclc`9C0KJ-#}nVA)2tOi3%K9KWA@P1{MDXNz2T{7&bPQa^5hH47!Hzm~b"""
    r"""-$<m)3?D0xTw59U@Rsgc4o<sj--c`2Ftvw7jB-4(G~43pONkgP8GR0wR~0ajn#y|AyzosmQ=GqVu1sdg!I+HNWn=JRNv{XP!!N8FDU^aKI#Qj0"""
    r"""=DaS1le#Pwzg=q9yCX@DA`Dgv6G%DZOe&o=_LxskO6*SQwW+KmKy3c$WRJuZN{$3BnNZVdXUJqdFN<ZreEUeXBMXkGg@Y4r#Ia$)J)Cl!BR!OP"""
    r"""v1EW5<<d(bX~i8S?NzbXwB>OkEa~3Ojy5Hnc`#gxZ}(F0Q&*yRh;u}_9^Dmm-6<PTMVv^TlnI&5XxMi;A#;Sikp{2a(POi&DO%sbx>c;(?yNh^"""
    r"""R``WZqhMV)SwJaKp4wBP45r-3uJnbk0LEHn35JroJx`D(QjN3c3Fayb2AGYE^n%Jl1<uoVPZ$nu-s2X>zWDQY5%SyOFbzV<MIbP}w9l69>DhEh"""
    r"""Pt`3z!*mtPq*};0kSu4{royIIjVg2~QV4I-Ax(>j<+91uJ)}4ePUNP}(efq#%S&59;+-o4R}=|WY)P8Oi~1x=B+gut!+Ov|^%8@Q4dnqpGRvn5"""
    r"""Pp;NN`)n?<A_*eP6_lOVq-x9LOvR>nylPW%)5df65h19PIFcFZk_j^)5Kh?!kHpf-HYUJe+LS>gA)(?3!6cAZkjk7htuzaXwsrwZQ|4`oeUGdI"""
    r""">;O$@Pg-?}itfKeVzb4_h>&?<nx-b2$;3H^jj%a#LXN5pt2!tqwMt%P=G0NW8*zZbH$!SHACkGsAAzgxOx0sJkv*%ZwkxOBdl6tFLl08EF7k?y"""
    r"""J&Ge!f;a1I^LWWQ|J5Z%`toGKi3JB-alJyOy-A5&Lq@k^HDI_Lj*h-&hoAf#ppus%u9dzWE=N-Jxl%%y``6{HYfATR&5A+}MWKeGAnP~t%&iV%"""
    r"""R_5D*Qo>kVtN@KW)m@(@4=fcRRW4%=a6&?FXwvBZYY33C7~WD;1qxZHRd;I0-)oGNU@LrcQJVGt<}>dJ>fvg<<&8*XQt5)W<La(EHjh3KXOydh"""
    r"""q^zY8>0dmTaq70%?_;T&8Q0!EcngmHzuj6?OE$(~=Co;LG9RIGDxEJbA1S4(JAw%lo3L#8R_tWJR@A)xch|iA=w0>K|NRb3R(r3NKV3sU6&0^E"""
    r"""<vO-(v#Woom_~V$_$|@T8r58Peq%ThL^$C+f7QZ;8hlm$aTF6YW%BlJ$2U=P)(SrK{NH!yvy!e|39HB&)C~Qwc?UPAGE)djI6_;LaAcxpWz2_}"""
    r"""6-vPAjx6zxGs_n`o1P9ghr*$gE_M~H+Ff>BSIzcd6s9Q2Q~9c0ySpFTjPUO6u8Ymgh{0_0s*~oVw6_1lO%we{x`3l3UB(Ycm+?L6GQ8T0IfNly"""
    r"""ils~YP`do;t9|HTf{W0rJ@XIB;_@Vm%X?YOnfo8#S*ST`_=>8|lxFQD5^TcI{aoyk+I3{JS}Dwy`cBiMV%}|<thy~l2Q`G?L*p!OOR+KrWzE<c"""
    r"""F^W*F@g-|~Fk5a$N`8B%rZZ790+VnfAR@qI0-I#u1!6d?4K<W(DN4ruPoHMTdz$DFkS#sKZa?Uu09H}9R0`;ZJ0*h`$15@z#}Dw&Vg8xsmY#h^"""
    r"""ts_n?ys}R(jpuICH^-7_I3oe0C!6$AwnZT`SQD*<8s9VN^ADKxnQEF$dTPL3pP+)b_26UX!OW<Lq><m!XBzoQMt<IfdW9S5zI6Zdr3_y-Xg$IP"""
    r"""4TvrB`zP9<QF}wT|MzTA>oWwKYLW6z*otBGa&7f;ZS`_Vy)>Fx3ZB62Z)7}Y9T(v`ph1tivU;8C<rk(-`fPHRpJj5Ex1VkQwr&3geuy$R|CjBa"""
    r"""y$MnJ+opmj9}3Z_!WO!7QuwUoD_WX9$ObE`byyOuy_n&}YFrehI5t%nGpk4SnK~L!|3~Uj5seRmse_=bP$DHx|JO?yg2Js0by5&f8IE7q;Bk5S"""
    r"""cn6ULW65zY$tZ#sBqPifgXti`2`lq(traZ#9`${NE=Xhs$Rmo)l@uqjM-&tS!y{tbU}^>l5j&x0nh_|2%N1?M5_PF-suWnhYv$L{|6~{L8zo1f"""
    r"""KdZ|!=`zwv-^QBFHVF4F=K{_7!N@D-DOsinJ7Th|f);>mn{1bOAKPX!h2M`j3R;tsMEBWllP)*63I^#iUiMfCzW`OfOObOGMG!ZI_y^%6;a)*r"""
    r"""hBT&A<P@HlJ<2z+_;fIk3CJ4%+ZCC?8yPv{p~_Mwsi4SXv51@M1?xSGd9w*^hP4ael1h%Wvo6X?^Ai>KxKpaP1clJw%E47aEJ2Dh2MQlSqXe;`"""
    r"""__uF{;@mrQx?F%%lK{yM)-&0roT7RbmyHb#OTvN>S4sv^P{N>!EFvdUg3^Q9ai_8p`QX;iuF6wBO4#*6{j&&yWg`FH#vD<}<WcOqIEq0IAyV;I"""
    r""")j(I=vvqAh=CLcMRo%=~$T93s(&^2~`ro%usL8?KlpOqxW!xSe><3D9Mg!o>N0dq#pozznLS!n$qs!N((q)qUAGchdsRu<)&sv65VuVR$FkoiH"""
    r"""aKmA)(mX7WQ9yIoa38^TYfEM35VWXZhX;brR=#6IAcQTE?Pm3GF|Eo8K=_xQzph00L~}rY#=;@L)&F@jG@UTPjaR%6I8xWmq-I;P#Kh)J5za($"""
    r"""H#kDgNbxO}s7!fzLaP5?`^m>f+Uj9u!|{_SvKTBCY=cbcxs7XwZVM&MgT4u5vM_2IKE=IP;ZJhuaAyz^Oi`4;Q<QO9T6Vn~+>6*UM6z1OcFMv>"""
    r"""&3(`I^?CvvU_#s)hAg8>gG|l`0$<R|9xUvYw;lsJZb9b%`&tO^HlEYU1ZXOPT^HdQ?&(J9%S>=0TA%qMH0OVZngMgU`vq?nkZ01Q#dr)-Lzyf}"""
    r"""F;uWxItQuq@FlP<(;bSSH6}B2L@?<JUz~r1NURj=q8*VfFLYPsoiP}Wo!*zT-cTA1UM)QW_&A9#N+I*Y0tCS?PErIk5;$K{F&{OTd4cJaIF_0U"""
    r"""R_i`giz5p~?@X%4cU={ZMahdvrwp%k`QDEf-#vWtKe8$)+Em!Tuu8ivzr>vkUig1-sxdu=Ro^_jk4Ok$9?_=oEr0X>?xl?f<+peeUc<vcLNQZC"""
    r"""aaHDfl?tlw2yMrBYqn`4d9a*FC2H9B&DnyHVGF>CaLj-&zPHg#P`pbHDqb5eo7ap?vk3#9ZOA-h2@=}EcrcyJ!r+VXjg_UR@2FuAQz;Tv%c1(4"""
    r"""a)feP1SE#<fXCDfF{aQo5`=Kg&G&vdD~~=t9qX}Inzz#0xhLl<+^B3f=l{2>)Kz#gtT~n`h@-ML1_RTV1EfHh6e^6YySju_(o0dzsZ0&#IVOBM"""
    r"""r7<K`d_!3<mQE6U285u>i3`DET)HqKh*gQuw^Y9=q%ouyRizmzNf;E47-fl(k`Eubv(O)pC@O9vFf#e-O04<YDSeslaNztTZ~Fydm8vwD^E5D("""
    r"""A*EEF0KnptWctEBiAq2}A%JvIapLh27d9IUAeT|3r@^L`^Sy*qvI3}fN%iD$JN=76#r0sVT_P1#Ao)fON<Ws*JHM@~j2D(hb>LNDZZ4wyLjujB"""
    r"""qjB3fEG%VZx9*+70-<)e6w@EuGCZUnlqT%OgSu9BtYyeixN}FQkc@TeR8Fm*A*wJo$-?^)NJdx<n%qZJ7eZg5xj;kU!VoD!zhN>cPF$h~!DP6v"""
    r"""%MGgyLsL4;Ie1&3f-UL8wu}<x;zCn=3JHM!7k~*KwFH1^+%2Lm2(j@-5H^C}ZAw_JOr3{hL9&8UTZ#%VYuOMx$GC9MR(F9TRjwRGDUEf+#R~Kw"""
    r"""zDVH8GH<o1Y{|%ML#TWh^RO6D@h-0=lp2ke=(-n`BXjJc1lcW=L1l(1)(AF$5GX5ZY>%k19jcjRVa>Hf7u4DiR<3qN7G}F@ZJ?ki_@9#xUZ%%n"""
    r"""sYHW0-*jV+NHJm-INwa-D=~ds2o#;{N58sq?~_nxan%Uue}g{&^_+QxF04GsQ7p%a1-~)+auI4_mJ*oti6VeK90b|uhu24{aT>~P(G(zj)WQ+Z"""
    r"""(t%~5LK(nC$U%kLf=b>hDdx#4<XiMB=Bc%)nPM9CYEHA>PNfx2CE~I3S&QbpOBs?%9nbq*%XZ<)f!EZEpqD%4<j->4DV8_$+fC&j-(Hl!^wPfS"""
    r"""n|>qodx8s@%6?8y7opLx{HZG$F|uVN-;`biA}~VTjpWe0^G*4(<E}teW^(<2{&aq+rV^K$CBzw??elwT7H@yyl)=3-TNt;X8cQ{32LtAOD$j4o"""
    r"""+gKvSfyEVb3LlMv3w{eyEb*9u$4yuJ^sfYwx?Hp;TyHoEsv=c%9hEM*RdbYh;A{qy;N+Gcr@<>ucsUun!Zi?rK}2|Z7J6Iwgyc_RLP(0Defpi3"""
    r"""m{M*zdS?0LLp})*kHT{8N88Ya*a%Cuk}<B9q9YIL8k}%R5oxG$0jT=-!gni5TGg$DUf=Zz0`i<@u&|KRbS9p}A=iY`hloc<t*3L#$Z5iM9PpIS"""
    r"""@Muvp1QsdJ6aybBlUDy`xd#d(a=6799KZz2Eylgu>A8`64pmCM@N%dn084l>VIHd8kTie9V+QV1%L`I2M-uvwGCY+9=LQLg3?Rz34k-h!OKG~c"""
    r"""U8#cMAT{$iLakqthjQE(nqW;vypU6d(aDd9D-gvG&(R34t+K9E;gTW=m|a)YrzGE~;Y8H^XZ}v520;zySo8LPRYQ(362FywhgAE;RDS>oWJZ;S"""
    r"""5;i&v=;RE-hhU{u$R;NtgV55M51J>%pblAGCUCMU;xhzp+YG-!qsE;8oP)H4c!o!~dS@CA5*Y`EPS>vpd{ATLxUt^_nGT1&sVv<>%yx7qkP*{W"""
    r"""HTB&H_DrQ8da<Fk1H3{gviut$TA+{}Q|bFuvdO6Nq$<5E1>zx1NGS9rDWwhKx=Lk|$B!w}s=3b|8Bt<;@+}5&%+yOoZ&rx6AxG#zFDUVj6+J0J"""
    r"""A!Bqz{Z)o2R3f?Rg$8*f$MU<S6JNDoxj8pedx5U{#K47LYB?<#=gE%av91YtRdfh2!Fvcn*S!srDsPb8qM~Yonox2G9VZcHv8iPWBw-egT+dNi"""
    r"""(h0Ow-G_k{lE(R}{dR^SJsuB+6(lqO37W!ucn{e*P*_3bQ!CTJh#_F&-n&x-1K+y$6_n7%2o<uVX$tQo5Png*KLQhlREYvaI?0)=t@0c;9Wo%U"""
    r"""5^lhR67X3aK!i*w{H8{Vz8iIpsq#?b8W8ZwNdlx8L>Lm-s*XV<8&RVbpgS9_a?Jo=Gg$4SBcQfyhX6v4gkoFG#vQ~M#Tr?euEe2Wiu~%Ff2{+P"""
    r"""g_2_8lo@p?jZZ?hbU|A4x>8KFyaDiy+E<d4NPzxShie^~*}SanEr;FpsEaSYx<MUpCw8Mp+td<zadqiF3o|cDhGSP(3uQd4ZemgZv!q`hNZqv+"""
    r"""-;}rkdgM{>ltSXrVaIaC5O2z}>n5+izFZ)uDJ@UM>_6Bf;2He?xZUWR&xYjZ&%S+~7k{Sb1#3^~#;A6TspHi}>06#4n-a82WyNE%#!5>Q*>D2N"""
    r"""LV^vn=o)5Lcg-rhYq{T6p_M~OTtP^7c1Gd2(jCEmcFX@7NTylU0l2zH*QV+oou5-g5nfjf8i<Oot#&@;Vr1l8cUm~;nJ`&4hdAdZCd+~G-Mp;8"""
    r"""ui$KJY=Xr!^;sfe9VZE#PzofDX1Lg0E&{W%s-i-F!^BSE5XZlPILML<6@4^=!*4|FVnpmp<0tTY2ffA|41^DX2ud{H$qr}M-MDE8^>6GNEmAG}"""
    r"""Z!+7iC0=zOQdPA}N*u{f3ociEOw@yo<-g%Ls^B&Iyd=n1>>)82cg)M+G1Q>lj-}lwe_JlXjmntX9h9`)N+|K5^ers9i#l%tgu3VINfxFCaq-7j"""
    r"""<)(K#p#pXhUEWn$dSf?-N-ju2!r+XgtDVv$r155_4Xz5MHsQq(*r&>|Biu1M%6dTXk|GELAqWQ%r4E&uV|97l<6tIU&5U3UWF#An&E4}1mXX`!"""
    r"""3?*V93IM%{QGn)8=&dN(S&-SFNO0OKUp!~SnI)n8DVBOs=WJc`Sob_$4f#m5D}6TLS%(@R%C9d=jLP4k<N~QKhtk6Emkv(!Vp!PXNHMAD6h%4D"""
    r"""%AHbM2Bv_hOUofjzS!VrtyUqzn)eQ6vf48lRFbQeVztmLsw-1Me?!C*HuG@{l<Hs|wKY}jstAPubjjGyX(NV7BN;0@D}Quf<(bIpBgxtsVRNw7"""
    r"""U7acWtw&`<aTrfH!VidrXpHi3X|7dk*QyPBU+ak0M&L5JnGjaGDDKf!cYP}FM7P<&mN7eNZ0_*)xKmEk7)mIB`%l0WSy>sgMOMaARz?86Qf+K5"""
    r"""VJcB&6$uD;O091|9XgC>Ks^q%rVv<OXO0+72NnOggt1p8MD=X+E&<78m-Z-TfDW1rLagab2$i5kdR3&T()Fkc()t$o<4)65`q)Uf3TjLxdogq="""
    r"""u7%3J@FN~sfSYW+vPpf<y}l`bT^RP+q*@KK`R7S3q2e<2o=C>YyQHZD&f4xZ7x&YdZ?$vWsBtsKzM5A^3KD{~_>2`W-d%`#9n|^l^~0P0gRffR"""
    r"""Afvw##*>IQ6`aG<hbuvZ8Fv{1eSZ*ck-4z)Cov5IBnhQGgFNJPe}qi|0<lWkRC0qSmsBcO;Gq}|+;VpCJ!Z&|$5Gy5+}ArDm+qZ>wluYQ6C+>L"""
    r"""U>7pvcTOV~3>BvLwDH68jnXf9ux{!}9Lp$XW8YESX^r&-MIKN0BAGVW*0ABs0_MVeKK)6StDTwBs(w<JnozcLvaQO7Hj&fJK9+hgn@mpsn$)4*"""
    r"""a@2yXtH=X5M#OAMLHVarMX}1BX}Zf{=nG`xW#!u`{3rBW9W<&upoXTX5K_0B`UqiId#Wxw5xqBTC-#e2TACIn+Z;CIilaV>O*_JJTs8qo(P^I9"""
    r"""msI9qTxIlGYvU)nXDj>s8ryCRQ<YS|ZJMuHRl=;k70OGn1d{76N(@$u8LXCIu#Mc2kK;y}t<tzrU@-Wj+&pAT!2&E+U;{`0)di*y3^ew{VlLIX"""
    r"""QA)Y0H^Nzmtr%5fr8||m(bwoVYT`-6wjz^E=#jtzLX|&Z{4p}=m^_PRj~vOjnB<^-P3AX$qLZmiVnY_u?rL(1!+H>oA=EY^t{;vY&m^pzNi-Lx"""
    r"""9(A>az*V{!DX5CoT~)MeVdBoit<&(P{G?PeIi4k*4vhhnP)L>AV6l_#b%H?Cu?I68=FnKterwu5ny#-vgFPW+@ygQ`6qVQ_2p@NBVdtM@WdJZt"""
    r"""?A6AiV(5+IB5u3;+iO+(z3WZlJ9(~;KS#y|2zLuj+eTDn_mMzLpkjUaN@P`{k6Y8mnJQH~XL<S9ptnS$AnMvPvNA*1A)m(*s;3)eU3*4nYU<cU"""
    r"""2=~^tN0+XRt8{HbO$q+ox;8V?7Twg=wYxv5%YQ@5)olTL<nVO298xdj652MBOPJo#Lfam;jbL9%+s20Okpx`)2@w+6m7Lo4A#IRGowRMRv9xVO"""
    r"""4G%5hty<JrXHVMpcN^jdi__gDkeQl?J(<kHVD|BFQzI4+p`%4o_SRrNlImK}t64c)$q2tv1cqT(iNU6dLe{M<_M<3DGVZFnfSPUmd1`EGpHK|5"""
    r"""sXl;=T?w0kiPb|uT)o&lVp`mhERNXFAt@hzML4YsIHVl@H+!@IJ#l0M93tC}O$UyEk9)8caCeIV!fzFIEmEHnq|#;s)IEk96gW+XnS6MCVuvdK"""
    r"""jLqOc3g}USg}>x_U`Nf!7*!*AF7-+`>Yg3-b^0?v)yGQ#4Zb^|xRf6aYDGe&C=@PD!W5Gl*V*`W{<C;dsIz`i`t!P@8-BfWTimD_d0|g4TK+6v"""
    r"""6af*v9x1*u^hZ(1HC(khC0bNr+7cBQpnP4_><&#V9zB4{KdEa%>Yv4gpheFdyM-279RhD`MyI|>oUHSDs736-1|@jjlE?M@eif<sOXpWh`lJAS"""
    r"""^00qmLKq@t!${E0PlbWGXa!~V#Zj{Of@p?kU`12b#YBM4t4tD5II))+c%AZbE%gOh>PL<d5hmsQ71J$o9<Qc+#U+RO5QV_%VoVO0g?a{j&#QD6"""
    r"""_3G`LN9{Sgmb(3UEOjcu@t6ozKLSH$Q+TO2BG6eFq~>oq;hTDT`Tpne@`G`TSjD0)CPVqq2uXFNC8@z&@h1#iyJ1%0uXyEsK#|Y8_$*r(2%KQ)"""
    r"""EItaUR^o5)^i>41F;$ccFWU?^-GY?>hl;X|W+s2~jxD(b7bxhv`Wxt%_!U72H8R2x4uwWb_pfHs$fiMNmD+~XE&Yvvm-?H>b1m>-cdG(Rpm~Lv"""
    r"""BWSfM#R|KK$CujshM`P1O8AR?-6<6Y9raGBe??z+YN~DajbN4Rl1l`?K1@LxkF9T-QJC0xd0xMsul6lJw|xs5`HXNjw!@yqD%aw4`)GZZTeurZ"""
    r"""%HLR7$~_LAF?KjMC4?U)O7yXQ9O_B(aHqzqPk=q7G!BEcwBoWRSfD*^_`*WO3Ar3O)I%7-PcFx=*YDJc<rH`$Gz^w_NXyKjd=Vv4%2x^1jMQBQ"""
    r"""AHUn+%T|iYR*E2pLtk8XYDV{pr@?>uyA7U=c%=>ISOem|OB+NrwzR=b(YYcOX01D=7sq*d=!6~5+Td5e+e;#^DUSUWhdoZ1P5Ic*d9z`T!~SSD"""
    r""">S@)!{^S-fryqC3tTi)1FbFJmQLxXgQ|IygsBb>wQ8QiwggVEpFxZe1ccbQp8NNU4+s}9y)X!M?y@&g@5?XLg-gZR^4fs*&o#IW7;2yY>p19|`"""
    r"""&lprmX{&E(D{bXQX}#OEB>V=ZT@d#f`6lgSa+(2I<o|QqZvCPrUt)G3GPGaVzDqAaRLxC&xT*daZN4~<`A?*s%(?VE%rDjwz@$Mg#0-^{MjsT!"""
    r"""BS0IMUGOscu-Z_4QI%|?Z-yC|!stU+fkSRg?}uahsYw2S(N}V_(Fb*kMjzv=%@u<*`i^CT40%yB`Va+@E-;FWJ~jp2CLWR+V5rLIt3xJU&sL$4"""
    r"""VY{0Ak~aGK2%`_rCni_Cee<Y2XV-F;S4W=TqR9zd6mzQ>TR)mxKbn_wYU@Yq-CEVxTKzU_g>aU&Cz_F54eUkrz%J!ZNgW)|2k<xTwN}5)TCuB#"""
    r"""wBN1s!hI6TVt7C)Q>DGEt?bu!r=$bnoH)Xxde>jR>8~~Yjb!CaakBShXXWzAPD5a+CfFxC+@DF%06y8z93!6WdAoBDyL0JgI*dKXlf7SdYmJi~"""
    r"""zhk5=#mSD-8YlbM?p!F}ILC8~lfCNvg)_h>JAj9lmfk0OmJ1DKC_dS{-MP>dbh2kr2>APCpWB^_=d*?}-adHUb9Qm-cya4*#I3#W7)-bIfkf(y"""
    r"""vT1s8S`QNzLHmn(TEDqVKxTGXb!p4s4$#bVv_>&v3s~={_9eS093E$(6ZGPrGM!%q-$uuCH;N;Q{_`yx@tgI>Vx#GdNS1oOsg?V~EvQT&^-F#A"""
    r"""40-oCELGHT7dF@!0>J|2d1W)qVhTy{LJ1&xEFn~WfW3$gmhDw!gxvUs>vI|89lteYB5Mth=&5W7_?AACgRfOO{z7|j!7;Q?^S<@!zV&MCNa@vM"""
    r""">(%3(Uj5}??Bv;x5*`&PKu3-#JKCL+qWfM<ef1YRc_@3a=2`a%uqPB5H}<>Et$A**+H-W$6MqI|t$CLEta*O@m%F`7Oc^L2soMkG<*)=N*X=K?"""
    r"""`$)~@Mm=%uH@{{(H{ky4qke4X>dnMYcS`%J^yd+N`_#WzXj7z;yln(oBcex1M)8(!k7Zu&m(#*ecu_yyvbzfh-;^<eXS6@99tY1yjm%wst17?I"""
    r"""gas8`hl_LQvqGK<rmGXIP(Zms6(SN=B8eT=`9Yy2Y3a-NM8=+<a!t~eQ3uUKU~ZtM;G&ov28XJe&__u|&E7dUQ`L8^sQD?%-<QgaRPx7{G$7TR"""
    r"""dU*^*;#RazMm=Y9S*1Uj!b}xRS~D&j4yt0*Z^N_HWf-tZD7K`l((?e4gsfYZQ|`1vr14FaWh&Q&eISX$nT&<ghoI)W;KYzMTXff<`=9~rRM#u%"""
    r"""-leJsJIid<^aJIJhMVuI2KpY{ybATFLA#jb+uRd?*{~@PUz$505hzK`bh8Q+iCLt6%tSQO-<WH%Frs1aHDNy;!sn<|bca77mNcp|wLpXgQl`I("""
    r"""_`s)EbKhbHK?KY!v$^Tp^lG&CYP9#6jrQOyED`=du%K;9MIvxu7)s!X!c|bW;<<10i}7BJ_t}ic-hj#uN@LeVN6{ucO*cwbY=5rW{I<Lp@5OkZ"""
    r"""&3LT^LKUeL;0$I)mYplmHBCW#u#8N{oic!xGW}HXeNq>L))#}m81(ax<RNA>a7Gd=)R6K|S$U`rVvP>Cz>ER1l;N<ej8)|D4B-cYy@%}OVLVXT"""
    r"""K`3T1L+9+LvP6lHu`5s-nk+2#e#^p-%PhTP2kROM;`{`9vamLhjF!~{g1%PH_+U%xYJD4K1A1A}OrPC-2H4%I=zc2G(lY>YK8E_==<S<F?K!))"""
    r"""UVCl5*Vg;|tp~&-sUme6jgSh+ri5OY_ZgzCQ4C>mQFr{pZ~KcGU(ERViV9{eMOn~5y&%GjDoWrVsZ&Q^0Y6OYhzxWUpLVxe=>BA4;t%*$qhxil"""
    r"""H<_-wGblVuf5UO0HJHZ3@{ldjo1#=Wp{8mz5z!z(&f+!8h;;J^{SDJx;T0n+L=R9QARZ8MW*RYZ)ZsAFh}cyX)`R}0HsR}fJlBRp^!OkERx<#k"""
    r"""OAmy(jA&Pv%Z7Mntn9^X)g;b9y$R+D)rD-@h;&A}x{JFzuO8i<ms{73x&c?FeRkPE^Q`BBSCbf)w{Rkw`dA!fg&J`dGEi3qJZo`)$vSu3p^dEO"""
    r"""Qq}$RLLAgB4(b*MRhSvfo$H3Bp*UcNx@bE<%3Ubk1rO}sv&8|rg>jyi#lehjmd)MWS`Uyd`ofs^8SM*EH4X|_HL51XM%9Gy9Wy}ujJs~US>`tc"""
    r"""Cl>@2q35WZiE%%8?IBOOoqBAiIkcTh?DneNo@2Ks@Ak~ltfq^Jrw40{kjYH^CV>H~kM=ClN1M=ls5xPM8r^_HpCHjzAaiXAJ{KGpeYDA-bN7L9"""
    r"""SNPp<vAf|Si-@T02~;S%#(79i?UwQQOLbCJ1zC^024sU)@?Z^M6SCagt<y$z8>V_|Lf+JbJl~s;!*zSOb*0vS_ebr~AGI=^;U<+sonPxAehi#D"""
    r"""X8IN(GWvKbLQ^HG`wCDpQZqfZrX22|S6LIh>t1Rg>J&BYozabl<gx2sR6gzQ9xiub4{hZ>SE412!-U{N4X}gskjHLlz)w)t&AON3?C2V$bt~##"""
    r"""*xQojLB(}19O|Lt<*DxF+x2Qe|C24~fr+<vrgjTg<=8M^Bb=6)Un_BQJX;0FYob44q6rI{0>j%=S++wC2~-y)*Brs?Zxj9HYob44q9FtAit4+6"""
    r"""ND60Dz$PoX$*!oms})MQQ#pDv*cFA0|GO*dtJi{jiio*@I$@8=>MQ+5h5dKo432H}9XIO9{=3y_36bsCjUU&Y;;m<FzV6M{z1@hu=*}5orV2~$"""
    r"""_NZ?@<545z=?G9#f-2|{E8QsxTQ#}49`@~LJdE1ArZ#P7>*alNN1Z!WV<H}#)gPPH*)3tXPV0%&zx#|q74;){lP2!fTjfS+z4tctH)~wPeWky<"""
    r"""1z}g++rTzI(4LxmCTI0bZtkJX_%A~7!m)!vekj*lu;IuAqoK{t^Whsrnq)x|s`C#U>#hv*rDjfGXeHmRgXyV|7HW(FaENJeqe)wb!9eOY(BP(u"""
    r"""6LG>)yJ6suRzz!p$!bdtQB{Hk&>LI}k*q}ZD9<AF4Jw*xG)zm18hJ8o2&=i6Ohr~toD@Aak>!eqF@b~l<e+Br-%v%YRuNl#LKq?faAyDNgYM-m"""
    r"""`bY_e9wJGDxfb;ba5f_=vJ0wg$t)ZydL*Qg9%?Y4E}<bssSX2HSw>fwVJXn>p^P(k0$24+9978*`=a~9j45|`(%yG>=OIw99<bMHaX#2pR&8Qv"""
    r"""+yPCYD>K6_&fAKP$ZQ!`{CnC=hL^IzSBiVlHzC_ISr&#PyO<4OPxM_>{c>dgGDr4zSCCUZ<a6}GU>1|nW}AHwG(RkKqAzyy*;{4Y)!lvm-APM0"""
    r"""+HM1m-4@imzPWjQ{-AliQ1ILg-A&L5Rk@-iG%4`z&6LaUo1u?pqgMvt{Ai!@pq7ORc{0*&RS&mq`ccbZ{iJ2^U42dSPfj!Up$_i6C$j92{beDP"""
    r"""9kL(gd79g6ntyVdSv75|AZ!7q)obbjZ7i!`t!))twm`a5Qf&~*kW~O&f}5`NU4JddPYV|-<o8o-eeV>T`xIL`#d_MOSoz*5cK8$<`xGla#kPyX"""
    r"""d0Fxd^AuyA<FehNQ>^S$toRgb`xG1BJH?hyvH87ItnE`Q`xG1d6dONsiWQ$?bDv@wwdd?&wDDrJpJucVjn8qT!uZ_gT8q#mV=J3_GD+rcWl`!u"""
    r"""M=t*8aNQM}n_krUt(s4$Lr;yyqeRKQC}oM)Xi^VK0P(oTMcpg0zFSwabKe}$%>hSnK$Q=n=HP&m%>kUeH#rmB1-_VoT}ps3%zmHjN6!0C>8flO"""
    r"""VeWAB5_+xhe{;0T0(`2d&Q3nd14KoMhfEB!%{z#e*0I~Ts57`s33X;*tU;@P$kr%(^@mq~#OlN5Gc$pLr3Rn-XznQ4)K}3>L9unCIp{JJSPAw-"""
    r"""pXcTK%nR`IyPNm(hgupm^`Fj)SppAmsK!H)<Eb78C3+l;tH(j}_6JYm8a)om?rd<Uvie7($E4c2Ccmbn$jMLgH8ne(*hxP63bEA-FGsO4rmS=J"""
    r"""3RBNR6}wrUv>j#Z=Bt49Qa9)s#RW2|s8Mcn0w6YRQ^rmYr3a7no_*I-;=3<jv;C>FT`rH%<t55vtCQ(YIT!TV74_X$ui5_8*=Cb6>zC;R{c?S_"""
    r"""ez_AM>vIC+cVE9&<<lk3=KQ)7j&=*xrrGA{pZDp%U6!TYsHfBan;mEtK%h!UL{&E6Rr&TgNR{tnxP%MRRjWi2d($T`;;jS{)%+fTJIxm4aw(!G"""
    r"""7&>cVDy4rCh|v|qBjC)jj4WVU&H>2GIDqrSYqz`P)Z~W1Lp_Dz=zFjUk0QPV+n=c1K8k%kd`-VNed}Ajo-y0R(~vAb(w&l=DevUWw^v{EBN|Ni"""
    r"""JEi{2bgzNQd-P)DX}>#=?zUTH8qEQv)XeJX(Ic)CqCV76sj<UqY$&!=mddVDH~TTANZq5RO1&_ir2#&&N9sOD<A~{buNODDn`<!&YFp~5+0^c@"""
    r""">k~EMlK)U1Ei6J^%a5&1k8`1Bmz9GQq@1SrICLdsl8nHO9gKrz^`FK7;QzL!yw~Ep7jIv@UGvsN*oH&NYVAf@er(qbC^uX_){VN!k5ild^FS6R"""
    r"""@?vo@$we(5ORQ79j-_+3uYAl`KIZ4=V{+#(Wa1vJrqmk?-(F3u&T;>Fv{x`Rpraf}%&SO{OKuX6(*I0kcBy*Z;6Mm0t|2$fQg3Cz1R)iau>I-~"""
    r"""eUQS`=x-W<h?;-^kH{a;9ntiARkf0uhkyiy)afx^Q~Ro`dF|hyQE|A!k*j8niHH${VO;hlUIG+CuCsew_U>)K+~k$*fQ9`r2p+!t*Nr8!-B_1!"""
    r"""rmAFJop+}&57v`Y^qk&53kflZK)^cpLG21AdPyQOa}Y>&+C0tyhR%hUGl|^dvn52SM-#I`=V~m~=O%&kn{B(G)SPdE>;M5aB=*ihW5)*#G9XJm"""
    r"""x_<hQEAcc`A4^C^5Bb<co;nn|eLa-oJE%;dkhB&NnT^Nv8Q=73k#i<wyadfl(0sO_>1-k^OkiatH_b?qccJ;S#tx@$f5G(RVnQ_@AXn${`RIy%"""
    r"""$VzE$xYyau*p}er4u0g_&;YF*kc%f|4>VTo`su?^D_uRRaMd0aiTDb8QMIuFNRZ}DpS%%G4u8f<hr4P$Ui}<?em{r05k2ch^rXrpyw*1E)ZCtm"""
    r"""yK3|*Echjb1;04M;XHX>8{p?}fIjku!;K~aeZ%@!S_pA!1RQR;A!pqvp;iG(T%cs_xPy|N<@>LV@(VT!5MUicsC|PdlntU#H;6*yu-_8&QoB<I"""
    r"""QOFxaq26N%Ieq!sP`}_r=_*i6!WR~7TYI9?&1dn|Yg7D^(}VqAM>H&CNPxX@H#Pc=vA=#X_Ah9C)sEdTa^A5M)oUEo5y+s?98!hNK1bB}jJ*rv"""
    r"""ytz@UUF-DCYg7D^TFtUms&dKwbIH_nJVkDzqG-cy>jwe*Fm_S6r@n29F$Yy|8|vG=q5c?cZa%xI&M$0+^NX9@pqhFEcOF-t)We&Clr}{TW~YLr"""
    r"""P0?a|w7xe*PIv0QDTrNJRTGge4zHd5-z+46>R|Xz=W7x+$f!D;&4*>EjC)<#e60k_y1X3sR7C>a7^oLR4TuU<a@kZeuDJRr5-&X6sjL_w902o5"""
    r"""0+1(PZfX^D%*bUNyevqZciDb0gfZx($me=9P^^n{it-eOAK9|{3$-j@DScAe<7Y(bVROmah}<sRmK64>W%1&#JQ%p=07bIM*q~57#q`wS2KF7i"""
    r"""ehB|G(Q@w$#CDc0HC>hV*2<02qzzUSUK&DvHKO`sG@?4QL2flgf13MeFpm>)>>D-qx8uk5nZ5;{@{QtM`0b|t+U>`^zUBApHHbn#MZm$In~GTY"""
    r"""@e~Ws^;H=BDV5sgiukTOrPyyNPqE+Je!oVhJ(|xHHQ-`)w&S^n+6lp5?RYM`BvX|`(*eeF565az+rW4(zEM2)oD#-!0gIz}F2Gh8&pmcLH`>Rb"""
    r"""I*{>PR4FK)o299HjMsGa7Y}|4EW>I$e(AzW_*opkT#jF^9lwl-WIl|o<T$1}`!Ie994N&vdqg|&bj2@6#4mes{PHOm?o1#0{kR;wDYr%nr#J?D"""
    r"""qi$}EJYW3vDg4z^xG!29=7>{X)ZKlNf4^qUxH`TzQpDHhj<2CFj^b+!U9D*O&iI-L&D(H%ZAE;oI}5Nk#n*6mDU^z@u`X%3)hFU>&@L5UgUbc+"""
    r"""HAcZ*65kkK<JB>6lBlI_JHFO?#M0J|uko!|3&ud({kVQ1*nHA)jUpj&2y!*Z4Qy5}4#CYxmOg_+3gO#EF=0nmB8Om_#UTQ2JBVSSI%2Y_JT?HL"""
    r"""JIo<`T2*HZaR@uFcl}fxf}9L+2(RK0k+m_2(;QNnaDe4&D>$Sw7qqJ{!!w6``8#&G-tA-3)uOwF`(d^1ei-3?fNoL769s)CoDS_y-P{lP1!wa~"""
    r"""a5lS&2`<?vEZx4hynSzD``*^}y{+wgJGSqwtvhw|z2&cWqqS$hupl)?$x)Mv&LF9TU-;Zg^a~>eNd9S<Y}H<ac92(_kQ&u54+WJqyZ*Mh#~3}|"""
    r"""@4AlF-E~YUE_wH31Eq}Z8GZBcvf4~Cq$de<Mp`oCJ57A{7vTg9CZmV)e^Iro!Ckshat;hOprH$#v(cTbuN_QrV;?+X&$ccHJ@4)Ad2jZ-GhDiM"""
    r"""xODCAp}XZ!8oPVw*uBrMAnCeO?jG89_t2;A=Q)3KWkN}y7H7tZWUkf}946#Zg{l5vttkS3k0Dqa=4LhK!9TKETT-~SW?#4bJvoa6k<|nsv$9ei"""
    r"""2h~`zK4G!EfZV~^YXbF)$vX)^XO(AP$u#H=9N|F7T-rU26&L80ry2}7PZH5Z)j5d!@!Vk;j=)psJdr7srCc;8`$W~yqLhg`q-LlVb|vy(wsM3!"""
    r"""WJE-U#Ri^erXJ@QcGlTKkWbZYPnAZ{T_IT1tX5uSET@iTVo(-4E{bP|j{Z7)XQnj`xkXT|l-cAQ2jZ~2tH8Y1gH{|uaHkMAQx2)DK#0dnp?2&*"""
    r"""@v#HNTP$sieY*OMw!cfvc3EKFWr3)-h(Pgt3KZvWUn1zY7eUB2l)s@`pp=svmaCwZr9lsb{0+x$E(?(atRpnLmA?V$bU04!cW`rAd;)M{b;mlN"""
    r"""27iMzgS4B=CZn&y-#`H<f5VhM;xS&F^4&|Ay@c7%5N6D4NdfPm4Du2l7}kFbMKtAsK|4WbkPEt_IBy)xKAk~cb_RLc8RY6lR-ubIgIprf&)<w("""
    r"""(o5w1_9BmhO3tUTTOsx*>gIeZ`6X;#!sh1)o6pK7D&-{#eh2Lb&O3Fpq#LivGJYVzM}U&7oN4k%viP8Hm~vpWJWvM>E_g7L$Ybd-sKTEx8|Wgr"""
    r"""D12T!uJx}kG4m2LKTFIg8Bc}$r~(II*<|xsga_wPtJ%4P2vtbQ6H0(F=rrpHk#tdMIIs7lE;emDf20q!^ToAp59CGtbgSPc1gCMQ?BBe)8bgAz"""
    r"""#qZeduD63^)!pv8eRjL+vfEv^Cs#?iMKjq+V;Q)V*dwSBB8+RXZ?M*~p;ZIAEN^JlYM|A+p;fDMB+9-95Ur9|2-%=ik3$`4E3^D|6J7$*=667}"""
    r"""<iENMs9G)Xs^GQ0*F4u~7voOhtZ?hyY<O9=@Z}sJe-KC*jdj#8>j=%js3TFD*<0qA_E4=cjC3eUeZbjq89cfv-9?R2rrW!p)U_1j#%<NyRzHE;"""
    r"""R4F;H>k(fZKh}Esh$mdsNBpR7Cl>yqgvCL;-g4*LQ8#y2f5&HSs@=EOeCE9pyhmvR-b<VJs(G(&-mBuhwl?oI^IrQw-Yda-b(#0l=Dlj(yBa_b"""
    r"""^WNCJH_Ur^^WGHimE&XHbMnx2Wr7jD2;w8|)R(|xyHUJ@nmY#7OK`E!TYyfuxwx8(%ep3fU1;Oto@4XIuG9r3QM+sH9Ume8%oeSgm`HRgWCxAL"""
    r"""0z+c3uyIjYLja{P(|Z*i!z9qKDRI~+oJS?3rPafdE;ACfP)3OC44RY=xL*i&v~);8hyj+87i2(-Na3)_Os-DMK3_w#ghuvDFag~Cfc{%J?)jL&"""
    r"""GvOywHx9vhI3TuA8N1?@5fPyasXQ0_m*aCV-Ama<x(mKnvbxHcDiAZ_ixf}~fR!*KXp*jWMU9}A!${MZWx{u^!0K#*>fGq`4zg&LM^}tkX8uFl"""
    r"""9t%U9PD4wNVFXRokApyZeCeKLfOKM(-Lne=!K$udkWS1pAUT-@GJAlI;*&WH(#dnWM%Yo~KQ=_EVnLp$YnH$K9A4gtD`Q`mLrBkPE9I-tS-h2;"""
    r"""T{W(&QrPg#Eyt>S{TZXpt$HUI<YHr7pa6XlEU4O}SVsU-2;pJ_To~UXZ+r{feX)&M;9D@CYN(jlciZ?Dh>0$O;s?G(@lN&Vu2=h<CJt2P`6_c7"""
    r"""oz@;HyxO1v5LrGo98%p-vMu~kzzC*?s)s+S=I}?=B!3jp{D%RMys_Flf7G|1B@J`L=<$(4^VmI#(I1B>R)IT*BT_i73=W3p$8vODNCj**km5-!"""
    r""">PE!fV6rPf*{TrK6r9JtLvS8A5DL!2pNHT)uL{nK#I7nw1m}4RC7-qk&gUqZ<}2QV^M%bRPEqm&n{RZN><4<-of<SShtdqj+F<{8itB&uVsnFf"""
    r"""HR?v5#<6S7V;ZxkG4E;2nnqZwN`pB#jfal=JUolYS(&Ul@hldJJXqJB#iUt0ViK3;aP28vp21`73Cx}>nW%kjST3T3y{j*;=`%PC8<u`L5KFn<"""
    r"""Pt?s#SMw+Dx&0HmTsjJa7`Q@Hzz_98#=#<afC?_13|&ZRNuB82<^yMwigDbOf~ln{fTANr|L$0*M8pN!hzGBQSt+2D($QEA5R?_rd8djzBhHwB"""
    r"""mxu>B^0nz2(WtLihL-`_{2z~h;T5o(i+KiRSNjB|JArzP$djk{0nQ{lHJBqqn|y32H~`D(GdOxQH$uoGY(gQwx&O&B3><T?<oA#-NL?Quf_()d"""
    r"""MvHQ!egg`rZP$pEjmFpA4>FdSUZ^7=y)#kmVwr)Pf@Uu097K7%xOFStD)el?D}lt0mc7iNw74ui+msf!)jOqSCN^JMQq`%BlrC1(n3+5tW-=+6"""
    r"""$rma?*=F*l$}Z2&+h8U&qyE>aKJ(d3u6>Kbx?;)fSb1PvdP|a8u#MW+4BFRQEEd;KzC$h54=|h<C<}O|(cfeSIs!Lvg-fTb4RE@yerR*2(QI(k"""
    r"""9Fgm-5%zMYc#ko5uFVrh>gm+EP=LB5E+$PTS7y0g`ecuYT%L65YKzwrH93?joJP1xovmfxB{xM&wA$>utjnlB@H>R>lKV)$%hK$-q>oem4VnB#"""
    r"""f84PhmZ?9H@?EC#<h!gFXhm~g9m4#jP1gnHBhWRI04sg@2!FH8NCAG20$b?$SWYKXepL1pkm3}Sw5K2)ngXVPX$qJT=q{7JY6=RyroyY8OH&}C"""
    r"""Os8JmNlpQucb|gwlT%PXoPyx(JN4;PupfV=mHs$`%@rQBAgF_sNc<x;ca5Rav0+<Y)VzwRZqne(OELP<<<(hw9^DjeC!t<Rz1anX=2JIHUJ_W)"""
    r""">B=6gU;U!Dr3+tNBSDg!nJKPeQ_({Z?ZGvd)4yn6Ri;VA#^EOEPrIcs{qQ2iHMq~6Yrg)BS)+n_jNMg%C`Wt0XDW!$cT0(3qvlwn=81a_m}(ox"""
    r"""Y_-kWp9VU{ooa`>@H~z9n_o2b@Wc;6A%RNv-Os~a#TX4>>ELkB%D%hAcJxz5SgB;o!;A7s$qs%uKA|~teA@J~s~zhwNwvXb7u8`h|MMIcloQoq"""
    r"""5-^Q*n6#?0tt(bvvKRKItOup_REJr=`(-Rlx3Ow93lk3PyxY|I?S5E;(v6_Pr_4j4lG5B3LN~1CPCecFijLzIbwYiRYyA8MPv>A6Y74<g6^TlJ"""
    r"""DKaP+0{X$|LG{F*Xjj*O$_HDj(EX?$)VNmm)<d`8{v)%|jL0qAE>V^1N?7Ew1^V^ydikqcev39%(b{TI?N_>P8_U#(TEP*PNT+I_T(f`zMqG<3"""
    r"""HRlh<ORfxVQc?-i5dc)V+$lj(_4OpuTYI(5`&n)C%I;?7UM_(NFX*XO?o``pls7+2>whwQ1o><&GyAYq`$rv?M;w-OAC?FnhL+iUSh9(>4@>!3"""
    r"""k_oAnB|VYSGV}9c*~W_>e_k8My7iqJ`VNx<w1nA9SdL5IsdMW)BlMlQmyqQ*)RNbw8n^UBT1$Sng!4~_ugjK?c_-3C&lLVl3bVKDlzK3dYh5-)"""
    r"""WO7xw)N-e8wJvSF`1a@VZM)>?P9#VCSk*5Zag5RB77=GxzaT4x6eH8BdFka&-Kt+2%qN5^zF>c-<SHgFk-=GkL7^!`swb8R63R<-I56K+EYT7y"""
    r"""4|1rrL?z2W=QXPhw0r`&Tvs;`MmV>q#K)GOZ9swcV3`m`@-!29No`lOOa+s=mQqF9vcjrmDh7~6rMNLAoVWm=ftP8D>UpO!bX9`m>SgNkL*(SN"""
    r"""F7CsA-UHAb^d~PNG=W2iyz$6xH;jZI#*-t>WM93%Q+m?m+XW)mrrmOEAx!8iKt$Qab_yUiK~^eAr!}PL_z=*?2sB(sn@Y<l+Z#KC*rlpY08_va"""
    r"""nd0I^N|+I#2&4->r^V2aea9@i<}5n)f<qP^zRAkPNklYe8)LONrW<d#0_+D88Tk3y^D>)}S=aytt2bpoIjdkQE~UPNEcoUpIDaRi2(|L6j%c6;"""
    r"""jTNQW4S~sErf2|w5<&+k)^z}`ED6(jaTS4qCCD--<7s)WmAh>9x^`Y$ZT9k31(E1nV6cUnc8yLS+gYsK7<&twddjISp!|g|iTYC#RjyM~oK6;?"""
    r"""PJ#OO@SQpzZZF<d6*zbDC#cf8!rM#)L4$G#6IyKhAwq0>k4cvzF|#l+GX;X$Vq)fg2ns!kNteHeNw+p8-7qFyr%zM~qJxbT2kW^t)<)Oua>gfk"""
    r"""U5^-))l*5aL$K$|D0S<5$*^T7!wzDw;2O!W=Pp6tM7FZ(0Rkvv*fAeDw3kA~dNiZ|8Vu9hdO*F5bfXlKXBzFz=iI(|wd4HhHoTt&`O?09vHEYr"""
    r""">H%^mr#;h!kbvZhv*e1ivMbIa|AMt=&i-@7+3CS2!cAm$@Z3_xStNZl{;F{bU2!&ARGdM#hiFBg5>=czfyraMxZ}ImhWqLE;(ucJHa)$z^l!7J"""
    r"""0mESv8kCbF#;&M3?v$L3O35ZOryZvbM<ud2^@~x<otkQ3{k%DQer?X5+?-4mlL@`sR4ZAmd9iL(i|i|GCqx?}YEDYk;3a;6#kx^VIe723BE0fv"""
    r"""7!QdjJ-KJ+V5<>!$xt(oO5)r!?2(5pz|80SrYgkwa8w4n(9p+I79p}OvjV0vn2x?~l#(p^$)gt~pp>Jm8>Qd{zP%_$FOGR!gb-WZ>6G~z21{%9"""
    r"""AGoJ_6Z4{5i0ouUE=DazLoQb9SrC;DRzdvmPAv>788&*dSGLA*%{77$$6zH{?Z#FCrG_8PEHWSzB$T^^4V$1$c(j;C3o(_D;k%5ja-?BwmDMF0"""
    r"""nVqOynWj%*$t;=NF2!1FZ@2Xhe&zeyt@(Rb4A~1&j_sGISsU<3PC|$2j!&S~>2Hprzrj@yEu;j|!c^w$RjIB)i4K{DXgSJ;XvyB3jZgOG#1Zwh"""
    r"""Ik^=_Y{jMSmod+HkSx07t+>cxn37dA03?nJCx#-QXyAS{c^wp*KnW)X7_ivt2&DlhW-t7$HfPC;1<_NEs5H2!k9?{vJK32qS3-R~oKwxxI~)iu"""
    r"""X3-~&&1x5Wi)L2x!<PzYh}zGOqqqiQ+1MpDBrdz63V7M#%E1qiUF*gvttu>BDoQ|MWK#kiORm<NpTaWlUHLO3kqO1vK7@7-At@b4N|CyzvNK|u"""
    r"""p*rl!g~o$>3YXxPpj5ZDKPiEDWwewweGOj^VN%nsAF9Kr%i3VC`UEnk8zQ6e0MmCkb?`#+VU%KT#-Z-QQGHQVeX*i)Lirs#?WxRr*Jp|RdfX}Z"""
    r"""N`EK7$BVbfTd*4)4=c{PYI$d2$Vr8G*t)W=%9VB1BI~MOSyv;nuEv#hRr(XDcvyMPy6W?<7mu=?)m6pnCSE(erAB&7-RUiDr?*U}w;We`ONsQB"""
    r"""U3@#%opO3hf1cCzVso<jZ-+$RkH1!IT-p}3EgI{T<(O3o__Y-=DHLiePL<CS-FR&&a!u>*sX*!$vFaB};9!G0stP9sy@1+=8H1K=>(;@nj3LCK"""
    r"""tQ&M=bf@pmx(k>Vhw_>Z>@Y0mXkm8)lQX}O>)`N*RnM#3DM-LBwuM^6S<tgjeGsX3b!5(UdFj<Qa5nna;nt~Y#@&?Mgu2429x5<yP`g&MIhIP|"""
    r"""`3qE+Q}0?bhq3m>{~kmqI262~#Yz(#?MBF6ZHPk0cljNF@(!QEU_gvfAMCQaJ19am9K)?S5r2Yr1HlY=If~I_3e6<?Hh>+EdQ4muB!ij>XVW1|"""
    r"""R@NL|qBP}%sC6P*F5*aNDN=mdV-nDkN0?6pyg!Cmk+A%AWCO-4iZxUtioeO~pV<@}MRKa#A4o5+_04QVKTfpnA|>?+{Uik~4>@~LN=`2CEb^-l"""
    r"""5#kJLy9f$aZiZE5yr`(7u!YdWActTfw@9~slh~$0t-kN)0$~netR4|4S-h2iA`6Wf`XG{V1#nkh9amaZa$u5c_kiVyDT-W(vYftCR2T!`2yBBQ"""
    r"""HxrK>M307AfwEYD{aM@*69i-zf@MALSWwsN8vejQ2smN7IEpBdgKOKQJg_?hbqDJIb=To$rT$@O!QL<mfhqicgg2oz;oIvz8}Z&MM^^VyRCq5p"""
    r"""FQDiIuoqsn3fHu&kOIk>Wn*s=SsxB2gNb(*K%gT{VeKOqA3IY_z-p&RttX}2sI#Kj8BwX-Ddk4B=dQc`>zCwvNxol4@)3G&zC+<0yLzVY>KO(e"""
    r"""nlq&WD7W7!NzI)`1b)6(&-8Cz67nS>Ka!B`a<N`+*PSHCEb|qKX)a*e*-;ypb4Bx0BnerAO#P{Dsek*Dqc1u7>&Vf@{2k@Wb$dT{IZbBxgJcot"""
    r"""zdUuU+u}SQU^ZmuGtY-Ru+qfGXC&MT=_C)Q3_C=8kb;%|IPzPRAtX9&Q&iwc*d}!iK+(uUE_@7?m^&K%wN<`*3G0`z{zzC?)(9)htlQ&<NjIZo"""
    r"""2qIO+-(5dyM$arELw$-oh==n=^%)5zeStg_bQPn+SwIT4=wx(6hLSzr$>>*)jj{$t2i~$6okKm8t@_01BfZXq*O~Auoe3L+t?o7xL>_W;iLpJ3"""
    r"""Yd4o@ySYT$%_Xju65~$YJc=W~#Pv&De<-fg2Cm;d%mI@?=j`rKn|Fs=>e#9$=)0T72mt$**PXg~X9v3n7KGrzXG%7x#!D=t@2gQC>P5IpWhXFz"""
    r"""I=`f0Ft$<^x>Q-Wa`x=ch=wGkilyrkR0M??hb!BqRN*I7sz^ww0(rQ!M@kjSh!5`+oi)qKl-n#Z!X>7f!b~6{s+20i@RYY0{WV8*1GXTKp*f-B"""
    r"""Aw04NQxX=gkY>!kp37wfh=>QF$iRvMd7_|<;&b+*Ttx9i#Xas+R({t>0niNY&%=%PfC`1ar_C@?_&4$|gnG60U6R7Zz0`oM`lhY#lC&C7Ld|WL"""
    r"""8X%OP!-UiTPG#cWu^LdU5FmB_$S$N8e+vW$$FP=$yZ}K04cKK|(syI@*V43Kfqm=tqu_+F{BOItPz$*ZDPsAbcXOe<<v(G*=uw&DPTl1{gZF<u"""
    r"""I13dBu1W{hbUG{l37ZXC0Ms~FrQ;w{5Q}X)ny#uvKl+VwRr*n$s?x{!frWQBsdT4gTGer<-ZO}+z^Q}<r8^Y%b@+Tn+C!aNd|*zC>au^{Ji7w-"""
    r"""(-<Y5bP;Z2ye{HbXC^(VJW=O(uGzWb*mZ1l>=|jSO@Pi2B)#(0(Ai#7MW|K^dmy^Lt2+`!U4#^;9+|FrS;54RMmGq!U>G~@odcFCPhACz1Ii10"""
    r"""f&aSmuW%a`%Z^8&p&5&5O6X{MJHI7Uydu3Ex~|%X41;tc2?)7X_-i3nR$`G1Mz93ZNx(mtEa&%v=`059WGN_tI@w?G5EQm0*%579DZf~Z7f_uD"""
    r"""9|NnC$?ZxkLuH5a3T{}MuuM?tVJNXdyiQbB3$L?cM5q>mTx^FsO)Tp7&3K*d5QPi_;dKJnSI<Dz8SpyQV1+Z}QG3oV_PKQ_>>E4{(AURu^qufa"""
    r"""SY;a|$g)4*IV&3yJTb(U>fg-vWy*3;V{t0ei&v?;p!6W5>|a!-tOHd9`JS9;5eVSYEwT#30J-B5FxP_h$_ZoM22it)Vss>A&*87CYYVtF>dsbd"""
    r"""(JXE$=X(&qVhksL3;~GYTsxfgPNO!dv60|Psc+^(neE2zoU{c?i@Xp>9CAF0_LTa$3|%^VK$gM+EJ}9>_^JR&MTsaORRE|$%MTf}%t8TzF83YK"""
    r"""$%yrRzN}D13+j#V32YeI#}I{CdbW^D;jsg9DRglmmsa9VcJ3b`mtyKcA&*7Kr6>T@GnfK91YqV=SdZFscJbSnf3e~U^|3DZLT%=zT=+#Hay#|D"""
    r"""dTq>4-Iy%;b=B9nQ?CDdhNB%{|HZN(cB2cj?3qCohYPZ@;Pi<Mt%9r(4ZAQNwj4)W@fMB`7G%v71zB0mz~F&$LDo3ba(u2R$l8d#@QbnKIP#-Z"""
    r"""kmVEBW4xB@o7YD8)Qtf9F6y!jbqzF9*JX9rWsO~z)ppmb<+`l8>#~OHveNE)b?mNJ%XL|8cfC4Xm-UQOJ-+?RRZfpAOn7>{CtPPdfCIuGOHrq;"""
    r"""!esyjGe>_@INgI+-G@}4{F^1tDQu#^`{1fOgMy1pf5UO$=^78qmS&6$6zVbn0^fP;AIg*Gww5B@RE$M1c>PV1px`x)5GL~wl)2mYLN!>t&#c1D"""
    r"""I7rcf)|a0?r!X_ttuw;-?zQ1R`Q%HX!Z9Vdckxt-*Y0ja++~dT69h&^iNZMi3fBO!Z{$1t%{;=L1eXl?P604~!qq(@#0ufy@i1OiLb)UaOBH%w"""
    r"""4~O!cMcl3>BMfbEse*vZCx68&@57)7gcOv_J_C@iYGe#Q2tvOqXraGh$>^MK9?#~onf_u$Q`s1xWn+K>lEbAkrQInO&0r*|;jBAHoRq-kj`&62"""
    r"""@ZJ50f}8dZGJodR_WsoE4L5P5n3rA3nRWqZyHhQ^z){NCcPVGzrJQXSaLzmBQqJeodzQc4)0=rKf_3l1xcqqqR6hnsQZQ@k;HAiZF(DBQ645Su"""
    r"""<g<a$59(FP-Mf?F3?8a*5M)1}Rt>?|S|IQNjuJKM#8#?w>o;A6+Aoqp-X6I9Lh)l;oB-?hD-)1rKI8V!`r4nLx<5M;K*T1inoU~YY;w3qh8SzD"""
    r"""4U{;F39$*trQo~SWU&a!!P&%248^uH*@RWO8_}l<`CV*+Jq|WuCqqGS0r!`^4O6g*NT_})ZId?WwivC?%_hsA@lBuDr0v?{*_DVg93%vcKywpl"""
    r"""^^;^(>#^ME8Qw{u7Ad2{-KL7uS)ymv1_%p^Ve%e;-jFfGtZ&9CB<6lnz*jCU;LXBVF@9jZFap(m0JX$!fdE%7UHTXktFH*2g<2el2>MXb{EKiU"""
    r"""BSv(nZ5ZGh;8*2oI9k+Gp%Z4buN%%H#!NV~c&rUeIPTO8B>w;z98dYg^M)9@f;$|YU20RD41hHQh`=2fS_(uiL~x1&h`CD?JtAbWb`=&yd9zy)"""
    r"""Ov`Rqf=xW=nN&#FJN9bMh>bPF;-AeJa#>hoz4^~3I|Fbd!SR^&gX&|eZ7hF?4kf_KV%kZu4)B*dr9y)o<y1}Jf!Fk1ApV#xRrytixr;lMFg4>4"""
    r"""CUCG}2|j{FRGIzM`@3_8UcTr%*moKXAx*TvEqWGS6u^+9?5^D@fwLb`PFER1xG}<o#eeKh8a<jLP%x>}o=Ys>0%~pU_6+LY($tRR!4`tdD<D3f"""
    r""")@aLPw&!q9p-!(dGNOt+$^<Kbv8sD2?tz^PAJVa0T!?^4qM!~o2_Usf+3xlpYXrt<v|f7PywAijqX@_Q@HPG78v`l@-jn%e!%B{eZ;nW&Zoz3l"""
    r"""rP+j&sUzWo&6V!_vwmIvX&cQM6zu&(jD(AlB3^cC6%kDNEwTqM>PhK7cDT2Dj5RVk-qetHL@OG2?1Kp8)pVmq)$C=%d;^nWu^w`V{oC%n*~<om"""
    r"""8F$LiF!_0uUtZ~4J_M)>CM6?roH(C?u-NJ8M(Ina7gOM#`68kTQ<Np`t|7;<i;>EmYBxyIYm{I826H*0ArdLIWav-Sts~O>`q!T~rctT+4-2-6"""
    r"""+5DpJJ+9|Bzy2Hn^fRy@>aCrP(@gqKGfX?pu<SI$(j(1eAGA#Wyr^56$^7;=nBQXu{Ejf(W>gc;wG-B&oEQnRPFQQZoVZ6~8}Q$6)Gc9cUVY8J"""
    r"""-=bttK>#t;&2kdh1d8HhH>1p}Ks5OYRH3R=pB9O-m>eK8!w#6yG>#OYCVF-MGkR>$4dvK-t5T~}i8yklx|$5opokiGGaMQMUz94~p<5p7y4eNo"""
    r"""fm7`<me04xR6a-1A(Hl~DJtu!NN^jsyM1{LZSDNL9H6CuHhW}adD6COK2>|$SzcXucPGJxt3`*j4>_LTN8TO5OMFJmbVDIyP?1J^QrGaVLR?fp"""
    r"""U`q&H4X~<E`Gh$I2N@JAWW}@<i$e<i`g-$nvmb34p-%3k;l->=W}Buk2U&360=TCdriWdQ)$U`e*DS7v<bk0`$8&W%>@I*`o%{D3-2<)wnl*0#"""
    r"""*vjrROSE6%MX;}3<@nhSmkB^-Lk<YIx0y-oa!?S~2ieb>r)vr?F)Gxbx*@r`A-QNTGSshb+PptC4`nV#(=+^~S~Kg^?g1ai?$y+kYruK&z30wN"""
    r"""9@Vy|r-n(jFe^8lkql^n-YVf~2p|^sh$UEFf><WPm<{1n%k_Z&vT3=JzyVYQLrfli<Zdm=RWS*43{tQwZs29Z_(+xKf1yDpOm?-;U@xmpl?%J7"""
    r"""&Tn4)`ZM|URAN?4bzU*SY(=)Ir>VYreNufku0CvFr?fvXdvG}@mwO^1c=?qot$-p*o$dH%Rj0<$<C3YrqBeub&PQnZ%$eWR`Q;wix=DK)afe$#"""
    r"""Ngv1z5EWO3-zZjA5FIWZ*UkFv=;#{+sWXLAz+B6PmGwqVV|o<3O$n6EAHc|GOUiT+=T`(lO#UM}W0TC_aij2edtkCS35aJH8RTr0G`xPMk}y$R"""
    r"""+_PI`5}!pz!pcU=FNBa&*9Fy*;Gw_`gG#N2<A5|PbXP&>h^lOuUL&K_fP4K=?D+hk3c92-!IRF7;eHJlHP#Ft*d;sHym$L7?3m+(qQpb(qRua`"""
    r"""pTU}13D#6ek<T37mAPFvpq!$b(v4DDDU_6pa*FDewwm0SX!heGFprPnHwG~@>+zoKG!>NI7<DlBH-<@tB)zkOYFdM03{(v=*NqC_L|pC8+6xOx"""
    r"""o#Szbi}K5Fw>c;de8#|M41De3<{RaKr{{rFkvTNyZey70hlAq7a*3xATr`DMJDlZvQF>f?#~DHvuf%2@8=G|)o3(Ci)+}t+64<PU{6BW&fu3sV"""
    r"""^EEmF!}q-6a2>*CjfbG@rN}QB*sR6atYc%dHe<8ajm=t&&Du6L>o7L!2yE7kR5{u*Hf!0~ti#x>V`H-pW3#4>&DxCk*f!#0Gd645*sN37ti#x>"""
    r""">|)7*8k-eRwD@pC#y$|<)k=YKlD3zJyDBL2#q&Dhlvr~Z5KHchfX0FYGp=@Q<nUe8vaPk+?b(<u*a$fT@@&-LqZ(|4`Z<khrW>Wv&39Z2yJfn&"""
    r"""z=qZZid|Mx`QY(1$*qgmre53dhCyne-6DTA5KgX2ZI{Ug+mgOp%o0UJ85hA9xA{r{NqO3efLDQ}RjO*^IvrWOs-P0AmF4Im9w)2q$R6v0?mfgF"""
    r"""s2P;Ab;vb_tL{T8>7>xJ=mE#4;05_%TlEsfWri6umn($a=+!``_=-L@c<$7K+EW#CH#C_ng4AQHc8-_e7c<?FE^E|avGC->A^N6P708O@4p58v"""
    r"""kDJB1={MXWnU$$M;K7PI1woK)XW)#}JD-fOY;&(0Wt|{JDD~0e7odE~_luBLK!C3tP+$5I>f=S-wSpsG&1C;%wSqm^a#ah1VHnCGm9*w+^ms(*"""
    r""";UmO6rUVHwZ)xld!`Ao&p)J(RQj@2+gCzhB-_@xwIKYss73>~Bq4$VGV$xO7zT{ZYA_eurBSk9_Amy>w&<EIgEp?BwrO0;%#rTx6oDZS?`Y8-s"""
    r"""Xq_@^b5WoP4ZPN91AI|)L_uLdB>;1d+W6t0vrn>acuhQmv4gr}RjQ9-Dno^;e1rJ|IEDSXP1`Eyhb#m=IGGSmlP+1MNu7Ffa0&-p+0a%eZC45#"""
    r"""z@}k=z2n1S6S>2tNs0+t!MZGgqi+U#&o|)Yi?U^~(v5PV(pop_YD)R8J>{s!MO==jWBl3<%l)KVXEaO8K9aRX4S0NV7isB=EZE=F$9>TD<JSu+"""
    r"""|F?q5&jfE)i>w>vM#Hf5=d~`!-GE9mpP~g`x>2{K{PK6{N4_8b)fOsY0QJCLK{fd?9PD!Q-jw`VPSUAdJa`n#wR)6isr5B2ES@?`?}uxfQVc2?"""
    r"""VnC59$t+7Kh9;Mhwyb<zHZ61VH<|i+4~w>_E8%o;CA$)8?tY*vA?_4XbW#^qnhm_N%t)b^n@yvT#ZgwIzCg|wLx8Jvt-E*IPzW`#^waj<7BHZ0"""
    r"""Gylz>NOQ$KAR<gL8Dv~#ob^UoU`B~BW?WLZL>^RJ7~6qHX<-g10#}rl8`aY7@!!2<+HWD#V!ppjA0A<2pR^bC5!d|?7k!zZv`lJ8RPL&aovYQb"""
    r"""MH>d{Vc9L}FX}_(bA|E==oBiSSOk_<;t2$9(KDTmqNg((1xh2&{0{(^yYdVwDg8Z*v~`E;)u6|XN>OcPzrj{XY%VR8nVX}D@TPpCtnke307J78"""
    r"""%b>#u4RG07=_nU*o8muyz5l*-|1}dM_EVszt@8v$+Sy^4YfwB!%A}7cGoOnsiQtP@@(TsrQX9skJcNFu9>W>1o5;IYq1rpZ^-OB1@G{G(fAZa-"""
    r"""LOy2S6d}ZDV9u{3%#q@rhfFj1h*u=tZfYun<s8pN4MXrI8+F6gZU75lRu$hLo*B;w#0R=(DZ>q?BIC~oue#?&<*Dwrm6XN*lqJigT;736xw<DT"""
    r"""-EKS^@*BeqDf_Pp(L&gu=6iE4H>D@n8sId=;55iA>*{yOgh25!p0}5N-qf98SdzxJ@ZusRYnacJ`9>fs^I1DKpLHI|&Q24bxsq1agg4}P+B$Sq"""
    r"""cW#}XZ&&Czk=ZC0N*SggrI=T#2-*M7-j`*$aU{!bsOp@Uhqb&flA`v%ga;cuGC@*mQo5S)(G3?01TrII@WI?{Guu$v3p3?Vq0B^u$$8eoSU0Ol"""
    r"""b_84W652`|ASnQFh;=o0_(G25`#5Q1Mf%)EQZcPiH}MOiAbsmt;_DfX#S<;NAFJN1##-H6l4F})Y7)q_EoKzZcwzpot;|w)hRN4*tlQ|q{hcF5"""
    r"""H`05}>Af83JpzT-N%`v?rT5xN?+GV?m9F$2n@Zl4{&7~XT!!!*^SnB}mxt4P^`!Tb(|hTp_l#ld>7@6v(|h$C&6bD7Fets(l@!FQ(|f%;y;mZ="""
    r"""hgCEbLOZ=zo!4veVi1E9m4(_&(W@bF-*9@bcy4wLRgbaj%jvy#(tFwIJwAf#>3sO^-~>pabdYK3;L*y>vK(08-24|{WW%_j!s>^Qzx810-#A#-"""
    r"""HxPIEAnq=lUAb9-xI6f^)Xv?EoAq?n1QTpwhKd^xP?W}Ufh(5WIHxl5Q7Usmd1LWdISGOfm8<?JC+!*4a96Lz_NDUi7K0mL0m6t|c?`lvjUGm$"""
    r"""NL6#+0XF}3GOK-r{B*C<tHn}i<Q5}W9O~fY5*lWqK={I}kTQ2<@Oym4{Hno$IQ1@JX2wRzmyvO1eJO*c$t@W)*2oRxOwljtqa{xZZ2=(4rU33w"""
    r"""WV{2O03FC8f-BZ!vo@QKV_IW5$9GuEbTLQfVF%Dk?$9c(N0VpdvbqYW?Wr>T0pVKX$$?b25bVGzfhx7WS+==zIO4aZO{|WA4OgF&SSO507)v>m"""
    r"""rpm&OEOf#fJ<_*q@k~`6i(D8EDT-1Ectg@+5=WJpNk<gKuafK?C2T+#r$lEl-&{F-bJotQX9k)>5RbMA{4u249C!}#sl+o#eg=n24x+_P3DG8("""
    r"""fPj)Mv_lP{j!H(J!dKzYOA}{Hrv+$Lse;ICb`NB}yUeGBV4bi0SF~`8Xr0Z*yyGO}BMStiCPHe*FJAHZTe(}B2nY-B6XEk|t)Y^TAZINf{rPPD"""
    r"""d9I7$4iXAlkE1`|h6Szj5wtcL-(E-1I$O{>A3^IQxDvW6612{WEo&50>I&VJrUof&FpcdGRA3oaVv&4xUq`+=S-v_Q`DznM)^g;lLsGFE`ReNb"""
    r"""sz<)M2B4cjZ4Gyigew838st6imWCSznEP=5{3jNd;$ml9EB=`=D|y~6p;z+rwSG)Y^fRQ+*_$gDSluiai0f-N!^JMCJr%{V3o2$GZxotg4kKEX"""
    r"""+`)BODq66Y3)|ir;$#(TfZO=pt%hwDF-#6JMj+Hk%D9@}p~!j?p=oyV&&3+!Ux#NE=4mtOXk*C<_Xs!McZ~;M4|QXWiW&(h4ng{5nMK7CW{^KS"""
    r"""HMoPvp+9mg)#?;=MNFc<l7Qk^_gdY@{5s431!wtroTz5@$03Jg%;MQ7SxaIn7jnO5++udH1jG+p2`x%Od3QJ)?t9T+49^`o_V;<WIyaMPeNajz"""
    r"""2Yoc)%!J>FQUlQo55lc%2HWM3iNkAGdLfBcnOIJ>*C9)W%y?1{yzUD`s=iaouSJU+SgDtCmZGAZl(xiqDuqi)UE;BdL~IxaITZ2h9jv~FmeyQM"""
    r"""9D-T`wrbTBU~$>7IEuB!!mfaoS$f@k)m$<FkD;jgUeW0V=LM_<?l2v)HlnQR2hg{OupY71^{DHG+&_eT0n2CC68#H&Apwzyg68z0O3AM#aE=lc"""
    r"""cwog+bD1q@2yoG9&>fc}@MJ8ajU>mx+E0fo4rK9%64|sw%E<-D?kA>HuGxci6M%5;`dM51ZFg#yS5ZZwkSzzi{a~gk8Y+3P1>exFg7!FgP7*{z"""
    r"""@{H>XpE>YnGV|8uZ{~vT9;X!8_9tP~zNAsyJ<s@+P3o(UFCjf|V~>Hl-^LAw5KXPvYuZ#9UO8XPEIi6uLyj4aDqrh5I?$S(qJD_R-lJU$5O*~8"""
    r"""Dt}+esERGw!=`KqHZ$>r!*gY)=^#eJC%3%jJluo8An{m_8@nD(fBF9Zc;Ej#%)y5l4FY1V*LoNtAFtgUesmh~8{8(*ExV*MIKx*!HkHWC*ce4o"""
    r"""e`KSxxN_d3Z1`TZfZnBXPWIA5m+M{UYGaEw>q6|99F}WyR|;};k3Uxu*uQHB!_1RBKxb2o-x<oRzWd)jENt2tt~uu~(ctRce-~gJCkkhrSY-eM"""
    r"""vAi?>u8jd%&aSM}#!5Gx13uBH4XvFQOK=KIqaC7}UO(}$*L%BNh8JGGTOzT7*Vxglni|j3$i=E_A>aCrKF(KU_MMU08M1YT3{Iu$0nD0Cab0mw"""
    r"""3HYv<r;|~Kidc${O%z5JIYj&&>g-}dt!XvLIYO(PN_O}eD7E{C&3xv=r}FUO`WB9B(@}s6Qq@F-Dyz=2t_Tjj55c@`DFA#Ozju;8$gvSDI3{lS"""
    r"""$OLqV%c8jTSWWi$Rf0VLPsk^hn)A)yc#Y%!v!c}Vi?=r0<TNVe9NM(HYL@ivSM7oEYj>*%7`Df8bRz02Tnj9-<a?_B<JGA~f5VCbOC>stj+|2z"""
    r"""p|BKCjkFZ3T2NVS*J%L<dK#+9opr0{5Cg_kEz;xCicM-AR0k!0U}?vou!k7d5NG4K*aAIh)+ZB`2pHFR28(fmN)EGlZ$Sqnb}qPulFvZX5<)mV"""
    r"""*T?VPM?v{vd2Lx?6*f9nrW7la7eFc{-Q+!DGKOnCc+?8D>9_=taYriEs}8Md9?O6$pQ)1%u-H5R=`E~nblYY5fsb^viWp}{@^)H`AOXr?NISq;"""
    r"""1O<3J4nt3yyH^pRh89k60^BVTz;sqHxRu`q@UE*@oqK?Vr46^Xlz_C-=`k`OyJ0DAWJg@UR-S3@75qnaqn_TOl=9Wv+h$}mrmzCOhU@Y^(^pu0"""
    r"""zSq%4+7WE3+->sE4#5yA1vp#I77q;!LGQ7ZQ-`DR)kgs=j5~l(`bN(D$^w!dY=WfJ43+)fYM0?dldZjB4K@8y!+MFqnENFYC|Ck1Mfo;Km4(8|"""
    r"""o9&TR;HiQLUSxn-ywz}T)Eh=eXG-x#-VeT~=J2Nq8_fPsJgjUFYb1GCH9V|A4~t6cCL@%GHIIii?P0CU!`k6tjpJd_|CXmj&37U|%JHy<1(@(E"""
    r"""4+|DOtbIJJWe;l{53BuA9@aHMFPcThP?9Atsu?!I$((ul;`|;Vp3~f*T9p*2(JbkhU`0&Oa<~^uKm+~^Lw@}*NhwdSCE$jvEpO*>s&hOzITbe)"""
    r"""XTbpRxVNK*gLfsKnj3eMb&}56?&e#@snZA##;GGYc)k)wpNMx#1P4cZF4Gq81{7LUhrLJaNmYd#Z_H4axmk?FcuervO^!?Ow704YBL0>)fX;7h"""
    r"""8E`jZ%Qe1&vN+L~*XD3M2#Z^iSzqupfooSmGZe16;N}w`eEOzI9h;eJCK~{8S-OGV+Re&}#T!qi4%o^vL)#Ga$c==QWRQ`J3wU=s)cY-6^NESp"""
    r"""RhXHRfQf~|u&JzUC9x8jxp)>zoFtCmG@mVUk#M;J7Ig`M6}}{sMA+9KcdKjxN|mE7NA?H~xpP}W-Y_xildMY=jG_>m75*k9f#t}2M-(my@hn)J"""
    r"""-d9{P)Gv<HlYQg7NLrk`%a@(y)hwl;<SJ+&n8AxFKIzW3oV*4EJS}g&glpuH6GZ|T9RfMJzPqM3$`-B1?=>enYhSTl@9|}V2#ap2dXd>)h^?vy"""
    r"""dlb6{X5<gmRpDKCIIitiT-zMi>bYyz?N?koBCefRT)Q0Ct`pb7BA^J3O4@bF)5dj}y{{o)D3uWj6g-g2DQ^~Hs&0OFwh0E)k4oR*vvd|7lb{WS"""
    r"""X;XkEr2iFLI7@;7cDAG`1gn@Z`r53fMWlV38};QG>U`nj&;z=joxp{~O(KTgR0Tk6t68Cfnf0$D60?=2H~T8!OpV!T5`!EeF5)O`2n-#yF&xE{"""
    r"""aYRr6+mY3VH0r`q8e0^8?C=@MmkP~VUpyB`u^<{OrUO>;cjCF}o5%?OYm4OFr@&~J523Jm@aVYj`3%z3=7Zg(i?;mnlh>dktBMTNBP?ri?F0}`"""
    r"""c4TUEg|Cj^Yu;Rare!w4Vvwpg*Cl^5rx>m)Vq#vwu3EcU+FOhE)*@hM7C2K+aR^E0y|sF8EfH~#II)Xy&N)shA?)~~lPc?cx^BL|s*$Wlo&jNd"""
    r"""5c{wIMk`CuWG7?#65<N`=X)Vt-TO9goeve}pl_y*@lNM6H8Y(SmJCg!!T&~ZfH=U1SL19dtP`^0jhk2PA(^FOi1{&-J%Kf~D)n8xBaf&#UBE&@"""
    r"""lW0lur3uIkt2HSeHR;w6NUH3t4nJyJ;#%N^&Fv8(5w*q$P-+uL>(f}pK;6q{YYwYg(`)8{G0>Wlr!)0ma?2d=b_a<o))_MC`i1LJF_l*rHNnK9"""
    r"""BWE=VD(O6ks*<q8BGhGwc03$7Z1p3|QHTGLKIFBc5g|01bg*OUaWH1M200It9#(SfD)U7ICS3y}8&)=t$GuW?HU@;rYQrvP_OL8@&%=FULsw-Y"""
    r""";cVoap*Q-mRXUt@>!x%}6RmGKd2%p^So@HOVW$A@@O_&|R{4+_7eq<Go0&t{=3Q0fCUEJSx(o{M`xkOp#k<qe-uGBdTeUdl4~pGM8Z$2AVO?WE"""
    r"""PKLy>u$ZiOcsS-$tUA~5bXTAU#Uk0arvwGFOI?uX(&HVf{!}G{;KNQ;+MVQ8=d7OnaD)z!p;%5QG+F^UWHZ$yXj^#R*_Rz%(&D=>MAv0bncmGu"""
    r"""%bkir2a6Nl@UVF&(PX&}T!IRisi>ll*7Ox;jdgu@^|VoX?0DWhdj~h5KF$U-yaAQ70WsH&+BtI2aFTMwEr^739UeqRGHhIL9_XwPfjJ6=?S9nT"""
    r"""kBUxaQ|hJY2C26y3@n9>uc!av&%^s*=Mi~eo&g{soy@TYiKO2NND;kiz)SkPjB$^CKE6&}V}RJCEhg8~ao<Y0SsGqKm-QH0@b#1n`J=(V2Kdt}"""
    r"""<?%mK9%@?+++99+*Kts;`)(QUx}LCXpMHAH<G`|&6@yu#c^!MEhj5I$WtZ+582IV)>qz_W9cj={iJ3#o9e;r_W^c=7apu%7;IBWW19Rg6cQy^i"""
    r"""^4L6fHBUi3S#=h$(vFfAb4Q!%hE2KTTxlV#Q0X9}<r-zaUen>i(5xhUXSjOKgk1!p7k-7{6IU`G;SiQ#bE^vKH+@+<oQ#Hx3GH#tV-zfKX-3R-"""
    r"""fp92UWi=!d0bwJP_l}-G2D><*qhizvas!s=TJwp3hqi+^ik60v$A30-Oj$0`fb8}b%z{d2^x#zK1hZ^a8n%+Ob^9x5A#Ip~*#!Rvw^Nhn8*yla"""
    r""")#05SKTIftE`{1GiHt)61P(U6gj5dMIgm$5EkJZbAUbp|4sn#C@>3;pU==ZDPgKF_A}8Fk{9D&#%h#UYm97!)psr+|Ed-(5ux6+~G17yeg;Ahd"""
    r"""$^q8$`G7&=;@_&YbCn79fQ`Eek6Vbar3D1j=1W#^yQ$&JBuVpB@7mJ0Lu4^=u}=|+lxY%IA{voi9YO2LybKkTW;}b$#+jWZgtZm5&1O+Oig-Ew"""
    r"""gpwN0-@07Nosu!eiBmKmiyE2ms<A_nfDL}gQfZ69sY6K9WE-6efvA<@RjDd2s3Kwjg;7Sx)To53eGkA2oEk=y7UC%Jyc%~ThWy--1nEk?Mw~Ph"""
    r"""s?GsmqRJ9ByBXt03wbVG5iFo_PArYdPHtp<^EH_$JhMUNNHPRY2NWz};eUe}i3tMtr3MTMD<cdh43xcyJOfFt$+lTGPHzqh8G}@oz&mg!OL0RV"""
    r"""Ziqv$gF3<;XF&_&Vm_rN)Nyv2HcvY#c5`=}6>(`~qNpLD3PPsAQt3!jx1*c9?jH%=y>S1l#{I7$Yp1yXU3LF^#QpCQ_rH_wf33LxHFW>0#r;F+"""
    r"""nD6Ac|CMzAbH)8rK+IHd?mP_Tntks7F!YE7lbxn527oun0hm<-Fh>l)+!_GirRX<J`W&3k;J{FC`z&{h4ZMW?UfeoAwg2YCc_WY~niyBKF79-*"""
    r"""+{Bop*%6jo7k9f^_a?@lm<OJ$3blIjW;6}WgsKkH+X$Qtg^IAo&;Ue7E&ie9=u5v@PM}rsV9}>G5=?F&ULCAes!rh_y~n=}0f=_ODW80eqD|dE"""
    r"""c0%J>5b6GhBQWkbd$Eo2;nKHWa>W!8<rAo7Vx!xYq9RfndoyO#^ewg-@FL<L`m%eSO@^GmC@=psE*C$ta`U7l=3$nfsrkDx`5T82pgFnT*nBr%"""
    r"""!}Xqaz5AE0_xj599^rb=Uv|Co7p`~t%Jpu~uD2LE!4famTY6Y5!cApk5XkRf&~MCOlWyz;F-t*AM5`p2M;tfC31Wuy&9H6=en7~>&Xk;kbf4`8"""
    r"""#U3sL>;}=yAb1hJy&R8Tm>ac8%%HEodGu^V5VrQ$JbLlhpg-fXB7DnVgl}Czg6{m97-T%i!?9mG{60#I2pz!SWAU{LCImlW(AyNMe=50wbVRoz"""
    r"""jA-|Ucw|Z9CyiLK`qI7W5?y44OGxOdsv9i$SwM>)3=l~%R!ID0QpgAc5utkDS1*zXRoSGX{vP1dT;a<K#ZhJ3%wWs^@A_}*pYSwNr%jfHjj4@8"""
    r"""oeyVTGB^~7N#iYuWL3+B1^|6<m6l5=Yw<l)ibHs8lL(uyT`U|AOJEO7doDsX4iG=Zm)zrx;+zlb<KkEkHKzNabuqFLIOJS9%oQ~n?M*_KF1I@U"""
    r"""p%g?xpoDojqR|6He~Z|+_h}HEH{ZWCUC~ebr2VMz7S*4H+fd422uL1asq%YLdy!Lgb$W&<TNhAs1}xvl*54WU^wWn+0kYY9X%eH9`YHpmEg1~O"""
    r"""KzL@SqY#HuW7mtoEnScZVtunaBnK`Wy!t{}uOOJsp1ky3h|0!i_?*$6iJA~m<2&{i<sPuFP%bi)cPxuShm;(}(~kuEtfQ)F*8_yzi#UwxUQB^*"""
    r"""0+<5}{w-Cn6hWJn1;|ZR)d0pSCE2=d<acq7VW<l&H1`mCG>$l=VCwJHB6bR0^Kj0iss)c*AANtiG16OCuMb`XH|;_ov8ypZDMhT)t`p)1Gn690"""
    r"""N<*cHd6XjBQHoeridaV}Vp%C-9Hof%t4a|)Fhf<uBgKtGNgF>qMY~(Is7tuQ)nam~D3huTE|PX^oO(=;6$s3wGV%;LYpkJ?1b3EaDBh!NS&Vmh"""
    r"""iFoA==^Y#c8OOjZA<{wlv)<x_p|lIlL8Z{{=}+;POy6h?s~Nnz+fq-r(VwuI0{nq@4hNkwWkPg1ErQ5HAyWDvN?yL-U4&1E(CbT5)Nakg%PK_`"""
    r"""<bAWgmv^*3S$E>EpGa?!8z*--a|Ep&s}}hk>t<yk4raPprN_UxtU%?ho8|iWBzF6{5V8=OmM$Pxh%MTjEWuYf3|TXW6$#-LvswvQrWZ2~I2;~3"""
    r"""|Ky7)i;*&fRQcPXc;y!J?&R1PJ~fqKBMB)Oadt{tm2Pep?EXFaj6J~LRC2V4s=y}F6PgG%gkHoM$nzBk1ZGuAZaaYU!n`#R2=NZ}H*=7PA&Z8c"""
    r"""cLxg|2#W^MAY)iLMZ&p^d)d9<#%l&{vqcw0aW)B|Xi;KPx)E3a@-}ju{M`712aT=JTU%vj3l9D0sU&D3z3`(<a6MiEmK$Mic^;ulb*Ge|<hq0x"""
    r"""`pxL_oR7-Ep~)pMTGY9yI^C$3KNIxJ*mqV78oo`6DzNGJ{lM(r*+r4}@hmt6<QA%O*ooI6&>U%5Y}&3!C{J6)Fb7#tblMapO1oKlR7g71E|zu!"""
    r"""PPaC8ZNI)*V)lwT^ty8Cc<RXDcb&GHUTAdT`J&eEW{an!=8QUVDA-y|2FS&+)LM|qoUnrx9$RaTSpj${)ji?A8yX}f7Ifxy39MFKh)4Gt_<TBJ"""
    r"""K+;GsCX9E65@%<n@9vx_+Ina4*%f*{aA<pMdOWcuR92_C)p?Yqkgu=9vZ;AIGe<Wy4<;XWBP5Pdrb_n&P8)`FQWb(x*!H!vqlh<i-6oQpn?3>k"""
    r"""bM386Zg2bS;1}!<$6r*GopmK<nuJbfI64oKaaOfROgbTCH#=#ib+m6`k>3Eudq?Vq8x}o&R=kJOVej(k;FfV-<B52JuX(rBvfSBZT_Z}TiPQsy"""
    r"""gqWzn^JBt-ly}XP;!`x)$Z0S#9c;zpLNP{sMbW62X2iWe()4ZAsTVGwzO8Z{mp)aKwl{Z4>wr6ib~phpOJh%~sLf@Udq<POXoM#u1;i$cFC2Tk"""
    r"""TGBd~C*sP_^^h62d4vJYwVP$JhbEJ4mOW2am(b%bD(G5QH7gT{UHb8=pBy_dWOJ1#E1oS@rG`Wc(BjUJ5O`<I&MqQ7?pD4Dji=b1HfM{-4#My;"""
    r"""?bSs_7agtl+-^z8rfIrmcuZN1T1s(>k<dqJjV`w4r^tQ@35QeL8*b?#f!on#1BZ!#OnT<o{Q&JGr=s(}The>IDW0^X_xdKb;HG(AG(&beeNapo"""
    r"""X+C7;*tl&gBeYbV!K)rl6$1F04`gE93atvu>zVaF#zPFxm)&Vv$p5N^x#2Wve0A{$O#~PRI1O#OU|Ex-=xaJ7l!Q^QN^bDX*rHTm>u1lw#Erz;"""
    r"""WhMVDUL~Ckm<-xR5lu-2m|YjJ@^%LW1M&Vw`q8Za#x_D6jX;uJISOJTl&VFuF9N`7>Sn4YfB}Ui#~VobbARgDPF{4Zi4x`kHV@MC(ATfV;uniG"""
    r"""%B7-}EA@=obdA_(W_uUYY?5!&=@5)i6PADK9hRZxfr!soZ4+Zi(Pc>UjTM^7*RHBN+(T_P)PgSzcwE_Cil3?WqB3HY&jL0aIU)!V%TUg<THitm"""
    r"""Kvw8Ug9=MYcC@ix*6pYrXA*MjuM&!>Clo<?U7-3Edd!lJr^GuKtePOZx;C)vTO?-?Sy2~bMURl1hLjd^^DN;tH94mSR1q3mE6cZ)Dj=J&K~;XB"""
    r"""NJaw<l~uXMDRLq^fGg%O-oLCSF92ymrJ#_VNA7qu7aQ7^g$zQ~(T5rqR%A1M5v?UO22l%GweNuW<M2~=192@y?j&_SV;@`DG36d6wRw&ydFfBc"""
    r"""-p`l7cj?iqkLomAMzGoE(`w%3M@tdD?cfTaTnS*-&BX}bCd(na85RzU5hI3GR5AD_6KoexHbJ%0mkq`wOYqw7QWR=VmK3#ZsZWVDY!;<C8xW)~"""
    r"""5nxLP;4yNf8!0-#hdFjqs4bCjIjj1zA`K0^GHQux=sdbbX4gVIgtnk%W)%io%u8XPQhrL<_b7SLKpe9pVUomM%U&LFO1XE(4}^HRlbp-uHCd-D"""
    r"""4`Sxw_DjWPtlStGeb`8JTr{&rGn_z*V*8beJy@ieP}h@tf&J^(oLM)LWJ0KMy#jd*xAjalxCOw0(P6a!jY|kvZvcuh<Dea=OPR9-84R)_i29L5"""
    r"""H2)ZUF{DnANt7SH1Q8>hgn%IQnv-5@q=)-b3yjb!_>R%kMmw0<#l(YEN{{$;DeK3Ig*1|jIktDK*nlFy3*eE`<B(xqmNN7qT8x#<@FW*^@C=Ud"""
    r"""V%*$_p@AogT%hDuT68WgDFanE^lh<HkIvmw=^S!Cfxk?ANo<+x%<LD_&1BAGq`piV-Q~TAp&~_!tjI+bI16pr%>f608aK|xuLz<mRmhIT6d?rp"""
    r"""w$XN~pfZa}Et6}DZbxf|aglwCL`nEkK23R3^+0qaa4fCC=Bb9ghcoY*ll$WJPurEoEiW&GR0WmMcU3nXba8e4bEYvTEuYHsq-{(b#iUK&oU~nT"""
    r"""-Vp1JYDb#1=}g+?N!y<$?fTnKS^?bzLPEIF_}EV`FXk5xYY8rN`sD~0uGG(GD&3Uk;3=wFF&+ql#AiKK*#b&1OO|52i7XzQcIS0Vp;6nX02bJy"""
    r"""`A*Nqb2Lg<NsP>R4p#11$Slpg;>C^H)@Z}4Xg+&<HX9FOVg_U@W?)A6tg8-5U5Ao#O1bcC1UQvfACxnwd<^RN>5fS<npLLIsF3Xv9yRbO3SPTu"""
    r"""9HwSUQW;*vS;Ws5w|B9a4oufp;!-6TkGK`?B&<`j3<elCso~G$>duU6;JvyV!s9}&O%}a|JwdxFDoFPd`ZGwPY6>UEnsuLac1hkpaABxTs}&Qc"""
    r"""YBN$--X4}tA+Hk3X=)g%eq?i;*O}hJyAA<BZ3OTW2zZ+oBrqGC3SjzGa&nNIlov+PTwQC<M#};8PLQr|5VZ@@25k>Q_8^dMOi!^Z)x^3=&1Rm#"""
    r"""#w(|$F|{nYK3!bD^{#%V<Z5T?GHDS@-GD`6<n;ok%Psh5k6&A`Ddd|(ppm!F{%_pV5@uS-UruIhUt$oP`X#47-juMqtWg!Gse-4&2bLyhKiysy"""
    r"""gc!l##x7d=IyG>qU3ng-`Q2NM61c#H_p2xr6+$elv4BM^c{kr7iL}_)Hv^m)FhyL4`9!h36QNxFJ=tC1B*Q%N58Yga;ci=vU5+e%8Z{$d%=OIF"""
    r"""G%?x4jV#r+oD4DfL&qy3#xGk_LN1<Dk2?fW>ch1*l)I9en%u)o9EQj_Rr&{%ltsX;AS0R3MjJ$6XW(w2I>r*Tj@Kc!BJyd8s-T#wkjjk3?=aqj"""
    r"""XX{$4JF-_4qeU|M2-URh;7*HR5;{a+@z-;9WwZKNBFU(Zr|x%9T-hS&?mVz$>7Xk^jsT$D)rI--rmEFuZAxQK!c;wl>j9C_=P{;_GYIujZC|js"""
    r"""(k0I>0S>7;AaEt=7+&k}JKbrSuB~zPo0URE!LRxYlLqwP5UM<kHT-=rfS{_z7$P>-yi6kbO}<Q~QSEoE^X<n{n2am9Ed3RbvMzAn(0ji3YgkZ~"""
    r"""!PbZN(`4lkKm#u8op?^N?br~H@VFUP9N9M9QleW5BbcYw&6=dUW0by+#o8r)`LdjEP0vZVpVJFqbpTf4`GS)<tXj$A*fawDq*9yTAy{M?>O>Bc"""
    r"""AICoZEW#H)fNcdL@N{lQ_4RaM6a6&e%*9@x1sLeoEisQqN{7-==K=f6)qmb3&4*Xz2w|}w2DQ&^XEgE0lPi+an$y1daE!$l`p(}(ne*NK)bHG_"""
    r"""i;8_y$sJ(_aZuC5x-qN_fx|n#4nEj>ZlNFhp51#Dt=|1m|2AfcQXtkerp&=?ou=>Ee6d4?8?|C9Q^KoZJ`pk34Bof*ppkhO^`XudCScyBmxtf1"""
    r"""<U#dw0i_oo6MVQHxz<LWSS6sUAGceXmh&HijDRvPmB^M9bHA<wWooMG;#J=aix-SjpZ!PZA16W22>5OiPtS<lRo7wT%e!V;Imt8uQR;z8bwi~B"""
    r"""WHPMUldW7kl&)LTaAACsTl|nfOb>Cu$3HS>T#eB3-F&-Wp4Qb_tETpkcA(2Tty43j!Ufqm47+wG$QU5V4k<|OzZkNU4rHeoveOP^XBe_m4`iqO"""
    r"""DrD!XS^iv4hc)U_fkQAVzu&FVr4)ub&~&E%oxNS;Q{yqUU26(ZUVd|l@tv@4mLA?C1q~FWD^7$QHx{-8sCg6r6Ny>gd;3Oj_jL>HU#As$AtC{z"""
    r"""TinCNlSga;nDE*G`n2JMj{qgYtK}Nly92O{@6}&+vPQkS5JIDV8t^al!gNXnNCh&qPV0&i^ml`RUJs)mLggso6e^-=z9j5PPUdpgZ|M}Dv;x_o"""
    r"""Ijxe02VPF)v*o*GZ)Aq58ok)56p<9ii3DFlf>$AiOS)M_vbyy!X;UCq^`dkNzSpf?T+!@ce^VSeL-AmK>s!+|eqA50gn=4H#JQ@g4?nA=%kacE"""
    r"""!-r}eWNm88qa`|H#YY~{T-@DiG8zeM1sbf~b%%eRPdc4STGL7rp%tZ8caLOn0$V?zd24B*p?O*VTcx<qQ%e<cE6F0Zg58@`@x<m-LJN_aoQ`;%"""
    r"""**oNT$oPQqm~!SRgw!ufbS3biM2tc}3EE$GbTu$sK)OP|at+c&k9>77^}E$o89|8vRb~XYy_s57TQwb=BzTu7WQx@sD-|UJO(uQEC_@O2JPbz;"""
    r"""fU*el&gPY(|JEappI=e3Sh~RX;P{Q||NbS=aub1_0Al3uQN2}Fl+yK1DcMD+1N)kxMS!0nv>24aBQAt}Ho!R~<?#t)u2gT0^oRY<6ru;DOZ@`I"""
    r"""{PVtG%y1kGLf@A#pPN7>qlwo5p>H~}g*#o;4TpL=wB?drl}V67)Ee*&n(b)3MIeP(bse`a9ZKx`5t8EwA<Gx;cnC+X?y2JILC9W|fcWwV>0f3="""
    r""";neaG4fc;ucC>YFGJ~s9$+k_9BPs$zW#pN>RgdSb`olNHxTW7Lu;T#>=a9}0VeS7VqD{`@^nK#jKYt_{C*h{iS(m5j9D^E;$}C&WS9OF>@=ZY&"""
    r"""k^km=NSD-dkp-nd0h58GGZostwizkV4r1=4+HRJzmh-&o5<08%+sWuV-`dZg{sP|1p;YjbmFxNQ&HN?|sH${(86*BQ{<AEaKmT;=m#|X?&wPj;"""
    r"""LEbAOYiuZ;3OUK|zyZe|-<39GZD1%ruT<+c33F*~!DS(jeZZ1YXI629d%#@*A)9uEtg66ZgD<=9P{>9wwX?5+S%0_wulPr*(VZ4QCjs17?mLo("""
    r"""DZ(gpXOi!n+y10Cs)4wM=<{nY{;hj4SV08i(nFEYj5e&xdi?bo>z`lK@fW6}B#1net`sC~Aji55<ztQ=pZ6;{`_ul;TI}hfxc6eHm44kUgNrYi"""
    r"""@v=5C6q%1fCYZ;(aLYD;t|ZW<wU$B2vZ!B2_&BYrjr-vs@#5QGaPfagU;5+Wz!_Oz%h;Qrf`qk|C#Q-R-PE}Rnk-GPO$*#PN_woM$ONzI&tJ(x"""
    r"""LA2gYWMD9|!4N#ujn~D`veks8%19|;Lqq1CO0jO<$J(H*je)RaL?{BY&MZn3zDge)VcLqn5%56*eI@A@<$@4sOR`EmKhke;CBm35LEJ->NoCJ|"""
    r"""UPICJGCVO-xmmZ)pU02DZDE~JO6uKe+oQ}gkLE7~cYNyQNJYbPXZ}7Dy4)>IeCDTbGlA)xI-ZY{r*uUNeK=}vCxiLnVcaabW&G<AwJ40dR8Gqx"""
    r"""d%hhuNcP1(s?I~?2V3#+)4n)<3K@W@jrUIv1s;{UEB?pWNDKX8p{PO7%oA8B;QN*?L%N#*0lC2){B`5)r#Y0mp-n5GO<B;UY(CQ_@kGAvXxLJi"""
    r"""d<d|~fjm{iWgLo@3{(UO_u(C?7TA~(6Y!<j&BXauFV}e)<0MVEWL1`G60xP0=M~KQ%cmNkKto(~%O~IrFwc<HEpDY#cX0kBv-^@?x5mBnEm{oW"""
    r"""-+=HH+-L;cXb3Hbvs{&Qvg2Y_&SH>KCf;@{{uZ4yN)u!#QpR3<w5=#5qI@3D!Yx(Js){TzvZB7zHq_Y&Z(%8o{}ddn6QIS}m(>V^Rv<a<m^8$6"""
    r"""X&PNKY<#!g{P`#Iual^M9Bmg;_vBc@O;MV|p@UI7%QO?o{f2D2S_17XH!#3iVG)=0lP3B^yectX+hJ!+<7PRcu6IiTEi*1jXj20E1n*8EY<k@e"""
    r"""@+FT?vRIN1uNzIAX?t`9Mw=eNT$YF3?Ys{91<WYRVzd;{;X>J^Dg-{U4ns70WxMn29m#SNAXL1f?1qP`eoT5T&|YO0Z!oXAl90jdYBz4Ug;)v;"""
    r"""4ow}V+HjZ!pHi`Ps*TXc9<5ks*1%GBVlFGkJQ&8bI`)XJJdO^VEj(h6`Lk<)DQP`!a&3vc!pD)w-JFuR)9+jstFY)l<O#AmW79=C{^T!2ImJJ5"""
    r"""J-ZKlc9jcZmH7E3Z)9f^k*zM;BV}fqOWs`9-`NoSoS4=45U6r2kKQOZ%i~ys%4~Iw=+49AxR-iXeDRM_T<(Ry5i&H2cv2cgc=3cQl^DBmw={|o"""
    r"""*e`mckAEIo#ET(jd-G3RqlhHaV)N(N!}@2#(qC*wVSj9M$)4arIAJ54Fr*rq#q)lH%T?OVy4>5Z9Nn!N9x-!tYv)!iZ+f1|x-D(VjtzwZ-+Gdi"""
    r"""ZRIHfi|2xX3IxgyGs9Q&D2NBLnLCrGnxFMNxxGPu$4MDraR@+Np68r*E5>FBKO}XWs+>&Ku7DG{6wl1^#mpoS|7`00IFtQEN2A;=$&i3X>%NWu"""
    r"""bezerX8TMxtElyPid%@iA?hJ+Ii6cDH!FEW;#F!Iun;n{PA1IYj*xF1zqp=|ubz-^9KX1qkgq@A3VY!@LVqd<o4(Y(Sd!ozSlL;7#y31BtVj)O"""
    r"""QE#~u29)bwbWDw=Unqss$r2005F0Y_!t8bX7O&Y*&w_lL7@6y@Q~7?zlXG+Gs?TaNtl~7Z%$E*T-V>RkdE=%JrUhb0-V(Jl<kkVTh^f>%Uo#J*"""
    r"""RU~qtPeY_dpGGAK-{kMU2KDDF*ube&OnO(pV}leSriv>verck#T+b_h;{1HRau7kr2SmD>nX~u$3y$o1>N&<(X4WqOT+Fd6+`1A8DdkvVa&<B}"""
    r"""W;gv6vKjM=X0s)&=6W!ws&V(7uZv~QVZwy~9NR4g2(Exz=q}+{;>Kv)uQ(^#yjkB)PH;n<DO}a1LIQrk&GMwLEpNUEN>bDysx8$5@^L6rO&#Yr"""
    r"""%27&yuXMA7i3B!aM3=kqMea~muaAG?8jSK(F;!P7E!MJ>!D3lbH}kE*5D|I{G79`dKqzaxL!qBuT_L8r&Jv}BJ@jfC>lG}sgDB1Y=1YRV3kX?>"""
    r"""Ye7Van90!~7#V>iLGN=}=TWRD!jXE;3!D|ONNQ1=zmpAV`W2RD%i#<z9{BZZ1K-~c;s^sz$;s`1PDF^l@EZ8vm!UXcqh?)x%?b(-pnbydR=}jt"""
    r"""Wikp`@!~(+40WO>u_rPpC?b+8qWgiECA(IOk?=@p1PKe52A`R)<8r$Rg0usE-0q>E7evBLp-XK89zE~qy4U^}WjfCVAo$yjm_U+vgkB@{zKPS7"""
    r"""YPuQ|E17cW4-`Xao1KZ};xb`4n3PCyB<)}4gbGW%&BY2zIH7Ban3&32If_g@2wIR!DBXDfc0HStZkGJ1-u3yuVts%*hB$a?q*P~#8u9bP{uKRH"""
    r"""e$zhI9N|yRByD68@6sRGHJV^Gn~`d)C(Dn~g3qDxBSR|*Cc>ZU{#Uq@+v5-kAuwMxr!O17$R{k2<`fP}iTFI+b4D58L08Lwz4jKkaq-!anL`|x"""
    r"""<-AkIG8OVNp99d@faQrnsMLM4TFOT|HM?b;B>q78h=r%Sp{t)Au8S(Uu@0d!pQ=#sQ=CX_CaNQS{c^Xq@KsZ?#)Ne-<Ap4nb>_{moso&tZaYO_"""
    r"""z?Pb()}zsb+m%gB(|{0I@S{OWq+(_xN}^HiMqrypvK&D?s*}u%dpTcIyu(Zt6WxaSGb5*`cs=0txA1z;<?O$W6Q0Af-0}zWTH#sF6rLsG$s)-r"""
    r"""dzM4*U>e)A?BR#@rdp1_`?~25|I)DR+~CLK4kBszFGvrqb+eL{7;ZQG>6>^N!Omc*TD_dT2i}yqU>B+srluQxbjk5RGI<=kTNMIhGYNtd+NRC#"""
    r"""!`+~@LcRv}7V_j~>se^;0o1K5GtLlRMQzG%lD<ae<{=r+{9X8+mM@G%cS@v>^t;kd>TM0{%ixkQ<?H7^|LgF-e`oU5mamxk{<yX5vFt9(yi8B@"""
    r"""Or!Ukbv?$Co+7FyN+DoA5nRC6t<hder(uao#i-8Ner1N$6@eCxP6k>dSn}`-EY#>XjV{%%!(xEMkm~CINhEZ@k{V`FW%(PfTgxwm%<nBxmU3t@"""
    r"""pYx`_zvx}+e<HJXZkGl23HP52Z6mna0Fl7?RajXh^AQ*`QJ-y^-eMOf4M9@2@@~DWy|i40{zhj)dgx7xyJ~x5+Y<gZNhDOHJid7yJy7TXQ={UE"""
    r"""W!i&i62S{%g^`zk>9VG9oORwT{gq?@QW{+jczZ;Mlf6sh%_D+67;-HlWw1C(YvOa)cV3oS&)Jtbk6O}H(oOX6_=ZB70DdRiXu7{0R&k`HPa{Uj"""
    r"""thIK3x7eh@(l1wEgP0y+vA<dpMu5!@!Dnv}_D2|a<C2M<$VRazQIRCA7^NA7k7e~gs5SRVU3Iz<O1*fB9xt6lJu_K=^fvPbyVyDNs*@$Np7aTT"""
    r"""FE{hMGqCG2VzK0#b<2bl^*M;4vAL@OZc!nfbSA-=sko2^Na+xvZCN!qmX`3fOE4&2O9V3gW;Jo!Al^ew9<|!Cttmx5w={##%~di=EOG0C74^z}"""
    r"""vqFgJc3%kiHWhNeW5md=7>2(#&zq$OGs<O{X|lJQb^Cb)c$-pD(5vCUf)Q!4`ec6Rb49ZJ7#El3WqJDS%LqQqa<lGFpMduq;7R+JDL@f8qbPL@"""
    r"""78NlpvIV_J{Z4$ER4l6^W*lZ$OoTXd%{VA66qfn+IfS29o{#Fhmhw~A&fqQ_I}~!I!KG%d<zuO%H@TCQRL(=h4N}M%>MQn7Ttk4MZKv^ja`@l!"""
    r"""*Z;Qp`nUf#ixLEQ^|UDEX5Hq;r{7=T_`e#Qb_S<;aOMvWj*4C$imT{Uu9_$nG~Fo}0J~w9ePWEJHvKN@okjnRx@}l22&U!Y9XxP9agXs)WC$tB"""
    r"""ZJKB&MQlSV(PnyT#c0U0Zg&P4+AM(Z`a+VX$AO4^cM&)W0W9GAbT`gTEwPS?PM;x9KM+75u*k<r3I}pbV5hz;A_e%@9iJz13pi@AO^|44zIi0C"""
    r"""LH>LPZA26X3uCq0@Ev0<K3p;Ei&a~W9MI9n0Ua4-S1iiJIA|zY`g>yR>K2`Br$ViWL&33Gi0F25bRj7QYtjAMz8O4F-yUHd5g9LbX@J{&I=DfS"""
    r"""8v`}Ylq2g^Rgas(R;tF4W1~fc4acce^?9_DUR9^E9M{4BUaYee|1{zyU(EGHF6g|S3;0<=4dx+&hRk|I4vK;%ooQ1RkZ!%nr^qL7R4-u1bAG~M"""
    r"""alBeN47Hja-Af@m-P3{cSvo_I6XxcIwtc)huW~FMKDDZhCxV+%#4}-P*{Rsszj6knrb|F2%>%yIoI{4Bs&##erp8hWBwO2?>q_m$z?*@<rRqwq"""
    r"""!)lA|UV;sxWQiU~%r-$dOAzxETjbv;uKcr5GfFJN<@D%ImTzg%K5roxj9qt>pP0y^<|k8T)cUNkeQza7=K*34Zfpv1J5P2ckKY8usX+_h6-4)t"""
    r"""3+lvGmTV?tIu(-Vu+Ww;so2AdCfIPC#;{u>Z&Bf{5N?ueNS>uw3PL0zAB9IShu~F2=(Lyxr@uOS<Xpj0PA|8FxM))YnfFUVG(9doXgCOc9_ej`"""
    r""";u#gNaCz6{xlw!|LE+i4xzVaf%xfo0>0)#tdLe)zY3)Om+ufpqtLlfs7ym>0%6uw3c`dZ5qD~hTiItL($YFfOi$S8lSd2iEA`57&iy%`Hv$Zia"""
    r"""EcP(|6Gb7NcB$K*zLX$*P##)zrj*szV|^P!=##EqT<oe~CpYgaRe<nr<{%ZuHov4rI^7mNskp$yleA4t_Nl`h%4wucn%;lG7(<1_k=z!JoJF&`"""
    r"""N?kFU%~@{4gE6@YkmkT#50z{hjlzH{XlJS|<cYgI7*#a+dftIQLR^B_V@O6hx#Y_V52%pm3(0p@^+1rLI%ZPFm8FXwY${8wcr6raliSzX;h9dO"""
    r"""CpOT*j>M#dnvOGS#9+;=<)xYF=C?y<BNQjl;-!R|F3tn;F{^!jFcSAKSo!2+W(u_yM5S9rnm3YJk6B4>%N6AoGCNg*wB7`(%1NYyo41V_xu{B*"""
    r"""qIx5<V|0;s=~BY_dN|J4G*+J$X&9#e34KYmLn1HSgg`^J)r3UVsVoNlB$b0dx=!@gF3dv<6hw&^{~@QF#c!HPkA*&2kveWMcar53SI{}3Pye!p"""
    r"""bm8#tuRFUq!lklPg7u{<YvN23Q;^JX_T@Q&jrB1J*O7|Hmd*OEc+j=Hvt;MU$+i#6i!H)1g5{-(<)z(OUZNR^40lf|W4-9W!mFf<X?1nqixa{w"""
    r"""P*T~BRT*un<cesAmDrMDOA>_Q!l(8ZYv@-*Q^^Ltz;K4`vxtBmUq(uLi!E~y3l~6%$)61Tev8mTtWVi(;bdlIg8#6xq;hB~L}I24WF-iGGGnAb"""
    r"""0qH;zor|7l8pX2Zj41&2ykB?Ar0A)*y-#^76TW3t8`bhb`Xb7rZ+js~?GfR&LQnw^3(qusN(~!Dch^ZYC$Ga*X1_L%kT_*o49c;Qk*K<A*_XO}"""
    r""")ya2sdnl8%bM(E+nPFz&1teL_LrT80Hfn(gE>y%jT}=2r$_P{noe>=je!8Aho!PAJ3cF-;W*l3k%K{9#)@`(4b@fi{vb37?LFJtlGgE-rQByJp"""
    r"""DOX=6U#CzgN*3j`Vir$}p(VjvkOzmw+D#moV|h~hB?qZCIheXg9;@_An;Oz_FzA?()$BKs=@wENM~jw)%_=T)y@M<(+}G-Kx_T$}Q@*^4_k*ny"""
    r"""{Z2xJ$(&SM6+-?jfu8csQWC45S99aDduVY2iOrlhTg<gphikyUvdQni*@ZnES@89$|0Qi%NMep;(bg%_)h%feep*q&(mPZS8p%Q``ZW8SlRuqq"""
    r"""&jsl`_;loBiMzjB4(`0ekVH+8pDp@R*1byjnAkCxmX#!I*WF_#nRKX~-KYgEV=*~KnZr9q>q?(jzmoH>h46>e=GQ^G6z$0<der5sR%^n2!}xd|"""
    r"""=GAQ-b;O~LC#6FjDWq<&kolaad}tl&rgO%ctZz%a>dvJ^Jy5v^=vv`r=u1S&;(RB&O+eYN4jHrh!`BwO8NyFwH(DGJ7rP_7-;Q;=zfZrJ|KqDU"""
    r"""_?I((v?|(H>i3O&h%Li$q~gu7JhS%QO8#5CmNt$%`W>F%=i?uJp<Y_VX{j|8TF*DyS+hYV6O1%fDu0J;>fc-owbh>wl(?<)1e`iMGjac@@7>ZD"""
    r"""PvHNau*t-#Rc-H#=f*f2UyX1OTNe)X9%NJ5!Jl}Sx0e+uPb~oYe@<5QkK>klxH>Oh$=}N>`S6o*I6vklR7_)O^>VX(e3`;Fxeeu+F4@a%J#Db9"""
    r"""p69a<ooaAFRl@a6+52wXLJ_&-Jam&HOC^;emLt>s@Z;HIqf0zN2qk@5pns78rCzYz2BGALYmnPuH8;Q?86q=ol4p=ll$(RnPjn@weOhYTwklI0"""
    r"""sMnN$?|B!iEAuve<JXuV-d|MGoJi1e&cZ^E`(($*n_%cX;PX{numIm^+Jq4M%I8C}AX)D6&4z`{=Xx@;`MW7Fl;7ApjQ`d$=wwJxcKu1n?LyjU"""
    r"""@>Ar(2M<aUHDrH$@RXR>-02Z6KqiS9CnBelJPs2!uS4BDCFmhbWPP}q%hF$)b2EBRD}cfqNo5ZG5?gz^hEO};OxgiwZ^2WKBMt==Jqcuxo{z8Y"""
    r"""y(H~$h9#+B<+&l{x#15`CW{R8%Rnbu7i~Hgb33Oh0G>;!O~+>27H;ddXiJ=`D3YewS6I_nqA>6Q;|;m*>@8Z{D=PAZ29;8K&5aA1Kh+aR=?+?o"""
    r"""ym;UgQuJGgo_Z#PDIeG)iWxJ`aKiW8V)wLJ_p=$OKSku=%8X}A-31Y;l@spN<Hy3ka_wU6<BeVGbTHC(+;si?IH~YwXHPk_lrH1TuY{!p7j-&p"""
    r"""M0#zNyZI~51{K9vW<)+ZTmT7LW?F^OMdPb5f3VO(RxG%Cw&iiRlK&R3MWchfhsqcf6JBIKH|s~0WZ_mFIrDr(^rj>PR?YLpBeF&f{;_L);lzJq"""
    r"""G~q8EBhHb#CCS~9F2jnM{chbJ-o7@?@A>(58S$fcOTT)q<6Ih4WG{<<T;jZz;pcn<LczRU=7%GK&C^=+;agc}ai6m=>I5Illzh~%mZTvh9p@9@"""
    r"""+BR#PSD(P;GQ23}xLK7<p|H4~vG<tErAYCo2#?QlW)?ifSCWKuVY{hn1Wi=<+{)AmH<_loZu{ebDX1u4V!xy0U-E6Ul1R$;_%T@aWmG;e&CvK}"""
    r"""wD?tw7A1vfVi?Vp8S+9*-6F&&af^Hv7;~wqsJdR33G~9P;Y*x%8_c*NsXmo;!K*{fakp;6@aZh@vRVwoa>^6J?;3{fVc2IFwuYg`Fi1IJwcjud"""
    r"""(|na!#Y3=24Z{}g0$()@Tg(pC0ti`Yl`g&J=V3Uv$cUNSKv@p!nTeNYUrg<wI7z)bOmbDH_LEZklx2uX!u-QhbEL57mt{6)a@PmrJi-Db3EUls"""
    r"""68vgL`wJPZV-=~Bs+v|}c2S-<JF^5PbClJ^JQSX|OVoMUTgU&SLj$jN=<$A4P(Y8r8UiApFj<3<N#ZWjDPbrzX4h!49byRH+v8M+yIMqEB=O-u"""
    r"""l^ifQ_7+B{)zCH)_QS!Q<@<6F-<n1i>aO<vwq<Fy2ZoZ{@O)<Y7PwL<o%q@TldH*h0Sh^VaRhuslhIf*)PriyNsHd7I?n)i5U=_kCVxh8iGEvZ"""
    r"""3c=wXMgfQ~R0+)OpXPed#ayF(<q(SLe#8qz_{~*45!?vH-mK(A(SI{po)2!<M@u<5vtLh4JbsR>?v2IW<Z9xw@Dr^S6~`RPNGOh&KviWDt_e$x"""
    r"""b;45sCoo_IzjAA3=;>8{`=8~v$0NzggD2^@wPW>WH91*yDnzr))ZDcx_WT;??-}TJ29PlIa{9Kz8bsLOJkaMd``NfLm3_0ut>n|o8T@O911u7>"""
    r"""$mf+fEc_u1Gr^C$r9YyB^Jb+Qe?69%R+(e81Lrzg7j%FrJ9Qr69SIyP`8~wvB>Ci<0y?B=Q=2p*oT`V-Mha<O0$TtwqZXVa()6H3ZChyJNYjI="""
    r"""&=U2ik#50Y>pj7|m*owt>mfqd7Ou*>p4$#>k0w>RAww}YzpI9l!7_7ek_1kX63qx85djg{z*CNrB+I>p&8x=T54nCkw1}GLp>;ju--ooolxnfY"""
    r"""&m=5ojn`|9!_p40^Ya>SH^=8n#E+wE|I3-b@s#<qzp+k1)$fpgTL&D%`62(XQm>p%8Y>$3x$@>ZiFkWE#Qznqyk?Au{ioJ$mc6SgKTGxOE-`iO"""
    r"""OI0d*j}Vuo0(y*r$x(U$$p9r2R+IYTvYTU(YLC%1e7D#iPOuWvXuqf`UKaO4^B*5TZSL&|>}kez)ej!t&UDtmX~IIi68Lj7QZ=}#ZYe-ijJqJO"""
    r"""D}X;asfro1f2saBf>o1)l_hlN4zMa1v^BPez-X#tFI4u$a$L<o$gHm6g>THflc3IpbNQaSUFD~$yMwU)y7qnUwDLV#p7w>=FU(|9BMW6fF{Mjg"""
    r"""j(TEdI+GUu{fLAT`=9Wd=1DP0IJR2z(QOs0i;q*?Fx2K#L!4Y*Bup7ho%4$g0>GvVc+n+=iad4^FAW|(^T?b8*ZdeisBJWsySks1h7MZyeDRH$"""
    r"""QiZ`CU=mW{AB!gsXl8ZtfOJ6T&1^SIC)9iFA@A`w>d@GDI-S-(U9;%{#77^BZefNNDYzJ6EjC&8U<X8$vm(BPh4>!yd<+*vH#5z8*xPyi=at9L"""
    r"""DMW}WLvYHO^Vh~u2tG+EKxhOv@3|Fk@RdUZi?pGmI0T<np*OyySb(=Zh2Wj7QI%Wi6?=>oeW)u!IDpAuO{R`}{2VxUo-P1{tH3BQY+L#c10&oQ"""
    r"""&dks62rDBM<P1NLWXc3Jqqax0aupMIO~W-zx5-ytEiBgZFgP5pVZc;BfGMh^-iPbs<(&T^-dM;_r9aa(dK&n@g|~YR_@{q4)<;s@b|-hlD!3In"""
    r"""k!0P!tfu~z^6XCj^tZ!<(RtBL)wpb0ii6wbEvLBUo}O>&^Q+n$)!s+)eH7#CmV%ENcsX2<(RHkoIC-s-Vi(R%oq@u!_CVJ)i*t`JCezOc#`GP<"""
    r"""5xDWk_$5%2$l~<sN(YAeW?nzPnP*BYdaQYPJRWTF0&C5?^)24Iue#u_ug=sr&aT;g>%3t~`B>WCP!_zbry$W^oj<340-xs_m66{qu1XWTE@Sf5"""
    r"""jRf)XDktDiHr2eef?59^J9W9fk0y8z@G-?7{Fm`%#f?F*6#b{TiaFon!kpCfchbb>`*5M&S9V7g99of0Oe-q#9RM1HBSJoVi=RF&j%L%o`koDP"""
    r"""Ns{U1cV&YEo8QAP`g7YmOkCLY(DSR8?$t~8gS~W*3BIlgPO~q|OluJqXV}VWu?S0K-QZ~Wb6Nj(+Q>8Bo1zwaH$_O}lGB$J?;>25kaO2U^}mV>"""
    r"""!!=TnTGt2@ix4u@T7(#K6be@JBE%WOciN0a2y71)VZC+;nrJ@4r?j~E53%6*U0#HIq9pAsXA$yxun2u&*CKrJ@&37dyukWDy1|vifF&aH`DC4r"""
    r"""<HrN4--n8I_LCl0ESsuW%_!LwC|Qv%p_(=W?Mf$C#4~RO$C7!9VK`mwAJT1gTVp_B#R?-JSaFI~P}uCsqrl)sBNz%>zk<T1Ux31D=N1&Um_F+4"""
    r"""<>wk1jr<VswJ1dqv<RvKP6J=LXQFkoM-!#JoN>2Czj-<BwbuUZwKloS4`&SDXOs+YR=z)?{#tE+-_^!agdQeLJ;L^6Jw43vT5o^ydINO$J*&-#"""
    r"""Rj13`qLQ1iu17Rq>+Ns5-lVduC&;yRnR=M``~6|Ai>@<;U>Ge4v*gg7>3Q5ODbS1%z<g1C{;(LX&}ib^R?=&#fLk1cWWSdg2=Tcv6cX=4#XX{%"""
    r"""n^mr{-Q-JChOnnFw@=Nj8fn!#404$FaV@YFC*jk{RWMjBLP*RKm%7VaT>UkX_Q_qUQ6dk+6PdMi@=MAM)h2H{b*F*f#aDq|sCTXkW(<Y2#6RJR"""
    r"""p`p|eOu)@Bx7D$O!rc;)FG4a^G){6^pale7O|9aOD{2l3M_?)6v21<)r<vi^6!ra0Q4qt8<UXw&X;7#1%eq@i?my*YA9Lx$*_6hP!UZfA_E2=-"""
    r"""e24A<O3;*`@N5-h;5WSj(>`hr(<@-Ly8FAiR`qK*ZxQ~FqbJS3R|+3xajO>L2)}i{>jbV=ZDV)L;1V)zUlm^=S|Caa@k}Il{G+TTEXSL)R%FR;"""
    r""");-?5N_1#cJ+rSGeW0XfHNy6QZ;Z9w`PX}qE@W?NR>+JFA*RrhwB^--gaaciQToWz5zXw`v2s3~I8!8_{4j@+PSFzc#dJAv2t>8!FLW6#;{?f?"""
    r"""Yl7tD#NiN)p?<QNDY$XPO~1pc7@kzUvW?A*jm=-H-XhoSF5t)MEyDA3aCwsHV8pnrr{MC_Yo4bF4`|NVl5W;hc<|F}rvFW5dcLCcd}8zTWIa8("""
    r"""&;Rwg-o`DsT2JN<WydGi{O8wP|9i~!CcnE__WN$?$>Hy}Cr7En|MtGVI17tAj^2p@BjA2^JEkm!R|4@Y4v=KJUc*ie8nwIyAoeobw%EnPx&}VK"""
    r"""mdxK{$*9z<2~c7J5R$?PP=Z~r%xeO$KlG$zI00nnsh9F(Y66rmCP4YGue>f&!eTIvxeHpqXbc)*vGv(R;nyF?t38{ldm%z!Q8#{A*O=GWqWhbi"""
    r"""Q>=5l8)#g-6*bJl+KC=Gy%Cyhwe$l|>Dkn?2Y5x#9w*)X*|)z)Zc~Tys@ccyl19#BQ;>xm&^BNQmdK+EEc{#41)4UUdb5@m%j2&r-){0n!}&e!"""
    r"""X=*?d+B4m)b=uQbVZY!|*FW(=YtFD()Bz8;EF$>Y3aj4ytMQl3Iyf<!O-P~LEnadjG5^-MTU8;`7c<P((@eZ>a=vEWcg#9?4Vq1~G+!V^#W{rE"""
    r"""yIGuT*i$i^zIVo+2eSUMSqGt-bEwaAsNZOcki_<(-mg8rot+=;cu%I2i`5%D>W@zw`+m*7@7eQuJtuBIgWaxE6v|TZG=#|Hi8~Ls9s2N|Or5xh"""
    r"""Emx>0JUy5Xf8B{&PS+Hkf*Yymas>ClI|`gC>Z|opksL~)j+?WG1bV0}c2MZ7&=bXb^?>432*M-Dmv1_AT!LuoM{zQxb~Agwqt4BLyPIX$-pL_V"""
    r"""_^RH9_bIUC`&tL@H-m*DG@IXZ5$}a@>n*$Kw?&7T`tkJM(zhnopx@20%sY*0*^)f8?;u9=da@s1OYVER;Kv2jj-~;3X4i-;GsB`Cv#_u!Vit!V"""
    r"""nuTOQ?$wPFlG|IJnVH>vk~tJiRo$J(H9j!aoLz6v3QxPs&76h&w>x@uI19l_r&)-{&$h7TSqL-%W}zQW(7k9Dave!I9-BISe^!1q3zJR6Et-YQ"""
    r"""CaR~McR<OTeP&_YL5$`#3qSpJz7<6E1eZW#^AZi$DgoPAL%f)~N@T3j(&n*-^a7U}Js!_tk=rx*(<py#1G(|(&i#6+)eNN?63g-TPpZ~>*u{1D"""
    r"""GNLvQ!3UbkS+O=x)3tf3?NYU<MQt8)SnttL{0egmyW`qCcFC>g8Q12`${Y0RmHnm>qOvxRqe8WLCXj_3daBLmpI$r5_qdYoGt#GNJwoRp`3A^E"""
    r"""v7nFgH6aTRXL5E4tY=aPQV@JDBMF8n+4X7Suq3zw1!a=<pv$%RYDM}jT9mi{r@B`eK~==L*4vqXY*xm5I)=OJjh=rH7v)?l><`oYD`!sjGyh;R"""
    r"""H?}<gAPvcPI3u&u1R|*(Zr~XKp$E(!5Sj<HLGzE7y31Q!{WbqSA3fXW{i3>owcISx+mlFW{hG{If3l!)`=e!ZiaV>dJ+F&^RX?}Si{EdT;Xb-_"""
    r"""86!#H?D5nGd#a~$L8QY_qsnaAM-krvL455YBd_O%=G`eoi-d5nL({@s@e!5Svx`>=-P2M(-x@ayy;>mds2&koOC$_W)@?+nOD%cvXK>UM??=h*"""
    r"""5djnmFrg5@+X6>{-cukgWWTJI+L@^x<jO7<a72?edV@z!ChVX(T1sEZeAgrMt-hRm6v<(!O>u_I_ZmWxSuYI_3?1G$4U{eIYKUeYmEA#AU0wn|"""
    r"""T~?*IB?WSi6>5`>L$a#+ce<&qTRQMF1JU5NI#Ea6yWQ^avu5}iv7I`95;><YYw;5C*N1gIqgxBsy!?<A4Wspt*(}E!@XJXWfa&<I-eZXkHUqCD"""
    r"""#Y-Q9+p~>Kb~16~fN?|QHR|<OVl}69NL8$|6C==+Q;q?6r|$7#TX(A007@d1b~P;;Q`|irt>4J~3NB35OYQZK-5ZzF+KSw-STkS^$)+&VD~@iu"""
    r"""M~8sGy_?DacYm^#9ogX!XL2K8i>_4spf5Wsa=<39USafs5DnUthR*DvX3yGKhfrjjP-Gb`iqR26?eI6VpK2&eEG_N4NsuGmR67boKcol-Rh2Bd"""
    r"""8&e`?Yk=r_dF3bD(bC;g0w6zUJIYl_xl8-~9udYq?$$Sj1g&T0J-o!ujpuf=?mJd}W+!ODPCy#YVgXFC6Lhl^^utcj<+${8*a?Q&3C1t76SQC_"""
    r"""z-~p%Z#nD)-RuP8uoEn^6Rg8du*^<S4?BT321#*#-KP63?g8wn`q!kn=|<QdYI}l$Dd>eecjpo;9fbYKx({djtDbtE2M7dn3W)k--Qgsqzn=TA"""
    r"""KlgeyUewcWQJ$=)0UdwQlgEk{?3`<x)jO)<9ZL{%q;&K-So$l@h0DU{&h5<C{P@-R0f&3;XsB8`1KPM*kH3-_clmR$^j8$qFAJYL!@mBaSyaT#"""
    r"""G^`}6Kq;??nAVmxOT<g;rKT?wk$I+4fcU$X(e*M+d862ziJmRlCt>T^vM+}9aad4;r@}qSh|b{m0ggXQTqWp7ec{&-?$^xyj-5?|P@R+6JD&7("""
    r"""xZF?IL_bXv)2$Nci4(^zlZGDjbUG$Q%f!+XpV2UJxb__!BbA`%%t?ahjEcFQb5+AcT=n&wKm1ikEkOX3q!mhYZvz8Hi{t{iyRdwQ<iQgy^%lHS"""
    r"""y)d6<d117=8#9>!WdVc=t^6{vZ;&T5xu1;ROMuGQr-`RJZK(@s#TOSBd=1^l*An^lC9-BbV)T&76y~%!a@J%=afFWo8FN44#11hh$W3&z^*Hst"""
    r"""^>8-uvGb3b3hdlX#^s4X1L3H;lk^XgSyIKZ-h6R!!Pg`HbkPoK=I=A}4~GopbLbkR69;cs*0MT}m^xsC;}%lJB>|od?Bz+3z~?eY_J7PM2&e-I"""
    r"""kfc)%D5?e=IMw?_CHP)lU3f1khUtB|6i{3Vs7lL^=Is1(K>!Y}ge6cIKwgp$NogcrQ86CNBudOXP(pn~8Ng^cvDK*z09iQwQ01j#Z{kGI+>BaE"""
    r"""jNmo?Km8x`NrLpNT(!G+VEq(s#L~DWU+kx}UALL1Y|~w}saMg)HJkTCY4gqz5p?Z5rf~?h-iM#~dpm{0cka%rQTjo-NEr2+u5!(cY7OTN9#cNm"""
    r"""8cna_Jc}Mvp03uoO1Zov=rOgZ)_{QAb)n^IP3fmv!=flJet%J|DW88}nIO|I#0s+XcPk#H5G%XgjDuX6tlkL25(1=`_4uoJJ@v8o_#32=!oX+F"""
    r"""h5!5mw4&IO%sGs3AO#5cvP3HytfE0Gy2fRg8XH`ZYL!mGRE+k8wFLBBcWWLd^Llx>^+tOYRCvf=w?ltF({~@+N-i>esw29Vz?@c5_9LTQGzeG+"""
    r"""ihp3SJ(m(x%8Ou6x-7Nl*7Ot;)qK+rvRW^AnA&uQbl&9)uD)OHw3fIKiWrelJ3=Zv{?sYlH1PmrT`ZbVDykd9yUnFNZr0*F#s=~D7uThiziQO?"""
    r"""6-Mt9Jg+C~9!A&t7mYE!wdluLrwixFdb-f|7ma9Jr<tPU^knXszxQT}+W(>v6-%63J=T-CBjNmXq2qX^zdl+<iHyt8`c4<^$!UNaPu9}|oYx8c"""
    r"""tM{CAI{Ujv%m~sWU)IxCuitkk<7y4NXj}S|mFYCVb633s=j3In@`1nJD<9N={_Z>8=Z^Qe&nHWlzzhcWruWir))FWanT{JMlRC`5ePr5=l40g2"""
    r"""Q&UPj4cE_o{DC`mwU^#bc{at@*}s^tpMKxHj0<c&4nV8r3zL`*5b<UnFECx4pJD1a?+0w&pTXw!rym)O+0Qr9%%^k2KS?S9T~ofW@W)~7Uzq%="""
    r"""k$r7!&%a+A9I@5OTVwKPyf)TzV2ROUnP6f-T$b$Cjo^oy3Z4D9!pc!H6HDj8Pqx#N%t70SBy2Z-Mb@{rYJ5|0Zcgjjk+^<Iyw;%(rKh$6TQ$3&"""
    r"""It6G2YO6!sg+eglS_{3p(IUGr$G%z0Go;`Xfh9hX5rrI-`ft`$ZE-$3EI*$?t)U1+5}6uB$07t%>w<$>B5n0=(ylD?<0|%6GlP<J&#^a$f&{7M"""
    r"""DWG}Q8eY~K4v<*qP<AQ7F$4g%+c9}ancOlJ&lEJF@_DEmW>7aYXETsL!FRK=sfs61OsaT7CJed=(6gd?G1*7Dn2Yp{GfOc85NT0%&!tC+SLHsY"""
    r"""b@Il(UNzdVFxmqpPLB4l258@hB*&Q!_T(5HSuHAEJ=(C686iayLCdP-L6O||xLZv!@ac&pg3{Bk75B8_C?--os166_lXa{0QTzF|y8gARtB3NR"""
    r""")qm&Ry3<flzxuV3zFbLBj$Yxow)te;J!a~3zt+;fb1ju?DwHz;o~);-aDz}Z%g>IZo<**?5_5m7Uzz*B{21U!h;Fh5BsxJU*P&L{`D;*`a~_m)"""
    r"""3gjp2ejfB&AMdwn9|)UO`xw7a`xsx<KCGTZfy#MmAH}tg_RZSIA3m$M@Lxc=dREW;i<P4CR4FQ7R*Dd6v_tyS4ugKZTTi>~_#4fSi+!g=qJdp5"""
    r"""m-RHY=WB-iwi!~d<Xk-|x$<N^4fOik%#of>%A(ZrWHPJ3zu&S7ZNKKoZ<-_R%Gs#&cbR7Hd`{oA4}YIIQVvZ-FDL)g=E=3xi)`R#mRm>FUeBgZ"""
    r"""Eo?wWr<SL5OZ)hmWxs8fwJU4aE{ceKQADh(eRy4IvFlmptEeh7oee=*yZW59qo})j3g*G?!-7)Nq$FK&Q~}mhlLS95xSQ5>eMRe<0#{#%t4~3y"""
    r"""xh!JtAA$QwTG#v)t?N3puEVshodpWv`yqTi(_q}AYek0BSC8CsPyPv5&^BXFg9_Anndo(W)yq&$F9RO<mNK4u8Q^4Be#X5F;L%<B8ugNDet|+%"""
    r"""er{K##}~tlY-cOHgpOeGMnxU`m~BYG)yIWQaWG|({GtbZs{e%fmqmbpTk2c!H`22~j}sEDd$?V3K?Dq325cZ;&rNOQrd^^j8G{xIH!DYMFoE00"""
    r"""fbMBw6<84ET4J~c%?jd+$Aekyf9sFut8eVM4>IoJ>cxi*YSGD0&o+alr;6w_8vT>&-T3s~DuFv?#R1}GH>>As7XS1G>2)?Mbf!FK6W2>~Gss=x"""
    r"""HUwDP)%<`FsX^mfzvy`*b4@o@>#B!*x|w`BAM)vZ$fqk6Pum%D^}fxcaO>VT(74`6Tl3o&JT}1Oklt31#VM)SV)E%xq~<=|F31=gh%;S`k!5P2"""
    r"""6X{JdC$3sJkUig&I;Ft8SYMlZVFqs<9Vk@uLXVF0y+F4-R1Y53jUA$4chj634Ed|b<BzV$UyXR#JxFZC%G+(@6QY}F`s9FNYvntbni4-lfgR#!"""
    r"""J8OsHNi?Vkv)H_cJM0WGvAvGj{oojMW__~=8uS}De8vz9h3>xjszVDMP9mmsa%=09vK1OUBw-9}?qwM@g1q`ICHncb)&4nKErh1MjXbO+;Y`#D"""
    r"""k0qj^`k2=y9|FToPsaLOmI;YCQ?#m<x9)MaZg13>%ig-Hx9)Pb?&Pg|oUJ>bt$TRup0RbK3X`=(#MV8$b+5B^cW>Pzwr(5&+`4;g-H?gn)}7AQ"""
    r"""oxF9ovvsGlbvJL_^=#e6TX#EKclXxao)~}H&#&$Gwf+8~+b^)F)1oAgWig5=$}elOjSi5-X%s>7U*Y{;)_qIv>9r;QN#1W8!3WoZdkZ*Zvv6@s"""
    r"""F2@R5F>Sy7P)A`1FH0O<`0JeyuIJZg^glNvEW_wAt#@mM%WXEe6u}1Ce$58gf&&gHFSEh*5$s-lJe>`_yq4IXw8T<S-XYk!Tc_q+BAI-%1R=(v"""
    r""")N;am$BM-^p2+WdeJ!#7vn5unVJ{-jpvX%>j91#-5=CBL&r9rC1&?Y{bOVqcLoK&jwra6e9;nzd+X0fcUjdTVl@7VCs<8OJ!B!WR1b2J$Z;~pZ"""
    r"""`qyERN|&-+UsLH;QTn2s*ONaF%ij>lKLM(H;FG|q<m%WccT0fk^o&pH->E$3X-auisZq^PzS`7lB^)tui6sQCE=!V8XlKgQp8j^0aXZU6?Wf_x"""
    r"""%qgxNT|$_0?iSMZ+(oe(dw%rq!9PL91&U&cWk(i7s5Q~GP{voHSos%3u`>A`B#K3Uv+Eu7^R^z@PKd07<*BO80-`@H{h&-%l1x^XDy?O*`fce1"""
    r"""!H;)1Yt+n8ror}nS=Oi-Pw=BY{)J0|VW9bQ#$nBQvTg<AK3~)SA3FU<;DcbfPTlX;y<**O)yNe{pUv!rr}MGCHJvd=mSe2V^y%9nC)sr1fw%=z"""
    r"""@8BT9aaMKgPibIdl2_H8wpt1LST3Q^8alK4mTx8zMh1G{S_~t|!K=7}mdZnT{*71C$<VUi{3~1@^(>Ei7R8fwUmmE00_pScORstny+Rm|yZUCm"""
    r"""2sNN>RlmThTQYEo4*?EFKmE^gXVzg!4>3a|T85z?ZA6j>ZVsAwn<+L0$>qc=DQaF*HLtRw^Hgzfpd7CDzYFhR48(QwA6|1tbLP^?sYfTLr6=oN"""
    r"""`tKkAWwYi$OlT^<-JYzc+yC^MH=H*tVy);|xGcBE;3#h6x6H4f{*&|TF;KNQM(XQkxMp3R$gle6*DT~L?B#0K>*>i9`lmcM>-C@iRkN$+1Ac1d"""
    r"""Zt>>%*W1mHt2LMujcg-_g%Syz&E}^>|G0Jg$4icK8%F4WkTl!->rAF2Hy|?W$G9N0Xe1CYmncML9#tk5RKO<+M-{K6E`cStb}-4J5=|M?_+vV&"""
    r"""U^v)aawn;o$N{?v8gi?0@?cBF4Umr`P%DU3a?PGTWO79_Z)L)r1cb<4;Sm=9_aIs04#vx@JQ;KEoF#3@BEWox#0}~cgD98!rZ4L??xmCQc5wN?"""
    r"""O&4P;@I7K~Rh^@fCQ_O`NV;^$)J(}>>m9^eoD*upPm?!+4WzZ=szfW3(N&XQoz&ZkL{Q~u<2op#3N*5`#0zQ^M(k+(A2X5I9ejr5exSxIBuDJL"""
    r"""T1^^ob9x&6Fth2nb$X*Xq6h}0%9Tx4ib#eOcqGxD4%f9<9mR~?m6IYhy?Adj2Ls3-j2BX|jII#$E`F7$gE8flCSA#NjUon#Z=i)~He#h<dKC^u"""
    r"""d$S@`RT@6C+{E~&2%!Wm2Rh+HBIro8O72#J!T)Zg_jv3wqEPH&lPvwPN}691TYJ~+A#d>DbHq3$2XP`d!7f$B@FEh%ESc}p$02vLg?~RH_1BuH"""
    r"""NAx{Mwg<l~5+X1;A`o3xOyX`=AJ4xmt;5WbL<4$VGgfVuJQlEOMcDesc2SrgeY{Fp9uJ??wwwe%EKoYiYe#$SXn)L(CZc{bD;y;Bda~}0>!`0i"""
    r"""?X{<Udrv#uq2(}!lB55!o@P>e?P{-G?GN(PDu7Sb1%u1lDX`JoX(5ytszL5^R9Eb_==(^H6IK+!QJ$#REbg!U@U<U)b3c6GRfZ}|KxrLo3e``n"""
    r"""OC=#&=c-i;$WZMm1^xwha<ho2q8jJESiHt~?WC`r^bgueK?@?0U$8tM%h;_M(Af%<ApZ*djx5~WQqvR3Mfg{u8~7~^0F-2LHCY7j&h1W_n>B9v"""
    r"""o%z~vUpwwMcU+JoY*CY?n>D-UCAx4nvpCbLE%+u`_+t)31PLwK!WbZJoCw~Qg-5HuHtgh=l`n9@Sg(EgwJ-lsaeH7y%7qMBPZmAg2)mwQF)Xy3"""
    r"""^%Rxu*Y5h-UB4aQkCU?;CsTR1L_z$+d4LZ`mW*u#Ladr(r4Sit9d|*<>t(qAIhC6w2{QK9Sa0Q|=lhd&Pt<=rG`Nt0S3d+gX(i~iOj=Lg;mj7~"""
    r"""hhZJEaT%(pt>Ci6oF8f*A9u@4mrquF$KA?8KR+x8W<8#q*9*2ka>0lw9#GRp341n1>|vn@Yzx*>yIXgii1FzU8v4UKdGd(;$$EPJKmB_KAH?cW"""
    r"""2d}64U7oC`d;k0gJb>2r#cA1|Ow(KL=Yr|a|DFdRip!x2-Q7~DI6c?NXZj<Ce_mqL^Ae-J`t@r*V$`Ho2u99JjJnNd(~O))jCwqaQP2D@dVuwi"""
    r"""8OT(((7cE#xV>n|NXSpKU(}~}Lz0VBm@Yxdd>^<=T}`st$sHN$KWWm@%LM0g<iJ*{8<}ilDO~C^c+0THF3U(!sH_eNIY^|n2!DarP9Z>sT0ZdI"""
    r"""?9S^{*ww4}pJ92PU6LY0b2F<qkRX%z2`K);S%I2jb>|&}4BaJr@vjjp7TK0Q@7<KxUb#I8uBsv}((+{93GwG$5AN{DLyK=OLrth`i2Jt-juyX%"""
    r"""!;s%*=t2+8E%uloWeWy20CR-NrbD^-DwhwIeh6sq%gQ<QhKqC}ld(Y|Nm#^TC!s}9S}X98d><gqq%u)&#$)Mj`Jfm~axCOa@7laV@`zgq?=H15"""
    r"""4KnwRVZ4$6)a-b?2wK`1Qt5PDrk+H;$U<o90~E2onNLrm{dcE$JDMPf(<JwvMkrm>)unWyf5E1s%0UJ0tE|wv&>roO*lHK{ajJErglHnjZMBd?"""
    r"""D%N~Bk|+i-Ng|kf7xD)lt?T@^is*-A>n|w^;R)f@cZ*)Yqlf54r9!AA%6V<Y6g?8XXk4p~B0{2k+eB7Pq8HG!vABj{dWFO|AyFQ85Tkj`to~Z#"""
    r"""-@V31jd^gEJ2hcE6{&uM;FV&rOH(XsDi$iuk8-qOG3{bbW^#MVB-i=~!DCLve9>p;bfi~uHt9Jel06mi|B}e*-BS@w;+%?%;sn~$R3Y+k1q~9W"""
    r"""VxdNiregLHQK@;vsaRtMDs!Nzm}7e8<*C??9*<Ttb=A|Eig5=qn%7hu|Jh9r^36f|Rr5vqwJy@HeUW~xi}dTbn27hEOp|`iL;AI!ou>I(_usqj"""
    r"""TfKO`u2TW6tH-guc)sSv^EGb#`03e9hd_S?rRdYsS^wSh{*m@FdyBi-nWR@YRtc__ZuS-`7d<TOU}kR_W^d_-y(On$Z^>qFDTlqKn!N>yN-1|w"""
    r"""v$s6<OS89B@vq>ZHhW7pdkYZhVsGie=d#V-0?uZ98hy}aZz)0L1=($~x1fbs>@7*`E%>zATg+nP@gRBbIy^b$$tsa7Hefs7tsC*y+^<Fd-G_Y-"""
    r"""Di*kGq&LaU1TbY+5x~qA1TbCY40w$ufI%-T#wyhyfSDpr$t+!jb|490T5wJ775pz~x(ENuV+_py0@f4^GWx{C|1y^OUsCYDpuGj}fEGv<9!w*Q"""
    r"""CL1cq|AGr5|4Rz~7qIGLS@jb9FUg$GIS2nspTYmqbYpC@;LTTGwTFzTi9^4Y5B*j-^jl@zEzxhyXZo%A;lJw)<g?Cm$jIT`xhxm!)8WGc-Jfz="""
    r"""hb^L%;LRd!M%h8Ab6H$F{Oi6QJs)3t#CJOer5vh=b+_bll@h!xHE5K`38v==BAjDA{>sEa^5<a1bF4QDpF2<L(<w~Xtp*{rQc1LrUz384wz}`f"""
    r"""G<eOWExpy}ikU0R_cljt2C&#lKbtFuliV+f3UpZ%7-^`NH|u2XJW)w)sgo5yTvXdziMpFv1e83Xt!&W!t9k1DMAWcUbA(7DmMf?%#SZe=nHLpz"""
    r"""2Vd351PkHI+M0eq1E^ttvD}89?uFtcir6FqXavRhnKYGrWx)l<_o+Kezd<U^$L1=sO_jHG)gH6!3H@}+ur-NWzog_R6#3Z{8CYx&Yg;uKabW4l"""
    r"""P<wOCTDQ0-GtSqeySC!YLUCDVRu-igXuo`BO_P@O6lWF)yl`eczDZ{mvKwc|(wT)LVF<n8Gpm@i?6D+uX3aP#L5KGEJPt>lSe||PaX&t>ni$LS"""
    r"""jMD@ObDmh`FqVOA4{Mv-siu+`%TRRmiG`z>G=9NYhRHeH>hBY)9>y|ru|aRxCzh|-19m;I&wu2S`ceJE`SYJUeM-8nFO5^_eX{P?w@`T5gJe<N"""
    r"""(h*Ig1vVm)F5~O5Qh<=@Tk;TvNh*;l3#y`$dbQ?z$zP87(J-lsdNc11M|~l*&0?>Zrg|)zC4;)vq=6JEcfE+W3%3o3vRHbTZNQk%Bzq`qvusjB"""
    r"""!%5ARK0*6Hg1We(J!<TjDB4P+s~wh`c9?Hk4~;H!P};if7c1XdWu@fWqGfh1Vo(ydFW_lRm-JYawTquynNMuarK^iJcTJb~C<m?6F-lLVIrXHB"""
    r"""Cg@rC>^JEL<+AxS&hZcF3(4~VAt6T<ernUG#>51kz?;%4haP4gnb@F*spZhaJZ7l1t6<$$<tndvcAsZC<{2%`q@ziK9_5=QEx7r7F0J}+oM$->"""
    r"""BwC(HF}oOYUsekc!_z!#uX%QxX8;*$p21puzA28mEX*mCzOH?5_^%}UJl50P>;J;JhntKUx2%)hbGliQ%%;mF@$H)ZS8~T6Yuu2hYrN*;ecuBW"""
    r"""zO%49&eHN^-Oylb{u}o=04}UC)I)(T->rMc@mjC>^TqtJdrMOTU!JTd_jdm)XVAE0s>Ttgda|Ad;loYZTu&cmK&gA@VhwR?o^Oo;G4Y-mEfR1*"""
    r"""#<z0RkM)od>WSqgX(*E*O3ZGRL()(VHN%s2U+o`n!sbSP5e-|6f#UcV$574M<t2ird@TH{TJ?<gNkzq95r!4_vt&!fr@+(Z6r6AAZauBYPk+&9"""
    r"""HVTu_XGDfZC-Z7IOJ_Mj!Q$~uah5Zua;&Gb{HMQY)S2GM0b26ux!cXsdCTlMKbJ`(6q-nv^>p6eqW`rV`Pb#A5_+6WM5ufhkEN{hSPDzEScPAt"""
    r"""h25neX#WFZUQgD2N?+0cK1KiTif|<^jsSI*9*KZw<q<xcUL|`;Q)rd#$ctCtu|4@#d}~ol1Tv|Q%o;KZMJbsgolm4@@<^_-Vb@1vg9Oo0PTRw$"""
    r"""P;5@u6XbXcakGX|Hbpr=m`Dy!B6)b-A!hCy50X)@v!e!>?$&*s?F$mx{oHDamsw0iD;OvVK5c|_SGrlFGBMe*CEGF0C^NB32yyRllyR=u6|Tu;"""
    r"""KY);Akulh5&UCl<ErqGZ9!%@|T4wvkK;wg#WeRN`jrRj4&M>@wdb(NqBWp)ena!8M4I&@q=zP?qM?_T6ksmAQeP!hupF08midCu8Yxv1Otm|IN"""
    r"""AOB>26uZ9bA3we&wJW#QPDbs?db+0eC(PiBg^Vbnn<<F7sL8Ht>VNz=sg+3=lFO4R@HhT`zov03S3OJZ7FHTebT;-c3cckgp||#>(3|D(zLv$q"""
    r"""ktbQa^$W6i?JHTl5GLM7m^fRQ81C@?rYxSeIJ|#Zy>0(%HZFnUZH-{&?JeZ*7@F4qA%$3<2Xy{>VCaRLkG$xIzgUMg`7Z16S4af-Q^SA3NgM_~"""
    r"""amHr-8*>*s>MXDZxQzj3D9Jz<iaZRxW>P73QuNo*X&_r|7k{nlHBCx+_{>xh&V_7z&nf|-fz>EvltR0%yR4SFaaX=FSYXzM7bn$kB-;V;1qNbj"""
    r"""Y?Iz$&X4b)Bn@8fbhK|C7V0s?J}^v085sST_#XCUS_?vS)cOp5ePAu<damiPUmn`!p#cx)QO4YWN8du`9$q?U%_yEn#qSUlBj!kSJ)<?c#nYk%"""
    r""";MW|UBluUCHTWLQqw06qYpl73>%gz;dKmNWxH4Fn5jp0FWZw$EQS(UBaYe|L9))N8E57Q=wp5w$8O;&wk?ijs#q)@zSIn$@<{Ii6bH4d{u6gv~"""
    r"""oMCFaOs=!S!s_FRgAk3)<~qI_X8?-dD_VDv6Ds`v;4ySewFTML+(tE&dsJ@*GOK62#35B|?dWqwhYq`?hqPdciD?{&oy;HFf<M$^Af!Gu?|vdY"""
    r"""4zG%hVC6dex5pQPlysiX@4@U70e|QW$A5!`ecPKMxhi0oo&WB=TM6^Mvq7L_7xalRDO>~Y30BgH46)pi@-XCw@DGhVP7QbsLIX`UG3RJv#)zRi"""
    r"""9M`HQW_<0^tD;_7V@7$HP=>;J(G&t}Moo1Z;Hed%XxJ0(abb5dEkFqe&rvh$3o_H`=E5n@EnrL3pc7lICCYG{c-3K)#C%ItyL3r|ZC=vU)&olz"""
    r"""bxd_UZeml0y_uQi>iHXCmB!B~bBKQhzFmCJ<Mo>0?96>!7@RZ-Cy(<ocrwDEVlski$(`YJ&cYRu+O|*z-jFuBw4~k_>Jy&m6fp^2#s5zW7(HR^"""
    r"""yS93~KIkHt9*BUP)>@`=yjiz^e3QtyV3~pks1Wl23r`B*2x95+92#cs*8J*8J@u`Iu1<BAJ&7(Nzt!ClGKS#_{-;B$At!MeFaB63o<I2=l=rb9"""
    r"""s&ch}_E9lm@l_H8m(^5~K+%8BU^>QfX{hPsa{x|B7gWuiE>WbZkVDUcGY;;+)_4QgHi<#7I5UYNmR@uHCdYH*nxr1n5`%;fIBP%k5!z2ygBqOu"""
    r"""iWuslTCUueNct?frD^U3J*V>sKU}QB-4_8Lza;flm#~ttAI|thFhwaUC3Tj=70f%0ZCxg-KwcGNi|5gW56=RzApB{z02QIHCXET}VD(KP#!eSd"""
    r"""BprCjlXVXkKjhZ|@;X3%`~ayJ-lrZEQhBnTrdjz%te%QQnss6zMy(ElW&KysP<8HyOJj?&5(qOOi%lXL5bEp{&f(^!BC0IO!o#ADl`;Xau;(`+"""
    r"""YO_#)Qy{a+1U@Z64obRNE5)q9Da5PP34!YdO^fd2dI0sc&R^^N$JaRybhZA$+RaX&_>U^xIyr$Unq*)B&dJCzTTd|?s9WWN4fWp^T10uNuN77o"""
    r"""pVX);6m+xrYevqFMf(~SmAI_YG}1`xNPw9Up{^S_5Z%eOAlg4-M*@OfNc{oMubah0E^y7I9kJER5_(^LaN;VN5@p51qD6cm0r8^W8?M3YuYl&?"""
    r"""EM*aPGLH;vsPneH_t)<7+FgElcfnMh%!c;ITD@D+4}L5t_WH0Yd$Ux5h>B4=8rVc>r&y@2I;|a5rx{{{1fpM-QB^DIPAxsvoj#0zhUd@zkmXy^"""
    r"""UV!HzYYuN2G^9n-PnXZ1wolC0KJnToet4fi`N;kREhYr8bheysZx}R4Hi*X8H7R#|s>!X`VvWK(M>{)5`FiI#7MohUU#z=zLx6l(|A<`z|7s~k"""
    r"""1Pgf-bQv?T-pG&FIHR?GQJ>r?_!t<yIIdA2BP_fw=FMn9jJus~WyDHFor24(LYQK#9zIF}H;bLiyrzfctNe5Krv2KRUVGDz`!HyglEyhKEFYk1"""
    r"""Rq;fb7*hu={xiULORStrZJJd3W@5Cv0he;@T2Mv17pJ}`eMnObxIkvIJJA|y69PZyv6OnpG=tT+4+gg{zSGxDFYI_yEp|b$*Lpu(XFr_BlNx6i"""
    r"""%;Rq5prG=eTfgw6KKwIcF7H<HklcIQQsjK_{E=VL{Cqg9e5W<{gc3#EG!WYL!04lI1ioYq;W*Yx4vZIP?)F}bA~<$dT&ecj>evruQFW5y0pZ_+"""
    r"""7*^lYYSug06IB-Pg`bYS`(l5{Qm&+ia`$~;Y}mI7K8vbvoV;p}hsS#kA_+jtti5%oCu<s$q`h5e+hwiHS;w&gd+@NX3G(r^2fy~<-;j+yUS2(3"""
    r"""UOQgip~%2w{AyP_7N9S&m#w>%Q#9i5KqSCod%E&oMWGj$vI|&K7KvX3xN7<|P@7xd-TjR~Gc)asC9GR+QceI&Yt1N$p}0sKgQ&OM%7Qy^dpdYB"""
    r"""zzvPRh^Kl~y@SQAi4PFd<I@*<7~RhLMz&r(+%ND~>pr;jb0CcMjhk2P@wk@mr+<e33lSCdJ;D<7R=u=wJPUf;T0n2rg=To;%@Xt$YU6_5?oR0K"""
    r"""k5jIH`02Ily>`9dkUjfxzpb8qE#IwQ@Y@hS*E5x2Y690M>uD-~{%6$rMzTkQ&)+RE=7D!>MYF|a5%EbMs1jA;__EYVuShHya|`dfdXy$qKZIAe"""
    r"""fVFenn+0$O<^pS5ItJutZ^Q`eGmOQtB3pbTCcVCq!2o0f0Geb;MG{e3)lYua&#xWkwZr_lU*)`)P&Kp=`LTEn>d*n;II)i18c&loH)iPoFIw5v"""
    r"""L--#=&r*Yjhb~Z;JrKI!W}$bcn|}O_6g2vMj@W4~D{=IKTrE79b+-g{Ue5#>AO9Kn9W=46*4)mfy$2MJ-i31PQL>h?7H0MO2kuNCU-+Zf&h%S$"""
    r"""ru@~;6bL{FWRdIXn>*9=&Xm4uXIk`}v@_MGohir8G*5U?g1U#6fS~0lGSznWtuJ<_e+V|}AGEuGgLApgQC-zwGo{k9NtF+*d({H45cat?X4-0x"""
    r"""Oj#CJB3@PJpoMlE<hG0!YgeAI9E{dwvAV%4Y4gq3c1?g6HtV$q{*%2kblETAwNgMLQ-CDlyuczA04ui-+?YX<rYi*nvlHC`n?!oM#XAe{Fz=-1"""
    r"""flcaTYUC;mg~fh2^^b)mI%O{NG?kQA?S%>L^5*Nl7GnFS?ZjJFL4iqgwy5}op<Pw-MalVm?7;KkRdU~5+dCO7lId1K<5y(=@tvqA;2VX2-SvxI"""
    r"""mg&J3Dt)lP)w)^_Y-;zOXbx^9HDi)QqZ9U2R#T>!C8ypg`aaiAnrbHxj~Ki#I0@Et?PRlC_fb2^>6^8aVgy~y*wHznRl7Z^DVm7b6cz<FHf6rm"""
    r"""S&M^P^_6w%E6eqj?)u73^_S}_kOQRlTDG7b#)0(}iSFTEo9ip>N~L~$q3QlVd+)(5$B{LO{S|5DCA5@2v*f+^UfPvbBml~Luhr_etHRu@>IV=5"""
    r"""@S_<H`<xl}MZfpDtFqEu6F1^@9{jG)gI0E}WV%+;qgFyli25I0D>?KI2F|sTsH}|8GDL+WY9+(9lCf(g)3uVZYbD*ak`c9%)?6zYyH+x_J+-!L"""
    r"""CCjyvBWfjwDk~RxP-Gf1o3dCdDJ5zpa9&X>K}kThlBo`5kH@vZ$M58v$!1grtQuA!Q(E%mBgO|0R#M6+BdOJv#j8r@1nqRJnxlCZKdCj&3$|sq"""
    r"""*bRZ;!D8&mpNLK~SF#WFWf1vu9HH=lZVX-HPw0I5{)I(+?Xo{%mz`_xvc<dX+`DY?E?f34oA)l;Kgm24@3M36vSaVE-MehsyR48l{{ElPgZ2G|"""
    r"""P`tV*y^rK|v&0A^?SZgF($(n^g;j+yUg>6$CT4)kC=8Kq?X^jB23q@OJzeTeZKSSve26f*YU)y&!b8NfLEoslML37hzQ1*jG5??;mFY}ks%N)j"""
    r"""Ww+8EvGzxB_oEeBs~t#EEcz+=3JDNE)qKTYXdw<SM3Cvi!fP4L^t$KulaoSZ_nDY4IDM7wq@3l#cG^NfW^-&ri;$jdOh82h1SUknaZ0<Gfm+)&"""
    r"""xhLysSik%2X29CH60-6upo`AB;m*3@pb@KBVPxB#b;s_kYsNy&-C1XBD)Fb)@2In`@6Nie&N^J7I_uWePuFf%bk?cAyKayNuN$3px|3^Azkkiu"""
    r"""ub8Xi-48uOs>q}qon%Bc8dR1;V1U+fA-_{}lCc(4m4;L&*)i2gMwb8Oci2gG9wzQ2Lx+4GW_Zr#dUpR<?>EbxWZZcd6N2g_<8_nRpgnbxegFP9"""
    r"""TUBj)Xr!yg8iFW-lr}It0X~(|MwP-8wVkronfk}b(^x`&lJCH&meNL5mKMIB6WuDUMMR#Z;IiC)U!}BB162;fA}VdH9@s_1)KJ<e;ol*pL!}M4"""
    r""";BwEG@Re|Qth7;ts%#sJ*_?A=tSzODRzhh5-e~FcA+5CGtM-^(kMF~4{eI2*9b43@S=6e8s1<dgKnJq6sMWBjRokLg#iCYui&`y9hRiK$)h%kZ"""
    r"""`!Y!WrGO(_)v9b&D|7$iudER=t!kCGs#UeBRo|*s)2ddRk*8*>TGg#;)vRhYwyIUOs#V#lR%5GLb*oy{xcla-_LyB$?c;B@Q(VeWqs%8uG~>IE"""
    r"""bc`p9{b6PIV3gg1F?SEf*gY6y_h9r36TI%02%~cJU@&C9^<aGe!)q;m#ajG*^i94`zu9b;CL;^5J?1kxd1xI0qBsIW0i`|nLV|(8bG_`jp7vZ%"""
    r"""G1vPMbG=<NeB3RQqwQWQ&H8J2@@uYt#a#bA^!~jszumrGc0XTnKi{$Y`G))X+Ma`T_wz;fUfTV9?hMAO`}wB(`TFkXYwqXEyPq%be!kW3miqaM"""
    r"""`}xZ5=ga#n$@?rB`z-1EEb03!Y5Oc$>uz~{?Xx63pC#|>YkhsqSpx6L{c8#s7)r<wIxN-)Aq4fWAvx>*wXXiPns)!%aR1ua{cFShYe)32p<tOs"""
    r"""cN_g{yK4<>hud=h8vVDSK;Hdp%l&I>_pi;3gPt1)-8K%o?-Q-<6K&(5w-g;MpJ;XCp!@TQ)_%K4ue9h%JA^S|)<m^ecyE})?oAUl3*RBv5TiIe"""
    r"""xF&`otz5=zqG4q{wvay5J!y>07NbD-q<O!HYHDWQn|YY6pxDTNr;4$A(j3=84Aq%@<Wta-wsF_J>>UXAf$VRp(UW#K<^#UQRq3vtG>wO`-0n#`"""
    r"""AFlR?lGc+oP51Bp2`90n_P7U)=iP{eu@^$|eShsEUz3Y`^<e$xJy`F@ZyH~^uPO&15<Z6es``k&s%`OHcRp#|ErBGFnL4_gnblYItyP5g^R;rn"""
    r"""Dw^C1WNqzL+V?6QpPrvz?*AtJs&<00`-r}+Qt^ImDtSv799zj|*TG>iMBwRAEX&PmG8y@Xb<$Z=K)IheOF)iJ1M`rTg_c}cSUTY_L5v*g%9P+$"""
    r"""bp=}BE(P-SC_#BPRa;bDfmYj_%eGuM$2pu-)z!wuYd#md@8TMQV>90l>BxXdUG8tcTO0x+m7lU=RL<p~V6QBcu%4{b!uKjT_Rn8r*3{UsZjt6x"""
    r"""okFH2JfH%oYf2=!m@F4;=oU=KOeB%XR_Z;VnPtIxrOOz49L(Y^<qsIP@XAkj#dmPs{&(Ln1CBkrwk!sc)HmyCa(#avSxLi;(1T$%aa&M^d3PWG"""
    r"""w#UES$N!QI*{UJAKUq%~fQkVS%%{4V5f_=ojRH3pNlES;V^EHsEc%STQkUNQ5pv_P?G&;rb2JO~<wH^rNP2U<?JvRBhCDwA)8+e_9G939(d8x)"""
    r"""=XMsXbsb7<&NPS+(X}>H`&A85PyPy6ZB1Tw=Y8NrAS<xhfrTI^D=?_sS;B$5a|0$3xN5K5LEUn4<2R*lk&@EKEYo99T>#AQ)n6^OpXAG`{W>!G"""
    r"""J}BCg_4H(}VgQ1dGPA=N@YzG*V<gL(Yu7J(*KgkSn|J+68tPX48K?2Q$HNJgh{z%ZkG_V|^ZH`$^=1Eg;ek{s|ItDrf_wdpy*_!bKUY&DdIf8$"""
    r"""F1_k=c=`ddj|ZzMbQWVMxKITCKspy%Bsd~c0G;v>3$-q*)N3=pw(#;~Jq_x|*L44NraPU-TDBXxC`I9}iDdrT75uf-T*W(i^Vc51UyEd}fY@zE"""
    r"""XTr9Mqp1d46RPaT=C7UNuO;n_1nA1<ubt^;=`;jl2&W;hGN-uiJm2|Ft~vC>YhnJ$g-I<l)xVRxfO3QvfY0HnKf(=Q9lc~9rxXyHeZ$D*3y|Yg"""
    r"""<>W)Y0OL1P(8w16<XgS~l6LR~Y6@QfmRtZNATCSZ06j`4F60gH4rYDlJK2x_Lwao?zs?o{VR@GaO;{Zk3xz!hB>{E6TP&W86v^EYN!y-+D2RzG"""
    r"""C3lgiQgU}i$%MmtSxW9=gHm!=DeP-L<kxoaC$|HVeyKQ!mYJIsc`g?R*Lt#onl*yL@tLG*+d*O7shhG>sp)PxC@ecDY)?tm59PJAf1RaGt{PQE"""
    r"""X(<cSgDbYiBA2zCqj6pI*IU~4wY2}_(q`&z<Km(!8g+kU;8qTURnhZQc2)Fkb|&&ZpJaf>XBPWaLD>kMQtsBRD*B<l7WS`nW{+rg?k@TE8qLmV"""
    r"""?$~8vEx1)()Y&e5bLxv;+rb2JaS@mnXGM=9@KOP)j~qo{SSqO0bhlIl9?EF@Du3P0q`x+kKkX;HC``Ya!t}#<ZEC+#E@Kqer{Srx;(fHJcmpSb"""
    r"""8cl7k6f1|Zga=W@+vs4bwyNTdlAMJ{n=0NtD%FKm?8O>#FhRJ_pvLBiLLU1JQj3Z=Hl8IxF;~2oYUu1(V_{KUY{%Ygu}wsU0rIM>c(?5P(6*VB"""
    r"""TT#XP5O=J{17SWM_>e$&jm@x)Cu;^+Lo1BU@XLa(u6Xwg-`1Wg-XG>`)BK7g=&RoSTi3fktk-7zYh{JdR-z3AZ6M23{<5%6mbM%=`cBVr{Zs_1"""
    r"""+nOt!2#JWJ(S#|7Z>`mQI9}V-SLA@|-jeEPJfr;SmNa%~m&@I<XLRgsFGq3z8|y(IP};=~^Jlqi;jlt2lnSc&5Onko<kKOU&hJHOqw}j84|7C6"""
    r"""nHP#zNTEU_dfqIRt5<I~i`^`=`eC=3T`*v|X@@#l+SuC!!32Nq<<=6I9$G~5v~qaUry9s*DVh*{+BG*&o5yzfi!W*%%v{u`x7ekT3rG%OH!5W)"""
    r""")Fnd#AU1=cE~eAAI++^L=yX}_;G}`YCW*p(#Ag*o6S$ePEb?dU+2oz(&Ee0`(d;b>dY9EiF;t%VoIbpNE%3k01x|rd@vx2=OsiuC$Kg!j-_0YI"""
    r"""|2&=-_=nd5|IN$9`&?)9*0#DT0@)V4Ffad}o)`GX*8=}bUEqJI2$By!yf&T}KIIp}r+iGW4e>8@L$v5i-ZC+bOwP@$04$Dx7*iA*$ay7QfGIXC"""
    r"""#>zaIC^n96(v1=n8$cf)&Dz-XuG~an{#5W4APFvt4MN%%|H>2_Ynf0Z1;vJmFxZ@b>>M21JgPHyB-8-KMvIhr>n5a}#fkQA(ha7iMX@oX-HY`+"""
    r"""P;9ig`)K{}m|d$Qzqa1rdg~o)(|1hMcZ^Nn(M{hmHhsr1ea8y=4v=GzzN2sYj%E6e7W5q>nZDzysHIKcF-+ePg7RpkVWR?)(@IybWcrS>={uU~"""
    r"""JNl;Y7^d$So4%u)zM}+v2R3lhceG94(M;b_H+{zu^c^Faz9a6w`Kmo;*EBA#P5v)5Z}p9-=a2QZq5bCdw{K%V{75uXL$v@`?S(jFA)?92?OA6W"""
    r"""gEpm1R@Czsa4Y9a;dddMq1L0>ZdQ>D0=xp8%vh^xAp<B9J<?rsk(<pD<7z&vnT(Dxyp}02&4^CTk#3e)ExF^eZ!^9EPaSNXkXWczYUXyMyJX+w"""
    r"""y80&9?v{MAo`&ky@!aR`beg2_$+DX6G>b+P^xa|so5em0uXt%8piDpHh>H%C4UnV?6|<%;LSKX}<g#)e=6@}jNMl|xF+rKH3jMO&u?`*(Z1(l="""
    r"""uHP%Yw4?CP*aRow$~k9HvgAW9-kHH=<AvIyi*sp*#zVn*$HB(~!8MY$^kSVYn`<^dSx;j-{<za{txW-`)B-47O#wNaT4+195K01brxyB7Ets^V"""
    r"""_DC(jV<j|WMrwf;QVV^j7HTmC<k%FDJGD^L&5EjXGX><>6p+glkk6@wkMp%)zIMU<1?K=3-NW{~UE1K?$Q*94`anj*j@<++P~)pzL(I=@*)_!S"""
    r"""+LoQf)55v{c%##CrAs*NargCC-&E4pZcQPu)bg$~=5e=FaU@^JEjT?$nlSzx7H?I+0N1Bu<QB>3MNtDK3chy1FviW&Ck(jc+iF~7w30aC#YRpK"""
    r"""5BN)>-PZ5roUI#1RRfDqcclVwtDDs}-0B{^efL_Pzy9)E`KH_Gdf`nIE!}h#ym;#~AmHQoujTnWSe|R#c(hznEU`TC2wYOE0Y{>BU!Lz@%k$S?"""
    r"""p2v2{54+@RyX4a@dEYL1woAUYOFp(sp6!y4?UFCM<ZHX+%P#rYE_t&{er%Wg*e-cXH|r8qp-aBDOMciTKi;_HA70zWD;W3<gMp8)?d(_I&cq4X"""
    r"""Ev?2%6zQ2X9n{i<Xx_Ct)aX#FLxoPYx}xrO6hvIBo2uSXh$01%B5QSRD^jNvwYsE!HHz=4RtFCUj|i<8N|2fWks_p;mPPF(!bB&hRY`}x)v8E?"""
    r"""k6K*`LPu5Y#AEAPU21L}sZpx~ajR-|?Az~R<W#NBSM4#oChiZfjq`V~alY92|H^FqKcv?d{p)+2d0e%Ku`3Wy);(YTLw;>XzlSPFxvC&#*FK)C"""
    r"""r>A-mrX!bLcwu!d3mvxos-KjYsXz}{0}(Wq<M0SStq#_6YcPr;E|4hu5zS}P|K3E?&KW*u1%Dt5MMj19^z|OBE`t@67Mfg8vSjuCk&Tpr1$4At"""
    r"""1&5$nSYSH{>zPz@ES?E_df`)x1#~(!2H`^#?U7hbc*aeiDUlvbUbx1`GU_rPQW@y}NUHjoBb}@sTmuiR4VJUnj9pltB7Y@73Y-_XAKs>KoT7KT"""
    r"""O)*7$MoZy6=)D!*=OB`(`58O$L;Gc)I7VQrKkg#%da|BoV1GT|>-pAk;UC6EJ@hB*Y4pY~yndk#r@VwUMCq(6FVQ3@E;VTm;BsDqUE$S;0IS8V"""
    r""">@Mz|m*~z*^qrUJ&P&vtm&ndbjGdPlJ1>#b&05<DV_t&%u+g&0yoB!L8oBwJcej0o>``=!PK)tBybs0ya3qU#JRScdWPwG0i19yyu`UteuK2&L"""
    r"""2>6CVKe~Miv|vrqg*g6)`wIC|dNIXS14sQJVcwSG|1+Rs{ErNR6wGl4&?MKLT+ey^vMWUR`0mh<%5SUfI~R)wb>0=~7Q<3gz*0l;jY<Iub(@rO"""
    r"""DA24>Hyf6kqs9g|%gS$4uvCN%3UztD!qv?imRbc%jgVJ*^$c|xqJ}%hP`9^eD7SV2#h2UG6+oz40+t#8)rL%@LftYW)XjpWwj=Jo`Kmo;*E2d^"""
    r"""Yw>mln6e<V*^dEJDh?^xCybC1Ay^HKXNHtq8`;SZMg&KWkP>0%&?<FENs{P8R8{mRR>ZM~V~`Xwk??sLP-6Wnpu{?WAG%fqlnyN^7pZ{++yeuN"""
    r"""J`x6$1=mBl$rS-5gVxTxvI0tWL{F<HDxd_UQvqeweKF{)$!g0SAB~vj(;0DG%w?)_U2DCcQ~PF>as3e-qf_6wede$D_T9Yy-MUDu8xhwSWb*rE"""
    r"""8bo5ASB!gDh?f=cc$*or49o@5P96*z1wp;6HgDf~QIhl7igO)bwxp`8_!BTpu%3W|d|z0b;{SG#N{H=H46%);YrDSnyQgm@(GY=@V2e1v^kHP^"""
    r"""Ik^vg=_8ZZgkZ~>{k8lx`lkFYzlcK(MT>QPAxcpwE<+hS#uk<am)0?)|6JQ<Mc1P6=AB}EktD$QmLB5^^wMQvd{HO$*FeC#NdS|N5MXVEor7O7"""
    r"""<9OKl7NCX){hfGf=gx9jPtWhezA;>&o*yiTpCa?_8wC0ko7K4AydGe2mVr5OZjW5|+j_eFAf~S&yuf(^C2h@<d~lvn4#qdHZ&{j3NMP}kTe^&="""
    r"""+rMt@<I}B`;X8X^V?FQe(c{h@hjhU`NpNePCAcTd61*ngPrM$>w?(Q7Vp)T|p7Zehzvtn3Q<#Ux5#PXYnqROqS*^{{QoLvqLU-VrgasioShxN<"""
    r"""@tc**SFn)QgGRcK5=^Zmk-nnTT#=`=vVX-KNG<t8T2QR9)-KiZhAnq4z4Ak0;cN6eyac2`bSc+Wj%)Xt_HOX1g|+~>-WD_T!}mU#e*y-$%aWGC"""
    r"""@lGwNhksJIKZSK|xHVnhp1ZOlQ(pkB`p`Ssb8)Va7e;=-vK?cDhlCRjuU)%5k|<5obLe4I;|;neK(NDC>C$6~_V|@WnGH;F9g~ZIeIA6IFK}VA"""
    r"""9@muaeb4c`urN89tQ&T~=y=W*`UyCUV3DIwmw>;TdgbT9()b2U8&eC7k{QoayAr}3tP?1cXb<ZWh4b}TTCR$e>im3I<NWQK)#I?#Br-H_^bR^g"""
    r"""Do#rN&FL(O3GOjWm312J^em-k4;OCnMIQhQ-V40F%7hfKJos8)2rdc!oN($#XNyGVG}Q)Kw3ijVX3DF;LcKY(SM*nuOX26xLcVQ;+6yq~Le~pi"""
    r"""j|;$o2znxaF%rSPl=Gs<b;NNxiZ1vV$>Vfzvl)EV7s5L4`#>=#^KUpnh;cbiaN!?jyyHk82gen@tp*w%H9XqdJx+7#LHR<Uhf!iwVd0LCG&}}t"""
    r"""9a7in$>RiOFz(nSm}>q+{MFn~hZaewvc?G^0yO&C(l{+18t3;kjT0~7ygXmZUbEl5-%b+aFzI*GXaoj1ZH&LggUe2%o}<kabtf!<8iQ(6u1P88"""
    r""")*^*p)o+7Jh87Kdkqm7R%<gkH@@rX4LMKi{8H16C-r=?!uUOfG{(PaKk3|OzIlOv_`bHLtSzS4}I#_6lpvuX)whk^5@N9QM*5GeZbG)&qrjSr^"""
    r"""KoUlj%LoLU+BQ@_q~ncLy>j43)A(SM=OrSGE~|3$3ZB@i-=Bhc@U^#ir%EMA<3L@Z92jYh7Cyi5StAUA=f!<l8cLH-P){_T^%-j1P6tdi#vX9A"""
    r"""5%nM>D2Ieqq_~N4Lt`AoAa&v#pvCdV&oV{^Av*sI>p%Gu$!v!2Xv-<dn{`A2=JcT9Z)2}G=U<6?EEIWCo8#bHut1`kxSiG!?`1jhl{9T+ym_Z~"""
    r"""6I2@zh8~xZt}pHPFU|Ze7)P`GrM>`<wEAb)Wn7nbUhQYT5>qUU_{vl$rEDjbs-DtE>avJ!(Ba=zzrpL6euqa?4-rP9ET|7CsYth{DkeJ|oiTsY"""
    r"""EoU|Gpz*3tgoVkA9Eqsvu;5W)W4^du7kzng89``PIMHOW9;q3u;FGWV3Rs7B3ttAdFI*T}{ur3k8VXr-Lj;o45i(9J`wf30Eey=DhiZ86&d)ht"""
    r"""_ruMY<@lAe8BAL$=VzVbTVHpJ9_!zJ_qYDq-x2CY_>{l%dQ@cetESwNb%ZCw9hsiYA;%QUuy*rwUzR7qUpqgwv2uo!9t~uQD{ZZCrJJPT;2<5z"""
    r"""KV8|zh<Kx<D=PcD_7;vEtBFLis4R%7zit*Kn&frRs`dckRz;(he!_MzS)StEx7p+Ubs72wj*={N23o-JGSGXO*q12_cQL%52ZJ_-Og}{*x2#sX"""
    r"""f7)4(7N<@2PkXO7>-;j7z+xnjp3pT_^!3StZ*7Xrzx$%CJ9lja7g_uFIpdJD8WKK5QIpc1<Yb5OP%Op-eORi~;q+-tp)g7)+Laq`H<8$}XyJ4z"""
    r"""m0@djvm}0z!<ks))~8lOT^4iP$f<zgLpj2l<r~PsLFf!7xJ)07v0ElV2*E1KgrDacI?>Oe?D{tr%Q@5mGr%l6_`Mc&CPF{?t}hEeRoQYJQUDdN"""
    r"""Vxx*z)8MIwUewl#-L&W66J{lqhahx}0R-y8aJiKg-_fZ#2&-|^03@i1{S|$h+5YL#>?(qZ1m93u@8$!==jy>?TA)sUXcwGv7x0?noklmZhZNu{"""
    r"""biy-QX_aw?Z+b=;g^&g^`jyV-nyIr2K0X$Jn{vVW&1$Mpd(}&KRF3I;%Q^lYevv<slk@L6C+CqdIg!IHtUEKCn?UinblxH<{8;3%e9$FDSD`Qm"""
    r"""Od#-h1dy&Ke*{mjqGPBs35WBIl+H;E1o+h8BFO$7d~ro$SC_&<q_zYgFz5o*>iucf*u}V0sf2LIs&zVks#f#Ht4i>!f-h<P)}p^kOc0#WZJ;=^"""
    r"""xfyU1TnB?I8YGaaULXZRT*v4$B=@jRbSdXW%{e?2w1{`j1i6q!k=r7MqK@WZirwqy_EMR|9mqIfe&dy&154qcB>OUJ8&e}X!<m{|N`gAztC={_"""
    r"""#c(`J+ycGjseDz^V#k+gvf<SUU0CFUS1WHN4+Ir1tv^^<Ob2$LD(5!_J>oN7=WFJU%Xa{!P+AGsfvrZ@!>Rc9?oLU}ZPn#Er#GBhMm~Ta!F5tN"""
    r"""D_>=DU1qW>$2&vG)2P|NpGi_Ko@y`do`~ofSJOD6dS<GoQWUb#N{>ijGdlymgKC6&oslc1>)hotW{Q#mQ`F%6A8JSMgcX8+xe7*sVc_~j4GKFo"""
    r"""zmY>e&OyUPoukRW9*gCGX$4VTHh*z3j)YspII<%FHCQ|18Nq}e(t#KkgJIR2zR@1DY_x~#qVO;@_-q94L=<M8j%+s1O5SF6YGaT&Y0FNs6HBSJ"""
    r""";k4q?$=_QPZh>YY;6(*FvWKYC626PMS3&Ruugi4c=eO7S&eua2d!tt-8gSN8cytxt72D3I{B2v!o2ZIm=ck?VBvnzmuYC#m&aIoR@#m4~@8RtH"""
    r"""`{2MeW}YzR!da5h-$+&RFaG{pRyjqv3H$E@Ss~o4D6u%JyGS_rZ-PHZ92(FmuST6xr&2(9j_}Bww1}>B*wUj*@~Z^ef|dO{+(+n79D^UjQV_27"""
    r"""AGrMRxYF}n$FC8JG{Wg%3ckcgLw*)thEjq~4ikceq9)>ET`7`cxQgEWtL2cFsNFZ-!BF6La`PWC#g922SNad)O6h#VIqBjf<}6IslIR4!ac8jy"""
    r"""I(WV)*&$)$l7w>5H|jkkyTpj=6@R|v55sv<B<&gBi9OMta_{?@|3f=8sN^@;63BFc(d-<Ceg=mzjH==@^?JiHf$t_*sbonQE)rkX`62xNcUwdi"""
    r"""tAcwJj0bAo=g#tAN&-{jLGa-qPHS;nk(HIm#^T~3pPYnz`1E1QwZw~(usol-9?xS>q?YWCHaYz&e_U30Aph{b<f#NX&N6>)yIG2I{*nFLDDmuP"""
    r"""qWMO2X$wiC^QZiibfb-4T;y4i3fvbUuZyed&)gkNc_v(acUm3Xmhk4dDe`a@Gs&1U;0mbpt`XUwth^8bmE0veGsW$luY{GL;V*#I97y)0!v11D"""
    r"""5^0vs%j7Pb^c_RxPSQNXF@y^ounDrgAd*$hZ|TUxtG){sPGb~ri+1azIgQ#@Hb9^<e_iMfMv6Qqv3chr=YG<m$2H4IRsQIB=lkLlxWwBW48rNr"""
    r"""+QA5Jt8@9yMDLhJKT=2>sL-^dSXlZ?6vQt}&%9hoM~9um=V_H1cn)WmB}M=`u<n=}K#r&$I-*T`0*4)Y2hu4Fj9}rY#&j8U#sGfcI|wS~;bn%5"""
    r"""AJQN_iQ4e|b54Us3YJWAC7n^jb0;#1Y>dL(!P*}+_;RvdbvD2vM>#xcap^PHw|KfL*Vh=VXuOnjQ<SP!mZB{J_n(w1&olBPoDJUI9ouh9qkL2D"""
    r"""Vs=ZOKS2h(tg=aQiWgSdis^;L6jix8qQjzmVWR(7Ja1VD=ig?vomE)`&z5D5hD_IL?HQ<iFYdqaZg~F*GrsXvJJV$~1;St`lF&^Sj21p?tB1oX"""
    r""")L8H;ZY5gyJS4<b&>-@-vWgaS!ta3YW(MUIV}AsVIcs8e#u#mQPUKJKMA~!0+2vkb#_D8j9(?5!qJ<123ac$2?u~)hjZ?BRohK`~90KRHu}Coe"""
    r"""{1E&2iSjwOEB}MdnWRF^yLF8PhPBgF&%ca9_Xy6rb5Aqftip_KAMIwHe@Z2c;o2mu?yj9qmMAzbID`4>kzee1VYZ8BVy^M&`1{l1ecZ&Mnx0P9"""
    r"""?!k&^erMLxaFo+_lwE3|NQE91cDKSu<V2Q&A&3RwaL@YC><#XD3O7&TZl51ZJ(Iy|FwL)bz_EnwwJNJpwV(^NnVP%fXz|f;_==4g+a;TRw&i~M"""
    r"""wA(vadMMV%Y5uOpbZD~$#Fa{j7^vEWayo~O13I2IfWqjuJL8Q9tQ{z+DL{~24QSr9SUfsS5LH)f!R9{$QC-nrRILR7cC;3jn9v$QJ%Y;@0wcH<"""
    r"""y5uc0Pg@a84SJh{uZl_e4%ViW?Xk-rdUYg=eHAAK>ZvvQ!;k~TjBC0(%pD}7W~7NQ0C>nA62>cqk4sS)3(UCN9P=9-WQfaZPmaU+POg6VnZZiZ"""
    r"""t8i$DTb5m<77|B1t&be1HAa<vFr87lz8y&@Uk@MQUHb>=FmdTjoh`tVC{8;H&-gmT)T2}eRuB_~0$Ut}I+R1Hn%vZ`kejM}Q<byKX@?YJsan;U"""
    r"""OAYZJ#;>n~aIDMl1TI%TdfleoiZI)E%iuh6V_L_1+70=5z@I2&eMb^ae?nDUGb8!Q<=&;QQ|0r+(men=uz0_XW%+h+2LWrF4&u{O%tAv911O7k"""
    r"""^R{<$&tQN|N64umw}w~m=0!UtV&hg+Gt4GsD?Edet>oS!TyZ1hvUya>dER=QFc;@=TulopE@ZcrYIQk`on-Qk4ppY`s=wl<;chdXFO@Z`gP+q}"""
    r""">mT&2{avvF+`wHptFa+ga~t}dBy_A&IDj7VH7&nG=D)Q2s-R;e4$CD5RQ{U|X^tsN+CY6ZC(iM-Un%$2y^j+SP+f!N#2Htn#8U`!l$kbrsqciL"""
    r"""r=K!gc+ttpSo_R}SE0L?d_j%hQ<XcJqSQlT-LdczBP4d7vO#t#>~oW6UcFAG+vgE^c73a=)5O(1`IJayU-3ws_Pt4<;~WmgBd)`9mMKnYkvNa&"""
    r"""W3Grk2<+_i9=pi?km{;;bP+8--)f*Rp4Y+8sV#b9VPOu@v*))r9=N<7KE8i+2bYJ)#DuoZ)6w!}Rif+;0hE|Rh`9T*G$sDAEAxS;qyrrhls~K8"""
    r"""EPX1i>MfU%^?5srtP7d<uquueku|%lgjpwa0h9AgEk5Q9TqBM=2Sz!i{Tf%w9iG?vkMHaPT=>3R{K^3uAM|6{f~Et$NkdET$ywp=X*mCh>*ET0"""
    r"""D;1&C5+Aay^M|ZNcvE*O*QtkXW$PyXllRM{!-+^zdYy<2>xyDsl5t)4buZ`b@x%Tp;OYyinwW!KIWy2u68ze|D|W0*(qT5nZK9E{dn3T1gqW=i"""
    r"""(Euz)x6IM7<|;<fYPX8jfF7_S%~GBDY5;^^fm|rKm0OF_3Qrzn;?ndxAo7GO*A<1ZC9$ZqrI>rjg5%_ZJ$@Ubh3uHn0+Zu}%&`6nd$cGJoNuW4"""
    r"""LZ4)<@8d8hY#-u;_1IDEMQA&`s)WpKa9f&b|1`=%e1u08tMr-hs0XuZ2kwut9yC~Uk!&LeW->%#{gkdcHlnJ;`bf@hN5sthEiLA`hWApwLr0vx"""
    r"""Jpo>a>Knv&iRfQ}022>ta!^&Kiggs2PB%hVrHBuy8077^A=B5?Ex<XisnzLy0s{|gG`T;C-6OV!TvMx@(i-R1U1q@K)L6X?U!sL=b0v3m61I@W"""
    r"""PU)-XmhY@^=BQeEPS-`?4+d)Cp3qH!JL2Pjh3qri{8edU!X2A_v)hd7z+gve6vW`Iu>MdlN4T*z!Gpa=vj8Itr0@hWB;KI1jx1jfs8^O4&#h0{"""
    r"""tMhUmn6*qV>tRn?Xcc_0s6E-A$I6tl0wN)HZv_I22U3#iBGws1FfFhsY)utDq@&U?n4wovP5B%wYDFN18NxGXO#$9A>Q|!ih$i4!R5F@83Gtv{"""
    r"""P3(`HDys>}y$(hCS^;F9)S3XlF>*zk+T0Hoq1D3BazDd#0R+;$-^GcM&ZyjV4@9@{%H?Up%Q^fiU@FR5%swSg55^g+qqgA7<yz5qDKCOkov@#w"""
    r"""5HZuCM){aK&WdXepYOa2uKa&ySK+!*^UNWxjmus4dTg{WtN_Bd-MfT(C|$o99ac!hcNJWQijQ^o5HO8W)X#$37yQB&5=BQO{kl)De|BFeZ~}$p"""
    r"""Ng@UqG_rXo6X2eFwy|E5?iiPPWMk^drfp!nnpv=Q!Gp)Ed~sNW9sp;nQwNdU>H-8vJv%A0f(@fGN5_jpV}>pgpjLd3^th9de8??!F&#8P5=ifS"""
    r"""bSKv@tEtL?%}cehCf|zL9<3q*VB0%?3%(DYqk5g1P79n{HAm|HvV^&2gM5w+mmM7VYo;n##~XT$ip)QEG29-prFB3=fCyMs5G7UUjR#C@USI);"""
    r"""8LRY`FTL2REQDod5&@M6%n7#aXe&|zqh#}==io;NJ`jyl0G^1xU~0x=@9FY0SbdHre;xunD}$#2HC4u>Zf283Pm`;cr}PwB$?W8ZqGDxIc`w9j"""
    r"""3zd1ka>V}m+teM#62lVxeq)TDnd`-lPRO>=qRDX8&&=f#9Vn=taxNc^LHXGzL;Kq}Csts+N%)`)AfFmBtc1suoqx~cW(hXL-hvzrQ`w?EjD+}^"""
    r"""0I2v|c+daB?vH$X<zqKP!us4dDnCo4?6zu(pI(-(Y_xi_w5$D#+lzeuWJS<@-Yq%SQB{`pxe-T2{Ia@rYX7AzQHxck)zF6VF+_J2YiXe0fk;DP"""
    r"""=Ro!#XPF*oSh}u>;^elnF!{*RpfEqhT++OL>T&FKG`)_R3f)al=xH5Qt+QB1ju2D$lpxKYTuUngf>i<#F-$n0tNm9*{g`+7`&c#0tESn#(yFPS"""
    r"""teU|(58-NTMZ}1C3^}s@@^vy5oj&yX)85Cn^|_~2^0-;8H2?i&c@FLjH7q^Te`OaPzx=8C?SFMA8Oqo~0A1G6ltISErg}V2IC?mSFNlbT4t9;w"""
    r"""IfjDXtx|8vTS^Vo2#b2~y^&Va5rJcC9d1Lttk30zi?D2nG62G_Q)g$Lkq6<m^WOfo>lqlV3HBk^)VX5jS3d(4+xsS{nY*2g_*J1@Hpcm1-z)gb"""
    r"""pPIcxw40?*_%}fR)42o19@-;)M~lvKGZ2r~RIJtIEn&7aAz&(#oNX$Ws%}CmZTcs~=u2omsr!kqWg2_%+0oe@k<5|#EUpYK^tYK>%B_csbnQS0"""
    r"""9WG1v`)^)&Dknl%k!<DdRps%etE!<2!Yp|Y-x6U7U+J6lmcFol{;f;48=;qURJu9Ua@sm7WSgN=)$GY=KigzY?)?A|!D8YJx1Rli?zZFji#NI{"""
    r"""Lw><P)|L57TuHaysZ~o-4b>7v_$*``t|TC6lwYtuyTff1&P;E2xR$)bG0T{;{elsvge^8@au;OnkbxSnhhzC~U*~8O*`~-1DS1NziWHtHKC7s!"""
    r"""FYkIAJS0`d)PMe^6AmlXK83dq%;`ax9ljIu&sRaeHaQguiyp*SpFPiAg+!*^swk>VGG}}ge*!8i{!HHazw=|W2zL%Ij%8GMJY~`uDaPzQaH;2E"""
    r"""`=CRHt@(kpHWWkTkoK;3&f9$urjCz$sHDdL6=iS;(maHfz^Kz~#Y!8oTV??rAKhzAjYuY*f&+Z~?j~ypFnnpUrXQKC|L*O$a2Lx`H=C#5_|o)i"""
    r"""4$9On1xo=Lzip{08?TLJH(Eu_QdJIgQt6qCfDtI17`8g1u(eb+>W)PE=cnr8<_j>Oa6;2?_hi^BKcTTW-8Yo=-@7f+O5|0RTbjh~rUKOwooqSw"""
    r"""w-j}TB{zXoyev7a=0bB}b`iTC!2N{zt9R5D2V!$liUU3Ah!+x4hkfJxRaJp!z-ZRl*#K4-8B}OM&Oluo%k?_e5b@w!6j3r&GW30oq4-j5c}7wR"""
    r"""%bV~(M$7y+n|uI~7|l1YX1W^b%&7uKXNi~37~oP6Ntfo%DYb7N-rzcKWpZPZe(A^pOpZOkunM=v;dhWOh1aCbwAAKdiAyI`v8g!Fgw;Sv14CPs"""
    r"""4Ax3T3XIzxAtS@>90YH!>=^(T!E=H$<=@|K4FFS`ch#*j#f{N~MyU^`T*gzkv#kh1{)3z7Ot_%L0cN#XOE0WAfaVO~qlwm^<7R1ExUG(PxNOz{"""
    r"""1^dK3YfoT0YEb4YtC^M^bZ!h-DZ1C}9?YBN{3(tqG9k2gBhDQW3SK_wf4CP{V`V0J8#zCCGfL!5OfZ<q&#o{oPOq$14@TNLi4OkOt}?$9rXcFg"""
    r"""{}Hm`gC~!B`A5<>BJyd<zyb8cE`!ioV?E#yZm9L>b8YS!R$G%c#kg9w;2Bd|OiRGwSB3x31F7~2jZ`B9eLMD7RNWmQu)nRar8ufz>dhol1eG}E"""
    r"""f7bS*k8$1kf4s-KyKX=nzjA<#ThHIuGeG4|+-sY&VT~KNQDeYB!8l)F47Ju4hjoVY`k&k$@?hV7II7p<X0DJw$(to(Zbpul9YgeMvE1(LKfUTo"""
    r"""M?^C5lHDg4ffLo_p1R}u1+kgJyL*onLQc48e$QXu^~GQsg5Mrc?sB(An|9JK>ybIfD;<r?jNIGb_!}1<wzmMprj3G48yVX-9`--G^<2gkahdVs"""
    r"""6{&91S8_A_fverDeLesARr(t_qQOH<0`lAaUfH4Ib~ZP$s**61ANV(SF#TYfuwc&7<R*z4(ak!4%)k0CZqWP6bP?g*j3#OHh`Og6!&h*cFqNa5"""
    r"""`R-DAx}Zy0NtWpva3$IbbEf;B(OkeSpQV(d%Dth_Lyypw)v%Ox72dF!k_lNOd`cTZz{Gb-bEcO^7aCnsHohG`p-L};Uu9G{a<KhMXmD<!!DOMq"""
    r"""?gC>sCLXVq4~OrM?MvW*0h#D@#~qUKB*NqQr+-5`tHuK1`{(7de4+$2oMbwu55cfcqiL5HNp&V^#2O}%ILG**x{4qx?3ZJIhAIl@V>kk{%LjC9"""
    r""";@Od62VLUh78nl^4|%xiVT2c}ENkur%+N}ns>=JF;&;<@lO6#Y#f3+Zqph8^GU%g-kuC2>jDUid<(87~uPuliFQOxBIsvOt(#-7h1Ply{H2tzq"""
    r"""h8`Y^(mP9Q3Z+?IC!s1lG>+gaH!9!mHd%971mgu0)$etk?^aj0F#z#x`n^U@6m~okl+-=7fEnyv;F4yQNhNfApKLCQGoSEO%#tiW+t81$1tX9h"""
    r"""oZH5PL2}<$F*vIjsH1mqpz^^AtT&c$n!{BDtjzJwU(H8wky9W~{|4>}ir*^af95IcZ))zbNkL!4HhZkD(~*qT)wH_6VNCa*NG_yn>xgsmX!f2}"""
    r"""1(bkobIs2;e8do7^3cM>Qya$;^D%k&LV0=!?w3PL6c^6YgEq;QB1K>Iz`K}()Kps~-<kt4Db(iNp4W#xVOtUX90D%<(KIlYp*Ua6x9b&xfQ+Bk"""
    r"""HmJ7s$cT=Jjw><aYGlQBm$<r(BI=rE#jnDzbK((nCuCK2VAjIjc(Npi3QH3k+tOv3(z^2&;KGr>C<l*9W8%VX8bV-ob?uVYOWnIoU#Fr)s3!9v"""
    r"""^RcD-V>|rV$b`t{qhv0bor$jFS99b)-sWlj1VuY6E~`vG=IN|4Pn9ZGUIv*b&C|V9v*l(X-zr)i<YMTuZ&bGHS?+XiF&o)Afg0yUC)qd_D==+K"""
    r"""AU6?nFy3O>tPOLn>sH9-8=x~GkqbY#nL9#Dg(F#uo4l%V(v7W%m|nMqGX(ev*w~F31IxIDhO8+S{G#`PdJV&Tj^kz!D0+yRjYNfRLe)Gfo=@&X"""
    r"""CXY)9P{SIAofg%HQ!y>6<hRweV1_v-h49+dyH?{m@JW}|47&O+uL{>e2T=ve!zR*SSs0xqzy*+J%q#=D_vqc{+5^wHa<!^kkU)*bt9|HEi#-_c"""
    r"""p_g>U!Uqn7{Szw|-n7#$R2zS0rOjmob~Zqm?NmAr3RRoA5A@gvc-*^X9;=<vQ5I~4q^aHCtr{uzBcronO(9mha(6`#H+W7a)ilq%);=|=dvmbC"""
    r"""ePQ@V4`lDwhVucj%)yNT-`mC7+eLZWE(T8kWPTgRTYGx<<`C~-b|;}0`8S8@d)nR{j^fQh*{1*MR@_YPOeSRg5cspJRkk#r(=8VN)K=Paa3z4U"""
    r"""h7RG-)Fs+N1a9Setvt{Od~Z5lTN`$RU;$d!1aQm6r*tv(kHU?658-FM4F$aLG2lwGL0LZ2e|>ce7PiFy=x3ZiL?8bCo{N<AvUIHdH{bY~<JjH2"""
    r"""wjS)UWKQ5APxMe6_RvWTE;Lv`E)jHw*6YQudDJgl-$R)(enTC`A<uRvboIsXM*iEYPbV@XB=+jTMw{waKZ2UYzqqMqx3B^GX?fLsS9t!r`w)KN"""
    r"""Q}x^b{U)8LhlB1T$jK^`ZG)$~r`6B|gJXA}R>v2omGCic+k*Qj0rZ2}!m&AeQ}NnopolCe6M`wE&4E%*>i)3%yZ2{ge6VV}HpMI$oq9Hl`%z%2"""
    r"""lR{Ny6TJv^fdd7*4gVes7{5K}Mi+xAVXaMNvf5;l4X>3a@@msPvunR<9H+-`?Bz)(9H7O%>_iLo?eyF+o;aochc~`nEdBN~F8yEn8EK5Q1-88f"""
    r"""7H@%NZ-M2LEpT`XY_SD$O#a7Pz&0#y-<R@ph+)OgZ5OxZ?dq=RAB$fRkdKa9z6BJyL_py^T9Yc9PI2$mDzdHNn2MLem}<obqLYf;ij(>uZplDQ"""
    r"""l|LU)<Z$X%K!d9pQdxjFB7$1)jBmtOVod(0H$iN@2eCjKDv0f$1hMu3k@0;S#15yPS1{sCZ-TLrIcqiVRucvmIoEohJZ(>&;mNbuP^gFzW69SZ"""
    r"""TVrD)M^SBYR9g&&<5a1|u85-A>8Q5usJ1%R<Y8Zi4|~P1{gW7WI)**&F|1vA%ZG`f;L{jZN8<l{Td8k?r@4ct@+X|8Y>#cyW$LLrxP$Xgm+7lq"""
    r"""B|i;%gO_PzzB@w3Mt#ULeM?NZy{o#tt7PwL8q@zJ@9GwMRnu>rf78DddTDt7mrXcv+qf7av$nO=3AAG4T7Pom(yTTO5?`4Z<SbN8swS7{M$FV9"""
    r"""z+)j%vP8dhT(Ak&Pt@<AZKtVxU;T*)ky&IfoBnlbn`E=$u{Z4ILv@U&1N(n{qEIjh<g`%l03coMY{%PvyWKYntqyZqv*TIq223rQkW#;e^qtDo"""
    r"""=qjk{?y4aIA_&|j^#WLluPwUi5D}wGG4H2~N5FcC+_hy6OE<8HJGW3F(8bQ~zGAh}^WTjLm1)c_iH5qmI6d$fa4e;(y<a@v#GtAMLI1`oOij4H"""
    r"""k)vA<QyeGd8m<%3yYSgb!djtRs?jc~_#M`*l2blpcp(66Ci5<#3l*Lk`voN_g%cmZ1%${PSpp^CY2*|g(M35zKWa{Z|LsOD3HSsT>!N`!fG)n6"""
    r"""PL}CRl+(%)NSDjdx>&J5Sbh`)pro5+KXY$8wZvzzOuMb@`!;V3rlIn)RA1!5uly{fpqO?S-5aK^Sxg_={~yAb{O?yNmD=qHDe6<jp4t_ib<2rH"""
    r"""XUW#yB2YO8^{moP+56*V39Q2Rijqz5lCg;5Y?$IG&1vl*I_M7Ic{Rq_f)QyGy`Y9;cdIu6516rtk{|n~bawwAH<k?ZtQjfRw({BzM?gxaQ84C)"""
    r"""E$t%e!6;*{Au!b1%gQ3Ookl@{Jihn;+(@3$qsL%fK4uM-GtB0Ch+^A#p>o`~B#}<S>mw2(5WtA&NhIyb#79b@EMgt+Qwxc&E5I=l5?SA4s%?v("""
    r"""!N$s?MgI?fe@f_sH}rqq0xxsP!vzu*fp5_PS?ard8W(*X7^|5tvu+g;I(?423hP04kM#e(N>nCELMp`^PMv@yx%H9HA*n$Yt%eM7<<RWrrgCl("""
    r"""-uQXMKjfO=4=@Liy&_L?%#g8XNYPB-aRq!JyLkmiP15X3<mS`!qod)u5%Uc#T@Uekuzj07*|;ic`-NZe#0d5OY*m+*EtKbs6SL>6c+;u3;RoN-"""
    r"""&C(Cq2hLh9QT^M}SpThyd1|g0>+Ovy8>_@T`a$Ww!5FH1>a5WZd4RI3hAyl4?D8-WDv!<ctzA30ki@@bXH(5gj_Px}dZw!-ie`YOitE6*S{IoC"""
    r"""x!9H}x>Va_AxHVhDNY;H9u^U=bJQ5aBPx=+;P|MJBR+X|R84Bxfshs89v}qR8$q}Z`@5H5HkmmWry3*aI25^Y7CQTw)g%>#@HwB%m=FIia}h#o"""
    r"""Ko5fXoEQRPTegLt@^Ak3^=x<fySw_%gs&{*c8(mBSQu@*s)Am{wWy!r&XgZtoAE%MFv8l%8fNq6r~yEfgKmq@y9y1d&lYZ%)*<d#JtJ=Ia8CR@"""
    r"""OSufA07~%1p$}}D9M*FL{Y*nZJeA2w$zPU#MmkX(aXWKO%nAL8Y8O*HO0}q~9lx!4&0<;CXJ>Kkj8M%`Z#^ahfepK!rKMC-gb(Gm&i}t#yRv#S"""
    r"""g6l`DUheIs>#pANV#ikRl43=y24(^Wjb>%20|KPOrITXLGV$q8Whv%xwgMN-Zg!L%RC|U8Je3VsX1irIX`(Ym2v@Qmvgu8geyLxSBOGbW0Lp!i"""
    r"""D3Fw{z##gdPrB^%UAnVK^PT+EzAk5zpg(WP?PfJH)Uuw(Nk|7;kaPeJOSHM;$JcjWR9e(pI-IdT6hn2>p{i|K=qmE0LW(-1HFA@{6xP7dbM4V@"""
    r"""Q8)ho*&-Jb{RhEXt6I#(pq7PWSH`CqS)Yl$Z&TDdO-zpPUr_!AAB(u(Yj9kFYXF2jd}jLXL(0A6C7eQ3c>W43i^Myrl(X~yhdyv6fAT|EdSYnE"""
    r"""6##Ax@g2gi#Sv`v8`A;TWHe>qDskKaIb8f#I)m{!c`N&zPvu6vg@)V}=n9;8M<z7|(=>_G)Bc8E#6yIcR+(&}n6AXfl8D*V)6auP(57@Vh%q44"""
    r"""bXy`tBlQFx8y>Tkd0;y8MQb)q+vA>Su{bv|NOp??Cv&+1E!^o8Ew{|`xB{J54r(9@Bou)?IyYyw(+{`R%Mqw?wR9pcOD#h+-K;{A4q7<0fJhie"""
    r"""WXGxwtL&CLALE;hj;V-p1fRE?O3?PXAKb;I#mDX^ftZdQ&_xI|q3uvc=p=DQC~egkw0jTviXy75P45tMP?Hq~y4cKHd{)~?T(YYoH9;|(cn8rS"""
    r"""D!@gV>ZW<A&(e5dV;7aI>Hp~CTF%ba)Ljca!Tz4I?0s)?t6>*|w+|NjmAr4zO6i^uYs%wN1WBD!MR5po%c8tqDwy%L)p%#Av$9E7qo{$OtTn2+"""
    r"""HgV9Foc%le_N5Nz^K-68cF~6M;A_LF{L9jzq2N0#k=c>k?Xsi<(aX(BHw3&In1pM-8OLtWwKe0IT9;8>wjQ=NCGAC2x}vQrko5}7E?uqjX2;!o"""
    r"""5>>}kXS|)KZB-T6?mm{_v|2Nt_*ne-i*Blrz^geW0;}Pe5MGF`X!V|;1j<k=yMSwONkD#^gA|bDvMU55O1y(!aFGU(x!};N94}bS)J8P`b)A80"""
    r"""Hi-xJL6i`{0^T-HXmgcR=^Ifq75+u#{zKB7Aqpoof$NBOx1BPLY=As;0IVQ?%1z`<J-DA9JW8iqSHw&NCyPaV-590Tvyj)~Yelt@%-MppB0r|%"""
    r"""1?f(H+e7UBaA&d4;nRek08F4Jr)I0!@Kn-i@lO(nCDEo5i8nQ)Qz)$F;#5+Lzyue$^f-8VLV2jIMClADAlc=jBa@YTFa!i;j7CAGCba!xZVfNo"""
    r"""t-D3%&cPnDZ0^MN&XWweV<M+T?0SfG4M{(3XkAc3(uEu;ILtYrt;rx(O3(`|5q#ToCmFeTjRjr_sf40q004ScHu&w=I#@RekRHr@P-0=_Sguf5"""
    r"""(40JFr$Rw9v~Y93S>yiUpt(YW(7A?d+#@U;ZR5!9KpTQDsvPKci^t+^Ka?FiXuvNn=0hXJp8cmRqSrh^RY>%;<c?HNNF|#Ye5(-8b(j8JZ(BSz"""
    r"""2ij=*D_o~O2UkwQcHIjK@YsgCntrOZJ6dtk0z4nsGD6xXi(jql#>|{^Sk@QyDMe`gP`@TNoFoQo`cE_H7N-%KxtVJMtBEv|=Tlp1ts2~i(HjyB"""
    r"""0!>Ix{(Q6d$R+UA<3oKv=I1xPBZV9$9TTBf$qojWo$3hH=oVPb`cOjgk;ile!!#WsaRF6P(zhd+_*lDbR%j4zX^C!|o0L>=mT*mY^>bbV^Roj~"""
    r"""!XflUO3-rzkHwJIfSw|m#*zr?MWw?g8j<J0U+>EEwGFmIW}1NCV-xqd@84j%sTL!T*){!v+s5Jsz<mW<j`C++J|#RBLLG~0&-^!!1<YQGFvG`?"""
    r"""J4(xr<x=|@SVFpDbvL9{u}R`cXLAUKfZ`C;iLRDiWV7oUTa~a$gb1rj#8NDnF1{MI4!sYlJQpnk>XL{&rix0YvW>YLL$AaTH#aq!T5W<PxVl%T"""
    r"""84D>lH|h>&Q_B{$VU<!UnMuu=9!ofEfT@;{B5Oqo74DU?rY8rDfi5k<MM)x<T|3};$4Rl=K*pXz0=81TWACxuU5M|mWGgj_+$3X(H&{w9re>1b"""
    r"""PI}jE$;UpT`w-B8wRZ0hbtAhzw#BEm_)v0$>MM_WxB6x-Ru$v$hY|>Q+nV2BNsQ);hhY-<av7gvdB1<qhi@iY=bwFi9Sy(Jqk;HXQ5rLH4c(&4"""
    r"""vH)J`H%l}PYW5gG&_RO0W>5?hDMxWarTZO(P^2{y)R9z`htSTd_UmeJT|JssXbt_V83ftAjVHcZX=z&q!mprJC5<R6(}PjEKQoE)y4Bl6{(%a6"""
    r"""#GPQGaJECEXd6>)C}0@AV!7{;L2EfmUZmn?<-Ac3>M)%jkCa0Wt3?#6x~P!>3bB+%fPp^*2GwLjf_n)h3{r3<=+Tr&5MB?tqAArNe6MCWu7ueQ"""
    r"""T^k&N6<1l@9||W`F%2n<tD_vHo~PcSD1qEoQ|j<lu!vH2tic_Zr3<ocC5f@bF0Mqpeuv*)EauYtHK6%YI;_*|M6mLzF&Vd|pO$tRjXi|;*<}rJ"""
    r"""5rQ{xTly(lelN=&Q&4XZKBb>r*0o`NUoMYZa=v6QbMt26iZ-nzh~DHS)fKF_z>qa@4J&*k&;K&}z}DEMFEHEo4#b~B0zg-!Obt&VCuHcuJ79*a"""
    r"""3Q8^_%6ibE)TUU|uxoay<;urkcRQhx`&oh-4EHdG6CD!DGm^&gm+5AmLvamKy;QZi7?z=0TnsCCh8g2fkFh(0l-<2HA_ZQ=hP?~-d3y+?<x8Tp"""
    r"""GY+cA;;XsM)tQ2g)KsQr-Ypf?x>y;Emjgp0rPjM+TO#A~@K{OUaarC<-b?iZEAhaJ9lRo1Tjt_MwnzcS9!zfH6#UEsTYg}Tl#rSAoH4}ZBKihc"""
    r"""By2je(;0;Y=)x$m3&Cja@N9JHVy!_(7@x{2-l{IA==*lL1I?~u3pI6?1mzu}`}VSw9w=AGBR`7iu0!Zt;SqQkD8Z)m)>6Y5rvumlNMK1HwZFjt"""
    r"""QEe!zhrO6MlIJAWueH|e7ADjW9!0q$mV+wWf^SxUGS<xsc!rx&NDY?^1UV#iuTo9pzv<4_NIhk1)TslU*icoa%iS_y1MiKS1O`WJJn18-*R?5y"""
    r"""5(M2hQ$LruTUh=vGJ7}EqT^Mf<LsvK-ocjX5wKQF@dN2rtI@fTLQ*_s`L;Sbc}?r>K%9Hx%;d7|3=LY!tZnQ3;q_;?{6!B|<99My_RPVbk^`i9"""
    r"""?3y`HH^TPgH7R}h$l~?D#Ob8Dei$3pmrWYlj%mVaLb*yRU*HBhhX7y0-Eztx(q7dJH`|-6iJ#FT!g;_62VI&LC2oXMLicvv_i?SW>{Fy=m-Hxw"""
    r"""x2?hAE0ueejM0{hxl_Hy3^>BlUjk}-Sx<Yj!rEqSDRHT(r(~GbQFZmH`Mo0a#ZE>2gXz=GiUp<kL$KLpxh^L2uxR~}B2t~Qc=C+yFQ%uWOJS)i"""
    r"""E{fJ+0V^wcP3^fyioLgc7sj!hBR(c?$G$ERxC%-vU>qwdguzX{YUHXAvj)#$NZ>vD%J%r(;>NM#yR|$e6t@AE-<?obbjO3#ab9y2ShliwCZm9b"""
    r"""Dt9QV2cF_XfpONS(sJ`>-!W-?EG>R4etHY`zJE{Zvc?T2X5HL#?YLQ*b-j4j^%AoVQf!)Q<Yx%WbB#d7urTYCiVB%tB4={+=TB7+kdqWsFS3%b"""
    r"""mc&QO-LkCpxLItyn{5~ivHIQO4<RDI4OLR9-|W7K!ig|Pcd$ePWnfz{C5A3``fDh*eU0RY-(n=)LzVqHHopqilt!{=QyQX2fZ+1N8asqc1VUj9"""
    r"""N<#H+RwiK4;PH$VpqiP2uq_$j3X8y=p;w8w@|`SDN@A6zxVWy!lI29jf`@c7`S(KzdvU&SWVx1CQnv$MsVhtiuJQz)j%+bZ%V#;gf|%j(!;uA#"""
    r"""ALE5Kmu=kU{>S~q{-S2&$xvWYaTT@M)S7d6*t1zfwS|XWRW3fl!|w91`}VNg_OQFCPk=hNhu!UA_w8YKd)TXmUwz32P~@<hphg}x!yWUg+rw`5"""
    r"""u-o>qn?39r9yY;(kg`cRJZ$8dy17LpseRbPrvB|BD90{#%W|mGcCm+C?8@Jnu2|8<uECI2DI_;pvvb8TDZ7El*)H~|cCo90&PbQp#Wt;;AI~)r"""
    r"""f4Dkb<~wn0&v(L(OIDQgnhm2Vu%8B$s3J+~3Cdnnx3v{Renbe;k}(Aew*db`5x}BXgP&Qb6;)ioW)=RN`x2Z+`r!~wSM$H=dc&>R2lImpJ_ldj"""
    r"""$~#<HR0V<bGRol$6M2ZH8T@wut+Q)8?+#c}lhfZ*V<Mg1DLjDPH54$B(ZH~=6c>*5Mf6F%>um+D7UTXt{T>*}A)KNOK+f`#qX3n5odzu|fV<{O"""
    r"""VT~)7@;?7Q?vw(Tx>H!X7kKyrwza#Zalkx&y3_LexKk2Dh_|fA(`8<Ibl=r#B7jY{s366kA`^47R;bz^f_0!5;TBlDufLBG!3i_f#7OERc{_84"""
    r"""^yg%4>AYXZ+rY*x<^`63IG~^bRuEbiCN9i+2SVR!1w{J>yysS81U=>w6Iw+A$4jI>2>_)<1mZe$GGT1hqH_o#a&CABh2b$bOR#QGIP1K!m94qA"""
    r"""&J{`W5{V-M9@oWqqwj(u9^b)LsL+Y)n35elly*eFh3NKiM^z`yJPuRZa?JXh_0WDNPrvR}0Mw%(k{G3J;jYddBF)$#fCHP&EdZDGboc#ta`%vA"""
    r"""oxy%OnZ8c;Rd5tSv>o3(Bxwb2m#6*V-{E{Np4T(pSwt=YO{>Nkv`LCe@7O#Gu!yJ~@$IXqxp`8O3Y-tVGI-TV#qA}|Ec|wrK*bV-j?HxPdHg$g"""
    r"""N^F&z{v29OzcbCO(p0UO7IUyft-77`JG>6|8uEIsCyWf)nSf#3<wuNHKVq{IC1VHAcishuc~BCzo7MS*kTtk02?HFp+^kBvgJFMBmPo;m)ovDB"""
    r"""OG#YMx-l7Hw-kL-ecrQzKHJSVnJ?{&Z_vKL5^CFdJcKm2+|LTql!qEoYh(*+bOYcqIA2Ip2}8BnqqCjxYb%acnKGo5LKAa*9Znfy??;M|jLq63"""
    r""";Lze7T!%at6D%kVs(nFOL(mQ&YY1SivWC1P^ASH~4d1WdO#A{wcq>j(wn0W*V!yP^@Jq4U<jcK1osQq|^3ez3qXd@Rs1?q1&v(ntW_xqIeD@n("""
    r"""K8f+=LADfUCn~}6AV>I(sI%LH?3dT`Wa-vZ4i6H2^!G{j{cm`i1QhG$N(y)2yv)mzV}O!dOvdV;mLuJ)rziLRtA#htkM3~^U_sSXfTigHDE(nP"""
    r"""Quy?xzL_W=zTxZkQ`*Z0uBjJQnm5Z!uFmH#`}hrC##30&zwFqng$01G<__|Mo=>rA9@~kg#Sfuh%(2jHx-RO6Z@4HncZ?|Fg=^PumY(^eJUtlx"""
    r"""bdJlokIIMivq~csHczzustm(em+^CmCnZJ!-5!vH)+nB2)s=Cxf)1eFEL|P>@V6x*VTmk_EwVKJgvb(yF#lQTejrq=J5<aL6^~Cs#qmj~ICiKw"""
    r"""KM56!L&f|_s93)cD&`$3)=xsk!=d7gP!UkJ9|;x5C!u2Bp<;EYxOS+x94a24go^Vsp<;HZSU(9B>+=dJFEN#$MNH+L5SZG)=FZs7ou^AXk5$6)"""
    r"""pml#3_4P1*riZ~6K{-WvJEApCRKz8hWk2tD^Dx@$Vf;)F0}^kZ@oW1zDXf;Z*LrNPbvt$d>fEdqq5<|=`?J^jp}!v5&$XS+8Ru<R>RD-+=2QmH"""
    r"""TX@(<s8RF0#R;nOwki>e;MeEv;biUVao%F1B(P!Lf=YcW6R~6g=yBebsq+@!q4V~<Kc24Ok<Y<V#CI?;QuLJJyyY|#H#Pi5oVWFe^R`DKw#0dR"""
    r"""$O8Yf&Ra%==$kD$&fB%(yu}^iyhRC5=dHH(cOJ!Sf{xb&{kbOS*gMGBIpdLTmb1q@%UpJrx$Z1;t<Tws5A!ZJpNGK4nR`wmESnn-$<B}HiLlx|"""
    r"""ngQr?0~)R0W8;jOcRKMs`n|Q=DO4E;LD>aI|FEuE(pYV^noCd`&-_gfnyFo6@PH+y>L0Ur0ubPQq%~S5MjAniM2`T@=v>XSi;?rolXkwDwBzlh"""
    r"""wMG?#6G5diZjbY<?RnNjbU&imyd2gGXQSnh%#@z?Olh7eF^AvGJrc*L=A(0{Yg6mvTW9n2z>dFEi6m4%cFHV;vjod2iMlg>V>?>o&6@h|FL!is"""
    r"""sCjgbUA->b*9WEBw(MxG{5(3}|K*NO-|4KrGhFCZ|5C-f?K=09<%)Oxk&5?+_kX#g`1N(t&!y0QtWNsj!!Id{C7hzKX73EZ{6~U)-mJB&BTrZO"""
    r"""@kyOjK((!PkVA)uFyBM`!0trGLBOs@y*dfjzFyH;C{5D!inucixe3^$bj_($it|)gX2nv08bfas1%83(2!Jy6Oj}zwdRwIhu!U|BeQj7Q5t_t8"""
    r"""ut<N)HAp`^Nsmb%2o}0M$g1sA@{v=Nt$339D5g}8x!ujb$U0l42d~Q3px`$io^`)zP_QS3PB-dee058rTXGCE%Wmvl-2O_7HbzWJzDnKr5dUr^"""
    r"""*<>=uHi@RYxst?>Y8ODFi;c}2YQE~@@H-=kZdtr$M69FB0myX80Z=7Ftt3NOcRb@M<))s-XF0}uGF2~KEp+innClP~8X9Rtj@C?=2JGLE#ueNv"""
    r"""6JW~YpvA_`>RVw$2oSTmgraB?jsVI9mi?P*@@0!Vy&|%QV7k@d=f+?|IJ1>y77<!#7)9ryXu*IlfX{<)i389NO+?S5J;gqzn{?SG2F(gdW|DLn"""
    r"""D+%~-HsiIV%W_DU0T)}uSM6qEfML~L4y*45ge0aIOP8TFX&CD+=`yzM1$k?6s0gxC^#5AAEQNGgvvgVA(q+ZcWi^C<EM^9}07;iod=cRwbM(yh"""
    r"""6DJuzqjVXHGJLGqzQmBGM0(f1X9?-DV(BvSpaQ<?-1kF=g{8|9rOVKzB#(Vcx~y2btQ?XqYnCpXB5svpnGR4(m-zu5+kXT6xCe`9NSAd>m$fZj"""
    r""")+}AN>5Z`=9BOC^>9S(!vJ}*~^a%M#EL|q5+>KtqBbRhp3h6TZ7u_TxNTmyv++#*=LAR0ZCbM&z%EHa61r64{$?Ri(P0-f_{lz9|UO{J>x3VL!"""
    r"""mztJ%#5b#kP|DK;Ew2gsnxMbf1Z^ZVWNv9Quhu<jQH>m;4}m|V9<{ai+;q3}DP(jVp))pb{GA``Ya+iU@-H@#$#Zvvi~(UoWFuo=?IHbj@|Xy!"""
    r"""Xn{NO^R<gKLBv#iW!awAnC!t5qy4B#sA}S`V7<ojXr!PUBA&@+zeb2Hsv&@btGH@r4I%(o?AJHbF_4poA;rQTQ~^FpHh7mJ@>7I1`Yw7mQ}Q8$"""
    r"""G%f_h!ii7%E(HSmR<3wVBSbHXg0k+yLwK#&_FA#875mGrSggI2qLM-eK|GAh65k-ZHPsKuL<{r!rQEDL=itZwnzXM;`^))DB$8I{Xpmf*jTRC&"""
    r"""LNaEli9)$Q;Jaw8*lXEtibhr>wR5~PhbReF>QSvG1zX~)h-G0xEK9$`>o9(BW_9sae<H1>`<Wv|n&#A%%^BJ$d<P^DnyOiv415*mcb50ZlGqHQ"""
    r"""z|nPOLz+WLt<=c2>366vYX)Ro*<P4qi!EX(v@nTT&!$-wgLPA$vFv<fF8UqP0CO;?bYDa1Ue#TXdnOY{C4oVW#S2DPlMzNq8djt1SvA=ho}QHM"""
    r"""kF9h+ym;4Myo(Js?1t9jU0%FXZIqdu*~uCQ(m0OAORno~(ls;gOI8of%KDwzq=-zdMW*@|sEmm7Th>9QRaa0xSA9~Zas!K*qEqASp_j8lhY{5f"""
    r"""I2!(#WF6#{G{Sx^B(sV|BIzQmRP*XKF&|;C(Jn)FN5T^8yRwJbtN56)iknw)iB*i9kgNE}TNX>|Hhk48UdgL?ZOQv7$$MNNs=wgQ63l|TZs8D!"""
    r"""6%xa%*7Rb<X0*Xev3WATDTV?ijK`Grvp?~gxbvmW{*~J7=Po3Pl4U29eKqy!t3eW7Jv6Ot<(d-8HAjoS8k*{>5rt1zW!`-?HMzw`hFiy)`f3Oj"""
    r"""I9kYRLASS6_tjwb@g49RsUF=_&8fu#u-JE6HW@SeYA~B0X8a!PtBISurpS89qW?5mbl@$6Ck#8cbGR*1WTYlE70phd9nVBzACK4Q|J2bhDF}XH"""
    r"""d3?|F&}qrh?p6)<p{LRR?lt;9b@U<M>g?Ojs<oX}BL%F<dm|4=>SC>ye7Br^V{4aMQ2KNB?fchL`pG-gS*>=U3YdYy(>`vN166WwOAjzbcv|Pp"""
    r"""dJ0tEe@3c2Gz06+(nm*17UU>eh_tvk;l^mUWH3B!J+0CY-|%hlM<f+8gSm0l*oJetTi&kUeA&lu_%bwpYWBkN%x}AFLV2F$GhrB85o6KH&C-Xg"""
    r"""$Uhgt#BVF$hi@70BOZA^;sG*<+Lj(U8p-r~Y%b$Z*Sw7T1OFl2^pO{7r!1b0MMd#!0o}LK(~^=KD7n<v+aQLhu=%j`DwR*GggTmh|K?71@^B;C"""
    r"""0VF^<NHhg6DM?8Fmz2YJ$24$K5hJT@Nyf5J^QVOR&k(SZ^hrvbB10+qP7B(h^GR_lspgk*mF&|3G+~<9j#Sqn7hXds3N9j%9P;!K>X8z8gd)ar"""
    r"""$hG3HuB~K+4A2|7aKgm~-RE42zbF$0!4J8fQGTh-KdH@|B*}`wW#@^NSg#~aOeBkNV*L>BbfK=J2)>j?FU<*diktEsoLf67#>D!ueL-YStS6b6"""
    r"""TE`~i+<JGDB=vx@y9swDz3xo9^_r%2JO^{@*kznsM=R$cOrCS=%b9eXyrQwlvT!yix6V>6a_en5x89w{7uJipb$pI;>s|NZQM@KvxyjWJ>)vz0"""
    r"""H*@bX%VS0Inzu6f3MuROmBc^ck)3aGC)T`1Ybna4pRFUiDT&CZ&tsjtP%@3$%&{i*fmQf9tVuzHuqKJD%Ab!rbF4`y)Sx*)IoCI9vMCbv7cn2a"""
    r"""AO3bW^L9Yl*JCB)2m~nVdmq&L8q_y~iUOC<)Ed44_9qYJda|m3vTp{py$1EopkjNq+kT92+jBTC<lB*>lEY;oOSCt(yJfeX{C#cnlU+{B5B)Xx"""
    r"""Z?}mfP6lJSsDAGAh+-LV&{mvBaKfqxaN|5mI(_Osk6il2IqO32;qz#X9b?TnkBShyq*m6@HQ|3DU+G%!QG6byIFGvDnQ<N!3Q!(gZ$6Juk#!lz"""
    r"""=MgCP?E%GkB&)F=e3%?e=TVCD2$V@Wk3ca$#E;|isOdgDiq}LNuZi|{qKzH)jUD#QakCuu^&R&09rpEkv!0@WxpgWE#r%@n#MJ+V=<~A9pGsLm"""
    r"""YCNTd22Wi#>--^pt7HpZ7CBV<h|5|RJpPCE)1G#59W_(tktDQKNml@b*W*xSktMYHZPOrEXA&f=n+VGn5!)b#>hOEg#$dM?(jj}2JU?zqejLNy"""
    r"""S`z0?)(ZIIboq3;Atb4xl8N$MHi~3@X$tMpKK5vr%{WSta;pWLb<xhe$00`Z%zr}=i-i&};gESN2Q4=&D+2VpWo-bqVp23o0gS{G;4LBOK$Mh%"""
    r"""xW`4Er3x)J$mO<5=2zOTpm&$-7-y(hO~r4PW~8XpvfJk)bid~ZBAuIdI(O`J?whUXyFbuy{VD%!+%5ZOZ-(ppKhSVdquHL<mKPzxTzT@hFbl);"""
    r"""8gD|%kin7X)wk!Bo;|Pkf22h_#y;w<1FqdHA9d}BqYl`5A8_MlJsou)E+|fm8sFJ^C#!>4Pc2|f;tq);K5~{sh71DeWOm-(&RZW6B!7&kB|lEr"""
    r"""h6zw=lWKg)Aa33Hq9#1{lz}`5bUwKx_qXK{J*igh%c1bnM?5W71f5K<J__;-53%6$aO6GuX5Cj8<(0kP?Yu3!T`#K!qu|r>{<!DiERkT#cMF>5"""
    r"""P5?;~nd!c1%^M`m*^DOlZ|NPRlO$eARdcwxz}txMe+jnOi(4PzJ<<=D0owr3NiAULU1ZWpX~$gNxy#o_A}>`hkM4_mC?z)cD53kPn7(L|VVp9x"""
    r"""su+`U@=(&PNLb{cMReAZ1D}|RqFlEmIkUwyS_%c8DR&Pdi^Jc<vzlLh4fhX!_&HnK-VEAR<Y+g`n?VUBV5WXu<QO;Wwi%p*@H^oY2kA&J*66&f"""
    r"""DFu~G*wuAc_x7Q&(S~A91s}agDhOCg0a#Kk2q*-h4T&=B5;GHEX`}!wjo=@sL&_etg~}l~LIqgL8?aOiSZW)vG<cMNU(bN07HGp|wBg)<rD3$;"""
    r"""+yIqiv|%^ekUfRnt)xU7^8FD%Biay@D$|%Gq7A#zhC}}biA6P|ztDz_Xv1c-VH4W01=_F?ZKxdtUz3G497Y?~DzxD;+7KItM6-=HY=JiP13Cib"""
    r"""gfR`Y;o4}!!)U{`(T2-t!@1Fh!)U{?(T2k~rM7WOML4ArXhRCIQu@Sb!^3F97HGqftd^9beW;1nIWb1QSxF8y0?%?y#@`8<y@+6=YZq1lvAMQM"""
    r"""5;-Y@a;T@8L})FrXh84*$)@TMz-`7#ts1CISfWf9IS1H3RctxTBRKqtU=RiYbvrXDV&7qQpAs{?#%pZrYoWgu`Y*Q70XkKBu^0}ODd0Li%Ld{K"""
    r"""u$WONi7g~bU82a12m@!a{=N%{TaFZf+#>icvKQkBVk`U={6c*q=mzwOST4{22d+buK3w`Bv(PnOOX7E;6)-BiH$JOQ#lJK?_cU1vLhm)$GiJOu"""
    r"""1zeG04Y<i4#ZQK06{tB=J!)XOqN)GE)e7>U2VkUlwWxBFJ2*Ho3nMYIt5?al)5zpkdPtRzzegvTrq(gs@It()Zs>Xv{k1v0Hm6@~a{^7c10fu*"""
    r""";>9Qa*$ru2K+A^6^k7bbl^=qFV5Al?6jIteEY;eE2}ZCGlsdtn4<Q=_<fTQ{;l`D*yiq-%%+(ly5h=lz6qr&~D{Bj^9U@oh7X0)bT`Oq3^b@{G"""
    r"""KjEVPz9_-LS7TzHm2cK^aQZ}Eb<WQhtp2NE^?=Mcj|A|H@<^NB0u_^+r8IF`&!_cz&G2uU;eCr`^(~;)H%%7sJfa=LbPVd*O`?^btQE-=6OfH`"""
    r"""Cm=f&0bVQNt5*V{RfbIO3P1{r^j@j}P>)oQ>As8jcPk*%Z9}Hly#kQacdr%mjc0;beiNO-HK+RqF6;d1HN4-yX8qUi|5bX`*7{}cpB1ZZje6Tq"""
    r"""-oIw<x2ZvG$(CC0M2H9Fx@bwJWDAzy`7RCq(QHY2k6zDt1ve|z>(P98&HArzCfqz5NGAl<3^Eldtf8)wuuvZv%G9G$tojI#<re6j%j&oE-p8L+"""
    r"""?&aqYbIHs~iZK$82#b@L{LiQ+NdrkDEp3amv@eLX0M~tN`q@pFI%3Y#(wyIZ3u@e+^S#EL?;#}G>yve#^QftTC^|s(CQ@g;O1OU(?xlFSEaIx_"""
    r"""-<YmxZ@^hoF)}z$u@7Mu6;}B8Z@2@P#cXsZS4$V%%PS?R*&6<HXPp#V6xIyBA6cpN#_9ybQ(aJ6?EP-3+Z7hD`>5YzbivGN#(S&~1;9;(`#$;M"""
    r"""<o{N=vgzxjfVI0EMl8N`UwqNi&{@eu4lgrLM`QpRJoMEN21kC0wMJT`q7e^zzDT_($<qR3#SGgRCY1$fvWoP(-7MWZKJ&EpW6m$hq`#tM(z%IV"""
    r"""?I#%VS-vpu^iw1rFG~$O#FA|5)A{MHmit0nu@Ji!VvmJbV<E0j7UI|oF~>rrL*P<=Vdf4CapYKt)eEuig;>21Q!K=`yb$YNh}-HV7NTwsE90`x"""
    r"""VThGC_R7Nu8z`9h<Owlg)BlW>hXOkLi{jWrs+=ot<j=0Wp_MlbCDqCkHmBSoh+KX{B|PfdsnZG<zAY89rGIyudG*yF`cwNuzpYA}+i$7CNk><B"""
    r"""7!_gR*t_&f!Vr0*F1_|BltOC)rB_NMs`Q#wXr)t7)jTy-dc~fh(ko<ArW(s!dIk5oHfxA7RyjH@y&`-ZLaf|Nuerab=1*?#U(vi59Vn=hL|w6}"""
    r"""t_a<9)fG_&7xx{T6PmJ(`g=hCrg)j6uBZwl@j|XE7S|Qit}B*ZS1hV4;(@uYm|RzUYK=Qj%HLAu73E23fD&y$-{Z<=D8q4G>U>SjpFB0oPHB{#"""
    r"""$UxWTw(cp7{97s)_j(n;rVC)L?E+ZKE`Z6<?`0LhSh*6ddshMMZ~=@t4F$$>q)4k)Lvj%XFuop_iW6=s?*dpaQS9nh0c`rck#+%0rV3!Q2axei"""
    r"""0W7~bRDL=?!~&_2*vo+YBs&<v*mD|rN-iTAI!|Fr!~J~btjB|SfbJ^uV2#ZyzJLent!E%CuX*54Rg{0MsMr#?K&B$IA+0X3XJbjUmR&`yf<m3M"""
    r""">2OvyG|%_7`+ly;@mmU4GyHL$;@H}%De@FEMV_Lkou?Q(PqB8M;@H`Vb+>MLiu~e8`RQw*Uwtfdr|Q;D)vcYX+x#3mK}XI2r|RaPOx5N0Tj30v"""
    r"""Bo@;ddP0!eQ*Rcx*9yeaA~9Z~1spXN*SJ}ADw|PnmNsz+>>z;($c3~}meb<LPK!H-TU!X6C=$G<#jEu`oEDd~S|f6cNs2DfH4tU=TC8;`q6aFO"""
    r"""K|>6^aWe!{kl-Mh;AgbP#!iCQPm<un%6SUD1p)CG{;1Yw-38CG3!YnXX(tX#ezIKf+=@&6NpUIX4_9x^K|;7`B@~$z!^^d#;|w$r=V_`oigRD<"""
    r"""-O!c?IY4GW@e4D^K(izpu{jp+YAdphk6zrO6G?`-n`@Ha5^!JIK_XO9)`QwMTTl<wA4op-NInwr)67MAkY@u8Kw{nigJ<`5EAxdUs1ok9*z9vK"""
    r"""mnFs#wrZ5CVQ88a1PPr+kW{nw5|cf{KYCz};FhJB4bPQ>8w0*`lxycG%TtbWuy}xTtZ}?m4(QHE#yi*~&;u2Jb12<{EUoh*-1zxLtlsurz3sbt"""
    r"""J9hPU_iybwZa%IS?7J1!+t?=Rc<SHE`QvMw_(iq}a*B)ivkEKCNGT<^0U?D@9OkQcSOGscVu;>`zPh=6gxW?S%INK;WCGx*P9Y$RMfIc<DTGxb"""
    r"""g+SWk#SE`g2-Hj!AmAy5@WX4v`D1Q4HI+z!m|YC(&Iu6Is+VY@m98jGg_xTk36K_`X);JmZ&FHtRHZ~v|8xT6a029rluC0dL{!I2fS?|s1jsz>"""
    r"""4L`N~oeunK>-t5uF0_jnpi(z1W!|lOa;N0irt!zzG`Q%MnrhK$i%!$ax~HZ}c`esp#?w#)TXryuasg4_0>w0#$K?Ebn0Xv?st6yRu%sY8Ktqp?"""
    r"""HOtGaN`V}(uIE`_>;8|r?$!I0nUk3XLvxU>QW?9sBt*XC+5*~`q82vIC^K`Y5?@xtD&+gR=Gm=(s;EZ_uQipO8~b|IS@A{S?=LI#g44~CwDQ=}"""
    r"""${Wv2&soySV@oTyEv>w^pz@PtY2_J#{y7`&fquE@%S2FFH$i1LL1o<pmDvQ9c@tFTPY5cz2`Xz4RBk9k5Ovm{k*M>tYzvZrrOIkI0cWLz?>TIO"""
    r"""Fv3!YTL}xDRZD|~Vv<_qPyv-La(%KyunGVcdz&D8ds^3^j@!Iho;T|&=1o^e*?t}D(4YX^`tg~iANI0t*5_uHemcow6PCUSKfNr@KqzXIC<yCk"""
    r"""%o=a&{ONVW^LZBKJ&UGiQQEVpdKT3^i)s*y?O9Yji^`A9qO$fZDxO7U&!VDPM5Y(bqUu>RKR=6%#M!Sx>o6K9KR(a&LxvXHGSnrPyH)ml9G;K)"""
    r"""N@<t1Nsqt0f2hesdqCznMr#Stomn=XNI8RL?ilVbT-c3?=cJ6t`9I*x248S!(*R;vBq81}W2bpo*!@hfL(K!HIDVH6a1Yj8DN}NYVC39bAl=Ou"""
    r""";1FdHq$^s!^CJ+1f!0kOjb!{dSk+#_Jfz8wFJyLzUPZnGK%-LQL#pRs|2p_AD+>ma;X$IJl1W1e2canXI}hD8?#DNfP4CE*<E|LBn$eKu`fL;l"""
    r"""{WZ1&SDpW2G+deVg=iR7q$vX)p4u;)$P6Pd|L74DW8A@Ih;bLc;A5W~X4b8w5*(o(w=7<VMi><i=sq6izMCF*0PZMyBode;Sv)eG%;9n8JGkz3"""
    r"""c-%o_SS(bhao3k(+(BcAaUWiZLNj>iu5thF8|FLwWZ|Mvfw(Loq}V%qLr9hHzu}QmO-D>P$GBVEn)%ZkB&fXqhO5qID4^sJ({IVyH_*Hw`}U{-"""
    r""";AtCe)0ul)L5hHa3{!6BPNviwJX%<og8H3u?wm-ymAaF8<x1uyrrv-H@=C}So6_Z7_x3Hs^CpsKq@(8>xf<LXay7WO$gDWA(v_)Mk*LAFF+tNJ"""
    r"""QG<IUb|pok24rhY@6<@t)Dnpra)+INQAQ+cKpM%*YHt!XAHU_fjZG(nS}jcyDhWf-3?XP6LC^>wKzA%xF#`mO!_lt<<+TcwMrJ}sOz;83b`M6I"""
    r"""-S7cg1f#YY@PRx6HGpBwW*R?aVq6R#ka-OEaqAX*FV{#sk?SjV{;`9t!qxtCF5E5AYSvA^WYM58uAbv)IlelMIb1!4YihU{D6xzX!__@pZ4Vbz"""
    r"""uP|JA)o@V<D~o+UhHHZ?=54tAp1NZ+TxAazVpH9LZ)FcxP2VtaW^`4}fFYsAc3JnFRn1?$+V-CyeSvfNYp$hjdI9!xXE6kras42hK$oJI`Yxht"""
    r"""yqj%5y)zU6I}GXUXS63Zw<iI*%T-4{Qt(&-ds{*pL2ztR#%{|8R&6({FtUI}oZAFmhFlDK{JxQE6fXSh&ozN7)nWsXFx?_FZ<anuISWnVWD^0`"""
    r"""qtK5oTHlB3tq*tF)FhL7d8Qx)z)0WrP!I5C62rG$mej0hvCT+)VCtsu1;j;N19XYOmT?gbmcW4PpzcgM4bOl~h(R%mf}uVZMpfEL2{N1@rXnzk"""
    r"""qB=d51;eI*Sn&)X%)o&ByQSxjBGF}O28a)$66D>3HJZ4H5u%gmTXQ^I0%3CN2!n6hqJ!7*a7(*m=E+iEcLWlJohY|>xc0p~DVS*4leT3~+KoFk"""
    r"""WKW`xwe~G`a<?pd5?!p|i9j9n<UKj|d1LF5N6e~+XebVXGh$LPJ4P{JPbqA5OH6(B3$tDGN#6ixg2$S|2DA%s(Hw84(=CYYV=J%K61z?5^Q)5|"""
    r"""mAuFOTK_42iU*)(4R*zw**B7kG}$~fcT$n#0<a5I<eXHD{Gt+MOe)GyCNcLXQ%Oa9_ARMcFQh0EY01)NXadm~7PT6FRSu%^6R@jB+AY>OcylTr"""
    r"""Rd=ZEuDY@t?5f%ue81>Y(fx96=m>+8P)t(ZbiXom1uZ?9ykCCy{eIU^yx-5wudlz~{q+~+@|UMhHYTmztk81ux~_X&6Amv0qJFc)Zy^Wx3IXeP"""
    r"""pE-&@_cVntbpi-R5pB{5SYz53Z8A5D+&s=0U0?S7U-5qH+{;3yS=M8k^yz6*cdi{fcPxwST)Pb2S|3lQrpbJ>EZ%>^AXyT&SQ3ZVDCyv_-i03v"""
    r"""hobMPOeCZHx9XWJgCD%o-QorEgYOsk;jcKbjZy+C)*yN~3oT1r=8>NoW;Pm5zIGLmm=jfE7pZ{AB!}hw?cmvWT`nRL;Pt*{JfZod_CQ)y3PEZQ"""
    r"""q_zU6qd>ORgojT-z(pcu(L}jSwtc3uzYm{zZx5_L{8guD-ON<LUlvgl_nUS8bbnogi;bGqSB*s4Lf@o`mt%Rio<2H%=1xk}w-lbKIyCqLbvFKJ"""
    r"""+P?dFwqw~sAC1qo+@4wrH6~+^$-bbnS5c(3Kex3O?qUaPZg|y|&BEf-kB(0xw_D-FthP?q{`&H|PjcOZf~{`mFF}m?nup`o&z|TM$`d!3w7Dca"""
    r"""4%S<~Qa%jUkCipbio_x<Q4*b=pNWWCxmnt>rM7Zy*{!|Qzuu^Sl`Xah%fv&MD(F$}R*i{&Pm;9$XEHxpxjerTo?pH^zZ9O|%G>kHH_tDQxN((}"""
    r"""(|9uF`IYA*u8r5EdNZji4_-MNG;282b~e^$oQ-xl8#$bfe0do2$&|C9Q~i1p^Ur1`Zt}ETb~&{~OT#MB(lEk;E4DV*i(49I{1lban{{hxXzMlk"""
    r"""-cG);!|hEk0tp6pD!{USXjqi{RDS|e%R``yP};>E+^k!tLPHQTrLyC}?|bmO2fyvXuO9rm2fupo>mK~-!O!!0)$nJJf8Gxu`w8Uz2<m<W)sLX="""
    r"""M^OC;>V5=uKZ5E<Q1>Hfegthlg6>B!_9Ga61Y<vf;YR=$e5h6g%|F~d4h_}uvib#9EW<M+A*cpOLy^tt@=PJ}ei_r{^Y-Kpw~NB7_3}1z$&8~}"""
    r"""s6mH{1kPb7c{WYXVEo4hpS*l>Fmc&)Aib8#kYEHg(yJ&yLv33$`<;aq@fpE?vfE#pf7Vf(19OGYFz}|6P+dbPA4^P;F+l~iVVYF*|E0r-Rp6%O"""
    r"""R;JG*0GhaKw+EU`oxwtXYbwIe!{~%AEDYq;fFA=l1gq!(u1-RP)Fqtx9AIIq89kZI7WrDdHa-0rno9f>2$+G@kWbdVN`6S!^ZWkBhp~2+bl9w9"""
    r"""XH^`|s7~s<NM8jXkuzE#yHQGuV6iD8QYE$i$Qz<EcYQc>*UQe_wZoaa82Ia<Tn$(RJ@E;`Vlzfo+84_oC?lzKT`jE1&qUn<<`Ox-S<tsa)~IJr"""
    r"""vCf~55`Q61u@#(RL!4rxA5<pRl@R@;YeOOwiA8=OEDjBjZ&kP1%_+7%i(c#-y_nvj7h5uVv08jboMI#P1zY$oAsq4TlEtXLGNi*SF##HdZCPxh"""
    r"""^`{DS`|#4}d!x~Zsb<0r;FvB;)ElJXzRlc^ubKNZ&0KamjG%!a3}FTif$*B9L&ZcQM*tCO5)z?qeFpaEk~1!#2*|py3#bPa0Vy*QiL8Jk^cheD"""
    r"""Ad;6=(%l6#1V!*QUXTBW*ZO&@ahXF*wKO@yl0KbgT4Q@m3pNi@I$FY89su;yjHp<mk)-;q+GEK0p`5RNhizH#8*&K{$5t{RuPfSPkY-Tz@37qX"""
    r"""v*6uXh<~l(pKBFwKI5yRNoxrrKb<m@c1l=h@{EAjKmtoMWm`+9Sn^*WUb-y&?S7E?wI1Kfb?2=P-Nwxt7T7yB<LkIvMOlRiXD{AN1rA3r@rXNa"""
    r"""rMp$G4YDJTeCA~uGbBR<aUh<^X6FxtK-Vhjv52%rj{IY5sA&xmC8{-)yoQps6J|C$8F%+%w42olCK%+v3`<-RN3A!jGJS%dUY1G-$7(lAG}1*v"""
    r"""cbW-D^9pQx1van1@`V+c>7!A0ft3RSGO+GcPAB=EBgB%gVMfOM7_1*05ta5S#tAN~WY)l6V%`_e`xI0ZQ*@Z)h~HV+{wPjd{?1{#ieuAN(309T"""
    r"""){E4p3E1gO0jRxYh^}IQfDZqjqN|waQ7^iRW7AbE!`M6`zs>T)my01|G+9h%h;C<@d3ZBq%*~K7&5$w2Fhd4_tNeR?;`QurO&?tWV_gS9KE^$4"""
    r""">vOqBtZ|cF8uv7K_()2nQ9TE*jT4y`Ae2~*BHu(30YI>_nD$6)@=^u5)4j?(bi@SRKTGIRm%8>3W8lHyR*k}MW;E&?RDUM+wYm8rX7EF_6h{PL"""
    r"""H<#twOh2A#GrhC2xt{8I?1Q4wxoUI+47Asu473eRUOZv=TE-UA9Nww0c5%w~-NJ=SBxPAs+H5HFZfW;W`JGi=IfbQ91k+_>8M8((KNZ$vFR8~)"""
    r"""Fd+0N3~byHk#)m^oIrEZ%7V&Imc&GLBwT|y{*bee%tnFvDS`PZ7v?80Fl$_upLtb&T2y}81@uWzrZGRy7??i)@Kcr=rvce0pMh-TPazxgn;{!-"""
    r"""hJF1pC;6|&=iQIjyq;U-zDHY43AU@U$*wl-6>!>PPdgWra*$nJ4E3~bC8U01UOQ9JB}v7*vik=hB6YGJX;(BH+9n6NfzIwlo)29@)r};HM?8HO"""
    r"""ggv{rCh_AdK6~q}@e7l*2ea|D&Ci5xG-{_*6DTZkr~w-pauh8p+jfg}oHHFKH6cunaOU!%A4g7jeP3e>6jdgQrWReZ!v1AEf0ktEr8S+20-_?S"""
    r"""MU>vEqjXX`fbbk(+9{PjV3$r{IGY9;*)C~NIC(zA3*D6%ILCc(fZdHHIqz(F`4Y_$h+uH$HZ=zVro>^1OUG~!O$7I~s6|l?>QJexY+FM{p^hrP"""
    r"""e>Nx#LxB*_NUV=@;f&5bCpaP3cCglVup(;5Lc1(GSmPP|(l7Qq7Or}5OrjDu*iM!=(Lh<_t#(BQ_FwHdWG5ts+p2u>(5HS27;t4ekSDDCEH+${"""
    r"""8AzlD>e$AA&z+R7t;ajq3qh=CF7D1v1reXY&JZ$ZYg4fpc>e#{`?4%IZl>7{iRWMjYAyH4w(R{c;WCB<itV<4$&>t9{UWAFcCiX$A~Q0AWn}}&"""
    r"""J&i*ajwHS;|G!bgV)FQfTb-(mUn7<hEFnmE;{23j3gDF0$(=ClcbR8=sZbOwrjkIc<}Sb$8=JONSt1kdo{E@0d{r_Oa~7pY$toMqHtT}JlX$mS"""
    r"""0~Zij++j7}yf|gZ(5F&Xlv3d&ou!4Mjs@4FyP8||7TZ8&p^!dg#v#6^_q!$UQWRci1pV}}SbZ#3U$9sa8>51Y9d>NHkV2%LX%l%0dYw1*=ZmG9"""
    r"""`m_r!@@v6G|NOD2eb0-Ua)FT*bWC(@NF(qGs-$1RJeW<&mC&8rFoVbT>?%Xv2WZlN{#g1xmcB1o`c!KtC=pHEKSL3cSy?W6WmG|Pzbu!LBK-d-"""
    r"""s{SR$MHB|Cw(3DSy_psD9t|-<PlGO5A9%G;>0O<@{vcZv9{jPys_~GUn46E#U9X7Kwj8BWluubvQHUqPD&dDb)8m(qW%zquhATO!vl_l?)U(3W"""
    r"""qduFK9z_%}>Z528rKBG9G(GBB$BU#dgttBF8DZ+1U@PtSQlYlCMm-|X9OEs;s4toaIHhaUt3)EX@=P9vMm-8*FzPv-1QNs(k%YUxj{1>4HieH("""
    r""";Y&7!&9Yq%z1G+i_hVDsw@q;m;8=?!y+e0x6Wf;;>lV5j`C}pet{38sDgXmY(Dav0(_c1Ce^?liLDQc$O@G<s{P}L(BA26Va0k*Vifz}WWwq36"""
    r"""zv`1*j^Sd7+-}zMLqZ(-_MT{BAK@s~KGMQdnwwGqCr7;}j=^LN_1H(6JteTc#6BW+k!C~ti15XQa5sBTSf;US%o6)ZkDX=2J~EYEz%t2Kq=>YS"""
    r"""Ab$bxDFq6bPsB0R-|Qp63t)Q?|Jj42CD?{8f*Lp>7Y8`jmx3K@3D>~p+=fE%D`N4aKOP~#b1c^ilyb9l4X%#c${wqUTTj8#!A*%-_9a&EWjF<L"""
    r"""=2(h&zQ=MCj_dVFk3=lmwVec-SbdrA(PdhQ@QjTFrx++rrt9P+u%wHfo1-JM+~u}~jM3rZY`KXW7dZfO5|W*RG2FRqaab+6bE62OG_f}ppr@7G"""
    r"""!1!wt)3uX;CxVmUhdiCz{)Tx{PrCi^Q`8(AN{w=%lEb2$oAa4lGo{3K)6<J}-%$E4v;8lR&BnFwvb%;-X?ihYn;fb`L6w8EOduj^QBeRW5njy&"""
    r"""vo%#=1s6<uDU}}MH^xLu(Fez}a1b_;ZM_{k`UFjJEL{Pg9_!1;*uK^IN7kl7MbEsBAw<o}$N1aFh-GeAM-rCq2cI76uN_Of;ZByiZa$ro?Qwxw"""
    r"""KFd9pqB?hW`pqugN!QJi&khU8^+KPV&eu}45)z?Cg*Fo}t;v%^78^9Bh>|PBVMW2>yjf)i2Q{mkLV>ww-G1GKI&Bj>Hq&Teh>1uN!xKc3@N`5Z"""
    r"""Nskc63~;0pB8Z(8%#l#@UOv`{TN2Be$t1gYc*_Q#W-og1>_jJ-saBZ`J^-C0mS_`7HnBQN(p}_B7p=-<SqX_{AdqJ_rzG;T;FP3NwPbFq7$jSp"""
    r"""{w;}DB%Th$DT(<FPDu&G6L~qzUupQda^Zrn_oU}=E1nT^I8Er(IicQ+zJqmj#ll6Nl=*+0W_S`2p|mpfMX8*8h@0<LE<xdp5~8gb+yn^COZooA"""
    r"""{C3b%uTYgA>`-mvDO)u75Jq``vzm#AA@EUS9I+yI@HQMV=oXdCf`LPTl4nZtPGr|*io+b?TcqyCFefGtSiREC9aeOZg}P4hV&=;j(N(vwOvq)D"""
    r"""WfSGSHJh>$REfle09RfFFuaKKBl)NL0IX3&6Bg5B5{r>9QA11P7)V&^QFqg0LbeURf#w@NeamXB7rSC2f$h3Z(_?a&C_I2C8e&)%J!UhJlw0u("""
    r"""p&$Ociw+)R^(eAE)--Sf5Q~F7A3uIalL=pp+Ng53R3*j3{B4l@^xqvM^tnb9{jzKc>$dcdFVUysMqRdKCFE=|*vint+J{7zEm_1!1QIM;+NDjb"""
    r"""V|E#+%a&RwD)&02e~d*$WlJV@^*x^c`20Ps`#DEJQgvw(Rz(*iB^4yq9tBBx?1H4`f}|7$NprX$sYF3ivx3iTyC5m4API!dW|h5mK~i!-Qj3Bl"""
    r"""Ck}m&r-Od}54&<taAr6$la&EX)LUNyJ5U!Lm0Ae>Q9FNJ-@(~<Wu1{tuuWM&9qliL-7=IKE?(!-ZdVE|{Fc6hU&mkhehBJqac8hF1T$FKxTE6R"""
    r"""MM3&YCDPBv;yY!;cQBQgqT9L-Et5>G9Ih!*{!?gwIe@V6Tg!nsECf>eT{oov_~kpAwyfGyeLXBHjUZ0njh}}24N{t2awWh_f-?)}w$vTZrBlXg"""
    r"""k$7jerJ6%W*W}fcd%6hUS!r<^ulRNRmG8%)5M7Z$kzzJhHZd8-yY6f%Ub{LiIFeIJ51|Co;t6SiXo1e=<-ZzLG<ZWIy>;rH9()MA543{rXAhH^"""
    r"""{=+WW*k`kA+^rRAk1i@K<z}h85VT{VJeuy7$_rDJCL#xPtb2Lk%-_)jJm@`S4Ugr*!M1hP`?^~y988f4sP%5Sa1d*t$^}meA*@^B;4J^)9k3kY"""
    r"""ks0U=c90HltOV&neW~xk1Ro)z{SircEY=|~NZt4hTa!D9WkbUbgMh_u*|BI^nNr#{=*SzHI$Ee;36L?n1>srhT;h~yI&#p;h|#0GVf2{wd)lhz"""
    r"""=0!ei*VpOK5&bz%e-8KOiv9$&`k`_K_Gi!0pRUma+|2z6P8;+mUe%vuxglLo+x<DCKd;@NJ^Gl6S?<ri`?D91#(1LBpKTYI&L#McG<gzP5~QKk"""
    r"""tOF(rr{EoGmyRn+Up5nvR`*n1rkx7Dr5=;3P)978A2Ms}yfmSiww=ZPVXaDhnnLX;$#+wKYja&D4IuoJahFS~LfIr(YZGZ+A~Zt%<_PTj*osxC"""
    r"""+w}Ia0$7TI6GKebhMlGtO9=Y1RpZ+$uypoKLNLr<-P1Y*Yc+*%8R}2qFe(-ewoQ_X7KiCk{fgH|u=78)V>b2i`V^u9os3jsVJxM-1h^6RImF1O"""
    r"""JqN8iNZ-*L8abEnA8H$YAD*mcMW^BnnW=U(jEq#4Xbw7ZY{7<1UYkcP-z}4xw;&{EJ<ts*ImbrDP<c%({w~HUuExTvKFKjYkZqHNbc2%d{bVTi"""
    r"""7{IIvHuvp9w5@KoIoug`7Pz=>&_#c-#QMCpx><TvH=BpkJ0IZE<uoNVA9R;BBmkMs%u2M&;EpJ>b4g2P%YUGn9>_mtomk`6rWABA_+zkaCTy&P"""
    r"""MR^Epu+NAxqUTwx`3zf%CTn`+f%(#dX2c2&wt$Cf9uu_zuv3$4QHZQas{3KNm_~=gvg>dKJw1j<43^Djzc#Nyx?4ur;%F~~ZGYACp6l-&HZ8U7"""
    r"""Wl8}mk&*6Lh{Zo+X>)tB5XzeoCpy+WW<O8NzF$FeA1_(;hFi!0(=rUNj&s~BhwE-6z$6AHOY7$Gs4@EC!Pu$3?v|^6%4>3AA~KA2LGx-E%NCnN"""
    r"""q^xnGkV4Fcm!6((mOjKnol`L<^RXm?vz^lsbg~SQ%WEKQ%C=Nw(qBW^^T&UtMccCK3M`4OzzI3lU3O*u^v|>&<`aYeu<XXyezWenwDa>n(o$y!"""
    r"""E&IrZO)annb7Kv{s^o_%mc9tA!Pp3c7wd*Km_Pp`tqe5kDTI<W10ppyLaJ|s)H9ml>@!G!w9bxA3ff+*8$xQ{G?TJqfuF%hO4Z~n5esRwqI+3-"""
    r"""&_aiNl8$jv-bRQGXT2aQgP;j|tc5Zx-yv7Ks2(%fjPTl5GYW*ymJg?Rr4OmZJ_WT%JWq>&@VvnbWlP%7Dx$EZe%-lPKPUklcm{VYN;WlTZXZRR"""
    r"""(C-$mlZ4(Gx2yedZjJ7C9-AGdD(kC4^QXxZQ6pTIhPN@kSFPTZWC~JCU@>>Ob@aMg=w1<;WtFk!jgf|M3^0wKqjhfi6ju^1_KNex!APoXs8vSw"""
    r"""w35y1ljMR)W1@m59a2;jKX@_|*9`KUBrYnVHo;M4sgS&gAPVO*z@BC^V+w1k@lFcT5}x6b2yLqCTp0Vrky7%yIn*}s9TJdQsWponrDtZAL_gE3"""
    r"""oF<;e$BOegC5M2A*$kc14Y)CXR;{RNuxq}Bp+X0+ngEB#312=4a8N<6q%Dv*xJwlCyxt{ZkbDx*wc^>jvpI?1sV0D3Y>`Stv62XGwd;N6nd*1Y"""
    r"""8P{@Wh-Zf2PV<r$-Z-JI+>cqpzEs&?*zG-e7~m*Ls`8;xA{q)!H^<qU0O9firH+fV`LUj#o~Hf$F&4jQEMmi5Zdjt;)tu#Sy)^94w<S|JaYOI("""
    r"""40We%JwIj70cFZ{8cX1$=;C7vuYf=RFzuHk5)`twVs@7P*OH>&WO@waq7EMvlXphFX3JJlz;)m7I&1tDfxj#CdjZy(y;;8HW@)KwFSWnV>LB0%"""
    r"""=ir*0sB@yBGIBAK!;&60P*K~OTUwwqTHnPUg>L*brF8RR4Y?d8`)jcDX?wBoy?tvp(wh-S_2zL*5V=RRQJg+ftT-be2x48SkPDe|fTTavSGTxQ"""
    r"""M?pkyA(H~>l%fs0T-g|DTR?7K%>jtcgchjZxR1i<RFcLms3G&sQUaeeg0~JhK)h?2t%7-~<z?YmW!xGE$10p%o{K>@V6aCtcIA4rgb5@?-nK-("""
    r"""HXZwuRa1O=ERnCR+HRKQCH%}V^vr8N>9|>b=JEQ>I9*+ZL?qjX$=1KdG45EQ-xRM$9_%I*R+_JHEI)o<H!J=5&VmO6{cwosxz$IsdfS1m7Sf@A"""
    r"""?#Hl|u7)mNDQNj%kuMXg3A3NbgHK5dt9ZbK>8-WcBc`P@R}<p#Qr~P+JcubEQiUX5iN8SU4n-OX+Z$PBJ-|YVFB5lyP^Rw<QM{gmFSEO#2azn@"""
    r"""RjXvj6l))oc(xE?5MQRG!L_XDI*gh%9W~9DiIf5cuu}+Gla_;f247|u3c>e7S>G71wAdA8cLjr?VHsufrYo>RTs=`as5n$H98~SK?N@z*!+}Ra"""
    r"""-C<I2;7QSL#(P&S5ddwzKN!5dE9MhXYTMH7!E=7OKO9Lg#Gfauwsw~_cbSE!)n&j&rr`Zy=MhAq%91PvXmaBu$M8W0h}lo}cdY_j?P)oX1ESw}"""
    r"""6<)u?#l9Bz5wOjoTMA*!d|lJ;G=ejh*WOM5-0Lv8JWOJJ#()6a1FyOctz22BrQfPWzuu_g8b@X>G%H?mzAIN{Wvp^j)J>H}Y>V|trw$B1phzg@"""
    r"""=Jvzb#Sg9-lEc`3ICIzy7<(o9mR7fPqeoo5ZkF|?*Gu1CM{`!50mZxti~D49D{?h1Vjt6uvni*W<!8*4oFv@3SSz|nQ3DIsD)s;%%AAF)EZ+9v"""
    r""">K$vE;xyR-K-Gk{c39fbv0R5C2Y_KviL|h|a7VPZb$0-+{J-D;?7Ka=)Nu)}irIv!(Wn1YtYh2TWmo4t4zuSY2Zx#2%qYb`;M<@`N9QXG!!&&m"""
    r"""j(e`hBF7?WGT2@6vd=xRn-0YiDnZ)3IUr7TlVk*LF0GT6MORRG_KisGk|?<PW<2X#2rY`tC7ytB4+}1(itBJqWTyNpq!H;Z2ZV*J5DF=)9nNvH"""
    r"""vXZX2H)rXTC`2&HV#6rT8+yH^(w+cX1ktjBXt6{0>w1^A?N?oKE<@VS$_(pS)c3d=mt=}%DTx#>&-eMPmFgl=o@q1t7zGKUI)b^jI=qULW?!NC"""
    r"""32Ir5%D^<SU#lSM%F4BBao%!!_I~P@-wd!(%FTMOEt<9a%FU8L$gbIzR!>$%Z|j^;uJI4VF!zrgeW+fl^?ItENZob$Voh4Pkofy!y{`wge}3(h"""
    r"""B9iECHk1f%%gxrwHVhH!5B~E%!GFFR{`z7y_WdV6d=vTN{qsMbnK`|q74vievPu91lJ=bFaG6C>U6m9?z__UzJ1K6ShmTJ?jV5mbS;D7vewb&8"""
    r"""&L8eZ7W75|<tz)r)p)i4-q>>kx5DTaB!4Ihm8AHPh+fc*`;^wEKgncUPH)B8SVZ=l;%r;os9u5!ChiJlD$6h#uToZ8J26NC-0pj2CTik5^yhzt"""
    r"""Zrr{dat%G_+p`b$H`3kGDm;>_K}QZJb>#J{-KCk3D^{80RR*c!V?94TH}K1c0K;Fp0R50|8;@~1@ZMK!H^+K!VExuW`61u<N0xalXyFtFst!7Y"""
    r""">>x5>Abvf~p@Fm~+(^;Ab4hEzN1Ka9%r2+1>zKMc^YJ$^&3qSh6;sGAc)ZGWd4~#jl)%kwus19q=)}XoYf(Rr*F29e*NtKZ;x1~Ue^9VRq5dvH"""
    r"""cN(6Yz1}R}2$3+!^bgJJi{KO(7U8_~tuxSHR*)b5`XcXr>Hc@(BKEHg#*la@8QC-ygTxn^E?^_Sf2SnbP^T&wd)+NzxEQpTC>e$T4);ZoNnMlG"""
    r"""eEJofwSbEmrYqKo36S4rj+RT%7NO|KG>vfn5M=5T5G>C#bq#XnDuf$^;`#{k4Jt-d)dK2gjy1J|T<K=%)1LJ`?Q*at(6hWM>m)9nc=f}}d@8^c"""
    r"""6jme<UXFXk@}YAW^4-c2T%jkqjmKahFuCn1YyheWoG+ahE{B`v3V!EfsTXQ1L3#6BFky-ErumxaPyfp4{JDo1IChdRBYbThnp+V&u8~8FHA!*Y"""
    r"""AkAxCW8t9w_Gzdk|0zg*ZUdYVY6f|6n}yS>8P+HzJH6@?4344<mcI>Wzwn@gB@Oqm2${oG_C4OMw&f$RzyMEIRU80RD3V|;+0(<%9?Q?M?v_4n"""
    r"""OMfYu%vuDR(p87)rtykjPPD=gNjIx;qk%>GLGqmF3VKj%u;sQ-|8TM8GM9!F`{h(97BB-v^Cnrco5U+}yu)Z7E8;aR&2-&MMDrXA8ge3hi^oca"""
    r"""j>oH`c~wA81O*(;%OWM<tD<>0Jt3M$1cy8a?Z|ivNAtKuUhEP_^RTlcnuonr(L4qND)({y78Vvx5riaqFg5(jA>!(|cBD)16-;AA^PUrj-dmcE"""
    r"""<^j2iTa5MtC=Wk~FtDO|O(9fw!|9<PzWC$;i2nw8r9hrZPAx1U)E*@OIk5EUhN=m@c5dLu|3Oq;{eeWol@2*IewJCQoH!6;PnMt#Vv>drIFrF#"""
    r"""r_lpty`l&3@l<?>LxgGN5z07#?ov;Olu*kMa?EqZtF(??R(56bd5PX$0aQ4sqQ5682nrR(-0HT8*l33TIj^CimAO`Ubh1A(k9R|I6JV0Twy;F}"""
    r"""Ce0ht!(9Xt%VS<z0F{g{O2%V4vZ|6Aw_NK&f~zjY`cR?XRI^?Lb|_BVE8wey{bfZ0UITlRZieMQn^AfM0$pIgW|;KNs>2i<_pI^{IC-HNkteIt"""
    r"""5TbIR<eG99Zi{hd=}5J%<KA+~RaT=W`}L|BSbIQ-=nQZVF?xMMsBDqJg#Rs=Rg12f*zGVBGl2}3@$f}srI_RFB1059kE#k?ykY!5@b!rDb%BZu"""
    r"""RtP2EOaLE8*Gkr%LNu0$eLK907B`pGNv;5e$W8Z)z8GS^l8O-)Z@$AkUJtMe2F4O~UG!U_S5mc<b}{`Cx-PE)=zi6Lur(G>>7_=Q52Elm_7)fO"""
    r"""Rf{iGZW?~4sFK8LAce|M>Qz?nmyID01cLID&9Q--C2AJwc%QNI^NZB^L$bUC<L98_LH!LQ?^-dI<$h~=SME2Kf40u=%KZ*YU#$6Qm%C&W)hPYb"""
    r"""*+PZKO~P?V8^l)~t0;aEh&}G)E8_E#_ti|bir3USgy_EHFevXkRGEd5VR>Jnw5gF{#^dJ3C45lRug$xqiCD*L<NopwCXWIlj1!}wC}jgs^4&5N"""
    r"""<wfME{)p3bXLzD>%^EH_%1-!+nWns;sLTf_+D)AlSv!=NO4Xrv+)JbGMN-K{Qh5|pamrmRTv_DR3%7;;V`i8@SD>+$g;dZx6nwwBRmVs+374gB"""
    r"""IP2A74=H*cPzf}KKJb)Gbn3YcFmjfKnY9uds~|X6xmn7^Q6!$ZIDn6oWrH;>$#S<0$60~eVGuy4y%+1Ajr%cwY~KI+&3kv2SR6a^FOu)cPU(ZP"""
    r"""2+b6gg*@sWsE8><v3yRiZ@go?^AI8C!_qi=v7Y&6iGY)*ltTT!L9d?m!-PLy21H}|ojled89CV-N^0U&73aMvRDls!uSii!7YIk@?8hog(WvKx"""
    r"""dQ<XTu1X>nQWS8nZR`m|E{74Fj9gYu7K=Z2;~bTAB;rv5PE`~HNEc%>T{^alZL_Io$wRud;crr)p2Vfq#V?YS_|pVjPWO!#knrTNz-Wp-4=E>M"""
    r"""tDV}?o}>8mb=|noy@&OvEQ3!_SiA{;g?s%R-rW(0;1OwgrNd!?&JxaQeVSSUJ%{@$nrV6M`lFa(hyj-AasKey=@F5~fn(22*Z6$4bN>pm@wi)S"""
    r"""FdMTFYN^p%l#*7)Nm>y54v9j+C#f62ivh;z(DvNK?cv?B4*eUs%9eAl;Z*S<@Y9)skh~eP&j6kuH7}zl%c=C8suzdg6>P!~okKgp=~5DW>Nc3l"""
    r"""l@J&X{*_N6PK2P7PTR{}2KmDE6k`Q<RMHTu26+=dceVBA(}U%b?>27M^C?cd6Z*Nvhm-!_cG7o$4?=x$D5Jwe%r{d$xB!}O3=cbW5q?tD7^-KT"""
    r"""8p=xN;G6WU8?*V6Y~#Q|2-sdb`8+N;28bV`@ER|2h51I~>i$w24}YAs94Uz0$tWuT1fkP3R$w9?2zsF;MVvHn536dIAKHsKjYJVnC1e&k3o}@)"""
    r"""eW$wiC7L&7(5fi0Veo0O?OZ89>sgdigJ%F*s-cGTI^SFC7$ys?cMHpjb|X+!BOKKPiAT>|e$A(L=EwPQN_zK{v>OQFW^Awjj|%4`n-HprNTg*J"""
    r"""^W|kKDpIsRWr0#eMbi~f@4iM;ogN{v;)HPFRC}&K;*nvTvx}en`A3v>>#n~TWKdQ8cyWmp(TR$4r@_X_%>1(e1O0?Qwm6(vXqfKk$!rbNnYAX?"""
    r"""&7p7k+owgYf9mYFf04zglRLQ)ZrGfp4@w_kws*%^{My|rN}=p~>HWAH!w7-?k~jVFri5pZLsJn5CjmSv5*Z{$qMchts=NxU0N_E_*eI7$EknTj"""
    r"""ou$ZK_@aP3L?sK{i%thi?0k`+T3kg2n+zu#L|DatEAIP63vM9uD?_JbRjEz%O!uobjCACfC1U9ynWSp`x-Aty-IfY7bl^ZECwF?WD8}hY`<;1I"""
    r"""u~wSUV`&``jli?j%<1XrbL|7eh<*S0@aA)aONoW0dju(z&H{9w8p=LDFitS<*1KcD`%nQj2>FL3FHre^jOx1f!91DIq<k5l$q=8(X}-JkSW}}B"""
    r"""r9)p}np@Z$Cxg{6LY62a5yKT*s2>2y(oIIsJO-R{@&iy8pjqEEhmufRN-{;@VC}#`V|vo}b#56UG;FA`v!}hY7r`7xB-T(8iA5*ZAXSG;`JL?J"""
    r"""<W=%H-;B?=NFCb83Ll$#D#F{3X8%&rp2F%WCdKGz@pzXaFG~wYdF<|50;bt*0qqujH7rRsVDj=kd?^h32PxkyZ2+WPtJy@^&F^q0Mfyt8Czp0f"""
    r"""y0JYl%FcmaI!6&6vIAfA9jNlr!}q{RLu2R+ufvGfSHvq|F@i^WUIs{ffXO@bvqF6&zM`NXPPM#7lzrwX_RGt@K#t%K3jyE@Ah{^u3Hj8=C*O)m"""
    r"""?0ms0R4tbMri#s}APTXv@05K;#+Z3|oDo&k*OQccE=38N3PJrtyJ3DJ{zqxRO;Jw3lQnZxsljw@3J?#;f=xX>E)GP{5_7i$OOEKRw5s9?YRm4^"""
    r"""6ure6G?z_5Gt!`w6G)@X1r)NlJkr9`7C);F8_2tMty@_qNX@D&UM_`=I2@LSMKyMy*rn|DC^N&JXhP2h$JCGtW>_TL#l5W0y`95)UgWf@0*&<K"""
    r"""FdqfDyR^t7c4f`7^{d#G8Vfr~Urx7b@F&D-J{1%F>{4-J?T%G0A?7vJYbXja@6Fnk8G199lxG^C7|PCLnFMIAd!bN#hsBnB1PoI&l**r*&VS9&"""
    r"""_xmti5$j9KvA$*I7y5}kj$cb5D6MtmDc1%fa9kTkh43d&(;_U0)9-Vmm@2}s^beYMsqR`!AsA|SL~K##3rcOkWAmo&&e_M0RIK`W1+_XRA;wFw"""
    r"""z|BKD*F)Uvu!zmWroh#`4U5ZTr-?m-L1gV2oDi&PSg~io8uIiXqV@&H7El?e#TA_+ds^}U56K)M!bLZZ`#Pn%8X*B}Syo$MCn23_*C`hV7qf?P"""
    r"""H*LvCl_rWFQh;;$!k4kHV=FRJvUu!-ws|YoDq@T}+q-IxD_-1BwOHxM)@iX2v`jnV49{Fr#!~+kZuIQY)7gj%&O}Fsh$F3@mQtc)WcFe$+wE6z"""
    r"""Cr$>3>@S7v-3-_$5tV83O_Sy_j%JRzue+ti2n1EOK#0yl7+Et)K>#{~5*L>Y-ZVA@-Fz(cEf!>SHxMJbX6@&gJ2dct9=m2lVbF_M@(mwTWq(c%"""
    r"""1FPnp!5;?!6|nP9o<?nSwI*gz?f%6}t6-nPWW!TJ@aXcQcm;AxBmr;?`GC_2p|p8U+THRJj_qn&S)*dfZL5@s>(0CIA$tThS?Y;lX>O<IRYJW;"""
    r"""$DD@}6J9f~6SlL}BuyvlWqs}+c{=Cmc9XDFo$D&gs)X1Dyc984V492n`XODt$K~jacONVxche2lxoS~VAXqb$I-7eQ^5L8OdycH;)ERlUv3!j1"""
    r"""^ciag+=``Xh{h9XIG3+S@YHhJgVg9)b{H!M-H-3BDx8W6hb|erE_H`1d0}f_>N?{%AZZBS4NZcj&W%LkfT68~=X(gfF|p?%RP;{Kh&9cuNWPiB"""
    r"""L6x5F6n{;MGF|WV47uK@bHt+AeG;d|Sa9eF_M*~8JJVgtK#UVuXC_7L0MJ6xS|)BoudHl4Ofi)^5vVvKcJ*{LhSjHVb_ql`j$P5)#RP%;nxcg0"""
    r"""Fm+t`EMZ`&6Z;PKCm|Lw^mq$3IogLv4#U&bqqyXiH4?A$g+NOf7%Mz~#7fmwR_+!&jmyd>MwFYfD&oO}vxn_fG%Za5CRDzP5Eh4PHvLq3OO~C%"""
    r"""v~HI6ELd<ca7>cdiT1qA$Ejq@nMvi<^p<u}*{Doz=305k99u~0cw2eO%?cXTLZL*hJfRnNnGY+7u?XQ;Yu@s(KM~3~x=T<BTN4&y?Hs*jy6hQ^"""
    r"""_T0^ME>K|w%5UTz4e#%)K36#?7#mCyg|eH>;!quz8d-8Y7IhTC<gAsn0gYLMg^0$|t6XeYnYuqq`~LJvZlqYk;oOj0fIbt~uqsscjfJJ}t)x5k"""
    r"""zm6YKb^Pm2{gaC}#XaG`+@1LAJ?5Mh8GH6oV{-Xc-b2K))or3gh8+J}B3|VY+82wGfB3T!*+29JQ<xl!uxd>XygaSbnLqq<U>c(9Q&65wwsmEF"""
    r"""Sy+RWgpZQ^J;F!%=~~CYxAy)2__1+sfK6pFTQaq%+N%-N9+nyy<H#LRE`Lh0#%;Yc@lPM2l9x~k(4-s0Hrhs$ZV+1;cgtwfR}kAzpFhU!0fud="""
    r"""cS>ZbIY%G?DRXfw0WQ}o<<n0;f9y&B^LrAM)(&xR%qt8rbwARPH;V&7q$+11d`<@>hPn==TFI*^LI@tr_hLm3MF}o>u_{$hKv%ls#c9_<Cz`b&"""
    r"""T&s$*mk8^OYdIA?n=}EYPV^{^X~OMIW~spQ2J9GLRj+|M=qbclSH=f%#w1aCp>b*y)S%zA(*pTXq(I&6(ItI$Nu}JZb+sM#I$EUASh~8C<x6Zf"""
    r"""LU$AsbyXJoi+H^YA%$AkQQV%a(o_pmnBWSzH&}@G0AJLHQ7U`~8$8#nVs0nm!Ls5TqWms)5d^zpys>XW3Ct}V3^`Rw{8sjB;eE8?2rn%r0E-V}"""
    r"""cup#8B0eTP=I3yw(k90HswU(tU71l`hfy&cGI8f6#GEc&<_e|mOMy?N;K&gI@TP9&jLm%3e2VUgkUNN>5JzE54DlV#(>A15&#Z>&r5;B9z1a?s"""
    r"""3+~dmA3`^=H;8+gBF7@P&!l&T7mgYjgYI3C<iv7@$V*32(lIMv%p%a*qReQB!i2Aiq>qT<6+>*W?cue|cn5ncVz5@k#`xwaYECeSx=~s?O5fp5"""
    r"""FC7`LytOeEC@i7MNQvyrG#(rx7-TI+^)@>l=jfpUFN_CSSg0`2O@EFuAiipnV>@b+eixim>Lp5%YLfRV3$IN$4qSOquLGx3t;t!+2G~M8z-M8>"""
    r"""8mm3kVAO~x9G0UrSNU;TU=pYaVHJ5BtYVeW`%qfA9jUhZncO{V{T1a@q*k}SqsY@yj6RjcL77<9wm7S}%Jj}m$=^Zd4_hNDP6zWC6AKCl&LA7g"""
    r""";$A#b)Six{GVN!H;CUhhf1iiuPR55#S=LQimim4*W!b6cOoxSK1&aj*l1Ow+nyN*WFx~H>p5^lu+;)5>2(`kxK%BtuTu*m&5Ph7JAL{DO4|So6"""
    r"""FiCMw54D=#0W^qwo5-Sx$#|H^cm{noCc(`j0St<LZ#2fA+kd5dQJJ@PW!~ELc;jZdG7kiUBM1hg9&g>Odu85d%3=((5SF0`po9{T0w|_|TX8(8"""
    r"""Z;mI)#}jR+kkX#=<w*@sjX7ntd%0OUydb30o3=q+VHSZXXNkiHm02+~y6*x^1&{Gg9EidgZ6Ck9Gxo@~!O3OqfN|dXLmewJlUS?*P%mRIKwweV"""
    r"""W6QRE8fp%hUICQ^B*m)iag=dBk5TkX978GK7);Ll%DXSd_RnibimWnkmblPa_se_({pL}=wck9%Tq>0gZ0RI1c|9FuA)ZuRPnyU)=?%3l>ERp-"""
    r"""mS}8HSAhBGTjQO-!M85kx8By5pNslF7uB@SMLEtzr(X%-ycjKAN&qKEZLvowp2VmTJ3%M#YJ4<2A7yK+lAuI_YaD?K2(bxAcM+|Hfq^2(VG6&u"""
    r"""ll+EAsIKT0qq9ln6vnm!C4z9aTskDRx_FW3JIJcSy6PxS(GvP^;t+MJdZ|=D2JUc-H<Q8y74u@NtB&56%h7wK&*6yxB7mJ-WgeChBdQ{arKswi"""
    r"""m4hc|A@j>#S%f1^Ith<#E<A^Z;S_|F)aBI<2=IpsKI#&yymY3tE5f|iR)IqLgVIl?PRTNHLV4&+ggn|5(c8oL`=z8C4*Y{ZsGxf#Zv@Ln1Z{xW"""
    r"""3kpWCTr_3J;qj<YzTP07pAYp|Ehn)6vzhINRBgiy-|VEX<mpMWx^XMu6u=2$k!H8^h=_wG5;bpFg_yUxh{_icA;1ljSb(%u&He{yem>s>+*{o_"""
    r"""7nqS~fr6<I!=wlKiz9atL>!8k=yw)77x113S<Rhf`bVOC;9uY^PWt`Mm(TSph}7qsa(OTS))WCX3bij6&~X7mnE_y@&7~hhho}*#_F-fNPViz+"""
    r"""M}1UN(sBscv_#ra*CsEnA}>blK};y{w@iJ5c4ri!+6zNlaLBDISSwPnRt#5gF`}Op&)1C=7sF7+NqY~@#Z4f-DA-Y15|Ba?U4wO-&IiDZn9f52"""
    r"""q_E0m2+VY`*rRJNHO2(Z2`B`oL!(wBj+;F6Oy}P&^LsUIn6Cr0T6|&tL*ffOyfb*v4VWTGW2&-%g=ntgk_#ZvE%%knG1(cSt|0Xw0hVhjw4mwC"""
    r"""+l>@r?i0V`fCs%i5VOpnqC&6Za1h~zhhM~G0*i$obc3$gIndTp15^x}e@EcO6pATJbFw(H5|wbv2(;zzGYs)i79N`uCK*Z;1Vb<M!a5^A4+B1="""
    r"""KdDB3TzjA(+N7a#M%4`uPFVsG1YR7brU+ZVM-g_I_IM0=k2EwDhjx#ZuiNoLd=Q{35p$t)Se7@y6KyMU+v{dIP+rE(YWpvaB}%TA+RbVQ4DgwP"""
    r"""-<)4u4s@bra89a)0`n2F1l+<{rYe)hVX;OJUDqb~+}Qdb!|;rO_y|WU6@jdnsBwqNYQ94m3_9_IU+P@_z!4n7fSauR?a|^0)*Zg;fMT~8w2LoN"""
    r"""(xJ74kyKeKyuB*z$|*J^3dzZjOA2&7FMA2Mx^I#TMVxCsu|(NmcS(F8+>ON(F!U;?Gz&IS1ya{L90gfNC&8THfg#rENho75QpwFsM08|DM~BeG"""
    r"""(7p|p`)sXvMWCq~Po!ahKhai{5|Nx9O8~pjFe;#>FRK!}%A@gQHt66ZKLhEEM*Dx1BSdw(m^l?7D4X!I^1zhuM%6Ra2u7@^z|7-t$&z1o|J=`s"""
    r"""L{E+GTd|Z>rj8>aKW!O4rVmU;gkRFWMy+M|W~=~e9CC{L&eF{kI$eE)SFs+^5?hyDRYGYIWo^5V8=k$z4=Hg=hZhUW2n5HYDhw@`o(xP~Avx~z"""
    r"""vO<!01&M{ox+$@(KP*aB^?h<I40bDUF?Zls)R6L>A$*8(d~uA{OD*RXJdK-oc7v!44mlp{n>J!`@;03+l1nUy11mMhwNa2y;zHqTdJlHZr1Je_"""
    r"""&s>D@)sC9$g+V<nP~uXHvvggF(xpUTr#_CHJ{@fFdL_S6l{$C`<utekEX&D`xZ7u^RX-j!5k2o|iNaW57V+mU)qh&oG;QsJ0ow`DNL06h1%TTt"""
    r"""&K3aIPCCm}9>px>cNe+hiUo9sGuR_X$N+#JE?77^)6rN21S0^;2oF;yB9F_F#$eQ8OHmU6m$i@6x8XWOHZ04^ZnCXSY|V069d~hHMzR-wTBBMC"""
    r"""WacGX5&79zmx`JNBV#b+xgz3KQT(>)ef!Ect2jC&{T`lfboz%NUgxUBp8x?c;-RDXC&1Q$pO{x93Se0fVw1>T&5Z&BeR{ERxUXD92m)-v;lQD?"""
    r"""s*kkDroI$L{)|ZQm9gn9#FO}C_3tA3lk;jNACo6Ho-1}MUUM9H)vKjFY|tsvDBw~;SN!=CT7VFF>L!>?4kllL@M4x?@F*eWJFa5MBd65}R;_GN"""
    r"""6HYE=Et(X1vr`0m1F?ePVi*plvSXOBmBM8RrRn)rX__lRy;%VQtLR4L(lv65MpBR3Ggkhi+-7BWD=cFIOS)MeIfdf_JK)u=vVs3I-l5u%#UvzN"""
    r"""CC)vr@Pw8EgQt%f;4aBR;6^YeXY_!qo<aCfn`l6_{IbTK%Hx&iM3H<3#bdfz$)Clma$q=95@(GdZH-?oX8tH#RhaD35l*;RX=YpsMrIyP7(JU("""
    r"""U(v*!)bqIbssjY9y2Tyv3{DO;AK4k+)M>T*FrOk7M1Y4<1Yok=4cA|M<Fq~F?kFg7SU|igS4N+e<hqlunFQRlP?y7_0t%lotS-9`BPdIU_5y}j"""
    r"""v?sKxcbLm)u2+~%)GxCNS~$#B%8VBdm`MK`ohwuZC{srkb)uXFzKW#<v<3C@XRP(EqSO(LvACeJxT3P_9qhb1vSw8f;kCJ>@(MzUk#5#GaQr;>"""
    r"""XzW~qmn&q73zl56PB+Z>7=e_Rj*x|gdlJx2Z%Tz@kxw_PZGlZx<W!cQ504Bwz6h@|3`AK9$Zi9YtSyzP&BTb7_+-GD$!t4f%)Ab)w#b+3eVCh_"""
    r"""3-BJ<m69P!f69wyxm#K-<ymRNn_f8ixAbO^`@p%Map&T8!+Bf{dD>Wf0Bqx|QSOYtxRtRQ;;>$pnSz*5?Ru4(AI0P0Sfy<5$W%=}TN-MhMU=ri"""
    r"""Io=jtQSm>#)X7L~(_HQ}vhs`K2Emyh<u=RF2Am&UC~4~7?l_Pn@`f#JYz%+WyD{T>K(Xp!3`r_*Y@Zyzzar3&|09yX@z3xV?>jr^CqkcUswDy&"""
    r"""T5*91%b#Ge{7MB~;&i#36Ym$pvVbx46!{5-O}3h09XHOA5!F9Mbh=I9WWu}^)q3_K^Gn{>j6vyiO;x0d6B$M|B2iVcAf*e7&SY(H36U?UHqQ*6"""
    r"""xiPir8wR?CmVWCDtD9PP<))X#H^XWnwl?-j76eo_n-wRUKyt#oWU>is`>HESxA9E4kZPT9j3zoROAaRsBZs^Z>WW-jtmq16bJOTS2co=jB^TAO"""
    r"""4l=9$XK2u3$;<}zaZw)u{K0pt=uO6K=2zjFYO7{7M-Mxz^|>>ncpiz*(#$^w3#!BLQ>57dsx}NP9C^iJ+r7FmWG_mirscd6yTcW$i6czH6V0pv"""
    r"""gdbubyy6|IQo2$oJB*b?sG&oV3%mJx4Zl+uZokBV#f60!pCN{WM9mdpd$9Hax-uL_)H_@X+5vsN0aN0+aTgpWX8>J?bNZT}v|1`a&Zwtdx3|}}"""
    r"""g-ymo4$E@Tjhpd^BQV7XBz(H6iZ7`i10J}GxiLTB^DHj`+9y)}2IEasNMnnGa=ekEy!#mV-gxV8$6J$}fQom>Th|4%6$8P2R8`S#z$NMRw?|bQ"""
    r"""2Ddivo}9@&N02lrSj7UO96?`7+!A$l>+~O}Y(exu5$%<LO+)dVDdLO9piYqK@u5?MGAN&cci;=DRvP7pq|w0!tP<TpPeaKN{0gb2RjS!6p#c$5"""
    r"""O%tPsu;nWv)QAikChHmo$%>(dZldUr?Q5(aFOCn49Bei@G?_9Y<T#8j=O=v_RQ;6h1KSiVB(iv`NDAWKi`*s#3$*_ZJ}_O}V#k=R)2mylSkez!"""
    r"""LA9hf_fg4+<%rbHB_bNcaT%u0oayN>(nn`@7}l^7ICu+G;r76c1vgUZou)mF^FV-&uDy+{-;xJ_XLrTg*9Z{H4iLiUg4HNGlZ@Py66xZGs(L9g"""
    r"""Vj)v%Q5CE8rFbzVX7V?=Gp=CM;fNj0*lChAkgjq1E|xG3m@|xg6z{>qC=}F}_o$8IR=yj6>ra**O(P5h4HwKdP4|Ux^DXNAGXn3kvnr4|8M(?5"""
    r"""UJ$3@U};<6o`_jR>I;6u*tO@Jx$rh-e5Wd9!%v*S($3Zl_7K32AyTd>44bkZzsuJH#GH%p+@dZyVlC^_baEJ{n<myA8l1PuAzmDE2t^zwxG7Ar"""
    r"""T^x&ZlceB;(60!K4#Ip1&^bWLVX>o<O~r%F3cwILH9FZW71_ZB)ORxVX(T*T#$MF0@gaz#vh}4Zw92?q^>1aT`pQk{{b$t}6xSFir~(TvH8N|("""
    r"""hoM*cn;b&i1SSM7rmI%EM{;d>cg`*%5E@?BH#5z)n%M=TB#%sVT@>3*p$Lp{IIR4g;_5~2b_iF>tHxf7+~r(8mS!^$illUSNFyK+#8>#Gr6O#("""
    r""")SRdoRCr~C5*80<2!*ulunR~Hun~*g0Ec#1Bu^5?r3>w%+#F&7EZr6rLRWNv0f@ZZ=$K{hhSNhx-e7;liARTX0WauXr{$j@8XQ2EltM-daf2E>"""
    r"""N8sM!t3r@PjDJiNWij$x<T_+Md999LA1j&sEME0V9{MW@eA8lLllhZN3&Z8#gwZeOQxs)#xEa$H7^7^&`BF86pH<)qkUcT~h_E-KVauDDDA~q~"""
    r"""EJm&6X7ybuuk8ycq0Utw7oBcT)bzWBPvif>viBhWmEHxSB({(bAnzoHi;X_acP3-3(8;)LxIkYm5QgcKcGeF^!6}}-rWlwlA&stW5pl@uU`;R4"""
    r"""v0u_(54@7wIaP7dT-(z{gF@g{4&YTY@Cutt6#6VnjWW;}v$Hq*?1H&4S=IiXz^i896?P;8ulN+i20a>cp-N-g*Y8)3tbj44aLXKWpNI_n5%|+D"""
    r"""Vu~rd+HM9=28%4B3@TuGUWenq1jnY5Ou_opG=Bws!A?==*gX_SetzxIw8cF73R01&-TpB*pUG5bKjb_!XT#{q+BvlrmD^^`%I4{L$R}^L3k=YR"""
    r"""CKJvEID#lDq9F!RnuRg@aaguZb}TpmHg-~nlLL!qHn@5{7&N@n=e~7w`tQM#R`}gy<Wp;Js8KLxFbGemQF#|?RLFR%0N*>Pj~Qeg#BX8oG-WDd"""
    r"""I;>>~>e)-sbn~(hLli}ahvD{@vhg(csz7hvP%^KvWsg@z^5haQ0k-}DJj^Qys~(CHz}++yR9H#2Zy~uZrIZ*eTEilM0wd6A#Yqjv<ZQYmc;z@o"""
    r"""w7?LZYRS`Nb=Nopj$cj6=bU!FTh9*x-n%xa#nyuWa@M0gG}$eA{V)h|$igsIimWjBiI@62gpiLBRahG7^jrltZ%%&sX3o>Jf0N?j*CQ!e=C=Wh"""
    r"""%R={9DNTwc1R9Q)RVw1FPwkP1$;N|^WWLB71d`WYTbD_gx5A@P4TKxh9m6nUocbHLLW1>^<CbDITImkcJRLxeY0_`h5^#0gQfo@hna2LISC1ah"""
    r"""VYFX2tFWFPp{cUN(3#BUGcvpMs6?qOIw~yt#}Wsj*f6u`rE@y93@ErwjxIIxWn_U=6*VTk(I%6`6^{j=`+nfDAGjqW8aAts;MJVFW&{vRd_WVL"""
    r"""NmYCwT{l+ko7kPr7LIKxUi6gQJartXdXN6Nb4Q)+RY|@sM=jkfw=|V-BiDqV<xyi3SxIoVy*}@J(W+E^8!bS6T*GD`0%HS-Cq3O1QW08}xoyGk"""
    r"""_T@^=(to7fxnL|5l$Ky^S0;ywaqW}u%=(o<4V+9cGfgLtTqvdAj14ukZCgd&^DLW#s?tKV(Ap6`bNE+IBdwif{Ef8~{<hJilF7}R?`v55mj$*F"""
    r"""fuvYtEoKR0g-g_^I6&6qg0t$A&E4Oe_iG$xvFmoLGB*9R`Q{Av<*j<<?QfJH%E25@|28bfl8|s*n~J)K_gp0kU_WJzg1JuvKfCx^#Bzn(oWjt0"""
    r"""7*C;)OAD@nDXxL}QfTqZbuh=*^6JSEK}5BJ$%!g?0y@A$z9b;g<fA%5y;-pg!Q|O~MR0^qbzlE46+x=<wPdgV5$OfEkn2AJlZy0C#m^A#GcI{<"""
    r"""Nly6S#3e^{7zwbs#<mTG_p053W>HZ1{uT;vG>c{)v+~J)!!0QI%Mb5rME5zY_AK0!;BU#nx4zOBsX8~7EwwMwZT{s)#?4r+R~3cbEW7CLR(2+`"""
    r""">s1T;)!xm!h7d*^C`p5=9dYXX%m||OY_!0#OmGC&A(-sO%@PTD-LKUOf|ctF`|*Z6{pF{Bg41#&b8FnJ+=GDqZob2Q>5uQmupIR^zMdg-q|K07"""
    r"""Zw#4vGi0`Z7enSRM>Cv~tD0xlvCO6@BSV&TZj!3<kqsLC?)OpZvxlxS!}Hxr*97tuL3^s0gDw%(v+9-Si5v;IvjlliaA_6W5N7$b^N&<~*~Ib;"""
    r"""^$~^>(NpmxZ)egL3+OGia|tlhF5eU^Y}1rXs@>K4T!Qp^TJ7hL756Jv+^6SVmAXj`0XETd%yF~sBzC|2@-ZmCd{ByVsH{!l%|mP>5Gt(ar_s7k"""
    r"""@Xv8!-zv0kROu+?{mKWahLh7GEboqa+$@L5TD@6hap`53X@fCk*t#tCmu+ESNS>G0xZS?g;`=wbedNwvjShg1a0R8@ELWpnTPOC~I<Z&1Suc--"""
    r"""xXqP*ExWGcCrh{6a<E#0OHGb`Sy4US^v=94Cma`Z4uh{MzM>`cYZo)rN(MJfV@1b?LV=f71l-GL<|$cnbO#rb9l-29cS%)#Me!p;sIfQ_4nQW%"""
    r""";tD!0jy=SiW4SD~`!lM{08mp^`&#HGFzKpaMbaVwcB1wzs(h|%m_6t(k*<I4#|Wz}hSf^25ztyXu(uer1hR*<ToGSACI}xCo_eHrN9V6x%5w_>"""
    r"""ye?PDdBZ6VkYM@LhLiS&Q(}WDZ<j6<RQ}cmQ+4$41_R{dYhhtoE-c*Ji5W~)0Icn#ye%xewj6d!-cBO2NLPw?-8?1R7&ptc2Z)!5g2+`1WS$Xw"""
    r"""i^rPV<uqBpozw%{HH_k6=@u8$kRfXku*cOSFKpzpN<p1+kn-V-{A&+YiDCCu;H7Tx5^I!_j>rmo!zx9fWoy3;t1wvHEEAwf1p}n{lq&aelJo#d"""
    r"""c|w#AF`rgEBUGoP-xF+RiG7zaI75+%=P4U#!@<r>xuT6J@L>VL;GzPbq9tR<$kBmf7{pt(!z>MltjyX_akoJzsR}>THhw4terN<yH1|MBT^P$<"""
    r"""o0}zW9nC>R8N3EjDNPY(D2<-IW-+;nrXvVas_l)C;<B<w0N~8y70C4ru79z_`Tmp1KPi7g6}{c8P(?3W6}|kvD*7|ge&YS7hQ#b3Wa=Zvndxo;"""
    r"""xs$~%M1P!(I~`t<i!)w4lZc@`%~J@+rI}f0qL_=(%4GHvsZPFIUh7i2S=xS7!dEp)$_57SN|^J2h-~Cc*zYqx(F{wcNlK{HgLd~B03_4Hg;e}>"""
    r""")kq>S$SyqgYhS@T-B*;Z2}+85O(~|nHMKcOvry9}@F$VW_@T#g4q#awsTo<8Rnv;EOT4d1o-h`y%R~ifS`;T!EKk2^`PI4iqB3rl%Ia227Jt3E"""
    r"""NE@CHpU9@~wvkAI+Uq%{u4m7Q!Jig*OHwlEe_32=ULi7tA3Bzx%_}K&rYmHY|MQxstA1e76-kGl-I8}#_3W-H$z63_#5P`-lcYgpa(rG6@ZMf)"""
    r"""D%&;t@<6F2a<6o=+=gIi+Ll{0jc85E3?bLHc4In07*B-8WK5agPojE3S&|#GO8NjrMQ%a_2e+lhoMS{|CY2HTnx`=l5n9(f4xw-z$Wcsj;3=Ap"""
    r"""j0!9i`%39|RWa18n(Q2`8bPbIUkP-lh3ysLuUf->;7Ur)!s?ZsP!_An{$<Y9PrGdKx4KjLohGJ20@CU*O95R3CMP!0l71zHC9FrW3N1?=m(XGw"""
    r"""-^q?fvT~IZ0w`z6a-6*Z*W`4<dxH@ReBZ8N->%^b*AVB=W7#!q<#jn{ET)ck_7kMek5$CI>2rBzvO~2@`}xnA$d~GM>{n|+S4Eh5OKv~l@N`I9"""
    r"""`;fNwA#LqLT3Cd~>5$gmoM<R=Unv_gc0pQ|kHst_H|I}c_vh%$76qgyRfNUM=O|6Z#cYTMvtm&o!O$k_T9?J_=#)HS#N}Pr#lykSlCZ13+C~h)"""
    r"""b)sfBPUwiHk>uX`6XdEcpSnTxd?Gy=8Vti*8pB}?oW+(|=uy8$ehMW!N}-jR&s(INY<!jHw~F%T`ZjPK`Zn;Gi;RBN*KYnb|Nd$IU-n3nG;s<B"""
    r"""g8zH<%u0TicC%tA&6|~sJc?KR$i9J`b_Az;a*?i7(Q{YSBv(gsuT-hfp0z!02}eOT@f3NY@>$&ozQPh=vZ1P=42O^+ba$b@gJY{L3U)?M_fs(Z"""
    r"""4A1W7LWR6`E?AkY2$%P*VMx=wv~P8BXL<Si6^q24vatG<_i-=3?o*&p6~O`3M;mM0wExVcEUxd0`Vk?<LyO_&;oS#-OTztg@t(uQDxaW+m@v9`"""
    r"""ACkTiil1I~pImn5QMiIf395S_cvi%J%fM9n6uOshpPoU<Ef+oMYYml{@hnfke-BO6!O;0)WKR04f^2o3Q>xjlBpA=+CNZ+SIaCMgCYkOOk*^>P"""
    r"""oifQy6u&~jql9(oHF~4(-bhZb8nE507&#*agKM^7C_rL*74Ra#$bc_$@V@5lwQNhZaP%@=;H!*0<(q5w6|m;{nx{8T^x@A$5HceOm7SWG=QjB!"""
    r"""w&i64O@A{vPixz+{^&Y}uCPKWi#0mb?y+hX0SH`OFCBYz01kgZ_xX&i%~*U?!aye-iej>AiYmt}Xi+iot7|!C2sYoEu79&g=e`9TD=((PLGLP{"""
    r"""R8?UuG0d=75t@UrwUS*UKnmG<bq}wUC3KmoKaAs9Q%NJ5H+H;n?S$mw-YyLn=960Fq^Z6InATM+09kioem^V#wb=t>CM$I!{B(tpnu%k=gFqJ3"""
    r"""1^wxyJ*y>iP+*T+o|q(T=*t_(bP-B-Nuw${$s=8xH!fJWh9wY#)FqMG&s?e$ySYADQ;WPVHDWg?3as%>YFs01p{kuFkrd+Z<z{!GaS2gTz`iS4"""
    r"""&zedi!~s<W*IHqSNQu{Zvov<f(s**QVwU23Go`l#*6}JacUo-h%E50wU<{Nj&R>BOXw8^XF4zF3O4*PW1y-t}X{3ReE=3l@Oed(7or}B&>yd`R"""
    r"""B&-~=xR3XzB$Q06aVY3n<s5)eNh*lR%^`{#@j-QKtr9Ufo%N6!#PxF6&+A{|{_fkk{w?14%;8+xV&+fIC3M{2Tp|x8=W?ZRE|;82{Jot^Oot++"""
    r"""LOYj$mdcp{)}+dNvUBNQ^Y5RA`QbltV%v{H^aX3fm<jz~3J$%)Sn={`KfQ}^5zvYj%CuO7Gvb{o!s>1|LP;2M?cw&-Ob%6NNP<s)g3Vojg?Z25"""
    r"""ZQAgz{}V4m<{|q?syfr(X3359aOeL|G)>C~(a?+WD$p<c6QLwxIkx2%pXp}Ze*Wiw69jh%5HR}XtoQ6<mO6mje>odz%jYbM$5nrZS14TM@Ac=K"""
    r"""wRc~(q!%Eksal%EY*08-cjYbJkg{?AQ!HBbQq&>9lE23&h*O16Lk@}cCH^-3CLz+g3xhUIi<;!-1ETq!k6K4DL{mfrq_-JfWUq3AefpZ`@$(0Q"""
    r"""<?Atn&z9WC*4M!7pAUqVdO~JL!=t)LH6_Q)I$~zcF|!^qvueGI(Ra+uO7~<3&A|@Vq(JDHnI$1vB2=UDSblQbA+xnZW;^=R_Nu*Fgv>fmfN(Jt"""
    r"""G6UO}oaOG!5}!j)b{-n1QslM}Y7ohhgpyj561+MZwef@i1M;JiX(tZ@v`>c%p=%X5C&8~rvs1=vvUXg*0=H_Ao?4SjVWF}lbVXH>M(0ZOE1Vt>"""
    r"""TuCG!qTF{`q<avvJDfL6lU#Qpb7ImFq$ERF1jIMCHFFC2f^F$jCR$CbUTJ}*PFH30?<#!N55vOg0;&`W=1(%dyQaQ`lGUXW{wqWiw(%II_*dJr"""
    r"""o|po}-7Qy!v(Bx!oh9WGmU;olN+)xXHbA*<Y3@Cisy7P&+=9gA9M8MSsPH4jn(JEYJ*CL7BG7(}(X~fm6EIvXLg5f?eUFy>r$}Glh8|g)+G0Rt"""
    r"""M?6OUiWq51H!J2wy;+W}v~;sx;-qCB>Zm)}*o-<VksS|{jUnPpD_b6!LaK<7NcR>c)%#>JZ<fm0XeEOQRAV{Re6_l`T!&MvmH#(G+Ifm4@s;b{"""
    r"""OnAOoj_>TIX}h`l?oJjoDx|anRcmXMTssDKjhB01syMawrT4&!v9Lk_rr#`g*)?vKf4Q!kl`T3@$K8zR*omvbyxlL+=a=Gfk<Xn)S;=`tI+rLe"""
    r"""WCwaAzlq%fCS@zmPL@VL3DlhV9s;9X?YDNNe2iGf$ISv|>!)WVJd(z=h8$f*ni-+ag3-upuj_6p(oEf3ZtJ)LEMN09!jJ5<BnU-B-pO!_uu|KR"""
    r"""_pHc!kH~up=DIJ=2G<>B?~bzPh_Vk;wD}I;fz=&luZpt6Uv-pyD9V0LEbm3xDUT<YraH>5YocZCFU)lYRJ&QXLGshzkeGP4dH!`ti1PU$-fE9i"""
    r"""Ly<+^c9jC5s3yq`bWC=Xo8{OodVlvPf(wV(g`@y*8S6gdOuLK_p^<=D5SoqV0x5W%VqHn;4PpwOv3%IY1GM-)rS3Q4sI`WPkB4=5;`~>4wlqb("""
    r"""5<T!lTAbpzLpLg?zj~)Xb2{}w3`UM~9ZgixUpS1>k+`4`@GN&i;F(i=iTG};fDv^A;+TmmX1*XBa36o_FpXfhh8n2e2o_^jCz&~m=hYRB3I7Jx"""
    r"""MbfD&o<`6|J>hdet`TPpSO7w-JWN41r;Y@J&3&1?j5#@;bGxOjNEDFbI-PRZQ^Ql7`93C5?k2^RVd1xQY*<63_P(FfG3N}MPyLEGC|T0{d=l38"""
    r"""Osh#sCAkSOSU5~Tyf=EXZ#k3d%zrb$Xd+1xunuuZOk0eF6OxwA<4lVT5H;!_fnXtj@ibi#u5>J)e5$q*U4iAfy5@fJnl?l&@6bjzt{#<D3J(C;"""
    r"""RyD-=Uo<_uP(t={lNu+EXQDyE+1xZ>BMxySj!E)UNo%Z>#}M$Z86}_+9r~s%sAMo2ao?3QyGMeB{2hrB9X$sF59{JVHQ~B=(?m59u=u>)T@on)"""
    r"""*pz(U66~!J$1UEdLLv@i{8Yt0^nc*}>L(fe9wv#1Vl2o+u?FPg3<G{Bcks|)&Qu9Q8ZYWLA7Ue8n26PhB2ZL59Wh`f*4#nY#x)EpbPEEZQX}&5"""
    r"""F9|jhWJ$e>8uiL0SS5IZ8peo=XTtBM=?n%1FUqGCWKc_Ww8kDHR!~$km3J4DK!II&u$%SpVxT8<pRg*!>(g|=q`JZX$_SRFF1{tK^!g6M_e7ju"""
    r"""aUBNqS=P}5<=YwHKoZ)d6<ov_$5+KFQ@P`lZ-(mIQLECd(+c=H84Z<K<l<CxB&S8TRRnIhsrKxY$zgSHum$jPp<(G1P=Zd;dqHm%H5Ln7Ef$iI"""
    r"""^vsfyByvkGKphmI1&h>F7r@~!TBRpBnPCmZ2KzLf*NmK0UoO#aj67zpiqLOBD!7S1xQbPaRoL2{z$KRz<nA{Ipfc1_RRk1_F34BFVgZEpd#!fY"""
    r"""#LBGw7x9~h{gSShte~wZq_>FUZEy;38Pn2_<yACfH89OuXkM9lLAmo>L^X^>(5C9&i|@3ZS!9_{@#_et5z$qL(hJ5Wbs9{VEeLHP<phhPd-Ho$"""
    r"""yJ%Kja5jxx6Y@YA#UgSjzOKvfGz+LT(|3!J!)f8u>WD%$=c}XWznZwkb=uqdb$jf~G%_TT762qX`V(I!VhV{2YL;i2V3K=ABAgJ;Mik-F$GG}t"""
    r"""#dA=mYe*GoR|m85VItpEu(0^&AgJ6%;2c;Zy3ON&*M4JEseA6_cSz7wOg?KcDolH-Tp?#r<@WG8vpD!j6gcIXHkFYw5V@T2wzTfrv}Q}Hv{0-w"""
    r"""ktM)tn;=wJYUaxtd0)-rDRI9Md~VeXJXwZ@2>+CZ#)ZZ1#Q5kXiWV_})oU3aO0pO7oz6SO3;teLJS`}4Y(deSJfnbnF$rstkcjCW9<F=t$(&Cp"""
    r"""S7GS~Rj-qPeWsVFhr!+&%LJGsw1J(8X)}_*Vt(K^s|x>@=tF8!qA#f~<sHqPy5}#x-}(wFZ`MLJ?y;gJrsv3Lm`Lb_7txhwjjL<DOs3(c%oa-@"""
    r"""sX1$mO<-<FV5^mONCAo@cxCzClJEOASP@JDSsHZPwy)K_W#9%yM8Pno00K!OQX?p!sVcc0TrwiG7-0fAaHy@oOjHr1^3{UgN&W!N%Q@nKLi`n_"""
    r"""v_+G=HH_IeS9bWRmS*p+nG~AsOlHrfja58sXcLr1YVal{wH0Ypq)d4aJbrbQ-YVwZBIw|{%n?=N?CimZ$-Stnc*U5Eu1Y(;3c=My|BNi9_~pr;"""
    r"""kAB6xb+KzRn>NXyUGQpgH1uy$)t=<7S!yGoh}>dpkh(KZKd-$rV&I=CP^2{vi}{VfchiNz&%m#c{%aoZu8<sf<-8U_=Zf&*Boj4>863ze5-ioC"""
    r"""8wfb}%gcUn{m<O;C*q0v6%}x_KwKocLn{eE=V^`-g@77`NNnNc_xvj}+$M3|Hr51`T_RdsT#PHVeeLF7^Y5R=`+-c5g)(06Qbh@SL$1&)rN(Oi"""
    r"""wtDSrE{MVytYqR!R^j2i!s5EG&2*a9K&+CY<y^Wp|5oH%*>E<K)e0VQIemg&qz6;l-C4LtK<kgkM{xG3Q4W`VvugMX<kd{#-;@SkQFR@v@RV#>"""
    r"""k_bcAgIk8?&5F#V(`lGSs-@$>C`p);ux#Eny|yMNZqkQa;`=j0w5j}E*aEMELt_uidEKnrbN=*)={<hsV0~+1k5)f#CgnFnkU$R%_+z;>+PqoG"""
    r"""pT(;*v*hfS|J$$pdFNl>NQE|GX+=WYoSV)&k7~81yuTus<1bY${YR8Yn`rUg=#IAf%kG!oZ||@3<6FA5cMBnnWgZuhEw#U$Y)O_-axef5SbGZz"""
    r"""ictlDi)bQJ@F`IbAnOF^rxx2AV%8`rCkf<cbn7}K2l-=T@A<)l^GO~)%Eu54EyD^EWh#m;1=RR`9FEEGG_GKHV%cvpEz9pQJk1l}X!(QK@#}~k"""
    r"""pQ|dJ;ld`1?QGVYrST84+hb`_PWv?ut}xD}>xpTG*eQ{F65EDivH{B>DY%j)a8d~^oLs|HY-b-V5hei(szwa{povoimpmlFvAU8ER{=BzpR0By"""
    r"""6Wob|BuNHSv5>r1hb;hxE&d_7_=Hx(G=emq0^bPd=o$U6ry<%dQ)GT}Zf*&5acWu}rrp@FS)N8#pLP7fKKqJ;-@Zk1T14S3yl{1(Vb$+d?xxA{"""
    r"""989d<0ZQ3r(N3%oX+>v?ciEzb04Qg$R;#WYL1!_|muj+nwjXx{497B}{s`x)6#xWEN7*Wj)XK7KRIWEmE0J^s3K=rB63s4lDHf)#pz=WY){P7o"""
    r"""b+ru=@PP?D-_paWx`(m?*jb1z7UQw@B1KV$XKA|4($!*?iuQm~MI-R>O9I@_pJs+QruZZ^RVPkI%OU&+Eh94mb)@+gi;0%Qo+ZpfSe8(bgFiZ="""
    r"""`*B?+N!ROgc%m{b+xxT>jHU*6vQJwj*MO2=QEi9*mLeN*qzE^d;$cfOrQH0vHuhQOSH9VcOJt3Nag6sIBE_OgI))=r0JGf8+YRuXe>G;4;s<%C"""
    r"""ZlR)7rt-3`k6BWZsn%4s0MryKcDXc%>elRQH!JzGcohK~#nR+9V>VG!utlifGL*OtXKe`+W`I_>-d7)E5v5ED-j&|>d0)<qY$%NRZFo`N5f@l$"""
    r"""&S!{V8;-`T^!oESny%5_>(2LnHXq}+f3~M%#LwoN#Sih!+lUw^wuNKfI$gr@RPLL}@e|-iVNnTq329-Zaf<GM1>hUvdqHL!jP{`bYlU=?>0if)"""
    r"""bH=z?mFN(b$S%XHR#e<kjG43yoXm-}V0<-EkUh5A9QN)!0W8A96!xatS3L>D_Txqf5{p=xg@9uj)^m5{EhrhZS&0@?h`<U9*rbVWZrtCWxq8ME"""
    r"""+Rw||%4!Pjx6R;XS?Ctc-3ZPU@E}6_dPexfZ$taT8q0XK)a5>=!MgSTPq%c)f2<w$Gg6df4Dy*oiSQ7&n*3dCMJy}I*@$DRp@e5y<V_=Ppi?mG"""
    r"""Ds=QJ63_uAc3WDH@ToKph@?gYhDCDKmuwc|G7V!HreQ30g7cJHoM(yc#45iCIdDJZp`^NChi-*qj<+0g4>z5%*;snYuqUq&{@{1$>Ibb;85@0_"""
    r"""?CJC*pNe9DpFjYnh$j0-&3YRA=RLU=<|NOcu;3bj#9~O{v)NsX<8*US8QG<-RJ*eJ3_pFziT<6THa|)Ag_0l)kuYS3lf_j%aJf6r@W_Bjf;Fki"""
    r"""c=_JxDd}l2!}i&lEEhxCtMY;{omg|lz;3fnL32Tj&+*;FnHXVJMQ?PGdW^au&&fY@+Lqet7b7KWQ+jvpq&{H`7sE50j&L?&!YcNVG>X~G`2RLk"""
    r"""fvwu8h&z?-0rZ`^=#d_<rWanHzfZq$L@M!0@0{4GeBY&TJFZ<fEU?~it37?>#r{}c>=RG$U5Kt{56_yy>e=E!vT$yIVzAE=w}5cZAFcmKTOTl}"""
    r"""A!27{!miCW5!UllC!+PeOvt%p<>t-8_jZqzo38STkN`^zxVWiqetp_vvzM9v9}xnvNCe0_r4oVc)nh7eFP#Wjf-x|ckNhM#p@z{j%n!C|fjIr{"""
    r"""(n37b`wKC*^}b)nbhK?7?+Rh?Lp1WSbcK@3-BMK=4xOVbN0)2RzOz)Bt{((nSMmNxZ>Gw_P#rQW(rScVmrsd}sFXtdf(~ep5hqB>W%RP;GRX0#"""
    r"""v+t``{PP6<r_c`1Q9^K@(3vq?QBI>7j3eL8szHA8GMC%&dH(I8z02F=6~QtR>TFAX6>%LZhrQZ22>kUE93Z)fsK?<cCT^i(vAewHtns$VsUpge"""
    r"""1n?AgXC`e3;ZrjNto_+A!V80_PgtWR@ph>NKSzl&*!UM%RlK$y@62q;)~!U&6nza0-I6dOqHZN{ygam%ntqAhfY7LA-2pf@Y}{!U6p&&dl%&vA"""
    r"""aUPEdcpSoW@KKU*1IkF!(Y%tY2N}-7Ix})eE29g#YL1$S+3lBVvUKAlSzfV*1^XB`nnG%;&Ima?QV7lzng43q3uYP>3@<Jj-|OBbQFTJR6fq(v"""
    r"""eEa0CKBHiKrLNEKd#AVICDO<BZuF<#EN&uzfSbW|dFwzm>9MrgJdiO?BBQ_j=~~Bl*=p8*NU`Xt`v`s%Y1J73Lqd%I-6U|oS;FdpTSw=0(lH>{"""
    r"""vo4?4uP%HCUUhJW_55hzK3Ma|RW)d^a8+)w14@a@)Xf+xGfJxwH^$1jQh;w^VR4z@$l<1px;JdTgP@${+r6K~`wt|pVR;-trLHX$mTCcwEylwo"""
    r"""p%}dS$FK}`5^wVUg?kuQwyo>D{;7i^BVS>~vFEy3ie11`djYM>YDnb>X5KLVrk#eb3Yk%35P8Y!_8LpHa#Z+HdzI_8y?#6%pc6?S{@U;PYqu5c"""
    r"""r~eeb1%(yWUSS~wo5S?^r}hQ=x?45i^)FuG=l><V6qOmIf*KD*O9$E!M_c$5Zj9^Af%fO`Jfr%FJGww;IV_frSIMUWDYgPchEASaFMH5EYKEL)"""
    r"""xDtdm1E7WyAAP&|LTz8U`nUY+r$Y{$q=Y8<@8`Nk<hsWH0se{kgjZ)e@Dnd((O06X9E<-pLlCS>6fw_dJJ#3n;9Z%@zI?KsxPdjBfavXJeGOP9"""
    r"""|D66ONH3o-7AE55V$;OAf%@pG;LP^b>hT=0dg;BiwOSEX;@`^1`#m^5_*z@%FXLk8`ufSX;x0%xrW?aO(l6CL!o(r;xt2Z*rcKnJ<uzw=6Yw2m"""
    r"""`Bwmm@mGA+g=AtmBNjmCAxgWDH~y00%fsX^8k@`e;rUZHc6vR3RJeUqxcyBPZqJE8=9e6*5S(z86Hco^8!<6^Ox7}N7ES7a@@ulv$ooCI{V@^!"""
    r"""mvOOkef?w$hGI@u-<U;xVvfNi2L9R;acFAdnj4M)tMFJ^49CM?@zpm+lPJd$laPPN$%<=vvNFzx_v*DLHSedcPjO>svVKt8{tKvWpWY6+>bdvh"""
    r"""kUfbQ&Ufqi>FKrl28CMgC{zUMg+d*_LZL3BP{*%PsMB;HOH-8r0?Y^<BT&};N#2P^fWW6JhS#zFH>6E#k26!-(xz=on<5*%cD`i^WJb`b&PuBp"""
    r"""Qq1SvpwkjUqgJSGJQ3m4qAI?vIPN_4TNtW^Mj1TbFjPFMV5rJvvV`$hFjQtufZr3Ejk_9qso$;9ZvE9hX4$`DmT|r0MoUvv{pH1aeti0^f6TLQ"""
    r"""JI_#B9z6zADiZKkj`h-G<71}%D`pxT%M}`cH%q|+DMpNS`fYy9v~N4p$V6x;<hWbeB)jQNkF5{F%&(Gs1$XR2Fg%$<u&PHEzzI|qJh-%Wq707s"""
    r"""5eibo8AVixVzg{QY7})D!tB$Oq2)kaN<|0xtGV{-u_Orl(7}n@VAqk*ay$--npUhaQW!+=k0z}p<+%7n7}$PDMnRKBb7*;o9ijTOMIvEY|7W$E"""
    r"""XwGwpT_06GUzqIQ=i+@Lr6wIitU{<3hmjRqG&g|H%9+Ue9C=v}FD=quX*|5Dbi|ttMHgr?7T-L)P+@?<#2;Hd<~DgWi-#Au4pjSTP(3cg;l(;{"""
    r"""M1JOs;gz&F#Y38+(?NDbaTP{~FRo0&4!5@*f~WSwj_E#!*AF*e!Id4KVBxO8mr1BCYdFYPhS0xNJe3!D*LkpzN8WVz<l2&2C~#w?fAX(!6JGvZ"""
    r"""Sd=vef>e2<YOdq*zO;$dHK5a(w}t^M@~&zWA!dU(m41Z|aEfE*N^!U>ckAVt`8I`@^<|L;h2GK-?pfgX9Q8(Hx>SExoVFe^jOx;&dZQBcMq*>R"""
    r"""B1wiZC=!Aorej(Kn=48ego(W}=PyIkB0PPuRBxmZcJWekEKL?zL$dVAaaI))wJe+mA)+cIf__C8ubvBunxV1OM@hSosJ&B2bh*G2BgY=1yeC$2"""
    r"""VsPuHxfgezE@A0RNpiDoy__z8`u@f-mp>f~Mv3Da<Kf$SITn2W7|GvcBqKE(9R*XTw)tYcbkxt^-&p?IqtY)QWBJ>x%6*@Z`nX#@A@w&Wq?_j7"""
    r"""_cE62vMVUBSvd!Iad~L`p|t==2brp<o0!fJ3sxm5{#-V6-sYbilN`RhcD+tZ=Z`7zO{RnrZ|ZNFb@^zb{${%A62oNlcVD}|c`lvHhB~>Y7gPO>"""
    r"""Yv233e0MXeb9_qHA+V!~+}ly}ul(RJqp(dJviyZSUrj3(Fm;@ak9u0Ck?Y5#`X-aAr_<HxbagphT~1f$)76J4hRCm*sf!VCHIfTFU%I+|GhN8%"""
    r"""8iJS*ivbaGSuKJutJY5v#gkRYMv=C)7*ng%kPs5#SW6-6=cg;*9`l2|@{bqkLEfueF8^9Rhb3e#g!B|PYca`am5Zfgi&_GSiHu_j$;Al&bsz~;"""
    r"""2>n)rk&Fc#jIv_3crd1Xw_1qTXfOgvxpJt^9ZSQK_~~{VjPqkK{^7w`V=&UvaLdC(5JT%`32K}E;9y+ea4>czKeZ9`zBht7_C~;1xHf`W_C_%F"""
    r"""7xH>Fz2|GE51sP+MsR%$%0D_N+uGYUP50K>!3%5b)I|*2i~RLEdv$&_y=}J?+cpNly|;e&mMdlB9S*yNG?mJepQBo*VbWGX(^!Ip5`~O`-K2{~"""
    r"""9BCtD^AWkq<o9$K7{(wzKwev_e^>QEzJ*NQ2V^_fuG(VDA_<CL8^eVP4@jWl=32-%!eXYaFBdC5hTOQv3Z9O~RU(a+qZS!C@J8gUIUsBzSM#u9"""
    r"""?8RgUftkb{bfz{g>%2TN_1kz};>5cAK+(9TtAG5Mn18s!eWe&CIvEj;Ird1+O(RuzqiRfHEGvs#Vx)5PnyJSlHET-i-aJyJL;(Kvnf6Fcd$OQ2"""
    r"""G*aohYouZsUMf`4NX;Ihtc=h|B`EdM<WQk02;VSL9rq55cTrYXBUQ&jVkUZw)Oy(je83|WHzTPlk5u?S`sK!FqfBzzBQ<7WH0~LxKYhzZY1Ewr"""
    r"""rHPcSP+g+w@h)2PE~)_+i4vnaOQ$#~ISD#<!n5uqs76P#p(H3x%H^!cvA4*mr$~Zc%C-x9HoO%JyK{;`oMT6iU@ma^Z}CK{eTs)9&=^H6!Vp(l"""
    r"""RNGOh4~h<(w3;rf3ujtJgUrfxV41K6HQSP7TH?36^bT%B-;rZgC{nE}Vr94tm1<IBWIc9hEKFnd=Y7}u{IQh%VISi=OY)a1ZRT+ofeq+_5`}{r"""
    r"""aq>Gui$#jtomOU<;Uv-4^E>)`urW^2{0x=IKtXG&j7r}@HVS`5^*>$_Te+@Crm1;xkPT5LjG<C7-QyYGhm!e?I5DfFP~mZ`(zjr8|2@IvBlF!^"""
    r"""8JXfpZp`>j;pe+`Pv%oL8ZpP`ZPiVCT=jF;elgYEI)*C3u5mNCWn6>MDtNIH$Ds~8$r)Tb%&`KCT5wfC&&tfU#wziUNw1;+gH?LAq)xGvH#tI>"""
    r"""Z=q%Cy?V1iNBcb6jYOJNmET;#grvK*(rFPYUQ3xA31btt4J|_Cf*{6>xG-u(E{m|jDk>!;BUxDLR>)2sD`#QfP(LIxIyrjF*tctA-wbfV`rQNj"""
    r"""mR_-MRoJ+|zDWtLu`rua>Mo(ZnMFI8C<WfGWU4^~L{Y`tg*D{(y~M2cj+Xh@NVobcq}#BTxdO8)-*FpaU^eU+5okTuR6?_1UpQ&9a*{ViOVkX{"""
    r"""iY6U@F8SPw8-~lXT&9@J^dYusZ0IbZpHUGji~y>Ml8x|&@E&}c6+!Grm&2jJ4}!?k0r6~M&Gt$4vsLg)0vHk1#t&hT7xx&3V%a6cj2vIVTALBM"""
    r"""2E|9uK|V6{j^ftMwX<ekgGHY2%M53fEw56ejPm6fI#59Tu}DpkWXHINKYE~_>Be;lB2_hRH24mEuO0d>FQISI_95yeI$Po0x&z(u&ZU~^EB@wE"""
    r"""rL;I+*qm2!pnDl|>Hy3fH_M?I)q0+Ba*{s1n4TZvHh)5T5r2OyyQVYUth9lQD^`$Mg5`5tFT=UsmjA?3Jo5xx<_Rd9C!o9FxNn|-pwquLPe3zI"""
    r"""K-)Y4W>SdPnl__CGowP=j0#PR3Syn1=WAw~a=p)}@GjoDZ61VW9)wz>Xld=DrKL$zZ`SkE(=hED^`GJ{!l1x($S>WkI|iln@23ab!BMrqQISae"""
    r"""ST9X8zEK~dyjNgiSWAM=&yG3Pq=-EpP2Yp1PZ9e))*WD6=6BQ6IHyn2U&30K;QiOldVWffOY`?&=~GH>YzyDp4Y<D9oGx(?l8N&hV>PNQK7<l!"""
    r"""lRX6wq1f-}@1{5g<v8*vU#dcj<P(t$k-^YR;_}ilh{<%gY%PxY_$sX&$9zePord6LB-4R<VsORb94We}ODM2-#M9W<_p>h1S5f!U9HN8W-5b4H"""
    r"""$LU^oxl$hZQD!{cy{?MLCHmPl@4eY5X}_0LcH-_GKHb(4-J5MOt}||8eeuw|jJvnEdwX;*J<s+j9`SVV58uka87Ek9jR+vjAZJmqpgNu|7k(;6"""
    r"""?il2CIXsZpj`F*XLcC`RG_p#g?s?l7iv^fsG+!5T*Sc<}ACCagqWjN*7)&^E!>8$f{C?K)d}s|eGZ51T>MSxvptEpnQfFZ`QfFcC<9x@IjAvJN"""
    r"""XXO!{WwwA}bgrXK&7GCAuM2dAuG^L)<I09eP+<ktt8e&p)=!(S@At<r*LkuTTw-U4Y>&K>VO2xM?sHucyH{NOxfjswYc0r;!12=~aNm5#9IH++"""
    r"""Ich&5X#eOtX#Z$VFFoprp#6gdQ}{|`mlQC^EirDs96;wGH57)~Vr@BK&lCYsUn>IkB{_|xG=qWz%_iYoV!UE7crf&%fPHmxD`p@GtVRUv7013r"""
    r"""`~DKJFQ5NnX2_3T`zLzs=dYPXD^M-6#I+u%mMh;3L8$u1v>=>ctM{~HEwMgNTF>tx2BHsdhQ4&sI5+;weYpLDe4$U`PiP6TsldWG0xNdafR7xD"""
    r"""w}v71{DXb#^~Pt_LvXe_wyhZM{Nf#2T=d9CnBpqMrxc}5!$P@=^v3CjmTO#66i`0L%&}Zb+1JZSr{<eNkd=UDA;#2<lc|33-c<86S73ypc2E}j"""
    r"""8!Wc#b}lk2&bsBprj%z>ApUTeJJz}cUupP@bL-_BwYuVlOK`7UWYp^2x*v{f{YGu9%(RPa+Aghmv0iSpeXDW&m8CAVf2&dZm8BjO^_Bzr`>mCo"""
    r""")^0Z|{dPgyi}lil^PN@ny{Asvuzl?r7gW4_TQ8ShfAU!{(U&6V)W;5MQdE`8z^H%ZnXj*SW>Fn0<~ME@a?=8(KdrBCn;-sc+k7R<0yTlZ=9zU#"""
    r"""p5u<Ci}T}`i~sZ|pQe+`(@6Dskm~Co)yD=XmUfWp>%h}r%|NQJfV>goa@&GGe?@!LvTu*3VR-HQWZSprgOg|o;`2u<FQ%@w;^s)5dcQfU2X#VU"""
    r"""qR0gK7*;FLLh`DI3L!0|KtM-J$8r?$dk+#vR0rl_4d+jSdituCL)KpvpP~6m3h0v3`z!Yto8zVsm!ewPqD%(vb1w7niZ1iyoe}6i7Mqt!Lkuax"""
    r"""a{6Z47r`?eOI``ihc8|Ud_lOQ;1Dqj>Sa<{T0C8+6{qW=b2hMm_tW+DyQgbW;*i+|Pw+gqiW7)rAUEOMvW0W2g>#2<r#yWFdc{+C3+|VlqHb`|"""
    r"""K{BBnBL$KbrLdIlB`He~0_pEN={{Rj4_(qH)8Au4QUG&H@y^kX04C27SX7C|!Ej(~ahXkarnO(yj??Woc9en)G!$=Mp+yOnW8{OYR*Xa|Sy;1M"""
    r"""5HV;L`leYJn`U8bnuYd;W`UB)-_xvEMrBkMMNG?89_x<Eppfy$4ET4?faRzNEEkZKyEW?BQz^6jJ&pFU&qzI3+1mAD-5n@OMSqO<fAx63((ckL"""
    r"""lH|R<ST9|APLq`7wd7GZ+45~%=J9*ul3HS-W8Nx7fPdDiSF+u~`prDXvq0A?@6+;nizwH&URK`zu0DlY@UM#O|J@@|BS{&Kwlf^X8IH0u9OYLT"""
    r"""j^PYP+v*cQ16*F|B)wQX1djEx(v5#fzke;hqs@<=|5eY=g9Dix{ju)WOB1etOW%KGM5$dLegCHKnT=5(VvM`xki>WsHE2KlOZuL`#wd?$r#!Nq"""
    r"""^2mD1BlB03N46-BgjU1tfZu-n7(H)BPrG)Eg{C{<M0j>$*$wMXNGAwWUQLI9`VIlj*C-2xzXjW#s8OIFJ-cPzk$Ge4Y+%1%BI9jlz!l^=xMNE-"""
    r"""J4GF$t!S3$d!ZW@@?(_v3(<|Ppc@^c8y)>31F-IdXbasN(oTr2%i9NA1sWGf;2OM{q8nZBg0TArVW+ns?3N6|mVib!-Ds$uHCy;C0k!e#MAYkk"""
    r"""SS}?M&MXvbRXNHOxhTta788_HY%baF07chzua)0M4V5_-QS@Jx{d~TMVEs_qN5r)Yk`xz6EtiW*C;<mFtterJ-U0dTA^|R0)i0M~@H%j=VF4Ab"""
    r"""QYV1g@ofy)MV1*1PhAmV{s~vR4L=836?fgqsFw`K$6dQUu(mu897;^d3VLu?{{!HDtQPbs*A33oKHnIPLp-|^4K3>A(cSJGm3cFztkB(zuLxhn"""
    r"""N~nC}Hw83A{HBJp=orGUv~gf9gwA(jxyL8p3K5l|15QCJ@VGpKJJJD1@h(Y+^ZWd!IjW`>mX^yp;DiYdYLl5_c!^?o`6oGj6gh=8hfj?cvp7JJ"""
    r"""9BZxO6$7<n66)?(-gP%p;uvXH^6>OCJqZD>8W5xd_b<6>fO#2QixXd^Qp$IBMGw|g9KZ9WUr;rMewDNVMEE}^I)@Q9#=%-How)S(vuKjdQZ3WS"""
    r"""cb-R(nVY9KQe-4?R81->I+oNw#~hvngM_cezlBuVAk|J$%@cQ<aZT2p%%WDC{?#pOHJeLoP(?P1R8B{Vnr*hC+Vu?EpFdXDziM@DSFEl@t0Fqo"""
    r"""tLt-B;aUm;Yk{*at+S9C^6EN=R#&7rw7Qm9uTcfh)fJUhT3rFxO_GOM8yG8r%^Is~*E-A6POYxU+g@p}vYCU1@1T4%B|j^^-N0d_)fMtZT3zuR"""
    r"""3}nPEfshC88sGNny0o{rJ+Qh$dy<Dr(vWY<D{h`fp8yiG%msG0Ocx~Zz!|!~e5|-{R$PhRZ4w)iqRe))w7TZD{5@Fa^l9T}eXPR&<SN|L$1406"""
    r"""t->gGFvRHiYR7+jUfJ|w#Jr_#iF7YW#h|l%EOR@x`9d$&^T+!0*5g|v^iScM_Y&5uJ}k%rRD8A(R*krXYXZl(S*{KouhoIQe9V}?XvQGs;+>e5"""
    r"""&OSY64Ep?7KKpFEXy3D=&zt4B)AI`lTCX27=Djmg-Djj0XC%!N0;-PHBft_frtEpLZdS~g@;YN~q>o5RaYLg8T2F9%O2U%2JLutI166nkAR6#*"""
    r"""idBP{!S;Ln1waX!Ts50qb%hIn-$ahlcVPxh_enC9Dj(z5gfVp#hlr|qX&Nmo6cpHyJSQrrbxp%1ji#-ErmZ8;v?w?^meI5T72j|x{jDxoy{i?0"""
    r"""b3$rG{a0#5CJRA3zEvwySj^*sU?!Kf_g8YydAC?pO#^y2Cpg%4aBw&{`21{(1)**E+5<k>M4K^^LxGWqgzwH!AnMLVO-qK3Y5AhM<%_CCg;*zE"""
    r"""hU>&7R@8qbRx~YEblt^@%=zL-k)&#WEmlP6U<rk7SQh_4<)S1%){Dj2RC9YlrS$Q=j{Xr@QdrK7rg5|GS<*f~M*6oM>CaAbP8J=fqcS>aTlbu7"""
    r"""zt!Ug^Uk`6r}Q`-zc)^s_3pBwr8w@;i;*_6I5G!So|@mmU*JGiMYs(KWE62=ws6w{6^Y`hodgt$zDfhEzdxpz9_*r(Nv#b_OwY+zXq1KHHCZ3A"""
    r"""$MoD|I**(6GNzFOtQ1qfWnFkKB)QdM)@7~8x~%^*>taRWMOTHdWklAc47-Sp9Y11l4r!TDXugSINhlBm!-F2g@2qMvYpTKVilD*fbO&5$52Z$W"""
    r"""D{D(B+tiGe8RLeG%{_ZmWx8Z#Yrco|GOB*~K1bD8;tKkYALFX;N)(zx(O)mtOOyTdeU2<-uG$Qy=xwP&f&na5NPO)G{QTXIz!^s%6fYl3N1&+_"""
    r"""&>tA5KYyR&^efRd{g>~4{IzH?R?#0zE!N&N*hsfiNadqv(VD{Z2l$oIjmrU$mLo`&>}Z!IDUMzgR$!n*0v{!jM-465Rr{aSVh9>xK;ha-pC`S;"""
    r"""*Q@!RQkq*<<fDz1nILeW*e(lD%Oy(3s>pk}=n&^iuz^e+7PM35P-c*X;vxFI#?omDyp~Vq6$KiW{`U}imj53ZLZ}26g9hAR#M_Yj;^Bgc42ZrW"""
    r"""tw83_LC5%cPyo24>NGF;SHoNQD3d3zO#Jg;11G-fH(>Epp=Kkz=3;@jPK!L!uvy~P%cVt`v7sV@iN%Hj{I^oc6S2YiT<3YNqZ09;+Vb=10LA5Z"""
    r"""I2N9}g2zPEVb2vc*P6@uZaqIe!|GJ~QlwhoDijANvd4<Q(%ge(jknUO&!#MjW1=n|q!3g*M$FaRDO2A<jz;lG(#P^ztD5_Ei3d?^aQOGRg7LNW"""
    r"""cn50`PKcI9>0Aa-i)v06oV@V!WR(<qvh$*s$6ObB1TV|~Z<JV_R@2U;UM##dPkv1Lt~3m39(_6<6c1L#DnaQY1?6fiF&JrSV`vi{kAs?+n5!%a"""
    r"""L3d9(OclPS;&&=eqsbz$&o)!K2@|sV%8iAnxWk%<d6rRpOd43WEYL5Qh$zA-ieVS&Si7seZu`)f<EThH&$jOF{U{%c(8nV5MT=10?kG$-p}ShP"""
    r"""y{(oV^<x?OzL%lHOOQ7kL4UDc#!LHHh&~pgFIb4k=%`Rtxm(5sZF#W1rNv}v)Xm8L0F8Al)xV`zOws5cOW1e4gmuiJYHEgKO_Dc}4znSv!Z|11"""
    r"""3|gT%rMLr@f@2Nkg#5RAq>Yco?_=@%lErToFL^cHEiZne`ZA$+=peSc<>KFDqAte$McD<d$`s-l%Tg$D6%4s2X8R1-`LQ&9&r2g`ND5f8tS1z5"""
    r"""a*Dwa+G~b|O?D9TUx<tp)ynXvEWJ2ZmH${Gt%tNR!ykB-W8KqwV|^^39}DQ09AgoepTRTa2wJ*ZbFM#f+`T>)#P9pKTXxi~>{wg9S)=};WAPy!"""
    r"""6HYvN<rGTr+OPT~mt(kKHn*E)@gPiit*xyZD1k;l*2~)Z;}H)63X=j{;L*Cs2*zQ%I1Di7$Um}jNC=f<DA%(h=>xL$u}O-LWm>*cZk7d$O1fDV"""
    r""">w^U$9!xMU)I?b>?l>!IYoNFVqD=BtVN$xn<{^O4gW9mq+?n<-SUy)$3oNX8kDLDVxAe=`DKd=D-$&2XO-hnC6$x2%kM+_lKmQGV^R<=o<CpKE"""
    r"""Z|Y8T)^)ekDz&^e%1nPl&;0XM=reyGeLD|@;ye_J*J-TlP$*uzVb}irZs<DXc~li}f77Oi>9>*_^avCt655X}AC|484VliZ870znv*cLAf^I>f"""
    r""";~Yh4tce)ACIU`5!3LA=eU{MLWpbp=dKByv^JbM9@@`TNZvw>jtlRfvV1yQGd0(!jcwEV>xi>45k(7f{-=wJtlKb7lH+QSu1gBEF;bMzQ?hw)J"""
    r"""(&eHD_<X|u-`<xdJ+<Y^P6#4a-;AZ={h*!2o%?e(T6>#1x8gz_-~j%Eh3(I~TaBcYGVy=7-E^5He5N{$qN?e935?yXTtaFLb+UcEiLUr$y;4?t"""
    r"""EQ+aweA==W0EjUf71q?2LLa!rL(bg~nLHKr+Nm$t-e}AWo(8olM%)~lJNg)JmTn^_qrRzmsS!8s*3)flzwzLsGLE#mYqrF6+D8F-g;uvVvmWBL"""
    r""")aoXMt0WtfML8r*<JuUT(#%y)C+U$<`P}MJK%SRY_YAG>or9LYP{X*0=U%-0kb6Oi&6+`wpGBGvxm0U)cWZUe5emrLTHTx_((10&YR4QA(&`>I"""
    r"""sn9J2<SjK9?jO?X9!IO2*M^=0{?;g`a|}1qH}@Jz{ZE>Z)Mrr(?U>etZv6}`R*TJH5k~D!6n22PHV3H0wK-BKuD#CCN?~$$m$<exeLzyU&(O+8"""
    r"""-#cq>-`sJJxb~K~HjXB7ZOA}lXhA(f^RiiP8{<O3<(6tnb-bT7>_C~=^ChmmEw0UmG!3m}lS5EL3xk@WX^o+kLT*By3&pkf5!Y@h#I^SqLu>rL"""
    r"""i`0*&bDHxHny7eo;UcfgMZP@Xnl2YPwaclyT)q5k+C^^1MIK+cbL%(WQQfAg`A%++akxE7GEY(oZjULp4`v?4?a|Hc(GRyrn!)Xn&FxVRw?{R%"""
    r"""$79hnx5qTM2as@ad(^CV=Hd3pX7YG^Vs4K|u1{P_Be*@Lxjj}2ZjUm8+XL4DZjZEm9nI`eWb_cX2c%R`f?K0)yB{b@R;b&%XBdh6%WBDjgm=t+"""
    r"""?muW+zBrNo`D`5X-EX|>Lef~hgyn9<6iz|KlUJlc>)kTyd=UTubxy^N0+(g1nZ4>)nr^=T!(vzIPr+JU)gt|7L2OFmGx{DZeTqqQS^gdgGR7gu"""
    r"""I2La@KTTJ|^Zan&(W9l~K9v|a8H>591JdBuq|FSDH~_+&xABSW#^cRzB{E6I;A4XeGaeLsh%IvHxy>0m?4S@Qxu9k|#uv!}AAP}8fG^yVhT4<`"""
    r"""8v@>9S_}0IN_16LEO1=0luJxT1cQL%7Wn<ppcm3Mh#ey<uy*%)x3fqJw?q|}-l-1&U?<&y$C<(J2WiX_^#huAH^;^r$@-Q!2Io)@LPfqqG?}Z@"""
    r"""kX$h!(@ig`bN(=xtfCe~2g}^sU?;A_ckz0R9}mb_$9NOcXdKOvL+nRT?SXriv(y7@!sX>0I;7On15Uo;5rCBy)4&sF^xN3&LgtzTArRROML|hO"""
    r"""FT5NqsF`WgfnW}6qvAVcGZFFu3uXs4f-qWKkcrg|;kKAiYVKdl2Sr0F7VXr$9c1g%fc0Z?YGX(Oy8++q)HTC@!aKliisbje(6Yr>$-F3X3fOY+"""
    r"""kcaL9w$Lf$(Ob`w1!Qup9RoUL_Du;d;^X2`xxtKd2-vl{@Q&#oUXSwA51x@<3uw>JKV__aEk3${DC|M%pJmAfbK-*-w54U@8@R2FL@;_#g|IHl"""
    r"""4g@Gek^x&n_4bgL<$U95^w?~1k4sN($H~%a-P+)*#S}!CTC1RFQyrg{z|o~S21=qS-)t8P33FicM$ek*C<8nQ*@ivhdG-_qtjJB6s-%{nFL{g|"""
    r"""%L1axM()CTUQJd$tVzR4a6PSy*jNz`E(6VS8*O+w7$*vMBLg?NY5>0t1;>n%M{7AQLMn;Sdmhc6L!pOuK^kq=n=)IW*Vad6_NU`6D?Hf(8U&8$"""
    r"""`*W{Yrl7lEUXY74v6u~n6+`k89*&V%Ltxz}<tl&ZV8ZOzV4`L3GL$93n{`=MbJ|}Fruv%=rW_<QusmE^P|NiBWJ&rcJ(J9=_NT5)ZF?}mTC6h}"""
    r"""WR?sI0|(IYS-}u3@Y9y}&3YPO{r4JRKn_$l2}@$Nond2G(ybLen{ot4`?l4ah3}oaH2&BXEJ~VSsgMZ)-(}rPn%4ZyR;zMks*X4nIn$4I@A+Ko"""
    r"""58meNTwb1U@AYmyIhXtQ8z!OdR6^f{aOh<{UH`iir1WeZGSr1GX^3~e<Dwm)#Zzj+@$}ab8*7DQ#S(aao)M#{(3hidwoCHbluqpsIo++N$^8B%"""
    r"""6fC_F6qy?z^mB8F^$6_a?BhvXEELE|4E0Bxzyu_b)(I{wD!%FFu+(@tQi(#(ezTq?-G`rZFImzo*Dl2#487LN(r%njLmaH-yT5MM({B9n=iGA?"""
    r"""dTTc%i8}W{K>L@aT{AO5q0+I~Q&ClaSx>v>Js2O%5QKuw6_ywBv$Lcm?mM~z;;CepG54!hZCtT;I^#K=QJinq(|Eoj?;IMmk7zE-!Wva{B&=3U"""
    r"""786rP7Lqu-5|cGdA=XNPJxnC;0Rf7W4u62y9k+{hS`pcg6WJF<@C59k&x87pT#}JO*ZG06PH_RMz#Y>^o&eo$Z-rB-h@`k+WQtD3Aa7hODIQNX"""
    r"""bvf14qu#9h)Y?~7p&IQtar}}sFL3Ah@G$hk@E$YA&2j>ja>u;O$WUfd<E9fyr^q-$GBJGE5s((!Qj^zq&#C%kscv=5FZ#C51(CwzampBv+HNu%"""
    r"""JtWuH_~TUNvEePEr<<h@u`T9QoMXN$E)51hlIrqz+*=3HB$QRBM6!ie1bsShhJFK8JX2GdmwgTBU4F>(`P%B~U4O`3RyBgEmse<Gvass1o=&U%"""
    r"""kh}G@^~}5fn7hSVux7TZo8{9=^^4OQ7l=d*rXHQEZk?-obgr^>uJX~j%KxTw)va??W7n~>cj<lAzfte&uhh%MTgAqf)ve=IzvYR|KcY$*Zu2b3"""
    r"""4)mhmP3@3lJwAPWZ~0rxpP-rQvhbaA<JRxx_6rVRgJNms8eZ<tYnTF4U1EJk9~s|a@jz&I;jie%q<9Ann`j7AbxEZv%;fJZ>K!-g%}l}YJC2UO"""
    r"""^7)W3E&CT~aWY|-Z=strbb}{BG~8gm19w+NsZjGmrx;#U`henrsqYLn&f%{{9sC`<>X%`K8ncd${(hg&H4^q8?}`DW8N^Fzq5l++Sc*DfMCg!;"""
    r"""?kaXd!2#Y$@f`wtO-QVM2i9!*&RpGp1+*5wL)2Eyj77)NcL>vyqMPSK`RVvY4v3PNJD7DFVwx7Qo~r320KW)TseB35rV~dkafP&yU0}=T_Fs*f"""
    r"""`8#;kFT=vIhQ;z!i{kUS2G6@|@EnB+70=Oas#0lqGu3b0{a+wsSoeuGBfkMbW1!!a?1w<lD<?gzK8&b0qJqV&h2$?BYJ+V<l6*z)l;);NHsY4X"""
    r"""=TJrO*w}>$7D~xWJf?5A=z;_jP>`+t6JLbI9rJWQbGuI>T5%urIGxd`&UnN+dvYz{T%nj$a+URx&q7y;ZVcaVz#D-ol0g&jpBg5LSCqF+l`ZU^"""
    r"""MS+HxBj1iF{~o+IRO^5bh+X>;&F*1Ubypzx0qH>z^iGkn!miX+inm$vSO{QpKi!M9TbRdgpv9sLe+#eb)aEknceT}J?s0e|n$O5`sAf>B2)2=o"""
    r"""#2Qw)^N2yrz|$(#?yd$PBGb`T6*O3mL=tCI5#m)<gj<jp{wmZOf%IsnZM3MNt(6vaCRj7kj=Vz=5?$2z&QOWQRtQiOJ6yva=@`WIkL=>(iO{t|"""
    r""")fq%FFz|VS*&5Tu=}N=%SY0r4YlIOlAlTCz&~W{hs@9g+2UIYgGbLH@+Lw3(<flFkOwST9sls-`r1Oo`)h_Gt>2(z(eXVeJk!LLGpvQWfD{Ja{"""
    r"""F{A5S(vjBSz8{+3gzW9L<XqwjQW-ayE&$a6qzgc)I-LqCvkU<zC0D;wnUu|Zl^(!lHNm~RMv|5>9rnM?S1t6gaPvC*nW-a#e*212f$4fSC|>Y2"""
    r"""*S}=56$d}ui=hne5MwK{7a$SnBS-{np*(F&-nXPZ0JH;rC`-~zl#hFgjFs>5c>wRy#kxDf32RhT5fmaTla&WCs*_NWec@Tqnr3IkQ4~?J7=ybC"""
    r"""GE5!Z3al67$_Yt^qVZU^T(BG#+QN5p+3F)Y_y(Hhclos|ymp1}w=0yZex{tNnek*j4af3pOf$w68pN<rP)ON~9+Be1lAcDkT!u^fwkpzbyv;=%"""
    r"""z%neH`EvJHWoaN^ISFWinPQ@Pp3w{yjklmF7HZRyL=%#L$69(;IH#nj<8j{C{jRU+|C;{aZTh1=Q1$R^M9G$2bJ6;eg_ww8D^aBp1?_W4%4m+^"""
    r"""j2W!TXsw&vXO=FKpNsAXbSbF9FWHS9CcEqDW(^JxI;h=6qa)g72C8Xw-q$o~zs9oE5Ah`K!`)&XCaPIjW{zLETOz33CJUrhb+lm%4V5d$`N}Fl"""
    r"""7i*4W`(-J%M?z~x<iBogZSVSP(RnR8-)+%BGYxvhaIeynm81G(tL7p-StKfi>n{w76O=I%(n-Rgb|6nI_z(uQ0;@uf?XrwQq2Em?6ord#JMZ{K"""
    r"""0*W!*jVG%)TP!P+qqZDN<p(tyb<l#KC4eP$!|W1XW?*TV!BuIQnJJc;V*&4r#bw>CcC|&lo3AD1wWNHvB_$*8D#jREL{HOMNMdR6VuPH_!#W+6"""
    r"""n*PleAe2~Q>RDnA%zYLXWX)rVX=h=%TaRD4CcyedJQVaI(W9faL}Q27?7mWwFM8SNjiuiD49iQ;(}7dpRqrrdN`7bId^oV#V>kf%Bx?AqqB8Qr"""
    r"""-Y&HS->f#{oZ5Wjv!tj|KFd`;UeP*U(LP?$I$qH{i&Vc`_KN25iuSWtv|mfuYYF>)UeRpMrqjYS13aaPhvA9RHw<hRhRMlqrh{EXLZkH&&>gH!"""
    r"""66WN0kZ~ZATBH`cxR5lKq^T<{>UYpacv({zC}1#PpxEnMj<amzjnDhX`eyHbjl~q>brm&zE?RtU5*kB0Do9bm9x2EXr3_tq;LC8LRMXkftD1$J"""
    r"""{EKX!2C$19(n<k~VgUEyMHxAKX0uW(%BXMPJD8Yi9)+*CBwD85L9sU9!Qv?{2(;I3FhA6zk+5T#FRGu%q}6q3xla7{Qt<;ejG}UzRpNf@*%D3C"""
    r"""BAn-wHKWzTZPq)s1NLf;WAW~jZ}aAFzJD#&uf_WN<;{j@S27>_oN95N;(kJ+7vLC{8&NM0aq5#ER+KDN#V(x0gw%2r!hrsSxEN@W0YI{9covga"""
    r""">8N;|tb9NT6A?}@@Sye@XS~>W4C=Jae)qyx990&&E8NrmSRv7%hqU)n19O)D$JBJ6QCk5K^T+>mEOZX@9rm<y>g=hMc+wFP88dWL4E)s_Q{p0v"""
    r"""fp8?)9*}o}M=mP1X=(Dut5w^l)D~Uh<1I=(P*CSo59<z#{<zA^R<i}>FMUej^jP<5?sp%45zib|D{ee#QBOR>0^ybGiMf4*9z)dVKUphO?zNaV"""
    r"""E#}{XPJVnXv#(|LJ7x-_S{#-=$`fo;B*Gr$sW_kApYEGsf3ie~Pb!hoz6JmM^o!u1Yd+KR9IKc+f4Tp!-L2L*ECerPmI=ZtL$&%MK|!S`a)_%3"""
    r"""r{3x+Y3?e*bKovIl(`#og_8mo>=)n7TfjQLp&}9eB3Z@wi(valVXc-q7E(JW>2tiE%jefZ^je6%Uzx-TN*e@Vw9xKS>A69koAf0pa%Sd{Riq@Y"""
    r"""d2FKKEkn`v(BF5|w%J>m$+V|~0u%00<(<M`kpqdph)JSfM8<8fuwa>Wjf=&$e8#5lgh?_PNL8g05)o5Pe)wURwU{AgVfMVH)B9hfnu@wr@(p2W"""
    r"""A?vZYq3TapDr;F<!{Em+xXitORfD~jxz{r1We$rBmpL@6X(59ZQ$CPSG~jp<ByHwxI{hluY`@S_1>dt7LaGLgaOHxKFberj+J;#WXYO-u%uS9G"""
    r"""wRa|s<hgMa(L&Z4*}z&({#&lPa-_%>-z)-0Jd-xx_}s1$@T#wSEvVmfLGAxxL2X)4LHX(hHJt@@c|mPwK}}z=pyson*8jtT+P$DM*{%i33`@m4"""
    r"""OqP#>1y#_Qtoyk|;fO`Ih)8yq>8vO$(lzsT(mz{j3s~x?%_>)^)EOPou*b%d!7eU!JI~%jKKEG4kn$|iOQ7?<CiO2;4ah~<U1D0`%No&t2L3sS"""
    r""">tPA2F~kL@M1~oezA2JPvIJ~$L+RV#<1zTMIx~Lcjq1T&%q3gL51^_=pDHXCB1;C4uvDTXo;Cp}OQLX^ZL{MrvSKU(%$g~3-qX-kJJ3}-(ADGS"""
    r"""3%Z(yuE3y5=*mr`{Y&Vo_#KQbHoIV+Ve0^xW&Ty<vBByL#*!U8&m4Dzx7LBTmf@{#cni$ge+_RnX2?5fqH@4nU@}_G`EYKS&G1&cGRyB@b(F8o"""
    r"""<%f9dY2P-N9^N{dsW{SBc<X|Swuo)m45x0tUjF0el45fK{T7zVw!&N21nA=0)#lRv(pzU?xLI>$v1EKVd$lWBoRm{LY8koM*JAK$HQc(**G%?a"""
    r"""TF7RyssZad0XFbs3+!R3*RTNYs_K9j$ug)_xFifsfBikCeK9nW$v41vh^g<u)G5K+jgA9I0bY*iLQ6z_c$zo{o|TTpMU>s?qVcic3VO6tmkDwP"""
    r"""`@Nul#uV%&I!sX0fo?lgY>G)4PjR{6e%(CU@q0DGVdSi6JJ@PKK*O~(DF~Z#3<U6qsbsj5#8j2Zt)<?6QfCj<uBxsDWZYFsu=)<Shbh`R{UW+H"""
    r"""^@|-VGsr@~39af0z`sM~W%H(I^8Qut`da#5afK5#e+{zryLAWI-rv;OPd~9q(n`5m-84DlW`XWcx8$;Ficc>qXVJ^nn?;(weVy!%lf}fkSx+Z>"""
    r"""m4%jFk50E0<3VAsECor;QOiZv6nKjm4w!~h)f!ck47jD^qoPR$qLJCm{9h^Qp~x)RYL3RF7@xVNH5O4}9A(QA^V*e!!H`qnm0RfeWDXuFi{a9%"""
    r"""=K`$8YrxM_<vK$)MV>^`uV8T2Vp_gh<%&0!g`hF1DQsyf3-K><U|f4Zi9MhmrQZ6bQt$hBKXG7S>vBseEVPs&%CJmbR!b@3FSV4m&}%r6OwF;q"""
    r"""TlT2AV9(M@sGpf5HhfrUDMhV^T1snSOR4m>M<{Qrk(9eiSdONbET8vv6W_lE?6(eBJVW<OR`p4OTgUy9=*q)8WTTZH+6>2qynj$-*wHUp)j?U|"""
    r"""s;XZStf1(Z<odn*4*MmsTB~0YykzQ<9OY)YUvkT;;I>e|B+eK8k~;5e41D;B6G=W(i9`gw;u+<1^xVzawCNQgsD7js=w(|1%CP}OUs}}3;vFO="""
    r"""H0hYlR@5+uG;XSon%OG3SsbS9aCZ3{{C=ekl#tl=_P4vnVG&3bchuv05CJgrJS70snGivvtBU8CegF*-%JW)~AoCrZg#=-yJ<g?LiCI`j?TmjC"""
    r"""T_%a&px1nkV$bvTNI$-&^*2xJ8R9Y3dNPO<tXP9)<?Q-(r8`mQUL_)B!WnSfL9ym>MpmrZ)~<nDCB>TArC2l8sdTsNre-0GjyyuMrf5Eb1I(H="""
    r"""R1Oe5pfzi%-$6r*G;5%>mpAXQHESqyHh9g}tbyJR!j5_5(spt5-a@kmC{NPpwPwu@rJTkx%fvXznl;sHfbQZoB0v4aMJD=?5>N7O6|?TTznZYo"""
    r"""WvSD;oKEX<dWzENDLO5X$6_BmKgEN;S?Vbwlk#vQ>%FJw{pZ)D{nknQYqSx6NIx@{=_PuDdkpxJV!-d<9oRudP%a5S<VDO|5`&i-pPm*m8K@ed"""
    r"""Y0;y>4r^#ki+LtPyIZ%;;1BsV1-^9(pf$j4ue4MF(ZVX83pplAmP)H-LOfu53|+t=o)jx4MN8>SiWZY%N8N2cQzqwfv+j+rAIi_%1%NQAo0V8o"""
    r"""BX_U6SyA4AcY3tG!=-XJ>r|}PQzU}BQ^R<5H!Cb8J+W`7n-yuvqUqsoR;FuX1HD=5X2m(7n^kAYU2DY@%j-<B!|`z@)_say6RX@U?>whdR}=br"""
    r"""EcG?*zIo@F>$GYvwQ9B$t(w_tl`AwUM3m4X*^E}ro=&UgaI5Axt(rrvnn(_-RTB^fTQ$dN)jSQFjO)U3t0rZl(W==`tLAd6<~psK<LrOq?0@4w"""
    r"""P4zX;u6MU$|GSox^t}JIpBZVE;%-ScC>6<Uxc}1qinv(!UrxU>PXA?h|K+JDD(UoJCih>mupxqc_FuNse>sdE?QuYC_g{|Ff0@+3*~;m^Z0^78"""
    r"""r~h)g|8gF^>>T`LbY;<hnWFy^qC146=jp%f?!VOiaE9Ccm+SOjrtxI4{}Qqj8gywz|79-Gf0>VaT>Dd@>WBVXUcNmV9gz*`Zi}lUnhQa^h2}ye"""
    r"""^3`03?12+eZZ0Gl@}yI`%E27)PAbt{xW#UYY3=4hu(_(a5H)&5Vo7c;#5|a4MRaqa@it({M%x}68Q%fXf|?6aumXfK&1fz}9U+ol06)}R*xgDv"""
    r"""OEed5l~pi@q6$NfaFq_ZxzMeR*_y~Lf;W!!s^-F4+*~NZl=8;+m0Y+jnhSfh8G?7*&4pO%M2Vfk0z9LZLXnXzd$MjR%y;YFT=-%9Oz)@l=oo~h"""
    r"""j=|FtSV!oN0I_k6PCtEu^T|>^K8@2cm`=yw*TE$p=4)a2Z~TtfwU6B7-e=c7%ryHj)9iHI^1Btg_CC9II}LGP2g!U`hrapC0bY)z8rgvvuY{{i"""
    r"""3(!eQhEV(l?)^~Bfbo;zovwr{j(Nvj6`1`Ft!Atcd_DBgSm~(eO!$P|e;7OD(BNFPTckk#vIL*-3}NY<uM6H6U-i-D2$6<*v*Ln<7chP2AuhaN"""
    r"""3OK+C>X{~k1*Aq8I;o*k5o$n2Mq&jJ%?4IL@od4!l+iBYKPuTwNJ0q2N)(o`0!%Mjy%{Uuxk6h&=X_o8yRUe{^JwbK5Yj36$$A<*@9+0g3Qqrv"""
    r"""$_WIV-u%TKzgypM0w0ca$3y`H;dWRYH+W2(%9Q3>T;dhzr6$(yQ`&(#09wfNa~mqm{eq#~HJ6WNqx17o;x9;qO-P;v3~<;{w*@Y4;1fI(a$M-#"""
    r"""9+x*ByP|#&7L!*GPqp)`8e3ksv^jQQ7O=?Rt-7$SloyvG{tm2SA2&<U19@+9(GHg+G+X2wXN41vE~(M#Gy7Vxzz-iU-6Aj$sJ3#6D;$m`R|S;;"""
    r"""3D)#pv2^eA`AXuSwB+AtsyE6Gne-PF^T|idr;SU@hx-W*jPT5-!jjk(KUkN!(<gn2OiuznHN3IbV;7;d;;*=`ti*b?ESVvAQA4c{BYGLe8z1N!"""
    r"""6sbOZdX3({Y4o!GOXmR#;66N44lp8+g!{YqrkY}N0!;?vIhPJA)*`r%G>?R$igqWywi54v@;=4x)RuN9ay}_xQ%6Ahquea*PCU!xy0!c6^!YWb"""
    r"""zL-^%qF5)K%F5~+v+vrK$u?q=fD)K}*Z#`@S(rWKehBZT!0fSU1G8@_F#9G(Usg{Evqz3_2SdqaX&=VL60@%(FngRYFngW%d9)wXYqtMQv%U92"""
    r"""!#v89MR2euBP7hJ+$@5F<Deji_mr}zO406vg6xx`T_>+{7*)$*S!Iu!)6eTEMf)+o=JFSF8A4=6`u2RX7&7dDKCpP+En<E<vX!t5Z{!n4<%pST"""
    r"""KH1N7p!#yR96j|F(G!Knu0{A`dCk<nX{IteD+F@~ZmDdnlzD2f8`o&vDXj#C*$(X9gXg%91MQE<U82f4X78a3J@c5Gh3D+JTQ>~zV|~rkFJ@}y"""
    r"""T#PiC0m(BfYxR_+L1>clQiLYIoL63cHS798-&-mFY3^QtWUV*r4o!Y+uX*}+?WoAN2xuJwSbGhim92AxUTe%pc*`l!3&N@`5E3LqVGTB%Ccm>N"""
    r""")!hSVU1HN@<A8wH5jX{avzsNLm3g80#%K9sck%vO8@^Z@dWr&2T4t0serm=V>d*^6-BI}2s;O>~k`sP9^$zQPgr81TLX#s;_~|243;eXRC@zSw"""
    r"""jGFd-vy7ikk>0Y&r$xsne^ckpD@bQOI;9fjR1)QN)}wLOqf;tT@0NXu1IMw~;_gd~*BbSA#rPx8U{>Q64=tg=UFa!0#E7C2`6NGY3N#q2P7`8k"""
    r"""G`Q|SgMqmrSr2?!Xz-9;6xv|SZ{cDRgnCAUhrAY4UK$N<!`!<y(BNf!7;BPrae>4l?Vk@C+z%SujRv<IY`j$%HgRI1!CS1vz8_Z0^6)#1x}}XL"""
    r"""YX-HF(BO8^;C|5Heici$Cp7rue64|BW+nDvkTt(+?T10Oy1zdk2H9-}*?AabhZ$sBFvuc@Ax_y~kS$3Jvg}9@$lDHstQB)}KMb<N46-X2WD)-m"""
    r"""(rt%9)~v2<t(2B-5`%0lhe6f~0_2Mo$UDs-yMjR$679?CyasuT8D#5WkllwtcAG(V9tPQA2H6%2vZN}<UEGI3_CUMfMwKN$GKC+xLi)rYZw>}o"""
    r"""`jO(2O@~3YrkiyKc|We#8vTP&gvS=VN`Tw22vv88TM6b)0co?(THy8$vRw3e+$?3+TSSmetLgQ4_iOd~G7qy461~^|F_*GW2IX%3Z@HAOM?*dW"""
    r"""r^EvGuYWBQMQ8QZG^@`u_4*H(p>T0AL($g7-r~vnkw&<)v2Pe`2$+d@?R10D(tlY(T^H3G+CO_npSf1gT*DLD@*c*%S<95(fV(eY^p8M^(ctng"""
    r"""{@duK!-6}4d_p12GP+9dAX;3wBX;a`xV7-n)o-@G%N)&~qlsiYDh=jzKrcTTF0dN27w7TXC^QWq;Iaf_<Dwqc51G^GwBu4TDR8X=<+<*7<e9Uu"""
    r"""28FLH3jKOMWPQh~vBch6fIfbB&B=daB$UqnSDR-YEX_pn@5#$&x;=$;pOYV7bMmLmNt94}_XL{BSx1XA5y7VCB&)opt*1Hp=`|<+krfE_R3NzC"""
    r"""V5C!l&|HBq{-OfGteLC*TLnV?rV504DiG#>tU#!)K&Vd@2p>PcR)(LmGW;fW4xiF%eflS^PmZ$1DFut9le3vLa=JuXECo#YfRzgAr94e|fmD4h"""
    r"""*~$BA<vO(6I$?zb57J9BBKl%aMad{6tO{D{%*dp^0OnjRXC%^<Y8L2Br4PRI7}BPQT<!3#E%IzNb|pM!I&-+vD--1<NmzRF9a`kK3iddPb<f6P"""
    r"""aMz9O=A(A%YgA#(d&gM8J=0yh277+3mOp2;+=ueP9dM|DH|0YW<pX(CMES5y`7jUVLpSBa;}=Ew5abVNo-*YF>hP<Y4I<-lC?AR`AL^leXr_F?"""
    r""";1}h?Ho-$Zln+Fy76-a0A4v58$_EgHq~P8q<-<6X57U$nkMX2qwJZxwXQq5WNkcNBU0tUvLV|v#e3*ywp}QMpKT|$@DzCNsH>l12R9~yo&&jxa"""
    r"""WzO@{#dHnN-18&&3@Z=-7EthjfG3Cg&7x}q6oJPoyxXwQ-3KnEd~i>WxpBrEmO%LafL{1SfHLN-w&kL%e2p109(d$s6~a%jz`u$;b2Jx%aG>Zi"""
    r"""zCnxb(^Y5zufc60@Fui$0)6cYoETF*&Kv)S$6UABw!rd%*WwsDex~=kmAN|ey+Z7j=c9@=jzTPW2*oU1I%s9;C4zwxcW-$zvwN(?qeCRG$${_-"""
    r"""_lX>pxI?U^8qK2>M4@qWV7fVL-L0paGk)KJA~mySUQ))%)W+@JxJk?hk50sVJ$%FBh`CxENX`3<oZBJhTjKT-*>{O|K+H$qZbonfV!nNd`SwN3"""
    r"""w{Dh+`L>Dq_A@cxr}+mBU=&O_TJ`o%pC(5!1>eahTFoa~ZH`vwiB=uIRuWuy*9kFNttVQoj#e?!6|L4CF)GR>j^$`I$wGUFqt)hUwS5t-0{cZ|"""
    r"""@R(SAor&c=4$fhUiIu))VsRRkGmVm`QI2T@w-nO|5s{|R)lNLq&1wYPCpdwbCM?Y5X6ALtDz}bLgZ=YZ_HKH*S@!1`2MuL^<U0+-eqFS&JR4HV"""
    r"""dIBdl%c5pa6F6yz_;wMgkM3kz-s*AyLpj|nLqu$ryoFJl%Uk*WQ>U;(W8h(t+AY)b#%0R;9Gp7%HX?}2vb)jB&9YwwzZC;zcP>epaRHiddAvOS"""
    r"""ZPLO$?#SKo|Bt!w7n7Lcz^qAA!39>I_Sciz`@uKuLWeSorEIDZnvsHD<8IYtX!t2$c=wt<|LydVmU<6%5}`RMCJpn$dgMnyxJf|xdJ6Af)8{8l"""
    r"""9|kna3$#E`X$i|gVA-P_*^}$bc>BX^`ux|^2QZ1<$87g;9rv-=eQd{lJiN|p-1KOcDJbMV?&Ch1*LfXY=Ve~!ad@4Zd7XDZ?qd(9v80<7?qjz5"""
    r"""n4jIpkFQDmGbV9Al+fLj(Cbh_H&a5Fava%13EfNyJr5;xHzo8wl+e|b(DhJ4S5rc_LkZmuCG;vcD_|E>Lf1nH-AxJIpDCd~eR?e=|Ls!ZeKpA1"""
    r"""k?%(mbvDON#7L0e6h?y5U0@_AeHBJRjAM}UMHmS=$?(ny<|a%{VkE77LDggZ8{W_o7)et6DsHmwtP~b71nb5~vfe?TyD<{b3vMwc2_s=g3@{Q#"""
    r"""*2yE07ztu!VI)IVTcLVG1bT{e(HO~y=o{DwF%pb%VI)b{@o(PA=hwpa6Bf1>qEf8eX14$FaEy>NBP2+$5+NZiR#j!V5t2t;H}Q~m5R$Skn(QM("""
    r"""Lxkk880C5pl4^wHu}~Tz=~`p(FolqmWIUwRKuE}zxrBWSA<0HaFeQbMbR#4{bCjBWU?7JATL?+9q*d*KkTfGCy#_*34nmTZCqU1T5t3o%F5Sg5"""
    r"""m_Mi2GW%cW3%)Wl{5iiCke`wr__`eR=Zh&A$1iL9Or%q`&Z|B-V=m7a$+d}O)y$L{(_<K)BiEmHOfwT&#8h!|K5;S@6OW|&v=e>4sRiSHNcHKl"""
    r"""$<cbO3vY{#PByqf4Dn%Q@rub{hFxZ7_Vf_o?Mynxw?n-*k8eFzKDdtf$>ouOyYB(qw27-Lr_{=5B}@1itE4(v9(TT|&n3?osUyZL@VvLik@2u<"""
    r"""A^YjuJWDJ~yhdLv9_qZapF3tv5vdZXR?OPxEg|%@0=Dn_m<!1SHSA#ONgfWc_9X|{=l;h()RxXnrD@K{b+?{w+4#;g6`rJZBo&IY0Zt)#yu&s#"""
    r"""4Z0p7x!GLmVaLVB&XBx}2+7e|iI5zx3dvz1ByTxFa>(%_Bxh^hh_;j_z4Cdp9Fh-VJ3jC0KFvRVXsH*d1a)n;R>pCAXsy6`=-DYe&c=D#!Fh_R"""
    r"""5=mXG@HiRgNeAai#(C1IN=&CJv5lK$#iS{VjF}?{b{QV$XPoEr`o2THl^&s^o7kwfr_ixGbVR}3kt{^$SV&YbqjZjeV)Vv~26*sEJ9I1}{Vh50"""
    r"""mfTM0*d01zGW2A@8p;~&L+D$wLdU*O4osv;Y;9KPSR6W%#5$iTyw&}w&=EuqT^;id9h<C%;8vmIklr{LRvkLl6FRcw_z^n7`&ZkvLtx*<>#6P6"""
    r"""1f2b78&zu?<p|?2O<XAKLO0NdnlIO39GdhPw6&vcWa}{-LffcV+o;<)*yBhWB}*ICBW=_b#bF(=v{6>fhTz81M#a)bEu@X`gtLjS6~%#N0a4uJ"""
    r"""hK00Ix3p0@(niT~T|UxAMNwSdA#JqAkv6K9HtG?@x!b}w(c|hNntC~cRn)R@Ag$60=99~Me0cpCT%X6tLVaBFpCx~nZ{N(Pzq?3wXRJCXFQZiQ"""
    r"""R6K^bo5gNi$_5JzgPYYioRw7k>_IX-$aRcqkN#P{YF8tPZCH<EU1xDI-{L2S<xD%jUQi^LN|dp6$ts^yWkB(mN!E+St0Kp88Bb?>9rfMqs6)cJ"""
    r"""EL<U<`D5PB>VrP!=w=b&+st@}+|1-az#x2!iADupO0}Ul@GT;&I)YNxFS#CG?V7IB0Mdem8@$zVVX*WNXwA-ccs&MfBq)~Xp{!hop92;^e#Utx"""
    r"""j%hsyzP4fJ?90M)c#zwUxT7N;{?Nl;J}M=N22VZiCksQH?-4(n^*sIIr$5d!-#6>&>3=*ofShX5NvVV0VJq?Uk?=&~fNHzvCh750TrH`%QBNHU"""
    r""";AK7CCUQ|{9|x93*`m&`YHM*Euoj$q;!)PDIgD2gu5}qtcjdaePfu6JQ3eB}3>T+S*0RTu3i0~#<$0LZj1l+vHa6<FE1DeMVm;{g6m~hU8fXmj"""
    r"""Yx3o4co%F?n^*gGHec;q3|?HW4?M>;yoZN3)O9tyAJ@*|&0T{R?iUYlEWEejT@ZW2&-fQR%xYcU%TbksUB1+2Swsw@JpIZUMSbDnuV6=d)X~&("""
    r"""enbtu-OAJW1JqDuS5-+_85Rzs@9-2*Evr+x&T?Gqr`p9uo0B{D91N9XNog{@iHwjwL8<Cxk)k{6iQrYAphE1ju6tC|b@aS-U;Q}Sj)B!>;fF^s"""
    r"""ePf%2MPIbWJE)CAfLeEm`62NHDtf-Y*_Fm4dafccmq1ZT{*7Yc05A9OYE(td!*V>Gue$8Kq_a*iW25mjME?=#))GbU*{*Xwrwt2Petf63pb=+!"""
    r"""Z1|Pl0TX4Yo^5e-s9pMeD9f~%7C>SwD^-9RT8>;;P@TaKv$FSbd)^kdSy1*Hlm4x9SIzw#TUxl;BAgJR*xcc34vlJNA#_-hM^t~CwaYB)R%n@-"""
    r"""ETgPI(W^?VVZlGpcTlEXnqKugv``+rs*BQbht+5|l$x9TKNzdxz|xK2sXR^!(X8&uW53cF)6fBEZg^Hx7rs#j51eP~#>~YV#f)uZK|AC!_@ZBc"""
    r"""g&Q+jOU>P5nWjZYew@QT--cD#rym!+w)7V8ZQU5~3Gp5Oav)Px+9LcNT3IY=yzo_6ZHiEUHwL6e?#@|pVB8p=%9(!eK3qN*h`pr2Y7K!32e3#w"""
    r"""Vlk{ii$h+)OXP=56;={y)KF(-YPrlWGx4b0XFPz^YK04f+O)@y`Ssz%R<5L&uQCc9P`x7^d%q$?l}EDV8S#|akN{oa+@tCeNeIY<Y8<i>SNmSC"""
    r"""q2bj_C`fl6C$Z#R8u8%LAR?0l9g^*kKy#mG8Gv&S$BrkY!uDwT_SxcwT$ZjjXI~|vQd`tB4iXhuLU{N%^nl{oJ@Cle!i@p3mFj=o&Bx6_pi#Dz"""
    r"""1+<}N^7T+!33q2Aq^89YgU{GMgR9pwXv%lv7jwSi3&A8e>+<0rfilL^phu_De#~ixlJeX~+qQK3F}~ElLchL;^$50Dy04ABy~!tBy{vQ{w%-q%"""
    r"""C2-LEb67B|a}+)*`-I{|u9K^D2><<{>t@A4Q=!f%5)hArqT^wPBn2&25OCc=kXEXLwd8ju5)4$#p{LDId#ROF6iFo#I{YjPk@nv+!GivrO*jPG"""
    r"""R%Wb7FtFZE@zXg)9$p&`yG*rt>(8;#@CWg#Lkwq;c&ggUD^E?FR<x+aT0BCz5aRHj6-yUQR^aKsQYQ-<f36XeF^aJtJ)FcsG$yg>NMoXpoAvnc"""
    r"""@n`?@|NcJ$3WwP""")
_HV_FONT = None


def _hv_glyph(ch, bold):
    global _HV_FONT
    if _HV_FONT is None:
        import zlib
        _HV_FONT = json.loads(zlib.decompress(base64.b85decode(_HV_FONT_DATA)))
    d, ch = _HV_FONT[1 if bold else 0], "δ" if ch == "ẟ" else ch
    return d.get(ch) or d.get(unicodedata.normalize("NFKD", ch)[:1]) or d["?"]


def _hv_text_w(text, size, bold):
    return sum(_hv_glyph(c, bold)[0] for c in text) * size / 1024


def _hv_outline(ch, bold):
    out = []
    for c in _hv_glyph(ch, bold)[1]:
        p, i = [(c[0], c[1])], 2
        while i < len(c):
            if c[i] == 0:
                p.append((c[i + 1], c[i + 2]))
                i += 3
            else:
                (x0, y0), (x1, y1, x2, y2) = p[-1], c[i + 1:i + 5]
                p += [((1 - t) ** 2 * x0 + 2 * t * (1 - t) * x1 + t * t * x2, (1 - t) ** 2 * y0 + 2 * t * (1 - t) * y1 + t * t * y2)
                      for t in (.25, .5, .75, 1)]
                i += 5
        out.append(p)
    return out


# ----- SVG -----
def hv_svg(sc):
    from html import escape
    f = lambda v: f"{v:.2f}".rstrip("0").rstrip(".")
    w, h = sc["w"], sc["h"]
    o = [f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {f(w)} {f(h)}" width="{f(w)}" height="{f(h)}" '
         f'font-family="Arial, Helvetica, Liberation Sans, sans-serif">', f'<rect width="{f(w)}" height="{f(h)}" fill="#ffffff"/>']
    for p in sc["prims"]:
        if p[0] == "text":
            _, x, y, a, s, b, c, t, _t = p
            o.append(f'<text x="{f(x)}" y="{f(y + s * .355)}" font-size="{f(s)}" fill="{c}"' + (' font-weight="700"' if b else "")
                     + (' text-anchor="middle"' if a == "c" else "") + f">{escape(t)}</text>")
            continue
        fill, col, wd, dash = p[2:6] if p[0] == "poly" else ("none",) + tuple(p[2:5])
        d = "M" + "L".join(f"{f(x)} {f(y)}" for x, y in p[1]) + ("Z" if p[0] == "poly" else "")
        o.append(f'<path d="{d}" fill="{fill or "none"}"' + (f' stroke="{col}" stroke-width="{f(wd)}"' if col else "")
                 + (f' stroke-dasharray="{dash[0]} {dash[1]}"' if dash else "") + "/>")
    return "\n".join(o + ["</svg>"])


# ----- PDF -----
HV_PAGES = {"A4": (595.28, 841.89), "A3": (841.89, 1190.55), "A2": (1190.55, 1683.78), "A1": (1683.78, 2383.94), "A0": (2383.94, 3370.39)}


def hv_pdf(sc, page="", title="Harris Matrix"):
    """Eine Seite, Vektorgrafik. page '' = Seite so groß wie die Matrix, sonst A4 … A0 eingepasst (Hoch-/Querformat automatisch)."""
    import zlib
    w, h = sc["w"], sc["h"]
    if page in HV_PAGES:
        pw, phh = HV_PAGES[page]
        if (w > h) != (pw > phh):
            pw, phh = phh, pw
        k = min((pw - 40) / w, (phh - 40) / h, 1.5)
        ox, oy = (pw - w * k) / 2, 20
    else:
        k = min(.75, 14000 / w, 14000 / h)
        pw, phh, ox, oy = w * k, h * k, 0, 0
    n = lambda v: f"{v:.3f}".rstrip("0").rstrip(".")
    rgb = lambda c: " ".join(n(int(c[i:i + 2], 16) / 255) for i in (1, 3, 5))
    o = [f"{n(k)} 0 0 {n(-k)} {n(ox)} {n(phh - oy)} cm 0 J 0 j"]
    for p in sc["prims"]:
        if p[0] == "text":
            _, x, y, a, s, b, c, t, _t = p
            if a == "c":
                x -= _hv_text_w(t, s, b) / 2
            y += s * .355
            try:
                raw = t.encode("cp1252")
                esc = "".join(chr(v) if 32 <= v < 127 and v not in (40, 41, 92) else f"\\{v:03o}" for v in raw)
                o.append(f"BT /F{2 if b else 1} {n(s)} Tf {rgb(c)} rg 1 0 0 -1 {n(x)} {n(y)} Tm ({esc}) Tj ET")
            except UnicodeEncodeError:            # Zeichen, die Standardschriften nicht kennen: als Umriss
                o.append(f"{rgb(c)} rg")
                for ch in t:
                    cs = _hv_outline(ch, b)
                    for q in cs:
                        o.append(" ".join(f"{n(x + u * s / 1024)} {n(y - v * s / 1024)} {'l' if i else 'm'}" for i, (u, v) in enumerate(q)) + " h")
                    if cs:
                        o.append("f")
                    x += _hv_glyph(ch, b)[0] * s / 1024
            continue
        fill, col, wd, dash = p[2:6] if p[0] == "poly" else (None,) + tuple(p[2:5])
        s_ = (f"{rgb(fill)} rg " if fill else "") + (f"{rgb(col)} RG {n(wd)} w [{'%d %d' % dash if dash else ''}] 0 d " if col else "")
        s_ += " ".join(f"{n(x)} {n(y)} {'l' if i else 'm'}" for i, (x, y) in enumerate(p[1]))
        o.append(s_ + (" h" if p[0] == "poly" else "") + (" B" if fill and col else " f" if fill else " S"))
    body = zlib.compress("\n".join(o).encode("latin-1"))
    tt = "FEFF" + title.encode("utf-16-be").hex()
    font = "<< /Type /Font /Subtype /Type1 /BaseFont /{0} /Encoding /WinAnsiEncoding >>"
    objs = [b"<< /Type /Catalog /Pages 2 0 R >>", b"<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            (f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {n(pw)} {n(phh)}] /Contents 4 0 R "
             "/Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> >>").encode(),
            f"<< /Length {len(body)} /Filter /FlateDecode >>\nstream\n".encode() + body + b"\nendstream",
            font.format("Helvetica").encode(), font.format("Helvetica-Bold").encode(),
            f"<< /Title <{tt}> /Creator (HMA - Harris Matrix Adapter) >>".encode()]
    out, xref = bytearray(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n"), []
    for i, b in enumerate(objs, 1):
        xref.append(len(out))
        out += f"{i} 0 obj\n".encode() + b + b"\nendobj\n"
    pos = len(out)
    out += f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode() + b"".join(f"{q:010d} 00000 n \n".encode() for q in xref)
    out += f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R /Info {len(objs)} 0 R >>\nstartxref\n{pos}\n%%EOF\n".encode()
    return bytes(out)


# ----- PNG (eigener Rasterer) -----
def _hv_cover(polys):
    """Flächendeckung (0..255) für Polygone nach der Nonzero-Regel: (x0, y0, [Zeilen als bytearray])."""
    SUB = 4
    xs = [x for p in polys for x, _ in p]
    ys = [y for p in polys for _, y in p]
    x0, x1, y0, y1 = math.floor(min(xs)), math.ceil(max(xs)) + 1, math.floor(min(ys)), math.ceil(max(ys))
    w, hit = x1 - x0 + 1, [[] for _ in range(max(1, y1 - y0) * SUB)]
    for p in polys:
        for (ax, ay), (bx, by) in zip(p, p[1:] + p[:1]):
            if ay == by:
                continue
            d = 1 if ay < by else -1
            if d < 0:
                ax, ay, bx, by = bx, by, ax, ay
            for s in range(max(0, math.ceil((ay - y0) * SUB - .5)), min(len(hit), math.ceil((by - y0) * SUB - .5))):
                y = y0 + (s + .5) / SUB
                hit[s].append((ax + (bx - ax) * (y - ay) / (by - ay) - x0, d))
    rows = []
    for r in range(0, len(hit), SUB):
        acc = [0.0] * (w + 1)
        for h_ in hit[r:r + SUB]:
            h_.sort()
            wind = 0
            for (a, d), (b, _d) in zip(h_, h_[1:]):
                wind += d
                if wind and b > a:
                    ia, ib = int(a), int(b)
                    if ia == ib:
                        acc[ia] += b - a
                    else:
                        acc[ia] += ia + 1 - a
                        for i in range(ia + 1, ib):
                            acc[i] += 1
                        acc[ib] += b - ib
        rows.append(bytes(min(255, int(v * 255 / SUB + .5)) for v in acc))
    return x0, y0, rows


def _hv_dashes(pts, dash):
    out, cur, on, left = [], [pts[0]], True, dash[0]
    for (ax, ay), (bx, by) in zip(pts, pts[1:]):
        L, t = math.hypot(bx - ax, by - ay), 0.0
        while L - t > left:
            t += left
            q = (ax + (bx - ax) * t / L, ay + (by - ay) * t / L)
            if on:
                out.append(cur + [q])
            on, cur, left = not on, [q], dash[1 if on else 0]
        left -= L - t
        cur.append((bx, by))
    return out + ([cur] if on and len(cur) > 1 else [])


def hv_png(sc, scale=2.0):
    import struct
    import zlib
    scale = min(scale, (60e6 / (sc["w"] * sc["h"])) ** .5)
    W, H = max(1, round(sc["w"] * scale)), max(1, round(sc["h"] * scale))
    buf = bytearray(b"\xff") * (W * H * 3)
    rgb = lambda c: bytes(int(c[i:i + 2], 16) for i in (1, 3, 5))

    def rect(a, b, c, d, col):
        a, c, b, d = max(0, round(a)), min(W, round(c)), max(0, round(b)), min(H, round(d))
        if c > a:
            s = col * (c - a)
            for y in range(b, d):
                o = (y * W + a) * 3
                buf[o:o + len(s)] = s

    def blit(x0, y0, rows, col):
        cr, cg, cb = col
        for j, m in enumerate(rows):
            y = y0 + j
            if not 0 <= y < H:
                continue
            o = (y * W + x0) * 3
            for i, a in enumerate(m):
                if a and 0 <= x0 + i < W:
                    q = o + 3 * i
                    if a == 255:
                        buf[q:q + 3] = col
                    else:
                        buf[q] += (cr - buf[q]) * a // 255
                        buf[q + 1] += (cg - buf[q + 1]) * a // 255
                        buf[q + 2] += (cb - buf[q + 2]) * a // 255

    def stroke(pts, w, col, closed=False):
        pts = [p for i, p in enumerate(pts) if not i or math.hypot(p[0] - pts[i - 1][0], p[1] - pts[i - 1][1]) > 1e-6]
        if closed:
            pts = pts + [pts[0], pts[1]]
        w_, quads, m = max(1, round(w)), [], len(pts) - 1
        flat = [abs(a[0] - b[0]) < .01 or abs(a[1] - b[1]) < .01 for a, b in zip(pts, pts[1:])]
        for i in range(1, m):                     # Gelenk als kleine Kreisfläche
            if not (flat[i - 1] and flat[i]):
                quads.append([(pts[i][0] + w_ / 2 * math.cos(math.radians(t)), pts[i][1] - w_ / 2 * math.sin(math.radians(t)))
                              for t in range(0, 360, 30)])
        for i, ((ax, ay), (bx, by)) in enumerate(zip(pts, pts[1:])):
            L = math.hypot(bx - ax, by - ay)
            if L < 1e-6:
                continue
            if abs(ax - bx) < .01 or abs(ay - by) < .01:   # achsenparallel: scharf auf ganze Pixel
                e0, e1 = (w_ / 2 if i and flat[i - 1] else 0), (w_ / 2 if i < m - 1 and flat[i + 1] else 0)
                if abs(ax - bx) < .01:
                    a, (y0, y1) = round(ax - w_ / 2), ((ay - e0, by + e1) if by > ay else (by - e1, ay + e0))
                    rect(a, y0, a + w_, y1, col)
                else:
                    b, (x0, x1) = round(ay - w_ / 2), ((ax - e0, bx + e1) if bx > ax else (bx - e1, ax + e0))
                    rect(x0, b, x1, b + w_, col)
                continue
            nx, ny = -(by - ay) / L * w_ / 2, (bx - ax) / L * w_ / 2
            quads.append([(ax + nx, ay + ny), (bx + nx, by + ny), (bx - nx, by - ny), (ax - nx, ay - ny)])
        if quads:
            blit(*_hv_cover(quads), col)
    cache = {}
    for p in sc["prims"]:
        if p[0] == "text":
            _, x, y, a, s, b, c, t, _t = p
            s *= scale
            x, y, k = x * scale, round(y * scale + s * .355), s / 1024
            if a == "c":
                x -= _hv_text_w(t, s, b) / 2
            for ch in t:
                fx = int((x % 1) * 4) / 4
                key = (ch, b, s, fx)
                if key not in cache:
                    cs = [[(fx + u * k, -v * k) for u, v in q] for q in _hv_outline(ch, b)]
                    cache[key] = _hv_cover(cs) if cs else None
                if cache[key]:
                    gx, gy, rows = cache[key]
                    blit(math.floor(x) + gx, y + gy, rows, rgb(c))
                x += _hv_glyph(ch, b)[0] * k
            continue
        pts = [(x * scale, y * scale) for x, y in p[1]]
        fill, col, wd, dash = p[2:6] if p[0] == "poly" else (None,) + tuple(p[2:5])
        if fill:
            if len(pts) == 4 and pts[0][1] == pts[1][1]:
                rect(pts[0][0], pts[0][1], pts[2][0], pts[2][1], rgb(fill))
            else:
                blit(*_hv_cover([pts]), rgb(fill))
        if col:
            for q in (_hv_dashes(pts, [v * scale for v in dash]) if dash else [pts]):
                stroke(q, wd * scale, rgb(col), closed=p[0] == "poly")
    z, step = zlib.compressobj(6), W * 3
    dat = b"".join([z.compress(b"\0" + bytes(buf[o:o + step])) for o in range(0, len(buf), step)] + [z.flush()])
    chunk = lambda t, d: struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d))
    ppm = round(96 * scale / .0254)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", W, H, 8, 2, 0, 0, 0))
            + chunk(b"pHYs", struct.pack(">IIB", ppm, ppm, 1)) + chunk(b"IDAT", dat) + chunk(b"IEND", b""))


def hv_save(sc, path, page=""):
    """Schreibt die Matrix nach path; das Format folgt der Endung (.pdf, .svg, .png)."""
    path, ext = Path(path), Path(path).suffix.lower()
    data = (hv_svg(sc).encode("utf-8") if ext == ".svg" else hv_png(sc) if ext == ".png" else hv_pdf(sc, page, path.stem))
    tmp = path.with_name(path.name + ".tmp")
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp.write_bytes(data)
        tmp.replace(path)
    except OSError as e:
        raise HMAError(tr('Die Datei kann nicht in diesem Ordner gespeichert werden:\n  {0}\nGrund: {1}').format(path.parent, e))
    return path



_LIST_QUOTES = "\"'`\u201c\u201d\u201e\u201a\u2018\u2019\u00ab\u00bb"


def convert(table_file, schema, out_file=None, sheet="", log=print, template_text=None, table=None, out_format=None, model_only=False):
    """
    Erzeugt <out_file> (.hmcx). Standard: <Tabellenname>.hmcx neben der Tabelle.
    Gibt ein Dict mit Pfad, Kennzahlen und dem Protokolltext zurück.
    """
    table_file = Path(table_file)
    schema = normalize_schema(schema)
    m, st = schema["mapping"], schema["settings"]
    out_format = out_format or st.get("out_format", "hmc")
    if out_format == "view":
        out_format = "hmc"
    ext = ".json" if out_format == "hme" else ".hmcx"
    out_file = Path(out_file) if out_file else table_file.with_suffix(ext)
    project_name = out_file.stem
    out_file.parent.mkdir(parents=True, exist_ok=True)

    warnings = []

    def log_warn(code, message):
        warnings.append((code, message))

    try:
        prefix_re = re.compile(st["id_prefix_regex"]) if st["id_prefix_regex"] else None
        split_re = re.compile(st["list_split_regex"] or r"[;,]")
    except re.error as e:
        raise HMAError(tr('Ungültiger regulärer Ausdruck in den erweiterten Einstellungen: {0}').format(e))
    funde_suffix = st["descr_suffix"] if st["descr_suffix_on"] == "1" else ""
    kat_interface = set(schema["kategorie_interface"])
    outer_ignore = set(schema["group_outer_ignore"])
    inner_ignore = set(schema["group_inner_ignore"])
    filter_values = set(schema["filter_values"])
    errors = []  # (Titel, [Details], Hinweis) – bei Fehlern wird KEINE Datei erzeugt

    def strip_prefix(id_str):
        if not id_str:
            return ""
        return prefix_re.sub("", id_str) if prefix_re else id_str

    def parse_list(cell_text):
        if not cell_text:
            return []
        cell_text = str(cell_text).strip()
        if not cell_text or cell_text.lower() == "nan":
            return []
        # JSON-artige Liste ["A","B"] -> A,B; Anführungszeichen um einzelne IDs werden entfernt
        if cell_text[0] == "[" and cell_text[-1] == "]":
            cell_text = cell_text[1:-1]
        items = (p.strip().strip(_LIST_QUOTES).strip() for p in split_re.split(cell_text))
        return [strip_prefix(p) for p in items if p]

    if table is not None:  # bereits geladene Tabelle (z. B. aus der Datenbank-Abfrage)
        headers, rows, fmt_info = table
    else:
        headers, rows, fmt_info = load_table(table_file, st, sheet)
    req, opt = check_schema(schema, headers)
    if req or opt:
        raise HMAError(tr('Zuordnungsfehler in {0}: ').format(table_file.name) + "; ".join(req + opt))
    idx = {k: headers.index(c) for k, c in used_columns(schema)}

    tug_vals = {}

    def cell(row, key):
        i = idx.get(key)
        if i is None or i >= len(row):
            return ""
        return (row[i] or "").strip()

    def compose_id(row):
        parts = [cell(row, k) for k in ("id1", "id2", "id3", "id4") if k in idx]
        return "_".join(p for p in parts if p)

    # --- Zeilenfilter ---
    n_rows_total = len(rows)
    if m["filter_col"] and filter_values:
        kept = []
        for line_num, row in rows:
            if m["filter_col"] == PREFIX_COL:
                mm = prefix_re.match(compose_id(row)) if prefix_re else None
                val = mm.group(0).rstrip("_") if mm else ""
            else:
                val = cell(row, "filter_col")
            if val in filter_values:
                kept.append((line_num, row))
        rows = kept
        if not rows:
            raise HMAError(tr("Der Zeilenfilter lässt keine einzige Zeile übrig. Bitte die Filterwerte prüfen."))

    # --- Typischer Anwenderfehler: mehrere Projekte/Grabungen in einer Tabelle ---
    if prefix_re and not (m["filter_col"] and filter_values):
        pref = Counter()
        for _, row in rows:
            mm = prefix_re.match(compose_id(row))
            if mm:
                pref[mm.group(0).rstrip("_")] += 1
        if len(pref) > 1:
            errors.append((
                tr('Die Tabelle enthält {0} verschiedene Projekte/Grabungen (ID-Präfixe)').format(len(pref)),
                [tr('{0}: {1} Zeilen').format(p, n) for p, n in pref.most_common(12)],
                tr("Eine Matrix gilt immer für EINE Grabung. SE-Nummern wiederholen sich von Grabung zu Grabung; "
                "werden sie vermischt, entstehen doppelte IDs, falsche Verweise und Kreise. Lösung: im Tab "
                "'Werte' beim Zeilenfilter 'Projekt-Präfix der ID' wählen und EIN Projekt anhaken.")))

    # --- Template ---
    tpl_text = template_text if template_text is not None else TEMPLATE_XML
    root = ET.fromstring(tpl_text.encode("utf-8"))
    g1 = None
    for g in root.iter():
        if g.tag.split("}", 1)[-1] == "graph" and g.get("id") == "g1":
            g1 = g
            break
    if g1 is None:
        raise HMAError(tr("<graph id='g1'> im Template nicht gefunden."))
    for c in list(g1):
        g1.remove(c)

    node_type_conflicts = []

    # --- PASS 1: Knoten ---
    se_base = {}
    ref_index = {}
    dup_ids = {}
    se_line = {}
    ref_dups = []
    for line_num, row in rows:
        if len(row) > len(headers):
            preview = "; ".join(row[len(headers):][:3])
            raise HMAError(
                tr('Parsing-Fehler: Zeile {0} hat zusätzliche Felder (Spaltenverschiebung). Ursache sehr '
                   'wahrscheinlich: Anführungszeichen im Export oder falsches Trennzeichen. Auszug: {1}').format(line_num, preview))
        raw_id = compose_id(row)
        if not raw_id:
            continue
        base_id = strip_prefix(raw_id)
        if base_id in se_base:
            dup_ids.setdefault(base_id, []).append(line_num)

        name = cell(row, "name")
        descr = cell(row, "descr")
        kat = cell(row, "kategorie")
        node_type = "SURFACE" if (kat and kat in kat_interface) else "DEPOSIT"

        outer = cell(row, "group_outer")
        period_id = None if (not outer or outer in outer_ignore) else outer
        inner = cell(row, "group_inner") or None
        if inner in inner_ignore:
            inner = None
        phase_id = inner

        se_line[base_id] = line_num
        tug_vals[base_id] = raw_id
        se_base[base_id] = {"name": name, "description": descr, "has_funde": bool(descr),
                            "node_type": node_type, "period_id": period_id, "phase_id": phase_id, "kat": kat,
                            **{k: cell(row, k) for k in VIEW_KEYS}}
        if st["ref_key_col"]:
            key = strip_prefix(cell(row, "ref_key_col"))
            if key:
                if key in ref_index and ref_index[key] != base_id:
                    ref_dups.append(tr("Verweis-Wert '{0}' gehört zu mehreren SEs ({1}, {2})").format(key, ref_index[key], base_id))
                else:
                    ref_index.setdefault(key, base_id)

    if dup_ids:
        errors.append((
            tr('Doppelte IDs: {0} ID(s) kommen mehrfach vor').format(len(dup_ids)),
            [tr("'{0}' in den Zeilen {1}").format(k, ', '.join(str(x) for x in sorted(set(v + [se_line.get(k, 0)]))[:4]))
             for k, v in list(dup_ids.items())[:12]],
            tr("Häufigste Ursache: die Tabelle enthält mehrere Grabungen/Projekte, und der Projekt-Präfix wurde von "
            "der ID entfernt. Lösung: im Tab 'Werte' den Zeilenfilter auf EIN Projekt setzen (oder den "
            "ID-Präfix im Tab 'Erweitert' leeren / ein weiteres ID-Feld zuordnen).")))
    if ref_dups:
        errors.append((
            tr('Mehrdeutige Verweise: {0} Verweis-Wert(e) gehören zu mehreren SEs').format(len(ref_dups)),
            ref_dups[:12],
            tr("Die Spalte, auf die die Beziehungen verweisen, ist nicht eindeutig (z. B. SE-Nummern aus mehreren "
            "Grabungen). Lösung: Zeilenfilter auf EIN Projekt setzen.")))

    def resolve(token):
        if st["ref_key_col"]:
            return ref_index.get(token)
        return token if token in se_base else None

    # --- PASS 2: Beziehungen ---
    above_raw_base = []
    zeitgleich_raw_dirs_base = set()
    ident_raw_dirs_base = set()
    unresolved = Counter()
    for line_num, row in rows:
        raw_id = compose_id(row)
        if not raw_id:
            continue
        src_base = strip_prefix(raw_id)
        if src_base not in se_base:
            continue
        for t in parse_list(cell(row, "above")):
            r_ = resolve(t)
            if r_:
                above_raw_base.append((src_base, r_))
            else:
                unresolved[tr("liegt über")] += 1
        for t in parse_list(cell(row, "below")):
            r_ = resolve(t)
            if r_:
                above_raw_base.append((r_, src_base))
            else:
                unresolved[tr("liegt unter")] += 1
        for t in parse_list(cell(row, "contemp")):
            r_ = resolve(t)
            if r_:
                zeitgleich_raw_dirs_base.add((src_base, r_))
            else:
                unresolved[tr("zeitgleich")] += 1
        for t in parse_list(cell(row, "ident")):
            r_ = resolve(t)
            if r_ == src_base:
                log_warn("IDENT_SELF_REFERENCE", tr('{0} ident {1} (Selbstreferenz) – ignoriert').format(src_base, t))
                continue
            if not r_:
                log_warn("IDENT_TARGET_MISSING", tr('{0} ident {1} – Ziel-SE existiert nicht – ignoriert').format(src_base, t))
                continue
            ident_raw_dirs_base.add((src_base, r_))

    # --- Ident-Gruppen ---
    uf = UnionFind()
    for bid in se_base:
        uf.add(bid)
    for (a, b) in ident_raw_dirs_base:
        uf.union(a, b)
    for (a, b) in sorted(ident_raw_dirs_base):
        if (b, a) not in ident_raw_dirs_base:
            log_warn("IDENT_NOT_SYMMETRIC", tr('{0} ident {1}, aber {2} nennt {3} nicht (bitte in der Datenbank prüfen)').format(a, b, b, a))

    groups = {}
    for bid in se_base:
        groups.setdefault(uf.find(bid), []).append(bid)

    # --- Merge-IDs ---
    base_to_final = {}
    final_nodes = {}
    ident_members = {}

    def build_merged_id(members_sorted):
        merged_base = "=".join(members_sorted)   # immer volle Nummern: XTESTX_20=YTESTY_2
        if funde_suffix and any(se_base[x]["has_funde"] for x in members_sorted):
            return merged_base + funde_suffix
        return merged_base

    for members in groups.values():
        members_sorted = sorted(members, key=lambda x: (se_num(x), x))

        if len(members_sorted) == 1:
            mm = members_sorted[0]
            final_id = mm + funde_suffix if (funde_suffix and se_base[mm]["has_funde"]) else mm
            base_to_final[mm] = final_id
            final_nodes[final_id] = {k: se_base[mm][k] for k in ("name", "description", "node_type",
                                                                  "period_id", "phase_id", "kat") + VIEW_KEYS}
            continue

        smallest = members_sorted[0]
        if len(members_sorted) > 8:
            log_warn("IDENT_LARGE_GROUP",
                     tr("{0} SEs werden als identisch zusammengeführt (ab {1}) – sehr ungewöhnlich, bitte die Spalte 'ident mit' prüfen").format(len(members_sorted), members_sorted[0]))
        node_types = {se_base[x]["node_type"] for x in members_sorted}
        winner_type = se_base[smallest]["node_type"]
        merged_final_id = build_merged_id(members_sorted)

        if len(node_types) > 1:
            node_type_conflicts.append({
                "merged_node_id": merged_final_id, "members_sorted": members_sorted, "winner_type": winner_type,
                "types_by_se": {x: se_base[x]["node_type"] for x in members_sorted}})

        period_vals = [se_base[x]["period_id"] for x in members_sorted]
        phase_vals = [se_base[x]["phase_id"] for x in members_sorted]
        if len(set(period_vals)) > 1:
            log_warn("IDENT_GROUP_PERIOD_MISMATCH",
                     tr('Ident-Gruppe {0} hat unterschiedliche Perioden: {1} – kleinste ID gewinnt ({2}: {3})').format(members_sorted, sorted(set(period_vals), key=lambda x: str(x)), smallest, se_base[smallest]['period_id']))
        if len(set(phase_vals)) > 1:
            log_warn("IDENT_GROUP_PHASE_MISMATCH",
                     tr('Ident-Gruppe {0} hat unterschiedliche Phasen: {1} – kleinste ID gewinnt ({2}: {3})').format(members_sorted, sorted(set(phase_vals), key=lambda x: str(x)), smallest, se_base[smallest]['phase_id']))

        for x in members_sorted:
            base_to_final[x] = merged_final_id
        ident_members[merged_final_id] = list(members_sorted)

        parts = []
        for x in members_sorted:
            if (se_base[x]["description"] or "").strip() == "":
                continue
            parts.extend([tr('[SE {0}]').format(x), se_base[x]["description"], ""])
        final_nodes[merged_final_id] = {
            "name": se_base[smallest]["name"], "description": "\n".join(parts).rstrip(),
            "node_type": winner_type, "period_id": se_base[smallest]["period_id"],
            "phase_id": se_base[smallest]["phase_id"], "kat": se_base[smallest]["kat"],
            **view_fields([se_base[x] for x in members_sorted])}

    # --- Perioden/Phasen ---
    se_nodes = final_nodes
    periods = {}
    phases = {}
    for final_id, info in se_nodes.items():
        period_id, phase_id = info["period_id"], info["phase_id"]
        if period_id:
            periods.setdefault(period_id, {"name": period_id, "phase_ids": set(), "se_ids": set()})
            periods[period_id]["se_ids"].add(final_id)
        if phase_id:
            phases.setdefault(phase_id, {"name": phase_id, "period_id": None, "se_ids": set()})
            phases[phase_id]["se_ids"].add(final_id)
            if period_id:
                phases[phase_id]["period_id"] = period_id
                periods.setdefault(period_id, {"name": period_id, "phase_ids": set(), "se_ids": set()})
                periods[period_id]["phase_ids"].add(phase_id)

    # --- Kanten ---
    above_set = set()
    for (s_base, t_base) in above_raw_base:
        s, t = base_to_final.get(s_base), base_to_final.get(t_base)
        if not s or not t or s == t:
            continue
        above_set.add((s, t))
    above_edges = [(s, t, "ABOVE") for (s, t) in sorted(above_set)]

    zeitgleich_dirs_final = set()
    for (a_base, b_base) in zeitgleich_raw_dirs_base:
        a, b = base_to_final.get(a_base), base_to_final.get(b_base)
        if not a or not b or a == b:
            continue
        zeitgleich_dirs_final.add((a, b))

    zeitgleich_edges = []
    emitted_pairs = set()
    for (a, b) in sorted(zeitgleich_dirs_final):
        pair = frozenset((a, b))
        if pair in emitted_pairs:
            continue
        if (b, a) not in zeitgleich_dirs_final:
            log_warn("CONTEMPORARY_NOT_SYMMETRIC", tr('{0} zeitgleich {1}, aber {2} nicht zeitgleich {3}').format(a, b, b, a))
        src, tgt = sorted((a, b))
        zeitgleich_edges.append((src, tgt, "CONTEMPORARY"))
        emitted_pairs.add(pair)

    # --- Optional: T (Top surface), G (Interface to Geology), U (Unexcavated) ---
    TUG_DEF = {"T": ("TOP_SURFACE", "Top surface", "0"), "G": ("GEOLOGY", "Interface to Geology", "2"),
               "U": ("UNEXCAVATED", "Unexcavated", "1")}
    tug_nodes = {}
    tug_sel = {k: set(schema[f"tug_{k.lower()}_values"]) for k in "TGU"}
    for k in "TGU":
        if st[f"tug_{k.lower()}_on"] == "1":
            if out_format == "hme":
                log_warn("HME_NO_TUG", tr('{0} ({1}) gibt es im HME nicht – wird für die HME-Ausgabe weggelassen.').format(TUG_DEF[k][1], k))
            else:
                tug_nodes[k] = TUG_DEF[k]
    if tug_nodes:
        for k in tug_nodes:
            if k in se_nodes or k in se_base:
                raise HMAError(tr("Eine SE hat die ID '{0}' – das kollidiert mit dem Node '{1}' ({2}). Bitte T/G/U deaktivieren oder "
                                  'die SE-ID ändern.').format(k, TUG_DEF[k][1], k))
        extra = set()
        counts_tug = {k: 0 for k in "TGU"}
        for base, raw in tug_vals.items():
            fin = base_to_final.get(base)
            if not fin:
                continue
            for k in "TGU":
                if k in tug_nodes and tug_sel[k] and raw in tug_sel[k]:
                    counts_tug[k] += 1
                    extra.add(("T", fin) if k == "T" else (fin, k))
        for k in "TGU":
            if k in tug_nodes and tug_sel[k] and not counts_tug[k]:
                log_warn("TUG_NO_MATCH", tr('{0} ({1}): Die gewählten SE-IDs kommen in der Tabelle nicht vor.').format(TUG_DEF[k][1], k))
        # Standardkette T → U → G, wenn keine eigenen Werte gewählt sind
        if "T" in tug_nodes and "U" in tug_nodes and not tug_sel["T"]:
            extra.add(("T", "U"))
        if "U" in tug_nodes and "G" in tug_nodes and not tug_sel["G"]:
            extra.add(("U", "G"))
        if "T" in tug_nodes and "G" in tug_nodes and "U" not in tug_nodes and not tug_sel["T"] and not tug_sel["G"]:
            extra.add(("T", "G"))
        above_edges = sorted(set(above_edges) | {(a, b, "ABOVE") for (a, b) in extra})

    if out_format == "hme" and zeitgleich_edges:
        log_warn("HME_NO_CONTEMPORARY", tr("{0} 'zeitgleich'-Beziehung(en) gibt es im HME nicht – sie werden für die HME-Ausgabe weggelassen.").format(len(zeitgleich_edges)))
    edges = above_edges + zeitgleich_edges

    # --- Logikprüfungen: es wird nur eine Datei erzeugt, die HMC auch öffnen kann ---
    # Gleicher Text in übergeordneter/untergeordneter Gruppe (oder wie eine SE-ID) ist erlaubt:
    # intern bekommen die Gruppen eindeutige IDs, der angezeigte Name bleibt gleich.
    used_ids = set(se_nodes) | set(tug_nodes)
    pid_emit, phid_emit = {}, {}

    def uniq(base):
        cand, n = base, 2
        while cand in used_ids:
            cand = f"{base}_{n}"
            n += 1
        used_ids.add(cand)
        return cand
    for pid in sorted(periods):
        pid_emit[pid] = uniq(pid)
    for phid in sorted(phases):
        phid_emit[phid] = uniq(phid)

    adj = {}
    for (s, t, _) in above_edges:
        adj.setdefault(s, []).append(t)
    cyc = [c for c in strongly_connected(adj) if len(c) > 1]
    if cyc:
        cyc.sort(key=len, reverse=True)
        details = []
        for c in cyc[:6]:
            path = shortest_cycle(adj, c)
            shown = ", ".join(sorted(c, key=lambda x: (se_num(x), x))[:8]) + (" …" if len(c) > 8 else "")
            details.append(tr('{0} SEs im Kreis, z. B.: {1}   [betroffen: {2}]').format(len(c), ' → '.join(path), shown))
        errors.append((
            tr('Zyklische Stratigraphie: {0} Kreis-Gruppe(n), insgesamt {1} SEs').format(len(cyc), sum(len(c) for c in cyc)),
            details,
            tr("A liegt über B, B über C und C wieder über A ist stratigraphisch unmöglich; HMC kann so eine Matrix "
            "nicht öffnen. Ursachen: Fehler in den Daten, falsch zugeordnete Spalten, oder mehrere Grabungen "
            "vermischt (Zeilenfilter!).")))

    if errors:
        msg = [tr('Es wurde KEINE {0}-Datei erzeugt, weil die Daten logische Fehler enthalten, mit denen {1} die Datei '
                  'nicht öffnen könnte:').format(ext, 'HME' if out_format == 'hme' else 'HMC'), ""]
        for i, (title, details, hint) in enumerate(errors, start=1):
            msg.append(f"{i}. {title}")
            msg.extend("     - " + d for d in details)
            if len(details) >= 12:
                msg.append("     - …")
            msg.append(tr('   Hinweis: {0}').format(hint))
            msg.append("")
        raise HMAError("\n".join(msg).rstrip())

    # Widersprüche zeitgleich/über (Warnung): A über B, aber A zeitgleich B
    cparent = {}

    def cfind(x):
        cparent.setdefault(x, x)
        while cparent[x] != x:
            cparent[x] = cparent[cparent[x]]
            x = cparent[x]
        return x

    for (a, b, _) in zeitgleich_edges:
        cparent[cfind(a)] = cfind(b)
    for (s, t, _) in above_edges:
        if cfind(s) == cfind(t):
            log_warn("STRAT_CONTEMPORARY_CONFLICT", tr('{0} liegt über {1}, ist aber (direkt oder über Dritte) auch zeitgleich – Widerspruch in den Daten').format(s, t))
    if len(se_nodes) + len(periods) + len(phases) > 2000:
        log_warn("HMC_LARGE", tr('{0} Nodes – sehr große Matrix, HMC kann langsam werden. Besser einzeln nach Projekt/Zeitraum filtern.').format(len(se_nodes)))

    if model_only:  # nur für die Voransicht: nichts schreiben
        return {"model": {"out_format": out_format, "se_nodes": se_nodes, "periods": periods, "phases": phases,
                          "above_edges": above_edges, "zeitgleich_edges": zeitgleich_edges, "tug_nodes": tug_nodes,
                          "hme_types": schema["hme_types"], "idents": ident_members,
                          "base": se_base, "base_final": base_to_final, "base_above": set(above_raw_base),
                          "base_same": set(zeitgleich_raw_dirs_base),
                          "hme_undated": st.get("hme_undated", "1") == "1"},
                "warnings": warnings}

    hme_conflict = False
    if out_format == "hme":
        hme_data, hme_conflict, hme_info = build_hme(se_nodes, periods, phases, above_edges,
                                                     undated_groups=st.get("hme_undated", "1") == "1",
                                                     type_map=schema.get("hme_types") or {})
        tc = Counter(n["type"] for n in hme_data["nodes"])
        log(tr("  HME-Node-Typen: ") + ", ".join(f"{k} {tc[k]}" for k in HME_TYPES if tc.get(k)))
        if hme_info["undated"]:
            log(tr("  HME: {0} Units ohne übergeordnete Gruppe -> {1} Phase(n) 'unknown-N' (je nach stratigraphischer "
                   'Lage zwischen den datierten Gruppen)').format(hme_info['undated'], hme_info['unknown_groups']))
            if hme_info["contradict"]:
                log_warn("HME_UNKNOWN_CONTRADICTION", tr('{0} Unit(s) ohne Gruppe liegen zwischen Gruppen, die sich stratigraphisch widersprechen; die '
                                                         "Zuordnung zu 'unknown-N' ist dort nur ungefähr.").format(hme_info['contradict']))
        elif st.get("hme_undated", "1") != "1" and any(not i["period_id"] for i in se_nodes.values()):
            log_warn("HME_UNDATED_BAND", tr("Units ohne übergeordnete Gruppe stehen im HME in einem eigenen Band am "
                                          "Ende. Option 'Undatierte Units in unknown-Phasen einordnen' aktivieren."))
        if hme_conflict:
            log_warn("HME_PHASE_ORDER", tr("Die übergeordneten Gruppen (HME: Phasen) überlappen sich stratigraphisch "
                                         "(Zyklus zwischen den Gruppen); die Reihenfolge der Phasen folgt der mittleren "
                                         "stratigraphischen Tiefe. Bitte im HME unter 'Validate' prüfen."))
        tmp_file = out_file.with_name(out_file.name + ".tmp")
        try:
            tmp_file.write_text(json.dumps(hme_data, indent=2, ensure_ascii=False), encoding="utf-8")
        except (PermissionError, OSError) as e:
            raise HMAError(tr('Die Datei kann nicht in diesem Ordner gespeichert werden:\n  {0}\nGrund: {1}').format(out_file.parent, e))
        problems = verify_hme(tmp_file)
        if problems:
            tmp_file.unlink()
            raise HMAError(tr("Die erzeugte Datei hat die Selbstprüfung nicht bestanden und wurde verworfen:\n  - ")
                            + "\n  - ".join(problems))
        tmp_file.replace(out_file)
        edge_counter = len(hme_data["edges"]) + 1
    else:
        # --- Graph bauen ---
        graph_id_counter = 2
        graph_containers = {("root", None): g1}
        for pid in sorted(periods):
            pnode = ET.SubElement(g1, "node", {"id": pid_emit[pid]})
            pgraph = ET.SubElement(pnode, "graph", {"edgedefault": "directed", "id": f"g{graph_id_counter}"})
            graph_id_counter += 1
            pnode.append(make_hmcnode(pid_emit[pid], pid, "", "PERIOD_GROUP", open_flag=True))
            graph_containers[("period", pid)] = pgraph

        for phid, ph in sorted(phases.items()):
            parent = graph_containers.get(("period", ph["period_id"]), g1)
            phnode = ET.SubElement(parent, "node", {"id": phid_emit[phid]})
            phgraph = ET.SubElement(phnode, "graph", {"edgedefault": "directed", "id": f"g{graph_id_counter}"})
            graph_id_counter += 1
            phnode.append(make_hmcnode(phid_emit[phid], phid, "", "PHASE_GROUP", open_flag=True))
            graph_containers[("phase", phid)] = phgraph

        for se_id, info in sorted(se_nodes.items()):
            key = ("root", None)
            if info["phase_id"] and ("phase", info["phase_id"]) in graph_containers:
                key = ("phase", info["phase_id"])
            elif info["period_id"] and ("period", info["period_id"]) in graph_containers:
                key = ("period", info["period_id"])
            node = ET.SubElement(graph_containers[key], "node", {"id": se_id})
            node.append(make_hmcnode(se_id, info["name"], info["description"], info["node_type"]))

        for k, (ttype, tname, tlayer) in sorted(tug_nodes.items()):
            node = ET.SubElement(g1, "node", {"id": k})
            node.append(make_hmcnode(k, tname, "", ttype, layer=tlayer))

        edge_counter = 1
        for (src, tgt, etype) in edges:
            e = ET.SubElement(g1, "edge", {"id": f"e{edge_counter}", "source": src, "target": tgt})
            d = ET.SubElement(e, "data", {"key": "d2"})
            d.append(make_hmcedge(etype))
            edge_counter += 1

        g1.set("parse.nodes", str(len(se_nodes) + len(periods) + len(phases) + len(tug_nodes)))
        g1.set("parse.edges", str(edge_counter - 1))

        # --- XML zusammensetzen ---
        indent(g1)
        new_g1_xml = ET.tostring(g1, encoding="unicode")
        try:
            graph_start = tpl_text.index('<graph edgedefault="directed" id="g1"')
            data_pos = tpl_text.index('<data key="d3"')
        except ValueError:
            raise HMAError(tr("Template hat nicht die erwartete Struktur (graph g1 / data d3)."))
        close_pos = tpl_text.rfind("</graph>", 0, data_pos)
        graph_end = close_pos + len("</graph>")
        matrix_xml = tpl_text[:graph_start] + new_g1_xml + tpl_text[graph_end:]

        project_xml = ('<?xml version="1.0" encoding="UTF-8" ?>\n'
                       f'<ProjectProperties Name="{escape(project_name, {chr(34): "&quot;"})}" '
                       'Description="" ExcavationSite=""></ProjectProperties>\n')

        # Alles als reines ASCII (Zeichenreferenzen): Umlaute/ß/Sonderzeichen bleiben unabhängig davon korrekt,
        # wie HMC die Dateien einliest.
        tmp_file = out_file.with_name(out_file.name + ".tmp")
        try:
            with zipfile.ZipFile(tmp_file, "w", zipfile.ZIP_DEFLATED) as zf:
                zf.writestr("matrix.xml", ascii_xml(matrix_xml))
                zf.writestr("project.xml", ascii_xml(project_xml))
        except (PermissionError, OSError) as e:
            try:
                tmp_file.unlink()
            except Exception:
                pass
            raise HMAError(
                tr('Die Datei kann nicht in diesem Ordner gespeichert werden:\n'
                   '  {0}\n'
                   'Grund: {1}\n'
                   "Meist fehlt die Schreibberechtigung (z. B. Ordner unter 'C:\\Program Files') oder die Datei ist in "
                   "einem anderen Programm (HMC) geöffnet. Bitte oben bei 'Speicherort (.hmcx)' einen Ordner wählen, in "
                   'dem du schreiben darfst (z. B. Dokumente oder Desktop).').format(out_file.parent, e))
        problems = verify_hmcx(tmp_file)
        if problems:
            tmp_file.unlink()
            raise HMAError(tr("Die erzeugte Datei hat die Selbstprüfung nicht bestanden und wurde verworfen:\n  - ")
                            + "\n  - ".join(problems[:10]))
        tmp_file.replace(out_file)

    # --- Protokoll ---
    warn_map = {}
    for code, msg in warnings:
        warn_map.setdefault(code, []).append(msg)

    def section(lines, title, codes, empty_text=tr("keine Fehler")):
        lines.append("=" * 60)
        lines.append(title)
        lines.append("=" * 60)
        lines.append("")
        if not any(warn_map.get(c) for c in codes):
            lines.append(empty_text)
            lines.append("")
            return
        for c in codes:
            msgs = warn_map.get(c, [])
            if msgs:
                lines.append(c)
                lines.append(tr('{0} Fehler gefunden').format(len(msgs)))
                lines.extend(msgs)
                lines.append("")

    rep = [tr('Projekt: {0}').format(project_name), tr('Tabelle: {0}').format(table_file.name)
           + (f" ({tr('Tabelle') if table_file.suffix.lower() in DB_FILE_EXT else tr('Blatt')}: {sheet or tr('erste')})"
              if table_file.suffix.lower() in SHEET_EXT else ""),
           tr('Zeitpunkt: {0}').format(datetime.now().strftime('%Y-%m-%d %H:%M:%S')), tr('Erzeugt mit: HMA v{0}').format(APP_VERSION),
           tr("Spaltenzuordnung:")]
    id_cols = [m[k] for k in ("id1", "id2", "id3", "id4") if m[k]]
    rep.append(tr("  ID: ") + " + ".join(id_cols) + (tr(" (mit _ verbunden)") if len(id_cols) > 1 else ""))
    labels = [("name", "Name"), ("descr", tr("Funde/Beschreibung")), ("kategorie", tr("Kategorie")),
              ("group_outer", tr("Übergeordnete Gruppe")), ("group_inner", tr("Untergeordnete Gruppe")),
              ("above", tr("liegt über")), ("below", tr("liegt unter")),
              ("contemp", tr("zeitgleich mit")), ("ident", tr("ident mit"))]
    for k, lab in labels:
        if m[k]:
            rep.append(f"  {lab}: {m[k]}")
    if st["ref_key_col"]:
        rep.append(tr("  Beziehungen verweisen auf: Spalte '{0}'").format(st['ref_key_col']))
    if kat_interface:
        rep.append(tr("  Interface-Werte (Kategorie): ") + ", ".join(sorted(kat_interface)))
    if outer_ignore:
        rep.append(tr("  Ignorierte Werte (übergeordnete Gruppe): ") + ", ".join(sorted(outer_ignore)))
    for k in "TGU":
        if k in tug_nodes:
            sel = sorted(tug_sel[k])
            rep.append(tr('  {0} ({1}): aktiv').format(TUG_DEF[k][1], k)
                       + (tr(', SEs: {0}').format(', '.join(sel)) if sel else tr(" (Standardverbindung)")))
    if inner_ignore:
        rep.append(tr("  Ignorierte Werte (untergeordnete Gruppe): ") + ", ".join(sorted(inner_ignore)))
    if m["filter_col"] and filter_values:
        fname = tr("Projekt-Präfix der ID") if m["filter_col"] == PREFIX_COL else m["filter_col"]
        rep.append(tr('  Zeilenfilter: {0} = {1}  ({2} von {3} Zeilen)').format(fname, ', '.join(sorted(filter_values)), len(rows), n_rows_total))
    rep.append(tr('Ergebnis: {0} Nodes, {1} übergeordnete Gruppen, {2} untergeordnete Gruppen, {3} Kanten  ({4})').format(len(se_nodes) + len(tug_nodes), len(periods), len(phases), edge_counter - 1, fmt_info))
    if unresolved:
        rep.append(tr("Hinweis: Verweise auf SEs, die nicht in der Tabelle stehen, wurden übersprungen (")
                   + ", ".join(f"{k}: {v}" for k, v in unresolved.items())
                   + tr(") – normal bei Teilauszügen."))
    rep.append("")

    lines = []
    lines.append("=" * 60)
    lines.append(tr("1. Node-Type Fehler (DEPOSIT / SURFACE)"))
    lines.append("=" * 60)
    lines.append("")
    if not node_type_conflicts:
        lines += [tr("keine Fehler"), ""]
    else:
        lines += [tr('{0} Konflikt(e) gefunden (für jeden Konflikt wurde der Typ der numerisch kleinsten SE übernommen).').format(len(node_type_conflicts)), ""]
        for i, c in enumerate(node_type_conflicts, start=1):
            lines += [tr('Konflikt {0}').format(i), tr('Merged Node: {0}').format(c['merged_node_id']),
                      tr('Ident-Gruppe (Base-IDs): {0}').format(', '.join(c['members_sorted'])),
                      tr('Übernommener Typ (kleinste SE): {0}').format(c['winner_type']), tr("Typen je SE:")]
            lines += [f"- {x}: {c['types_by_se'].get(x, '')}" for x in c["members_sorted"]]
            lines.append("")
    section(lines, tr("2. Gleichsetzung (ident)"),
            ["IDENT_SELF_REFERENCE", "IDENT_TARGET_MISSING", "IDENT_NOT_SYMMETRIC", "IDENT_GROUP_PERIOD_MISMATCH",
             "IDENT_GROUP_PHASE_MISMATCH"])
    section(lines, tr("3. Zeitgleich-Setzung"), ["CONTEMPORARY_NOT_SYMMETRIC"])
    section(lines, tr("4. Gruppen (übergeordnet / untergeordnet)"), ["PHASE_OBJECT_DOUBLE_ASSIGNMENT"])
    section(lines, tr("5. Stratigraphie und Größe"), ["STRAT_CONTEMPORARY_CONFLICT", "IDENT_LARGE_GROUP", "HMC_LARGE"])
    report = "\n".join(rep + lines).rstrip() + "\n"

    log(tr('  {0} Nodes, {1} + {2} Gruppen, {3} Kanten').format(len(se_nodes), len(periods), len(phases), edge_counter - 1))
    return {"hmcx": out_file, "format": out_format, "project": project_name, "nodes": len(se_nodes), "periods": len(periods),
            "phases": len(phases), "edges": edge_counter - 1, "warnings": len(warnings),
            "conflicts": len(node_type_conflicts), "report": report}


# ---------------------------------------------------------------------------
# Oberfläche
# ---------------------------------------------------------------------------
ID_KEYS = ["id1", "id2", "id3", "id4"]
NONE_LABEL = tr("(nicht verwenden)")
NO_FILTER = tr("(kein Filter)")
PREFIX_LABEL = tr("(Projekt-Präfix der ID, z. B. XTESTX)")
REF_DEFAULT = tr("(zusammengesetzte ID)")
C_OK, C_BAD, C_MUTED = "#1b7a2b", "#b00020", "#777777"


def run_gui(config_path=None):
    import tkinter as tk
    from tkinter import filedialog, messagebox, simpledialog, ttk

    class Tooltip:
        def __init__(self, widget, text):
            self.w, self.text, self.tip = widget, text, None
            widget.bind("<Enter>", self.show)
            widget.bind("<Leave>", self.hide)

        def show(self, _e=None):
            if self.tip or not self.text:
                return
            self.tip = tk.Toplevel(self.w)
            self.tip.wm_overrideredirect(True)
            self.tip.wm_geometry(f"+{self.w.winfo_rootx() + 20}+{self.w.winfo_rooty() + self.w.winfo_height() + 4}")
            tk.Label(self.tip, text=self.text, justify="left", background="#ffffe0", foreground="#1c1f23", relief="solid",
                     borderwidth=1, wraplength=440, padx=6, pady=3).pack()

        def hide(self, _e=None):
            if self.tip:
                self.tip.destroy()
                self.tip = None

    class SearchCombobox(ttk.Combobox):
        """Combobox mit Textsuche: Tippen filtert die Liste (z. B. 'liegt'), Enter/Pfeil-runter öffnet sie.
        Der Wert wird erst übernommen, wenn er genau einem Eintrag entspricht (sonst springt er zurück)."""

        def __init__(self, parent, variable, **kw):
            self._ext = variable
            self._txt = tk.StringVar(value=variable.get())
            self._all = []
            kw["textvariable"] = self._txt
            kw["state"] = "normal"
            super().__init__(parent, **kw)
            variable.trace_add("write", lambda *a: self._sync_in())
            self.bind("<KeyRelease>", self._key)
            self.bind("<<ComboboxSelected>>", self._selected, add="+")
            self.bind("<FocusOut>", lambda e: self.after(250, self._commit), add="+")
            self.bind("<Return>", self._enter, add="+")
            self.bind("<ButtonPress-1>", self._hook_list, add="+")
            self._picked = None
            self._hook_list()

        def _hook_list(self, _e=None):
            # Tk wählt per Listen-Index aus der vollen Werteliste; bei gefilterter Liste wäre das die falsche Spalte.
            # Daher den angeklickten Text direkt aus der Liste lesen.
            try:
                lb = f"{self}.popdown.f.l"
                if not getattr(self, "_hooked", False):
                    self.tk.call("ttk::combobox::PopdownWindow", str(self))
                    lbw = self.nametowidget(lb)
                    lbw.bind("<ButtonRelease-1>", lambda e, w=lbw: self._pick_from(w, e), add="+")
                    lbw.bind("<Return>", lambda e, w=lbw: self._pick_from(w, e, key=True), add="+")
                    self._hooked = True
            except Exception:
                pass

        def _pick_from(self, w, e, key=False):
            try:
                if key:
                    sel = w.curselection()
                    idx = sel[0] if sel else None
                else:
                    idx = w.nearest(e.y)
                self._picked = w.get(idx) if idx is not None else None
            except Exception:
                self._picked = None


        def set_values(self, values):
            self._all = list(values)
            self.configure(values=self._all)

        def _sync_in(self):
            if self._txt.get() != self._ext.get():
                self._txt.set(self._ext.get())
            self.configure(values=self._all)

        def _matches(self):
            t = self._txt.get().strip().lower()
            return [v for v in self._all if t in v.lower()] if t else list(self._all)

        def _key(self, e):
            if e.keysym in ("Up", "Down", "Return", "Tab", "Escape", "Left", "Right", "Home", "End",
                            "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R"):
                return
            self.configure(values=self._matches())

        def _selected(self, _e=None):
            if self._picked:
                self._txt.set(self._picked)
                self._picked = None
            self._ext.set(self._txt.get())
            self.configure(values=self._all)

        def _popup_open(self):
            try:
                return bool(int(self.tk.call("winfo", "ismapped", f"{self}.popdown")))
            except Exception:
                return False

        def _commit(self, _e=None):
            if self._popup_open():
                self.after(300, self._commit)  # Liste offen: später erneut prüfen, Klick-Auswahl nicht überschreiben
                return
            text = self._txt.get().strip()
            if not text:
                self._ext.set("")
            else:
                exact = next((v for v in self._all if v.lower() == text.lower()), None)
                if exact is not None:
                    self._ext.set(exact)
                    self._txt.set(exact)
                else:
                    self._txt.set(self._ext.get())
            self.configure(values=self._all)

        def _enter(self, _e=None):
            m = self._matches()
            if len(m) == 1:
                self._txt.set(m[0])
                self._ext.set(m[0])
                self.configure(values=self._all)
            else:
                self.configure(values=m)
                try:
                    self.tk.call("ttk::combobox::Post", str(self))
                except Exception:
                    pass

    AUTO_LABEL = tr("(automatisch)")
    EX_LEAD, EX_ETC = tr("Bsp.: "), "..., etc."

    class MultiPick(ttk.Frame):
        """Durchsuchbare Mehrfachauswahl: Suchfeld + scrollbare Liste, Klick schaltet einen Eintrag ein/aus."""

        def __init__(self, parent, selected, on_change=None, height=6, width=46):
            super().__init__(parent)
            self.sel, self.on_change = selected, on_change
            self.items, self.shown = [], []
            self.q = tk.StringVar()
            top = ttk.Frame(self)
            top.pack(fill="x")
            ttk.Label(top, text=tr("Suchen:")).pack(side="left")
            self.entry = ttk.Entry(top, textvariable=self.q, width=24)
            self.entry.pack(side="left", padx=4)
            self.btn_clear = ttk.Button(top, text=tr("Auswahl leeren"), command=self.clear)
            self.btn_clear.pack(side="left", padx=4)
            self.lbl = ttk.Label(top, text="", foreground=C_MUTED)
            self.lbl.pack(side="left", padx=6)
            body = ttk.Frame(self)
            body.pack(fill="x", pady=(3, 0))
            self.lb = tk.Listbox(body, height=height, width=width, exportselection=False, activestyle="none",
                                 selectmode="browse")
            sb = ttk.Scrollbar(body, orient="vertical", command=self.lb.yview)
            self.lb.configure(yscrollcommand=sb.set)
            self.lb.pack(side="left", fill="x", expand=True)
            sb.pack(side="left", fill="y")
            self.q.trace_add("write", lambda *a: self.refresh())
            self.lb.bind("<ButtonRelease-1>", self._click)
            self.lb.bind("<MouseWheel>", self._wheel)
            self.lb.bind("<Button-4>", self._wheel)
            self.lb.bind("<Button-5>", self._wheel)

        def _wheel(self, e):
            if sys.platform == "darwin":
                self.lb.yview_scroll(wheel_units(e), "units")
                return "break"
            d = -1 if (e.delta > 0 if e.delta else e.num == 4) else 1
            self.lb.yview_scroll(d * 2, "units")
            return "break"

        def set_items(self, items):
            self.items = list(items)
            self.refresh()

        def set_enabled(self, on):
            st = "normal" if on else "disabled"
            for w in (self.entry, self.btn_clear):
                w.configure(state=st)
            self.lb.configure(state=st)

        def refresh(self):
            top = self.lb.yview()[0]
            t = self.q.get().strip().lower()
            allv = self.items + sorted(v for v in self.sel if v not in set(self.items))
            self.shown = [v for v in allv if t in v.lower()] if t else allv
            self.lb.delete(0, "end")
            for v in self.shown:
                self.lb.insert("end", ("✓  " if v in self.sel else "     ") + v)
            self.lb.yview_moveto(top)
            n = len(self.sel)
            self.lbl.configure(text=tr("keine Auswahl") if not n else tr('{0} ausgewählt').format(n) if n > 3 else
                               tr("ausgewählt: ") + ", ".join(sorted(self.sel)))

        def _click(self, e):
            try:
                i = self.lb.nearest(e.y)
                v = self.shown[i]
            except Exception:
                return
            (self.sel.discard if v in self.sel else self.sel.add)(v)
            self.refresh()
            if self.on_change:
                self.on_change()

        def clear(self):
            self.sel.clear()
            self.refresh()
            if self.on_change:
                self.on_change()

    class ScrollFrame(ttk.Frame):
        def __init__(self, parent):
            super().__init__(parent)
            self.canvas = tk.Canvas(self, highlightthickness=0, borderwidth=0)
            vsb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
            self.canvas.configure(yscrollcommand=vsb.set)
            self.canvas.pack(side="left", fill="both", expand=True)
            self._need = False
            self.inner = ttk.Frame(self.canvas)
            win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")

            def update_bar(_e=None):
                # Scrollbalken nur anzeigen, wenn der Inhalt höher ist als das sichtbare Fenster
                try:
                    ch = self.canvas.winfo_height()
                    if ch <= 1 or not self.winfo_ismapped():
                        return
                    need_h = self.inner.winfo_reqheight()
                    need = need_h > ch
                    self.canvas.configure(scrollregion=(0, 0, self.canvas.winfo_width(), max(need_h, ch)))
                    if need and not self._need:
                        vsb.pack(side="right", fill="y")
                    elif not need:
                        if self._need:
                            vsb.pack_forget()
                        self.canvas.yview_moveto(0)
                    self._need = need
                except Exception:
                    pass

            def poll():
                update_bar()
                self.after(300, poll)

            self.inner.bind("<Configure>", update_bar)
            self.canvas.bind("<Configure>", lambda e: (self.canvas.itemconfigure(win, width=e.width), update_bar()))
            self.after(300, poll)

            def wheel(e):
                if not self._need:
                    return
                self.canvas.yview_scroll(wheel_units(e), "units")

            self.canvas.bind("<Enter>", lambda e: (self.canvas.bind_all("<MouseWheel>", wheel),
                                                  self.canvas.bind_all("<Button-4>", wheel),
                                                  self.canvas.bind_all("<Button-5>", wheel)))
            self.canvas.bind("<Leave>", lambda e: (self.canvas.unbind_all("<MouseWheel>"),
                                                  self.canvas.unbind_all("<Button-4>"),
                                                  self.canvas.unbind_all("<Button-5>")))

    class App(tk.Tk):
        def __init__(self):
            super().__init__()
            if sys.platform.startswith("linux"):  # das Standard-Thema von Tk unter Linux ist schlecht lesbar
                ttk.Style(self).theme_use("clam")
                bg = ttk.Style(self).lookup("TFrame", "background")
                self.configure(bg=bg)
                self.option_add("*Toplevel.background", bg)
            self.title(f"{APP_NAME} v{APP_VERSION}")
            self.minsize(900, 640)
            self.store = ConfigStore(config_path or pick_config_path())
            self.headers, self.rows = [], []
            self.files = []
            self.sheets = []
            self._stamp = None
            self._busy = False
            self._last_hmcx = None
            self._vl_key = None
            self._report = ""
            try:
                self._icon64 = tk.PhotoImage(data=ICON_64_B64)
                self.iconphoto(True, self._icon64)
            except Exception:
                self._icon64 = None

            last = self.store.data.get("last", {})
            names = sorted(self.store.data["schemas"])
            start_name = last.get("schema") if last.get("schema") in self.store.data["schemas"] else \
                (names[0] if names else "")
            sc = normalize_schema(last) if last.get("mapping") else \
                (self.store.data["schemas"][start_name] if start_name else normalize_schema({}))

            self.v_schema = tk.StringVar(value=start_name)
            self.v_file = tk.StringVar(value="")
            self.v_out = tk.StringVar(value="")
            self.v_sheet = tk.StringVar(value="")
            self.map_vars = {k: tk.StringVar(value=sc["mapping"][k]) for k in MAP_KEYS}
            self.set_vars = {k: tk.StringVar(value=sc["settings"][k]) for k in DEFAULT_SETTINGS}
            self.v_suffix_on = tk.BooleanVar(value=sc["settings"]["descr_suffix_on"] == "1")
            self.v_ref = tk.StringVar(value=sc["settings"]["ref_key_col"])
            self.v_filter_disp = tk.StringVar(value="")
            self.kat_interface = set(sc["kategorie_interface"])
            self.hme_types = dict(sc["hme_types"])
            self.frame_colors = dict(sc["frame_colors"])
            self.node_shapes = dict(sc["node_shapes"])
            self.band_colors = dict(sc["band_colors"])
            self.band_order = list(sc["band_order"])
            self.outer_ignore = set(sc["group_outer_ignore"])
            self.inner_ignore = set(sc["group_inner_ignore"])
            self.tug_sel = {k: set(sc[f"tug_{k}_values"]) for k in "tgu"}
            self.filter_values = set(sc["filter_values"])
            self.v_tug_on = {k: tk.BooleanVar(value=sc["settings"][f"tug_{k}_on"] == "1") for k in "tgu"}
            self.v_source = tk.StringVar(value=sc["source"])
            self.db_vars = {k: tk.StringVar(value=sc["db"][k]) for k in DEFAULT_DB if k not in ("provider", "overwrite", "resolve_col",
                                                                                              "as_text")}
            self.db_vars["resolve_col"] = tk.StringVar(value=sc["db"]["resolve_col"] or AUTO_LABEL)
            self.v_overwrite = tk.BooleanVar(value=sc["db"]["overwrite"] == "1")
            self.v_astext = tk.BooleanVar(value=sc["db"]["as_text"] == "1")
            self.v_dburl = tk.StringVar(value="")
            self.v_provider = tk.StringVar(value=DB_PROVIDER_NAME.get(sc["db"]["provider"], "Airtable"))
            self._ssl_cbs, self.cb_dbtable, self.prov_frames = [], {}, {}
            self.v_secret = {k: tk.StringVar(value="") for k, _n in DB_PROVIDERS}
            self.v_savekeys = {k: tk.BooleanVar(value=False) for k, _n in DB_PROVIDERS}
            for k, _n in DB_PROVIDERS:
                try:
                    key = self.store.get_secret(k)
                except Exception:
                    key = ""
                if key:
                    self.v_secret[k].set(key)
                    self.v_savekeys[k].set(True)

            self._build()
            self.on_source(select=False)
            self._apply_geometry()
            try:  # zuletzt verwendete Tabelle wieder laden, falls sie noch existiert
                lf = [f for f in (last.get("files") or []) if Path(f).exists()]
                if last.get("out_dir") and Path(last["out_dir"]).is_dir():
                    self.v_out.set(last["out_dir"])
                if lf and self.v_source.get() == "file":
                    self.v_sheet.set(last.get("sheet", ""))
                    self.set_files(lf)
            except Exception:
                pass

            for v in list(self.map_vars.values()) + [self.v_suffix_on, self.v_ref]:
                v.trace_add("write", lambda *a: self.after_idle(self.refresh))
            self.v_sheet.trace_add("write", lambda *a: self.after_idle(self.on_sheet_changed))
            for k in ("delimiter", "encoding"):
                self.set_vars[k].trace_add("write", lambda *a: self.after_idle(self.reload_table))
            self.set_vars["id_prefix_regex"].trace_add("write", lambda *a: self.after_idle(self.refresh))
            self.v_filter_disp.trace_add("write", lambda *a: self.after_idle(self.on_filter_col))

            self.refresh()
            self.protocol("WM_DELETE_WINDOW", self.on_close)

        def _apply_geometry(self):
            """Fenster zentriert öffnen, so groß, dass die Tabs 'Datenbank' und 'Spalten' ohne Scrollen passen
            (begrenzt auf den sichtbaren Bildschirm)."""
            try:
                self.update_idletasks()
                sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
                kids = self.nb.winfo_children()
                header = self.nb.winfo_reqheight() - max(k.winfo_reqheight() for k in kids)
                chrome = self.winfo_reqheight() - self.nb.winfo_reqheight()
                content_h = max(self.sf_cols.inner.winfo_reqheight(), self.tab_db.winfo_reqheight())
                content_w = max(self.sf_cols.inner.winfo_reqwidth(), self.tab_db.winfo_reqwidth())
                w = max(900, content_w + 60)
                h = max(640, chrome + header + content_h + 24)
                w, h = min(w, sw - 20), min(h, sh - 80)
                self.geometry(f"{w}x{h}+{max(0, (sw - w) // 2)}+{max(0, (sh - h - 40) // 2)}")
            except Exception:
                self.geometry("980x720+60+40")
            try:
                self.state("normal")
                self.lift()
                self.focus_force()
            except Exception:
                pass

        # ---------- Aufbau ----------
        def _build(self):
            pad = {"padx": 6, "pady": 2}
            f1 = ttk.LabelFrame(self, text=tr("Quelle und Speicherort"))
            f1.pack(fill="x", padx=10, pady=(10, 4))
            f1.columnconfigure(1, weight=1)
            rs = ttk.Frame(f1)
            rs.grid(row=1, column=0, sticky="w", padx=6, pady=3)
            ttk.Radiobutton(rs, text=tr("Datenbank / Online"), variable=self.v_source, value="db",
                            command=self.on_source).pack(side="left")
            ttk.Radiobutton(rs, text=tr("Datei (Tabelle / Datenbank):"), variable=self.v_source, value="file",
                            command=self.on_source).pack(side="left", padx=(12, 0))
            self.ent_file = ttk.Entry(f1, textvariable=self.v_file, state="readonly")
            self.ent_file.grid(row=1, column=1, sticky="ew", **pad)
            sh = ttk.Frame(f1)
            sh.grid(row=1, column=2, **pad)
            ttk.Label(sh, text=tr("Blatt / Tabelle:")).pack(side="left")
            self.cb_sheet = ttk.Combobox(sh, textvariable=self.v_sheet, state="disabled", width=18)
            self.cb_sheet.pack(side="left", padx=(4, 0))
            self.btn_pick = ttk.Button(f1, text=tr("Datei wählen…"), command=self.pick_files)
            self.btn_pick.grid(row=1, column=3, **pad)
            self.lbl_fileinfo = ttk.Label(f1, text="", foreground=C_MUTED)
            self.lbl_fileinfo.grid(row=2, column=1, sticky="w", padx=6)
            ttk.Label(f1, text=tr("Speicherort:")).grid(row=3, column=0, sticky="w", **pad)
            ttk.Entry(f1, textvariable=self.v_out).grid(row=3, column=1, columnspan=2, sticky="ew", **pad)
            ttk.Button(f1, text=tr("Ordner wählen…"), command=self.pick_out).grid(row=3, column=3, **pad)
            self.lbl_outhint = ttk.Label(f1, text=tr("leer = neben der Tabelle"), foreground=C_MUTED)
            self.lbl_outhint.grid(row=4, column=1, sticky="w", padx=6)

            f2 = ttk.LabelFrame(self, text=tr("Mapping-Schema"))
            f2.pack(fill="x", padx=10, pady=4)
            f2.columnconfigure(1, weight=1)
            ttk.Label(f2, text=tr("Schema:")).grid(row=0, column=0, sticky="w", **pad)
            self.cb_schema = ttk.Combobox(f2, textvariable=self.v_schema, state="readonly")
            self.cb_schema.grid(row=0, column=1, sticky="ew", **pad)
            self.cb_schema.bind("<<ComboboxSelected>>", lambda e: self.load_schema(self.v_schema.get()))
            bf = ttk.Frame(f2)
            bf.grid(row=0, column=2, sticky="e")
            for txt, cmd in ((tr("Speichern"), self.save_schema), (tr("Speichern unter…"), self.save_schema_as),
                             (tr("Löschen"), self.delete_schema), (tr("Export…"), self.export_schema),
                             (tr("Import…"), self.import_schema)):
                ttk.Button(bf, text=txt, command=cmd).pack(side="left", padx=2, pady=2)
            ttk.Label(f2, text=tr('Gespeichert in: {0}  ·  der zuletzt verwendete Stand wird beim Beenden automatisch gemerkt').format(self.store.path), foreground=C_MUTED).grid(
                row=1, column=0, columnspan=2, sticky="w", padx=6)
            self._lang_picker(f2).grid(row=1, column=2, sticky="e", padx=6)

            try:
                st = ttk.Style(self)
                from tkinter import font as tkfont
                base = tkfont.nametofont("TkDefaultFont")
                tab_font = tkfont.Font(family=base.actual("family"), size=base.actual("size") + 1, weight="bold")
                self._tab_font = tab_font
                st.configure("TNotebook.Tab", font=tab_font, padding=(12, 5))
            except Exception:
                pass
            bottom = ttk.Frame(self)  # zuerst packen, damit die Buttonleiste immer am unteren Rand sichtbar bleibt
            bottom.pack(side="bottom", fill="x", padx=10, pady=(2, 10))
            self.nb = ttk.Notebook(self)
            self.nb.pack(fill="both", expand=True, padx=10, pady=4)
            self._tab_db()
            self._tab_columns()
            self._tab_values()
            self._tab_preview()
            self._tab_graph()
            self._tab_advanced()
            self._tab_log()

            self.btn_run = ttk.Button(bottom, text=tr("Matrix erzeugen"), command=self.run)
            self.btn_run.pack(side="left")
            self.btn_open_file = ttk.Button(bottom, text=tr("Datei öffnen"), command=self.open_file, state="disabled")
            self.btn_open_file.pack(side="left", padx=(10, 4))
            self.btn_open_dir = ttk.Button(bottom, text=tr("Ordner öffnen"), command=self.open_dir, state="disabled")
            self.btn_open_dir.pack(side="left", padx=4)
            self.status = ttk.Label(bottom, text="", foreground=C_MUTED)
            self.status.pack(side="left", padx=12)
            fmt = ttk.Frame(bottom)
            fmt.pack(side="right")
            ttk.Label(fmt, text=tr("Ausgabe:")).pack(side="left", padx=(0, 6))
            ttk.Radiobutton(fmt, text=tr("HMC – Harris Matrix Composer"), variable=self.set_vars["out_format"],
                            value="hmc").pack(side="left")
            ttk.Radiobutton(fmt, text=tr("HME – Harris Matrix Editor"), variable=self.set_vars["out_format"],
                            value="hme").pack(side="left", padx=(10, 0))
            ttk.Radiobutton(fmt, text=tr("HMA View (PDF, PNG, SVG)"), variable=self.set_vars["out_format"],
                            value="view").pack(side="left", padx=(10, 0))
            self.set_vars["out_format"].trace_add("write", lambda *a: self.after_idle(self._on_format))
            self._apply_format_state()
            if self.set_vars["out_format"].get() == "view":
                self.after_idle(self._on_format)

        def _lang_picker(self, parent):
            """Kippschalter EN | GER; die Wahl wird gespeichert und gilt ab dem nächsten Start."""
            try:
                bg = ttk.Style(self).lookup("TFrame", "background") or "#f0f0f0"
            except Exception:
                bg = "#f0f0f0"
            fr = ttk.Frame(parent)
            self.v_lang = tk.StringVar(value=UI_LANG)
            w, h = 46, 22
            lb_en = ttk.Label(fr, text="EN", cursor="hand2")
            lb_de = ttk.Label(fr, text="GER", cursor="hand2")
            sw = tk.Canvas(fr, width=w, height=h, bg=bg, highlightthickness=0, cursor="hand2")
            lb_en.pack(side="left", padx=(0, 5))
            sw.pack(side="left")
            lb_de.pack(side="left", padx=(5, 0))

            def draw():
                de = self.v_lang.get() == "de"
                sw.delete("all")
                col = "#0067c0"  # Blau wie die Kontrollkästchen
                sw.create_oval(1, 1, h - 1, h - 1, fill=col, outline=col)
                sw.create_oval(w - h + 1, 1, w - 1, h - 1, fill=col, outline=col)
                sw.create_rectangle(h // 2, 1, w - h // 2, h - 1, fill=col, outline=col)
                x0 = w - h + 4 if de else 4
                sw.create_oval(x0, 4, x0 + h - 8, h - 4, fill="white", outline="white")
                lb_en.configure(font=("TkDefaultFont", 9, "normal" if de else "bold"))
                lb_de.configure(font=("TkDefaultFont", 9, "bold" if de else "normal"))

            def choose(code):
                if code != self.v_lang.get():
                    self.v_lang.set(code)
                    draw()
                    self.on_lang(code)

            sw.bind("<Button-1>", lambda e: choose("en" if self.v_lang.get() == "de" else "de"))
            lb_en.bind("<Button-1>", lambda e: choose("en"))
            lb_de.bind("<Button-1>", lambda e: choose("de"))
            draw()
            return fr

        def on_lang(self, code):
            self.store.data.setdefault("ui", {})["language"] = code
            self.store.save()
            messagebox.showinfo(APP_SHORT, "Die Sprache wird beim nächsten Start von HMA übernommen.\n"
                                           "The language will be applied the next time HMA is started.")

        def _row(self, parent, r, label, key, tip, required=False, target=""):
            """Zeile mit Auswahlfeld in Grid-Zeile r; darunter (Zeile r+1) die Beispielwerte der Spalte."""
            lbl = ttk.Label(parent, text=label + (" *" if required else ""))
            lbl.grid(row=r, column=0, sticky="w", padx=6, pady=(2, 0))
            Tooltip(lbl, tip)
            self.rowlbls[key] = lbl
            cb = SearchCombobox(parent, self.map_vars[key], width=34)
            cb.grid(row=r, column=1, sticky="w", padx=6, pady=(2, 0))
            stat = ttk.Label(parent, text="", width=24)
            stat.grid(row=r, column=2, sticky="w", padx=4, pady=(2, 0))
            if target:
                tl = ttk.Label(parent, text="→ " + target, foreground=C_MUTED)
                tl.grid(row=r, column=3, sticky="w", padx=4, pady=(2, 0))
                self.tlbls[key] = (tl, target)
            ex = ttk.Label(parent, text="", foreground=C_MUTED, font=("TkDefaultFont", 8))
            ex.grid(row=r + 1, column=1, columnspan=3, sticky="w", padx=8, pady=(0, 2))
            self.cbs[key] = cb
            self.stats[key] = stat
            self.exlbls[key] = ex
            return cb

        SSL_LABELS = {"prefer": tr("bevorzugt (empfohlen)"), "require": tr("erforderlich"), "disable": tr("aus"),
                      "verify-full": tr("erforderlich, Zertifikat prüfen")}

        def _prov_key(self):
            name = self.v_provider.get()
            return next((k for k, v in DB_PROVIDERS if v == name), "airtable")

        def _tab_db(self):
            tab = ttk.Frame(self.nb)
            self.tab_db = tab
            self.nb.add(tab, text=tr("Datenbank"))
            pad = {"padx": 6, "pady": 3}
            top = ttk.LabelFrame(tab, text=tr("Datenquelle"))
            top.pack(fill="x", padx=8, pady=(8, 2))
            ttk.Label(top, text=tr("Anbieter:")).pack(side="left", **pad)
            cb = ttk.Combobox(top, textvariable=self.v_provider, state="readonly", width=26,
                              values=[n for _k, n in DB_PROVIDERS])
            cb.pack(side="left", **pad)
            cb.bind("<<ComboboxSelected>>", lambda _e: self._prov_changed())
            ttk.Label(top, text=tr("Alle Anbieter werden nur gelesen – HMA verändert nie etwas in der Datenbank."),
                      foreground=C_MUTED).pack(side="left", padx=10)
            self.db_holder = ttk.Frame(tab)
            self.db_holder.pack(fill="x")
            for key, _n in DB_PROVIDERS:
                fr = ttk.LabelFrame(self.db_holder, text=self._prov_title(key))
                fr.columnconfigure(1, weight=1)
                self.prov_frames[key] = fr
                getattr(self, "_prov_" + key)(fr)
            common = ttk.LabelFrame(tab, text=tr("Ausgabe"))
            common.pack(fill="x", padx=8, pady=4)
            common.columnconfigure(1, weight=1)
            r = 0
            ttk.Label(common, text=tr("Dateiname (ohne Endung):")).grid(row=r, column=0, sticky="w", **pad)
            ttk.Entry(common, textvariable=self.db_vars["out_name"]).grid(row=r, column=1, sticky="ew", **pad)
            ttk.Label(common, text=tr("Ordner: siehe 'Speicherort' oben (leer = Dokumente)"),
                      foreground=C_MUTED).grid(row=r, column=2, sticky="w", padx=6)
            r += 1
            ttk.Checkbutton(common, text=tr("Vorhandene Datei ohne Nachfrage überschreiben"),
                            variable=self.v_overwrite).grid(row=r, column=1, columnspan=2, sticky="w", **pad)
            r += 1
            bf = ttk.Frame(common)
            bf.grid(row=r, column=0, columnspan=3, sticky="w", padx=6, pady=(8, 6))
            ttk.Button(bf, text=tr("Verbindung testen / Daten abrufen"), command=self.db_fetch).pack(side="left")
            self.lbl_dbstatus = ttk.Label(bf, text="", foreground=C_MUTED)
            self.lbl_dbstatus.pack(side="left", padx=10)
            ttk.Label(tab, text=tr("Beim Klick auf 'Matrix erzeugen' werden die Daten immer frisch aus der Datenquelle "
                                "abgerufen. 'Daten abrufen' lädt sie vorab, damit du im Tab 'Spalten' die "
                                "Zuordnung treffen kannst."), foreground=C_MUTED, wraplength=820,
                      justify="left").pack(anchor="w", padx=14, pady=(0, 8))
            self._show_provider()

        @staticmethod
        def _prov_title(key):
            return {"airtable": tr("Airtable-Verbindung"), "postgres": tr("PostgreSQL-Server"), "mysql": tr("MySQL-/MariaDB-Server"),
                    "filemaker": tr("FileMaker-Server (Data API)"), "gsheets": "Google Sheets"}[key]

        def _show_provider(self):
            cur = self._prov_key()
            for k, fr in self.prov_frames.items():
                if k == cur:
                    fr.pack(fill="x", padx=8, pady=4)
                else:
                    fr.pack_forget()

        def _prov_changed(self):
            self.db_vars["table"].set("")
            self._show_provider()
            self.lbl_dbstatus.configure(text="")
            if self.v_source.get() == "db":
                self.on_source(select=False)

        def _secret_rows(self, box, r, prov, label, hint):
            pad = {"padx": 6, "pady": 3}
            ttk.Label(box, text=label + ":").grid(row=r, column=0, sticky="w", **pad)
            ttk.Entry(box, textvariable=self.v_secret[prov], show="•").grid(row=r, column=1, sticky="ew", **pad)
            ttk.Label(box, text=hint, foreground=C_MUTED).grid(row=r, column=2, sticky="w", padx=6)
            r += 1
            cbk = ttk.Checkbutton(box, text=tr("Speichern: verschlüsselt auf diesem Computer (nur für dieses "
                                            "Windows-Benutzerkonto lesbar, nicht im Schema)"),
                                  variable=self.v_savekeys[prov])
            cbk.grid(row=r, column=1, columnspan=2, sticky="w", **pad)
            if not secret_available():
                self.v_savekeys[prov].set(False)
                cbk.configure(state="disabled", text=tr("Speichern ist nur unter Windows möglich (wird für diese "
                                                     "Sitzung gemerkt)"))
            return r + 1

        def _entry_rows(self, box, r, rows):
            pad = {"padx": 6, "pady": 3}
            for key, label, hint in rows:
                ttk.Label(box, text=label + ":").grid(row=r, column=0, sticky="w", **pad)
                ttk.Entry(box, textvariable=self.db_vars[key]).grid(row=r, column=1, sticky="ew", **pad)
                ttk.Label(box, text=hint, foreground=C_MUTED).grid(row=r, column=2, sticky="w", padx=6)
                r += 1
            return r

        def _table_row(self, box, r, label, btn_text):
            pad = {"padx": 6, "pady": 3}
            ttk.Label(box, text=label + ":").grid(row=r, column=0, sticky="w", **pad)
            cb = ttk.Combobox(box, textvariable=self.db_vars["table"], width=40)
            cb.grid(row=r, column=1, sticky="w", **pad)
            self.cb_dbtable[box] = cb
            ttk.Button(box, text=btn_text, command=lambda: self.db_list(cb)).grid(row=r, column=2, sticky="w", padx=6)
            return r + 1

        def _ssl_row(self, box, r, with_verify):
            pad = {"padx": 6, "pady": 3}
            ttk.Label(box, text=tr("Verschlüsselung:")).grid(row=r, column=0, sticky="w", **pad)
            keys = ["prefer", "require", "disable"] + (["verify-full"] if with_verify else [])
            cb = ttk.Combobox(box, state="readonly", width=34, values=[self.SSL_LABELS[k] for k in keys])
            cb.grid(row=r, column=1, sticky="w", **pad)
            cb.set(self.SSL_LABELS.get(self.db_vars["sslmode"].get(), self.SSL_LABELS["prefer"]))

            def sel(_e=None, cb=cb, keys=keys):
                self.db_vars["sslmode"].set(next((k for k in keys if self.SSL_LABELS[k] == cb.get()), "prefer"))
            cb.bind("<<ComboboxSelected>>", sel)
            self._ssl_cbs.append((cb, keys))
            ttk.Label(box, text=tr("SSL/TLS; 'bevorzugt' verschlüsselt, wenn der Server es anbietet"),
                      foreground=C_MUTED).grid(row=r, column=2, sticky="w", padx=6)
            return r + 1

        def _prov_airtable(self, box):
            pad = {"padx": 6, "pady": 3}
            r = 0
            ttk.Label(box, text=tr("Airtable-Link einfügen:")).grid(row=r, column=0, sticky="w", **pad)
            ttk.Entry(box, textvariable=self.v_dburl).grid(row=r, column=1, sticky="ew", **pad)
            ttk.Button(box, text=tr("Übernehmen"), command=self.db_parse_url).grid(row=r, column=2, **pad)
            r += 1
            ttk.Label(box, text=tr("Adresse aus dem Browser kopieren (…/appXXX/tblXXX/viwXXX): Base, Tabelle und View "
                                "werden erkannt."), foreground=C_MUTED).grid(row=r, column=1, sticky="w", padx=6)
            r += 1
            r = self._entry_rows(box, r, (
                ("base_id", "Base ID", tr("beginnt mit 'app'")),
                ("table_id", "Table ID", tr("beginnt mit 'tbl' (oder Tabellenname)")),
                ("view_id", tr("View ID"), tr("optional, beginnt mit 'viw'; leer = alle Datensätze der Tabelle")),
                ("fields", tr("Felder"), tr("optional, Namen kommagetrennt wie in Airtable; leer = alle Felder"))))
            r = self._secret_rows(box, r, "airtable", tr("API-Schlüssel"), "Personal Access Token")
            ttk.Label(box, text=tr("Token erstellen: airtable.com/create/tokens, Berechtigung 'data.records:read', "
                                "Zugriff auf die Base geben. Der Token wird nur einmal angezeigt."),
                      foreground=C_MUTED).grid(row=r, column=1, columnspan=2, sticky="w", padx=6)
            r += 1
            ttk.Separator(box).grid(row=r, column=0, columnspan=3, sticky="ew", pady=6)
            r += 1
            ttk.Checkbutton(box, text=tr("Verknüpfungen als Text abrufen (Primärfeld der verknüpften Tabelle statt "
                                      "recXXXX)"), variable=self.v_astext).grid(row=r, column=1, columnspan=2,
                                                                                sticky="w", **pad)
            r += 1
            ttk.Label(box, text=tr("Alle Werte kommen dann so an, wie Airtable sie anzeigt. Andere Spalten der "
                                "verknüpften Tabelle: Lookup-Feld in Airtable anlegen. Ist das Häkchen aus, "
                                "werden Verknüpfungen nur über die Auflösungs-Spalte (unten) ersetzt."),
                      foreground=C_MUTED, wraplength=760, justify="left").grid(row=r, column=1, columnspan=2,
                                                                               sticky="w", padx=6)
            r += 1
            ttk.Label(box, text=tr("Verknüpfungen auflösen mit:")).grid(row=r, column=0, sticky="w", **pad)
            self.cb_resolve = SearchCombobox(box, self.db_vars["resolve_col"], width=34)
            self.cb_resolve.grid(row=r, column=1, sticky="w", **pad)
            self.cb_resolve.set_values([AUTO_LABEL])
            r += 1
            ttk.Label(box, text=tr("Airtable liefert bei verknüpften Feldern (z. B. 'liegt über') interne Kennungen "
                                "(recXXXX…). HMA ersetzt sie durch den Wert dieser Spalte. Automatisch = die im Tab "
                                "'Spalten' zugeordnete ID (bzw. 'Verweise bestehen aus'). Das funktioniert bei "
                                "Verknüpfungen innerhalb derselben Tabelle."), foreground=C_MUTED,
                      wraplength=760, justify="left").grid(row=r, column=1, columnspan=2, sticky="w", padx=6)

        def _prov_sql(self, box, prov, with_verify):
            r = self._entry_rows(box, 0, (
                ("host", "Server", tr("Name oder IP-Adresse, z. B. db.beispiel.at")),
                ("port", tr("Port"), tr("leer = Standard (") + DB_DEFAULT_PORT[prov] + ")"),
                ("dbname", tr("Datenbank"), tr("Name der Datenbank")),
                ("user", tr("Benutzer"), tr("am besten ein Benutzer mit reiner Leseberechtigung"))))
            r = self._secret_rows(box, r, prov, tr("Passwort"), "")
            r = self._ssl_row(box, r, with_verify)
            r = self._table_row(box, r, tr("Tabelle / View"), tr("Tabellen laden"))
            ttk.Label(box, text=tr("HMA liest ausschließlich (schreibgeschützte Sitzung) und liest die gewählte Tabelle "
                                "bzw. View vollständig. Für Auswertungen über mehrere Tabellen am besten in der "
                                "Datenbank eine View anlegen und diese wählen."), foreground=C_MUTED,
                      wraplength=760, justify="left").grid(row=r, column=1, columnspan=2, sticky="w", padx=6, pady=(0, 4))

        def _prov_postgres(self, box):
            self._prov_sql(box, "postgres", True)

        def _prov_mysql(self, box):
            self._prov_sql(box, "mysql", False)
            ttk.Label(box, text=tr("Hinweis: MySQL/MariaDB-Anbindung bisher nur gegen einen Nachbau getestet, nicht gegen "
                                "einen echten Server."), foreground=C_BAD).grid(
                row=9, column=1, columnspan=2, sticky="w", padx=6, pady=(0, 4))

        def _prov_filemaker(self, box):
            pad = {"padx": 6, "pady": 3}
            r = self._entry_rows(box, 0, (
                ("host", "Server", tr("z. B. fm.beispiel.at (FileMaker Server mit aktivierter Data API)")),
                ("port", tr("Port"), tr("leer = Standard (443)")),
                ("dbname", tr("Datenbank"), tr("Name der FileMaker-Datei, ohne .fmp12")),
                ("user", tr("Benutzer"), tr("Konto mit dem Zugriffsrecht 'fmrest'"))))
            r = self._secret_rows(box, r, "filemaker", tr("Passwort"), "")
            r = self._table_row(box, r, "Layout", tr("Layouts laden"))
            self.v_fm_noverify = tk.BooleanVar(value=self.db_vars["tls_verify"].get() == "0")

            def sync(*_a):
                self.db_vars["tls_verify"].set("0" if self.v_fm_noverify.get() else "1")
            ttk.Checkbutton(box, text=tr("Zertifikat des Servers nicht prüfen (bei selbstsigniertem Zertifikat)"),
                            variable=self.v_fm_noverify, command=sync).grid(row=r, column=1, columnspan=2, sticky="w", **pad)
            r += 1
            ttk.Label(box, text=tr("Gelesen werden die Felder des gewählten Layouts (alle Datensätze). Die Data API muss am "
                                "Server aktiviert sein. Lokale FileMaker-Dateien (.fmp12) können nicht direkt gelesen "
                                "werden – dort die Tabelle als CSV/Excel exportieren oder die Datei über FileMaker "
                                "Server freigeben. Hinweis: bisher nur gegen einen Nachbau der Schnittstelle getestet."),
                      foreground=C_MUTED, wraplength=760, justify="left").grid(row=r, column=1, columnspan=2,
                                                                               sticky="w", padx=6, pady=(0, 4))

        def _prov_gsheets(self, box):
            r = self._entry_rows(box, 0, (("gs_url", "Link", tr("Adresse der Tabelle aus dem Browser kopieren")),))
            ttk.Label(box, text=tr("Die Tabelle muss für 'Jeden mit dem Link' lesbar sein (Teilen → Allgemeiner Zugriff → "
                                "Betrachter) oder im Web veröffentlicht sein. Ist die Adresse mit '#gid=…' kopiert, "
                                "wird genau dieses Blatt gelesen, sonst das erste. Private Tabellen kann HMA nicht "
                                "abrufen – dort bitte als .xlsx oder .csv herunterladen."), foreground=C_MUTED, wraplength=760,
                      justify="left").grid(row=r, column=1, columnspan=2, sticky="w", padx=6, pady=(0, 4))

        def db_list(self, combo):
            prov = self._prov_key()
            schema = normalize_schema(self.gather_schema())
            self.lbl_dbstatus.configure(text=tr("Lese Liste …"))
            self.update_idletasks()
            try:
                names = db_list_tables(schema["db"], self.v_secret[prov].get())
            except HMAError as e:
                self.lbl_dbstatus.configure(text=tr("Fehler"))
                messagebox.showerror(tr("Datenbank"), str(e))
                return
            except Exception:
                self.lbl_dbstatus.configure(text=tr("Fehler"))
                messagebox.showerror(tr("Datenbank"), traceback.format_exc())
                return
            combo.configure(values=names)
            self.persist_key()
            self.lbl_dbstatus.configure(text=tr('{0} gefunden – bitte aus der Liste wählen').format(len(names)))
            if names and not self.db_vars["table"].get().strip():
                self.db_vars["table"].set(names[0])

        def _tab_columns(self):
            sf = ScrollFrame(self.nb)
            self.sf_cols = sf
            self.nb.add(sf, text=tr("Spalten"))
            t = sf.inner
            self.cbs, self.stats, self.exlbls, self.rowlbls, self.tlbls = {}, {}, {}, {}, {}
            bar = ttk.Frame(t)
            bar.pack(fill="x", padx=6, pady=(6, 2))
            ttk.Button(bar, text=tr("Spalten automatisch erkennen"), command=self.auto_suggest).pack(side="left")
            ttk.Button(bar, text=tr("Zuordnung leeren"), command=self.clear_mapping).pack(side="left", padx=6)
            self.lbl_csvinfo = ttk.Label(bar, text=tr("Noch keine Datei geladen."), foreground=C_MUTED)
            self.lbl_csvinfo.pack(side="left", padx=8)
            self.lbl_multi = ttk.Label(t, text="", foreground=C_BAD)
            self.lbl_multi.pack(anchor="w", padx=8)
            ttk.Label(t, text=tr("Tipps: In die Felder tippen filtert die Spaltenliste (z. B. \"liegt\"), dann Enter oder Pfeil-runter. "
                           "Mauszeiger über eine Bezeichnung = Erklärung."),
                      foreground=C_MUTED).pack(anchor="w", padx=8)

            fk = ttk.LabelFrame(t, text=tr("Knoten"))
            fk.pack(fill="x", padx=6, pady=4)
            lbl = ttk.Label(fk, text="ID *")
            lbl.grid(row=0, column=0, sticky="w", padx=6, pady=2)
            Tooltip(lbl, tr("Eindeutige ID der Stratigraphischen Einheit. Bis zu vier Spalten werden mit _ "
                         "verbunden (z. B. SE-Nr + Typ + Datierung → 125_Vf_MA). Teil 1 ist Pflicht; Teil 2 "
                         "wird erst nach Teil 1 freigeschaltet usw."))
            idf = ttk.Frame(fk)
            idf.grid(row=0, column=1, columnspan=3, sticky="w", padx=6, pady=2)
            for i, key in enumerate(ID_KEYS):
                cb = SearchCombobox(idf, self.map_vars[key], width=16)
                cb.pack(side="left")
                self.cbs[key] = cb
                if i < 3:
                    ttk.Label(idf, text="_").pack(side="left", padx=2)
            self.lbl_idex = ttk.Label(fk, text="", foreground=C_MUTED)
            self.lbl_idex.grid(row=1, column=1, columnspan=3, sticky="w", padx=6)
            self._row(fk, 2, "Name", "name", tr("Anzeigename des Knotens, z. B. der SE-Typ."), target=tr("Node-Name"))
            self._row(fk, 4, tr("Funde / Beschreibung"), "descr",
                      tr("Der Inhalt wird zur Beschreibung (description) des Knotens."))
            sfx = ttk.Frame(fk)
            sfx.grid(row=4, column=3, sticky="w", padx=4)
            ttk.Checkbutton(sfx, text=tr("Suffix an ID, wenn gefüllt:"), variable=self.v_suffix_on).pack(side="left")
            self.ent_suffix = ttk.Entry(sfx, textvariable=self.set_vars["descr_suffix"], width=10)
            self.ent_suffix.pack(side="left", padx=4)
            self._row(fk, 6, tr("Kategorie"), "kategorie",
                      tr("Welche Werte Interface (SURFACE) sind, wählst du im Tab 'Werte'. Alle anderen → DEPOSIT."),
                      target=tr("Node-Type"))

            fg = self.fr_group = ttk.LabelFrame(t, text=tr("Gruppierung"))
            fg.pack(fill="x", padx=6, pady=4)
            self._row(fg, 0, tr("Übergeordnete Gruppe"), "group_outer",
                      tr("Äußere Gruppe, z. B. Periode oder Phase. Einzelne Werte (z. B. 'unklar') "
                      "kannst du im Tab 'Werte' ignorieren."), target="PERIOD_GROUP")
            self._row(fg, 2, tr("Untergeordnete Gruppe"), "group_inner",
                      tr("Innere Gruppe, z. B. Phase oder Befund; liegt in der übergeordneten Gruppe."),
                      target="PHASE_GROUP")

            fd = self.fr_view = ttk.LabelFrame(t, text=tr("Darstellung in HMA View (alles optional)"))   # siehe _apply_format_state()
            for k_, (key_, tip_) in enumerate((
                    ("division", tr("Beliebige Spalte, z. B. Fläche, Schnitt oder Gebäude: Jeder Wert bekommt in der Matrix eine eigene Spalte.")),
                    ("color", tr("Beliebige Spalte, z. B. Kulturstufe oder Epoche: Jeder Wert bekommt eine Farbe (ändern: Voransicht, "
                                 "'Bänder und Farben…'). Stehen in der Spalte Farbwerte wie 198,47,47 oder #C62F2F, werden diese verwendet.")),
                    ("foot_black", tr("Beliebige Spalte, z. B. C14, Münze oder Probe: Der Kasten bekommt eine schwarze Nummer, der Text steht "
                                      "unter der Matrix.")),
                    ("foot_white", tr("Wie 'Fußnote schwarz', für eine zweite Art von Angaben. In der Liste stehen erst alle schwarzen, dann "
                                      "alle weißen Nummern.")))):
                self._row(fd, 2 * k_, ROLE_LABELS[key_], key_, tip_)

            fb = ttk.LabelFrame(t, text=tr("Stratigraphische Beziehungen"))
            fb.pack(fill="x", padx=6, pady=4)
            self._row(fb, 0, tr("liegt über"), "above",
                      tr("Mehrere Verweise in einer Zelle, getrennt durch , oder ;."), required=True,
                      target=tr("ABOVE-Kante"))
            self._row(fb, 2, tr("liegt unter"), "below",
                      tr("Optional, umgekehrte Richtung: 'liegt unter X' ⇒ X liegt über diese SE."),
                      target=tr("ABOVE-Kante"))
            self._row(fb, 4, tr("zeitgleich mit"), "contemp", "", target=tr("CONTEMPORARY-Kante"))
            self._row(fb, 6, tr("ident mit"), "ident",
                      tr("Identische SEs werden zu einem Node zusammengeführt (z. B. 3_Ps=45_Ps). Nicht dieselbe Spalte "
                      "wie 'zeitgleich mit' verwenden!"), target=tr("Node-Merge"))
            lbl = ttk.Label(fb, text=tr("Verweise bestehen aus"))
            lbl.grid(row=8, column=0, sticky="w", padx=6, pady=(6, 2))
            Tooltip(lbl, tr("Standard: die oben zusammengesetzte ID. Enthalten die Beziehungs-Spalten nur z. B. die "
                         "SE-Nummer, hier diese Spalte wählen (muss innerhalb der Tabelle eindeutig sein)."))
            self.cb_ref = SearchCombobox(fb, self.v_ref, width=34)
            self.cb_ref.grid(row=8, column=1, sticky="w", padx=6, pady=(6, 2))
            ttk.Label(t, text=tr("* erforderlich"), foreground=C_MUTED).pack(anchor="w", padx=8, pady=(0, 8))

        def _tab_values(self):
            sf = ScrollFrame(self.nb)
            self.nb.add(sf, text=tr("Werte"))
            t = sf.inner
            self.fr_kat = ttk.LabelFrame(t, text=tr("Kategorie: welche Werte sind ein Interface (SURFACE)?"))
            self.fr_kat.pack(fill="x", padx=6, pady=6)
            self.fr_outer = ttk.LabelFrame(t, text=tr("Übergeordnete Gruppe: welche Werte werden ignoriert?"))
            self.fr_outer.pack(fill="x", padx=6, pady=6)
            self.fr_inner = ttk.LabelFrame(t, text=tr("Untergeordnete Gruppe: welche Werte werden ignoriert?"))
            self.fr_inner.pack(fill="x", padx=6, pady=6)
            ff = ttk.LabelFrame(t, text=tr("Zeilenfilter: nur bestimmte Zeilen verwenden"))
            ff.pack(fill="x", padx=6, pady=6)
            top = ttk.Frame(ff)
            top.pack(fill="x", padx=6, pady=4)
            ttk.Label(top, text=tr("Filtern nach Spalte:")).pack(side="left")
            self.cb_filter = SearchCombobox(top, self.v_filter_disp, width=40)
            self.cb_filter.pack(side="left", padx=6)
            ttk.Label(ff, text=tr("Enthält die Tabelle mehrere Grabungen/Projekte, genau EIN Projekt anhaken "
                               "(sonst sind IDs und Verweise nicht eindeutig). Nichts angehakt = alle Zeilen."),
                      foreground=C_MUTED, wraplength=820, justify="left").pack(anchor="w", padx=8)
            self.fr_filter = ttk.Frame(ff)
            self.fr_filter.pack(fill="x")

            ft = ttk.LabelFrame(t, text=tr("Optional: T, G und U einfügen (Top surface, Interface to Geology, Unexcavated)"))
            ft.pack(fill="x", padx=6, pady=6)
            self.fr_tug = ft
            ttk.Label(ft, text=tr("Standardmäßig aus. Ohne Auswahl von Werten gilt: T über U und U über G."),
                      foreground=C_MUTED).pack(anchor="w", padx=8, pady=(4, 2))
            self.tug_picks = {}
            spec = {"t": (tr("Top surface (T) einfügen"), tr("Direkt unter T liegen diese SEs (ID wie in der Knoten-Gruppe):")),
                    "g": (tr("Interface to Geology (G) einfügen"), tr("Direkt über G liegen diese SEs:")),
                    "u": (tr("Unexcavated (U) einfügen"), tr("Direkt über U liegen diese SEs:"))}
            for k in "tgu":
                box = ttk.Frame(ft)
                box.pack(fill="x", padx=8, pady=4)
                ttk.Checkbutton(box, text=spec[k][0], variable=self.v_tug_on[k],
                                command=self._tug_state).pack(anchor="w")
                ttk.Label(box, text=spec[k][1], foreground=C_MUTED).pack(anchor="w", padx=22)
                mp = MultiPick(box, self.tug_sel[k])
                mp.pack(anchor="w", padx=22, fill="x")
                self.tug_picks[k] = mp

        def _tab_preview(self):
            tab = ttk.Frame(self.nb)
            self.nb.add(tab, text=tr("Tabelle"))
            ttk.Label(tab, text=tr("Erste Zeilen der zugeordneten Spalten (die Matrix siehst du im Tab 'Voransicht')"), foreground=C_MUTED).pack(
                anchor="w", padx=8, pady=(6, 2))
            frame = ttk.Frame(tab)
            frame.pack(fill="both", expand=True, padx=8, pady=4)
            self.tree = ttk.Treeview(frame, show="headings")
            sy = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
            sx = ttk.Scrollbar(frame, orient="horizontal", command=self.tree.xview)
            self.tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
            self.tree.grid(row=0, column=0, sticky="nsew")
            sy.grid(row=0, column=1, sticky="ns")
            sx.grid(row=1, column=0, sticky="ew")
            frame.rowconfigure(0, weight=1)
            frame.columnconfigure(0, weight=1)

        def _tab_graph(self):
            tab = ttk.Frame(self.nb)
            self.tab_graph = tab
            self.nb.add(tab, text=tr("Voransicht"))
            self._gr_scene, self._gr_sig, self._gr_zoom, self._gr_sel = None, None, 1.0, None
            self._gr_idx, self._gr_press, self._gr_list, self._gr_tip = {}, (0, 0), [], None
            self._gr_hover, self._gr_fonts, self._gr_note = None, {}, ""
            bar = ttk.Frame(tab)
            bar.pack(fill="x", padx=6, pady=(6, 2))
            btn = self.btn_refresh = ttk.Button(bar, text=tr("Aktualisieren"), command=self.graph_refresh)
            btn.pack(side="left")
            Tooltip(btn, tr("Liest die Daten neu ein: bei 'Datenbank / Online' wird die Datenquelle neu abgerufen, bei einer Tabelle "
                         "wird die Datei neu gelesen. Danach wird die Voransicht neu berechnet."))
            ttk.Button(bar, text=tr("Alles anzeigen"), command=self.graph_fit).pack(side="left", padx=(8, 2))
            ttk.Button(bar, text="100 %", command=lambda: self.graph_zoom_to(1.0)).pack(side="left", padx=2)
            ttk.Button(bar, text="\u2212", width=3, command=lambda: self._gr_zoom_step(1 / 1.25)).pack(side="left", padx=(8, 1))
            ttk.Button(bar, text="+", width=3, command=lambda: self._gr_zoom_step(1.25)).pack(side="left", padx=1)
            ttk.Label(bar, text=tr("Anordnung:")).pack(side="left", padx=(12, 2))
            self.v_gr_mode = tk.StringVar(value=PV_MODES["auto"])
            cbm = self.cb_mode = ttk.Combobox(bar, textvariable=self.v_gr_mode, state="readonly", width=24)
            cbm.pack(side="left")
            cbm.bind("<<ComboboxSelected>>", lambda e: self.graph_update(force=True))
            Tooltip(cbm, tr("Perioden-Blöcke: Die Perioden (HME: Phasen) liegen als Blöcke übereinander, innerhalb eines "
                         "Blocks zählt die stratigraphische Tiefe.\nStrikt nach Tiefe: alle Units nach ihrer Tiefe in der "
                         "gesamten Matrix.\nAutomatisch: bei HME Blöcke (wie der HME-Auto-Layout), bei HMC strikt nach Tiefe.\n"
                         "Bei HMC und HME dient die Voransicht nur der Kontrolle der Daten; die Anordnung im Zielprogramm kann abweichen.\n"
                         "HMA View: genau so wird die Matrix gespeichert."))
            self._gr_later, self._gr_busy, self._gr_again, self._gr_stop, self._gr_info = None, False, False, False, {}
            check = lambda box, text, key: ttk.Checkbutton(box, text=text, variable=self.set_vars[key], onvalue="1", offvalue="0",
                                                           command=self._gr_toggled)
            check(bar, tr("Gruppen"), "view_groups").pack(side="left", padx=(12, 2))
            check(bar, tr("zeitgleich"), "view_contemp").pack(side="left", padx=2)
            vb = self.fr_viewbar = ttk.Frame(bar)  # nur für HMA View, siehe _apply_format_state()
            w = check(vb, tr("Gliederung"), "view_division")
            w.pack(side="left", padx=2)
            Tooltip(w, tr("Senkrecht gliedern (Feld 'Senkrecht gliedern nach' im Tab 'Spalten')."))
            for text, cmd, tip in ((tr("Bänder und Farben…"), self.color_dialog, tr("Bänder verschieben, Bänder und Rahmen färben.")),
                                   (tr("Formen…"), self.shape_dialog, tr("Kastenform je Kategorie wählen."))):
                w = ttk.Button(vb, text=text, command=cmd)
                w.pack(side="left", padx=(6, 0))
                Tooltip(w, tip)
            self.lbl_graph = ttk.Label(bar, text="", foreground=C_MUTED)
            self.lbl_graph.pack(side="left", padx=10)

            body = ttk.Frame(tab)
            body.pack(fill="both", expand=True, padx=6, pady=(2, 6))
            panel = ttk.Frame(body, width=310)
            panel.pack(side="right", fill="y", padx=(6, 0))
            panel.pack_propagate(False)
            frame = ttk.Frame(body)
            frame.pack(side="left", fill="both", expand=True)
            self.cv = tk.Canvas(frame, bg="white", highlightthickness=1, highlightbackground="#cccccc",
                                closeenough=3.0)
            sy = ttk.Scrollbar(frame, orient="vertical", command=self.cv.yview)
            sx = ttk.Scrollbar(frame, orient="horizontal", command=self.cv.xview)
            self.cv.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
            self.cv.grid(row=0, column=0, sticky="nsew")
            sy.grid(row=0, column=1, sticky="ns")
            sx.grid(row=1, column=0, sticky="ew")
            frame.rowconfigure(0, weight=1)
            frame.columnconfigure(0, weight=1)

            # Bedienfeld rechts: ID-Liste + Karteikarte
            ttk.Label(panel, text=tr("Units (Klick, Pfeiltasten oder Mausrad)")).pack(anchor="w")
            self.v_gr_q = tk.StringVar(value="")
            ent = ttk.Entry(panel, textvariable=self.v_gr_q)
            ent.pack(fill="x", pady=(2, 3))
            self.v_gr_q.trace_add("write", lambda *a: self._gr_populate_list())
            lf = ttk.Frame(panel)
            lf.pack(fill="x")
            self.lb = tk.Listbox(lf, height=11, exportselection=False, activestyle="none", selectmode="browse")
            lsb = ttk.Scrollbar(lf, orient="vertical", command=self.lb.yview)
            self.lb.configure(yscrollcommand=lsb.set)
            self.lb.pack(side="left", fill="x", expand=True)
            lsb.pack(side="left", fill="y")
            self.lb.bind("<<ListboxSelect>>", self._gr_list_select)
            card = ttk.LabelFrame(panel, text=tr("Karteikarte"))
            card.pack(fill="both", expand=True, pady=(8, 0))
            cf = ttk.Frame(card)
            cf.pack(fill="both", expand=True, padx=4, pady=4)
            self.card = tk.Text(cf, wrap="word", height=14, width=34, state="disabled", bg="#f2f2f2", fg="#1c1f23", relief="flat",
                                font=("TkDefaultFont", 9))
            csb = ttk.Scrollbar(cf, orient="vertical", command=self.card.yview)
            self.card.configure(yscrollcommand=csb.set)
            self.card.pack(side="left", fill="both", expand=True)
            csb.pack(side="left", fill="y")
            self.card.tag_configure("id", font=("TkDefaultFont", 11, "bold"), foreground="#1f4e79", spacing3=7)
            self.card.tag_configure("key", foreground=C_MUTED)
            self.card.tag_configure("val", spacing3=7)
            ttk.Label(panel, text=(tr("Scrollen = Verschieben · ⌘ + Scrollen = Zoom · Ziehen = Verschieben · Hover = Beziehungen")
                                   if sys.platform == "darwin" else
                                   tr("Mausrad = Zoom · Ziehen = Verschieben · Hover = Beziehungen")),
                      foreground=C_MUTED, wraplength=300, justify="left").pack(anchor="w", pady=(4, 0))

            self.cv.bind("<MouseWheel>", self._gr_wheel)
            self.cv.bind("<Button-4>", self._gr_wheel)
            self.cv.bind("<Button-5>", self._gr_wheel)
            self.cv.bind("<ButtonPress-1>", self._gr_press_ev)
            self.cv.bind("<B1-Motion>", lambda e: (self._gr_tip_hide(), self.cv.scan_dragto(e.x, e.y, gain=1)))
            self.cv.tag_bind("node", "<ButtonRelease-1>", self._gr_click)
            self.cv.tag_bind("node", "<Enter>", self._gr_node_enter)
            self.cv.tag_bind("node", "<Motion>", self._gr_tip_move)
            self.cv.tag_bind("node", "<Leave>", lambda e: self._gr_tip_hide())
            self.cv.tag_bind("edge", "<Enter>", self._gr_edge_enter)
            self.cv.tag_bind("edge", "<Motion>", self._gr_tip_move)
            self.cv.tag_bind("edge", "<Leave>", self._gr_edge_leave)
            self.nb.bind("<<NotebookTabChanged>>", lambda e: self._on_tab_changed(), add="+")

        def _on_tab_changed(self):
            try:
                if self.nb.select() == str(self.tab_graph):
                    if self._files_changed():  # Datei (z. B. Access-Datenbank) wurde zwischenzeitlich gespeichert
                        self._gr_note = tr(" · Datei hat sich geändert, neu eingelesen ") + datetime.now().strftime("%H:%M:%S")
                        self.reload_table(first_load=False)
                        self.graph_update(force=True)
                    else:
                        self.graph_update()
            except Exception:
                pass

        def _gr_message(self, text, color=C_MUTED):
            self._gr_scene = None
            self._gr_populate_list()
            self._gr_card(None)
            self.cv.delete("all")
            self.cv.create_text(20, 20, anchor="nw", text=text, fill=color, width=700, font=("TkDefaultFont", 10))
            self.cv.configure(scrollregion=(0, 0, 800, 400))

        def _gr_signature(self):
            try:
                return json.dumps([self.gather_schema(), id(self.rows), len(self.rows), len(self.headers),
                                   self.v_gr_mode.get()],
                                  sort_keys=True, default=str)
            except Exception:
                return None

        def graph_refresh(self):
            """'Aktualisieren': Daten neu holen (Datenbank per API bzw. Datei neu lesen) und Voransicht neu berechnen."""
            self._gr_note = ""
            try:
                if self.v_source.get() == "db":
                    self.lbl_graph.configure(text=tr("rufe Daten aus der Datenbank ab …"))
                    self.update_idletasks()
                    self.db_fetch()
                    self._gr_note = tr(" · Datenbank neu abgerufen ") + datetime.now().strftime("%H:%M:%S")
                elif self.files and all(Path(f).exists() for f in self.files):
                    self.reload_table(first_load=False)
                    self._gr_note = tr(" · Datei neu gelesen ") + datetime.now().strftime("%H:%M:%S")
            except Exception:
                self._gr_note = ""
            self.graph_update(force=True)

        def _gr_redo(self):
            """Neu zeichnen, ohne Zoom und Ausschnitt zu verlieren."""
            z, px, py = self._gr_zoom, self.cv.xview()[0], self.cv.yview()[0]
            self.graph_update(force=True)
            self.graph_zoom_to(z)
            self.cv.xview_moveto(px)
            self.cv.yview_moveto(py)

        def _gr_toggled(self):
            """Häkchen 'Gruppen', 'zeitgleich' oder 'Gliederung' geändert."""
            if self._gr_scene and self._gr_scene["mode"] == "bands":
                self._gr_redo()
            else:
                self._gr_draw()
                self._gr_sig = self._gr_signature() if self._gr_scene else None

        def _in_background(self, fn, cancel=False):
            """Führt fn() neben dem Fenster aus; es bleibt dabei bedienbar. cancel: 'Aktualisieren' wird so lange zu 'Abbrechen'."""
            import threading
            import time
            box = {}

            def work():
                try:
                    box["ok"] = fn()
                except BaseException as e:
                    box["err"] = e
            self._gr_stop = False
            th = threading.Thread(target=work, daemon=True)
            th.start()
            t0, shown = time.time(), False
            try:
                while th.is_alive():
                    self.update()
                    if cancel and not shown and time.time() - t0 > .4:
                        shown = True
                        self.btn_refresh.configure(text=tr("Abbrechen"), command=lambda: setattr(self, "_gr_stop", True))
                    time.sleep(.02)
            except tk.TclError:                   # Fenster wurde geschlossen
                self._gr_stop = True
                raise HvCancel()
            if shown:
                self.btn_refresh.configure(text=tr("Aktualisieren"), command=self.graph_refresh)
            if "err" in box:
                raise box["err"]
            return box["ok"]

        def _view_dialog(self, title, hint, wrap):
            """Gemeinsamer Rahmen für 'Bänder und Farben…' und 'Formen…': Änderungen gelten erst beim Schließen des Fensters."""
            sc = self._gr_scene
            if self._gr_busy or not sc or sc["mode"] != "bands":
                messagebox.showinfo(title, tr("Bitte zuerst die Anordnung 'HMA View' anzeigen."))
                return None
            top = tk.Toplevel(self)
            top.title(title)
            top.transient(self)
            ttk.Label(top, text=hint + " " + tr("Die Matrix wird erst beim Schließen dieses Fensters angepasst. Die Auswahl gehört zum "
                                                "Mapping-Schema; mit 'Speichern' beim Schema bleibt sie dauerhaft."),
                      wraplength=wrap, foreground=C_MUTED, justify="left").pack(anchor="w", padx=12, pady=(10, 6))
            top.bar = ttk.Frame(top)
            top.bar.pack(side="bottom", pady=8)

            def close(apply=True):
                top.destroy()
                if apply and top.apply():
                    self._gr_redo()
            top.protocol("WM_DELETE_WINDOW", close)
            ttk.Button(top.bar, text=tr("Übernehmen und schließen"), command=close).pack(side="left", padx=4)
            ttk.Button(top.bar, text=tr("Abbrechen"), command=lambda: close(False)).pack(side="left", padx=4)
            try:
                top.grab_set()
            except tk.TclError:
                pass
            return top

        def _fit_dialog(self, top, sf, grow):
            """Größe nach dem Inhalt der Liste sf (grow: auch in der Höhe), mittig über dem Hauptfenster."""
            top.update_idletasks()
            w = top.winfo_reqwidth() + max(0, sf.inner.winfo_reqwidth() - sf.canvas.winfo_reqwidth()) + 24
            h = top.winfo_reqheight() + (max(0, sf.inner.winfo_reqheight() - sf.canvas.winfo_reqheight()) if grow else 0)
            h = min(h, self.winfo_screenheight() - 140)
            y = min(self.winfo_rooty() + max(0, (self.winfo_height() - h) // 2), self.winfo_screenheight() - h - 100)
            top.geometry(f"{w}x{h}+{self.winfo_rootx() + (self.winfo_width() - w) // 2}+{max(10, y)}")

        def color_dialog(self):
            from tkinter import colorchooser
            sc = self._gr_scene
            top = self._view_dialog(tr("Bänder und Farben"), tr("Klick auf eine Farbe ändert sie. ▲ ▼ verschiebt ein Band, soweit keine "
                                                                "Beziehung dagegen spricht."), 700)
            if not top:
                return
            sf = ScrollFrame(top)
            sf.pack(fill="both", expand=True, padx=8)
            colors = {"bands": dict(self.band_colors), "frames": dict(self.frame_colors)}
            bands = {"order": list(sc["order"]), "own": list(self.band_order)}

            def heading(r, text):
                ttk.Label(sf.inner, text=text, font=("TkDefaultFont", 10, "bold")).grid(
                    row=r, column=0, columnspan=6, sticky="w", padx=6, pady=(10 if r else 2, 3))

            def color_row(r, key, name, auto):
                col = colors[key].get(name) or auto
                tile = tk.Label(sf.inner, bg=col, width=7, relief="solid", borderwidth=1, cursor="hand2")
                tile.grid(row=r, column=2, padx=6, pady=3, ipady=2)
                tile.bind("<Button-1>", lambda _e: pick(key, name, col))
                ttk.Label(sf.inner, text=tr("ohne Angabe") if name == HV_NONE else name, wraplength=330).grid(row=r, column=3, sticky="w", padx=6)
                ttk.Label(sf.inner, text="RGB " + ", ".join(str(int(col[i:i + 2], 16)) for i in (1, 3, 5)),
                          foreground=C_MUTED).grid(row=r, column=4, sticky="w", padx=6)
                if name in colors[key]:
                    ttk.Button(sf.inner, text=tr("Zurücksetzen"), command=lambda: change(key, name)).grid(row=r, column=5, padx=6)

            def fill():
                for w in sf.inner.winfo_children():
                    w.destroy()
                r, order = 0, bands["order"]
                if order:
                    heading(r, tr("Bänder"))
                for k, name in enumerate(order):
                    r += 1
                    for c, (text, other) in enumerate((("▲", k - 1), ("▼", k + 1))):
                        b = ttk.Button(sf.inner, text=text, width=2, command=lambda a=min(k, other): swap(a))
                        b.grid(row=r, column=c, padx=(6 if c == 0 else 0, 0))
                        pair = tuple(order[q] for q in sorted((k, other)) if 0 <= q < len(order))
                        if len(pair) < 2 or pair in sc["proven"]:
                            b.state(["disabled"])
                            if len(pair) == 2:
                                Tooltip(b, tr("Nicht möglich: Laut den Beziehungen liegt '{0}' über '{1}'.").format(*pair))
                    color_row(r, "bands", name, sc["auto_bands"][name])
                if bands["own"]:
                    r += 1
                    ttk.Button(sf.inner, text=tr("Automatische Reihenfolge"), command=automatic).grid(
                        row=r, column=0, columnspan=4, sticky="w", padx=6, pady=4)
                if sc["auto_colors"]:
                    r += 1
                    heading(r, tr("Rahmen der Kästen"))
                for name, auto in sc["auto_colors"].items():
                    r += 1
                    color_row(r, "frames", name, auto)

            def swap(k):
                o = bands["order"]
                o[k], o[k + 1] = o[k + 1], o[k]
                bands["own"] = [] if o == sc["auto_order"] else list(o)
                fill()

            def automatic():
                bands.update(order=list(sc["auto_order"]), own=[])
                fill()

            def pick(key, name, col):
                c = colorchooser.askcolor(color=col, parent=top)[1]
                if c:
                    change(key, name, hv_color(c))

            def change(key, name, col=None):
                colors[key].pop(name, None)
                if col:
                    colors[key][name] = col
                fill()

            def apply():
                old = self.band_colors, self.frame_colors, self.band_order
                self.band_colors, self.frame_colors, self.band_order = colors["bands"], colors["frames"], bands["own"]
                return old != (self.band_colors, self.frame_colors, self.band_order)
            top.apply = apply
            fill()
            self._fit_dialog(top, sf, grow=True)

        def shape_dialog(self):
            sc = self._gr_scene
            top = self._view_dialog(tr("Kastenformen"), tr("Links eine Kategorie wählen, dann rechts auf eine Form klicken."), 1000)
            if not top:
                return
            draft, cats = dict(self.node_shapes), sc["cats"]
            reset = ttk.Button(top.bar, text=tr("Zurücksetzen"), command=lambda: change(None))
            reset.pack(side="left", padx=4)
            body = ttk.Frame(top)
            body.pack(fill="both", expand=True, padx=10)
            left = ttk.LabelFrame(body, text=tr("Kategorien"))
            left.pack(side="left", fill="both", expand=True)
            sf = ScrollFrame(left)
            sf.pack(fill="both", expand=True)
            right = ttk.LabelFrame(body, text=tr("Formen"))
            right.pack(side="left", fill="y", padx=(10, 0))
            state = {"cat": next(iter(cats), "")}
            shape_of = lambda cat: draft.get(cat) or cats[cat]["auto"]

            def sample(parent, shape, bg, k=1.0):
                c = tk.Canvas(parent, width=int(78 * k), height=int(38 * k), bg=bg, highlightthickness=0, cursor="hand2")
                self._gr_paint(c, hv_sample(shape, 6, 5, w=66, h=28), k)
                return c

            def select(cat):
                state["cat"] = cat
                fill()

            def fill():
                for w in sf.inner.winfo_children() + right.winfo_children():
                    w.destroy()
                for cat, d in cats.items():
                    bg = "#cfe0f3" if cat == state["cat"] else "#ffffff"
                    row = tk.Frame(sf.inner, bg=bg, cursor="hand2")
                    row.pack(fill="x", padx=4, pady=1)
                    parts = [row, sample(row, shape_of(cat), bg),
                             tk.Label(row, bg=bg, fg="#1c1f23", anchor="w", width=30, text=f"{cat or tr('ohne Kategorie')}  ({d['n']})"),
                             tk.Label(row, bg=bg, anchor="w", width=11, fg="#666666", text=tr("von Hand") if cat in draft else tr("Standard"))]
                    for w in parts[1:]:
                        w.pack(side="left", padx=3)
                    for w in parts:
                        w.bind("<Button-1>", lambda _e, c=cat: select(c))
                for k, key in enumerate(HV_SHAPES):
                    bg = "#cfe0f3" if cats and shape_of(state["cat"]) == key else "#ffffff"
                    f = tk.Frame(right, bg=bg, cursor="hand2", relief="solid", borderwidth=1)
                    f.grid(row=k // 3, column=k % 3, padx=4, pady=4, sticky="nsew")
                    parts = [f, sample(f, key, bg, 1.5)]
                    parts[1].pack(padx=14, pady=8)
                    for w in parts:
                        w.bind("<Button-1>", lambda _e, s=key: change(s))
                reset.configure(state="normal" if state["cat"] in draft else "disabled")

            def change(shape):
                if shape:
                    draft[state["cat"]] = shape
                else:
                    draft.pop(state["cat"], None)
                fill()

            def apply():
                new, self.node_shapes = draft != self.node_shapes, draft
                return new
            top.apply = apply
            fill()
            self._fit_dialog(top, sf, grow=False)

        def save_view(self):
            """HMA View: angezeigte Matrix als PDF, PNG oder SVG speichern."""
            self.persist_last()
            self.v_gr_mode.set(PV_MODES["bands"])
            self.nb.select(self.tab_graph)
            self.graph_refresh()
            sc = self._gr_scene
            if not sc or sc["mode"] != "bands":
                self.set_status(tr("Keine Datei erzeugt – siehe Voransicht"), False)
                return
            res = self._ask_view_format()
            if not res:
                return
            ext, page = res
            self.set_vars["view_page"].set(page)
            if self.v_source.get() == "db":
                stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", self.db_vars["out_name"].get().strip()) or tr("Datenbank_Export")
                base = Path.home()
            else:
                stem, base = output_stem(self.files[0], self.v_sheet.get(), len(self.sheets)), Path(self.files[0]).parent
            f = filedialog.asksaveasfilename(parent=self, title=tr("Matrix speichern"), defaultextension=ext,
                                             initialdir=self.v_out.get().strip() or str(base), initialfile=stem + ext,
                                             filetypes=[(ext[1:].upper(), "*" + ext)])
            if not f:
                return
            if Path(f).suffix.lower() != ext:
                f += ext
            self.set_status(tr("speichere …"), True)
            self._busy = True
            self.btn_run.configure(state="disabled")
            try:
                self._last_hmcx = self._in_background(lambda: hv_save(sc, f, page))
            except HMAError as e:
                self.set_status(tr("Keine Datei erzeugt"), False)
                messagebox.showerror(tr("Matrix speichern"), str(e))
                return
            except Exception:
                self.set_status(tr("Keine Datei erzeugt"), False)
                messagebox.showerror(tr("Matrix speichern"), traceback.format_exc())
                return
            finally:
                self._busy = False
                self.btn_run.configure(state="normal")
            self.btn_open_file.configure(state="normal")
            self.btn_open_dir.configure(state="normal")
            self.set_status(tr("✓ gespeichert: {0}").format(Path(f).name), True)

        def _ask_view_format(self):
            top = tk.Toplevel(self)
            top.title(tr("Matrix speichern"))
            top.transient(self)
            top.resizable(False, False)
            ext, page, out = tk.StringVar(value=".pdf"), tk.StringVar(), []
            own = tr("wie die Matrix (eine Seite)")
            page.set(self.set_vars["view_page"].get() or own)
            fr = ttk.LabelFrame(top, text=tr("Format"))
            fr.pack(fill="x", padx=12, pady=(12, 6))
            for e_, t in ((".pdf", tr("PDF – Druck, Plotter, Archiv")), (".png", tr("PNG – Bild für Word, PowerPoint, E-Mail")),
                          (".svg", tr("SVG – nachbearbeiten in Inkscape, Illustrator"))):
                ttk.Radiobutton(fr, text=t, variable=ext, value=e_, command=lambda: cb.configure(
                    state="readonly" if ext.get() == ".pdf" else "disabled")).pack(anchor="w", padx=8, pady=3)
            pf = ttk.Frame(top)
            pf.pack(fill="x", padx=12, pady=4)
            ttk.Label(pf, text=tr("Seitengröße (PDF):")).pack(side="left")
            cb = ttk.Combobox(pf, textvariable=page, state="readonly", values=[own] + list(HV_PAGES), width=26)
            cb.pack(side="left", padx=6)

            def ok():
                out.append((ext.get(), page.get() if page.get() in HV_PAGES else ""))
                top.destroy()
            bt = ttk.Frame(top)
            bt.pack(pady=(6, 12))
            ttk.Button(bt, text=tr("Weiter…"), command=ok).pack(side="left", padx=4)
            ttk.Button(bt, text=tr("Abbrechen"), command=top.destroy).pack(side="left", padx=4)
            top.geometry(f"+{self.winfo_rootx() + 300}+{self.winfo_rooty() + 260}")
            try:
                top.grab_set()
            except Exception:
                pass
            self.wait_window(top)
            return out[0] if out else None

        def graph_update(self, force=False):
            if self._gr_busy:
                self._gr_again = True             # nach der laufenden Berechnung noch einmal prüfen
                return
            if not self.headers or not self.rows:
                self._gr_sig = None
                self._gr_message(tr("Noch keine Tabelle geladen. Bitte im Tab 'Spalten' bzw. 'Datenbank' eine Tabelle laden."))
                return
            schema = normalize_schema(self.gather_schema())
            req, opt = check_schema(schema, self.headers)
            if req or opt:
                self._gr_sig = None
                self._gr_message(tr("Die Spaltenzuordnung ist noch nicht vollständig:\n\n") + "\n".join(req + opt))
                return
            sig = self._gr_signature()
            if not force and sig is not None and sig == self._gr_sig:
                return
            self.lbl_graph.configure(text=tr("berechne …"))
            self.update_idletasks()
            try:
                res = convert(Path("Voransicht.csv"), schema, table=(self.headers, self.rows, ""), model_only=True,
                              out_format="hmc" if self.v_gr_mode.get() == PV_MODES["bands"] else None, log=lambda *a, **k: None)
                if len(res["model"]["se_nodes"]) > 3000:
                    raise HMAError(tr("Zu viele Units für die Voransicht ({0}). Bitte im Tab 'Werte' einen Zeilenfilter auf ein Projekt setzen.").format(len(res['model']['se_nodes'])))
                mode = next((k for k, v in PV_MODES.items() if v == self.v_gr_mode.get()), "auto")
                if mode == "bands":
                    self._gr_busy = True
                    try:
                        scene = self._in_background(lambda: hv_scene(res["model"], schema, lambda *a: hv_layout_process(
                            a, lambda: self._gr_stop)), cancel=True)
                    except HvCancel:
                        if self.winfo_exists():
                            self._gr_sig = None
                            self._gr_message(tr("Berechnung abgebrochen. Mit 'Aktualisieren' neu starten."))
                            self.lbl_graph.configure(text="")
                        return
                    finally:
                        self._gr_busy = False
                        if self._gr_again:
                            self._gr_again = False
                            self.after(50, self.graph_update)
                else:
                    scene = layout_preview(preview_graph(res["model"]), mode)
            except HMAError as e:
                self._gr_sig = None
                self.lbl_graph.configure(text="")
                self._gr_message(tr("Voransicht nicht möglich:\n\n") + str(e), C_BAD)
                return
            except Exception:
                self._gr_sig = None
                self.lbl_graph.configure(text="")
                self._gr_message(tr("Unerwarteter Fehler in der Voransicht:\n\n") + traceback.format_exc(), C_BAD)
                return
            self._gr_scene, self._gr_sig, self._gr_sel = scene, sig, None
            self._gr_info = scene.get("info") or res["model"]["se_nodes"]
            self._gr_idx = {n["id"]: i for i, n in enumerate(scene["nodes"])}
            fmt = self.set_vars["out_format"].get()
            fmt = "HMA View" if fmt == "view" else fmt.upper()
            back = (tr(' · {0} Beziehung(en) gegen die Reihenfolge (orange)').format(scene['n_back']) if scene.get("n_back") else "")
            if scene.get("n_contemp_conflict"):
                back += tr(' · {0} zeitgleich-Paar(e) widersprechen der Stratigraphie').format(scene["n_contemp_conflict"])
            self.lbl_graph.configure(text=tr('{0} Units · {1} Beziehungen · {2} · Ausgabe {3}{4}{5}').format(len(scene['nodes']), (scene['n_rel'] if 'n_rel' in scene else sum(1 for e in scene['edges'] if e['kind'] == 'above')), PV_MODES[scene['mode']], fmt, back, self._gr_note))
            self._gr_populate_list()
            self._gr_card(None)
            self.graph_fit()

        def graph_fit(self):
            sc = self._gr_scene
            if not sc:
                return
            self.update_idletasks()
            cw = max(200, self.cv.winfo_width())
            ch = max(200, self.cv.winfo_height())
            self.graph_zoom_to(min(1.0, cw / sc["w"], ch / sc["h"]))

        def graph_zoom_to(self, z):
            if not self._gr_scene:
                return
            self._gr_zoom = max(0.08, min(3.0, z))
            self._gr_draw()
            self.cv.xview_moveto(0)
            self.cv.yview_moveto(0)

        def _gr_zoom_at(self, factor, px, py):
            """Zoomt um den Faktor, der Punkt (px, py) im Fenster bleibt dabei an seiner Stelle."""
            sc = self._gr_scene
            if not sc:
                return
            z = max(0.08, min(3.0, self._gr_zoom * factor))
            f = z / self._gr_zoom
            cx, cy = self.cv.canvasx(px), self.cv.canvasy(py)
            self._gr_zoom = z
            if sc["mode"] == "bands" and len(sc["prims"]) > 600:
                self.cv.scale("all", 0, 0, f, f)
                self.cv.configure(scrollregion=(0, 0, sc["w"] * z, sc["h"] * z))
                if self._gr_later:
                    self.after_cancel(self._gr_later)
                self._gr_later = self.after(160, self._gr_draw)
            else:
                self._gr_draw()
            self.cv.xview_moveto(max(0.0, (cx * f - px) / max(1.0, sc["w"] * z)))
            self.cv.yview_moveto(max(0.0, (cy * f - py) / max(1.0, sc["h"] * z)))

        def _gr_zoom_step(self, factor):
            self._gr_zoom_at(factor, self.cv.winfo_width() / 2, self.cv.winfo_height() / 2)

        def _gr_pan(self, dx, dy):
            """Verschiebt den Ausschnitt um dx/dy Pixel."""
            sc = self._gr_scene
            if not sc:
                return
            w, h = max(1.0, sc["w"] * self._gr_zoom), max(1.0, sc["h"] * self._gr_zoom)
            if dx:
                self.cv.xview_moveto(max(0.0, self.cv.xview()[0] + dx / w))
            if dy:
                self.cv.yview_moveto(max(0.0, self.cv.yview()[0] + dy / h))

        def _gr_wheel(self, e):
            if not self._gr_scene:
                return
            self._gr_tip_hide()
            state = getattr(e, "state", 0) or 0
            if sys.platform == "darwin":
                # Mac: Trackpad (Zwei-Finger-Scrollen) und Mausrad verschieben das Bild, mit Strg/⌘ wird gezoomt.
                d = getattr(e, "delta", 0) or 0
                if state & 0xC:
                    self._gr_zoom_at(1.03 ** max(-10, min(10, d)), e.x, e.y)
                else:
                    step = max(-160, min(160, -d * 8))
                    if state & 0x1:  # Shift = waagerecht (so meldet Tk das seitliche Wischen)
                        self._gr_pan(step, 0)
                    else:
                        self._gr_pan(0, step)
                return "break"
            up = (e.delta > 0) if e.delta else (e.num == 4)
            self._gr_zoom_at(1.15 if up else 1 / 1.15, e.x, e.y)
            return "break"

        def _gr_press_ev(self, e):
            self._gr_press = (e.x, e.y)
            self.cv.scan_mark(e.x, e.y)

        def _gr_font(self, size):
            f = self._gr_fonts.get(size)
            if f is None:
                try:
                    from tkinter import font as tkfont
                    f = tkfont.Font(family="TkDefaultFont", size=-size)
                    f.measure("x")
                except Exception:
                    f = False
                self._gr_fonts[size] = f
            return f

        def _gr_fit_text(self, label, px, size):
            """Beschriftung so kürzen ('…'), dass sie in die Node passt."""
            f = self._gr_font(size)
            pre = (self._gr_scene or {}).get("prefix", "")
            if not f:
                return pv_fit_label(label, px, size * 0.62, pre)
            if f.measure(label) <= px - 6:
                return label
            if pre and label.startswith(pre) and len(label) > len(pre):  # gemeinsamen Anfang durch '…' ersetzen
                label = "…" + label[len(pre):]
                if f.measure(label) <= px - 6:
                    return label
            lo, hi, best = 1, len(label) - 1, 0
            while lo <= hi:
                mid = (lo + hi) // 2
                if f.measure(label[:mid] + "…") <= px - 6:
                    best, lo = mid, mid + 1
                else:
                    hi = mid - 1
            return label[:best] + "…" if best else ""

        def _gr_draw(self):
            sc, z = self._gr_scene, self._gr_zoom
            cv = self.cv
            self._gr_tip_hide()
            if self._gr_later:
                self.after_cancel(self._gr_later)
                self._gr_later = None
            cv.delete("all")
            self._gr_hover = None
            if not sc:
                return
            cv.configure(scrollregion=(0, 0, sc["w"] * z, sc["h"] * z))
            fs = max(7, int(round(11 * z)))
            if sc["mode"] == "bands":
                return self._gr_draw_bands(sc, z)
            if self.set_vars["view_groups"].get() == "1":
                for g in sc["groups"]:
                    cv.create_rectangle(g["x"] * z, g["y"] * z, (g["x"] + g["w"]) * z, (g["y"] + g["h"]) * z,
                                        fill="#f1efe4" if g["level"] == 0 else "#e3ecf7",
                                        outline="#b9b49a" if g["level"] == 0 else "#9db4cf")
                    if z >= 0.45:
                        cv.create_text((g["x"] + 5) * z, (g["y"] + 3) * z, anchor="nw", text=g["label"],
                                       fill="#777777", font=("TkDefaultFont", max(6, fs - 3)))
            for k, e in enumerate(sc["edges"]):
                flat = [c * z for p in e["pts"] for c in p]
                tags = ("edge", e["kind"], f"x{k}", f"e{self._gr_idx[e['s']]}", f"e{self._gr_idx[e['t']]}")
                if e["kind"] == "contemp":
                    if self.set_vars["view_contemp"].get() != "1":
                        continue
                    cv.create_line(*flat, fill="#9b1c1c" if e.get("clash") else "#d04a4a", dash=(4, 3),
                                   width=2 if e.get("clash") else 1, tags=tags)
                else:
                    cv.create_line(*flat, fill="#d98a1f" if e.get("back") else "#666666", arrow="last",
                                   arrowshape=(7, 8, 3), tags=tags)
            for i, n in enumerate(sc["nodes"]):
                cv.create_rectangle(n["x"] * z, n["y"] * z, (n["x"] + n["w"]) * z, (n["y"] + n["h"]) * z,
                                    fill=PV_NODE_COLORS.get(n["type"], "#cccccc"), outline="#4a6a99",
                                    tags=("node", f"n{i}", "rect"))
                txt = self._gr_fit_text(n["label"], n["w"] * z, fs) if z >= 0.3 else ""
                if txt:
                    cv.create_text((n["x"] + n["w"] / 2) * z, (n["y"] + n["h"] / 2) * z, text=txt,
                                   font=("TkDefaultFont", -fs), tags=("node", f"n{i}"))
            lx = 10
            for t in sc["types"]:
                cv.create_rectangle(lx, 6, lx + 14, 18, fill=PV_NODE_COLORS[t], outline="#4a6a99", tags="legend")
                cv.create_text(lx + 19, 12, anchor="w", text=PV_NODE_NAMES[t], font=("TkDefaultFont", 8),
                               tags="legend")
                lx += 30 + 7 * len(PV_NODE_NAMES[t])
            if self._gr_sel is not None:
                self._gr_highlight(self._gr_sel)

        def _gr_draw_bands(self, sc, z):
            self._gr_paint(self.cv, sc["prims"], z)
            self._gr_mark_selected()

        def _gr_mark_selected(self):
            """Rahmen um die gewählte Unit und alle ihre Verbindungen in voller Länge."""
            sc, z, cv = self._gr_scene, self._gr_zoom, self.cv
            cv.delete("sel")
            if self._gr_sel is None:
                return
            q = sc["nodes"][self._gr_sel]
            cv.create_polygon(*[c * z for t in hv_ring(q, -7) for c in t], fill="", outline="#d9480f", width=max(2, 2.5 * z),
                              state="disabled", tags=("sel",))
            nets, of, i = sc["lay"]["nets"], sc["lay"]["net_of"], q["id"]
            pairs = [(i, t) for t in (nets[of[i]][1] if i in of else ())] + [(s, i) for S, T, _g in nets if i in T for s in S]
            self._gr_show_paths(pairs, "sel", "#1f6fd6", 2)

        def _gr_show_paths(self, pairs, tag, color, width):
            """Legt die gezeichneten Wege der Beziehungen farbig über die Linien, unter die Kästen."""
            sc, z, cv = self._gr_scene, self._gr_zoom, self.cv
            for a, b in pairs[:400]:
                pts = hv_path(sc["lay"], a, b)
                if pts:
                    cv.create_line(*[c for x, y in pts for c in ((x + sc["gx"]) * z, y * z)], fill=color,
                                   width=max(width, (width + .5) * z), state="disabled", tags=(tag,))
            try:
                cv.tag_lower(tag, "node")
            except tk.TclError:
                pass

        def _gr_paint(self, cv, prims, z):
            for p in prims:
                tags = p[-1]
                if p[0] == "text":
                    _, x, y, a, size, bold, col, t, _t = p
                    px = int(round(size * z))
                    if px >= 4:
                        cv.create_text(x * z, y * z, text=t, anchor="w" if a == "w" else "center", fill=col,
                                       font=(HV_UI_FONT, -px) + (("bold",) if bold else ()), tags=tags)
                    continue
                flat = [c * z for q in p[1] for c in q]
                if p[0] == "poly":
                    cv.create_polygon(*flat, fill=p[2] or "", outline=p[3] or "", width=max(1, p[4] * z) if p[3] else 0,
                                      joinstyle="miter", tags=tags)
                else:
                    cv.create_line(*flat, fill=p[2], width=max(1, p[3] * z), capstyle="butt", joinstyle="miter", tags=tags,
                                   dash=tuple(max(1, int(round(v * z))) for v in p[4]) if p[4] else ())

        # ----- Bedienfeld: Liste und Karteikarte -----
        def _gr_populate_list(self):
            self.lb.delete(0, "end")
            q = self.v_gr_q.get().strip().lower()
            self._gr_list = [n["id"] for n in (self._gr_scene["nodes"] if self._gr_scene else [])
                             if not q or q in n["id"].lower()]
            for i in self._gr_list:
                self.lb.insert("end", i)
            if self._gr_sel is not None and self._gr_scene:
                self._gr_list_mark(self._gr_scene["nodes"][self._gr_sel]["id"])

        def _gr_list_mark(self, nid):
            self.lb.selection_clear(0, "end")
            if nid in self._gr_list:
                pos = self._gr_list.index(nid)
                self.lb.selection_set(pos)
                self.lb.see(pos)

        def _gr_list_select(self, _e=None):
            sel = self.lb.curselection()
            if not sel or not self._gr_scene:
                return
            idx = self._gr_idx.get(self._gr_list[sel[0]])
            if idx is not None:
                self._gr_select(idx, from_list=True)

        def _gr_card(self, n):
            self.card.configure(state="normal")
            self.card.delete("1.0", "end")
            if n is None:
                self.card.insert("end", tr("Eine Unit in der Liste oder in der Matrix auswählen."), "key")
            else:
                def line(key, val):
                    self.card.insert("end", key + "\n", "key")
                    self.card.insert("end", (val or "–") + "\n", "val")
                self.card.insert("end", n["full"] + "\n", "id")
                line(tr("Typ"), PV_NODE_NAMES.get(n["type"], n["type"]))
                line("Name", n["name"])
                line(tr("Übergeordnete Gruppe"), n["outer"])
                line(tr("Untergeordnete Gruppe"), n["inner"])
                if self.set_vars["out_format"].get() == "view":
                    for k in VIEW_KEYS:
                        if self.map_vars[k].get():
                            line(tr("Gliederung") if k == "division" else ROLE_LABELS[k],
                                 ", ".join(self._gr_info.get(n["id"], {}).get(k, "").split("\n")))
                line(tr("liegt über"), ", ".join(n["over"]))
                line(tr("liegt unter"), ", ".join(n["under"]))
                line(tr("zeitgleich mit"), ", ".join(n["contemp"]))
                line(tr("ident mit"), ", ".join(n["ident"]))
                line(tr("Beschreibung"), (n["desc"] or "").strip())
            self.card.configure(state="disabled")
            self.card.yview_moveto(0)

        def _gr_highlight(self, idx):
            cv = self.cv
            cv.itemconfigure(f"n{idx}&&rect", width=3, outline="#d9480f")
            cv.itemconfigure(f"e{idx}&&above", fill="#1f6fd6", width=2)
            cv.itemconfigure(f"e{idx}&&contemp", width=2)
            try:
                cv.tag_raise(f"e{idx}&&above", "edge")
            except Exception:
                pass

        def _gr_select(self, idx, from_list=False, scroll=True):
            sc = self._gr_scene
            if not sc:
                return
            if self._gr_sel is not None:
                p = self._gr_sel
                self.cv.itemconfigure(f"n{p}&&rect", width=1, outline="#4a6a99")
                self.cv.itemconfigure(f"e{p}&&above", fill="#666666", width=1)
                self.cv.itemconfigure(f"e{p}&&contemp", width=1)
            self._gr_sel = idx
            self._gr_mark_selected() if sc["mode"] == "bands" else self._gr_highlight(idx)
            n = sc["nodes"][idx]
            self._gr_card(n)
            if not from_list:
                if n["id"] not in self._gr_list and self.v_gr_q.get():
                    self.v_gr_q.set("")
                self._gr_list_mark(n["id"])
            if scroll:
                z = self._gr_zoom
                cw, ch = max(100, self.cv.winfo_width()), max(100, self.cv.winfo_height())
                self.cv.xview_moveto(max(0.0, ((n["x"] + n["w"] / 2) * z - cw / 2) / max(1.0, sc["w"] * z)))
                self.cv.yview_moveto(max(0.0, ((n["y"] + n["h"] / 2) * z - ch / 2) / max(1.0, sc["h"] * z)))

        def _gr_click(self, e):
            if abs(e.x - self._gr_press[0]) > 4 or abs(e.y - self._gr_press[1]) > 4:
                return  # war ein Ziehen
            idx = next((int(t[1:]) for t in self.cv.gettags("current") if t[0] == "n" and t[1:].isdigit()), None)
            if idx is not None:
                self._gr_select(idx, scroll=False)

        # ----- Hover -----
        def _gr_tip_show(self, text, e):
            self._gr_tip_hide()
            tw = tk.Toplevel(self)
            tw.wm_overrideredirect(True)
            tw.wm_geometry(f"+{e.x_root + 14}+{e.y_root + 14}")
            tk.Label(tw, text=text, justify="left", background="#ffffe0", foreground="#1c1f23", relief="solid", borderwidth=1,
                     padx=6, pady=3, font=("TkDefaultFont", 9)).pack()
            self._gr_tip = tw

        def _gr_tip_move(self, e):
            if self._gr_tip:
                self._gr_tip.wm_geometry(f"+{e.x_root + 14}+{e.y_root + 14}")

        def _gr_tip_hide(self):
            if self._gr_tip:
                try:
                    self._gr_tip.destroy()
                except Exception:
                    pass
                self._gr_tip = None

        def _gr_node_enter(self, e):
            sc = self._gr_scene
            idx = next((int(t[1:]) for t in self.cv.gettags("current") if t[0] == "n" and t[1:].isdigit()), None)
            if sc and idx is not None:
                self._gr_tip_show(pv_hover_text(sc["nodes"][idx]), e)

        def _gr_edge_enter(self, e):
            sc = self._gr_scene
            tags = self.cv.gettags("current")
            k = next((int(t[1:]) for t in tags if t[0] == "x" and t[1:].isdigit()), None)
            if not sc or k is None:
                return
            ed = sc["edges"][k]
            if sc["mode"] == "bands":
                src, tgt, z = ed["s"], ed["t"], self._gr_zoom
                self.cv.delete("hover")
                if ed["kind"] == "above":         # die ganze Verbindung zeigen, nicht nur das Stück unter der Maus
                    self._gr_show_paths([(a, b) for a in src for b in tgt], "hover", "#d9480f", 3)
                    text = (tr('{0}\nliegt über\n{1}') if len(src) == 1 else tr('{0}\nliegen über\n{1}')).format(pv_list(src), pv_list(tgt))
                else:
                    self.cv.create_line(*[c * z for p in ed["pts"] for c in p], fill="#d9480f", width=max(3, 3 * z),
                                        state="disabled", tags=("hover",))
                    text = (tr('{0}\nident mit\n{1}') if ed["kind"] == "ident" else tr('{0}\nzeitgleich mit\n{1}')).format(src[0], tgt[0])
                self._gr_tip_show(text, e)
                return
            if ed["kind"] == "ident":
                text = tr('{0}\nident mit\n{1}').format(ed['s'], ed['t'])
            elif ed["kind"] == "contemp":
                text = tr('{0}\nzeitgleich mit\n{1}').format(ed['s'], ed['t'])
            else:
                text = tr('{0}\nliegt über\n{1}').format(ed['s'], ed['t'] if ed['t'] != ed['s'] else
                                                          pv_list(sc["nodes"][self._gr_idx[ed['s']]]["over"]))
            cur = self.cv.find_withtag("current")
            if cur:
                item = cur[0]
                self._gr_hover = (item, self.cv.itemcget(item, "fill"), self.cv.itemcget(item, "width"))
                self.cv.itemconfigure(item, fill="#d9480f", width=3)
            self._gr_tip_show(text, e)

        def _gr_edge_leave(self, _e=None):
            self._gr_tip_hide()
            self.cv.delete("hover")
            if self._gr_hover:
                item, fill, width = self._gr_hover
                try:
                    self.cv.itemconfigure(item, fill=fill, width=width)
                except Exception:
                    pass
                self._gr_hover = None

        def _tab_advanced(self):
            tab = ttk.Frame(self.nb)
            self.nb.add(tab, text=tr("Erweitert"))
            tab.columnconfigure(1, weight=1)
            rows = [
                ("delimiter", tr("CSV-Trennzeichen:"), ["auto", ",", ";", "tab", "|"], tr("auto = aus der Kopfzeile erkennen")),
                ("encoding", tr("Zeichenkodierung:"), ["auto", "utf-8-sig", "utf-8", "cp1252", "latin-1", "utf-16"],
                 tr("auto = UTF-8, sonst Windows-1252 (Umlaute/ß/Sonderzeichen)")),
                ("id_prefix_regex", tr("ID-Präfix entfernen (Regex):"), None,
                 tr("Leer = IDs unverändert übernehmen. Beispiele siehe Tabelle unten.")),
                ("list_split_regex", tr("Trenner zwischen Verweisen (Regex):"), None,
                 tr("Standard [;,]  – mehrere IDs in einer Beziehungszelle")),
            ]
            for r, (key, label, values, hint) in enumerate(rows):
                ttk.Label(tab, text=label).grid(row=r * 2, column=0, sticky="w", padx=10, pady=(10, 0))
                if values:
                    w = ttk.Combobox(tab, textvariable=self.set_vars[key], values=values, state="readonly", width=22)
                else:
                    w = ttk.Entry(tab, textvariable=self.set_vars[key], width=30)
                w.grid(row=r * 2, column=1, sticky="w", padx=6, pady=(10, 0))
                ttk.Label(tab, text=hint, foreground=C_MUTED).grid(row=r * 2 + 1, column=1, sticky="w", padx=6)
            cb = ttk.Checkbutton(tab, text=tr("HME: Units ohne übergeordnete Gruppe in Phasen 'unknown-N' einordnen "
                                           "(nach stratigraphischer Lage)"),
                                 variable=self.set_vars["hme_undated"], onvalue="1", offvalue="0")
            self.cb_undated = cb
            cb.grid(row=len(rows) * 2, column=0, columnspan=2, sticky="w", padx=10, pady=(14, 0))
            ex = ttk.LabelFrame(tab, text=tr("Beispiele für 'ID-Präfix entfernen (Regex)'"))
            ex.grid(row=len(rows) * 2 + 1, column=0, columnspan=2, sticky="w", padx=10, pady=(16, 0))
            table = ((tr("Regex"), tr("Entfernt"), tr("Beispiel")),
                     (r"^\d{6}_", tr("genau 6 Ziffern + _"), "123456_17 → 17"),
                     (r"^\d+_", tr("beliebig viele Ziffern + _"), "2026_17 → 17"),
                     ("^[A-Z]+_", tr("Großbuchstaben + _"), "XTESTX_17 → 17"),
                     (r"^\w+?_", tr("alles bis zum ersten _"), "123456_17 → 17"))
            for i, row in enumerate(table):
                for j, text in enumerate(row):
                    kw = {"font": ("Consolas", 10)} if (j == 0 and i) else ({"font": ("TkDefaultFont", 9, "bold")} if not i else {})
                    ttk.Label(ex, text=text, **kw).grid(row=i, column=j, sticky="w", padx=(10, 24), pady=2)

        def _tab_log(self):
            tab = ttk.Frame(self.nb)
            self.tab_log = tab
            self.nb.add(tab, text=tr("Protokoll"))
            bar = ttk.Frame(tab)
            bar.pack(fill="x", padx=8, pady=(6, 0))
            ttk.Button(bar, text=tr("Protokoll speichern…"), command=self.save_report).pack(side="left")
            ttk.Button(bar, text=tr("Kopieren"), command=self.copy_report).pack(side="left", padx=6)
            ttk.Button(bar, text=tr("Leeren"), command=self.clear_log).pack(side="left")
            inner = ttk.Frame(tab)
            inner.pack(fill="both", expand=True, padx=8, pady=6)
            self.txt = tk.Text(inner, wrap="word", state="disabled", bg="white",
                               font=("Consolas", 10) if sys.platform.startswith("win") else ("Courier", 10))
            sc = ttk.Scrollbar(inner, orient="vertical", command=self.txt.yview)
            self.txt.configure(yscrollcommand=sc.set)
            self.txt.pack(side="left", fill="both", expand=True)
            sc.pack(side="right", fill="y")
            self.txt.tag_configure("head", foreground="#1f4e79", font=("TkDefaultFont", 10, "bold"))
            self.txt.tag_configure("code", foreground="#b86a1d", font=("TkDefaultFont", 10, "bold"))
            self.txt.tag_configure("ok", foreground=C_OK)
            self.txt.tag_configure("err", foreground=C_BAD, font=("TkDefaultFont", 10, "bold"))

        # ---------- Zustand ----------
        def gather_schema(self):
            settings = {k: v.get() for k, v in self.set_vars.items()}
            settings["descr_suffix_on"] = "1" if self.v_suffix_on.get() else "0"
            settings["ref_key_col"] = self.v_ref.get() if self.v_ref.get() not in (NONE_LABEL, REF_DEFAULT) else ""
            mapping = {k: (v.get() if v.get() != NONE_LABEL else "") for k, v in self.map_vars.items()}
            for k in "tgu":
                settings[f"tug_{k}_on"] = "1" if self.v_tug_on[k].get() else "0"
            return {"mapping": mapping, "settings": settings,
                    "tug_t_values": sorted(self.tug_sel["t"]), "tug_g_values": sorted(self.tug_sel["g"]),
                    "tug_u_values": sorted(self.tug_sel["u"]),
                    "files": [str(p) for p in self.files], "sheet": self.v_sheet.get(),
                    "out_dir": self.v_out.get().strip(), "source": self.v_source.get(),
                    "db": {"provider": self._prov_key(), **{k: v.get().strip() for k, v in self.db_vars.items()},
                           "resolve_col": ("" if self.db_vars["resolve_col"].get() in (AUTO_LABEL, NONE_LABEL)
                                           else self.db_vars["resolve_col"].get()),
                           "overwrite": "1" if self.v_overwrite.get() else "0",
                           "as_text": "1" if self.v_astext.get() else "0"},
                    "kategorie_interface": sorted(self.kat_interface),
                    "hme_types": dict(self.hme_types), "frame_colors": dict(self.frame_colors), "node_shapes": dict(self.node_shapes),
                    "band_colors": dict(self.band_colors), "band_order": list(self.band_order),
                    "group_outer_ignore": sorted(self.outer_ignore),
                    "group_inner_ignore": sorted(self.inner_ignore),
                    "filter_values": sorted(self.filter_values)}

        def apply_schema(self, sc):
            sc = normalize_schema(sc)
            for k in MAP_KEYS:
                self.map_vars[k].set(sc["mapping"][k])
            for k in DEFAULT_SETTINGS:
                if k in self.set_vars:
                    self.set_vars[k].set(sc["settings"][k])
            self.v_suffix_on.set(sc["settings"]["descr_suffix_on"] == "1")
            self.v_ref.set(sc["settings"]["ref_key_col"])
            self.kat_interface = set(sc["kategorie_interface"])
            self.hme_types = dict(sc["hme_types"])
            self.frame_colors = dict(sc["frame_colors"])
            self.node_shapes = dict(sc["node_shapes"])
            self.band_colors = dict(sc["band_colors"])
            self.band_order = list(sc["band_order"])
            self.outer_ignore = set(sc["group_outer_ignore"])
            self.inner_ignore = set(sc["group_inner_ignore"])
            self.tug_sel = {k: set(sc[f"tug_{k}_values"]) for k in "tgu"}
            for k in "tgu":
                self.v_tug_on[k].set(sc["settings"][f"tug_{k}_on"] == "1")
            self.filter_values = set(sc["filter_values"])
            self.v_source.set(sc["source"])
            for k, v in self.db_vars.items():
                v.set(sc["db"][k] or (AUTO_LABEL if k == "resolve_col" else ""))
            self.v_overwrite.set(sc["db"]["overwrite"] == "1")
            self.v_astext.set(sc["db"]["as_text"] == "1")
            self.v_provider.set(DB_PROVIDER_NAME.get(sc["db"]["provider"], "Airtable"))
            if self.prov_frames:
                self._show_provider()
                self.v_fm_noverify.set(sc["db"]["tls_verify"] == "0")
                for cb, keys in self._ssl_cbs:
                    cb.set(self.SSL_LABELS[sc["db"]["sslmode"] if sc["db"]["sslmode"] in keys else "prefer"])
            self._vl_key = None

        def persist_last(self):
            last = self.gather_schema()
            last.update({"schema": self.v_schema.get()})
            self.store.data["last"] = last
            self.persist_key()
            return self.store.save()

        def on_close(self):
            if self._gr_busy:                     # erst die laufende Berechnung beenden, dann schließen
                self._gr_stop, self._gr_again = True, False
                self.withdraw()
                self.after(40, self.on_close)
                return
            self.persist_last()
            self.destroy()

        # ---------- Dateien ----------
        def pick_files(self):
            start = str(Path(self.files[0]).parent) if self.files else str(Path.home())
            files = filedialog.askopenfilenames(
                title=tr("Tabelle(n) wählen"), initialdir=start,
                filetypes=[(tr("Tabellen und Datenbanken"), "*.csv *.txt *.tsv *.xlsx *.xlsm *.xls *.ods *.dbf *.accdb *.mdb "
                                                        "*.odb *.sqlite *.sqlite3 *.db *.gpkg"),
                           (tr("CSV / Text"), "*.csv *.txt *.tsv"), ("Excel", "*.xlsx *.xlsm *.xls"),
                           ("LibreOffice Calc", "*.ods"), (tr("dBase"), "*.dbf"),
                           ("Access", "*.accdb *.mdb"), ("LibreOffice Base", "*.odb"),
                           ("SQLite", "*.sqlite *.sqlite3 *.db *.gpkg"), (tr("Alle Dateien"), "*.*")])
            if files:
                self.v_sheet.set("")
                self.set_files(list(files))

        def pick_out(self):
            d = filedialog.askdirectory(title=tr("Speicherort wählen"))
            if d:
                self.v_out.set(d)

        def set_files(self, files):
            self.files = [Path(f) for f in files]
            self.v_file.set(", ".join(p.name for p in self.files))
            first = self.files[0]
            if first.suffix.lower() in SHEET_EXT:
                is_db = first.suffix.lower() in DB_FILE_EXT
                try:
                    if is_db:
                        self.lbl_fileinfo.configure(text=tr("Datenbank wird gelesen …"))
                        self.update_idletasks()
                    self.sheets = sheet_names(first)
                except Exception as e:
                    self.sheets = []
                    messagebox.showerror(tr("Datenbank-Datei") if is_db else tr("Excel-Datei"),
                                         tr('Tabellen bzw. Blätter konnten nicht gelesen werden:\n{0}').format(e))
                self.cb_sheet.configure(values=self.sheets, state="readonly")
                if self.v_sheet.get() not in self.sheets:
                    self.v_sheet.set(self.sheets[0] if self.sheets else "")
            else:
                self.sheets = []
                self.cb_sheet.configure(values=[], state="disabled")
                self.v_sheet.set("")
            self.reload_table(first_load=True)

        def on_sheet_changed(self):
            if self.files and self.sheets:
                self.reload_table(first_load=True)

        def on_source(self, select=True):
            db = self.v_source.get() == "db"
            try:
                self.nb.tab(self.tab_db, state="normal" if db else "hidden")
            except Exception:
                pass
            self.btn_pick.configure(state="disabled" if db else "normal")
            if db:
                self.cb_sheet.configure(state="disabled")
                self.lbl_fileinfo.configure(text=tr('Datenbank ({0}) – die Daten werden beim Erzeugen abgerufen.').format(self.v_provider.get()))
                self.lbl_outhint.configure(text=tr("leer = Ordner Dokumente"))
                if select:
                    self.nb.select(self.tab_db)
            else:
                self.lbl_outhint.configure(text=tr("leer = neben der Tabelle"))
                self.lbl_fileinfo.configure(text="")
                if self.sheets:
                    self.cb_sheet.configure(state="readonly")
                if select:
                    self.nb.select(self.sf_cols)
                if self.files:
                    self.reload_table(first_load=False)

        def db_parse_url(self):
            found = parse_airtable_url(self.v_dburl.get())
            if not found:
                messagebox.showinfo(tr("Airtable-Link"), tr("In dem Text wurde keine Base ID (app…) gefunden."))
                return
            for k, v in found.items():
                self.db_vars[k].set(v)
            self.lbl_dbstatus.configure(text=tr("Übernommen: ") + ", ".join(k.replace("_id", "").capitalize() for k in found))

        def _db_table(self, log=None):
            schema = normalize_schema(self.gather_schema())
            return db_load_table(schema["db"], self.v_secret[schema["db"]["provider"]].get(), schema, log=log)

        def db_fetch(self):
            self.lbl_dbstatus.configure(text=tr("Rufe Daten ab …"))
            self.update_idletasks()
            try:
                table = self._db_table()
            except HMAError as e:
                self.lbl_dbstatus.configure(text=tr("Fehler"))
                messagebox.showerror(tr("Datenbank"), str(e))
                return
            except Exception:
                self.lbl_dbstatus.configure(text=tr("Fehler"))
                messagebox.showerror(tr("Datenbank"), traceback.format_exc())
                return
            self._set_table(table)
            self.persist_key()
            self.lbl_dbstatus.configure(text=tr('OK – {0} Datensätze, {1} Spalten').format(len(table[1]), len(table[0])))

        def _set_table(self, table):
            self.headers, self.rows, info = table
            hs = set(self.headers)
            first = not any(self.map_vars[k].get() in hs for k in MAP_KEYS)
            self.cb_resolve.set_values([AUTO_LABEL] + self.headers)
            self._table_ready(info, first_load=first)

        def persist_key(self):
            for k, _n in DB_PROVIDERS:
                try:
                    key = self.v_secret[k].get().strip()
                    if self.v_savekeys[k].get() and key:
                        if not self.store.set_secret(k, key):
                            self.v_savekeys[k].set(False)
                    else:
                        self.store.set_secret(k, None)
                except Exception:
                    pass

        def reload_table(self, first_load=False):
            if not self.files:
                return
            try:
                if self.files[0].suffix.lower() in DB_FILE_EXT:
                    self.lbl_fileinfo.configure(text=tr("Datenbank wird gelesen …"))
                    self.update_idletasks()
                self.headers, self.rows, info = load_table(self.files[0], self.gather_schema()["settings"],
                                                           self.v_sheet.get())
                self._stamp = self._file_stamp()
            except Exception as e:
                self.headers, self.rows = [], []
                messagebox.showerror(tr("Tabelle konnte nicht gelesen werden"), str(e))
                self.refresh()
                return
            self._table_ready(info, first_load)

        def _file_stamp(self):
            out = []
            for f in self.files:
                try:
                    st = Path(f).stat()
                    out.append((str(f), st.st_mtime_ns, st.st_size))
                except OSError:
                    out.append((str(f), 0, 0))
            return out

        def _files_changed(self):
            return (self.v_source.get() == "file" and bool(self.files) and getattr(self, "_stamp", None) is not None
                    and self._file_stamp() != self._stamp)

        def _table_ready(self, info, first_load=False):
            self.lbl_fileinfo.configure(text=info)
            for key, cb in self.cbs.items():
                cb.set_values(self.headers if key in ("id1", "above") else [NONE_LABEL] + self.headers)
            self.cb_ref.set_values([REF_DEFAULT] + self.headers)
            self.cb_filter.set_values([NO_FILTER, PREFIX_LABEL] + self.headers)
            hs = set(self.headers)
            sug = suggest_mapping(self.headers)
            changed = 0
            for key in MAP_KEYS:
                cur = self.map_vars[key].get()
                if key in sug and cur not in hs and (first_load or not cur and key not in VIEW_KEYS):
                    self.map_vars[key].set(sug[key])
                    changed += 1
            self._vl_key = None
            txt = tr('{0} Zeilen, {1} Spalten').format(len(self.rows), len(self.headers))
            if changed:
                txt += tr(' – {0} Zuordnung(en) automatisch erkannt').format(changed)
            if self.v_source.get() == "file" and len(self.files) > 1:
                txt += tr(' – {0} Dateien (gleiche Zuordnung für alle)').format(len(self.files))
            self.lbl_csvinfo.configure(text=txt)
            self.refresh()

        # ---------- Schemata ----------
        def refresh_schema_list(self):
            self.cb_schema.configure(values=sorted(self.store.data["schemas"]))

        def load_schema(self, name):
            sc = self.store.data["schemas"].get(name)
            if sc is None:
                return
            self.apply_schema(sc)
            self.on_source(select=False)
            files = [f for f in sc.get("files", []) if Path(f).exists()] if sc.get("source") == "file" else []
            if sc.get("source") == "db":
                pass
            elif files:  # gemerkte Tabelle des Schemas direkt wieder laden
                self.v_sheet.set(sc.get("sheet", ""))
                self.set_files(files)
            else:
                self.reload_table(first_load=False)
            if sc.get("out_dir") and Path(sc["out_dir"]).is_dir():
                self.v_out.set(sc["out_dir"])

        def _write_config(self, msg):
            ok = self.store.save()
            self.set_status(msg if ok else tr("Konnte die Konfigurationsdatei nicht schreiben (Schreibschutz?)."), ok)

        def save_schema(self):
            name = self.v_schema.get()
            if not name:
                return self.save_schema_as()
            self.store.data["schemas"][name] = normalize_schema(self.gather_schema())
            self._write_config(tr("Schema '{0}' gespeichert.").format(name))

        def save_schema_as(self):
            name = simpledialog.askstring(tr("Mapping-Schema speichern unter"),
                                          tr("Name des Schemas (z. B. Name der Datenbank):"), parent=self)
            if not name or not name.strip():
                return
            name = name.strip()
            if name in self.store.data["schemas"] and not messagebox.askyesno(
                    tr("Schema überschreiben"), tr("Schema '{0}' existiert bereits. Überschreiben?").format(name)):
                return
            self.v_schema.set(name)
            self.store.data["schemas"][name] = normalize_schema(self.gather_schema())
            self.refresh_schema_list()
            self._write_config(tr("Schema '{0}' gespeichert.").format(name))

        def delete_schema(self):
            name = self.v_schema.get()
            if not name or name not in self.store.data["schemas"]:
                return
            if messagebox.askyesno(tr("Schema löschen"), tr("Schema '{0}' wirklich löschen?").format(name)):
                del self.store.data["schemas"][name]
                self.store.save()
                rest = sorted(self.store.data["schemas"])
                self.v_schema.set(rest[0] if rest else "")
                self.refresh_schema_list()

        def export_schema(self):
            f = filedialog.asksaveasfilename(title=tr("Schema exportieren"), defaultextension=".json",
                                             initialfile=f"{self.v_schema.get() or 'schema'}.json",
                                             filetypes=[(tr("Mapping-Schema"), "*.json")])
            if f:
                Path(f).write_text(json.dumps({"name": self.v_schema.get(),
                                               "schema": {**self.gather_schema(), "files": [], "sheet": "",
                                                          "out_dir": ""}},
                                              ensure_ascii=False, indent=2), encoding="utf-8")
                self.set_status(tr('Schema exportiert: {0}').format(f), True)

        def import_schema(self):
            f = filedialog.askopenfilename(title=tr("Schema importieren"), filetypes=[(tr("Mapping-Schema"), "*.json")])
            if not f:
                return
            try:
                raw = json.loads(Path(f).read_text(encoding="utf-8"))
                sc = normalize_schema(raw.get("schema", raw))
                name = raw.get("name") or Path(f).stem
            except Exception as e:
                messagebox.showerror(tr("Import"), tr('Datei konnte nicht gelesen werden:\n{0}').format(e))
                return
            name = simpledialog.askstring(tr("Schema importieren"), tr("Name des Schemas:"), initialvalue=name,
                                          parent=self) or name
            self.store.data["schemas"][name] = sc
            self.store.save()
            self.refresh_schema_list()
            self.v_schema.set(name)
            self.load_schema(name)

        # ---------- Zuordnung ----------
        def auto_suggest(self):
            if not self.headers:
                messagebox.showinfo(tr("Automatisch erkennen"), tr("Bitte zuerst eine Datei wählen."))
                return
            sug = suggest_mapping(self.headers)
            for key in MAP_KEYS:
                if key != "filter_col":
                    self.map_vars[key].set(sug.get(key, ""))
            self.set_status(tr('{0} Spalten erkannt – bitte prüfen.').format(len(sug)), True)

        def clear_mapping(self):
            for key in MAP_KEYS:
                self.map_vars[key].set("")
            self.v_ref.set("")
            self.filter_values = set()

        def _on_format(self):
            self._vl_key = None
            self.refresh()
            view = self.set_vars["out_format"].get() == "view"
            self.btn_run.configure(text=tr("Matrix speichern…") if view else tr("Matrix erzeugen"))
            if view:
                self.v_gr_mode.set(PV_MODES["bands"])
            elif self.v_gr_mode.get() == PV_MODES["bands"]:
                self.v_gr_mode.set(PV_MODES["auto"])
            self._on_tab_changed()

        def _tug_state(self):
            hme = self.set_vars["out_format"].get() == "hme"
            for k in "tgu":
                self.tug_picks[k].set_enabled(self.v_tug_on[k].get() and not hme)

        def _apply_format_state(self):
            """Oberfläche an die Ausgabe anpassen: Felder, die der HME nicht verarbeitet, ausgrauen; die Darstellung von
            HMA View (Reiter 'Spalten' und 'Voransicht') nur dafür zeigen."""
            view = self.set_vars["out_format"].get() == "view"
            if view != bool(self.fr_view.winfo_manager()):
                if view:
                    self.fr_view.pack(fill="x", padx=6, pady=4, after=self.fr_group)
                    self.fr_viewbar.pack(side="left", before=self.lbl_graph)
                else:
                    self.fr_view.pack_forget()
                    self.fr_viewbar.pack_forget()
            self.cb_mode.configure(values=[v for k, v in PV_MODES.items() if view or k != "bands"])
            hme = self.set_vars["out_format"].get() == "hme"
            fg = getattr(self, "_lbl_fg", None) or ttk.Style().lookup("TLabel", "foreground") or "black"
            self._lbl_fg = fg
            self.cbs["contemp"].configure(state="disabled" if hme else "normal")
            self.rowlbls["contemp"].configure(foreground=C_MUTED if hme else fg)
            if hme:
                self.stats["contemp"].configure(text=tr("im HME nicht verwendet"), foreground=C_MUTED)
                self.exlbls["contemp"].configure(text="")
            targets = {"kategorie": "Node-Type (Layer, Deposit, Fill, Structure, Interface)", "group_outer": "Phase",
                       "group_inner": "Object", "above": "Relation", "below": "Relation"}
            for key, (lbl, orig) in self.tlbls.items():
                lbl.configure(text="→ " + (targets.get(key, orig) if hme else orig))
            self.fr_kat.configure(text=tr("Kategorie: jedem Wert einen HME-Node-Typ zuordnen") if hme else
                                  tr("Kategorie: welche Werte sind ein Interface (SURFACE)?"))
            self.fr_tug.configure(text=tr("T, G und U einfügen – im HME nicht verwendet") if hme else
                                  tr("Optional: T, G und U einfügen (Top surface, Interface to Geology, Unexcavated)"))

            def walk(w):
                for ch in w.winfo_children():
                    if isinstance(ch, ttk.Checkbutton):
                        ch.state(["disabled"] if hme else ["!disabled"])
                    elif isinstance(ch, ttk.Frame) and not isinstance(ch, MultiPick):
                        walk(ch)
            walk(self.fr_tug)
            self._tug_state()
            self.cb_undated.state(["!disabled"] if hme else ["disabled"])

        def _all_ids(self):
            idxs = [self.headers.index(self.map_vars[k].get()) for k in ID_KEYS
                    if self.map_vars[k].get() in self.headers]
            fc = self.map_vars["filter_col"].get()
            fi = self.headers.index(fc) if fc in self.headers else None
            try:
                pre = re.compile(self.set_vars["id_prefix_regex"].get()) if self.set_vars["id_prefix_regex"].get() else None
            except re.error:
                pre = None
            seen, out = set(), []
            for _, r in self.rows:
                rid = "_".join(p for p in ((r[i] if i < len(r) else "").strip() for i in idxs) if p)
                if self.filter_values and fc:  # Zeilenfilter berücksichtigen
                    if fc == PREFIX_COL:
                        mm = pre.match(rid) if pre else None
                        val = mm.group(0).rstrip("_") if mm else ""
                    else:
                        val = (r[fi] if fi is not None and fi < len(r) else "").strip()
                    if val not in self.filter_values:
                        continue
                if rid and rid not in seen:
                    seen.add(rid)
                    out.append(rid)
            return out

        def rebuild_tug(self):
            ids = self._all_ids() if (self.headers and self.rows) else []
            for k in "tgu":
                self.tug_picks[k].sel = self.tug_sel[k]
                self.tug_picks[k].set_items(ids)
            self._tug_state()

        def on_filter_col(self):
            d = self.v_filter_disp.get()
            new = "" if d in ("", NO_FILTER) else PREFIX_COL if d == PREFIX_LABEL else d
            if new != self.map_vars["filter_col"].get():
                self.filter_values = set()
                self.map_vars["filter_col"].set(new)

        def refresh(self):
            hs = set(self.headers)
            for k in MAP_KEYS:
                if self.map_vars[k].get() == NONE_LABEL:
                    self.map_vars[k].set("")
            if self.v_ref.get() in (NONE_LABEL, REF_DEFAULT):
                self.v_ref.set("")
            fc = self.map_vars["filter_col"].get()
            self.v_filter_disp.set(NO_FILTER if not fc else PREFIX_LABEL if fc == PREFIX_COL else fc)
            # ID-Teile: Teil n+1 nur wählbar, wenn Teil n gewählt
            prev = True
            for key in ID_KEYS:
                if not prev and self.map_vars[key].get():
                    self.map_vars[key].set("")
                self.cbs[key].configure(state="normal" if prev else "disabled")
                prev = bool(self.map_vars[key].get())
            # doppelt vergebene Spalten
            dup = set()
            for group in DISTINCT_GROUPS:
                cnt = Counter(self.map_vars[k].get() for k in group if self.map_vars[k].get())
                dup |= {k for k in group if cnt.get(self.map_vars[k].get(), 0) > 1}
            for key, stat in self.stats.items():
                cur = self.map_vars[key].get()
                required = key == "above"
                if key in dup:
                    stat.configure(text=tr("✗ Spalte doppelt vergeben"), foreground=C_BAD)
                elif not cur:
                    stat.configure(text=tr("● erforderlich") if required else "optional",
                                   foreground=C_BAD if required else C_MUTED)
                elif not self.headers:
                    stat.configure(text=tr("(keine Datei geladen)"), foreground=C_MUTED)
                elif cur in hs:
                    stat.configure(text=tr("✓ gefunden"), foreground=C_OK)
                else:
                    stat.configure(text=tr("✗ nicht in dieser Tabelle"), foreground=C_BAD)
            self.ent_suffix.configure(state="normal" if self.v_suffix_on.get() else "disabled")
            cache_key = (id(self.rows), len(self.rows), tuple(self.headers))
            if getattr(self, "_ex_key", None) != cache_key:
                self._ex_key, self._ex_cache = cache_key, {}
            for key, lab in self.exlbls.items():
                cur = self.map_vars[key].get()
                if cur not in hs or key in dup:
                    lab.configure(text="")
                    continue
                if cur not in self._ex_cache:
                    self._ex_cache[cur] = example_values(self.headers, self.rows, cur, 40, EX_LEAD, EX_ETC)
                lab.configure(text=self._ex_cache[cur])
            ex, color = "", C_MUTED
            if any(k in dup for k in ID_KEYS):
                ex, color = tr("✗ Dieselbe Spalte ist mehrfach als ID-Teil gewählt."), C_BAD
            elif self.rows and self.map_vars["id1"].get() in hs:
                parts = []
                for key in ID_KEYS:
                    c = self.map_vars[key].get()
                    if c in hs:
                        i = self.headers.index(c)
                        v = (self.rows[0][1][i] if i < len(self.rows[0][1]) else "").strip()
                        if v:
                            parts.append(v)
                ex = tr("Beispiel (erste Zeile): ") + "_".join(parts)
            elif not self.map_vars["id1"].get():
                ex = tr("Mindestens Teil 1 wählen; danach wird Teil 2 freigeschaltet usw.")
            self.lbl_idex.configure(text=ex, foreground=color)
            # Hinweis auf den häufigen Fehler "mehrere Projekte in einer Tabelle"
            warn = ""
            if self.rows and self.map_vars["id1"].get() in hs and not (fc and self.filter_values):
                try:
                    pc = distinct_values(self.headers, self.rows, PREFIX_COL,
                                         normalize_schema(self.gather_schema()))
                    pc = {k: v for k, v in pc.items() if k}
                except Exception:
                    pc = {}
                if len(pc) > 1:
                    warn = (tr("⚠ Die Tabelle enthält {0} Projekte (ID-Präfixe). Bitte im Tab 'Werte' einen Zeilenfilter auf EIN "
                               'Projekt setzen.').format(len(pc)))
            self.lbl_multi.configure(text=warn)
            self.refresh_schema_list()
            self.refresh_preview()
            key = (self.map_vars["kategorie"].get(), self.map_vars["group_outer"].get(), self.map_vars["group_inner"].get(),
                   fc,
                   tuple(self.map_vars[k].get() for k in ID_KEYS), self.set_vars["id_prefix_regex"].get(),
                   tuple(self.headers), len(self.rows), self.set_vars["out_format"].get())
            self._apply_format_state()
            if key != self._vl_key:
                self._vl_key = key
                self.rebuild_value_lists()

        def _value_list(self, frame, col, colname, selected, empty_text, label_checked, render=None):
            for w in frame.winfo_children():
                w.destroy()
            if not col:
                ttk.Label(frame, text=empty_text, foreground=C_MUTED).pack(anchor="w", padx=8, pady=6)
                return
            counts = distinct_values(self.headers, self.rows, col, normalize_schema(self.gather_schema())) \
                if self.headers else Counter()
            vals = sorted({v for v in counts if v} | selected, key=lambda s: (-counts.get(s, 0), s))
            if self.headers and self.rows and not vals:
                ttk.Label(frame, text=tr("Spalte '{0}': Es befinden sich keine Werte in dieser Spalte.").format(colname),
                          foreground=C_MUTED).pack(anchor="w", padx=8, pady=6)
                return
            if len(vals) > 200:
                ttk.Label(frame, text=tr("Die Spalte '{0}' hat {1} verschiedene Werte – dafür ungeeignet.").format(colname, len(vals)), foreground=C_MUTED).pack(anchor="w", padx=8, pady=6)
                return
            ttk.Label(frame, text=tr("Spalte '{0}' – {1}").format(colname, label_checked), foreground=C_MUTED).pack(
                anchor="w", padx=8, pady=(4, 2))
            if render:
                render(frame, vals, counts)
                if not counts:
                    ttk.Label(frame, text=tr("Noch keine Tabelle geladen – gespeicherte Werte werden angezeigt."),
                              foreground=C_MUTED).pack(anchor="w", padx=8, pady=4)
                return
            for v in vals:
                var = tk.BooleanVar(value=v in selected)

                def toggle(v=v, var=var):
                    (selected.add if var.get() else selected.discard)(v)
                    self.after_idle(self.rebuild_tug)

                n = counts.get(v)
                text = tr('{0}   ({1} Zeilen)').format(v, n) if n else tr('{0}   (nicht in dieser Tabelle)').format(v)
                ttk.Checkbutton(frame, text=text, variable=var, command=toggle).pack(anchor="w", padx=12)
            if not counts:
                ttk.Label(frame, text=tr("Noch keine Tabelle geladen – gespeicherte Werte werden angezeigt."),
                          foreground=C_MUTED).pack(anchor="w", padx=8, pady=4)

        def _render_types(self, frame, vals, counts):
            """HME: pro Kategorie-Wert eine Auswahl des Node-Typs (Layer, Deposit, Fill, Structure, Interface)."""
            labels = {"deposit": tr("Deposit (Standard)"), "interface": "Interface", "fill": "Fill",
                      "structure": "Structure", "layer": "Layer"}
            rev = {v: k for k, v in labels.items()}
            grid = ttk.Frame(frame)
            grid.pack(anchor="w", padx=12, pady=(0, 4))
            for i, v in enumerate(vals):
                n = counts.get(v)
                ttk.Label(grid, text=tr('{0}   ({1} Zeilen)').format(v, n) if n else tr('{0}   (nicht in dieser Tabelle)').format(v)).grid(
                    row=i, column=0, sticky="w", padx=(0, 16), pady=1)
                cur = "interface" if v in self.kat_interface else self.hme_types.get(v, "deposit")
                var = tk.StringVar(value=labels[cur])
                cb = ttk.Combobox(grid, textvariable=var, values=list(labels.values()), state="readonly", width=18)
                cb.grid(row=i, column=1, sticky="w", pady=1)

                def picked(_e=None, v=v, var=var):
                    t = rev.get(var.get(), "deposit")
                    self.kat_interface.discard(v)
                    self.hme_types.pop(v, None)
                    if t == "interface":
                        self.kat_interface.add(v)
                    elif t != "deposit":
                        self.hme_types[v] = t
                    self.after_idle(self.rebuild_tug)
                cb.bind("<<ComboboxSelected>>", picked)

        def rebuild_value_lists(self):
            kc, oc, fc = (self.map_vars[k].get() for k in ("kategorie", "group_outer", "filter_col"))
            if self.set_vars["out_format"].get() == "hme":
                self._value_list(self.fr_kat, kc, kc, set(self.kat_interface) | set(self.hme_types),
                                 tr("Bitte im Tab 'Spalten' eine Kategorie-Spalte wählen. Ohne Auswahl sind alle "
                                 "Units Deposit."),
                                 tr("jedem Wert einen HME-Node-Typ zuordnen (nicht zugeordnet = Deposit)"),
                                 render=self._render_types)
            else:
                self._value_list(self.fr_kat, kc, kc, self.kat_interface,
                                 tr("Bitte im Tab 'Spalten' eine Kategorie-Spalte wählen. Ohne Auswahl sind alle SEs "
                                 "DEPOSIT."), tr("angehakt = Interface (SURFACE), sonst Deposit"))
            self._value_list(self.fr_outer, oc, oc, self.outer_ignore,
                             tr("Bitte im Tab 'Spalten' eine übergeordnete Gruppe wählen."),
                             tr("angehakt = ignorieren (z. B. 'unklar'), die SE landet dann in keiner Gruppe"))
            ic = self.map_vars["group_inner"].get()
            self._value_list(self.fr_inner, ic, ic, self.inner_ignore,
                             tr("Bitte im Tab 'Spalten' eine untergeordnete Gruppe wählen."),
                             tr("angehakt = ignorieren, die SE landet dann in keiner untergeordneten Gruppe"))
            self.rebuild_tug()
            self._value_list(self.fr_filter, fc, tr("Projekt-Präfix der ID") if fc == PREFIX_COL else fc,
                             self.filter_values, tr("Kein Filter gewählt – alle Zeilen werden verwendet."),
                             tr("angehakt = diese Zeilen verwenden"))

        def refresh_preview(self):
            self.tree.delete(*self.tree.get_children())
            cols = []
            for key in [k for k in MAP_KEYS if self.set_vars["out_format"].get() == "view" or k not in VIEW_KEYS] + ["ref"]:
                c = self.v_ref.get() if key == "ref" else self.map_vars[key].get()
                if c and c in self.headers and c not in cols:
                    cols.append(c)
            self.tree.configure(columns=cols)
            for c in cols:
                self.tree.heading(c, text=c)
                self.tree.column(c, width=150, stretch=False)
            idxs = [self.headers.index(c) for c in cols]
            for _, r in self.rows[:60]:
                self.tree.insert("", "end", values=[(r[i] if i < len(r) else "")[:70] for i in idxs])

        # ---------- Protokoll ----------
        def set_status(self, text, ok=True):
            self.status.configure(text=text, foreground=C_OK if ok else C_BAD)

        def log_line(self, line):
            self.txt.configure(state="normal")
            tag = None
            if re.fullmatch(r"[A-Z][A-Z_]{4,}", line):
                tag = "code"
            elif line.startswith("=") or re.match(r"^\d\. ", line):
                tag = "head"
            elif line.strip() == tr("keine Fehler"):
                tag = "ok"
            elif line.startswith(tr("FEHLER")) or line.startswith(tr("Es wurde KEINE")):
                tag = "err"
            if tag:
                self.txt.insert("end", line + "\n", tag)
            else:
                self.txt.insert("end", line + "\n")
            self.txt.configure(state="disabled")

        def log_text(self, text):
            for line in text.splitlines():
                self.log_line(line)
            self.txt.see("end")

        def clear_log(self):
            self.txt.configure(state="normal")
            self.txt.delete("1.0", "end")
            self.txt.configure(state="disabled")
            self._report = ""

        def save_report(self):
            if not self._report:
                messagebox.showinfo(tr("Protokoll"), tr("Noch kein Protokoll vorhanden."))
                return
            f = filedialog.asksaveasfilename(title=tr("Protokoll speichern"), defaultextension=".txt",
                                             initialfile=tr('Protokoll_{0}.txt').format(self.files[0].stem if self.files else 'HMA'),
                                             filetypes=[(tr("Textdatei"), "*.txt")])
            if f:
                Path(f).write_text(self._report, encoding="utf-8")

        def copy_report(self):
            if self._report:
                self.clipboard_clear()
                self.clipboard_append(self._report)
                self.set_status(tr("Protokoll in die Zwischenablage kopiert."), True)

        # ---------- Öffnen ----------
        def _open(self, path):
            try:
                if sys.platform.startswith("win"):
                    os.startfile(str(path))  # noqa
                else:
                    import subprocess
                    subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(path)])
            except Exception as e:
                messagebox.showerror(tr("Öffnen"), str(e))

        def open_file(self):
            if self._last_hmcx:
                self._open(self._last_hmcx)

        def open_dir(self):
            if self._last_hmcx:
                self._open(Path(self._last_hmcx).parent)

        # ---------- Ausführen ----------
        def reopen_in_hmc(self, state, target):
            try:
                os.startfile(str(target))
                self.log_line(tr("HMC: Datei wird neu geöffnet …"))
                self._hmc_poll(target.name, state, 0)
            except Exception as e:
                self.log_line(tr('HMC: Neu öffnen nicht möglich ({0}). Bitte die Datei selbst öffnen.').format(e))

        def _hmc_poll(self, name, state, n):
            hwnd = hmc_find_window(name)
            if hwnd:
                hmc_set_state(hwnd, state)
                if n >= 0:  # nach kurzer Pause noch einmal, falls HMC beim Laden die Position ändert
                    self.after(1500, lambda: (hmc_set_state(hmc_find_window(name) or hwnd, state)))
                return
            if n < 80:
                self.after(500, lambda: self._hmc_poll(name, state, n + 1))

        def run(self):
            if self._busy or getattr(self, "_gr_busy", False):
                return
            if self.set_vars["out_format"].get() == "view":
                self.save_view()
                return
            dbmode = self.v_source.get() == "db"
            table = None
            if dbmode:
                prov = self._prov_key()
                miss = db_ready(normalize_schema(self.gather_schema())["db"], self.v_secret[prov].get())
                if miss:
                    messagebox.showwarning(tr("Matrix erzeugen"), tr("Bitte im Tab 'Datenbank' ausfüllen: ") + ", ".join(miss) + ".")
                    self.nb.select(self.tab_db)
                    return
                self.lbl_dbstatus.configure(text=tr("Rufe Daten ab …"))
                self.update_idletasks()
                try:
                    table = self._db_table()
                except HMAError as e:
                    self.lbl_dbstatus.configure(text=tr("Fehler"))
                    self.nb.select(self.tab_db)
                    messagebox.showerror(tr("Datenbank"), str(e))
                    return
                except Exception:
                    self.lbl_dbstatus.configure(text=tr("Fehler"))
                    messagebox.showerror(tr("Datenbank"), traceback.format_exc())
                    return
                self._set_table(table)
                self.lbl_dbstatus.configure(text=tr('OK – {0} Datensätze').format(len(table[1])))
            else:
                if not self.files:
                    messagebox.showwarning(tr("Matrix erzeugen"), tr("Bitte zuerst eine Tabelle wählen."))
                    return
                if not all(Path(f).exists() for f in self.files):
                    messagebox.showwarning(tr("Matrix erzeugen"), tr("Die gewählte Tabelle existiert nicht mehr am "
                                           "gemerkten Ort.\nBitte die Tabelle neu wählen."))
                    return
                self.reload_table(first_load=False)  # Tabelle neu einlesen (z. B. nach neuem Datenbank-Export)
            schema = normalize_schema(self.gather_schema())
            req, opt = check_schema(schema, self.headers) if self.headers else ([tr("Keine Daten geladen")], [])
            if req or opt:
                messagebox.showwarning(tr("Zuordnung prüfen"), "\n".join(req + opt))
                return
            self.persist_last()
            self._busy = True
            self.btn_run.configure(state="disabled")
            self.nb.select(self.tab_log)
            self.clear_log()
            done, failed, report_all = [], [], []
            out_dir = Path(self.v_out.get().strip()) if self.v_out.get().strip() else None
            fmt = self.set_vars["out_format"].get()
            ext = ".json" if fmt == "hme" else ".hmcx"
            if dbmode:
                name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", self.db_vars["out_name"].get().strip()) or tr("Datenbank_Export")
                if out_dir is None:
                    docs = Path.home() / "Documents"
                    out_dir = docs if docs.is_dir() else Path.home()
                jobs = [(Path(name + ".csv"), out_dir / (name + ext))]
            else:
                jobs = [(f, (out_dir or f.parent) / (output_stem(f, self.v_sheet.get(), len(self.sheets)) + ext))
                        for f in self.files]
            for f, target in jobs:
                hmc_hwnd = hmc_state = None
                hmc_closed = False
                if target.exists() and os.name == "nt" and fmt == "hmc":
                    hmc_hwnd = hmc_find_window(target.name)
                if target.exists():
                    skip_q = dbmode and self.v_overwrite.get()
                    if hmc_hwnd and not skip_q:
                        ans = messagebox.askyesnocancel(
                            tr("Datei existiert bereits"),
                            tr('{0} existiert bereits in\n'
                               '{1}\n'
                               'und ist gerade in Harris Matrix Composer geöffnet.\n'
                               '\n'
                               'Ja = überschreiben; HMC-Fenster wird OHNE Speichern geschlossen und die neue Datei an derselben '
                               'Stelle wieder geöffnet\n'
                               'Nein = unter neuem Namen speichern\n'
                               'Abbrechen = diese Datei überspringen').format(target.name, target.parent))
                    elif not skip_q:
                        ans = messagebox.askyesnocancel(
                            tr("Datei existiert bereits"),
                            tr('{0} existiert bereits in\n'
                               '{1}\n'
                               '\n'
                               'Ja = überschreiben\n'
                               'Nein = unter neuem Namen speichern\n'
                               'Abbrechen = diese Datei überspringen').format(target.name, target.parent))
                    else:
                        ans = True
                    if ans is None:
                        continue
                    if ans is False:
                        hmc_hwnd = None
                        n = 2
                        while (target.parent / f"{f.stem}_{n}{ext}").exists():
                            n += 1
                        target = target.parent / f"{f.stem}_{n}{ext}"
                    elif hmc_hwnd:
                        hmc_state = hmc_get_state(hmc_hwnd)
                        self.log_line(tr("HMC wird geschlossen (ohne Speichern) …"))
                        self.update_idletasks()
                        if hmc_close(hmc_hwnd):
                            hmc_closed = True
                        else:
                            self.log_line(tr("HMC konnte nicht automatisch geschlossen werden. Die Datei wird trotzdem "
                                          "erzeugt; bitte in HMC danach schließen und neu öffnen."))
                self.log_line(tr("Verarbeite: ") + (tr('Datenbank ({0})').format(self.v_provider.get()) if dbmode else f.name))
                try:
                    res = convert(f, schema, target, sheet=self.v_sheet.get(), log=self.log_line, table=table, out_format=fmt)
                    done.append(res)
                    report_all.append(res["report"])
                    self.log_text(res["report"])
                    self.log_line(tr('→ gespeichert: {0}').format(res['hmcx']))
                    self.log_line("")
                except HMAError as e:
                    failed.append(f.name)
                    self.log_line(tr("FEHLER bei ") + f.name)
                    self.log_text(str(e))
                    report_all.append(tr('FEHLER bei {0}\n{1}').format(f.name, e))
                except Exception:
                    failed.append(f.name)
                    tb = traceback.format_exc()
                    self.log_line(tr("FEHLER (unerwartet):"))
                    self.log_text(tb)
                    report_all.append(tb)
                if hmc_closed and target.exists():
                    self.reopen_in_hmc(state=hmc_state, target=target)
            self._report = "\n".join(report_all)
            self._busy = False
            self.btn_run.configure(state="normal")
            if done:
                self._last_hmcx = done[-1]["hmcx"]
                self.btn_open_file.configure(state="normal")
                self.btn_open_dir.configure(state="normal")
            total_w = sum(r["warnings"] + r["conflicts"] for r in done)
            if failed:
                self.set_status(tr('Keine Datei erzeugt für: {0} – Details im Protokoll').format(', '.join(failed)), False)
                messagebox.showerror(tr("Matrix erzeugen"), tr("Es wurde keine Datei erzeugt, weil die Daten logische "
                                                        "Fehler enthalten.\n\nDetails und Lösungsvorschläge stehen "
                                                        "im Tab 'Protokoll'."))
            elif done:
                self.set_status(tr('✓ {0} von {1} Datei(en) verarbeitet').format(len(done), len(jobs))
                                + (tr(' – {0} Warnung(en), siehe Protokoll').format(total_w) if total_w else tr(" – keine Warnungen")),
                                True)

    App().mainloop()


# ---------------------------------------------------------------------------
# Kommandozeile
# ---------------------------------------------------------------------------
def run_cli(argv):
    import argparse
    ap = argparse.ArgumentParser(description=f"{APP_NAME} v{APP_VERSION}")
    ap.add_argument("--cli", action="store_true")
    ap.add_argument("--lang", choices=list(LANGS), default=None,
                    help=tr("Sprache der Meldungen (sonst: Umgebungsvariable HMA_LANG, Konfiguration, Systemsprache)"))
    ap.add_argument("--config", default=None)
    ap.add_argument("--schema", help=tr("Name eines gespeicherten Mapping-Schemas (sonst: zuletzt verwendeter Stand)"))
    ap.add_argument("--sheet", default="")
    ap.add_argument("--out", default=None, help=tr("Speicherordner für die Ausgabedatei"))
    ap.add_argument("--format", choices=["hmc", "hme", "pdf", "png", "svg"], default=None,
                    help=tr("Ausgabe: hmc = Harris Matrix Composer (.hmcx), hme = Harris Matrix Editor (.json); "
                            "pdf, png, svg = HMA View"))
    ap.add_argument("files", nargs="+")
    a = ap.parse_args(argv)
    store = ConfigStore(a.config or pick_config_path())
    if a.schema:
        if a.schema not in store.data["schemas"]:
            print(tr("Schema nicht gefunden. Vorhanden:"), ", ".join(sorted(store.data["schemas"])))
            return 2
        schema = store.data["schemas"][a.schema]
    else:
        schema = normalize_schema(store.data.get("last", {}))
    schema = normalize_schema(schema)
    view = a.format if a.format in ("pdf", "png", "svg") else "pdf" if not a.format and schema["settings"]["out_format"] == "view" else ""
    if a.format:
        schema["settings"]["out_format"] = "view" if view else a.format
    ext = "." + view if view else ".json" if schema["settings"]["out_format"] == "hme" else ".hmcx"
    rc = 0
    for f in a.files:
        print(tr('Verarbeite: {0}').format(f))
        try:
            n_sheets = len(sheet_names(Path(f))) if Path(f).suffix.lower() in SHEET_EXT else 0
        except Exception:
            n_sheets = 0
        out = (Path(a.out) if a.out else Path(f).parent) / (output_stem(f, a.sheet, n_sheets) + ext)
        try:
            if view:
                res = convert(f, schema, sheet=a.sheet, model_only=True, log=lambda *x, **k: None)
                print(tr('→ gespeichert: {0}').format(hv_save(hv_scene(res["model"], schema), out, schema["settings"]["view_page"])))
                continue
            res = convert(f, schema, out, sheet=a.sheet)
            print(res["report"])
        except HMAError as e:
            print(tr("FEHLER:"), e)
            rc = 1
    return rc


if __name__ == "__main__":
    if sys.argv[1:2] == ["--layout"] and len(sys.argv) == 4:   # Rechenprozess für HMA View, siehe hv_layout_process()
        sys.exit(hv_worker(sys.argv[2], sys.argv[3]))
    if "--cli" in sys.argv:
        sys.exit(run_cli(sys.argv[1:]))
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("HMA.Adapter.1")
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    try:
        run_gui()
    except ImportError as e:
        print(tr("Die Oberfläche benötigt tkinter (gehört zur Standard-Python-Installation von python.org)."), e)
        print(tr("Alternativ: python {0} --cli --help").format(Path(__file__).name))
        sys.exit(1)
