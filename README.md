# Verhinderungspflege Desktop

Diese Windows-App wurde aus deiner Excel-Struktur abgeleitet und ist so vorbereitet, dass die Daten direkt bearbeitet werden koennen.

## Funktionen

- Import einer bestehenden `.xlsm`-Datei
- Bearbeiten der Stammdaten
- Bearbeiten von Ersatzpflegepersonen und Pflegepersonen
- Bearbeiten der Monatseintraege
- Automatische Jahresuebersicht
- Geschütztes Speichern als `.vhp` (Windows-Benutzerkonto)
- Export der Jahresuebersicht als `.csv`
- Drucken der Monatsansicht
- Drucken der Jahresansicht
- DSGVO-Basisfunktionen: geschuetzter Datenordner, Kundenexport, Kundenloeschung
- DSGVO-Schritt 2: PIN-Schutz, automatische App-Sperre und Loeschfristen pro Kunde

## Starten

Per Doppelklick auf `dist\VerhinderungspflegeDesktop\VerhinderungspflegeDesktop.exe`

Oder im Terminal:

```powershell
py app.py
```

## EXE bauen

```powershell
py -m pip install pyinstaller
build_exe.bat
```

Danach liegt die Datei in `dist\VerhinderungspflegeDesktop\VerhinderungspflegeDesktop.exe`.

## Lokales Signieren ohne Kauf

Fuer die kostenlose lokale Signatur stehen diese Dateien bereit:

- `setup_local_signing.ps1`
- `sign_release.ps1`
- `sign_release.bat`

Der Ablauf:

```powershell
sign_release.bat
```

Dabei wird ein lokales selbstsigniertes Zertifikat fuer `Christian Payns`
angelegt, im aktuellen Windows-Benutzer vertraut und anschliessend fuer `.exe`
und `Setup.exe` verwendet.

Wichtig:
- Diese kostenlose Variante ist vor allem fuer den eigenen Rechner geeignet.
- Auf fremden Rechnern bleibt ohne oeffentlich vertrauenswuerdige Signatur oft
  weiterhin eine Warnung moeglich.

## Installer bauen

1. Inno Setup installieren
2. `installer.iss` mit Inno Setup oeffnen
3. Build starten

Danach liegt das Setup in `installer_output\VerhinderungspflegeDesktopSetup.exe`.

Das Setup zeigt beim Installieren einen Lizenztext an, der bestaetigt werden
muss. Herausgeber im Installer ist `Christian Payns`.
Das Setup bringt ausserdem das lokale Test-Zertifikat mit und importiert es
waehrend der Installation automatisch fuer den aktuellen Windows-Benutzer.

## GitHub

Fuer eine Veroeffentlichung auf GitHub sollten keine Kundendaten oder Build-
Artefakte mit hochgeladen werden. Die Datei `.gitignore` ist bereits so
vorbereitet, dass lokale Projektdateien und Build-Ausgaben nicht in das
Repository gelangen.

Fuer kuenftige Versionen liegt eine feste Vorlage unter `RELEASE_TEMPLATE.md`.
Darauf koennen wir den GitHub-Release-Text, interne Freigabenotizen und die
Pruefliste fuer EXE und Setup aufbauen.

Die in der App eingebaute Updatepruefung verwendet GitHub Releases. Damit sie
auf anderen PCs ohne GitHub-Login funktioniert, muss das Release-Repository
oeffentlich erreichbar sein.

## Test auf einem anderen PC

Fuer einen Test auf einem anderen PC reicht jetzt in der Regel diese eine Datei:

- `installer_output\\VerhinderungspflegeDesktopSetup.exe`

Beim ersten Start der Setup-Datei kann Windows trotzdem noch eine Warnung
anzeigen. Das ist bei der kostenlosen lokalen Test-Signatur normal, weil das
Zertifikat erst waehrend der Installation auf dem Test-PC eingerichtet wird.

Nach dem Start des Setups passiert automatisch:

- das Test-Zertifikat wird fuer den aktuellen Windows-Benutzer importiert
- die App wird installiert
- spaetere Starts auf diesem Benutzerkonto sind dadurch besser vorbereitet

## Hinweis

Die App importiert Daten aus Excel, arbeitet danach aber im eigenen Format weiter. Ein Rueckschreiben direkt in die Makro-Excel-Datei ist aktuell noch nicht eingebaut.

## Datenschutz

- Empfohlenes Projektformat: `.vhp`
- Speicherort fuer geschuetzte Dateien: `%LOCALAPPDATA%\\VerhinderungspflegeDesktop\\Daten`
- PDF-Ausgaben liegen unter `%LOCALAPPDATA%\\VerhinderungspflegeDesktop\\Ausgabe`
- Projektdateien werden nur noch als `.vhp` gespeichert und geladen
- Optionaler Startschutz und App-Sperre lassen sich im Menue `Datenschutz` konfigurieren
- Loeschfristen koennen pro Kunde in den Stammdaten oder im Menue `Datenschutz` hinterlegt werden
