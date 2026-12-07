# Kurswahl-Planer Abitur 2028 (Baden-Württemberg)

Excel-Arbeitsmappe, die bei der Wahl der **Leistungsfächer (LF)**, **mündlichen Prüfungsfächer** und **Basisfächer** in der gymnasialen Oberstufe hilft – nach den Regeln des *Leitfadens für die gymnasiale Oberstufe, Abitur 2028* (Kultusministerium BW, Kapitel 1: allgemein bildende Gymnasien).

## Inhalt

| Blatt | Zweck |
|---|---|
| **Wahlplaner** | Schritt für Schritt per Dropdown: 1. Leistungsfächer → 2. mündliche Prüfungsfächer → 3. Basisfächer. Ein Regelcheck zeigt ✓ / ✗ / ⚠ für 15 Regeln, rechts stehen die Belegung und die Kennzahlen. |
| **Kombinationen** | Alle 815 zulässigen LF-Kombinationen mit Pflicht-Mündlichen, filterbar. |
| **Fächer** | Stammdaten. In Spalte G einstellen, was die eigene Schule anbietet. |
| **Regeln** | Die Wahlregeln kurz zusammengefasst, mit Seitenzahlen im Leitfaden. |

## Geprüfte Regeln (Auswahl)
- Mindestens 2 LF aus Deutsch, Mathe, Fremdsprache (ab Kl. 8) oder Naturwissenschaft
- Deutsch und Mathe sind Prüfungsfächer, alle 3 Aufgabenfelder sind abgedeckt
- Je 4 Kurse in einer Fremdsprache und einer Naturwissenschaft, dazu eine 2. FS oder 2. NW
- Mind. 30 Basiskurse, Ø mind. 32 Wochenstunden, höchstens 40 anrechnungspflichtige Kurse
- Sonderfälle: Wirtschaft als LF, Geographie/GK mündlich, besondere Lernleistung, Seminarkurs

Getestet mit den Wahlbeispielen aus dem Leitfaden (S. 19): Hanna, Leonie und Yusuf. Stunden und Kurszahlen stimmen überein.

## Website

Im Ordner `site/` liegt dieselbe Logik als Webseite (HTML, CSS, JavaScript, ohne Build-Schritt):
Prüfungsfächer mit Live-Anzeige der Aufgabenfelder, Basisfächer, Regelcheck, Belegung, alle Kombinationen
mit Suche und „Übernehmen“, „Meine Schule“ zum Abwählen nicht angebotener Fächer und ein teilbarer Link zur eigenen Wahl.
Die Listen passen sich an die bisherige Wahl an: Leistungsfächer und mündliche Prüfungen zeigen oben nur,
was noch zu einer gültigen Kombination führt (Pflichtfächer zuerst, Unmögliches ausgegraut mit Grund).
Religion/Ethik und Kunst/Musik sperren sich, wenn sie schon Prüfungsfach sind; bei Fremdsprachen und
Naturwissenschaften erscheinen nur Fächer, die noch fehlen (bis zu drei Felder). Ungültig gewordene Eingaben
werden automatisch entfernt und als Hinweis angezeigt. Die Auswahl wird lokal im Browser gespeichert.

Lokal testen: `cd site && python -m http.server`, dann http://localhost:8000 öffnen.

### Veröffentlichen mit GitHub Pages
Der Workflow `.github/workflows/pages.yml` veröffentlicht `site/` bei jedem Push auf den Branch `website`.
Einmalig einrichten:
1. *Settings → Pages → Build and deployment → Source:* **GitHub Actions**
2. *Settings → Environments → github-pages → Deployment branches:* den Branch `website` erlauben
   (standardmäßig darf nur der Standard-Branch veröffentlichen).
3. Unter *Actions* den Workflow „Website veröffentlichen“ neu starten.

Hinweis: Für private Repos braucht GitHub Pages ein bezahltes Konto (z. B. GitHub Pro).
Die Website selbst ist danach öffentlich erreichbar.

Die Fächerdaten in `site/data.js` entsprechen dem Blatt „Fächer“ – bei Änderungen beide Stellen anpassen.

## Excel neu erzeugen
```bash
pip install openpyxl
python scripts/build_planer.py
```
Die Formeln berechnen sich beim Öffnen in Excel.

## Einschränkungen
- Nur allgemein bildende Gymnasien; die Sonderregeln für Gemeinschaftsschulen und Berufliche Gymnasien sind nicht abgebildet.
- Sport als mündliches Prüfungsfach regelt der Leitfaden nicht eindeutig, deshalb gibt es dafür nur eine ⚠-Warnung.
- Planungshilfe ohne Gewähr – rechtlich verbindlich ist nur die Abiturverordnung (AGVO). Im Zweifel: Oberstufenberatung.
