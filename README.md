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

## Neu erzeugen
```bash
pip install openpyxl
python scripts/build_planer.py
```
Die Formeln berechnen sich beim Öffnen in Excel.

## Einschränkungen
- Nur allgemein bildende Gymnasien; die Sonderregeln für Gemeinschaftsschulen und Berufliche Gymnasien sind nicht abgebildet.
- Sport als mündliches Prüfungsfach regelt der Leitfaden nicht eindeutig, deshalb gibt es dafür nur eine ⚠-Warnung.
- Planungshilfe ohne Gewähr – rechtlich verbindlich ist nur die Abiturverordnung (AGVO). Im Zweifel: Oberstufenberatung.
