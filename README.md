# Book Typesetter

**Skill von M PIETROWSKI**

Konvertiert Markdown-Kapitel in eine professionelle, druckfertige DOCX-Datei nach Amazon KDP-Standards. Kein Pandoc nötig — reines Python.

## Was es tut

Aus einem Ordner mit Markdown-Dateien wird ein komplettes Buch:

- **Schmutztitel** (Seite 1) — nur Buchtitel
- **Haupttitel** (Seite 3) — Autor, Titel, Untertitel
- **Impressum** (Seite 4) — Copyright, ISBN, Verlag
- **Widmung** (Seite 5) — zentriert, kursiv
- **Inhaltsverzeichnis** — Word-TOC-Feld (in Word aktualisierbar)
- **Kapitel** — jedes mit eigener Kopfzeile und Seitenzahlen

## Features

| Feature | Status |
|---------|--------|
| KDP 6x9 Zoll Format | ja |
| Bundsteg (Innenrand) | 2,5 cm |
| Blocksatz | ja |
| Kapitel-Kopfzeilen | ja (pro Kapitel unterschiedlich) |
| Seitenzahlen | ja (ab erstem Kapitel) |
| Titelei ohne Paginierung | ja |
| keepNext (keine verwaisten Ueberschriften) | ja |
| widowControl (keine Hurenkinder) | ja |
| Fussnoten (hochgestellt + Anmerkungsblock) | ja |
| Literaturverzeichnisse (haengender Einzug) | ja |
| Inline bold und italic | ja |
| Konfigurierbar per JSON | ja |

## Installation

```bash
pip install python-docx
```

## Nutzung

### Einfach (mit Defaults)

```bash
python book_typesetter.py --input-dir ./kapitel --output ./MeinBuch.docx
```

### Mit Konfiguration

```bash
python book_typesetter.py --input-dir ./kapitel --output ./MeinBuch.docx --config book.json
```

### Input-Format

Ein Verzeichnis mit nummerierten Markdown-Dateien:

```
kapitel/
  01_Vorwort.md
  02_Erstes_Kapitel.md
  03_Zweites_Kapitel.md
```

Jede Datei beginnt mit `# Kapiteltitel` und nutzt `[^1]`-Fussnoten.

### Konfiguration (book.json)

```json
{
  "title": "Mein Buchtitel",
  "subtitle": "Ein Untertitel",
  "author": "Max Mustermann",
  "year": "2026",
  "isbn": "978-3-XXXXX-XXX-X",
  "publisher": "Independently published (Amazon KDP)",
  "disclaimer": "Haftungsausschluss hier.",
  "widmung": ["Fuer alle,", "die den Mut haben."],
  "font": "Georgia",
  "body_size_pt": 11
}
```

## Als Claude Code Skill

Kopiere `SKILL.md` und `book_typesetter.py` in `.claude/skills/book-typesetter/`.

## Lizenz

MIT License

## Autor

**M PIETROWSKI** — Entstanden aus der Praxis, fuer die Praxis.
