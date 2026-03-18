---
name: book-typesetter
description: Professional book typesetting from Markdown to KDP-ready DOCX with post-processing polish. Creates front matter, chapter sections, headers, footnotes, justified text, widow/orphan control, and literature formatting. Includes --polish mode for print-optimized margins, line spacing, and comment cleanup. Skill by M PIETROWSKI.
author: M PIETROWSKI
version: 3.0
tags: [book, typesetting, kdp, amazon, publishing, docx, markdown, fachbuch, polish, print, taschenbuch]
trigger: Wenn der User sagt "erstelle jetzt aus dem Skript ein Taschenbuch", "Taschenbuchformat", "erstelle das Taschenbuchformat", "Buch erstellen", "KDP erstellen", "Markdown zu Buch", oder aehnliche Formulierungen rund um Buchformatierung/Taschenbuch.
---

# Book Typesetter

**Skill von M PIETROWSKI — v3.0**

Konvertiert Markdown-Kapitel in eine professionelle, druckfertige DOCX-Datei nach Amazon KDP-Standards. Enthält einen separaten **Polish-Modus** zur Druckoptimierung einer fertigen DOCX.

## Wann diesen Skill verwenden

Trigger-Phrasen:
- "Erstelle jetzt aus dem Skript ein Taschenbuch"
- "Erstelle das Taschenbuchformat"
- "Buch erstellen" / "KDP erstellen"
- "Markdown zu Buch" / "Buch formatieren"
- "Polish die DOCX" / "Druckoptimierung"

## Workflow

### Schritt 1: Buch aus Markdown bauen

```bash
python ~/.claude/skills/book-typesetter/book_typesetter.py \
  --input-dir <kapitel-verzeichnis> \
  --output <ausgabe.docx> \
  --config <config.json>
```

### Schritt 2: Druckoptimierung (Polish)

```bash
python ~/.claude/skills/book-typesetter/book_typesetter.py \
  --polish <ausgabe.docx>
```

### Voraussetzungen

- `config.json` im Projektordner mit Titel, Autor, ISBN, Widmung etc.
- Kapitel als nummerierte Markdown-Dateien (z.B. `01_Vorwort.md`, `02_Kapitel.md`)
- Markdown mit `[^1]`-Fussnoten-Syntax
- H1 fuer Kapiteltitel, H2/H3 fuer Unterabschnitte

## Features

### Titelei (Front Matter)
- **Schmutztitel** (Seite 1, Recto): Nur Buchtitel
- **Haupttitel** (Seite 3, Recto): Autor, Titel, Untertitel, Zielgruppe
- **Impressum** (Seite 4, Verso): Copyright, ISBN, Verlag, Haftungsausschluss
- **Widmung** (Seite 5, Recto): Zentriert, kursiv, eigene Seite
- **Inhaltsverzeichnis**: Word-TOC-Feld (automatisch aktualisierbar)

### Kapitelformatierung
- Jedes Kapitel als eigene Word-Section mit eigener Kopfzeile
- Seitenumbruch vor jedem Kapitel
- H1/H2/H3-Hierarchie mit korrekten Abstaenden
- `keepNext` auf allen Ueberschriften
- `widowControl` auf allen Absaetzen

### Typografie
- **Blocksatz** auf allen Textabsaetzen
- **Georgia 11pt**, Ueberschriften 18/13/11.5pt
- **Fussnoten** als echte Word-Fussnoten via Pandoc

### KDP-Spezifikationen
- Seitenformat: 6x9 Zoll (152,4 x 228,6 mm)
- Bundsteg (Innenrand): 2,5 cm / Aussenrand: 1,5 cm
- Oben/Unten: 2,0 cm
- Seitenzahlen gerade links, ungerade rechts

### Polish-Modus (--polish)

| Eigenschaft | Wert |
|---|---|
| **Seitenraender** | Links 22mm, Rechts 15mm, Oben/Unten 18mm |
| **Style Normal** | Zeilenabstand 1.2x, Space after 4pt, Space before 0pt, Einzug 15pt |
| **Style Body Text** | Zeilenabstand 1.2x, Space before/after 6pt |
| **Style First Paragraph** | Zeilenabstand 1.2x |
| **Style Compact** | Zeilenabstand 1.15x |
| **Heading 1** | Space before 36pt, Space after 18pt |
| **Heading 2** | Space before 18pt, Space after 9pt |
| **Kommentare** | Alle nicht-druckbaren Markierungen entfernt |

## Abhaengigkeiten

```
pip install python-docx lxml
```

Pandoc muss im PATH sein.

## Lizenz

MIT License — Skill von M PIETROWSKI
