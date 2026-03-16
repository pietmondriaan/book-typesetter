---
name: book-typesetter
description: Professional book typesetting from Markdown to KDP-ready DOCX. Creates proper front matter (half-title, title page, copyright, dedication, TOC), chapter sections with individual headers, footnotes, justified text, widow/orphan control, and literature formatting. Skill by M PIETROWSKI.
author: M PIETROWSKI
version: 2.0
tags: [book, typesetting, kdp, amazon, publishing, docx, markdown, fachbuch]
---

# Book Typesetter

**Skill von M PIETROWSKI**

Konvertiert Markdown-Kapitel in eine professionelle, druckfertige DOCX-Datei nach Amazon KDP-Standards.

## Wann diesen Skill verwenden

- Wenn ein Buchmanuskript aus Markdown-Dateien in eine druckfertige DOCX konvertiert werden soll
- Wenn professionelle Buchformatierung benötigt wird (Titelei, Kapitelumbrüche, Kopfzeilen, Fußnoten)
- Wenn Amazon KDP Print-Anforderungen eingehalten werden müssen
- Wenn ein Fachbuch mit Literaturverzeichnissen, Fußnoten und Glossar formatiert werden soll

## Features

### Titelei (Front Matter)
- **Schmutztitel** (Seite 1, Recto): Nur Buchtitel, sonst leer
- **Haupttitel** (Seite 3, Recto): Autor, Titel, Untertitel, Zielgruppe
- **Impressum** (Seite 4, Verso): Copyright, ISBN, Verlag, Haftungsausschluss
- **Widmung** (Seite 5, Recto): Zentriert, kursiv, eigene Seite
- **Inhaltsverzeichnis**: Word-TOC-Feld (automatisch aktualisierbar)

### Kapitelformatierung
- Jedes Kapitel als eigene Word-Section mit eigener Kopfzeile
- Seitenumbruch vor jedem Kapitel
- H1/H2/H3-Hierarchie mit korrekten Abständen
- `keepNext` auf allen Überschriften (keine verwaisten Überschriften am Seitenende)
- `widowControl` auf allen Absätzen (keine Hurenkinder/Schusterjungen)

### Typografie
- **Blocksatz** auf allen Textabsätzen
- **Georgia 11pt**, Überschriften 20/14/12pt
- **1,5-facher Zeilenabstand** (Fließtext), einfach (Überschriften, Literatur)
- **Absatzeinzug 0,75 cm** (erster Absatz nach Überschrift: kein Einzug)
- **Fußnoten** als hochgestellte Nummern mit Anmerkungsblock am Kapitelende

### KDP-Spezifikationen
- Seitenformat: 6×9 Zoll (15,24 × 22,86 cm)
- Bundsteg (Innenrand): 2,5 cm
- Außenrand: 1,5 cm
- Oben/Unten: 2,0 cm
- Titelei ohne Paginierung
- Seitenzahlen ab dem ersten Kapitel

### Literaturverzeichnisse
- Einfacher Zeilenabstand
- Hängender Einzug (1 cm)
- Georgia 10pt
- Automatische Erkennung von "Literatur" und "Quellenverzeichnis" Überschriften

## Nutzung

```bash
python book_typesetter.py --input-dir ./kapitel --output ./Buch.docx
```

### Input-Format
- Ein Verzeichnis mit nummerierten Markdown-Dateien (z.B. `01_Vorwort.md`, `02_Kapitel.md`)
- Markdown mit `[^1]`-Fußnoten-Syntax
- H1 für Kapiteltitel, H2/H3 für Unterabschnitte

### Output
- Eine einzelne DOCX-Datei, druckfertig für Amazon KDP

## Abhängigkeiten

```
pip install python-docx
```

## Lizenz

MIT License — Skill von M PIETROWSKI

## Beispiele

- "Formatiere mein Buchmanuskript für Amazon KDP"
- "Konvertiere diese Markdown-Kapitel in ein druckfertiges Buch"
- "Erstelle eine professionelle DOCX mit Titelei und Fußnoten"
