#!/usr/bin/env python3
"""
Book Typesetter v2.0
Skill von M PIETROWSKI

Konvertiert Markdown-Kapitel in eine professionelle, KDP-konforme DOCX-Datei.
Universelles Tool fuer jedes Buchprojekt.

Features:
- Korrekte Titelei (Schmutztitel, Haupttitel, Impressum, Widmung, IHV)
- Kapitelspezifische Kopfzeilen und Seitenzahlen
- keepNext/widowControl (keine verwaisten Ueberschriften oder Hurenkinder)
- Blocksatz, korrekte Absatzeinzuege, KDP-Masse
- Literaturverzeichnisse mit haengendem Einzug
- Fussnoten als hochgestellte Nummern mit Anmerkungsblock

Nutzung:
    python book_typesetter.py --input-dir ./kapitel --output ./Buch.docx --config book.json

Abhaengigkeiten:
    pip install python-docx

Lizenz: MIT
"""

import os
import re
import sys
import json
import argparse
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement


# ============================================================
# KONFIGURATION
# ============================================================

DEFAULT_CONFIG = {
    "title": "Buchtitel",
    "subtitle": "",
    "author": "Autor",
    "year": "2026",
    "isbn": "[wird ergänzt]",
    "publisher": "Independently published (Amazon KDP)",
    "disclaimer": "",
    "widmung": [],
    "page_width_inches": 6,
    "page_height_inches": 9,
    "margin_inner_cm": 2.5,
    "margin_outer_cm": 1.5,
    "margin_top_cm": 2.0,
    "margin_bottom_cm": 2.0,
    "font": "Georgia",
    "body_size_pt": 11,
    "h1_size_pt": 20,
    "h2_size_pt": 14,
    "h3_size_pt": 12,
    "footnote_size_pt": 8,
    "header_size_pt": 8,
    "lit_size_pt": 10,
    "impressum_size_pt": 9,
    "line_indent_cm": 0.75
}


def load_config(config_path=None):
    """Laedt Konfiguration aus JSON oder nutzt Defaults."""
    cfg = DEFAULT_CONFIG.copy()
    if config_path and os.path.exists(config_path):
        with open(config_path, 'r', encoding='utf-8') as f:
            user_cfg = json.load(f)
        cfg.update(user_cfg)
    return cfg


# ============================================================
# HILFSFUNKTIONEN
# ============================================================

def set_keepnext(para):
    """Verhindert verwaiste Ueberschriften am Seitenende."""
    pPr = para._element.get_or_add_pPr()
    for tag in ['w:keepNext', 'w:keepLines']:
        if pPr.find(qn(tag)) is None:
            pPr.append(OxmlElement(tag))


def set_widow_control(para):
    """Verhindert Hurenkinder/Schusterjungen."""
    pPr = para._element.get_or_add_pPr()
    if pPr.find(qn('w:widowControl')) is None:
        pPr.append(OxmlElement('w:widowControl'))


def add_page_number(paragraph, font_name, font_size):
    """Fuegt ein Seitenzahl-Feld ein."""
    run = paragraph.add_run()
    run.font.name = font_name
    run.font.size = font_size
    for ftype, val in [('begin', None), (None, ' PAGE '), ('end', None)]:
        if ftype:
            el = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="{ftype}"/>')
        else:
            el = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve">{val}</w:instrText>')
        run._element.append(el)


def setup_section(section, cfg, header_text=None, page_numbers=True):
    """Konfiguriert eine Word-Section."""
    section.page_width = Inches(cfg['page_width_inches'])
    section.page_height = Inches(cfg['page_height_inches'])
    section.top_margin = Cm(cfg['margin_top_cm'])
    section.bottom_margin = Cm(cfg['margin_bottom_cm'])
    section.left_margin = Cm(cfg['margin_inner_cm'])
    section.right_margin = Cm(cfg['margin_outer_cm'])

    # Kopfzeile
    header = section.header
    header.is_linked_to_previous = False
    hp = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    hp.clear()
    if header_text:
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = hp.add_run(header_text)
        run.font.name = cfg['font']
        run.font.size = Pt(cfg['header_size_pt'])
        run.font.italic = True
        run.font.color.rgb = RGBColor(128, 128, 128)
        # Trennlinie
        pPr = hp._element.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '4')
        bottom.set(qn('w:space'), '1')
        bottom.set(qn('w:color'), 'C0C0C0')
        pBdr.append(bottom)
        pPr.append(pBdr)

    # Fusszeile
    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    fp.clear()
    if page_numbers:
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_page_number(fp, cfg['font'], Pt(cfg.get('footer_size_pt', 9)))


def shorten_title(title, max_len=40):
    """Kuerzt Titel fuer Kopfzeilen."""
    for sep in ['\u2014', ' — ', ' – ', ' - ']:
        if sep in title and len(title) > max_len:
            title = title.split(sep)[0].strip()
    return title[:max_len-3] + '...' if len(title) > max_len else title


def parse_markdown(filepath):
    """Parst Markdown zu (elements, footnotes)."""
    with open(filepath, 'r', encoding='utf-8') as f:
        lines = f.readlines()

    elements = []
    footnotes = {}

    for line in lines:
        s = line.strip()
        if not s or s == '---':
            continue
        fn_m = re.match(r'^\[\^(\d+)\]:\s*(.*)', s)
        if fn_m:
            footnotes[fn_m.group(1)] = fn_m.group(2)
            continue
        if s.startswith('### '):
            elements.append(('h3', s[4:]))
        elif s.startswith('## '):
            elements.append(('h2', s[3:]))
        elif s.startswith('# '):
            elements.append(('h1', s[2:]))
        elif s.startswith('> '):
            elements.append(('quote', s[2:]))
        elif s.startswith('- '):
            elements.append(('bullet', s[2:]))
        elif re.match(r'^\d+\.\s', s):
            elements.append(('number', re.sub(r'^\d+\.\s', '', s)))
        else:
            elements.append(('para', s))

    return elements, footnotes


def add_formatted_para(doc, text, cfg, first_after_heading=False, is_lit=False):
    """Absatz mit Inline-Markdown, Blocksatz, Fussnoten-Referenzen."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_widow_control(p)

    if first_after_heading:
        p.paragraph_format.first_line_indent = Cm(0)

    if is_lit:
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.left_indent = Cm(1.0)
        pPr = p._element.get_or_add_pPr()
        ind = pPr.find(qn('w:ind'))
        if ind is None:
            ind = OxmlElement('w:ind')
            pPr.append(ind)
        ind.set(qn('w:hanging'), '567')

    fn_refs = re.findall(r'\[\^(\d+)\]', text)
    clean = re.sub(r'\[\^\d+\]', '', text).strip()

    # Inline bold/italic
    parts = re.split(r'(\*\*.*?\*\*|\*.*?\*)', clean)
    for part in parts:
        if part.startswith('**') and part.endswith('**'):
            r = p.add_run(part[2:-2])
            r.bold = True
        elif part.startswith('*') and part.endswith('*') and not part.startswith('**'):
            r = p.add_run(part[1:-1])
            r.italic = True
        else:
            r = p.add_run(part)
        r.font.name = cfg['font']
        r.font.size = Pt(cfg['lit_size_pt'] if is_lit else cfg['body_size_pt'])

    # Hochgestellte Fussnoten-Nummern
    for fn_id in fn_refs:
        r = p.add_run(fn_id)
        r.font.size = Pt(cfg['footnote_size_pt'])
        r.font.name = cfg['font']
        rPr = r._element.get_or_add_rPr()
        va = OxmlElement('w:vertAlign')
        va.set(qn('w:val'), 'superscript')
        rPr.append(va)

    return p


# ============================================================
# BUCHBAU
# ============================================================

def build_book(input_dir, output_path, cfg):
    """Baut das komplette Buch."""
    doc = Document()
    font = cfg['font']

    # === STYLES ===
    ns = doc.styles['Normal']
    ns.font.name = font
    ns.font.size = Pt(cfg['body_size_pt'])
    ns.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    ns.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    ns.paragraph_format.space_after = Pt(6)
    ns.paragraph_format.first_line_indent = Cm(cfg['line_indent_cm'])

    for lvl, key, bef, aft in [(1, 'h1_size_pt', 48, 24), (2, 'h2_size_pt', 24, 12), (3, 'h3_size_pt', 18, 6)]:
        h = doc.styles[f'Heading {lvl}']
        h.font.name = font
        h.font.size = Pt(cfg[key])
        h.font.bold = True
        h.font.color.rgb = RGBColor(0, 0, 0)
        h.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
        h.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        h.paragraph_format.space_before = Pt(bef)
        h.paragraph_format.space_after = Pt(aft)
        h.paragraph_format.first_line_indent = Cm(0)

    try:
        fn_s = doc.styles['Footnote Text']
        fn_s.font.name = font
        fn_s.font.size = Pt(cfg['footnote_size_pt'])
        fn_s.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    except:
        pass

    # === TITELEI ===
    setup_section(doc.sections[0], cfg, header_text=None, page_numbers=False)

    # Schmutztitel
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(200)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    r = p.add_run(cfg['title'])
    r.font.name = font
    r.font.size = Pt(16)
    r.italic = True

    # Haupttitel
    p = doc.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(140)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    r = p.add_run(cfg['author'].upper())
    r.font.name = font
    r.font.size = Pt(12)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(24)
    p.paragraph_format.first_line_indent = Cm(0)
    r = p.add_run(cfg['title'])
    r.font.name = font
    r.font.size = Pt(26)
    r.bold = True

    if cfg.get('subtitle'):
        for line in cfg['subtitle'].split('\n'):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
            if line.strip():
                r = p.add_run(line.strip())
                r.font.name = font
                r.font.size = Pt(11)

    # Impressum
    p = doc.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)

    impressum_lines = [
        f'{cfg["title"]}',
        '', cfg['author'], f'1. Auflage, {cfg["year"]}', '',
        f'\u00a9 {cfg["year"]} {cfg["author"]}. Alle Rechte vorbehalten.', '',
        f'ISBN: {cfg["isbn"]}', '',
        f'Druck und Verlag: {cfg["publisher"]}',
    ]
    if cfg.get('disclaimer'):
        impressum_lines.extend(['', cfg['disclaimer']])

    for line in impressum_lines:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        p.paragraph_format.space_after = Pt(3)
        if line.strip():
            r = p.add_run(line)
            r.font.name = font
            r.font.size = Pt(cfg['impressum_size_pt'])

    # Widmung
    if cfg.get('widmung'):
        p = doc.add_paragraph()
        p.add_run().add_break(WD_BREAK.PAGE)
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(200)
        for wl in cfg['widmung']:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
            if wl.strip():
                r = p.add_run(wl.strip())
                r.font.name = font
                r.font.size = Pt(11)
                r.italic = True

    # Inhaltsverzeichnis
    p = doc.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_after = Pt(24)
    r = p.add_run('Inhalt')
    r.font.name = font
    r.font.size = Pt(16)
    r.bold = True

    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    run = p.add_run()
    for ftype, val in [('begin', None), (None, ' TOC \\o "1-2" \\h \\z \\u '), ('separate', None)]:
        if ftype:
            el = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="{ftype}"/>')
        else:
            el = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve">{val}</w:instrText>')
        run._element.append(el)
    r2 = p.add_run('[Rechtsklick \u2192 Felder aktualisieren]')
    r2.font.name = font
    r2.font.size = Pt(cfg.get('toc_size_pt', 10))
    r2.font.color.rgb = RGBColor(128, 128, 128)
    run._element.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))

    # === KAPITEL ===
    chapter_files = sorted([
        f for f in os.listdir(input_dir)
        if f.endswith('.md') and not f.startswith('GESAMT') and not f.startswith('ref')
           and not f.startswith('00_')
    ])

    print(f"Verarbeite {len(chapter_files)} Kapitel...")

    for ci, cf in enumerate(chapter_files):
        fpath = os.path.join(input_dir, cf)
        elements, fn_defs = parse_markdown(fpath)
        if not elements:
            continue

        ch_title = next((t for tp, t in elements if tp == 'h1'), cf)
        short = shorten_title(ch_title)

        new_sec = doc.add_section()
        setup_section(new_sec, cfg, header_text=short, page_numbers=True)

        prev_type = None
        in_lit = False

        for etype, etext in elements:
            if etype in ('h2', 'h3') and ('Literatur' in etext or 'Quellenverzeichnis' in etext):
                in_lit = True
            elif etype == 'h1':
                in_lit = False

            is_first = prev_type in ('h1', 'h2', 'h3')

            if etype == 'h1':
                h = doc.add_heading(etext, level=1)
                set_keepnext(h)
                h._element.get_or_add_pPr().append(OxmlElement('w:pageBreakBefore'))
            elif etype == 'h2':
                h = doc.add_heading(etext, level=2)
                set_keepnext(h)
            elif etype == 'h3':
                h = doc.add_heading(etext, level=3)
                set_keepnext(h)
            elif etype == 'quote':
                p = add_formatted_para(doc, etext, cfg, first_after_heading=is_first)
                p.paragraph_format.left_indent = Cm(1.0)
                p.paragraph_format.right_indent = Cm(0.5)
                for r in p.runs:
                    r.italic = True
            elif etype == 'bullet':
                p = add_formatted_para(doc, etext, cfg, first_after_heading=True)
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.left_indent = Cm(1.0)
            elif etype == 'number':
                p = add_formatted_para(doc, etext, cfg, first_after_heading=True)
                p.paragraph_format.first_line_indent = Cm(0)
                p.paragraph_format.left_indent = Cm(1.0)
            elif etype == 'para':
                add_formatted_para(doc, etext, cfg, first_after_heading=is_first, is_lit=in_lit)

            prev_type = etype

        # Anmerkungen
        if fn_defs:
            h = doc.add_heading('Anmerkungen', level=3)
            set_keepnext(h)
            for fn_id in sorted(fn_defs.keys(), key=lambda x: int(x)):
                p = doc.add_paragraph()
                p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
                p.paragraph_format.space_after = Pt(2)
                p.paragraph_format.first_line_indent = Cm(0)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                set_widow_control(p)
                r = p.add_run(f'{fn_id}  ')
                r.font.name = font
                r.font.size = Pt(cfg['footnote_size_pt'])
                r.bold = True
                parts = re.split(r'(\*\*.*?\*\*|\*.*?\*)', fn_defs[fn_id])
                for part in parts:
                    if part.startswith('**') and part.endswith('**'):
                        r = p.add_run(part[2:-2])
                        r.bold = True
                    elif part.startswith('*') and part.endswith('*'):
                        r = p.add_run(part[1:-1])
                        r.italic = True
                    else:
                        r = p.add_run(part)
                    r.font.name = font
                    r.font.size = Pt(cfg['footnote_size_pt'])

        print(f"  [{ci+1}/{len(chapter_files)}] {short}")

    # === SPEICHERN ===
    doc.save(output_path)
    wc = sum(len(p.text.split()) for p in doc.paragraphs)
    print(f"\nGespeichert: {output_path}")
    print(f"Woerter: {wc} | Seiten: ~{wc//220} | Sections: {len(doc.sections)}")


# ============================================================
# MAIN
# ============================================================

if __name__ == '__main__':
    parser = argparse.ArgumentParser(
        description='Book Typesetter v2.0 — Skill von M PIETROWSKI\n'
                    'Konvertiert Markdown-Kapitel in professionelle KDP-konforme DOCX.',
        formatter_class=argparse.RawDescriptionHelpFormatter
    )
    parser.add_argument('--input-dir', required=True, help='Verzeichnis mit Markdown-Kapiteln')
    parser.add_argument('--output', required=True, help='Ausgabe-DOCX-Datei')
    parser.add_argument('--config', help='Optionale JSON-Konfigurationsdatei mit Buch-Metadaten')
    args = parser.parse_args()

    cfg = load_config(args.config)
    build_book(args.input_dir, args.output, cfg)
