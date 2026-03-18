#!/usr/bin/env python3
"""
Book Typesetter v3.0 — Hybrid (Pandoc + python-docx)
Skill von M PIETROWSKI

Schritt 1: Pandoc konvertiert Markdown → DOCX mit ECHTEN Word-Fussnoten
Schritt 2: python-docx formatiert: Titelei, Sections, Kopfzeilen, Nummerierung, KDP

Abhaengigkeiten:
    pip install python-docx
    pandoc (muss im PATH sein oder via --pandoc angegeben werden)

Lizenz: MIT
"""

import os
import re
import sys
import json
import argparse
import subprocess
import tempfile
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
    "h1_size_pt": 18,
    "h2_size_pt": 13,
    "h3_size_pt": 11.5,
    "footnote_size_pt": 9,
    "header_size_pt": 7.5,
    "footer_size_pt": 8,
    "lit_size_pt": 9,
    "impressum_size_pt": 8.5,
    "toc_size_pt": 9,
    "line_indent_cm": 0.75
}


def load_config(path=None):
    cfg = DEFAULT_CONFIG.copy()
    if path and os.path.exists(path):
        with open(path, 'r', encoding='utf-8') as f:
            cfg.update(json.load(f))
    return cfg


# ============================================================
# SCHRITT 1: PANDOC — Markdown → DOCX mit echten Fussnoten
# ============================================================

def prepare_markdown(input_dir):
    """Kombiniert alle Kapitel-MDs mit global eindeutigen Fussnoten-IDs."""
    files = sorted([
        f for f in os.listdir(input_dir)
        if f.endswith('.md') and not f.startswith('GESAMT')
           and not f.startswith('ref') and not f.startswith('00_')
    ])

    combined = []
    global_fn = 0

    for f in files:
        path = os.path.join(input_dir, f)
        with open(path, 'r', encoding='utf-8') as fh:
            content = fh.read()

        # Fussnoten global durchnummerieren
        fn_refs = set(re.findall(r'\[\^(\d+)\]', content))
        if fn_refs:
            fn_map = {}
            for old in sorted(fn_refs, key=lambda x: int(x)):
                global_fn += 1
                fn_map[old] = str(global_fn)
            for old in sorted(fn_map.keys(), key=lambda x: int(x), reverse=True):
                new = fn_map[old]
                content = content.replace(f'[^{old}]:', f'[^{new}]:')
                content = re.sub(rf'\[\^{old}\](?!:)', f'[^{new}]', content)

        combined.append(content)

    print(f"  {len(files)} Kapitel, {global_fn} Fussnoten global nummeriert")
    return '\n\n'.join(combined)


def run_pandoc(markdown_text, output_docx, pandoc_path='pandoc'):
    """Pandoc: Markdown → DOCX mit echten Fussnoten."""
    # Markdown in Temp-Datei schreiben
    with tempfile.NamedTemporaryFile(mode='w', suffix='.md', delete=False, encoding='utf-8') as tmp:
        tmp.write(markdown_text)
        tmp_path = tmp.name

    try:
        cmd = [
            pandoc_path,
            tmp_path,
            '-o', output_docx,
            '-f', 'markdown+footnotes',
            '-t', 'docx',
            '--toc',
            '--toc-depth=2',
        ]
        result = subprocess.run(cmd, capture_output=True, text=True, timeout=120)

        warnings = [l for l in result.stderr.split('\n') if 'WARNING' in l]
        if warnings:
            print(f"  Pandoc Warnings: {len(warnings)}")
        else:
            print(f"  Pandoc: 0 Warnings — alle Fussnoten korrekt")

        if result.returncode != 0:
            print(f"  PANDOC FEHLER: {result.stderr[:500]}")
            return False
        return True
    finally:
        os.unlink(tmp_path)


# ============================================================
# SCHRITT 2: PYTHON-DOCX — Formatierung + Titelei + Sections
# ============================================================

def set_keepnext(para):
    pPr = para._element.get_or_add_pPr()
    for tag in ['w:keepNext', 'w:keepLines']:
        if pPr.find(qn(tag)) is None:
            pPr.append(OxmlElement(tag))


def set_widow_control(para):
    pPr = para._element.get_or_add_pPr()
    if pPr.find(qn('w:widowControl')) is None:
        pPr.append(OxmlElement('w:widowControl'))


def add_page_number(paragraph, font_name, font_size):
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
    section.page_width = Inches(cfg['page_width_inches'])
    section.page_height = Inches(cfg['page_height_inches'])
    section.top_margin = Cm(cfg['margin_top_cm'])
    section.bottom_margin = Cm(cfg['margin_bottom_cm'])
    section.left_margin = Cm(cfg['margin_inner_cm'])
    section.right_margin = Cm(cfg['margin_outer_cm'])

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
        pPr = hp._element.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '4')
        bottom.set(qn('w:space'), '1')
        bottom.set(qn('w:color'), 'C0C0C0')
        pBdr.append(bottom)
        pPr.append(pBdr)

    footer = section.footer
    footer.is_linked_to_previous = False
    fp = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    fp.clear()
    if page_numbers:
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_page_number(fp, cfg['font'], Pt(cfg.get('footer_size_pt', 8)))


def shorten_title(title, max_len=40):
    for sep in ['\u2014', ' — ', ' – ', ' - ']:
        if sep in title and len(title) > max_len:
            title = title.split(sep)[0].strip()
    return title[:max_len-3] + '...' if len(title) > max_len else title


def format_pandoc_output(docx_path, cfg):
    """Formatiert die Pandoc-DOCX: Titelei, Sections, Kopfzeilen, Nummerierung."""
    doc = Document(docx_path)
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

    # Footnote Text Style
    for style_name in ['Footnote Text', 'footnote text']:
        try:
            fn_s = doc.styles[style_name]
            fn_s.font.name = font
            fn_s.font.size = Pt(cfg['footnote_size_pt'])
            fn_s.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
            fn_s.paragraph_format.space_after = Pt(2)
            print(f"  Footnote Style '{style_name}' auf {cfg['footnote_size_pt']}pt gesetzt")
            break
        except:
            continue

    # === PAGE SETUP auf allen existierenden Sections ===
    for section in doc.sections:
        section.page_width = Inches(cfg['page_width_inches'])
        section.page_height = Inches(cfg['page_height_inches'])
        section.top_margin = Cm(cfg['margin_top_cm'])
        section.bottom_margin = Cm(cfg['margin_bottom_cm'])
        section.left_margin = Cm(cfg['margin_inner_cm'])
        section.right_margin = Cm(cfg['margin_outer_cm'])

    # === BLOCKSATZ + WIDOW/ORPHAN + EINZUEGE ===
    prev_was_heading = False
    for para in doc.paragraphs:
        sn = para.style.name or ''
        set_widow_control(para)

        if 'Heading' in sn:
            set_keepnext(para)
            para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
            para.paragraph_format.first_line_indent = Cm(0)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            prev_was_heading = True
        elif 'TOC' in sn:
            prev_was_heading = False
        else:
            # Blocksatz fuer alles ausser zentrierte Titelei
            if para.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

            # Erster Absatz nach Heading: kein Einzug
            if prev_was_heading and para.text.strip():
                para.paragraph_format.first_line_indent = Cm(0)
                prev_was_heading = False

    # === LEERE ABSAETZE ENTFERNEN (Pandoc-Trenner) ===
    body = doc.element.body
    removed = 0
    prev_empty = False
    for para in list(doc.paragraphs):
        if not para.text.strip() and 'Normal' in (para.style.name or ''):
            has_fields = any(r._element.findall(f'.//{qn("w:fldChar")}') for r in para.runs)
            if not has_fields:
                if prev_empty:
                    body.remove(para._element)
                    removed += 1
                prev_empty = True
            else:
                prev_empty = False
        else:
            prev_empty = False
    print(f"  {removed} doppelte Leerzeilen entfernt")

    # === KAPITELNUMMERIERUNG ===
    no_number = ['Vorwort', 'Glossar', 'Über den Autor', 'Ueber den Autor', 'Inhalt', 'Zur Methode']
    chapter_num = 0
    h2_counter = 0
    h3_counter = 0
    needs_number = False

    for para in doc.paragraphs:
        sn = para.style.name or ''

        if 'Heading 1' in sn:
            title = para.text.strip()
            needs_number = not any(kw in title for kw in no_number)
            if needs_number:
                chapter_num += 1
                # "Kapitel X" als Prefix einfuegen
                para.clear()
                r = para.add_run(f'Kapitel {chapter_num}\n')
                r.font.name = font
                r.font.size = Pt(12)
                r.bold = False
                r.font.color.rgb = RGBColor(128, 128, 128)
                r = para.add_run(title)
                r.font.name = font
                r.font.size = Pt(cfg['h1_size_pt'])
                r.bold = True
            h2_counter = 0
            h3_counter = 0

            # pageBreakBefore ENTFERNEN — Section-Breaks uebernehmen den Seitenumbruch
            pPr = para._element.get_or_add_pPr()
            existing_pb = pPr.find(qn('w:pageBreakBefore'))
            if existing_pb is not None:
                pPr.remove(existing_pb)

        elif 'Heading 2' in sn:
            title = para.text.strip()
            if needs_number and 'Literatur' not in title and 'Quellenverzeichnis' not in title:
                h2_counter += 1
                h3_counter = 0
                para.clear()
                r = para.add_run(f'{chapter_num}.{h2_counter}  {title}')
                r.font.name = font
                r.font.size = Pt(cfg['h2_size_pt'])
                r.bold = True

        elif 'Heading 3' in sn:
            title = para.text.strip()
            if needs_number and 'Literatur' not in title and 'Quellenverzeichnis' not in title and 'Anmerkungen' not in title:
                h3_counter += 1
                para.clear()
                r = para.add_run(f'{chapter_num}.{h2_counter}.{h3_counter}  {title}')
                r.font.name = font
                r.font.size = Pt(cfg['h3_size_pt'])
                r.bold = True

    print(f"  {chapter_num} Kapitel nummeriert")

    # === LITERATURVERZEICHNISSE: Kleinere Schrift, haengender Einzug ===
    in_lit = False
    for para in doc.paragraphs:
        sn = para.style.name or ''
        text = para.text.strip()

        if 'Heading' in sn and ('Literatur' in text or 'Quellenverzeichnis' in text):
            in_lit = True
            continue
        if 'Heading 1' in sn or ('Heading 2' in sn and 'Literatur' not in text and 'Quellen' not in text):
            in_lit = False

        if in_lit and 'Heading' not in sn and text:
            para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
            para.paragraph_format.space_after = Pt(3)
            para.paragraph_format.first_line_indent = Cm(0)
            para.paragraph_format.left_indent = Cm(1.0)
            pPr = para._element.get_or_add_pPr()
            ind = pPr.find(qn('w:ind'))
            if ind is None:
                ind = OxmlElement('w:ind')
                pPr.append(ind)
            ind.set(qn('w:hanging'), '567')
            for run in para.runs:
                run.font.size = Pt(cfg['lit_size_pt'])
                run.font.name = font

    # === SECTION-BREAKS VOR JEDEM H1 + KAPITELSPEZIFISCHE KOPFZEILEN ===
    # Sammle alle H1-Positionen und ihre Titel
    h1_paragraphs = []
    for para in doc.paragraphs:
        sn = para.style.name or ''
        if 'Heading 1' in sn:
            # Originaltitel extrahieren (vor der Nummerierung)
            title = para.text.strip()
            # "Kapitel X\nTitel" → nur Titel
            if '\n' in title:
                title = title.split('\n', 1)[1].strip()
            h1_paragraphs.append((para, shorten_title(title)))

    # Section-Break VOR jedem H1: Einen leeren Absatz mit sectPr einfuegen
    # Dieser Absatz wird unsichtbar und erzeugt den Seitenumbruch + neue Section
    section_count = 0
    for h1_para, short_title in h1_paragraphs:
        # Neuen leeren Absatz direkt VOR dem H1 einfuegen
        break_para = OxmlElement('w:p')
        break_pPr = OxmlElement('w:pPr')

        # Absatz unsichtbar machen (keine Hoehe)
        spacing = OxmlElement('w:spacing')
        spacing.set(qn('w:before'), '0')
        spacing.set(qn('w:after'), '0')
        spacing.set(qn('w:line'), '240')
        spacing.set(qn('w:lineRule'), 'auto')
        break_pPr.append(spacing)

        # Schriftgroesse minimal
        rPr_para = OxmlElement('w:rPr')
        sz = OxmlElement('w:sz')
        sz.set(qn('w:val'), '2')  # 1pt — praktisch unsichtbar
        rPr_para.append(sz)
        break_pPr.append(rPr_para)

        # sectPr = Section-Break
        sectPr = OxmlElement('w:sectPr')
        sect_type = OxmlElement('w:type')
        sect_type.set(qn('w:val'), 'nextPage')
        sectPr.append(sect_type)
        pgSz = OxmlElement('w:pgSz')
        pgSz.set(qn('w:w'), str(int(cfg['page_width_inches'] * 1440)))
        pgSz.set(qn('w:h'), str(int(cfg['page_height_inches'] * 1440)))
        sectPr.append(pgSz)
        pgMar = OxmlElement('w:pgMar')
        pgMar.set(qn('w:top'), str(int(cfg['margin_top_cm'] * 567)))
        pgMar.set(qn('w:bottom'), str(int(cfg['margin_bottom_cm'] * 567)))
        pgMar.set(qn('w:left'), str(int(cfg['margin_inner_cm'] * 567)))
        pgMar.set(qn('w:right'), str(int(cfg['margin_outer_cm'] * 567)))
        sectPr.append(pgMar)
        break_pPr.append(sectPr)

        break_para.append(break_pPr)

        # VOR dem H1 einfuegen
        h1_para._element.addprevious(break_para)
        section_count += 1

    # Dokument neu laden damit die Sections erkannt werden
    doc.save(docx_path)
    doc = Document(docx_path)

    # Gerade/ungerade Seiten aktivieren (fuer links-/rechtsbuendige Seitenzahlen)
    settings = doc.settings.element
    if settings.find(qn('w:evenAndOddHeaders')) is None:
        settings.append(OxmlElement('w:evenAndOddHeaders'))

    # Jetzt Kopfzeilen pro Section setzen
    sections = list(doc.sections)
    print(f"  {len(sections)} Sections nach Section-Breaks")

    # Kapitel-Titel den Sections zuordnen
    # Section 0 = Titelei/IHV (wird spaeter durch Titelei ueberschrieben)
    # Section 1+ = Kapitel
    chapter_titles_for_sections = []
    for para in doc.paragraphs:
        sn = para.style.name or ''
        if 'Heading 1' in sn:
            title = para.text.strip()
            if '\n' in title:
                title = title.split('\n', 1)[1].strip()
            chapter_titles_for_sections.append(shorten_title(title))

    def make_header_para(para, text, cfg, font):
        """Setzt einen Kopfzeilen-Absatz mit Text und Trennlinie."""
        para.clear()
        run = para.add_run(text)
        run.font.name = font
        run.font.size = Pt(cfg['header_size_pt'])
        run.font.italic = True
        run.font.color.rgb = RGBColor(128, 128, 128)
        pPr = para._element.get_or_add_pPr()
        pBdr = OxmlElement('w:pBdr')
        bottom = OxmlElement('w:bottom')
        bottom.set(qn('w:val'), 'single')
        bottom.set(qn('w:sz'), '4')
        bottom.set(qn('w:space'), '1')
        bottom.set(qn('w:color'), 'C0C0C0')
        pBdr.append(bottom)
        pPr.append(pBdr)

    for i, section in enumerate(sections):
        # Kapitelname bestimmen
        if i == 0:
            header_text = cfg['title']
        elif i - 1 < len(chapter_titles_for_sections):
            header_text = chapter_titles_for_sections[i - 1]
        else:
            header_text = cfg['title']

        # Ungerade Seiten (rechts) — Kapitelname rechtsbuendig
        header_odd = section.header
        header_odd.is_linked_to_previous = False
        hp_odd = header_odd.paragraphs[0] if header_odd.paragraphs else header_odd.add_paragraph()
        make_header_para(hp_odd, header_text, cfg, font)
        hp_odd.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        # Gerade Seiten (links) — Buchtitel linksbuendig
        header_even = section.even_page_header
        header_even.is_linked_to_previous = False
        hp_even = header_even.paragraphs[0] if header_even.paragraphs else header_even.add_paragraph()
        make_header_para(hp_even, cfg['title'], cfg, font)
        hp_even.alignment = WD_ALIGN_PARAGRAPH.LEFT

        # Ungerade Fusszeile — rechtsbuendig
        footer_odd = section.footer
        footer_odd.is_linked_to_previous = False
        fp_odd = footer_odd.paragraphs[0] if footer_odd.paragraphs else footer_odd.add_paragraph()
        fp_odd.clear()
        fp_odd.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        add_page_number(fp_odd, font, Pt(cfg.get('footer_size_pt', 8)))

        # Gerade Fusszeile — linksbuendig
        footer_even = section.even_page_footer
        footer_even.is_linked_to_previous = False
        fp_even = footer_even.paragraphs[0] if footer_even.paragraphs else footer_even.add_paragraph()
        fp_even.clear()
        fp_even.alignment = WD_ALIGN_PARAGRAPH.LEFT
        add_page_number(fp_even, font, Pt(cfg.get('footer_size_pt', 8)))

    # === pageBreakBefore DEAKTIVIEREN auf H1-Style und allen H1-Absaetzen ===
    # Explizit val="0" setzen, nicht nur entfernen (Style kann es sonst vererben)
    try:
        h1_style = doc.styles['Heading 1']
        h1_pPr = h1_style.element.get_or_add_pPr()
        # Vorhandenes entfernen
        pb = h1_pPr.find(qn('w:pageBreakBefore'))
        if pb is not None:
            h1_pPr.remove(pb)
        # Explizit auf false setzen
        pb_false = OxmlElement('w:pageBreakBefore')
        pb_false.set(qn('w:val'), '0')
        h1_pPr.append(pb_false)
        print(f"  H1-Style: pageBreakBefore=false gesetzt")
    except Exception as e:
        print(f"  H1-Style Warnung: {e}")

    # Auch auf jedem einzelnen H1-Absatz explizit deaktivieren
    for para in doc.paragraphs:
        sn = para.style.name or ''
        if 'Heading 1' in sn:
            pPr = para._element.get_or_add_pPr()
            pb = pPr.find(qn('w:pageBreakBefore'))
            if pb is not None:
                pPr.remove(pb)
            pb_false = OxmlElement('w:pageBreakBefore')
            pb_false.set(qn('w:val'), '0')
            pPr.append(pb_false)

    # === TITELEI EINFUEGEN (vor dem bestehenden Inhalt) ===
    insert_titelei(doc, cfg)

    # === SPEICHERN ===
    doc.save(docx_path)

    wc = sum(len(p.text.split()) for p in doc.paragraphs)
    print(f"  Formatierung abgeschlossen: {wc} Woerter, ~{wc//220} Seiten")


def insert_titelei(doc, cfg):
    """Fuegt Titelei VOR den bestehenden Inhalt ein."""
    font = cfg['font']
    body = doc.element.body

    # Alle neuen Elemente sammeln und dann am Anfang einfuegen
    # Wir muessen VOR dem ersten existierenden Absatz einfuegen
    first_element = body[0] if len(body) > 0 else None

    titelei_paragraphs = []

    # --- Schmutztitel ---
    p = OxmlElement('w:p')
    pPr = OxmlElement('w:pPr')
    jc = OxmlElement('w:jc')
    jc.set(qn('w:val'), 'center')
    pPr.append(jc)
    spacing = OxmlElement('w:spacing')
    spacing.set(qn('w:before'), '4000')  # ~200pt Abstand oben
    pPr.append(spacing)
    ind = OxmlElement('w:ind')
    ind.set(qn('w:firstLine'), '0')
    pPr.append(ind)
    p.append(pPr)
    r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:ascii'), font)
    rFonts.set(qn('w:hAnsi'), font)
    rPr.append(rFonts)
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '32')  # 16pt
    rPr.append(sz)
    i_el = OxmlElement('w:i')
    rPr.append(i_el)
    r.append(rPr)
    t = OxmlElement('w:t')
    t.text = cfg['title']
    r.append(t)
    p.append(r)
    titelei_paragraphs.append(p)

    # --- Seitenumbruch zum Haupttitel ---
    p_break = OxmlElement('w:p')
    r_break = OxmlElement('w:r')
    br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page')
    r_break.append(br)
    p_break.append(r_break)
    titelei_paragraphs.append(p_break)

    # --- Haupttitel: Autor ---
    for text, size, bold, space_before, is_italic in [
        (cfg['author'].upper(), '24', False, '2800', False),
        (cfg['title'], '52', True, '480', False),
    ]:
        p = OxmlElement('w:p')
        pPr = OxmlElement('w:pPr')
        jc = OxmlElement('w:jc')
        jc.set(qn('w:val'), 'center')
        pPr.append(jc)
        spacing = OxmlElement('w:spacing')
        spacing.set(qn('w:before'), space_before)
        pPr.append(spacing)
        ind = OxmlElement('w:ind')
        ind.set(qn('w:firstLine'), '0')
        pPr.append(ind)
        p.append(pPr)
        r = OxmlElement('w:r')
        rPr = OxmlElement('w:rPr')
        rFonts = OxmlElement('w:rFonts')
        rFonts.set(qn('w:ascii'), font)
        rFonts.set(qn('w:hAnsi'), font)
        rPr.append(rFonts)
        sz = OxmlElement('w:sz')
        sz.set(qn('w:val'), size)
        rPr.append(sz)
        if bold:
            b_el = OxmlElement('w:b')
            rPr.append(b_el)
        r.append(rPr)
        t = OxmlElement('w:t')
        t.text = text
        r.append(t)
        p.append(r)
        titelei_paragraphs.append(p)

    # Untertitel-Zeilen
    if cfg.get('subtitle'):
        for line in cfg['subtitle'].split('\n'):
            line = line.strip()
            p = OxmlElement('w:p')
            pPr = OxmlElement('w:pPr')
            jc = OxmlElement('w:jc')
            jc.set(qn('w:val'), 'center')
            pPr.append(jc)
            spacing = OxmlElement('w:spacing')
            spacing.set(qn('w:after'), '40')
            pPr.append(spacing)
            lsp = OxmlElement('w:spacing')
            lsp.set(qn('w:line'), '240')
            pPr.append(lsp)
            ind = OxmlElement('w:ind')
            ind.set(qn('w:firstLine'), '0')
            pPr.append(ind)
            p.append(pPr)
            if line:
                r = OxmlElement('w:r')
                rPr = OxmlElement('w:rPr')
                rFonts = OxmlElement('w:rFonts')
                rFonts.set(qn('w:ascii'), font)
                rFonts.set(qn('w:hAnsi'), font)
                rPr.append(rFonts)
                sz = OxmlElement('w:sz')
                sz.set(qn('w:val'), '22')  # 11pt
                rPr.append(sz)
                r.append(rPr)
                t = OxmlElement('w:t')
                t.text = line
                t.set(qn('xml:space'), 'preserve')
                r.append(t)
                p.append(r)
            titelei_paragraphs.append(p)

    # --- Seitenumbruch zum Impressum ---
    p_break2 = OxmlElement('w:p')
    r_break2 = OxmlElement('w:r')
    br2 = OxmlElement('w:br')
    br2.set(qn('w:type'), 'page')
    r_break2.append(br2)
    p_break2.append(r_break2)
    titelei_paragraphs.append(p_break2)

    # --- Impressum ---
    impressum_lines = [
        f'{cfg["title"]}', '', cfg['author'], f'1. Auflage, {cfg["year"]}', '',
        f'\u00a9 {cfg["year"]} {cfg["author"]}. Alle Rechte vorbehalten.', '',
        f'ISBN: {cfg["isbn"]}', '',
        f'Druck und Verlag: {cfg["publisher"]}',
    ]
    if cfg.get('disclaimer'):
        impressum_lines.extend(['', cfg['disclaimer']])

    for line in impressum_lines:
        p = OxmlElement('w:p')
        pPr = OxmlElement('w:pPr')
        spacing = OxmlElement('w:spacing')
        spacing.set(qn('w:after'), '60')
        pPr.append(spacing)
        lsp = OxmlElement('w:spacing')
        lsp.set(qn('w:line'), '240')
        pPr.append(lsp)
        ind = OxmlElement('w:ind')
        ind.set(qn('w:firstLine'), '0')
        pPr.append(ind)
        p.append(pPr)
        if line.strip():
            r = OxmlElement('w:r')
            rPr = OxmlElement('w:rPr')
            rFonts = OxmlElement('w:rFonts')
            rFonts.set(qn('w:ascii'), font)
            rFonts.set(qn('w:hAnsi'), font)
            rPr.append(rFonts)
            sz = OxmlElement('w:sz')
            sz.set(qn('w:val'), '17')  # 8.5pt
            rPr.append(sz)
            r.append(rPr)
            t = OxmlElement('w:t')
            t.text = line
            t.set(qn('xml:space'), 'preserve')
            r.append(t)
            p.append(r)
        titelei_paragraphs.append(p)

    # --- Seitenumbruch zur Widmung ---
    p_break3 = OxmlElement('w:p')
    r_break3 = OxmlElement('w:r')
    br3 = OxmlElement('w:br')
    br3.set(qn('w:type'), 'page')
    r_break3.append(br3)
    p_break3.append(r_break3)
    titelei_paragraphs.append(p_break3)

    # --- Widmung ---
    if cfg.get('widmung'):
        # Leerraum oben
        p_space = OxmlElement('w:p')
        pPr = OxmlElement('w:pPr')
        spacing = OxmlElement('w:spacing')
        spacing.set(qn('w:before'), '4000')
        pPr.append(spacing)
        p_space.append(pPr)
        titelei_paragraphs.append(p_space)

        for wl in cfg['widmung']:
            p = OxmlElement('w:p')
            pPr = OxmlElement('w:pPr')
            jc = OxmlElement('w:jc')
            jc.set(qn('w:val'), 'center')
            pPr.append(jc)
            spacing = OxmlElement('w:spacing')
            spacing.set(qn('w:after'), '60')
            pPr.append(spacing)
            lsp = OxmlElement('w:spacing')
            lsp.set(qn('w:line'), '240')
            pPr.append(lsp)
            ind = OxmlElement('w:ind')
            ind.set(qn('w:firstLine'), '0')
            pPr.append(ind)
            p.append(pPr)
            if wl.strip():
                r = OxmlElement('w:r')
                rPr = OxmlElement('w:rPr')
                rFonts = OxmlElement('w:rFonts')
                rFonts.set(qn('w:ascii'), font)
                rFonts.set(qn('w:hAnsi'), font)
                rPr.append(rFonts)
                sz = OxmlElement('w:sz')
                sz.set(qn('w:val'), '22')  # 11pt
                rPr.append(sz)
                i_el = OxmlElement('w:i')
                rPr.append(i_el)
                r.append(rPr)
                t = OxmlElement('w:t')
                t.text = wl.strip()
                t.set(qn('xml:space'), 'preserve')
                r.append(t)
                p.append(r)
            titelei_paragraphs.append(p)

    # --- Seitenumbruch vor dem IHV (das Pandoc schon erzeugt hat) ---
    p_break4 = OxmlElement('w:p')
    r_break4 = OxmlElement('w:r')
    br4 = OxmlElement('w:br')
    br4.set(qn('w:type'), 'page')
    r_break4.append(br4)
    p_break4.append(r_break4)
    titelei_paragraphs.append(p_break4)

    # Alle Titelei-Elemente VOR dem ersten bestehenden Element einfuegen
    for i, elem in enumerate(titelei_paragraphs):
        body.insert(i, elem)

    print(f"  Titelei eingefuegt: Schmutztitel, Haupttitel, Impressum, Widmung")


# ============================================================
# POLISH — Nachbearbeitung einer fertigen KDP-DOCX
# ============================================================

def polish_kdp(docx_path):
    """
    Oeffnet eine fertige DOCX und optimiert Raender, Styles und
    entfernt nicht-druckbare Kommentar-Markierungen fuer den Druck.
    Font (Georgia 11pt) und Heading-Fontgroessen bleiben unveraendert.
    """
    from docx.shared import Mm
    from lxml import etree

    print(f"=== KDP Polish: {docx_path} ===\n")
    doc = Document(docx_path)

    # --- 1. Seitenraender (alle Sections) ---
    for section in doc.sections:
        section.left_margin = Mm(22)
        section.right_margin = Mm(15)
        section.top_margin = Mm(18)
        section.bottom_margin = Mm(18)
        # Seitenformat bleibt 152.4 x 228.6 mm
        section.page_width = Mm(152.4)
        section.page_height = Mm(228.6)
    print(f"  {len(doc.sections)} Sections: Raender 22/15/18/18 mm gesetzt")

    # --- 2. Style "Normal" ---
    ns = doc.styles['Normal']
    ns.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    ns.paragraph_format.line_spacing = 1.2
    ns.paragraph_format.space_after = Pt(4)
    ns.paragraph_format.space_before = Pt(0)
    ns.paragraph_format.first_line_indent = Pt(15)
    print("  Style Normal: 1.2x, 0/4pt, indent 15pt")

    # --- 3. Style "Body Text" ---
    try:
        bt = doc.styles['Body Text']
        bt.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        bt.paragraph_format.line_spacing = 1.2
        bt.paragraph_format.space_before = Pt(6)
        bt.paragraph_format.space_after = Pt(6)
        print("  Style Body Text: 1.2x, 6/6pt")
    except KeyError:
        print("  Style Body Text: nicht vorhanden, uebersprungen")

    # --- 4. Style "First Paragraph" ---
    try:
        fp = doc.styles['First Paragraph']
        fp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        fp.paragraph_format.line_spacing = 1.2
        print("  Style First Paragraph: 1.2x")
    except KeyError:
        print("  Style First Paragraph: nicht vorhanden, uebersprungen")

    # --- 5. Style "Compact" ---
    try:
        cp = doc.styles['Compact']
        cp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        cp.paragraph_format.line_spacing = 1.15
        print("  Style Compact: 1.15x")
    except KeyError:
        print("  Style Compact: nicht vorhanden, uebersprungen")

    # --- 6. Style "Heading 1" ---
    try:
        h1 = doc.styles['Heading 1']
        h1.paragraph_format.space_before = Pt(36)
        h1.paragraph_format.space_after = Pt(18)
        print("  Style Heading 1: 36/18pt")
    except KeyError:
        print("  Style Heading 1: nicht vorhanden, uebersprungen")

    # --- 7. Style "Heading 2" ---
    try:
        h2 = doc.styles['Heading 2']
        h2.paragraph_format.space_before = Pt(18)
        h2.paragraph_format.space_after = Pt(9)
        print("  Style Heading 2: 18/9pt")
    except KeyError:
        print("  Style Heading 2: nicht vorhanden, uebersprungen")

    # --- 8. Nicht-druckbare Kommentar-Markierungen entfernen ---
    body_xml = doc.element.body
    comment_tags = [
        qn('w:commentRangeStart'),
        qn('w:commentRangeEnd'),
        qn('w:commentReference'),
    ]
    removed_count = 0
    for tag in comment_tags:
        for elem in body_xml.findall('.//' + tag):
            elem.getparent().remove(elem)
            removed_count += 1

    # Comments-Relationship aus doc.part.rels entfernen
    rels_to_remove = []
    for rel_id, rel in doc.part.rels.items():
        if 'comments' in rel.reltype.lower():
            rels_to_remove.append(rel_id)
    for rel_id in rels_to_remove:
        del doc.part.rels[rel_id]
    print(f"  {removed_count} Kommentar-Elemente + {len(rels_to_remove)} Relationships entfernt")

    # --- 9. Speichern ---
    doc.save(docx_path)
    print(f"\nFERTIG: {docx_path} (ueberschrieben)")


# ============================================================
# MAIN
# ============================================================

def build_book(input_dir, output_path, cfg, pandoc_path='pandoc'):
    print("=== Book Typesetter v3.0 (Hybrid: Pandoc + python-docx) ===\n")

    # Schritt 1: Markdown vorbereiten
    print("Schritt 1: Markdown vorbereiten...")
    md_text = prepare_markdown(input_dir)

    # Schritt 2: Pandoc → DOCX mit echten Fussnoten
    print("Schritt 2: Pandoc konvertiert (echte Fussnoten)...")
    success = run_pandoc(md_text, output_path, pandoc_path)
    if not success:
        print("ABBRUCH: Pandoc-Konvertierung fehlgeschlagen")
        return

    # Schritt 3: Formatierung
    print("Schritt 3: Formatierung (Titelei, Nummerierung, KDP)...")
    format_pandoc_output(output_path, cfg)

    print(f"\nFERTIG: {output_path}")


if __name__ == '__main__':
    parser = argparse.ArgumentParser(
        description='Book Typesetter v3.0 — Skill von M PIETROWSKI',
        formatter_class=argparse.RawDescriptionHelpFormatter
    )
    parser.add_argument('--polish', metavar='DOCX',
                        help='Nachbearbeitung: Raender, Styles, Kommentare entfernen')
    parser.add_argument('--input-dir')
    parser.add_argument('--output')
    parser.add_argument('--config', help='JSON-Konfigurationsdatei')
    parser.add_argument('--pandoc', default='pandoc', help='Pfad zu pandoc')
    args = parser.parse_args()

    if args.polish:
        polish_kdp(args.polish)
    elif args.input_dir and args.output:
        cfg = load_config(args.config)
        build_book(args.input_dir, args.output, cfg, args.pandoc)
    else:
        parser.error('Entweder --polish DOCX oder --input-dir + --output angeben')
