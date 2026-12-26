#!/usr/bin/env python3
"""
Génère un recueil unique (Word .docx) consolidant toutes les épreuves ECN
présentes dans le dépôt — en TEXTE PUR, sans aucune image.

Méthode :
- Les PDF scannés (sans couche de texte) sont reconnus par OCR
  (tesseract.js, moteur local, langue française) : voir ocr/render_pages.py
  et ocr/ocr_batch.mjs. Le texte OCR est ensuite nettoyé et restructuré
  (questions numérotées en gras, propositions a) b) c) d) e)).
- Les PDF disposant déjà d'une couche de texte propre et le fichier
  ECN 2024.doc sont extraits directement (texte natif, plus fidèle).
- Chaque page source est repérée par un marqueur « — Page N — ».

Le script produit : Recueil_Epreuves_ECN.docx (texte intégral, aucune image)
"""

import glob
import os
import re
import struct
import unicodedata
from difflib import SequenceMatcher

import fitz  # PyMuPDF
import olefile
from docx import Document
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

WORKDIR = os.path.dirname(os.path.abspath(__file__))
OCR_TXT_DIR = os.path.join(WORKDIR, "ocr", "txt")


def _norm(s):
    """Normalise un nom de fichier (minuscules, sans accents) pour l'appariement."""
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return s.lower().strip()


def resolve_path(workdir, fname):
    """Trouve le chemin réel d'un fichier en ignorant majuscules/accents."""
    target = _norm(fname)
    for entry in os.listdir(workdir):
        if _norm(entry) == target:
            return os.path.join(workdir, entry)
    for entry in glob.glob(os.path.join(workdir, "*.pdf")):
        if _norm(entry).endswith(target) or target in _norm(entry):
            return entry
    raise FileNotFoundError(fname)


# --- Définition ordonnée des sources ---------------------------------------
# Les épreuves sont classées par année (puis par ordre interne à l'année).
# Remarque 2022 : « ECN 2022.pdf » est le cahier complet (questions 1 à 190) ;
# le fichier « Ecn 2022 pharmacie clinique.pdf » en est un extrait concordant
# (pages des questions 149 à 190, dont la partie « pharmacie clinique »
# à partir de la question 151). Pour éviter tout doublon, le cahier complet
# est utilisé une seule fois, avec un sous-titre interne à la question 151 ;
# l'extrait reste cité en provenance dans les références finales.
# méthode : "ocr" (PDF scanné) | "natif" (PDF avec texte) | "doc" (.doc)
SOURCES = [
    {
        "year": 2022, "order": 10, "date_label": "2022",
        "title": "ECN 2022 — Épreuve complète",
        "subtitle": "Pharmacologie générale et pharmacie clinique",
        "file": "ECN 2022.pdf", "method": "ocr", "slug": "ecn2022",
        "provenance": "ECN 2022.pdf ; Ecn 2022 pharmacie clinique.pdf (extrait concordant)",
    },
    {
        "year": 2023, "order": 10, "date_label": "2023",
        "title": "ECN 2023 — Pharmacie (QCM)",
        "subtitle": "Filière pharmacie — cocher la réponse juste",
        "file": "ECN 2023.pdf", "method": "natif", "slug": None,
        "provenance": "ECN 2023.pdf",
    },
    {
        "year": 2023, "order": 20, "date_label": "2023",
        "title": "ECN 2023 — Pharmacie clinique",
        "subtitle": "Épreuve de pharmacie clinique",
        "file": "épreuve ECN 2023 clinique.pdf", "method": "ocr", "slug": "ecn2023clin",
        "provenance": "épreuve ECN 2023 clinique.pdf",
    },
    {
        "year": 2024, "order": 10, "date_label": "2024",
        "title": "ECN 2024 — Pharmacie clinique",
        "subtitle": "Épreuve de pharmacie clinique",
        "file": "ECN 2024 Pharmacie Clinique.pdf", "method": "ocr", "slug": "ecn2024pc",
        "provenance": "ECN 2024 Pharmacie Clinique.pdf",
    },
    {
        "year": 2024, "order": 20, "date_label": "2024",
        "title": "ECN 2024 — QCM de pharmacologie",
        "subtitle": "Questions à choix multiples (document texte)",
        "file": "ECN 2024.doc", "method": "doc", "slug": None,
        "provenance": "ECN 2024.doc",
    },
    {
        "year": 2025, "order": 10, "date_label": "Septembre 2025",
        "title": "ECN 2025 — Épreuve écrite de pharmacie",
        "subtitle": "150 QCM + épreuve pratique de pharmacie clinique (50 questions)",
        "file": "ECN 2025.pdf", "method": "ocr", "slug": "ecn2025",
        "provenance": "ECN 2025.pdf",
    },
]
SOURCES.sort(key=lambda s: (s["year"], s["order"]))


# ---------------------------------------------------------------------------
# Mise en forme Word — thème pharmacie (vert / blanc)
# ---------------------------------------------------------------------------
DOC_NAME = "Recueil d’épreuves ECN — Pharmacie clinique"
GREEN_DARK = RGBColor(0x0B, 0x4F, 0x2A)
GREEN = RGBColor(0x0E, 0x6B, 0x3C)
GREEN_MID = RGBColor(0x17, 0x8A, 0x50)
TEXT = RGBColor(0x21, 0x31, 0x2A)
MUTED = RGBColor(0x5F, 0x6F, 0x66)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
HEX_GREEN = "0E6B3C"
HEX_GREEN_DARK = "0B4F2A"
HEX_GREEN_LIGHT = "EAF4EC"
HEX_GREEN_PALE = "F4F9F4"
CONTENT_WIDTH_CM = 17.4


def _set_paragraph_shading(paragraph, fill):
    pPr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)


def _set_paragraph_border(paragraph, edge, color=HEX_GREEN, sz=12, space=6, val="single"):
    pPr = paragraph._p.get_or_add_pPr()
    borders = pPr.find(qn("w:pBdr"))
    if borders is None:
        borders = OxmlElement("w:pBdr")
        pPr.append(borders)
    el = OxmlElement(f"w:{edge}")
    el.set(qn("w:val"), val)
    el.set(qn("w:sz"), str(sz))
    el.set(qn("w:space"), str(space))
    el.set(qn("w:color"), color)
    borders.append(el)


def _set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def _set_table_borders(table, color=HEX_GREEN, sz=6):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.append(borders)


def _set_table_width(table, width_cm):
    tblPr = table._tbl.tblPr
    tblW = OxmlElement("w:tblW")
    tblW.set(qn("w:w"), str(int(width_cm * 567)))
    tblW.set(qn("w:type"), "dxa")
    tblPr.append(tblW)
    table.autofit = False


def _style_shading(style, fill):
    pPr = style.element.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    pPr.append(shd)


def _configure_styles(document):
    normal = document.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = TEXT
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.line_spacing = 1.12
    normal.paragraph_format.widow_control = True

    h1 = document.styles["Heading 1"]
    h1.font.name = "Calibri"
    h1.font.size = Pt(16)
    h1.font.bold = True
    h1.font.color.rgb = WHITE
    h1.paragraph_format.space_before = Pt(16)
    h1.paragraph_format.space_after = Pt(10)
    h1.paragraph_format.keep_with_next = True
    _style_shading(h1, HEX_GREEN)

    h2 = document.styles["Heading 2"]
    h2.font.name = "Calibri"
    h2.font.size = Pt(12.5)
    h2.font.bold = True
    h2.font.color.rgb = GREEN_DARK
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(6)
    h2.paragraph_format.keep_with_next = True
    _style_shading(h2, HEX_GREEN_LIGHT)

    h3 = document.styles["Heading 3"]
    h3.font.name = "Calibri"
    h3.font.size = Pt(11)
    h3.font.bold = True
    h3.font.color.rgb = GREEN
    h3.paragraph_format.space_before = Pt(8)
    h3.paragraph_format.space_after = Pt(4)
    h3.paragraph_format.keep_with_next = True


def _add_page_border(section):
    """Bordure verte autour de toutes les pages (effet classeur)."""
    sectPr = section._sectPr
    pgBorders = OxmlElement("w:pgBorders")
    pgBorders.set(qn("w:offsetFrom"), "page")
    pgBorders.set(qn("w:display"), "allPages")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "14")
        el.set(qn("w:space"), "24")
        el.set(qn("w:color"), HEX_GREEN)
        el.set(qn("w:shadow"), "0")
        pgBorders.append(el)
    pgMar = sectPr.find(qn("w:pgMar"))
    if pgMar is not None:
        sectPr.insert(list(sectPr).index(pgMar) + 1, pgBorders)
    else:
        sectPr.append(pgBorders)


def _add_page_field(paragraph):
    run = paragraph.add_run()
    run.font.name = "Calibri"
    run.font.size = Pt(9)
    run.font.bold = True
    run.font.color.rgb = GREEN
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = " PAGE "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t"); txt.text = "1"
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    r = run._r
    r.append(fld_begin); r.append(instr); r.append(fld_sep); r.append(txt); r.append(fld_end)
    return run


def _setup_header_footer(document):
    """En-tête discret et pied de page demandé : numéro de page à
    gauche, nom du document à droite (bordure verte en tête de pied)."""
    for section in document.sections:
        section.different_first_page_header_footer = True

        header = section.header
        hp = header.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hr = hp.add_run("Pharmacie clinique  •  ECN")
        hr.font.name = "Calibri"
        hr.font.size = Pt(8.5)
        hr.font.color.rgb = GREEN_MID
        hr.italic = True
        _set_paragraph_border(hp, "bottom", color="B9D8C2", sz=6, space=4)

        footer = section.footer
        fp = footer.paragraphs[0]
        fp.paragraph_format.tab_stops.add_tab_stop(
            Cm(CONTENT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.SPACES
        )
        fp.paragraph_format.space_before = Pt(2)
        _add_page_field(fp)
        fp.add_run("\t")
        nr = fp.add_run(DOC_NAME)
        nr.font.name = "Calibri"
        nr.font.size = Pt(8.5)
        nr.font.color.rgb = MUTED
        _set_paragraph_border(fp, "top", color=HEX_GREEN, sz=8, space=6)


_bookmark_counter = [0]


def _add_bookmark(paragraph, name):
    _bookmark_counter[0] += 1
    bid = str(_bookmark_counter[0])
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), bid)
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), bid)
    paragraph._p.append(start)
    paragraph._p.append(end)


def _add_hyperlink(paragraph, anchor, text, size=11, bold=False):
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("w:anchor"), anchor)
    hyperlink.set(qn("w:history"), "1")
    run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    if bold:
        rPr.append(OxmlElement("w:b"))
    color = OxmlElement("w:color"); color.set(qn("w:val"), HEX_GREEN_DARK); rPr.append(color)
    underline = OxmlElement("w:u"); underline.set(qn("w:val"), "single"); rPr.append(underline)
    sz_el = OxmlElement("w:sz"); sz_el.set(qn("w:val"), str(int(size * 2))); rPr.append(sz_el)
    run.append(rPr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    run.append(t)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)
    return hyperlink


def _add_cover(document, total_q, nb_exams):
    """Première de couverture sobre : croix verte (symbole officinal),
    titre, résumé encadré etrepères rapides. Aucune image."""
    for _ in range(2):
        document.add_paragraph()

    eyebrow = document.add_paragraph()
    eyebrow.alignment = WD_ALIGN_PARAGRAPH.CENTER
    eyebrow.paragraph_format.space_after = Pt(14)
    er = eyebrow.add_run("PHARMACOLOGIE  •  PHARMACIE CLINIQUE")
    er.font.name = "Calibri"
    er.font.size = Pt(10.5)
    er.bold = True
    er.font.color.rgb = GREEN_MID

    # Croix symbolique dans un carré vert (tableau 1 cellule, sans image)
    tbl = document.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_width(tbl, 2.3)
    tbl.columns[0].width = Cm(2.3)
    _set_table_borders(tbl, color="FFFFFF", sz=4)
    cell = tbl.cell(0, 0)
    cell.width = Cm(2.3)
    _set_cell_shading(cell, HEX_GREEN)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    cp = cell.paragraphs[0]
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp.paragraph_format.space_before = Pt(2)
    cp.paragraph_format.space_after = Pt(2)
    cr = cp.add_run("+")
    cr.font.name = "Calibri"
    cr.font.size = Pt(30)
    cr.bold = True
    cr.font.color.rgb = WHITE

    document.add_paragraph().paragraph_format.space_after = Pt(2)

    title = document.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title.paragraph_format.space_before = Pt(6)
    title.paragraph_format.space_after = Pt(2)
    tr = title.add_run("RECUEIL D’ÉPREUVES")
    tr.font.name = "Calibri"
    tr.font.size = Pt(30)
    tr.bold = True
    tr.font.color.rgb = GREEN_DARK

    subtitle = document.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.paragraph_format.space_after = Pt(10)
    sr = subtitle.add_run("ECN — Pharmacie clinique")
    sr.font.name = "Calibri"
    sr.font.size = Pt(17)
    sr.bold = True
    sr.font.color.rgb = GREEN

    rule = document.add_paragraph()
    rule.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rule.paragraph_format.space_before = Pt(2)
    rule.paragraph_format.space_after = Pt(14)
    _set_paragraph_border(rule, "bottom", color=HEX_GREEN, sz=18, space=1)

    # Résumé encadré
    box = document.add_table(rows=1, cols=1)
    box.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_width(box, CONTENT_WIDTH_CM)
    box.columns[0].width = Cm(CONTENT_WIDTH_CM)
    _set_table_borders(box, color=HEX_GREEN, sz=9)
    bcell = box.cell(0, 0)
    _set_cell_shading(bcell, HEX_GREEN_PALE)
    bp = bcell.paragraphs[0]
    bp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp.paragraph_format.space_before = Pt(4)
    bp.paragraph_format.space_after = Pt(4)
    br = bp.add_run(
        "Épreuves classées par année, de 2022 à 2025. Chaque énoncé est reproduit "
        "en texte intégral, éditable et recherchable, avec ses propositions. "
        "Un document propre, prêt pour la révision et l’entraînement."
    )
    br.font.name = "Calibri"
    br.font.size = Pt(11)
    br.font.color.rgb = TEXT

    document.add_paragraph().paragraph_format.space_after = Pt(4)

    # Repères rapides
    infos = [
        ("Période couverte", "2022 – 2025"),
        ("Épreuves classées", f"{nb_exams} épreuves, par ordre chronologique"),
        ("Questions regroupées", f"{total_q} questions"),
        ("Présentation", "Texte pur — questions en gras, propositions a) à e)"),
    ]
    itbl = document.add_table(rows=0, cols=2)
    itbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_width(itbl, CONTENT_WIDTH_CM)
    itbl.columns[0].width = Cm(5.6)
    itbl.columns[1].width = Cm(11.8)
    _set_table_borders(itbl, color=HEX_GREEN, sz=6)
    for label, value in infos:
        row = itbl.add_row()
        lc, vc = row.cells
        lc.width = Cm(5.6)
        vc.width = Cm(11.8)
        _set_cell_shading(lc, HEX_GREEN)
        _set_cell_shading(vc, HEX_GREEN_PALE)
        lp = lc.paragraphs[0]
        lr = lp.add_run(label)
        lr.font.name = "Calibri"; lr.font.size = Pt(10.5); lr.bold = True; lr.font.color.rgb = WHITE
        vp = vc.paragraphs[0]
        vr = vp.add_run(value)
        vr.font.name = "Calibri"; vr.font.size = Pt(10.5); vr.font.color.rgb = TEXT

    note = document.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    note.paragraph_format.space_before = Pt(16)
    nr2 = note.add_run("Document de révision — pharmacologie et pharmacie clinique")
    nr2.font.name = "Calibri"
    nr2.font.size = Pt(10.5)
    nr2.italic = True
    nr2.font.color.rgb = MUTED

    document.add_page_break()


def _toc_entry(document, anchor, text, right_text, indent_cm=0.0, bold=False):
    p = document.add_paragraph()
    p.paragraph_format.left_indent = Cm(indent_cm)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.tab_stops.add_tab_stop(
        Cm(CONTENT_WIDTH_CM - indent_cm), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS
    )
    _add_hyperlink(p, anchor, text, size=11, bold=bold)
    rr = p.add_run(f"\t{right_text}")
    rr.font.name = "Calibri"
    rr.font.size = Pt(10)
    rr.font.color.rgb = MUTED
    return p


def _add_toc(document, prepared):
    """Sommaire explicite et cliquable, généré depuis les épreuves."""
    document.add_heading("Sommaire", level=1)
    intro = document.add_paragraph()
    ir = intro.add_run(
        "Épreuves classées par année. Cliquez sur un titre pour ouvrir directement "
        "l’épreuve correspondante."
    )
    ir.font.size = Pt(10)
    ir.italic = True
    ir.font.color.rgb = MUTED
    intro.paragraph_format.space_after = Pt(10)

    for i, prep in enumerate(prepared):
        _toc_entry(
            document, f"toc_{i}", prep["title"],
            f"{prep['nb_q']} questions", bold=True,
        )
        # Sous-partie interne éventuelle (ex. pharmacie clinique 2022,
        # épreuve pratique 2025) : première question du bloc après le titre.
        sub_title = None
        count_after = 0
        seen_h2 = False
        for it in prep["items"]:
            if it[0] == "h2" and sub_title is None:
                sub_title = it[1]
                seen_h2 = True
            elif seen_h2 and it[0] == "q":
                count_after += 1
        if sub_title:
            _toc_entry(
                document, f"toc_{i}_sub", sub_title,
                f"{count_after} questions", indent_cm=0.8,
            )
    _toc_entry(document, "toc_refs", "Références — Liste des sources", "fin du volume", bold=True)

    note = document.add_paragraph()
    note.paragraph_format.space_before = Pt(10)
    _set_paragraph_shading(note, HEX_GREEN_PALE)
    _set_paragraph_border(note, "left", color=HEX_GREEN, sz=18, space=8)
    nr = note.add_run(
        "Le volet Navigation de Word (Ctrl+F, onglet Titres) liste également toutes "
        "les épreuves et permet de s’y déplacer rapidement."
    )
    nr.font.size = Pt(9.5)
    nr.italic = True
    nr.font.color.rgb = MUTED


def _add_references(document, prepared):
    """Liste des sources en fin de document : épreuves et provenances."""
    h = document.add_heading("Références — Liste des sources", level=1)
    h.paragraph_format.page_break_before = True
    _add_bookmark(h, "toc_refs")

    table = document.add_table(rows=1, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _set_table_width(table, CONTENT_WIDTH_CM)
    table.columns[0].width = Cm(6.4)
    table.columns[1].width = Cm(11.0)
    _set_table_borders(table, color=HEX_GREEN, sz=6)

    hdr = table.rows[0].cells
    for cell, txt in zip(hdr, ["Épreuve", "Source / provenance"]):
        _set_cell_shading(cell, HEX_GREEN)
        p = cell.paragraphs[0]
        r = p.add_run(txt)
        r.font.name = "Calibri"; r.font.size = Pt(10.5); r.bold = True; r.font.color.rgb = WHITE
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    for idx, prep in enumerate(prepared):
        row = table.add_row().cells
        fill = "FFFFFF" if idx % 2 == 0 else HEX_GREEN_LIGHT
        c0, c1 = row
        for cell in (c0, c1):
            _set_cell_shading(cell, fill)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p0 = c0.paragraphs[0]
        r0 = p0.add_run(prep["title"])
        r0.font.name = "Calibri"; r0.font.size = Pt(10.5); r0.bold = True; r0.font.color.rgb = GREEN_DARK
        p1 = c1.paragraphs[0]
        r1 = p1.add_run(prep["provenance"])
        r1.font.name = "Calibri"; r1.font.size = Pt(10.5); r1.font.color.rgb = TEXT
    return table


# ---------------------------------------------------------------------------
# Extraction du texte d'un .doc (document mono-pièce, texte UTF-16LE)
# ---------------------------------------------------------------------------
def extract_doc_text(path):
    ole = olefile.OleFileIO(path)
    wd = ole.openstream("WordDocument").read()
    fcMin = struct.unpack("<I", wd[0x18:0x1C])[0]
    fcMac = struct.unpack("<I", wd[0x1C:0x20])[0]
    seg = wd[fcMin:fcMac]
    text = seg.decode("utf-16-le", errors="ignore")
    ole.close()
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return text


# ---------------------------------------------------------------------------
# Nettoyage et restructuration du texte (OCR ou natif)
# ---------------------------------------------------------------------------
# Artefacts OCR fréquents en début/fin de ligne (tampons, marges scannées)
_TRAILING_JUNK = re.compile(r"(\s+[\|\}\{\]\[©ª~§$%+;,:•·*#^¨`’‘]{1,3})+$")
_LEADING_JUNK = re.compile(r"^[\s\|\}>\-;:,•·*#^<«»\"'’‘\+_]{1,3}(?=[A-Za-zÀ-ÿ0-9])")
_CAMSCANNER = re.compile(r"camscanner", re.IGNORECASE)


def clean_line(line):
    # Supprime les caractères de contrôle incompatibles avec XML (artefacts OCR)
    line = "".join(
        c for c in line
        if c == "\t" or (ord(c) >= 32 and ord(c) != 0x7F and ord(c) not in (0xFFFE, 0xFFFF))
    )
    line = line.strip()
    # Filigrane récurrent des scans ECN 2025 (« Le PDF (6967…) »), parfois
    # soudé à la première ligne de la page.
    line = re.sub(r"\s*Le PDF\s*\([^)]*\)\s*", " ", line, flags=re.IGNORECASE)
    line = _TRAILING_JUNK.sub("", line)
    line = _LEADING_JUNK.sub("", line)
    line = re.sub(r"\s+", " ", line).strip()
    return line


def is_noise(line):
    """Filtre les lignes d'artefacts (tampons, restes de scan)."""
    if not line:
        return True
    if _CAMSCANNER.search(line):
        return True
    if re.search(r"ace\s*scanner|scanned\s+with|scann[ée]\s+avec", line, re.IGNORECASE):
        return True
    alnum = sum(1 for c in line if c.isalnum())
    if alnum <= 2:
        return True
    if alnum / max(len(line), 1) < 0.35 and len(line) < 40:
        return True
    return False


# Corrections terminologiques appliquées au texte restructuré. Il s'agit
# uniquement de confusions OCR récurrentes et sans ambiguïté (espèces
# bactériennes, médicaments, mots coupés par la reconnaissance) : aucune
# correction de fond n'est inventée.
_TEXT_FIXES = [
    (r"l['’]amni\s+ces\s+groupes", "Parmi ces groupes"),
    (r"\bun\s+oaladic\b", "Une maladie"),
    (r"\bgi\s+un\s+seul\b", "si un seul"),
    (r"\bcarvotype\b", "caryotype"),
    (r"\bsecong\s+messager\b", "second messager"),
    (r"\bneur[nm]-médiateurs\b", "neuro-médiateurs"),
    (r"\bmembrannaires\b", "membranaires"),
    (r"\bmembranares\b", "membranaires"),
    (r"\bpincides\b", "glucides"),
    (r"\bdifférencintion\b", "différenciation"),
    (r"\bdex\s+médicaments\b", "Des médicaments"),
    (r"\banticoms\b", "anticorps"),
    (r"\banticomps\b", "anticorps"),
    (r"\batrêtée\b", "arrêtée"),
    (r"\brelais\s+héparin\b", "relais héparine"),
    (r"\bvancomyeine\b", "vancomycine"),
    (r"\bincestueusé\b", "incestueuse"),
    (r"\bAzythromycine\b", "Azithromycine"),
    (r"\bsymptomes\b", "symptômes"),
    (r"\(?mmunodéprimé\b", "immunodeprimé"),
    (r"\bKlebsiclla\b", "Klebsiella"),
    (r"\bKlcbsiclla\b", "Klebsiella"),
    (r"\bpneumoniac\b", "pneumoniae"),
    (r"\bpheumoniae\b", "pneumoniae"),
    (r"\bpncumoniae\b", "pneumoniae"),
    (r"\bcaruginosa\b", "aeruginosa"),
    (r"\bcamginosa\b", "aeruginosa"),
    (r"\banti-À\b", "anti-A"),
    (r"\banti\s+([ABH])\b", r"anti-\1"),
    (r"\bintra\s+veineuse\b", "intraveineuse"),
    (r"\bintra\s+musculaire\b", "intramusculaire"),
    (r"\bintra\s+articulaire\b", "intra-articulaire"),
    (r"\bDu\s+durée\b", "De la durée"),
    (r"\bhepatite\b", "hépatite"),
    (r"\bHypertensions? artérielles\b", "Hypertension artérielle"),
    (r"\bct\s+intéricur\b", "et intérieur"),
    (r"\bde\s+Ja\s+ccllol\b", "de la cellule"),
    (r"\bDiurèseexcessive\b", "Diurèse excessive"),
    (r"\blus\s+récepteurs\b", "Les récepteurs"),
    (r"^[a-eA-E€©]\s*:\s+", ""),
    (r"([A-Za-zÀ-ÿ])- ([a-zà-ÿ])", r"\1\2"),
    (r"([A-Za-zÀ-ÿ]):([a-zà-ÿ])", r"\1\2"),
]
_TEXT_FIXES_RE = [
    (re.compile(pat, re.IGNORECASE), repl) for pat, repl in _TEXT_FIXES
]


def fix_text(text):
    """Nettoie un énoncé/proposition restructuré (espaces, ponctuation,
    confusions OCR récurrentes)."""
    if not text:
        return ""
    s = text
    s = s.replace("á", "à").replace("ė", "é").replace("ę", "é")
    for pat, repl in _TEXT_FIXES_RE:
        s = pat.sub(repl, s)
    s = re.sub(r"\s+", " ", s).strip()
    s = s.strip(" |}¦")
    s = re.sub(r"(\s+[\|\}\{±²³µ¶·¸¹º»¼½¾]{1,3})+$", "", s).strip()
    s = re.sub(r"\s+([,.%])", r"\1", s)
    s = re.sub(r"\(\s+", "(", s)
    s = re.sub(r"\s+\)", ")", s)
    # Minuscule après « second » si la ligne suivante commençait par une majuscule
    s = re.sub(r"\bsecond\s+Messager\b", "second messager", s)
    return s.strip()


# Confusions OCR fréquentes pour les chiffres des numéros de questions
_CONFUSE = {
    "l": "1", "I": "1", "|": "1", "i": "1",
    "O": "0", "o": "0",
    "S": "5", "s": "5",
    "B": "8", "&": "8",
    "g": "9", "q": "9",
    "é": "6", "è": "6", "€": "6",
    "K": "8", "R": "8",
}
# Début de ligne numéroté tolérant : artéfacts en tête (« à », « « »…),
# chiffres espacés ou séparés par des tirets (« 1 5-4- » pour 154).
_NUM_BLOB_RE = re.compile(
    r"^[^0-9A-Za-zÀ-ÿ]{0,4}\s*(?:[àÀ«»][\s]{0,2})?"
    r"([0-9lIO][0-9lIOoSsBgqRKrkqéè€&i\s\.\-]{0,7})\s*[-–—._:]\s*(.*)$"
)
_Q_ALONE = re.compile(r"^(\d{1,3})\s*[-–—._:]?$")
_O_RE = re.compile(r"^(?:[0-9]{1,2}\s+)?([A-Za-z€©¢¤]{1,2}|[0-9])\s*[\)\.\-–\}]\s*(.+)$")
_O_GARBLE = {"ce", "ve", "dy", "ec", "€", "©"}


def _num_candidates(blob):
    """Valeurs candidates d'un jeton numérique OCR (!= lectures possibles)."""
    core = re.sub(r"[\s.\-]", "", blob)
    cands = []
    mapped = "".join(_CONFUSE.get(ch, ch) for ch in core)
    if mapped.isdigit():
        cands.append(int(mapped))
    digits = "".join(ch for ch in core if ch.isdigit())
    if digits and int(digits) not in cands:
        cands.append(int(digits))
    m = re.match(r"\d+", core)
    if m and int(m.group()) not in cands:
        cands.append(int(m.group()))
    return [c for c in cands if 1 <= c <= 400]


def extract_num(line):
    """Extrait un éventuel numéro de question en début de ligne.
    Retourne (candidats, reste) ou None."""
    m = _NUM_BLOB_RE.match(line)
    if not m:
        return None
    cands = _num_candidates(m.group(1))
    if not cands:
        return None
    return cands, m.group(2).strip()


def _choose_num(cands, last_q, complete):
    """Choisit le numéro de question le plus plausible, ou None si le
    jeton OCR n'est pas fiable (le libellé sera alors omis, sans
    désynchroniser la suite)."""
    if last_q is None:
        return min(cands)
    expected = last_q + 1
    if expected in cands:
        return expected
    fwd = [c for c in cands if c > last_q]
    if fwd and complete and min(fwd) - last_q <= 3:
        return min(fwd)
    return None


def match_option(line, opt_count):
    """Détecte une proposition. Retourne (lettre, texte) avec lettre
    réattribuée séquentiellement (a, b, c, d, e) pour corriger les
    marqueurs mal reconnus par l'OCR (€, ©, chiffres…)."""
    if opt_count >= 5:
        return None
    m = _O_RE.match(line)
    token = rest = None
    if m:
        token, rest = m.groups()
    elif opt_count > 0:
        # Marqueur sans séparateur (ex. « © 25% », « e- » mal reconnu)
        m2 = re.match(r"^([€©]|[a-eA-E])\s{1,2}(.+)$", line)
        if m2:
            token, rest = m2.group(1), m2.group(2)
    if token is None:
        return None
    tok = token.lower()
    if opt_count == 0:
        # Hors contexte de proposition : exiger un marqueur plausible.
        # Un marqueur d'une seule lettre suivi d'un séparateur (ex. « n) »
        # pour « a) » mal reconnu) est accepté : en début de ligne, après
        # un énoncé, il ne peut guère s'agir d'autre chose.
        if len(tok) == 2 and tok not in _O_GARBLE:
            return None
        if len(tok) == 1 and not (tok.isalpha() or tok in "€©¢¤19"):
            return None
    letter = "abcde"[opt_count]
    rest = rest.lstrip(") ").strip()
    return letter, rest


def _join(prev, cur):
    """Joint une ligne de continuation (gère la césure sur un tiret)."""
    if prev.endswith("-") and cur and cur[0].islower():
        return prev[:-1] + cur
    return prev + " " + cur


def _strip_accents(s):
    s = unicodedata.normalize("NFD", s)
    return "".join(c for c in s if unicodedata.category(c) != "Mn").lower()


def _is_cover_text(text):
    """Vrai pour les blocs de page de garde (instructions du cahier),
    à ne jamais promouvoir en question."""
    return bool(
        re.search(
            r"COMPORTE\s+\d+\s+QUESTIONS|QUESTION BOOKLET|ANSWER SHEET|"
            r"FEUILLE[- ]REPONSE|EXAMEN NATIONAL|RECEIPT|SURNAME",
            text,
            re.IGNORECASE,
        )
    )


def _section_header(line):
    """Détecte un titre d'épreuve interne au cahier (ex. passage à la
    pharmacie clinique dans le cahier 2022) ou une instruction autonome.
    Retourne ('h2', texte) / ('instr', texte) ou None."""
    n = _strip_accents(line).strip(" .:-")
    if re.search(r"\bcas clinique\s*\d+\s*:", n):
        return ("p", line.strip())
    if re.search(r"examen national de synth", n):
        return ("h2", "Épreuve pratique — Pharmacie clinique (50 questions)")
    m = re.search(r"epreuve de pharmacie clinique\s*(20\d\d)?", n)
    if m:
        year = m.group(1)
        label = f"Pharmacie clinique — ECN {year}" if year else "Pharmacie clinique"
        return ("h2", label)
    if n in {
        "choisir la reponse juste", "choisissez la reponse juste",
        "cocher la reponse juste", "cocher la bonne reponse",
    }:
        return ("instr", "Choisir la réponse juste")
    return None


def _looks_like_stem_start(line):
    """Vrai si la ligne peut ouvrir un nouvel énoncé (et non poursuivre
    la dernière proposition). Les suites de proposition commencent le
    plus souvent par une minuscule ; un énoncé dont l'initiale a été
    rognée par le scan reste reconnaissable à ses mots interrogatifs."""
    if not line:
        return False
    if line[:1].isupper() or line[:1].isdigit():
        return True
    low = line.lower()
    if re.match(r"^(l['’]|parmi|concernant|lequel|laquelle|quel|quelle|quels)\b", low):
        return True
    if re.search(r"\b(parmi|lequel|laquelle|quel est|quelle est|concernant)\b", low):
        if "?" in line or ":" in line or len(line) > 75:
            return True
    return False


def _split_embedded_options(text, first_idx):
    """Sépare les propositions fusionnées sur une même ligne OCR
    (« a) … b) … c) … »). Retourne la liste des textes découpés."""
    parts = []
    cur = text
    idx = first_idx
    while idx < 4:
        nxt = "abcde"[idx + 1]
        # Marqueur attendu, ou sa forme OCR dégradée (€, ©, «, ce, ec…)
        m = re.search(
            r"\s+(?:" + nxt + r"|[€©«»]|ce|ec|ve|dy)\s*[\)\.\-]\s+", cur, re.IGNORECASE
        )
        if not m:
            break
        parts.append(cur[: m.start()].strip())
        cur = cur[m.end():].strip()
        idx += 1
    parts.append(cur)
    return [p for p in parts if p]


def parse_pages(pages):
    """Structure les textes de pages en items typés.

    Retourne (items, nb_questions) où chaque item est un tuple :
      ('page', n°page) | ('p', texte, page) | ('h2', texte, page) |
      ('instr', texte, page) | ('q', num|None, texte, page) |
      ('o', lettre, texte, page)
    Les pages peuvent être une liste de textes (numérotation 1..n) ou de
    couples (n° de page source, texte).
    """
    items = []
    last_q = None
    pending_num = None
    cur_q = None          # [num, texte, page]
    cur_opts = []         # [[lettre, texte, page], ...]
    q_lines = 0           # nombre de lignes accumulées dans la question
    preamble = []         # [texte, page]

    def flush_preamble():
        nonlocal preamble
        if preamble:
            items.append(("p", preamble[0][0], preamble[0][1]))
            preamble = []

    def flush_question():
        nonlocal cur_q, cur_opts, q_lines
        if cur_q is not None:
            items.append(("q", cur_q[0], cur_q[1], cur_q[2]))
            expanded = []
            for _letter, text, pg in cur_opts:
                for piece in _split_embedded_options(text, len(expanded)):
                    if len(expanded) < 5:
                        expanded.append(["abcde"[len(expanded)], piece, pg])
                    elif expanded:
                        expanded[-1][1] = _join(expanded[-1][1], piece)
            for letter, text, pg in expanded:
                items.append(("o", letter, text, pg))
        cur_q = None
        cur_opts = []
        q_lines = 0

    def start_question(num, text, pg):
        nonlocal last_q, cur_q, q_lines
        flush_preamble()
        flush_question()
        if num is not None and (last_q is None or num > last_q):
            last_q = num
        cur_q = [num, text, pg]
        q_lines = 1

    def append_option(text, pg):
        nonlocal q_lines
        flush_preamble()
        if len(cur_opts) < 5:
            cur_opts.append(["abcde"[len(cur_opts)], text, pg])
        elif cur_opts:
            cur_opts[-1][1] = _join(cur_opts[-1][1], text)

    norm_pages = []
    for i, entry in enumerate(pages, start=1):
        if isinstance(entry, tuple):
            norm_pages.append(entry)
        else:
            norm_pages.append((i, entry))

    for page_idx, raw in norm_pages:
        # Un texte d'attente (couverture) ne doit pas traverser les pages :
        # sinon la 1re question sans numéro hérite de la page de garde.
        if cur_q is None and preamble:
            flush_preamble()
        for raw_line in raw.splitlines():
            line = clean_line(raw_line)

            # Numéro seul sur sa ligne (ex. texte natif ECN 2024 PC) :
            # à tester AVANT le filtre anti-bruit (1 seul caractère)
            m_alone = _Q_ALONE.match(line)
            if m_alone:
                pending_num = int(m_alone.group(1))
                continue
            if is_noise(line):
                continue

            complete = cur_q is not None and len(cur_opts) == 5
            ext = extract_num(line)
            expected = last_q + 1 if last_q is not None else None

            # Titre d'épreuve interne / instruction autonome : ne doit
            # jamais être collé à la proposition précédente.
            hdr = _section_header(line)
            if hdr is not None:
                pending_num = None
                flush_preamble()
                flush_question()
                if hdr[0] == "h2":
                    last_q = None
                items.append((hdr[0], hdr[1], page_idx))
                continue

            # Cas particulier : numéro seul sur la ligne précédente
            if pending_num is not None:
                pend, pending_num = pending_num, None
                if ext and pend in ext[0]:
                    pass  # le numéro est confirmé par la ligne courante
                elif (
                    cur_q is None
                    and preamble
                    and len(preamble[0][0]) <= 260
                    and not _is_cover_text(preamble[0][0])
                    and preamble[0][0][-1:] in ".!?"
                    and line[:1].isupper()
                ):
                    # Le nombre seul était en fait le marqueur de la
                    # première proposition, sans numéro de question lu :
                    # le texte en attente devient la question.
                    qtext, qpg = preamble.pop(0)
                    cur_q = [None, qtext, qpg]
                    q_lines = 1
                    append_option(ext[1] if ext else line, page_idx)
                    continue
                elif last_q is None or pend >= last_q + 1 or complete:
                    if last_q is None:
                        label = pend
                    elif pend == expected or (complete and pend - last_q <= 3):
                        label = pend
                    else:
                        label = None
                    text = ext[1] if ext and pend not in ext[0] else line
                    if ext and pend in ext[0]:
                        text = ext[1]
                    start_question(label, text, page_idx)
                    continue
                # sinon : le numéro seul était un artefact, on continue

            # Ligne commençant par un numéro ?
            if ext is not None:
                cands, rest = ext
                chosen = _choose_num(cands, last_q, complete)
                if cur_q is None:
                    start_question(min(cands) if last_q is None else chosen, rest, page_idx)
                elif complete:
                    start_question(chosen, rest, page_idx)
                elif expected is not None and expected in cands:
                    start_question(expected, rest, page_idx)
                elif cands and last_q is not None and max(cands) <= last_q and len(cur_opts) < 5:
                    # Numéro d'option mal reconnu (ex. « 9- » pour b)
                    append_option(rest, page_idx)
                elif len(cur_opts) >= 3 and expected is not None and min(cands) < expected:
                    append_option(rest, page_idx)
                else:
                    start_question(chosen, rest, page_idx)
                continue

            # Proposition ?
            if cur_q is not None:
                mo = match_option(line, len(cur_opts))
                if mo is not None:
                    append_option(mo[1], page_idx)
                    continue

            # Proposition sans marqueur lisible (marqueur circled/gribouillé
            # au scan) : après au moins une proposition, une ligne qui
            # commence par une majuscule et ne peut pas poursuivre la
            # précédente (pas de virgule/tiret en fin) est la suivante.
            if (
                cur_q is not None
                and 1 <= len(cur_opts) < 5
                and line[:1].isupper()
                and len(line) <= 120
                and len(cur_opts[-1][1]) <= 75
                and cur_opts[-1][1][-1:] not in ",;-("
                and not re.match(
                    r"^(laquelle|lequel|quel|quelle|quels|lesquels)\b", line.lower()
                )
            ):
                append_option(line, page_idx)
                continue

            # Première question sans numéro lu : le texte accumulé en
            # préambule se termine par une ponctuation et la ligne
            # courante (majuscule) est sa première proposition.
            if (
                cur_q is None
                and preamble
                and len(preamble[0][0]) <= 260
                and not _is_cover_text(preamble[0][0])
                and preamble[0][0][-1:] in ".!?"
                and line[:1].isupper()
                and len(line) <= 150
            ):
                qtext, qpg = preamble.pop(0)
                cur_q = [None, qtext, qpg]
                q_lines = 1
                append_option(line, page_idx)
                continue

            # Nouvelle question sans numéro fiable : bloc précédent complet
            # (5 propositions) et ligne qui ne peut pas être une suite.
            if (
                complete
                and cur_opts[-1][1][-1:] not in ",;"
                and _looks_like_stem_start(line)
            ):
                start_question(None, line, page_idx)
                continue

            # Repli pour pages sans marqueurs (marge rognée au scan) :
            # après une question déjà multiligne, une ligne courte est
            # probablement la première proposition.
            if (
                cur_q is not None
                and not cur_opts
                and q_lines >= 2
                and len(line) <= 62
                and not re.match(
                    r"^(laquelle|lequel|quel|quelle|quels|lesquels)\b", line.lower()
                )
                and (cur_q[1][-1:] in ".!?:)" or len(line) <= 45)
            ):
                append_option(line, page_idx)
                continue

            # Ligne de continuation
            if cur_opts:
                cur_opts[-1][1] = _join(cur_opts[-1][1], line)
            elif cur_q is not None:
                cur_q[1] = _join(cur_q[1], line)
                q_lines += 1
            else:
                if preamble:
                    preamble[0][0] = _join(preamble[0][0], line)
                else:
                    preamble.append([line, page_idx])

    flush_preamble()
    flush_question()
    items = _finalize_items(items)

    # Insertion des marqueurs de page avant le premier item de chaque page
    out = []
    seen_pages = set()
    nb_q = 0
    for it in items:
        pg = it[-1]
        if pg not in seen_pages:
            seen_pages.add(pg)
            out.append(("page", pg))
        if it[0] == "q":
            nb_q += 1
        out.append(it)
    return out, nb_q


def _finalize_items(items):
    """Post-traitement des items structurés :
    - correction orthographique/OCR du texte (fix_text) ;
    - suppression des préambules de couverture avant la 1re question ;
    - complétion de la numérotation des questions lorsque le numéro
      d'origine n'a pas été lu (séquence déduite des voisines).
    """
    cleaned = []
    for it in items:
        kind = it[0]
        if kind == "q":
            _, num, text, pg = it
            text = fix_text(text)
            if text:
                cleaned.append(("q", num, text, pg))
        elif kind == "o":
            _, letter, text, pg = it
            text = fix_text(text)
            if text:
                cleaned.append(("o", letter, text, pg))
        elif kind in ("p", "h2", "instr"):
            text = fix_text(it[1])
            if kind == "p" and (
                len(text) > 420
                or _is_cover_text(text)
                or re.search(r"PRENOM|RECEIPT", text, re.IGNORECASE)
            ):
                continue
            if text:
                cleaned.append((kind, text, it[2]))
    items = cleaned

    # Fusionne les paragraphes de contexte consécutifs (ex. amorce de
    # cas clinique en deux lignes OCR).
    merged = []
    for it in items:
        if it[0] == "p" and merged and merged[-1][0] == "p":
            merged[-1] = ("p", _join(merged[-1][1], it[1]), merged[-1][2])
        else:
            merged.append(it)
    items = merged

    # Supprime tout ce qui précède la première question (pages de garde,
    # en-têtes bilingues scannés, instructions générales déjà reprises
    # dans l'introduction de la section).
    first_q = next((i for i, it in enumerate(items) if it[0] == "q"), None)
    if first_q is None:
        return items
    items = items[first_q:]

    # Écarte les groupes parasites des pages illustrées (labels de
    # schémas OCRisés : énoncé et propositions très courts et illisibles).
    def _group_ranges(seq):
        pos = [i for i, it in enumerate(seq) if it[0] == "q"]
        ranges = []
        for k, qi in enumerate(pos):
            end = pos[k + 1] if k + 1 < len(pos) else len(seq)
            ranges.append((qi, end))
        return ranges

    drop_idx = set()
    for qi, end in _group_ranges(items):
        stem = items[qi][2]
        opts_text = "".join(it[2] for it in items[qi + 1:end] if it[0] == "o")
        if len(stem) < 30 and len(opts_text) < 70 and not stem.endswith(("?", "est", "sont")):
            drop_idx.update(range(qi, end))
        if _is_cover_text(stem):
            drop_idx.update(range(qi, end))
    if drop_idx:
        items = [it for i, it in enumerate(items) if i not in drop_idx]

    # Dernière « question » commençant par un marqueur de proposition :
    # il s'agit de la suite de la question précédente (page finale).
    ranges = _group_ranges(items)
    if len(ranges) >= 2:
        qi, end = ranges[-1]
        if end == qi + 1 and re.match(r"^([a-e€©]|[0-9]{1,2})\s*[\)\.\-]", items[qi][2]):
            last_text, last_pg = items[qi][2], items[qi][3]
            items = items[:qi]
            items.append(("o", "e", re.sub(r"^[^)]*\)\s*|^[^.\-]*[-.]\s*", "", last_text), last_pg))

    # Plafonne chaque question à 5 propositions (fusion du surplus
    # dans la cinquième).
    capped = []
    run_opts = 0
    for it in items:
        if it[0] == "q":
            run_opts = 0
            capped.append(it)
        elif it[0] == "o" and run_opts >= 5:
            for j in range(len(capped) - 1, -1, -1):
                if capped[j][0] == "o":
                    capped[j] = ("o", capped[j][1], _join(capped[j][2], it[2]), capped[j][3])
                    break
        else:
            if it[0] == "o":
                run_opts += 1
            capped.append(it)
    items = capped

    # Nombre de propositions par question, pour compléter les numéros.
    q_positions = [i for i, it in enumerate(items) if it[0] == "q"]
    opt_counts = []
    for pos, qi in enumerate(q_positions):
        end = q_positions[pos + 1] if pos + 1 < len(q_positions) else len(items)
        opt_counts.append(sum(1 for it in items[qi + 1:end] if it[0] == "o"))

    assigned = []
    for pos, qi in enumerate(q_positions):
        num = items[qi][1]
        assigned.append(num)
    # Remplissage depuis le voisin connu suivant (début de cahier).
    for pos in range(len(assigned)):
        if assigned[pos] is None:
            for nxt in range(pos + 1, len(assigned)):
                if assigned[nxt] is not None:
                    cand = assigned[nxt] - (nxt - pos)
                    if cand >= 1:
                        assigned[pos] = cand
                    break
    last = None
    prev_complete = False
    for pos, qi in enumerate(q_positions):
        # Un sous-titre d'épreuve interne peut recommencer une série
        # de numérotation (ex. cahier pratique après les 150 QCM 2025).
        range_start = q_positions[pos - 1] + 1 if pos > 0 else 0
        if any(items[k][0] == "h2" for k in range(range_start, qi)):
            last = None
            prev_complete = False
        num = assigned[pos]
        if num is None and last is not None:
            num = last + 1
        elif num is not None and last is not None and num <= last:
            num = last + 1 if prev_complete else None
        if num is not None and (last is None or num > last):
            last = num
        prev_complete = opt_counts[pos] == 5
        if num != items[qi][1]:
            items[qi] = ("q", num, items[qi][2], items[qi][3])
    return items


def _looks_like_question(line):
    """Score heuristique « ligne d'énoncé » pour le fichier .doc."""
    s = 0
    if len(line) > 85:
        s += 2
    elif len(line) > 60:
        s += 1
    if line.endswith(("?", ":")):
        s += 2
    low = line.lower()
    if re.search(r"\b(quel|quelle|lequel|laquelle|lesquels|parmi|concernant|cocher|cochez|indiquer)\b", low):
        s += 1
    if re.search(r"(juste|exacte|fausse)\s*$", low):
        s += 1
    if len(line) < 40:
        s -= 2
    if line[:1].islower():
        s -= 2
    return s


def parse_doc(text):
    """Structure le texte du .doc : le fichier enchaîne les lignes
    (1 énoncé + 5 propositions par question, sans lignes vides).
    Segmentation séquentielle : après 5 propositions, la ligne
    suivante démarre une nouvelle question."""
    lines = []
    for ln in text.split("\n"):
        c = clean_line(ln)
        if c and not is_noise(c):
            lines.append(c)

    def is_q_continuation(prev, line):
        if line[:1].islower():
            return True
        if prev[-1:] not in ".!?:)" and len(line) > 80 and _looks_like_question(line) < 3:
            return True
        return False

    groups = []
    qlines = []
    opts = []

    def flush():
        nonlocal qlines, opts
        if qlines:
            groups.append((qlines, opts))
        qlines, opts = [], []

    for line in lines:
        if not qlines:
            qlines = [line]
            continue
        if len(opts) < 5:
            if not opts and is_q_continuation(qlines[-1], line):
                qlines.append(line)
            else:
                opts.append(line)
        else:
            # 5 propositions relevées : suite de la 5e ou nouvelle question
            if line[:1].islower() and opts[-1][-1:] not in ".!?":
                opts[-1] = _join(opts[-1], line)
            else:
                flush()
                qlines = [line]
    flush()

    items = []
    for gi, (ql, ol) in enumerate(groups):
        if gi == 0:
            items.append(("page", 1))
        items.append(("q", gi + 1, " ".join(ql), 1))
        for i, opt in enumerate(ol[:5]):
            items.append(("o", "abcde"[i], opt, 1))
    return _finalize_items(items), len(groups)


# ---------------------------------------------------------------------------
# Récupération du texte par source
# ---------------------------------------------------------------------------
def _norm_tokens(text):
    s = _strip_accents(text)
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip().split()


def _page_quality(text):
    """Score de lisibilité d'une page OCR (plus haut = plus propre)."""
    if not text.strip():
        return -1.0
    tokens = text.split()
    if not tokens:
        return -1.0
    bad = 0
    for tok in tokens:
        if len(tok) == 1 and tok.isalpha():
            bad += 1
        elif re.search(r"[€©¢¤¦§¨°±²³´µ¶·¸¹º¼½¾¿×÷Þßðøæœ\{\}<>\\^_`~|]", tok):
            bad += 1
    symbols = sum(1 for c in text if not (c.isalnum() or c.isspace() or c in "',.;:!?()%-’"))
    return 1.0 - bad / len(tokens) - 2.0 * symbols / max(len(text), 1)


def _dedupe_pages(pages):
    """Supprime les pages adjacentes quasi identiques (même feuille
    scannée deux fois, glissée dans le PDF). La copie la plus lisible
    est conservée, avec son numéro de page source d'origine."""
    kept = []
    kept_tokens = []
    for pageno, text in pages:
        toks = _norm_tokens(text)
        if kept and toks and kept_tokens[-1]:
            ratio = SequenceMatcher(None, kept_tokens[-1], toks).ratio()
            if ratio >= 0.45:
                if _page_quality(text) > _page_quality(kept[-1][1]):
                    kept[-1] = (pageno, text)
                    kept_tokens[-1] = toks
                continue
        kept.append((pageno, text))
        kept_tokens.append(toks)
    return kept


def source_pages(fname, method, slug):
    """Retourne la liste des (n° de page source, texte) après
    dédoublonnage des pages répétées."""
    if method == "ocr":
        files = sorted(glob.glob(os.path.join(OCR_TXT_DIR, f"{slug}_p*.txt")))
        if not files:
            raise FileNotFoundError(
                f"Aucun texte OCR pour {slug} — lancer ocr/render_pages.py "
                f"puis ocr/ocr_batch.mjs"
            )
        pages = []
        for f in files:
            m = re.search(r"_p(\d+)\.txt$", f)
            pageno = int(m.group(1)) if m else len(pages) + 1
            pages.append((pageno, open(f, encoding="utf-8").read()))
        return _dedupe_pages(pages)
    # natif : couche de texte du PDF
    path = resolve_path(WORKDIR, fname)
    doc = fitz.open(path)
    pages = []
    for i in range(doc.page_count):
        pages.append((i + 1, doc[i].get_text()))
    doc.close()
    return _dedupe_pages(pages)


# ---------------------------------------------------------------------------
# Rendu Word (texte pur, aucune image) — thème pharmacie vert / blanc
# ---------------------------------------------------------------------------
def add_items(document, items, show_page_markers=True, subhead_bookmark=None):
    seen_question = False
    opt_index = 0
    bookmark_done = False
    for it in items:
        kind = it[0]
        if kind == "page":
            if not show_page_markers:
                continue
            p = document.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(6)
            p.paragraph_format.keep_with_next = True
            _set_paragraph_border(p, "bottom", color="B9D8C2", sz=6, space=4)
            run = p.add_run(f"Page source {it[1]}")
            run.font.name = "Calibri"
            run.font.size = Pt(8.5)
            run.font.color.rgb = GREEN_MID
            run.italic = True
            run.font.all_caps = True
        elif kind == "p":
            if not seen_question:
                continue
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(it[1])
            run.font.size = Pt(10)
            run.italic = True
            run.font.color.rgb = MUTED
        elif kind == "h2":
            if not seen_question:
                continue
            h = document.add_heading(it[1], level=2)
            h.paragraph_format.page_break_before = False
            if subhead_bookmark and not bookmark_done:
                _add_bookmark(h, subhead_bookmark)
                bookmark_done = True
        elif kind == "instr":
            if not seen_question:
                continue
            p = document.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(8)
            _set_paragraph_shading(p, HEX_GREEN_LIGHT)
            run = p.add_run(it[1])
            run.font.name = "Calibri"
            run.font.size = Pt(10)
            run.bold = True
            run.font.color.rgb = GREEN_DARK
        elif kind == "q":
            _, num, text, _pg = it
            seen_question = True
            opt_index = 0
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.left_indent = Cm(0.15)
            _set_paragraph_shading(p, HEX_GREEN_PALE)
            _set_paragraph_border(p, "left", color=HEX_GREEN, sz=24, space=8)
            if num is not None:
                nr = p.add_run(f"{num} — ")
                nr.font.name = "Calibri"
                nr.font.size = Pt(11)
                nr.bold = True
                nr.font.color.rgb = GREEN
            run = p.add_run(text)
            run.font.name = "Calibri"
            run.font.size = Pt(11)
            run.bold = True
            run.font.color.rgb = TEXT
        elif kind == "o":
            _kind, _letter, text, _pg = it
            letter = "abcde"[opt_index] if opt_index < 5 else _letter
            opt_index += 1
            p = document.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.95)
            p.paragraph_format.first_line_indent = Cm(-0.45)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1)
            lr = p.add_run(f"{letter}) ")
            lr.font.name = "Calibri"
            lr.font.size = Pt(10.5)
            lr.bold = True
            lr.font.color.rgb = GREEN
            run = p.add_run(text)
            run.font.name = "Calibri"
            run.font.size = Pt(10.5)
            run.font.color.rgb = TEXT


def main():
    # --- Préparation des épreuves (avant la mise en forme) ------------------
    prepared = []
    for src in SOURCES:
        method = src["method"]
        if method == "doc":
            text = extract_doc_text(resolve_path(WORKDIR, src["file"]))
            items, nb_q = parse_doc(text)
            npages = None
            method_label = "texte natif"
            show_markers = False
        else:
            pages = source_pages(src["file"], method, src.get("slug"))
            items, nb_q = parse_pages(pages)
            npages = len(pages)
            method_label = "OCR contrôlé" if method == "ocr" else "texte natif"
            show_markers = True
        entry = dict(src)
        entry.update(
            items=items, nb_q=nb_q, npages=npages,
            method_label=method_label, show_markers=show_markers,
        )
        prepared.append(entry)

    total_q = sum(p["nb_q"] for p in prepared)

    # --- Document et mise en page --------------------------------------------
    document = Document()
    for section in document.sections:
        section.page_height = Cm(29.7)
        section.page_width = Cm(21.0)
        section.left_margin = Cm(1.8)
        section.right_margin = Cm(1.8)
        section.top_margin = Cm(1.9)
        section.bottom_margin = Cm(1.9)
        section.header_distance = Cm(1.0)
        section.footer_distance = Cm(1.0)

    _configure_styles(document)
    for section in document.sections:
        _add_page_border(section)
    _setup_header_footer(document)

    core = document.core_properties
    core.title = DOC_NAME
    core.subject = "Épreuves ECN de pharmacologie et pharmacie clinique (2022–2025), texte intégral"
    core.author = "Recueil ECN"
    core.keywords = "ECN, pharmacologie, pharmacie clinique, QCM, épreuves"

    # --- Couverture, sommaire --------------------------------------------------
    _add_cover(document, total_q, len(prepared))
    _add_toc(document, prepared)

    # --- Épreuves, par ordre chronologique -------------------------------------
    for i, prep in enumerate(prepared):
        heading = document.add_heading(prep["title"], level=1)
        heading.paragraph_format.page_break_before = True
        _add_bookmark(heading, f"toc_{i}")

        intro = document.add_paragraph()
        intro.paragraph_format.space_before = Pt(2)
        intro.paragraph_format.space_after = Pt(8)
        _set_paragraph_shading(intro, HEX_GREEN_LIGHT)
        _set_paragraph_border(intro, "left", color=HEX_GREEN, sz=18, space=8)
        parts = [prep["subtitle"], prep["date_label"]]
        if prep["npages"]:
            parts.append(f"{prep['npages']} pages sources")
        parts.append(f"{prep['nb_q']} questions")
        parts.append(prep["method_label"])
        ir = intro.add_run("  •  ".join(parts))
        ir.font.name = "Calibri"
        ir.font.size = Pt(9.5)
        ir.italic = True
        ir.font.color.rgb = GREEN_DARK

        add_items(
            document, prep["items"],
            show_page_markers=prep["show_markers"],
            subhead_bookmark=f"toc_{i}_sub",
        )

    # --- Références en fin de document ------------------------------------------
    _add_references(document, prepared)

    out = os.path.join(WORKDIR, "Recueil_Epreuves_ECN.docx")
    document.save(out)
    size_mb = os.path.getsize(out) / (1024 * 1024)
    print(f"Recueil généré : {out}")
    print(f"Taille : {size_mb:.2f} Mo (texte pur, aucune image)")
    print(f"Épreuves : {len(prepared)} — Questions : {total_q}")


if __name__ == "__main__":
    main()
