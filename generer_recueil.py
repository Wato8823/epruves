#!/usr/bin/env python3
"""
Génère un recueil unique (Word .docx) consolidant toutes les épreuves ECN
présentes dans le dépôt.

- Les fichiers PDF sont des scans (pas de couche de texte) : chaque page est
  rendue en image (niveaux de gris, JPEG) et insérée fidèlement.
- Le fichier .doc (ECN 2024) contient une couche de texte exploitable : son
  contenu est extrait et restitué sous forme de texte éditable et recherchable.

Le script produit : Recueil_Epreuves_ECN.docx
"""

import os
import re
import struct
import tempfile
import unicodedata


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
    # repli : correspondance par préfixe normalisé
    for entry in os.listdir(workdir):
        if _norm(entry).startswith(target[:15]):
            return os.path.join(workdir, entry)
    raise FileNotFoundError(fname)

import fitz  # PyMuPDF
import olefile
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

WORKDIR = os.path.dirname(os.path.abspath(__file__))
TMP = tempfile.mkdtemp(prefix="recueil_")

DPI = 120          # résolution de rendu des pages scan
JPG_QUALITY = 80   # qualité JPEG
PAGE_W_CM = 16.5   # largeur d'image dans le document (contenu A4 ~16.5 cm)

# --- Définition ordonnée des sources ---------------------------------------
# (fichier, titre affiché, type)
SOURCES = [
    ("ECN 2022.pdf",                    "ECN 2022",                         "pdf"),
    ("Ecn 2022 pharmacie clinique.pdf", "ECN 2022 — Pharmacie clinique",    "pdf"),
    ("ECN 2023.pdf",                    "ECN 2023",                         "pdf"),
    ("épreuve ECN 2023 clinique.pdf",   "Épreuve ECN 2023 — Clinique",      "pdf"),
    ("ECN 2024 Pharmacie Clinique.pdf", "ECN 2024 — Pharmacie clinique",    "pdf"),
    ("ECN 2024.doc",                    "ECN 2024 (QCM — texte éditable)", "doc"),
    ("ECN 2025.pdf",                    "ECN 2025",                         "pdf"),
]


# ---------------------------------------------------------------------------
# Helpers XML : sommaire automatique et numéros de page dans le pied de page
# ---------------------------------------------------------------------------
def add_toc_field(document):
    """Insère un champ TOC (sommaire automatique) à mettre à jour dans Word."""
    p = document.add_paragraph()
    run = p.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = 'TOC \\o "1-1" \\h \\z \\u'
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    t = OxmlElement("w:t")
    t.text = "Cliquez avec le bouton droit puis « Mettre à jour le champ » (ou Ctrl+A puis F9) pour générer le sommaire."
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r = run._r
    r.append(fld_begin)
    r.append(instr)
    r.append(fld_sep)
    r.append(t)
    r.append(fld_end)
    return p


def add_page_number_footer(document):
    """Ajoute « Page X » dans le pied de page de chaque section."""
    for section in document.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run("Recueil d'épreuves ECN — Page ")
        # PAGE field
        run = p.add_run()
        fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = "PAGE"
        fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
        run._r.append(fld1); run._r.append(instr); run._r.append(fld2)
        p.add_run(" / " )
        run2 = p.add_run()
        f1 = OxmlElement("w:fldChar"); f1.set(qn("w:fldCharType"), "begin")
        i2 = OxmlElement("w:instrText"); i2.set(qn("xml:space"), "preserve"); i2.text = "NUMPAGES"
        f2 = OxmlElement("w:fldChar"); f2.set(qn("w:fldCharType"), "end")
        run2._r.append(f1); run2._r.append(i2); run2._r.append(f2)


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
    # Normalise les séparateurs de lignes
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return text


def add_doc_text(document, text):
    """Insère le texte extrait d'un .doc sous forme de QCM (question en gras)."""
    # Découpe en blocs séparés par des lignes vides
    blocks = re.split(r"\n\s*\n", text.strip())
    for block in blocks:
        lines = [ln.strip() for ln in block.split("\n") if ln.strip()]
        if not lines:
            continue
        # Première ligne = énoncé de la question (en gras)
        q = document.add_paragraph()
        qr = q.add_run(lines[0])
        qr.bold = True
        q.paragraph_format.space_before = Pt(6)
        q.paragraph_format.space_after = Pt(2)
        # Les lignes suivantes = propositions
        for opt in lines[1:]:
            op = document.add_paragraph(opt, style="List Bullet")
            op.paragraph_format.space_after = Pt(1)


# ---------------------------------------------------------------------------
# Rendu d'un PDF en images
# ---------------------------------------------------------------------------
def render_pdf(path, prefix):
    """Rend chaque page en JPEG, renvoie la liste des chemins + nb de pages."""
    doc = fitz.open(path)
    paths = []
    for i in range(doc.page_count):
        pix = doc[i].get_pixmap(dpi=DPI, colorspace=fitz.csGRAY)
        fn = os.path.join(TMP, f"{prefix}_{i:03d}.jpg")
        pix.save(fn, jpg_quality=JPG_QUALITY)
        paths.append(fn)
    doc.close()
    return paths


def add_pdf_pages(document, image_paths):
    """Insère les pages images, une par page du document Word."""
    for fn in image_paths:
        document.add_picture(fn, width=Cm(PAGE_W_CM))
        # saut de page après chaque page d'épreuve
        document.add_page_break()


# ---------------------------------------------------------------------------
# Construction du recueil
# ---------------------------------------------------------------------------
def main():
    document = Document()

    # Mise en page A4 + marges
    for section in document.sections:
        section.page_height = Cm(29.7)
        section.page_width = Cm(21.0)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)

    # Police par défaut
    style = document.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    # --- Page de garde -----------------------------------------------------
    for _ in range(3):
        document.add_paragraph()
    t = document.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run("RECUEIL D'ÉPREUVES")
    r.bold = True
    r.font.size = Pt(30)
    r.font.color.rgb = RGBColor(0x1F, 0x3B, 0x73)

    t2 = document.add_paragraph()
    t2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r2 = t2.add_run("ECN — Pharmacie clinique")
    r2.bold = True
    r2.font.size = Pt(20)
    r2.font.color.rgb = RGBColor(0x2E, 0x5C, 0x8A)

    sub = document.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.add_run(
        "Document de base regroupant les sujets d'épreuves 2022–2025\n"
        "à usage de révision et de compilation personnelle."
    ).italic = True

    meta = document.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta.add_run(
        f"Compilation automatique — {len(SOURCES)} sources consolidées"
    ).font.size = Pt(10)

    document.add_page_break()

    # --- Sommaire ----------------------------------------------------------
    h = document.add_heading("Sommaire", level=1)
    add_toc_field(document)
    document.add_paragraph()

    # Tableau récapitulatif des sources
    document.add_heading("Liste des sources", level=2)
    table = document.add_table(rows=1, cols=4)
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    for c, txt in zip(hdr, ["Épreuve", "Fichier source", "Type", "Pages"]):
        c.paragraphs[0].add_run(txt).bold = True

    # --- Insertion des épreuves -------------------------------------------
    for idx, (fname, title, kind) in enumerate(SOURCES):
        fpath = resolve_path(WORKDIR, fname)
        heading = document.add_heading(title, level=1)
        heading.paragraph_format.page_break_before = True

        if kind == "pdf":
            imgs = render_pdf(fpath, f"src{idx}")
            add_pdf_pages(document, imgs)
            npages = len(imgs)
        else:  # doc
            txt = extract_doc_text(fpath)
            add_doc_text(document, txt)
            npages = txt.count("\n") // 40 + 1  # estimation indicative

        # ligne dans le tableau récapitulatif
        row = table.add_row().cells
        row[0].paragraphs[0].add_run(title)
        row[1].paragraphs[0].add_run(fname)
        row[2].paragraphs[0].add_run("Scan (image)" if kind == "pdf" else "Texte")
        row[3].paragraphs[0].add_run(str(npages))

    # --- Pied de page avec numéros de page --------------------------------
    add_page_number_footer(document)

    out = os.path.join(WORKDIR, "Recueil_Epreuves_ECN.docx")
    document.save(out)
    size_mb = os.path.getsize(out) / (1024 * 1024)
    print(f"Recueil généré : {out}")
    print(f"Taille : {size_mb:.1f} Mo")
    print(f"Images temporaires dans : {TMP}")


if __name__ == "__main__":
    main()
