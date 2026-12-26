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

import fitz  # PyMuPDF
import olefile
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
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
# (fichier, titre affiché, méthode, slug OCR éventuel)
# méthode : "ocr" (PDF scanné) | "natif" (PDF avec texte) | "doc" (.doc)
SOURCES = [
    ("ECN 2022.pdf",                    "ECN 2022",                      "ocr",   "ecn2022"),
    ("Ecn 2022 pharmacie clinique.pdf", "ECN 2022 — Pharmacie clinique", "ocr",   "ecn2022pc"),
    ("ECN 2023.pdf",                    "ECN 2023",                      "natif", None),
    ("épreuve ECN 2023 clinique.pdf",   "Épreuve ECN 2023 — Clinique",   "ocr",   "ecn2023clin"),
    ("ECN 2024 Pharmacie Clinique.pdf", "ECN 2024 — Pharmacie clinique", "natif", None),
    ("ECN 2024.doc",                    "ECN 2024 (QCM — texte éditable)", "doc", None),
    ("ECN 2025.pdf",                    "ECN 2025",                      "ocr",   "ecn2025"),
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
    """Ajoute « Page X / Y » dans le pied de page de chaque section."""
    for section in document.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        p = footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.add_run("Recueil d'épreuves ECN — Page ")
        run = p.add_run()
        fld1 = OxmlElement("w:fldChar"); fld1.set(qn("w:fldCharType"), "begin")
        instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = "PAGE"
        fld2 = OxmlElement("w:fldChar"); fld2.set(qn("w:fldCharType"), "end")
        run._r.append(fld1); run._r.append(instr); run._r.append(fld2)
        p.add_run(" / ")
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
    alnum = sum(1 for c in line if c.isalnum())
    if alnum <= 2:
        return True
    if alnum / max(len(line), 1) < 0.35 and len(line) < 40:
        return True
    return False


# Confusions OCR fréquentes pour les chiffres des numéros de questions
_CONFUSE = {
    "l": "1", "I": "1", "|": "1", "i": "1",
    "O": "0", "o": "0",
    "S": "5", "s": "5",
    "B": "8", "&": "8",
    "g": "9", "q": "9",
    "é": "6", "è": "6", "€": "6",
}
# Début de ligne numéroté tolérant : artéfacts en tête (« à », « « »…),
# chiffres espacés ou séparés par des tirets (« 1 5-4- » pour 154).
_NUM_BLOB_RE = re.compile(
    r"^[^0-9A-Za-zÀ-ÿ]{0,4}\s*(?:[àÀ«»][\s]{0,2})?"
    r"([0-9][0-9lIOoSsBgqéè€&i\s\.\-]{0,7})\s*[-–—._:]\s*(.*)$"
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
    if fwd and complete and min(fwd) - last_q <= 40:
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
        # Hors contexte de proposition : exiger un marqueur plausible
        if len(tok) == 2 and tok not in _O_GARBLE:
            return None
        if len(tok) == 1 and tok not in "abcde€©¢¤19":
            return None
    letter = "abcde"[opt_count]
    rest = rest.lstrip(") ").strip()
    return letter, rest


def _join(prev, cur):
    """Joint une ligne de continuation (gère la césure sur un tiret)."""
    if prev.endswith("-") and cur and cur[0].islower():
        return prev[:-1] + cur
    return prev + " " + cur


def parse_pages(pages):
    """Structure les textes de pages en items typés.

    Retourne (items, nb_questions) où chaque item est un tuple :
      ('page', n°page) | ('p', texte, page) |
      ('q', num|None, texte, page) | ('o', lettre, texte, page)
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
            for letter, text, pg in cur_opts:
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

    for page_idx, raw in enumerate(pages, start=1):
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

            # Cas particulier : numéro seul sur la ligne précédente
            if pending_num is not None:
                pend, pending_num = pending_num, None
                if ext and pend in ext[0]:
                    pass  # le numéro est confirmé par la ligne courante
                elif last_q is None or pend >= last_q + 1 or complete:
                    label = pend if (expected is None or pend >= last_q + 1) else None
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
                elif cands and max(cands) <= last_q and len(cur_opts) < 5:
                    # Numéro d'option mal reconnu (ex. « 9- » pour b)
                    append_option(rest, page_idx)
                elif len(cur_opts) >= 3 and (expected is None or min(cands) < expected):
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

            # Nouvelle question sans numéro fiable : bloc précédent complet
            # (5 propositions) et ligne qui ne peut pas être une suite.
            if (
                complete
                and cur_opts[-1][1][-1:] not in ",;"
                and (line[:1].isupper() or line[:1].isdigit() or len(line) > 60)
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
        items.append(("q", None, " ".join(ql), 1))
        for i, opt in enumerate(ol[:5]):
            items.append(("o", "abcde"[i], opt, 1))
    return items, len(groups)


# ---------------------------------------------------------------------------
# Récupération du texte par source
# ---------------------------------------------------------------------------
def source_pages(fname, method, slug):
    """Retourne la liste des textes de pages pour une source PDF."""
    if method == "ocr":
        files = sorted(glob.glob(os.path.join(OCR_TXT_DIR, f"{slug}_p*.txt")))
        if not files:
            raise FileNotFoundError(
                f"Aucun texte OCR pour {slug} — lancer ocr/render_pages.py "
                f"puis ocr/ocr_batch.mjs"
            )
        return [open(f, encoding="utf-8").read() for f in files]
    # natif : couche de texte du PDF
    path = resolve_path(WORKDIR, fname)
    doc = fitz.open(path)
    pages = []
    for i in range(doc.page_count):
        pages.append(doc[i].get_text())
    doc.close()
    return pages


# ---------------------------------------------------------------------------
# Rendu Word (texte pur, aucune image)
# ---------------------------------------------------------------------------
def add_items(document, items):
    for it in items:
        kind = it[0]
        if kind == "page":
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(4)
            run = p.add_run(f"— Page {it[1]} —")
            run.italic = True
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(0x77, 0x77, 0x77)
        elif kind == "p":
            document.add_paragraph(it[1])
        elif kind == "q":
            _, num, text, _pg = it
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.keep_with_next = True
            label = f"{num}- " if num is not None else ""
            run = p.add_run(label + text)
            run.bold = True
        elif kind == "o":
            _, letter, text, _pg = it
            p = document.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.7)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(1)
            p.add_run(f"{letter}) {text}")


def main():
    document = Document()

    for section in document.sections:
        section.page_height = Cm(29.7)
        section.page_width = Cm(21.0)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)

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
        "à usage de révision et de compilation personnelle.\n"
        "Texte intégral : chaque énoncé est reproduit en texte éditable "
        "et recherchable (sans images)."
    ).italic = True

    meta = document.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta.add_run(
        f"Compilation automatique — {len(SOURCES)} sources consolidées"
    ).font.size = Pt(10)

    document.add_page_break()

    # --- Sommaire ----------------------------------------------------------
    document.add_heading("Sommaire", level=1)
    add_toc_field(document)
    document.add_paragraph()

    document.add_heading("Liste des sources", level=2)
    table = document.add_table(rows=1, cols=5)
    table.style = "Light Grid Accent 1"
    hdr = table.rows[0].cells
    for c, txt in zip(hdr, ["Épreuve", "Fichier source", "Texte", "Pages", "Questions"]):
        c.paragraphs[0].add_run(txt).bold = True

    # --- Insertion des épreuves -------------------------------------------
    for fname, title, method, slug in SOURCES:
        heading = document.add_heading(title, level=1)
        heading.paragraph_format.page_break_before = True

        if method == "doc":
            text = extract_doc_text(resolve_path(WORKDIR, fname))
            items, nb_q = parse_doc(text)
            npages = "—"
            libelle = "Texte natif (.doc)"
        else:
            pages = source_pages(fname, method, slug)
            items, nb_q = parse_pages(pages)
            npages = str(len(pages))
            libelle = "OCR (texte)" if method == "ocr" else "Texte natif (PDF)"

        intro = document.add_paragraph()
        run = intro.add_run(
            f"Source : {fname} — texte : {libelle.lower()} — {npages} page(s), "
            f"{nb_q} question(s)."
        )
        run.italic = True
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(0x55, 0x55, 0x55)

        add_items(document, items)

        row = table.add_row().cells
        row[0].paragraphs[0].add_run(title)
        row[1].paragraphs[0].add_run(fname)
        row[2].paragraphs[0].add_run(libelle)
        row[3].paragraphs[0].add_run(npages)
        row[4].paragraphs[0].add_run(str(nb_q))

    add_page_number_footer(document)

    out = os.path.join(WORKDIR, "Recueil_Epreuves_ECN.docx")
    document.save(out)
    size_mb = os.path.getsize(out) / (1024 * 1024)
    print(f"Recueil généré : {out}")
    print(f"Taille : {size_mb:.2f} Mo (texte pur, aucune image)")


if __name__ == "__main__":
    main()
