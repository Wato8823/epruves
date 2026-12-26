#!/usr/bin/env python3
"""Rend les pages scannées (sans texte natif) en PNG 300 dpi pour l'OCR.
Sortie : ocr/pages/<slug>_pNNN.png
"""
import glob
import os
import warnings

warnings.filterwarnings("ignore")
import fitz  # PyMuPDF

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pages")
os.makedirs(OUT, exist_ok=True)

# (motif de nom de fichier, slug) — uniquement les PDF scannés sans couche texte
TARGETS = [
    ("ECN 2022.pdf", "ecn2022"),
    ("Ecn 2022 pharmacie clinique.pdf", "ecn2022pc"),
    ("épreuve ECN 2023 clinique.pdf", "ecn2023clin"),
    ("ECN 2025.pdf", "ecn2025"),
]


def _norm(s):
    import unicodedata
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return s.lower().strip()


def resolve(fname):
    target = _norm(fname)
    for entry in os.listdir(BASE):
        if _norm(entry) == target:
            return os.path.join(BASE, entry)
    for entry in glob.glob(os.path.join(BASE, "*.pdf")):
        if _norm(entry).endswith(target) or target in _norm(entry):
            return entry
    raise FileNotFoundError(fname)


for fname, slug in TARGETS:
    path = resolve(fname)
    doc = fitz.open(path)
    n = 0
    for i in range(doc.page_count):
        out = os.path.join(OUT, f"{slug}_p{i+1:03d}.png")
        if os.path.exists(out):
            n += 1
            continue
        pix = doc[i].get_pixmap(dpi=300, colorspace=fitz.csGRAY)
        pix.save(out)
        n += 1
    doc.close()
    print(f"{slug}: {n} pages -> {OUT}")
print("OK")
