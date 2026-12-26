#!/usr/bin/env python3
"""Rend les pages scannées en PNG 300 dpi prétraitées pour l'OCR.
Sortie : ocr/pages/<slug>_pNNN.png

Prétraitement : normalisation d'arrière-plan (division par un flou de
fond, rayon 25 px). Les scans présentent souvent une ombre verticale ou
des taches qui masquent les premiers caractères des lignes ; cette
normalisation aplatit l'éclairage et restaure ces caractères sans
binairiser (la binarisation globale dégradait le résultat).
"""
import glob
import os
import warnings

warnings.filterwarnings("ignore")
import fitz  # PyMuPDF
import numpy as np

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pages")
os.makedirs(OUT, exist_ok=True)

# (motif de nom de fichier, slug) — uniquement les PDF scannés sans couche texte
TARGETS = [
    ("ECN 2022.pdf", "ecn2022"),
    ("Ecn 2022 pharmacie clinique.pdf", "ecn2022pc"),
    ("épreuve ECN 2023 clinique.pdf", "ecn2023clin"),
    ("ECN 2024 Pharmacie Clinique.pdf", "ecn2024pc"),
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


def _box_blur(a, r):
    """Flou boîte (moyenne locale) via image intégrale."""
    p = np.pad(a, r, mode="edge")
    ii = np.zeros((p.shape[0] + 1, p.shape[1] + 1), dtype=np.float64)
    ii[1:, 1:] = np.cumsum(np.cumsum(p, axis=0), axis=1)
    k = 2 * r + 1
    out = (ii[k:, k:] - ii[:-k, k:] - ii[k:, :-k] + ii[:-k, :-k]) / (k * k)
    return out[: a.shape[0], : a.shape[1]]


def _normalize(pix):
    """Aplatit l'éclairage de fond et ajoute une bordure blanche."""
    arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width)
    arr = arr.astype(np.float32)
    bg = _box_blur(arr, 25)
    norm = np.clip(arr / np.maximum(bg, 1.0) * 255.0, 0, 255)
    out = np.pad(norm.astype(np.uint8), 60, constant_values=255)
    return fitz.Pixmap(fitz.csGRAY, out.shape[1], out.shape[0], out.tobytes(), 0)


for fname, slug in TARGETS:
    path = resolve(fname)
    doc = fitz.open(path)
    n = 0
    for i in range(doc.page_count):
        out = os.path.join(OUT, f"{slug}_p{i+1:03d}.png")
        pix = doc[i].get_pixmap(dpi=300, colorspace=fitz.csGRAY)
        _normalize(pix).save(out)
        n += 1
    doc.close()
    print(f"{slug}: {n} pages -> {OUT}", flush=True)
print("OK")
