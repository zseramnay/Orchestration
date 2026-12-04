#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""descripteurs_variantes.py — déplacement des descripteurs globaux entre un instrument nu
(ou soliste) et sa variante (sourdine, piombo, pupitre), corpus par corpus.

Lit uniquement les spectres moyens sans attaque déjà conservés dans `Mesures/` :
    Mesures/SOL/spectres/<fiche>.spectres.txt        instrument nu, SOL
    Mesures/<corpus>/<instrument>.spectres.txt       instrument nu, autres corpus
    Mesures/Variantes/<corpus>/<variante>.spectres.txt

Pour chaque couple (note, nuance) présent des deux côtés — à nuance ÉGALE, depuis le
04/12/2026 —, on calcule sur le spectre
d'amplitude : centroïde, étendue / centroïde, part d'amplitude sous 1 kHz. On rapporte les
médianes sur les notes communes. Ce sont les deux composantes spectrales de l'ancien indice
de volume (Etude-Volume, V1 et V2), recalculées sans attaque.

Utilisé par `variantes_fiches.py` et `reverifier_anciennes.py`.
"""
import os, re
import numpy as np

ICI = os.path.dirname(os.path.abspath(__file__))
ETUDE = os.path.join(os.path.dirname(os.path.dirname(ICI)), 'Etude-Formants')
MES = os.path.join(ETUDE, 'Mesures')
F = np.arange(1024) * 44100 / 4096
MIN_NOTES = 5

FICHE_SOL = {'Trompette': '14-trompette', 'Trombone ténor': '15-trombone-tenor', 'Cor': '13-cor',
             'Tuba basse': '17-tuba-basse', 'Hautbois': '05-hautbois', 'Basson': '07-basson',
             'Violon': '19-violon', 'Alto': '20-alto', 'Violoncelle': '21-violoncelle',
             'Contrebasse': '22-contrebasse'}
NOMS_EXT = {'Trompette': ['Trompette', 'Trompette en Ut'],
            'Trombone ténor': ['Trombone ténor', 'Trombone tenor'],
            'Cor': ['Cor', 'Cor en Fa']}

_cache = {}


def lire_spectres(p):
    if p in _cache:
        return _cache[p]
    d = {}
    for l in open(p, encoding='utf-8'):
        if l.startswith('spectrum'):
            continue
        parts = l.rstrip('\n').split(';')
        if len(parts) < 100:
            continue
        nom = parts[0].split('/')[-1]
        # Clé = (note, nuance). Corrigé le 04/12/2026 : la clé était la note seule, si bien
        # que l'instrument nu (pp, mf et ff moyennés, en amplitude : le ff domine) était
        # comparé à une variante souvent enregistrée en mf seulement.
        m = re.search(r'-([A-G]#?\d)-([a-z]+)(?:-|\.)', nom)
        d.setdefault((m.group(1), m.group(2)) if m else nom, []).append(np.array(parts[1:], float))
    _cache[p] = {k: np.mean(v, axis=0) for k, v in d.items()}
    return _cache[p]


def descripteurs(a):
    c = (F * a).sum() / a.sum()
    s = np.sqrt(((F - c) ** 2 * a).sum() / a.sum())
    return np.array([c, s / c, a[F < 1000].sum() / a.sum()])


def chemin_nu(corpus, instrument):
    if corpus == 'SOL':
        p = os.path.join(MES, 'SOL', 'spectres', FICHE_SOL.get(instrument, '?') + '.spectres.txt')
        return p if os.path.exists(p) else None
    for n in NOMS_EXT.get(instrument, [instrument]):
        p = os.path.join(MES, corpus, n + '.spectres.txt')
        if os.path.exists(p):
            return p
    return None


def deplacement(corpus, instrument, variante):
    """None si l'un des spectres manque ou si moins de MIN_NOTES notes communes."""
    pn = chemin_nu(corpus, instrument)
    pv = os.path.join(MES, 'Variantes', corpus, variante + '.spectres.txt')
    if not pn or not os.path.exists(pv):
        return None
    nu, var = lire_spectres(pn), lire_spectres(pv)
    ks = [k for k in var if k in nu]
    if len(ks) < MIN_NOTES:
        return None
    A = np.median([descripteurs(nu[k]) for k in ks], axis=0)
    B = np.median([descripteurs(var[k]) for k in ks], axis=0)
    sens = ('hausse' if B[1] > A[1] and B[2] > A[2] else
            'baisse' if B[1] < A[1] and B[2] < A[2] else 'mixte')
    return dict(corpus=corpus, notes=len(ks), centroide=(A[0], B[0]),
                etendue=(A[1], B[1]), sous_1k=(A[2], B[2]), sens_volume=sens)
