#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""avertir_journaux.py — place en tête de chaque journal `Instruments/_*.md` l'avertissement :

    journal antérieur au protocole v1.2 ; statuts à jour dans la fiche

Idempotent : le bloc est délimité par des marqueurs et remplacé, jamais empilé.
Exclus : le chapitre de synthèse (texte public, réécrit) et les rapports rédigés sous
le protocole (PROTOCOLE.md, _PERMUTATION-5-CORPUS, _ROUTE-B-NUL, _MARGE-DETECTION, _SOURDINES-PUPITRES, _REVERIFICATION-ANCIENNES).

Usage : python3 avertir_journaux.py --racine ETUDE [--ecrire]
"""
import argparse, glob, os, re

DEBUT, FIN = '<!-- AVERTISSEMENT-JOURNAL -->', '<!-- /AVERTISSEMENT-JOURNAL -->'
EXCLUS = {'_CHAPITRE-SYNTHESE.md', '_PERMUTATION-5-CORPUS.md', '_ROUTE-B-NUL.md',
          '_MARGE-DETECTION.md', '_SOURDINES-PUPITRES.md',
          '_REVERIFICATION-ANCIENNES.md'}
BLOC = (DEBUT + '\n> **Journal antérieur au protocole v1.2 ; statuts à jour dans la fiche.**\n'
        '> Les mots « établi », « unisson », « acquis » et les comptes de formants ci-dessous '
        'datent d\'avant les tests contre le hasard et la marge de détection : voir '
        '`PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`, '
        '`_MARGE-DETECTION.md`.\n' + FIN + '\n\n')


def main():
    a = argparse.ArgumentParser()
    a.add_argument('--racine', required=True)
    a.add_argument('--ecrire', action='store_true')
    o = a.parse_args()
    n = 0
    for p in sorted(glob.glob(os.path.join(o.racine, 'Instruments', '_*.md'))):
        if os.path.basename(p) in EXCLUS:
            continue
        t = open(p, encoding='utf-8').read()
        t = re.sub(re.escape(DEBUT) + r'.*?' + re.escape(FIN) + r'\n\n', '', t, flags=re.S)
        m = re.match(r'^---\n.*?\n---\n\n?', t, re.S)
        t = (t[:m.end()] + '\n' + BLOC + t[m.end():].lstrip('\n')) if m else BLOC + t
        if o.ecrire:
            open(p, 'w', encoding='utf-8').write(t)
        n += 1
        print('  +', os.path.basename(p))
    print(n, 'journaux', 'écrits' if o.ecrire else '(rien écrit, ajouter --ecrire)')


if __name__ == '__main__':
    main()
