#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
marge_detection.py — PROTOCOLE.md § 6.3 : quelle amplitude de formant la méthode 8
aurait-elle détectée, si elle existait ?

Un résultat négatif (« aucun formant retenu ») ne vaut « non détecté » que si l'on sait
ce que la méthode aurait vu. Ce script répond par injection :

  1. Domaine réellement exploré : bandes de la grille où l'enveloppe composite a
     ≥ 5 notes et ≥ 10 points, avec leurs deux voisines, sous 6 000 Hz — exactement
     les conditions de `trouver_formants`. Hors de ce domaine, rien ne peut être
     détecté : le résultat négatif n'y dit rien.
  2. Positions : tous les `--pas` demi-tons dans ce domaine ; garde de ±`--garde`
     demi-tons (défaut 4 = 1/3 d'octave) autour des formants déjà retenus : plus près,
     `trouver_formants` fusionne le pic injecté avec le pic existant — c'est la limite
     de résolution de la méthode, mesurée à part.
  3. Injection dans CHAQUE spectre réel d'un renforcement gaussien en log-fréquence,
     centré sur la position, de largeur à mi-hauteur `--largeur` octave, d'amplitude
     A dB au sommet : gain(f) = 10^(A·exp(−½·(log2(f/fc)/σ)²)/20).
  4. Chaîne inchangée : composite → candidats → verdict (bootstrap par note + test
     de fenêtre), graine 20261023 comme `mesurer()`. Détecté = un candidat
     `retenu-cr` à ≤ 1,05 demi-ton de la position.
  5. Amplitudes croissantes ; on retient la première détectée par position.

Marge = plus petite amplitude détectée dans ≥ 80 % des positions.

`formants_lib.py` n'est pas modifié (gelé, PROTOCOLE.md annexe B).

Usage
    python3 marge_detection.py CHEMIN.spectres.txt [...] [--largeur 0.333] [--pas 2]
           [--amplitudes 1,2,3,4,6,8,12] [--sortie marge-detection.json]
"""
import argparse, json, math, os, sys, time
import numpy as np

ICI = os.path.dirname(os.path.abspath(__file__))
ETUDE = os.path.dirname(ICI)
RACINE = os.path.dirname(ETUDE)
sys.path.insert(0, os.path.join(RACINE, 'Scripts', 'v7-formants-2026'))
import formants_lib as FL     # noqa: E402

GRAINE = 20261023
TOL_DT = 1.05
F_HAUT = 6000.0               # plafond de trouver_formants


def domaine(ech):
    med, nn, npt = FL.composite(ech)
    ok = (~np.isnan(med)) & (nn >= 5) & (npt >= 10) & (FL.CENTRES <= F_HAUT)
    ok3 = np.zeros_like(ok)
    ok3[1:-1] = ok[:-2] & ok[1:-1] & ok[2:]
    return [float(c) for c, v in zip(FL.CENTRES, ok3) if v]


def injecter(ech, fc, amp_db, largeur_oct):
    sigma = largeur_oct / 2.3548
    f = np.arange(FL.NBINS) * FL.BW
    f[0] = FL.BW / 2
    g = 10 ** (amp_db * np.exp(-0.5 * (np.log2(f / fc) / sigma) ** 2) / 20)
    return [(f0, midi, dyn, sp * g) for f0, midi, dyn, sp in ech]


def detecte(ech, fc):
    med, nn, npt = FL.composite(ech)
    cands = [c for c in FL.trouver_formants(med, nn, npt)
             if abs(12 * math.log2(c[0] / fc)) <= TOL_DT]
    if not cands:
        return False, None
    notes = FL.par_note(ech)
    rng = np.random.default_rng(GRAINE)
    v = FL.verdict(ech, notes, cands[0][0], rng=rng)
    return v['verdict'] == 'retenu-cr', v['verdict']


def retenus_de_base(ech):
    med, nn, npt = FL.composite(ech)
    notes = FL.par_note(ech)
    rng = np.random.default_rng(GRAINE)
    out = []
    for fc, *_ in FL.trouver_formants(med, nn, npt):
        if FL.verdict(ech, notes, fc, rng=rng)['verdict'] == 'retenu-cr':
            out.append(float(fc))
    return out


def traiter(chemin, amplitudes, largeur, pas, seuil, garde=4.0):
    ech = FL.lire_spectres(chemin)
    dom = domaine(ech)
    base = retenus_de_base(ech)
    res = dict(fichier=os.path.relpath(chemin, ETUDE), n_notes=len(ech), retenus_de_base=
               [round(x) for x in base], largeur_oct=largeur,
               domaine_hz=[round(dom[0]), round(dom[-1])] if dom else None,
               domaine_demi_tons=(round(12 * math.log2(dom[-1] / dom[0])) if dom else 0))
    if not dom:
        res.update(positions=[], marge_db=None, note='aucun domaine exploré')
        return res
    pos = [p for i, p in enumerate(dom) if i % pas == 0
           and all(abs(12 * math.log2(p / b)) > garde for b in base)]
    lignes = []
    for fc in pos:
        trouve = None
        for a in amplitudes:
            ok, v = detecte(injecter(ech, fc, a, largeur), fc)
            if ok:
                trouve = a
                break
        lignes.append(dict(hz=round(fc), amplitude_min_db=trouve))
    res['positions'] = lignes
    marge = None
    for a in amplitudes:
        part = sum(1 for l in lignes if l['amplitude_min_db'] is not None
                   and l['amplitude_min_db'] <= a) / len(lignes) if lignes else 0
        res.setdefault('part_detectee', {})[str(a)] = round(part, 2)
        if marge is None and part >= seuil:
            marge = a
    res['marge_db'] = marge
    return res


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('spectres', nargs='+')
    ap.add_argument('--largeur', type=float, default=1 / 3)
    ap.add_argument('--pas', type=int, default=2)
    ap.add_argument('--amplitudes', default='1,2,3,4,6,8,12')
    ap.add_argument('--seuil', type=float, default=0.8)
    ap.add_argument('--garde', type=float, default=4.0)
    ap.add_argument('--sortie', default='marge-detection.json')
    o = ap.parse_args()
    amps = [float(x) for x in o.amplitudes.split(',')]
    sortie = os.path.join(ICI, o.sortie)
    tout = json.load(open(sortie, encoding='utf-8')) if os.path.exists(sortie) else {}
    for p in o.spectres:
        t0 = time.time()
        r = traiter(p, amps, o.largeur, o.pas, o.seuil, o.garde)
        cle = '{} · {:.2f} oct'.format(r['fichier'], o.largeur)
        tout[cle] = r
        print('{:58s} domaine {}–{} Hz ({} dt) · {} positions · marge {} dB · {:.0f} s'.format(
            r['fichier'][-58:], *(r['domaine_hz'] or ['—', '—']), r['domaine_demi_tons'],
            len(r.get('positions', [])), r['marge_db'], time.time() - t0))
        print('   part détectée par amplitude :', r.get('part_detectee'))
        json.dump(tout, open(sortie, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)


if __name__ == '__main__':
    main()
