#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
route_b_nul.py — la route B (corroboration par méthodes indépendantes) dépasse-t-elle le hasard ?

Route B (`_REPLICATION.md`) : un formant SOL est corroboré si au moins DEUX familles
de méthodes sans étape commune avec la méthode 8 placent une valeur à ≤ 1 demi-ton.
Familles disponibles, par instrument :

  LPC26   médianes lpc_F1…F3 de `Analyses_formants-mai26/<Inst>_formant_results.txt`
  CEP26   médianes cep_F1 aux ordres 40, 80, 160 (même fichier)
  M12     F1 et F2 de chaque cellule « assignable » de la carte vocalique SOL
          (`Mesures/SOL/carte-vocalique-SOL-2026-10-27.json`)
  LIT     références de la littérature du même fichier mai26 (Backus, Giesler,
          Meyer…), lignes « Pipeline » EXCLUES (c'est l'ancienne chaîne)

Le problème : chaque famille offre plusieurs valeurs, et la route B retient la
meilleure. Une famille riche « tombe juste » souvent par hasard.

Modèle nul — même logique que la tâche C4 (`_APPARIEMENT-LPC.md`) : pour chaque
instrument et chaque famille, taux de couverture h = part des points de la grille
au demi-ton du DOMAINE de l'instrument (bandes de la méthode 8 vues par ≥ 5 notes,
garde de ±2 demi-tons autour des formants SOL retenus) qui ont une valeur de la
famille à ≤ 1,05 demi-ton. h est la probabilité de concordance pour un
emplacement quelconque. Familles supposées indépendantes sous le nul :
p = P(au moins autant de familles concordantes qu'observé), loi de Poisson-binomiale.

S'y ajoute, quand il existe, le test note à note de la tâche C4 (rang de fc parmi
ses fréquences témoins, LPC ordre 12 sur le segment v7) : p_C4 = part des témoins
au moins aussi bons.

Sortie : tableau par formant, BH sur l'ensemble, `route-b-nul.json`.
"""
import csv, glob, json, math, os, re, sys
import numpy as np

ICI = os.path.dirname(os.path.abspath(__file__))
ETUDE = os.path.dirname(ICI)
RACINE = os.path.dirname(ETUDE)
sys.path.insert(0, os.path.join(RACINE, 'Scripts', 'v7-formants-2026'))
import formants_lib as FL     # noqa: E402

TOL = 1.05
GARDE = 0.0   # pas de garde : on mesure la couverture d'une LISTE de valeurs, pas un score.
              # Une garde autour des formants efface justement la zone où tombe la
              # valeur concordante et ramène la couverture, donc p, à zéro.
MIN_NOTES = 5
ANCHES_DOUBLES = {'Hautbois', 'Cor anglais', 'Basson', 'Contrebasson'}


def dt(a, b):
    return abs(12 * math.log2(a / b))


def lire_mai26(nom_dossier):
    p = os.path.join(ETUDE, 'Analyses_formants-mai26', f'{nom_dossier}_formant_results.txt')
    if not os.path.exists(p):
        return None
    t = open(p, encoding='utf-8', errors='ignore').read()
    lpc = [float(v) for k, v in re.findall(r'^\s*(lpc_F\d)\s+median=(\d+)', t, re.M)]
    cep = [float(v) for k, v in re.findall(r'^\s*(cep_F1_order\d+)\s+median=(\d+)', t, re.M)]
    lit = []
    bloc = re.search(r'Literature reference.*?\n(.*?)\n\s*\n', t, re.S)
    if bloc:
        for ln in bloc.group(1).split('\n'):
            if 'Pipeline' in ln:
                continue
            lit += [float(x) for x in re.findall(r'F\d=(\d+)\s*Hz', ln)]
    return dict(LPC26=lpc, CEP26=cep, LIT=lit)


def lire_m12():
    j = json.load(open(os.path.join(ETUDE, 'Mesures', 'SOL',
                                    'carte-vocalique-SOL-2026-10-27.json'), encoding='utf-8'))
    out = {}
    for nom, v in j.items():
        cells = v.get('cellules', v) if isinstance(v, dict) else v
        vals = []
        for c in cells:
            if c.get('statut') == 'assignable':
                vals += [c[x] for x in ('F1_hz', 'F2_hz') if c.get(x)]
        out[nom] = vals
    return out


def lire_c4():
    out = {}
    p = os.path.join(ETUDE, 'Mesures', 'Appariement-LPC', 'appariement-lpc.csv')
    for r in csv.DictReader(open(p, encoding='utf-8')):
        try:
            rang, n = float(r['rang_percentile']), int(r['n_temoins'])
        except (ValueError, TypeError):
            continue
        # part des témoins au moins aussi bons, +1 (fc lui-même)
        n_mieux = round((1 - rang / 100) * n)
        out[(r['instrument'], int(r['formant_hz']))] = dict(
            rang=rang, n=n, p=(n_mieux + 1) / (n + 1))
    return out


def domaine(fiche_base, retenus):
    sp = os.path.join(ETUDE, 'Mesures', 'SOL', 'spectres', fiche_base + '.spectres.txt')
    ech = FL.lire_spectres(sp)
    med, nn, npt = FL.composite(ech)
    pts = [float(c) for c, n in zip(FL.CENTRES, nn) if n >= MIN_NOTES]
    return [g for g in pts if all(dt(g, f) > GARDE for f in retenus)] if GARDE else pts


def poisson_binom_sup(probs, k):
    """P(X ≥ k), X somme de Bernoulli indépendantes."""
    d = np.zeros(len(probs) + 1)
    d[0] = 1.0
    for p in probs:
        d[1:] = d[1:] * (1 - p) + d[:-1] * p
        d[0] *= (1 - p)
    return float(d[k:].sum())


def main():
    m12 = lire_m12()
    c4 = lire_c4()
    lignes = []
    for p in sorted(glob.glob(os.path.join(ETUDE, 'Instruments', '*', '[0-9][0-9]-*.md'))):
        t = open(p, encoding='utf-8').read()
        y = re.match(r'^---\n(.*?)\n---\n', t, re.S).group(1)
        nom = re.search(r'^nom:\s*(.+)$', y, re.M).group(1).strip()
        src = re.search(r'^source_echantillons:\s*(.+)$', y, re.M).group(1).strip()
        dossier = src.split('/')[-2]
        retenus = []
        for ln in y.split('\n'):
            h = re.search(r'\{\s*hz:\s*(\d+)', ln)
            v = re.search(r'verdict:\s*([\w-]+)', ln)
            s = re.search(r'statut:\s*"([^"]*)"', ln)
            if h and v and v.group(1).startswith('retenu'):
                retenus.append((int(h.group(1)), s.group(1) if s else ''))
        if not retenus:
            continue
        fam = lire_mai26(dossier) or {}
        fam['M12'] = m12.get(nom, [])
        fam = {k: v for k, v in fam.items() if v}
        dom = domaine(os.path.basename(p)[:-3], [f for f, _ in retenus])
        h = {k: (sum(1 for g in dom if any(dt(g, x) <= TOL for x in v)) / len(dom)) if dom else None
             for k, v in fam.items()}
        for f0, statut in retenus:
            hits = {k: min(v, key=lambda x: dt(f0, x)) for k, v in fam.items()
                    if any(dt(f0, x) <= TOL for x in v)}
            probs = [h[k] for k in fam if h[k] is not None]
            p_b = poisson_binom_sup(probs, len(hits)) if hits else 1.0
            # lecture stricte : LPC26 et CEP26 = UNE famille (même chaîne mai26,
            # mêmes fichiers, même segment) ; elle concorde si l'une des deux concorde.
            famF = {k: v for k, v in fam.items() if k not in ('LPC26', 'CEP26')}
            if 'LPC26' in fam or 'CEP26' in fam:
                famF['MAI26'] = fam.get('LPC26', []) + fam.get('CEP26', [])
            hF = {k: (sum(1 for g in dom if any(dt(g, x) <= TOL for x in v)) / len(dom)) if dom else 0
                  for k, v in famF.items()}
            hitsF = [k for k, v in famF.items() if any(dt(f0, x) <= TOL for x in v)]
            p_bF = poisson_binom_sup(list(hF.values()), len(hitsF)) if hitsF else 1.0
            cc = c4.get((nom, f0)) or next((v for (n_, f_), v in c4.items()
                                            if n_ == nom and dt(f_, f0) <= 0.5), None)
            lignes.append(dict(
                instrument=nom, hz=f0, statut_A=statut, anche_double=nom in ANCHES_DOUBLES,
                familles_dispo=sorted(fam), couverture={k: round(v, 3) for k, v in h.items()},
                n_domaine=len(dom), concordances={k: round(v) for k, v in hits.items()},
                n_familles=len(hits), route_B=len(hits) >= 2,
                n_familles_strict=len(hitsF), route_B_strict=len(hitsF) >= 2, p_B_strict=p_bF,
                p_B=p_b, p_C4=cc['p'] if cc else None, rang_C4=cc['rang'] if cc else None))

    # BH sur les formants qui revendiquent la route B (≥ 2 familles)
    cand = [l for l in lignes if l['route_B']]
    ps = np.array([l['p_B'] for l in cand])
    m = len(ps)
    if m:
        o = np.argsort(ps)
        q = np.empty(m); prec = 1.0
        for r in range(m, 0, -1):
            i = o[r - 1]; prec = min(prec, ps[i] * m / r); q[i] = prec
        for l, qq in zip(cand, q):
            l['q_B'] = float(qq)

    print(f'{len(lignes)} formants SOL retenus ; {m} satisfont la règle route B (≥ 2 familles).\n')
    print('Couverture moyenne par famille (probabilité de concordance au hasard) :')
    for k in ('LPC26', 'CEP26', 'M12', 'LIT'):
        v = [l['couverture'][k] for l in lignes if k in l['couverture'] and l['couverture'][k] is not None]
        if v:
            print(f'  {k:6s} {np.mean(v):.2f}  (min {min(v):.2f}, max {max(v):.2f}, n = {len(v)} formants)')
    print('\nFormants à ≥ 2 familles concordantes :')
    print(f'  {"instrument":22s} {"Hz":>5s}  {"statut A":12s} {"familles":32s} p_B     q_B    C4')
    for l in sorted(cand, key=lambda l: l['p_B']):
        fams = ' '.join(f'{k}:{v}' for k, v in l['concordances'].items())
        c4s = ('—' if l['p_C4'] is None else f'{l["rang_C4"]:.0f}% p={l["p_C4"]:.2f}')
        print(f'  {l["instrument"]:22s} {l["hz"]:5d}  {l["statut_A"][:12]:12s} {fams:32s} '
              f'{l["p_B"]:.3f}  {l["q_B"]:.3f}  {c4s}{"  ✓" if l["q_B"] <= 0.05 else ""}'
              f'{"  [anche double]" if l["anche_double"] else ""}')
    cs = [l for l in lignes if l['route_B_strict']]
    print(f'\nLecture stricte (LPC + cepstre mai26 = une famille) : {len(cs)} formant(s) à ≥ 2 familles')
    for l in sorted(cs, key=lambda l: l['p_B_strict']):
        print(f'  {l["instrument"]:22s} {l["hz"]:5d}  p_B_strict = {l["p_B_strict"]:.3f} '
              f'(× {len(lignes)} formants testables → {min(1, l["p_B_strict"] * len(lignes)):.3f})')
    print(f'\n→ {sum(1 for l in cand if l["q_B"] <= 0.05)} à q ≤ 0,05 ; '
          f'{sum(1 for l in cand if l["q_B"] <= 0.10)} à q ≤ 0,10')
    out = os.path.join(ICI, 'route-b-nul.json')
    json.dump(lignes, open(out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('→', out)


if __name__ == '__main__':
    main()
