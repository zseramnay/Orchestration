#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
permutation_5corpus.py — la route A à cinq corpus dépasse-t-elle le hasard ?

Le test de permutation du 24/10 (`_REPLICATION.md`) a été fait à DEUX corpus.
La route A actuelle (`statut_formants.centres_etablis`) exige « au moins un couple
de corpus de provenances distinctes au même point de grille » parmi CINQ : jusqu'à
dix couples possibles par formant, donc plus d'occasions de coïncidence fortuite.
Ce script mesure combien.

Statistique, identique au comptage publié (23 = formants SOL retenus en route A
+ zones « hors SOL » qu'aucune fiche ne porte) — recalculée avec les fonctions
mêmes du pipeline (`statut_formants.charger_corpus`, `centres_etablis`, `statut`),
importées et non recopiées.

Deux modèles nuls, SOL toujours fixe, appliqués aux quatre corpus externes :

  N1  instruments mélangés — dans chaque corpus externe, les listes de formants
      sont redistribuées au hasard entre instruments. Extension directe du test du
      24/10. Défaut connu : un tuba contre une petite flûte ne peut pas coïncider,
      ce nul est donc trop facile à battre (anti-conservateur).

  N2  transposition — chaque liste (instrument × corpus) est décalée d'un nombre
      ENTIER de demi-tons tiré dans ±{2,…,6}, indépendamment. Conserve le nombre de
      formants, leurs écarts, le registre et l'alignement sur la grille au
      demi-tons (qui fait l'essentiel du hasard au critère strict). C'est le
      témoin déjà employé pour la carte vocalique. Modèle de référence.

Sorties : tableau par instrument (observé, attendu sous N2), p globaux, estimation
du nombre de faux positifs parmi les 23, et `permutation-5corpus.json`.

Usage :  python3 permutation_5corpus.py [--tirages 5000] [--graine 20261202]
"""
import argparse, glob, json, math, os, re, sys, time
import numpy as np

ICI = os.path.dirname(os.path.abspath(__file__))
ETUDE = os.path.dirname(ICI)
RACINE = os.path.dirname(ETUDE)
sys.path.insert(0, os.path.join(RACINE, 'Scripts', 'v7-formants-2026'))
import statut_formants as SF          # noqa: E402
import exporter_csv as EX             # noqa: E402

EXT = [c for c in SF.ORDRE if c != 'SOL']


def charger():
    C, prov = SF.charger_corpus(ETUDE)
    # « deja » de exporter_csv : toutes les valeurs portées par une fiche, quel
    # que soit leur verdict — une zone hors SOL proche de l'une d'elles n'est pas
    # comptée comme nouvelle.
    deja = {}
    for p in glob.glob(os.path.join(ETUDE, 'Instruments', '*', '[0-9][0-9]-*.md')):
        t = open(p, encoding='utf-8').read()
        y = re.match(r'^---\n(.*?)\n---\n', t, re.S).group(1)
        k = SF.cle(re.search(r'^nom:\s*(.+)$', y, re.M).group(1))
        deja[k] = [f['hz'] for f in EX.formants_yaml(y)]
    return C, prov, deja


def compter(C, prov, deja, detail=False):
    """(n_route_A_SOL, n_hors_SOL, par_instrument, n_3corpus) — règle publiée.
    n_3corpus : parmi ces route A, ceux dont la zone réunit ≥ 3 corpus."""
    par = {}
    n3 = 0
    for k in deja:
        centres = SF.centres_etablis(k, C, prov)
        n_sol = 0
        for f0 in C['SOL'].get(k, []):
            if SF.statut(k, f0, C, prov)[0] == 'route A':
                n_sol += 1
                cs = next(cs for h, cs in centres
                          if abs(12 * math.log2(f0 / h)) <= SF.SEUIL_PROCHE)
                n3 += len(cs) >= 3
        n_hors = 0
        for h, cs in centres:
            if not any(abs(12 * math.log2(round(h) / x)) <= 1.05 for x in deja[k]):
                n_hors += 1
                n3 += len(cs) >= 3
        par[k] = (n_sol, n_hors)
    a = sum(v[0] for v in par.values())
    b = sum(v[1] for v in par.values())
    return (a, b, par, n3) if detail else (a, b)


def nul_melange(C, rng):
    D = {'SOL': C['SOL']}
    for c in EXT:
        ks = list(C[c].keys())
        vals = [C[c][k] for k in ks]
        perm = rng.permutation(len(ks))
        D[c] = {k: vals[i] for k, i in zip(ks, perm)}
    return D


DECALAGES = np.array([-6, -5, -4, -3, -2, 2, 3, 4, 5, 6])


def nul_transpose(C, rng):
    D = {'SOL': C['SOL']}
    for c in EXT:
        D[c] = {}
        for k, L in C[c].items():
            s = 2 ** (rng.choice(DECALAGES) / 12)
            D[c][k] = [int(round(f * s)) for f in L]
    return D


def main():
    a = argparse.ArgumentParser()
    a.add_argument('--tirages', type=int, default=5000)
    a.add_argument('--graine', type=int, default=20261202)
    a.add_argument('--decalage-max', type=int, default=6,
                   help='N2 : décalages entiers dans ±{2,…,max} demi-tons (défaut 6)')
    a.add_argument('--sortie', default='permutation-5corpus.json')
    o = a.parse_args()
    global DECALAGES
    DECALAGES = np.array([s * d for d in range(2, o.decalage_max + 1) for s in (-1, 1)])
    rng = np.random.default_rng(o.graine)

    C, prov, deja = charger()
    obs_sol, obs_hors, par, obs3 = compter(C, prov, deja, detail=True)
    obs = obs_sol + obs_hors
    print(f'Observé : {obs} route A = {obs_sol} portés par une fiche + {obs_hors} hors SOL'
          f' ; dont {obs3} réunissant ≥ 3 corpus')
    liste = []
    for k in sorted(deja):
        for h, cs in SF.centres_etablis(k, C, prov):
            porte = [f0 for f0 in C['SOL'].get(k, []) if abs(12 * math.log2(f0 / h)) <= SF.SEUIL_PROCHE]
            nouveau = not any(abs(12 * math.log2(round(h) / x)) <= 1.05 for x in deja[k])
            if porte or nouveau:
                liste.append(dict(instrument=k, hz=round(h), corpus=sorted(cs),
                                  fiche=porte[0] if porte else None))
    for x in liste:
        print(f'   {x["instrument"]:22s} {x["hz"]:5d} Hz  {len(x["corpus"])} corpus : '
              f'{" + ".join(x["corpus"])}{"" if x["fiche"] else "  (hors SOL)"}')
    if obs != 23:
        print('  ⚠ différent du 23 publié : vérifier la règle avant de lire la suite')

    res = {}
    for nom, f in (('N1-melange', nul_melange), ('N2-transpose', nul_transpose)):
        t0 = time.time()
        tot, sol, hors, t3 = [], [], [], []
        par_null = {k: [] for k in par}
        for _ in range(o.tirages):
            D = f(C, rng)
            x, y, p, z = compter(D, prov, deja, detail=True)
            tot.append(x + y); sol.append(x); hors.append(y); t3.append(z)
            for k, v in p.items():
                par_null[k].append(v[0] + v[1])
        tot, sol, hors, t3 = map(np.array, (tot, sol, hors, t3))
        p_val = (1 + np.sum(tot >= obs)) / (1 + len(tot))
        res[nom + '-3corpus'] = dict(
            observe=obs3, nul_moyenne=float(t3.mean()),
            nul_ic95=[float(np.percentile(t3, 2.5)), float(np.percentile(t3, 97.5))],
            p=float((1 + np.sum(t3 >= obs3)) / (1 + len(t3))),
            fdr_estime=float(min(1.0, t3.mean() / obs3)) if obs3 else None)
        res[nom] = dict(
            tirages=o.tirages, observe=obs, observe_sol=obs_sol, observe_hors=obs_hors,
            nul_moyenne=float(tot.mean()), nul_mediane=float(np.median(tot)),
            nul_ic95=[float(np.percentile(tot, 2.5)), float(np.percentile(tot, 97.5))],
            nul_sol_moyenne=float(sol.mean()), nul_hors_moyenne=float(hors.mean()),
            p=float(p_val),
            faux_positifs_attendus=float(tot.mean()),
            exces=float(obs - tot.mean()),
            fdr_estime=float(min(1.0, tot.mean() / obs)) if obs else None,
            par_instrument={k: dict(observe=par[k][0] + par[k][1],
                                    attendu=float(np.mean(par_null[k])),
                                    p=float((1 + np.sum(np.array(par_null[k]) >= par[k][0] + par[k][1]))
                                            / (1 + o.tirages)))
                            for k in par})
        r = res[nom]
        print(f'\n{nom}  ({o.tirages} tirages, {time.time() - t0:.0f} s)')
        print(f'  nul : moyenne {r["nul_moyenne"]:.1f}, médiane {r["nul_mediane"]:.0f}, '
              f'IC95 [{r["nul_ic95"][0]:.0f}, {r["nul_ic95"][1]:.0f}]  '
              f'(fiche {r["nul_sol_moyenne"]:.1f} + hors SOL {r["nul_hors_moyenne"]:.1f})')
        print(f'  observé {obs} → p = {r["p"]:.4f} ; excès {r["exces"]:.1f} ; '
              f'part fortuite estimée {100 * r["fdr_estime"]:.0f} %')
        r3 = res[nom + '-3corpus']
        print(f'  ≥ 3 corpus : observé {r3["observe"]}, nul moyenne {r3["nul_moyenne"]:.2f} '
              f'IC95 [{r3["nul_ic95"][0]:.0f}, {r3["nul_ic95"][1]:.0f}] → p = {r3["p"]:.4f} ; '
              f'part fortuite {100 * (r3["fdr_estime"] or 0):.0f} %')

    print('\nPar instrument (N2) : observé / attendu / p')
    for k, v in sorted(res['N2-transpose']['par_instrument'].items(),
                       key=lambda kv: -kv[1]['observe']):
        print(f'  {k:24s} {v["observe"]:2d}  {v["attendu"]:4.2f}  {v["p"]:.3f}')

    # ---- p par formant (N2) + Benjamini-Hochberg ---------------------------
    # Deux cas, parce que l'emplacement n'est pas choisi de la même façon.
    #  · Formant PORTÉ PAR UNE FICHE (f0 de SOL) : l'emplacement est fixé à
    #    l'avance par SOL. Événement nul = statut(k, f0) vaut « route A » avec une
    #    zone d'au moins autant de corpus. Test local valide.
    #  · Zone HORS SOL : l'emplacement a été choisi PARCE QU'une coïncidence s'y
    #    trouvait. Un test local serait un test après coup (biais de balayage).
    #    Événement nul = l'instrument présente, N'IMPORTE OÙ, une zone hors SOL
    #    d'au moins autant de corpus.
    def taille_zone(k, f0, D):
        for h, cs in SF.centres_etablis(k, D, prov):
            if abs(12 * math.log2(f0 / h)) <= SF.SEUIL_PROCHE:
                return len(cs)
        return 0

    def max_hors(k, D):
        return max([len(cs) for h, cs in SF.centres_etablis(k, D, prov)
                    if not any(abs(12 * math.log2(round(h) / x)) <= 1.05 for x in deja[k])]
                   or [0])

    hits = np.zeros(len(liste))
    for _ in range(o.tirages):
        D = nul_transpose(C, rng)
        cache = {}
        for i, x in enumerate(liste):
            k, n = x['instrument'], len(x['corpus'])
            if x['fiche']:
                if taille_zone(k, x['fiche'], D) >= n:
                    hits[i] += 1
            else:
                if k not in cache:
                    cache[k] = max_hors(k, D)
                if cache[k] >= n:
                    hits[i] += 1
    p_loc = (1 + hits) / (1 + o.tirages)
    m = len(p_loc)
    ordre = np.argsort(p_loc)
    q = np.empty(m)
    prec = 1.0
    for rang in range(m, 0, -1):                 # BH, monotone
        i = ordre[rang - 1]
        prec = min(prec, p_loc[i] * m / rang)
        q[i] = prec
    print('\nPar formant (N2) : p local · q (BH, 23 tests)')
    for i in ordre:
        x = liste[i]
        x['p_local'] = float(p_loc[i]); x['q_bh'] = float(q[i])
        print(f'  {x["instrument"]:22s} {x["hz"]:5d} Hz  {len(x["corpus"])} corpus  '
              f'{"fiche " + str(x["fiche"]) if x["fiche"] else "hors SOL  "}  '
              f'p = {p_loc[i]:.4f}  q = {q[i]:.3f}{"  ✓" if q[i] <= 0.05 else ""}')
    print(f'  → {int(np.sum(q <= 0.05))} formant(s) à q ≤ 0,05 ; {int(np.sum(q <= 0.10))} à q ≤ 0,10')

    sortie = os.path.join(ICI, o.sortie)
    json.dump(dict(date=time.strftime('%Y-%m-%d'), graine=o.graine,
                   decalages=[int(d) for d in DECALAGES], route_A=liste, resultats=res),
              open(sortie, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('\n→', sortie)


if __name__ == '__main__':
    main()
