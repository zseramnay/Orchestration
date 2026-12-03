#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
variantes_validation.py — PROTOCOLE.md § 9 (v1.3) : statut des formants des SOURDINES et
des PUPITRES, avec les mêmes règles que pour les instruments, mais en FAMILLE DE TESTS
SÉPARÉE. Les statuts des 22 instruments ne sont pas touchés.

Données : `Mesures/Variantes/{SOL,ZSamples,Xsamples,VO}/*.json` (mesurer_variantes.py).
Clé d'appariement : `statut_formants.cle(nom)` (« Trompette+cup » → trompettecup).

Pour chaque formant retenu d'une variante SOL :
  1. route — `statut_formants.statut()` et `centres_etablis()`, importés, inchangés
     (couple strict < 0,5 demi-ton entre corpus de provenances distinctes) ;
  2. test de hasard — N2 (chaque liste externe transposée d'un nombre entier de
     demi-tons dans ±{2..6}, puis ±{2..12}), p local, Benjamini-Hochberg sur la famille
     des zones route A des variantes (portées par SOL ou hors SOL), comme
     `permutation_5corpus.py` ;
  3. statut — répliqué (≥ 3 corpus) / probable (q ≤ 0,10 sous N2 ±6 ou ±12) / observé ;
  4. « non retrouvé » — formant observé, AUCUNE valeur retenue ni fragile (v1.3.1) à
     ≤ 1,05 demi-ton dans les autres corpus qui ont enregistré la même sourdine, ALORS QUE chacun d'eux aurait
     détecté un renforcement de même force au même endroit : injection d'une gaussienne
     de 1/3 d'octave d'amplitude égale au résidu mesuré dans SOL (min. 2 dB), chaîne
     inchangée (`marge_detection.injecter/detecte`). C'est le constat du 24/10
     (« une sourdine n'a pas de formants génériques ») rendu testable : l'autre
     exemplaire n'a pas ce formant, et ce n'est pas faute de pouvoir le voir.
Variantes sans mesure SOL (contrebasse avec piombo) : formants « observés hors SOL ».

Comparaison à l'instrument nu (même corpus SOL, fiche de l'instrument) : formants
conservés (≤ 1,05 demi-ton), apparus, disparus. Descriptif, sans statut.

Sortie : Validation/variantes.json
Usage :  python3 variantes_validation.py [--tirages 5000] [--graine 20261202]
"""
import argparse, glob, json, math, os, sys, time
import numpy as np

ICI = os.path.dirname(os.path.abspath(__file__))
ETUDE = os.path.dirname(ICI)
RACINE = os.path.dirname(ETUDE)
sys.path.insert(0, os.path.join(RACINE, 'Scripts', 'v7-formants-2026'))
sys.path.insert(0, ICI)
import statut_formants as SF        # noqa: E402
import statut_protocole as SP       # noqa: E402
import formants_lib as FL           # noqa: E402
import marge_detection as MD        # noqa: E402

EXT = ['ZSamples', 'Xsamples', 'VO']
VAR = os.path.join(ETUDE, 'Mesures', 'Variantes')
TOL = 1.05
AMP_MIN = 2.0


def dt(a, b):
    return abs(12 * math.log2(a / b))


def retenus(j):
    return sorted(int(round(float(x['hz']))) for x in j.get('formants', [])
                  if str(x.get('verdict', '')).startswith('retenu'))


def charger():
    """C[corpus][k] = retenus ; meta[k] = config + formants complets par corpus."""
    C = {c: {} for c in SF.ORDRE}
    meta = {}
    for c in ['SOL'] + EXT:
        for p in sorted(glob.glob(os.path.join(VAR, c, '*.json'))):
            j = json.load(open(p, encoding='utf-8'))
            cfg = j['_config']
            k = SF.cle(cfg['nom'])
            C[c][k] = retenus(j)
            m = meta.setdefault(k, dict(nom=cfg['nom'], instrument=cfg['instrument'],
                                        groupe=cfg.get('groupe', 'sourdine'), corpus={}))
            m['corpus'][c] = dict(
                n=j.get('n'), source=cfg.get('source'),
                accord=float(j.get('accord_rapport') or 1.0) if j.get('accord_corrige') else 1.0,
                formants=[dict(hz=int(round(float(x['hz']))), verdict=x['verdict'],
                               residu=x.get('residu'), notes=x.get('n_notes'))
                          for x in j.get('formants', [])],
                rho=j.get('rho'), pente=j.get('pente'))
            if c == 'SOL':
                m['groupe'] = cfg.get('groupe', 'sourdine')
    prov = {k: ('VSL' if m['groupe'] == 'pupitre' else 'IRCAM') for k, m in meta.items()}
    deja = {k: [f['hz'] for f in m['corpus'].get('SOL', {}).get('formants', [])]
            for k, m in meta.items()}
    return C, prov, deja, meta


DEC = None


def nul_transpose(C, rng):
    D = {c: (C[c] if c == 'SOL' else {}) for c in SF.ORDRE}
    for c in EXT:
        for k, L in C[c].items():
            s = 2 ** (rng.choice(DEC) / 12)
            D[c][k] = [int(round(f * s)) for f in L]
    return D


def zones(C, prov, deja):
    out = []
    for k in sorted(deja):
        for h, cs in SF.centres_etablis(k, C, prov):
            porte = [f0 for f0 in C['SOL'].get(k, []) if dt(f0, h) <= SF.SEUIL_PROCHE]
            nouveau = not any(dt(round(h), x) <= TOL for x in deja[k])
            if porte or nouveau:
                out.append(dict(variante=k, hz=round(h), corpus=sorted(cs),
                                fiche=porte[0] if porte else None))
    return out


def test_n2(C, prov, deja, liste, tirages, dmax, rng):
    global DEC
    DEC = np.array([s * d for d in range(2, dmax + 1) for s in (-1, 1)])

    def taille(k, f0, D):
        for h, cs in SF.centres_etablis(k, D, prov):
            if dt(f0, h) <= SF.SEUIL_PROCHE:
                return len(cs)
        return 0

    def max_hors(k, D):
        return max([len(cs) for h, cs in SF.centres_etablis(k, D, prov)
                    if not any(dt(round(h), x) <= TOL for x in deja[k])] or [0])

    hits = np.zeros(len(liste))
    tot = []
    for _ in range(tirages):
        D = nul_transpose(C, rng)
        tot.append(len(zones(D, prov, deja)))
        cache = {}
        for i, x in enumerate(liste):
            k, n = x['variante'], len(x['corpus'])
            if x['fiche']:
                hits[i] += taille(k, x['fiche'], D) >= n
            else:
                if k not in cache:
                    cache[k] = max_hors(k, D)
                hits[i] += cache[k] >= n
    p = (1 + hits) / (1 + tirages)
    m = len(p)
    q = np.ones(m)
    if m:
        ordre = np.argsort(p)
        prec = 1.0
        for rang in range(m, 0, -1):
            i = ordre[rang - 1]
            prec = min(prec, p[i] * m / rang)
            q[i] = prec
    tot = np.array(tot)
    glob_ = dict(observe=len(liste), nul_moyenne=float(tot.mean()) if len(tot) else 0,
                 nul_ic95=[float(np.percentile(tot, 2.5)), float(np.percentile(tot, 97.5))] if len(tot) else None,
                 p=float((1 + np.sum(tot >= len(liste))) / (1 + len(tot))))
    return p, q, glob_


def injection(meta, k, c, fc, amp):
    """L'exemplaire du corpus c aurait-il montré un formant de `amp` dB à fc ?"""
    sp = os.path.join(VAR, c, meta[k]['corpus'][c].get('_fichier') or meta[k]['nom'] + '.spectres.txt')
    ech = FL.lire_spectres(sp)
    if not ech:
        return dict(resultat='illisible')
    r = meta[k]['corpus'][c]['accord']
    f_ref = fc / r                       # VO : spectres dans le référentiel des hauteurs nommées
    dom = MD.domaine(ech)
    if not dom or not (dom[0] / 2 ** (TOL / 12) <= f_ref <= dom[-1] * 2 ** (TOL / 12)):
        return dict(resultat='hors domaine',
                    domaine=[round(dom[0] * r), round(dom[-1] * r)] if dom else None)
    ok, v = MD.detecte(MD.injecter(ech, f_ref, amp, 1 / 3), f_ref)
    return dict(resultat='détecté' if ok else 'non détecté', verdict=v, amplitude_db=amp)


def main():
    a = argparse.ArgumentParser()
    a.add_argument('--tirages', type=int, default=5000)
    a.add_argument('--graine', type=int, default=20261202)
    a.add_argument('--sans-injection', action='store_true')
    o = a.parse_args()
    t0 = time.time()
    C, prov, deja, meta = charger()
    liste = zones(C, prov, deja)
    print(f'{len(meta)} variantes ; {len(liste)} zones route A :')
    for x in liste:
        print(f'   {meta[x["variante"]]["nom"]:34s} {x["hz"]:5d} Hz  {" + ".join(x["corpus"])}'
              f'{"" if x["fiche"] else "  (hors SOL)"}')
    res_tests = {}
    for dmax in (6, 12):
        rng = np.random.default_rng(o.graine)
        p, q, g = test_n2(C, prov, deja, liste, o.tirages, dmax, rng)
        for i, x in enumerate(liste):
            x[f'p_d{dmax}'] = float(p[i]); x[f'q_d{dmax}'] = float(q[i])
        res_tests[f'N2-d{dmax}'] = g
        print(f'N2 ±{dmax} : observé {g["observe"]} zones, nul moyenne {g["nul_moyenne"]:.1f} '
              f'IC95 {g["nul_ic95"]} p = {g["p"]:.4f}')
        for x in liste:
            print(f'   {meta[x["variante"]]["nom"]:34s} {x["hz"]:5d}  p {x[f"p_d{dmax}"]:.4f}  q {x[f"q_d{dmax}"]:.3f}')

    zq = {(x['variante'], x['fiche'] or x['hz']): x for x in liste}
    variantes = {}
    Cb, _ = SF.charger_corpus(ETUDE)
    for k in sorted(meta, key=lambda k: (meta[k]['instrument'], meta[k]['groupe'], meta[k]['nom'])):
        m = meta[k]
        sol = m['corpus'].get('SOL')
        ext = [c for c in EXT if c in m['corpus']]
        lignes = []
        for f in (sol['formants'] if sol else []):
            if not str(f['verdict']).startswith('retenu'):
                continue
            f0 = f['hz']
            route, texte = SF.statut(k, f0, C, prov)
            z = zq.get((k, f0))
            ncorp = len(z['corpus']) if z else 1
            qmin = min(z['q_d6'], z['q_d12']) if z else None
            if z and ncorp >= SP.SEUIL_REPLIQUE:
                st = 'répliqué'
            elif z and qmin <= SP.SEUIL_Q:
                st = 'probable'
            else:
                st = 'observé'
            proches = {c: [g for g in C[c].get(k, []) if dt(g, f0) <= TOL] for c in ext}
            # v1.3.1 : un candidat FRAGILE au même endroit dans l'autre corpus interdit
            # « non retrouvé » (l'autre exemplaire montre quelque chose là, sous le seuil).
            fragiles = {c: [x['hz'] for x in m['corpus'][c]['formants']
                            if str(x['verdict']).startswith('fragile') and dt(x['hz'], f0) <= TOL]
                        for c in ext}
            inj = {}
            if (st == 'observé' and ext and not any(proches.values())
                    and not any(fragiles.values()) and not o.sans_injection):
                amp = max(AMP_MIN, round(float(f.get('residu') or 0), 1))
                for c in ext:
                    inj[c] = injection(meta, k, c, f0, amp)
                if all(v['resultat'] == 'détecté' for v in inj.values()):
                    st = 'non retrouvé'
            lignes.append(dict(hz=f0, residu=f.get('residu'), notes=f.get('notes'),
                               route=route, texte_route=texte, statut=st,
                               corpus=z['corpus'] if z else ['SOL'],
                               q_d6=z['q_d6'] if z else None, q_d12=z['q_d12'] if z else None,
                               proches={c: v for c, v in proches.items() if v},
                               fragiles={c: v for c, v in fragiles.items() if v},
                               injection=inj))
        hors = [dict(hz=x['hz'], corpus=x['corpus'], q_d6=x['q_d6'], q_d12=x['q_d12'],
                     statut='probable' if min(x['q_d6'], x['q_d12']) <= SP.SEUIL_Q
                     else 'observé hors SOL')
                for x in liste if x['variante'] == k and not x['fiche']]
        # instrument nu (fiche SOL du même instrument)
        kb = SF.cle(m['instrument'])
        base = Cb['SOL'].get(kb, [])
        vr = [l['hz'] for l in lignes]
        compar = dict(instrument=m['instrument'], formants_nu=base,
                      conserves=[(b, min(vr, key=lambda v: dt(v, b))) for b in base
                                 if any(dt(v, b) <= TOL for v in vr)],
                      disparus=[b for b in base if not any(dt(v, b) <= TOL for v in vr)],
                      apparus=[v for v in vr if not any(dt(v, b) <= TOL for b in base)])
        # externes seuls (variantes absentes de SOL)
        seuls = {}
        if not sol:
            for c in ext:
                seuls[c] = C[c].get(k, [])
        variantes[k] = dict(nom=m['nom'], instrument=m['instrument'], groupe=m['groupe'],
                            corpus={c: dict(n=v['n'], source=v['source'], rho=v['rho'],
                                            pente=v['pente'], formants=v['formants'])
                                    for c, v in m['corpus'].items()},
                            formants=lignes, hors_sol=hors, ordinario=compar,
                            externes_seuls=seuls)
        print(f'{m["nom"]:34s}', [(l['hz'], l['statut']) for l in lignes], hors or '', flush=True)
    json.dump(dict(date=time.strftime('%Y-%m-%d'), graine=o.graine, tirages=o.tirages,
                   seuil_q=SP.SEUIL_Q, zones=liste, tests=res_tests, variantes=variantes),
              open(os.path.join(ICI, 'variantes.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1, default=float)
    print(f'→ Validation/variantes.json ({time.time() - t0:.0f} s)')


if __name__ == '__main__':
    main()
