#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
statut_protocole.py — statut publié d'un formant, selon `PROTOCOLE.md` § 5 (v1.0).

    répliqué   zone réunissant ≥ 3 corpus de provenances distinctes
    probable   non répliqué, et q ≤ 0,10 dans au moins un test de § 6 :
               route A sous N2 ±6 ou N2 ±12 (`Validation/permutation-5corpus*.json`),
               ou route B en lecture stricte (`Validation/route-b-nul.json`)
    observé    retenu dans au moins un corpus, sans atteindre « probable »

« Établi » n'existe plus. La route (route A / indéterminé / 1 corpus) reste calculée
par `statut_formants.statut()`, inchangée, et publiée à part : elle dit COMMENT les
corpus s'accordent, le statut dit si cet accord dépasse le hasard.

Garde-fou : les fichiers de validation sont produits sur un état des données. Si les
zones route A actuelles ne sont plus celles que ces fichiers ont testées, le module
REFUSE de calculer — il faut relancer `Validation/permutation_5corpus.py` (deux fois,
--decalage-max 6 et 12) et `Validation/route_b_nul.py`. Sans cela, un statut
« probable » pourrait reposer sur un test fait sur d'autres données.
"""
import json, math, os

import statut_formants as SF

SEUIL_REPLIQUE = 3
SEUIL_Q = 0.10
SEUIL_MARGE_DB = 6.0      # § 6.3 : « non détecté » exige une marge ≤ 6 dB partout
VERSION = '1.3.2'   # version de PROTOCOLE.md affichée dans l'en-tête des fiches


class ValidationPerimee(RuntimeError):
    pass


def _dt(a, b):
    return abs(12 * math.log2(a / b))


def charger_validation(etude):
    d = os.path.join(etude, 'Validation')
    def lire(n):
        p = os.path.join(d, n)
        if not os.path.exists(p):
            raise ValidationPerimee(f'{p} absent : lancer les scripts de Validation/')
        return json.load(open(p, encoding='utf-8'))
    p6, p12, rb = (lire('permutation-5corpus.json'), lire('permutation-5corpus-d12.json'),
                   lire('route-b-nul.json'))
    V = dict(q6={}, q12={}, qB={}, zones=set())
    for src, cle_q in ((p6, 'q6'), (p12, 'q12')):
        for x in src['route_A']:
            # clé : la valeur de fiche si la zone est portée par une fiche, sinon le centre
            V[cle_q][(x['instrument'], x['fiche'] or x['hz'])] = x.get('q_bh', 1.0)
            if cle_q == 'q6':
                V['zones'].add((x['instrument'], x['fiche'] or x['hz']))
    for l in rb:
        V['qB'][(SF.cle(l['instrument']), l['hz'])] = l.get('q_B_strict_49', 1.0)
    return V


def zones_actuelles(C, prov, deja):
    """Ensemble {(k, fiche_ou_centre)} des zones route A, comme permutation_5corpus."""
    Z = set()
    for k in deja:
        for h, cs in SF.centres_etablis(k, C, prov):
            porte = [f0 for f0 in C['SOL'].get(k, []) if _dt(f0, h) <= SF.SEUIL_PROCHE]
            nouveau = not any(_dt(round(h), x) <= 1.05 for x in deja[k])
            if porte:
                Z.add((k, porte[0]))
            elif nouveau:
                Z.add((k, round(h)))
    return Z


def verifier(V, C, prov, deja):
    Z = zones_actuelles(C, prov, deja)
    if Z != V['zones']:
        manque, trop = sorted(Z - V['zones']), sorted(V['zones'] - Z)
        raise ValidationPerimee(
            'Les fichiers de Validation/ ne correspondent plus aux données.\n'
            f'  zones nouvelles : {manque}\n  zones disparues : {trop}\n'
            'Relancer permutation_5corpus.py (--decalage-max 6 puis 12) et route_b_nul.py.')


def _q(V, k, cle_val):
    return min(V['q6'].get((k, cle_val), 1.0), V['q12'].get((k, cle_val), 1.0))


def statut_fiche(k, f0, C, prov, V):
    """Formant retenu de SOL. Rend dict(statut, route, n_corpus, corpus, q_A, q_B)."""
    route, _ = SF.statut(k, f0, C, prov)
    zone = next(((h, cs) for h, cs in SF.centres_etablis(k, C, prov)
                 if _dt(f0, h) <= SF.SEUIL_PROCHE), None)
    corpus = sorted(zone[1]) if zone else ['SOL']
    qA = _q(V, k, f0) if zone else 1.0
    qB = V['qB'].get((k, f0), 1.0)
    if zone and len(zone[1]) >= SEUIL_REPLIQUE:
        s = 'répliqué'
    elif qA <= SEUIL_Q or qB <= SEUIL_Q:
        s = 'probable'
    else:
        s = 'observé'
    return dict(statut=s, route=route, n_corpus=len(corpus), corpus=corpus,
                q_A=qA if zone else None, q_B=qB if (k, f0) in V['qB'] else None)


def charger_marges(etude):
    """{chemin relatif du fichier de spectres: résultat} pour la largeur 1/3 d'octave."""
    p = os.path.join(etude, 'Validation', 'marge-detection.json')
    if not os.path.exists(p):
        return {}
    return {k.split(' · ')[0]: v for k, v in json.load(open(p, encoding='utf-8')).items()
            if k.endswith('0.33 oct')}


def marge_sol(M, fiche_base):
    return M.get('Mesures/SOL/spectres/%s.spectres.txt' % fiche_base)


def statut_instrument(k, fiche_base, C, M):
    """Statut d'un instrument SANS formant retenu dans SOL (PROTOCOLE.md § 5, v1.2).
    Rend (statut, explication)."""
    ext = {c: C[c].get(k) for c in C if c != 'SOL' and C[c].get(k)}
    if ext:
        return ('observé hors SOL', 'candidats retenus dans ' + ', '.join(
            '{} ({})'.format(c, ' · '.join('%d Hz' % f for f in v)) for c, v in sorted(ext.items()))
            + ', sans accord entre corpus')
    m = marge_sol(M, fiche_base)
    if not m or not m.get('domaine_hz'):
        return 'indéterminé', 'marge de détection non mesurée ou domaine vide'
    if m.get('marge_db') is None or m['marge_db'] > SEUIL_MARGE_DB:
        return 'indéterminé', ('couverture insuffisante : domaine exploré {}–{} Hz ({} demi-tons), '
                               'marge {}'.format(m['domaine_hz'][0], m['domaine_hz'][1],
                                                 m['domaine_demi_tons'],
                                                 'non atteinte à 12 dB' if m.get('marge_db') is None
                                                 else '%g dB' % m['marge_db']))
    # Chaque corpus externe où l'instrument existe doit AUSSI avoir une marge mesurée
    # ≤ seuil : un corpus aveugle ne confirme pas une absence.
    for c in C:
        if c == 'SOL' or k not in C[c]:
            continue
        mc = next((v for f, v in M.items() if f.startswith('Mesures/%s/' % c)
                   and SF.cle(os.path.basename(f)[:-len('.spectres.txt')]) == k), None)
        if not mc or mc.get('marge_db') is None or mc['marge_db'] > SEUIL_MARGE_DB:
            return 'indéterminé', ('marge ≤ {:g} dB dans SOL, mais {} {}'.format(
                m['marge_db'], c, 'non mesuré' if not mc else
                'n\'explore aucune bande' if not mc.get('domaine_hz') else
                'insuffisamment sensible'))
    return 'non détecté', 'aucun formant ≥ {:g} dB (1/3 oct) dans {}–{} Hz, dans tous les corpus'.format(
        m['marge_db'], m['domaine_hz'][0], m['domaine_hz'][1])


def statut_hors_sol(k, h, cs, V):
    """Zone route A qu'aucune fiche ne porte."""
    if len(cs) >= SEUIL_REPLIQUE:
        return 'répliqué'
    return 'probable' if _q(V, k, round(h)) <= SEUIL_Q else 'observé'
