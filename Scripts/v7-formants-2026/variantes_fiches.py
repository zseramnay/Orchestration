#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
variantes_fiches.py — fiches et CSV des sourdines et des pupitres, ENTIÈREMENT générés
depuis `Validation/variantes.json` (variantes_validation.py). PROTOCOLE.md § 9.

Une fiche par instrument de base (`Instruments/Variantes/<instrument>.md`), une section
par variante. Rien n'y est écrit à la main : l'interprétation d'ensemble est dans
`Instruments/_SOURDINES-PUPITRES.md`. Les marqueurs `<!-- FIGURE nom -->` reçoivent les
figures de `fig_variantes.py` sur le site.

Sorties
    Instruments/Variantes/<slug>.md
    Resultats-v7/formants-variantes.csv
Usage :  python3 variantes_fiches.py
"""
import csv, json, math, os, re, sys, time, unicodedata

ICI = os.path.dirname(os.path.abspath(__file__))
ETUDE = os.path.join(os.path.dirname(os.path.dirname(ICI)), 'Etude-Formants')
sys.path.insert(0, ICI)
import statut_formants as SF   # noqa: E402

ORDRE_INST = ['Trompette', 'Trombone ténor', 'Cor', 'Tuba basse', 'Hautbois', 'Basson',
              'Violon', 'Alto', 'Violoncelle', 'Contrebasse']
CORPUS = ['SOL', 'ZSamples', 'Xsamples', 'VO']


def slug(s):
    s = unicodedata.normalize('NFD', s)
    s = ''.join(c for c in s if unicodedata.category(c) != 'Mn').lower()
    return re.sub(r'[^a-z0-9]+', '-', s).strip('-')


def note(hz):
    return SF._note(hz)


def fq(q):
    if q is None:
        return '—'
    return '< 0,001' if q < 0.001 else ('%.3f' % q).replace('.', ',')


def hz(h):
    return '{:,}'.format(int(h)).replace(',', ' ')


def liste_formants(fs):
    r = [f for f in fs if str(f['verdict']).startswith('retenu')]
    g = [f for f in fs if str(f['verdict']).startswith('fragile')]
    s = ', '.join('%s Hz' % hz(f['hz']) for f in sorted(r, key=lambda f: f['hz'])) or 'aucun'
    if g:
        s += ' · fragiles : ' + ', '.join('*%s*' % hz(f['hz']) for f in sorted(g, key=lambda f: f['hz']))
    return s


def ligne_exemplaire(l):
    inj = l.get('injection') or {}
    if l['statut'] == 'non retrouvé':
        return 'absent de %s, qui l\'aurait vu à %s dB' % (
            ' et '.join(inj), ('%.1f' % max(2.0, float(l['residu'] or 0))).replace('.', ','))
    if l.get('proches'):
        return 'voisin à ≤ 1 demi-ton : ' + ' · '.join(
            '%s %s' % (c, '/'.join(hz(x) for x in v)) for c, v in l['proches'].items())
    if l.get('fragiles'):
        return 'candidat fragile au même endroit : ' + ' · '.join(
            '%s %s' % (c, '/'.join(hz(x) for x in v)) for c, v in l['fragiles'].items())
    if inj:
        return ' · '.join('%s : %s' % (c, v['resultat']) for c, v in inj.items())
    return '—'


def lecture(v):
    """Phrases générées, sans interprétation acoustique."""
    out = []
    ls = v['formants']
    forts = [l for l in ls if l['statut'] in ('répliqué', 'probable')]
    nr = [l for l in ls if l['statut'] == 'non retrouvé']
    hors = [h for h in v['hors_sol'] if h['statut'] == 'probable']
    ext = [c for c in v['corpus'] if c != 'SOL']
    if not v['corpus'].get('SOL'):
        out.append('Variante absente de SOL : seuls les formants de %s sont rapportés, '
                   'comme observés dans un seul corpus.' % ', '.join(ext))
    elif not ls:
        out.append('Aucun formant retenu dans SOL.')
    if v['groupe'] == 'pupitre':
        out.append('Aucun autre corpus ne contient ce pupitre : ses formants restent '
                   '« observés ». La comparaison au soliste ci-dessous est descriptive : '
                   'le pupitre (VSL) et le soliste (IRCAM) ne sont pas le même enregistrement.')
    elif not ext:
        out.append('Aucun autre corpus ne contient cette sourdine : statut « observé » au mieux.')
    for l in forts:
        out.append('**%s Hz (%s)** est retrouvé dans %s au même point de grille et dépasse '
                   'le hasard (q %s sous N2 ±6, %s sous ±12) : **%s**.' % (
                       hz(l['hz']), note(l['hz']), ' + '.join(c for c in l['corpus'] if c != 'SOL'),
                       fq(l['q_d6']), fq(l['q_d12']), l['statut']))
    for h in hors:
        out.append('**%s Hz (%s)**, absent de SOL, est commun à %s : **probable hors SOL** '
                   '(q %s / %s).' % (hz(h['hz']), note(h['hz']), ' et '.join(h['corpus']),
                                     fq(h['q_d6']), fq(h['q_d12'])))
    if nr:
        out.append('%s : %s n\'existe pas dans l\'autre exemplaire enregistré, qui l\'aurait '
                   'pourtant montré. C\'est une propriété de **cette** sourdine-là, pas du type '
                   'de sourdine.' % (', '.join('%s Hz' % hz(l['hz']) for l in nr),
                                     'ce formant' if len(nr) == 1 else 'aucun de ces formants'))
    o = v['ordinario']
    if v['corpus'].get('SOL') and o['formants_nu'] is not None:
        nu = o['formants_nu']
        if nu:
            out.append('Par rapport à l\'instrument %s (fiche SOL : %s) : %s conservé%s, '
                       '%s disparu%s, %s apparu%s.' % (
                           'nu' if v['groupe'] == 'sourdine' else 'soliste',
                           ', '.join(hz(x) for x in nu),
                           len(o['conserves']), 's' if len(o['conserves']) > 1 else '',
                           len(o['disparus']), 's' if len(o['disparus']) > 1 else '',
                           len(o['apparus']), 's' if len(o['apparus']) > 1 else ''))
        else:
            out.append('L\'instrument %s n\'a aucun formant retenu dans SOL : tout formant de '
                       'la variante est nouveau.' % ('nu' if v['groupe'] == 'sourdine' else 'soliste'))
    return out


def section(k, v):
    L = ['## %s' % v['nom'].replace('+', ' + '), '', '<!-- FIGURE variante-%s -->' % slug(v['nom']), '']
    L += ['| Corpus | Source | Notes | ρ | Formants retenus |', '|---|---|---|---|---|']
    for c in CORPUS:
        if c in v['corpus']:
            x = v['corpus'][c]
            L.append('| %s | `%s` | %s | %s | %s |' % (c, x['source'], x['n'], x['rho'],
                                                       liste_formants(x['formants'])))
    L.append('')
    if v['formants']:
        L += ['| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | '
              'Autre exemplaire |', '|---|---|---|---|---|---|']
        for l in sorted(v['formants'], key=lambda l: l['hz']):
            L.append('| **%s Hz** | %s | %s | %s | %s · %s | %s |' % (
                hz(l['hz']), note(l['hz']), l['statut'], ' + '.join(l['corpus']),
                fq(l['q_d6']), fq(l['q_d12']), ligne_exemplaire(l)))
        L.append('')
    if v['hors_sol']:
        L += ['| Zone hors SOL | Note | Statut | Corpus | q N2 ±6 · ±12 |', '|---|---|---|---|---|']
        for h in v['hors_sol']:
            L.append('| **%s Hz** | %s | %s | %s | %s · %s |' % (
                hz(h['hz']), note(h['hz']), h['statut'], ' + '.join(h['corpus']),
                fq(h['q_d6']), fq(h['q_d12'])))
        L.append('')
    if v['externes_seuls']:
        for c, fs in v['externes_seuls'].items():
            L.append('Formants retenus dans %s (observés hors SOL, un seul corpus) : %s.'
                     % (c, ', '.join('%s Hz (%s)' % (hz(x), note(x)) for x in fs) or 'aucun'))
        L.append('')
    o = v['ordinario']
    if v['corpus'].get('SOL') and o['formants_nu']:
        L += ['| Instrument %s | → variante |' % ('nu' if v['groupe'] == 'sourdine' else 'soliste'),
              '|---|---|']
        for b, w in o['conserves']:
            L.append('| %s Hz | conservé (%s Hz, %s demi-ton) |' % (
                    hz(b), hz(w), ('%+.1f' % (12 * math.log2(w / b))).replace('.', ',')))
        for b in o['disparus']:
            L.append('| %s Hz | disparu |' % hz(b))
        for w in o['apparus']:
            L.append('| — | apparu : %s Hz |' % hz(w))
        L.append('')
    L += ['**Lecture.** ' + ' '.join(lecture(v)), '']
    return L


def main():
    V = json.load(open(os.path.join(ETUDE, 'Validation', 'variantes.json'), encoding='utf-8'))
    par = {}
    for k, v in V['variantes'].items():
        par.setdefault(v['instrument'], []).append((k, v))
    dossier = os.path.join(ETUDE, 'Instruments', 'Variantes')
    os.makedirs(dossier, exist_ok=True)
    lignes_csv = []
    date = V['date']
    for inst in ORDRE_INST:
        vs = sorted(par.get(inst, []), key=lambda kv: (kv[1]['groupe'] != 'sourdine', kv[1]['nom']))
        if not vs:
            continue
        groupes = sorted({v['groupe'] for _, v in vs}, reverse=True)
        titre = '%s — %s' % (inst, ' et '.join({'sourdine': 'sourdines', 'pupitre': 'pupitres'}[g]
                                               for g in groupes))
        n = {s: sum(1 for _, v in vs for l in v['formants'] if l['statut'] == s)
             for s in ('répliqué', 'probable', 'observé', 'non retrouvé')}
        nh = sum(1 for _, v in vs for h in v['hors_sol'] if h['statut'] == 'probable')
        Y = ['---', 'id: variantes-%s' % slug(inst), 'nom: %s' % titre, 'instrument: %s' % inst,
             'variantes: %d' % len(vs),
             'n_replique: %d' % n['répliqué'], 'n_probable: %d' % n['probable'],
             'n_observe: %d' % n['observé'], 'n_non_retrouve: %d' % n['non retrouvé'],
             'n_probable_hors_sol: %d' % nh,
             'genere_par: Scripts/v7-formants-2026/variantes_fiches.py',
             'source: Validation/variantes.json (%s, %d tirages)' % (date, V['tirages']), '---', '']
        B = ['# %s' % titre, '',
             '> Fiche **générée** depuis `Validation/variantes.json` selon le '
             '[protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments '
             '(**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus '
             '**non retrouvé** — formant absent de l\'autre exemplaire enregistré alors que '
             'celui-ci l\'aurait montré à la même force. Les variantes forment une famille de '
             'tests séparée : les statuts de la fiche de l\'instrument ne sont pas touchés. '
             'Interprétation d\'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).',
             '',
             '| Variante | Corpus | Formants SOL | Hors SOL |', '|---|---|---|---|']
        for k, v in vs:
            fs = ', '.join('%s (%s)' % (hz(l['hz']), l['statut']) for l in sorted(v['formants'], key=lambda l: l['hz'])) or '—'
            hs = ', '.join('%s (%s)' % (hz(h['hz']), h['statut']) for h in v['hors_sol']) or '—'
            B.append('| [%s](#%s) | %s | %s | %s |' % (v['nom'].replace('+', ' + '),
                                                    slug(v['nom'].replace('+', ' + ')),
                                                    ' · '.join(c for c in CORPUS if c in v['corpus']), fs, hs))
        B.append('')
        for k, v in vs:
            B += section(k, v)
            for l in v['formants']:
                lignes_csv.append(dict(variante=v['nom'], instrument=inst, groupe=v['groupe'],
                                       hz=l['hz'], note=note(l['hz']), statut=l['statut'],
                                       route=l['route'], corpus=' + '.join(l['corpus']),
                                       q_d6=l['q_d6'] if l['q_d6'] is not None else '',
                                       q_d12=l['q_d12'] if l['q_d12'] is not None else '',
                                       residu_db=l['residu'], autre_exemplaire=ligne_exemplaire(l),
                                       fiche='Variantes/%s.md' % slug(inst)))
            for h in v['hors_sol']:
                lignes_csv.append(dict(variante=v['nom'], instrument=inst, groupe=v['groupe'],
                                       hz=h['hz'], note=note(h['hz']),
                                       statut=h['statut'] if h['statut'] != 'probable' else 'probable hors SOL',
                                       route='route A', corpus=' + '.join(h['corpus']),
                                       q_d6=h['q_d6'], q_d12=h['q_d12'], residu_db='',
                                       autre_exemplaire='', fiche='Variantes/%s.md' % slug(inst)))
            for c, fs in v['externes_seuls'].items():
                for x in fs:
                    lignes_csv.append(dict(variante=v['nom'], instrument=inst, groupe=v['groupe'],
                                           hz=x, note=note(x), statut='observé hors SOL',
                                           route='1 corpus', corpus=c, q_d6='', q_d12='',
                                           residu_db='', autre_exemplaire='',
                                           fiche='Variantes/%s.md' % slug(inst)))
        B += ['## Journal', '',
              '- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues '
              '(`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).',
              '- **%s** — mesures refaites depuis l\'audio dans SOL, ZSamples, Xsamples et VO '
              '(`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 '
              '(`Validation/variantes_validation.py`). Fiche générée.' % date, '']
        open(os.path.join(dossier, slug(inst) + '.md'), 'w', encoding='utf-8').write('\n'.join(Y + B))
        print('  Variantes/%s.md  %d variantes' % (slug(inst), len(vs)), n, 'hors SOL probables', nh)
    res = os.path.join(ETUDE, 'Resultats-v7', 'formants-variantes.csv')
    with open(res, 'w', newline='', encoding='utf-8') as fh:
        w = csv.DictWriter(fh, fieldnames=list(lignes_csv[0].keys()))
        w.writeheader()
        w.writerows(lignes_csv)
    print('→', res, len(lignes_csv), 'lignes')


if __name__ == '__main__':
    main()
