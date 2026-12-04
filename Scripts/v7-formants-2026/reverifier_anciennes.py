#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""reverifier_anciennes.py — revérifie avec la chaîne v7 trois conclusions de l'ancienne étude.

1. La « zone de convergence /o/–/ɑ/ » (377–506 Hz) : domaine de la méthode 8, formants
   retenus dans la zone, cellules de la carte vocalique (méthode 12) dont F1 y tombe.
2. La « triple convergence » de la clarinette en Sib : candidats de la méthode 8 vers 1,1 kHz
   et domaine du cor anglais.
3. L'effet des sourdines de cuivres sur les composantes spectrales de l'ancien indice de volume
   (étendue / centroïde, part d'amplitude sous 1 kHz), recalculées sur les spectres sans attaque
   de `Mesures/` par `descripteurs_variantes.py`, notes communes à l'instrument nu et à la variante.

Aucune mesure nouvelle : tout est lu dans `Resultats-v7/` et `Mesures/`.
Sorties : `Mesures/Reverification-anciennes/*.csv`. Rapport : `Instruments/_REVERIFICATION-ANCIENNES.md`.

Usage : python3 reverifier_anciennes.py --racine ETUDE
"""
import argparse, csv, json, os, re

ZONE = (377.0, 506.0)
# membres nommés de l'ancien cluster (build_synthese_html_docx.py v4), hors saxophone (absent de l'étude)
ANCIEN_CLUSTER = {'Cor en Fa': 388, 'Cor anglais': 452, 'Clarinette en Sib': 463,
                  'Basson': 495, 'Violon': 506}
CARTE_NOM = {'Cor en Fa': 'Cor'}
def ecrire(p, champs, lignes):
    with open(p, 'w', encoding='utf-8', newline='') as f:
        w = csv.DictWriter(f, champs)
        w.writeheader()
        w.writerows(lignes)


def main():
    a = argparse.ArgumentParser()
    a.add_argument('--racine', required=True)
    o = a.parse_args()
    R = o.racine
    out = os.path.join(R, 'Mesures', 'Reverification-anciennes')
    os.makedirs(out, exist_ok=True)
    inst = {r['instrument']: r for r in csv.DictReader(open(os.path.join(R, 'Resultats-v7', 'instruments-v7.csv'), encoding='utf-8'))}
    form = list(csv.DictReader(open(os.path.join(R, 'Resultats-v7', 'formants-v7.csv'), encoding='utf-8')))
    carte = json.load(open(os.path.join(R, 'Mesures', 'SOL', 'carte-vocalique-SOL-2026-10-27.json'), encoding='utf-8'))
    repl = {(r['instrument'], r['registre'], r['dynamique']): r for r in
            csv.DictReader(open(os.path.join(R, 'Mesures', 'Verification-Vocalique', 'par-cellule.csv'), encoding='utf-8'))}

    # 1a. méthode 8 sur les membres de l'ancien cluster
    l1 = []
    for nom, f1 in ANCIEN_CLUSTER.items():
        i = inst[nom]
        dmin = float(i['domaine_min_hz'])
        dans = [f"{x['hz']} Hz ({x['statut'] or x['verdict']}; {x['corpus']})" for x in form
                if x['instrument'] == nom and ZONE[0] <= float(x['hz']) <= ZONE[1]]
        l1.append({'instrument': nom, 'ancien_F1_hz': f1, 'domaine_methode8_hz': f"{i['domaine_min_hz']}–{i['domaine_max_hz']}",
                   'zone_mesurable': 'oui' if dmin <= ZONE[1] else 'non',
                   'formants_v7_dans_zone': ' · '.join(dans) or 'aucun'})
    ecrire(os.path.join(out, 'zone-o-a-methode8.csv'), list(l1[0]), l1)

    # 1b. méthode 12 : toutes les cellules assignables dont F1 tombe dans la zone
    l2 = []
    for nom, v in carte.items():
        for c in v['cellules']:
            if c.get('statut') == 'assignable' and c.get('F1_hz') and ZONE[0] <= c['F1_hz'] <= ZONE[1]:
                l2.append({'instrument': nom, 'registre': c['registre'], 'dynamique': c['dynamique'],
                           'F1_hz': c['F1_hz'], 'F2_hz': c['F2_hz'], 'voyelle': c['voyelle'],
                           'F1_egal_f0': 'oui' if 'F1=f0' in c.get('marques', []) else '',
                           'corpus': repl[k]['corpus'] if (k := (nom, c['registre'], c['dynamique'])) in repl else 'SOL seul',
                           'voyelles_par_corpus': repl[k]['voyelles'] if k in repl else c['voyelle'],
                           'meme_voyelle_partout': repl[k]['accord_voyelle'] if k in repl else ''})
    ecrire(os.path.join(out, 'zone-o-a-methode12.csv'), list(l2[0]), l2)
    membres = {}
    for nom in ANCIEN_CLUSTER:
        cn = CARTE_NOM.get(nom, nom)
        cel = carte[cn]['cellules']
        membres[nom] = (sum(1 for x in l2 if x['instrument'] == cn), len(cel))

    # 2. clarinette
    l3 = [{'instrument': x['instrument'], 'hz': x['hz'], 'note': x['note'], 'verdict': x['verdict'],
           'statut': x['statut'], 'corpus': x['corpus']} for x in form
          if x['instrument'] in ('Clarinette en Sib', 'Cor anglais')]
    ecrire(os.path.join(out, 'clarinette-cor-anglais.csv'), list(l3[0]), l3)

    # 3. sourdines de cuivres : composantes spectrales de l'ancien indice de volume
    import descripteurs_variantes as D
    l4 = []
    for nom in ('Trombone ténor', 'Trompette'):
        for corpus in ('SOL', 'ZSamples', 'Xsamples', 'VO'):
            dv = os.path.join(R, 'Mesures', 'Variantes', corpus)
            for fn in sorted(os.listdir(dv)):
                if not (fn.startswith(nom + '+') and fn.endswith('.spectres.txt')):
                    continue
                d = D.deplacement(corpus, nom, fn[:-len('.spectres.txt')])
                if not d:
                    continue
                l4.append({'corpus': corpus, 'variante': fn[:-len('.spectres.txt')], 'notes_communes': d['notes'],
                           'centroide_nu_hz': round(d['centroide'][0]), 'centroide_var_hz': round(d['centroide'][1]),
                           'etendue_sur_centroide_nu': round(d['etendue'][0], 2), 'etendue_sur_centroide_var': round(d['etendue'][1], 2),
                           'energie_sous_1kHz_nu': round(d['sous_1k'][0], 2), 'energie_sous_1kHz_var': round(d['sous_1k'][1], 2),
                           'sens_volume': d['sens_volume']})
    ecrire(os.path.join(out, 'sourdines-volume.csv'), list(l4[0]), l4)

    print('Zone /o/–/ɑ/, méthode 8 :')
    for x in l1:
        print(f"  {x['instrument']:18s} mesurable={x['zone_mesurable']:3s} {x['formants_v7_dans_zone']}")
    print('Zone /o/–/ɑ/, méthode 12 : cellules assignables dans la zone, par voyelle :',
          {v: sum(1 for x in l2 if x['voyelle'] == v) for v in sorted({x['voyelle'] for x in l2})})
    for nom, (n, t) in membres.items():
        print(f'  {nom:18s} {n}/{t} cellules')
    print('Sourdines :')
    for x in l4:
        print(f"  {x['corpus']:9s} {x['variante']:30s} {x['etendue_sur_centroide_nu']}→{x['etendue_sur_centroide_var']}  "
              f"{x['energie_sous_1kHz_nu']}→{x['energie_sous_1kHz_var']}  {x['sens_volume']}")


if __name__ == '__main__':
    main()
