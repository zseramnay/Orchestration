#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
mesurer_variantes.py — sourdines et pupitres, mesurés depuis l'audio avec la chaîne
gelée (`formants_lib`, PROTOCOLE.md § 2–3), dans les quatre corpus qui en contiennent.

Historique. Les sourdines de SOL et les pupitres de Yan_Adds avaient été mesurés le
23/10 (`Mesures/SOL/variantes-*.json`), ceux de ZSamples le 24/10 (`Mesures/ZSamples/
*+*.json`), mais aucun spectre n'avait été conservé (~/work/out, perdu) et Xsamples et
VO n'avaient jamais été lus pour leurs sourdines. Les fiches avaient été suspendues
(`_REPLICATION.md` § Sourdines). Ce script reconstruit tout depuis les WAV/AIF.

Noms : ceux de ZSamples (« Trompette+cup », « Trombone ténor+wah fermé »…), qui servent
de clé d'appariement entre corpus (`statut_formants.cle`). Correspondances de sourdines :
  sèche  = straight (SOL sordina_straight ; ZSamples straight* ; Xsamples straight_mute ;
           pour le cor et le tuba, la sourdine non nommée de SOL — confirmé par Yan
           Maresz le 02/12 — et le con_sord du cor de Xsamples)
  cup    = cup (SOL ; ZSamples cup/cup_metal/cup_open ; Xsamples cup_mute, trombone cup_open)
  harmon = harmon (Xsamples harmon_mute)
  wah    = wahwah tige enfoncée, ouvert / fermé (SOL ordinario_open / _closed)
  piombo = sordina_piombo (SOL) = practice_mute (ZSamples, métal au violoncelle)
         = hotel-mute (VO)
  sourdine (cordes) = con_sordino (ZSamples : caoutchouc au violoncelle ; VO con-sordino)
  bouché = cor bouché : à la main dans SOL (Horn/stopped) et Xsamples (stopped) ; sourdine
           de bouché fermée dans ZSamples (stop_mute_closed), seule disponible — ajouté le
           03/12 à la demande de Yan Maresz
Arbitrage du 24/10 conservé pour le reste : bucket, whisper, cup fermé, etc. restent hors étude.

Sorties : Etude-Formants/Mesures/Variantes/<corpus>/<nom>.spectres.txt et <nom>.json

Usage :  python3 mesurer_variantes.py --corpus SOL --racine DOSSIER_CONTENANT_FullSOL2020_ET_Yan_Adds-Divers
         python3 mesurer_variantes.py --corpus ZSamples,Xsamples,VO --racine-ext "/Volumes/…/Instrumental_formants sounds"
"""
import argparse, json, os, sys

ICI = os.path.dirname(os.path.abspath(__file__))
ETUDE = os.path.join(os.path.dirname(os.path.dirname(ICI)), 'Etude-Formants')
sys.path.insert(0, ICI)
import formants_lib as FL   # noqa: E402
import corpus as CP         # noqa: E402

B, W, S, Y = 'FullSOL2020/Brass', 'FullSOL2020/Winds', 'FullSOL2020/Strings', 'Yan_Adds-Divers/Strings'

# ── SOL : (nom, instrument de base, groupe, dossier, technique) ────────────────
SOL = [
    ('Trompette+cup',               'Trompette', 'sourdine', B + '/Trumpet_C+sordina_cup', 'ordinario'),
    ('Trompette+harmon',            'Trompette', 'sourdine', B + '/Trumpet_C+sordina_harmon', 'ordinario'),
    ('Trompette+sourdine sèche',    'Trompette', 'sourdine', B + '/Trumpet_C+sordina_straight', 'ordinario'),
    ('Trompette+wah ouvert',        'Trompette', 'sourdine', B + '/Trumpet_C+sordina_wah', 'ordinario_open'),
    ('Trompette+wah fermé',         'Trompette', 'sourdine', B + '/Trumpet_C+sordina_wah', 'ordinario_closed'),
    ('Trombone ténor+cup',          'Trombone ténor', 'sourdine', B + '/Trombone+sordina_cup', 'ordinario'),
    ('Trombone ténor+harmon',       'Trombone ténor', 'sourdine', B + '/Trombone+sordina_harmon', 'ordinario'),
    ('Trombone ténor+sourdine sèche', 'Trombone ténor', 'sourdine', B + '/Trombone+sordina_straight', 'ordinario'),
    ('Trombone ténor+wah ouvert',   'Trombone ténor', 'sourdine', B + '/Trombone+sordina_wah', 'ordinario_open'),
    ('Trombone ténor+wah fermé',    'Trombone ténor', 'sourdine', B + '/Trombone+sordina_wah', 'ordinario_closed'),
    ('Cor+sourdine sèche',          'Cor', 'sourdine', B + '/Horn+sordina', 'ordinario'),
    # Cor bouché (main) : technique « stopped » du dossier Horn. Ajouté le 03/12 à la
    # demande de Yan Maresz (levée de l'arbitrage du 24/10 pour le bouché seulement).
    ('Cor bouché',                  'Cor', 'sourdine', B + '/Horn', 'stopped'),
    ('Tuba basse+sourdine sèche',   'Tuba basse', 'sourdine', B + '/Bass_Tuba+sordina', 'ordinario'),
    ('Hautbois+sourdine',           'Hautbois', 'sourdine', W + '/Oboe+sordina', 'ordinario'),
    ('Basson+sourdine',             'Basson', 'sourdine', W + '/Bassoon+sordina', 'ordinario'),
    ('Violon+sourdine',             'Violon', 'sourdine', S + '/Violin+sordina', 'ordinario'),
    ('Violon+piombo',               'Violon', 'sourdine', S + '/Violin+sordina_piombo', 'ordinario'),
    ('Alto+sourdine',               'Alto', 'sourdine', S + '/Viola+sordina', 'ordinario'),
    ('Alto+piombo',                 'Alto', 'sourdine', S + '/Viola+sordina_piombo', 'ordinario'),
    ('Violoncelle+sourdine',        'Violoncelle', 'sourdine', S + '/Violoncello+sordina', 'ordinario'),
    ('Violoncelle+piombo',          'Violoncelle', 'sourdine', S + '/Violoncello+sordina_piombo', 'ordinario'),
    ('Contrebasse+sourdine',        'Contrebasse', 'sourdine', S + '/Contrabass+sordina', 'ordinario'),
    ('Pupitre de violons',          'Violon', 'pupitre', Y + '/Violin-Ensemble', 'ordinario'),
    ('Pupitre d\'altos',            'Alto', 'pupitre', Y + '/Viola-Ensemble', 'ordinario'),
    ('Pupitre de violoncelles',     'Violoncelle', 'pupitre', Y + '/Violoncello-Ensemble', 'ordinario'),
    ('Pupitre de contrebasses',     'Contrebasse', 'pupitre', Y + '/Contrabass-Ensemble', 'non-vibrato'),
    ('Pupitre de violons+sourdine', 'Violon', 'pupitre', Y + '/Violin-Ensemble-sordina', 'ordinario'),
    ('Pupitre d\'altos+sourdine',   'Alto', 'pupitre', Y + '/Viola-Ensemble-sordina', 'ordinario'),
    ('Pupitre de violoncelles+sourdine', 'Violoncelle', 'pupitre', Y + '/Violoncello-Ensemble-sordina', 'ordinario'),
]

# ── ZSamples : technique lue dans le NOM (repris de zsamples.CONFIG) ──────────
STRAIGHT = ['straight', 'straight_metal', 'straight_wood']
CUP = ['cup', 'cup_metal', 'cup_open']
ZS = [  # (nom, base, dossier, techniques)
    ('Trompette+cup', 'Trompette', 'trumpets/trumpet_in_c', CUP),
    ('Trompette+harmon', 'Trompette', 'trumpets/trumpet_in_c', ['harmon']),
    ('Trompette+sourdine sèche', 'Trompette', 'trumpets/trumpet_in_c', STRAIGHT),
    ('Trompette+wah ouvert', 'Trompette', 'trumpets/trumpet_in_c', ['wahwah_stem_in_open']),
    ('Trompette+wah fermé', 'Trompette', 'trumpets/trumpet_in_c', ['wahwah_stem_in_closed']),
    ('Trombone ténor+cup', 'Trombone ténor', 'trombones/tenor_trombone', CUP),
    ('Trombone ténor+harmon', 'Trombone ténor', 'trombones/tenor_trombone', ['harmon']),
    ('Trombone ténor+sourdine sèche', 'Trombone ténor', 'trombones/tenor_trombone', STRAIGHT),
    ('Trombone ténor+wah ouvert', 'Trombone ténor', 'trombones/tenor_trombone', ['wahwah_stem_in_open']),
    ('Trombone ténor+wah fermé', 'Trombone ténor', 'trombones/tenor_trombone', ['wahwah_stem_in_closed']),
    ('Cor+sourdine sèche', 'Cor', 'horns/horn_in_f', ['straight_mute']),
    # ZSamples n'a pas de bouché à la main : sourdine de bouché (stop mute) fermée.
    ('Cor bouché', 'Cor', 'horns/horn_in_f', ['stop_mute_closed']),
    ('Tuba basse+sourdine sèche', 'Tuba basse', 'tubas/bass_tuba', STRAIGHT),
    ('Violon+sourdine', 'Violon', 'violin', ['con_sordino']),
    ('Violon+piombo', 'Violon', 'violin', ['practice_mute']),
    ('Alto+sourdine', 'Alto', 'viola', ['con_sordino']),
    ('Alto+piombo', 'Alto', 'viola', ['practice_mute']),
    ('Violoncelle+sourdine', 'Violoncelle', 'violoncello', ['con_sordino_rubber']),
    ('Violoncelle+piombo', 'Violoncelle', 'violoncello', ['practice_mute_metal']),
    ('Contrebasse+sourdine', 'Contrebasse', 'double_bass', ['con_sordino']),
    ('Contrebasse+piombo', 'Contrebasse', 'double_bass', ['practice_mute']),
]

# ── Xsamples et VO : descripteurs au format de corpus.py ──────────────────────
XS = dict(corpus='Xsamples', sous='Xsamples ', extensions=['.aif'], separateurs=['_'],
          dyn_alias={'forte': 'f', 'piano': 'p', 'mf': 'mf'}, exclure=['NoPitch'],
          corriger_accord=False, configurations=[
              dict(nom='Trompette+cup', base='Trompette', technique='cup', dossiers=['trumpet/cup_mute'], dyn_depuis='dossier'),
              dict(nom='Trompette+harmon', base='Trompette', technique='harmon', dossiers=['trumpet/harmon_mute'], dyn_depuis='dossier'),
              dict(nom='Trompette+sourdine sèche', base='Trompette', technique='straight', dossiers=['trumpet/straight_mute'], dyn_depuis='dossier'),
              dict(nom='Trombone ténor+cup', base='Trombone ténor', technique='cup', dossiers=['trombone/cup_open'], dyn_depuis='dossier'),
              dict(nom='Cor+sourdine sèche', base='Cor', technique='straight', dossiers=['french_horn/con_sord'], dyn_depuis='dossier'),
              dict(nom='Cor bouché', base='Cor', technique='stopped', dossiers=['french_horn/stopped'], dyn_depuis='dossier'),
          ])
VO = dict(corpus='VO', sous='VO', extensions=['.AIF', '.aif'], separateurs=['-'],
          dyn_alias={}, exclure=['NoPitch'], corriger_accord=True, configurations=[
              dict(nom='Violon+sourdine', base='Violon', technique='sourdine', dossiers=['violin/con-sordino'], corde_depuis='dossier'),
              dict(nom='Violon+piombo', base='Violon', technique='piombo', dossiers=['violin/hotel-mute'], corde_depuis='dossier'),
              dict(nom='Alto+sourdine', base='Alto', technique='sourdine', dossiers=['viola/con-sordino'], corde_depuis='dossier'),
              dict(nom='Alto+piombo', base='Alto', technique='piombo', dossiers=['viola/hotel-mute'], corde_depuis='dossier'),
              dict(nom='Violoncelle+sourdine', base='Violoncelle', technique='sourdine', dossiers=['violoncello/con-sordino'], corde_depuis='dossier'),
              dict(nom='Violoncelle+piombo', base='Violoncelle', technique='piombo', dossiers=['violoncello/hotel-mute'], corde_depuis='dossier'),
              dict(nom='Contrebasse+sourdine', base='Contrebasse', technique='sourdine', dossiers=['double-bass/con-sordino'], corde_depuis='dossier'),
          ])


def ecrire(sortie, nom, res, config):
    res['_config'] = config
    json.dump(res, open(os.path.join(sortie, nom + '.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1, default=float)
    ret = [(round(x['hz']), x['verdict']) for x in res.get('formants', [])
           if not str(x['verdict']).startswith(('rejet', 'non'))]
    print('  {:34s} n={:4} {}'.format(nom, res.get('n', 0), ret or res.get('erreur', '—')), flush=True)


def sol(racine, sortie, garde):
    for nom, base, groupe, dossier, tech in SOL:
        if garde and nom not in garde:
            continue
        sp = os.path.join(sortie, nom + '.spectres.txt')
        ok, ko, tot = FL.ecrire_spectres(racine, dossier, [tech], sp)
        res = FL.mesurer(sp) if ok >= 5 else dict(erreur='%d spectres' % ok, formants=[])
        ecrire(sortie, nom, res, dict(corpus='SOL', nom=nom, instrument=base, groupe=groupe,
                                      provenance='VSL' if groupe == 'pupitre' else 'IRCAM',
                                      source=dossier + '/' + tech, n_wav=tot, n_echecs=ko))


def zsamples(racine, sortie, garde):
    for nom, base, dossier, techs in ZS:
        if garde and nom not in garde:
            continue
        fich = FL.lister_par_nom(os.path.join(racine, dossier), set(techs))
        sp = os.path.join(sortie, nom + '.spectres.txt')
        ok, ko, tot = FL.ecrire_spectres_liste([f for f, t, c in fich], sp, racine)
        res = FL.mesurer(sp) if ok >= 5 else dict(erreur='%d spectres' % ok, formants=[])
        ecrire(sortie, nom, res, dict(corpus='ZSamples', nom=nom, instrument=base, groupe='sourdine',
                                      provenance='ZSamples', source=dossier + ' : ' + '+'.join(techs),
                                      n_wav=tot, n_echecs=ko))


def par_descripteur(racine_ext, desc, sortie, garde):
    d = dict(desc, racine=os.path.join(racine_ext, desc['sous']))
    for cfg in desc['configurations']:
        if garde and cfg['nom'] not in garde:
            continue
        paires, rejets = CP.collecter(d, cfg)
        sp = os.path.join(sortie, cfg['nom'] + '.spectres.txt')
        ok, ko, motifs, r_med = CP.ecrire_spectres_normalises(paires, sp, desc['corriger_accord'])
        res = FL.mesurer(sp) if ok >= 5 else dict(erreur='%d spectres' % ok, formants=[])
        res['accord_corrige'] = desc['corriger_accord']
        res['accord_rapport'] = round(r_med, 4)
        if desc['corriger_accord'] and r_med != 1.0:     # remise dans les fréquences réelles
            for x in res.get('formants', []):
                if x.get('hz'):
                    x['hz'] = float(x['hz']) * r_med
        ecrire(sortie, cfg['nom'], res, dict(corpus=desc['corpus'], nom=cfg['nom'], instrument=cfg['base'],
                                             groupe='sourdine', provenance=desc['corpus'],
                                             source=' + '.join(cfg['dossiers']), n_wav=len(paires),
                                             n_echecs=ko, rejets={k: v for k, v in rejets.items()}))


def main():
    a = argparse.ArgumentParser()
    a.add_argument('--corpus', default='SOL,ZSamples,Xsamples,VO')
    a.add_argument('--racine', help='dossier contenant FullSOL2020/ et Yan_Adds-Divers/')
    a.add_argument('--racine-ext', default='/Volumes/Cicciottello 1T/Instrumental_formants sounds')
    a.add_argument('--seulement')
    o = a.parse_args()
    garde = {x.strip() for x in o.seulement.split(',')} if o.seulement else None
    for c in [x.strip() for x in o.corpus.split(',')]:
        sortie = os.path.join(ETUDE, 'Mesures', 'Variantes', c)
        os.makedirs(sortie, exist_ok=True)
        print('==', c, flush=True)
        if c == 'SOL':
            sol(o.racine, sortie, garde)
        elif c == 'ZSamples':
            zsamples(os.path.join(o.racine_ext, 'Zsamples'), sortie, garde)
        elif c == 'Xsamples':
            par_descripteur(o.racine_ext, XS, sortie, garde)
        elif c == 'VO':
            par_descripteur(o.racine_ext, VO, sortie, garde)


if __name__ == '__main__':
    main()
