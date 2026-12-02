# -*- coding: utf-8 -*-
"""
fig_variantes.py — une figure par sourdine ou pupitre (PROTOCOLE.md § 9).

Résidu local médian de la méthode 8 : en gris, l'instrument nu (ou le soliste) mesuré
dans SOL ; en couleur, la variante dans chaque corpus qui l'a enregistrée. Traits
verticaux : formants de la variante dans SOL, selon leur statut — plein foncé répliqué,
plein clair probable, tireté observé, pointillé rouge non retrouvé (absent de l'autre
exemplaire, qui l'aurait vu). Losanges : zones probables hors SOL.

Lit `Validation/variantes.json` et `Mesures/Variantes/*/*.json` ; l'instrument nu est
recalculé depuis `Mesures/SOL/spectres/`. Écrit `Site-v2/figures/variante-<slug>.png`
et complète `figures.json` (clé `variantes`).

Usage :  python3 fig_variantes.py
"""
import json, math, os, sys
import numpy as np

ICI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, ICI)
sys.path.insert(0, os.path.join(os.path.dirname(ICI), 'v7-formants-2026'))
import figures as FG                 # noqa: E402  (style, couleurs, titre)
import formants_lib as FL            # noqa: E402
import statut_formants as SF         # noqa: E402
from variantes_fiches import slug    # noqa: E402
import matplotlib.pyplot as plt      # noqa: E402

NU = {'Trompette': '14-trompette', 'Trombone ténor': '15-trombone-tenor', 'Cor': '13-cor',
      'Tuba basse': '17-tuba-basse', 'Hautbois': '05-hautbois', 'Basson': '07-basson',
      'Violon': '19-violon', 'Alto': '20-alto', 'Violoncelle': '21-violoncelle',
      'Contrebasse': '22-contrebasse'}
STYLE = {'répliqué': ('#222', 1.3, '-'), 'probable': ('#666', 1.1, '-'),
         'observé': ('#aaa', 0.8, '--'), 'non retrouvé': ('#c62828', 0.9, ':')}


def env_nu(inst, cache={}):
    if inst not in cache:
        p = os.path.join(FG.MESURES, 'SOL', 'spectres', NU[inst] + '.spectres.txt')
        med, nn, npt = FL.composite(FL.lire_spectres(p))
        cache[inst] = (list(FL.CENTRES), [None if np.isnan(m) else float(m) for m in med])
    return cache[inst]


def env_variante(corpus, nom):
    j = json.load(open(os.path.join(FG.MESURES, 'Variantes', corpus, nom + '.json'), encoding='utf-8'))
    e = j.get('enveloppe') or {}
    r = float(j.get('accord_rapport') or 1.0) if j.get('accord_corrige') else 1.0
    return [c * r for c in e.get('centres', [])], e.get('mediane', [])


def tracer(v, chemin):
    fig, ax = plt.subplots(figsize=(7.4, 3.5))
    axe, med = env_nu(v['instrument'])
    xs = [f for f, m in zip(axe, med) if m is not None]
    ys = [m for m in med if m is not None]
    ax.plot(xs, ys, lw=2.2, color='#cfd8dc', label=('%s nu' if v['groupe'] == 'sourdine'
                                                    else '%s soliste') % v['instrument'] + ' (SOL)',
            zorder=1)
    for c in FG.CORPUS:
        if c not in v['corpus']:
            continue
        a, m = env_variante(c, v['nom'])
        px = [f for f, y in zip(a, m) if y is not None]
        py = [y for y in m if y is not None]
        if len(px) >= 4:
            ax.plot(px, py, lw=1.4, color=FG.COULEUR_CORPUS[c], label=c, alpha=.9, zorder=2)
    ax.axhline(0, color='#999', lw=0.7, ls=':')
    ymin, ymax = ax.get_ylim()
    bas = ymin - (ymax - ymin) * 0.07
    ls = sorted(v['formants'], key=lambda l: l['hz'])
    for k, l in enumerate(ls):
        col, lw, st = STYLE[l['statut']]
        ax.axvline(l['hz'], color=col, lw=lw, ls=st, alpha=.9, zorder=0)
        ax.annotate(SF._note(l['hz']), (l['hz'], bas - (ymax - ymin) * 0.075 * (k % 2)),
                    ha='center', va='top', fontsize=7.5, color=col,
                    fontweight='bold' if l['statut'] in ('répliqué', 'probable') else 'normal',
                    bbox=dict(facecolor='white', edgecolor='none', pad=0.8))
    for h in v['hors_sol']:
        if h['statut'] == 'probable':
            ax.plot([h['hz']], [ymax], marker='D', color='#444', ms=6, zorder=3, clip_on=False)
    ax.set_ylim(bas - (ymax - ymin) * 0.20, ymax + (ymax - ymin) * 0.08)
    ax.set_xscale('log')
    ax.set_xlim(75, 9000)
    ax.set_xticks([100, 200, 500, 1000, 2000, 5000])
    ax.set_xticklabels(['100', '200', '500', '1 k', '2 k', '5 k'])
    ax.set_xlabel('fréquence (Hz, échelle logarithmique)')
    ax.set_ylabel('résidu local médian (dB)')
    n = {s: sum(1 for l in ls if l['statut'] == s) for s in STYLE}
    sous = ('aucun formant retenu dans SOL' if not ls else
            '{} formant{} dans SOL · {} probable · {} non retrouvé'.format(
                len(ls), 's' if len(ls) > 1 else '', n['probable'] + n['répliqué'], n['non retrouvé']))
    hp = sum(1 for h in v['hors_sol'] if h['statut'] == 'probable')
    if hp:
        sous += ' · {} probable hors SOL (◆)'.format(hp)
    FG.titre(ax, v['nom'].replace('+', ' + '), sous)
    ax.legend(loc='upper left', ncol=5, fontsize=7.5)
    fig.savefig(chemin)
    plt.close(fig)


def main():
    V = json.load(open(os.path.join(FG.ETUDE, 'Validation', 'variantes.json'), encoding='utf-8'))
    os.makedirs(FG.SORTIE, exist_ok=True)
    faites = {}
    for k, v in V['variantes'].items():
        nom = 'variante-%s.png' % slug(v['nom'])
        tracer(v, os.path.join(FG.SORTIE, nom))
        faites[slug(v['nom'])] = nom
        print('  ', nom)
    pm = os.path.join(FG.SORTIE, 'figures.json')
    M = json.load(open(pm, encoding='utf-8')) if os.path.exists(pm) else {}
    M['variantes'] = faites
    json.dump(M, open(pm, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(len(faites), 'figures de variantes')


if __name__ == '__main__':
    main()
