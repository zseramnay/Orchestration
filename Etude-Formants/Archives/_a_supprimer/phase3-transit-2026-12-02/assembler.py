#!/usr/bin/env python3
"""Assemble une fiche : en-tête YAML + titre + bannière générée (conservés) + nouveau corps."""
import glob, os, re, sys
ICI = os.path.dirname(os.path.abspath(__file__))
INST = os.path.join(ICI, '..', '..', 'Instruments')
for c in sorted(glob.glob(os.path.join(ICI, '[0-9][0-9]-*.md'))):
    b = os.path.basename(c)
    cible = glob.glob(os.path.join(INST, '*', b))
    assert len(cible) == 1, b
    t = open(cible[0], encoding='utf-8').read()
    m = re.match(r'^(---\n.*?\n---\n\s*# [^\n]+\n\n(?:>[^\n]*\n)+)', t, re.S)
    assert m, 'bannière introuvable : ' + b
    corps = open(c, encoding='utf-8').read().strip('\n')
    assert '<!-- DEBUT-TRAVAUX-27-10 -->' in corps and corps.startswith('## Mesure'), b
    open(cible[0], 'w', encoding='utf-8').write(m.group(1) + '\n' + corps + '\n')
    print('  assemblé', b)
