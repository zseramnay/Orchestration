# Rapport de reproduction — 2026-12-02 08:18

Commit du dépôt : `e8a8477` · espace de travail : `/sessions/rcw-01dxjquywuf2gtma7lrsbaoh/tmp/reproduction-hnzqtoh3`

## Niveau 1 — statut : fiches + mesures → formants-v7.csv

> Exécuté **avec la correction Mib ≠ Sib** (copie seulement).

```
formants-v7.csv : 65 formants (22 instruments)
instruments-v7.csv : 22 instruments
   dont route A : 23   indéterminé : 14   1 corpus : 19
   sans aucun formant retenu : 3
```

**formants-v7.csv** : 1 ligne(s) différente(s).
    - dépôt    : Clarinette en Mib,clarinette-mib,bois,9,IRCAM,1,3320,Sol♯7,fragile-cr,,SOL ZSamples,2,4.05,,,,,
    + régénéré : Clarinette en Mib,clarinette-mib,bois,9,VSL,1,3320,Sol♯7,fragile-cr,,SOL,1,4.05,,,,,
**instruments-v7.csv** : 1 ligne(s) différente(s).
    - dépôt    : clarinette-mib,Clarinette en Mib,Eb clarinet,bois,clarinettes,9,IRCAM,Yan_Adds-Divers/Winds/Clarinet-Eb/ordinario,45,G3–C,195.0,2217.5,B,partielle,0.68,1.0,0.68,0.82,,0.32,0,0,0,0,-19.6,6.7,16,4.2,114
    + régénéré : clarinette-mib,Clarinette en Mib,Eb clarinet,bois,clarinettes,9,VSL,Yan_Adds-Divers/Winds/Clarinet-Eb/ordinario,45,G3–C,195.0,2217.5,B,partielle,0.68,,,,,,0,0,0,0,-19.6,6.7,16,4.2,1141,1082,2026-10-23

Fiches réécrites différemment par `statut_formants.py` : `Instruments/Yan_Adds/09-clarinette-mib.md`

## Niveau 2 — corpus externes : spectres → méthode 8

57 configurations remesurées, **1 écart(s)**.

- VO / Trombone basse : [890, 1679] → [889, 1679] *(arrondi ≤ 2 Hz)*

## Niveau 3 — SOL

Non exécuté (option `--sol` absente).

## Verdict

**ÉCARTS — voir ci-dessus**
