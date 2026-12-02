## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 38 échantillons. La méthode explore **1 660–5 583 Hz**
dans SOL (21 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 88 % des positions
à 4 dB et dans toutes à 6 dB (`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Verdict | Statut |
|---|---|---|---|---|---|
| 1 759 Hz | La6 | +2,3 dB | 5 | `retenu-cr` | observé |
| 2 792 Hz | Fa7 | +1,3 dB | — | rejeté | — |

Le formant de 1 759 Hz est **faible**, avec un résidu de +2,3 dB, sous la marge de détection
de l'instrument. Les autres corpus ne le retrouvent pas : ZSamples retient 2 487 Hz et VO
1 915 Hz, à 6 et 1,5 demi-tons. Sa faiblesse suffit à expliquer qu'il leur échappe : à
+2 dB, la méthode détecte rarement un renforcement. Cela n'en prouve pas l'existence.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −11,5 dB/octave (σ 2,4), la plus plate des flûtes |
| Harmoniques par note | 39 [14–90] |
| Balance impair − pair | −0,9 dB |
| Enveloppe vraie (méthode 6) | 382 Hz, σ 262 Hz |
| ρ hauteur (SOL · ZSamples · VO) | 0,76 · 0,82 · 0,77 |

### Registres

Non définis dans `Data/registres.md`.

<!-- DEBUT-TRAVAUX-27-10 -->
<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre est suiveur (classe B), mais c'est la flûte dont le ρ est le plus bas. C'est
compatible avec une tessiture grave, où chaque note échantillonne plus densément la réponse
du tuyau (39 harmoniques par note).

Deux descripteurs distinguent l'instrument :

- **La pente** prolonge une progression régulière de la famille : −21,2 (piccolo), −18,3
  (flûte), −12,5 (basse), −11,5 dB/octave (contrebasse). Plus l'instrument est grave, plus
  son spectre est plat.
- **La balance impair − pair de −0,9 dB** est quasi équilibrée, alors que les trois autres
  flûtes vont de −7,0 à −4,0 dB. C'est une observation sur un seul corpus de 38 notes, à
  vérifier avant toute interprétation.

Aucune source classique ne traite l'instrument.

## Hypothèse d'orchestration

- Les doublures avec la contrebasse et le tuba basse proposées par l'ancienne étude
  reposaient sur des zones de fondamentale. Elles sont à remesurer.
- La pente plate et la balance équilibrée **sont compatibles avec** un son dense plutôt que
  focalisé, ce qui correspond à l'usage textural de l'instrument. C'est une hypothèse, pas
  une mesure perceptive.
- Le 1 759 Hz coïncide avec des formants observés de la clarinette contrebasse et du
  trombone basse (probable). C'est une coïncidence entre formants dont au moins un est
  indistinguable du hasard, donc une hypothèse et non un unisson.

## Journal

- **2026-10-23** — Candidat à 1 759 Hz, fragile faute de notes ; passe en `retenu-cr` avec
  le critère assoupli.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : 1 759 Hz « observé » (SOL seul,
  résidu sous la marge de détection). Version antérieure : commit `14d82d7`.
