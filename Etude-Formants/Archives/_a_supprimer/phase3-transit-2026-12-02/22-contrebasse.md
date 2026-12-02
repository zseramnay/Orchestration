## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 309 échantillons (83 harmoniques par note en médiane). La
méthode explore **349–5 583 Hz** (48 demi-tons). Sa sensibilité y est très faible à amplitude
modérée : un renforcement de 1/3 d'octave n'est retenu que dans 11 % des positions à 6 dB, et
78 % à 12 dB (`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Q (enveloppe vraie) | Statut |
|---|---|---|---|---|---|
| 466 Hz | La♯4 | +3,5 dB | 9 | — | observé — ZSamples à un demi-ton ; carte vocalique à 493 Hz |
| 1 396 Hz | Fa6 | +6,2 dB | 29 | — | observé — VO à un demi-ton ; LPC et cepstre de mai 2026 à 1 364 et 1 389 Hz |
| 2 635 Hz | Mi7 | +3,4 dB | 37 | 15,3 (pic localisé) | observé — SOL + ZSamples au même point ; q = 0,21 |
| 3 948 Hz | Si7 | +2,5 dB | 39 | — | observé (SOL seul) |

Les quatre zones de SOL passent les deux tests de rejet. Le 1 396 Hz est la plus marquée (+6,7
à +7,5 dB sur trois groupes de rang). Le LPC note à note place 2 635 Hz au 90e centile de son
propre spectre et 3 948 Hz au 83e (`_APPARIEMENT-LPC.md`).

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −12,8 dB/octave (σ 1,7), la plus plate des cordes |
| Harmoniques par note | 83 [20–90] |
| Balance impair − pair | −2,8 dB |
| Enveloppe vraie (méthode 6) | 151 Hz, σ 236 Hz |
| ρ hauteur (SOL · ZSamples · VO) | 0,90 · 0,76 · 0,78 |

### Registres

`Data/registres.md` : grave C1–C2 · médium C2–C3 · aigu C3–C4 · suraigu C4 et au-dessus. Les
formants n'ont pas été mesurés par registre.

<!-- DEBUT-TRAVAUX-27-10 -->
<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

**Classe C** : ρ élevé et plusieurs régions de renforcement. La région la plus documentée est
**1 396 Hz** : retenue dans SOL avec le résidu le plus fort de l'instrument, retrouvée par VO
à un demi-ton, et visée par le LPC et le cepstre de mai 2026. Pour cette tessiture grave, le
cepstre d'ordre fixe était valide (4 % de pics sur un harmonique). Ces deux mesures viennent
cependant de la même chaîne et ne comptent que pour une famille. Le 25/10, cette valeur
figurait parmi les « trois résultats les plus solides de l'étude ». Au sens du protocole, elle
est observée : l'accord avec VO est à un demi-ton, pas au même point.

Le 2 635 Hz est la seule zone répliquée au même point de grille (SOL + ZSamples), avec un pic
localisé et une bonne corroboration LPC. Son accord à deux corpus ne dépasse pas le hasard
attendu à cinq corpus.

La résonance de caisse n'est pas mesurable par la méthode 12 pour cet instrument
(`_RESONANCE-DE-CAISSE.md`). Les corpus ne s'accordent pas, un tiers du registre grave est sous
le plancher du calcul (50 Hz), et les modes attendus (70–110 Hz) coïncident avec les
fondamentales. Abaisser le plancher serait le préalable.

L'ancien « F1 » de 172 Hz plaçait la contrebasse dans une ligne vocalique « 200–400 Hz »
qu'il ne respectait pas lui-même.

## Hypothèse d'orchestration

Les « convergences exactes » relevées le 23/10 rapprochaient des formants aujourd'hui tous
observés. Ce sont des hypothèses, à tester :

- 466 Hz avec le tuba basse (observé) : les deux fondations graves, cordes et cuivres ;
- 1 396 Hz avec le tuba contrebasse (observé, sans second corpus indépendant), et 1 479 Hz
  au tuba basse ;
- 3 948 Hz avec le violoncelle (observé).

Les convergences de l'ancienne étude avec le contrebasson, le trombone basse et la clarinette
basse comparaient des zones de fondamentale. Elles sont écartées.

## Journal

- **2026-10-23** — Quatre zones retenues dans SOL, aucune rejetée ; accord du cepstre de mai
  2026 avec 1 396 Hz.
- **2026-10-27** — 1 396 Hz passe en « indéterminé » à cinq corpus (VO à un demi-ton) ;
  résonance de caisse non mesurable par la méthode 12.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : toutes les zones observées ; les
  convergences exactes deviennent des hypothèses. Version antérieure : commit `14d82d7`.
