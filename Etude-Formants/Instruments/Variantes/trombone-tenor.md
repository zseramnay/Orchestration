---
id: variantes-trombone-tenor
nom: Trombone ténor — sourdines
instrument: Trombone ténor
variantes: 5
n_replique: 0
n_probable: 3
n_observe: 7
n_non_retrouve: 2
n_probable_hors_sol: 1
genere_par: Scripts/v7-formants-2026/variantes_fiches.py
source: Validation/variantes.json (2026-12-03, 5000 tirages)
---

# Trombone ténor — sourdines

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Chaque variante suit les trois niveaux du § 8 : la **mesure** est générée, l'**interprétation acoustique** et l'**hypothèse d'orchestration** sont rédigées (`Scripts/v7-formants-2026/textes_variantes.md`). Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Trombone ténor + cup](#trombone-tenor-cup) | SOL · ZSamples · Xsamples | 1 244 (probable), 2 091 (observé), 4 432 (observé) | 2 635 (probable) |
| [Trombone ténor + harmon](#trombone-tenor-harmon) | SOL · ZSamples | 1 108 (observé), 3 320 (observé) | — |
| [Trombone ténor + sourdine sèche](#trombone-tenor-sourdine-seche) | SOL · ZSamples | 1 244 (probable), 2 348 (observé), 3 517 (observé) | — |
| [Trombone ténor + wah fermé](#trombone-tenor-wah-ferme) | SOL · ZSamples | 1 660 (non retrouvé) | — |
| [Trombone ténor + wah ouvert](#trombone-tenor-wah-ouvert) | SOL · ZSamples | 1 479 (non retrouvé), 2 091 (probable), 3 948 (observé) | — |

## Trombone ténor + cup

<!-- FIGURE variante-trombone-tenor-cup -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Trombone+sordina_cup/ordinario` | 31 | 0.14 | 1 244 Hz, 2 091 Hz, 4 432 Hz |
| ZSamples | `trombones/tenor_trombone : cup+cup_metal+cup_open` | 54 | 0.27 | 698 Hz, 2 635 Hz · fragiles : *1 108* |
| Xsamples | `trombone/cup_open` | 33 | -0.16 | 1 244 Hz, 2 635 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 244 Hz** | Ré♯6 | probable | SOL + Xsamples | < 0,001 · 0,097 | voisin à ≤ 1 demi-ton : Xsamples 1 244 |
| **2 091 Hz** | Do7 | observé | SOL | — · — | ZSamples : non détecté · Xsamples : non détecté |
| **4 432 Hz** | Do♯8 | observé | SOL | — · — | ZSamples : non détecté · Xsamples : détecté |

| Zone hors SOL | Note | Statut | Corpus | q N2 ±6 · ±12 |
|---|---|---|---|---|
| **2 635 Hz** | Mi7 | probable | Xsamples + ZSamples | 0,124 · 0,097 |

| Instrument nu | → variante |
|---|---|
| 2 091 Hz | conservé (2 091 Hz, +0,0 demi-ton) |
| 830 Hz | disparu |
| 1 567 Hz | disparu |
| 3 134 Hz | disparu |
| — | apparu : 1 244 Hz |
| — | apparu : 4 432 Hz |

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 31 | 806 → 1 018 Hz | 1,03 → 0,99 | 0,79 → 0,69 |
| ZSamples | 33 | 1 051 → 951 Hz | 0,92 → 1,06 | 0,62 → 0,76 |
| Xsamples | 33 | 1 185 → 2 408 Hz | 0,76 → 0,90 | 0,55 → 0,36 |

**Lecture.** **1 244 Hz (Ré♯6)** est retrouvé dans Xsamples au même point de grille et dépasse le hasard (q < 0,001 sous N2 ±6, 0,097 sous ±12) : **probable**. **2 635 Hz (Mi7)**, absent de SOL, est commun à Xsamples et ZSamples : **probable hors SOL** (q 0,124 / 0,097). Par rapport à l'instrument nu (fiche SOL : 830, 1 567, 2 091, 3 134) : 1 conservé, 3 disparus, 2 apparus.

### Interprétation acoustique

Le formant répliqué du trombone nu, 830 Hz, disparaît ; le 2 091 Hz est conservé. Une région vers
1 244 Hz apparaît, probable (SOL + Xsamples), et elle est aussi probable avec la sourdine sèche.
ZSamples et Xsamples partagent en outre 2 635 Hz (probable hors SOL, de justesse). C'est
compatible avec une résonance propre au volume de la cup, voisine de celle de la sèche.

### Hypothèse d'orchestration

Avec cup ou sèche, la couleur du trombone se déplacerait de la région de 830 Hz vers celle de
1,2 kHz. Hypothèse testable : comparer à l'écoute les deux sourdines et l'instrument nu sur une
même phrase.

## Trombone ténor + harmon

<!-- FIGURE variante-trombone-tenor-harmon -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Trombone+sordina_harmon/ordinario` | 35 | 0.96 | 1 108 Hz, 3 320 Hz |
| ZSamples | `trombones/tenor_trombone : harmon` | 54 | 0.84 | 698 Hz, 1 396 Hz, 3 517 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 108 Hz** | Do♯6 | observé | SOL | — · — | ZSamples : non détecté |
| **3 320 Hz** | Sol♯7 | observé | SOL | — · — | voisin à ≤ 1 demi-ton : ZSamples 3 517 |

| Instrument nu | → variante |
|---|---|
| 3 134 Hz | conservé (3 320 Hz, +1,0 demi-ton) |
| 830 Hz | disparu |
| 1 567 Hz | disparu |
| 2 091 Hz | disparu |
| — | apparu : 1 108 Hz |

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 35 | 797 → 667 Hz | 1,03 → 1,96 | 0,80 → 0,83 |
| ZSamples | 34 | 1 047 → 697 Hz | 1,01 → 1,55 | 0,63 → 0,89 |

**Lecture.** Par rapport à l'instrument nu (fiche SOL : 830, 1 567, 2 091, 3 134) : 1 conservé, 3 disparus, 1 apparu.

### Interprétation acoustique

Le 830 Hz du trombone nu disparaît, et les deux formants de SOL sont observés seulement. ρ vaut
0,96 dans SOL : le pic suit la note plus qu'une résonance fixe. Les descripteurs, eux, vont dans
le même sens dans les deux corpus : spectre plus large et part sous 1 kHz plus forte. La wah
fermée fait de même (`../_REVERIFICATION-ANCIENNES.md`). C'est compatible avec une sourdine dont la
cavité est presque fermée sur l'axe du pavillon.

### Hypothèse d'orchestration

La harmon, comme la wah fermée, donnerait au trombone un son plus « large » au sens de Koechlin
que l'instrument nu. Hypothèse testable : écoute comparée des deux sourdines et de l'instrument nu,
note à note.

## Trombone ténor + sourdine sèche

<!-- FIGURE variante-trombone-tenor-sourdine-seche -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Trombone+sordina_straight/ordinario` | 31 | 0.37 | 1 244 Hz, 2 348 Hz, 3 517 Hz |
| ZSamples | `trombones/tenor_trombone : straight+straight_metal+straight_wood` | 54 | 0.49 | 1 244 Hz, 1 863 Hz · fragiles : *2 792*, *3 948* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 244 Hz** | Ré♯6 | probable | SOL + ZSamples | < 0,001 · 0,097 | voisin à ≤ 1 demi-ton : ZSamples 1 244 |
| **2 348 Hz** | Ré7 | observé | SOL | — · — | ZSamples : non détecté |
| **3 517 Hz** | La7 | observé | SOL | — · — | ZSamples : non détecté |

| Instrument nu | → variante |
|---|---|
| 830 Hz | disparu |
| 1 567 Hz | disparu |
| 2 091 Hz | disparu |
| 3 134 Hz | disparu |
| — | apparu : 2 348 Hz |
| — | apparu : 1 244 Hz |
| — | apparu : 3 517 Hz |

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 31 | 806 → 790 Hz | 1,03 → 1,06 | 0,79 → 0,83 |
| ZSamples | 34 | 1 047 → 1 254 Hz | 1,12 → 0,88 | 0,63 → 0,46 |

**Lecture.** **1 244 Hz (Ré♯6)** est retrouvé dans ZSamples au même point de grille et dépasse le hasard (q < 0,001 sous N2 ±6, 0,097 sous ±12) : **probable**. Par rapport à l'instrument nu (fiche SOL : 830, 1 567, 2 091, 3 134) : 0 conservé, 4 disparus, 3 apparus.

### Interprétation acoustique

Aucun formant du trombone nu ne subsiste. La région de 1 244 Hz est probable (SOL + ZSamples),
comme avec la cup. Les deux corpus déplacent les descripteurs en sens opposés : la part sous
1 kHz monte dans SOL et chute dans ZSamples. Le formant se réplique, la balance globale non.

### Hypothèse d'orchestration

Voir la cup : la région de 1,2 kHz serait la couleur commune des deux sourdines, à vérifier à
l'écoute.

## Trombone ténor + wah fermé

<!-- FIGURE variante-trombone-tenor-wah-ferme -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Trombone+sordina_wah/ordinario_closed` | 31 | -0.09 | 1 660 Hz · fragiles : *2 635*, *3 726* |
| ZSamples | `trombones/tenor_trombone : wahwah_stem_in_closed` | 54 | 0.7 | 1 174 Hz, 2 091 Hz · fragiles : *3 517* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 660 Hz** | Sol♯6 | non retrouvé | SOL | — · — | absent de ZSamples, qui l'aurait vu à 7,7 dB |

| Instrument nu | → variante |
|---|---|
| 1 567 Hz | conservé (1 660 Hz, +1,0 demi-ton) |
| 830 Hz | disparu |
| 2 091 Hz | disparu |
| 3 134 Hz | disparu |

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 31 | 806 → 850 Hz | 1,03 → 1,59 | 0,79 → 0,83 |
| ZSamples | 33 | 1 051 → 847 Hz | 0,92 → 1,30 | 0,62 → 0,80 |

**Lecture.** 1 660 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. Par rapport à l'instrument nu (fiche SOL : 830, 1 567, 2 091, 3 134) : 1 conservé, 3 disparus, 0 apparu.

### Interprétation acoustique

Le seul formant de SOL, 1 660 Hz (voisin du 1 567 Hz de l'instrument nu), est absent de ZSamples,
qui l'aurait montré. Les descripteurs se répliquent en revanche : spectre plus large, part sous
1 kHz plus forte, dans les deux corpus, comme avec la harmon.

### Hypothèse d'orchestration

Voir la harmon : les deux sourdines élargiraient le son du trombone. Hypothèse testable à l'écoute.

## Trombone ténor + wah ouvert

<!-- FIGURE variante-trombone-tenor-wah-ouvert -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Trombone+sordina_wah/ordinario_open` | 31 | 0.95 | 1 479 Hz, 2 091 Hz, 3 948 Hz |
| ZSamples | `trombones/tenor_trombone : wahwah_stem_in_open` | 54 | 0.61 | 1 108 Hz, 2 091 Hz, 3 726 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 479 Hz** | Fa♯6 | non retrouvé | SOL | — · — | absent de ZSamples, qui l'aurait vu à 7,4 dB |
| **2 091 Hz** | Do7 | probable | SOL + ZSamples | < 0,001 · 0,097 | voisin à ≤ 1 demi-ton : ZSamples 2 091 |
| **3 948 Hz** | Si7 | observé | SOL | — · — | voisin à ≤ 1 demi-ton : ZSamples 3 726 |

| Instrument nu | → variante |
|---|---|
| 1 567 Hz | conservé (1 479 Hz, -1,0 demi-ton) |
| 2 091 Hz | conservé (2 091 Hz, +0,0 demi-ton) |
| 830 Hz | disparu |
| 3 134 Hz | disparu |
| — | apparu : 3 948 Hz |

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 31 | 806 → 865 Hz | 1,03 → 0,96 | 0,79 → 0,74 |
| ZSamples | 31 | 1 422 → 1 246 Hz | 0,90 → 0,90 | 0,49 → 0,42 |

**Lecture.** **2 091 Hz (Do7)** est retrouvé dans ZSamples au même point de grille et dépasse le hasard (q < 0,001 sous N2 ±6, 0,097 sous ±12) : **probable**. 1 479 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. Par rapport à l'instrument nu (fiche SOL : 830, 1 567, 2 091, 3 134) : 2 conservés, 2 disparus, 1 apparu.

### Interprétation acoustique

La wah ouverte est la seule sourdine qui conserve un formant du trombone nu, 2 091 Hz, et il y est
probable (SOL + ZSamples). Le 1 479 Hz de SOL n'est pas retrouvé dans ZSamples. À nuance égale,
l'étendue relative du spectre baisse dans SOL et ne bouge pas dans ZSamples.

### Hypothèse d'orchestration

La wah ouverte garderait une part de la couleur du trombone nu, au contraire des autres sourdines.
Hypothèse testable : écoute comparée de la wah ouverte, de la wah fermée et de l'instrument nu.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-03** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
- **2026-12-04** — Fiche mise en trois niveaux (PROTOCOLE.md v1.3.2, § 8) ; descripteurs globaux nu → variante ajoutés à la mesure ; harmon et wah fermée revues dans `../_REVERIFICATION-ANCIENNES.md`.
