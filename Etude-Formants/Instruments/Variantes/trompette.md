---
id: variantes-trompette
nom: Trompette — sourdines
instrument: Trompette
variantes: 5
n_replique: 0
n_probable: 0
n_observe: 5
n_non_retrouve: 3
n_probable_hors_sol: 2
genere_par: Scripts/v7-formants-2026/variantes_fiches.py
source: Validation/variantes.json (2026-12-03, 5000 tirages)
---

# Trompette — sourdines

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Chaque variante suit les trois niveaux du § 8 : la **mesure** est générée, l'**interprétation acoustique** et l'**hypothèse d'orchestration** sont rédigées (`Scripts/v7-formants-2026/textes_variantes.md`). Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Trompette + cup](#trompette-cup) | SOL · ZSamples · Xsamples | 3 517 (observé), 4 974 (observé) | 2 792 (probable) |
| [Trompette + harmon](#trompette-harmon) | SOL · ZSamples · Xsamples | 3 134 (non retrouvé), 4 695 (observé) | 2 792 (probable) |
| [Trompette + sourdine sèche](#trompette-sourdine-seche) | SOL · ZSamples · Xsamples | 5 583 (non retrouvé) | — |
| [Trompette + wah fermé](#trompette-wah-ferme) | SOL · ZSamples | 3 517 (observé), 5 583 (non retrouvé) | — |
| [Trompette + wah ouvert](#trompette-wah-ouvert) | SOL · ZSamples | 2 487 (observé) | — |

## Trompette + cup

<!-- FIGURE variante-trompette-cup -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Trumpet_C+sordina_cup/ordinario` | 34 | 0.68 | 3 517 Hz, 4 974 Hz |
| ZSamples | `trumpets/trumpet_in_c : cup+cup_metal+cup_open` | 66 | 0.46 | 1 244 Hz, 2 792 Hz · fragiles : *3 517* |
| Xsamples | `trumpet/cup_mute` | 31 | -0.03 | 2 792 Hz · fragiles : *3 517* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **3 517 Hz** | La7 | observé | SOL | — · — | candidat fragile au même endroit : ZSamples 3 517 · Xsamples 3 517 |
| **4 974 Hz** | Ré♯8 | observé | SOL | — · — | ZSamples : non détecté · Xsamples : non détecté |

| Zone hors SOL | Note | Statut | Corpus | q N2 ±6 · ±12 |
|---|---|---|---|---|
| **2 792 Hz** | Fa7 | probable | Xsamples + ZSamples | 0,122 · 0,097 |

| Instrument nu | → variante |
|---|---|
| 4 695 Hz | conservé (4 974 Hz, +1,0 demi-ton) |
| 2 792 Hz | disparu |
| — | apparu : 3 517 Hz |

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 33 | 1 822 → 3 215 Hz | 0,78 → 0,68 | 0,31 → 0,03 |
| ZSamples | 36 | 1 622 → 1 382 Hz | 0,83 → 0,86 | 0,35 → 0,39 |
| Xsamples | 31 | 1 318 → 1 455 Hz | 0,67 → 0,89 | 0,44 → 0,48 |

**Lecture.** **2 792 Hz (Fa7)**, absent de SOL, est commun à Xsamples et ZSamples : **probable hors SOL** (q 0,122 / 0,097). Par rapport à l'instrument nu (fiche SOL : 2 792, 4 695) : 1 conservé, 1 disparu, 1 apparu.

### Interprétation acoustique

Dans SOL, la cup garde un voisin du formant aigu de la trompette nue (4 974 Hz contre 4 695 Hz)
et perd 2 792 Hz. Ailleurs, ZSamples et Xsamples présentent tous deux 2 792 Hz avec cup, zone
probable hors SOL (q = 0,097 sous N2 ±12 seulement). Le déplacement des descripteurs change de
sens selon le corpus : la cup de SOL vide presque le spectre sous 1 kHz, celles de ZSamples et
de Xsamples non. C'est compatible avec des sourdines cup de profondeur ou de réglage différents.

### Hypothèse d'orchestration

La région de 2,8 kHz pourrait être une couleur commune de la trompette, avec ou sans cup, que
seuls certains enregistrements font ressortir. Hypothèse testable : comparer à l'écoute deux cups
différentes sur le même instrument.

## Trompette + harmon

<!-- FIGURE variante-trompette-harmon -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Trumpet_C+sordina_harmon/ordinario` | 34 | 0.65 | 3 134 Hz, 4 695 Hz |
| ZSamples | `trumpets/trumpet_in_c : harmon` | 66 | 0.85 | 1 108 Hz, 2 792 Hz · fragiles : *392* |
| Xsamples | `trumpet/harmon_mute` | 34 | 0.66 | 2 792 Hz, 4 974 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **3 134 Hz** | Sol7 | non retrouvé | SOL | — · — | absent de ZSamples et Xsamples, qui l'aurait vu à 4,0 dB |
| **4 695 Hz** | Ré8 | observé | SOL | — · — | voisin à ≤ 1 demi-ton : Xsamples 4 974 |

| Zone hors SOL | Note | Statut | Corpus | q N2 ±6 · ±12 |
|---|---|---|---|---|
| **2 792 Hz** | Fa7 | probable | Xsamples + ZSamples | 0,124 · 0,097 |

| Instrument nu | → variante |
|---|---|
| 4 695 Hz | conservé (4 695 Hz, +0,0 demi-ton) |
| 2 792 Hz | disparu |
| — | apparu : 3 134 Hz |

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 33 | 1 822 → 4 983 Hz | 0,78 → 0,52 | 0,31 → 0,06 |
| ZSamples | 37 | 1 607 → 1 308 Hz | 0,83 → 1,55 | 0,34 → 0,71 |
| Xsamples | 32 | 1 324 → 2 611 Hz | 0,67 → 0,67 | 0,45 → 0,17 |

**Lecture.** **2 792 Hz (Fa7)**, absent de SOL, est commun à Xsamples et ZSamples : **probable hors SOL** (q 0,124 / 0,097). 3 134 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. Par rapport à l'instrument nu (fiche SOL : 2 792, 4 695) : 1 conservé, 1 disparu, 1 apparu.

### Interprétation acoustique

Dans SOL, la harmon garde le formant de 4 695 Hz de la trompette nue, et son 3 134 Hz n'est
retrouvé dans aucun autre exemplaire qui l'aurait montré : c'est une propriété de cette sourdine.
ZSamples et Xsamples partagent 2 792 Hz (probable hors SOL, de justesse). Le centroïde monte
fortement dans SOL et Xsamples et la part sous 1 kHz s'effondre, mais ZSamples va en sens
inverse. C'est compatible avec des réglages différents de la tige, que la mesure ne connaît pas.

### Hypothèse d'orchestration

La harmon éclaircirait la trompette, sauf réglage particulier. Hypothèse testable : la même
harmon, tige sortie, enfoncée et retirée, sur les mêmes notes.

## Trompette + sourdine sèche

<!-- FIGURE variante-trompette-sourdine-seche -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Trumpet_C+sordina_straight/ordinario` | 34 | 0.87 | 5 583 Hz · fragiles : *3 517* |
| ZSamples | `trumpets/trumpet_in_c : straight+straight_metal+straight_wood` | 63 | 0.7 | 2 091 Hz · fragiles : *1 479*, *3 517* |
| Xsamples | `trumpet/straight_mute` | 31 | 0.75 | 2 216 Hz, 3 134 Hz, 4 695 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **5 583 Hz** | Fa8 | non retrouvé | SOL | — · — | absent de ZSamples et Xsamples, qui l'aurait vu à 4,7 dB |

| Instrument nu | → variante |
|---|---|
| 2 792 Hz | disparu |
| 4 695 Hz | disparu |
| — | apparu : 5 583 Hz |

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 33 | 1 822 → 2 854 Hz | 0,78 → 0,66 | 0,31 → 0,15 |
| ZSamples | 37 | 1 665 → 2 097 Hz | 0,83 → 0,74 | 0,32 → 0,20 |
| Xsamples | 31 | 1 318 → 1 928 Hz | 0,67 → 0,75 | 0,44 → 0,37 |

**Lecture.** 5 583 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. Par rapport à l'instrument nu (fiche SOL : 2 792, 4 695) : 0 conservé, 2 disparus, 1 apparu.

### Interprétation acoustique

Aucun formant de la trompette nue ne subsiste dans SOL, et le seul formant retenu (5 583 Hz) est
absent des deux autres exemplaires qui l'auraient montré. En revanche, les descripteurs vont dans
le même sens dans les trois corpus : centroïde plus haut, part sous 1 kHz plus faible. La sèche
est la seule sourdine de trompette dont l'effet global se réplique, sans formant commun.

### Hypothèse d'orchestration

La sourdine sèche amincirait le son de la trompette de façon prévisible, quel que soit
l'exemplaire, sans couleur formantique stable. Hypothèse testable à l'écoute sur deux sèches.

## Trompette + wah fermé

<!-- FIGURE variante-trompette-wah-ferme -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Trumpet_C+sordina_wah/ordinario_closed` | 33 | 0.8 | 3 517 Hz, 5 583 Hz |
| ZSamples | `trumpets/trumpet_in_c : wahwah_stem_in_closed` | 60 | 0.73 | 739 Hz, 1 660 Hz, 2 958 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **3 517 Hz** | La7 | observé | SOL | — · — | ZSamples : non détecté |
| **5 583 Hz** | Fa8 | non retrouvé | SOL | — · — | absent de ZSamples, qui l'aurait vu à 6,7 dB |

| Instrument nu | → variante |
|---|---|
| 2 792 Hz | disparu |
| 4 695 Hz | disparu |
| — | apparu : 5 583 Hz |
| — | apparu : 3 517 Hz |

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 32 | 1 816 → 2 316 Hz | 0,78 → 0,85 | 0,31 → 0,24 |
| ZSamples | 33 | 1 618 → 1 231 Hz | 0,83 → 0,99 | 0,32 → 0,53 |

**Lecture.** 5 583 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. Par rapport à l'instrument nu (fiche SOL : 2 792, 4 695) : 0 conservé, 2 disparus, 2 apparus.

### Interprétation acoustique

Seul 3 517 Hz est observé dans SOL ; 5 583 Hz n'est pas retrouvé dans ZSamples, qui l'aurait
montré. Les deux corpus déplacent les descripteurs en sens opposés. Rien de commun aux deux
exemplaires n'est mesuré.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante : la mesure ne distingue pas cette wah fermée d'une autre.

## Trompette + wah ouvert

<!-- FIGURE variante-trompette-wah-ouvert -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Trumpet_C+sordina_wah/ordinario_open` | 34 | 0.51 | 2 487 Hz |
| ZSamples | `trumpets/trumpet_in_c : wahwah_stem_in_open` | 60 | 0.57 | 1 479 Hz, 2 958 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **2 487 Hz** | Ré♯7 | observé | SOL | — · — | ZSamples : non détecté |

| Instrument nu | → variante |
|---|---|
| 2 792 Hz | disparu |
| 4 695 Hz | disparu |
| — | apparu : 2 487 Hz |

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 33 | 1 822 → 1 131 Hz | 0,78 → 0,89 | 0,31 → 0,69 |
| ZSamples | 35 | 1 807 → 2 045 Hz | 0,79 → 0,75 | 0,30 → 0,09 |

**Lecture.** Par rapport à l'instrument nu (fiche SOL : 2 792, 4 695) : 0 conservé, 2 disparus, 1 apparu.

### Interprétation acoustique

Un seul formant, 2 487 Hz, observé dans SOL seulement. Les descripteurs divergent entre les deux
corpus : la part sous 1 kHz monte dans SOL et baisse dans ZSamples. La position de la main ou du
pavillon de la wah, non contrôlée, peut suffire à l'expliquer.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-03** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
- **2026-12-04** — Fiche mise en trois niveaux (PROTOCOLE.md v1.3.2, § 8) ; descripteurs globaux nu → variante ajoutés à la mesure ; harmon revue dans `../_REVERIFICATION-ANCIENNES.md`.
