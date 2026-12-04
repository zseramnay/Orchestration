---
id: variantes-alto
nom: Alto — sourdines et pupitres
instrument: Alto
variantes: 4
n_replique: 0
n_probable: 0
n_observe: 7
n_non_retrouve: 0
n_probable_hors_sol: 0
genere_par: Scripts/v7-formants-2026/variantes_fiches.py
source: Validation/variantes.json (2026-12-03, 5000 tirages)
---

# Alto — sourdines et pupitres

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Chaque variante suit les trois niveaux du § 8 : la **mesure** est générée, l'**interprétation acoustique** et l'**hypothèse d'orchestration** sont rédigées (`Scripts/v7-formants-2026/textes_variantes.md`). Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Alto + piombo](#alto-piombo) | SOL · ZSamples · VO | — | — |
| [Alto + sourdine](#alto-sourdine) | SOL · ZSamples · VO | 1 174 (observé), 2 216 (observé), 2 958 (observé), 4 183 (observé) | — |
| [Pupitre d'altos](#pupitre-d-altos) | SOL | 2 348 (observé), 4 183 (observé) | — |
| [Pupitre d'altos + sourdine](#pupitre-d-altos-sourdine) | SOL | 4 183 (observé) | — |

## Alto + piombo

<!-- FIGURE variante-alto-piombo -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Strings/Viola+sordina_piombo/ordinario` | 38 | 0.66 | aucun |
| ZSamples | `viola : practice_mute` | 93 | 0.72 | 3 726 Hz · fragiles : *1 660* |
| VO | `viola/hotel-mute` | 108 | 0.8 | 2 382 Hz, 3 568 Hz · fragiles : *5 347* |

| Instrument nu | → variante |
|---|---|
| 1 318 Hz | disparu |
| 2 091 Hz | disparu |
| 3 517 Hz | disparu |
| 4 974 Hz | disparu |

Descripteurs globaux, instrument nu → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 32 | 2 517 → 3 670 Hz | 0,79 → 0,85 | 0,25 → 0,31 |
| ZSamples | 28 | 1 594 → 2 273 Hz | 1,02 → 1,13 | 0,52 → 0,45 |
| VO | 34 | 1 779 → 1 847 Hz | 1,01 → 1,30 | 0,41 → 0,60 |

**Lecture.** Aucun formant retenu dans SOL. Par rapport à l'instrument nu (fiche SOL : 1 318, 2 091, 3 517, 4 974) : 0 conservé, 4 disparus, 0 apparu.

### Interprétation acoustique

Aucun formant retenu dans SOL, ZSamples ni VO. Le centroïde de SOL monte fortement
(2 517 → 3 670 Hz), ce qui appelle la même réserve que pour le violon avec piombo : un signal très
atténué laisse plus de poids au bruit de fond.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Alto + sourdine

<!-- FIGURE variante-alto-sourdine -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Strings/Viola+sordina/ordinario` | 168 | 0.81 | 1 174 Hz, 2 216 Hz, 2 958 Hz, 4 183 Hz |
| ZSamples | `viola : con_sordino` | 93 | 0.84 | 3 726 Hz |
| VO | `viola/con-sordino` | 108 | 0.72 | 1 784 Hz, 2 832 Hz, 3 568 Hz · fragiles : *5 347* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 174 Hz** | Ré6 | observé | SOL | — · — | ZSamples : hors domaine · VO : hors domaine |
| **2 216 Hz** | Do♯7 | observé | SOL | — · — | ZSamples : non détecté · VO : non détecté |
| **2 958 Hz** | Fa♯7 | observé | SOL | — · — | voisin à ≤ 1 demi-ton : VO 2 832 |
| **4 183 Hz** | Do8 | observé | SOL | — · — | ZSamples : non détecté · VO : détecté |

| Instrument nu | → variante |
|---|---|
| 2 091 Hz | conservé (2 216 Hz, +1,0 demi-ton) |
| 1 318 Hz | disparu |
| 3 517 Hz | disparu |
| 4 974 Hz | disparu |
| — | apparu : 1 174 Hz |
| — | apparu : 4 183 Hz |
| — | apparu : 2 958 Hz |

Descripteurs globaux, instrument nu → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 38 | 1 785 → 1 633 Hz | 0,92 → 1,20 | 0,42 → 0,58 |
| ZSamples | 28 | 1 594 → 1 349 Hz | 1,02 → 1,32 | 0,52 → 0,69 |
| VO | 34 | 1 779 → 1 406 Hz | 1,01 → 1,22 | 0,41 → 0,58 |

**Lecture.** Par rapport à l'instrument nu (fiche SOL : 1 318, 2 091, 3 517, 4 974) : 1 conservé, 3 disparus, 3 apparus.

### Interprétation acoustique

L'alto ne garde que 2 216 Hz, voisin de son 2 091 Hz. Les descripteurs se répliquent dans les
trois corpus : centroïde plus bas, spectre plus large, part sous 1 kHz plus forte. L'assombrissement
est l'effet le plus régulier de toutes les sourdines de cordes.

### Hypothèse d'orchestration

La sourdine assombrirait l'alto de façon prévisible, quel que soit l'instrument. Hypothèse testable
à l'écoute.

## Pupitre d'altos

<!-- FIGURE variante-pupitre-d-altos -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `Yan_Adds-Divers/Strings/Viola-Ensemble/ordinario` | 148 | 0.84 | 2 348 Hz, 4 183 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **2 348 Hz** | Ré7 | observé | SOL | — · — | — |
| **4 183 Hz** | Do8 | observé | SOL | — · — | — |

| Instrument soliste | → variante |
|---|---|
| 1 318 Hz | disparu |
| 2 091 Hz | disparu |
| 3 517 Hz | disparu |
| 4 974 Hz | disparu |
| — | apparu : 4 183 Hz |
| — | apparu : 2 348 Hz |

Descripteurs globaux, instrument soliste → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument soliste.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 37 | 1 791 → 1 837 Hz | 0,92 → 0,92 | 0,41 → 0,40 |

**Lecture.** Aucun autre corpus ne contient ce pupitre : ses formants restent « observés ». La comparaison au soliste ci-dessous est descriptive : le pupitre (VSL) et le soliste (IRCAM) ne sont pas le même enregistrement. Par rapport à l'instrument soliste (fiche SOL : 1 318, 2 091, 3 517, 4 974) : 0 conservé, 4 disparus, 2 apparus.

### Interprétation acoustique

Deux formants, 2 348 et 4 183 Hz, aucun en commun avec le soliste. Soliste IRCAM, pupitre VSL : la
comparaison est indicative. Un seul corpus.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Pupitre d'altos + sourdine

<!-- FIGURE variante-pupitre-d-altos-sourdine -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `Yan_Adds-Divers/Strings/Viola-Ensemble-sordina/ordinario` | 38 | 0.95 | 4 183 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **4 183 Hz** | Do8 | observé | SOL | — · — | — |

| Instrument soliste | → variante |
|---|---|
| 1 318 Hz | disparu |
| 2 091 Hz | disparu |
| 3 517 Hz | disparu |
| 4 974 Hz | disparu |
| — | apparu : 4 183 Hz |

Descripteurs globaux, instrument soliste → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument soliste.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 19 | 1 779 → 2 355 Hz | 0,92 → 1,06 | 0,41 → 0,48 |

**Lecture.** Aucun autre corpus ne contient ce pupitre : ses formants restent « observés ». La comparaison au soliste ci-dessous est descriptive : le pupitre (VSL) et le soliste (IRCAM) ne sont pas le même enregistrement. Par rapport à l'instrument soliste (fiche SOL : 1 318, 2 091, 3 517, 4 974) : 0 conservé, 4 disparus, 1 apparu.

### Interprétation acoustique

Le pupitre garde 4 183 Hz. Le centroïde monte (1 779 → 2 355 Hz), à l'inverse de l'alto solo avec
sourdine ; les deux ne sont pas le même enregistrement, et seules 19 notes sont communes.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-03** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
- **2026-12-04** — Fiche mise en trois niveaux (PROTOCOLE.md v1.3.2, § 8) ; descripteurs globaux nu → variante ajoutés à la mesure.
