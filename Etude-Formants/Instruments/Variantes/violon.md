---
id: variantes-violon
nom: Violon — sourdines et pupitres
instrument: Violon
variantes: 4
n_replique: 0
n_probable: 0
n_observe: 3
n_non_retrouve: 1
n_probable_hors_sol: 0
genere_par: Scripts/v7-formants-2026/variantes_fiches.py
source: Validation/variantes.json (2026-12-03, 5000 tirages)
---

# Violon — sourdines et pupitres

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Chaque variante suit les trois niveaux du § 8 : la **mesure** est générée, l'**interprétation acoustique** et l'**hypothèse d'orchestration** sont rédigées (`Scripts/v7-formants-2026/textes_variantes.md`). Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Violon + piombo](#violon-piombo) | SOL · ZSamples · VO | — | — |
| [Violon + sourdine](#violon-sourdine) | SOL · ZSamples · VO | 1 660 (observé), 4 432 (non retrouvé) | — |
| [Pupitre de violons](#pupitre-de-violons) | SOL | 2 216 (observé), 4 695 (observé) | — |
| [Pupitre de violons + sourdine](#pupitre-de-violons-sourdine) | SOL | — | — |

## Violon + piombo

<!-- FIGURE variante-violon-piombo -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Strings/Violin+sordina_piombo/ordinario` | 40 | 0.7 | aucun · fragiles : *3 948* |
| ZSamples | `violin : practice_mute` | 93 | 0.64 | 3 726 Hz, 5 583 Hz · fragiles : *2 792* |
| VO | `violin/hotel-mute` | 75 | 0.75 | 3 971 Hz · fragiles : *5 301* |

| Instrument nu | → variante |
|---|---|
| 2 348 Hz | disparu |
| 4 432 Hz | disparu |

Descripteurs globaux, instrument nu → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 40 | 2 899 → 4 881 Hz | 0,72 → 0,67 | 0,25 → 0,11 |
| ZSamples | 29 | 2 366 → 3 509 Hz | 0,86 → 0,87 | 0,35 → 0,24 |
| VO | 25 | 2 172 → 2 606 Hz | 0,84 → 0,88 | 0,28 → 0,29 |

**Lecture.** Aucun formant retenu dans SOL. Par rapport à l'instrument nu (fiche SOL : 2 348, 4 432) : 0 conservé, 2 disparus, 0 apparu.

### Interprétation acoustique

Aucun formant retenu dans SOL. Les descripteurs divergent entre corpus, et le centroïde de SOL
monte fortement (2 899 → 4 881 Hz). Une montée aussi forte sous une sourdine lourde est plus
compatible avec un bruit de fond qui pèse davantage sur un signal très atténué qu'avec une
propriété de la sourdine.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Violon + sourdine

<!-- FIGURE variante-violon-sourdine -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Strings/Violin+sordina/ordinario` | 215 | 0.87 | 1 660 Hz, 4 432 Hz |
| ZSamples | `violin : con_sordino` | 93 | 0.88 | 3 517 Hz · fragiles : *2 792* |
| VO | `violin/con-sordino` | 108 | 0.8 | 3 339 Hz, 5 616 Hz · fragiles : *2 104* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 660 Hz** | Sol♯6 | observé | SOL | — · — | ZSamples : hors domaine · VO : hors domaine |
| **4 432 Hz** | Do♯8 | non retrouvé | SOL | — · — | absent de ZSamples et VO, qui l'aurait vu à 7,9 dB |

| Instrument nu | → variante |
|---|---|
| 4 432 Hz | conservé (4 432 Hz, +0,0 demi-ton) |
| 2 348 Hz | disparu |
| — | apparu : 1 660 Hz |

Descripteurs globaux, instrument nu → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 42 | 2 966 → 3 291 Hz | 0,71 → 0,74 | 0,23 → 0,31 |
| ZSamples | 28 | 2 360 → 2 057 Hz | 0,86 → 1,07 | 0,36 → 0,49 |
| VO | 34 | 2 422 → 2 042 Hz | 0,76 → 1,12 | 0,26 → 0,48 |

**Lecture.** 4 432 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. Par rapport à l'instrument nu (fiche SOL : 2 348, 4 432) : 1 conservé, 1 disparu, 1 apparu.

### Interprétation acoustique

Le 4 432 Hz retenu avec sourdine est celui du violon nu de SOL : il manque dans ZSamples et VO,
avec ou sans sourdine. C'est une propriété de ce violon-là, que la sourdine laisse passer. Les
descripteurs se répliquent dans les trois corpus : spectre plus large, part sous 1 kHz plus forte.
C'est compatible avec une sourdine qui charge le chevalet et atténue l'aigu plus que le grave.

### Hypothèse d'orchestration

La sourdine du violon assombrirait le son sans en déplacer les résonances. Hypothèse testable à
l'écoute, sur plusieurs violons.

## Pupitre de violons

<!-- FIGURE variante-pupitre-de-violons -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `Yan_Adds-Divers/Strings/Violin-Ensemble/ordinario` | 166 | 0.88 | 2 216 Hz, 4 695 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **2 216 Hz** | Do♯7 | observé | SOL | — · — | — |
| **4 695 Hz** | Ré8 | observé | SOL | — · — | — |

| Instrument soliste | → variante |
|---|---|
| 2 348 Hz | conservé (2 216 Hz, -1,0 demi-ton) |
| 4 432 Hz | conservé (4 695 Hz, +1,0 demi-ton) |

Descripteurs globaux, instrument soliste → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument soliste.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 43 | 2 982 → 2 815 Hz | 0,70 → 0,73 | 0,21 → 0,21 |

**Lecture.** Aucun autre corpus ne contient ce pupitre : ses formants restent « observés ». La comparaison au soliste ci-dessous est descriptive : le pupitre (VSL) et le soliste (IRCAM) ne sont pas le même enregistrement. Par rapport à l'instrument soliste (fiche SOL : 2 348, 4 432) : 2 conservés, 0 disparu, 0 apparu.

### Interprétation acoustique

Les deux formants du soliste sont conservés à un demi-ton près, décalés en sens opposés
(2 216 contre 2 348 Hz, 4 695 contre 4 432 Hz). Soliste IRCAM, pupitre VSL : d'autres instruments,
d'autres salles. Un pupitre moyenne plusieurs caisses : on s'attend à des formants moins nombreux
et plus larges, ce qui va dans le sens des données sans pouvoir l'établir avec un seul corpus.

### Hypothèse d'orchestration

Le pupitre de violons garderait les régions de couleur du soliste. Hypothèse testable sur un
pupitre et un soliste enregistrés dans la même salle.

## Pupitre de violons + sourdine

<!-- FIGURE variante-pupitre-de-violons-sourdine -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `Yan_Adds-Divers/Strings/Violin-Ensemble-sordina/ordinario` | 42 | 0.96 | aucun · fragiles : *3 948* |

| Instrument soliste | → variante |
|---|---|
| 2 348 Hz | disparu |
| 4 432 Hz | disparu |

Descripteurs globaux, instrument soliste → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument soliste.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 21 | 2 950 → 3 271 Hz | 0,71 → 0,88 | 0,24 → 0,32 |

**Lecture.** Aucun formant retenu dans SOL. Aucun autre corpus ne contient ce pupitre : ses formants restent « observés ». La comparaison au soliste ci-dessous est descriptive : le pupitre (VSL) et le soliste (IRCAM) ne sont pas le même enregistrement. Par rapport à l'instrument soliste (fiche SOL : 2 348, 4 432) : 0 conservé, 2 disparus, 0 apparu.

### Interprétation acoustique

Aucun formant retenu. Les descripteurs vont dans le sens du violon solo avec sourdine : spectre plus
large, part sous 1 kHz plus forte.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-03** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
- **2026-12-04** — Fiche mise en trois niveaux (PROTOCOLE.md v1.3.2, § 8) ; descripteurs globaux nu → variante ajoutés à la mesure.
