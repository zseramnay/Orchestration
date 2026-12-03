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

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Trompette + cup](#trompette-cup) | SOL · ZSamples · Xsamples | 3 517 (observé), 4 974 (observé) | 2 792 (probable) |
| [Trompette + harmon](#trompette-harmon) | SOL · ZSamples · Xsamples | 3 134 (non retrouvé), 4 695 (observé) | 2 792 (probable) |
| [Trompette + sourdine sèche](#trompette-sourdine-seche) | SOL · ZSamples · Xsamples | 5 583 (non retrouvé) | — |
| [Trompette + wah fermé](#trompette-wah-ferme) | SOL · ZSamples | 3 517 (observé), 5 583 (non retrouvé) | — |
| [Trompette + wah ouvert](#trompette-wah-ouvert) | SOL · ZSamples | 2 487 (observé) | — |

## Trompette + cup

<!-- FIGURE variante-trompette-cup -->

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

**Lecture.** **2 792 Hz (Fa7)**, absent de SOL, est commun à Xsamples et ZSamples : **probable hors SOL** (q 0,122 / 0,097). Par rapport à l'instrument nu (fiche SOL : 2 792, 4 695) : 1 conservé, 1 disparu, 1 apparu.

## Trompette + harmon

<!-- FIGURE variante-trompette-harmon -->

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

**Lecture.** **2 792 Hz (Fa7)**, absent de SOL, est commun à Xsamples et ZSamples : **probable hors SOL** (q 0,124 / 0,097). 3 134 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. C'est une propriété de **cette** sourdine-là, pas du type de sourdine. Par rapport à l'instrument nu (fiche SOL : 2 792, 4 695) : 1 conservé, 1 disparu, 1 apparu.

## Trompette + sourdine sèche

<!-- FIGURE variante-trompette-sourdine-seche -->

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

**Lecture.** 5 583 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. C'est une propriété de **cette** sourdine-là, pas du type de sourdine. Par rapport à l'instrument nu (fiche SOL : 2 792, 4 695) : 0 conservé, 2 disparus, 1 apparu.

## Trompette + wah fermé

<!-- FIGURE variante-trompette-wah-ferme -->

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

**Lecture.** 5 583 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. C'est une propriété de **cette** sourdine-là, pas du type de sourdine. Par rapport à l'instrument nu (fiche SOL : 2 792, 4 695) : 0 conservé, 2 disparus, 2 apparus.

## Trompette + wah ouvert

<!-- FIGURE variante-trompette-wah-ouvert -->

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

**Lecture.** Par rapport à l'instrument nu (fiche SOL : 2 792, 4 695) : 0 conservé, 2 disparus, 1 apparu.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-03** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
