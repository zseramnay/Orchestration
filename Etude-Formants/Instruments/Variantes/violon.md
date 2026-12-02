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
source: Validation/variantes.json (2026-12-02, 5000 tirages)
---

# Violon — sourdines et pupitres

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Violon + piombo](#violon-piombo) | SOL · ZSamples · VO | — | — |
| [Violon + sourdine](#violon-sourdine) | SOL · ZSamples · VO | 1 660 (observé), 4 432 (non retrouvé) | — |
| [Pupitre de violons](#pupitre-de-violons) | SOL | 2 216 (observé), 4 695 (observé) | — |
| [Pupitre de violons + sourdine](#pupitre-de-violons-sourdine) | SOL | — | — |

## Violon + piombo

<!-- FIGURE variante-violon-piombo -->

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Strings/Violin+sordina_piombo/ordinario` | 40 | 0.7 | aucun · fragiles : *3 948* |
| ZSamples | `violin : practice_mute` | 93 | 0.64 | 3 726 Hz, 5 583 Hz · fragiles : *2 792* |
| VO | `violin/hotel-mute` | 75 | 0.75 | 3 971 Hz · fragiles : *5 301* |

| Instrument nu | → variante |
|---|---|
| 2 348 Hz | disparu |
| 4 432 Hz | disparu |

**Lecture.** Aucun formant retenu dans SOL. Par rapport à l'instrument nu (fiche SOL : 2 348, 4 432) : 0 conservé, 2 disparus, 0 apparu.

## Violon + sourdine

<!-- FIGURE variante-violon-sourdine -->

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

**Lecture.** 4 432 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. C'est une propriété de **cette** sourdine-là, pas du type de sourdine. Par rapport à l'instrument nu (fiche SOL : 2 348, 4 432) : 1 conservé, 1 disparu, 1 apparu.

## Pupitre de violons

<!-- FIGURE variante-pupitre-de-violons -->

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

**Lecture.** Aucun autre corpus ne contient ce pupitre : ses formants restent « observés ». La comparaison au soliste ci-dessous est descriptive : le pupitre (VSL) et le soliste (IRCAM) ne sont pas le même enregistrement. Par rapport à l'instrument soliste (fiche SOL : 2 348, 4 432) : 2 conservés, 0 disparu, 0 apparu.

## Pupitre de violons + sourdine

<!-- FIGURE variante-pupitre-de-violons-sourdine -->

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `Yan_Adds-Divers/Strings/Violin-Ensemble-sordina/ordinario` | 42 | 0.96 | aucun · fragiles : *3 948* |

| Instrument soliste | → variante |
|---|---|
| 2 348 Hz | disparu |
| 4 432 Hz | disparu |

**Lecture.** Aucun formant retenu dans SOL. Aucun autre corpus ne contient ce pupitre : ses formants restent « observés ». La comparaison au soliste ci-dessous est descriptive : le pupitre (VSL) et le soliste (IRCAM) ne sont pas le même enregistrement. Par rapport à l'instrument soliste (fiche SOL : 2 348, 4 432) : 0 conservé, 2 disparus, 0 apparu.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-02** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
