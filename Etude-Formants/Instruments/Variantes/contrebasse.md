---
id: variantes-contrebasse
nom: Contrebasse — sourdines et pupitres
instrument: Contrebasse
variantes: 3
n_replique: 0
n_probable: 0
n_observe: 4
n_non_retrouve: 1
n_probable_hors_sol: 0
genere_par: Scripts/v7-formants-2026/variantes_fiches.py
source: Validation/variantes.json (2026-12-03, 5000 tirages)
---

# Contrebasse — sourdines et pupitres

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Contrebasse + piombo](#contrebasse-piombo) | ZSamples | — | — |
| [Contrebasse + sourdine](#contrebasse-sourdine) | SOL · ZSamples · VO | 466 (observé), 1 660 (observé), 2 792 (non retrouvé) | — |
| [Pupitre de contrebasses](#pupitre-de-contrebasses) | SOL | 1 660 (observé), 4 183 (observé) | — |

## Contrebasse + piombo

<!-- FIGURE variante-contrebasse-piombo -->

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| ZSamples | `double_bass : practice_mute` | 138 | 0.79 | 783 Hz, 1 759 Hz, 2 487 Hz · fragiles : *4 183* |

Formants retenus dans ZSamples (observés hors SOL, un seul corpus) : 783 Hz (Sol5), 1 759 Hz (La6), 2 487 Hz (Ré♯7).

**Lecture.** Variante absente de SOL : seuls les formants de ZSamples sont rapportés, comme observés dans un seul corpus.

## Contrebasse + sourdine

<!-- FIGURE variante-contrebasse-sourdine -->

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Strings/Contrabass+sordina/ordinario` | 156 | 0.82 | 466 Hz, 1 660 Hz, 2 792 Hz · fragiles : *1 108* |
| ZSamples | `double_bass : con_sordino` | 138 | 0.79 | 392 Hz, 2 091 Hz · fragiles : *830*, *4 183* |
| VO | `double-bass/con-sordino` | 82 | 0.7 | 413 Hz, 825 Hz, 1 470 Hz, 2 203 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **466 Hz** | La♯4 | observé | SOL | — · — | ZSamples : détecté · VO : non détecté |
| **1 660 Hz** | Sol♯6 | observé | SOL | — · — | ZSamples : détecté · VO : non détecté |
| **2 792 Hz** | Fa7 | non retrouvé | SOL | — · — | absent de ZSamples et VO, qui l'aurait vu à 3,2 dB |

| Instrument nu | → variante |
|---|---|
| 466 Hz | conservé (466 Hz, +0,0 demi-ton) |
| 2 635 Hz | conservé (2 792 Hz, +1,0 demi-ton) |
| 1 396 Hz | disparu |
| 3 948 Hz | disparu |
| — | apparu : 1 660 Hz |

**Lecture.** 2 792 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. C'est une propriété de **cette** sourdine-là, pas du type de sourdine. Par rapport à l'instrument nu (fiche SOL : 466, 1 396, 2 635, 3 948) : 2 conservés, 2 disparus, 1 apparu.

## Pupitre de contrebasses

<!-- FIGURE variante-pupitre-de-contrebasses -->

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `Yan_Adds-Divers/Strings/Contrabass-Ensemble/non-vibrato` | 76 | 0.8 | 1 660 Hz, 4 183 Hz · fragiles : *415*, *1 108* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 660 Hz** | Sol♯6 | observé | SOL | — · — | — |
| **4 183 Hz** | Do8 | observé | SOL | — · — | — |

| Instrument soliste | → variante |
|---|---|
| 3 948 Hz | conservé (4 183 Hz, +1,0 demi-ton) |
| 466 Hz | disparu |
| 1 396 Hz | disparu |
| 2 635 Hz | disparu |
| — | apparu : 1 660 Hz |

**Lecture.** Aucun autre corpus ne contient ce pupitre : ses formants restent « observés ». La comparaison au soliste ci-dessous est descriptive : le pupitre (VSL) et le soliste (IRCAM) ne sont pas le même enregistrement. Par rapport à l'instrument soliste (fiche SOL : 466, 1 396, 2 635, 3 948) : 1 conservé, 3 disparus, 1 apparu.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-03** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
