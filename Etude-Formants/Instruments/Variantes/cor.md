---
id: variantes-cor
nom: Cor — sourdines
instrument: Cor
variantes: 2
n_replique: 0
n_probable: 0
n_observe: 6
n_non_retrouve: 0
n_probable_hors_sol: 0
genere_par: Scripts/v7-formants-2026/variantes_fiches.py
source: Validation/variantes.json (2026-12-03, 5000 tirages)
---

# Cor — sourdines

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Cor bouché](#cor-bouche) | SOL · ZSamples · Xsamples | 1 174 (observé), 2 487 (observé), 4 695 (observé) | — |
| [Cor + sourdine sèche](#cor-sourdine-seche) | SOL · ZSamples · Xsamples | 987 (observé), 1 318 (observé), 1 863 (observé) | — |

## Cor bouché

<!-- FIGURE variante-cor-bouche -->

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Horn/stopped` | 42 | 1.0 | 1 174 Hz, 2 487 Hz, 4 695 Hz |
| ZSamples | `horns/horn_in_f : stop_mute_closed` | 48 | 0.61 | 1 396 Hz · fragiles : *2 958* |
| Xsamples | `french_horn/stopped` | 24 | 0.61 | aucun · fragiles : *2 487* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 174 Hz** | Ré6 | observé | SOL | — · — | ZSamples : non détecté · Xsamples : hors domaine |
| **2 487 Hz** | Ré♯7 | observé | SOL | — · — | candidat fragile au même endroit : Xsamples 2 487 |
| **4 695 Hz** | Ré8 | observé | SOL | — · — | ZSamples : non détecté · Xsamples : non détecté |

| Instrument nu | → variante |
|---|---|
| 739 Hz | disparu |
| 2 216 Hz | disparu |
| 4 183 Hz | disparu |
| — | apparu : 2 487 Hz |
| — | apparu : 1 174 Hz |
| — | apparu : 4 695 Hz |

**Lecture.** Par rapport à l'instrument nu (fiche SOL : 739, 2 216, 4 183) : 0 conservé, 3 disparus, 3 apparus.

## Cor + sourdine sèche

<!-- FIGURE variante-cor-sourdine-seche -->

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Horn+sordina/ordinario` | 46 | 0.89 | 987 Hz, 1 318 Hz, 1 863 Hz |
| ZSamples | `horns/horn_in_f : straight_mute` | 48 | 0.42 | 1 046 Hz, 1 759 Hz · fragiles : *3 948* |
| Xsamples | `french_horn/con_sord` | 37 | 0.65 | 4 432 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **987 Hz** | Si5 | observé | SOL | — · — | voisin à ≤ 1 demi-ton : ZSamples 1 046 |
| **1 318 Hz** | Mi6 | observé | SOL | — · — | ZSamples : non détecté · Xsamples : non détecté |
| **1 863 Hz** | La♯6 | observé | SOL | — · — | voisin à ≤ 1 demi-ton : ZSamples 1 759 |

| Instrument nu | → variante |
|---|---|
| 739 Hz | disparu |
| 2 216 Hz | disparu |
| 4 183 Hz | disparu |
| — | apparu : 1 863 Hz |
| — | apparu : 1 318 Hz |
| — | apparu : 987 Hz |

**Lecture.** Par rapport à l'instrument nu (fiche SOL : 739, 2 216, 4 183) : 0 conservé, 3 disparus, 3 apparus.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-03** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
