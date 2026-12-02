---
id: variantes-tuba-basse
nom: Tuba basse — sourdines
instrument: Tuba basse
variantes: 1
n_replique: 0
n_probable: 0
n_observe: 3
n_non_retrouve: 0
n_probable_hors_sol: 0
genere_par: Scripts/v7-formants-2026/variantes_fiches.py
source: Validation/variantes.json (2026-12-02, 5000 tirages)
---

# Tuba basse — sourdines

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Tuba basse + sourdine sèche](#tuba-basse-sourdine-seche) | SOL · ZSamples | 311 (observé), 554 (observé), 1 396 (observé) | — |

## Tuba basse + sourdine sèche

<!-- FIGURE variante-tuba-basse-sourdine-seche -->

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Brass/Bass_Tuba+sordina/ordinario` | 102 | 0.46 | 311 Hz, 554 Hz, 1 396 Hz · fragiles : *2 216* |
| ZSamples | `tubas/bass_tuba : straight+straight_metal+straight_wood` | 51 | 0.34 | 1 318 Hz · fragiles : *830* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **311 Hz** | Ré♯4 | observé | SOL | — · — | ZSamples : hors domaine |
| **554 Hz** | Do♯5 | observé | SOL | — · — | ZSamples : hors domaine |
| **1 396 Hz** | Fa6 | observé | SOL | — · — | voisin à ≤ 1 demi-ton : ZSamples 1 318 |

| Instrument nu | → variante |
|---|---|
| 1 479 Hz | conservé (1 396 Hz, -1,0 demi-ton) |
| 466 Hz | disparu |
| 659 Hz | disparu |
| 987 Hz | disparu |
| — | apparu : 554 Hz |
| — | apparu : 311 Hz |

**Lecture.** Par rapport à l'instrument nu (fiche SOL : 466, 659, 987, 1 479) : 1 conservé, 3 disparus, 2 apparus.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-02** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
