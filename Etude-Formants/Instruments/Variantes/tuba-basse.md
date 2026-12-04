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
source: Validation/variantes.json (2026-12-03, 5000 tirages)
---

# Tuba basse — sourdines

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Chaque variante suit les trois niveaux du § 8 : la **mesure** est générée, l'**interprétation acoustique** et l'**hypothèse d'orchestration** sont rédigées (`Scripts/v7-formants-2026/textes_variantes.md`). Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Tuba basse + sourdine sèche](#tuba-basse-sourdine-seche) | SOL · ZSamples | 311 (observé), 554 (observé), 1 396 (observé) | — |

## Tuba basse + sourdine sèche

<!-- FIGURE variante-tuba-basse-sourdine-seche -->

### Mesure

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

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| ZSamples | 30 | 425 → 489 Hz | 0,91 → 1,09 | 0,99 → 0,98 |

**Lecture.** Par rapport à l'instrument nu (fiche SOL : 466, 659, 987, 1 479) : 1 conservé, 3 disparus, 2 apparus.

### Interprétation acoustique

Un seul formant proche de l'instrument nu (1 396 Hz contre 1 479 Hz) ; les autres sont nouveaux, et
aucun n'est retrouvé dans ZSamples. Dans SOL, les sons avec sourdine sont enregistrés aux nuances p et f, absentes de l'instrument nu (pp, mf, ff) : à nuance égale, les descripteurs ne sont pas comparables.
Dans ZSamples, le centroïde monte un peu (425 → 489 Hz) et la part sous 1 kHz ne change pas.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-03** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
- **2026-12-04** — Fiche mise en trois niveaux (PROTOCOLE.md v1.3.2, § 8) ; descripteurs globaux nu → variante ajoutés à la mesure.
