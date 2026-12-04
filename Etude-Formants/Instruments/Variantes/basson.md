---
id: variantes-basson
nom: Basson — sourdines
instrument: Basson
variantes: 1
n_replique: 0
n_probable: 0
n_observe: 1
n_non_retrouve: 0
n_probable_hors_sol: 0
genere_par: Scripts/v7-formants-2026/variantes_fiches.py
source: Validation/variantes.json (2026-12-03, 5000 tirages)
---

# Basson — sourdines

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Chaque variante suit les trois niveaux du § 8 : la **mesure** est générée, l'**interprétation acoustique** et l'**hypothèse d'orchestration** sont rédigées (`Scripts/v7-formants-2026/textes_variantes.md`). Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Basson + sourdine](#basson-sourdine) | SOL | 1 974 (observé) | — |

## Basson + sourdine

<!-- FIGURE variante-basson-sourdine -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Winds/Bassoon+sordina/ordinario` | 41 | 0.4 | 1 974 Hz · fragiles : *1 479*, *4 432* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 974 Hz** | Si6 | observé | SOL | — · — | — |

| Instrument nu | → variante |
|---|---|
| 1 974 Hz | conservé (1 974 Hz, +0,0 demi-ton) |
| 554 Hz | disparu |
| 1 108 Hz | disparu |

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 41 | 772 → 728 Hz | 1,16 → 1,26 | 0,84 → 0,88 |

**Lecture.** Aucun autre corpus ne contient cette sourdine : statut « observé » au mieux. Par rapport à l'instrument nu (fiche SOL : 554, 1 108, 1 974) : 1 conservé, 2 disparus, 0 apparu.

### Interprétation acoustique

Le basson garde 1 974 Hz, probable dans la fiche de l'instrument. La part sous 1 kHz monte un peu.
Comme pour le hautbois, c'est compatible avec une sourdine qui agit sur le pavillon sans changer
la colonne. Un seul corpus.

### Hypothèse d'orchestration

La sourdine du basson atténuerait sans changer la couleur. Hypothèse testable à l'écoute.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-03** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
- **2026-12-04** — Fiche mise en trois niveaux (PROTOCOLE.md v1.3.2, § 8) ; descripteurs globaux nu → variante ajoutés à la mesure.
