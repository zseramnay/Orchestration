---
id: variantes-hautbois
nom: Hautbois — sourdines
instrument: Hautbois
variantes: 1
n_replique: 0
n_probable: 0
n_observe: 1
n_non_retrouve: 0
n_probable_hors_sol: 0
genere_par: Scripts/v7-formants-2026/variantes_fiches.py
source: Validation/variantes.json (2026-12-03, 5000 tirages)
---

# Hautbois — sourdines

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Chaque variante suit les trois niveaux du § 8 : la **mesure** est générée, l'**interprétation acoustique** et l'**hypothèse d'orchestration** sont rédigées (`Scripts/v7-formants-2026/textes_variantes.md`). Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Hautbois + sourdine](#hautbois-sourdine) | SOL | 3 948 (observé) | — |

## Hautbois + sourdine

<!-- FIGURE variante-hautbois-sourdine -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Winds/Oboe+sordina/ordinario` | 36 | 0.7 | 3 948 Hz |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **3 948 Hz** | Si7 | observé | SOL | — · — | — |

| Instrument nu | → variante |
|---|---|
| 4 183 Hz | conservé (3 948 Hz, -1,0 demi-ton) |

Descripteurs globaux, instrument nu → variante, médianes sur les couples note × nuance communs, à nuance égale (spectres sans attaque, `descripteurs_variantes.py`). Un corpus absent du tableau n'a pas assez de couples communs. Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Couples note × nuance | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 35 | 1 722 → 1 493 Hz | 0,70 → 0,72 | 0,25 → 0,30 |

**Lecture.** Aucun autre corpus ne contient cette sourdine : statut « observé » au mieux. Par rapport à l'instrument nu (fiche SOL : 4 183) : 1 conservé, 0 disparu, 0 apparu.

### Interprétation acoustique

Le hautbois garde 3 948 Hz, à un demi-ton de son 4 183 Hz. La sourdine des bois agit sur le
pavillon, la colonne ne change pas : on s'attend à ce qu'elle ne déplace pas les formants, et
c'est ce que l'on observe. Un seul corpus.

### Hypothèse d'orchestration

La sourdine du hautbois atténuerait sans changer la couleur. Hypothèse testable à l'écoute.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-03** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
- **2026-12-04** — Fiche mise en trois niveaux (PROTOCOLE.md v1.3.2, § 8) ; descripteurs globaux nu → variante ajoutés à la mesure.
