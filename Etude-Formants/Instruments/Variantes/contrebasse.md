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

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Chaque variante suit les trois niveaux du § 8 : la **mesure** est générée, l'**interprétation acoustique** et l'**hypothèse d'orchestration** sont rédigées (`Scripts/v7-formants-2026/textes_variantes.md`). Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Contrebasse + piombo](#contrebasse-piombo) | ZSamples | — | — |
| [Contrebasse + sourdine](#contrebasse-sourdine) | SOL · ZSamples · VO | 466 (observé), 1 660 (observé), 2 792 (non retrouvé) | — |
| [Pupitre de contrebasses](#pupitre-de-contrebasses) | SOL | 1 660 (observé), 4 183 (observé) | — |

## Contrebasse + piombo

<!-- FIGURE variante-contrebasse-piombo -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| ZSamples | `double_bass : practice_mute` | 138 | 0.79 | 783 Hz, 1 759 Hz, 2 487 Hz · fragiles : *4 183* |

Formants retenus dans ZSamples (observés hors SOL, un seul corpus) : 783 Hz (Sol5), 1 759 Hz (La6), 2 487 Hz (Ré♯7).

Descripteurs globaux, instrument nu → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| ZSamples | 39 | 734 → 1 071 Hz | 1,86 → 1,74 | 0,84 → 0,77 |

**Lecture.** Variante absente de SOL : seuls les formants de ZSamples sont rapportés, comme observés dans un seul corpus.

### Interprétation acoustique

Variante absente de SOL : seuls les formants de ZSamples sont rapportés, et aucun n'est retenu.
Un seul corpus.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Contrebasse + sourdine

<!-- FIGURE variante-contrebasse-sourdine -->

### Mesure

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

Descripteurs globaux, instrument nu → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 40 | 959 → 1 207 Hz | 1,70 → 1,63 | 0,74 → 0,72 |
| ZSamples | 39 | 734 → 817 Hz | 1,86 → 1,88 | 0,84 → 0,80 |
| VO | 26 | 680 → 644 Hz | 1,93 → 1,99 | 0,82 → 0,84 |

**Lecture.** 2 792 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. Par rapport à l'instrument nu (fiche SOL : 466, 1 396, 2 635, 3 948) : 2 conservés, 2 disparus, 1 apparu.

### Interprétation acoustique

La contrebasse garde 466 Hz et un voisin de 2 635 Hz (2 792 Hz) ; ce dernier n'est pas retrouvé
dans les deux autres exemplaires qui l'auraient montré. Les descripteurs ne se répliquent pas.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Pupitre de contrebasses

<!-- FIGURE variante-pupitre-de-contrebasses -->

### Mesure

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

Descripteurs globaux, instrument soliste → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument soliste.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 33 | 670 → 688 Hz | 1,94 → 1,80 | 0,81 → 0,81 |

**Lecture.** Aucun autre corpus ne contient ce pupitre : ses formants restent « observés ». La comparaison au soliste ci-dessous est descriptive : le pupitre (VSL) et le soliste (IRCAM) ne sont pas le même enregistrement. Par rapport à l'instrument soliste (fiche SOL : 466, 1 396, 2 635, 3 948) : 1 conservé, 3 disparus, 1 apparu.

### Interprétation acoustique

4 183 Hz est voisin du 3 948 Hz du soliste, 1 660 Hz est nouveau. Les descripteurs bougent peu.
Comparaison indicative, un seul corpus.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-03** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
- **2026-12-04** — Fiche mise en trois niveaux (PROTOCOLE.md v1.3.2, § 8) ; descripteurs globaux nu → variante ajoutés à la mesure.
