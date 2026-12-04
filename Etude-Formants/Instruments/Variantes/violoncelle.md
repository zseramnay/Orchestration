---
id: variantes-violoncelle
nom: Violoncelle — sourdines et pupitres
instrument: Violoncelle
variantes: 4
n_replique: 0
n_probable: 0
n_observe: 10
n_non_retrouve: 1
n_probable_hors_sol: 0
genere_par: Scripts/v7-formants-2026/variantes_fiches.py
source: Validation/variantes.json (2026-12-03, 5000 tirages)
---

# Violoncelle — sourdines et pupitres

> Fiche **générée** depuis `Validation/variantes.json` selon le [protocole](../PROTOCOLE.md) § 9 : mêmes statuts que pour les instruments (**répliqué** ≥ 3 corpus ; **probable** q ≤ 0,10 sous N2 ; **observé**), plus **non retrouvé** — formant absent de l'autre exemplaire enregistré alors que celui-ci l'aurait montré à la même force. Les variantes forment une famille de tests séparée : les statuts de la fiche de l'instrument ne sont pas touchés. Chaque variante suit les trois niveaux du § 8 : la **mesure** est générée, l'**interprétation acoustique** et l'**hypothèse d'orchestration** sont rédigées (`Scripts/v7-formants-2026/textes_variantes.md`). Interprétation d'ensemble : [`_SOURDINES-PUPITRES.md`](../_SOURDINES-PUPITRES.md).

| Variante | Corpus | Formants SOL | Hors SOL |
|---|---|---|---|
| [Violoncelle + piombo](#violoncelle-piombo) | SOL · ZSamples · VO | 1 174 (non retrouvé), 2 348 (observé), 3 948 (observé), 5 583 (observé) | — |
| [Violoncelle + sourdine](#violoncelle-sourdine) | SOL · ZSamples · VO | 587 (observé), 2 091 (observé), 3 948 (observé) | — |
| [Pupitre de violoncelles](#pupitre-de-violoncelles) | SOL | 1 046 (observé), 2 958 (observé) | — |
| [Pupitre de violoncelles + sourdine](#pupitre-de-violoncelles-sourdine) | SOL | 1 479 (observé), 3 134 (observé) | — |

## Violoncelle + piombo

<!-- FIGURE variante-violoncelle-piombo -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Strings/Violoncello+sordina_piombo/ordinario` | 52 | 0.95 | 1 174 Hz, 2 348 Hz, 3 948 Hz, 5 583 Hz |
| ZSamples | `violoncello : practice_mute_metal` | 96 | 0.79 | 3 320 Hz · fragiles : *739*, *932*, *1 567* |
| VO | `violoncello/hotel-mute` | 156 | 0.78 | 986 Hz, 3 721 Hz · fragiles : *1 477* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 174 Hz** | Ré6 | non retrouvé | SOL | — · — | absent de ZSamples et VO, qui l'aurait vu à 4,8 dB |
| **2 348 Hz** | Ré7 | observé | SOL | — · — | ZSamples : non détecté · VO : détecté |
| **3 948 Hz** | Si7 | observé | SOL | — · — | voisin à ≤ 1 demi-ton : VO 3 721 |
| **5 583 Hz** | Fa8 | observé | SOL | — · — | ZSamples : non détecté · VO : non détecté |

| Instrument nu | → variante |
|---|---|
| 1 108 Hz | conservé (1 174 Hz, +1,0 demi-ton) |
| 2 216 Hz | conservé (2 348 Hz, +1,0 demi-ton) |
| 3 948 Hz | conservé (3 948 Hz, +0,0 demi-ton) |
| 554 Hz | disparu |
| — | apparu : 5 583 Hz |

Descripteurs globaux, instrument nu → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 46 | 1 737 → 2 505 Hz | 1,14 → 1,14 | 0,50 → 0,49 |
| ZSamples | 25 | 1 348 → 1 982 Hz | 1,32 → 1,25 | 0,67 → 0,56 |
| VO | 46 | 1 485 → 1 620 Hz | 1,23 → 1,43 | 0,59 → 0,62 |

**Lecture.** 1 174 Hz : ce formant n'existe pas dans l'autre exemplaire enregistré, qui l'aurait pourtant montré. Par rapport à l'instrument nu (fiche SOL : 554, 1 108, 2 216, 3 948) : 3 conservés, 1 disparu, 1 apparu.

### Interprétation acoustique

Comme avec la sourdine, le violoncelle garde trois de ses formants (1 174, 2 348 et 3 948 Hz,
voisins ou égaux), mais le 1 174 Hz est absent des deux autres exemplaires qui l'auraient montré.
ρ vaut 0,95 dans SOL : le pic suit la note plus qu'une résonance fixe.

### Hypothèse d'orchestration

Le piombo garderait la couleur du violoncelle à un niveau plus faible que la sourdine. Hypothèse
testable à l'écoute.

## Violoncelle + sourdine

<!-- FIGURE variante-violoncelle-sourdine -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `FullSOL2020/Strings/Violoncello+sordina/ordinario` | 156 | 0.89 | 587 Hz, 2 091 Hz, 3 948 Hz · fragiles : *1 108* |
| ZSamples | `violoncello : con_sordino_rubber` | 96 | 0.85 | 1 863 Hz, 2 792 Hz, 3 726 Hz |
| VO | `violoncello/con-sordino` | 156 | 0.78 | 2 085 Hz, 4 419 Hz · fragiles : *1 240* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **587 Hz** | Ré5 | observé | SOL | — · — | ZSamples : hors domaine · VO : hors domaine |
| **2 091 Hz** | Do7 | observé | SOL + VO | 0,197 · 0,139 | voisin à ≤ 1 demi-ton : VO 2 085 |
| **3 948 Hz** | Si7 | observé | SOL | — · — | voisin à ≤ 1 demi-ton : ZSamples 3 726 |

| Instrument nu | → variante |
|---|---|
| 554 Hz | conservé (587 Hz, +1,0 demi-ton) |
| 2 216 Hz | conservé (2 091 Hz, -1,0 demi-ton) |
| 3 948 Hz | conservé (3 948 Hz, +0,0 demi-ton) |
| 1 108 Hz | disparu |

Descripteurs globaux, instrument nu → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument nu.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 46 | 1 737 → 1 917 Hz | 1,14 → 1,24 | 0,50 → 0,56 |
| ZSamples | 25 | 1 348 → 1 442 Hz | 1,32 → 1,32 | 0,67 → 0,62 |
| VO | 46 | 1 485 → 1 417 Hz | 1,23 → 1,54 | 0,59 → 0,69 |

**Lecture.** Par rapport à l'instrument nu (fiche SOL : 554, 1 108, 2 216, 3 948) : 3 conservés, 1 disparu, 0 apparu.

### Interprétation acoustique

Le violoncelle garde 3 de ses 4 formants (587, 2 091 et 3 948 Hz, voisins ou égaux de ceux du
violoncelle nu). La sourdine charge le chevalet et atténue, mais les modes de caisse restent en
place. SOL + VO coïncident à 2 091 Hz, sans dépasser le hasard (q = 0,19).

### Hypothèse d'orchestration

La sourdine du violoncelle garderait la couleur de l'instrument et l'atténuerait. Hypothèse
testable à l'écoute.

## Pupitre de violoncelles

<!-- FIGURE variante-pupitre-de-violoncelles -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `Yan_Adds-Divers/Strings/Violoncello-Ensemble/ordinario` | 147 | 0.8 | 1 046 Hz, 2 958 Hz · fragiles : *739* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 046 Hz** | Do6 | observé | SOL | — · — | — |
| **2 958 Hz** | Fa♯7 | observé | SOL | — · — | — |

| Instrument soliste | → variante |
|---|---|
| 1 108 Hz | conservé (1 046 Hz, -1,0 demi-ton) |
| 554 Hz | disparu |
| 2 216 Hz | disparu |
| 3 948 Hz | disparu |
| — | apparu : 2 958 Hz |

Descripteurs globaux, instrument soliste → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument soliste.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 37 | 1 352 → 1 199 Hz | 1,25 → 1,28 | 0,56 → 0,63 |

**Lecture.** Aucun autre corpus ne contient ce pupitre : ses formants restent « observés ». La comparaison au soliste ci-dessous est descriptive : le pupitre (VSL) et le soliste (IRCAM) ne sont pas le même enregistrement. Par rapport à l'instrument soliste (fiche SOL : 554, 1 108, 2 216, 3 948) : 1 conservé, 3 disparus, 1 apparu.

### Interprétation acoustique

1 046 Hz est voisin du 1 108 Hz du soliste, 2 958 Hz est nouveau. La part sous 1 kHz monte un peu.
Soliste IRCAM, pupitre VSL : comparaison indicative, un seul corpus.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Pupitre de violoncelles + sourdine

<!-- FIGURE variante-pupitre-de-violoncelles-sourdine -->

### Mesure

| Corpus | Source | Notes | ρ | Formants retenus |
|---|---|---|---|---|
| SOL | `Yan_Adds-Divers/Strings/Violoncello-Ensemble-sordina/ordinario` | 38 | 0.8 | 1 479 Hz, 3 134 Hz · fragiles : *1 174*, *5 270* |

| Formant (SOL) | Note | Statut | Corpus au même point | q N2 ±6 · ±12 | Autre exemplaire |
|---|---|---|---|---|---|
| **1 479 Hz** | Fa♯6 | observé | SOL | — · — | — |
| **3 134 Hz** | Sol7 | observé | SOL | — · — | — |

| Instrument soliste | → variante |
|---|---|
| 554 Hz | disparu |
| 1 108 Hz | disparu |
| 2 216 Hz | disparu |
| 3 948 Hz | disparu |
| — | apparu : 1 479 Hz |
| — | apparu : 3 134 Hz |

Descripteurs globaux, instrument soliste → variante, médianes sur les notes communes (spectres sans attaque, `descripteurs_variantes.py`). Le centroïde est sensible au bruit de fond quand la variante est beaucoup plus faible que l'instrument soliste.

| Corpus | Notes communes | Centroïde | Étendue / centroïde | Part sous 1 kHz |
|---|---|---|---|---|
| SOL | 19 | 1 352 → 1 530 Hz | 1,25 → 1,39 | 0,57 → 0,65 |

**Lecture.** Aucun autre corpus ne contient ce pupitre : ses formants restent « observés ». La comparaison au soliste ci-dessous est descriptive : le pupitre (VSL) et le soliste (IRCAM) ne sont pas le même enregistrement. Par rapport à l'instrument soliste (fiche SOL : 554, 1 108, 2 216, 3 948) : 0 conservé, 4 disparus, 2 apparus.

### Interprétation acoustique

Le pupitre passe à 1 479 et 3 134 Hz, sans formant commun avec le pupitre sans sourdine. Un seul
corpus, 19 notes communes avec le soliste.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Journal

- **2026-10-23/24** — premières mesures (SOL, ZSamples) ; fiches suspendues (`_REPLICATION.md` § Sourdines : écart médian de 4 demi-tons entre corpus).
- **2026-12-03** — mesures refaites depuis l'audio dans SOL, ZSamples, Xsamples et VO (`mesurer_variantes.py`), validation sous le protocole v1.3 § 9 (`Validation/variantes_validation.py`). Fiche générée.
- **2026-12-04** — Fiche mise en trois niveaux (PROTOCOLE.md v1.3.2, § 8) ; descripteurs globaux nu → variante ajoutés à la mesure.
