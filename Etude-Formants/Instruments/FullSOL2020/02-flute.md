---
id: flute
nom: Flûte
nom_en: Flute
famille: bois
sous_famille: flûtes
ordre: 2
source_echantillons: FullSOL2020/Winds/Flute/ordinario
provenance: IRCAM
technique: ordinario
n_echantillons: 118
tessiture_mesuree: B3–D7
f0_min_hz: 246.9
f0_max_hz: 2349.3

classe: B
pertinence_formant: partielle
rho_hauteur: 0.91

formants:
  - { hz: 3320, route: "1 corpus", statut: "observé", residu_db: 5.04, etendue_residu: [1759, 4974], verdict: retenu-cr,  notes: 12 }
  - { hz: 2216, route: "1 corpus", statut: "observé", residu_db: 7.35, etendue_residu: [1863, 3517], verdict: retenu-cr, notes: 7,
      ic_bas: [6.3, 4.0], commentaire: "confirme par critere assoupli 23/10 ; zone Backus ~1700 Hz" }

pente_db_octave: -18.3
pente_sd: 2.5
harmoniques_par_note: 14
harmoniques_min_max: [4, 44]
balance_impair_pair_db: -4.2
enveloppe_vraie_hz: 867
enveloppe_vraie_sd: 600

version_mesure: 2026-10-23-wav-v1
---

# Flûte

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 1863–5583 Hz (19 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 100 % des positions à 6 dB et 100 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **2216 Hz** (Do♯7) | **observé** | SOL seul | route B : q = 1,00 |
> | **3320 Hz** (Sol♯7) | **observé** | SOL seul | route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8 (enveloppe composite des harmoniques de 118 notes, redressement local), selon
`PROTOCOLE.md`. La méthode n'explore ici que **1 863–5 583 Hz** (19 demi-tons). Dans cette
bande, la sensibilité est la meilleure de l'étude : un renforcement de 1/3 d'octave est retenu
dès 4 dB dans toutes les positions testées (`_MARGE-DETECTION.md`). Sous 1 863 Hz, rien
n'est mesuré.

### Formants

Deux candidats sont retenus (`retenu-cr`) dans SOL :

| Zone | Note | Résidu | Notes distinctes | Étendue du résidu | Statut |
|---|---|---|---|---|---|
| 2 216 Hz | Do♯7 | +7,4 dB | 7 | 1 863–3 517 Hz | observé |
| 3 320 Hz | Sol♯7 | +5,0 dB | 12 | 1 759–4 974 Hz | observé |

Aucun des deux n'est retrouvé ailleurs : ZSamples et VO ne retiennent **aucun** formant pour
la flûte (Xsamples et VN n'en ont pas). Ils restent donc « observés dans un seul corpus ».

Ce sont des structures **très larges**. Les étendues de résidu donnent Q ≈ 1,3 et ≈ 1,0, et
la première zone est entièrement contenue dans la seconde. L'enveloppe vraie n'y fournit aucun
Q mesurable. Le terme juste est donc **zones de renforcement spectral** et non résonances.
Deux maxima locaux sont détectés, mais rien n'établit deux mécanismes physiques distincts.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −18,3 dB/octave (σ 2,5) |
| Harmoniques par note | 14 [4–44] |
| Balance impair − pair | −4,2 dB |
| Enveloppe vraie (méthode 6) | 867 Hz, σ 600 Hz |
| ρ hauteur (SOL · ZSamples · VO) | 0,91 · 0,88 · 0,91 |

### Registres

`Data/registres.md` : grave B3–A4 · médium A4–A5 · aigu A5–A6 · suraigu au-dessus. Les
formants n'ont pas été mesurés registre par registre. Les effets de nuance et de registre sur
la localisation figurent dans le bloc ci-dessous.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 2216 Hz | observé | 26,1 % |
| 3320 Hz | observé | 82,6 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 12 % | 2 % | 0 % |
| grave | 19 % | 5 % | 0 % |
| médium | — | 0 % | 0 % |

**Effet doux → fort : +12 points.** La localisation s'améliore en jeu fort.

#### La carte vocalique corrobore-t-elle les formants ?

**Non.** F2 0,0 % contre 9,3 % au témoin — soit le hasard, ou moins. Les deux méthodes ne mesurent pas la même région du spectre : F1 se situe en médiane à 15,5 demi-tons du formant retenu le plus proche, parce que la méthode 8 ne mesure rien sous 3,2 à 5,7 fois f0_min.

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

19 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 13 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Trompette en Ut | 27 % | Petite flûte | 75 % |
| Tuba basse | 19 % | Clarinette en Mib | 66 % |
| Hautbois | 18 % | Clarinette en Sib | 55 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre de la flûte **suit la hauteur** : ρ ≈ 0,9 dans trois corpus, et un pic d'enveloppe
vraie qui se déplace de σ = 600 Hz sur la tessiture (contre 87 Hz au basson). C'est
compatible avec Meyer (2009) et Giesler (1985), qui ne lui attribuent pas de formant fixe.
Les deux zones de SOL peuvent refléter une propriété de cet enregistrement aussi bien que de
l'instrument : le protocole ne permet pas de trancher tant qu'aucun autre corpus ne les
retrouve.

Backus (1969) situe une région vers 1 700 Hz. La zone de 2 216 Hz en est à **+4,6 demi-tons**,
bien au-delà de la tolérance d'un demi-ton du protocole. Elle ne peut donc pas être présentée
comme sa confirmation.

L'ancien « F1 » de 743 Hz était la hauteur médiane de la tessiture (761 Hz, rapport 0,98), et
la convergence « flûte–hautbois Δ = 0 Hz » une coïncidence de deux médianes dans le même bin.
Ce diagnostic reste valable.

## Hypothèse d'orchestration

Hypothèses testables, non validées par l'écoute :

- **Flûte au-dessus de la clarinette, à l'octave.** La fondamentale de la flûte tombe sur
  l'harmonique 2 de la clarinette, partiel affaibli par le tuyau cylindrique fermé (balance
  impair − pair : −4,2 dB pour la flûte, +0,7 dB pour la clarinette en Si♭). La flûte
  **pourrait** combler ce creux du spectre de la clarinette.
- **Flûte deux octaves au-dessus du basson.** Pour un basson entre Ré3 et Do♯4, la
  fondamentale de la flûte (587–1 109 Hz) se place entre 554 Hz (observé) et 1 108 Hz
  (répliqué) du basson, sur son harmonique 4. Au-dessus de Do♯4 au basson, elle dépasse
  1 108 Hz. L'hypothèse ne vaut donc que pour le bas de cette tessiture.
- **Flûte et clarinette à l'unisson.** Deux spectres suiveurs à la même note ont par
  construction des maxima voisins. Ce rapprochement est trivial et ne relève pas d'une
  convergence formantique.

Les indices de la méthode 12 (bloc ci-dessus) sont des **indices acoustiques de fusion**, pas
des mesures perceptives.

## Journal

- **2026-10-23** — Le F1 = 743 Hz publié était la médiane de tessiture ; la convergence
  flûte–hautbois était une coïncidence de bin. Zones mesurées à 2 216 et 3 320 Hz.
- **2026-10-23 (soir)** — Critère assoupli : 2 216 Hz passe en `retenu-cr`.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2. Les deux zones sont
  « observées » (SOL seul ; ZSamples et VO n'en retiennent aucune). Le rapprochement avec
  Backus est retiré (+4,6 demi-tons). Version antérieure : commit `14d82d7`.
