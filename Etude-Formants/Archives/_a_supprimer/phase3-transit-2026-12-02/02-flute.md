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
