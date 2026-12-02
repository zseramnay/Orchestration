## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`. C'est l'instrument pour lequel la méthode voit le moins. Elle
n'explore que **4 432–5 583 Hz** dans SOL (4 demi-tons), et **aucune bande** dans ZSamples ni
dans VO. En dessous, chaque note porte trop peu d'harmoniques : 7 en médiane, 2 dans
l'extrême aigu. Le redressement local exige trois harmoniques d'une même note dans sa
fenêtre. Au-dessus de 6 kHz, la recherche de candidats s'arrête.

Même dans sa fenêtre étroite, la sensibilité est faible. Un renforcement de 1/3 d'octave n'est
retenu que dans 1 position sur 3, à 6 dB comme à 12 dB (`_MARGE-DETECTION.md`).

### Candidat

| Zone | Note | Résidu | Test de rang | Test de fenêtre | Verdict |
|---|---|---|---|---|---|
| 4 432 Hz | Do♯8 | +6,6 dB | passé (+6,1 et +7,1 dB, bornes basses > 0) | **échoue** | `fragile-cr` |

Le test de rang est positif des deux côtés du rang médian. C'est la robustesse de fenêtre qui
échoue : à ±1/2 octave, le pic disparaît. Le signal est présent, mais large.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −21,2 dB/octave (σ 2,5), la plus raide des bois |
| Harmoniques par note | 7 [2–18] |
| Balance impair − pair | −7,0 dB |
| Enveloppe vraie (méthode 6) | 1 685 Hz, σ 1 157 Hz |
| ρ hauteur (SOL · ZSamples · VO) | 0,96 · 0,96 · 0,87 |

### Registres

Non définis dans `Data/registres.md`.

<!-- DEBUT-TRAVAUX-27-10 -->
<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

**Statut de l'instrument : indéterminé.** L'absence de formant retenu ne peut pas être lue
comme une absence de formant. Dans deux corpus sur trois, la méthode ne regarde nulle part.
Dans le troisième, elle couvre 4 demi-tons avec une sensibilité d'une position sur trois.
Jusqu'au 02/12/2026, ce résultat était présenté comme « négatif répliqué, l'un des acquis les
plus sûrs ». Il ne l'est pas.

Ce qui est mesuré est compatible avec un spectre qui suit entièrement la hauteur : ρ = 0,96
dans deux corpus, σ = 1 157 Hz sur le pic d'enveloppe vraie. Le renforcement large vers
4,4 kHz est **compatible** avec une coupure de rayonnement, mais son mécanisme n'est pas
identifié. La coupure de Benade n'est pas mesurable sur cet instrument (`_COUPURE-BENADE.md` :
le coude suit la note). Backus (1969) situe une région vers 3 400 Hz. Elle tombe sous le
domaine exploré par la méthode et ne peut donc être ni confirmée ni infirmée ici.

Le descripteur qui tient est la **pente spectrale** : −21,2 dB/octave, avec l'énergie
concentrée sur la fondamentale et les deux ou trois premiers harmoniques.

## Hypothèse d'orchestration

- **Doublure à l'octave supérieure, par extension spectrale.** La fondamentale du piccolo
  coïncide avec l'harmonique 2 de l'instrument doublé. L'effet attendu est un déplacement
  du centre de gravité spectral vers l'aigu, autrement dit de la brillance, plutôt qu'une
  convergence de formants. La pente raide rend plausible qu'il colore sans encombrer. C'est
  une hypothèse à tester à l'écoute ; elle rejoint la distinction de Koechlin entre
  homogénéité et éclat.
- Les indices acoustiques de fusion de la méthode 12 (tâche C9) sont de 0 % à l'unisson
  avec la flûte et de 67 % de juxtaposition à l'octave. Ce sont des indices calculés, non des
  mesures perceptives.

## Journal

- **2026-10-23** — L'absence de convergence du piccolo dans les anciennes matrices F1 a
  déclenché la reprise de toute la chaîne : son « F1 » de 1 109 Hz était la hauteur médiane
  de la tessiture.
- **2026-10-23 (soir)** — Critère assoupli : 4 432 Hz passe de rejeté à `fragile-cr`.
- **2026-10-28** — La coupure de Benade n'est pas mesurable (tâche C10).
- **2026-12-02** — Marge de détection mesurée (`_MARGE-DETECTION.md`). Le « résultat négatif
  répliqué » devient **indéterminé**. Fiche réécrite selon `PROTOCOLE.md` v1.2. Version
  antérieure : commit `14d82d7`.
