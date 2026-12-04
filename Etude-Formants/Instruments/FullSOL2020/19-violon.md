---
id: violon
nom: Violon
nom_en: Violin
famille: cordes
sous_famille: cordes solistes
ordre: 19
source_echantillons: FullSOL2020/Strings/Violin/ordinario
provenance: IRCAM
technique: ordinario
n_echantillons: 284
tessiture_mesuree: G3–E7
f0_min_hz: 196.0
f0_max_hz: 2637.0

classe: C
pertinence_formant: pertinente
rho_hauteur: 0.78

formants:
  - { hz: 2348, route: "route A", statut: "observé", residu_db: 3.23, etendue_residu: [1660, 2958], verdict: retenu-cr,  notes: 11 }
  - { hz: 4432, route: "indéterminé", statut: "observé", residu_db: 7.30, etendue_residu: [3948, 4974], verdict: retenu-cr,  notes: 21 }
  - { hz: 5583, residu_db: 3.84, etendue_residu: [3320, 5915], verdict: fragile-cr, notes: 25 }

pente_db_octave: -13.5
pente_sd: 2.5
harmoniques_par_note: 15
harmoniques_min_max: [4, 56]
balance_impair_pair_db: -2.8
enveloppe_vraie_hz: 2003
enveloppe_vraie_sd: 1474

version_mesure: 2026-10-23-wav-v1
---

# Violon

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 1479–5583 Hz (23 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 67 % des positions à 6 dB et 67 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **2348 Hz** (Ré7) | **observé** | VN + ZSamples | route A : q = 0,21 · route B : q = 0,99 |
> | **4432 Hz** (Do♯8) | **observé** | SOL seul | route B : q = 1,00 |
>
> Zones vues par d'autres corpus, absentes de SOL : 3959 Hz (Si7) — VO + ZSamples, **observé**.
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 284 échantillons. La médiane n'est que de 15 harmoniques
par note, la tessiture montant haut. La méthode explore **1 479–5 583 Hz** (23 demi-tons). Un
renforcement de 1/3 d'octave y est retenu dans 67 % des positions à 6 dB comme à 12 dB
(`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Statut |
|---|---|---|---|---|
| 2 348 Hz | Ré7 | +3,2 dB | 11 | observé — ZSamples et VN placent un couple à **2 216 Hz**, un demi-ton plus bas ; q = 0,13 (0,31 sous N2 ±12) |
| 4 432 Hz | Do♯8 | +7,3 dB | 21 | observé — VN à un demi-ton, sans couple strict |
| 5 583 Hz | Fa8 | +3,8 dB | 25 | `fragile-cr` (test de fenêtre ; flanc probable du précédent) |

Zone **absente de SOL**, retenue par VO et ZSamples au même point : **3 959 Hz** (observé).

Le 4 432 Hz a l'un des résidus les plus forts de l'étude : supérieur à +6 dB sur les quatre
groupes de rang, jusqu'à +10,2 dB. Le LPC note à note place 2 348 Hz au 71e centile de son
propre spectre et 3 959 Hz au 79e (`_APPARIEMENT-LPC.md`).

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −13,5 dB/octave (σ 2,5) |
| Harmoniques par note | 15 [4–56] |
| Balance impair − pair | −2,8 dB |
| Enveloppe vraie (méthode 6) | 2 003 Hz, σ 1 474 Hz, la plus dispersée de l'étude |
| ρ hauteur (SOL · ZSamples · VO · VN) | 0,78 · 0,90 · 0,74 · 0,90 |
| Coude spectral (`_COUPURE-BENADE.md`) | le plus stable de l'étude (pente 0,02 contre f0) |

### Registres

`Data/registres.md` : grave G3–C4 · médium C4–C5 · aigu C5–C6 · suraigu C6 et au-dessus. Les
formants n'ont pas été mesurés par registre. Au suraigu, la méthode 12 est instable (F1 avec
un IQR de 8,6 Bark dans ZSamples).

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 2348 Hz | observé | 70,8 % |
| 3959 Hz | observé | 79,2 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 3 % | 1 % | 0 % |
| grave | 0 % | 0 % | 0 % |
| médium | 3 % | 1 % | 0 % |
| aigu | 3 % | 0 % | 0 % |
| suraigu | 8 % | 0 % | 0 % |

**Effet doux → fort : +3 points.** Effet négligeable.

#### La carte vocalique corrobore-t-elle les formants ?

**Non.** F1 0,0 % contre 0,0 % au témoin · F2 7,3 % contre 5,4 % au témoin — soit le hasard, ou moins. Les deux méthodes ne mesurent pas la même région du spectre : F1 se situe en médiane à 15,5 demi-tons du formant retenu le plus proche, parce que la méthode 8 ne mesure rien sous 3,2 à 5,7 fois f0_min.

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

21 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 28 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Hautbois | 42 % | Trombone ténor | 43 % |
| Contrebasse | 41 % | Clarinette en Mib | 42 % |
| Clarinette basse en Sib | 40 % | Petite flûte | 42 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

**Classe C** : ρ élevé dans les quatre corpus, et pourtant des régions de renforcement
retenues. Le violon a imposé cette classe. Une explication **compatible** avec les mesures :
la caisse porte de nombreuses résonances étroites (air, table, chevalet), dont aucune ne
domine assez pour qu'un détecteur de pic unique s'y fixe. Le pic le plus proéminent retombe
donc sur la fondamentale, alors que les résonances ressortent à l'agrégation. C'est une
interprétation, non une mesure de la caisse.

La région de **2,2–2,35 kHz** est la plus documentée de l'instrument :

- SOL la place à 2 348 Hz ; ZSamples et VN à 2 216 Hz, un demi-ton plus bas ;
- le LPC de mai 2026 (2 179 Hz) et le cepstre (2 326 Hz) tombent dans la même région, mais
  ils ne forment qu'une famille de preuve ;
- la littérature acoustique du violon décrit un **« bridge hill »** entre 2 et 3 kHz.

Cette région est **compatible** avec le bridge hill. Au sens du protocole, elle n'est pas
répliquée (l'accord est à un demi-ton) et son q de route A (0,13 à 0,31 selon le modèle nul) ne passe pas le seuil.
L'ancienne corroboration par la méthode 12 (F2 = 2 136 Hz à l'aigu fort) ne tient plus : la
carte refaite le 27/10 classe cette cellule hors de l'espace vocalique.

La leçon du 23/10 reste juste : le LPC de mai 2026 pointait la bonne région avec une forte
dispersion, et le Fp une région fausse avec une faible dispersion. La stabilité d'une mesure
ne garantit pas sa justesse.

## Hypothèse d'orchestration

- La région de 4,2–4,7 kHz rapproche le violon (4 432 Hz) du cor, du hautbois et du cor
  anglais (4 183 Hz) et de la trompette (4 695 Hz, probable ; preuve à 4 974 Hz). Annoncée
  comme « la convergence inter-familles la plus large », elle réunit surtout des formants
  observés. Elle **pourrait** être une propriété des instruments qui projettent, ou un effet
  de la chaîne de mesure dans la bande où elle est la plus sensible. Ce sont deux hypothèses
  à départager.
- La convergence violon–basson « Δ = 11 Hz » et les doublures fondées sur l'ancien F1 de
  506 Hz comparaient des médianes de tessiture. Elles sont écartées.

## Journal

- **2026-10-23** — Zones à 2 348 et 4 432 Hz ; création de la classe C ; rapprochement avec
  le bridge hill ; le LPC de mai 2026 avait été écarté à tort.
- **2026-10-24** — Corroboration par la méthode 12 (2 136 Hz), retirée depuis : cellule hors
  espace après la tâche C3 (27/10).
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : toutes les zones observées. Le
  bridge hill est « compatible », non établi. Version antérieure : commit `14d82d7`.
