---
id: trombone-tenor
nom: Trombone ténor
nom_en: Tenor trombone
famille: cuivres
sous_famille: cuivres principaux
ordre: 15
source_echantillons: FullSOL2020/Brass/Trombone/ordinario
provenance: IRCAM
technique: ordinario
n_echantillons: 117
tessiture_mesuree: A#1–C5
f0_min_hz: 58.3
f0_max_hz: 523.3

classe: A
pertinence_formant: pertinente
rho_hauteur: 0.27

formants:
  - { hz: 830, route: "route A", statut: "répliqué",  residu_db: 3.27, etendue_residu: [415, 4695], verdict: retenu-cr, notes: 14 }
  - { hz: 1567, route: "indéterminé", statut: "observé", residu_db: 3.86, etendue_residu: [622, 4183], verdict: retenu-cr, notes: 23 }
  - { hz: 2091, route: "indéterminé", statut: "observé", residu_db: 3.21, etendue_residu: [415, 4974], verdict: retenu-cr, notes: 27 }
  - { hz: 3134, route: "1 corpus", statut: "observé", residu_db: 3.91, etendue_residu: [622, 4183], verdict: retenu-cr, notes: 32 }

pente_db_octave: -15.6
pente_sd: 2.5
harmoniques_par_note: 62
harmoniques_min_max: [20, 90]
balance_impair_pair_db: -2.8
enveloppe_vraie_hz: 538
enveloppe_vraie_sd: 174

version_mesure: 2026-10-23-wav-v1
---

# Trombone ténor

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 440–5583 Hz (44 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 44 % des positions à 6 dB et 89 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **830 Hz** (Sol♯5) | **répliqué** | SOL + VO + Xsamples + ZSamples | route A : q < 0,001 · route B : q = 1,00 |
> | **1567 Hz** (Sol6) | **observé** | SOL seul | route B : q = 1,00 |
> | **2091 Hz** (Do7) | **observé** | SOL seul | route B : q = 0,99 |
> | **3134 Hz** (Sol7) | **observé** | SOL seul | route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 117 échantillons (62 harmoniques par note en médiane). La
méthode explore **440–5 583 Hz** (44 demi-tons). Un renforcement de 1/3 d'octave y est retenu
dans 44 % des positions à 6 dB et 89 % à 12 dB (`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Statut |
|---|---|---|---|---|
| **830 Hz** | Sol♯5 | +3,3 dB | 14 | **répliqué** — SOL, ZSamples, Xsamples et VO au même point (zone à 835 Hz) |
| 1 567 Hz | Sol6 | +3,9 dB | 23 | observé — ZSamples à un demi-ton, sans couple strict |
| 2 091 Hz | Do7 | +3,2 dB | 27 | observé — Xsamples à un demi-ton ; LPC mai26 à 2 120 Hz |
| 3 134 Hz | Sol7 | +3,9 dB | 32 | observé (SOL seul) |

Le **830 Hz est le formant le mieux répliqué de l'étude** : quatre corpus de provenances
distinctes au même point de grille, q ≤ 0,001 sous les deux modèles nuls
(`_PERMUTATION-5-CORPUS.md`). Dans SOL, son résidu varie de moins de 1 dB d'un groupe de rang
à l'autre (+3,5 à +3,8 dB). Les étendues de résidu des quatre formants sont larges et se
recouvrent (415–4 974 Hz).

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −15,6 dB/octave (σ 2,5) |
| Harmoniques par note | 62 [20–90] |
| Balance impair − pair | −2,8 dB |
| Enveloppe vraie (méthode 6) | 538 Hz, σ 174 Hz ; aucun pic sur un harmonique |
| ρ hauteur (SOL · ZSamples · Xsamples · VO) | 0,27 · 0,60 · 0,21 · 0,52 |

### Registres

`Data/registres.md` : sons pédale E1–A#1 · grave A#1–E3 · médium E3–E4 · aigu au-dessus. Les
formants n'ont pas été mesurés par registre ni par nuance.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 3134 Hz | observé | 77,8 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 59 % | 45 % | 11 % |
| grave | 69 % | 50 % | 7 % |
| médium | 36 % | — | 8 % |
| hors registre | 67 % | 43 % | — |

**Effet doux → fort : +48 points.** La localisation s'améliore en jeu fort.

#### La couleur dépend de la nuance, et ne se lit que jusqu'au médium

F1 du motif d'excitation, notes **pédale + grave + médium** réunies : au-dessus du médium la mesure donne la fondamentale et non une couleur (F1/f0 = 1,0, pente contre f0 de 1,03 au suraigu). Voir `../_REGISTRES-PEDALE.md`.

| Corpus | doux | moyen | fort | doux → fort |
|---|---|---|---|---|
| SOL | 375 Hz | 540 Hz | 716 Hz | **+11,2 dt** |
| ZSamples | 436 Hz | — | 768 Hz | **+9,8 dt** |

**Aucune paire de corpus ne s'accorde à moins d'un demi-ton**, à aucune nuance. La couleur de cet instrument n'est pas répliquée.

#### La carte vocalique corrobore-t-elle les formants ?

**Oui, et c'est le seul cas de l'étude.** Rapport mesure / témoin :

| Maximum | Mesure | Témoin | Rapport |
|---|---|---|---|
| F1 | 2,9 % | 5,0 % | **×0,6** |
| F2 | 5,3 % | 2,6 % | **×2,0** |

Les cellules concernées, formant par formant :

| Formant | Cellules < 1,0 dt | dont < 0,5 dt | Corpus |
|---|---|---|---|
| **830 Hz** | 1 | 1 | ZSamples |
| **3 134 Hz** | 1 | 1 | ZSamples |

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

20 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 27 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Hautbois | 60 % | Basson | 51 % |
| Contrebasse | 42 % | Trombone basse | 51 % |
| Violoncelle | 41 % | Violon | 43 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre suit peu la hauteur (ρ de 0,21 à 0,60) et sa pente varie peu (σ 2,5). C'est
compatible avec une résonance fixe (classe A). Le 830 Hz en est la manifestation la plus
solide de l'étude.

La littérature place le formant du trombone plus bas : Backus 500 Hz, Giesler 520–600 Hz,
Meyer 480–600 Hz (et ~1 200 Hz). Le 830 Hz en est à **5,5 à 9,5 demi-tons** : il ne s'agit pas
de la même région. Le pic d'enveloppe vraie (538 Hz) tombe, lui, dans la zone des sources.
Mais c'est une mesure note par note, pas un formant validé, et la méthode 8 ne retient rien
vers 500–600 Hz. Lecture prudente : les sources sont **compatibles** avec l'enveloppe vraie,
et le 830 Hz répliqué est une région que les sources consultées ne décrivent pas.

Les quatre zones de SOL sont approximativement dans les rapports 1 : 1,9 : 2,5 : 3,8. Ce peut
être une série de modes d'un même résonateur. Rien ne le démontre.

## Hypothèse d'orchestration

- **Le pupitre de trombones.** Le 830 Hz du ténor et le 879 Hz du basse, **tous deux
  répliqués**, sont à un demi-ton : c'est la **seule région partagée entre formants validés**
  de toute l'étude (page « Synthèse — le chapitre »). Elle est **compatible avec** l'homogénéité
  du pupitre. Faute de résolution plus fine qu'un demi-ton, on ne peut pas parler d'unisson,
  et l'effet perceptif n'est pas testé.
- Le 1 567 Hz du trombone coïncide avec le 1 567 Hz probable de la clarinette en Si♭, mais
  celui du trombone n'est qu'observé. La doublure trombone–clarinette reste une **hypothèse
  à tester à l'écoute**.
- Les doublures annoncées autrefois avec les tubas et le contrebasson (« Δ = 11 Hz ») et la
  « convergence exacte » avec le chalumeau de la clarinette comparaient des zones de
  fondamentale. Elles sont écartées.

## Journal

- **2026-10-23** — Quatre zones retenues dans SOL, aucune rejetée.
- **2026-10-25** — 830 Hz retrouvé au même point dans ZSamples, Xsamples et VO.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : 830 Hz **répliqué** (quatre
  corpus), les trois autres zones observées. La « confirmation » des sources par l'enveloppe
  vraie devient une compatibilité. Version antérieure : commit `14d82d7`.
