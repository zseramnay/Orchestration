---
id: trombone-basse
nom: Trombone basse
nom_en: Bass trombone
famille: cuivres
sous_famille: cuivres principaux
ordre: 16
source_echantillons: Yan_Adds-Divers/Brass/Bass-Trombone/ordinario
provenance: VSL
technique: ordinario
n_echantillons: 144
tessiture_mesuree: A#0–E5
f0_min_hz: 29.1
f0_max_hz: 659.3

classe: A
pertinence_formant: pertinente
rho_hauteur: 0.15

formants:
  - { hz: 879, route: "route A", statut: "répliqué",  residu_db: 2.65, etendue_residu: [415, 5915], verdict: retenu-cr, notes: 23 }
  - { hz: 1759, route: "route A", statut: "probable", residu_db: 3.89, etendue_residu: [698, 5915], verdict: retenu-cr, notes: 32 }
  - { hz: 3320, residu_db: 3.29, etendue_residu: [659, 5915], verdict: fragile-cr, notes: 39,
      ic_bas: [4.4, -2.3], commentaire: "declasse le 23/10 : moitie de rang eleve a -1,2 dB" }

pente_db_octave: -13.8
pente_sd: 4.8
harmoniques_par_note: 90
harmoniques_min_max: [16, 90]
balance_impair_pair_db: -0.1
enveloppe_vraie_hz: 646
enveloppe_vraie_sd: 177

version_mesure: 2026-10-23-wav-v1
---

# Trombone basse

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **VSL / ConTimbre / perso (Yan_Adds)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 247–5583 Hz (54 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 40 % des positions à 6 dB et 90 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **879 Hz** (La5) | **répliqué** · pic localisé (Q = 2,7) | SOL + VO + ZSamples | route A : q < 0,001 · route B : q = 0,92 |
> | **1759 Hz** (La6) | **probable** | VO + ZSamples | route A : q < 0,001 · route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 144 échantillons, avec 90 harmoniques par note (plafond de
mesure). La méthode explore **247–5 583 Hz** (54 demi-tons). Un renforcement de 1/3 d'octave y
est retenu dans 40 % des positions à 6 dB et 90 % à 12 dB (`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Q (enveloppe vraie) | Statut |
|---|---|---|---|---|---|
| **879 Hz** | La5 | +2,7 dB | 23 | 2,7 (pic localisé) | **répliqué** — SOL, ZSamples et VO au même point |
| **1 759 Hz** | La6 | +3,9 dB | 32 | — | **probable** — ZSamples et VO placent un couple à **1 669 Hz**, un demi-ton plus bas |
| 3 320 Hz | Sol♯7 | +3,3 dB | 39 | — | `fragile-cr` (−1,2 dB au-dessus du rang médian) |

Le 879 Hz est l'un des **trois formants répliqués de l'étude**. Ses résidus sont positifs sur
tous les groupes de rang. Le cepstre de mai 2026 donne 926 Hz, à un demi-ton : pour cet
instrument grave, le cepstre d'ordre fixe était valide (8 % de pics sur un harmonique
seulement).

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −13,8 dB/octave (σ 4,8), la plus plate des cuivres |
| Harmoniques par note | 90 [16–90] |
| Balance impair − pair | −0,1 dB, la seule valeur neutre de l'étude |
| Enveloppe vraie (méthode 6) | 646 Hz, σ 177 Hz |
| ρ hauteur (SOL · ZSamples · VO) | **0,15** · 0,50 · 0,47 |

### Registres

`Data/registres.md`, entrée commune « trombones » : sons pédale E1–A#1 · grave A#1–E3 · médium
E3–E4 · aigu au-dessus. Elle est à affiner : la tessiture mesurée descend à A#0. Les formants
n'ont pas été mesurés par registre ni par nuance.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 879 Hz | répliqué | 67,6 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 76 % | 28 % | 22 % |
| sons pédale | — | 40 % | 34 % |
| grave | — | 23 % | 18 % |
| médium | — | 0 % | 0 % |
| hors registre | — | 43 % | 26 % |

**Effet doux → fort : +54 points.** La localisation s'améliore en jeu fort.

#### La couleur dépend de la nuance, et ne se lit que jusqu'au médium

F1 du motif d'excitation, notes **pédale + grave + médium** réunies : au-dessus du médium la mesure donne la fondamentale et non une couleur (F1/f0 = 1,0, pente contre f0 de 1,03 au suraigu). Voir `../_REGISTRES-PEDALE.md`.

| Corpus | doux | moyen | fort | doux → fort |
|---|---|---|---|---|
| SOL | 412 Hz | 663 Hz | 713 Hz | **+9,5 dt** |
| ZSamples | 403 Hz | — | 695 Hz | **+9,4 dt** |
| VO | 408 Hz | 524 Hz | 611 Hz | **+7,0 dt** |

**Ce qui réplique, à nuance égale** — paires de corpus de provenances distinctes accordées à moins d'un demi-ton :

- **doux** : SOL 412 Hz / VO 408 Hz — **0,15 demi-ton**, pentes contre f0 +0,07 et +0,08
- **doux** : VO 408 Hz / ZSamples 402 Hz — **0,24 demi-ton**, pentes contre f0 +0,08 et +0,10
- **doux** : SOL 412 Hz / ZSamples 402 Hz — **0,39 demi-ton**, pentes contre f0 +0,07 et +0,10
- **fort** : SOL 712 Hz / ZSamples 695 Hz — **0,43 demi-ton**, pentes contre f0 -0,09 et +0,19

#### La carte vocalique corrobore-t-elle les formants ?

**Non.** F1 0,0 % contre 4,4 % au témoin — soit le hasard, ou moins. Les deux méthodes ne mesurent pas la même région du spectre : F1 se situe en médiane à 15,5 demi-tons du formant retenu le plus proche, parce que la méthode 8 ne mesure rien sous 3,2 à 5,7 fois f0_min.

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

20 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 31 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Contrebasse | 53 % | Trombone ténor | 51 % |
| Hautbois | 52 % | Flûte | 38 % |
| Violoncelle | 52 % | Cor anglais | 33 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre suit peu la hauteur, ce qui est compatible avec une résonance fixe (classe A). Le
« record » de ρ = 0,15 n'est cependant observé que dans SOL. ZSamples et VO donnent 0,50 et
0,47, dans la norme des cuivres graves. Ce record ne doit plus être présenté comme une
propriété de l'instrument.

Les sources classiques ne traitent pas le trombone basse. Le 879 Hz est le formant le plus
solide de l'instrument : trois corpus, un pic localisé, et une valeur compatible avec
l'ancien Fp (894 Hz) et le cepstre de mai 2026.

Les zones de SOL (879, 1 759, 3 320 Hz) sont proches d'un rapport 1 : 2 : 4. Avec le 3 320 Hz
fragile, cette remarque n'a pas de valeur de preuve.

La balance impair − pair quasi nulle (−0,1 dB) est singulière. Elle est **compatible avec**
un spectre qui ne privilégie aucune série de partiels, observée dans un seul corpus.

## Hypothèse d'orchestration

- **Le pupitre de trombones.** Le 879 Hz du basse et le 830 Hz du ténor, **tous deux
  répliqués**, sont à un demi-ton : c'est la **seule région partagée entre formants validés**
  de l'étude. Elle est compatible avec l'homogénéité du pupitre. La résolution d'un demi-ton
  interdit de parler d'unisson, et l'effet n'est pas testé à l'écoute.
- Le rapprochement avec le tuba contrebasse (879 Hz, observé) et celui de la région de
  1 759 Hz avec la clarinette contrebasse et la flûte contrebasse (observées) sont des
  coïncidences dont un membre au moins n'est pas distinguable du hasard. Ce sont des
  hypothèses.
- L'ancienne étude affirmait l'homogénéité des trombones sur deux zones de fondamentale
  (237 et 258 Hz). La conclusion est aujourd'hui compatible avec une mesure, mais la preuve
  d'alors ne valait pas.

## Journal

- **2026-10-23** — Trois zones retenues dans SOL ; critère assoupli : 3 320 Hz déclassé en
  `fragile-cr`.
- **2026-10-25** — 879 Hz retrouvé au même point dans ZSamples et VO (la paire SOL + VN est
  écartée : même bibliothèque VSL).
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : 879 Hz **répliqué**, 1 759 Hz
  **probable** (preuve portée par le couple de 1 669 Hz). Le record de ρ est ramené à SOL seul.
  Version antérieure : commit `14d82d7`.
