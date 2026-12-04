---
id: tuba-contrebasse
nom: Tuba contrebasse
nom_en: Contrabass tuba
famille: cuivres
sous_famille: cuivres principaux
ordre: 18
source_echantillons: Yan_Adds-Divers/Brass/Contrabass-Tuba/ordinario
provenance: VSL
technique: ordinario
n_echantillons: 158
tessiture_mesuree: C#0–C#5
f0_min_hz: 17.3
f0_max_hz: 554.4

classe: A
pertinence_formant: pertinente
rho_hauteur: 0.50

formants:
  - { hz: 370, route: "indéterminé", statut: "observé",  residu_db: 4.95, etendue_residu: [329, 2487], verdict: retenu-cr, notes: 15 }
  - { hz: 879, route: "indéterminé", statut: "observé",  residu_db: 4.13, etendue_residu: [293, 2792], verdict: retenu-cr, notes: 27 }
  - { hz: 1396, route: "indéterminé", statut: "observé", residu_db: 4.67, etendue_residu: [311, 2635], verdict: retenu-cr, notes: 36 }

pente_db_octave: -17.7
pente_sd: 2.3
harmoniques_par_note: 90
harmoniques_min_max: [19, 90]
balance_impair_pair_db: -2.9
enveloppe_vraie_hz: 269
enveloppe_vraie_sd: 110

version_mesure: 2026-10-23-wav-v1
---

# Tuba contrebasse

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **VSL / ConTimbre / perso (Yan_Adds)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 174–5583 Hz (60 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 37 % des positions à 6 dB et 68 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **370 Hz** (Fa♯4) | **observé** | SOL seul | route B : q = 0,92 |
> | **879 Hz** (La5) | **observé** | SOL seul | route B : q = 1,00 |
> | **1396 Hz** (Fa6) | **observé** | SOL seul | route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 158 échantillons couvrant cinq octaves (C#0 à C#5), avec
90 harmoniques par note. La méthode explore **174–5 583 Hz** (60 demi-tons), le domaine le plus
étendu de l'étude. Un renforcement de 1/3 d'octave y est retenu dans 37 % des positions à
6 dB et 68 % à 12 dB, sans atteindre 80 % (`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Statut |
|---|---|---|---|---|
| 370 Hz | Fa♯4 | +5,0 dB | 15 | observé |
| 879 Hz | La5 | +4,1 dB | 27 | observé |
| 1 396 Hz | Fa6 | +4,7 dB | 36 | observé |

Les trois zones passent les deux tests de rejet dans SOL. Le 370 Hz est positif et supérieur
à +4 dB sur les quatre groupes de rang. C'est le test d'indépendance au rang le plus complet
des cuivres.

**Aucun corpus indépendant.** VN retrouve les trois valeurs, mais VN et la source SOL de cet
instrument (Yan_Adds) sont les mêmes enregistrements VSL. La paire ne compte pas, et aucun
autre corpus ne contient de tuba contrebasse. Les trois zones restent donc « observées », quel
que soit leur aspect dans SOL.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −17,7 dB/octave (σ 2,3) |
| Harmoniques par note | 90 [19–90] |
| Balance impair − pair | −2,9 dB |
| Enveloppe vraie (méthode 6) | 269 Hz, σ 110 Hz |
| ρ hauteur (SOL · VN) | 0,50 · 0,49 (même bibliothèque) |

### Registres

L'entrée « tubas » de `Data/registres.md` est inadaptée : la tessiture mesurée descend à C#0 et
monte à C#5. Elle est à redéfinir.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### La couleur dépend de la nuance, et ne se lit que jusqu'au médium

F1 du motif d'excitation, notes **pédale + grave + médium** réunies : au-dessus du médium la mesure donne la fondamentale et non une couleur (F1/f0 = 1,0, pente contre f0 de 1,03 au suraigu). Voir `../_REGISTRES-PEDALE.md`.

| Corpus | doux | moyen | fort | doux → fort |
|---|---|---|---|---|
| SOL | 245 Hz | 303 Hz | 309 Hz | **+4,0 dt** |
| VN | 269 Hz | 290 Hz | 282 Hz | **+0,8 dt** |

**Aucune paire utilisable.** Les deux seuls corpus de cet instrument, SOL (`Yan_Adds-Divers`) et VN, sont **la même bibliothèque** — même nombre d'échantillons au sample près, corrélation 0,996. Ils s'accordent de fait à 0,06 demi-ton sur la tessiture basse, et **cela ne compte pas** : c'est la même source comparée à elle-même. Voir la règle de provenance dans `../_CORPUS-CROISES.md`. La couleur de cet instrument reste **non répliquée**, faute de second corpus.

#### Dans la table des mélanges

20 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 20 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Trompette en Ut | 67 % | Clarinette en Mib | 79 % |
| Cor anglais | 47 % | Tuba basse | 72 % |
| Hautbois | 44 % | Clarinette contrebasse en Sib | 71 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre suit peu la hauteur (classe A). Le 370 Hz tombe dans la plage que Backus donne pour
le tuba (200–400 Hz) et à un demi-ton de celle de Giesler (200–350 Hz). Le LPC et le cepstre
de mai 2026 le placent à 384 et 366 Hz. C'est **compatible** avec la littérature et avec deux
autres méthodes, mais celles-ci viennent de la même chaîne et ne comptent que pour une
famille de preuve. Le protocole ne peut rien dire de plus sans un second enregistrement.

C'est, avec le contrebasson, l'instrument pour lequel un corpus **ni VSL ni ZSamples**
apporterait le plus.

## Hypothèse d'orchestration

- **Pupitre des tubas.** 1 396 contre 1 479 Hz et 879 contre 987 Hz avec le tuba basse : ce
  sont des rapprochements entre formants observés, à confirmer.
- **Tuba contrebasse et trombone basse à 879 Hz.** Ils sont au même point de grille, mais
  seul le membre trombone est répliqué. C'est une hypothèse, pas une convergence établie.
- L'« unisson parfait à 226 Hz » avec le tuba basse et le contrebasson réunissait trois
  valeurs du même bin de FFT. Il est écarté. Les anciens CSV donnaient 226 Hz pour les deux
  tubas, valeur identique au bin près. Le risque de doublon, analogue à celui de `cor` et
  `horn`, reste à vérifier dans ces fichiers.

## Journal

- **2026-10-23** — Trois zones retenues dans SOL, aucune rejetée.
- **2026-10-25** — La paire SOL + VN est écartée (même bibliothèque VSL) : l'instrument n'a
  aucun second corpus.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : trois zones observées ; l'accord
  « très bon » avec Backus devient une compatibilité. Version antérieure : commit `14d82d7`.
