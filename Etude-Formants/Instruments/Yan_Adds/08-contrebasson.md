---
id: contrebasson
nom: Contrebasson
nom_en: Contrabassoon
famille: bois
sous_famille: anches doubles
ordre: 8
source_echantillons: Yan_Adds-Divers/Winds/Contrebasson/non-vibrato
provenance: VSL
technique: non-vibrato
technique_note: "aucun ordinario disponible dans la base"
n_echantillons: 110
tessiture_mesuree: A#0–A#2
f0_min_hz: 29.1
f0_max_hz: 233.1

classe: A
pertinence_formant: pertinente
rho_hauteur: 0.42

formants:
  - { hz: 329, route: "indéterminé", statut: "observé",  residu_db: 4.59, etendue_residu: [277, 370],   verdict: retenu-cr, notes: 8 }
  - { hz: 698, route: "indéterminé", statut: "observé",  residu_db: 5.87, etendue_residu: [587, 783],   verdict: retenu-cr, notes: 22 }
  - { hz: 1174, route: "indéterminé", statut: "observé", residu_db: 4.16, etendue_residu: [1046, 1479], verdict: retenu-cr, notes: 30 }

candidats_rejetes:
  - { hz: 4432, residu_db: 2.52, verdict: rejete, raison: "un seul groupe de rang alimenté (k>=16)" }

pente_db_octave: -14.0
pente_sd: 2.2
harmoniques_par_note: 90
harmoniques_min_max: [47, 90]
balance_impair_pair_db: -1.8
enveloppe_vraie_hz: 301
enveloppe_vraie_sd: 101

version_mesure: 2026-10-23-wav-v1
---

# Contrebasson

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **VSL / ConTimbre / perso (Yan_Adds)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 207–5583 Hz (57 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 38 % des positions à 6 dB et 88 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **329 Hz** (Mi4) | **observé** | SOL seul | route B : q = 1,00 |
> | **698 Hz** (Fa5) | **observé** | SOL seul | route B : q = 1,00 |
> | **1174 Hz** (Ré6) | **observé** | SOL seul | route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 110 échantillons `non-vibrato`. La base n'en contient
aucun `ordinario`. Avec un f0 de 29 à 233 Hz, chaque note offre jusqu'à 90 harmoniques dans
la plage analysée (minimum 47). La méthode explore **207–5 583 Hz** (57 demi-tons). Un
renforcement de 1/3 d'octave y est retenu dans 38 % des positions à 6 dB et 88 % à 12 dB
(`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Étendue du résidu | Statut |
|---|---|---|---|---|---|
| 329 Hz | Mi4 | +4,6 dB | 8 | 277–370 Hz | observé |
| 698 Hz | Fa5 | +5,9 dB | 22 | 587–783 Hz | observé |
| 1 174 Hz | Ré6 | +4,2 dB | 30 | 1 046–1 479 Hz | observé |

Les trois formants passent les deux tests de rejet dans SOL. Le 698 Hz est le plus marqué
des bois : plus de +8 dB sur trois groupes de rang consécutifs, et +12,9 dB aux rangs 4–7.

Réplication : **aucune**. VN donne exactement les mêmes valeurs, mais VN et la source SOL de
l'instrument (Yan_Adds) sont **les mêmes enregistrements VSL** (corrélation 1,00000). La paire
est écartée. ZSamples retient 783 et 1 863 Hz, Xsamples 739, 987 et 1 660 Hz. Seule la région
698–739 Hz est partagée par SOL et Xsamples, à un demi-ton, sans couple strict.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −14,0 dB/octave (σ 2,2) |
| Harmoniques par note | 90 [47–90] |
| Balance impair − pair | −1,8 dB |
| Enveloppe vraie (méthode 6) | 301 Hz, σ 101 Hz |
| ρ hauteur (SOL · ZSamples · Xsamples · VN) | 0,42 · 0,31 · 0,43 · 0,42 |

### Registres

Non définis dans `Data/registres.md`.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Dans la table des mélanges

17 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 17 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Trompette en Ut | 64 % | Cor en Fa | 71 % |
| Violon | 33 % | Tuba contrebasse | 70 % |
| Cor anglais | 33 % | Alto | 48 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

**Le comportement se réplique, les fréquences non.** Dans quatre corpus, ρ reste entre 0,31
et 0,43 : le spectre suit peu la hauteur, ce qui est compatible avec une résonance fixe
dominante (classe A). Mais aucune des trois valeurs de SOL n'est retrouvée par un corpus
indépendant. Deux lectures restent ouvertes, et le protocole ne permet pas de trancher :

1. des résonances fortes mais placées différemment d'un instrument à l'autre, ce que la
   variabilité des perces de contrebasson rendrait plausible ;
2. des pics stables dans chaque corpus mais mal localisés par la méthode, sur un spectre de
   90 harmoniques dont la sensibilité de détection reste moyenne.

Un enregistrement ni VSL ni ZSamples serait l'expérience la plus utile pour cet instrument.

Aucune source classique ne traite le contrebasson. Le LPC ne peut pas corroborer une anche
double.

## Hypothèse d'orchestration

- **Basson et contrebasson.** Le 1 174 Hz du contrebasson (observé) est à un demi-ton du
  1 108 Hz répliqué du basson. Ce rapprochement **suggère** une parenté de pupitre. C'est une
  hypothèse, pas une convergence établie.
- Les trois valeurs de SOL sont approximativement dans un rapport 1 : 2 : 3,5. Ce n'est
  qu'une remarque, sans valeur de preuve tant que les valeurs ne sont pas répliquées.
- L'« unisson formantique parfait » de l'ancienne étude entre le contrebasson et les deux
  tubas à 226 Hz réunissait trois valeurs tombées dans le même bin de FFT. Il est écarté.

## Journal

- **2026-10-23** — Trois formants retenus dans SOL (329, 698, 1 174 Hz).
- **2026-10-25** — L'accord parfait avec VN se révèle être un doublon VSL : paire écartée.
- **2026-10-26** — Comportement répliqué (ρ stable), fréquences non répliquées.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : trois formants observés ; la
  « parenté de famille la mieux établie » avec le basson devient une hypothèse. Version
  antérieure : commit `14d82d7`.
