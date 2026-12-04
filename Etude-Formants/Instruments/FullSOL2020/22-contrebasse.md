---
id: contrebasse
nom: Contrebasse
nom_en: Contrabass
famille: cordes
sous_famille: cordes solistes
ordre: 22
source_echantillons: FullSOL2020/Strings/Contrabass/ordinario
provenance: IRCAM
technique: ordinario
n_echantillons: 309
tessiture_mesuree: E1–C5
f0_min_hz: 41.2
f0_max_hz: 523.3

classe: C
pertinence_formant: pertinente
rho_hauteur: 0.90

formants:
  - { hz: 466, route: "indéterminé", statut: "observé",  residu_db: 3.49, etendue_residu: [392, 587],   verdict: retenu-cr, notes: 9 }
  - { hz: 1396, route: "indéterminé", statut: "observé", residu_db: 6.16, etendue_residu: [1174, 1660], verdict: retenu-cr, notes: 29 }
  - { hz: 2635, route: "route A", statut: "observé", residu_db: 3.44, etendue_residu: [987, 4695],  verdict: retenu-cr, notes: 37 }
  - { hz: 3948, route: "1 corpus", statut: "observé", residu_db: 2.51, etendue_residu: [879, 5915],  verdict: retenu-cr, notes: 39 }

pente_db_octave: -12.8
pente_sd: 1.7
harmoniques_par_note: 83
harmoniques_min_max: [20, 90]
balance_impair_pair_db: -2.8
enveloppe_vraie_hz: 151
enveloppe_vraie_sd: 236

version_mesure: 2026-10-23-wav-v1
---

# Contrebasse

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 349–5583 Hz (48 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 11 % des positions à 6 dB et 78 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **466 Hz** (La♯4) | **observé** | SOL seul | route B : q = 0,92 |
> | **1396 Hz** (Fa6) | **observé** | SOL seul | route B : q = 0,92 |
> | **2635 Hz** (Mi7) | **observé** · pic localisé (Q = 15,3) | SOL + ZSamples | route A : q = 0,21 · route B : q = 0,92 |
> | **3948 Hz** (Si7) | **observé** | SOL seul | route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 309 échantillons (83 harmoniques par note en médiane). La
méthode explore **349–5 583 Hz** (48 demi-tons). Sa sensibilité y est très faible à amplitude
modérée : un renforcement de 1/3 d'octave n'est retenu que dans 11 % des positions à 6 dB, et
78 % à 12 dB (`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Q (enveloppe vraie) | Statut |
|---|---|---|---|---|---|
| 466 Hz | La♯4 | +3,5 dB | 9 | — | observé — ZSamples à un demi-ton ; carte vocalique à 493 Hz |
| 1 396 Hz | Fa6 | +6,2 dB | 29 | — | observé — VO à un demi-ton ; LPC et cepstre de mai 2026 à 1 364 et 1 389 Hz |
| 2 635 Hz | Mi7 | +3,4 dB | 37 | 15,3 (pic localisé) | observé — SOL + ZSamples au même point ; q = 0,21 |
| 3 948 Hz | Si7 | +2,5 dB | 39 | — | observé (SOL seul) |

Les quatre zones de SOL passent les deux tests de rejet. Le 1 396 Hz est la plus marquée (+6,7
à +7,5 dB sur trois groupes de rang). Le LPC note à note place 2 635 Hz au 90e centile de son
propre spectre et 3 948 Hz au 83e (`_APPARIEMENT-LPC.md`).

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −12,8 dB/octave (σ 1,7), la plus plate des cordes |
| Harmoniques par note | 83 [20–90] |
| Balance impair − pair | −2,8 dB |
| Enveloppe vraie (méthode 6) | 151 Hz, σ 236 Hz |
| ρ hauteur (SOL · ZSamples · VO) | 0,90 · 0,76 · 0,78 |

### Registres

`Data/registres.md` : grave C1–C2 · médium C2–C3 · aigu C3–C4 · suraigu C4 et au-dessus. Les
formants n'ont pas été mesurés par registre.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 2635 Hz | observé | 90,4 % |
| 3948 Hz | observé | 82,7 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 11 % | 11 % | 8 % |
| grave | 7 % | 16 % | 7 % |
| médium | 11 % | 7 % | 8 % |
| aigu | 16 % | 15 % | 10 % |
| suraigu | 12 % | 19 % | 4 % |

**Effet doux → fort : +3 points.** Effet négligeable.

#### La carte vocalique corrobore-t-elle les formants ?

**Non.** F1 0,0 % contre 0,0 % au témoin · F2 0,0 % contre 0,0 % au témoin — soit le hasard, ou moins. Les deux méthodes ne mesurent pas la même région du spectre : F1 se situe en médiane à 15,5 demi-tons du formant retenu le plus proche, parce que la méthode 8 ne mesure rien sous 3,2 à 5,7 fois f0_min.

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

20 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 27 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Hautbois | 56 % | Flûte basse | 48 % |
| Trombone basse | 53 % | Clarinette en Mib | 44 % |
| Trompette en Ut | 50 % | Tuba basse | 44 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

**Classe C** : ρ élevé et plusieurs régions de renforcement. La région la plus documentée est
**1 396 Hz** : retenue dans SOL avec le résidu le plus fort de l'instrument, retrouvée par VO
à un demi-ton, et visée par le LPC et le cepstre de mai 2026. Pour cette tessiture grave, le
cepstre d'ordre fixe était valide (4 % de pics sur un harmonique). Ces deux mesures viennent
cependant de la même chaîne et ne comptent que pour une famille. Le 25/10, cette valeur
figurait parmi les « trois résultats les plus solides de l'étude ». Au sens du protocole, elle
est observée : l'accord avec VO est à un demi-ton, pas au même point.

Le 2 635 Hz est la seule zone répliquée au même point de grille (SOL + ZSamples), avec un pic
localisé et une bonne corroboration LPC. Son accord à deux corpus ne dépasse pas le hasard
attendu à cinq corpus.

La résonance de caisse n'est pas mesurable par la méthode 12 pour cet instrument
(`_RESONANCE-DE-CAISSE.md`). Les corpus ne s'accordent pas, un tiers du registre grave est sous
le plancher du calcul (50 Hz), et les modes attendus (70–110 Hz) coïncident avec les
fondamentales. Abaisser le plancher serait le préalable.

L'ancien « F1 » de 172 Hz plaçait la contrebasse dans une ligne vocalique « 200–400 Hz »
qu'il ne respectait pas lui-même.

## Hypothèse d'orchestration

Les « convergences exactes » relevées le 23/10 rapprochaient des formants aujourd'hui tous
observés. Ce sont des hypothèses, à tester :

- 466 Hz avec le tuba basse (observé) : les deux fondations graves, cordes et cuivres ;
- 1 396 Hz avec le tuba contrebasse (observé, sans second corpus indépendant), et 1 479 Hz
  au tuba basse ;
- 3 948 Hz avec le violoncelle (observé).

Les convergences de l'ancienne étude avec le contrebasson, le trombone basse et la clarinette
basse comparaient des zones de fondamentale. Elles sont écartées.

## Journal

- **2026-10-23** — Quatre zones retenues dans SOL, aucune rejetée ; accord du cepstre de mai
  2026 avec 1 396 Hz.
- **2026-10-27** — 1 396 Hz passe en « indéterminé » à cinq corpus (VO à un demi-ton) ;
  résonance de caisse non mesurable par la méthode 12.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : toutes les zones observées ; les
  convergences exactes deviennent des hypothèses. Version antérieure : commit `14d82d7`.
