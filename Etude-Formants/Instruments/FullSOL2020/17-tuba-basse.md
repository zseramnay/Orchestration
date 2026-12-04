---
id: tuba-basse
nom: Tuba basse
nom_en: Bass tuba
famille: cuivres
sous_famille: cuivres principaux
ordre: 17
source_echantillons: FullSOL2020/Brass/Bass_Tuba/ordinario
provenance: IRCAM
technique: ordinario
n_echantillons: 108
tessiture_mesuree: F#1–F4
f0_min_hz: 46.2
f0_max_hz: 349.2

classe: A
pertinence_formant: pertinente
rho_hauteur: 0.44

formants:
  - { hz: 466, route: "indéterminé", statut: "observé",  residu_db: 4.03, etendue_residu: [329, 3517], verdict: retenu-cr, notes: 8 }
  - { hz: 659, route: "route A", statut: "observé",  residu_db: 5.79, etendue_residu: [415, 1863], verdict: retenu-cr, notes: 11 }
  - { hz: 987, route: "1 corpus", statut: "observé",  residu_db: 3.69, etendue_residu: [329, 3726], verdict: retenu-cr, notes: 18 }
  - { hz: 1479, route: "1 corpus", statut: "observé", residu_db: 4.30, etendue_residu: [329, 3320], verdict: retenu-cr, notes: 25 }

pente_db_octave: -17.1
pente_sd: 2.6
harmoniques_par_note: 85
harmoniques_min_max: [31, 90]
balance_impair_pair_db: -4.7
enveloppe_vraie_hz: 280
enveloppe_vraie_sd: 110

version_mesure: 2026-10-23-wav-v1
---

# Tuba basse

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 349–5583 Hz (48 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 27 % des positions à 6 dB et 64 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **466 Hz** (La♯4) | **observé** | SOL seul | route B : q = 1,00 |
> | **659 Hz** (Mi5) | **observé** | VN + ZSamples | route A : q = 0,33 · route B : q = 0,92 |
> | **987 Hz** (Si5) | **observé** | SOL seul | route B : q = 1,00 |
> | **1479 Hz** (Fa♯6) | **observé** | SOL seul | route B : q = 1,00 |
>
> Zones vues par d'autres corpus, absentes de SOL : 498 Hz (Si4) — VO + ZSamples, **observé** · 1244 Hz (Ré♯6) — VN + ZSamples, **observé**.
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 108 échantillons, avec 85 harmoniques par note en
médiane. La méthode explore **349–5 583 Hz** (48 demi-tons). Un renforcement de 1/3 d'octave
y est retenu dans 27 % des positions à 6 dB et 64 % à 12 dB, sans atteindre 80 %
(`_MARGE-DETECTION.md`). La région où la littérature place le formant du tuba (200–400 Hz)
est presque entièrement **sous** le domaine exploré.

### Formants

| Zone | Note | Résidu | Notes distinctes | Statut |
|---|---|---|---|---|
| 466 Hz | La♯4 | +4,0 dB | 8 | observé — ZSamples à un demi-ton, sans couple strict |
| 659 Hz | Mi5 | +5,8 dB | 11 | observé — ZSamples et VN placent un couple à **698 Hz**, un demi-ton plus haut ; q = 0,30 |
| 987 Hz | Si5 | +3,7 dB | 18 | observé (SOL seul) |
| 1 479 Hz | Fa♯6 | +4,3 dB | 25 | observé (SOL seul) |

Zones **absentes de SOL**, retenues par deux autres corpus au même point : **498 Hz** (VO +
ZSamples) et **1 244 Hz** (VN + ZSamples), toutes deux observées.

Le 659 Hz a les résidus les plus forts des cuivres dans SOL : +5,8 à +6,5 dB sur trois groupes
de rang.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −17,1 dB/octave (σ 2,6) |
| Harmoniques par note | 85 [31–90] |
| Balance impair − pair | −4,7 dB, la plus négative des cuivres |
| Enveloppe vraie (méthode 6) | 280 Hz, σ 110 Hz |
| ρ hauteur (SOL · ZSamples · VO · VN) | 0,44 · 0,59 · 0,68 · 0,61 |

### Registres

`Data/registres.md`, entrée commune « tubas » : extrême grave sous F1 · grave F1–F2 · médium
F2–F3 · aigu F3–D4 · suraigu au-dessus de D#4. Les formants n'ont pas été mesurés par
registre ni par nuance.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 498 Hz | observé | 12,9 % |
| 659 Hz | observé | 87,1 % |
| 987 Hz | observé | 87,1 % |
| 1244 Hz | observé | 74,2 % |
| 1479 Hz | observé | 71,0 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 51 % | 47 % | 60 % |
| grave | 39 % | 34 % | 68 % |
| médium | 78 % | 82 % | 79 % |
| aigu | — | 54 % | 18 % |

**Effet doux → fort : -9 points.** Elle se dégrade en jeu fort — comportement inverse de celui des trombones et de la trompette.

#### La couleur dépend de la nuance, et ne se lit que jusqu'au médium

F1 du motif d'excitation, notes **pédale + grave + médium** réunies : au-dessus du médium la mesure donne la fondamentale et non une couleur (F1/f0 = 1,0, pente contre f0 de 1,03 au suraigu). Voir `../_REGISTRES-PEDALE.md`.

| Corpus | doux | moyen | fort | doux → fort |
|---|---|---|---|---|
| SOL | 150 Hz | 245 Hz | 364 Hz | **+15,4 dt** |
| ZSamples | 250 Hz | — | 325 Hz | **+4,5 dt** |
| VO | 147 Hz | 175 Hz | 261 Hz | **+9,9 dt** |
| VN | 231 Hz | 297 Hz | 349 Hz | **+7,1 dt** |

**Ce qui réplique, à nuance égale** — paires de corpus de provenances distinctes accordées à moins d'un demi-ton :

- **doux** : SOL 149 Hz / VO 147 Hz — **0,3 demi-ton**, pentes contre f0 -0,20 et -0,25

#### La carte vocalique corrobore-t-elle les formants ?

**Non.** F1 0,0 % contre 3,2 % au témoin — soit le hasard, ou moins. Les deux méthodes ne mesurent pas la même région du spectre : F1 se situe en médiane à 15,5 demi-tons du formant retenu le plus proche, parce que la méthode 8 ne mesure rien sous 3,2 à 5,7 fois f0_min.

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

20 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 24 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Trompette en Ut | 89 % | Flûte contrebasse | 79 % |
| Hautbois | 67 % | Tuba contrebasse | 72 % |
| Trombone basse | 49 % | Clarinette en Mib | 67 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre suit modérément la hauteur (ρ de 0,44 à 0,68). Les mesures dessinent plusieurs
régions de renforcement entre 450 et 1 500 Hz, retrouvées en partie par d'autres corpus, mais
à un demi-ton près plutôt qu'au même point. Aucune n'atteint le statut « probable ». Une
série de régions répliquées à un demi-ton près est un résultat cohérent avec la
quantification au demi-ton de la grille. Le protocole ne peut pas le distinguer du hasard.

La littérature (Backus 200–400 Hz, Giesler 200–350 Hz, Meyer 210–250 Hz) est **compatible**
avec le pic d'enveloppe vraie (280 Hz). C'est une mesure note par note, pas un formant
validé, et la méthode 8 ne regarde pas sous 349 Hz.

La balance impair − pair (−4,7 dB) et la pente régulière décrivent un spectre dont l'énergie
se concentre dans les premiers partiels, avec une préférence pour les pairs.

## Hypothèse d'orchestration

- **Tuba basse et clarinette basse vers 1 244 Hz.** La zone de 1 244 Hz (VN + ZSamples) du
  tuba coïncide avec le 1 244 Hz probable de la clarinette basse. C'était l'« unisson dont
  les deux membres sont corroborés ». Au sens du protocole, le membre tuba n'est pas
  distinguable du hasard : c'est une **hypothèse à tester**.
- **Tuba et contrebasson.** Le 659–698 Hz du tuba et le 698 Hz du contrebasson (tous deux
  observés) **suggèrent** une affinité de cuivre grave et de bois grave. Ce n'est pas établi.
- **Pupitre des tubas.** 1 479 contre 1 396 Hz, 987 contre 879 Hz : ce sont des rapprochements
  entre formants observés, chacun dans un seul corpus réellement indépendant.
- L'« unisson parfait à 226 Hz » de l'ancienne étude avec le tuba contrebasse et le
  contrebasson réunissait trois valeurs du même bin de FFT. Il est écarté.

## Journal

- **2026-10-23** — Quatre zones retenues dans SOL, aucune rejetée ; « unisson à 226 Hz »
  écarté.
- **2026-10-26** — Zones à 498 et 1 244 Hz retrouvées par d'autres corpus, absentes de SOL.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : toutes les zones observées. La
  « confirmation » des sources par l'enveloppe vraie devient une compatibilité. Version
  antérieure : commit `14d82d7`.
