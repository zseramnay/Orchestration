---
id: cor-anglais
nom: Cor anglais
nom_en: English horn
famille: bois
sous_famille: anches doubles
ordre: 6
source_echantillons: Yan_Adds-Divers/Winds/EnglishHorn/ordinario
provenance: VSL
technique: ordinario
n_echantillons: 128
tessiture_mesuree: E3–B5
f0_min_hz: 164.8
f0_max_hz: 987.8

classe: A
pertinence_formant: pertinente
rho_hauteur: 0.22

formants:
  - { hz: 2216, route: "indéterminé", statut: "observé", residu_db: 4.36, etendue_residu: [1863, 2635], verdict: retenu-cr, notes: 11 }
  - { hz: 4183, route: "1 corpus", statut: "observé", residu_db: 3.54, etendue_residu: [3517, 5915], verdict: retenu-cr, notes: 20 }

question_ouverte: "zone 1100-1200 Hz : +10 dB sur la moitié grave et les dynamiques douces, absente de l'agrégation globale"

pente_db_octave: -16.5
pente_sd: 2.5
harmoniques_par_note: 27
harmoniques_min_max: [11, 66]
balance_impair_pair_db: -4.3
enveloppe_vraie_hz: 1066
enveloppe_vraie_sd: 242

version_mesure: 2026-10-23-wav-v1
---

# Cor anglais

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **VSL / ConTimbre / perso (Yan_Adds)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 1244–5583 Hz (26 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 0 % des positions à 6 dB et 17 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **2216 Hz** (Do♯7) | **observé** | SOL seul | route B : q = 0,92 |
> | **4183 Hz** (Do8) | **observé** | SOL seul | route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 128 échantillons. La méthode explore **1 244–5 583 Hz**
dans SOL (26 demi-tons). Sa sensibilité y est la plus faible de l'étude : aucun renforcement
de 1/3 d'octave n'est retenu à 6 dB, et 17 % des positions seulement à 12 dB
(`_MARGE-DETECTION.md`). Une absence de formant dans un corpus ne dit donc presque rien pour
cet instrument.

### Formants

| Zone | Note | Résidu | Notes distinctes | Étendue du résidu | Statut |
|---|---|---|---|---|---|
| 2 216 Hz | Do♯7 | +4,4 dB | 11 | 1 863–2 635 Hz | observé |
| 4 183 Hz | Do8 | +3,5 dB | 20 | 3 517–5 915 Hz | observé |

Les deux passent les deux tests de rejet dans SOL. Le formant de 2 216 Hz est le mieux
circonscrit : son résidu ne s'étend que sur un peu plus d'une demi-octave.

Réplication : VN retient 2 091 Hz, à un demi-ton de 2 216. Mais VN et la source SOL de cet
instrument (Yan_Adds) sont **les mêmes enregistrements VSL**, et la paire ne compte pas.
Xsamples retient 1 863 Hz, à trois demi-tons ; ZSamples rien. Les deux formants restent donc
« observés ».

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −16,5 dB/octave (σ 2,5) |
| Harmoniques par note | 27 [11–66] |
| Balance impair − pair | −4,3 dB |
| Enveloppe vraie (méthode 6) | 1 066 Hz, σ 242 Hz |
| ρ hauteur (SOL · ZSamples · Xsamples · VN) | 0,22 · 0,45 · 0,57 · 0,28 |

### Registres

Non définis dans `Data/registres.md`.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 4183 Hz | observé | 25,0 % |

> **Cet instrument est une anche double, et le LPC y échoue par construction** : il suppose une source filtrée par une cavité séparable, alors que l'anche et la perce sont couplées et que la résonance de l'anche fait partie de la source. Les six formants des anches doubles sont tous sous la médiane. **Ses formants ne peuvent pas revendiquer de corroboration LPC** : leur statut repose sur la seule réplication entre corpus.

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 5 % | 2 % | 5 % |
| grave | 5 % | 5 % | 6 % |
| médium | 5 % | 0 % | 6 % |
| aigu | 7 % | — | — |

**Effet doux → fort : +0 point.** Effet négligeable.

#### La carte vocalique corrobore-t-elle les formants ?

**Non.** F1 0,0 % contre 0,0 % au témoin · F2 0,0 % contre 0,0 % au témoin — soit le hasard, ou moins. Les deux méthodes ne mesurent pas la même région du spectre : F1 se situe en médiane à 15,5 demi-tons du formant retenu le plus proche, parce que la méthode 8 ne mesure rien sous 3,2 à 5,7 fois f0_min.

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

21 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 28 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Clarinette contrebasse en Sib | 53 % | Flûte basse | 47 % |
| Tuba contrebasse | 47 % | Trompette en Ut | 47 % |
| Alto | 40 % | Cor en Fa | 40 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre ne suit que peu la hauteur (ρ de 0,22 à 0,57). C'est compatible avec une
résonance fixe dominante (classe A). L'enveloppe vraie note par note est l'une des plus
stables des bois : 1 066 Hz, σ = 242 Hz. Les méthodes 6 et 8 convergent ici vers l'idée d'une
région médiane, mais à des niveaux de preuve différents :

- la méthode 6 situe le pic d'enveloppe vers 1 066 Hz sur la tessiture entière ;
- la méthode 8 ne retient rien dans cette zone globalement. En sous-ensembles (moitié grave,
  nuances douces, nuances fortes), elle y fait apparaître 1 108–1 174 Hz à +10 dB. C'est une
  analyse exploratoire du 23/10, non soumise aux tests de réplication.

Cette région est **compatible** avec Backus (~930 Hz, à 2 à 4 demi-tons) et avec le Fp de
l'ancien pipeline (1 135 Hz). Elle ne l'est pas avec Meyer (~600 Hz). Rien ne la rend
« répliquée » ou « probable » au sens du protocole. Elle reste la piste prioritaire pour
l'instrument, avec une mesure par registre.

Le LPC ne peut pas corroborer les formants d'une anche double (`_APPARIEMENT-LPC.md`) : la
seule concordance de route B (LPC mai26 à 2 312 Hz) ne compte pas.

## Hypothèse d'orchestration

- La parenté « 4 183 Hz commun au cor anglais et au hautbois » rapproche deux formants
  observés chacun dans SOL seul. Elle **pourrait** contribuer à la fusion des anches doubles
  entre elles. C'est une hypothèse, à tester.
- Les convergences de l'ancienne étude avec la clarinette en Si♭ (« Δ = 11 Hz ») et le
  basson (« Δ = 43 Hz ») comparaient des médianes de tessiture. Elles sont écartées. Les
  formants mesurés ne coïncident pas.

## Journal

- **2026-10-23** — Deux formants retenus dans SOL (2 216 et 4 183 Hz). Zone 1 100–1 200 Hz à
  +10 dB en sous-ensembles, absente du global.
- **2026-10-25** — Paire SOL + VN écartée : même bibliothèque VSL (`_CORPUS-CROISES.md`).
- **2026-12-02** — Marge mesurée : sensibilité la plus faible de l'étude. Fiche réécrite selon
  `PROTOCOLE.md` v1.2. Version antérieure : commit `14d82d7`.
