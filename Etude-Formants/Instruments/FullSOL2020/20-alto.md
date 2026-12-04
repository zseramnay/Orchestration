---
id: alto
nom: Alto
nom_en: Viola
famille: cordes
sous_famille: cordes solistes
ordre: 20
source_echantillons: FullSOL2020/Strings/Viola/ordinario
provenance: IRCAM
technique: ordinario
n_echantillons: 309
tessiture_mesuree: C3–C7
f0_min_hz: 130.8
f0_max_hz: 2093.0

classe: C
pertinence_formant: pertinente
rho_hauteur: 0.87

formants:
  - { hz: 1318, route: "1 corpus", statut: "observé", residu_db: 1.80, etendue_residu: [1108, 5915], verdict: retenu-cr, notes: 8 }
  - { hz: 2091, route: "1 corpus", statut: "observé", residu_db: 3.62, etendue_residu: [1863, 5915], verdict: retenu-cr, notes: 15 }
  - { hz: 3517, route: "indéterminé", statut: "observé", residu_db: 5.81, etendue_residu: [2792, 5915], verdict: retenu-cr, notes: 24 }
  - { hz: 4974, route: "1 corpus", statut: "observé", residu_db: 4.14, etendue_residu: [1863, 5915], verdict: retenu-cr, notes: 30 }

pente_db_octave: -15.6
pente_sd: 1.8
harmoniques_par_note: 22
harmoniques_min_max: [5, 83]
balance_impair_pair_db: -3.6
enveloppe_vraie_hz: 538
enveloppe_vraie_sd: 970

version_mesure: 2026-10-23-wav-v1
---

# Alto

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 987–5583 Hz (30 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 0 % des positions à 6 dB et 100 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **1318 Hz** (Mi6) | **observé** | SOL seul | route B : q = 0,99 |
> | **2091 Hz** (Do7) | **observé** | SOL seul | route B : q = 0,99 |
> | **3517 Hz** (La7) | **observé** | SOL seul | route B : q = 1,00 |
> | **4974 Hz** (Ré♯8) | **observé** | SOL seul | route B : q = 1,00 |
>
> Zones vues par d'autres corpus, absentes de SOL : 3748 Hz (La♯7) — VO + ZSamples, **observé**.
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 309 échantillons. La méthode explore **987–5 583 Hz**
(30 demi-tons). Sa sensibilité y est très faible à amplitude modérée : aucun renforcement de
1/3 d'octave retenu à 6 dB, toutes les positions à 12 dB, sur deux positions testables
seulement (`_MARGE-DETECTION.md`). Sous 987 Hz, la méthode ne mesure rien. C'est là que se
trouve la résonance de caisse.

### Formants

| Zone | Note | Résidu | Notes distinctes | Statut |
|---|---|---|---|---|
| 1 318 Hz | Mi6 | +1,8 dB | 8 | observé (SOL seul ; carte vocalique à 1 317 Hz) |
| 2 091 Hz | Do7 | +3,6 dB | 15 | observé (SOL seul ; cepstre mai26 à 2 089 Hz) |
| 3 517 Hz | La7 | +5,8 dB | 24 | observé — ZSamples à un demi-ton, sans couple strict |
| 4 974 Hz | Ré♯8 | +4,1 dB | 30 | observé (SOL seul) |

Zone **absente de SOL**, retenue par VO et ZSamples au même point : **3 748 Hz** (La♯7,
observé ; q ≈ 0,3–0,4). Le LPC note à note la place au 15e centile de son propre spectre : pas
de corroboration.

Les quatre zones de SOL passent les deux tests de rejet. Leurs résidus sont stables d'un
groupe de rang à l'autre.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −15,6 dB/octave (σ 1,8) |
| Harmoniques par note | 22 [5–83] |
| Balance impair − pair | −3,6 dB |
| Enveloppe vraie (méthode 6) | 538 Hz, σ 970 Hz |
| ρ hauteur (SOL · ZSamples · VO · VN) | 0,87 · 0,86 · 0,74 · 0,85 |
| F1 de la carte vocalique au grave (méthode 12) | 374–395 Hz sur quatre corpus (0,9 demi-ton) |

### Registres

`Data/registres.md` : grave C3–G3 · médium G3–G4 · aigu G4–G5 · suraigu G5 et au-dessus. Les
formants n'ont pas été mesurés par registre.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 1318 Hz | observé | 75,0 % |
| 2091 Hz | observé | 75,0 % |
| 3748 Hz | observé | 15,0 % |
| 4974 Hz | observé | 25,0 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 12 % | 12 % | 7 % |
| grave | 12 % | 18 % | 11 % |
| médium | 14 % | 15 % | 8 % |
| aigu | 10 % | 5 % | 5 % |
| suraigu | 4 % | 10 % | 3 % |

**Effet doux → fort : +5 points.** Effet négligeable.

#### La carte vocalique corrobore-t-elle les formants ?

**Non.** F1 0,0 % contre 0,0 % au témoin · F2 4,9 % contre 15,1 % au témoin — soit le hasard, ou moins. Les deux méthodes ne mesurent pas la même région du spectre : F1 se situe en médiane à 15,5 demi-tons du formant retenu le plus proche, parce que la méthode 8 ne mesure rien sous 3,2 à 5,7 fois f0_min.

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

21 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 22 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Trombone basse | 46 % | Petite flûte | 55 % |
| Cor anglais | 40 % | Flûte | 54 % |
| Trompette en Ut | 35 % | Contrebasson | 48 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

L'alto est le membre du quatuor que la méthode 8 décrit le plus mal. Les quatre zones de SOL
ne sont retrouvées par aucun autre corpus au même point. La seule zone vue deux fois
(3 748 Hz) est absente de SOL et sans corroboration LPC.

Ce qui tient le mieux vient de la **méthode 12**. Au grave, sa F1 se place entre 374 et
395 Hz dans quatre corpus, à 0,9 demi-ton près, sans dépendre de la note (pente +0,01). C'est
**compatible** avec le mode de caisse B1+, que la littérature situe vers 350–450 Hz. La
méthode 8 ne peut pas le voir : son domaine commence à 987 Hz. Au médium, en revanche, la F1
de la carte suit la note (pentes de +0,79 à +1,11). Cette observation n'a pas été soumise à
un test contre le hasard équivalent à ceux du protocole (`_RESONANCE-DE-CAISSE.md`).

Aucune source classique consultée ne donne de valeur propre à l'alto. L'ancien « F1 » de
377 Hz était la hauteur médiane de la tessiture (rapport 0,91).

Piste méthodologique tirée des données de mai 2026 : le cepstre donnait σ = 1 191 Hz pour
l'alto soliste et 25 Hz pour l'ensemble d'altos. Les pupitres révéleraient-ils mieux la caisse
que les solistes ? C'est une hypothèse à tester.

## Hypothèse d'orchestration

- Les coïncidences annoncées le 23/10 (3 517 Hz avec la clarinette en Si♭, 2 091 Hz avec le
  trombone ténor) réunissent des formants **observés**. Ce sont des hypothèses, pas des
  correspondances établies.
- La convergence cor–alto « Δ = 11 Hz », supposée fonder la fusion cor–cordes, reposait sur
  une hauteur médiane côté alto. Elle est écartée. Si une affinité de timbre existe, la région
  de caisse vers 380 Hz (méthode 12) et le pic d'enveloppe vraie du cor (388 Hz) seraient à
  examiner ensemble. C'est une hypothèse.

## Journal

- **2026-10-23** — Quatre zones retenues dans SOL, aucune rejetée.
- **2026-10-26** — 3 748 Hz retrouvé par VO et ZSamples, absent de SOL.
- **2026-10-27** — Résonance de caisse vue par la méthode 12 au grave seulement (tâche C1,
  corrigée de moitié).
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : toutes les zones observées ; la
  description passe par la méthode 12 et la caisse. Version antérieure : commit `14d82d7`.
