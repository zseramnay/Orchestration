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
