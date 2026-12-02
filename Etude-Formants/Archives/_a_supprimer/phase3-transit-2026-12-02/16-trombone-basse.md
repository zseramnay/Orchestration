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
