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
