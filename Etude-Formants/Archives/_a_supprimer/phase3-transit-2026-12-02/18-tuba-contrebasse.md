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
