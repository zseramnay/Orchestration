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
