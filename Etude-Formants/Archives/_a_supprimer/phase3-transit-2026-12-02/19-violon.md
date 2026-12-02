## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 284 échantillons. La médiane n'est que de 15 harmoniques
par note, la tessiture montant haut. La méthode explore **1 479–5 583 Hz** (23 demi-tons). Un
renforcement de 1/3 d'octave y est retenu dans 67 % des positions à 6 dB comme à 12 dB
(`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Statut |
|---|---|---|---|---|
| 2 348 Hz | Ré7 | +3,2 dB | 11 | observé — ZSamples et VN placent un couple à **2 216 Hz**, un demi-ton plus bas ; q = 0,13 (0,31 sous N2 ±12) |
| 4 432 Hz | Do♯8 | +7,3 dB | 21 | observé — VN à un demi-ton, sans couple strict |
| 5 583 Hz | Fa8 | +3,8 dB | 25 | `fragile-cr` (test de fenêtre ; flanc probable du précédent) |

Zone **absente de SOL**, retenue par VO et ZSamples au même point : **3 959 Hz** (observé).

Le 4 432 Hz a l'un des résidus les plus forts de l'étude : supérieur à +6 dB sur les quatre
groupes de rang, jusqu'à +10,2 dB. Le LPC note à note place 2 348 Hz au 71e centile de son
propre spectre et 3 959 Hz au 79e (`_APPARIEMENT-LPC.md`).

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −13,5 dB/octave (σ 2,5) |
| Harmoniques par note | 15 [4–56] |
| Balance impair − pair | −2,8 dB |
| Enveloppe vraie (méthode 6) | 2 003 Hz, σ 1 474 Hz, la plus dispersée de l'étude |
| ρ hauteur (SOL · ZSamples · VO · VN) | 0,78 · 0,90 · 0,74 · 0,90 |
| Coude spectral (`_COUPURE-BENADE.md`) | le plus stable de l'étude (pente 0,02 contre f0) |

### Registres

`Data/registres.md` : grave G3–C4 · médium C4–C5 · aigu C5–C6 · suraigu C6 et au-dessus. Les
formants n'ont pas été mesurés par registre. Au suraigu, la méthode 12 est instable (F1 avec
un IQR de 8,6 Bark dans ZSamples).

<!-- DEBUT-TRAVAUX-27-10 -->
<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

**Classe C** : ρ élevé dans les quatre corpus, et pourtant des régions de renforcement
retenues. Le violon a imposé cette classe. Une explication **compatible** avec les mesures :
la caisse porte de nombreuses résonances étroites (air, table, chevalet), dont aucune ne
domine assez pour qu'un détecteur de pic unique s'y fixe. Le pic le plus proéminent retombe
donc sur la fondamentale, alors que les résonances ressortent à l'agrégation. C'est une
interprétation, non une mesure de la caisse.

La région de **2,2–2,35 kHz** est la plus documentée de l'instrument :

- SOL la place à 2 348 Hz ; ZSamples et VN à 2 216 Hz, un demi-ton plus bas ;
- le LPC de mai 2026 (2 179 Hz) et le cepstre (2 326 Hz) tombent dans la même région, mais
  ils ne forment qu'une famille de preuve ;
- la littérature acoustique du violon décrit un **« bridge hill »** entre 2 et 3 kHz.

Cette région est **compatible** avec le bridge hill. Au sens du protocole, elle n'est pas
répliquée (l'accord est à un demi-ton) et son q de route A (0,13 à 0,31 selon le modèle nul) ne passe pas le seuil.
L'ancienne corroboration par la méthode 12 (F2 = 2 136 Hz à l'aigu fort) ne tient plus : la
carte refaite le 27/10 classe cette cellule hors de l'espace vocalique.

La leçon du 23/10 reste juste : le LPC de mai 2026 pointait la bonne région avec une forte
dispersion, et le Fp une région fausse avec une faible dispersion. La stabilité d'une mesure
ne garantit pas sa justesse.

## Hypothèse d'orchestration

- La région de 4,2–4,7 kHz rapproche le violon (4 432 Hz) du cor, du hautbois et du cor
  anglais (4 183 Hz) et de la trompette (4 695 Hz, probable ; preuve à 4 974 Hz). Annoncée
  comme « la convergence inter-familles la plus large », elle réunit surtout des formants
  observés. Elle **pourrait** être une propriété des instruments qui projettent, ou un effet
  de la chaîne de mesure dans la bande où elle est la plus sensible. Ce sont deux hypothèses
  à départager.
- La convergence violon–basson « Δ = 11 Hz » et les doublures fondées sur l'ancien F1 de
  506 Hz comparaient des médianes de tessiture. Elles sont écartées.

## Journal

- **2026-10-23** — Zones à 2 348 et 4 432 Hz ; création de la classe C ; rapprochement avec
  le bridge hill ; le LPC de mai 2026 avait été écarté à tort.
- **2026-10-24** — Corroboration par la méthode 12 (2 136 Hz), retirée depuis : cellule hors
  espace après la tâche C3 (27/10).
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : toutes les zones observées. Le
  bridge hill est « compatible », non établi. Version antérieure : commit `14d82d7`.
