## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 45 échantillons. La tessiture (29 à 330 Hz) offre
90 harmoniques par note. La méthode explore **587–5 583 Hz** (39 demi-tons). Un renforcement
de 1/3 d'octave y est retenu dans 50 % des positions à 6 dB et 81 % à 12 dB
(`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Statut |
|---|---|---|---|---|
| 1 759 Hz | La6 | +2,7 dB | 11 | observé — SOL + VO au même point ; q = 0,21 |
| 1 108 Hz | Do♯6 | +3,0 dB | 10 | `fragile-cr` (résidu négatif aux rangs 8–15) |
| 4 432 Hz | Do♯8 | +2,3 dB | 12 | `fragile-cr` (−1,6 dB au-dessus du rang médian) |

Les résidus sont faibles et les étendues très larges (879–5 583 Hz pour deux candidats). La
méthode ne circonscrit pas ces pics.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −11,4 dB/octave (σ 4,8), la plus plate des bois |
| Harmoniques par note | 90 [33–90] |
| Balance impair − pair | **+5,1 dB**, la plus marquée de l'étude |
| Enveloppe vraie (méthode 6) | 172 Hz, σ 328 Hz |
| ρ hauteur (SOL · ZSamples · VO) | 0,51 · 0,13 · 0,56 |

### Registres

Non définis dans `Data/registres.md`. On peut les transposer depuis la clarinette basse.

<!-- DEBUT-TRAVAUX-27-10 -->
<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le formant de 1 759 Hz est vu par deux corpus au même point de grille, et le cepstre de mai
2026 donne 1 658 Hz (1 demi-ton). Cela reste en deçà du hasard attendu à cinq corpus : il est
« observé ». Son résidu de +2,7 dB est sous la marge de détection, ce qui suffit à expliquer
que d'autres corpus le manquent.

Les descripteurs, eux, sont nets. La **pente la plus plate des bois** et 90 harmoniques
mesurables par note décrivent un spectre dense et étalé. La **dominance impaire la plus forte
de l'étude** (+5,1 dB) prolonge la progression de la famille vers le grave. C'est compatible
avec une part croissante de la tessiture jouée au registre fondamental.

Le ρ varie fortement selon le corpus (de 0,13 à 0,56), ce qui fragilise le classement
intermédiaire B/A. Aucune source classique ne traite l'instrument.

## Hypothèse d'orchestration

- **Doublure de comblement.** Avec la dominance impaire la plus forte de l'étude, un basson
  ou un contrebasson doublant à l'octave supérieure **pourrait** remplir les partiels pairs
  manquants. Hypothèse à tester par la méthode 12 puis à l'écoute.
- Le 1 759 Hz coïncide avec la flûte contrebasse (observé) et le trombone basse (probable).
  Ce n'est pas un unisson établi.
- Les doublures annoncées autrefois avec le contrebasson et le tuba basse comparaient des
  zones de fondamentale. Elles sont à reprendre.

## Journal

- **2026-10-23** — 1 759 Hz retenu malgré 45 échantillons. Le découpage au rang médian a été
  adopté à cause de cet instrument (le découpage fixe le rendait « non mesurable »).
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : 1 759 Hz observé (accord SOL + VO
  non distinguable du hasard). Version antérieure : commit `14d82d7`.
