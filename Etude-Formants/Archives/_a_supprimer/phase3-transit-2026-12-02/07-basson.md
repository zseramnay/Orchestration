## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 126 échantillons `ordinario`. Avec une médiane de
57 harmoniques par note (17 à 90), chaque note échantillonne densément la réponse de
l'instrument, et l'agrégation l'éclaire par 126 fondamentales différentes. La méthode
explore **440–5 583 Hz** (44 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans
45 % des positions à 6 dB et 82 % à 12 dB (`_MARGE-DETECTION.md`) : un formant réel de taille
moyenne peut échapper à un corpus.

### Formants

| Zone | Note | Résidu | Notes distinctes | Q (enveloppe vraie) | Statut |
|---|---|---|---|---|---|
| 554 Hz | Do♯5 | +7,5 dB | 7 | — | observé |
| **1 108 Hz** | Do♯6 | +4,7 dB | 18 | 4,0 (pic localisé) | **répliqué** — SOL + Xsamples + ZSamples |
| **1 974 Hz** | Si6 | +7,6 dB | 26 | 7,8 (pic localisé) | **probable** — SOL + ZSamples (Xsamples à 1 863 Hz) |
| 3 320 Hz | Sol♯7 | +2,5 dB | 34 | — | `fragile-cr` (test de fenêtre échoué) |

S'y ajoute une zone **absente de SOL** : **494 Hz**, retenue par Xsamples et ZSamples au même
point de grille (observé).

Le formant de 1 108 Hz est l'un des **trois formants répliqués de l'étude**. Il passe les
deux tests de rejet. Son résidu devient toutefois négatif aux rangs ≥ 16, c'est-à-dire dans
les notes les plus graves : la résonance y semble moins marquée.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −14,7 dB/octave (σ 1,7), la plus régulière des bois |
| Harmoniques par note | 57 [17–90] |
| Balance impair − pair | −3,3 dB |
| Enveloppe vraie (méthode 6) | 538 Hz, σ 87 Hz |
| ρ hauteur (SOL · ZSamples · Xsamples) | 0,40 · 0,58 · 0,65 |

### Registres

`Data/registres.md` : grave A#1–A2 · bas médium A#2–A3 · haut médium A#3–A4 · aigu à partir
de A#4. Les formants n'ont pas été mesurés registre par registre.

<!-- DEBUT-TRAVAUX-27-10 -->
<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre du basson suit peu la hauteur (ρ de 0,40 à 0,65). C'est compatible avec des
résonances fixes (classe A). La région grave est la plus intéressante, et aussi la plus
délicate :

- **Vers 500–550 Hz**, trois corpus voient un maximum, mais pas au même point : 554 Hz dans
  SOL, 494 Hz dans Xsamples et ZSamples, à deux demi-tons. L'enveloppe vraie note par note
  (538 Hz, σ 87 Hz), le cepstre de mai 2026 (538 Hz) et la carte vocalique (554 Hz) vont dans
  le même sens. Au sens du protocole, aucune de ces deux valeurs n'est répliquée, et la
  corroboration de route B n'atteint pas le seuil (q = 0,74). La littérature (Backus
  440–500 Hz, Giesler et Meyer ~500 Hz) est à moins d'un demi-ton de 494 Hz et à près de
  deux demi-tons de 554 Hz. Lecture prudente : une **région de renforcement vers 500 Hz
  est compatible** avec les mesures et avec la littérature, mais sa position n'est pas fixée
  à mieux que deux demi-tons.
- **1 108 Hz** est répliqué. Meyer annonce ~1 000 Hz, soit 1,8 demi-ton plus bas : c'est
  compatible si l'on admet que « ~1 000 Hz » désigne une région, ce qui n'est pas une
  concordance au sens du protocole.
- **1 974 Hz** est probable. Aucune source consultée ne le mentionne.

Le LPC ne peut pas corroborer les formants d'une anche double (`_APPARIEMENT-LPC.md`).

## Hypothèse d'orchestration

- **Flûte deux octaves au-dessus du basson.** Pour un basson entre Ré3 et Do♯4, la
  fondamentale de la flûte (587–1 109 Hz) se place entre la région de 500–550 Hz et le
  formant répliqué de 1 108 Hz, sur l'harmonique 4 du basson. Au-dessus de Do♯4 au basson,
  elle dépasse 1 108 Hz. Hypothèse à tester par la méthode 12, puis à l'écoute.
- **Basson et contrebasson.** Le 1 108 Hz du basson (répliqué) et le 1 174 Hz du
  contrebasson (observé) sont à un demi-ton. Le rapprochement **suggère** une parenté de
  pupitre, mais l'un des deux membres n'est pas distinguable du hasard : c'est une
  hypothèse, pas un unisson formantique.
- Le formant probable de 1 974 Hz, le plus fort de l'instrument, **pourrait** contribuer à
  la projection du basson. Rien ne l'a encore testé.

## Journal

- **2026-10-23** — Reprise complète : abandon des `specenv` et du Fp, méthode 8 sur spectres
  recalculés depuis les WAV, attaque exclue (accord à 1–2 douzièmes d'octave avec la mesure
  attaque incluse). Redressement linéaire abandonné : il fabrique une bosse médiane.
- **2026-10-25** — 1 108 Hz retrouvé dans Xsamples et ZSamples au même point de grille.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : 1 108 Hz **répliqué**, 1 974 Hz
  **probable**, 554 Hz observé. Tolérances avec la littérature rendues explicites. Version
  antérieure : commit `14d82d7`.
