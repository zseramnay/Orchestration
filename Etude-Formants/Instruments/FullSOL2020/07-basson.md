---
id: basson
nom: Basson
nom_en: Bassoon
famille: bois
sous_famille: anches doubles
ordre: 7
source_echantillons: FullSOL2020/Winds/Bassoon/ordinario
provenance: IRCAM
technique: ordinario
n_echantillons: 126
tessiture_mesuree: A#1–D#5
f0_min_hz: 58.3
f0_max_hz: 622.3

# --- classement méthodologique ---
classe: A                      # A = résonance fixe · B = spectre suiveur
pertinence_formant: pertinente # pertinente · partielle · non pertinente
rho_hauteur: 0.40              # Spearman(pic enveloppe vraie, f0) — proche de 0 = formant fixe

# --- formants validés (méthode 8, attaque exclue) ---
formants:
  - { hz: 554, route: "1 corpus", statut: "observé",  residu_db: 7.49, etendue_residu: [523, 659],   verdict: retenu-cr, notes: 7 }
  - { hz: 1108, route: "route A", statut: "répliqué", residu_db: 4.65, etendue_residu: [987, 1396],  verdict: retenu-cr, notes: 18 }
  - { hz: 1974, route: "route A", statut: "probable", residu_db: 7.60, etendue_residu: [1759, 2216], verdict: retenu-cr, notes: 26 }
  - { hz: 3320, residu_db: 2.48, etendue_residu: [415, 5915],  verdict: fragile-cr, notes: 34 }

# --- descripteurs globaux ---
pente_db_octave: -14.7
pente_sd: 1.7
harmoniques_par_note: 57       # médiane
harmoniques_min_max: [17, 90]
balance_impair_pair_db: -3.3
enveloppe_vraie_hz: 538
enveloppe_vraie_sd: 87

version_mesure: 2026-10-23-wav-v1
---

# Basson

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 440–5583 Hz (44 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 45 % des positions à 6 dB et 82 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **554 Hz** (Do♯5) | **observé** | SOL seul | route B : q = 0,74 |
> | **1108 Hz** (Do♯6) | **répliqué** · pic localisé (Q = 4,0) | SOL + Xsamples + ZSamples | route A : q < 0,001 · route B : q = 0,99 |
> | **1974 Hz** (Si6) | **probable** · pic localisé (Q = 7,8) | SOL + ZSamples | route A : q < 0,001 · route B : q = 1,00 |
>
> Zones vues par d'autres corpus, absentes de SOL : 494 Hz (Si4) — Xsamples + ZSamples, **observé**.
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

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
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 494 Hz | observé | 2,9 % |
| 554 Hz | observé | 0,0 % |
| 1108 Hz | répliqué | 29,4 % |
| 1974 Hz | probable | 5,9 % |

> **Cet instrument est une anche double, et le LPC y échoue par construction** : il suppose une source filtrée par une cavité séparable, alors que l'anche et la perce sont couplées et que la résonance de l'anche fait partie de la source. Les six formants des anches doubles sont tous sous la médiane. **Ses formants ne peuvent pas revendiquer de corroboration LPC** : leur statut repose sur la seule réplication entre corpus.

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 10 % | 9 % | 9 % |
| grave | 17 % | 13 % | 11 % |
| bas médium | 5 % | 10 % | 9 % |
| haut médium | 4 % | 5 % | 0 % |
| aigu | 0 % | 0 % | 10 % |

**Effet doux → fort : +1 point.** Effet négligeable.

#### La carte vocalique corrobore-t-elle les formants ?

**Oui, et c'est le seul cas de l'étude.** Rapport mesure / témoin :

| Maximum | Mesure | Témoin | Rapport |
|---|---|---|---|
| F1 | 44,4 % | 7,8 % | **×5,7** |
| F2 | 23,1 % | 3,1 % | **×7,5** |

Les cellules concernées, formant par formant :

| Formant | Cellules < 1,0 dt | dont < 0,5 dt | Corpus |
|---|---|---|---|
| **494 Hz** | 16 | 8 | SOL · Xsamples · ZSamples |
| **554 Hz** | 13 | 8 | SOL · Xsamples · ZSamples |
| **1 108 Hz** | 11 | 6 | SOL · Xsamples · ZSamples |

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

20 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 31 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Clarinette contrebasse en Sib | 58 % | Trombone ténor | 51 % |
| Clarinette en Mib | 57 % | Cor anglais | 39 % |
| Tuba basse | 48 % | Flûte basse | 33 % |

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
