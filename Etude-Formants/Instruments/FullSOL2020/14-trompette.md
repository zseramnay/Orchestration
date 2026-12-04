---
id: trompette
nom: Trompette en Ut
nom_en: Trumpet in C
famille: cuivres
sous_famille: cuivres principaux
ordre: 14
source_echantillons: FullSOL2020/Brass/Trumpet_C/ordinario
provenance: IRCAM
technique: ordinario
n_echantillons: 96
tessiture_mesuree: F#3–D6
f0_min_hz: 185.0
f0_max_hz: 1174.7

classe: A/B
pertinence_formant: partielle
rho_hauteur: 0.62

formants:
  - { hz: 2792, route: "route A", statut: "observé", residu_db: 2.96, etendue_residu: [1318, 5915], verdict: retenu-cr,  notes: 14 }
  - { hz: 4695, route: "route A", statut: "probable", residu_db: 4.17, etendue_residu: [1318, 5915], verdict: retenu-cr,  notes: 22 }
  - { hz: 2091, residu_db: 2.77, etendue_residu: [1318, 5915], verdict: fragile-cr, notes: 9 }

candidats_rejetes:
  - { hz: 1479, residu_db: 2.51, verdict: fragile-cr, ic_bas: [1.4, 1.3],
      raison: "echec de robustesse ; reclasse fragile le 23/10",
      commentaire: "zone de Giesler 1200-1500 Hz" }

pente_db_octave: -16.8
pente_sd: 5.0
harmoniques_par_note: 23
harmoniques_min_max: [9, 59]
balance_impair_pair_db: -3.1
enveloppe_vraie_hz: 1034
enveloppe_vraie_sd: 498

version_mesure: 2026-10-23-wav-v1
---

# Trompette en Ut

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 1396–5583 Hz (24 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 80 % des positions à 6 dB et 80 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **2792 Hz** (Fa7) | **observé** · **zone de renforcement** (Q = 1,0, pas de pic localisé) | SOL + VN | route A : q = 0,21 · route B : q = 1,00 |
> | **4695 Hz** (Ré8) | **probable** | VN + Xsamples | route A : q = 0,07 · route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 96 échantillons, avec une médiane de 23 harmoniques par
note, la plus faible des cuivres. La méthode explore **1 396–5 583 Hz** (24 demi-tons). Un
renforcement de 1/3 d'octave y est retenu dans 80 % des positions dès 6 dB, soit une marge de
6 dB, la meilleure des cuivres (`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Statut |
|---|---|---|---|---|
| **4 695 Hz** | Ré8 | +4,2 dB | 22 | **probable** — Xsamples et VN placent un couple à **4 974 Hz**, un demi-ton plus haut ; c'est cette valeur qui porte la preuve |
| 2 792 Hz | Fa7 | +3,0 dB | 14 | observé — SOL + VN au même point ; **zone de renforcement** (Q = 1,0, pas de pic localisé) |
| 2 091 Hz | Do7 | +2,8 dB | 9 | `fragile-cr` |
| 1 479 Hz | Fa♯6 | +2,1 / +1,7 dB | — | `fragile-cr` : test de rang passé, test de fenêtre échoué |

Toutes les étendues de résidu sont très larges : les candidats décrivent des régions plutôt
que des pics.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −16,8 dB/octave (σ 5,0, la plus dispersée des cuivres) |
| Harmoniques par note | 23 [9–59] |
| Balance impair − pair | −3,1 dB |
| Enveloppe vraie (méthode 6) | 1 034 Hz, σ 498 Hz ; aucun pic sur un harmonique |
| ρ hauteur (SOL · ZSamples · Xsamples · VN) | 0,62 · 0,54 · 0,51 · 0,56 |

### Registres

`Data/registres.md` : grave F#3–C3 (coquille probable de la source : lire F#3–C4) · médium
C3–G4 · aigu G4–C5 · suraigu au-dessus. Les formants n'ont pas été mesurés par registre ni
par nuance.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 2792 Hz | observé | 23,1 % |
| 4695 Hz | probable | 0,0 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 37 % | 11 % | 6 % |
| grave | 58 % | 40 % | 6 % |
| médium | 35 % | 0 % | 7 % |
| aigu | 0 % | 0 % | 5 % |

**Effet doux → fort : +31 points.** La localisation s'améliore en jeu fort.

#### La couleur dépend de la nuance, et ne se lit que jusqu'au médium

F1 du motif d'excitation, notes **pédale + grave + médium** réunies : au-dessus du médium la mesure donne la fondamentale et non une couleur (F1/f0 = 1,0, pente contre f0 de 1,03 au suraigu). Voir `../_REGISTRES-PEDALE.md`.

| Corpus | doux | moyen | fort | doux → fort |
|---|---|---|---|---|
| SOL | 654 Hz | 862 Hz | 950 Hz | **+6,5 dt** |
| Xsamples | 594 Hz | 653 Hz | 794 Hz | **+5,0 dt** |
| VN | 658 Hz | 814 Hz | 989 Hz | **+7,0 dt** |

**Ce qui réplique, à nuance égale** — paires de corpus de provenances distinctes accordées à moins d'un demi-ton :

- **doux** : SOL 653 Hz / VN 658 Hz — **0,12 demi-ton**, pentes contre f0 -0,19 et -0,18

#### Dans la table des mélanges

21 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 36 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Tuba basse | 89 % | Cor anglais | 47 % |
| Tuba contrebasse | 67 % | Hautbois | 45 % |
| Clarinette contrebasse en Sib | 67 % | Petite flûte | 43 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre de la trompette dépend fortement de la nuance. Les travaux antérieurs faisaient
varier le « F1 » de 523 Hz en *pp* à 1 134 Hz en *ff*, et la dispersion de pente
(σ = 5,0 dB/octave) va dans le même sens. Une résonance dont la position ou le poids varient
avec la nuance donne une bande agrégée étalée. C'est **compatible** avec les étendues larges,
avec le Q ≈ 1 du 2 792 Hz et avec l'échec au test de fenêtre de 1 479 et 2 091 Hz. L'analyse
par nuance est le test décisif pour cet instrument.

Face à la littérature :

- Meyer (~1 000 Hz) correspond au pic d'enveloppe vraie (1 034 Hz), mesure note par note,
  pas formant validé ;
- la région 1 200–1 500 Hz de Giesler correspond au candidat fragile de 1 479 Hz ;
- le second formant de Backus (~2 000 Hz) correspond au candidat fragile de 2 091 Hz.

Ces correspondances sont **compatibles**, aucune n'est établie. La région aiguë
(4 695–4 974 Hz, probable) n'est mentionnée par aucune des sources consultées.

## Hypothèse d'orchestration

- La région de 4,7–5 kHz se situe dans la bande de plus grande sensibilité de l'oreille. Elle
  **pourrait** contribuer à la projection de la trompette. C'est une hypothèse à tester.
- Le rapprochement de cette région avec les 4 183 Hz du cor, du hautbois et du cor anglais
  (tous observés) est de 2 à 3 demi-tons : c'est une région voisine, pas un point commun.
- La convergence trompette–hautbois « Δ = 43 Hz » et le « super-cluster à 323 Hz » de
  l'ancienne étude comparaient des médianes de tessiture. Ils sont écartés.

## Journal

- **2026-10-23** — Zones à 2 792 et 4 695 Hz, larges ; 1 479 Hz en `fragile-cr` avec le
  critère assoupli. Aucun pic d'enveloppe vraie sur un harmonique (méthode 6).
- **2026-10-27** — 2 792 Hz : Q = 1,0 sur l'enveloppe vraie, pas de pic localisé.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : 4 695 Hz **probable** (preuve
  portée par le couple de 4 974 Hz), 2 792 Hz observé, zone de renforcement. Version
  antérieure : commit `14d82d7`.
