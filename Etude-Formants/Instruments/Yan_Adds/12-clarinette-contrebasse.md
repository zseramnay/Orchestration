---
id: clarinette-contrebasse
nom: Clarinette contrebasse en Sib
nom_en: Contrabass clarinet
famille: bois
sous_famille: clarinettes
ordre: 12
source_echantillons: Yan_Adds-Divers/Winds/Contrabass-Clarinet-Bb/ordinario
provenance: VSL
technique: ordinario
n_echantillons: 45
tessiture_mesuree: A#0–E3
f0_min_hz: 29.1
f0_max_hz: 329.6

classe: B/A
pertinence_formant: partielle
rho_hauteur: 0.51

formants:
  - { hz: 1759, route: "route A", statut: "observé", residu_db: 2.71, etendue_residu: [879, 5583], verdict: retenu-cr, notes: 11,
      ic_bas: [3.0, 0.6], commentaire: "confirme par critere assoupli 23/10 (45 echantillons)" }
  - { hz: 1108, residu_db: 2.95, etendue_residu: [879, 5583], verdict: fragile-cr, notes: 10 }
  - { hz: 4432, residu_db: 2.28, etendue_residu: [783, 5915], verdict: fragile-cr, notes: 12 }

candidats_rejetes:
  - { hz: 2635, residu_db: 1.49, verdict: rejete, raison: "deux groupes de rang seulement, faiblement positifs, échec de robustesse" }

pente_db_octave: -11.4
pente_sd: 4.8
harmoniques_par_note: 90
harmoniques_min_max: [33, 90]
balance_impair_pair_db: 5.1
enveloppe_vraie_hz: 172
enveloppe_vraie_sd: 328

corpus_suffisant: false
version_mesure: 2026-10-23-wav-v1
---

# Clarinette contrebasse en Sib

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **VSL / ConTimbre / perso (Yan_Adds)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 587–5583 Hz (39 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 50 % des positions à 6 dB et 81 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **1759 Hz** (La6) | **observé** | SOL + VO | route A : q = 0,21 · route B : q = 0,92 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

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
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 1759 Hz | observé | 81,0 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 2 % | 12 % | 0 % |
| chalumeau | 0 % | 10 % | 0 % |

**Effet doux → fort : +2 points.** Effet négligeable.

#### Dans la table des mélanges

18 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 28 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Trompette en Ut | 67 % | Tuba contrebasse | 71 % |
| Basson | 58 % | Tuba basse | 50 % |
| Cor anglais | 53 % | Flûte contrebasse | 46 % |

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
