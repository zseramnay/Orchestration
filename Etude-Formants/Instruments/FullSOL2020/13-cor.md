---
id: cor
nom: Cor en Fa
nom_en: Horn in F
famille: cuivres
sous_famille: cuivres principaux
ordre: 13
source_echantillons: FullSOL2020/Brass/Horn/ordinario
provenance: IRCAM
technique: ordinario
n_echantillons: 134
tessiture_mesuree: G1–F5
f0_min_hz: 49.0
f0_max_hz: 698.5

classe: A/B
pertinence_formant: pertinente
rho_hauteur: 0.71

formants:
  - { hz: 739, route: "1 corpus", statut: "observé",  residu_db: 5.36, etendue_residu: [554, 1174],  verdict: retenu-cr, notes: 12 }
  - { hz: 2216, route: "route A", statut: "observé", residu_db: 3.71, etendue_residu: [349, 5270],  verdict: retenu-cr, notes: 32 }
  - { hz: 4183, route: "1 corpus", statut: "observé", residu_db: 3.61, etendue_residu: [349, 5270],  verdict: retenu-cr, notes: 41 }

candidats_rejetes:
  - { hz: 466, residu_db: 2.93, verdict: fragile-cr, ic_bas: [2.4, 2.7],
      raison: "echec de robustesse de fenetre ; reclasse fragile le 23/10",
      commentaire: "zone Backus 400-500, Giesler 250-500, Meyer ~450" }

pente_db_octave: -16.8
pente_sd: 2.9
harmoniques_par_note: 56
harmoniques_min_max: [15, 90]
balance_impair_pair_db: -3.8
enveloppe_vraie_hz: 388
enveloppe_vraie_sd: 131

version_mesure: 2026-10-23-wav-v1
---

# Cor en Fa

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 370–5583 Hz (47 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 55 % des positions à 6 dB et 82 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **739 Hz** (Fa♯5) | **observé** | SOL seul | route B : q = 1,00 |
> | **2216 Hz** (Do♯7) | **observé** | SOL + VN | route A : q = 0,21 · route B : q = 1,00 |
> | **4183 Hz** (Do8) | **observé** | SOL seul | route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 134 échantillons, toutes nuances confondues. La méthode
explore **370–5 583 Hz** (47 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 55 %
des positions à 6 dB et 82 % à 12 dB (`_MARGE-DETECTION.md`). Pour les cuivres, la lecture au-
dessus du médium est limitée (`_REGISTRES-PEDALE.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Statut |
|---|---|---|---|---|
| 739 Hz | Fa♯5 | +5,4 dB | 12 | observé (SOL seul) |
| 2 216 Hz | Do♯7 | +3,7 dB | 32 | observé — SOL + VN au même point ; q = 0,21 |
| 4 183 Hz | Do8 | +3,6 dB | 41 | observé (SOL seul) |
| 466 Hz | La♯4 | +3,0 / +3,2 dB | — | `fragile-cr` : test de rang passé, test de fenêtre échoué |

Le 739 Hz est le mieux circonscrit (résidu de 554 à 1 174 Hz). Le LPC note à note place
2 216 Hz au 31e centile de son propre spectre : pas de corroboration (`_APPARIEMENT-LPC.md`).

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −16,8 dB/octave (σ 2,9) |
| Harmoniques par note | 56 [15–90] |
| Balance impair − pair | −3,8 dB |
| Enveloppe vraie (méthode 6) | 388 Hz, σ 131 Hz |
| ρ hauteur (SOL · ZSamples · Xsamples · VN) | 0,71 · 0,66 · 0,51 · 0,36 |

### Registres

`Data/registres.md` : sons pédale F1–A1 · grave A#1–B2 · médium C3–E4 · aigu F4–F5 · suraigu à
partir de F#5. Les formants n'ont pas été mesurés par registre ni par nuance.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 739 Hz | observé | 84,6 % |
| 2216 Hz | observé | 30,8 % |
| 4183 Hz | observé | 0,0 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 28 % | 31 % | 36 % |
| sons pédale | — | 24 % | — |
| grave | 33 % | 32 % | 47 % |
| médium | 16 % | 38 % | 40 % |
| aigu | 40 % | 25 % | 15 % |

**Effet doux → fort : -8 points.** Elle se dégrade en jeu fort — comportement inverse de celui des trombones et de la trompette.

#### La couleur dépend de la nuance, et ne se lit que jusqu'au médium

F1 du motif d'excitation, notes **pédale + grave + médium** réunies : au-dessus du médium la mesure donne la fondamentale et non une couleur (F1/f0 = 1,0, pente contre f0 de 1,03 au suraigu). Voir `../_REGISTRES-PEDALE.md`.

| Corpus | doux | moyen | fort | doux → fort |
|---|---|---|---|---|
| SOL | 291 Hz | 351 Hz | 439 Hz | **+7,1 dt** |
| Xsamples | — | 434 Hz | 508 Hz | **—** |
| VN | 402 Hz | 553 Hz | 592 Hz | **+6,7 dt** |

**Aucune paire de corpus ne s'accorde à moins d'un demi-ton**, à aucune nuance. La couleur de cet instrument n'est pas répliquée.

#### Dans la table des mélanges

21 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 17 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Trompette en Ut | 54 % | Contrebasson | 71 % |
| Hautbois | 40 % | Tuba contrebasse | 67 % |
| Cor anglais | 37 % | Clarinette en Sib | 61 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Deux indicateurs semblent se contredire : un ρ élevé dans SOL (0,71) et un pic d'enveloppe
vraie très stable (388 Hz, σ 131 Hz). Le ρ varie d'ailleurs beaucoup d'un corpus à l'autre
(0,36 à 0,71). Une explication **compatible** avec les mesures : chez les cuivres,
l'enrichissement harmonique dépend davantage de la nuance que du registre, et des corpus aux
nuances différentes donnent des ρ différents. D'où la classe A/B. L'analyse par nuance reste
à faire.

La région où la littérature place le formant du cor (Backus 400–500 Hz, Giesler 250–500 Hz,
Meyer ~450 Hz) correspond :

- au pic d'enveloppe vraie (388 Hz), qui est une mesure note par note et non un formant
  validé ;
- au candidat fragile de 466 Hz, qui passe le test de rang des deux côtés mais échoue au
  test de fenêtre.

Les deux indices sont **compatibles** avec la littérature. Aucun n'atteint le statut
« probable ». Si la résonance existe mais se déplace avec la nuance, la bande agrégée est
étalée, ce qui expliquerait l'échec au test de fenêtre. C'est une hypothèse.

L'ancien F1 (388 Hz) et l'ancien Fp (738 Hz) tombent sur l'enveloppe vraie et sur le 739 Hz.
C'est une configuration favorable (tessiture grave, rapport F1/milieu de tessiture de 1,87),
pas une validation de l'ancienne méthode.

## Hypothèse d'orchestration

- La région de **4 183 Hz** rapproche le cor, le hautbois et le cor anglais, trois formants
  observés chacun dans SOL seul. Présentée jusqu'ici comme « la convergence inter-familles la
  mieux établie », elle **pourrait** participer à la fusion cor–bois. C'est une hypothèse,
  pas un résultat.
- Le 739 Hz, large et situé dans la zone /o/–/a/, **est compatible avec** le caractère rond
  qu'on prête au cor. Aucune écoute ne l'a testé.
- Le « super-cluster à 323 Hz » de l'ancienne étude (cor, trompette, alto) réunissait des
  valeurs qui suivaient les fondamentales. Il est écarté.

## Journal

- **2026-10-23** — Zones à 739, 2 216 et 4 183 Hz ; 466 Hz en `fragile-cr` avec le critère
  assoupli. Contradiction ρ / enveloppe vraie attribuée à la dépendance à la nuance.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : trois formants observés.
  L'accord avec la littérature repose sur des indices (enveloppe vraie, candidat fragile),
  non sur un formant validé. Version antérieure : commit `14d82d7`.
