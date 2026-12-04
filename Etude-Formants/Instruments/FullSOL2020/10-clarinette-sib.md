---
id: clarinette-sib
nom: Clarinette en Sib
nom_en: Bb clarinet
famille: bois
sous_famille: clarinettes
ordre: 10
source_echantillons: FullSOL2020/Winds/Clarinet_Bb/ordinario
provenance: IRCAM
technique: ordinario
n_echantillons: 126
tessiture_mesuree: D3–G6
f0_min_hz: 146.8
f0_max_hz: 1568.0

classe: B
pertinence_formant: partielle
rho_hauteur: 0.77

formants:
  - { hz: 1567, route: "1 corpus", statut: "probable", residu_db: 6.67, etendue_residu: [1108, 1759], verdict: retenu-cr,  notes: 8 }
  - { hz: 3517, route: "route A", statut: "observé", residu_db: 4.92, etendue_residu: [2792, 5915], verdict: retenu-cr,  notes: 22 }
  - { hz: 4974, residu_db: 4.03, etendue_residu: [2635, 5915], verdict: fragile-cr, notes: 26 }

candidats_rejetes:
  - { hz: 1108, residu_db: 3.84, verdict: rejete, raison: "+15,4 dB aux rangs 2-3 mais +4,3 dB seulement aux rangs 4-7 ; échec de robustesse" }

pente_db_octave: -18.5
pente_sd: 5.4
harmoniques_par_note: 22
harmoniques_min_max: [7, 74]
balance_impair_pair_db: 0.7
enveloppe_vraie_hz: 678
enveloppe_vraie_sd: 531

version_mesure: 2026-10-23-wav-v1
---

# Clarinette en Sib

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 1108–5583 Hz (28 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 43 % des positions à 6 dB et 71 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **1567 Hz** (Sol6) | **probable** | SOL seul | route B : q = 0,10 |
> | **3517 Hz** (La7) | **observé** | SOL + ZSamples | route A : q = 0,21 · route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 126 échantillons. La méthode explore **1 108–5 583 Hz**
(28 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 43 % des positions à 6 dB
et 71 % à 12 dB (`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Statut | Preuve |
|---|---|---|---|---|---|
| **1 567 Hz** | Sol6 | +6,7 dB | 8 | **probable** | route B : cepstre mai26 1 636 Hz, Backus/Meyer 1 500 Hz, carte vocalique 1 498 Hz (q = 0,10) ; aucun autre corpus |
| 3 517 Hz | La7 | +4,9 dB | 22 | observé | route A : SOL + ZSamples au même point ; Xsamples à 3 726 Hz ; q = 0,21 |
| 4 974 Hz | Ré♯8 | +4,0 dB | 26 | `fragile-cr` (test de fenêtre) | — |

Le candidat de 1 108 Hz est rejeté : +15,4 dB aux rangs 2–3, mais +4,3 dB aux rangs 4–7, et il
n'est robuste à aucune fenêtre. C'est la signature d'un effet de hauteur, ou du flanc du
renforcement de 1 567 Hz.

Le LPC note à note place 3 517 Hz au 74e centile de son propre spectre et 1 567 Hz au 29e
(`_APPARIEMENT-LPC.md`).

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −18,5 dB/octave (σ 5,4) |
| Harmoniques par note | 22 [7–74] |
| Balance impair − pair | +0,7 dB |
| Enveloppe vraie (méthode 6) | 678 Hz, σ 531 Hz |
| ρ hauteur (SOL · ZSamples · Xsamples · VO) | 0,77 · 1,0 · 0,68 · 0,82 |
| Coude spectral (`_COUPURE-BENADE.md`) | 2 094 · 2 078 · 1 970 · 2 013 Hz sur quatre corpus |

### Registres

`Data/registres.md` : chalumeau D3–D4 · gorge D#4–G#4 · clairon A4–A#5 · suraigu à partir de
B5. Les formants n'ont pas été mesurés registre par registre.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 1567 Hz | probable | 29,4 % |
| 3517 Hz | observé | 73,5 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 15 % | 20 % | 0 % |

**Effet doux → fort : +15 points.** La localisation s'améliore en jeu fort.

#### La carte vocalique corrobore-t-elle les formants ?

**Non.** F2 6,7 % contre 5,7 % au témoin — soit le hasard, ou moins. Les deux méthodes ne mesurent pas la même région du spectre : F1 se situe en médiane à 15,5 demi-tons du formant retenu le plus proche, parce que la méthode 8 ne mesure rien sous 3,2 à 5,7 fois f0_min.

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

21 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 18 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Basson | 42 % | Clarinette basse en Sib | 72 % |
| Violon | 32 % | Tuba basse | 65 % |
| Trompette en Ut | 28 % | Tuba contrebasse | 62 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre suit largement la hauteur (classe B). Le descripteur le **mieux répliqué** de
l'instrument n'est pas un formant mais le **coude spectral**, stable vers 2 kHz dans quatre
corpus, à 1,1 demi-ton près. Il est compatible avec une coupure du réseau de trous latéraux,
mais l'attribution n'est pas démontrée : le violon, sans trous, donne un coude aussi stable.

Les deux zones de renforcement sont **compatibles** avec la littérature :

- **1 567 Hz** est à 0,8 demi-ton du 1 500 Hz de Backus et Meyer. C'est le seul formant de
  l'étude qui réunit trois lignes de preuve indépendantes de la méthode 8. Il n'est retrouvé
  par aucun autre corpus. Il est « probable », pas répliqué.
- **3 517 Hz** tombe dans la plage 3 000–4 000 Hz de Giesler. Deux corpus le placent au même
  point de grille, mais cet accord ne dépasse pas le hasard une fois les cinq corpus pris en
  compte (`_PERMUTATION-5-CORPUS.md`).

L'idée que Backus–Meyer et Giesler décrivent **deux régions distinctes** plutôt que des
valeurs contradictoires reste la lecture la plus simple des mesures. Elle n'est cependant
établie qu'au niveau « probable » pour l'une et « observé » pour l'autre.

La balance impair − pair (+0,7 dB) est la plus faible des clarinettes. C'est compatible avec
une mesure sur toute la tessiture, où le clairon et le suraigu (troisième mode) diluent la
dominance impaire du chalumeau.

## Hypothèse d'orchestration

- **Flûte au-dessus de la clarinette, à l'octave.** La fondamentale de la flûte tombe sur
  l'harmonique 2 de la clarinette, partiel affaibli par le tuyau fermé (balance −4,2 dB pour
  la flûte, +0,7 dB pour la clarinette). La flûte **pourrait** combler ce creux. Mesurée sur
  toute la tessiture, la dominance impaire de la Si♭ est toutefois faible : l'effet serait à
  chercher surtout au chalumeau. Hypothèse à tester par registre.
- La convergence cor anglais–clarinette « Δ = 11 Hz » de l'ancienne étude comparait deux
  médianes de tessiture. Elle est écartée.
- Le 3 517 Hz de la Si♭ et le 3 320 Hz de la Mi♭ (fragile) **suggèrent** une région commune
  à la famille. Ce n'est pas établi.

## Journal

- **2026-10-23** — Zones à 1 567 et 3 517 Hz ; le « désaccord » Backus–Meyer / Giesler relu
  comme deux régions distinctes. Candidat à 1 108 Hz rejeté (effet de hauteur).
- **2026-10-28** — Coude spectral stable sur quatre corpus (tâche C10).
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : 1 567 Hz **probable** (route B),
  3 517 Hz observé (accord à deux corpus non distinguable du hasard). Les accords
  « excellents » avec la littérature deviennent des compatibilités chiffrées. Version
  antérieure : commit `14d82d7`.
- **2026-12-04** — L'ancienne « triple convergence » LPC/Fp/cepstre vers 1,1 kHz est revérifiée et écartée : le candidat de 1 108 Hz est un effet de hauteur, et l'audit de juin ne donnait que deux valeurs concordantes (`../_REVERIFICATION-ANCIENNES.md`).
