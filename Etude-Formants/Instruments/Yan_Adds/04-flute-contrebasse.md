---
id: flute-contrebasse
nom: Flûte contrebasse
nom_en: Contrabass flute
famille: bois
sous_famille: flûtes
ordre: 4
source_echantillons: Yan_Adds-Divers/Winds/Contrabass-Flute/ordinario
provenance: VSL
technique: ordinario
n_echantillons: 38
tessiture_mesuree: G2–G5
f0_min_hz: 97.4
f0_max_hz: 784.0

classe: B
pertinence_formant: partielle  # revise 23/10
rho_hauteur: 0.76

formants:
  - { hz: 1759, route: "1 corpus", statut: "observé", residu_db: 2.30, etendue_residu: [1567, 5915], verdict: retenu-cr, notes: 5,
      ic_bas: [1.6, 1.0], commentaire: "retenu par critere assoupli 23/10 malgre 38 echantillons" }

candidats_rejetes:
  - { hz: 2792, residu_db: 1.26, verdict: rejete, raison: "résidus nuls et échec de robustesse" }

pente_db_octave: -11.5
pente_sd: 2.4
harmoniques_par_note: 39
harmoniques_min_max: [14, 90]
balance_impair_pair_db: -0.9
enveloppe_vraie_hz: 382
enveloppe_vraie_sd: 262

corpus_suffisant: false
version_mesure: 2026-10-23-wav-v1
---

# Flûte contrebasse

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **VSL / ConTimbre / perso (Yan_Adds)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 1660–5583 Hz (21 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 100 % des positions à 6 dB et 100 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **1759 Hz** (La6) | **observé** | SOL seul | route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 38 échantillons. La méthode explore **1 660–5 583 Hz**
dans SOL (21 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 88 % des positions
à 4 dB et dans toutes à 6 dB (`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Verdict | Statut |
|---|---|---|---|---|---|
| 1 759 Hz | La6 | +2,3 dB | 5 | `retenu-cr` | observé |
| 2 792 Hz | Fa7 | +1,3 dB | — | rejeté | — |

Le formant de 1 759 Hz est **faible**, avec un résidu de +2,3 dB, sous la marge de détection
de l'instrument. Les autres corpus ne le retrouvent pas : ZSamples retient 2 487 Hz et VO
1 915 Hz, à 6 et 1,5 demi-tons. Sa faiblesse suffit à expliquer qu'il leur échappe : à
+2 dB, la méthode détecte rarement un renforcement. Cela n'en prouve pas l'existence.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −11,5 dB/octave (σ 2,4), la plus plate des flûtes |
| Harmoniques par note | 39 [14–90] |
| Balance impair − pair | −0,9 dB |
| Enveloppe vraie (méthode 6) | 382 Hz, σ 262 Hz |
| ρ hauteur (SOL · ZSamples · VO) | 0,76 · 0,82 · 0,77 |

### Registres

Non définis dans `Data/registres.md`.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 1759 Hz | observé | 85,0 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 67 % | 50 % | 9 % |

**Effet doux → fort : +58 points.** La localisation s'améliore en jeu fort.

#### La carte vocalique corrobore-t-elle les formants ?

**Non.** F2 0,0 % contre 6,7 % au témoin — soit le hasard, ou moins. Les deux méthodes ne mesurent pas la même région du spectre : F1 se situe en médiane à 15,5 demi-tons du formant retenu le plus proche, parce que la méthode 8 ne mesure rien sous 3,2 à 5,7 fois f0_min.

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

19 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 18 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Hautbois | 35 % | Tuba basse | 79 % |
| Alto | 34 % | Tuba contrebasse | 68 % |
| Trompette en Ut | 31 % | Cor en Fa | 57 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre est suiveur (classe B), mais c'est la flûte dont le ρ est le plus bas. C'est
compatible avec une tessiture grave, où chaque note échantillonne plus densément la réponse
du tuyau (39 harmoniques par note).

Deux descripteurs distinguent l'instrument :

- **La pente** prolonge une progression régulière de la famille : −21,2 (piccolo), −18,3
  (flûte), −12,5 (basse), −11,5 dB/octave (contrebasse). Plus l'instrument est grave, plus
  son spectre est plat.
- **La balance impair − pair de −0,9 dB** est quasi équilibrée, alors que les trois autres
  flûtes vont de −7,0 à −4,0 dB. C'est une observation sur un seul corpus de 38 notes, à
  vérifier avant toute interprétation.

Aucune source classique ne traite l'instrument.

## Hypothèse d'orchestration

- Les doublures avec la contrebasse et le tuba basse proposées par l'ancienne étude
  reposaient sur des zones de fondamentale. Elles sont à remesurer.
- La pente plate et la balance équilibrée **sont compatibles avec** un son dense plutôt que
  focalisé, ce qui correspond à l'usage textural de l'instrument. C'est une hypothèse, pas
  une mesure perceptive.
- Le 1 759 Hz coïncide avec des formants observés de la clarinette contrebasse et du
  trombone basse (probable). C'est une coïncidence entre formants dont au moins un est
  indistinguable du hasard, donc une hypothèse et non un unisson.

## Journal

- **2026-10-23** — Candidat à 1 759 Hz, fragile faute de notes ; passe en `retenu-cr` avec
  le critère assoupli.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : 1 759 Hz « observé » (SOL seul,
  résidu sous la marge de détection). Version antérieure : commit `14d82d7`.
