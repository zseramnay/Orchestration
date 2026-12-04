---
id: flute-basse
nom: Flûte basse
nom_en: Bass flute
famille: bois
sous_famille: flûtes
ordre: 3
source_echantillons: Yan_Adds-Divers/Winds/Bass-Flute/ordinario
provenance: VSL
technique: ordinario
n_echantillons: 39
tessiture_mesuree: C3–C6
f0_min_hz: 130.8
f0_max_hz: 1046.5

classe: B
pertinence_formant: non pertinente
rho_hauteur: 0.84

formants: []

candidats_rejetes:
  - { hz: 2635, residu_db: 1.04, verdict: rejete, raison: "résidus nuls par rang harmonique et échec de robustesse" }

pente_db_octave: -12.5
pente_sd: 4.7
harmoniques_par_note: 29
harmoniques_min_max: [10, 83]
balance_impair_pair_db: -4.0
enveloppe_vraie_hz: 420
enveloppe_vraie_sd: 776

corpus_suffisant: false
version_mesure: 2026-10-23-wav-v1
---

# Flûte basse

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **VSL / ConTimbre / perso (Yan_Adds)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 2216–5583 Hz (16 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 100 % des positions à 6 dB et 100 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> Aucun formant retenu dans ce corpus. Statut de l'instrument : **observé hors SOL** — candidats retenus dans Xsamples (1567 Hz · 4974 Hz), ZSamples (2792 Hz · 3726 Hz), sans accord entre corpus.
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 39 échantillons. La méthode explore **2 216–5 583 Hz**
dans SOL (16 demi-tons). Malgré la petite taille du corpus, la sensibilité y est bonne : un
renforcement de 1/3 d'octave est retenu dans toutes les positions dès 4 dB (6 dB pour les
largeurs de 1/6 et 2/3 d'octave ; `_MARGE-DETECTION.md`). Sous 2 216 Hz, rien n'est mesuré.

### Formants

**Aucun formant retenu dans SOL.** Le seul candidat, vers 2 635 Hz, a un résidu quasi nul
dans tous les groupes de rang et il est rejeté.

D'autres corpus retiennent des candidats, mais **sans accord** entre eux :

| Corpus | Candidats retenus | Domaine exploré | Marge |
|---|---|---|---|
| SOL | — | 2 216–5 583 Hz | 4 dB |
| Xsamples | 1 567 · 4 974 Hz | 987–5 583 Hz | 6 dB |
| ZSamples | 2 792 · 3 726 Hz | 2 216–5 583 Hz | non atteinte (33 % à 6 dB) |
| VO | — | — | — |

Statut de l'instrument : **observé hors SOL**.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −12,5 dB/octave (σ 4,7) |
| Harmoniques par note | 29 [10–83] |
| Balance impair − pair | −4,0 dB |
| Enveloppe vraie (méthode 6) | 420 Hz, σ 776 Hz |
| ρ hauteur (SOL · ZSamples · Xsamples · VO) | 0,84 · 0,93 · 0,84 · 0,85 |

### Registres

Non définis dans `Data/registres.md`.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Dans la table des mélanges

18 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 15 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Trombone basse | 42 % | Clarinette en Sib | 61 % |
| Hautbois | 30 % | Clarinette basse en Sib | 61 % |
| Trombone ténor | 30 % | Cor en Fa | 53 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre suit la hauteur dans les quatre corpus (ρ de 0,84 à 0,93). Dans SOL, la marge
permet une conclusion bornée : **aucun renforcement de 6 dB ou plus entre 2,2 et 5,6 kHz**.
Le 4 974 Hz de Xsamples tombe dans cette bande. S'il est réel, il est plus faible que 4 dB
dans SOL, ou propre à l'enregistrement de Xsamples. Les quatre candidats des autres corpus ne
s'accordent pas entre eux.

La fiche du 23/10 attribuait le négatif à l'insuffisance du corpus (39 échantillons). La
marge corrige ce point : pour la détection, 39 notes suffisent dans cette bande. En revanche,
sous 2,2 kHz, la question reste ouverte.

La **pente** est le descripteur le plus parlant : −12,5 dB/octave, contre −21,2 pour le
piccolo et −18,3 pour la flûte. La flûte basse garde beaucoup plus d'énergie dans ses
harmoniques élevés relatifs. Aucune source classique (Backus, Giesler, Meyer) ne traite
l'instrument.

## Hypothèse d'orchestration

- La convergence flûte basse–clarinette basse annoncée par l'ancienne étude (« Δ = 22 Hz »)
  comparait deux zones de fondamentale. Elle n'a jamais été mesurée et ne peut être ni
  affirmée ni niée.
- La pente plate **suggère** un rôle de soutien harmonique dans les mélanges plutôt que de
  projection. Hypothèse à tester par la méthode 12 puis à l'écoute.

## Journal

- **2026-10-23** — Aucun formant retenu ; négatif attribué à l'insuffisance du corpus.
- **2026-12-02** — Marge mesurée : 4 dB dans SOL entre 2,2 et 5,6 kHz. Candidats non
  concordants dans Xsamples et ZSamples : statut **observé hors SOL**. Fiche réécrite selon
  `PROTOCOLE.md` v1.2. Version antérieure : commit `14d82d7`.
