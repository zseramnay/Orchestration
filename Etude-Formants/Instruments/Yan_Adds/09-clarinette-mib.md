---
id: clarinette-mib
nom: Clarinette en Mib
nom_en: Eb clarinet
famille: bois
sous_famille: clarinettes
ordre: 9
source_echantillons: Yan_Adds-Divers/Winds/Clarinet-Eb/ordinario
provenance: VSL
technique: ordinario
n_echantillons: 45
tessiture_mesuree: G3–C#7
f0_min_hz: 195.0
f0_max_hz: 2217.5

classe: B
pertinence_formant: partielle  # revise 23/10
rho_hauteur: 0.68

formants:
  - { hz: 3320, residu_db: 4.05, verdict: fragile-cr, ic_bas: [2.1, 3.1],
      commentaire: "zone de Giesler 3000-4000 Hz ; fragile par critere assoupli 23/10" }

candidats_rejetes:
  - { hz: 3320, residu_db: 4.05, verdict: rejete, raison: "corpus insuffisant : aucun groupe de rang n'atteint 5 notes distinctes" }

pente_db_octave: -19.6
pente_sd: 6.7
harmoniques_par_note: 16
harmoniques_min_max: [4, 56]
balance_impair_pair_db: 4.2
enveloppe_vraie_hz: 1141
enveloppe_vraie_sd: 1082

corpus_suffisant: false
version_mesure: 2026-10-23-wav-v1
---

# Clarinette en Mib

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **VSL / ConTimbre / perso (Yan_Adds)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 3320–5583 Hz (9 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 40 % des positions à 6 dB et 60 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> Aucun formant retenu dans ce corpus. Statut de l'instrument : **observé hors SOL** — candidats retenus dans VO (3759 Hz), ZSamples (5270 Hz), sans accord entre corpus.
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 45 échantillons. La méthode n'explore que **3 320–5 583 Hz**
dans SOL (9 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 40 % des positions
à 6 dB et 60 % à 12 dB, sans atteindre le seuil de 80 % (`_MARGE-DETECTION.md`). Sous 3,3 kHz,
rien n'est mesuré.

### Formants

**Aucun formant retenu dans SOL.** Le seul candidat est classé `fragile-cr` :

| Zone | Note | Résidu | Test de rang | Test de fenêtre |
|---|---|---|---|---|
| 3 320 Hz | Sol♯7 | +4,1 dB | passé (+3,6 et +5,1 dB, bornes basses > 0) | échoue |

Ailleurs, VO retient 3 759 Hz et ZSamples 5 270 Hz. Ces candidats ne s'accordent ni entre eux
ni avec SOL. Statut de l'instrument : **observé hors SOL**.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −19,6 dB/octave (σ 6,7, la plus dispersée des bois) |
| Harmoniques par note | 16 [4–56] |
| Balance impair − pair | +4,2 dB |
| Enveloppe vraie (méthode 6) | 1 141 Hz, σ 1 082 Hz |
| ρ hauteur (SOL) | 0,68 |

### Registres

`Data/registres.md` ne définit les registres que pour la clarinette en Si♭ (chalumeau D3–D4 ·
gorge D#4–G#4 · clairon A4–A#5 · suraigu à partir de B5). Ils sont à transposer pour la Mi♭.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Dans la table des mélanges

19 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 20 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Basson | 57 % | Tuba contrebasse | 79 % |
| Trombone ténor | 39 % | Tuba basse | 67 % |
| Cor anglais | 33 % | Petite flûte | 67 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Ce qui tient est la **signature du tuyau cylindrique fermé** : une balance impair − pair de
+4,2 dB. Les quatre clarinettes sont les seuls bois à balance positive. La dispersion de la
pente (σ = 6,7 dB/octave) est compatible avec des registres qui ne se comportent pas de la
même façon. C'est un argument pour une mesure par registre.

Le candidat de 3 320 Hz est à un demi-ton du 3 517 Hz de la clarinette en Si♭ et tombe dans
la plage de Giesler pour la clarinette (3 000–4 000 Hz). Ce rapprochement est **compatible**
avec une parenté de famille. Il ne la démontre pas : le candidat est fragile, le 3 517 Hz de
la Si♭ n'est qu'observé, et les autres corpus de la Mi♭ ne le retrouvent pas.

L'ancien « F1 » de 678 Hz était la hauteur médiane de la tessiture (rapport 0,94).

## Hypothèse d'orchestration

- La doublure petite flûte–clarinette Mi♭ décrite autrefois comme une « complémentarité
  aiguë » comparait deux médianes de tessiture. Elle reste à examiner. Pour deux instruments
  de spectre suiveur, la méthode 12 est l'outil adapté.
- La dominance des partiels impairs **suggère**, comme pour les autres clarinettes, qu'un
  instrument à spectre complet doublant à l'octave pourrait combler les partiels pairs. Ce
  n'est pas testé.

## Journal

- **2026-10-23** — Aucun formant retenu ; le candidat à 3 320 Hz passe en `fragile-cr` avec
  le critère assoupli (test de rang passé, test de fenêtre échoué).
- **2026-12-02** — Correction de la confusion Mi♭/Si♭ dans les scripts : cette fiche portait
  la provenance IRCAM et les ρ de la Si♭. Statut **observé hors SOL** (VO et ZSamples). Fiche
  réécrite selon `PROTOCOLE.md` v1.2. Version antérieure : commit `14d82d7`.
