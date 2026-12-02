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
