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
