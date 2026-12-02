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
