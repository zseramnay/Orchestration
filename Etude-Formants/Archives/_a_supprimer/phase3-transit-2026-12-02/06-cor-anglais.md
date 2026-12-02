## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 128 échantillons. La méthode explore **1 244–5 583 Hz**
dans SOL (26 demi-tons). Sa sensibilité y est la plus faible de l'étude : aucun renforcement
de 1/3 d'octave n'est retenu à 6 dB, et 17 % des positions seulement à 12 dB
(`_MARGE-DETECTION.md`). Une absence de formant dans un corpus ne dit donc presque rien pour
cet instrument.

### Formants

| Zone | Note | Résidu | Notes distinctes | Étendue du résidu | Statut |
|---|---|---|---|---|---|
| 2 216 Hz | Do♯7 | +4,4 dB | 11 | 1 863–2 635 Hz | observé |
| 4 183 Hz | Do8 | +3,5 dB | 20 | 3 517–5 915 Hz | observé |

Les deux passent les deux tests de rejet dans SOL. Le formant de 2 216 Hz est le mieux
circonscrit : son résidu ne s'étend que sur un peu plus d'une demi-octave.

Réplication : VN retient 2 091 Hz, à un demi-ton de 2 216. Mais VN et la source SOL de cet
instrument (Yan_Adds) sont **les mêmes enregistrements VSL**, et la paire ne compte pas.
Xsamples retient 1 863 Hz, à trois demi-tons ; ZSamples rien. Les deux formants restent donc
« observés ».

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −16,5 dB/octave (σ 2,5) |
| Harmoniques par note | 27 [11–66] |
| Balance impair − pair | −4,3 dB |
| Enveloppe vraie (méthode 6) | 1 066 Hz, σ 242 Hz |
| ρ hauteur (SOL · ZSamples · Xsamples · VN) | 0,22 · 0,45 · 0,57 · 0,28 |

### Registres

Non définis dans `Data/registres.md`.

<!-- DEBUT-TRAVAUX-27-10 -->
<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre ne suit que peu la hauteur (ρ de 0,22 à 0,57). C'est compatible avec une
résonance fixe dominante (classe A). L'enveloppe vraie note par note est l'une des plus
stables des bois : 1 066 Hz, σ = 242 Hz. Les méthodes 6 et 8 convergent ici vers l'idée d'une
région médiane, mais à des niveaux de preuve différents :

- la méthode 6 situe le pic d'enveloppe vers 1 066 Hz sur la tessiture entière ;
- la méthode 8 ne retient rien dans cette zone globalement. En sous-ensembles (moitié grave,
  nuances douces, nuances fortes), elle y fait apparaître 1 108–1 174 Hz à +10 dB. C'est une
  analyse exploratoire du 23/10, non soumise aux tests de réplication.

Cette région est **compatible** avec Backus (~930 Hz, à 2 à 4 demi-tons) et avec le Fp de
l'ancien pipeline (1 135 Hz). Elle ne l'est pas avec Meyer (~600 Hz). Rien ne la rend
« répliquée » ou « probable » au sens du protocole. Elle reste la piste prioritaire pour
l'instrument, avec une mesure par registre.

Le LPC ne peut pas corroborer les formants d'une anche double (`_APPARIEMENT-LPC.md`) : la
seule concordance de route B (LPC mai26 à 2 312 Hz) ne compte pas.

## Hypothèse d'orchestration

- La parenté « 4 183 Hz commun au cor anglais et au hautbois » rapproche deux formants
  observés chacun dans SOL seul. Elle **pourrait** contribuer à la fusion des anches doubles
  entre elles. C'est une hypothèse, à tester.
- Les convergences de l'ancienne étude avec la clarinette en Si♭ (« Δ = 11 Hz ») et le
  basson (« Δ = 43 Hz ») comparaient des médianes de tessiture. Elles sont écartées. Les
  formants mesurés ne coïncident pas.

## Journal

- **2026-10-23** — Deux formants retenus dans SOL (2 216 et 4 183 Hz). Zone 1 100–1 200 Hz à
  +10 dB en sous-ensembles, absente du global.
- **2026-10-25** — Paire SOL + VN écartée : même bibliothèque VSL (`_CORPUS-CROISES.md`).
- **2026-12-02** — Marge mesurée : sensibilité la plus faible de l'étude. Fiche réécrite selon
  `PROTOCOLE.md` v1.2. Version antérieure : commit `14d82d7`.
