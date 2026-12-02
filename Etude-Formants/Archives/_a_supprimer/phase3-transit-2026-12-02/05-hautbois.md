## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 107 échantillons. La méthode explore **1 759–5 583 Hz**
dans SOL (20 demi-tons), où sa sensibilité est **faible** : un renforcement de 1/3 d'octave
n'est retenu que dans 14 % des positions à 6 dB et 71 % à 12 dB (`_MARGE-DETECTION.md`). La
zone 1 100–1 300 Hz que la littérature attribue au hautbois est **sous** ce domaine : la
méthode 8 ne peut ni la confirmer ni l'infirmer.

### Formants

| Zone | Note | Résidu | Notes distinctes | Verdict | Statut |
|---|---|---|---|---|---|
| 4 183 Hz | Do8 | +6,2 dB | 17 | `retenu-cr` | observé |
| 5 583 Hz | Fa8 | +6,7 dB | 20 | `fragile-cr` (test de fenêtre échoué) | — |
| 2 792 Hz | Fa7 | — | — | rejeté (résidu de signe opposé selon le rang) | — |

Les zones de 4 183 et 5 583 Hz ont la même étendue de résidu (3 517–5 915 Hz). C'est
vraisemblablement **une seule région de renforcement large** que la méthode ne décompose pas.

Les autres corpus ne s'accordent ni avec SOL ni entre eux : Xsamples retient 2 635 et
4 974 Hz, VN 3 320 Hz, ZSamples rien. Aucune paire n'est à moins de quatre demi-tons.

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −18,9 dB/octave (σ 3,7) |
| Harmoniques par note | 17 [6–47] |
| Balance impair − pair | −4,9 dB |
| Enveloppe vraie (méthode 6) | 1 453 Hz, σ 701 Hz |
| ρ hauteur (SOL · ZSamples · Xsamples · VN) | **0,26** · 0,80 · 0,72 · 0,78 |

### Registres

`Data/registres.md` : grave A#3–G4 · médium G4–G5 · aigu G5–D6 · suraigu au-dessus. Les
formants n'ont pas été mesurés registre par registre.

<!-- DEBUT-TRAVAUX-27-10 -->
<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

**Classe B depuis le 26/10/2026.** ρ = 0,26 dans SOL classait le hautbois en A, mais trois
corpus sur quatre donnent un spectre suiveur (0,72 à 0,80). L'étendue de ρ, 0,54, est la plus
forte de l'étude. SOL est l'exception, et la typologie ne peut pas reposer sur lui seul.

La littérature attribue un formant au hautbois avec assurance : Meyer et Giesler vers
1 100 Hz, Backus vers 1 300 Hz, Giesler un second vers 2 800 Hz. Nos mesures ne permettent
**pas d'en juger** pour la zone basse, qui est hors du domaine exploré. Pour 2 800 Hz, le
candidat de SOL est rejeté et aucun autre corpus ne retient cette région. Deux indices,
exploratoires et non répliqués, vont dans le sens de la littérature :

- l'enveloppe vraie, note par note, culmine en médiane à 1 453 Hz, mais avec σ = 701 Hz ;
- dans la moitié grave de la tessiture et aux nuances douces, l'enveloppe composite fait
  apparaître 1 660–1 759 Hz à +7 à +8 dB (analyse en sous-ensembles du 23/10, non soumise
  aux tests de réplication).

Un premier essai à redressement linéaire produisait des pics à 1 318 et 1 863 Hz, en accord
apparent avec la littérature. C'était un artefact du redressement sur un spectre concave.
Cette leçon vaut dans les deux sens : un accord avec les sources ne valide pas une mesure.

La carte vocalique (méthode 12) est cohérente entre corpus : /a/–/œ/ au médium dans trois
corpus, 991 Hz à l'aigu. Ses cellules portent la marque `F1=f0`. Elle décrit où se place la
tessiture, non un invariant de timbre (`_CARTE-VOCALIQUE.md`).

## Hypothèse d'orchestration

- La convergence flûte–hautbois de l'ancienne étude (« Δ = 0 Hz ») comparait deux médianes
  de tessiture tombées dans le même bin. Elle est écartée.
- La région de renforcement large de 3,5 à 6 kHz dans SOL **pourrait** contribuer au
  caractère pénétrant du hautbois, cette bande étant celle de la plus grande sensibilité de
  l'oreille. C'est une hypothèse : la région n'est pas répliquée, et aucune écoute ne l'a
  testée.
- Le rapprochement « 4 183 Hz commun avec le cor anglais » repose sur deux formants
  observés, chacun dans SOL seul. C'est une hypothèse, pas une parenté de famille mesurée.

## Journal

- **2026-10-23** — Pics à 1 318 et 1 863 Hz identifiés comme artefact du redressement
  linéaire. Zone 1 100–1 700 Hz visible seulement en sous-ensembles.
- **2026-10-26** — Reclassé B : ρ de 0,72 à 0,80 dans trois corpus sur quatre ; aucun formant
  ne se réplique.
- **2026-12-02** — Marge mesurée : sensibilité faible (14 % à 6 dB) et zone de la littérature
  hors du domaine exploré. Fiche réécrite selon `PROTOCOLE.md` v1.2. Version antérieure :
  commit `14d82d7`.
