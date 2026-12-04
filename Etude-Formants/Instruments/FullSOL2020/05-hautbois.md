---
id: hautbois
nom: Hautbois
nom_en: Oboe
famille: bois
sous_famille: anches doubles
ordre: 5
source_echantillons: FullSOL2020/Winds/Oboe/ordinario
provenance: IRCAM
technique: ordinario
n_echantillons: 107
tessiture_mesuree: A#3–A6
f0_min_hz: 233.1
f0_max_hz: 1760.0

classe: B
pertinence_formant: non pertinente
rho_hauteur: 0.26   # SOL seulement ; 0.72 a 0.80 dans les trois autres corpus
rho_par_corpus: { SOL: 0.26, ZSamples: 0.80, Xsamples: 0.72, VN: 0.78 }

formants:
  - { hz: 4183, route: "1 corpus", statut: "observé", residu_db: 6.21, etendue_residu: [3517, 5915], verdict: retenu-cr,  notes: 17 }
  - { hz: 5583, residu_db: 6.71, etendue_residu: [3517, 5915], verdict: fragile-cr, notes: 20 }

candidats_rejetes:
  - { hz: 2792, residu_db: 1.40, verdict: rejete, raison: "résidu négatif aux rangs 8-15" }

question_ouverte: "zone médiane 1100-1700 Hz annoncée par Meyer et Giesler : non retrouvée dans l'agrégation globale"

pente_db_octave: -18.9
pente_sd: 3.7
harmoniques_par_note: 17
harmoniques_min_max: [6, 47]
balance_impair_pair_db: -4.9
enveloppe_vraie_hz: 1453
enveloppe_vraie_sd: 701

version_mesure: 2026-10-23-wav-v1
---

# Hautbois

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 1759–5583 Hz (20 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 14 % des positions à 6 dB et 71 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **4183 Hz** (Do8) | **observé** | SOL seul | route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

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
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 4183 Hz | observé | 28,6 % |

> **Cet instrument est une anche double, et le LPC y échoue par construction** : il suppose une source filtrée par une cavité séparable, alors que l'anche et la perce sont couplées et que la résonance de l'anche fait partie de la source. Les six formants des anches doubles sont tous sous la médiane. **Ses formants ne peuvent pas revendiquer de corroboration LPC** : leur statut repose sur la seule réplication entre corpus.

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 12 % | 0 % | 3 % |
| grave | 12 % | 0 % | 0 % |
| médium | — | 0 % | 0 % |

**Effet doux → fort : +9 points.** Effet négligeable.

#### La carte vocalique corrobore-t-elle les formants ?

**Non.** F1 0,0 % contre 0,0 % au témoin · F2 0,0 % contre 4,0 % au témoin — soit le hasard, ou moins. Les deux méthodes ne mesurent pas la même région du spectre : F1 se situe en médiane à 15,5 demi-tons du formant retenu le plus proche, parce que la méthode 8 ne mesure rien sous 3,2 à 5,7 fois f0_min.

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

20 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 36 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Tuba basse | 67 % | Clarinette en Sib | 54 % |
| Trombone ténor | 60 % | Clarinette basse en Sib | 50 % |
| Contrebasse | 56 % | Flûte | 46 % |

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
