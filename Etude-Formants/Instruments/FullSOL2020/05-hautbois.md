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

> ## Statut des formants — protocole v1.0 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **4183 Hz** (Do8) | **observé** | SOL seul | route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Reclassement en classe B — révision du 26/10/2026

Le hautbois était classé **A**, résonance fixe dominante, sur la foi de son ρ de **0,26** dans
le corpus SOL. Les quatre corpus ajoutés depuis le contredisent :

| Corpus | ρ | n |
|---|---|---|
| **SOL** | **0,26** | 107 |
| ZSamples | 0,80 | 52 |
| Xsamples | 0,72 | 105 |
| VN | 0,78 | 136 |

**C'est l'étendue de ρ la plus forte de tout le corpus — 0,54, contre une médiane de 0,14.**
SOL est l'exception, trois corpus sur quatre donnent un spectre franchement suiveur.

Et aucun formant ne se réplique : SOL donne 4 183 Hz, ZSamples **aucun**, Xsamples 2 635 et
4 974, VN 3 320. Quatre sources indépendantes, quatre réponses incompatibles, pas deux valeurs
à moins de quatre demi-tons.

C'est contre-intuitif, et il faut l'assumer : le hautbois est l'instrument auquel la
littérature assigne un formant avec le plus d'assurance — Backus 1 300 Hz, Meyer et Giesler
~1 100 Hz. Nos quatre corpus ne le confirment pas.

**Sa description passe donc par la carte vocalique**, qui elle réplique : /a/–/œ/ au médium
dans trois corpus, et **991 Hz à l'aigu, au Hz près dans trois corpus**, hors de l'espace
vocalique du français. Voir `_CARTE-VOCALIQUE.md`.

Réserve à ne pas oublier : ces cellules portent la marque `F1=f0`. La carte décrit **où se
trouve sa tessiture**, non une invariance de timbre.

## Méthode retenue, et pourquoi

> **Méthode 8 — un formant retenu, un fragile. Résultat partiellement contre-intuitif.**
> Voir `00-METHODE.md`.

Le hautbois est l'instrument des bois dont le caractère de classe A est le mieux établi :
**ρ = 0,26**, la valeur la plus basse du corpus. Son spectre ne suit pas la hauteur, ce qui
est attendu d'une anche double sur tuyau conique. La mesure formantique est donc pleinement
pertinente, et l'enveloppe vraie note par note est également exploitable, avec des ordres
adaptatifs de 8 à 66.

Mais le résultat de l'agrégation est inattendu, et il faut le signaler plutôt que le lisser :
**les formants retenus se situent dans l'aigu, à 4 183 Hz, et non dans la zone 1 100–1 500 Hz
annoncée par Meyer et Giesler.** C'est le point méthodologique le plus sérieux encore ouvert
pour cette famille, et il est détaillé plus bas.

## Formants

| Zone | Résidu | Largeur −3 dB | Notes distinctes | Verdict |
|---|---|---|---|---|
| **4 183 Hz** | +6,2 dB | 3 517–5 915 Hz | 17 | **retenu** |
| 5 583 Hz | +6,7 dB | 3 517–5 915 Hz | 20 | fragile |

## Tests de rejet

| Zone | k = 2–3 | k = 4–7 | k = 8–15 | k ≥ 16 | Robustesse |
|---|---|---|---|---|---|
| 4 183 Hz | +2,6 | +3,9 | +8,4 | +9,6 | oui |
| 5 583 Hz | — | +10,4 | +6,8 | +6,9 | **non** |
| 2 792 Hz | +5,7 | 0,0 | **−3,0** | — | non |

Le formant à 4 183 Hz est solide : résidu croissant avec le rang harmonique, positif sur
quatre groupes, robuste au changement de fenêtre. La zone à 5 583 Hz présente des résidus
plus forts encore mais échoue à la robustesse ; les deux se recouvrent largement
(bande −3 dB identique), et il s'agit probablement d'une seule région de renforcement entre
3 500 et 6 000 Hz dont la méthode ne sépare pas encore les composantes.

Le rejet de 2 792 Hz est instructif : +5,7 dB aux rangs 2–3 mais **−3,0 dB** aux rangs 8–15.
Un vrai formant ne change pas de signe selon le rang qui l'éclaire. C'était un effet de
hauteur.

## La question ouverte : la zone médiane

Meyer et Giesler situent tous deux le formant principal du hautbois autour de 1 100 Hz, et
Giesler ajoute un second vers 2 800 Hz. Backus donne ~1 300 Hz. Notre agrégation globale ne
retrouve **aucun** de ces trois.

Trois éléments à verser au dossier avant de trancher.

**Premier élément — un artefact écarté.** Un premier essai avec redressement linéaire en
log-fréquence produisait précisément des pics à 1 318 et 1 863 Hz, apparemment en bon accord
avec la littérature. Ils se sont évanouis dès le passage au redressement local. Sur un
spectre concave, un redressement linéaire fabrique une bosse médiane artificielle. **L'accord
avec la littérature était donc, dans cet essai, un artefact.** C'est une raison de prudence
dans les deux sens.

**Deuxième élément — la zone apparaît en sous-ensemble.** L'analyse de la moitié grave de la
tessiture fait ressortir 1 660 Hz à **+7,4 dB**, et les dynamiques douces donnent 1 759 Hz à
+8,4 dB. Le signal existe donc, mais il ne s'impose pas dans l'agrégation globale.

**Troisième élément — une différence de protocole.** Meyer et Giesler mesurent sur des plages
restreintes, alors que l'agrégation porte ici sur toute la tessiture. Un formant marqué dans
le grave et absent dans l'aigu se dilue dans une moyenne globale.

**À faire pour trancher :** mesure par registre avec la nouvelle méthode. C'est la tâche
prioritaire de cette famille.

## Descripteurs globaux

| Descripteur | Valeur | Lecture |
|---|---|---|
| Pente spectrale médiane | −18,9 dB/octave (σ 3,7) | raide pour une anche double |
| Harmoniques par note | 17 [6–47] | correct, mais le plus faible des anches doubles |
| Balance impair − pair | −4,9 dB | la plus négative des anches doubles |
| Enveloppe vraie (méthode 6) | 1 453 Hz, σ 701 | compatible avec Backus (~1 300) |

L'enveloppe vraie à 1 453 Hz est à noter : elle tombe, elle, dans la zone de la littérature.
Avec un σ de 701 Hz, elle reste trop dispersée pour conclure, mais elle va dans le sens de
l'existence d'une résonance médiane.

## Comparaison avec la littérature

| Source | Valeur annoncée | Notre mesure | Accord |
|---|---|---|---|
| Meyer (2009) | ~1 100 Hz, /a/ | non retrouvé globalement ; 1 660 Hz dans le grave | **à trancher** |
| Giesler (1985) | ~1 100 et ~2 800 Hz | non retrouvés ; 2 792 Hz rejeté | **désaccord** |
| Backus (1969) | ~1 300 Hz | enveloppe vraie 1 453 Hz | plausible |
| Ancien pipeline `specenv` | F1 = 743 Hz | — | hauteur médiane de tessiture (rapport 1,16) |
| Ancien Fp | 1 485 Hz | — | artefact de fenêtre, mais proche de notre enveloppe vraie |

Rappel : le F1 de 742,9 Hz publié était identique à celui de la flûte, au bin près. C'est
l'origine de la fausse « convergence quasi-parfaite Δ = 0 Hz ★ » entre les deux instruments.
Elle est écartée. L'expérience d'orchestration la contredisait d'ailleurs : à l'unisson, le
hautbois domine la flûte plus qu'il ne fusionne avec elle.

## Registres

`Data/registres.md` : grave A#3–G4 · médium G4–G5 · aigu G5–D6 · suraigu au-dessus.

Mesure par registre : **non effectuée, et prioritaire** — c'est elle qui tranchera la
question de la zone médiane.

<!-- DEBUT-TRAVAUX-27-10 -->
## Ce que les travaux des 27 et 28/10/2026 disent de cet instrument

### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 4183 Hz | 1 corpus | 28,6 % |

> **Cet instrument est une anche double, et le LPC y échoue par construction** : il suppose une source filtrée par une cavité séparable, alors que l'anche et la perce sont couplées et que la résonance de l'anche fait partie de la source. Les six formants des anches doubles sont tous sous la médiane. **Ses formants restent établis par la route A — le critère le plus exigeant — mais ne peuvent pas revendiquer de corroboration LPC.**

### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 12 % | 0 % | 3 % |
| grave | 12 % | 0 % | 0 % |
| médium | — | 0 % | 0 % |

**Effet doux → fort : +9 points.** Effet négligeable.

### La carte vocalique corrobore-t-elle les formants ?

**Non.** F1 0,0 % contre 0,0 % au témoin · F2 0,0 % contre 4,0 % au témoin — soit le hasard, ou moins. Les deux méthodes ne mesurent pas la même région du spectre : F1 se situe en médiane à 15,5 demi-tons du formant établi le plus proche, parce que la méthode 8 ne mesure rien sous 3,2 à 5,7 fois f0_min.

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

### Dans la table des mélanges

20 paires calculées. **Fusion moyenne : 36 %.** Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Tuba basse | 67 % | Clarinette en Sib | 54 % |
| Trombone ténor | 60 % | Clarinette basse en Sib | 50 % |
| Contrebasse | 56 % | Flûte | 46 % |

<!-- FIN-TRAVAUX-27-10 -->

## Observations pour l'orchestration

À compléter. Éléments acquis :

- La convergence flûte–hautbois de l'ancienne étude est écartée.
- La région de renforcement 3 500–6 000 Hz, bien attestée, est une piste pour expliquer la
  capacité de projection et le caractère « nasal et pénétrant » du hautbois : cette zone
  correspond au maximum de sensibilité de l'oreille, ce qui lui donne un poids perceptif
  supérieur à son poids énergétique. À quantifier par la méthode 12.

## Graphiques

Aucun à ce stade. Figures prévues dans `../Versions-html-and-docx/media/` :

| Fichier prévu | Contenu |
|---|---|
| `hautbois_composite.png` | enveloppe composite globale |
| `hautbois_registres.png` | enveloppes composites par registre — **figure clé** pour la question ouverte |
| `hautbois_artefact.png` | comparaison redressement linéaire / local, démonstration de l'artefact |

La troisième figure a une valeur pédagogique propre : elle montre comment un choix de
normalisation peut fabriquer un accord avec la littérature.

## Journal

- **2026-10-23** — ρ = 0,26, le plus faible du corpus : classe A confirmée.
- **2026-10-23** — Les pics médians à 1 318 et 1 863 Hz du premier essai identifiés comme
  artefact du redressement linéaire sur spectre concave.
- **2026-10-23** — Question ouverte consignée : la zone 1 100–1 700 Hz de Meyer et Giesler
  n'apparaît qu'en sous-ensembles (moitié grave, dynamiques douces). Mesure par registre
  requise avant toute publication sur ce point.
- **2026-10-24** — Confrontation au corpus ZSamples : voir la bannière en tête et `_REPLICATION.md`.
