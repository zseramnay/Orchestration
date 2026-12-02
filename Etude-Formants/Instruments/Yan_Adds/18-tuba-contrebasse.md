---
id: tuba-contrebasse
nom: Tuba contrebasse
nom_en: Contrabass tuba
famille: cuivres
sous_famille: cuivres principaux
ordre: 18
source_echantillons: Yan_Adds-Divers/Brass/Contrabass-Tuba/ordinario
provenance: VSL
technique: ordinario
n_echantillons: 158
tessiture_mesuree: C#0–C#5
f0_min_hz: 17.3
f0_max_hz: 554.4

classe: A
pertinence_formant: pertinente
rho_hauteur: 0.50

formants:
  - { hz: 370, route: "indéterminé", statut: "observé",  residu_db: 4.95, etendue_residu: [329, 2487], verdict: retenu-cr, notes: 15 }
  - { hz: 879, route: "indéterminé", statut: "observé",  residu_db: 4.13, etendue_residu: [293, 2792], verdict: retenu-cr, notes: 27 }
  - { hz: 1396, route: "indéterminé", statut: "observé", residu_db: 4.67, etendue_residu: [311, 2635], verdict: retenu-cr, notes: 36 }

pente_db_octave: -17.7
pente_sd: 2.3
harmoniques_par_note: 90
harmoniques_min_max: [19, 90]
balance_impair_pair_db: -2.9
enveloppe_vraie_hz: 269
enveloppe_vraie_sd: 110

version_mesure: 2026-10-23-wav-v1
---

# Tuba contrebasse

> ## Statut des formants — protocole v1.0 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **VSL / ConTimbre / perso (Yan_Adds)**.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **370 Hz** (Fa♯4) | **observé** | SOL seul | route B : q = 0,92 |
> | **879 Hz** (La5) | **observé** | SOL seul | route B : q = 1,00 |
> | **1396 Hz** (Fa6) | **observé** | SOL seul | route B : q = 1,00 |
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Méthode retenue, et pourquoi

> **Méthode 8 — trois formants retenus, aucun rejeté.** Voir `00-METHODE.md`.

Classe A, ρ = 0,50. C'est l'instrument au corpus le plus fourni des cuivres,
**158 échantillons**, et à la tessiture la plus étendue de tout le corpus mesuré :
de 17,3 Hz (C#0) à 554 Hz, soit cinq octaves. Avec **90 harmoniques par note** au plafond de
mesure et une pente des plus régulières (σ = 2,3 dB/octave), les conditions sont optimales.

Les trois candidats détectés passent tous les deux tests.

Une remarque sur la fondamentale la plus grave : à 17,3 Hz, elle est sous le seuil
d'audition tonale. Pour ces notes, c'est l'ensemble des harmoniques qui porte la hauteur
perçue, et l'enveloppe composite y est particulièrement bien échantillonnée — chaque note
fournit ses 90 harmoniques dans la plage d'analyse.

## Formants

| Zone | Résidu | Largeur −3 dB | Notes distinctes | Verdict |
|---|---|---|---|---|
| **370 Hz** | +5,0 dB | 329–2 487 Hz | 15 | **retenu** |
| **879 Hz** | +4,1 dB | 293–2 792 Hz | 27 | **retenu** |
| **1 396 Hz** | +4,7 dB | 311–2 635 Hz | 36 | **retenu** |

## Tests de rejet

| Zone | k = 2–3 | k = 4–7 | k = 8–15 | k ≥ 16 | Robustesse |
|---|---|---|---|---|---|
| 370 Hz | +4,2 | +6,8 | +5,6 | +5,8 | oui |
| 879 Hz | — | +5,9 | +5,9 | +2,1 | oui |
| 1 396 Hz | — | +4,4 | +3,6 | +4,8 | oui |

Le formant à **370 Hz est le seul du corpus des cuivres à être positif et supérieur à +4 dB
sur les quatre groupes de rang**. C'est le cas le plus complet : la bande reste élevée qu'elle
soit éclairée par l'harmonique 2 ou par l'harmonique 40. Aucune ambiguïté possible avec un
effet de hauteur.

## Descripteurs globaux

| Descripteur | Valeur | Lecture |
|---|---|---|
| Pente spectrale médiane | −17,7 dB/octave (σ 2,3) | la plus raide des cuivres graves |
| **Harmoniques par note** | **90 [19–90]** | plafond de mesure |
| Balance impair − pair | −2,9 dB | harmoniques pairs favorisés |
| Enveloppe vraie (méthode 6) | 269 Hz, σ 110 | stable ; ordres adaptatifs jusqu'à 529 |
| Tessiture mesurée | **5 octaves** | la plus étendue du corpus |

## Comparaison avec la littérature

| Source | Valeur annoncée | Notre mesure | Accord |
|---|---|---|---|
| Backus (1969), pour le tuba | 200–400 Hz | **formant retenu à 370 Hz** | **très bon** |
| Giesler (1985), pour le tuba | 200–350 Hz, *u-ähnlich* | **formant retenu à 370 Hz** | **bon** |
| Meyer (2009), pour le tuba | 210–250 Hz, /u/ | env. vraie 269 Hz | **bon** |
| Ancien pipeline `specenv` | F1 = 226 Hz | env. vraie 269 Hz | proche |
| Ancien Fp | 1 214 Hz *(mesuré sur Bass_Tuba)* | formant retenu 1 396 Hz | proche |

C'est l'un des rares cas où un formant **retenu** par les deux tests tombe directement dans
la plage annoncée par deux sources classiques. Le rapport entre l'ancien F1 (226 Hz) et le
milieu géométrique de la tessiture valait **2,59**, le plus élevé de tout le corpus : c'était
le signe le plus net possible que cette valeur mesurait une résonance réelle.

Rappel de l'avertissement consigné dans `methodology-learnings` : les fichiers `cor` et
`horn` des analyses antérieures étaient des doublons pointant sur les mêmes fichiers Hn. Il
faudra vérifier qu'une confusion analogue n'affecte pas les deux tubas dans les anciens CSV,
leurs valeurs publiées étant identiques au bin près (226 Hz pour les deux).

## Registres

`Data/registres.md`, entrée commune « tubas » : extrême grave en dessous de F1 · grave F1–F2 ·
médium F2–F3 · aigu F3–D4 · suraigu au-dessus de D#4.

Cette entrée est **inadaptée** au tuba contrebasse, dont la tessiture mesurée descend à C#0,
soit bien en dessous de F1, et monte à C#5, soit au-dessus de D#4. À redéfinir
spécifiquement.

Mesure par registre : non effectuée.

<!-- DEBUT-TRAVAUX-27-10 -->
## Ce que les travaux des 27 et 28/10/2026 disent de cet instrument

### La couleur dépend de la nuance, et ne se lit que jusqu'au médium

F1 du motif d'excitation, notes **pédale + grave + médium** réunies : au-dessus du médium la mesure donne la fondamentale et non une couleur (F1/f0 = 1,0, pente contre f0 de 1,03 au suraigu). Voir `../_REGISTRES-PEDALE.md`.

| Corpus | doux | moyen | fort | doux → fort |
|---|---|---|---|---|
| SOL | 245 Hz | 303 Hz | 309 Hz | **+4,0 dt** |
| VN | 269 Hz | 290 Hz | 282 Hz | **+0,8 dt** |

**Aucune paire utilisable.** Les deux seuls corpus de cet instrument, SOL (`Yan_Adds-Divers`) et VN, sont **la même bibliothèque** — même nombre d'échantillons au sample près, corrélation 0,996. Ils s'accordent de fait à 0,06 demi-ton sur la tessiture basse, et **cela ne compte pas** : c'est la même source comparée à elle-même. Voir la règle de provenance dans `../_CORPUS-CROISES.md`. La couleur de cet instrument reste **non répliquée**, faute de second corpus.

### Dans la table des mélanges

20 paires calculées. **Fusion moyenne : 20 %.** Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Trompette en Ut | 67 % | Clarinette en Mib | 79 % |
| Cor anglais | 47 % | Tuba basse | 72 % |
| Hautbois | 44 % | Clarinette contrebasse en Sib | 71 % |

<!-- FIN-TRAVAUX-27-10 -->

## Observations pour l'orchestration

À compléter. Éléments acquis :

- **Homogénéité du pupitre des tubas, mesurée.** Tuba basse 1 479 Hz contre tuba contrebasse
  1 396 Hz, soit un écart d'un demi-ton ; et tuba basse 987 Hz contre tuba contrebasse
  879 Hz. Les quatre valeurs sont validées indépendamment. L'ancienne étude affirmait cette
  homogénéité par un « Δ = 0 Hz » entre deux F1 à 226 Hz, dans le même bin : la conclusion
  était juste, la preuve ne l'était pas.
- La zone **879 Hz est commune au tuba contrebasse et au trombone basse** (879 Hz,
  exactement), tous deux validés. Convergence précise entre les deux instruments les plus
  graves des cuivres.
- L'« unisson formantique parfait » avec le contrebasson et le tuba basse à 226 Hz est
  écarté (voir `17-tuba-basse.md`). Il subsiste toutefois une correspondance réelle, non
  annoncée celle-là : tuba contrebasse 370 Hz contre contrebasson 329 Hz.
- L'ancienne étude proposait aussi une doublure avec la contrebasse (F1 = 172 Hz) et la
  flûte contrebasse (F1 = 334 Hz) sur des « zones graves /u/ partagées ». À reprendre quand
  les cordes auront été mesurées.

## Graphiques

Aucun à ce stade. Figures prévues dans `../Versions-html-and-docx/media/` :

| Fichier prévu | Contenu |
|---|---|
| `tuba_cb_composite.png` | enveloppe composite — le formant à 370 Hz, positif sur quatre groupes de rang |
| `tubas_pupitre.png` | figure partagée : superposition des deux tubas |
| `tuba_cb_rangs.png` | résidu par groupe de rang à 370 Hz — meilleure illustration du test d'indépendance |

## Journal

- **2026-10-23** — Trois formants retenus (370, 879, 1 396 Hz), aucun rejet.
- **2026-10-23** — Le formant à 370 Hz est le seul des cuivres positif et supérieur à +4 dB
  sur les quatre groupes de rang : cas le plus complet du test d'indépendance.
- **2026-10-23** — Zone 879 Hz identique à celle du trombone basse.
- **2026-10-23** — À vérifier : les anciens CSV donnaient 226 Hz pour les deux tubas, valeur
  identique au bin près. Risque de doublon analogue à celui déjà constaté entre `cor` et
  `horn`.
- **2026-10-23** — L'entrée « tubas » de `registres.md` est inadaptée à cet instrument
  (tessiture mesurée C#0–C#5).
