---
id: protocole
titre: Protocole figé — mesure, réplication et statut des formants
version: 1.3.2
date: 2026-12-04
commit_de_base: 9a6723e
remplace: les critères dispersés dans 00-METHODE.md, _REPLICATION.md et _CORPUS-CROISES.md
---

# Protocole figé — version 1.3.2 (4 décembre 2026)

Ce fichier fixe **toutes** les règles qui produisent un chiffre ou un statut publié. Il fait
foi en cas de désaccord avec un autre document. `00-METHODE.md` garde la justification des
choix ; ce fichier ne dit que **ce qui est appliqué**.

**Règle de gel.** Aucun paramètre ci-dessous ne change sans une nouvelle version de ce
fichier. Chaque version porte une date, la liste des changements, la raison, et une nouvelle
exécution de `Reproduction/reproduire.py`. Un paramètre modifié après avoir vu des données
rend **exploratoire** tout résultat obtenu sur ces données-là : il ne sera confirmé que sur des
données neuves (§ 7).

Le § 1 à § 4 décrivent la chaîne de mesure et de confrontation, constatée dans le code.
Le § 5 (statuts) est **implémenté depuis la v1.1** (`statut_protocole.py`), la marge de
détection (§ 6.3) depuis la v1.2, les sourdines et pupitres (§ 9) depuis la v1.3. La séparation
des trois niveaux de texte (§ 8) est appliquée aux 22 fiches depuis la v1.2 et aux fiches de
variantes depuis la v1.3.2. Reste à faire : la confirmation sur un corpus neuf (§ 7).

---

## 1. Corpus

| Corpus | Provenance | Rôle |
|---|---|---|
| SOL | FullSOL2020 (IRCAM) pour 12 instruments ; **Yan_Adds-Divers (VSL et autres)** pour 10 | corpus de découverte ; porte les fiches |
| ZSamples | propre | réplication |
| Xsamples | propre | réplication |
| VO | propre ; vents accordés au-dessus de La 440, **recalés** (§ 2) | réplication |
| VN | **VSL** | réplication |

- **Règle de provenance.** Le couple (SOL, VN) **ne compte pas** pour un instrument dont la
  fiche vient de `Yan_Adds-Divers` : ce sont les mêmes enregistrements (vérifié au sample près).
- **Contrôle d'identité avant tout nouveau corpus** : empreinte par durée exacte en
  échantillons, confrontée à toutes les banques déjà versées.
- **Configurations exclues** de la réplication : cordes à vide (` corde `), sourdines (`+`),
  piombo, vibrato.
- Les spectres de chaque corpus sont conservés dans `Mesures/<corpus>/` (SOL :
  `Mesures/SOL/spectres/`). Les descripteurs de corpus doivent l'être dans
  `Reproduction/descripteurs/`.

## 2. Mesure (méthode 8) — `formants_lib.py`

| Étape | Paramètre | Valeur |
|---|---|---|
| Lecture | fréquence d'échantillonnage exigée | 44 100 Hz (sinon fichier écarté) |
| Segment | onset | premier point où la RMS sur 10 ms dépasse 20 % de son maximum |
| | début · durée · minimum | onset + 200 ms · 1 500 ms · 250 ms (sinon fichier entier) |
| Spectre | FFT · pas · fenêtre | 4 096 · 2 048 · Hann ; moyenne d'amplitude normalisée, 1 024 bins (10,77 Hz) |
| Accord | recalage | activé **par corpus** (`corriger_accord` dans le descripteur), à décider au contrôle `corpus.py --valider` : obligatoire dès que l'écart médian dépasse **3 cents** (0,2 %). Appliqué ensuite par échantillon (rapport f0 réel / nommé par somme harmonique, accepté entre 0,9 et 1,1) ; formants remis dans le référentiel réel par le rapport médian. Activé aujourd'hui pour VO seul |
| Harmoniques | recherche | maximum à ±2 bins de k·f0 (±3 au-delà du rang 20), k ≤ 90, f < 11 000 Hz ; f0 lu dans le nom de fichier |
| Redressement | résidu local | amplitude − médiane des harmoniques de la même note à **±3/4 d'octave** (`HALFWIN` = 0,75) ; harmonique retenu si sa fenêtre en contient ≥ 3 |
| Enveloppe composite | grille | 1/12 d'octave de 80 à 10 000 Hz ; médiane par bande si ≥ 5 points |
| Candidats | maxima locaux | lissage ±2 bandes ; résidu ≥ **1,0 dB** ; ≥ 5 notes et ≥ 10 points ; < 6 000 Hz ; fusion à moins de 1/3 d'octave ; 4 au plus |

## 3. Verdict d'un candidat dans un corpus

Deux tests, tous deux exigés pour « retenu » :

1. **Indépendance au rang harmonique.** Les harmoniques à ±1/6 d'octave du candidat sont
   coupés au rang médian. Chaque groupe est soumis à un bootstrap **par note** (2 000 tirages,
   graine 20261023) : il passe si la médiane est ≥ 1,0 dB **et** la borne basse à 90 % est > 0.
   Un groupe n'est testable qu'avec ≥ 3 notes et ≥ 5 points.
2. **Robustesse de fenêtre.** Le pic se retrouve à moins de 1/3 d'octave avec `HALFWIN`
   ± 0,25.

| Verdict | Condition |
|---|---|
| `retenu-cr` | deux groupes passent **et** test 2 passe |
| `fragile-cr` | un seul des deux tests passe |
| `rejeté` | aucun ne passe |
| `non mesurable` | moins de deux groupes testables |

Le libellé « retenu » sans suffixe (critère strict du 23/10) n'est plus calculable, car son
code est perdu. **Seule la classe compte** (retenu / fragile / rejeté), et les fiches seront
uniformisées en `-cr` en phase 2.

## 4. Confrontation entre corpus — `statut_formants.py`

- Les valeurs comparées sont les formants **retenus** de chaque corpus.
- **Couple strict** : deux corpus de provenances distinctes à **< 0,5 demi-ton**, soit le
  même point de grille. Les couples sont cherchés sans regroupement préalable, puis les
  centres à moins d'un demi-ton sont fusionnés en une zone.
- **Rattachement** d'une valeur de fiche à une zone : ≤ 1,05 demi-ton.
- Clés d'instrument : `cle()` ; « en Mib » reste distinct de « en Sib » (correction du
  02/12/2026).

---

## 5. Statuts publiés — implémenté (v1.1)

Un formant reçoit **un seul** statut, calculé et jamais rédigé à la main. Le mot **« établi »
est retiré** du vocabulaire publié.

Implémentation : `statut_protocole.py` calcule le statut ; `statut_formants.py` l'écrit dans
l'en-tête de chaque fiche (champ `statut`) avec la route à part (champ `route`), **à chaque
exécution** ; `exporter_csv.py` le reporte dans `Resultats-v7/` (colonnes `statut`, `route`,
`n_replique`, `n_probable`, `n_observe`, `statut_instrument`) ; le site et les figures le
lisent de là. Le calcul **refuse de tourner** si les fichiers de `Validation/` ne portent plus
sur les zones actuelles : tout changement de données impose de relancer les tests de § 6.

| Statut | Règle |
|---|---|
| **Répliqué** | zone réunissant **≥ 3 corpus de provenances distinctes** (règle de provenance appliquée) |
| **Probable** | non répliqué, et **q ≤ 0,10** dans au moins un des tests de § 6 : route A sous N2 ±6 ou sous N2 ±12, ou route B en lecture stricte |
| **Observé** | retenu dans au moins un corpus, sans atteindre « probable ». On précise « dans un corpus » ou « dans deux corpus, non distinguable du hasard ». Ce n'est **pas** une réfutation |

**Statut d'un instrument sans formant retenu dans SOL** (v1.2) :

| Statut | Règle |
|---|---|
| **Observé hors SOL** | au moins un autre corpus retient des candidats, sans accord entre corpus (sinon la zone serait route A et figurerait ci-dessus) |
| **Non détecté** | aucun candidat retenu dans aucun corpus, **et** marge de détection (§ 6.3) **≤ 6 dB** dans SOL **et** dans chaque corpus externe où l'instrument existe ; publié avec son domaine (« aucun formant ≥ m dB entre a et b Hz ») |
| **Indéterminé** | aucun candidat retenu, et marge absente, > 6 dB ou domaine vide dans au moins un corpus |

- Un formant dont l'enveloppe vraie donne **Q < 2** est publié comme **« zone de
  renforcement »**, pas comme « formant », quel que soit son statut.
- **Route B, lecture stricte.** Les analyses LPC et cepstre de mai 2026 forment **une seule
  famille** (même chaîne, mêmes fichiers). La route B **corrobore** un formant ; elle ne
  suffit jamais seule à le rendre « répliqué ».
- **Anches doubles** : pas de corroboration LPC (tâche C4).

## 6. Tests contre le hasard

### 6.1 Route A — `Validation/permutation_5corpus.py`

SOL fixe. Modèle nul N2 : la liste de formants de chaque instrument, dans chaque corpus
externe, est transposée d'un nombre entier de demi-tons tiré dans ±{2…6}. Sensibilité : ±{2…12}.
20 000 tirages, graine 20261202. p par formant :

- **valeur portée par une fiche** : position fixée d'avance par SOL ; test local sur la
  règle de `statut()` ;
- **zone hors SOL** : position choisie après coup ; on mesure la probabilité qu'une zone
  aussi soutenue apparaisse n'importe où pour cet instrument.

Correction de Benjamini-Hochberg sur l'ensemble des zones route A.

### 6.2 Route B — `Validation/route_b_nul.py`

Familles : MAI26 (LPC + cepstre), M12 (cellules « assignables » de la carte vocalique),
LIT (littérature primaire, lignes « Pipeline » exclues). Le test note à note C4 est rapporté
à part. La couverture d'une famille est la part des points de grille du domaine (bandes vues
par ≥ 5 notes) qui ont une valeur à ≤ 1,05 demi-ton. p = probabilité d'avoir au moins autant
de familles concordantes (loi de Poisson-binomiale), avec correction de Benjamini-Hochberg
sur **tous** les formants SOL retenus.

### 6.3 Marge de détection — `Validation/marge_detection.py`

**Domaine exploré** : bandes de la grille où le composite a ≥ 5 notes et ≥ 10 points, avec
leurs deux voisines, sous 6 000 Hz (conditions de `trouver_formants`). Hors de ce domaine,
rien n'est testé et aucune conclusion n'est permise.

**Injection** dans chaque spectre réel d'un renforcement gaussien en log-fréquence, largeur à
mi-hauteur **1/3 d'octave** (sensibilité : 1/6 et 2/3), amplitude au sommet 1, 2, 3, 4, 6, 8,
12 dB, aux positions du domaine **tous les 2 demi-tons**, garde de **4 demi-tons** autour des
formants déjà retenus. Chaîne § 2–3 inchangée, graine 20261023. Détecté = `retenu-cr` à
≤ 1,05 demi-ton. **Marge** = plus petite amplitude détectée dans **≥ 80 %** des positions.
Seuil pour « non détecté » : marge ≤ **6 dB**.

Chaque fiche publie sa ligne de sensibilité (domaine, part détectée à 6 et 12 dB), qui
conditionne aussi la lecture des formants « observés ». Voir `_MARGE-DETECTION.md`.

## 7. Confirmation sur un corpus neuf

Les seuils du § 5 ont été fixés **après** avoir vu les cinq corpus. Ils ne seront confirmés
que sur un sixième, selon cette procédure :

1. **Avant toute mesure**, les prédictions sont enregistrées dans un fichier daté : les
   formants « répliqués » et « probables » de chaque instrument présent dans le nouveau corpus.
2. Contrôle d'identité (§ 1), descripteur conservé, contrôle d'accord (§ 2).
3. Mesure avec le présent protocole, **sans modifier un seul paramètre**.
4. Bilan : part des prédictions retrouvées à < 0,5 demi-ton, confrontée au taux attendu sous
   N2 pour ce corpus.
5. Le résultat est publié tel quel, y compris s'il est négatif.

## 8. Rédaction

Chaque fiche sépare trois niveaux, dans cet ordre et sous trois titres : **Mesure** (statuts
et chiffres, générés), **Interprétation acoustique** (« compatible avec », « suggère »), et
**Hypothèse d'orchestration** (« hypothèse testable » tant qu'aucune écoute contrôlée ne l'a
validée). Les pourcentages de la méthode 12 s'écrivent **« indice acoustique de fusion »**.
Toute fréquence publiée s'accompagne de sa note tempérée, car la résolution est d'un demi-ton.

Tout ce qui est mesuré appartient au niveau **Mesure**, y compris les lignes de preuve
complémentaires (LPC, nuance, carte vocalique, mélanges), qui en sont une sous-partie (v1.3.2).
Dans les fiches de variantes (§ 9), la mesure est générée et les deux autres niveaux sont lus
dans `Scripts/v7-formants-2026/textes_variantes.md`, rédigé ; une variante sans texte reçoit un
renvoi à `_SOURDINES-PUPITRES.md`.

## 9. Sourdines et pupitres — famille séparée (v1.3)

**Données.** 30 configurations mesurées depuis l'audio par
`Scripts/v7-formants-2026/mesurer_variantes.py`, avec la chaîne des § 2–3 sans aucun
changement (correction d'accord de VO comprise) :

- sourdines de SOL (FullSOL2020) ;
- pupitres de cordes de Yan_Adds-Divers (VSL) ;
- sourdines de ZSamples, Xsamples et VO.

Les spectres et les mesures sont dans `Mesures/Variantes/<corpus>/`. Le nom de la
configuration (« Trompette+cup ») est la clé d'appariement entre corpus.

Correspondance des sourdines :

- **sèche** = straight ;
- **piombo** = practice mute = hotel mute ;
- **sourdine** de cordes = con sordino (caoutchouc au violoncelle de ZSamples).

Pour le cor et le tuba de SOL, la sourdine non nommée est une sourdine sèche. **Cor bouché**
(v1.3.1) : à la main dans SOL (`Horn/stopped`) et Xsamples (`stopped`), sourdine de bouché
fermée dans ZSamples (`stop_mute_closed`), seule disponible. Les autres sourdines écartées le
24/10 restent hors étude.

**Famille de tests séparée.** Les zones route A des variantes ne sont **pas** ajoutées à
celles des 22 instruments. Elles sont testées entre elles par
`Validation/variantes_validation.py`, qui reprend `centres_etablis` et `statut` sans les
modifier :

- N2 ±6 et N2 ±12 ;
- graine 20261202 ;
- 5 000 tirages ;
- p local, puis BH sur la famille.

Les statuts des fiches d'instrument restent inchangés.

**Statuts.** On applique ceux du § 5 :

- **répliqué** : ≥ 3 corpus ;
- **probable** : q ≤ 0,10 sous N2 ±6 ou ±12 ;
- **observé** ;
- **probable hors SOL** et **observé hors SOL** pour les zones et les variantes absentes
  de SOL.

S'y ajoute **non retrouvé**, réservé aux variantes. Un formant observé dans SOL est non
retrouvé si les trois conditions suivantes sont réunies :

1. il existe au moins un autre corpus pour cette variante ;
2. aucun de ces corpus ne présente de valeur retenue **ni fragile** (v1.3.1) à ≤ 1,05
   demi-ton ;
3. **chacun** détecte (`retenu-cr` à ≤ 1,05 demi-ton) un renforcement injecté au même
   endroit, selon § 6.3 :
   - gaussienne log-fréquence de 1/3 d'octave ;
   - amplitude égale au résidu mesuré dans SOL, au minimum 2 dB ;
   - fréquence ramenée au référentiel des hauteurs nommées pour VO.

Un formant hors du domaine exploré de l'autre corpus, ou dont l'injection n'est pas détectée,
reste **observé**.

**Comparaison à l'instrument nu.** Elle est descriptive et sans statut. Pour chaque variante
de SOL, les formants de la fiche de l'instrument sont classés en conservés (à ≤ 1,05 demi-ton),
disparus ou apparus.

**Publication.**

- `Scripts/v7-formants-2026/variantes_fiches.py` génère `Instruments/Variantes/<instrument>.md`
  et `Resultats-v7/formants-variantes.csv` ;
- `Scripts/v7-site/fig_variantes.py` produit une figure par variante ;
- `construire_site.py` publie les pages `variantes/` et la synthèse ;
- le texte d'interprétation est dans `_SOURDINES-PUPITRES.md`.

**Résultat à l'application** (v1.3.1, 03/12/2026) :

- 0 répliqué ;
- **3 probables**, tous au trombone ténor : 1 244 Hz avec cup et avec sourdine sèche,
  2 091 Hz avec wah ouvert ;
- **3 probables hors SOL** sous N2 ±12 seulement (q = 0,097) : trompette 2 792 Hz avec cup et
  avec harmon, trombone 2 635 Hz avec cup ;
- 47 observés ;
- **8 non retrouvés**.

Globalement, la famille ne dépasse pas le hasard : 7 zones contre 5,2 attendues
(p = 0,25 sous N2 ±6 ; p = 0,13 sous ±12).

---

## Annexe A — état à l'application du § 5

Calculé le 02/12/2026 avant l'implémentation, puis **retrouvé à l'identique** par la chaîne
générée (v1.1).

| Statut | Formants |
|---|---|
| **Répliqué (3)** | trombone ténor 830 Hz (4 corpus) · basson 1 108 Hz (3) · trombone basse 879 Hz (3) |
| **Probable (5)** | basson 1 974 · clarinette basse 1 244 · trombone basse 1 759 · trompette 4 695 (route A, q ≤ 0,10 sous N2 ±6 seulement) · clarinette en Si♭ 1 567 (route B stricte, q = 0,098) |
| Observé | tous les autres formants retenus |
| Instruments sans formant dans SOL (v1.2) | petite flûte : **indéterminé** (SOL explore 4 demi-tons, ZSamples et VO aucun) · flûte basse et clarinette en Mi♭ : **observé hors SOL** · aucun « non détecté » |

## Annexe B — empreintes (SHA-256, 16 premiers caractères), v1.3.2

| Fichier | Empreinte | |
|---|---|---|
| `Scripts/v7-formants-2026/formants_lib.py` | `934a84dd061bf4a9` | gelé, inchangé depuis 1.0 |
| `Scripts/v7-formants-2026/corpus.py` | `9ef723acdaa84da9` | gelé, inchangé depuis 1.0 |
| `Scripts/v7-formants-2026/statut_formants.py` | `40a40077851e24a3` | |
| `Scripts/v7-formants-2026/statut_protocole.py` | `f90a88c6add1e717` | version affichée 1.3.2 (v1.3.2) |
| `Scripts/v7-formants-2026/exporter_csv.py` | `1eeba39030526ab5` | |
| `Scripts/v7-site/construire_site.py` | `95f4fd93a5f83ba0` | pages `variantes/` (v1.3) ; page de revérification (v1.3.2, suite) |
| `Scripts/v7-site/figures.py` | `9c1d77f7d07f548b` | |
| `Scripts/v7-site/fig_simplifiee.py` | `09a194ef77d289a7` | commentaire de chemin (rangement 04/12) |
| `Etude-Formants/Validation/permutation_5corpus.py` | `113e4e23f094d247` | |
| `Etude-Formants/Validation/route_b_nul.py` | `659cdc3e7c6bb924` | |
| `Etude-Formants/Validation/marge_detection.py` | `521e16ec58ddc051` | nouveau (v1.2) |
| `Etude-Formants/Reproduction/reproduire.py` | `dd14d7c282bb6209` | niveau 2b (v1.3) |
| `Scripts/v7-formants-2026/mesurer_variantes.py` | `908ccffe275af09e` | nouveau (v1.3) ; cor bouché (v1.3.1) |
| `Etude-Formants/Validation/variantes_validation.py` | `49edf4b7a0b31c27` | nouveau (v1.3) ; règle du fragile (v1.3.1) |
| `Scripts/v7-formants-2026/variantes_fiches.py` | `569907163fc18e38` | nouveau (v1.3) ; trois niveaux et descripteurs (v1.3.2) ; libellé du tableau (v1.3.2, suite) |
| `Scripts/v7-formants-2026/textes_variantes.md` | `4caa13b3fe2a5120` | nouveau (v1.3.2) : textes rédigés des variantes ; corrigé (v1.3.2, suite) |
| `Scripts/v7-formants-2026/descripteurs_variantes.py` | `ad481a92e58e988d` | nouveau (v1.3.2) ; à nuance égale (v1.3.2, suite) |
| `Scripts/v7-formants-2026/propager_fiches.py` | `2150ac86e1bd6d74` | lignes de preuve sous « Mesure » (v1.3.2) |
| `Scripts/v7-formants-2026/reverifier_anciennes.py` | `f93895f3c9b6c85c` | nouveau (v1.3.2), hors chaîne des statuts |
| `Scripts/v7-site/fig_variantes.py` | `e839fc6fc44145f3` | nouveau (v1.3) |

**Ordre de la chaîne** : (`corpus.py` → mesures) → `Validation/permutation_5corpus.py`
(`--decalage-max 6`, puis `12 --sortie permutation-5corpus-d12.json`) →
`Validation/route_b_nul.py` → `Validation/marge_detection.py` (spectres SOL + corpus externes
des instruments sans formant dans SOL) → `statut_formants.py --tout --ecrire` → `exporter_csv.py` →
`figures.py` → `fig_simplifiee.py` → `construire_site.py`. Variantes (§ 9) : `mesurer_variantes.py`
→ `Validation/variantes_validation.py` → `variantes_fiches.py` → `fig_variantes.py` (après
`figures.py`, qui réécrit `figures.json`) → `construire_site.py`. Contrôle :
`Reproduction/reproduire.py` (rapport `reproduction-2026-12-04-1654.md` : **REPRODUIT**, niveau
2b compris ; seul écart, un arrondi de 1 Hz déjà connu sur VO / trombone basse). Les fiches des
22 instruments passent ensuite par `propager_fiches.py`.

## Journal

- **1.0 — 2026-12-02.** Première version. Rassemble les règles en vigueur (§ 1–4, constatées
  dans le code) et les décisions du jour : statuts gradués, seuil « répliqué » à ≥ 3 corpus,
  « probable » à q ≤ 0,10, route B en lecture stricte et réduite à la corroboration, retrait
  du mot « établi ». Fondé sur `Reproduction/PHASE-0.md`, `_PERMUTATION-5-CORPUS.md` et
  `_ROUTE-B-NUL.md`.
- **1.1 — 2026-12-02.** § 5 implémenté et appliqué : 3 répliqués, 5 probables, 48 observés,
  3 instruments indéterminés, conforme à l'annexe A. En chemin, trois défauts corrigés :
  (1) le statut d'un formant n'était écrit que s'il manquait, donc jamais révisé — il est
  désormais toujours recalculé ; (2) le lecteur d'en-tête du CSV et du site prenait les dièses
  pour des commentaires (`A#1–D#5` → `A`) : 11 tessitures tronquées sur 22 ; (3) les zones hors
  SOL étaient calculées par une copie de la règle dans `exporter_csv.py`, remplacée par la
  règle elle-même. Verdicts uniformisés en `-cr`. Site : statuts gradués, trois pages de
  synthèse ajoutées (protocole, deux tests contre le hasard), page des convergences refaite —
  **aucun unisson formantique ne subsiste** ; seule région partagée entre formants validés :
  trombone ténor 830 Hz et trombone basse 879 Hz (un demi-ton).
- **1.2 — 2026-12-02.** § 6.3 construit et appliqué (`marge_detection.py`). Constats : la
  méthode n'explore qu'entre un plancher (3 à 6 × f0_min) et 6 kHz, soit 4 demi-tons pour la
  petite flûte dans SOL et aucun dans ZSamples et VO ; sensibilité médiane 42 % à 6 dB,
  79 % à 12 dB. Statuts d'instrument ajoutés au § 5 : « observé hors SOL », « non
  détecté » (marge ≤ 6 dB partout), « indéterminé ». La petite flûte, présentée jusqu'ici
  comme « résultat négatif répliqué », devient **indéterminée**. Ligne de sensibilité dans
  chaque fiche ; colonnes `domaine_min_hz`, `domaine_max_hz`, `detection_6db`, `marge_db`
  dans `instruments-v7.csv`.
- **1.2 (suite) — 2026-12-02.** § 8 appliqué : les 22 fiches et `_CHAPITRE-SYNTHESE.md` sont
  réécrits en trois niveaux (mesure, interprétation acoustique, hypothèse d'orchestration),
  au vocabulaire du protocole. Les autres journaux `_*.md` portent l'avertissement généré par
  `Scripts/v7-formants-2026/avertir_journaux.py`. `propager_fiches.py` lit désormais le statut
  dans `Resultats-v7/`. Version antérieure des textes : commit `14d82d7`.
- **1.3 — 2026-12-02.** § 9 ajouté et appliqué : les **sourdines et les pupitres**.
  - **Mesure.** 29 configurations ont été mesurées depuis l'audio dans SOL, ZSamples, Xsamples
    et VO, avec la chaîne inchangée. Les sourdines de Xsamples et de VO n'avaient jamais été
    lues.
  - **Tests.** Les variantes forment une famille de tests séparée : N2 ±6/±12, puis BH.
  - **Nouveau statut, « non retrouvé ».** Il s'applique à un formant absent de l'autre
    exemplaire alors que celui-ci l'aurait détecté, ce que vérifie une injection à la force
    mesurée dans SOL.
  - **Résultat.** 3 probables (trombone ténor), 3 probables hors SOL, 44 observés, 8 non
    retrouvés. Globalement, la famille ne dépasse pas le hasard.
  - **Ce qui ne change pas.** Les statuts des 22 instruments sont intacts.
  - **Publication.** Fiches générées dans `Instruments/Variantes/`, chapitre
    `_SOURDINES-PUPITRES.md`, CSV `formants-variantes.csv`, une figure par variante, section
    « Sourdines et pupitres » du site. `reproduire.py` contrôle la chaîne : niveau 2b,
    REPRODUIT.
  - **Archive.** Les anciennes mesures restent en place comme archive, hors de la chaîne :
    `Mesures/SOL/variantes-*.json` du 23/10 et `Mesures/ZSamples/*+*.json` du 24/10.
- **1.3.1 — 2026-12-03.** Le **cor bouché** est ajouté au § 9, à la demande de Yan Maresz :
  SOL, Xsamples (à la main) et ZSamples (sourdine de bouché). La règle « non retrouvé » est
  resserrée : un candidat **fragile** au même point dans l'autre corpus l'interdit. Ce
  resserrement ne change aucun des 8 cas de la v1.3 ; il concerne le 2 487 Hz du cor bouché,
  qui reste observé. Famille relancée (30 variantes) : aucun statut existant ne change, les q
  bougent au millième (BH sur une famille plus grande).
- **1.3.2 — 2026-12-04.** Rédaction (§ 8) achevée, à la demande de Yan Maresz. **Aucune règle de
  mesure ni de statut ne change** : `formants-variantes.csv`, `formants-v7.csv` et
  `instruments-v7.csv` sont identiques.
  - **22 fiches.** Le bloc « Lignes de preuve complémentaires » était un quatrième titre `##`
    entre la mesure et l'interprétation. Il devient une sous-partie de « Mesure »
    (`propager_fiches.py`). L'en-tête de statut affiche la version courante du protocole.
  - **Fiches de variantes.** Chaque variante a désormais ses trois niveaux. La mesure gagne un
    tableau de descripteurs globaux, nu → variante (`descripteurs_variantes.py`). La phrase
    interprétative qui suivait les formants « non retrouvés » quitte la mesure. Interprétation
    et hypothèse : `textes_variantes.md`.
  - **Revérification** de trois conclusions de l'ancienne étude (zone /o/–/ɑ/, « triple
    convergence » de la clarinette, harmon du trombone) : `_REVERIFICATION-ANCIENNES.md`,
    `reverifier_anciennes.py`. Hors chaîne des statuts.
- **1.3.2 (suite) — 2026-12-04.** Relecture du jour. Aucune règle de mesure ni de statut ne
  change.
  - **Correction de méthode.** `descripteurs_variantes.py` comparait l'instrument nu et la
    variante note par note, nuances moyennées en amplitude. Le ff dominait donc la référence,
    face à des variantes souvent enregistrées en mf seulement. La comparaison se fait désormais
    **à nuance égale**, par couple note × nuance.
  - **Ce qui change.** Les valeurs des tableaux de descripteurs changent. Cinq comparaisons
    disparaissent faute de nuance commune : le tuba avec sourdine dans SOL et quatre pupitres.
    Trois verdicts secondaires de `_REVERIFICATION-ANCIENNES.md` § 3 changent ; ses conclusions
    tiennent.
  - **Textes corrigés** dans `textes_variantes.md`, là où ils ne suivaient plus les nouvelles
    valeurs. En chemin, une erreur de fait est corrigée : la contrebasse avec piombo de
    ZSamples retient 783, 1 759 et 2 487 Hz, et non « aucun ».
  - **Site.** Page « Trois conclusions de l'ancienne étude, revérifiées » ajoutée, site
    reconstruit.
- **Rangement — 2026-12-04.** Les dossiers de l'étude antérieure (v1 à v6, « travail fall
  2026 », audits, conversations) sont déplacés dans `Historique/` (voir son `LISEZMOI.md`).
  Aucun n'était lu par la chaîne. L'Action manuelle `build.yml`, qui reconstruisait le docx v6,
  y est rangée aussi. Chemins mis à jour dans les textes ; seul un commentaire change dans
  `fig_simplifiee.py`.
