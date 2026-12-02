---
id: protocole
titre: Protocole figé — mesure, réplication et statut des formants
version: 1.1
date: 2026-12-02
commit_de_base: 9a6723e
remplace: les critères dispersés dans 00-METHODE.md, _REPLICATION.md et _CORPUS-CROISES.md
---

# Protocole figé — version 1.1 (2 décembre 2026)

Ce fichier fixe **toutes** les règles qui produisent un chiffre ou un statut publié. Il fait
foi en cas de désaccord avec un autre document. `00-METHODE.md` garde la justification des
choix ; ce fichier ne dit que **ce qui est appliqué**.

**Règle de gel.** Aucun paramètre ci-dessous ne change sans une nouvelle version de ce
fichier. Chaque version porte une date, la liste des changements, la raison, et une nouvelle
exécution de `Reproduction/reproduire.py`. Un paramètre modifié après avoir vu des données
rend **exploratoire** tout résultat obtenu sur ces données-là : il ne sera confirmé que sur des
données neuves (§ 7).

Le § 1 à § 4 décrivent la chaîne de mesure et de confrontation, constatée dans le code.
Le § 5 (statuts) est **implémenté depuis la v1.1** (`statut_protocole.py`). Restent à faire :
la marge de détection (§ 6.3), la confirmation sur un corpus neuf (§ 7) et la séparation des
trois niveaux de texte dans les fiches (§ 8).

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
| **Non détecté** | aucun candidat retenu dans aucun corpus, **et** une marge de détection mesurée (§ 6.3) qui montre que le protocole aurait vu un formant d'amplitude donnée |
| **Indéterminé** | aucun candidat retenu, mais marge de détection non mesurée ou insuffisante ; ou verdicts `non mesurable` |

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

### 6.3 Marge de détection — à construire

Pour chaque instrument « sans formant », on injecte dans les spectres réels un pic synthétique
d'amplitude et de largeur données, à plusieurs fréquences du domaine, puis on applique les § 2
et § 3. La marge est la plus petite amplitude retenue dans ≥ 80 % des positions. Tant qu'elle
n'est pas mesurée, le statut reste « indéterminé ».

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

---

## Annexe A — état à l'application du § 5

Calculé le 02/12/2026 avant l'implémentation, puis **retrouvé à l'identique** par la chaîne
générée (v1.1).

| Statut | Formants |
|---|---|
| **Répliqué (3)** | trombone ténor 830 Hz (4 corpus) · basson 1 108 Hz (3) · trombone basse 879 Hz (3) |
| **Probable (5)** | basson 1 974 · clarinette basse 1 244 · trombone basse 1 759 · trompette 4 695 (route A, q ≤ 0,10 sous N2 ±6 seulement) · clarinette en Si♭ 1 567 (route B stricte, q = 0,098) |
| Observé | tous les autres formants retenus |
| Indéterminé | instruments sans formant retenu, en attendant § 6.3 |

## Annexe B — empreintes (SHA-256, 16 premiers caractères), v1.1

| Fichier | Empreinte | |
|---|---|---|
| `Scripts/v7-formants-2026/formants_lib.py` | `934a84dd061bf4a9` | gelé, inchangé depuis 1.0 |
| `Scripts/v7-formants-2026/corpus.py` | `9ef723acdaa84da9` | gelé, inchangé depuis 1.0 |
| `Scripts/v7-formants-2026/statut_formants.py` | `ec17d2059cb77f5a` | |
| `Scripts/v7-formants-2026/statut_protocole.py` | `d62219beca2a8b38` | nouveau |
| `Scripts/v7-formants-2026/exporter_csv.py` | `fa1989588476d932` | |
| `Scripts/v7-site/construire_site.py` | `beaf10df8f5d3c3b` | |
| `Scripts/v7-site/figures.py` | `02da4c5af21f279e` | |
| `Scripts/v7-site/fig_simplifiee.py` | `fac77aa7b65d4fa6` | |
| `Etude-Formants/Validation/permutation_5corpus.py` | `113e4e23f094d247` | |
| `Etude-Formants/Validation/route_b_nul.py` | `659cdc3e7c6bb924` | |
| `Etude-Formants/Reproduction/reproduire.py` | `45f18f13f8e54117` | |

**Ordre de la chaîne** : (`corpus.py` → mesures) → `Validation/permutation_5corpus.py`
(`--decalage-max 6`, puis `12 --sortie permutation-5corpus-d12.json`) →
`Validation/route_b_nul.py` → `statut_formants.py --tout --ecrire` → `exporter_csv.py` →
`figures.py` → `fig_simplifiee.py` → `construire_site.py`. Contrôle :
`Reproduction/reproduire.py` (rapport du 02/12/2026 à 11:10 : **REPRODUIT**).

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
