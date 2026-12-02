---
id: phase-0
titre: Phase 0 — reproductibilité de la chaîne v7
date: 2026-12-02
commit: e8a8477
---

# Phase 0 — la chaîne v7 est-elle reproductible ?

Suite de l'audit externe (`Audit.md`, point 6) et de sa relecture : avant de figer un
protocole ou de réécrire les fiches, vérifier qu'on sait **régénérer les chiffres publiés**
depuis ce que contient le dépôt.

Outil : `Reproduction/reproduire.py`. Il ne touche pas au dépôt : il recopie scripts et
données dans un espace temporaire, relance la chaîne, compare. Rapports datés dans
`Reproduction/rapports/`.

## Résultat en une ligne

> **Toute la chaîne v7 se reproduit depuis les WAV.** Les 22 fiches se retrouvent
> exactement (fréquences, classes, résidus à 0,01 dB, nombre de notes), le CSV publié
> au caractère près, les quatre corpus externes à un arrondi de 1 Hz près. Les spectres
> SOL, perdus avec `~/work/out`, ont été régénérés et versés dans `Mesures/SOL/spectres/`.
> Seul écart trouvé : un **bogue de clé** qui mélangeait la clarinette en Mi♭ et la
> clarinette en Si♭ dans le statut publié — corrigé.

## Les trois niveaux

| Niveau | Chaîne | Résultat |
|---|---|---|
| 1 — statut | fiches + `Mesures/*.json` + `Largeurs/Comparaison/*.csv` → `statut_formants.py` → `exporter_csv.py` | `formants-v7.csv` et `instruments-v7.csv` **identiques**. Deux fiches réécrites différemment (clarinettes, voir plus bas) |
| 2 — corpus externes | `Mesures/{ZSamples,Xsamples,VO,VN}/*.spectres.txt` → `formants_lib.mesurer()` | 57 configurations, **1 écart** : VO trombone basse 890 → 889 Hz (arrondi de la correction d'accord, sans effet de statut) |
| 2bis — WAV → spectre | `corpus.py --mesurer`, descripteur reconstruit | Xsamples basson : **132 spectres identiques au bit près**. Descripteur conservé dans `Reproduction/descripteurs/` |
| 3 — SOL | WAV de `FullSOL2020/` et `Yan_Adds-Divers/` (`~/kDrive/Samples/Orchidea-dbs/OrchideaSOL_and_friends`) → spectres → méthode 8 → comparaison aux en-têtes YAML des fiches | **22 / 22 identiques** : mêmes formants, même classe, résidu à 0,01 dB, même nombre de notes, même nombre de WAV (3 317). Rapport `rapports/reproduction-2026-12-02-0840.md` |

Une nuance sur les verdicts : `formants_lib.verdict()` ne produit que `retenu-cr` /
`fragile-cr`. Les fiches portent encore « retenu » sans suffixe pour les formants qui
passaient aussi le critère strict du 23/10, calculé par `~/work/analyse.py`, perdu. Cette
distinction n'est plus recalculable ; la comparaison porte sur la classe (retenu /
fragile). À trancher en phase 1 : soit réimplémenter le critère strict, soit l'abandonner
et uniformiser en `-cr`.

## Constat 1 — le bogue Mi♭ / Si♭

`slug()`, dans `statut_formants.py` **et** `exporter_csv.py`, retire « en Sib / en Mib /
en Fa / en Ut » pour apparier les noms entre corpus. Pour le cor et la trompette, c'est
voulu. Pour les clarinettes, « Clarinette en Sib » et « Clarinette en Mib » deviennent la
même clé `clarinette`, et la dernière lue écrase l'autre :

- dans les quatre corpus externes, le fichier Si♭ est lu après le Mi♭ (ordre alphabétique)
  et l'écrase. **La clarinette Mi♭ est donc confrontée aux mesures de la Si♭** ;
- côté fiches, l'ordre dépend du système de fichiers : relancer le script peut attribuer
  à la Si♭ la provenance de la Mi♭, ou l'inverse. C'est pour cela que la relance réécrit
  les deux fiches.

Effets dans ce qui est publié aujourd'hui (CSV et page `bois/09-clarinette-mib.html`) :

| Champ | Publié | Correct |
|---|---|---|
| Provenance de la clarinette Mi♭ | IRCAM (FullSOL2020) | **VSL** — `Yan_Adds-Divers/Winds/Clarinet-Eb` |
| 3 320 Hz, corpus | SOL + ZSamples (2) | **SOL seul** (1) — le ZSamples était celui de la Si♭ |
| ρ ZSamples / Xsamples / VO | 1,0 / 0,68 / 0,82 | **absents** — ce sont ceux de la Si♭ |

Les décomptes globaux ne bougent pas (23 route A, 14 indéterminés, 19 « 1 corpus ») : le
seul candidat de la Mi♭ est `fragile-cr`, hors décompte.

Correction testée sur copie (`reproduire.py --corriger-mib`) : garder « mib » dans la clé,
et remettre `provenance: VSL` dans l'en-tête de `09-clarinette-mib.md`. Le script n'écrit ce
champ que s'il est absent, de sorte qu'une valeur fausse y reste indéfiniment.
`Scripts/v7-site/figures.py` n'est pas touché : il apparie sans préfixe, précisément pour
éviter cette confusion.

**Appliqué le 2026-12-02** : `slug()` corrigé dans les deux scripts, `provenance: VSL`
dans la fiche 09, fiches et `Resultats-v7/` régénérés. Sur le site, seules la page
`bois/09-clarinette-mib.html` (provenance ×2) et la ligne Mi♭ de `index.html` (provenance,
ρ réduit à 0,68) changent ; elles ont été corrigées à la main, après vérification par deux
constructions de `construire_site.py` (données avant / après) qu'aucune autre page ne
bouge. Le site complet n'a pas été reconstruit (figures et `patch_*` hors chaîne).
`reproduire.py` donne désormais **REPRODUIT** (`rapports/reproduction-2026-12-02-0935.md`).

Deuxième effet du même mécanisme : `confrontation_lpc_enveloppe.csv` écrit
« Clarinette Sib » (sans « en »), clé `clarinettesib`, qui ne correspond à aucune fiche.
La localisation de la clarinette Si♭ à 3 517 Hz (Q = 6,2, `PLANCHER`) n'est donc jamais
reportée. Plus largement, seuls **8 formants sur 65** ont une localisation renseignée.

## Constat 2 — ce qui a été perdu avec `~/work`

Douze scripts de `Scripts/v7-formants-2026/` lisent `~/work/out` ou `~/work/analyse.py`.
Ce répertoire appartenait à l'espace de travail d'une session antérieure et n'existe plus.

| Perte | Conséquence | Remède |
|---|---|---|
| `~/work/out/*.txt` — spectres SOL des 22 instruments | Dix scripts d'analyse dérivée ne tournent plus côté SOL (C1 à C10 : appariement LPC, Benade, fenêtre, mélanges, pédale, caisse, migration, règle f0, carte vocalique) | **Fait** : régénérés depuis les WAV et versés dans `Mesures/SOL/spectres/` (22 fichiers, 40 Mo, nommés comme les fiches). Reste à rebrancher les dix scripts dessus |
| `~/work/analyse.py` | `critere_assoupli.py` et `analyse_variantes.py` sont morts | Rien à restaurer : le critère assoupli est réimplémenté dans `formants_lib.verdict()` (graine 20261023). Déplacer les deux scripts dans `Archives/scripts-morts/` |
| Descripteurs de corpus (`/tmp/d.json`) | Les spectres ZSamples, Xsamples, VO, VN ne sont reproductibles que depuis les `.spectres.txt` du dépôt, pas depuis les WAV | Reconstruire et conserver les quatre descripteurs dans `Reproduction/descripteurs/` (fait pour Xsamples basson ; méthode validée) |
| Producteur de `Largeurs/Comparaison/*.csv` | `rho_par_corpus.csv`, `confrontation_lpc_enveloppe.csv` et `controle_resolution.csv` n'ont **aucun script producteur dans le dépôt**. `rho_par_corpus.csv` n'a pas de ligne pour la clarinette Mi♭ | Retrouver ou réécrire le script, puis le brancher sur `Mesures/` |

Également : `regenerer.py` documente une option `--sol` qui n'est pas implémentée. Et les
enveloppes SOL des figures du site viennent des lots `Mesures/SOL/mesures-*-2026-10-23.json`,
eux non régénérables sans les WAV.

## Ce qui est acquis

- Le statut publié se déduit mécaniquement des fichiers du dépôt : pas de valeur saisie à la main.
- `formants_lib.py` est autonome, déterministe (graine fixée) et redonne les mesures
  externes à l'identique.
- Le passage WAV → spectre est déterministe.

## Pour finir la phase 0

1. ~~Régénérer les spectres SOL depuis les WAV~~ — fait, 22 / 22 identiques.
2. ~~Correction Mi♭~~ — appliquée ; reste à commiter et pousser.
3. Brancher les dix scripts dérivés sur `Mesures/SOL/spectres/` au lieu de `~/work/out`
   (table de correspondance des anciens noms à reconstruire : les scripts y cherchaient
   `NOMS[instrument] + '.txt'`).
4. Reconstruire les trois autres descripteurs de corpus et le producteur de
   `Largeurs/Comparaison/`.
5. Tag `v7.0-gel` une fois `reproduire.py --sol` sans écart.
