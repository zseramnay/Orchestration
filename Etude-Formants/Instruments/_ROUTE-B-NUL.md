---
id: route-b-nul
titre: La route B dépasse-t-elle le hasard ?
date: 2026-12-02
script: Validation/route_b_nul.py
donnees: Validation/route-b-nul.json · route-b-nul.log
---

# La route B dépasse-t-elle le hasard ?

> **À lire avec** `_PERMUTATION-5-CORPUS.md` (même question pour la route A),
> `_REPLICATION.md` (définition des deux routes) et `_APPARIEMENT-LPC.md` (tâche C4).

## La question

Selon la route B, un formant SOL est corroboré quand **au moins deux familles de méthodes**,
sans étape commune avec la méthode 8, placent une valeur à ≤ 1 demi-ton. Chaque famille
propose plusieurs valeurs par instrument, et la route B retient la meilleure. Il faut donc
savoir à quelle fréquence le hasard suffit à « tomber juste ».

## Les familles, telles qu'elles existent dans le dépôt

| Famille | Valeurs par instrument | Source |
|---|---|---|
| LPC26 | médianes lpc_F1, lpc_F2 (parfois F3) | `Analyses_formants-mai26/*.txt` |
| CEP26 | médianes du premier pic cepstral aux ordres 40, 80 et 160 | idem |
| M12 | F1 et F2 de chaque cellule « assignable » de la carte vocalique (jusqu'à 12) | `Mesures/SOL/carte-vocalique-SOL-2026-10-27.json` |
| LIT | Backus, Giesler, Meyer… (lignes « Pipeline » exclues) | `Analyses_formants-mai26/*.txt` |
| C4 | test note à note : rang de fc parmi ses fréquences témoins | `Mesures/Appariement-LPC/` |

Une ambiguïté de la règle se pose ici. **LPC26 et CEP26 viennent de la même chaîne** (mai 2026,
mêmes fichiers, même segment), et c'est la chaîne abandonnée en octobre. La lecture large les
compte comme deux familles, ce que faisait `_REPLICATION.md`. La lecture stricte n'en fait
qu'une. Les deux lectures sont calculées.

## Le modèle nul

On reprend la logique de la tâche C4. Pour chaque instrument et chaque famille, on calcule la
**couverture** *h* : la part des points de la grille au demi-ton, dans le domaine de
l'instrument (bandes de la méthode 8 vues par ≥ 5 notes), qui ont une valeur de la famille à
≤ 1,05 demi-ton. *h* est la probabilité de concordance pour un emplacement pris au hasard.

Sous le nul, les familles sont supposées indépendantes. La p-valeur est alors la probabilité
d'obtenir au moins autant de familles concordantes qu'observé (loi de Poisson-binomiale). Les
49 formants SOL retenus sont **tous** testés, et la correction de Benjamini-Hochberg porte sur
les 49, pas seulement sur ceux qui ont passé la route B. Sinon, on corrigerait après avoir
sélectionné les candidats.

Couverture moyenne, donc chance de concordance par famille : LPC26 **8 %**, CEP26 **8 %**,
M12 **15 %**, LIT **1 %**.

## Résultat

| | Observé | Attendu au hasard |
|---|---|---|
| Route B, lecture large | 5 formants | 1,1 |
| Route B, lecture stricte | 3 formants | 0,8 |

**Comme ensemble, la route B dépasse le hasard. Aucun formant ne le dépasse individuellement**
une fois les 49 tests pris en compte.

| Formant | Statut A | Familles concordantes | p | q (49 tests) | C4 |
|---|---|---|---|---|---|
| Clarinette en Si♭ **1 567 Hz** | 1 corpus | CEP26 1 636 · LIT 1 500 · M12 1 498 | 0,004 | 0,10 (strict 0,10) | 29ᵉ centile |
| Tuba contrebasse 370 Hz | indéterminé | LPC26 384 · CEP26 366 | 0,004 | 0,10 (strict 0,92) | — |
| Contrebasse 1 396 Hz | indéterminé | LPC26 1 364 · CEP26 1 389 | 0,020 | 0,33 (strict 0,92) | — |
| Violoncelle 1 108 Hz | route A | CEP26 1 109 · M12 1 112 | 0,033 | 0,41 (strict 0,61) | 68ᵉ |
| Basson 554 Hz | 1 corpus | CEP26 538 · M12 554 | 0,052 | 0,51 (strict 0,74) | 0ᵉ — anche double |

Deux de ces cinq formants (tuba contrebasse 370, contrebasse 1 396) **ne passent la route B
qu'en comptant LPC et cepstre de mai26 comme deux familles**. En lecture stricte, ils n'ont
plus qu'une famille.

## Ce que deviennent les formants présentés comme route B dans `_REPLICATION.md`

| Formant | Corroboration annoncée | Avec les données actuelles |
|---|---|---|
| Violon 2 348 Hz | cep-80 · LPC · M12 2 136 · littérature | **une seule famille** (CEP26 à 2 326). LPC 2 179 est à 1,3 demi-ton ; la cellule M12 « aigu fort » est désormais HORS ESPACE (carte refaite le 27/10, tâche C3) ; aucune valeur de littérature n'est chiffrée dans le fichier |
| Alto 2 091 Hz | cep-160 · M12 2 161 | **une seule famille** (CEP26). La carte du 27/10 ne donne plus de F2 au-dessus de 1 801 Hz pour l'alto |
| Violoncelle 1 108 Hz | cep-160 · M12 1 079 | **tient** (CEP26 1 109, M12 1 112), q = 0,41 |
| Basson 554 Hz | cep-80 · M12 · littérature | CEP26 et M12 tiennent. Littérature (470–500 Hz) à 1,7 demi-ton et plus. q = 0,51, LPC note à note nul (anche double) |
| Cor anglais 2 216 Hz | LPC F2 2 312 | une seule famille, ce qui était déjà dit |
| Clarinette en Si♭ 3 517 Hz | LPC F3 3 625 | **aucune valeur LPC F3 dans le fichier mai26 actuel** (seulement F1 1 126 et F2 2 748). Source de la valeur à retrouver. C4 : 74ᵉ centile |

La route B des 24–27/10 a été évaluée sur une carte vocalique qui a changé depuis, et avec des
appariements faits à la main. Refaite mécaniquement, elle en garde deux sur six.

## Pourquoi la route B est faible par construction

- **Chaque famille est une courte liste de médianes globales.** Trois ou quatre valeurs sur un
  domaine de 31 à 76 demi-tons couvrent 8 à 15 % de ce domaine. Exiger deux familles sur
  quatre laisse 2 à 5 % de chance par formant, et sur 49 formants, environ un succès attendu
  par hasard.
- **La méthode 12 ne dépasse pas 2 209 Hz** dans ses cellules assignables (limite de l'espace vocalique). Les
  formants aigus ne peuvent donc jamais obtenir deux familles. La route B les exclut sans les
  avoir testés.
- **Le seul test note à note (C4) est mal armé pour un verdict par formant.** Avec 13 à 52
  témoins, sa p-valeur ne descend pas sous 0,02–0,07. Il ne couvre que SOL, et il est nul pour
  les anches doubles.
- **Les médianes favorisent les régions énergétiques**, là où se trouvent aussi les formants.
  Une couverture uniforme sur le domaine sous-estime donc le hasard : les p ci-dessus sont
  plutôt **optimistes**.

## Conséquences

1. **La route B ne peut pas établir un formant à elle seule** dans son état actuel. Elle peut
   départager un cas limite de la route A, mais pas remplacer la réplication entre corpus.
2. **Les deux routes réunies.** Seuls les trois formants route A à ≥ 3 corpus résistent aux
   tests : trombone ténor 830 Hz, basson 1 108 Hz, trombone basse 879 Hz. Viennent ensuite,
   comme **probables** : basson 1 974, clarinette basse 1 244 et trombone basse 1 759 (route A,
   selon le modèle nul), puis clarinette en Si♭ 1 567 Hz (route B, q = 0,10, trois familles
   dont la littérature). Le violoncelle 1 108 Hz est un cas à part : il a deux lignes de preuve
   indépendantes (route A, 2 corpus ; route B, 2 familles), aucune concluante seule. Il mérite
   une combinaison formelle des deux.
3. **Pour que la route B devienne un vrai test**, il faudrait des valeurs note à note pour
   chaque famille et les corpus externes, comme C4 l'a fait pour le LPC sur SOL. Il faudrait
   aussi un modèle nul apparié au contenu spectral de la note (la leçon de C4).
4. **Le cas des anches doubles est sans issue.** La route B leur est refusée (LPC), et seul le
   basson 1 108 Hz y tient par la route A. Le hautbois, le cor anglais et le contrebasson
   n'ont aucun formant qui résiste.

## Limites

- Indépendance des familles supposée sous le nul. Or M12 et les médianes de mai26 portent sur
  les mêmes échantillons SOL : la corrélation possible rend les p **optimistes**.
- Tolérance de 1,05 demi-ton, reprise de la règle, et non choisie ici.
- La couverture est calculée sur le domaine de la méthode 8 : une valeur de famille hors de ce
  domaine ne compte pas.
