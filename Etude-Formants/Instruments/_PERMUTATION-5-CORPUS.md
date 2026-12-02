---
id: permutation-5-corpus
titre: La route A à cinq corpus dépasse-t-elle le hasard ?
date: 2026-12-02
script: Validation/permutation_5corpus.py
donnees: Validation/permutation-5corpus.json · permutation-5corpus-d12.json
---

# La route A à cinq corpus dépasse-t-elle le hasard ?

> **À lire avec** `_REPLICATION.md` (test du 24/10, à deux corpus) et `_CORPUS-CROISES.md`
> (les 23 formants route A).

## Pourquoi ce test

Le test de permutation de `_REPLICATION.md` a été fait à **deux** corpus. La route A actuelle
demande qu'**au moins un couple** de corpus de provenances distinctes, parmi cinq, place la
valeur au même point de grille (< 0,5 demi-ton). Avec cinq corpus, il y a jusqu'à dix couples
possibles par formant, donc beaucoup plus d'occasions de coïncidence. Les 23 formants publiés
n'avaient jamais été confrontés à cette multiplicité.

## Méthode

Le comptage reprend **les fonctions mêmes du pipeline** (`statut_formants.charger_corpus`,
`centres_etablis`, `statut`), importées et non recopiées. Il retrouve les 23 publiés :
16 portés par une fiche, 7 hors SOL.

SOL reste fixe. Les quatre corpus externes sont soumis à deux modèles nuls, avec 20 000
tirages chacun et la graine 20261202 :

- **N1, instruments mélangés.** C'est le test du 24/10 étendu à cinq corpus. Il est trop
  facile à battre : un tuba ne peut pas coïncider avec une petite flûte.
- **N2, transposition (modèle de référence).** Les formants de chaque instrument, dans chaque
  corpus, sont décalés d'un nombre entier de demi-tons tiré dans ±{2…6}. Le nombre de formants,
  leurs écarts, le registre et l'alignement sur la grille sont conservés. C'est le témoin déjà
  utilisé pour la carte vocalique. Sensibilité : ±{2…12}.

Pour les p-valeurs **par formant**, on distingue deux cas :

- **Formant porté par une fiche.** L'emplacement est fixé d'avance par SOL. L'événement nul
  est que `statut()` donne « route A » avec une zone d'au moins autant de corpus.
- **Zone hors SOL.** L'emplacement a été retenu *parce qu'*une coïncidence s'y trouvait. Un
  test à cet endroit précis serait un test après coup, ce qui fausse le résultat (biais de
  balayage). L'événement nul est donc qu'une zone hors SOL au moins aussi soutenue apparaisse
  **n'importe où** pour cet instrument.

Les p-valeurs sont ensuite corrigées par Benjamini-Hochberg sur les 23 tests.

## Résultat d'ensemble

| Modèle | Observé | Nul : moyenne · IC 95 % | p | Part fortuite estimée |
|---|---|---|---|---|
| N1 mélange | 23 | 8,1 · [3, 13] | < 0,0001 | 35 % |
| **N2 transposition ±6** | **23** | **10,6 · [6, 16]** | **< 0,0001** | **46 %** |
| N2 transposition ±12 | 23 | 9,8 · [5, 15] | < 0,0001 | 43 % |
| ≥ 3 corpus, N2 ±6 | 3 | 0,52 · [0, 2] | 0,012 | 17 % |
| ≥ 3 corpus, N2 ±12 | 3 | 0,42 · [0, 2] | 0,006 | 14 % |

On retrouve la même conclusion que le 24/10, à une échelle plus grande. **L'ensemble est
établi, mais ses éléments ne le sont pas tous.** Aucun tirage nul n'atteint 23. En revanche,
le hasard en produit environ **dix**, si bien qu'à peu près la moitié des 23 peut être
fortuite, sans qu'on sache lesquels. Les zones hors SOL sont à peine au-dessus du hasard :
7 observées, 4,7 attendues sous N2.

## Formant par formant

| Formant | Corpus | q (N2 ±6) | q (N2 ±12) | Lecture |
|---|---|---|---|---|
| **Trombone ténor 830 Hz** | 4 — SOL + VO + Xsamples + ZSamples | < 0,001 | 0,001 | **répliqué** |
| **Basson 1 108 Hz** | 3 — SOL + Xsamples + ZSamples | < 0,001 | 0,018 | **répliqué** |
| **Trombone basse 879 Hz** | 3 — SOL + VO + ZSamples | < 0,001 | 0,018 | **répliqué** |
| Basson 1 974 Hz | 2 — SOL + ZSamples | < 0,001 | 0,29 | dépend du modèle nul |
| Clarinette basse 1 244 Hz | 2 — SOL + Xsamples | < 0,001 | 0,25 | dépend du modèle nul |
| Trombone basse 1 759 Hz (couple VO + ZSamples à 1 669) | 2 | < 0,001 | 0,25 | dépend du modèle nul |
| Trompette 4 695 Hz (couple VN + Xsamples à 4 974) | 2 | 0,067 | 0,25 | non concluant |
| Les 16 autres, dont les 7 zones hors SOL | 2 | 0,21 à 0,42 | 0,25 à 0,35 | **non distinguables du hasard** |

Parmi ces 16 figurent des formants mis en avant jusqu'ici : **clarinette en Si♭ 3 517 Hz**
(q = 0,21), **contrebasse 2 635 Hz** (0,21), **trompette 2 792 Hz** (0,21), **cor 2 216 Hz**
(0,21), **violoncelle 1 108 et 3 948 Hz**, **violon 2 216 Hz**.

Pourquoi les accords à deux corpus tombent : chaque corpus ne retient que deux à quatre
formants, tous posés sur la grille au demi-ton. Deux listes aussi courtes et aussi
quantifiées se croisent souvent par hasard, et à cinq corpus les couples se multiplient.
**Un accord entre deux corpus sur la grille n'est jamais concluant à lui seul. Trois corpus
le sont.**

## Conséquences

1. **« Établi » ne peut plus désigner les 23.** Selon la grille de l'audit, seuls les trois
   formants à ≥ 3 corpus méritent « répliqué ». Les trois suivants sont « probables » (ils
   résistent à un modèle nul et pas à l'autre). Les 17 autres sont « observés dans deux
   corpus, non distinguables du hasard », ce qui ne veut pas dire réfutés.
2. **Critère proposé pour le protocole figé (phase 1)** : *répliqué = même point de grille
   dans ≥ 3 corpus de provenances distinctes*, règle VSL maintenue. Il est fixé ici à partir
   de ces données ; il ne vaudra **confirmation** que sur un corpus futur.
3. **Les trois « plus solides » de `_REPLICATION.md`** (contrebasse 1 396, clarinette Si♭
   3 517, trombone basse 879) : seul le trombone basse tient. La contrebasse 1 396 était déjà
   indéterminée, et la clarinette Si♭ 3 517 retombe au niveau du hasard.
4. **La route B** (corroboration par méthodes indépendantes) n'est pas couverte par ce test.
   Pour la clarinette en Si♭ 3 517 (LPC à 0,5 demi-ton) ou le basson 554, c'est désormais la
   seule ligne de preuve qui reste. Elle mérite son propre modèle nul.
5. **Les résultats négatifs ne sont pas concernés.** Petite flûte, hautbois et flûtes n'ont
   rien à apparier par hasard. Mais ils attendent toujours leur marge de détection (point 7
   de l'audit).

## Limites

- N2 garde SOL fixe : il teste la réplication, pas la détection dans SOL elle-même.
- N2 ne sait recréer une coïncidence qu'avec des formants situés entre 2 et 6 (ou 12)
  demi-tons de distance. Les deux amplitudes encadrent l'incertitude ; seuls les résultats
  stables aux deux sont retenus.
- Les corpus restent traités comme indépendants au niveau du corpus. Les dépendances internes
  (même musicien, même salle) ne sont pas modélisées (point 4B de l'audit).
