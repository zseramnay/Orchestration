# Sourdines et pupitres

> Chapitre rédigé le 02/12/2026 sous le protocole v1.3, § 9. Chiffres :
> `Validation/variantes.json` (5 000 tirages par test) ; fiches générées dans
> `Variantes/` ; tableau complet dans `Resultats-v7/formants-variantes.csv`. Ce chapitre
> remplace la conclusion provisoire de `_REPLICATION.md` § Sourdines (24/10).

## Ce qui a été mesuré

**30 configurations.** Elles ont toutes été remesurées depuis l'audio avec la méthode gelée
(`mesurer_variantes.py`). Seule une partie existe dans plus d'un corpus.

| Groupe | Configurations | Corpus |
|---|---|---|
| Sourdines de trompette | cup, harmon, sèche, wah ouvert, wah fermé | SOL, ZSamples ; Xsamples pour cup, harmon et sèche |
| Sourdines de trombone ténor | cup, harmon, sèche, wah ouvert, wah fermé | SOL, ZSamples ; Xsamples pour cup |
| Cor, tuba basse | sourdine sèche | SOL, ZSamples ; Xsamples pour le cor |
| Cor bouché | bouché | SOL et Xsamples (à la main), ZSamples (sourdine de bouché fermée) |
| Hautbois, basson | sourdine | SOL seul |
| Violon, alto, violoncelle | sourdine, piombo | SOL, ZSamples, VO |
| Contrebasse | sourdine (piombo : ZSamples seul) | SOL, ZSamples, VO |
| Pupitres de cordes | violons, altos, violoncelles, contrebasses ; avec sourdine pour les trois premiers | SOL (Yan_Adds, VSL) seul |

Correspondance des noms entre banques :

- **sèche** = *straight*. Pour le cor et le tuba de SOL, la sourdine n'est pas nommée : c'est
  une sourdine sèche (confirmé le 02/12).
- **piombo** = *practice mute* (ZSamples) = *hotel mute* (VO).
- Pour le violoncelle de ZSamples, on a pris la sourdine en caoutchouc.

Le cor bouché a été ajouté le 03/12, à la demande de Yan Maresz. Dans ZSamples il n'existe qu'avec une
sourdine de bouché (*stop mute* fermée) et non à la main : ce n'est donc pas tout à fait le
même geste. Pour le reste, l'arbitrage du 24/10 reste en vigueur : bucket, whisper et cup
fermé restent hors de l'étude.

## Le statut des formants

Les variantes forment **une famille de tests séparée**. Les règles sont celles des
instruments :

- **répliqué** : la zone réunit au moins 3 corpus ;
- **probable** : q ≤ 0,10 sous N2 ;
- **observé** : retenu, sans plus.

Le protocole ajoute un statut propre aux variantes : **non retrouvé**. Un formant de SOL est
non retrouvé quand aucun autre corpus enregistrant la même sourdine ne présente de valeur à un
demi-ton près, alors que **chacun d'eux l'aurait vu**. On le vérifie en injectant dans ses
spectres, au même endroit, un renforcement de la force mesurée dans SOL.

| | Formants de SOL | Zones hors SOL |
|---|---|---|
| répliqué | 0 | — |
| probable | **3** | **3** |
| observé | 47 | — |
| non retrouvé | **8** | — |

**Les six résultats qui dépassent le hasard sont tous des cuivres :**

| Variante | Zone | Corpus | q (N2 ±6 · ±12) |
|---|---|---|---|
| Trombone ténor + cup | **1 244 Hz** | SOL + Xsamples | < 0,001 · 0,097 |
| Trombone ténor + sourdine sèche | **1 244 Hz** | SOL + ZSamples | < 0,001 · 0,097 |
| Trombone ténor + wah ouvert | **2 091 Hz** | SOL + ZSamples | < 0,001 · 0,097 |
| Trombone ténor + cup | 2 635 Hz, hors SOL | ZSamples + Xsamples | 0,124 · 0,097 |
| Trompette + cup | 2 792 Hz, hors SOL | ZSamples + Xsamples | 0,122 · 0,097 |
| Trompette + harmon | 2 792 Hz, hors SOL | ZSamples + Xsamples | 0,124 · 0,097 |

Deux réserves s'appliquent à ce tableau.

1. **Pris globalement, l'ensemble ne dépasse pas le hasard.** On compte 7 zones route A, pour
   5,2 attendues sous N2 ±6 (p = 0,25) et 4,3 sous N2 ±12 (p = 0,13). Les succès sont
   localisés : le trombone, et dans une moindre mesure la trompette.
2. **Les trois zones hors SOL ne passent que sous N2 ±12, et de justesse** (q = 0,097). Le
   protocole les dit probables, mais ce sont les plus fragiles du tableau.

**Aucune sourdine de cordes, aucun bois et aucun pupitre** n'atteint « probable ». Le couple
SOL + VO du violoncelle avec sourdine, à 2 091 Hz, est bien au même point de grille, mais son
q vaut 0,19 : il n'est pas distinguable du hasard.

## Ce que dit « non retrouvé » : la sourdine-là, pas le type

Huit formants de SOL sont absents d'un autre exemplaire qui les aurait montrés :

- trompette : harmon 3 134 Hz, sèche 5 583 Hz, wah fermé 5 583 Hz ;
- trombone : wah fermé 1 660 Hz, wah ouvert 1 479 Hz ;
- violon avec sourdine : 4 432 Hz ;
- violoncelle avec piombo : 1 174 Hz ;
- contrebasse avec sourdine : 2 792 Hz.

C'est le constat du 24/10, désormais **testé**. L'écart entre banques n'est pas un défaut de
mesure : une sourdine est un objet. Matériau, forme et ajustement au pavillon ou au chevalet
font ses résonances. Il faut parler de « la sourdine sèche de cette trompette » et non de « la
sourdine sèche ».

**Le cas du violon est différent.** Son 4 432 Hz avec sourdine est **le même** que celui du
violon nu de SOL : la sourdine de SOL le laisse passer. Il manque dans ZSamples et dans VO, avec
ou sans sourdine. C'est une propriété **de ce violon-là**, que la sourdine conserve, et non
une résonance de la sourdine.

## Ce que la sourdine fait aux formants de l'instrument

Cette comparaison est descriptive : même corpus (SOL), instrument nu contre instrument avec
sourdine, conservé = à un demi-ton près.

### Cuivres : la sourdine remplace la couleur

**Trombone ténor.** Son seul formant **répliqué**, 830 Hz, **disparaît sous les cinq
sourdines** de SOL. À la place apparaît une région autour de 1 244 Hz, probable sous deux
sourdines différentes (cup et sèche) et dans deux banques chacune. La wah ouverte, elle,
conserve le 2 091 Hz de l'instrument nu, et ce formant y est probable aussi.

**Trompette.** L'instrument nu a deux formants, 2 792 et 4 695 Hz. Dans SOL, la harmon garde
4 695 Hz et la cup un voisin (4 974 Hz). Les deux autres banques donnent autre chose : leur cup et
leur harmon présentent toutes deux **2 792 Hz**, dans les deux banques. C'est la valeur de la
trompette nue de SOL, alors que les trompettes nues de ZSamples (1 479 Hz) et de Xsamples
(3 134 et 4 974 Hz) ne l'ont pas retenue. Hypothèse d'orchestration, à vérifier : la région
de 2,8 kHz pourrait être une couleur commune de la trompette, avec ou sans sourdine, que la
mesure ne fait ressortir que dans certains enregistrements. La sourdine de SOL, elle, la fait
disparaître : là encore, l'exemplaire compte.

**Cor et tuba avec sourdine sèche.** Les formants de SOL sont tous nouveaux pour le cor, à un
près pour le tuba (1 396 Hz contre 1 479 Hz pour l'instrument nu), et aucun n'est retrouvé
ailleurs. Le 987 Hz et le 1 863 Hz du cor ont chacun un voisin dans ZSamples, à un demi-ton
(1 046 et 1 759 Hz), mais aucun couple strict.

**Cor bouché.** Aucun des trois formants du cor nu (739, 2 216 et 4 183 Hz) ne subsiste dans
SOL. À leur place, trois nouveaux : 1 174, 2 487 et 4 695 Hz, tous observés, avec un ρ de 1,0,
ce qui signifie que le pic suit entièrement la note. Le 2 487 Hz a un **candidat fragile au même
point** dans Xsamples : c'est la seule trace d'accord. Le protocole ne la compte pas, mais elle
interdit de dire que ce formant est propre à l'exemplaire. ZSamples, avec sa sourdine de bouché,
donne autre chose (1 396 Hz). Les courbes de SOL et de ZSamples montrent aussi un fort relief
vers 740–780 Hz, à l'endroit du formant du cor nu, que la méthode n'a pas retenu comme candidat.
Hypothèse à tester à l'écoute : le bouché conserverait la région grave du cor et ajouterait une
région vers 2,5 kHz.

### Cordes : la sourdine garde la caisse

C'est l'inverse des cuivres. Dans SOL, le violoncelle conserve **3 de ses 4 formants** avec
sourdine comme avec piombo. Le violon garde son 4 432 Hz et la contrebasse son 466 Hz. La
sourdine charge le chevalet et atténue, mais les modes de caisse restent en place. L'alto fait
exception : avec sourdine, il ne garde que 2 216 Hz (contre 2 091 Hz pour l'alto nu), et avec
piombo rien n'est retenu dans SOL.

**Ces formants ne sont pas pour autant « ceux de la sourdine ».** Ce sont ceux de l'instrument
enregistré. Ils n'ont pas plus de statut avec sourdine que sans, puisque les formants de cordes
des 22 fiches sont presque tous « observés » eux aussi.

### Bois

Le hautbois et le basson avec sourdine n'existent que dans SOL. Le basson garde son 1 974 Hz,
qui est **probable** dans la fiche de l'instrument. Le hautbois garde 3 948 Hz, à un demi-ton de
son 4 183 Hz. La sourdine des bois agit sur le pavillon et la colonne ne change pas : on s'attend
à ce qu'elle ne déplace pas les formants, et c'est ce que l'on observe.

## Pupitres

Les pupitres (VSL, via Yan_Adds) n'existent dans aucun autre corpus. Leurs formants restent
donc observés. La comparaison au soliste est indicative : soliste IRCAM, pupitre VSL, d'autres
instruments et d'autres salles.

- **Violons** : 2 216 et 4 695 Hz, contre 2 348 et 4 432 Hz pour le soliste. Les deux
  formants sont conservés à un demi-ton près, et décalés en sens opposés.
- **Violoncelles** : 1 046 Hz (contre 1 108 Hz pour le soliste) et 2 958 Hz.
- **Altos** : 2 348 et 4 183 Hz, aucun en commun avec le soliste.
- **Contrebasses** : 1 660 et 4 183 Hz (contre 3 948 Hz pour le soliste).
- **Avec sourdine**, les pupitres perdent presque tout : les violons ne gardent rien, les altos
  4 183 Hz, et les violoncelles passent à 1 479 et 3 134 Hz.

Un pupitre moyenne plusieurs caisses. On s'attend donc à des formants moins nombreux et plus
larges que chez le soliste. Les données vont dans ce sens (2 formants au plus par pupitre), sans
qu'on puisse en faire un résultat avec un seul corpus.

## Pour l'orchestrateur

1. **Le trombone avec sourdine change de couleur.** Son 830 Hz disparaît. Avec cup ou sèche, la
   région de 1 244 Hz est la plus sûre de toute la famille des variantes.
2. **Le type de sourdine ne suffit pas à prédire la couleur.** Huit formants sont propres à
   l'exemplaire. Pour une couleur précise, il faut écouter **la** sourdine qui sera jouée.
3. **Les sourdines de cordes atténuent plus qu'elles ne déplacent.** Ce qui fait la couleur du
   violoncelle nu y reste, sous la même réserve de statut.
4. **Aucun unisson formantique entre variantes ne dépasse le hasard.** La seule coïncidence
   répétée est 1 244 Hz entre la cup et la sèche du même trombone : c'est le même instrument,
   pas un unisson.

## Limites

- Ce sont **deux ou trois exemplaires par sourdine** au mieux. Un statut « probable » dit que
  deux banques s'accordent au-delà du hasard. Il ne dit pas que toutes les sourdines de ce type
  le feront.
- Le corpus VN ne contient ni sourdine ni pupitre. Aucune paire VSL ne se pose donc ici, et la
  règle de provenance n'a rien à exclure.
- Le test d'injection est conservateur : une injection placée près d'un formant existant de
  l'autre corpus fusionne avec lui et compte comme « non détectée ». Le nombre de formants
  « non retrouvés » est donc un minimum.
- ρ élevé (trombone harmon 0,96, violoncelle piombo 0,95) : le pic suit la note plus qu'une
  résonance fixe. Ces formants sont à lire avec la même prudence que dans les fiches
  d'instrument.
