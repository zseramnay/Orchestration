# Textes rédigés des fiches de variantes (PROTOCOLE.md § 8 et § 9)

Ce fichier est lu par `variantes_fiches.py`. Pour chaque variante (titre `##`, nom exact de
`Validation/variantes.json`), il fournit les deux niveaux rédigés de la fiche :
`### Interprétation acoustique` (« compatible avec », « suggère ») et
`### Hypothèse d'orchestration` (« hypothèse testable » tant qu'aucune écoute contrôlée ne l'a
validée). La **mesure** n'est jamais écrite ici : elle est générée.

Une variante absente de ce fichier reçoit un texte par défaut qui renvoie au chapitre
`Instruments/_SOURDINES-PUPITRES.md`. Rédigé le 2026-12-04 à partir de ce chapitre, des
statuts de `Validation/variantes.json` et des descripteurs de `descripteurs_variantes.py`.

## Trompette+cup

### Interprétation acoustique

Dans SOL, la cup garde un voisin du formant aigu de la trompette nue (4 974 Hz contre 4 695 Hz)
et perd 2 792 Hz. Ailleurs, ZSamples et Xsamples présentent tous deux 2 792 Hz avec cup, zone
probable hors SOL (q = 0,097 sous N2 ±12 seulement). Le déplacement des descripteurs change de
sens selon le corpus : la cup de SOL vide presque le spectre sous 1 kHz, celles de ZSamples et
de Xsamples non. C'est compatible avec des sourdines cup de profondeur ou de réglage différents.

### Hypothèse d'orchestration

La région de 2,8 kHz pourrait être une couleur commune de la trompette, avec ou sans cup, que
seuls certains enregistrements font ressortir. Hypothèse testable : comparer à l'écoute deux cups
différentes sur le même instrument.

## Trompette+harmon

### Interprétation acoustique

Dans SOL, la harmon garde le formant de 4 695 Hz de la trompette nue, et son 3 134 Hz n'est
retrouvé dans aucun autre exemplaire qui l'aurait montré : c'est une propriété de cette sourdine.
ZSamples et Xsamples partagent 2 792 Hz (probable hors SOL, de justesse). Le centroïde monte
fortement dans SOL et Xsamples et la part sous 1 kHz s'effondre, mais ZSamples va en sens
inverse. C'est compatible avec des réglages différents de la tige, que la mesure ne connaît pas.

### Hypothèse d'orchestration

La harmon éclaircirait la trompette, sauf réglage particulier. Hypothèse testable : la même
harmon, tige sortie, enfoncée et retirée, sur les mêmes notes.

## Trompette+sourdine sèche

### Interprétation acoustique

Aucun formant de la trompette nue ne subsiste dans SOL, et le seul formant retenu (5 583 Hz) est
absent des deux autres exemplaires qui l'auraient montré. En revanche, les descripteurs vont dans
le même sens dans les trois corpus : centroïde plus haut, part sous 1 kHz plus faible. La sèche
est la seule sourdine de trompette dont l'effet global se réplique, sans formant commun.

### Hypothèse d'orchestration

La sourdine sèche amincirait le son de la trompette de façon prévisible, quel que soit
l'exemplaire, sans couleur formantique stable. Hypothèse testable à l'écoute sur deux sèches.

## Trompette+wah fermé

### Interprétation acoustique

Seul 3 517 Hz est observé dans SOL ; 5 583 Hz n'est pas retrouvé dans ZSamples, qui l'aurait
montré. Les deux corpus déplacent les descripteurs en sens opposés. Rien de commun aux deux
exemplaires n'est mesuré.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante : la mesure ne distingue pas cette wah fermée d'une autre.

## Trompette+wah ouvert

### Interprétation acoustique

Un seul formant, 2 487 Hz, observé dans SOL seulement. Les descripteurs divergent entre les deux
corpus : la part sous 1 kHz monte dans SOL et baisse dans ZSamples. La position de la main ou du
pavillon de la wah, non contrôlée, peut suffire à l'expliquer.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Trombone ténor+cup

### Interprétation acoustique

Le formant répliqué du trombone nu, 830 Hz, disparaît ; le 2 091 Hz est conservé. Une région vers
1 244 Hz apparaît, probable (SOL + Xsamples), et elle est aussi probable avec la sourdine sèche.
ZSamples et Xsamples partagent en outre 2 635 Hz (probable hors SOL, de justesse). C'est
compatible avec une résonance propre au volume de la cup, voisine de celle de la sèche.

### Hypothèse d'orchestration

Avec cup ou sèche, la couleur du trombone se déplacerait de la région de 830 Hz vers celle de
1,2 kHz. Hypothèse testable : comparer à l'écoute les deux sourdines et l'instrument nu sur une
même phrase.

## Trombone ténor+harmon

### Interprétation acoustique

Le 830 Hz du trombone nu disparaît, et les deux formants de SOL sont observés seulement. ρ vaut
0,96 dans SOL : le pic suit la note plus qu'une résonance fixe. Les descripteurs, eux, vont dans
le même sens dans les deux corpus : spectre plus large et part sous 1 kHz plus forte. La wah
fermée fait de même (`../_REVERIFICATION-ANCIENNES.md`). C'est compatible avec une sourdine dont la
cavité est presque fermée sur l'axe du pavillon.

### Hypothèse d'orchestration

La harmon, comme la wah fermée, donnerait au trombone un son plus « large » au sens de Koechlin
que l'instrument nu. Hypothèse testable : écoute comparée des deux sourdines et de l'instrument nu,
note à note.

## Trombone ténor+sourdine sèche

### Interprétation acoustique

Aucun formant du trombone nu ne subsiste. La région de 1 244 Hz est probable (SOL + ZSamples),
comme avec la cup. Les deux corpus déplacent les descripteurs en sens opposés : la part sous
1 kHz monte dans SOL et chute dans ZSamples. Le formant se réplique, la balance globale non.

### Hypothèse d'orchestration

Voir la cup : la région de 1,2 kHz serait la couleur commune des deux sourdines, à vérifier à
l'écoute.

## Trombone ténor+wah fermé

### Interprétation acoustique

Le seul formant de SOL, 1 660 Hz (voisin du 1 567 Hz de l'instrument nu), est absent de ZSamples,
qui l'aurait montré. Les descripteurs se répliquent en revanche : spectre plus large, part sous
1 kHz plus forte, dans les deux corpus, comme avec la harmon.

### Hypothèse d'orchestration

Voir la harmon : les deux sourdines élargiraient le son du trombone. Hypothèse testable à l'écoute.

## Trombone ténor+wah ouvert

### Interprétation acoustique

La wah ouverte est la seule sourdine qui conserve un formant du trombone nu, 2 091 Hz, et il y est
probable (SOL + ZSamples). Le 1 479 Hz de SOL n'est pas retrouvé dans ZSamples. À nuance égale,
l'étendue relative du spectre baisse dans SOL et ne bouge pas dans ZSamples.

### Hypothèse d'orchestration

La wah ouverte garderait une part de la couleur du trombone nu, au contraire des autres sourdines.
Hypothèse testable : écoute comparée de la wah ouverte, de la wah fermée et de l'instrument nu.

## Cor+sourdine sèche

### Interprétation acoustique

Les trois formants de SOL sont nouveaux et observés seulement ; 987 et 1 863 Hz ont un voisin à un
demi-ton dans ZSamples, sans couple strict. Les descripteurs divergent : SOL laisse la part sous
1 kHz presque inchangée (0,93 → 0,91), ZSamples et Xsamples l'affaiblissent nettement. C'est compatible avec des sourdines de cor de
conception différente.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante : la mesure ne permet pas de dire ce que fait « la »
sourdine sèche du cor.

## Cor bouché

### Interprétation acoustique

Aucun des trois formants du cor nu ne subsiste dans SOL ; les trois nouveaux (1 174, 2 487,
4 695 Hz) ont un ρ de 1,0 et suivent donc entièrement la note. Le 2 487 Hz a un candidat fragile
au même point dans Xsamples, seule trace d'accord. Les courbes de SOL et ZSamples gardent un fort
relief vers 740–780 Hz, que la méthode n'a pas retenu.

### Hypothèse d'orchestration

Le bouché conserverait la région grave du cor et ajouterait une région vers 2,5 kHz. Hypothèse
testable à l'écoute.

## Tuba basse+sourdine sèche

### Interprétation acoustique

Un seul formant proche de l'instrument nu (1 396 Hz contre 1 479 Hz) ; les autres sont nouveaux, et
aucun n'est retrouvé dans ZSamples. Dans SOL, les sons avec sourdine sont enregistrés aux nuances p et f, absentes de l'instrument nu (pp, mf, ff) : à nuance égale, les descripteurs ne sont pas comparables.
Dans ZSamples, le centroïde monte un peu (425 → 489 Hz) et la part sous 1 kHz ne change pas.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Hautbois+sourdine

### Interprétation acoustique

Le hautbois garde 3 948 Hz, à un demi-ton de son 4 183 Hz. La sourdine des bois agit sur le
pavillon, la colonne ne change pas : on s'attend à ce qu'elle ne déplace pas les formants, et
c'est ce que l'on observe. Un seul corpus.

### Hypothèse d'orchestration

La sourdine du hautbois atténuerait sans changer la couleur. Hypothèse testable à l'écoute.

## Basson+sourdine

### Interprétation acoustique

Le basson garde 1 974 Hz, probable dans la fiche de l'instrument. La part sous 1 kHz monte un peu.
Comme pour le hautbois, c'est compatible avec une sourdine qui agit sur le pavillon sans changer
la colonne. Un seul corpus.

### Hypothèse d'orchestration

La sourdine du basson atténuerait sans changer la couleur. Hypothèse testable à l'écoute.

## Violon+sourdine

### Interprétation acoustique

Le 4 432 Hz retenu avec sourdine est celui du violon nu de SOL : il manque dans ZSamples et VO,
avec ou sans sourdine. C'est une propriété de ce violon-là, que la sourdine laisse passer. Les
descripteurs se répliquent dans les trois corpus : spectre plus large, part sous 1 kHz plus forte.
C'est compatible avec une sourdine qui charge le chevalet et atténue l'aigu plus que le grave.

### Hypothèse d'orchestration

La sourdine du violon assombrirait le son sans en déplacer les résonances. Hypothèse testable à
l'écoute, sur plusieurs violons.

## Violon+piombo

### Interprétation acoustique

Aucun formant retenu dans SOL. Les descripteurs divergent entre corpus, et le centroïde de SOL
monte fortement (2 914 → 4 881 Hz). Une montée aussi forte sous une sourdine lourde est plus
compatible avec un bruit de fond qui pèse davantage sur un signal très atténué qu'avec une
propriété de la sourdine.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Alto+sourdine

### Interprétation acoustique

L'alto ne garde que 2 216 Hz, voisin de son 2 091 Hz. Les descripteurs se répliquent dans les
trois corpus : centroïde plus bas, spectre plus large, part sous 1 kHz plus forte. L'assombrissement
est l'effet le plus régulier de toutes les sourdines de cordes.

### Hypothèse d'orchestration

La sourdine assombrirait l'alto de façon prévisible, quel que soit l'instrument. Hypothèse testable
à l'écoute.

## Alto+piombo

### Interprétation acoustique

Aucun formant retenu dans SOL, ZSamples ni VO. Le centroïde de SOL monte fortement
(2 535 → 3 670 Hz), ce qui appelle la même réserve que pour le violon avec piombo : un signal très
atténué laisse plus de poids au bruit de fond.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Violoncelle+sourdine

### Interprétation acoustique

Le violoncelle garde 3 de ses 4 formants (587, 2 091 et 3 948 Hz, voisins ou égaux de ceux du
violoncelle nu). La sourdine charge le chevalet et atténue, mais les modes de caisse restent en
place. SOL + VO coïncident à 2 091 Hz, sans dépasser le hasard (q = 0,19).

### Hypothèse d'orchestration

La sourdine du violoncelle garderait la couleur de l'instrument et l'atténuerait. Hypothèse
testable à l'écoute.

## Violoncelle+piombo

### Interprétation acoustique

Comme avec la sourdine, le violoncelle garde trois de ses formants (1 174, 2 348 et 3 948 Hz,
voisins ou égaux), mais le 1 174 Hz est absent des deux autres exemplaires qui l'auraient montré.
ρ vaut 0,95 dans SOL : le pic suit la note plus qu'une résonance fixe.

### Hypothèse d'orchestration

Le piombo garderait la couleur du violoncelle à un niveau plus faible que la sourdine. Hypothèse
testable à l'écoute.

## Contrebasse+sourdine

### Interprétation acoustique

La contrebasse garde 466 Hz et un voisin de 2 635 Hz (2 792 Hz) ; ce dernier n'est pas retrouvé
dans les deux autres exemplaires qui l'auraient montré. Les descripteurs ne se répliquent pas.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Contrebasse+piombo

### Interprétation acoustique

Variante absente de SOL : seuls les formants de ZSamples sont rapportés. ZSamples retient 783,
1 759 et 2 487 Hz, observés dans ce seul corpus.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Pupitre de violons

### Interprétation acoustique

Les deux formants du soliste sont conservés à un demi-ton près, décalés en sens opposés
(2 216 contre 2 348 Hz, 4 695 contre 4 432 Hz). Soliste IRCAM, pupitre VSL : d'autres instruments,
d'autres salles. Un pupitre moyenne plusieurs caisses : on s'attend à des formants moins nombreux
et plus larges, ce qui va dans le sens des données sans pouvoir l'établir avec un seul corpus.

### Hypothèse d'orchestration

Le pupitre de violons garderait les régions de couleur du soliste. Hypothèse testable sur un
pupitre et un soliste enregistrés dans la même salle.

## Pupitre de violons+sourdine

### Interprétation acoustique

Aucun formant retenu. Les sons du pupitre ne partagent pas assez de notes à nuance égale avec le
soliste pour comparer les descripteurs.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Pupitre d'altos

### Interprétation acoustique

Deux formants, 2 348 et 4 183 Hz, aucun en commun avec le soliste. Soliste IRCAM, pupitre VSL : la
comparaison est indicative. Un seul corpus.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Pupitre d'altos+sourdine

### Interprétation acoustique

Le pupitre garde 4 183 Hz. Ses sons sont enregistrés aux nuances p et f, absentes du soliste (pp, mf, ff) : à nuance égale, les descripteurs ne sont pas comparables.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Pupitre de violoncelles

### Interprétation acoustique

1 046 Hz est voisin du 1 108 Hz du soliste, 2 958 Hz est nouveau. La part sous 1 kHz monte un peu.
Soliste IRCAM, pupitre VSL : comparaison indicative, un seul corpus.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Pupitre de violoncelles+sourdine

### Interprétation acoustique

Le pupitre passe à 1 479 et 3 134 Hz, sans formant commun avec le pupitre sans sourdine. Un seul
corpus ; pas assez de notes à nuance égale avec le soliste pour comparer les descripteurs.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.

## Pupitre de contrebasses

### Interprétation acoustique

4 183 Hz est voisin du 3 948 Hz du soliste, 1 660 Hz est nouveau. Les sons du pupitre sont enregistrés aux nuances p et f, absentes du soliste (pp, mf, ff) : à nuance égale, les descripteurs ne sont pas comparables.
Comparaison indicative, un seul corpus.

### Hypothèse d'orchestration

Aucune hypothèse propre à cette variante.
