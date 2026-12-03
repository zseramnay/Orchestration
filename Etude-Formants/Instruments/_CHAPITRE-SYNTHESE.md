---
id: chapitre-synthese
titre: Synthèse — ce que l'orchestre partage, et ce qu'on peut en dire
date: 2026-12-02
revision: >
  02/12 — réécriture selon PROTOCOLE.md v1.2 : tests contre le hasard des deux routes,
  marge de détection, statuts gradués. Version du 27–28/10 : commit 14d82d7.
---

# Synthèse

## Ce que cette étude peut dire, et ce qu'elle ne peut pas

Elle mesure **où les instruments renforcent leur spectre indépendamment de la note jouée**, à
partir de cinq corpus d'échantillons. Les règles qui produisent chaque chiffre sont fixées
dans `PROTOCOLE.md`. Un formant n'y est **répliqué** que s'il se retrouve au même point de
grille dans au moins trois corpus de provenances distinctes. Il est **probable** s'il dépasse
le hasard dans un des tests, **observé** sinon. Le mot « établi » n'est plus employé.

Bilan au 2 décembre 2026 : **trois formants répliqués** et **cinq probables**, sur 56 zones
retenues. Avant les tests contre le hasard, on en annonçait vingt-trois « établis ». La
différence ne tient pas à des mesures fausses. Elle vient de deux faits que l'étude a mesurés
sur elle-même :

- **La multiplicité.** À cinq corpus, chacun ne retenant que deux à quatre valeurs posées sur
  une grille au demi-ton, des accords à deux corpus se produisent souvent par hasard. Le test
  de permutation en attend une dizaine ; on en observe vingt-trois. L'ensemble dépasse
  nettement le hasard, mais environ la moitié des accords individuels pourrait être fortuite
  (`_PERMUTATION-5-CORPUS.md`).
- **La sensibilité.** Un renforcement de 1/3 d'octave et de 6 dB, la taille des formants que
  l'on trouve, n'est retenu par la méthode que dans 42 % des positions (médiane sur les
  vingt-deux instruments). Un formant réel échappe donc souvent à un corpus. Un désaccord
  entre corpus ne prouve pas l'absence (`_MARGE-DETECTION.md`).

La méthode a aussi un **domaine**. Elle ne mesure rien sous 3 à 6 fois la fondamentale la plus
grave, ni au-dessus de 6 kHz. Pour la petite flûte, cela laisse 4 demi-tons dans un corpus et
rien dans les deux autres.

Elle mesure enfin les **mélanges**, par la méthode 12 : le motif d'excitation auditive d'un
mélange est la somme de ceux de ses parents. Ce qui est mesuré là est un **indice acoustique de
fusion**, condition nécessaire de la fusion timbrale et non sa totalité. Il ignore la phase,
l'espace et l'ajustement des musiciens, et aucune écoute contrôlée ne l'a encore validé.

Tout ce qui suit sépare la **mesure**, son **interprétation acoustique** et l'**hypothèse
d'orchestration** qu'on peut en tirer. Les hypothèses sont à tester.

---

# I. Les formants qui résistent, et les convergences

<!-- TABLEAUX-CONVERGENCES -->

## Trois formants répliqués, cinq probables

| Statut | Instrument | Zone | Preuve |
|---|---|---|---|
| **Répliqué** | Trombone ténor | 830 Hz (Sol♯5) | quatre corpus au même point |
| **Répliqué** | Basson | 1 108 Hz (Do♯6) | trois corpus ; pic localisé |
| **Répliqué** | Trombone basse | 879 Hz (La5) | trois corpus ; pic localisé |
| Probable | Basson | 1 974 Hz | route A, selon le modèle nul |
| Probable | Clarinette basse | 1 244 Hz | route A, selon le modèle nul ; pic localisé |
| Probable | Trombone basse | 1 759 Hz (couple à 1 669 Hz) | route A, selon le modèle nul |
| Probable | Trompette | 4 695 Hz (couple à 4 974 Hz) | route A, selon le modèle nul |
| Probable | Clarinette en Si♭ | 1 567 Hz | route B : cepstre, littérature, carte vocalique |

Deux remarques sur ce tableau. Les trois formants répliqués sont des **cuivres graves et un
basson** : ce sont les instruments dont le spectre suit le moins la note et dont les notes
offrent le plus d'harmoniques. Et aucune corde, aucune flûte n'y figure. Pour les cordes, le
manque de réplication est compatible avec une sensibilité faible de la méthode. Pour les
flûtes, il l'est avec un spectre qui suit la hauteur.

## Une seule région partagée entre formants validés

**Trombone ténor 830 Hz, trombone basse 879 Hz** : deux formants répliqués, à un demi-ton. La
résolution de la méthode étant d'un demi-ton, on ne peut pas parler d'unisson. C'est une région
commune, **compatible avec** l'homogénéité du pupitre de trombones. L'effet perceptif n'est pas
testé.

## Les « unissons » annoncés en octobre deviennent des hypothèses

Les trois unissons du chapitre du 27/10 réunissaient chacun au moins un formant qui ne se
distingue pas du hasard :

| Ancien unisson | Membres et statut actuel | Lecture |
|---|---|---|
| 1 108 Hz | basson (**répliqué**) · violoncelle (observé : SOL + VN) | hypothèse, la mieux étayée |
| 1 244 Hz | clarinette basse (**probable**) · tuba basse (observé : VN + ZSamples, absent de SOL) | hypothèse |
| 1 759 Hz | trombone basse (**probable**) · clarinette contrebasse (observé) · flûte contrebasse (observé) | hypothèse |

Les régions partagées du 27/10 (2 216–2 348 Hz : clarinette basse, cor, violon ; 3 748–3 959 Hz :
alto, violon, violoncelle) ne réunissent que des zones observées. Elles figurent dans les
tableaux ci-dessus comme **coïncidences entre formants observés**.

Ce sont de bonnes hypothèses d'écoute. Le basson et le violoncelle à 1 108 Hz sont la doublure
la plus anciennement pratiquée du répertoire. Mais une hypothèse ne devient pas un résultat
parce qu'elle s'accorde avec l'usage.

## Ce que signifierait partager un formant

Si deux instruments renforcent la même région quelle que soit la note, leurs partiels qui y
tombent sont doublement appuyés à l'unisson ou à l'octave, et les deux timbres sont colorés de
la même façon à des hauteurs différentes. C'est la condition acoustique classiquement associée
à la fusion et à la « bonne association » des traités. C'est le **mécanisme supposé**, non une
observation de cette étude. La partie III, qui mesure des mélanges, ne le confirme pas : ce
sont les instruments de couleurs éloignées qui y produisent l'indice de fusion le plus élevé.

---

# II. Les propriétés mesurées

Les convergences disent ce que des instruments auraient en commun. Cette partie dit ce qui a été
mesuré **de chaque instrument**, et c'est souvent plus solide.

## 1. La typologie : savoir si le spectre suit la note vaut mieux que savoir où est le formant

ρ mesure la corrélation entre la position du pic de l'enveloppe et la note jouée.

| ρ | Lecture | Classe |
|---|---|---|
| proche de 0 | le spectre ne suit pas la hauteur | **A** |
| proche de 1 | le spectre suit la hauteur | **B** |
| élevé, mais avec des zones retenues à l'agrégation | résonances multiples dont aucune ne domine | **C** |

Sur cinq corpus et vingt et un instruments, **l'étendue médiane de ρ entre corpus est de 0,14**.
C'est bien plus stable que les positions de formants. L'étude sait mieux dire si un spectre suit
la note que dire où se trouve un formant.

Trois cas où un corpus isolé aurait trompé :

- **Le contrebasson.** ρ entre 0,31 et 0,43 sur quatre corpus, tous le classent A. Aucune de ses
  fréquences ne se réplique : son comportement se réplique, pas ses valeurs.
- **Le hautbois.** ρ = 0,26 dans SOL, 0,72 à 0,80 dans les trois autres corpus : reclassé B.
- **Le trombone basse.** ρ = 0,15 dans SOL, longtemps présenté comme un record ; ZSamples et VO
  donnent 0,50 et 0,47, dans la norme des cuivres graves.

## 2. La nuance déplace le spectre des cuivres

Mesuré par la méthode 12, registre par registre :

| Instrument · registre | doux | moyen | fort | facteur |
|---|---|---|---|---|
| **Trombone ténor · grave** | 355 Hz | 531 Hz | **718 Hz** | ×2,02 |
| Tuba basse · médium | 129 Hz | 214 Hz | 350 Hz | ×2,71 |
| Trompette · médium | 639 Hz | 880 Hz | 1 073 Hz | ×1,68 |

Le trombone ténor remesuré sur un corpus indépendant donne 359 → 707 Hz, à moins d'un demi-Bark.

**Interprétation.** Chez un cuivre, la nuance change la région d'énergie, pas seulement le
niveau. Toute mesure agrégée sur plusieurs nuances est donc étalée. C'est compatible avec les
candidats du cor (466 Hz) et de la trompette (1 479 Hz), qui passent le test de rang mais
échouent au test de fenêtre, dans des régions que la littérature leur attribue.

### La nuance décide aussi si un pic est localisable

Part de pics **non localisables** (l'enveloppe ne redescend pas de 3 dB des deux côtés) : l'effet
doux → fort est de +31 points chez les cuivres, +10 chez les clarinettes, +3 chez les cordes, +1
chez les anches doubles. Chez les cuivres, il suit la perce. Les perces surtout cylindriques
le montrent : le trombone ténor passe de 69 % à 7 % dans le grave, la trompette de 58 % à 6 %.
Les coniques non : le cor passe de 33 % à 47 %, le tuba basse de 39 % à 68 %.

Pour l'orchestrateur, trois conséquences :

- le formant **répliqué** du trombone basse à 879 Hz n'est localisable qu'en jeu fort : 76 % de
  pics non localisables au piano contre 22 % au forte ;
- le médium du tuba basse n'est localisable à aucune nuance (78 à 79 %) ;
- le cor se comporte à l'envers : joué fort, il devient moins localisable.

Détail dans `_LARGEUR-PAR-REGISTRE.md`.

### À nuance égale, les corpus s'accordent

Comparée nuance par nuance, la couleur (F1 de la méthode 12) donne **six** accords stricts entre
corpus de provenances distinctes, contre **un** et douteux quand les nuances sont réunies. Le cas
le plus net est le **trombone basse au doux** : 412, 408 et 403 Hz dans trois bibliothèques, soit
0,39 demi-ton d'étendue, avec des pentes contre f0 de +0,07 à +0,10. Il se réplique aussi au fort
(713 et 695 Hz). La dépendance à la nuance est donc elle-même retrouvée dans deux bibliothèques,
ce qui écarte l'explication par la prise de son. Ces accords n'ont pas été soumis à un test de
permutation équivalent à celui des formants.

Conséquence de publication : **la couleur d'un cuivre se publie par nuance**.

### Au-dessus du médium, la carte vocalique mesure la note

Chez les cuivres, la pente de log2(F1) contre log2(f0) passe de ≈ 0 au grave à **1,03 au
suraigu**, avec r² = 0,85 : là, F1 suit la note. Rien ne doit être lu au-dessus du médium. À
l'inverse, le registre pédale est le terrain le plus propre (F1 ≈ 11 × f0). Voir
`_REGISTRES-PEDALE.md`.

## 3. La géométrie du tuyau se lit dans le spectre

La balance entre harmoniques impairs et pairs est **positive chez les quatre clarinettes**, et
négative chez tous les autres instruments mesurés :

| Clarinette | Si♭ | Mi♭ | basse | contrebasse |
|---|---|---|---|---|
| Balance impair − pair | +0,7 dB | +4,2 dB | +4,5 dB | +5,1 dB |

C'est la signature du **tuyau cylindrique fermé**. Elle est la plus forte chez les plus graves.
La Si♭ fait exception par sa faiblesse. C'est compatible avec une mesure sur toute la
tessiture, où le clairon et le suraigu (troisième mode) diluent la dominance impaire du
chalumeau. Ce descripteur se passe de toute hypothèse sur les formants.

Autre descripteur sans formant : le **coude spectral** de la clarinette en Si♭, à 2 094 · 2 078 ·
1 970 · 2 013 Hz dans quatre corpus (1,1 demi-ton). Il est compatible avec une coupure du réseau
de trous, mais le violon, sans trous, donne un coude aussi stable. Voir `_COUPURE-BENADE.md`.

## 4. Un renforcement étroit sélectionne, un renforcement large colore

Les largeurs mesurées par deux méthodes ne s'accordent qu'une fois sur dix-neuf, mais l'ordre de
grandeur se dégage. Certaines zones sont étroites (Q de 10 à 29), d'autres larges (Q de 3 à 6).
Un renforcement étroit **sélectionne** : seuls les partiels qui tombent dedans sont appuyés, et
c'est la note qui décide lesquels. Un renforcement large **colore** une région entière, quelle
que soit la note. D'où une **hypothèse pratique** : un renforcement large donne un effet stable
sur la tessiture, un renforcement étroit un effet irrégulier le long d'une phrase.

Un verdict tient sur trois corpus : à **2 792 Hz**, la **trompette** donne Q = 1,0 · 1,2 · 1,1, et à
4 695 Hz, Q = 1,1 · 1,1 · 1,0. Il n'y a **pas de pic localisé** : c'est une région d'énergie, et le
protocole la publie comme « zone de renforcement ». C'est l'un des rares cas où la mesure dit que
la notion de pic ne s'applique pas.

Leçon de méthode : sur quarante-deux formants, dix changent de verdict de localisation selon le
corpus, et Xsamples rend les pics 37 % plus étroits que SOL. Un verdict de localisation ne se
prononce pas sur un seul corpus. Voir `_LOCALISATION.md`.

## 5. L'espace vocalique, une métaphore relative à une voix

La carte vocalique couvre les vingt-deux instruments, parce qu'elle ne suppose aucune résonance
fixe. Elle compare les deux premiers maxima du motif d'excitation auditive aux voyelles du
français.

| Comportement | Instruments |
|---|---|
| Voyelle unique et stable sur la tessiture | **le basson**, seul cas |
| Traverse l'espace en montant, puis en sort par le haut | flûtes · clarinettes · cordes · hautbois |
| Hors de l'espace dès le médium ou l'aigu | petite flûte · flûte · clarinettes Mi♭ et Si♭ au suraigu |
| Hors de l'espace par le bas, ou sans second maximum | contrebasson · tubas · cor et trombones hors de l'aigu |

**La voyelle n'est pas une propriété de l'instrument.** Elle dépend de la voix de référence. En
voix de femme, 41 % des cellules changent de voyelle, et la frontière haute passe de 684 à 788 Hz.
Le **plancher** de l'espace (≈ 300 Hz), lui, ne bouge pas : c'est le F1 d'une voyelle fermée.
C'est ce qui rend robuste le critère « hors espace par le bas » et fait dépendre de la référence
le critère « par le haut » (`_REFERENCE-FEMININE.md`).

La carte est un outil pédagogique. Elle ne corrobore pas les formants : ses maxima tombent sur
eux au niveau du hasard, sauf chez le basson (§ 7).

## 6. Les cordes ont une résonance de caisse, que la méthode 8 ne voit pas

| Instrument | Premier maximum de la méthode 12 | Corpus | Écart | Pente contre f0 |
|---|---|---|---|---|
| **Violoncelle**, médium | 209 · 217 · 223 · 223 Hz | quatre | 1,1 demi-ton | −0,04 |
| **Alto**, grave | 374 · 375 · 387 · 395 Hz | quatre | 0,9 demi-ton | +0,01 |

Une pente plate signifie que F1 ne bouge pas pendant que la note parcourt presque une octave.
C'est compatible avec un mode de caisse (B1 vers 180–250 Hz au violoncelle, B1+ vers 350–450 Hz à
l'alto). Ces zones sont **sous le domaine** de la méthode 8. Au médium de l'alto, en revanche, F1
suit la note (pentes +0,79 à +1,11). Réserve pour le violoncelle : 220 Hz est aussi la corde de La
à vide, et la mesure ne sépare pas le mode de caisse de la résonance sympathique. Ces accords à
quatre corpus n'ont pas été soumis au test de permutation des formants (`_RESONANCE-DE-CAISSE.md`).

La règle qui s'en dégage : **la méthode 12 voit la caisse quand le registre grave de l'instrument
est sous son mode principal**. Cela vaut pour l'alto et le violoncelle, à peine pour le violon,
pas du tout pour la contrebasse.

## 7. La corroboration par le LPC tient pour quatre familles sur cinq

En appariant note par note le LPC et la méthode 8 (mêmes fichiers), et en comparant chaque
formant au rang qu'il occupe dans son propre spectre :

| Famille | Rang médian du formant |
|---|---|
| Flûtes | 82,6 % |
| **Cordes** | **79,2 %** |
| Clarinettes | 78,3 % |
| Cuivres | 69,3 % |
| **Anches doubles** | **15,4 %** |

Les six formants des anches doubles sont sous la médiane. C'est ce que prédit le modèle tout-pôle,
inadapté à une anche couplée à la perce. Ces formants ne peuvent pas revendiquer de corroboration
LPC : leur statut repose sur la réplication entre corpus. Avec 13 à 52 témoins, ce test ne donne
d'ailleurs pas de verdict par formant sous q ≈ 0,05 (`_ROUTE-B-NUL.md`).

**Une seconde corroboration, chez le basson.** La F1 de la carte vocalique tombe sur sa région de
494–554 Hz dans seize cellules non marquées sur dix-sept, soit sept fois plus que son propre
témoin, dans deux corpus, trois registres et trois nuances. Sa F2 tombe sur le 1 108 Hz répliqué.
C'est le seul instrument dont la carte rejoint les formants, et c'est celui que le LPC ne peut pas
voir. Ailleurs, l'écart médian entre F1 et le formant retenu le plus proche est de 15,5 demi-tons :
les deux méthodes ne regardent pas la même région (`_COINCIDENCES-F2.md`).

---

# III. Les mélanges

C'est la question qui a lancé la reprise : quand deux instruments jouent ensemble, le mélange
produit-il une couleur nouvelle, ou l'un renforce-t-il l'autre ?

> **Ce que mesure cette partie.** Des **indices acoustiques de fusion** (méthode 12), calculés sur
> des sommes de motifs d'excitation, d'un seul corpus, deux instruments à la fois. Ils ne sont
> pas validés par l'écoute. Chaque conclusion d'orchestration ci-dessous est une hypothèse.

## Quatre issues au lieu de deux

| Issue | Lecture |
|---|---|
| **homogène** | les deux ont déjà la même couleur ; le mélange la garde |
| **fusion** | la couleur du mélange n'appartient à aucun des deux |
| **renforcement** | le mélange se lit comme l'un des deux ; l'autre apporte de l'énergie |
| **juxtaposition** | le mélange porte plus de maxima que son parent le plus riche |

## Une seule grandeur ordonne presque tout

L'écart de couleur entre les deux instruments pris séparément, dans le plan (F1, F2) en Bark :

| Écart (Bark) | Fusion | Homogène | Renforcement |
|---|---|---|---|
| 0,0 – 0,5 | 8 % | **66 %** | 13 % |
| 1,0 – 1,5 | 14 % | 39 % | 28 % |
| 2,0 – 2,5 | 30 % | 22 % | **32 %** |
| 3,5 et plus | **55 %** | 14 % | 16 % |

L'indice de fusion croît avec l'écart, l'homogénéité décroît, le renforcement culmine au milieu.
**Hypothèse d'orchestration** : qui cherche un fondu choisit deux couleurs proches, qui cherche
une couleur neuve deux couleurs éloignées. Le renforcement est entre les deux. Elle reste à
vérifier à l'écoute.

## Les paires

| Indice de fusion le plus élevé | | Indice d'homogénéité le plus élevé | |
|---|---|---|---|
| trompette + tuba basse | 89 % | flûte + petite flûte | 75 % |
| hautbois + trombone ténor | 60 % | clarinette basse + clarinette | 72 % |
| trombone basse + violoncelle | 55 % | contrebasson + cor | 71 % |
| cor + trompette | 54 % | clarinette + cor | 61 % |

Les familles sont homogènes avec elles-mêmes, ce qui est un contrôle de la mesure. Là où il y a
renforcement, l'indice dit qui l'emporte : le violon sur la flûte, le cor anglais sur la flûte.

## Deux faits de famille

**Les anches doubles ont des indices de fusion élevés avec presque tout (30 à 34 %), les flûtes
bas avec presque rien (14 à 18 %).** C'est compatible avec des flûtes au spectre suiveur, dont la
couleur se laisse absorber.

**Les cuivres ont un indice de fusion élevé entre eux (31 %)**, alors qu'ils forment une famille.
Trompette et tuba sont à 4,3 Bark l'un de l'autre, plus loin que beaucoup de paires entre
familles. La famille d'orchestration n'est pas une famille de couleur.

Détail et table complète dans `_MELANGES.md`.

## À l'octave, la loi se retourne

Le doublage à l'octave (402 paires, orientées) :

| | Unisson | Octave |
|---|---|---|
| Fusion | 23 % | 29 % |
| Homogène | 33 % | **16 %** |
| Juxtaposition | 7 % | **18 %** |
| Écart de couleur médian | 1,65 Bark | **2,71 Bark** |

**L'indice de fusion culmine entre 3 et 4 Bark (41 %) puis redescend (35 %)**, tandis que la
juxtaposition continue de monter. C'est compatible avec le seuil de Chistovich (deux maxima
auditifs ne se fondent qu'à moins de 3,5 Bark). L'hypothèse qui en découle : il existe une
distance de couleur optimale pour créer.

| | Fusion | Juxtaposition | Renforcement | *unisson* |
|---|---|---|---|---|
| Violoncelle ⇑ Violon | **56 %** | 10 % | 26 % | *24 %* |
| Hautbois ⇑ Flûte | 24 % | 12 % | **61 %** | *18 %* |
| Flûte ⇑ Petite flûte | 15 % | **67 %** | 13 % | *0 %* |

Trois **hypothèses directement testables à l'écoute** :

- les cordes doublées à l'octave fondent davantage qu'à l'unisson ;
- la flûte au-dessus du hautbois le renforce sans créer ;
- la petite flûte se superpose à la flûte plutôt qu'elle ne s'y fond.

Le sens le plus fusionnant place le timbre le plus clair au-dessus dans 71 % des cas. C'est une
tendance, où l'effet de registre se mêle. Détail dans `_MELANGES-OCTAVE.md`.

---

# IV. Ce qui n'est pas mesurable, et c'est un résultat

## Le domaine de la méthode

La méthode 8 n'explore qu'entre un plancher (3 à 6 fois f0 minimal) et 6 kHz. Plus l'instrument
est aigu, plus la fenêtre se réduit : 4 demi-tons pour la petite flûte, 9 pour la clarinette en
Mi♭, 16 pour la flûte basse, contre 44 à 60 pour les graves. Dans ce domaine, la sensibilité va
d'excellente (les flûtes : 88 à 100 % dès 4 dB) à très faible (le cor anglais : 17 % à 12 dB).
Chaque fiche porte sa ligne de sensibilité.

## La petite flûte : indéterminée, et non « sans formant »

Ce chapitre affirmait que la petite flûte n'avait aucun formant dans trois corpus, « l'acquis le
plus sûr de l'étude ». **Ce n'est pas le cas.** La méthode n'y regarde que 4 demi-tons dans SOL,
avec une détection d'une position sur trois, et **rien** dans ZSamples et VO. L'absence de formant
n'y est pas mesurée.

Ce qui est mesuré : un spectre qui suit entièrement la hauteur (ρ = 0,96), une pente de
−21 dB/octave et sept harmoniques par note. L'hypothèse sur ce que le piccolo apporte à une
doublure reste entière : de l'énergie dans une région où les autres n'en ont plus, plutôt qu'un
formant commun.

## Le hautbois : la zone de la littérature est hors du domaine

Quatre corpus, quatre réponses incompatibles, et un spectre suiveur dans trois d'entre eux. La
littérature place son formant vers 1 100–1 300 Hz. Or la méthode n'explore pas sous 1 759 Hz
pour cet instrument, et sa sensibilité y est faible. L'étude ne peut ni confirmer ni infirmer
Backus, Meyer et Giesler. La carte vocalique, elle, est cohérente entre corpus (/a/–/œ/ au
médium).

## Où s'arrête l'espace vocalique

Le critère « hors espace par le bas » compare F1 au plancher des voyelles (/y/, 300 Hz). Il
distingue les instruments réellement sous l'espace (contrebasse, clarinette contrebasse, tubas)
de ceux qui y sont sans second maximum (trombones). Chez la trompette et le cor, l'absence de
second maximum est un effet de nuance : 67 % et 100 % des cellules au doux, 0 % au fort
(`_HORS-ESPACE.md`).

## Les sourdines ne sont pas génériques

Le constat du 24/10 (dix-huit paires, écart médian de 4 demi-tons) est désormais **testé**
(protocole § 9, `_SOURDINES-PUPITRES.md`) :

- 30 sourdines et pupitres, cor bouché compris, ont été remesurés dans quatre corpus ;
- **8 formants sont « non retrouvés »** : absents de l'autre exemplaire, qui les aurait pourtant
  montrés ;
- prise globalement, la famille ne dépasse pas le hasard (7 zones contre 5 attendues).

Il faut donc parler de « la sourdine de cet instrument-là », non de « la sourdine sèche ».

Il y a deux exceptions, au **trombone ténor**. La région de **1 244 Hz** est probable sous la cup
et sous la sourdine sèche, chacune dans deux banques. Son 830 Hz, le seul formant répliqué de
l'instrument, disparaît sous les cinq sourdines de SOL.

## Deux instruments sans second corpus

Le **tuba contrebasse** et le **contrebasson** n'ont aucun second corpus indépendant : les deux
banques qui les contiennent sont la même bibliothèque VSL. Tout ce que l'étude en dit repose sur
une source unique.

---

# V. Ce que cela change pour l'enseignement

L'ancienne étude donnait des matrices de convergence et un tableau de doublures « vérifiées ».
Celle-ci donne moins, et dit à quel degré elle le donne.

**Ce qu'on perd** : les matrices, et la plupart des convergences. Les premières reposaient sur
des valeurs qui n'étaient pas des formants. Les secondes, refaites, ne dépassent pas le hasard une
à une.

**Ce qu'on garde, par ordre de solidité :**

1. **Des comportements répliqués** : la typologie (ρ, stable entre corpus), la signature du tuyau
   cylindrique fermé, l'effet de la nuance sur les cuivres, et une trompette sans pic localisé.
2. **Trois formants répliqués et cinq probables**, et une seule région partagée entre formants
   validés (les trombones).
3. **Les résonances de caisse** de l'alto et du violoncelle, vues par la méthode 12 dans quatre
   corpus.
4. **Une carte vocalique** pour les vingt-deux instruments, outil pédagogique relatif à une voix
   de référence.
5. **Une table d'indices de mélange** qui se résume en une phrase : *l'écart de couleur entre deux
   instruments décide si leur mélange fond, renforce ou crée*. C'est une hypothèse à tester à
   l'écoute, la plus utile de l'étude.
6. **Une liste explicite de ce qui n'est pas mesurable**, chiffrée par la marge de détection.

Pour un enseignement des technologies appliquées à la composition, savoir pourquoi la question
est difficile, et à quel degré une réponse tient, vaut probablement autant que la réponse.

## Les questions qui restent ouvertes

- **Confirmer sur un corpus neuf** (`PROTOCOLE.md` § 7) les trois formants répliqués et les cinq
  probables, prédictions enregistrées avant la mesure.
- **Écouter.** Les hypothèses d'orchestration de ce chapitre ne deviendront des résultats que par
  des écoutes contrôlées, à niveau et conditions maîtrisés : basson–violoncelle à 1 108 Hz, cordes
  à l'octave, petite flûte au-dessus de la flûte, mélanges de couleurs éloignées.
- **Le maximum de l'indice de fusion se déplace-t-il avec l'intervalle ?** S'il se tient à
  3–4 Bark à la quinte et à la double octave comme à l'octave, c'est une propriété de l'oreille et
  non de l'octave.
- **Mesurer par nuance et par registre**, en particulier pour les cuivres, le hautbois et le cor
  anglais.

Et une réserve que le calcul ne lèvera pas : ce qui est mesuré est le mélange spectral. La fusion
timbrale en a besoin, mais elle demande aussi la phase, l'espace, et des musiciens qui
s'écoutent.
