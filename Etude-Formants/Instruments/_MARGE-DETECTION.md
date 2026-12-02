---
id: marge-detection
titre: Ce que la méthode 8 aurait vu — marge de détection
date: 2026-12-02
script: Validation/marge_detection.py
donnees: Validation/marge-detection.json
---

# Ce que la méthode 8 aurait vu — marge de détection

> **À lire avec** `PROTOCOLE.md` § 6.3 et § 5 (statuts d'instrument, v1.2).

## La question

« Aucun formant retenu » ne vaut que si l'on sait ce que la méthode **aurait** retenu. Sans
cela, une absence de détection et une absence de formant se confondent. La même question vaut
pour les formants « observés » dans un seul corpus : un formant réel peut-il échapper à
certains corpus ?

## Méthode

On injecte dans **chaque spectre réel** un renforcement gaussien en log-fréquence, de largeur
à mi-hauteur 1/3 d'octave (proche du Q ≈ 4 des pics localisés). On en fait varier l'amplitude
au sommet (1 à 12 dB) et la position (tous les 2 demi-tons du domaine). La chaîne est ensuite
appliquée **sans modification** : enveloppe composite, candidats, bootstrap par note, test de
fenêtre, graine fixe.

Le pic injecté est **détecté** si un candidat `retenu-cr` apparaît à ≤ 1 demi-ton de sa
position. La **marge** est la plus petite amplitude détectée dans ≥ 80 % des positions.
Autour des formants déjà retenus, une garde de 1/3 d'octave est laissée : plus près,
`trouver_formants` fusionne les deux pics, ce qui est la limite de résolution de la méthode.
Sensibilité testée à 1/6 et 2/3 d'octave pour les cas négatifs.

## Premier constat : le domaine exploré

La méthode 8 ne cherche **qu'entre un plancher et 6 000 Hz**. Le plancher est le rang
harmonique minimal du redressement local, soit 3 à 6 fois f0_min ; les 6 000 Hz sont le
plafond de `trouver_formants`. Pour les instruments aigus, la fenêtre se réduit à presque rien :

| Instrument (SOL) | Domaine exploré | Largeur |
|---|---|---|
| Petite flûte | 4 432–5 583 Hz | **4 demi-tons** |
| Clarinette en Mi♭ | 3 320–5 583 Hz | 9 |
| Flûte basse | 2 216–5 583 Hz | 16 |
| Flûte | 1 863–5 583 Hz | 19 |
| Violon | 1 479–5 583 Hz | 23 |
| … graves | 174–440 Hz → 5 583 Hz | 44 à 60 |

Pour la petite flûte, **ZSamples et VO n'explorent aucune bande** sous 6 kHz.

## Second constat : la sensibilité est faible

Médiane sur les 22 instruments de SOL, renforcement de 1/3 d'octave :

| Amplitude | 2 dB | 4 dB | 6 dB | 8 dB | 12 dB |
|---|---|---|---|---|---|
| Part des positions détectées | 3 % | 28 % | 42 % | 58 % | 79 % |

Les formants effectivement retenus ont des résidus de 4 à 8 dB. **Un formant réel de cette
taille échappe donc à un corpus environ une fois sur deux.** Les flûtes font exception :
88 à 100 % dès 4 dB, dans 1,7–5,6 kHz. Les anches doubles sont les moins sensibles : le
hautbois et le cor anglais n'atteignent pas 80 % même à 12 dB.

Le contrôle positif (basson) le confirme. Sa marge est de 12 dB. Dans un premier essai avec une garde de 2 demi-tons, les positions
situées à 1/3 d'octave de ses formants retenus n'étaient jamais détectées : c'est la fusion.

## Conséquences

1. **La petite flûte n'est pas un « résultat négatif répliqué »**, contrairement à ce
   qu'affirmaient `_REPLICATION.md` et `_CORPUS-CROISES.md` (« l'un des acquis les plus
   sûrs »). La méthode n'y regarde que 4 demi-tons dans un corpus, et rien dans les deux
   autres. Statut : **indéterminé** (couverture insuffisante).
2. **Flûte basse et clarinette en Mi♭ : « observé hors SOL ».** Rien n'est retenu dans SOL,
   mais d'autres corpus retiennent des candidats qui ne concordent pas : Xsamples 1 567 et
   4 974 Hz contre ZSamples 2 792 et 3 726 Hz pour la flûte basse ; VO 3 759 contre ZSamples
   5 270 Hz pour la clarinette Mi♭. Pour la flûte basse, la marge SOL est bonne (4 à 6 dB
   selon la largeur, dans 2,2–5,6 kHz) : SOL n'y voit aucun renforcement ≥ 6 dB.
3. **Aucun instrument n'est « non détecté »** aujourd'hui.
4. **La faible réplication s'explique en partie par la sensibilité.** Un formant « observé »
   dans un seul corpus n'est pas pour autant douteux : il peut avoir échappé aux autres. Le
   test de permutation dit si l'accord dépasse le hasard ; la marge dit qu'un **désaccord** ne
   prouve pas l'absence. Chaque fiche porte désormais sa ligne de sensibilité.
5. **Les formants au-dessus de 6 kHz et sous le plancher ne sont jamais testés.** Toute
   conclusion « pas de formant » est bornée à ce domaine.

## Limites

- Forme du pic idéalisée (gaussienne en log-fréquence, appliquée identiquement à toutes les
  notes) : un formant réel varie avec la dynamique et le registre.
- La détection s'arrête à la première amplitude retenue ; la monotonie est supposée.
- Calculé pour SOL (22 instruments) et pour les corpus externes des trois instruments sans
  formant dans SOL, pas pour l'ensemble des corpus externes.
