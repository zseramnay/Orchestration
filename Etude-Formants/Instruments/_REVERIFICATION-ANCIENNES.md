---
id: reverification-anciennes
titre: Trois conclusions de l'ancienne étude revérifiées avec la chaîne v7
date: 2026-12-04
protocole: PROTOCOLE.md v1.3.2
script: Scripts/v7-formants-2026/reverifier_anciennes.py (et descripteurs_variantes.py)
donnees: Etude-Formants/Mesures/Reverification-anciennes/
---

# Trois conclusions de l'ancienne étude, revérifiées

> **Aucune mesure nouvelle.** Tout est relu dans `Resultats-v7/` (méthode 8, statuts du
> protocole), dans la carte vocalique de SOL et sa vérification entre corpus (méthode 12), et
> dans les spectres moyens sans attaque de `Mesures/`. Relancer :
> `python3 Scripts/v7-formants-2026/reverifier_anciennes.py --racine Etude-Formants`.

| Ancienne conclusion | Verdict | En une phrase |
|---|---|---|
| Zone de convergence /o/–/ɑ/, 377–506 Hz, « 11 instruments de 4 familles » | **non confirmée** | Hors de portée de la méthode 8 pour trois des cinq membres nommés ; la méthode 12 n'y place ni /ɑ/ ni un /o/ stable entre corpus. |
| « Triple convergence » de la clarinette en Si♭ | **non confirmée** | Le candidat vers 1,1 kHz est rejeté comme effet de hauteur ; ce qui subsiste est 1 567 Hz, au statut « probable ». |
| La sourdine harmon est la seule à *augmenter* le volume du trombone (+0,63) | **sens confirmé, singularité non confirmée** | Hausse dans les deux corpus qui ont cette sourdine, mais la wah fermée fait de même. |

## 1. La zone de convergence /o/–/ɑ/ (377–506 Hz)

### Ce qui était affirmé

L'ancienne synthèse (`Historique/v1-v6/Scripts/v4-html-docx-enriched/build_synthese_html_docx.py`) plaçait le
F1 de onze instruments dans 377–506 Hz et y voyait « la base acoustique des doublures les plus
admises ». Les membres nommés : cor 388, saxophone alto 398, cor anglais 452, clarinette en Si♭
463, basson 495, violon 506 Hz. Le saxophone n'est pas dans l'étude actuelle.

### Pourquoi la valeur de départ ne tient pas

Ces F1 venaient des enveloppes `specenv` d'Orchidea. Leur lissage d'ordre fixe laisse passer le
peigne harmonique dès f0 > 276 Hz (`00-METHODE.md`, défaut 1). Un « F1 » vers 400–500 Hz sur
toute la tessiture est donc, pour une bonne part, la fondamentale ou le deuxième harmonique des
notes du médium.

### Méthode 8

| Instrument | Ancien F1 | Domaine de la méthode 8 | Zone mesurable | Formant v7 dans la zone |
|---|---|---|---|---|
| Cor en Fa | 388 Hz | 370–5 583 Hz | oui | aucun |
| Cor anglais | 452 Hz | 1 244–5 583 Hz | **non** | — |
| Clarinette en Si♭ | 463 Hz | 1 108–5 583 Hz | **non** | — |
| Basson | 495 Hz | 440–5 583 Hz | oui | 494 Hz (Si4), **observé**, Xsamples + ZSamples, absent de SOL |
| Violon | 506 Hz | 1 479–5 583 Hz | **non** | — |

La méthode 8 ne mesure rien sous 3 à 6 fois la fondamentale la plus grave
(`_FENETRE-DE-REDRESSEMENT.md`). Pour le cor anglais, la clarinette et le violon, la zone est
hors de son domaine : la méthode ne peut ni confirmer ni infirmer. Là où elle mesure (cor,
basson), elle ne retient rien de répliqué ni de probable.

### Méthode 12 (carte vocalique, Bark)

C'est l'outil adapté à la question, puisqu'il nomme une voyelle sans supposer de formant fixe.
Sur les 22 instruments de SOL, **21 cellules** assignables (registre × nuance) ont un F1 dans
377–506 Hz (`Mesures/Reverification-anciennes/zone-o-a-methode12.csv`) :

| Voyelle | Cellules | Dont même voyelle dans tous les corpus qui ont la cellule |
|---|---|---|
| /ɛ/ | 7 | 1 (cor, médium, fort) |
| /ɔ/ | 6 | 1 (cor, aigu, moyen — mais F1 = f0) |
| /œ/ | 4 | 1 (contrebasse, suraigu, doux) |
| /e/ | 2 | 0 |
| /ø/ | 2 | 0 |
| /o/, /ɑ/, /a/ | 0 | — |

Parmi les membres nommés de l'ancien cluster : **clarinette 0 cellule sur 12, basson 0 sur 12**
(son F1 est vers 500–530 Hz et ses voyelles sont /ɔ/, /œ/, /ɛ/), cor 4 sur 10, violon 3 sur 12,
cor anglais 2 sur 9.

### Lecture

**Mesure.** Aucun formant répliqué ou probable dans la zone ; aucune cellule vocalique /o/ ou /ɑ/
dans la zone ; une seule cellule /ɔ/ concordante entre corpus, et son F1 est la fondamentale.

**Interprétation acoustique.** L'ancienne zone nommait une voyelle d'après F1 seul. Une voyelle se
définit par F1 *et* F2 : à F1 égal, les instruments de la zone se répartissent surtout entre /ɛ/,
/œ/ et /ø/, selon F2. Le regroupement par F1 n'est donc pas une convergence vocalique, même là où
les F1 coïncident. La coïncidence de F1 elle-même est compatible avec la tessiture commune des
instruments concernés : un F1 qui suit la note tombe là où tombent les notes.

**Hypothèse d'orchestration.** Les doublures citées (cor, basson, clarinette, cor anglais,
violoncelle) restent des usages, et des hypothèses d'écoute. Elles ne peuvent plus s'appuyer sur
une « voyelle commune » mesurée.

## 2. La « triple convergence » de la clarinette en Si♭

### Ce qui était affirmé

L'audit de juin 2026 (`Historique/audits/Audits and resume/260601-AUDIT_et_MISES_A_JOUR.md`) notait :
LPC-F1 = 1 126 Hz ≈ Fp = 1 134 Hz, « cas unique de convergence des trois métriques ». Le
troisième chiffre de ce même audit, le cepstre (Cep-80), valait **1 443 Hz**, soit 4,4 demi-tons
plus haut. Il n'y avait donc que **deux** valeurs concordantes. La convergence vraiment triple
de l'audit (LPC 1 109, Fp 1 063, cepstre 1 055 Hz) était celle du **cor anglais**.

### Pourquoi elle ne compte plus

- Le Fp est abandonné : un centroïde borné ne mesure pas une résonance (`00-METHODE.md`, défaut 2).
- Le LPC et le cepstre de mai 2026 forment **une seule** famille de preuves (`PROTOCOLE.md` § 5) :
  même s'ils concordaient, ils compteraient pour une corroboration, pas pour deux.
- L'audit attribuait lui-même l'accord LPC–Fp à la domination spectrale du registre de clairon,
  c'est-à-dire à un effet de hauteur.

### Méthode 8

| Zone | Note | Verdict | Statut | Corpus |
|---|---|---|---|---|
| ≈ 1 108 Hz | Do♯6 | **rejeté** | — | +15,4 dB aux rangs 2–3, +4,3 dB aux rangs 4–7, robuste à aucune fenêtre |
| 1 567 Hz | Sol6 | retenu | **probable** | SOL ; route B (cepstre mai26 1 636 Hz, Backus/Meyer 1 500 Hz, carte vocalique 1 498 Hz) |
| 3 517 Hz | La7 | retenu | observé | SOL + ZSamples (Xsamples à 3 726 Hz) |
| 4 974 Hz | Ré♯8 | fragile | — | SOL |

Le cor anglais, lui, n'est pas mesurable vers 1,06 kHz : son domaine commence à 1 244 Hz. Ses
formants v7 sont 2 216 Hz (observé, SOL + VN, même bibliothèque VSL) et 4 183 Hz (observé).

### Lecture

**Mesure.** Le seul candidat de la clarinette proche de 1,1 kHz est rejeté par le test du rang
harmonique ; la zone qui subsiste est 1 567 Hz, « probable », non répliquée.

**Interprétation acoustique.** L'accord LPC–Fp vers 1,13 kHz est compatible avec ce que la
méthode 8 décrit : une énergie qui suit les notes du clairon, non une résonance fixe. La
clarinette n'est pas un cas « unique » de convergence : c'est un instrument de classe B (ρ = 0,77
dans SOL), dont le spectre suit largement la hauteur.

**Hypothèse d'orchestration.** Aucune ne découle de l'ancienne convergence. Celles de la fiche
(`FullSOL2020/10-clarinette-sib.md`) portent sur 1 567 Hz et sur la dominance impaire au chalumeau.

## 3. La sourdine harmon du trombone et le « volume »

### Ce qui était affirmé

L'étude du volume (`Etude-Volume/`) donnait au trombone avec harmon, au grave, un indice de
volume supérieur de 0,63 à celui du trombone nu (1,18 contre 0,55), et la présentait comme la
seule sourdine à augmenter le volume. Les propres tableaux de cette étude
(`volume_koechlin_v3.csv`) ne le disaient déjà pas : au grave, la wah (0,67) et la sèche (0,65)
dépassaient aussi le trombone nu, de moins. La harmon était la plus forte hausse, pas la seule.

L'indice combinait étendue
/ centroïde (V1), part d'énergie basse (V2) et MFCC 1 (V4), calculés sur les `moments`
d'Orchidea, qui moyennent les trames depuis l'échantillon 0 en les pondérant par l'énergie :
l'attaque y pèse lourd (`00-METHODE.md`, « Source des données »).

### Recalcul sans attaque

V1 et V2 sont recalculés sur les spectres moyens sans attaque, sur les couples note × nuance
communs à l'instrument nu et à la variante, **à nuance égale**, dans chaque corpus
(`Mesures/Reverification-anciennes/sourdines-volume.csv`). « Hausse » = V1 et V2 montent tous
deux. *Corrigé le 04/12/2026 :* la première version comparait la note seule, nuances
moyennées. L'instrument nu (pp, mf et ff, le ff dominant la moyenne) était alors opposé à une
variante souvent enregistrée en mf seulement. Les conclusions ci-dessous tiennent ; trois
verdicts secondaires et les valeurs ont changé.

| Variante | SOL | ZSamples | Xsamples |
|---|---|---|---|
| Trombone + **harmon** | **hausse** (V1 1,03 → 1,96 ; V2 0,80 → 0,83) | **hausse** (1,01 → 1,55 ; 0,63 → 0,89) | — |
| Trombone + **wah fermé** | **hausse** (1,03 → 1,59 ; 0,79 → 0,83) | **hausse** (0,92 → 1,30 ; 0,62 → 0,80) | — |
| Trombone + cup | baisse | hausse | mixte |
| Trombone + sourdine sèche | hausse, faible (1,03 → 1,06 ; 0,79 → 0,83) | baisse | — |
| Trombone + wah ouvert | baisse | mixte | — |
| Trompette + harmon | baisse (centroïde 1 822 → 4 983 Hz) | **hausse** (1 607 → 1 308 Hz) | mixte (1 324 → 2 611 Hz) |

### Lecture

**Mesure.** Sans attaque, la harmon élargit le spectre du trombone et y renforce la part sous
1 kHz, dans les deux corpus qui la contiennent. La wah fermée produit le même déplacement, dans
les deux mêmes corpus. La sourdine sèche le produit aussi dans SOL, mais faiblement, et pas dans
ZSamples. La composante MFCC de l'ancien indice n'est pas recalculée, et la
corrélation de l'indice avec l'échelle de Koechlin (ρ = −0,76) n'est pas revérifiée.

**Interprétation acoustique.** Le sens de l'ancien résultat ne venait donc pas de l'attaque.
Sa singularité, elle, n'existait déjà pas dans les tableaux de l'ancienne étude, et ne se retrouve pas ici : deux sourdines à cavité fermée ou presque fermée sur l'axe du pavillon
(harmon, wah fermée) se comportent de la même façon sur le trombone. C'est compatible avec un
filtrage qui affaiblit la région de 1 à 2 kHz du trombone nu plus que son grave ; ce mécanisme
n'est pas mesuré ici. Sur la trompette, la harmon déplace au contraire l'énergie vers l'aigu dans
SOL et Xsamples, et vers le grave dans ZSamples : l'exemplaire et son réglage (tige) comptent,
comme pour les formants des variantes (`_SOURDINES-PUPITRES.md`).

**Hypothèse d'orchestration.** Harmon et wah fermée donneraient au trombone un son plus « large »
au sens de Koechlin que l'instrument nu. Hypothèse testable à l'écoute, en comparant les deux
sourdines entre elles et à l'instrument nu, note à note.

## Ce qui reste à revérifier

- La corrélation de l'indice de volume avec l'échelle de Koechlin, une fois l'indice entier
  recalculé sans attaque (y compris MFCC 1).
- Les autres résultats de `Etude-Volume/` (plans orchestraux, matrice d'homogénéité), qui
  reposent sur les mêmes `moments` et, pour certains, sur le Fp.

## Journal

- **2026-12-04** — Première version, à la demande de Yan Maresz.
- **2026-12-04 (suite)** — Descripteurs recalculés à nuance égale (`descripteurs_variantes.py`) :
  valeurs du § 3 corrigées. Changent de verdict : trombone avec sourdine sèche dans SOL (mixte →
  hausse faible), trombone avec wah ouvert dans ZSamples (baisse → mixte), trompette avec harmon
  dans Xsamples (baisse → mixte). Les conclusions du § 3 sont inchangées.
