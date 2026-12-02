## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 134 échantillons, toutes nuances confondues. La méthode
explore **370–5 583 Hz** (47 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 55 %
des positions à 6 dB et 82 % à 12 dB (`_MARGE-DETECTION.md`). Pour les cuivres, la lecture au-
dessus du médium est limitée (`_REGISTRES-PEDALE.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Statut |
|---|---|---|---|---|
| 739 Hz | Fa♯5 | +5,4 dB | 12 | observé (SOL seul) |
| 2 216 Hz | Do♯7 | +3,7 dB | 32 | observé — SOL + VN au même point ; q = 0,21 |
| 4 183 Hz | Do8 | +3,6 dB | 41 | observé (SOL seul) |
| 466 Hz | La♯4 | +3,0 / +3,2 dB | — | `fragile-cr` : test de rang passé, test de fenêtre échoué |

Le 739 Hz est le mieux circonscrit (résidu de 554 à 1 174 Hz). Le LPC note à note place
2 216 Hz au 31e centile de son propre spectre : pas de corroboration (`_APPARIEMENT-LPC.md`).

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −16,8 dB/octave (σ 2,9) |
| Harmoniques par note | 56 [15–90] |
| Balance impair − pair | −3,8 dB |
| Enveloppe vraie (méthode 6) | 388 Hz, σ 131 Hz |
| ρ hauteur (SOL · ZSamples · Xsamples · VN) | 0,71 · 0,66 · 0,51 · 0,36 |

### Registres

`Data/registres.md` : sons pédale F1–A1 · grave A#1–B2 · médium C3–E4 · aigu F4–F5 · suraigu à
partir de F#5. Les formants n'ont pas été mesurés par registre ni par nuance.

<!-- DEBUT-TRAVAUX-27-10 -->
<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Deux indicateurs semblent se contredire : un ρ élevé dans SOL (0,71) et un pic d'enveloppe
vraie très stable (388 Hz, σ 131 Hz). Le ρ varie d'ailleurs beaucoup d'un corpus à l'autre
(0,36 à 0,71). Une explication **compatible** avec les mesures : chez les cuivres,
l'enrichissement harmonique dépend davantage de la nuance que du registre, et des corpus aux
nuances différentes donnent des ρ différents. D'où la classe A/B. L'analyse par nuance reste
à faire.

La région où la littérature place le formant du cor (Backus 400–500 Hz, Giesler 250–500 Hz,
Meyer ~450 Hz) correspond :

- au pic d'enveloppe vraie (388 Hz), qui est une mesure note par note et non un formant
  validé ;
- au candidat fragile de 466 Hz, qui passe le test de rang des deux côtés mais échoue au
  test de fenêtre.

Les deux indices sont **compatibles** avec la littérature. Aucun n'atteint le statut
« probable ». Si la résonance existe mais se déplace avec la nuance, la bande agrégée est
étalée, ce qui expliquerait l'échec au test de fenêtre. C'est une hypothèse.

L'ancien F1 (388 Hz) et l'ancien Fp (738 Hz) tombent sur l'enveloppe vraie et sur le 739 Hz.
C'est une configuration favorable (tessiture grave, rapport F1/milieu de tessiture de 1,87),
pas une validation de l'ancienne méthode.

## Hypothèse d'orchestration

- La région de **4 183 Hz** rapproche le cor, le hautbois et le cor anglais, trois formants
  observés chacun dans SOL seul. Présentée jusqu'ici comme « la convergence inter-familles la
  mieux établie », elle **pourrait** participer à la fusion cor–bois. C'est une hypothèse,
  pas un résultat.
- Le 739 Hz, large et situé dans la zone /o/–/a/, **est compatible avec** le caractère rond
  qu'on prête au cor. Aucune écoute ne l'a testé.
- Le « super-cluster à 323 Hz » de l'ancienne étude (cor, trompette, alto) réunissait des
  valeurs qui suivaient les fondamentales. Il est écarté.

## Journal

- **2026-10-23** — Zones à 739, 2 216 et 4 183 Hz ; 466 Hz en `fragile-cr` avec le critère
  assoupli. Contradiction ρ / enveloppe vraie attribuée à la dépendance à la nuance.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : trois formants observés.
  L'accord avec la littérature repose sur des indices (enveloppe vraie, candidat fragile),
  non sur un formant validé. Version antérieure : commit `14d82d7`.
