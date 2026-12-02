## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 126 échantillons. La méthode explore **1 108–5 583 Hz**
(28 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 43 % des positions à 6 dB
et 71 % à 12 dB (`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Statut | Preuve |
|---|---|---|---|---|---|
| **1 567 Hz** | Sol6 | +6,7 dB | 8 | **probable** | route B : cepstre mai26 1 636 Hz, Backus/Meyer 1 500 Hz, carte vocalique 1 498 Hz (q = 0,10) ; aucun autre corpus |
| 3 517 Hz | La7 | +4,9 dB | 22 | observé | route A : SOL + ZSamples au même point ; Xsamples à 3 726 Hz ; q = 0,21 |
| 4 974 Hz | Ré♯8 | +4,0 dB | 26 | `fragile-cr` (test de fenêtre) | — |

Le candidat de 1 108 Hz est rejeté : +15,4 dB aux rangs 2–3, mais +4,3 dB aux rangs 4–7, et il
n'est robuste à aucune fenêtre. C'est la signature d'un effet de hauteur, ou du flanc du
renforcement de 1 567 Hz.

Le LPC note à note place 3 517 Hz au 74e centile de son propre spectre et 1 567 Hz au 29e
(`_APPARIEMENT-LPC.md`).

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −18,5 dB/octave (σ 5,4) |
| Harmoniques par note | 22 [7–74] |
| Balance impair − pair | +0,7 dB |
| Enveloppe vraie (méthode 6) | 678 Hz, σ 531 Hz |
| ρ hauteur (SOL · ZSamples · Xsamples · VO) | 0,77 · 1,0 · 0,68 · 0,82 |
| Coude spectral (`_COUPURE-BENADE.md`) | 2 094 · 2 078 · 1 970 · 2 013 Hz sur quatre corpus |

### Registres

`Data/registres.md` : chalumeau D3–D4 · gorge D#4–G#4 · clairon A4–A#5 · suraigu à partir de
B5. Les formants n'ont pas été mesurés registre par registre.

<!-- DEBUT-TRAVAUX-27-10 -->
<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre suit largement la hauteur (classe B). Le descripteur le **mieux répliqué** de
l'instrument n'est pas un formant mais le **coude spectral**, stable vers 2 kHz dans quatre
corpus, à 1,1 demi-ton près. Il est compatible avec une coupure du réseau de trous latéraux,
mais l'attribution n'est pas démontrée : le violon, sans trous, donne un coude aussi stable.

Les deux zones de renforcement sont **compatibles** avec la littérature :

- **1 567 Hz** est à 0,8 demi-ton du 1 500 Hz de Backus et Meyer. C'est le seul formant de
  l'étude qui réunit trois lignes de preuve indépendantes de la méthode 8. Il n'est retrouvé
  par aucun autre corpus. Il est « probable », pas répliqué.
- **3 517 Hz** tombe dans la plage 3 000–4 000 Hz de Giesler. Deux corpus le placent au même
  point de grille, mais cet accord ne dépasse pas le hasard une fois les cinq corpus pris en
  compte (`_PERMUTATION-5-CORPUS.md`).

L'idée que Backus–Meyer et Giesler décrivent **deux régions distinctes** plutôt que des
valeurs contradictoires reste la lecture la plus simple des mesures. Elle n'est cependant
établie qu'au niveau « probable » pour l'une et « observé » pour l'autre.

La balance impair − pair (+0,7 dB) est la plus faible des clarinettes. C'est compatible avec
une mesure sur toute la tessiture, où le clairon et le suraigu (troisième mode) diluent la
dominance impaire du chalumeau.

## Hypothèse d'orchestration

- **Flûte au-dessus de la clarinette, à l'octave.** La fondamentale de la flûte tombe sur
  l'harmonique 2 de la clarinette, partiel affaibli par le tuyau fermé (balance −4,2 dB pour
  la flûte, +0,7 dB pour la clarinette). La flûte **pourrait** combler ce creux. Mesurée sur
  toute la tessiture, la dominance impaire de la Si♭ est toutefois faible : l'effet serait à
  chercher surtout au chalumeau. Hypothèse à tester par registre.
- La convergence cor anglais–clarinette « Δ = 11 Hz » de l'ancienne étude comparait deux
  médianes de tessiture. Elle est écartée.
- Le 3 517 Hz de la Si♭ et le 3 320 Hz de la Mi♭ (fragile) **suggèrent** une région commune
  à la famille. Ce n'est pas établi.

## Journal

- **2026-10-23** — Zones à 1 567 et 3 517 Hz ; le « désaccord » Backus–Meyer / Giesler relu
  comme deux régions distinctes. Candidat à 1 108 Hz rejeté (effet de hauteur).
- **2026-10-28** — Coude spectral stable sur quatre corpus (tâche C10).
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : 1 567 Hz **probable** (route B),
  3 517 Hz observé (accord à deux corpus non distinguable du hasard). Les accords
  « excellents » avec la littérature deviennent des compatibilités chiffrées. Version
  antérieure : commit `14d82d7`.
