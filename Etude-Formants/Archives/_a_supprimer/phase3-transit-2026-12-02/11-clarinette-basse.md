## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 173 échantillons, le corpus le plus fourni des bois. La
méthode explore **440–5 583 Hz** (44 demi-tons). Un renforcement de 1/3 d'octave y est retenu
dans 62 % des positions à 6 dB et 69 % à 12 dB (`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Q (enveloppe vraie) | Statut |
|---|---|---|---|---|---|
| **1 244 Hz** | Ré♯6 | +3,2 dB | 19 | 7,2 (pic localisé) | **probable** — SOL + Xsamples au même point (VN, mêmes enregistrements VSL que SOL, ne compte pas) |
| 2 487 Hz | Ré♯7 | +5,5 dB | 31 | — | observé (SOL seul) |
| 5 270 Hz | Mi8 | +2,1 dB | 42 | — | `fragile-cr` |

S'y ajoute une zone **absente de SOL** : **2 225 Hz**, retenue par VN et VO au même point de
grille (observé).

Le **candidat de 466 Hz** reste le cas de référence du filtre de rejet : +11,3 dB quand la
bande est éclairée par les harmoniques 2 et 3, 0,0 dB par les harmoniques 4 à 7. Un formant ne
dépend pas du rang qui le révèle. C'était un effet de hauteur, situé là même où l'ancienne
étude plaçait son « F1 » de 323 Hz.

Le LPC note à note place 1 244 Hz au 76e centile de son propre spectre
(`_APPARIEMENT-LPC.md`).

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −16,5 dB/octave (σ 5,7) |
| Harmoniques par note | 44 [8–90] |
| Balance impair − pair | +4,5 dB |
| Enveloppe vraie (méthode 6) | 323 Hz, σ 504 Hz |
| ρ hauteur (SOL · Xsamples · VO · VN) | 0,88 · 0,57 · 0,86 · 0,95 |

### Registres

`Data/registres.md` : grave A#1–D3 · médium D#3–G#3 · aigu A3–A#4 · suraigu à partir de B4. Les
formants n'ont pas été mesurés registre par registre.

<!-- DEBUT-TRAVAUX-27-10 -->
<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

Le spectre suit la hauteur (classe B ; σ de l'enveloppe vraie supérieur à sa valeur médiane).
L'agrégation fait pourtant apparaître une **région de renforcement localisée vers 1 244 Hz**,
retrouvée dans un second corpus au même point et accompagnée d'un Q mesurable (7,2). Elle
est compatible avec l'ancien Fp (1 204 Hz) et le cepstre de mai 2026 (1 195–1 260 Hz). Elle
est « probable » et non répliquée : son q de route A dépend du modèle nul choisi.

La balance impair − pair (+4,5 dB) est la signature du tuyau cylindrique fermé. Elle croît
vers le grave de la famille : +0,7 (Si♭), +4,2 (Mi♭), +4,5 (basse), +5,1 dB (contrebasse).

Aucune source classique (Backus, Giesler, Meyer) ne traite la clarinette basse.

## Hypothèse d'orchestration

- **Clarinette basse et tuba basse vers 1 244 Hz.** Le 1 244 Hz de la clarinette basse
  (probable) coïncide avec une zone observée du tuba basse (VN + ZSamples, absente de SOL).
  C'était présenté comme « le seul unisson dont les deux membres sont corroborés ». Au sens
  du protocole, un membre au moins n'est pas distinguable du hasard. C'est une **hypothèse à
  tester**, la plus intéressante des coïncidences de l'étude.
- **Doublure de comblement.** Avec une dominance impaire de +4,5 dB, un instrument à spectre
  complet doublant à l'octave **pourrait** remplir les partiels pairs. Non testé.
- Les doublures annoncées autrefois (trombone basse, contrebasson, flûte basse) comparaient
  des zones de fondamentale. Elles sont à reprendre.

## Journal

- **2026-10-23** — Zones à 1 244, 2 487 et 5 270 Hz ; candidat à 466 Hz rejeté, cas de
  référence du filtre. Critère assoupli : 5 270 Hz déclassé en `fragile-cr`.
- **2026-10-26** — Zone à 2 225 Hz retrouvée par VN et VO.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : 1 244 Hz **probable**, 2 487 Hz
  et 2 225 Hz observés. L'« unisson » avec le tuba basse devient une hypothèse. Version
  antérieure : commit `14d82d7`.
