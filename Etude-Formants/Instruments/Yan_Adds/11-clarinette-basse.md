---
id: clarinette-basse
nom: Clarinette basse en Sib
nom_en: Bass clarinet
famille: bois
sous_famille: clarinettes
ordre: 11
source_echantillons: Yan_Adds-Divers/Winds/Bass-Clarinet-Bb/ordinario
provenance: VSL
technique: ordinario
n_echantillons: 173
tessiture_mesuree: A#1–E6
f0_min_hz: 58.3
f0_max_hz: 1318.5

classe: B
pertinence_formant: partielle
rho_hauteur: 0.88

formants:
  - { hz: 1244, route: "route A", statut: "probable", residu_db: 3.15, etendue_residu: [783, 5915],  verdict: retenu-cr, notes: 19 }
  - { hz: 2487, route: "1 corpus", statut: "observé", residu_db: 5.49, etendue_residu: [1759, 3726], verdict: retenu-cr, notes: 31 }
  - { hz: 5270, residu_db: 2.13, etendue_residu: [415, 5915],  verdict: fragile-cr, notes: 42,
      ic_bas: [4.2, -0.6], commentaire: "declasse le 23/10 : moitie de rang eleve a +0,0 dB, IC negatif" }

candidats_rejetes:
  - { hz: 466, residu_db: 5.82, verdict: rejete, raison: "+11,3 dB aux rangs 2-3 mais 0,0 dB aux rangs 4-7 — effet de hauteur" }

pente_db_octave: -16.5
pente_sd: 5.7
harmoniques_par_note: 44
harmoniques_min_max: [8, 90]
balance_impair_pair_db: 4.5
enveloppe_vraie_hz: 323
enveloppe_vraie_sd: 504

version_mesure: 2026-10-23-wav-v1
---

# Clarinette basse en Sib

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **VSL / ConTimbre / perso (Yan_Adds)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 440–5583 Hz (44 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 62 % des positions à 6 dB et 69 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **1244 Hz** (Ré♯6) | **probable** · pic localisé (Q = 7,2) | SOL + Xsamples | route A : q < 0,001 · route B : q = 0,92 |
> | **2487 Hz** (Ré♯7) | **observé** | SOL seul | route B : q = 1,00 |
>
> Zones vues par d'autres corpus, absentes de SOL : 2225 Hz (Do♯7) — VN + VO, **observé**.
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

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
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 1244 Hz | probable | 75,6 % |
| 2225 Hz | observé | 86,7 % |
| 2487 Hz | observé | 82,2 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 12 % | 5 % | 2 % |
| chalumeau | 12 % | 7 % | 2 % |
| gorge | 11 % | 4 % | 3 % |
| clarine | 21 % | 4 % | 0 % |
| suraigu | 0 % | 0 % | 0 % |

**Effet doux → fort : +10 points.** La localisation s'améliore en jeu fort.

#### Dans la table des mélanges

21 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 20 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Trombone basse | 44 % | Clarinette en Sib | 72 % |
| Violon | 40 % | Flûte basse | 61 % |
| Basson | 37 % | Clarinette en Mib | 58 % |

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
