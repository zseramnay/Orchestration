---
id: violoncelle
nom: Violoncelle
nom_en: Violoncello
famille: cordes
sous_famille: cordes solistes
ordre: 21
source_echantillons: FullSOL2020/Strings/Violoncello/ordinario
provenance: IRCAM
technique: ordinario
n_echantillons: 291
tessiture_mesuree: C2–C6
f0_min_hz: 65.4
f0_max_hz: 1046.5

classe: C
pertinence_formant: pertinente
rho_hauteur: 0.82

formants:
  - { hz: 1108, route: "route A", statut: "observé", residu_db: 4.26, etendue_residu: [932, 1174],  verdict: retenu-cr,  notes: 15 }
  - { hz: 2216, route: "1 corpus", statut: "observé", residu_db: 6.55, etendue_residu: [1863, 2635], verdict: retenu-cr,  notes: 28 }
  - { hz: 3948, route: "route A", statut: "observé", residu_db: 4.14, etendue_residu: [1759, 5915], verdict: retenu-cr,  notes: 38 }
  - { hz: 554, route: "1 corpus", statut: "observé",  residu_db: 3.38, etendue_residu: [494, 622],   verdict: retenu-cr, notes: 6,
      ic_bas: [2.0, 3.9], commentaire: "CONFIRME le 23/10 ; coincide exactement avec le basson" }

pente_db_octave: -13.3
pente_sd: 1.4
harmoniques_par_note: 47
harmoniques_min_max: [10, 90]
balance_impair_pair_db: -2.6
enveloppe_vraie_hz: 312
enveloppe_vraie_sd: 554

version_mesure: 2026-10-23-wav-v1
---

# Violoncelle

> ## Statut des formants — protocole v1.3.2 (PROTOCOLE.md § 5)
>
> Cinq corpus confrontés. Provenance de ce corpus : **IRCAM (FullSOL2020)**.
>
> **Sensibilité** (PROTOCOLE.md § 6.3) : la méthode 8 n'explore ici que 494–5583 Hz (42 demi-tons). Un renforcement de 1/3 d'octave y est retenu dans 33 % des positions à 6 dB et 50 % à 12 dB : un formant réel peut donc échapper à un corpus et pas à un autre.
>
> | Formant | Statut | Corpus au même point de grille | Test contre le hasard |
> |---|---|---|---|
> | **554 Hz** (Do♯5) | **observé** | SOL seul | route B : q = 1,00 |
> | **1108 Hz** (Do♯6) | **observé** · pic localisé (Q = 6,4) | SOL + VN | route A : q = 0,25 · route B : q = 0,60 |
> | **2216 Hz** (Do♯7) | **observé** | SOL seul | route B : q = 0,99 |
> | **3948 Hz** (Si7) | **observé** · pic localisé (Q = 18,3) | SOL + VN | route A : q = 0,30 · route B : q = 1,00 |
>
> Zones vues par d'autres corpus, absentes de SOL : 2631 Hz (Mi7) — VN + VO, **observé**.
>
> **répliqué** : ≥ 3 corpus de provenances distinctes · **probable** : q ≤ 0,10 dans un test contre le hasard · **observé** : vu, mais non distinguable du hasard (ce n'est pas une réfutation). Voir `PROTOCOLE.md`, `_PERMUTATION-5-CORPUS.md`, `_ROUTE-B-NUL.md`.
>
> `etendue_residu` dans l'en-tête **n'est pas une largeur de bande** : c'est l'étendue du résidu de la méthode 8, souvent une butée de plage. Les largeurs mesurées sont dans `_LARGEURS-DE-BANDE.md`.

## Mesure

### Méthode et domaine

Méthode 8, selon `PROTOCOLE.md`, sur 291 échantillons (47 harmoniques par note en médiane). La
méthode explore **494–5 583 Hz** (42 demi-tons). Un renforcement de 1/3 d'octave y est retenu
dans 33 % des positions à 6 dB et 50 % à 12 dB : sensibilité faible (`_MARGE-DETECTION.md`).

### Formants

| Zone | Note | Résidu | Notes distinctes | Q (enveloppe vraie) | Statut |
|---|---|---|---|---|---|
| 554 Hz | Do♯5 | +3,4 dB | 6 | — | observé (SOL seul) |
| 1 108 Hz | Do♯6 | +4,3 dB | 15 | 6,4 (pic localisé) | observé — SOL + VN au même point ; cepstre 1 109 Hz et carte vocalique 1 112 Hz |
| 2 216 Hz | Do♯7 | +6,6 dB | 28 | — | observé (SOL seul) |
| 3 948 Hz | Si7 | +4,1 dB | 38 | 18,3 (pic localisé) | observé — SOL + VN au même point |

Zone **absente de SOL**, retenue par VN et VO au même point : **2 631 Hz** (observé).

Le LPC note à note corrobore nettement : 554, 2 631 et 3 948 Hz au 91e centile de leur propre
spectre, 2 216 Hz au 88e (`_APPARIEMENT-LPC.md`). Le 1 108 Hz est le cas le plus documenté de
l'étude à ne pas franchir le protocole : deux corpus, deux familles de route B, un pic
localisé. Pourtant, aucun des deux tests ne passe le seuil (route A q ≈ 0,25–0,34, route B
q ≈ 0,6).

### Descripteurs globaux

| Descripteur | Valeur |
|---|---|
| Pente spectrale médiane | −13,3 dB/octave (σ 1,4, la plus régulière de l'étude) |
| Harmoniques par note | 47 [10–90] |
| Balance impair − pair | −2,6 dB |
| Enveloppe vraie (méthode 6) | 312 Hz, σ 554 Hz |
| ρ hauteur (SOL · ZSamples · VO · VN) | 0,82 · 0,84 · 0,83 · 0,89 |
| F1 de la carte vocalique au médium (méthode 12) | 209–223 Hz sur quatre corpus (1,1 demi-ton), pente −0,04 |

### Registres

`Data/registres.md` : grave C2–G2 · médium G2–G3 · aigu G3–G4 · suraigu G4 et au-dessus. Les
formants n'ont pas été mesurés par registre.

<!-- DEBUT-TRAVAUX-27-10 -->
### Lignes de preuve complémentaires (générées depuis les travaux des 27–28/10/2026)

#### Corroboration par le LPC, note par note

Rang du formant dans son propre spectre : 50 % signifie que les deux méthodes ne s'accordent pas mieux là qu'ailleurs. Voir `../_APPARIEMENT-LPC.md`.

| Formant | Statut | Rang |
|---|---|---|
| 554 Hz | observé | 91,2 % |
| 1108 Hz | observé | 67,6 % |
| 2216 Hz | observé | 88,2 % |
| 2631 Hz | observé | 91,2 % |
| 3948 Hz | observé | 91,2 % |

#### Effet de la nuance sur la localisation

Part de pics **non localisables** — l'enveloppe n'y redescend pas de 3 dB des deux côtés, donc le formant n'a pas de largeur mesurable. Voir `../_LARGEUR-PAR-REGISTRE.md`.

| | doux | moyen | fort |
|---|---|---|---|
| **tous registres** | 8 % | 7 % | 10 % |
| grave | 6 % | 4 % | 11 % |
| médium | 7 % | 7 % | 12 % |
| aigu | 11 % | 8 % | 8 % |
| suraigu | 0 % | 0 % | — |

**Effet doux → fort : -2 points.** Effet négligeable.

#### La carte vocalique corrobore-t-elle les formants ?

**Non.** F1 0,0 % contre 1,7 % au témoin · F2 10,0 % contre 9,5 % au témoin — soit le hasard, ou moins. Les deux méthodes ne mesurent pas la même région du spectre : F1 se situe en médiane à 15,5 demi-tons du formant retenu le plus proche, parce que la méthode 8 ne mesure rien sous 3,2 à 5,7 fois f0_min.

Témoin : les propres formants de l'instrument transposés de ±2 à ±6 demi-tons, ce qui conserve leur nombre et leur espacement. Voir `../_COINCIDENCES-F2.md`.

#### Dans la table des mélanges

21 paires calculées. **Indice acoustique de fusion moyen (méthode 12) : 23 %.** Indices calculés, sans validation par l'écoute. Voir `../_MELANGES.md`.

| Couleur nouvelle avec | | Se fond avec | |
|---|---|---|---|
| Trombone basse | 52 % | Tuba basse | 52 % |
| Basson | 42 % | Tuba contrebasse | 51 % |
| Hautbois | 41 % | Flûte basse | 49 % |

<!-- FIN-TRAVAUX-27-10 -->

## Interprétation acoustique

**Classe C** : ρ élevé dans les quatre corpus, pente remarquablement régulière, plusieurs
régions de renforcement. Les zones de la méthode 8 sont nombreuses mais chacune repose sur un
ou deux corpus. Avec une détection d'une position sur trois à 6 dB, ce manque de réplication
est **compatible** avec des résonances réelles que d'autres corpus manquent. Le protocole ne
permet pas de l'affirmer.

L'observation la plus solide vient de la **méthode 12**. Au médium (Sol2–Sol3), son premier
maximum reste entre 209 et 223 Hz dans quatre corpus pendant que la note parcourt presque une
octave (pente −0,04). C'est **compatible** avec un mode de caisse B1 (180–250 Hz dans la
littérature). Mais 220 Hz est aussi la corde de La à vide, et la mesure ne sépare pas le mode
de caisse d'une résonance sympathique. La méthode 8 ne voit pas cette zone : elle est sous son
domaine et trop large pour le redressement local. Cette observation n'a pas été soumise à un
test contre le hasard du même type que les formants (`_RESONANCE-DE-CAISSE.md`).

Piste des données de mai 2026 : le cepstre donnait 1 991 Hz (σ 915) pour le soliste et 355 Hz
(σ 16) pour l'ensemble de violoncelles. Que les pupitres révèlent mieux la caisse reste une
hypothèse à tester.

## Hypothèse d'orchestration

- **Violoncelle et basson à 554 Hz.** Le 554 Hz du violoncelle (observé) tombe au même point
  que celui du basson (observé). Le 23/10, cela avait été écrit comme « un résultat et non une
  hypothèse ». Les deux membres sont indistinguables du hasard : c'est une **hypothèse**,
  intéressante parce que la parenté basson–violoncelle est connue des orchestrateurs, et à
  tester à l'écoute.
- **Violoncelle et basson à 1 108 Hz.** Même point de grille, basson répliqué, violoncelle
  observé. C'est une hypothèse, la plus étayée côté violoncelle.
- La région de 2 216 Hz rapproche le violoncelle du cor, du cor anglais et de la flûte, tous
  observés. C'est une hypothèse, pas une convergence.

## Journal

- **2026-10-23** — Zones à 1 108, 2 216 et 3 948 Hz ; 554 Hz passe en `retenu-cr` avec le
  critère assoupli. L'incohérence soliste/ensemble de mai 2026 est reclassée en hypothèse.
- **2026-10-27** — Résonance vers 215–220 Hz vue au médium par la méthode 12 sur quatre
  corpus (tâche C1), avec une réserve sur la corde à vide.
- **2026-12-02** — Fiche réécrite selon `PROTOCOLE.md` v1.2 : toutes les zones observées ; la
  coïncidence avec le basson à 554 Hz redevient une hypothèse. Version antérieure : commit
  `14d82d7`.
