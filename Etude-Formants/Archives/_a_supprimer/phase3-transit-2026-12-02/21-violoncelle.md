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
