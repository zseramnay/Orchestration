#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
reproduire.py — phase 0 : régénérer les résultats publiés et vérifier qu'ils sont identiques.

Le script ne modifie RIEN dans le dépôt. Il recopie dans un espace de travail
temporaire les scripts (`Scripts/v7-formants-2026/`) et les données dérivées
(`Instruments/`, `Mesures/`, `Largeurs/`), relance la chaîne et compare au dépôt.

Trois niveaux, du plus en aval au plus en amont :

  1. STATUT   fiches + Mesures/*.json + Largeurs/Comparaison/*.csv
              → statut_formants.py → exporter_csv.py → formants-v7.csv, instruments-v7.csv
              Comparé à Resultats-v7/ et aux fiches du dépôt.

  2. CORPUS   Mesures/{ZSamples,Xsamples,VO,VN}/*.spectres.txt
              → formants_lib.mesurer() (via regenerer.py) → *.json
              Comparé aux formants retenus des JSON du dépôt.

  2b. VARIANTES  Mesures/Variantes/*/*.spectres.txt (sourdines, pupitres, PROTOCOLE § 9)
              → mesurer() → retenus comparés aux JSON ; puis variantes_validation.py →
              variantes_fiches.py, comparés à Validation/variantes.json (statuts),
              Instruments/Variantes/*.md et Resultats-v7/formants-variantes.csv.

  3. SOL      WAV originaux de FullSOL2020 et Yan_Adds-Divers   (option --sol)
              → formants_lib.ecrire_spectres() → mesurer()
              Comparé aux formants de l'en-tête YAML de chaque fiche.
              Nécessaire parce que les spectres SOL n'existaient que dans
              ~/work/out, perdu. Les WAV des corpus externes, eux, ne sont pas
              relus : leurs spectres sont dans le dépôt, et l'étape WAV → spectre
              a été vérifiée identique au bit près (Xsamples, basson, 132 spectres,
              descripteur dans descripteurs/).

Usage
    python3 reproduire.py                          # niveaux 1 et 2
    python3 reproduire.py --sol "/chemin/OrchideaSOL_and_friends"   # + niveau 3
    python3 reproduire.py --corriger-mib           # niveau 1 avec la correction
                                                   # Mib ≠ Sib (voir PHASE-0.md)
    python3 reproduire.py --garder                 # conserver l'espace de travail

Sortie : un rapport Markdown dans Reproduction/rapports/, et le code de retour
0 si tout est identique, 1 sinon.
"""
import argparse, csv, datetime, glob, json, os, re, shutil, subprocess, sys, tempfile

ICI = os.path.dirname(os.path.abspath(__file__))
ETUDE = os.path.dirname(ICI)
RACINE = os.path.dirname(ETUDE)
SCRIPTS = os.path.join(RACINE, 'Scripts', 'v7-formants-2026')
CORPUS_EXT = ('ZSamples', 'Xsamples', 'VO', 'VN')


# ───────────────────────────── espace de travail ─────────────────────────────
def preparer(ws, corriger_mib=False):
    """Reproduit l'arborescence attendue par les scripts (ils calculent ETUDE
    depuis leur propre emplacement) : ws/Scripts/v7-formants-2026, ws/Etude-Formants."""
    shutil.copytree(SCRIPTS, os.path.join(ws, 'Scripts', 'v7-formants-2026'),
                    ignore=shutil.ignore_patterns('__pycache__'))
    for d in ('Instruments', 'Mesures', 'Largeurs', 'Validation'):   # Validation : statuts § 5
        shutil.copytree(os.path.join(ETUDE, d), os.path.join(ws, 'Etude-Formants', d),
                        ignore=shutil.ignore_patterns('.DS_Store'))
    if os.path.isdir(os.path.join(RACINE, 'Data')):
        os.makedirs(os.path.join(ws, 'Data'), exist_ok=True)
        r = os.path.join(RACINE, 'Data', 'registres.md')
        if os.path.exists(r):
            shutil.copy(r, os.path.join(ws, 'Data'))
    if corriger_mib:
        patch_mib(ws)


def patch_mib(ws):
    """Correction Mib ≠ Sib — APPLIQUÉE au dépôt le 02/12/2026 ; l'option est
    conservée pour l'historique et échoue désormais (motif introuvable)."""
    ancien = "    s = re.sub(r'\\b(en)\\s+(sib|mib|fa|ut)\\b', '', s)\n"
    nouveau = ("    s = re.sub(r'\\ben\\s+mib\\b', 'mib', s)   # Mib ≠ Sib\n"
               "    s = re.sub(r'\\b(en)\\s+(sib|fa|ut)\\b', '', s)\n")
    for f in ('statut_formants.py', 'exporter_csv.py'):
        p = os.path.join(ws, 'Scripts', 'v7-formants-2026', f)
        t = open(p, encoding='utf-8').read()
        if ancien not in t:
            sys.exit(f'patch Mib : motif introuvable dans {f} (déjà corrigé ?)')
        open(p, 'w', encoding='utf-8').write(t.replace(ancien, nouveau))
    fiche = glob.glob(os.path.join(ws, 'Etude-Formants', 'Instruments', '*', '09-clarinette-mib.md'))
    for p in fiche:
        t = open(p, encoding='utf-8').read()
        open(p, 'w', encoding='utf-8').write(
            re.sub(r'^provenance: IRCAM$', 'provenance: VSL', t, flags=re.M))


def lancer(ws, script, *args):
    d = os.path.join(ws, 'Scripts', 'v7-formants-2026')
    r = subprocess.run([sys.executable, script, *args], cwd=d,
                       capture_output=True, text=True)
    if r.returncode:
        raise RuntimeError(f'{script} a échoué :\n{r.stderr[-2000:]}')
    return r.stdout


# ───────────────────────────── comparaisons ─────────────────────────────
def diff_csv(a, b):
    """Lignes présentes d'un côté seulement (ordre ignoré)."""
    la = sorted(open(a, encoding='utf-8').read().splitlines())
    lb = sorted(open(b, encoding='utf-8').read().splitlines())
    sa, sb = set(la), set(lb)
    return [l for l in la if l not in sb], [l for l in lb if l not in sa]


def retenus_json(p):
    try:
        j = json.load(open(p, encoding='utf-8'))
    except Exception:
        return None
    return sorted(int(round(float(x['hz']))) for x in j.get('formants', [])
                  if str(x.get('verdict', '')).startswith('retenu'))


def classe(v):
    """retenu / fragile / rejete. Le suffixe -cr est ignoré : formants_lib ne
    produit plus que des verdicts -cr, le libellé strict (« retenu » seul)
    venait de ~/work/analyse.py, perdu. La distinction est donc historique."""
    v = str(v).replace('-cr', '').replace('é', 'e')
    return 'rejete' if v.startswith('rejet') else v


def formants_fiche(t):
    """{hz: (classe, residu_db, notes)} de l'en-tête YAML, rejetés exclus."""
    y = re.match(r'^---\n(.*?)\n---\n', t, re.S).group(1)   # pas split('---') :
    out = {}                                                 # « # --- … --- » dans le YAML
    for ln in y.split('\n'):
        h = re.search(r'\{\s*hz:\s*(\d+)', ln)
        v = re.search(r'verdict:\s*([\w-]+)', ln)
        r = re.search(r'residu_db:\s*([\d.]+)', ln)
        n = re.search(r'notes:\s*(\d+)', ln)
        if h and v and classe(v.group(1)) != 'rejete':
            out[int(h.group(1))] = (classe(v.group(1)), float(r.group(1)) if r else None,
                                    int(n.group(1)) if n else None)
    return out


# ───────────────────────────── niveaux ─────────────────────────────
def niveau_corpus(ws, R):
    R.append('## Niveau 2 — corpus externes : spectres → méthode 8\n')
    avant = {}
    for c in CORPUS_EXT:
        for p in glob.glob(os.path.join(ETUDE, 'Mesures', c, '*.spectres.txt')):
            n = os.path.basename(p)[:-len('.spectres.txt')]
            avant[(c, n)] = retenus_json(os.path.join(ETUDE, 'Mesures', c, n + '.json'))
    lancer(ws, 'regenerer.py', '--corpus', ','.join(CORPUS_EXT),
           '--bilan', os.path.join(ws, 'bilan-regeneration.json'))
    ecarts = []
    for (c, n), a in sorted(avant.items()):
        b = retenus_json(os.path.join(ws, 'Etude-Formants', 'Mesures', c, n + '.json'))
        if a != b:
            ecarts.append((c, n, a, b))
    R.append(f'{len(avant)} configurations remesurées, **{len(ecarts)} écart(s)**.\n')
    for c, n, a, b in ecarts:
        tol = a and b and len(a) == len(b) and all(abs(x - y) <= 2 for x, y in zip(a, b))
        R.append(f'- {c} / {n} : {a} → {b}' + (' *(arrondi ≤ 2 Hz)*' if tol else ' **⚠**'))
    R.append('')
    return all(a and b and len(a) == len(b) and all(abs(x - y) <= 2 for x, y in zip(a, b))
               for _, _, a, b in ecarts)


def niveau_statut(ws, R, corriger_mib):
    R.append('## Niveau 1 — statut : fiches + mesures → formants-v7.csv\n')
    if corriger_mib:
        R.append('> Exécuté **avec la correction Mib ≠ Sib** (copie seulement).\n')
    lancer(ws, 'statut_formants.py', '--racine', os.path.join(ws, 'Etude-Formants'),
           '--tout', '--ecrire')
    sortie = os.path.join(ws, 'sortie')
    log = lancer(ws, 'exporter_csv.py', '--racine', os.path.join(ws, 'Etude-Formants'),
                 '--sortie', sortie)
    R.append('```\n' + log.strip() + '\n```\n')
    ok = True
    for f in ('formants-v7.csv', 'instruments-v7.csv'):
        seul_a, seul_b = diff_csv(os.path.join(ETUDE, 'Resultats-v7', f), os.path.join(sortie, f))
        R.append(f'**{f}** : ' + ('identique.' if not (seul_a or seul_b)
                                  else f'{len(seul_a)} ligne(s) différente(s).'))
        for l in seul_a:
            R.append(f'    - dépôt    : {l[:200]}')
        for l in seul_b:
            R.append(f'    + régénéré : {l[:200]}')
        ok &= not (seul_a or seul_b)
    R.append('')
    fiches = []
    for p in sorted(glob.glob(os.path.join(ETUDE, 'Instruments', '*', '[0-9][0-9]-*.md'))):
        q = os.path.join(ws, 'Etude-Formants', os.path.relpath(p, ETUDE))
        if open(p, encoding='utf-8').read() != open(q, encoding='utf-8').read():
            fiches.append(os.path.relpath(p, ETUDE))
    R.append('Fiches réécrites différemment par `statut_formants.py` : '
             + (', '.join(f'`{f}`' for f in fiches) if fiches else 'aucune') + '\n')
    return ok and not fiches


def niveau_variantes(ws, R):
    R.append('## Niveau 2b — sourdines et pupitres (§ 9) : spectres → mesure → statuts → fiches\n')
    sys.path.insert(0, os.path.join(ws, 'Scripts', 'v7-formants-2026'))
    import formants_lib as FL
    ok = True
    n = 0
    ecarts = []
    for p in sorted(glob.glob(os.path.join(ETUDE, 'Mesures', 'Variantes', '*', '*.spectres.txt'))):
        pj = p[:-len('.spectres.txt')] + '.json'
        j = json.load(open(pj, encoding='utf-8'))
        r = float(j.get('accord_rapport') or 1.0) if j.get('accord_corrige') else 1.0
        res = FL.mesurer(p)
        regen = sorted(int(round(float(x['hz']) * r)) for x in res.get('formants', [])
                       if str(x.get('verdict', '')).startswith('retenu'))
        n += 1
        if regen != retenus_json(pj):
            ecarts.append(f'{os.path.relpath(p, ETUDE)} : {retenus_json(pj)} → {regen}')
    ok &= not ecarts
    R.append(f'{n} configurations remesurées depuis leurs spectres : '
             + ('identiques.' if not ecarts else f'**{len(ecarts)} écart(s)**') + '\n')
    R += [f'- {e}' for e in ecarts]
    os.makedirs(os.path.join(ws, 'Etude-Formants', 'Resultats-v7'), exist_ok=True)
    r = subprocess.run([sys.executable, 'variantes_validation.py'],
                       cwd=os.path.join(ws, 'Etude-Formants', 'Validation'),
                       capture_output=True, text=True)
    if r.returncode:
        R.append(f'variantes_validation.py a échoué :\n```\n{r.stderr[-1500:]}\n```\n')
        return False
    lancer(ws, 'variantes_fiches.py')
    def statuts(p):
        d = json.load(open(p, encoding='utf-8'))['variantes']
        return {(k, l['hz']): (l['statut'], round(l['q_d6'] or 1, 4), round(l['q_d12'] or 1, 4))
                for k, v in d.items() for l in v['formants']} | \
               {(k, 'hors', h['hz']): h['statut'] for k, v in d.items() for h in v['hors_sol']}
    a = statuts(os.path.join(ETUDE, 'Validation', 'variantes.json'))
    b = statuts(os.path.join(ws, 'Etude-Formants', 'Validation', 'variantes.json'))
    same_v = a == b
    ga, gb = diff_csv(os.path.join(ETUDE, 'Resultats-v7', 'formants-variantes.csv'),
                      os.path.join(ws, 'Etude-Formants', 'Resultats-v7', 'formants-variantes.csv'))
    sans_date = lambda f: re.sub(r'\d{4}-\d{2}-\d{2}', 'DATE', open(f, encoding='utf-8').read())
    fiches = [os.path.basename(f) for f in glob.glob(os.path.join(ETUDE, 'Instruments', 'Variantes', '*.md'))
              if sans_date(f) != sans_date(os.path.join(
                  ws, 'Etude-Formants', 'Instruments', 'Variantes', os.path.basename(f)))]
    R.append(f'Statuts (`Validation/variantes.json`) : {"identiques" if same_v else "**différents**"} '
             f'({len(a)} formants et zones). `formants-variantes.csv` : '
             f'{"identique" if not (ga or gb) else f"**{len(ga)}/{len(gb)} lignes différentes**"}. '
             f'Fiches `Variantes/` différentes : {", ".join(fiches) or "aucune"}.\n')
    return ok and same_v and not (ga or gb) and not fiches


def niveau_sol(ws, R, racine_sol):
    R.append('## Niveau 3 — SOL : WAV → spectres → méthode 8, contre les fiches\n')
    sys.path.insert(0, os.path.join(ws, 'Scripts', 'v7-formants-2026'))
    import formants_lib as FL
    d = os.path.join(ws, 'SOL-spectres')
    os.makedirs(d, exist_ok=True)
    ok = True
    R.append('| Fiche | n fiche | n WAV | Fiche (hz verdict) | Régénéré | |')
    R.append('|---|---|---|---|---|---|')
    for p in sorted(glob.glob(os.path.join(ETUDE, 'Instruments', '*', '[0-9][0-9]-*.md'))):
        t = open(p, encoding='utf-8').read()
        src = re.search(r'^source_echantillons:\s*(.+)$', t, re.M).group(1).strip()
        n_f = re.search(r'^n_echantillons:\s*(\d+)', t, re.M)
        dossier, tech = os.path.split(src)
        b = os.path.basename(p)[:-3]
        sp = os.path.join(d, b + '.spectres.txt')
        n_ok, n_ko, n_tot = FL.ecrire_spectres(racine_sol, dossier, [tech], sp)
        res = FL.mesurer(sp) if n_ok >= 5 else dict(erreur='aucun WAV', formants=[])
        regen = {int(round(float(x['hz']))): (classe(x['verdict']), x.get('residu'),
                                              x.get('n_notes'))
                 for x in res.get('formants', [])
                 if classe(x.get('verdict', '')) not in ('rejete', 'non mesurable')}
        fic = formants_fiche(t)
        same = (set(fic) == set(regen)
                and all(fic[k][0] == regen[k][0] for k in fic)
                and all(fic[k][1] is None or abs(fic[k][1] - regen[k][1]) <= 0.01 for k in fic)
                and all(fic[k][2] is None or fic[k][2] == regen[k][2] for k in fic)
                and (not n_f or int(n_f.group(1)) == n_ok))
        ok &= same
        fmt = lambda D: ' · '.join(f'{h} {D[h][0]}' for h in sorted(D)) or '—'
        R.append(f'| {b} | {n_f.group(1) if n_f else "?"} | {n_ok} | {fmt(fic)} | '
                 f'{fmt(regen)} | {"✓" if same else "**⚠**"} |')
    R.append('\nComparaison : fréquences, classe (retenu / fragile, suffixe -cr ignoré), '
             'résidu à 0,01 dB, nombre de notes, nombre de WAV.\n')
    R.append(f'Spectres SOL régénérés dans `{d}`.\n')
    return ok


def main():
    a = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    a.add_argument('--sol', help='dossier contenant FullSOL2020/ et Yan_Adds-Divers/')
    a.add_argument('--corriger-mib', action='store_true')
    a.add_argument('--garder', action='store_true')
    o = a.parse_args()

    ws = tempfile.mkdtemp(prefix='reproduction-')
    preparer(ws, o.corriger_mib)
    quand = datetime.datetime.now().strftime('%Y-%m-%d %H:%M')
    commit = subprocess.run(['git', 'rev-parse', '--short', 'HEAD'], cwd=RACINE,
                            capture_output=True, text=True).stdout.strip() or '?'
    R = [f'# Rapport de reproduction — {quand}\n',
         f'Commit du dépôt : `{commit}` · espace de travail : `{ws}`\n']
    ok = niveau_statut(ws, R, o.corriger_mib)
    ok &= niveau_corpus(ws, R)
    ok &= niveau_variantes(ws, R)
    if o.sol:
        ok &= niveau_sol(ws, R, o.sol)
    else:
        R.append('## Niveau 3 — SOL\n\nNon exécuté (option `--sol` absente).\n')
    R.append(f'## Verdict\n\n**{"REPRODUIT" if ok else "ÉCARTS — voir ci-dessus"}**\n')

    dr = os.path.join(ICI, 'rapports')
    os.makedirs(dr, exist_ok=True)
    nom = 'reproduction-' + datetime.datetime.now().strftime('%Y-%m-%d-%H%M') \
          + ('-mib' if o.corriger_mib else '') + '.md'
    open(os.path.join(dr, nom), 'w', encoding='utf-8').write('\n'.join(R))
    print('\n'.join(R))
    print(f'\n→ {os.path.join(dr, nom)}')
    if not o.garder:
        shutil.rmtree(ws, ignore_errors=True)
    sys.exit(0 if ok else 1)


if __name__ == '__main__':
    main()
