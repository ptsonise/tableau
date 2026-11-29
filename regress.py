"""Regression harness for update_inbound.py (the script itself is never changed).

  python regress.py baseline <inputs folder>   copy the input .xlsx files to output/regress/inputs, run update_inbound.py on them,
                                               save every output in output/regress/baseline (+ manifest.json: date, git commit, inputs)
  python regress.py check                      run the CURRENT code on the same saved inputs -> output/regress/latest,
                                               then compare_outputs.py baseline vs latest (exit 0 = same, 1 = differences, 2 = missing)
  python regress.py compare                    compare again without re-running

Everything lives in output/ (git-ignored: company data never goes into the repo).
The run date drives the numbers (today's row, cover days, file names). A check on a later day than the baseline WILL show date
differences - the harness warns; make a fresh baseline from the old code (git stash / checkout) on the day you test.
"""
import sys, os, re, json, shutil, subprocess, hashlib, datetime as dt, time

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, 'output', 'regress')
INPUTS, BASE, LATEST = (os.path.join(ROOT, n) for n in ('inputs', 'baseline', 'latest'))
WORK = os.path.join(ROOT, 'work')
MANIFEST = os.path.join(BASE, 'manifest.json')
OUT_RX = re.compile(r'^[1-8]_[A-Za-z]+_\d{4}-\d{2}-\d{2}( \(2\))?\.(xlsx|html|eml|txt)$')
UPLOAD_PREFIX = re.compile(r'^[0-9a-f]{8}-')          # claude.ai upload names: 'eec69628-MIS_RM_Dashboard_-_WSA.xlsx'
CANON = {'wsa - raw material planning per day': 'WSA - Raw Material planning per day.xlsx',
         'mis rm dashboard - wsa': 'MIS RM Dashboard - WSA.xlsx'}


def canon_name(n):
    n = UPLOAD_PREFIX.sub('', n)
    key = os.path.splitext(n)[0].replace('_', ' ').lower()
    return CANON.get(key, n)


def sha(p):
    h = hashlib.sha256()
    with open(p, 'rb') as f:
        for b in iter(lambda: f.read(1 << 20), b''): h.update(b)
    return h.hexdigest()[:16]


def git_rev():
    try:
        r = subprocess.run(['git', 'rev-parse', '--short', 'HEAD'], cwd=HERE, capture_output=True, text=True)
        d = subprocess.run(['git', 'status', '--porcelain', '--', 'src', 'update_inbound.py'], cwd=HERE, capture_output=True, text=True)
        return r.stdout.strip() + (' +uncommitted src changes' if d.stdout.strip() else '')
    except Exception:
        return '?'


def find_wsa(folder):
    for n in os.listdir(folder):
        if n.lower().startswith('wsa') and n.lower().endswith('.xlsx'): return os.path.join(folder, n)
    sys.exit(f'No WSA - Raw Material planning per day.xlsx in {folder}')


def run(dest):
    """Copy the saved inputs to a clean work folder (mtimes kept: MB52 file date = BASE DATE), run, move the outputs to dest."""
    for d in (WORK, dest):
        shutil.rmtree(d, ignore_errors=True); os.makedirs(d)
    for n in os.listdir(INPUTS): shutil.copy2(os.path.join(INPUTS, n), os.path.join(WORK, n))
    wsa = find_wsa(WORK)
    t0 = time.time()
    log_p = os.path.join(dest, 'run_log.txt')
    with open(log_p, 'w', encoding='utf-8') as log:
        rc = subprocess.run([sys.executable, os.path.join(HERE, 'update_inbound.py'), wsa], cwd=WORK,
                            stdout=log, stderr=subprocess.STDOUT).returncode
    secs = time.time() - t0
    outs = sorted(n for n in os.listdir(WORK) if OUT_RX.match(n))
    for n in outs: shutil.move(os.path.join(WORK, n), os.path.join(dest, n))
    shutil.rmtree(WORK, ignore_errors=True)
    print(f'update_inbound.py exit {rc} in {secs:.0f} s, {len(outs)} output files -> {dest}  (log: {log_p})')
    if rc != 0:
        print('\n'.join(open(log_p, encoding='utf-8', errors='replace').read().splitlines()[-25:]))
    return rc, outs, secs


def baseline(src):
    shutil.rmtree(INPUTS, ignore_errors=True); os.makedirs(INPUTS)
    files = [n for n in os.listdir(src) if n.lower().endswith('.xlsx') and not n.startswith('~$') and not OUT_RX.match(n)]
    if not files: sys.exit(f'No input .xlsx files in {src}')
    for n in files: shutil.copy2(os.path.join(src, n), os.path.join(INPUTS, canon_name(n)))
    print('Inputs saved: ' + ', '.join(sorted(os.listdir(INPUTS))))
    rc, outs, secs = run(BASE)
    if rc != 0: sys.exit(f'Baseline run failed (exit {rc}) - no baseline saved.')
    json.dump({'run_date': f'{dt.date.today():%Y-%m-%d}', 'git': git_rev(), 'seconds': round(secs),
               'inputs': {n: sha(os.path.join(INPUTS, n)) for n in sorted(os.listdir(INPUTS))}, 'outputs': outs},
              open(MANIFEST, 'w'), indent=1)
    print(f'Baseline saved (code {git_rev()}).')


def compare():
    import compare_outputs
    m = json.load(open(MANIFEST)) if os.path.exists(MANIFEST) else {}
    today = f'{dt.date.today():%Y-%m-%d}'
    if m.get('run_date') and m['run_date'] != today:
        print(f"WARNING: baseline run on {m['run_date']}, this run on {today} - date-driven cells will differ. "
              'Make a fresh baseline from the old code today for a clean before/after.\n')
    print(f"Baseline code: {m.get('git', '?')}   Current code: {git_rev()}")
    return compare_outputs.main(BASE, LATEST)


def check():
    if not os.path.exists(MANIFEST): sys.exit('No baseline yet: python regress.py baseline <inputs folder>')
    m = json.load(open(MANIFEST))
    now = {n: sha(os.path.join(INPUTS, n)) for n in sorted(os.listdir(INPUTS))}
    if now != m['inputs']: sys.exit('Saved inputs changed since the baseline - make a new baseline.')
    rc, _, _ = run(LATEST)
    if rc != 0: print(f'Current code run FAILED (exit {rc}).'); return 2
    return compare()


if __name__ == '__main__':
    a = sys.argv[1:]
    if a[:1] == ['baseline'] and len(a) == 2: baseline(a[1])
    elif a == ['check']: sys.exit(check())
    elif a == ['compare']: sys.exit(compare())
    else: print(__doc__); sys.exit(2)
