"""Compare the outputs of two runs (before / after a code change):  python compare_outputs.py <before folder> <after folder>

Every output file of the run (1_MRP .. 7_Summary (8_Review until 29-Nov-2026), the names in OUT_NAME, '<n>_<name>_<date>.<ext>') found in the BEFORE folder is
compared with the file of the same name in the AFTER folder:
  .xlsx  - 1) sheet names and order, 2) per sheet: row count (last used row), number of filled cells and formulas,
           3) key totals = the sum of every numeric column (cached values; labelled 'col <letter> <header>'),
           4) every cell: the value as written (formula text for a formula cell) AND the cached value Excel shows.
           Formatting is not compared.
  .html / .txt - line by line.   .eml - headers, every text part line by line, the attached 4_Status cell by cell.
Run-time stamps are reported apart as 'time stamps only' (not a difference): a time of day (00:17, 00:17:42), a 'took 63 s' /
'step 1 ... 20 s' duration, today's date-time cells with a time of day, the e-mail Date header and MIME boundaries.
Files are matched by number + name, NOT by date (1_MRP_2026-11-29 vs 1_MRP_2026-11-30), so a baseline from another day still pairs.
Exit code 0 = same output, 1 = differences (listed, first 15 per file), 2 = a file is missing.
"""
import sys, os, re, datetime as dt, warnings
warnings.filterwarnings('ignore')      # openpyxl: 'marked as a date but outside the limits' on the planner's own WSA cells (same in both runs)

OUT_RX = re.compile(r'^(?:[1-8]b?_[A-Za-z]+(?:_L1-4)?|wsa_mrp)_\d{4}-\d{2}-\d{2}( \(2\))?\.(xlsx|html|eml|txt)$')
_DATE = re.compile(r'_\d{4}-\d{2}-\d{2}')


def file_key(n): return _DATE.sub('', re.sub(r'^4_Status_', 'wsa_mrp_', n))   # 4_Status renamed wsa_mrp (user 4-Dec-2026): old baseline pairs with the new file
_TIME = re.compile(r'\b\d{1,2}:\d{2}(:\d{2})?\b')
_SECS = re.compile(r'\b\d+(\.\d+)? ?s\b')
_MIME = re.compile(r'={5,}\d+={0,2}|boundary="[^"]*"')
SHOW = 15


def norm_text(s):
    s = _MIME.sub('<mime>', s)
    s = _TIME.sub('<time>', s)
    return _SECS.sub('<secs>', s)


def is_stamp(a, b):
    """Two values that differ only by when the run happened."""
    if isinstance(a, dt.datetime) and isinstance(b, dt.datetime):
        return a.date() == b.date() and (a.time() != dt.time(0) or b.time() != dt.time(0))
    if isinstance(a, str) and isinstance(b, str):
        return norm_text(a) == norm_text(b)
    return False


def same(a, b):
    if a == b: return True
    if isinstance(a, float) and isinstance(b, float):
        return abs(a - b) <= 1e-9 * max(1.0, abs(a), abs(b))
    return False


def cells(path, data_only):
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=data_only)
    out = {}
    for ws in wb.worksheets:
        d = {}
        for r_i, row in enumerate(ws.iter_rows(values_only=True), 1):
            for c_i, v in enumerate(row, 1):
                if v not in (None, ''): d[(r_i, c_i)] = v
        out[ws.title] = d
    names = list(wb.sheetnames); wb.close()
    return names, out


def col(c):
    s = ''
    while c: c, r = divmod(c - 1, 26); s = chr(65 + r) + s
    return s


def header_of(d, c):
    """Header text of column c, from the header row = the row among rows 1-8 with the most text cells (ALERT = row 2, 2_WSA = row 7)."""
    txt = lambda v: isinstance(v, str) and not v.startswith('=')
    hr = max(range(1, 9), key=lambda r: (sum(txt(v) for (rr, _), v in d.items() if rr == r), -r))
    v = d.get((hr, c))
    return ' '.join(v.split())[:40] if txt(v) else ''


def sheet_stats(d):
    """Row count, filled cells and per-column numeric totals of one sheet (cell dict)."""
    rows = max((k[0] for k in d), default=0)
    tot = {}
    for (r, c), v in d.items():
        if isinstance(v, (int, float)) and not isinstance(v, bool): tot[c] = tot.get(c, 0.0) + v
    return rows, len(d), tot


def cmp_structure(a_vals, a_cache, b_vals, b_cache):
    """Row counts, formula counts and key totals per sheet - the summary lines, printed before the cell list."""
    out = []
    for sh in [s for s in a_vals if s in b_vals]:
        ra, na, _ = sheet_stats(a_vals[sh]); rb, nb, _ = sheet_stats(b_vals[sh])
        fa = sum(isinstance(v, str) and v.startswith('=') for v in a_vals[sh].values())
        fb = sum(isinstance(v, str) and v.startswith('=') for v in b_vals[sh].values())
        if ra != rb: out.append(f"'{sh}': rows {ra} -> {rb}")
        if na != nb: out.append(f"'{sh}': filled cells {na} -> {nb}")
        if fa != fb: out.append(f"'{sh}': formulas {fa} -> {fb}")
        _, _, ta = sheet_stats(a_cache.get(sh, {})); _, _, tb = sheet_stats(b_cache.get(sh, {}))
        for c in sorted(set(ta) | set(tb)):
            x, y = ta.get(c), tb.get(c)
            if x is not None and y is not None and abs(x - y) <= 1e-6 * max(1.0, abs(x), abs(y)): continue
            h = header_of(b_vals[sh], c) or header_of(a_vals[sh], c)
            fmt = lambda v: '-' if v is None else f'{v:,.2f}'
            out.append(f"'{sh}': total col {col(c)}{' ' + repr(h) if h else ''}: {fmt(x)} -> {fmt(y)}")
    return out


def cmp_xlsx(a, b):
    """Returns (summary lines, cell differences, time stamps)."""
    diffs, stamps = [], 0
    na, A = cells(a, False); nb, B = cells(b, False)
    _, Ac = cells(a, True); _, Bc = cells(b, True)
    summ = []
    if na != nb:
        gone, new = [s for s in na if s not in nb], [s for s in nb if s not in na]
        summ.append(f'sheets differ: {na} -> {nb}' + (f'  (removed {gone})' if gone else '') + (f'  (added {new})' if new else ''))
    summ += cmp_structure(A, Ac, B, Bc)
    for X, Y, label in ((A, B, 'value'), (Ac, Bc, 'cached')):
        for sh in [s for s in na if s in Y]:
            x, y = X[sh], Y[sh]
            for k in sorted(set(x) | set(y)):
                va, vb = x.get(k), y.get(k)
                if same(va, vb): continue
                if is_stamp(va, vb): stamps += 1; continue
                diffs.append(f"[{label}] '{sh}'!{col(k[1])}{k[0]}: {va!r} -> {vb!r}")
    return summ, diffs, stamps


def cmp_text(a, b):
    la = open(a, encoding='utf-8', errors='replace').read().splitlines()
    lb = open(b, encoding='utf-8', errors='replace').read().splitlines()
    la = [l for l in la if not l.startswith('Date: ')]; lb = [l for l in lb if not l.startswith('Date: ')]
    diffs, stamps = [], 0
    for i in range(max(len(la), len(lb))):
        x = la[i] if i < len(la) else '<no line>'; y = lb[i] if i < len(lb) else '<no line>'
        if x == y: continue
        if norm_text(x) == norm_text(y): stamps += 1; continue
        diffs.append(f'line {i + 1}: {x[:160]!r} -> {y[:160]!r}')
    return diffs, stamps


def cmp_eml(a, b):
    """E-mail: headers (not Date / boundaries), every text part line by line, an attached .xlsx cell by cell (its zip bytes carry
       the save time, so the raw base64 always differs)."""
    import email, tempfile
    from email import policy
    ma, mb = (email.message_from_binary_file(open(p, 'rb'), policy=policy.default) for p in (a, b))
    diffs, stamps = [], 0
    for h in sorted(set(ma.keys()) | set(mb.keys()) - {'Date', 'Content-Type', 'MIME-Version'}):
        if h in ('Date', 'Content-Type', 'MIME-Version'): continue
        if str(ma.get(h)) != str(mb.get(h)): diffs.append(f'header {h}: {ma.get(h)!r} -> {mb.get(h)!r}')
    pa, pb = list(ma.walk()), list(mb.walk())
    if len(pa) != len(pb): diffs.append(f'{len(pa)} parts -> {len(pb)} parts'); return diffs, stamps
    with tempfile.TemporaryDirectory() as td:
        for i, (x, y) in enumerate(zip(pa, pb)):
            if x.is_multipart(): continue
            fx, fy = x.get_filename(), y.get_filename()
            if fx != fy: diffs.append(f'part {i}: attachment {fx!r} -> {fy!r}'); continue
            if fx and fx.lower().endswith('.xlsx'):
                tx, ty = os.path.join(td, f'a{i}.xlsx'), os.path.join(td, f'b{i}.xlsx')
                open(tx, 'wb').write(x.get_content()); open(ty, 'wb').write(y.get_content())
                sm, d, s = cmp_xlsx(tx, ty); diffs += [f'attachment {fx}: {e}' for e in sm + d]; stamps += s
            elif x.get_content_maintype() == 'text':
                la, lb = x.get_content().splitlines(), y.get_content().splitlines()
                for j in range(max(len(la), len(lb))):
                    u = la[j] if j < len(la) else '<no line>'; v = lb[j] if j < len(lb) else '<no line>'
                    if u == v: continue
                    if norm_text(u) == norm_text(v): stamps += 1; continue
                    diffs.append(f'part {i} line {j + 1}: {u[:160]!r} -> {v[:160]!r}')
            elif x.get_content() != y.get_content(): diffs.append(f'part {i}: {fx or x.get_content_type()} differs')
    return diffs, stamps


def main(before, after):
    A = {file_key(n): n for n in sorted(os.listdir(before)) if OUT_RX.match(n)}
    B = {file_key(n): n for n in sorted(os.listdir(after)) if OUT_RX.match(n)}
    if not A: print(f'No output files in {before}'); return 2
    rc = 0
    print(f'BEFORE {before}\nAFTER  {after}\n')
    for k, n in A.items():
        if k not in B: print(f'MISSING  {n} (not in the after folder)'); rc = 2; continue
        pa, pb = os.path.join(before, n), os.path.join(after, B[k])
        label = n if n == B[k] else f'{n} vs {B[k]}'
        if n.endswith('.xlsx'): sm, d, s = cmp_xlsx(pa, pb)
        else: (d, s), sm = (cmp_eml if n.endswith('.eml') else cmp_text)(pa, pb), []
        st = f' ({s} time stamps only)' if s else ''
        if d or sm:
            rc = max(rc, 1); print(f'DIFF     {label}: {len(d)} cell / line difference(s){st}')
            for x in sm[:SHOW * 2]: print('         * ' + x)
            if len(sm) > SHOW * 2: print(f'         * ... {len(sm) - SHOW * 2} more summary lines')
            for x in d[:SHOW]: print('           ' + x)
            if len(d) > SHOW: print(f'           ... {len(d) - SHOW} more')
        else: print(f'SAME     {label}{st}')
    for k in B:
        if k not in A: print(f'NEW      {B[k]} (only in the after folder)'); rc = max(rc, 1)
    print('\nRESULT: ' + ('PASS - same output' if rc == 0 else 'FAIL - see above'))
    return rc


if __name__ == '__main__':
    if len(sys.argv) != 3: print(__doc__); sys.exit(2)
    sys.exit(main(sys.argv[1], sys.argv[2]))
