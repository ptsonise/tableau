"""Compare the outputs of two runs (before / after a code change):  python compare_outputs.py <before folder> <after folder>

Every output file of the run (1_MRP .. 8_Review, the names in OUT_NAME, '<n>_<name>_<date>.<ext>') found in the BEFORE folder is
compared with the file of the same name in the AFTER folder:
  .xlsx  - sheet names and order, then every cell of every sheet: the value as written (formula text for a formula cell) AND the
           cached value Excel shows. Formatting is not compared.
  .html / .txt - line by line.   .eml - headers, every text part line by line, the attached 4_Status cell by cell.
Run-time stamps are reported apart as 'time stamps only' (not a difference): a time of day (00:17, 00:17:42), a 'took 63 s' /
'step 1 ... 20 s' duration, today's date-time cells with a time of day, the e-mail Date header and MIME boundaries.
Exit code 0 = same output, 1 = differences (listed, first 15 per file), 2 = a file is missing.
"""
import sys, os, re, datetime as dt, warnings
warnings.filterwarnings('ignore')      # openpyxl: 'marked as a date but outside the limits' on the planner's own WSA cells (same in both runs)

OUT_RX = re.compile(r'^[1-8]_[A-Za-z]+_\d{4}-\d{2}-\d{2}( \(2\))?\.(xlsx|html|eml|txt)$')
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


def cmp_xlsx(a, b):
    diffs, stamps = [], 0
    for mode, label in ((False, 'value'), (True, 'cached')):
        na, A = cells(a, mode); nb, B = cells(b, mode)
        if na != nb:
            diffs.append(f'sheets differ: {na} -> {nb}')
        for sh in [s for s in na if s in B]:
            x, y = A[sh], B[sh]
            for k in sorted(set(x) | set(y)):
                va, vb = x.get(k), y.get(k)
                if same(va, vb): continue
                if is_stamp(va, vb): stamps += 1; continue
                diffs.append(f"[{label}] '{sh}'!{col(k[1])}{k[0]}: {va!r} -> {vb!r}")
    return diffs, stamps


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
                d, s = cmp_xlsx(tx, ty); diffs += [f'attachment {fx}: {e}' for e in d]; stamps += s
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
    files = sorted(n for n in os.listdir(before) if OUT_RX.match(n))
    extra = sorted(n for n in os.listdir(after) if OUT_RX.match(n) and n not in files)
    if not files: print(f'No output files in {before}'); return 2
    rc = 0
    print(f'BEFORE {before}\nAFTER  {after}\n')
    for n in files:
        pa, pb = os.path.join(before, n), os.path.join(after, n)
        if not os.path.exists(pb): print(f'MISSING  {n} (not in the after folder)'); rc = 2; continue
        d, s = (cmp_xlsx if n.endswith('.xlsx') else cmp_eml if n.endswith('.eml') else cmp_text)(pa, pb)
        st = f' ({s} time stamps only)' if s else ''
        if d:
            rc = max(rc, 1); print(f'DIFF     {n}: {len(d)} difference(s){st}')
            for x in d[:SHOW]: print('           ' + x)
            if len(d) > SHOW: print(f'           ... {len(d) - SHOW} more')
        else: print(f'SAME     {n}{st}')
    for n in extra: print(f'NEW      {n} (only in the after folder)'); rc = max(rc, 1)
    print('\nRESULT: ' + ('PASS - same output' if rc == 0 else 'FAIL - see above'))
    return rc


if __name__ == '__main__':
    if len(sys.argv) != 3: print(__doc__); sys.exit(2)
    sys.exit(main(sys.argv[1], sys.argv[2]))
