# ---------- INPUT CHECK (user 29-Nov-2026): validate_inputs() runs FIRST in the main run (src/15), before anything is calculated.
#            Files / sheets / columns by header name / key values / dates / duplicate keys / file age -> ONE report on the console.
#            ERROR = the numbers would be wrong -> the run stops (stop_run); WARNING = the run goes on (listed again in 7_Summary).
#            python update_inbound.py --check-only   = only this check (no output file written; exit 1 when there is an ERROR).
#            New check = one line in INPUT_SPEC. Detail: docs/RULES_DETAIL.md 'Input check'.
INPUT_MAX_AGE_ROW='input file max age (days)'      # optional Settings row (PPC workbook, else MRP.xlsx) (column A = this text, column B = days)

# One line per sheet. file: WSA / PPC / MIS / MRP / MB52 (the files found above). use: 'calc' = in the numbers (problem = ERROR),
# 'info' = information only (problem = WARNING). need: the sheet must be there. cols: headers found by name (spaces / case /
# final dot ignored; 'a|b' = either). key: must not be blank on a data row. num: must be a number (blank allowed; ok_txt = texts
# the script reads on purpose). date: must be a date (blank allowed) - date_req: never blank. dup: key columns that must be unique
# (always WARNING: the script reads both rows). row: column that makes a row a data row. sev: severity of value problems (default by use).
INPUT_SPEC=[
 dict(file='WSA',sheet=('Total_Plan_Req','PPC_Plan_Req'),use='calc',need=True,row='Date',
      cols=('Date','Common Name.Common Name','Standard BOM.Material Code','Standard BOM.UOM','Total Requirement'),
      key=('Standard BOM.Material Code',),num=('Total Requirement',),date_req=('Date',),sev='WARNING',
      why_blank='plan row with no BOM match - left out (codes / names only; the demand comes from the PPC plan x BOM)'),
 dict(file='PPC',sheet=('Count',),use='calc',need=True,row='Material',main_table=True,
      cols=('Material','Physical Count Qty_BOM','Count date','Key','Item Category'),
      key=('Material',),num=('Physical Count Qty_BOM',),ok_txt=('no counting',),date=('Count date',),
      date_if_num=('Count date','Physical Count Qty_BOM'),dup=('Key','Count date')),
 dict(file='PPC',sheet=('BOM',),use='calc',need=True,row='FG Material',orphan='Material',
      cols=('FG Material','Material','Qty per Module','UoM','Customers'),
      key=('Material','Qty per Module'),num=('Qty per Module',),dup=('FG Material','Line #','Material','Customers','Supplier Code')),
 dict(file='PPC',sheet=('WSA_Arizona_OEM Prod Plan',),use='calc',need=True,cols=()),   # THE module plan (user 1-Dec-2026: WSA + OEM lines count, Arizona ignored)
 dict(file='MIS',sheet=('In Transit',),use='calc',need=False,row='Description',
      cols=('Supplier Name','Description','Final Pending Qty','Final AtA','Final RM Code','ETD','ETA as Per Booking|Revised ETA Port','HBLNo.|MBL','Invoice Number','PO','GR. Date'),
      warn_cols=('ETD','ETA as Per Booking|Revised ETA Port','HBLNo.|MBL','Invoice Number','PO','GR. Date'),   # GR. Date = lead time log receipt date (PPC GRN lines with no SAP GR)
      num=('Final Pending Qty',),date=('ETD','Final AtA','Revised ETA Port','ETA as Per Booking'),sev_date='WARNING',
      dup=('Invoice Number','PO','Description','Final RM Code','Final Pending Qty')),
 dict(file='PPC',sheet=('MB52',),use='calc',need=False,row='Material',
      cols=('Plant','Material','Unrestricted','Quality Inspection','Base Unit of Measure','Batch','Storage Location'),
      key=('Plant',),num=('Unrestricted','Quality Inspection'),dup=('Plant','Material','Batch','Storage Location')),
 dict(file='MB52',sheet=(0,),use='calc',need=True,row='Material',
      cols=('Plant','Material','Unrestricted','Base Unit of Measure'),key=('Plant',),num=('Unrestricted',)),
 dict(file='PPC',sheet=('PR_PO','PR'),use='calc',need=False,row='Material',          # calc since 3-Dec-2026: open PO = PR_PO (WSA frozen), cover 3 + ETD alert
      cols=('Material','Delivery Date','Quantity requested','Quantity ordered'),num=('Quantity requested','Quantity ordered'),date=('Delivery Date',)),
 dict(file='PPC',sheet=('PO',),use='calc',need=False,row='Material',
      cols=('Purchasing Document','Item','Material','Still to be delivered (qty)'),num=('Still to be delivered (qty)',)),
 dict(file='PPC',sheet=('GR',),use='calc',need=False,row='Material',          # calc since 29-Nov-2026 ('5 A', `gr_in_stock`): wrong date / qty = ERROR
      cols=('Material','Posting Date','Qty in unit of entry|Quantity','|'.join(GR_INV_HEADS)),num=('Qty in unit of entry|Quantity',),date=('Posting Date',)),
 dict(file='PPC',sheet=('CS_Usage','PM_CS_Usage'),use='calc',need=False,row='Code',     # 4_Status '03 Indirect Materials' (user 1-Dec-2026)
      cols=('Code','Material Description','Base Unit of Measure','Per Day Consu.'),num=('Per Day Consu.',),sev='WARNING'),
 dict(file='PPC',sheet=('Pending GR',),use='info',need=False,row='PO.No',
      cols=('Date Pending GR','PO.No','Supplier Name','Invoice No','Invoice Qty'),num=('Invoice Qty',),date=('Date Pending GR',)),
 dict(file='MRP',sheet=('Settings',),use='calc',need=True,settings=True,cols=()),
 dict(file='MRP',sheet=('Index',),use='calc',need=False,cols=('Customer','Module Model')),    # plan customer -> Module Model -> PPC BOM rows (`index_models`, 1-Dec-2026)
 dict(file='MIS',sheet=('MB52',),use='calc',need=True,row='Material',
      cols=('Plant','Material','Unrestricted','Quality Inspection','Total Stock','Final Material Code'),
      pos={'Plant':0,'Material':2,'Unrestricted':6,'Quality Inspection':12,'Plant Master.Plant Name':13,'Total Stock':14,'Final Material Code':15},
      num=('Unrestricted','Quality Inspection','Total Stock')),
 dict(file='MIS',sheet=('Standard BOM',),use='calc',need=True,row='Material Code',
      cols=('Sr. no.','Module Type','Material Code','BOM','UOM'),pos={'Sr. no.':1,'Module Type':2,'Material Code':3,'BOM':5,'UOM':6},
      key=('Module Type',),num=('BOM',)),
 dict(file='MIS',sheet=('Total Plan Req',),use='calc',need=True,row='Date',
      cols=('Date','Customer','Standard BOM.Material Code','Total Requirement'),num=('Total Requirement',),date_req=('Date',)),
]
_VI_SHOW=5           # examples per problem line
def _vh(x):
    """Header text for matching: one space, lower case, no final dot ('Final Pending Qty.' = 'final pending qty')."""
    return ' '.join(str(x if x is not None else '').replace('\n',' ').split()).lower().rstrip('.')
def _v_isnum(v): return isinstance(v,(int,float)) and not isinstance(v,bool)
def _v_isdate(v):
    """A date the script can read: a date cell, an Excel serial number (30000-80000) or text pandas reads as a date."""
    if isinstance(v,(dt.datetime,dt.date)): return True
    if _v_isnum(v): return 30000<v<80000 or bool(re.fullmatch(r'20\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])',str(int(v))))   # SAP yyyymmdd (PPC PR 'Delivery Date')
    if isinstance(v,str) and v.strip():
        try: pd.Timestamp(v.strip()[:8] if re.fullmatch(r'\d{8}(\.0)?',v.strip()) else v.strip()); return True
        except Exception: return False
    return False
def _v_blank(v): return v is None or (isinstance(v,str) and not v.strip())
def _v_cell(v):
    s_=str(v).strip()
    return "'"+(s_[:30]+'...' if len(s_)>30 else s_)+"'" if s_ else 'blank'
def validate_inputs():
    """Checks every input before the run (INPUT_SPEC). Prints one report; returns (errors, warnings) as lists of text lines.
       Reads the sheets read-only with values (the rows stay in the read cache, so the run does not read them twice)."""
    files={'WSA':SRC,'PPC':PPC_SRC[0],'MIS':MIS,'MRP':USER_MRP,'MB52':USER_MB52[0] if USER_MB52[0] and not USER_MB52_SHEET[0] else None}
    why_missing={'WSA':'ERROR','PPC':"no PPC workbook - MB52 stock for every material, no PPC In_Transit, BOM from MRP.xlsx (if there)",
                 'MIS':'no MIS RM Dashboard - only the Inbound file is built (no 1_MRP)','MRP':'no Settings sheet (PPC workbook or MRP.xlsx) - Settings from the last 1_MRP, else script defaults',
                 'MB52':None}
    err=[]; wrn=[]; ok=[]
    def add(sev,f,sh,txt):
        (err if sev=='ERROR' else wrn).append(f"{sev}: input check | {os.path.basename(str(f))}"+(f" | '{sh}'" if sh is not None else '')+f" | {txt}")
    today=pd.Timestamp(dt.date.today()).normalize()
    lim=INPUT_MAX_AGE_ARG; lim_src='--max-age'
    if lim is None and USER_MRP:                     # Settings row 'Input file max age (days)'
        try:
            for r in load_workbook(USER_MRP,read_only=True,data_only=True)['Settings'].iter_rows(max_col=2,values_only=True):
                if r and _vh(r[0])==INPUT_MAX_AGE_ROW and _v_isnum(r[1] if len(r)>1 else None): lim=int(r[1]); lim_src='Settings'; break
        except Exception: pass
    if lim is None: lim=INPUT_MAX_AGE_DAYS; lim_src='default'
    books={}
    for k,f in files.items():
        if not f:
            if why_missing[k]=='ERROR': add('ERROR',k,None,'file not found')
            elif why_missing[k]: wrn.append(f'WARNING: input check | {why_missing[k]}')
            continue
        if not os.path.exists(f): add('ERROR',f,None,'file not found'); continue
        if k=='MRP' and 'PPC' in books and os.path.abspath(f)==os.path.abspath(files['PPC']): books[k]=books['PPC']; continue   # Settings + masters in the PPC file (1-Dec-2026)
        try: books[k]=load_workbook(f,read_only=True,data_only=True)
        except Exception as e_: add('ERROR',f,None,f'cannot be opened ({type(e_).__name__}: {str(e_)[:120]}) - close it in Excel / save it again'); continue
        d_=file_data_date(f); age=(today-d_).days if d_ is not None else None
        if k not in ('MRP','WSA') and age is not None and age>lim:   # Settings workbook (master data) + the WSA file (frozen, user 3-Dec-2026: no longer updated): no age limit
            add('WARNING',f,None,f'saved {d_:%d-%b-%Y} = {age} days old (limit {lim} days, {lim_src}) - is this the latest file?')
        ok.append(f"  {k:<5}{os.path.basename(f)}  (saved {d_:%d-%b-%Y}, {age} day(s) old"+(', frozen - no age check' if k=='WSA' else '')+")" if d_ is not None else f'  {k:<5}{os.path.basename(f)}')
    for sp in INPUT_SPEC:
        wb=books.get(sp['file'])
        if wb is None: continue
        f=files[sp['file']]; use=sp['use']; sev=sp.get('sev','ERROR' if use=='calc' else 'WARNING')
        names=wb.sheetnames
        sh=None
        for s in sp['sheet']:                        # first sheet name that is there (an int = sheet by position: MB52.xlsx = its first sheet)
            sh=(names[s] if s<len(names) else None) if isinstance(s,int) else next((n for n in names if _vh(n)==_vh(s)),None)
            if sh: break
        if sh is None:
            if sp.get('need'): add(sev,f,' / '.join(str(s) for s in sp['sheet']),'sheet not found'+(' - the script reads it' if use=='calc' else ''))
            elif use=='info' or sp['file']=='PPC': wrn.append(f"WARNING: input check | {os.path.basename(f)} | no sheet '{' / '.join(str(s) for s in sp['sheet'])}' - "+('not shown' if use=='info' else 'not used this run'))
            continue
        ws=wb[sh]
        if ws.sheet_state!='visible' and sp['file']=='WSA': add('WARNING',f,sh,'sheet is hidden')
        try: rows=[tuple(r) for r in ws.iter_rows(values_only=True)]
        except Exception as e_: add(sev,f,sh,f'cannot be read ({type(e_).__name__}: {str(e_)[:120]})'); continue
        if sp.get('settings'): _v_settings(rows,f,sh,add); continue
        cols=sp['cols']
        if not cols: continue
        # header row = the first of the top 10 rows that holds the most of the wanted headers
        want=[[_vh(a) for a in c.split('|')] for c in cols]
        best=(0,None)
        for i,r in enumerate(rows[:10]):
            hs={_vh(x) for x in r if x is not None}
            n_=sum(1 for w_ in want if any(a in hs for a in w_))
            if n_>best[0]: best=(n_,i)
        if best[1] is None: add(sev,f,sh,f"no header row found in rows 1-10 (looked for: {', '.join(cols)})"); continue
        hi=best[1]; hdr=[_vh(x) for x in rows[hi]]
        ix={}
        for c,w_ in zip(cols,want):
            for a in w_:
                if a in hdr: ix[c]=hdr.index(a); break
        for c in list(cols)+[x for k_ in ('row','orphan','key','num','date','date_req','dup') for x in ((sp.get(k_),) if isinstance(sp.get(k_),str) else sp.get(k_,()))]:
            for a in c.split('|'):                   # 'a|b' columns: each part on its own name too; optional columns (dup keys) when there
                if _vh(a) in hdr: ix.setdefault(a,hdr.index(_vh(a)))
        miss=[c for c in cols if c not in ix]
        for c in miss:
            s_='WARNING' if (use=='info' or c in sp.get('warn_cols',())) else sev
            add(s_,f,sh,f"column '{c}' not found in header row {hi+1}"+(' - that field is not checked' if s_=='WARNING' else ' - the script reads it'))
        for c,p_ in sp.get('pos',{}).items():        # sheets the script reads by column POSITION: the header must be in that column
            h_=hdr[p_] if p_<len(hdr) else ''
            if h_!=_vh(c): add(sev,f,sh,f"column {openpyxl_col(p_+1)} must be '{c}' (the script reads it by position) - found '{rows[hi][p_] if p_<len(rows[hi]) else ''}'")
        body=list(enumerate(rows[hi+1:],hi+2))
        if sp.get('main_table'):                     # PPC Count: a second header row further down = scratch list, not read (_count_main_table)
            j_=next((k_ for k_,(_,r) in enumerate(body) if r and _vh(r[0])==_vh(cols[0])),None)
            if j_ is not None: body=body[:j_]
        g=lambda r,c: r[ix[c]] if c in ix and ix[c]<len(r) else None
        rc=sp.get('row')
        data=[(n,r) for n,r in body if r and (rc in ix and not _v_blank(g(r,rc)))] if rc else [(n,r) for n,r in body if r and any(not _v_blank(x) for x in r)]
        oc=sp.get('orphan')
        if rc and oc in ix:                          # e.g. PPC BOM: a Material with no FG Material = not read
            orph=[f'row {n} {_v_cell(g(r,oc))}' for n,r in body if r and _v_blank(g(r,rc)) and not _v_blank(g(r,oc))]
            if orph: add('WARNING',f,sh,f"'{oc}' with no '{rc}' on {len(orph)} row(s) - NOT read: "+', '.join(orph[:_VI_SHOW])+(f' ... +{len(orph)-_VI_SHOW} more' if len(orph)>_VI_SHOW else ''))
        bad={}
        def note(kind,c,n,v): bad.setdefault((kind,c),[]).append(f'row {n} {_v_cell(v)}' if kind!='blank' else f'row {n}')
        for n,r in data:
            for c in sp.get('key',()):
                if c in ix and _v_blank(g(r,c)): note('blank',c,n,None)
            for c in sp.get('num',()):
                v=g(r,c)
                if c in ix and not _v_blank(v) and not _v_isnum(v) and _vh(v) not in sp.get('ok_txt',()): note('num',c,n,v)
            for c in sp.get('date',())+sp.get('date_req',()):
                v=g(r,c)
                if c not in ix: continue
                if _v_blank(v):
                    if c in sp.get('date_req',()): note('date',c,n,v)
                elif not _v_isdate(v): note('date',c,n,v)
            dc=sp.get('date_if_num')
            if dc and dc[0] in ix and _v_isnum(g(r,dc[1])) and _v_blank(g(r,dc[0])): note('date',dc[0],n,None)
        for (kind,c),L in bad.items():
            s_=sp.get('sev_date',sev) if kind=='date' else sev
            what={'blank':'blank on','num':'not a number on','date':'not a valid date on'}[kind]
            add(s_,f,sh,f"column '{c}': {what} {len(L)} row(s): "+', '.join(L[:_VI_SHOW])+(f' ... +{len(L)-_VI_SHOW} more' if len(L)>_VI_SHOW else '')
                +(f" ({sp['why_blank']})" if kind=='blank' and sp.get('why_blank') else ''))
        dk=[c for c in sp.get('dup',()) if c in ix]
        if dk:
            seen={}; dups=[]
            for n,r in data:
                k_=tuple(str(g(r,c)).strip().upper() if not _v_blank(g(r,c)) else '' for c in dk)
                if not any(k_): continue
                if k_ in seen: dups.append(f"rows {seen[k_]}+{n} ({' | '.join(x or '-' for x in k_)[:70]})")
                else: seen[k_]=n
            if dups: add('WARNING',f,sh,f"duplicate key ({' + '.join(dk)}) on {len(dups)} row(s): "+'; '.join(dups[:3])+(f' ... +{len(dups)-3} more' if len(dups)>3 else ''))
    if 'WSA' in books: _v_wsa_sheets(books['WSA'],files['WSA'],add)
    for wb in books.values():
        try: wb.close()
        except Exception: pass
    L_=['='*100,f'INPUT CHECK {today:%d-%b-%Y} - file age limit {lim} days ({lim_src})']+ok
    L_+=[('  '+x) for x in err]+[('  '+x) for x in wrn]
    L_+=[f"RESULT: {len(err)} blocking error(s), {len(wrn)} warning(s) - "+('the run STOPS: fix the ERROR lines, then run again' if err and not CHECK_ONLY else
          ('fix the ERROR lines before the daily run' if err else ('the run goes on' if not CHECK_ONLY else 'inputs OK for the daily run'))),'='*100]
    for l_ in L_: _bi.print(l_,flush=True)
    return err,wrn
def openpyxl_col(n):
    from openpyxl.utils import get_column_letter
    return get_column_letter(n)
def _v_settings(rows,f,sh,add):
    """Settings sheet (PPC workbook, else MRP.xlsx): a basic / advanced number that is not a number is skipped by read_settings = script default used silently."""
    key={a.lower():(b,a) for a,b,_ in SETTING_ROWS}
    for n,r in enumerate(rows,1):
        a=str(r[0]).strip().lower() if r and r[0] is not None else ''
        if a in key and len(r)>1 and not _v_blank(r[1]):
            nm,lab=key[a]
            if nm=='PLAN_WSA_LINES_ONLY': continue
            v=r[1]
            if not _v_isnum(v):
                try: float(v)
                except (TypeError,ValueError): add('ERROR',f,sh,f"row {n} '{lab}': value {_v_cell(v)} is not a number - the script would use its default ({globals().get(nm)})")
        if a==INPUT_MAX_AGE_ROW and len(r)>1 and not _v_blank(r[1]) and not _v_isnum(r[1]):
            add('WARNING',f,sh,f"row {n} 'Input file max age (days)': {_v_cell(r[1])} is not a number - default {INPUT_MAX_AGE_DAYS} days used")
    if not any(r and str(r[0] or '').strip().lower().startswith(('allowed vendors','customer supplier')) for r in rows):
        add('WARNING',f,sh,"no 'ALLOWED VENDORS' section - every supplier counts for every customer")
def _v_wsa_sheets(wb,f,add):
    """WSA planning sheets (visible, 'Required Plant Date' header, like extract_fast): a date column with no text / blank between dates,
       no date twice in one block, Balance + Scheduled Delivery columns there. No planning sheet at all = ERROR (the run cannot start)."""
    n_ok=0
    for sh in wb.sheetnames:
        if sh in SKIP or sh==ARCHIVE_SHEET: continue
        ws=wb[sh]
        if ws.sheet_state!='visible': continue
        rows=[tuple(r) for r in ws.iter_rows(values_only=True)]
        starts=[(r_,c_) for r_,row in enumerate(rows[:12]) for c_,x in enumerate(row[:200]) if str(x).strip().startswith('Required Plant Date')]
        if not starts: continue
        n_ok+=1
        for hr,c0 in starts:
            hdr=[_vh(x) for x in rows[hr][c0:c0+40]]
            if not any(h.startswith('balance') for h in hdr) or not any(h.startswith('scheduled') for h in hdr): continue   # extract_fast skips it (WARNING there)
            seen={}; bad=[]; dup=[]; last=None
            for n,r in enumerate(rows[hr+1:],hr+2):
                v=r[c0] if c0<len(r) else None
                if _v_blank(v): continue
                if not _v_isdate(v):
                    if any(_v_isnum(x) and x for x in r[c0+1:c0+6]): bad.append(f'row {n} {_v_cell(v)}')   # a text where a date should be, numbers next to it
                    continue
                d_=pd.Timestamp(v).normalize() if not _v_isnum(v) else pd.Timestamp('1899-12-30')+pd.Timedelta(days=int(v))
                if d_ in seen: dup.append(f'{d_:%d-%b-%Y} rows {seen[d_]}+{n}')
                else: seen[d_]=n
            if bad: add('WARNING',f,sh,f"'Required Plant Date' (column {openpyxl_col(c0+1)}): not a valid date on {len(bad)} row(s) with numbers: "+', '.join(bad[:_VI_SHOW]))
            if dup: add('WARNING',f,sh,f"'Required Plant Date' (column {openpyxl_col(c0+1)}): same date twice on {len(dup)} row(s): "+'; '.join(dup[:3]))
    if not n_ok: add('ERROR',f,None,"no planning sheet (visible sheet with a 'Required Plant Date' header)")
def run_input_check():
    """Main-run entry (src/15): step 2 of the alignment skips it (--validated: step 1 checked the same files; its warnings come in
       UPD_INPUT_WARN for the run summary). ERROR -> stop_run; --check-only -> exit (0 = no ERROR, 1 = ERROR) without any output."""
    if INPUT_VALIDATED:
        try:
            import json as _js; RUN_NOTES.extend(_js.loads(os.environ.get('UPD_INPUT_WARN') or '[]'))
        except Exception as _e_: _swallow(0,_e_)
        return
    err,wrn=validate_inputs()
    if CHECK_ONLY: sys.exit(1 if err else 0)
    if ALIGN_WSA and MIS and not NO_MRP:              # a step 2 follows: its run summary (the one at the end) lists the warnings
        import json as _js; os.environ['UPD_INPUT_WARN']=_js.dumps(wrn)
    else: RUN_NOTES.extend(wrn)                       # one process: this run's summary lists them
    if err: stop_run('checking the inputs',why=f"{len(err)} blocking error(s) - see the INPUT CHECK report above. First: {err[0].split('input check | ',1)[-1]}")
