"""
=================================================================
  MRP Daily + Inbound  —  one script for the planner
=================================================================

WHAT IT DOES
  Reads your daily WSA file, your PPC workbook (incl. Settings, Index, Common Name, Material Group, Batch Master) and the MIS RM Dashboard.
  Writes two files:
    - 1_MRP_<today>.xlsx   (ALERT, ETD alert, Action List, Stock Check, MRP Daily, MRP by Line,
                                MRP Weekly, In Transit Status, Substitute Advice, Check, Settings, ...)
    - 3_Inbound_<today>.xlsx     (deliveries, to-chase, changes, ETD alert; no ALERT sheets - the ALERT is on 1_MRP)
    - 4_Status_<today>.xlsx  (BOM Material Dashboard - Weekly, Material Status = every material, moved from 1_MRP 30-Nov-2026; RM Issues = 1_MRP since 1-Dec-2026)
    - 6_Email_<today>.eml / .html   (the daily email to top management: double-click the .eml = an Outlook draft with the
                                         4_Status file attached; add the To line, check and Send)

HOW TO RUN
  Put these three files in the same folder (MRP.xlsx is no longer needed since 1-Dec-2026: its sheets are in the PPC file):
    1. WSA - Raw Material planning per day.xlsx
    2. PPC*.xlsx
    3. MIS RM Dashboard - WSA.xlsx

  Then double-click or run:
    python update_inbound.py

  Or with the file names:
    python update_inbound.py "WSA - Raw Material planning per day.xlsx" "MIS RM Dashboard - WSA.xlsx"

  EVERY RUN ALSO REBUILDS THE WSA PLANNING SHEETS (since Nov 2026) - no flag needed:
    YOUR WSA FILE IS ONLY READ, NEVER CHANGED. The result is a new file '2_WSA_<date>.xlsx' next to it (older 2_WSA
    files are deleted, like 1_MRP), and the Inbound and 1_MRP files are built from it. Front and back glass get their own sheets (one Balance
    per glass: Glass Topcon Front / Back, Glass G12R Topcon SB Front / Back; the Subanci back glass goes to SB Back). The sheets
    Total_Plan_Req is left out (not needed); Stock is kept (Summary Dashboard and the Frame sheets read it). Every planning sheet gets ONE layout:
      rows 1-6 material info (stock, supplier & material, unit, codes, totals), row 7 headers, one row per day from the
      1st of the current month (older rows are deleted - their delivery records go to the 'Archive' sheet) to 31-Mar.
      A Date | B Day | C Balance | D Planned modules | E Demand | F-M customer columns (same customers, same order on every
      sheet) | N-S Actual modules, Actual, MW, Actual MW, Plant Days, Plant + Port Days | T PPC In Transit (arrivals) |
      U PPC In Transit (Supplier Name) | V Plant + Port Days (PPC In Transit) | W Delivered | X Scheduled Delivery | Y PO |
      Z Shipper | AA Remarks | ... | AG Status | ...
    PPC In Transit = your PPC file's In_Transit sheet: Final Pending Qty. arriving on Final AtA (late lines = today); each line is
      traced to YOUR material: first your WSA sheet with its PO + BL# (HBLNo. / MBL), then supplier + description + RM Code +
      Final RM Code (Inbound sheet 'PPC In Transit' shows how, and CHECK lines where your WSA sheet has another size / HS);
      1_MRP traces the PPC In_Transit lines (the same shipments) the same way, so all three files count the same material;
      V = (Balance + those arrivals up to the day) / Demand. The last console line says how many In_Transit lines were read
      and on how many sheets they arrive - or, in a WARNING, why column T is empty (the same reason is in T3 of every sheet).
    BOM materials WITHOUT a WSA sheet get the same calculation in memory -> Inbound sheet 'Other materials' + 'Below zero'.
    From today the planning columns are LIVE formulas on the last sheets, PPC_Plan_Req (module plan x BOM) and Archive:
      Balance = stock typed on today's row (yellow), then Balance - Actual + Delivered;
      Plant + Port Days = (Balance + open Scheduled Deliveries up to that day, not cancelled + U2 = open deliveries in the
      Archive) / Demand. When an archived delivery arrives, set its State to 'Delivered' on the Archive sheet.
    Rows before today keep their numbers. Delivered and the columns after it are copied as they are.
    Potting Material and Tapes (two materials side by side) become two sheets each. The Dashboard reads column S (19).
    Each planning sheet opens at today's row. Keep typing in YOUR WSA file; 2_WSA is rebuilt from it on every run.
    To skip the rebuild (old behaviour):  python update_inbound.py --no-align
    SAFE SAVE: every output is written into the folder '_new_outputs' first. Only when the whole run worked and every new
    file reads back are they moved in; the previous set goes to the folder 'backup' (one set: the one before is deleted).
    A failed run changes no output (its summary: 7_Summary_<date>_FAILED.txt). An output file open in Excel = the run
    stops with the file name, nothing changed. To keep older dates next to the new files:  python update_inbound.py --keep-old
    Every run starts with an INPUT CHECK (files, sheets, columns by name, numbers, dates, duplicate keys, file age):
    ERROR = the run stops, WARNING = it goes on. Only the check:  python update_inbound.py --check-only
    File age limit: Settings row 'Input file max age (days)' (default 2), or for one run:  --max-age 3

WHAT YOU CAN CHANGE
  Everything is on the 'Settings' sheet of your PPC workbook (MRP.xlsx is no longer needed). It is read FIRST, before
  anything is calculated, so the Inbound file and 1_MRP always use the same rules. The CONFIG values below are only
  the defaults used when there is no Settings sheet yet.

STATUS RULES (see material_status())
  - Material status: compares Inv. Days with that material's OWN target days (A / B / C / packaging, + Z extra):
      CRITICAL = runs out within its target even with Open PO
      AT RISK  = runs out within its target unless the Open PO ships
      WATCH    = covered only if in transit arrives on time, or falls below target within its lead time
      OK       = everything else
  - Line cover: lines that can run fewer than COVER_CRITICAL days are flagged on Material Status (Settings).

Needs: Python 3.9+, pandas, openpyxl, lxml
"""
import bisect
import sys, os, re, glob, time, math, json, datetime as dt, warnings
# OUTPUT FILE NAMES - ONE table (user, Nov 2026: short names that start with a number, so the planner can say "fix 3"). Change a name here only.
OUT_NAME={'mrp':'1_MRP','wsa':'2_WSA','inb':'3_Inbound','dms':'4_Status','dms4':'4b_Status_L1-4','web':'5_Web','mail':'6_Email','sum':'7_Summary','rev':'8_Review'}
_OUT_OLD={'mrp':'MRP_Daily','wsa':'WSA_Daily','inb':'Inbound','dms':'Daily_Material_Status','dms4':'Daily_Material_Status_L1-4','web':'Material_Daily_Update','mail':'Daily_Email','sum':'Run_Summary','rev':'Review_Panel'}
RETIRED_KINDS=('rev',)    # 8_Review = 5_Web 'Review' tab since 29-Nov-2026: no longer written; a previous file goes to backup/ at the next good run
def outfile_name(k,ext=''): return f'{OUT_NAME[k]}_{dt.date.today():%Y-%m-%d}'+('.'+ext if ext else '')
def out_rx(k): return '(?:'+OUT_NAME[k]+'|'+_OUT_OLD[k]+')'            # today's name or the old long name (old files are still cleaned up)
def is_output_file(n): return n.startswith(tuple(v+'_' for v in OUT_NAME.values())+tuple(v+'_' for v in _OUT_OLD.values()))
# OUTPUT SHEET NAMES - ONE table (user, Nov 2026: "rename all sheets, you know the priority of each"). (name the code builds, short name) in PRIORITY
# order: the tab order and the number in front follow it ('01 ALERT' = sheet 1 of that file). The files are built with the long names (formulas,
# readers); once a file is finished `rename_sheets` renames it (formulas, print areas, links follow). 2_WSA keeps the planner's own sheet names.
OUT_SHEETS={
 'mrp':[('ALERT','ALERT'),('ETD alert','ETD'),('Action List','Actions'),('ALERT (formulas)','AlertFormulas'),('RM Issues','Issues'),('Stock Check','StockCheck'),
        ('In Transit Status','Transit'),('Substitute Advice','Substitutes'),('MRP Daily','Daily'),('MRP Weekly','Weekly'),('MRP by Line','ByLine'),('Check','Check'),
        ('No Demand','NoDemand'),('Settings','Settings'),('Movement Log','Moves'),('Module Plan','ModulePlan'),('BOM','BOM'),('Stock Count','Count'),
        ('Stock Data','StockData'),('ALERT Calc','AlertCalc'),('ALERT Plan lines','AlertPlan'),('ALERT Arrival lines','AlertArrivals'),('How it works','HowItWorks'),
        ('MIS Layout','MISLayout'),('Definitions','Definitions')],
 'inb':[('ETD alert','ETD'),('Summary','Summary'),('Below zero','BelowZero'),('To chase','Chase'),('Inbound','Inbound'),('PPC In Transit','PPCTransit'),
        ('Other materials','Other'),('By Week','ByWeek'),('Changes','Changes'),('Read me','ReadMe')],
 'dms':[('BOM Material Dashboard - Weekly','Dashboard'),('Material Status','Direct Materials'),('Indirect Materials','Indirect Materials')]}      # user 1-Dec-2026: '01 Weekly' -> '01 Dashboard', RM Issues -> 1_MRP, '02 Status' -> '02 Direct Materials', + '03 Indirect Materials' (PPC CS_Usage)
PLAIN_SHEETS=('dms',)      # user 2-Dec-2026 '4_status, dont put number in sheet name': 4_Status / 4b sheets = plain names, tab order unchanged
def _sheet_label(key,i_,s_): return s_ if key in PLAIN_SHEETS else f'{i_+1:02d} {s_}'
def sheet_new(key,old):
    return next((_sheet_label(key,i_,s_) for i_,(o_,s_) in enumerate(OUT_SHEETS[key]) if o_==old),old)
def rename_sheets(path,key,out=None,back=False):
    """Rename the sheets of a FINISHED output file to the numbered names of OUT_SHEETS (back=True: the other way) and put the tabs in priority
       order. Edits the xlsx XML only, so cached values stay: formulas, print areas, hyperlinks and the quoted sheet names in texts follow.
       Returns (changed, names that are not in the table). Nothing is written when no sheet of the table is in the file."""
    import zipfile, html
    pairs=[(o_,_sheet_label(key,i_,s_)) for i_,(o_,s_) in enumerate(OUT_SHEETS[key])]
    if back: pairs=[(n_,o_) for o_,n_ in pairs]+[(f'{i_+1:02d} {s_}',o_) for i_,(o_,s_) in enumerate(OUT_SHEETS[key])]      # a previous day's file may still carry the numbers
    mp=dict(pairs); pos={a_:i_ for i_,(a_,b_) in enumerate(pairs)}; out=out or path; tmp=out+'.rename.tmp'
    esc=lambda s_: html.escape(s_,quote=False)
    with zipfile.ZipFile(path) as zi:
        wbx=zi.read('xl/workbook.xml').decode('utf-8')
        sheets=re.findall(r'<sheet\b[^>]*?/>',wbx)
        have=[html.unescape(re.search(r'\bname="([^"]*)"',s_).group(1)) for s_ in sheets]
        if not any(n_ in mp for n_ in have): return False,[]
        gp=[]; rep={}                                    # one regex for every sheet reference: 'Old'!A1  or  Old!A1  ->  'New'!A1
        for i_,o_ in enumerate(n_ for n_ in have if n_ in mp):
            p_="(?:'|&apos;)"+re.escape(esc(o_.replace("'","''")))+"(?:'|&apos;)!"
            if re.fullmatch(r'[A-Za-z_][A-Za-z0-9_.]*',o_): p_+="|(?<![\\w.'$!])"+re.escape(o_)+"!"
            gp.append(f'(?P<g{i_}>{p_})'); rep[f'g{i_}']="'"+esc(mp[o_].replace("'","''"))+"'!"
        rx=re.compile('|'.join(gp)); fx=lambda t_: rx.sub(lambda m_: rep[m_.lastgroup],t_) if '!' in t_ else t_
        tx=[(re.compile(r"(?<![\w])(['\"])"+re.escape(esc(o_))+r"\1(?![\w])"),o_) for o_ in have if o_ in mp]
        order=sorted(range(len(sheets)),key=lambda i_:(pos.get(have[i_],10**6),i_)); newidx={o_:n_ for n_,o_ in enumerate(order)}
        with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED,compresslevel=1) as zo:
            for it in zi.infolist():
                data=zi.read(it.filename); fn=it.filename
                if fn=='xl/workbook.xml':
                    t_=fx(wbx); b_=re.search(r'<sheets>.*?</sheets>',t_,re.S)
                    ns_=''.join(re.sub(r'\bname="[^"]*"','name="'+html.escape(mp.get(have[i_],have[i_]),quote=True)+'"',sheets[i_],count=1) for i_ in order)
                    t_=t_[:b_.start()]+'<sheets>'+ns_+'</sheets>'+t_[b_.end():]
                    data=re.sub(r'localSheetId="(\d+)"',lambda m_:'localSheetId="%d"'%newidx.get(int(m_.group(1)),int(m_.group(1))),t_).encode('utf-8')
                elif fn.startswith(('xl/worksheets/','xl/charts/')) and fn.endswith('.xml'): data=fx(data.decode('utf-8')).encode('utf-8')
                elif fn=='xl/sharedStrings.xml':
                    t_=data.decode('utf-8')
                    for r_,o_ in tx: t_=r_.sub(lambda m_: m_.group(1)+esc(mp[o_])+m_.group(1),t_)
                    data=t_.encode('utf-8')
                zo.writestr(it,data)
    _mv(tmp,out)
    return True,[n_ for n_ in have if n_ not in mp]
_OLDCOPY={}
def old_names_copy(path):
    """A previous day's output has numbered sheet names; the readers ask for the long names: give them a temp copy with the long names."""
    try:
        bn=os.path.basename(path)
        key=next((k_ for k_ in OUT_SHEETS if bn.startswith(OUT_NAME[k_]+'_') and bn.lower().endswith('.xlsx')),None)
        if not key or not os.path.exists(path): return path
        st=os.stat(path); ck=(os.path.abspath(path),st.st_mtime,st.st_size)
        if ck not in _OLDCOPY:
            if not _OLDCOPY:
                import tempfile, atexit, shutil; _OLDCOPY[None]=tempfile.mkdtemp(prefix='oldnames_'); atexit.register(shutil.rmtree,_OLDCOPY[None],True)
            tp=os.path.join(_OLDCOPY[None],f'{len(_OLDCOPY)}_'+bn)
            _OLDCOPY[ck]=tp if rename_sheets(path,key,out=tp,back=True)[0] else path
        return _OLDCOPY[ck]
    except Exception as e_: print(f'NOTE: sheet names of {os.path.basename(path)} not restored ({type(e_).__name__}: {e_})'); return path
def finalize_sheet_names(*files):
    """Last step of a run, once the files are final (before the email attaches 4_Status): name the sheets (numbered except PLAIN_SHEETS) + Calibri 9. files = (key, path)."""
    for key,p_ in files:
        if not os.path.exists(p_): continue
        try:
            ch_,un_=rename_sheets(p_,key)
            if un_: print(f'NOTE: {os.path.basename(p_)}: sheets not in OUT_SHEETS (left as they are, at the end): '+', '.join(un_))
        except Exception as e_: print(f'NOTE: sheet numbers not set on {os.path.basename(p_)} ({type(e_).__name__}: {e_}) - close it in Excel and run again')
        xlsx_font(p_)
OUT_FONT=('Calibri',9)     # user 30-Nov-2026: "All excel output, font calibri size 9" (every cell of 1_MRP, 2_WSA, 3_Inbound, 4_Status)
def xlsx_font(path):
    """Every font of a finished .xlsx output = OUT_FONT (bold / italic / colour kept): the font table in xl/styles.xml and the rich-text runs
       of xl/sharedStrings.xml are edited in the zip, so formulas and cached values stay. Conditional-format fonts (dxf) are not touched.
       Nothing is written when every font is already OUT_FONT. Returns True when the file changed."""
    import zipfile
    nm_,sz_=OUT_FONT
    def fix(x_):                                               # one <font>..</font> / <rPr>..</rPr> body
        if 'Segoe UI Symbol' in x_:                            # the warning-triangle run keeps its own font (Calibri has no U+26A0, Excel drew it black)
            return re.sub(r'<sz\b[^>]*/>',f'<sz val="{sz_}"/>',x_)
        tag_='rFont' if x_.startswith('<rPr') else 'name'
        x_=re.sub(r'<(?:sz|name|rFont|scheme)\b[^>]*/>','',x_)
        i_=x_.rindex('</'); return x_[:i_]+f'<sz val="{sz_}"/><{tag_} val="{nm_}"/>'+x_[i_:]
    def fix_all(t_,rx_):
        return re.sub('(?s)'+rx_,lambda m_: fix(m_.group(0) if not m_.group(0).endswith('/>') else m_.group(0)[:-2]+'>'+'</'+m_.group(1)+'>'),t_)
    with zipfile.ZipFile(path) as zi:
        parts={n_:zi.read(n_) for n_ in zi.namelist()}; infos=zi.infolist()
    new_={}
    st_=parts.get('xl/styles.xml')
    if st_ is not None:
        t_=st_.decode('utf-8'); m_=re.search(r'<fonts\b[^>]*>.*?</fonts>',t_,re.S)
        if m_:
            f_=fix_all(m_.group(0),r'<(font)\b[^>]*?(?:/>|>.*?</font>)')
            if f_!=m_.group(0): new_['xl/styles.xml']=(t_[:m_.start()]+f_+t_[m_.end():]).encode('utf-8')
    ss_=parts.get('xl/sharedStrings.xml'); TRI='\u26a0'
    def has_tri(b_): return TRI.encode('utf-8') in b_ or b'&#9888;' in b_ or b'&#x26a0;' in b_.lower()
    def txt_of(b_): return re.sub(r'&#(?:9888|x26[aA]0);',TRI,b_.decode('utf-8'))        # the writer may use the numeric entity
    if any(has_tri(b_) for n_,b_ in parts.items() if n_.startswith('xl/') and n_.endswith('.xml')):
        # user 3-Dec-2026: EVERY U+26A0 in an Excel output = its own amber 'Segoe UI Symbol' run (was only the BOM Weekly detail line; a plain
        # cell showed it black). The rest of the text keeps the cell's bold / italic / colour (rPr built from the cell's font).
        sty_=(new_.get('xl/styles.xml') or st_ or b'').decode('utf-8')
        mf_=re.search(r'<fonts\b[^>]*>(.*?)</fonts>',sty_,re.S); fonts_=re.findall(r'<font\b[^>]*?(?:/>|>.*?</font>)',mf_.group(1),re.S) if mf_ else []
        mx_=re.search(r'<cellXfs\b[^>]*>(.*?)</cellXfs>',sty_,re.S)
        xfs_=[int((re.search(r'fontId="(\d+)"',x_) or [0,0])[1]) for x_ in re.findall(r'<xf\b[^>]*?(?:/>|>.*?</xf>)',mx_.group(1),re.S)] if mx_ else []
        def rpr_of(xf_):                                       # rPr body of the cell's font, OUT_FONT size
            f_=fonts_[xfs_[xf_]] if xf_<len(xfs_) and xfs_[xf_]<len(fonts_) else ''
            b_=re.sub(r'<(?:sz|scheme|family|charset)\b[^>]*/>','',re.sub(r'</?font\b[^>]*>','',f_)).replace('<name ','<rFont ')
            return b_+f'<sz val="{OUT_FONT[1]}"/>'
        def runs_of(txt_,base_):                               # text -> <r> runs, the triangle alone in its own run
            keep_=''.join(re.findall(r'<(?:b|i)\b[^>]*/>',base_)); out_=[]
            wrn_=keep_+'<sz val="%s"/><color rgb="FFF5A623"/><rFont val="Segoe UI Symbol"/>'%OUT_FONT[1]
            for p_ in re.split('('+TRI+')',txt_):
                if p_: out_.append('<r><rPr>'+(wrn_ if p_==TRI else base_)+'</rPr><t xml:space="preserve">'+p_+'</t></r>')
            return ''.join(out_)
        def do_body(si_,base_):                                # body of one <si> / <is>
            mp_=re.fullmatch(r'(?s)<t(?:\s[^>]*)?>(.*?)</t>',si_)
            if mp_: return runs_of(mp_.group(1),base_)
            def run_(r_):                                      # rich string: split only the runs that hold the triangle, keep their rPr
                mr_=re.fullmatch(r'(?s)<r>(?:<rPr>(.*?)</rPr>)?<t(?:\s[^>]*)?>(.*?)</t></r>',r_.group(0))
                if TRI not in r_.group(0) or not mr_ or mr_.group(2)==TRI or 'Segoe UI Symbol' in (mr_.group(1) or ''): return r_.group(0)
                return runs_of(mr_.group(2),mr_.group(1) or base_)
            return re.sub(r'(?s)<r>.*?</r>',run_,si_)
        if ss_ is not None and has_tri(ss_):     # shared strings: index = order of <si>; font = first cell that shows it
            idx_font={}
            for n_,b_ in parts.items():
                if n_.startswith('xl/worksheets/') and n_.endswith('.xml'):
                    for m_ in re.finditer(r'<c\b[^>]*?\bs="(\d+)"[^>]*?\bt="s"[^>]*><v>(\d+)</v>',b_.decode('utf-8')): idx_font.setdefault(int(m_.group(2)),int(m_.group(1)))
            cnt_=[0]
            def do_si(m_):
                n_=cnt_[0]; cnt_[0]+=1
                return '<si>'+do_body(m_.group(1),rpr_of(idx_font.get(n_,0)))+'</si>' if TRI in m_.group(1) else m_.group(0)
            t_=txt_of(ss_); t2_=re.sub(r'(?s)<si>(.*?)</si>',do_si,t_)
            if t2_!=t_: ss_=t2_.encode('utf-8'); new_['xl/sharedStrings.xml']=ss_
        for n_,b_ in parts.items():                            # inline strings (no shared string table)
            if n_.startswith('xl/worksheets/') and n_.endswith('.xml') and has_tri(b_) and b'inlineStr' in b_:
                def do_c(m_):
                    if TRI not in m_.group(2): return m_.group(0)
                    sm_=re.search(r'\bs="(\d+)"',m_.group(1))
                    return m_.group(1)+'<is>'+do_body(m_.group(2),rpr_of(int(sm_.group(1)) if sm_ else 0))+'</is></c>'
                t_=txt_of(b_); t2_=re.sub(r'(?s)(<c\b[^>]*t="inlineStr"[^>]*>)<is>(.*?)</is></c>',do_c,t_)
                if t2_!=t_: new_[n_]=t2_.encode('utf-8')
    if ss_ is not None and b'<rPr' in ss_:
        t_=ss_.decode('utf-8'); f_=fix_all(t_,r'<(rPr)\b[^>]*?(?:/>|>.*?</rPr>)')
        if f_!=t_: new_['xl/sharedStrings.xml']=f_.encode('utf-8')
    if not new_: return False
    tmp_=path+'.font.tmp'
    with zipfile.ZipFile(tmp_,'w',zipfile.ZIP_DEFLATED) as zo:
        for i_ in infos: zo.writestr(i_,new_.get(i_.filename,parts[i_.filename]),compress_type=zipfile.ZIP_DEFLATED)
    _mv(tmp_,path); return True
# ---------- SAFE OUTPUT SAVE (user 29-Nov-2026): "write to a temp file, rename only after a successful save; delete the old outputs only after
#            all new files are verified; keep the last good set in a backup folder; a file open in Excel = clear message, no changes".
#            Every output is written into STAGE_DIR next to the outputs (same disk: the final move is a rename). Only when the WHOLE run worked
#            does `commit_outputs` read every new file back (`verify_output`), move the previous set to BACKUP_DIR (one set kept) and the new
#            set in. `locked_outputs` runs before the run and again before the move: a file open = message, exit 1, nothing changed.
#            A failed run changes no output; only its summary is kept as 7_Summary_<date>_FAILED.txt.
STAGE_DIR='_new_outputs'; BACKUP_DIR='backup'
STAGE={'dir':None,'own':False,'failed_note':True,'keep':False,'done':False}   # own = this process made it (step 2 of the alignment writes into its parent's)
_KIND={v:k for k,v in list(_OUT_OLD.items())+list(OUT_NAME.items())}
_FINAL_RX=re.compile('('+'|'.join(map(re.escape,_KIND))+r')_\d{4}-\d{2}-\d{2}(?:_report\.txt|_FAILED\.txt| \(2\)\.xlsx|\.xlsx|\.html|\.eml|\.txt)')
def output_kind(n):
    """'mrp' for '1_MRP_2026-11-29.xlsx' (exact script names only, old long names too); None for anything else (temp / part files)."""
    m_=_FINAL_RX.fullmatch(n); return _KIND[m_.group(1)] if m_ else None
def out_dir():
    """Where this run writes its outputs: the staging folder (moved in by commit_outputs), else the output folder (--check-only)."""
    return STAGE['dir'] or OUTDIR
def summary_path():
    """7_Summary of this run: in the staging folder; after the commit the one moved in; a run stopped before the staging folder
       exists writes 7_Summary_<date>_FAILED.txt (today's good summary is never touched by a failed run)."""
    if STAGE['dir']: return os.path.join(STAGE['dir'],outfile_name('sum','txt'))
    return os.path.join(OUTDIR,outfile_name('sum','txt') if STAGE['done'] else outfile_name('sum')+'_FAILED.txt')
def _is_locked(p):
    """True when another program (Excel / Outlook) holds the file. Windows: the file cannot be opened for writing (3 tries over 2 s,
       OneDrive holds a file a moment while it syncs). Elsewhere: Excel's owner file '~$<name>' next to it."""
    d_,n_=os.path.split(p)
    if os.name!='nt': return any(os.path.exists(os.path.join(d_,o_)) for o_ in ('~$'+n_,'~$'+n_[2:]))
    for w_ in (0,1,1):
        if w_: time.sleep(w_)
        try:
            with open(p,'r+b'): return False
        except PermissionError: continue
        except OSError: return False
    return True
def locked_outputs():
    """Output files (output folder + backup folder) that are open in another program."""
    hit=[]
    for f_ in (OUTDIR,os.path.join(OUTDIR,BACKUP_DIR)):
        if os.path.isdir(f_): hit+=[os.path.join(f_,n_) for n_ in sorted(os.listdir(f_)) if output_kind(n_) and _is_locked(os.path.join(f_,n_))]
    return hit
def _say_locked(files, when):
    print('#'*100+f'\nERROR: OUTPUT FILE OPEN ({when}) - NOTHING WAS CHANGED. Close these files (Excel / Outlook), then run again:\n'
          +'\n'.join('    '+os.path.relpath(f_,OUTDIR) for f_ in files)+'\n'+'#'*100,flush=True)
def stage_start():
    """Before anything is written: stop when an output file is open; make an empty staging folder (one left by a killed run is removed -
       never used). Step 2 of the alignment (env UPD_STAGE) writes into its parent's folder; the parent commits."""
    env_=os.environ.get('UPD_STAGE')
    if env_ and os.path.isdir(env_): STAGE.update(dir=env_,own=False); return
    lk_=locked_outputs()
    if lk_: _say_locked(lk_,'before the run'); sys.exit(1)
    import shutil, atexit
    st_=os.path.join(OUTDIR,STAGE_DIR); shutil.rmtree(st_,ignore_errors=True); os.makedirs(st_)
    STAGE.update(dir=st_,own=True); os.environ['UPD_STAGE']=st_; os.environ['UPD_OUTDIR']=OUTDIR
    atexit.register(_stage_drop)
def _stage_drop():
    """End of a run that did NOT commit (atexit): the new files go, the previous outputs stay as they were; the run summary is kept as
       7_Summary_<date>_FAILED.txt (not for an open file: nothing changes then)."""
    import shutil
    st_=STAGE['dir']
    if not (st_ and STAGE['own'] and os.path.isdir(st_)) or STAGE['keep']: return
    sm_=os.path.join(st_,outfile_name('sum','txt'))
    if STAGE['failed_note'] and os.path.exists(sm_):
        try: _mv(sm_,os.path.join(OUTDIR,outfile_name('sum')+'_FAILED.txt'))
        except OSError as e_: _swallow(0,e_)
    shutil.rmtree(st_,ignore_errors=True)
def verify_output(p):
    """None when the file reads back, else why not: .xlsx = every zip part (CRC) + opens with its sheets; .eml = parses with a Subject;
       .html = complete page; .txt = UTF-8 text."""
    try:
        if os.path.getsize(p)==0: return 'empty file'
        x_=p.lower()
        if x_.endswith('.xlsx'):
            import zipfile
            with zipfile.ZipFile(p) as z_:
                b_=z_.testzip()
                if b_: return f'damaged part {b_}'
            w_=load_workbook(p,read_only=True)
            try: n_=len(w_.sheetnames)
            finally: w_.close()
            return None if n_ else 'no sheet'
        if x_.endswith('.eml'):
            import email
            with open(p,'rb') as h_: m_=email.message_from_bytes(h_.read())
            return None if m_['Subject'] else 'no Subject line'
        with open(p,encoding='utf-8') as h_: t_=h_.read()
        return 'page not complete (no </html>)' if x_.endswith('.html') and '</html>' not in t_[-200:].lower() else None
    except Exception as e_: return f'{type(e_).__name__}: {e_}'
def ro_book(path, **k):
    """Read-only workbook that holds NO file handle (the bytes are read into memory and the file closed at once). Windows cannot rename
       over a file this process still has open (WinError 5 / 32 - user 1-Dec-2026 FAILED run: 1_MRP self-check, 2_WSA Dashboard sort), so
       every read of an OUTPUT file that is later swapped (`_mv`) uses this instead of load_workbook(path, read_only=True)."""
    import io as _io_
    with open(path,'rb') as h_: b_=h_.read()
    return load_workbook(_io_.BytesIO(b_),read_only=True,**k)
MV_WAITS=(0,0.5,1,2,3,5,8,10)   # seconds between tries (~30 s in all) - OneDrive / antivirus hold a just-written file (user 30-Nov-2026 FAILED run)
def _mv(a, b):
    """Rename a -> b - THE one file swap of every output (staging folder, font / sheet-name / sort rewrites, commit, rollback).
       OneDrive sync or an antivirus scan holds a just-written file for a while (WinError 5 'Access is denied', WinError 32 'used by
       another process'): retried for ~30 s (`MV_WAITS`) before the error goes up."""
    last=None
    for w_ in MV_WAITS:
        if w_: time.sleep(w_)
        try: os.replace(a,b); return
        except PermissionError as e_: last=e_
    raise last
def commit_outputs(required=()):
    """Last step of a good run (the process that made the staging folder): verify every new file and that each kind in `required` is
       there; check again that no output is open; then backup/ <- the previous set (the set before it is deleted), output folder <- the new
       set. Only the kinds made in this run move (an old file of a kind not made today stays); --keep-old keeps older dates in place.
       Any failure puts back what moved and returns False (ERROR line = exit 1). Returns True when the new set is in place."""
    import shutil
    st_=STAGE['dir']
    if not (st_ and STAGE['own']): return True
    new_=sorted(n_ for n_ in os.listdir(st_) if output_kind(n_))
    for n_ in new_:                                            # every Excel output in Calibri 9 (user 30-Nov-2026); 2_WSA gets it here
        if n_.lower().endswith('.xlsx'):
            try: xlsx_font(os.path.join(st_,n_))
            except Exception as e_: print(f'WARNING: {n_} not set to {OUT_FONT[0]} {OUT_FONT[1]} ({type(e_).__name__}: {e_})')
    have_={output_kind(n_) for n_ in new_}
    bad_=[f'{n_}: {w_}' for n_ in new_ for w_ in [verify_output(os.path.join(st_,n_))] if w_]+[f'{OUT_NAME[k_]}: not made' for k_ in required if k_ not in have_]
    if bad_:
        print('#'*100+'\nERROR: NEW OUTPUTS NOT SAVED - a new file did not pass its read-back check; the previous outputs are unchanged:\n'
              +'\n'.join('    '+b_ for b_ in bad_)+'\n'+'#'*100,flush=True); return False
    lk_=locked_outputs()
    if lk_: STAGE['failed_note']=False; _say_locked(lk_,'at the end of the run'); return False
    bk_=os.path.join(OUTDIR,BACKUP_DIR); old_bk=os.path.join(st_,'_previous_backup')
    old_=[n_ for n_ in sorted(os.listdir(OUTDIR)) if (output_kind(n_) in have_ or output_kind(n_) in RETIRED_KINDS) and (n_ in new_ or not globals().get('KEEP_OLD'))]
    done=[]
    try:
        os.makedirs(bk_,exist_ok=True); os.makedirs(old_bk,exist_ok=True)
        for a_,b_ in ([(os.path.join(bk_,n_),os.path.join(old_bk,n_)) for n_ in sorted(os.listdir(bk_)) if output_kind(n_)]     # 1) older backup aside
                      +[(os.path.join(OUTDIR,n_),os.path.join(bk_,n_)) for n_ in old_]                                        # 2) previous set -> backup
                      +[(os.path.join(st_,n_),os.path.join(OUTDIR,n_)) for n_ in new_]):                                     # 3) new set in
            _mv(a_,b_); done.append((a_,b_))
    except OSError as e_:
        stuck=[]
        for a_,b_ in reversed(done):
            try: _mv(b_,a_)
            except OSError: stuck.append(f'{b_} -> {a_}')
        if stuck: STAGE['keep']=True
        print('#'*100+f'\nERROR: NEW OUTPUTS NOT SAVED - a file could not be moved ({type(e_).__name__}: {e_}); '
              +('the previous outputs are back as they were.' if not stuck else 'COULD NOT PUT BACK - move these by hand:\n    '+'\n    '.join(stuck))
              +'\n'+'#'*100,flush=True); return False
    shutil.rmtree(st_,ignore_errors=True); STAGE.update(dir=None,own=False,done=True)
    print(f'OUTPUTS SAVED: {len(new_)} new files checked and moved into {OUTDIR}; the previous set ({len(old_)} files) is in the folder '
          f"'{BACKUP_DIR}' there (the set before it was deleted)",flush=True)
    return True
_T0=time.time()      # start of the run - progress lines show seconds since start
SWALLOWED={}      # source line -> [count, exception type, message]: errors caught by a silent handler (listed in the run summary)
def _swallow(line,e):
    # the real line comes from the exception's traceback; the number typed at each call site is only a fallback
    # (21 of the 53 typed numbers had drifted after edits, so the run summary pointed at the wrong lines)
    tb=getattr(e,'__traceback__',None); ln=tb.tb_lineno if tb is not None else line
    x=SWALLOWED.setdefault(ln,[0,type(e).__name__,str(e)[:120]]); x[0]+=1
# ---------- RUN STOP (user 29-Nov-2026, reliability): an input that was FOUND but could not be read (open / locked / damaged file,
#            renamed sheet or column) would give wrong numbers -> the run stops with one clear message (file, sheet, step).
#            A file that is simply NOT THERE keeps its documented fallback. RunStop is a BaseException, so the many
#            `except Exception` handlers of the build steps cannot turn it back into a NOTE.
class RunStop(BaseException): pass
def stop_run(step, err=None, file=None, sheet=None, why=None):
    """Stop the run: step = what the script was doing, file / sheet = the input, err = the error caught, why = what it means."""
    p_=[f'step: {step}']
    if file: p_.append(f'file: {os.path.basename(str(file))}')
    if sheet: p_.append(f"sheet: '{sheet}'")
    if err is not None: p_.append(f'error: {type(err).__name__}: {str(err)[:200]}')
    raise RunStop(' | '.join(p_)+(f' - {why}' if why else ''))
def _run_stop_hook(t_, v_, tb_):
    if not issubclass(t_,RunStop): return sys.__excepthook__(t_,v_,tb_)
    import builtins, shutil
    g_=globals(); msg='RUN STOPPED - the numbers would be wrong: '+str(v_)
    builtins.print('#'*100+'\nERROR: '+msg+'\n  Close the file in Excel / check that sheet and its column headers, then run again.'
                   +'\n  NO output file was changed (the new files of this run are not used).\n'+'#'*100,flush=True)
    if g_.get('_QUIET'): g_['_QUIET'][0]=False
    ex_=['ERROR: '+msg,'No output file was changed (the new files of this run are not used).']
    try:
        if 'run_summary' in g_: g_['run_summary']('STOPPED',extra=ex_)
        elif g_.get('OUTDIR') and os.path.isdir(g_['OUTDIR']):   # stopped while the inputs were being found (before the summary code is loaded)
            with open(summary_path(),'a',encoding='utf-8') as h_: h_.write('--- RUN SUMMARY: STOPPED ---\n'+'\n'.join(ex_)+'\n\n')
    except Exception as e_: builtins.print(f'NOTE: run summary not written ({type(e_).__name__}: {e_})')
    if g_.get('ALIGN_MODE') and g_['ALIGN_MODE'][0]:      # step 1 stopped: its temporary folders go (step 2 never starts)
        for d_ in (g_.get('ROWS_CACHE_DIR'),g_.get('_ALIGN_TMP')):
            if d_: shutil.rmtree(d_,ignore_errors=True)
sys.excepthook=_run_stop_hook
warnings.filterwarnings('ignore')
import pandas as pd
import openpyxl as _oxl_pkg
# SPEED: openpyxl saves with zip level 6; level 1 writes the same .xlsx content ~2x faster (files ~10% larger, Excel opens them the same)
try:
    import openpyxl.writer.excel as _oxl_writer, zipfile as _zf
    class _FastZip(_zf.ZipFile):
        def __init__(self,*a,**k): k.setdefault('compresslevel',1); super().__init__(*a,**k)
    _oxl_writer.ZipFile=_FastZip
except Exception: pass
if not str(_oxl_pkg.__version__).startswith('3.1'):
    print(f'WARNING: the speed patches below were written for openpyxl 3.1.x (you have {_oxl_pkg.__version__}). If a file fails to open or save, run: pip install "openpyxl==3.1.5"',flush=True)
# SPEED: the same sheet of an input file was parsed 3 times per step (WSA planning sheets: extract_fast, _wsa_read, dashboard code).
# A read-only sheet read in full with values_only (every row, every column) is kept in memory the first time it is read to the end;
# later full reads and row ranges inside it are served from it. Same rows, same values; nothing is kept when a reader stops early,
# and the key holds the file's size + modified time, so a file saved during the run is read again.
import itertools as _it_
import openpyxl.worksheet._read_only as _oxl_ro
_RO_ROWS={}
_ro_orig_cbr=_oxl_ro.ReadOnlyWorksheet._cells_by_row
def _ro_cbr(self, min_col, min_row, max_col, max_row, values_only=False):
    try:
        fn=self.parent._archive.filename; st=os.stat(fn)
        key=(os.path.abspath(fn),st.st_size,st.st_mtime_ns,self.title,bool(self.parent.data_only))
        ok=bool(values_only) and min_col==1 and max_col is not None and max_col==self.max_column and max_row is not None and max_row==self.max_row
    except Exception: ok=False
    if not ok: return _ro_orig_cbr(self,min_col,min_row,max_col,max_row,values_only)
    rows=_RO_ROWS.get(key)
    if rows is not None:
        if (min_row or 1)==1 and max_row==self.max_row: return iter(rows)
        if (min_row or 1)>=1 and max_row<=len(rows): return iter(rows[(min_row or 1)-1:max_row])
        return _ro_orig_cbr(self,min_col,min_row,max_col,max_row,values_only)
    if (min_row or 1)!=1: return _ro_orig_cbr(self,min_col,min_row,max_col,max_row,values_only)
    def gen():
        buf=[]
        for r in _ro_orig_cbr(self,min_col,min_row,max_col,max_row,values_only):
            buf.append(r); yield r
        _RO_ROWS[key]=buf
    return gen()
_oxl_ro.ReadOnlyWorksheet._cells_by_row=_ro_cbr
# SPEED: when a workbook is opened read-only (to read values), only number formats are needed (to recognise dates).
# openpyxl normally rebuilds every font / fill / named style first - the WSA file has ~36,000 named styles, which took
# about 70% of the run time. Read-only loads now parse just the number formats; normal loads (copying formats) are unchanged.
import openpyxl.reader.excel as _oxl_reader
from openpyxl.styles.stylesheet import Stylesheet as _OxlStylesheet
from openpyxl.xml.functions import fromstring as _oxl_fromstring
_oxl_apply_full=_oxl_reader.apply_stylesheet
_STYLE_CACHE={}       # styles.xml parsed once per distinct content (every input file is opened several times per run)
def _oxl_apply_fast(archive, wb):
    if not getattr(wb,'_read_only',False): return _oxl_apply_full(archive, wb)
    try: raw=archive.read('xl/styles.xml')
    except KeyError: return wb
    ss=_STYLE_CACHE.get(raw)
    if ss is None:
        node=_oxl_fromstring(raw)
        for ch in list(node):
            if ch.tag.rsplit('}',1)[-1] not in ('numFmts','cellXfs'): node.remove(ch)
        ss=_STYLE_CACHE[raw]=_OxlStylesheet.from_tree(node)
    wb._cell_styles=ss.cell_styles; wb._number_formats=ss.number_formats; wb._date_formats=ss.date_formats
    wb._timedelta_formats=ss.timedelta_formats; wb._alignments=ss.alignments; wb._protections=ss.protections
    return wb
_oxl_reader.apply_stylesheet=_oxl_apply_fast
# SPEED: assigning a Font / Fill / Border / Alignment to a cell hashes the style object every time (openpyxl serialises all its
# fields) - about 40% of the run time. The same object is assigned thousands of times, so its index in the workbook's style table
# is remembered. The cache is dropped whenever the table is rebuilt; the style table and the saved file stay identical.
from openpyxl.utils.indexed_list import IndexedList as _OxlIndexedList
def _oxl_il_add(self, value):
    d=self._dict; c=self.__dict__.get('_idc')
    if c is None or c[0] is not d: c=self.__dict__['_idc']=(d,{})
    hit=c[1].get(id(value))
    if hit is not None and hit[0] is value: return hit[1]
    self.append(value); idx=self._dict[value]; c[1][id(value)]=(value,idx)
    return idx
_OxlIndexedList.add=_oxl_il_add
# SPEED: the script builds the same Font / PatternFill / Alignment / Border / Side again for every cell. Identical arguments now give
# the SAME object (these objects are never changed after they are made), so the style table lookup above hits its cache and
# openpyxl does not rebuild and hash thousands of identical objects. The saved files are identical.
import openpyxl.styles as _oxl_styles
def _oxl_memo_style(cls):
    cache={}
    def make(*a, **k):
        try:
            key=(a,tuple(sorted(k.items()))); hit=cache.get(key)
        except TypeError: return cls(*a, **k)          # an unhashable argument: build normally
        if hit is None: hit=cache[key]=cls(*a, **k)
        return hit
    make.__name__=cls.__name__
    return make
for _n_ in ('Font','PatternFill','Alignment','Border','Side'): setattr(_oxl_styles,_n_,_oxl_memo_style(getattr(_oxl_styles,_n_)))
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference
from collections import Counter

# =================================================================
#  CONFIG  —  change these numbers if you want different rules
# =================================================================
# Target days, ALERT 'under N days', safety stock and look-ahead = each material's TRANSIT LEAD TIME (`tgt_days`, user rule Nov 2026);
# a production line's threshold = the longest lead time of its materials (LINE_LT). Only the fallback lead times below are numbers.
LEAD_TIME_RM    = 49     # days from order to plant for raw materials when the WSA file has no ETD history (used for planned order release)
LEAD_TIME_CSPM  = 14     # days from order to plant for packaging / consumables
def lt_of(b):
    """Transit lead time (days) of a material: Settings TRANSIT LEAD TIME 'Your lead time', else median ETD -> plant days of its WSA deliveries, else Settings lead time RM / packaging."""
    return max(1,int(b.get('lt_used') or (LEAD_TIME_CSPM if b.get('count_stock') else LEAD_TIME_RM) or 1))
def tgt_days(lt):
    """Days threshold of a material = its transit lead time (user rule, Nov 2026: Settings rows 6-19 'change all values to transit
       lead time'): target days, ALERT 'under N days' / 'below N days from', safety stock days and look-ahead all use it."""
    return max(1,int(lt or LEAD_TIME_RM or 1))
def usage_parts(P, lt, k0=0):
    """The parts of Usage/Day (user 1-Dec-2026 "to calc usage/day, what calculation you need, I want that next to usage/day"): n = window
       days (= transit lead time, days k0 .. k0 + n - 1), days = production days in it (plan > 0), tot = plan need in it (module plan x usage
       per module, BOM unit), ud = tot / days (None = no production). ONE calculation: `usage_day` returns its ud."""
    n=max(1,int(lt or LEAD_TIME_RM or 1)); nz=[v for v in list(P or [])[k0:k0+n] if v>0]
    return dict(k0=k0,n=n,days=len(nz),tot=float(sum(nz)),ud=(sum(nz)/len(nz)) if nz else None)
NO_OEM_LINES={'L1','L2','L3','L4'}     # USA Lines 1-4 = the plant without the OEM lines (Imperial, Runergy); Action List + the 4b_Status_L1-4 scenario
SCEN_L14=[False]                       # True = the 4b_Status_L1-4 pass (user 2-Dec-2026): module plan of USA Lines 1-4 only (`plan_line_ok`, `ppc_plan_sheet`) and NO JW stock at the OEM (`build_daily_stock`); everything else = the main logic
def plan_wo_oem(b):
    """Module plan of a material per day WITHOUT the OEM lines (USA Lines 1-4 only): ONE rule for the Action List and 4_Status (user 2-Dec-2026)."""
    nd_=len(b.get('plan') or []); p_=[0.0]*nd_
    for (cu_,ln_),arr_ in (b.get('cust_line') or {}).items():
        if ln_ and _line_key(ln_) in NO_OEM_LINES:
            for k in range(min(nd_,len(arr_))): p_[k]+=arr_[k]
    return p_
def usage_day(P, lt, k0=0):
    """Usage/Day (user rule, Nov 2026: 'only Usage/Day and Inv. Days'): average plan usage per production day (plan > 0) over the
       material's transit lead time, days k0 .. k0 + lt - 1. None = no production in that window. Inv. Days = stock / Usage/Day."""
    return usage_parts(P,lt,k0)['ud']
# SAFETY STOCK / REORDER POINT (user 28-Nov-2026, option A 'service level', replaces 'safety stock = lead time of usage' everywhere):
#   SS = z(service level of the ABC x XYZ class) x sqrt(LT x sd_day^2 + Usage/Day^2 x sd_LT^2) ; ROP = Usage/Day x LT + SS
SS_SL={'AX':98,'AY':97,'AZ':95,'BX':95,'BY':95,'BZ':92,'CX':90,'CY':90,'CZ':90,'PM':90}   # service level % per class - Settings table SAFETY STOCK
SS_LT_SD_PCT=25                     # lead-time variation (% of lead time) when the WSA history has < 2 deliveries - Settings row
INPUT_MAX_AGE_DAYS=2                # input check (validate_inputs): WARNING when an input file was saved more than 2 days ago - Settings row 'Input file max age (days)' / --max-age N
SS_STATS={}                         # material code -> dict(cv = daily demand variation, sd_lt = lead-time std days, n_lt, cls = 'AX'..'PM')
def demand_cv(P, lt, k0=0):
    """Variation of daily usage (std / mean) over the same window and days as usage_day (production days of the lead time)."""
    n=max(1,int(lt or LEAD_TIME_RM or 1)); nz=[v for v in list(P or [])[k0:k0+n] if v>0]
    if len(nz)<2: return 0.0
    m=sum(nz)/len(nz); return (sum((v-m)**2 for v in nz)/len(nz))**0.5/m
def ss_rop(code, need, lt):
    """Safety stock + reorder point of a material: ONE function for MRP Daily, Material Status, RM Issues, 4_Status, 2_WSA.
       need = Usage/Day of the row, lt = its transit lead time. Returns dict(ss, rop, sl, z, cls, sd_d, sd_lt)."""
    from statistics import NormalDist
    s=SS_STATS.get(str(code or '').upper()) or {}; d=float(need or 0.0); L=tgt_days(lt)
    cls=s.get('cls') or 'CZ'; sl=float(SS_SL.get(cls) or SS_SL.get('CZ') or 90)
    z=NormalDist().inv_cdf(min(99.9,max(50.0,sl))/100)
    sd_d=float(s.get('cv') or 0.0)*d
    sd_lt=s.get('sd_lt') if s.get('sd_lt') is not None else L*SS_LT_SD_PCT/100
    ss=z*(L*sd_d**2+(d*float(sd_lt))**2)**0.5 if d>0 else 0.0
    return dict(ss=ss,rop=d*L+ss,sl=sl,z=z,cls=cls,sd_d=sd_d,sd_lt=float(sd_lt))
def ss_xl(code, lt):
    """The constants of ss_rop for an Excel formula (ALERT (formulas), MRP Daily): z, daily-usage variation, lead-time std days."""
    s=SS_STATS.get(str(code or '').upper()) or {}; q=ss_rop(code,1.0,lt)
    return dict(z=q['z'],cv=float(s.get('cv') or 0.0),sd=q['sd_lt'])

# materials treated as UNLIMITED stock (never short, left out of shortage planning)
UNLIMITED_CODES = {'PMPKM00000338','PMPKM00000523'}   # material codes
UNLIMITED_WORDS = ('plastic bag',)                     # or any material whose description contains these words

# other codes of the SAME material in another pack / unit to count for an MRP material:  {code: (MRP code, factor)}
# factor = how many MRP units one unit of the code is.  Example:  PACK_FACTORS = {'RMBUS00000032': ('RMBUS00000047', 1)}
PACK_FACTORS    = {}
_PACK_FACTORS_SCRIPT=dict(PACK_FACTORS)    # kept: the Settings SUBSTITUTES (all lines) are added on top, they do not wipe these

PLAN_WSA_LINES_ONLY = False   # True = count only MIS plan rows of lines USA* with OEM Category WSA (old rule)
# EASIER: change these in the 'Settings' sheet of 1_MRP (or copy that sheet into your MRP.xlsx) - it overrides the values above.
SETTINGS_SRC=[None]
ABC_A_PCT=80; ABC_B_PCT=95          # ABC cut-offs (% of value)
XYZ_X=0.25; XYZ_Y=0.5               # XYZ cut-offs (coefficient of variation of weekly demand)
ABC_HORIZON=90                      # days of requirement used for the ABC value
SHORT_HORIZON=60                    # days the shortage vs target is measured over
DEMAND_HORIZON=None                 # No Demand rule: days ahead in which a material must have demand (production requirement / BOM demand / daily target); None = the shortage horizon above
SHORT_LEAD=20; LONG_LEAD=75         # Inbound: days between ETD and plant date outside which a delivery is flagged
ALERT_HORIZON=112                   # look-ahead (days) of 'below lead time later' / Why / RM Issues (112 = 16 weeks) - Settings row
RISK_DAYS=5                         # risk order of every dashboard: after the first day below 1, the first day the cover is below this many days - Settings row
DASH_STEP2=14                       # dashboard colours (1_MRP dark): 2nd step ends at this cover (days); 1st step = 1 .. COV_RED_DAYS - Settings row
DASH_BLUE1=14                       # dashboard colours: 1st blue = lead time .. lead time + this many days - Settings row
DASH_BLUE2=39                       # dashboard colours: 2nd blue ends at lead time + this many days - Settings row
DASH_MIN_LT=14                      # dashboard colours: a lead time under this counts as this many days - Settings row
def HZW(): return f'{max(1,round(ALERT_HORIZON/7))} weeks'     # '16 weeks' in the texts follows ALERT_HORIZON
RELEASE_WINDOW=7                    # 'RELEASE ORDER' when an order is due within this many days
RESCHED_OUT_X=3                     # 'RESCHEDULE OUT' when stock is more than this many times the target with more arriving
SET_CUSTSUP=[]; CUSTSUP_ROWS=[]; SUBS_LINES=[]; SUBS_ISSUES=[]         # Customer Supplier / Vendor Priority rules read from the Settings sheet (if filled there)
LINE_RANK={}       # line key -> rank for all materials (Settings 'Line ranking', row 'All materials'); empty = closest to stopping first
LINE_RANK_MAT={}   # material (code / name / description as typed) -> {line key: rank}  (Settings 'Line ranking', one row per material)
DCR_OF={}          # '-DCR' code -> the material its stock is counted on (user 1-Dec-2026 'count -dcr'; same unit only)
ADDED_MATS=[]      # materials added because the plan needs them but the MIS Daily Dashboard does not list them: (code, name, module type)
TGT_CELL={}        # line key -> Settings cell of its daily target (Calc Target formulas point at it)
IT_STATUS_ONLY=False  # in transit = only PPC In_Transit lines whose STATUS is 'IN-TRANSIT' (not at origin / at port / delivered / partly received ...)
def it_ok(r):
    return (not IT_STATUS_ONLY) or (len(r)>22 and it_status_group(r[22])=='In transit')
MIS_PATH_=[None]   # the MIS file of this run (batch split of glass stock)
ALLOC_IT={}        # (material, line) -> in-transit quantity from suppliers that line may use (Customer Supplier)
PROJECT_OF={}      # your customer -> 'Project Name' (Settings MIS LINK table, if you add that column)
PROJ_COL=[None]
def project_of(cu):
    """Project Name of a customer (MIS LINK table): exact name, else via its MIS customer, else the closest spelling
       (e.g. 'Clenera Crimson' in the plan = 'Cleanera Crimson' in the table); else the customer name itself."""
    import difflib
    k=_norm(cu)
    if k in PROJECT_OF: return PROJECT_OF[k]
    L_=next((v for k2,v in LINKS.items() if _norm(k2)==k),None) or {}
    if _norm(L_.get('mis')) in PROJECT_OF: return PROJECT_OF[_norm(L_.get('mis'))]
    m=difflib.get_close_matches(k,list(PROJECT_OF),n=1,cutoff=0.85)
    return PROJECT_OF[m[0]] if m else cu
SUP_CODE={'KB':'KIBING','KN':'KIBING','FL':'FLAT','XY':'XINYI','XI':'XINYI'}   # Stock Count supplier code -> vendor name
STOCK_EST_MAIN={}  # 4b_Status_L1-4 pass only: STOCK_EST of the main run (the count roll-forward uses the SAME usage per day = what happened to the plant stock, all lines)
STOCK_EST={}       # code -> SAP stock, count, count date, usage / receipts since, estimated stock today (Stock Check sheet)
COUNTED_RM={}      # raw material -> physical count used instead of MIS MB52 (your Stock Count)
SDG={}             # material -> {(type, source, source code): qty, uom, factor} (Action List source columns, RM / PM Status)
AL_VAL={}          # (material, Action List header) -> value written on the Action List (MRP by Line / status sheets copy it)
AL_ORDER_=[]; COLS_=[]   # Action List order / columns of this run (Materials Status)
AL_COPY=[]         # (header, Action List column) copied into MRP by Line
IT_TODAY_HEAD='In transit today (total qty, PPC In_Transit)'   # Action List column; MRP by Line + Action List formulas find it by this name
PLAN_LINE_ROWS={}  # (material, line key) -> Calc Plan row of that line's plan (MRP by Line formulas)
CALC_LAYOUT=[[],{}]  # Calc Target rows / Calc Plan rows of this run (Action List formulas point at them)
PHYS_DATE={}       # material -> 'Physical Count Date' (Stock Count in MRP.xlsx, column with that header)
PHYS_COUNT={}      # material -> 'Physical Count Qty_BOM' (column G of Stock Count in MRP.xlsx, count in the BOM unit), for RM / PM Status
VALUES_ONLY=True   # True = every sheet holds plain values (fast file); False = live formulas (Stock Data -> Action List -> ...)
ADVICE_ISSUES=[]   # Check-sheet issues found while building Substitute Advice (e.g. MIS JB Type vs MIS BOM)
BATCH_SUP={}       # batch supplier code (2nd-3rd character of the SAP batch, e.g. 1JU0369004 -> JU) -> supplier name, from Settings
BATCH_SEEN={}      # code -> dict(mats=set, guess=name) found in MB52 this run (written to Settings for you to name)
MOD_SHORT={}       # MIS BOM name -> short module name (e.g. G12R 3.2, M10R EPEP)
LINE_DISP={}       # line key -> line name as in your Production Plan (without 'USA ')
LINE_ORD={}        # line key -> sort order (Line 1..4 first)
UCMAP={}           # (MIS customer, line) -> {your customer: modules} - customer shares in your own customer names
CUST_TARGET_DEFAULT=[('Pepper Solar Farm LLC','L1',3000,'No'),('Lucky 7 Solar Farm LLC','L2',3000,'No'),('Clenera Crimson','L3',3600,'No'),
                     ('SB Energy G12R','L4',3600,'No'),('Clenera Snowflake','OEM',4000,'Yes')]       # from your PPC 'Usage' sheet
CUSTOMER_TARGETS=True   # True = daily need from the customer daily targets (your PPC Usage way)
CUST_TARGET=[]     # [(customer, line, modules per day, OEM 'Yes'/'No')] - Settings 'CUSTOMER DAILY TARGET'; empty -> CUST_TARGET_DEFAULT
EFF_TARGET={}      # LINE_TARGET + lines without a Settings target at their highest planned day
LINE_TODAY={}      # production line key -> day index of its first production day from the run date (for the daily-target need)
LINE_TARGET={}     # production line key -> (label, modules per day) from Settings 'USA Line N Production Plan Daily Target'
SHARED_MATS=[]     # materials used by 2+ lines this run: (name, description, code, [lines]) - listed on the Settings sheet
LINES_SEEN=[]      # production line names found in this run (to list them on the Settings sheet)
# =================================================================

# =================================================================
#  STATUS RULES  -  the ONLY place statuses are decided. Every sheet (Action List, Today, Planner, MRP by Line,
#  Line Run Days, Supplier Coverage, e-mails) calls these, so a material has one status everywhere.
# =================================================================
STATUS_ORDER  = {'CRITICAL':0,'AT RISK':1,'WATCH':2,'OK':3,'NO DEMAND':4}
STATUS_FILL   = {'CRITICAL':'FFC7CE','AT RISK':'FFEB9C','WATCH':'FFF2CC','OK':'C6EFCE','NO DEMAND':'EDEDED'}
STATUS_FONT   = {'CRITICAL':'9C0006','AT RISK':'9C5700','WATCH':'7F6000','OK':'006100','NO DEMAND':'595959'}
def material_status(cov, td, below=None, lead=None):
    """cov = cover_days() result (days to run-out: stock only, + in transit, + in transit + Open PO);
       td = this material's target days = its transit lead time (`tgt_days`);
       below = first day projected stock falls under the target (day index) ; lead = lead time used for the material."""
    if cov[2]<td: return 'CRITICAL'
    if cov[1]<td: return 'AT RISK'
    if lead and cov[2]<lead: return 'AT RISK'       # runs out inside its supply lead time even with Open PO: only expediting can save it
    if cov[0]<td: return 'WATCH'
    if below is not None and below<=(lead or LEAD_TIME_RM)+14: return 'WATCH'
    return 'OK'

