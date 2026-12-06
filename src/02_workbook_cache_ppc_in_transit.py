# ---------- read-only workbook cache: each input workbook / sheet is parsed once per run (big speed-up) ----------
_WB_CACHE={}
class _CachedSheet:
    def __init__(self,rows,title): self._rows=rows; self.title=title; self.max_row=len(rows); self.max_column=max((len(r) for r in rows),default=0)
    def iter_rows(self,min_row=1,max_row=None,min_col=1,max_col=None,values_only=True):
        for r in self._rows[(min_row or 1)-1:max_row]:
            yield r[(min_col or 1)-1:max_col] if (max_col or (min_col or 1)>1) else r

USER_MB52=[None]   # SAP MB52 stock: the PPC file's 'MB52' sheet (user 20-Nov-2026), else your MB52*.xlsx; MIS MB52 only gives the extra columns (plant name, final code, key, company, categories)
USER_MB52_SHEET=[None]   # sheet of USER_MB52 that holds the MB52 lines (None = first sheet of MB52.xlsx)
def ppc_mb52_sheet(p):
    """'MB52' sheet of the PPC file when its header has Plant / Material / Unrestricted, else None."""
    try:
        w=load_workbook(p,read_only=True,data_only=True); n_=next((n for n in w.sheetnames if n.strip().lower()=='mb52'),None)
        if not n_: return None
        h=next(w[n_].iter_rows(max_row=1,values_only=True)); hl=[str(x or '').strip().lower() for x in h]
        return n_ if {'plant','material','unrestricted'}<=set(hl) else None
    except Exception as _e_: _swallow(0,_e_); return None
def _is_mis_file(p):
    try: return 'Standard BOM' in set(_sheetnames(p))
    except Exception as _e_: _swallow(253,_e_); return False
def find_user_mb52(folders):
    """Newest MB52*.xlsx in the folders whose first sheet has Plant / Material / Unrestricted (not the MIS file)."""
    best=[]
    for fo in folders:
        for f in glob.glob(os.path.join(fo,'*.xlsx')):
            bn=os.path.basename(f)
            if bn.startswith('~$') or 'mb52' not in bn.lower() or 'dashboard' in bn.lower(): continue
            try:
                w=load_workbook(f,read_only=True,data_only=True); h=next(w[w.sheetnames[0]].iter_rows(max_row=1,values_only=True))
                hl=[str(x or '').strip().lower() for x in h]
                if {'plant','material','unrestricted'}<=set(hl): best.append((os.path.getmtime(f),f))
            except Exception as _e_: _swallow(265,_e_); continue
    return max(best)[1] if best else None
MB52_HDR=('Plant','Name 1','Material','Batch','Storage Location','Material Description','Unrestricted','Base Unit of Measure','Descr. of Storage Loc.','Blocked',
          'Material Group','Material Type','Quality Inspection','Plant Master.Plant Name','Total Stock','Final Material Code','Dashboard Key','Company',
          'Comman Name Cat.1','Comman Name Cat.2')
def ppc_common_rows():
    """PPC 'Common Name' sheet (user 5-Dec-2026 rule 10: item names / categories come from PPC, not the MIS sheet of the same name)."""
    p_=PPC_SRC[0]
    if not p_: return []
    w_=_wb_ro_raw(p_)
    rows=[tuple(r) for r in w_._wb['Common Name'].iter_rows(values_only=True)] if 'Common Name' in w_.sheetnames else []
    have={str(r[0]).strip().upper() for r in rows[1:] if r and r[0]}; add=[]       # a '-DCR' code the PPC sheet does not list but the PPC file USES (MB52 / Count / Usage_BOM / In_Transit): NAME + categories of its base code (display only; stock / plan stay separate, 4-Dec-2026)
    used=set()
    for sn_ in ('MB52','Count',UPM_NAME,'In_Transit'):
        if sn_ in w_.sheetnames:
            for r in w_._wb[sn_].iter_rows(values_only=True):
                for v in r:
                    if isinstance(v,str) and v.upper().endswith('-DCR') and ' ' not in v.strip(): used.add(v.strip().upper())
    base={str(r[0]).strip().upper():r for r in rows[1:] if r and r[0]}
    for c in sorted(used):
        if c not in have and c[:-4] in base: add.append((c,)+tuple(base[c[:-4]][1:])); have.add(c)
    return rows+add
def user_mb52_rows(mis_rows, wbc):
    """Your MB52 in the 20-column MB52 layout the readers use (user 5-Dec-2026 rule 10: the MIS MB52 is NOT read). Your file gives Plant ... Quality
       Inspection (columns found by header); Final Material Code = the material, Plant Master.Plant Name / Company = `MAIN_PLANT` (the PPC MB52 has no
       Plant Master), Dashboard Key = 'plant-material', Comman Name Cat.1 / Cat.2 = PPC Common Name columns E / F; Total Stock = Unrestricted + Quality Inspection."""
    hdr=list(MB52_HDR); cat={}
    for r in ppc_common_rows()[1:]:
        if r and r[0] and len(r)>4: cat.setdefault(str(r[0]).strip(),(r[3],r[4]))
    uw=load_workbook(USER_MB52[0],read_only=True,data_only=True); us=uw[USER_MB52_SHEET[0] or uw.sheetnames[0]]
    urows=list(us.iter_rows(values_only=True)); uh=[str(x or '').strip().lower() for x in urows[0]]
    want=['plant','name 1','material','batch','storage location','material description','unrestricted','base unit of measure',
          'descr. of storage loc.','blocked','material group','material type','quality inspection']
    ix=[uh.index(w) if w in uh else None for w in want]
    num=lambda v: float(v) if isinstance(v,(int,float)) and not isinstance(v,bool) else (float(str(v).replace(',','')) if str(v or '').replace(',','').replace('.','',1).lstrip('-').isdigit() else 0.0)
    out=[tuple(hdr)]; pcnt=__import__('collections').Counter(str(r[ix[0]] or '').strip().split('.')[0] for r in urows[1:] if r and ix[0] is not None and ix[0]<len(r) and ix[2] is not None and ix[2]<len(r) and r[ix[2]])
    main_pc=pcnt.most_common(1)[0][0] if pcnt else None; other_={}      # the plant with most lines = the planner's plant; another plant in the sheet is NOT counted (as before: not in MIS Plant Master)
    for r in urows[1:]:
        if not r or all(v in (None,'') for v in r): continue
        v=[(r[j] if j is not None and j<len(r) else None) for j in ix]
        if not v[2]: continue
        for k_ in (6,9,12): v[k_]=num(v[k_])
        pc=str(v[0] or '').strip().split('.')[0]; m=str(v[2]).strip()
        pn=MAIN_PLANT if pc==main_pc else (str(v[1] or pc)); f_=m; c1,c2=cat.get(f_,(None,None))
        if pc!=main_pc: other_[pn]=other_.get(pn,0)+1
        try: v[0]=int(pc)
        except ValueError: pass
        row=v+[pn,v[6]+v[12],f_,f"{pn}-{f_}",pn,c1,c2]
        out.append(tuple(row+[None]*(len(hdr)-len(row))))
    print(f"Stock (MB52) read from: {os.path.basename(USER_MB52[0])}"+(f" sheet '{USER_MB52_SHEET[0]}'" if USER_MB52_SHEET[0] else '')+f" - {len(out)-1} lines (the MIS MB52 is not read - user 5-Dec-2026, rule 10)",flush=True)
    if other_: print(f"WARNING: PPC MB52 has lines of another plant than {main_pc} - NOT counted as stock: "+', '.join(f'{k} {n} line(s)' for k,n in other_.items()),flush=True)
    return out

# ---------- UNIT = YOUR BOM UNIT (user 26-Nov-2026): every quantity is converted to the PPC BOM 'UoM' where it ENTERS ----------
UNIT_SYN={'EA':'PC','NOS':'PC','PCS':'PC','LITER':'L','LITRE':'L','LTR':'L','ROLL':'ROL','RL':'ROL','DRUM':'DR','DRUMS':'DR'}   # same unit, other spelling (answers 3-5)
UNIT_T={}          # loaded once: bom = code -> your BOM unit (as written), fac = (code, unit) -> [(supplier code, factor)] (PPC Count), sap = code -> SAP unit
UNIT_LOG={}        # (source, code, unit, BOM unit, supplier code, factor, how) -> [lines, qty in, qty out]  (Check: every converted line)
UNIT_NONE={}       # (source, code, unit, BOM unit) -> [lines, qty]  (Check 'UNIT ?': no conversion known, LEFT OUT of the numbers)
def _usyn(u):
    u=' '.join(str(u if u is not None else '').split()).upper()
    return '' if u in ('','NONE','-') else UNIT_SYN.get(u,u)
def _unit_tables():
    """Your BOM unit per code (PPC 'BOM' UoM) and the conversions of the PPC 'Count' sheet: a row whose Base Unit differs from its
       BOM UOM gives 'Quantity' = BOM units per base unit for (code, base unit, Supplier Code), e.g. RTV 006 DR -> KG: HU 270, DOW 250;
       laser labels BOX -> PC 1,000. SAP unit per code = MB52 Base Unit (PPC MB52 sheet, else MIS MB52), MIS Common Name, PPC Count."""
    if UNIT_T: return UNIT_T
    UNIT_T.update(bom={},fac={},sap={})
    if not PPC_SRC[0]: return UNIT_T
    try:
        w=_wb_ro_raw(PPC_SRC[0])
        upm_l_=upm_rows(PPC_SRC[0])
        for d in upm_l_:
            u=' '.join(str(d.get('UoM') or '').split()).upper()
            if _usyn(u): UNIT_T['bom'].setdefault(str(d['Component']).strip(),u)
        rows=[list(r) for r in _count_main_table(w).iter_rows(values_only=True)] if 'Count' in w.sheetnames else []
        hi=next((i for i,r in enumerate(rows[:10]) if r and str(r[0] or '').strip()=='Material'),None)
        if hi is not None:
            hl=[_hnorm(x) for x in rows[hi]]; ix=lambda k: hl.index(k) if k in hl else None
            iu,ib,iq,isc=ix('base unit of measure'),ix('bom uom'),ix('quantity'),ix('supplier code')
            g=lambda r,i: r[i] if i is not None and i<len(r) else None
            for r in rows[hi+1:]:
                c=str(g(r,0) or '').strip(); f=g(r,iq)
                if not c: continue
                if _usyn(g(r,iu)): UNIT_T['sap'].setdefault(('count',c),_usyn(g(r,iu)))
                if not isinstance(f,(int,float)) or isinstance(f,bool) or f<=0 or _usyn(g(r,iu))==_usyn(g(r,ib)): continue
                L=UNIT_T['fac'].setdefault((c,_usyn(g(r,iu)),_usyn(g(r,ib))),[]); sc=str(g(r,isc) or '').strip().upper()
                if all(s_!=sc for s_,_ in L): L.append((sc,float(f)))
        for p_,sn_ in ((PPC_SRC[0],'MB52'),(PPC_SRC[0],'Common Name')):
            if not p_ or sn_ not in _sheetnames(p_): continue
            w_=load_workbook(p_,read_only=True,data_only=True); rr=list(w_[sn_].iter_rows(values_only=True)); w_.close()   # raw (not yet relabelled) units
            if not rr: continue
            hl=[_hnorm(x) for x in rr[0]]
            im,iu=(hl.index('material') if 'material' in hl else (0 if sn_=='Common Name' else None)),(hl.index('base unit of measure') if 'base unit of measure' in hl else (hl.index('uom') if 'uom' in hl else None))
            if im is None or iu is None: continue
            for r in rr[1:]:
                if r and len(r)>max(im,iu) and r[im] and _usyn(r[iu]): UNIT_T['sap'].setdefault(str(r[im]).strip(),_usyn(r[iu]))
        # roll -> metre (user 5-Dec-2026, RMTAP00000037: 27 ROL in MB52, BOM unit M, no Count row = left out): a code counted in metres whose SAP unit is a roll gets
        # the roll length of its BOM description ('...tape 20mm*500m' = 500 M per ROL); a PPC Count 'Quantity' for the same unit pair always wins
        rl_=re.compile(r'[*xX\u00d7]\s*(\d+(?:\.\d+)?)\s*M(?:TR|ETERS?)?\b')
        for d in upm_l_:
            c=str(d['Component']).strip(); ub=_usyn(d.get('UoM')); su=UNIT_T['sap'].get(c) or UNIT_T['sap'].get(('count',c))
            m_=rl_.search(' '.join(str(d.get('Component desciption') or d.get('Description') or '').upper().split()))
            if ub=='M' and su in ('ROL','ROLL','RL') and m_ and float(m_.group(1))>0 and (c,su,ub) not in UNIT_T['fac']: UNIT_T['fac'][(c,su,ub)]=[('',float(m_.group(1)))]
    except Exception as _e_:            # half-loaded unit tables = quantities in the wrong unit or left out ('UNIT ?')
        stop_run('reading the units (PPC BOM UoM, PPC Count conversions, MB52 / MIS units)',_e_,file=PPC_SRC[0],sheet='BOM / Count / MB52')
    return UNIT_T
def bom_unit(code):
    """Your BOM unit of a code (PPC BOM 'UoM', as written), '' = not in your BOM (the SAP unit stays, e.g. RMALF00000131 SET)."""
    return _unit_tables()['bom'].get(str(code or '').strip(),'')
def sap_unit(code):
    T=_unit_tables(); c=str(code or '').strip()
    return T['sap'].get(c) or T['sap'].get(('count',c)) or ''
def _sup_pick(sup, opts):
    """Which supplier's conversion: one supplier = it; else the supplier code in the batch ('1HU096320K' -> HU), the supplier
       code / name ('SHANGHAI HUITIAN ...' -> HU, word starts with the code); unknown = the MAIN supplier (first PPC Count row, answer 9)."""
    if len(opts)==1: return opts[0]+('only',)
    s=str(sup or '').strip().upper(); codes=[c for c,_ in opts if c]
    hit=[c for c in codes if c==s]
    if not hit and s and ' ' not in s and re.search(r'\d',s) and len(s)>=6:       # an SAP batch
        mk=None
        try: mk=str(batch_make(s) or '').upper()
        except Exception as _e_: _swallow(0,_e_)
        hit=[c for c in codes if c==mk] or [c for c in codes if s[1:1+len(c)]==c or s[:len(c)]==c]
    if not hit and s:
        ws=[w for w in re.split(r'[^A-Z0-9]+',SUPPLIER_ALIAS.get(s,s)) if w]
        hit=[c for c in codes if len(c)>=2 and any(w.startswith(c) for w in ws)]
    if hit:
        c=max(hit,key=len); return next(o for o in opts if o[0]==c)+('supplier',)
    return opts[0]+('main supplier (supplier not known)',)
def to_bom(code, qty, unit=None, sup=None, src='', log=True):
    """ONE conversion of a quantity into YOUR BOM unit (user 26-Nov-2026, 'UNIT = YOUR BOM UNIT'). unit = the unit the quantity is in
       (None = the SAP unit of the code); sup = supplier code / name / SAP batch. Same unit or a synonym (EA = NOS = PC, LITER = L) = unchanged;
       other unit = x the PPC Count 'Quantity' of (code, unit, supplier); no conversion known = None (line LEFT OUT, Check 'UNIT ?')."""
    if not isinstance(qty,(int,float)) or isinstance(qty,bool): return qty
    c0=str(code or '').strip(); c=c0; b=bom_unit(c)
    u=_usyn(unit) if unit not in (None,'') else (sap_unit(c0) or sap_unit(c))
    if not b or not u or u==_usyn(b): return qty
    opts=_unit_tables()['fac'].get((c,u,_usyn(b)))
    if not opts:
        if log: e=UNIT_NONE.setdefault((src,c,u,b),[0,0.0]); e[0]+=1; e[1]+=float(qty)
        return None
    sc,f,how=_sup_pick(sup,opts)
    if log: e=UNIT_LOG.setdefault((src,c,u,b,sc,f,how),[0,0.0,0.0]); e[0]+=1; e[1]+=float(qty); e[2]+=float(qty)*f
    return float(qty)*f
# sheet -> (code column, [(qty column, its unit column or None = SAP unit)], supplier / batch column, unit columns to relabel) by header name
UNIT_SHEETS={'MB52':('material',[('total stock','base unit of measure'),('unrestricted','base unit of measure'),('blocked','base unit of measure'),
                                 ('quality inspection','base unit of measure')],'batch',['base unit of measure']),
             'Total Plan Req':('standard bom.material code',[('standard bom.bom','standard bom.uom'),('total requirement','standard bom.uom')],None,['standard bom.uom']),
             'Standard BOM':('material code',[('bom','uom')],None,['uom']),
             'Common Name':('material code',[],None,['uom']),
             'RM Status for OEM JW':('material code',[(k,'uom') for k in ('usa','usa warehouse','jw wsa to oem','usa depot')],'make',['uom']),
             'PR':('material',[('quantity requested','unit of measure'),('quantity ordered','unit of measure')],'name of supplier',['unit of measure']),
             'PO':('material',[('order quantity','order unit'),('still to be delivered (qty)','order unit'),('still to be invoiced (qty)','order unit'),
                               ('quantity in sku','stockkeeping unit')],'supplier/supplying plant',['order unit','stockkeeping unit']),
             'GR':('material',[('qty in unit of entry','unit of entry'),('quantity','base unit of measure|unit of entry'),('qty in order unit','order unit')],'batch',
                   ['unit of entry','base unit of measure','order unit'])}   # new GR layout (user 30-Nov-2026): 'Quantity' in 'Unit of Entry'
def _unit_rows(name, rows, src):
    """Rows of an input sheet with every quantity in YOUR BOM unit (UNIT_SHEETS; header = first row) and the unit cells relabelled."""
    sp=UNIT_SHEETS.get(name)
    if not sp or not rows or not _unit_tables()['bom']: return rows
    hl=[_hnorm(x) for x in rows[0]]; ix=lambda k: next((hl.index(a) for a in k.split('|') if a in hl),None) if k else None   # 'a|b' = first header found
    ic,isp=ix(sp[0]),ix(sp[2]); qs=[(ix(a),ix(b)) for a,b in sp[1]]; qs=[(a,b) for a,b in qs if a is not None]; rl=[ix(k) for k in sp[3] if ix(k) is not None]
    if ic is None: return rows
    out=[rows[0]]
    for r in rows[1:]:
        c=str((r[ic] if r and ic<len(r) else None) or '').strip()
        b=bom_unit(c) if c else ''
        if not b: out.append(r); continue
        r=list(r)
        uu=lambda u: (r[u] if u is not None and u<len(r) else None) or None; sp_=r[isp] if isp is not None and isp<len(r) else None
        isn=lambda v: isinstance(v,(int,float)) and not isinstance(v,bool)
        if any(a<len(r) and isn(r[a]) and r[a] for a,_ in qs):   # Check: each line once, with its MAIN quantity (MB52 = Total Stock = Unrestricted + QI)
            a0,u0=qs[0]; to_bom(c,(r[a0] if a0<len(r) and isn(r[a0]) else 0.0),uu(u0),sp_,f'{src} {name}')
        for a,u in qs:                                   # a quantity with no known conversion becomes None = left out (answer 10)
            if a<len(r) and isn(r[a]) and r[a]: r[a]=to_bom(c,r[a],uu(u),sp_,f'{src} {name}',log=False)
        for j in rl:                                     # every quantity of the row is now in your BOM unit
            if j<len(r): r[j]=b
        out.append(tuple(r))
    return out
MIS_STUB={'Total Plan Req':[('Date','Plant','Customer','Value','BOM Name','JB Type','Watt','Identify Name','Total MW','Standard BOM.Sr. no.','Standard BOM.Material Code',
                              'Standard BOM.Material Description','Standard BOM.BOM','Standard BOM.UOM','Total Requirement','Common Name.Common Name','Month-Year','OA No.',
                              'OEM Category','Match','Dashboard Key','Company')],
          'RM Status for OEM JW':[('Make','Material Code','Material type','Material description','UOM','USA','USA (Inv. In Days)','USA Warehouse','Warehouse (Inv. In Days)_3',
                                   'USA ARIZONA','USA ARIZONA (Inv. In Days)','JW WSA to OEM','JW WSA to OEM (Inv. In Days)','USA Depot','USA Depot (Inv. In Days)','Match','Replace Material Code')],
          'Daily Dashboard':None}      # None = built from PPC `ppc_dashboard_rows`
MIS_PPC_SHEETS=('In Transit','Common Name','MB52','Total Plan Req','RM Status for OEM JW','Daily Dashboard')   # sheets the readers still ask the MIS file for: served from PPC / empty (rule 10), never read from MIS
MIS_NONE='(no MIS file - PPC only)'   # carrier of the PPC-served sheets when the folder has no MIS file (user 6-Dec-2026: MIS optional)
class _CachedWB:
    def __init__(self,path):
        self._s={}; self._path=path
        if path==MIS_NONE: self._wb=None; self.sheetnames=[]; self._mis=True       # no MIS file: same PPC sheets, no Standard BOM (BOM comparison skipped)
        else:
            self._wb=load_workbook(path,read_only=True,data_only=True); self.sheetnames=list(self._wb.sheetnames)
            self._mis='Standard BOM' in self.sheetnames      # the MIS file (same test as `_is_mis_file`, from the names in hand: that one reopens the workbook through this cache)
        if self._mis: self.sheetnames+=[n for n in MIS_PPC_SHEETS if n not in self.sheetnames]
    def __getitem__(self,name):
        if name not in self._s and self._mis and name in MIS_PPC_SHEETS:
            if name in MIS_STUB: rows=ppc_dashboard_rows() if name=='Daily Dashboard' else list(MIS_STUB[name])    # MIS plan / JW / dashboard are NOT read: header-only sheet / PPC list
            elif name=='In Transit':                                                  # PPC In_Transit (user 5-Dec-2026, rule 10)
                rows=ppc_it_raw()
                if rows: rows=normalize_in_transit(ppc_it_rows(rows),self)            # fixed column layout + checked material code
            elif name=='Common Name': rows=ppc_common_rows()                          # item names / categories = PPC 'Common Name'
            else:
                if not USER_MB52[0]: stop_run('reading the stock',file=PPC_SRC[0] or self._path,sheet='MB52',why="no stock found: the PPC workbook has no 'MB52' sheet (Plant / Material / Unrestricted) and there is no MB52.xlsx - the MIS MB52 is not used (rule 10)")
                rows=user_mb52_rows(None,self)                                        # stock = YOUR MB52 (PPC sheet)
            if name in UNIT_SHEETS and rows: rows=_unit_rows(name,rows,'MIS' if not (name=='MB52' and USER_MB52[0]) else 'SAP')   # quantities in YOUR BOM unit (user 26-Nov-2026)
            self._s[name]=_CachedSheet(rows,name)
        if name not in self._s:
            if name not in self.sheetnames:          # a sheet missing from an input file: warn once and carry on with no rows
                if self._wb is None: self._s[name]=_CachedSheet([],name); return self._s[name]     # no MIS file: Standard BOM = empty, no NOTE (one NOTE at the start)
                print(f"NOTE: sheet '{name}' not found in {os.path.basename(self._path)} - that part is skipped")
                self._s[name]=_CachedSheet([],name); return self._s[name]
            rows=[tuple(r) for r in self._wb[name].iter_rows(values_only=True)]
            if name in UNIT_SHEETS and rows:                 # quantities in YOUR BOM unit (user 26-Nov-2026)
                if self._mis: rows=_unit_rows(name,rows,'MIS')                       # MIS 'Standard BOM'
                elif PPC_SRC[0] and os.path.abspath(self._path)==os.path.abspath(PPC_SRC[0]): rows=_unit_rows(name,rows,'PPC')
            self._s[name]=_CachedSheet(rows,name)
        return self._s[name]
    def __contains__(self,name): return name in self.sheetnames
PPC_IT_NOTE=[False]
LT_RCV=[]          # PPC In_Transit lines with RECEIPT evidence this run (PPC GRN > 0 or SAP GR posted) -> lead time log (`lt_log_update`, src/12)
LT_TRACE={}        # (invoice, PO, description) -> traced material code (`normalize_in_transit`), so the log uses the same code as in transit
PPC_NODATE=[]      # read_ppc_in_transit: pending lines with no arrival date (not counted)
def _ppc_it_date(ata2, ata, eta, has_ata2, has_ata):
    """Plant arrival date of a PPC In_Transit line - ONE rule for WSA column T and 1_MRP: Final ATA2 (PPC's date) only when Final AtA
       holds a date too (PPC fills ATA2 with the file date when AtA is blank - user, 21-Nov-2026, answer 1c), else Revised ETA Port + 5;
       None = no arrival date: the line is NOT counted until a date is entered."""
    a_=_date_cell(ata) if has_ata else None
    if a_ is not None or not has_ata:
        a2_=_date_cell(ata2) if has_ata2 else None
        if a2_ is not None: return a2_
        if a_ is not None: return a_
    e_=_date_cell(eta)
    return (e_+pd.Timedelta(days=5)) if e_ is not None else None
PPC_IT_NEED=('ETD','ETA','BL#','AtA')
def _ppc_it_missing(etd, eta, eta_b, hbl, mbl, ata, has):
    """User, 21-Nov-2026: "a row counts as in transit only with enough information: ETD, ETA, shipping documents, ATA". ONE rule for
       WSA column T and 1_MRP: a pending line needs an ETD date, an ETA date (Revised ETA Port, else ETA as Per Booking), a BL#
       (HBLNo. or MBL: 6+ letters / digits with 4+ digits) and a Final AtA date. Returns the missing fields ([] = counted).
       has = the fields whose column exists on the sheet: a column missing from the sheet is not checked (WARNING once)."""
    m=[]
    if 'ETD' in has and _date_cell(etd) is None: m.append('ETD')
    if 'ETA' in has and _date_cell(eta) is None and _date_cell(eta_b) is None: m.append('ETA')
    if 'BL#' in has and not (_bl_set(hbl) or _bl_set(mbl)): m.append('BL#')
    if 'AtA' in has and _date_cell(ata) is None: m.append('AtA')
    return m
PPC_IT_COLWARN=[False]
def _ppc_it_has(iETD, iE, iEB, iHB, iMB, iA):
    """Which completeness fields can be checked on this sheet (column found); WARNING once for a missing one."""
    has=[k for k,ok in (('ETD',iETD is not None),('ETA',iE is not None or iEB is not None),('BL#',iHB is not None or iMB is not None),('AtA',iA is not None)) if ok]
    if len(has)<len(PPC_IT_NEED) and not PPC_IT_COLWARN[0]:
        PPC_IT_COLWARN[0]=True
        print(f"WARNING: PPC In_Transit has no column for {', '.join(k for k in PPC_IT_NEED if k not in has)} - that field is not checked "
              "(a line needs ETD + ETA + BL# + Final AtA to count as in transit)",flush=True)
    return has
def _ppc_nodate_txt(desc, inv, q, miss=None):
    try: q_=f"{float(q):,.0f}"
    except Exception: q_=str(q)
    return f"{' '.join(str(desc or '').split())[:40]} inv {inv} qty {q_}"+(f" (no {' / '.join(miss)})" if miss else '')
GR_OFF_PO={}       # (PO, MIS code, supplier) -> qty `gr_in_stock` took off PPC In_Transit (MIS unit) = in stock; `read_pr_po` keeps it off the open PO too (user 3-Dec-2026)
GR_DOUBLE=[None]   # (user 29-Nov-2026 '5 A') PPC In_Transit quantities left out because SAP GR is already in the MB52 stock: list of texts
_GR_IDX=[None]
GR_INV_HEADS=('Invoice Number','Invoice No','Invoice No.','Invoice','Reference','Ref. Doc. No.','Reference Document')   # = INPUT_SPEC GR row (one list)
def _inv_ids(v):
    """Invoice numbers in one cell, each without spaces / hyphens / dots, upper case (user 3-Dec-2026: SAP GR 'HTWRE20261113-20' = MIS
       'HT-WRE-20261113-20'; '81118801-1/-2' = '81118801-1/81118801-2'). Split on / , ; & +; a short part '-2' / '2' after a part with a hyphen
       takes that part's prefix ('81118801-1/-2' -> 81118801-1, 81118801-2). Excel number 81117083.0 = 81117083."""
    s_=str(v if v is not None else '').strip()
    if re.fullmatch(r'\d+\.0',s_): s_=s_[:-2]
    out=[]; p0=None
    for p_ in (x.strip() for x in re.split(r'[/,;&+]',s_)):
        if not p_: continue
        if p0 and '-' in p0 and re.fullmatch(r'-?\d{1,3}',p_): p_=p0[:p0.rfind('-')]+'-'+p_.lstrip('-')
        elif p0 is None: p0=p_
        k_=re.sub(r'[^0-9A-Z]','',p_.upper())
        if k_ and k_ not in out: out.append(k_)
    if len(out)>1 and any(len(k_)<6 for k_ in out):                      # 'INV/26-27/02638' = ONE invoice number, not 3 (a short part would join unrelated invoices)
        out=[re.sub(r'[^0-9A-Z]','',s_.upper())]
    return out
def _inv_key(v):
    """Invoice key for matching = the sorted invoice numbers of the cell (`_inv_ids`) joined by '/'; two keys match when they share one number."""
    return '/'.join(sorted(_inv_ids(v)))
GR_REV_MVT={'102','122','162'}   # SAP movement types that take a receipt back (reversal / return to vendor) = minus (DEFAULT)
def gr_cols(hl):
    """PPC GR sheet columns, ONE rule for every GR reader (old + new layout, user 30-Nov-2026): (material, posting date, quantity,
       sign function). Quantity = 'Qty in unit of entry', else 'Quantity' (new layout, in 'Unit of Entry'). Sign: Debit/Credit 'H' = minus;
       no such column -> Movement Type 102 / 122 / 162 = minus; neither -> the quantity's own sign. None when a column is missing."""
    ix=lambda *ns: next((hl.index(n) for n in ns if n in hl),None)
    iM,iD,iQ=ix('material'),ix('posting date'),ix('qty in unit of entry','quantity'); iH,iT=ix('debit/credit ind'),ix('movement type')
    if None in (iM,iD,iQ): return None
    def sign(r,q):
        if iH is not None: return abs(q)*(-1.0 if str((r[iH] if iH<len(r) else '') or '').strip().upper()=='H' else 1.0)
        if iT is not None:
            t_=str((r[iT] if iT<len(r) else '') or '').strip()
            t_=t_[:-2] if t_.endswith('.0') else t_
            if t_ in GR_REV_MVT: return -abs(q)
        return q
    return iM,iD,iQ,sign
def _gr_double_index():
    """PPC GR sheet -> {(invoice, SAP material): net qty posted on / before the MB52 date} + the materials with a PPC count (main table)
       + the alias of this run. The ONE use of the GR sheet in a calculation (user 29-Nov-2026 '5 A'); else GR stays reference only.
       Posting Date via `_any_date` (Excel serial / text too); sign: 'H' = minus when the Debit/Credit column is there, else the qty's own sign."""
    if _GR_IDX[0] is not None: return _GR_IDX[0]
    idx={}; cnt={}; inv_col=None; idd={}
    try: mb_=file_data_date(USER_MB52[0]) if USER_MB52[0] else None
    except NameError: mb_=None
    mb_=mb_ or base_d0()
    try:
        w=wb_ro(PPC_SRC[0]) if PPC_SRC[0] else None
        n_=next((n for n in w.sheetnames if n.strip().lower()=='gr'),None) if w else None
        rows=list(w[n_].iter_rows(values_only=True)) if n_ else []
    except Exception as ex_: stop_run('reading SAP GR for the double-count check (PPC GR)',ex_,file=PPC_SRC[0],sheet='GR')
    if rows:
        hl=[' '.join(str(x or '').split()).lower() for x in rows[0]]
        inv_col=next((hl.index(h.lower()) for h in GR_INV_HEADS if h.lower() in hl),None)
        gc_=gr_cols(hl); iM,iD,iQ,sg_=gc_ if gc_ else (None,None,None,None)
        if inv_col is None or gc_ is None:
            print(f"WARNING: PPC GR sheet has no invoice ({' / '.join(GR_INV_HEADS)}) / Material / Posting Date / quantity column - the SAP GR double-count check is NOT done this run",flush=True)
        else:
            for r in rows[1:]:
                if not r or len(r)<=max(inv_col,iM,iD,iQ): continue
                k_=(_inv_key(r[inv_col]),str(r[iM] or '').strip().upper()); q_=_num_cell(r[iQ]); d_=_any_date(r[iD])
                if not k_[0] or not k_[1] or not q_ or d_ is None: continue
                q_=sg_(r,q_); idd.setdefault(k_,[]).append((d_,q_))           # every posting (the MIS PPC GRN is matched on all of them, `_gr_unseen`)
        try:
            cr=list(_count_main_table(w).iter_rows(values_only=True)) if (w and 'Count' in w.sheetnames) else []
            h1=next((i for i,r in enumerate(cr) if r and str(r[0] or '').strip()=='Material'),None)
            if h1 is not None:
                hc=[' '.join(str(x or '').split()).lower() for x in cr[h1]]
                iq=hc.index('physical count qty_bom') if 'physical count qty_bom' in hc else None
                icd=hc.index('count date') if 'count date' in hc else None
                for r in cr[h1+1:]:
                    if r and r[0] not in (None,'') and iq is not None and iq<len(r) and isinstance(r[iq],(int,float)) and not isinstance(r[iq],bool):
                        c_=str(r[0]).strip().upper(); d_=_any_date(r[icd]) if icd is not None and icd<len(r) else None   # counted material -> its latest count date
                        cnt[c_]=max(cnt.get(c_) or d_,d_) if d_ is not None else cnt.get(c_)
        except Exception as ex_: stop_run('reading the PPC Count for the double-count check',ex_,file=PPC_SRC[0],sheet='Count')
    root,uns,mroot=_gr_unseen(idd)
    for k_,ps_ in uns.items():                         # net SAP GR on / before the MB52 date that MIS does not show yet (posted after the MB52 date = not in the stock yet)
        t_=sum(u_ for d_,q_,u_ in ps_ if d_<=mb_)
        if abs(t_)>1e-9: idx[k_]=t_
    _GR_IDX[0]=(idx,cnt,mb_,uns,root,mroot); return _GR_IDX[0]
def _mis_grn_index():
    """PPC In_Transit (`it_src`) -> {(invoice key, Final RM Code): 'PPC GRN'} = the receipts MIS already shows (taken off its 'Final Pending Qty.')."""
    out={}
    try:
        rows=ppc_it_raw()                                                    # the RAW PPC In_Transit sheet (units = SAP Unit of Entry): wb_ro's 'In Transit' is built FROM this check
    except Exception as ex_: stop_run('reading PPC In_Transit (PPC GRN) for the SAP GR double-count check',ex_,file=it_src(),sheet='In_Transit')
    hi=next((i for i,r in enumerate(rows[:30]) if r and {'Invoice Number','PPC GRN'}<={str(x or '').strip() for x in r}),None)
    if hi is None: return out
    h=[str(x or '').strip() for x in rows[hi]]; iV,iG=h.index('Invoice Number'),h.index('PPC GRN')
    iC=[h.index(n) for n in ('Final RM Code','RM Code') if n in h]
    for r in rows[hi+1:]:
        if not r or len(r)<=max([iV,iG]+iC): continue
        g_=_num_cell(r[iG]); k_=_inv_key(r[iV]); c_=next((str(r[i] or '').strip().upper() for i in iC if r[i]),'')
        if g_ and g_>0 and k_ and c_: out[(k_,c_)]=out.get((k_,c_),0.0)+g_
    return out
def _gr_unseen(idd):
    """SAP GR not yet in MIS (user 3-Dec-2026, 333 glass invoice 81118798: SAP GR 3,420 on 28-Nov = MIS PPC GRN 3,420, SAP GR 9,180 on 02-Dec not in MIS yet).
       GR keys and MIS keys that share an invoice number (same material) = one group; the group's MIS PPC GRN covers its OLDEST SAP postings first, the
       rest is 'unseen' (MIS shows it still pending). Returns (root = {(invoice number, material): group}, {GR key: [(date, qty, unseen qty)]},
       groups that hold a PPC In_Transit line).
       ONE rule for in transit (`gr_in_stock`) and the count roll-forward (`gr_unseen_part` -> `sap_gr_since_count`)."""
    mis_=_mis_grn_index(); par={}
    def fnd(x):
        while par.setdefault(x,x)!=x: par[x]=par[par[x]]; x=par[x]
        return x
    def uni(k_):
        ids_=[(i_,k_[1]) for i_ in k_[0].split('/') if i_]
        for a_ in ids_[1:]: par[fnd(a_)]=fnd(ids_[0])
        if ids_: fnd(ids_[0])
    for k_ in list(idd)+list(mis_): uni(k_)
    root={x:fnd(x) for x in list(par)}
    seen={}
    for k_,g_ in mis_.items():
        i_=k_[0].split('/')[0]
        if (i_,k_[1]) in root: r_=root[(i_,k_[1])]; seen[r_]=seen.get(r_,0.0)+g_
    grp={}
    for k_,ps_ in idd.items():
        for d_,q_ in ps_: grp.setdefault(root[(k_[0].split('/')[0],k_[1])],[]).append((d_,q_,k_))
    uns={}
    for r_,ps_ in grp.items():
        left_=seen.get(r_,0.0)
        for d_,q_,k_ in sorted(ps_,key=lambda t_:t_[0]):     # oldest posting first = the one MIS already shows
            c_=min(max(q_,0.0),max(left_,0.0)); left_-=c_
            uns.setdefault(k_,[]).append((d_,q_,q_-c_))
    return root,uns,{root[(k_[0].split('/')[0],k_[1])] for k_ in mis_ if k_[0]}
def gr_unseen_part(invoice, code, date):
    """Share (0..1) of the SAP GR postings of this invoice + SAP material on this date that PPC In_Transit does not show yet (`_gr_unseen`);
       None = no MIS line of this material shares an invoice number with it (caller keeps its own rule)."""
    if not PPC_SRC[0]: return None
    k_=(_inv_key(invoice),str(code or '').strip().upper())
    if not k_[0] or not k_[1]: return None
    idx,cnt,mb_,uns,root,mroot=_gr_double_index()
    if root.get((k_[0].split('/')[0],k_[1])) not in mroot: return None
    ps_=[(q_,u_) for d_,q_,u_ in uns.get(k_,[]) if pd.Timestamp(d_).normalize()==pd.Timestamp(date).normalize()]
    q_=sum(p_[0] for p_ in ps_)
    return (sum(p_[1] for p_ in ps_)/q_) if abs(q_)>1e-9 else 1.0
def gr_in_stock(invoice, codes, qty, used):
    """Option A (user 29-Nov-2026): the part of a pending in-transit line (PPC In_Transit since 30-Nov-2026) that SAP already posted (PPC GR: same invoice + material,
       Posting Date on / before the MB52 date) is IN the MB52 stock -> counted twice -> taken off in transit. Only the posted qty leaves
       (a partial GR keeps the rest); one GR qty is used once over the lines of that invoice + material (`used` = per reader, sheet order).
       A counted material (its PPC code in the PPC Count): only the SAP GR posted AFTER its count date leaves (user 1-Dec-2026 'Count + SAP GR':
       the count roll-forward adds that receipt, `sap_gr_since_count`); a GR before the count date stays (open point). ONE rule for 1_MRP
       (`ppc_it_rows`) and 2_WSA (`read_ppc_in_transit`).
       Returns (qty to take off, NOTE text) or (0, None)."""
    if not PPC_SRC[0] or not _inv_key(invoice) or not qty or qty<=0: return 0.0,None
    idx,cnt,mb_,uns,root,mroot=_gr_double_index()
    if not idx: return 0.0,None
    cs=[str(c).strip().upper() for c in codes if c and str(c).strip()]
    cd_=next((cnt[c] for c in cs if c in cnt),False)  # counted material (raw PPC code; the run's alias is not built yet when In_Transit is read)
    if cd_ is None: return 0.0,None                    # counted, no count date: receipt not in its stock
    iv_=_inv_key(invoice)
    for c in cs:
        rs_={root[(i_,c)] for i_ in iv_.split('/') if (i_,c) in root}                  # the invoice group(s) of this line (`_gr_unseen`)
        ks_=[g_ for g_ in uns if g_[1]==c and root.get((g_[0].split('/')[0],c)) in rs_]
        if not ks_: continue
        k_=(tuple(sorted(map(str,rs_))),c)                                              # one pool per invoice group: its qty is used once
        tot_=sum(u_ for g_ in ks_ for d,q,u_ in uns[g_] if d<=mb_ and (cd_ is False or d>pd.Timestamp(cd_)))   # SAP GR MIS does not show yet; counted: after the count date only
        left_=tot_-used.get(k_,0.0)
        if left_<=1e-9: continue
        t_=min(float(qty),left_); used[k_]=used.get(k_,0.0)+t_
        return t_,f"invoice {invoice} {c} {t_:,.0f} of {qty:,.0f} (SAP GR on / before MB52 {mb_:%d-%b}"+(f", after the count {pd.Timestamp(cd_):%d-%b})" if cd_ else ')')
    return 0.0,None
def gr_double_note():
    """One NOTE (run summary) with the quantities taken off by `gr_in_stock`."""
    if GR_DOUBLE[0]: print(f"NOTE: {len(GR_DOUBLE[0])} PPC In_Transit line(s) reduced - SAP GR already posted, so the MB52 stock holds that part (user 29-Nov-2026 '5 A'): "
                           +'; '.join(GR_DOUBLE[0][:10])+(' ...' if len(GR_DOUBLE[0])>10 else ''),flush=True)
def it_src():
    """The file with the in-transit sheet = your PPC workbook (sheet 'In_Transit'; user 5-Dec-2026 rule 10 'All calculations must come from ppc only';
       was the PPC 'In_Transit' 30-Nov..5-Dec-2026). ONE source for 1_MRP (`ppc_it_rows`) and 2_WSA (`ppc_arrivals`)."""
    return PPC_SRC[0]
def ppc_it_raw():
    """Raw rows of the PPC In_Transit sheet ([] = no PPC file / no such sheet: no in transit + WARNING once). The PPC 'In_Transit' sheet is NOT read."""
    p_=PPC_SRC[0]
    if not p_: return []
    w_=_wb_ro_raw(p_); sn_=_it_sheet(w_.sheetnames)
    if sn_ is None:
        if not PPC_IT_NOTE[0]: print(f"WARNING: NO IN TRANSIT this run - {os.path.basename(p_)} has no sheet 'In_Transit' (in transit = PPC In_Transit only)",flush=True)
        PPC_IT_NOTE[0]=True; return []
    return [tuple(r) for r in w_._wb[sn_].iter_rows(values_only=True)]
def ppc_it_rows(mis_rows):
    """User 30-Nov-2026: in transit = the PPC 'In_Transit' sheet (same columns as the PPC In_Transit it replaces). Every reader of
       that sheet (1_MRP projection, ALERT, dashboards, email, Check, In Transit Status, glass split by BL#) gets its rows after the
       SAME rules as WSA column T (`read_ppc_in_transit`): date 'Final AtA' = `_ppc_it_date` (Final ATA2 only when Final AtA has a
       date, else Revised ETA Port + 5; no date = line left out); 'Final Pending Qty.' blank = Final Qty. - PPC GRN; a pending line
       needs ETD + ETA + BL# + Final AtA; SAP GR already in MB52 taken off (`gr_in_stock`). PPC In_Transit is NOT read any more."""
    p_=it_src(); sn=_it_sheet(wb_ro(p_).sheetnames) if p_ else 'In_Transit'; raw=[]; empty=0
    for r in mis_rows or []:
        if not any(v not in (None,'') for v in r):
            empty+=1
            if empty>(500 if raw else 2000): break
            continue
        empty=0; raw.append(tuple(r))
    hi=next((k for k,r in enumerate(raw[:30]) if sum(k_ in {_hnorm(v) for v in r} for k_ in IT_HDR_KEYS)>=2),None)
    if hi is None and raw:              # the sheet has rows but no header the script knows (renamed / moved header row)
        stop_run('reading in transit (PPC In_Transit)',file=p_,sheet=sn,why=f'no header row found in the first 30 rows (needs 2+ of: {", ".join(sorted(IT_HDR_KEYS))})')
    if hi is None:
        if not PPC_IT_NOTE[0]:
            PPC_IT_NOTE[0]=True
            print(f"WARNING: NO IN TRANSIT this run - {os.path.basename(p_ or 'PPC')} sheet 'In_Transit' has no rows (in transit = PPC In_Transit only)",flush=True)
        return [tuple(mis_rows[0])] if mis_rows else []
    hdr=[str(h).strip() if h is not None else '' for h in raw[hi]]; hn=[_hnorm(h) for h in hdr]
    ix=lambda *ns: next((hn.index(n) for n in ns if n in hn),None)
    iA2,iA,iQ,iFQ,iG,iE=ix('final ata2'),ix('final ata'),ix('final pending qty.','final pending qty'),ix('final qty.'),ix('ppc grn'),ix('revised eta port')
    out=[tuple(hdr)]
    iDs,iInv=ix('description'),ix('invoice number'); nod_=[]; iFC,iRC=ix('final rm code'),ix('rm code'); gr_used_={}; GR_OFF_PO.clear()
    iPO_,iSu_=ix('po'),ix('supplier name')
    iETD,iEB,iHB,iMB=ix('etd'),ix('eta as per booking'),ix('hblno.','hbl no.','hbl'),ix('mbl'); has_=_ppc_it_has(iETD,iE,iEB,iHB,iMB,iA)
    LT_RCV.clear()
    def lt_seen_(ev_):                                   # receipt evidence -> lead time log (raw Final AtA = the actual arrival once received)
        LT_RCV.append(dict(inv=str(g_(iInv) or '').strip(),po=str(g_(iPO_) or '').strip(),desc=' '.join(str(g_(iDs) or '').split()),
                           code=str(g_(iFC) or g_(iRC) or '').strip().upper(),sup=' '.join(str(g_(iSu_) or '').split()),
                           etd=_date_cell(g_(iETD)),ata=ata0_,ev=ev_))
    for r in raw[hi+1:]:
        r=list(r)+[None]*max(0,len(hdr)-len(r))
        g_=lambda i_: r[i_] if i_ is not None else None
        ata0_=_date_cell(g_(iA)) if iA is not None else None; grn_=_num_cell(g_(iG)) if iG is not None else None
        if grn_ and grn_>0: lt_seen_('PPC GRN')
        d_=_ppc_it_date(g_(iA2),g_(iA),g_(iE),iA2 is not None,iA is not None)    # = read_ppc_in_transit (WSA column T)
        mi_=_ppc_it_missing(g_(iETD),g_(iE),g_(iEB),g_(iHB),g_(iMB),g_(iA),has_)   # raw cells, before Final AtA is overwritten below
        if iA is not None: r[iA]=d_.to_pydatetime() if d_ is not None else None
        if iQ is not None:                                   # quantity: Final Pending Qty., else Final Qty. - PPC GRN (text numbers read; else 0)
            q_=_num_cell(r[iQ])
            if q_ is None:
                fq=_num_cell(r[iFQ]) if iFQ is not None else None; gr=_num_cell(r[iG]) if iG is not None else None
                q_=(fq or 0.0)-(gr or 0.0)
            r[iQ]=q_
        if iQ is not None and (_num_cell(r[iQ]) or 0)>0:                       # pending: needs ETD + ETA + BL# + Final AtA (user, 21-Nov-2026)
            if mi_ or (d_ is None and iA is not None):
                nod_.append(_ppc_nodate_txt(g_(iDs),g_(iInv),r[iQ],mi_ or ['arrival date'])); continue
            tq_,gx_=gr_in_stock(g_(iInv),[g_(i_) for i_ in (iFC,iRC)],_num_cell(r[iQ]),gr_used_)   # SAP GR already in MB52 = counted twice (user 29-Nov-2026 '5 A')
            if gx_:
                if not (grn_ and grn_>0): lt_seen_('SAP GR')
                if GR_DOUBLE[0] is None: GR_DOUBLE[0]=[]
                GR_DOUBLE[0].append(gx_); r[iQ]=_num_cell(r[iQ])-tq_
                k_=(g_(iPO_),str(g_(iFC) or g_(iRC) or '').strip(),' '.join(str(g_(iSu_) or '').split()))   # PO + code + supplier: the PO sheet may not have this GR yet (`read_pr_po`)
                GR_OFF_PO[k_]=GR_OFF_PO.get(k_,0.0)+tq_
                if r[iQ]<=1e-6: continue
        out.append(tuple(r))
    if not PPC_IT_NOTE[0]:
        PPC_IT_NOTE[0]=True
        print(f"IN TRANSIT = {os.path.basename(p_ or 'PPC')} sheet '{sn}' ONLY ({len(out)-1} lines; user 5-Dec-2026, rule 10)",flush=True)
        gr_double_note()
        if nod_: print(f"NOTE: {len(nod_)} PPC In_Transit line(s) with a pending qty are NOT counted as in transit - a line needs ETD + ETA + BL# + Final AtA "
                       "(user, 21-Nov-2026): "+'; '.join(nod_[:10])+(' ...' if len(nod_)>10 else ''),flush=True)
    return out
# ---------- PPC In_Transit: column layout by header name, and the material code checked against the shipment description ----------
IT_CANON=['GID','Supplier Name','Invoice Number','Product Name','Description','HSN','PO','Qty','Unit Rate','Invoice value','BOOKING NO','LINE',
          'VESSEL / VOY','inco','OF','Cust','TPT','POL','POD',"40'HQ","20'GP",'Total Cont','STATUS','HBLNo.','MBL','Containers','ETD','ATD',
          'ETA as Per Booking','Revised ETA Port','warehouse','RM Code','Final Qty.','PPC GRN','Final Pending Qty.','Final AtA',
          'PO Wise Material Desc.','PO and Unit Price Key','True/False','Final RM Code','GR. Date']
IT_FIX=[]          # shipments whose MIS Final RM Code was replaced by the traced material (WSA PO + BL#, description, supplier; listed on Check)
IT_NEED=('Supplier Name','Description','Final Pending Qty.','Final AtA','Final RM Code')   # missing = the run stops (normalize_in_transit)
IT_MISSING=[]      # In Transit headers not found in the MIS file this run (their column is read as blank - listed on Check)
_FRONT={'HTAR','ARC','FRONT'}; _BACK={'PRINTED','BACK'}
def _desc_keys(t):
    """Distinguishing features of a description: dimensions, thickness, HS frame height, roll length, front / back glass, GSM."""
    u=' '.join(str(t or '').upper().replace('\n',' ').split())
    u=re.sub(r'(\d+)\s+HS\b',r'\1HS',u)
    k={}
    k['hs']=set(re.findall(r'(\d+)HS',u))
    nums=set(re.findall(r'(?<![\d.])(\d{4})(?![\d.])',u)); k['dim']=nums
    th=set(re.findall(r'X\s*(\d+(?:\.\d+)?)\s*MM\b',u)) | set(re.findall(r'\b(\d+\.\d+)\s*MM\b',u))
    k['th']={str(float(x)) for x in th if float(x)<10}
    k['len']=set(re.findall(r'(\d+)\s*M\b(?!M)',u)) if 'TAPE' in u else set()     # roll length only tells tapes apart
    k['gsm']=set(re.findall(r'(\d+)\s*GSM',u))
    k['wd']=set()                                                       # cross-section of busbar / ribbon: '0.36*4 MM', '4 X 0.36MM', '5 X 0.36'
    for a_,b_ in re.findall(r'(\d+(?:\.\d+)?)\s*[X\*]\s*(\d+(?:\.\d+)?)\s*(?:MM|\b)',u):
        if float(a_)<20 and float(b_)<20: k['wd']|={str(float(a_)),str(float(b_))}
    w=set(re.split(r'[^A-Z0-9.]+',u))
    k['side']={'F'} if w&_FRONT else ({'B'} if w&_BACK else set())
    k['words']={x for x in w if len(x)>2 and not x.isdigit()}
    return k
def _desc_score(ship, cand):
    a,b=_desc_keys(ship),_desc_keys(cand); sc=0.0
    for f,wt in (('hs',3),('dim',2),('th',2),('len',2),('gsm',2),('side',3),('wd',3)):
        if a[f] and b[f]: sc+=wt*(len(a[f]&b[f])) - wt*(1 if not (a[f]&b[f]) else 0)*2
    sc+=0.2*len(a['words']&b['words'])
    return sc
def normalize_in_transit(rows, wbc):
    """1) Puts the In Transit columns in the usual order by their header names (MIS sometimes adds / removes a column).
       2) The material of each shipment is traced exactly like the PPC In Transit of the WSA / Inbound files (user rule, Nov 2026:
          'did you do the same with the MRP output'): your WSA sheet with this PO + BL# (HBLNo. / MBL) first, then description +
          supplier + RM Code against your BOM (map_in_transit). MIS 'Final RM Code' comes from the PO; it is replaced when another
          code clearly fits (e.g. EP304 0.50 mm on your EPE 420 sheet, 2272 glass on a 2376 PO, 35HS frame on a 30HS PO).
          Lines that are not BOM materials keep the MIS code. Every replacement is listed on the Check sheet (IT_FIX)."""
    hdr=[str(h).strip() if h is not None else '' for h in rows[0]]
    pos={h:i for i,h in enumerate(hdr) if h}
    npos={}                                                          # same header with other spaces / case ('Final Pending Qty' = 'Final Pending Qty.')
    for i,h in enumerate(hdr):
        if h: npos.setdefault(_hnorm(h).rstrip('.'),i)
    for h in IT_CANON:
        if h not in pos and _hnorm(h).rstrip('.') in npos and npos[_hnorm(h).rstrip('.')] not in pos.values(): pos[h]=npos[_hnorm(h).rstrip('.')]
    IT_MISSING[:]=[h for h in IT_CANON if h not in pos]
    need_=[h for h in IT_NEED if h in IT_MISSING]
    if need_ and len(rows)>1:            # a column the calculation reads is missing: its numbers would be blank / 0 for every shipment
        stop_run('reading in transit (column layout)',file=getattr(wbc,'_path',None) or it_src(),sheet='In Transit',
                 why=f"column(s) not found: {', '.join(need_)} (headers read: {', '.join(h for h in hdr if h)[:300]})")
    extra=[i for i,h in enumerate(hdr) if h and h not in IT_CANON]
    out=[tuple(IT_CANON+[hdr[i] for i in extra])]
    for r in rows[1:]:
        out.append(tuple([r[pos[h]] if (h in pos and pos[h]<len(r)) else None for h in IT_CANON]+[r[i] if i<len(r) else None for i in extra]))
    I_=IT_CANON.index; iR,iF,iD,iQ,iS,iPW,iPO,iHB,iMB,iInv,iUR=(I_(h) for h in ('RM Code','Final RM Code','Description','Final Pending Qty.','Supplier Name',
                                                                      'PO Wise Material Desc.','PO','HBLNo.','MBL','Invoice Number','Unit Rate'))
    up=lambda v: str(v or '').strip().upper()
    lines=[]
    for k,r in enumerate(out[1:],1):
        if not (r[iD] or r[iR] or r[iF]): continue
        lines.append(dict(k=k,final_code=up(r[iF]),rm_code=up(r[iR]),match='',po_codes=re.findall(r'\b(?:RM|PM|CS)[A-Z0-9]{6,}\b',up(r[iPW])),
                          description=' '.join(str(r[iD] or '').split()),qty=r[iQ] if isinstance(r[iQ],(int,float)) and not isinstance(r[iQ],bool) else 0,
                          po=r[iPO],bls=_bl_set(r[iHB])|_bl_set(r[iMB]),supplier=' '.join(str(r[iS] or '').split()),
                          invoice=r[iInv],price=_num_cell(r[iUR])))
    cat=in_transit_catalog(PPC_SRC[0],getattr(wbc,'_path',None) or MIS_PATH_[0])
    map_in_transit(lines,cat)
    IT_FIX.clear(); fixed=list(out); LT_TRACE.clear()
    for x in lines:
        c=x.get('code'); fc=str(out[x['k']][iF] or '').strip()
        if c: LT_TRACE[(str(x['invoice'] or '').strip(),str(x['po'] or '').strip(),x['description'])]=c
        if not c or c==x['final_code']: continue
        r=list(out[x['k']]); r[iF]=c; fixed[x['k']]=tuple(r)          # the traced material replaces the MIS code
        IT_FIX.append(dict(desc=x['description'][:80],shipped=c,mis=fc or '(blank)',qty=x['qty'],po=r[iPO],sup=r[iS],
                           cd_s=cat[c]['desc'],cd_m=(cat.get(up(fc)) or {}).get('desc',''),how=x.get('how') or ''))
    iFQ,iG=I_('Final Qty.'),I_('PPC GRN')
    for k in range(1,len(fixed)):                     # quantities (SAP unit of the traced material) -> YOUR BOM unit by the line's supplier
        r=list(fixed[k]); c=str(r[iF] or '').strip()
        if not c or not bom_unit(c): continue
        for j in (iQ,iFQ,iG):
            if isinstance(r[j],(int,float)) and not isinstance(r[j],bool) and r[j]: r[j]=to_bom(c,r[j],None,r[iS],'PPC In_Transit (1_MRP)',log=j==iQ)
        fixed[k]=tuple(r)
    return fixed

PPC_SRC=[None]     # PPC workbook (sheets 'Count' + 'BOM' + 'WSA_Arizona_OEM Prod Plan'): the ONLY source of physical stock counts; BOM and plan (else MRP.xlsx)
PP_HDR=('Date','Production Line','Wp','Customer','Qty','MW','Plant','Module Model')
def _cu_clean(x): return ' '.join(str(x or '').split())
def read_block_plan(ws):
    """PPC 'WSA_Arizona_OEM Prod Plan' (user 1-Dec-2026: WSA + OEM + Arizona lines in ONE sheet; Arizona ignored, `ppc_plan_sheet`): blocks side by side, one per production
       line (line name above the block, then Wp / Customer / Qty / MW), one row per date. A new header row starts a new set of blocks.
       The daily table ends where the dates stop going forward (the monthly MW summary under it is not plan).
       Returns [(date, line, wp, customer, qty, mw)] for every cell with a Qty and a customer name."""
    rows=[list(r) for r in ws.iter_rows(values_only=True)]
    out=[]; blocks=None; dcol=None; last=None
    for i,r in enumerate(rows):
        hl=[' '.join(str(x or '').split()).lower() for x in r]
        if 'customer' in hl and 'qty' in hl:                      # header row: one block per 'Customer' column
            above=rows[i-1] if i>0 else []; blocks=[]
            for j,h in enumerate(hl):
                if h!='customer': continue
                q=next((k for k in range(j+1,len(hl)) if hl[k]=='qty'),None)
                if q is None: continue
                w=j-1 if j>0 and hl[j-1] in ('wp','watt') else None
                m=q+1 if q+1<len(hl) and hl[q+1]=='mw' else None
                st=w if w is not None else j; ln=None
                for k in range(st,-1,-1):                          # line name: the nearest text above the block, at or left of its start
                    v=above[k] if k<len(above) else None
                    if isinstance(v,str) and v.strip(): ln=_cu_clean(v); break
                    if blocks and k<=blocks[-1]['end']: break             # do not take the previous block's name
                blocks.append(dict(line=ln,wp=w,cu=j,qty=q,mw=m,end=(m if m is not None else q)))
            dcol=None; last=None; continue
        if not blocks: continue
        if dcol is None:
            dcol=next((k for k,v in enumerate(r) if isinstance(v,(dt.datetime,dt.date))),None)
        d=r[dcol] if dcol is not None and dcol<len(r) else None
        if not isinstance(d,(dt.datetime,dt.date)): continue
        d=pd.Timestamp(d).normalize()
        if last is not None and d<=last: blocks=None; continue     # dates restart = end of the daily table (monthly summary below)
        last=d
        for b in blocks:
            if not b['line']: continue
            q=r[b['qty']] if b['qty']<len(r) else None
            if not isinstance(q,(int,float)) or isinstance(q,bool): continue
            g=lambda k: (r[k] if k is not None and k<len(r) else None)
            cu=g(b['cu'])
            if not isinstance(cu,str) or not cu.strip(): continue
            out.append((d,b['line'],g(b['wp']),_cu_clean(cu),float(q),g(b['mw'])))
    return out
PLAN_NOTE=[None]
def ppc_plan_name(names):
    """The PPC module-plan sheet: 'WSA_Arizona_OEM Prod Plan' (any sheet whose name holds 'Prod Plan'), None = not there."""
    return next((n for n in (names or []) if 'prod plan' in ' '.join(str(n).replace('_',' ').split()).lower()),None)
def _has_ppc_plan(names): return ppc_plan_name(names) is not None
def index_models(base):
    """MRP.xlsx 'Index' table 'Customer | OA | Module Model': plan customer (lower case) -> Module Model (BIN-...). The PPC plan sheet has
       no model (1-Dec-2026); the model links a plan customer to its Module Model. {} = no table."""
    if base is None or 'Index' not in base.sheetnames: return {}
    rows=[list(r) for r in base['Index'].iter_rows(values_only=True)]
    for i,r in enumerate(rows[:10]):
        hl=[' '.join(str(x or '').split()).lower() for x in r]
        if 'module model' not in hl: continue
        jm=hl.index('module model'); jc=max((j for j,h in enumerate(hl[:jm]) if h=='customer'),default=None)   # the Customer column of that table
        if jc is None: return {}
        return {_cu_clean(r2[jc]).lower():str(r2[jm]).strip() for r2 in rows[i+1:]
                if len(r2)>jm and r2[jc] and isinstance(r2[jm],str) and r2[jm].strip().upper().startswith('BIN')}
    return {}
def ppc_plan_sheet(ppc, base=None):
    """Module plan = PPC 'WSA_Arizona_OEM Prod Plan': EVERY line on it (USA Line 1-4, OEM lines Imperial / Runergy) counts
       (user 1-Dec-2026 "dont ignore OEM production plan"); Arizona lines = ignored (user 1-Dec-2026 "ignore Arizona plant"). Returned in the Production Plan layout
       (Date, Production Line, Wp, Customer, Qty, MW, Plant, Module Model); Module Model = MRP.xlsx 'Index' by customer (`index_models`)."""
    hit=getattr(ppc,'_pp_merged_l14' if SCEN_L14[0] else '_pp_merged',None)
    if hit is not None: return hit
    sn=ppc_plan_name(ppc.sheetnames); rows=read_block_plan(ppc[sn]); mdl=index_models(base)
    merged=[(d.to_pydatetime(),ln,wp,cu,q,(mw if isinstance(mw,(int,float)) and not isinstance(mw,bool) else (q*wp/1e6 if isinstance(wp,(int,float)) else None)),'USA',mdl.get(cu.lower()))
            for d,ln,wp,cu,q,mw in rows if not is_az_line(ln) and not (SCEN_L14[0] and _line_key(ln) not in NO_OEM_LINES)]     # Arizona plant ignored (user 1-Dec-2026); 4b_Status_L1-4 scenario: OEM lines out
    merged.sort(key=lambda r:(pd.Timestamp(r[0]),str(r[1])))
    tot={}
    for r in merged: tot[r[1]]=tot.get(r[1],0.0)+r[4]
    ds=[r[0] for r in merged]
    PLAN_NOTE[0]=(f"Module plan from PPC '{sn}' ({min(ds):%d-%b-%y} to {max(ds):%d-%b-%y}; every line counts, OEM included, Arizona ignored): "
                  +', '.join(f"{ln} {q:,.0f}" for ln,q in tot.items())+' modules') if merged else f"Module plan from PPC '{sn}': no rows with a quantity"
    print(PLAN_NOTE[0],flush=True)
    sh=_CachedSheet([PP_HDR]+[tuple(r) for r in merged],'Production Plan')
    try: setattr(ppc,'_pp_merged_l14' if SCEN_L14[0] else '_pp_merged',sh)
    except Exception as _e_: _swallow(503,_e_); pass
    return sh

class _RedirWB:
    """Your MRP.xlsx as the script sees it: 'BOM' and 'Stock Count' come from the PPC workbook ('BOM', 'Count'), all else from MRP.xlsx.
       When the PPC workbook has its plan sheet, 'Production Plan' = PPC 'WSA_Arizona_OEM Prod Plan' (see ppc_plan_sheet)."""
    MAP={'BOM':'BOM','Stock Count':'Count'}
    def __init__(self,base,ppc): self._b=base; self._p=ppc
    def _has_plan(self): return _has_ppc_plan(self._p.sheetnames)
    @property
    def sheetnames(self): return list(dict.fromkeys(list(self._b.sheetnames)+[k for k,v in self.MAP.items() if v in self._p.sheetnames]+(['Production Plan'] if self._has_plan() else [])))   # only sheets the PPC file has (its 'BOM' sheet is retired, 4-Dec-2026)
    def __contains__(self,n): return n in self.sheetnames
    def __getitem__(self,n):
        if n=='Production Plan' and self._has_plan(): return ppc_plan_sheet(self._p,self._b)
        if n=='Stock Count': return _count_main_table(self._p)
        return self._p[self.MAP[n]] if n in self.MAP else self._b[n]
    def __getattr__(self,a): return getattr(self._b,a)
_COUNT_MAIN={}
def _count_main_table(ppc):
    """PPC 'Count' = its MAIN table only (checker finding, 12-Nov-2026): the planner's sheet has a second small list further down
       (row 170: 'Material / Description / Stock', 24 packaging rows in STOCK units - rolls, not the BOM unit). Those rows were read as
       counts with Quantity = 1 and replaced the main rows: PET strapping 016 showed 1,399 KG instead of 1,512 rolls x 21.8 = 32,962 KG.
       Everything from a second header row (column A = 'Material' again) down is left out; a console NOTE says how many rows."""
    k=id(ppc)
    if k not in _COUNT_MAIN:
        sh=ppc['Count']; rows=[tuple(r) for r in sh.iter_rows(values_only=True)]
        isH=lambda r: bool(r) and str(r[0] or '').strip()=='Material'
        h1=next((i for i,r in enumerate(rows) if isH(r)),None)
        h2=next((i for i,r in enumerate(rows) if h1 is not None and i>h1 and isH(r)),None)
        if h2 is not None:
            n_=sum(1 for r in rows[h2+1:] if r and r[0] not in (None,''))
            print(f"NOTE: PPC Count sheet: the second list from row {h2+1} ({' / '.join(str(x) for x in rows[h2] if x not in (None,''))}; {n_} rows) is NOT read as counts - only the main table (rows {h1+1}-{h2}) is. Put a new count in the main table's Physical Count Qty / Counting Date columns.",flush=True)
            rows=rows[:h2]
        if h1 is not None:                                               # user, 19-Nov-2026 (new Count layout, no 'Physical Count Qty' column):
            hl_=[' '.join(str(x or '').split()).lower() for x in rows[h1]]   # "must read Physical Count Qty_BOM and Count date" - the count = Physical
            ix_=lambda k: hl_.index(k) if k in hl_ else None                 # Count Qty_BOM (BOM unit; text 'no counting' = not counted), dated by 'Count date'.
            iqb,iqc=ix_('physical count qty_bom'),next((ix_(k) for k in ('count closing stock (bun)','count closing stock','counting qty') if k in hl_),None)
            if 'physical count qty' not in hl_ and 'today stock qty' not in hl_ and iqb is not None and iqc is not None:
                iqf=ix_('quantity')       # count column = Qty_BOM / Quantity (stock unit): the MRP unit stays as SAP / MIS give it (RTV 006 plans in DR:
                isn=lambda v: isinstance(v,(int,float)) and not isinstance(v,bool)   # 39,460 KG / 270 = 146 DR); CS / PM keep using Qty_BOM itself
                r_=list(rows[h1]); r_[iqc]='Physical Count Qty'; rows[h1]=tuple(r_)
                for i_ in range(h1+1,len(rows)):
                    r_=list(rows[i_])
                    if not r_ or r_[0] in (None,'') or iqb>=len(r_): continue
                    q_=r_[iqb]; f_=r_[iqf] if iqf is not None and iqf<len(r_) and isn(r_[iqf]) and r_[iqf] else 1.0
                    r_[iqc]=float(q_)/float(f_) if isn(q_) else None
                    rows[i_]=tuple(r_)
                ik,idt_=ix_('key'),ix_('count date')                 # checker 19-Nov-2026: RMRIBRW000036 listed twice (rows 16 + 17, same Key 'RMRIBRW000036|',
                if ik is not None:                                  # same SAP / count / date, units M2 + KG) was added up = count doubled (21,923 instead of 10,962).
                    seen_,dup_,keep_=set(),[],rows[:h1+1]           # A row with the same Key + count + count date as an earlier row = a duplicate, counted once.
                    for i_ in range(h1+1,len(rows)):
                        r_=rows[i_]; g_=lambda j: r_[j] if j is not None and j<len(r_) else None
                        k_=(str(g_(ik) or '').strip().upper(),g_(iqb),str(g_(idt_)))
                        if r_ and r_[0] not in (None,'') and k_[0] and isn(k_[1]) and k_ in seen_: dup_.append(f"row {i_+1} {r_[0]} ({k_[1]:,.1f})"); continue
                        seen_.add(k_); keep_.append(r_)
                    if dup_ and not _COUNT_MAIN.get('_dup_said'):
                        _COUNT_MAIN['_dup_said']=True
                        print(f"NOTE: PPC Count sheet: {len(dup_)} duplicate row(s) (same Key, Physical Count Qty_BOM and Count date as an earlier row) counted ONCE: {'; '.join(dup_)}. Delete the duplicate in the PPC file.",flush=True)
                    if dup_: rows=keep_
        _COUNT_MAIN[k]=(ppc,_CachedSheet(rows,'Count'))
    return _COUNT_MAIN[k][1]
def find_ppc(folders):
    """Newest workbook with 'Count' and 'Usage per module' sheets (the BOM source since 4-Dec-2026; the old 'BOM' sheet is not needed, user 4-Dec-2026 PPC file had none and was not found) (a file name with 'PPC' wins), not an 1_MRP / Inbound output."""
    best=[]
    for fo in folders:
        for f in glob.glob(os.path.join(fo,'*.xlsx')):
            bn=os.path.basename(f)
            if bn.startswith('~$') or is_output_file(bn): continue
            try: n=set(_sheetnames_raw(f))
            except Exception as _e_: _swallow(527,_e_); continue
            if not n and 'ppc' in bn.lower():      # a PPC file that cannot be opened (damaged / still downloading) is NOT 'no PPC file'
                stop_run('finding the PPC workbook',file=f,why='the file is there but cannot be opened as an Excel workbook - save it again from Excel')
            if {'Count',UPM_NAME}<=n: best.append(('ppc' in bn.lower(),os.path.getmtime(f),f))
    return max(best)[2] if best else None
def wb_ro(path):
    """wb_ro(path), parsed once and cached; re-read if the file changes. Your MRP.xlsx: BOM / Stock Count from the PPC workbook."""
    base=_wb_ro_raw(old_names_copy(path))
    try:
        um_={os.path.abspath(p_) for p_ in (globals().get('USER_MRP'),(SETTINGS_SRC[0] if SETTINGS_SRC else None)) if p_}
        if PPC_SRC[0] and os.path.abspath(path) in um_:
            return _RedirWB(base,_wb_ro_raw(PPC_SRC[0]))
    except NameError: pass
    return base
def _wb_ro_raw(path):
    if path==MIS_NONE:
        if MIS_NONE not in _WB_CACHE: _WB_CACHE[MIS_NONE]=(None,_CachedWB(MIS_NONE))
        return _WB_CACHE[MIS_NONE][1]
    key=os.path.abspath(path)
    try: mt=os.path.getmtime(key)
    except OSError: mt=None
    hit=_WB_CACHE.get(key)
    if hit is None or hit[0]!=mt: hit=(mt,_CachedWB(path)); _WB_CACHE[key]=hit
    return hit[1]

RUN_NOTES=[]
_QUIET=[False]                          # second run (4b_Status scenario): only errors on the console
import builtins as _bi
def print(*a, **k):                     # every NOTE / WARNING / ERROR line is also kept (RUN_NOTES)
    m=' '.join(str(x) for x in a)
    if m.startswith(('NOTE','WARNING','ERROR')): RUN_NOTES.append(m)
    if _QUIET[0] and not m.lstrip().startswith('ERROR'): return
    _bi.print(*a, **k)
def die(m): print('ERROR:',m); sys.exit(1)
ARGS=sys.argv[1:]; MRP=None; MIS=None
NO_MRP='--no-mrp' in ARGS
if NO_MRP: ARGS.remove('--no-mrp')
KEEP_OLD='--keep-old' in ARGS                  # keep the older-date outputs in place (default: they go to the backup folder when the new set is saved)
if KEEP_OLD: ARGS.remove('--keep-old')
for _old_flag in ('--no-align','--align-wsa','--validated'):   # older command lines (WSA alignment retired 4-Dec-2026): ignored
    if _old_flag in ARGS: ARGS.remove(_old_flag)
CHECK_ONLY='--check-only' in ARGS                # only the input check (validate_inputs, src/02b): no output file is written
if CHECK_ONLY: ARGS.remove('--check-only')
INPUT_MAX_AGE_ARG=None                           # --max-age N: input file age limit (days) for this run; else Settings row, else INPUT_MAX_AGE_DAYS
if '--max-age' in ARGS:
    _i=ARGS.index('--max-age')
    try: INPUT_MAX_AGE_ARG=int(ARGS[_i+1]); del ARGS[_i:_i+2]
    except (IndexError,ValueError): die('--max-age needs a number of days, e.g. --max-age 2')
for flag in ('--mrp','--mrp-out','--mis'):
    if flag in ARGS:
        i=ARGS.index(flag); val=ARGS[i+1] if i+1<len(ARGS) else die(f'{flag} needs a file'); del ARGS[i:i+2]
        if flag=='--mrp': MRP=val
        elif flag=='--mis': MIS=val
        else: MRP_OUT=val
def _sheetnames(p):
    try: return wb_ro(p).sheetnames
    except Exception as _e_: _swallow(584,_e_); return []
def _sheetnames_raw(p):
    """Sheet names straight from xl/workbook.xml (no workbook is opened) - used when scanning a folder for the right file."""
    import zipfile, html
    try:
        with zipfile.ZipFile(p) as z_: x_=z_.read('xl/workbook.xml').decode('utf-8')
        return [html.unescape(n_) for n_ in re.findall(r'<(?:\w+:)?sheet\b[^>]*?\bname="([^"]*)"',x_)]
    except Exception as _e_: _swallow(591,_e_); return []
CODE=re.compile(r'^(JW)?RM[A-Z]{3,5}\d+(-DCR)?$')       # a raw-material code; '-DCR' = its OWN material, never folded into the base code (user 4-Dec-2026)
def _is_wsa_file(p):
    """The planner's frozen WSA daily file (sheet Total_Plan_Req): no longer read since 4-Dec-2026 - an old command line / shortcut that still names it is ignored."""
    return bool({'Total_Plan_Req','PPC_Plan_Req'}&set(_sheetnames_raw(p)))
def _is_mrp(p):
    n=_sheetnames(p)            # the MRP workbook has a By Week sheet; an Inbound output also has one, but it has an Inbound sheet too
    return 'By Week' in n and 'Inbound' not in n
def _is_mis(p):
    return 'Standard BOM' in _sheetnames(p)           # the MIS file = the one with 'Standard BOM' (rule 10: the only MIS sheet read)
for a_ in list(ARGS):                     # an MIS RM Dashboard given in any position
    if MIS is None and a_.lower().endswith('.xlsx') and os.path.exists(a_) and _is_mis(a_): MIS=a_; ARGS.remove(a_)
for a_ in list(ARGS):                     # the old WSA file on the command line: ignored
    if a_.lower().endswith('.xlsx') and os.path.exists(a_) and _is_wsa_file(a_):
        print(f'NOTE: {os.path.basename(a_)} is NOT read - the run uses MIS, the PPC workbook and Settings only (WSA file dropped 4-Dec-2026)'); ARGS.remove(a_)
SRC_DIR=os.path.dirname(os.path.abspath(ARGS[0])) if ARGS else (os.path.dirname(os.path.abspath(MIS)) if MIS else None)   # the run's folder: inputs + outputs
if SRC_DIR is None:      # double-click / no file names: the current folder or the script's folder, whichever holds a PPC workbook or an MIS RM Dashboard
    for _f in dict.fromkeys([os.getcwd(),os.path.dirname(os.path.abspath(sys.argv[0]))]):
        if any(n_.lower().endswith('.xlsx') and not n_.startswith('~$') and (n_.lower().startswith('ppc') or (('mis' in n_.lower() or 'dashboard' in n_.lower()) and _is_mis(os.path.join(_f,n_)))) for n_ in os.listdir(_f)): SRC_DIR=_f; break
    SRC_DIR=SRC_DIR or os.getcwd()
OUT=None
def _mrp_readable(p):
    """MRP.xlsx FOUND but not an Excel file / cannot be opened = stop the run (rule 8, user 29-Nov-2026: was 'no MRP.xlsx' + MIS plan only)."""
    try: wb_ro(p).sheetnames
    except Exception as e_: stop_run('open your MRP.xlsx (Settings sheet)',e_,p,why='the file is there but is not a readable Excel file - save it again as .xlsx')
def _is_user_mrp(p):
    n=_sheetnames(p)                     # Nov 2026: the planner's MRP.xlsx may hold only Settings (plan + BOM + counts from the PPC file)
    return ('Settings' in n or ('Production Plan' in n and 'BOM' in n)) and not is_output_file(os.path.basename(p))
if MRP and os.path.exists(MRP): _mrp_readable(MRP)
USER_MRP=MRP if (MRP and os.path.exists(MRP)) else None     # your MRP workbook (BOM, Stock Count, Production Plan, Customer Supplier): read only
MRP=None                                                      # the old By Week / MRP_<date> update is retired - 1_MRP is the output
for a_ in ARGS:                       # what is left on the command line: your planning workbook (PPC with a Settings sheet / old MRP.xlsx) or an output name
    if os.path.exists(a_) and USER_MRP is None and _is_user_mrp(a_): USER_MRP=a_
    elif OUT is None: OUT=a_
OUTDIR=SRC_DIR
def _find_user_mrp():
    """MRP.xlsx next to the daily file (or in the current folder); else the newest MRP*.xlsx with BOM + Production Plan sheets."""
    folders=[OUTDIR]+([os.path.abspath(os.getcwd())] if os.path.abspath(os.getcwd())!=OUTDIR else [])
    for f in folders:
        p=os.path.join(f,'MRP.xlsx')
        if os.path.exists(p): _mrp_readable(p)
        if os.path.exists(p) and _is_user_mrp(p): return p
    cands=[os.path.join(f,n) for f in folders for n in os.listdir(f)
           if n.lower().startswith('mrp') and n.lower().endswith('.xlsx') and not n.startswith('~$') and not is_output_file(n)]
    for p in sorted(cands,key=os.path.getmtime,reverse=True):
        if _is_user_mrp(p): return p
    return None
_PPC_DIRS=list(dict.fromkeys([os.path.dirname(os.path.abspath(USER_MRP)) if USER_MRP else os.getcwd(),OUTDIR,os.path.abspath(os.getcwd()),os.path.dirname(os.path.abspath(__file__))]))
PPC_SRC[0]=find_ppc(_PPC_DIRS)
if PPC_SRC[0] and 'Settings' in _sheetnames_raw(PPC_SRC[0]) and not NO_MRP:   # user 1-Dec-2026 "moved all sheets from MRP to PPC, i will delete MRP input":
    if USER_MRP and os.path.abspath(USER_MRP)!=os.path.abspath(PPC_SRC[0]):     # Settings / Index / Common Name / Material Group / Batch Master = PPC workbook;
        print(f"NOTE: {os.path.basename(USER_MRP)} is NOT read - Settings, Index, Common Name, Material Group and Batch Master come from {os.path.basename(PPC_SRC[0])}",flush=True)
    USER_MRP=PPC_SRC[0]                                                          # MRP.xlsx is no longer needed (ignored when still there)
elif USER_MRP is None and not NO_MRP: USER_MRP=_find_user_mrp()
if USER_MRP: print(f'Your planning workbook (Settings, Index, masters; read only): {USER_MRP}')
else: print('NOTE: no Settings sheet in the PPC workbook and no MRP.xlsx found - Settings from the last 1_MRP, else script defaults.')
if PPC_SRC[0]: print(f'BOM and Stock Count read from: {os.path.basename(PPC_SRC[0])} (sheets Usage per module, Count'+(", module plan from '"+str(ppc_plan_name(_sheetnames(PPC_SRC[0])))+"')" if _has_ppc_plan(_sheetnames(PPC_SRC[0])) else ')'))
else: print(f'WARNING: no PPC workbook (sheets Count + {UPM_NAME}) in the folder - physical stock counts come ONLY from the PPC Count sheet, so this run uses MB52 stock for every material; BOM comes only from the PPC sheet Usage per module')
USER_MB52_SHEET[0]=ppc_mb52_sheet(PPC_SRC[0]) if PPC_SRC[0] else None      # user 20-Nov-2026: "Find MB52 sheet from PPC from now on"
if USER_MB52_SHEET[0]: USER_MB52[0]=PPC_SRC[0]
else:
    USER_MB52[0]=find_user_mb52(list(dict.fromkeys([os.path.dirname(os.path.abspath(USER_MRP)) if USER_MRP else os.getcwd(),OUTDIR,os.path.abspath(os.getcwd()),os.path.dirname(os.path.abspath(__file__))])))
    if PPC_SRC[0]: print(f"NOTE: no 'MB52' sheet (Plant / Material / Unrestricted) in {os.path.basename(PPC_SRC[0])} - "+('stock from '+os.path.basename(USER_MB52[0]) if USER_MB52[0] else 'stock is read from the MIS MB52 sheet'))
if not USER_MB52[0]: print('NOTE: no MB52 found (PPC sheet MB52 or MB52.xlsx) - stock is read from the MIS MB52 sheet')
_BASE_D0=[None]
def base_d0():
    """The run's day 1 (user rule, Nov 2026: "If you have MB52 Nov 09, then calc everything from Nov 09; the stock count is also
       considered counted on Nov 09"): the date of your MB52.xlsx when it is older than today, else today. Projections, the WSA
       daily's Balance row, the ALERT / dashboards and late shipments all start on this day; a PPC count dated on / after it counts as
       taken on it (no roll-forward), an older count is rolled forward to it. File names keep the run date."""
    if _BASE_D0[0] is None:
        t_=pd.Timestamp(dt.date.today()).normalize(); b_=t_
        try:
            if USER_MB52[0]:
                m_=file_data_date(USER_MB52[0])
                if m_ is not None and m_<t_: b_=pd.Timestamp(m_).normalize()
        except Exception as _e_: _swallow(0,_e_)
        _BASE_D0[0]=b_
        if b_<t_ and not _QUIET[0]: print(f"BASE DATE {b_:%d-%b-%Y}: your MB52 ({os.path.basename(USER_MB52[0])}) is dated {b_:%d-%b} - everything is calculated from {b_:%d-%b} (stock, counts, plan, in transit); file names keep today's date")
    return _BASE_D0[0]
try: import lxml.etree
except ImportError: die("This script needs one more add-on. Run this once, then run the script again:\n       pip install lxml")
if MIS is None:   # newest MIS*Dashboard*.xlsx next to the daily file (or in the current folder)
    cands=[]
    for f in {OUTDIR,os.path.abspath(os.getcwd())}:
        for n in os.listdir(f):
            nl=n.lower()
            if nl.endswith('.xlsx') and not n.startswith('~$') and ('mis' in nl or 'dashboard' in nl): cands.append(os.path.join(f,n))
    for p in sorted(cands,key=os.path.getmtime,reverse=True):
        if not _sheetnames_raw(p): stop_run('opening the MIS file (BOM comparison)',file=p,why='the file is there but is not a readable Excel file - save it again as .xlsx, or remove it from the folder (the MIS file is optional)')   # rule 8
        if _is_mis(p): MIS=p; print(f'MIS RM Dashboard found: {p}'); break
if MIS and not os.path.exists(MIS): die(f'MIS RM Dashboard not found: {MIS}')
MIS_REAL=MIS        # the MIS file itself, or None: OPTIONAL (user 6-Dec-2026) - read only for its Standard BOM (BOM comparison); every other number = PPC
if not MIS: MIS=MIS_NONE; print('NOTE: BOM comparison skipped - no MIS file')
if not CHECK_ONLY: stage_start()                 # safe save: an open output file stops the run here; outputs are written into the staging folder
OUT=OUT or os.path.join(out_dir(),outfile_name('inb','xlsx'))

def below_zero_periods(g):
    """From the sheet stock date: the periods (from, to) where the sheet's Plant Days < 0 and where its Plant + Port Days (PPC In Transit) < 0.
       A day with no demand ('na') keeps the state of the day before (Plant Days: the sign of the Balance).
       'pi' = Plant + Port Days (PPC In Transit) - the column with the arrivals of your PPC In_Transit sheet.
       Returns {'pd': [...], 'pi': [...]} with dict(fr, to, low, open) - open = still below zero on the last date of the sheet."""
    asof=g['asof']; pdd=g.get('pdays_by_date') or {}; bal=g.get('bal_by_date') or {}
    ds=sorted(d for d in (set(pdd)|set(bal)) if d>=asof)
    res={}
    for key,ix in (('pd',0),('pi',2)):
        per=[]; cur=None; prev=False
        for d in ds:
            t_=pdd.get(d) or ()
            v=t_[ix] if ix<len(t_) else None
            neg=((bal.get(d) is not None and bal[d]<0) if ix==0 else prev) if v is None else v<0
            if neg:
                if cur is None: cur=dict(fr=d,to=d,low=v,open=False)
                else:
                    cur['to']=d
                    if v is not None and (cur['low'] is None or v<cur['low']): cur['low']=v
            elif cur is not None: per.append(cur); cur=None
            prev=neg
        if cur is not None: cur['open']=True; per.append(cur)
        res[key]=per
    return res
def periods_text(per, most=4, end='end of sheet'):
    """'08-Nov-26 -> 11-Nov-26; 20-Nov-26 -> 31-Mar-27 (end of sheet)' - or 'none'."""
    if not per: return 'none'
    t_='; '.join(f"{p['fr']:%d-%b-%y} \u2192 {p['to']:%d-%b-%y}"+(f' ({end})' if p['open'] else '') for p in per[:most])
    return t_+(f' ... +{len(per)-most} more (Below zero sheet)' if len(per)>most else '')
def materials_calc(AD):
    """The planning-sheet calculation (Balance, Plant Days, Plant + Port Days) for EVERY MRP material from the run's own numbers - nothing is read from
       any planning file (the WSA file was dropped 4-Dec-2026): Balance(day) = stock today - demand of the days before; Plant Days = Balance / Demand;
       Plant + Port Days (PPC In Transit) = (Balance + arrivals of the PPC In_Transit sheet up to that day) / Demand.
       Stock = the stock 1_MRP uses (MB52 / PPC count, JW at the OEM included), Demand = module plan x BOM (every line, OEM included)."""
    dates=AD['dates']; nd=len(dates); arr=(AD.get('ppc') or {}).get('arr') or {}; out=[]
    for m,b in AD['blocks'].items():
        plan=b['plan']; st=float(b['stock'] or 0); a=arr.get(m) or [0.0]*nd
        bal=st; cum=0.0; pdd={}; bal_by={}
        for i,d in enumerate(dates):
            if i: bal-=plan[i-1]
            cum+=a[i]; dem=plan[i]
            pdd[d]=((bal/dem) if dem else None,None,((bal+cum)/dem) if dem else None); bal_by[d]=bal
        per=below_zero_periods(dict(asof=dates[0],pdays_by_date=pdd,bal_by_date=bal_by))
        nxt=next(((dates[i],a[i]) for i in range(nd) if a[i]>0),None)
        out.append(dict(mat=m,common=b.get('common') or m,uom=b.get('uom') or '',kind='Raw material' if (str(m).upper().startswith('RM') and not str(m).upper().startswith('RMLAB') and not is_consumable(m)) else 'Packaging / consumable',   # barcode / back label = packaging (user, Nov 2026)
                        stock=st,dem7=sum(plan[:7]),dem30=sum(plan[:30]),pd0=pdd[dates[0]][0],pi0=pdd[dates[0]][2],per=per,it=sum(a),nxt=nxt,
                        ppc_by={dates[i]:a[i] for i in range(nd) if a[i]>0},asof=dates[0]))
    first=lambda x: min([p['fr'] for p in x['per']['pi']]+[p['fr'] for p in x['per']['pd']]+[pd.Timestamp('2100-01-01')])
    return sorted(out,key=lambda x:(first(x),str(x['common'])))

def write_inbound(path, rows, ppc):
    """3_Inbound: sheets 'Materials' (one row per MRP material, `materials_calc`), 'Below zero' (every period from -> to where Plant Days or
       Plant + Port Days (PPC In_Transit) are below 0), 'PPC In Transit' (every PPC In_Transit line, the BOM material it was traced to and why)
       and 'Read me'. Was: Summary / Below zero from the aligned WSA plan + 'Other materials' (WSA file dropped 4-Dec-2026, one run, one source)."""
    wb=Workbook(); AR='Calibri'; wb.remove(wb.active)
    bf=Font(name=AR,size=10); hf=Font(name=AR,bold=True,color='FFFFFF',size=10); ttl=Font(name=AR,bold=True,size=12)
    hfill=PatternFill('solid',fgColor='1F3864'); ctr=Alignment(horizontal='center',vertical='center',wrap_text=True); dfy='dd-mmm-yy'
    ws=wb.create_sheet('Materials'); ws.sheet_view.showGridLines=False
    ws['A1']='Materials - the planning-sheet calculation for every MRP material (calculated by the script from MIS, the PPC workbook and Settings)'; ws['A1'].font=ttl
    ws['A2']=('Balance = stock today (MB52 / PPC count + JW at the OEM) minus the demand of the days before (it may go below 0 here, the cover calculations of the other outputs never do); '
              'Demand = module plan x BOM (every line, OEM included); Plant Days = Balance / Demand; Plant + Port Days (PPC In Transit) = (Balance + arrivals of your '
              f"PPC In_Transit up to that day) / Demand{(' - ' + ppc['src']) if ppc and ppc.get('src') else ' - no PPC In_Transit sheet found'}. "
              'Solar cells are not in the MRP, so they are not listed.'); ws['A2'].font=bf
    hd=['Material','Code','Type','UOM','Stock today','Demand next 7 days','Demand next 30 days','Plant Days today','Plant + Port Days (PPC In Transit) today',
        'Plant Days < 0 (from \u2192 to)','Plant + Port Days (PPC In Transit) < 0 (from \u2192 to)','PPC In Transit qty (all)','Next PPC arrival','Next PPC arrival qty']
    for j,h in enumerate(hd,1):
        c=ws.cell(4,j,h); c.font=hf; c.fill=hfill; c.alignment=ctr
    ws.row_dimensions[4].height=44
    for i,x in enumerate(rows):
        r=5+i
        vals=[x['common'],x['mat'],x['kind'],x['uom'],x['stock'],x['dem7'],x['dem30'],x['pd0'] if x['pd0'] is not None else 'no demand today',
              x['pi0'] if x['pi0'] is not None else 'no demand today',periods_text(x['per']['pd'],end='end of plan'),periods_text(x['per']['pi'],end='end of plan'),x['it'] or None,
              x['nxt'][0] if x['nxt'] else None,x['nxt'][1] if x['nxt'] else None]
        for j,v in enumerate(vals,1):
            c=ws.cell(r,j,v); c.font=bf
            if j in (5,6,7,12,14): c.number_format='#,##0'
            elif j in (8,9): c.number_format='0.0'
            elif j==13: c.number_format=dfy
        for j,k_ in ((10,'pd'),(11,'pi')):
            ws.cell(r,j).font=Font(name=AR,size=10,color='C00000' if x['per'][k_] else '008000'); ws.cell(r,j).alignment=Alignment(wrap_text=True,vertical='top')
    for c_,w_ in zip('ABCDEFGHIJKLMN',[40,17,20,7,13,13,13,11,14,40,40,13,12,12]): ws.column_dimensions[c_].width=w_
    ws.freeze_panes='B5'; ws.auto_filter.ref=f'A4:N{4+max(1,len(rows))}'
    bz=wb.create_sheet('Below zero'); bz.sheet_view.showGridLines=False
    bz['A1']="Below zero - the dates (from \u2192 to) where a material's Plant Days or Plant + Port Days (PPC In Transit) are less than 0"; bz['A1'].font=ttl
    bz['A2']=('Plant Days = Balance / Demand (stock only, no arrival counted). Plant + Port Days (PPC In Transit) = (Balance + PPC In_Transit arrivals by that day) / Demand. '
              'From today to the last plan date; a day with no demand keeps the state of the day before. Until end of plan = Yes: still below zero on the last plan date. Next arrival = PPC In_Transit (PPC In Transit).'); bz['A2'].font=bf
    for j,h in enumerate(['Material','Code','UOM','Stock date','Below zero','From','To','Days','Lowest days value','Until end of plan','Next arrival on / after From','Next arrival qty','Source'],1):
        c=bz.cell(4,j,h); c.font=hf; c.fill=hfill; c.alignment=ctr
    bz.row_dimensions[4].height=32
    bzr=[]
    for x in rows:
        for key_,meas_ in (('pd','Plant Days < 0'),('pi','Plant + Port Days (PPC In Transit) < 0')):
            for p_ in x['per'][key_]:
                pa=sorted((d_,q_) for d_,q_ in x['ppc_by'].items() if d_>=p_['fr'])
                bzr.append((x['common'],x['mat'],x['uom'],x['asof'].to_pydatetime(),meas_,p_['fr'].to_pydatetime(),p_['to'].to_pydatetime(),
                            (p_['to']-p_['fr']).days+1,p_['low'],'Yes' if p_['open'] else '',pa[0][0].to_pydatetime() if pa else None,pa[0][1] if pa else None,'PPC In Transit' if pa else ''))
    bzr.sort(key=lambda t_:(pd.Timestamp(t_[5]),str(t_[4]),str(t_[0])))
    for i,t_ in enumerate(bzr):
        for j,v in enumerate(t_,1):
            c=bz.cell(5+i,j,v); c.font=bf
            if j in (4,6,7,11): c.number_format=dfy
            elif j==9: c.number_format='0.0'
            elif j in (8,12): c.number_format='#,##0'
        if str(t_[4]).startswith('Plant + Port'): bz.cell(5+i,5).font=Font(name=AR,size=10,bold=True,color='C55A11')
    if not bzr: bz.cell(5,1,'No material goes below zero from today.').font=bf
    for c_,w_ in zip('ABCDEFGHIJKLM',[40,17,8,13,34,12,12,7,12,11,16,14,14]): bz.column_dimensions[c_].width=w_
    bz.freeze_panes='A5'; bz.auto_filter.ref=f'A4:M{4+max(1,len(bzr))}'
    lines=(ppc or {}).get('lines') or []; why_='; '.join((ppc or {}).get('why') or [])
    tr=wb.create_sheet('PPC In Transit'); tr.sheet_view.showGridLines=False
    if lines:                                                          # the trace of every In_Transit line
        tr['A1']="PPC In Transit - every line of the PPC In_Transit sheet traced to YOUR BOM material (supplier + description + RM Code + Final RM Code)"; tr['A1'].font=ttl
        tr['A2']=('The Final RM Code is replaced only when the description (size, thickness, HS, GSM, front / back, product type) and the supplier clearly fit another code - '
                  'usually the RM Code. Amber = traced to another code than Final RM Code; red = not a BOM material (not counted). Late lines are counted on today. A supplier no customer '
                  'with demand may use (Settings ALLOWED VENDORS) is shown (physical arrival) but not counted in cover / stock-zero ("Shown on" says so), same as the 1_MRP ALERT.'); tr['A2'].font=bf
        if why_: tr['A3']='NOTE: '+why_; tr['A3'].font=Font(name=AR,size=10,bold=True,color='C00000')
        hd2=['Supplier','Invoice','PO','Description (In_Transit)','RM Code','Final RM Code','Traced to BOM code','BOM material description','BOM supplier',
             'Description from','How it was traced','Pending qty','MRP code (after code conversion)','Qty in MRP unit','Plant arrival (Final AtA)','Counted on','Shown on']
        for j,h in enumerate(hd2,1):
            c=tr.cell(4,j,h); c.font=hf; c.fill=hfill; c.alignment=ctr
        tr.row_dimensions[4].height=44
        amber=PatternFill('solid',fgColor='FFE699')
        def shown(x):
            if not x.get('code'): return '-'
            return 'Materials' if x.get('in_mrp') else 'not in the MRP (no plan for it)'
        order_=lambda x:(0 if (x.get('code') and x['code']!=x['final_code']) else (1 if not x.get('code') else 2),str(x['supplier']),pd.Timestamp(x['date']) if x.get('date') is not None else pd.Timestamp('2100-01-01'))
        def dead_(x):                                                  # Settings ALLOWED VENDORS: a supplier no customer with demand may use = shown, not counted (= 1_MRP ALERT, `vp_dead`)
            dn_=vp_dead(x['mat'])[2] if x.get('mat') and x.get('arrive') is not None else None
            return bool(dn_ and dn_(x.get('supplier')))
        for i,x in enumerate(sorted(lines,key=order_)):
            r=5+i; dd_=dead_(x)
            vals=[x['supplier'],x['invoice'],x['po'],x['description'],x['rm_code'] or None,x['raw_code'] or None,x.get('code'),x.get('bom_desc') or None,x.get('bom_sup') or None,
                  x.get('src') or None,x.get('how'),x['qty'],x.get('mat'),x.get('qty_mrp'),x['date'].to_pydatetime() if x.get('date') is not None else None,
                  (x['arrive'].to_pydatetime() if x.get('arrive') is not None else None),
                  (shown(x)+' - not counted in cover / stock-zero: no customer demand yet for this supplier (Settings ALLOWED VENDORS)' if dd_ else shown(x))]   # shown, not counted (user 28-Nov-2026)
            for j,v in enumerate(vals,1):
                c=tr.cell(r,j,v); c.font=bf
                if j in (12,14): c.number_format='#,##0.##'
                elif j in (15,16): c.number_format=dfy
            if x.get('code') and x['code']!=x['final_code']:
                for j in (7,11): tr.cell(r,j).fill=amber
            if not x.get('code'): tr.cell(r,11).font=Font(name=AR,size=10,color='C00000')
            if x.get('late'): tr.cell(r,16).font=Font(name=AR,size=10,color='C55A11')
            if dd_: tr.cell(r,17).font=Font(name=AR,size=10,color='C00000')
        for c_,w_ in zip('ABCDEFGHIJKLMNOPQ',[30,13,12,46,15,17,15,36,26,10,48,11,15,12,12,12,30]): tr.column_dimensions[c_].width=w_
        tr.freeze_panes='E5'; tr.auto_filter.ref=f'A4:Q{4+len(lines)}'
    else:                                                              # nothing read: say why
        tr['A1']="PPC In Transit - NOTHING READ: no PPC In_Transit line arrives in the plan"; tr['A1'].font=Font(name=AR,size=12,bold=True,color='C00000')
        tr['A3']='Why: '+(why_ or 'no MIS RM Dashboard with an In Transit sheet'); tr['A3'].font=bf
    rd=wb.create_sheet('Read me'); rd.column_dimensions['A'].width=160
    for i,t in enumerate(['Inbound workbook - what each sheet means','',
         "ETD alert  - open PO lines (PPC PR_PO) whose ETD has passed or is close (same sheet as 1_MRP).",
         'Materials  - per material: stock today, demand, Plant Days and Plant + Port Days (with PPC In_Transit) today and the below-zero periods (the planning-sheet calculation, from the run\'s own numbers).',
         'Below zero - one row per period (from \u2192 to) where Plant Days or Plant + Port Days (PPC In Transit) are below 0, with the next PPC In_Transit arrival.',
         "PPC In Transit - every PPC In_Transit line, the BOM material it was traced to (description, supplier, RM Code, Final RM Code), why, and where it is counted.",'',
         'Since 4-Dec-2026 the run reads no WSA file: the sheets Summary / Other materials (planning-sheet rows) are now ONE sheet, Materials. Retired 3-Dec-2026: Inbound, To chase, By Week, Changes.']):
        rd.cell(1+i,1,t).font=ttl if i==0 else bf
    wb.save(path)
