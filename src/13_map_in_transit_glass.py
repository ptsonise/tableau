# ---- PPC In_Transit -> YOUR BOM material: supplier + description + RM Code / Final RM Code (Final RM Code is sometimes wrong) ----
_KIND_KW=[('CELL FIXATION','TAPE'),('FIXATION TAPE','TAPE'),('PERFORATED TAPE','TAPE'),('TAPE','TAPE'),('EPE','EPE'),('EVA','EVA'),('POE','POE'),
          ('BUSBAR','BUSBAR'),('BUS BAR','BUSBAR'),('ROUND WIRE','RIBBON'),('RIBBON HOLDER','OTHER'),('RIBBON','RIBBON'),('GLASS','GLASS'),('FRAME','FRAME'),
          ('JUNCTION BOX','JB'),('J-BOX','JB'),('CABLE','JB'),('SEALANT','SEALANT'),('RTV','SEALANT'),('POTTING','POTTING'),('LABEL','LABEL'),('BARCODE','LABEL'),
          ('PALLET','PALLET'),('INNERBOX','BOX'),('BOX','BOX'),('N-TYPE','CELL'),('SOLAR CELL','CELL')]
_SUP_PLACES={'SHANGHAI','VIETNAM','CHINA','HONG','KONG','ZHEJIANG','JIANGSU','NINGBO','HANGZHOU','TAICANG','NINGHAI','SHANDONG','THAILAND','INDIA',
             'USA','HK','SUZHOU','CHANGZHOU','WUXI','GUANGDONG','SHENZHEN','JIAXING'}
_SUP_STOP={'CO','LTD','LIMITED','INC','LLC','COMPANY','COMPA','CORP','CORPORATION','GROUP','THE','AND','OF','PVT','PRIVATE','TRADE','TRADING','INTERNATIONAL',
           'TECHNOLOGY','MATERIAL','MATERIALS','NEW','INDUSTRY','INDUSTRIAL','INVESTMENT','SCIENCE','APPLIED','ENERGY','SOLAR','PV','POWER','ELECTRIC',
           'ELECTRONIC','ELECTRONICS','MANUFACTURING','IMPORT','EXPORT','HOLDINGS','SYSTEMS','DATA','FILM'}
SUPPLIER_ALIAS={'KB':'KIBING'}      # short supplier names on your BOM sheet -> the name on the shipping documents
def _kind_of(t):
    """Product type of a description = the FIRST product word in it ('EPE FILM - EPE (EVA, ...)' is EPE, not EVA)."""
    u=' '.join(str(t or '').upper().split()); best=None
    for kw,k in _KIND_KW:
        i=u.find(kw)
        if i>=0 and (best is None or i<best[0] or (i==best[0] and len(kw)>best[2])): best=(i,k,len(kw))
    return best[1] if best else None
def _sup_tokens(s):
    """Distinctive words of a supplier name (no place names, no 'CO LTD ...'): 'TAICANG JUREN INTERNATIONAL TRADE CO., LTD' -> {'JUREN'}."""
    return {SUPPLIER_ALIAS.get(w,w) for w in re.split(r'[^A-Z0-9]+',str(s or '').upper()) if len(w)>1 and w not in _SUP_STOP and w not in _SUP_PLACES}
def _code_family(c):
    c=str(c).upper()
    for g in (('RMBUS','RMRIB'),('RMEVA','RMEPE'),('RMTAP','RMTTT'),('RMGLS',),('RMALF',),('RMRTV',),('RMJUB',),('RMLAB',),('PMPK',),('CST',),('RMFC',)):
        if c.startswith(g): return g
    return (c[:5],)
def in_transit_catalog(ppc_path, mis_path, DS=None):
    """The materials an In_Transit line can be mapped to: YOUR PPC BOM (code, material description, supplier) first, then the
       other MRP materials (description from MIS Common Name / MB52)."""
    cat={}
    try:
        for r in wb_ro(ppc_path)['BOM'].iter_rows(min_row=2,values_only=True):
            if r and len(r)>6 and r[4]:
                c=str(r[4]).strip().upper(); e=cat.setdefault(c,dict(desc=str(r[5] or '').strip(),sup=set(),src='PPC BOM'))
                if r[6]: e['sup'].add(' '.join(str(r[6]).split()))
    except Exception as _e_:            # no catalog = shipments traced to the wrong material
        if ppc_path and os.path.exists(ppc_path): stop_run('tracing in-transit shipments to your BOM materials',_e_,file=ppc_path,sheet='BOM')
        _swallow(0,_e_)
    if mis_path:
        try:
            w=wb_ro(mis_path)
            for r in w['Common Name'].iter_rows(min_row=2,values_only=True):
                if r and r[0] and r[1] and str(r[0]).strip().upper().startswith(('RM','PM','CS')): cat.setdefault(str(r[0]).strip().upper(),dict(desc=str(r[1]),sup=set(),src='MIS'))
            for r in w['MB52'].iter_rows(min_row=2,values_only=True):
                if r and len(r)>5 and r[2] and r[5] and str(r[2]).strip().upper().startswith(('RM','PM','CS')): cat.setdefault(str(r[2]).strip().upper(),dict(desc=str(r[5]),sup=set(),src='MB52'))
        except Exception as _e_: stop_run('tracing in-transit shipments to the MRP materials',_e_,file=mis_path,sheet='Common Name / MB52')
    for b in (DS or {}).get('blocks') or []:
        cat.setdefault(str(b['mat']).upper(),dict(desc=str(b.get('common') or b['mat']),sup=set(),src='MRP'))
    return cat
def _po_set(v):
    """PO numbers in a cell (SAP numbers of 8+ digits; one cell can hold several)."""
    return set(re.findall(r'\d{8,}',str(v).replace('﻿',''))) if v not in (None,'') else set()
def _bl_set(v):
    """BL numbers in a cell (HBL / MBL / BL#; one cell can hold several): words of 6+ letters / digits with 4+ digits."""
    if v in (None,''): return set()
    if isinstance(v,float) and v.is_integer(): v=int(v)
    return {t for t in re.split(r'[^A-Z0-9]+',str(v).upper().replace('﻿','')) if len(t)>=6 and sum(ch.isdigit() for ch in t)>=4}
IT_PRICE_Q=[]      # (PO, unit price, code) groups of one PO + description on 2+ codes (the description cannot tell them apart) - written to Settings SHIPMENT CODE as rows to answer
IT_SHIP_BAD=set()  # Settings SHIPMENT CODE codes that are not a BOM material of this run (row not used, WARNING)
def _po_key(v):
    """PO number as text without '.0' (the MIS cell is a number or text)."""
    return re.sub(r'\.0+$','',str(v if v is not None else '').strip())
def ship_code_of(x):
    """Settings SHIPMENT CODE (user 3-Dec-2026 'settings table so that I can update for those case', EPE 420 vs 480: same description, only the unit price differs): the code of a
       MIS In Transit line = the first row whose filled cells all match (Invoice via `_inv_key`, PO, Unit price within 0.005; a blank cell = any). Row order = priority; None = no row."""
    for s_ in SHIP_CODE:
        if s_['inv'] and not (set(_inv_ids(x.get('invoice')))&set(_inv_ids(s_['inv']))): continue
        if s_['po'] and _po_key(x.get('po'))!=_po_key(s_['po']): continue
        if s_['price'] is not None and not (x.get('price') and abs(float(x['price'])-s_['price'])<=0.005): continue
        return s_['code']
    return None
def map_in_transit(lines, cat):
    """Each line -> the best material of the catalog.
       (The planner's WSA sheets - PO + BL# typed per material - were the first step until 3-Dec-2026; the file is not read any more, 4-Dec-2026.)
       1) The description (sizes, thickness, HS, GSM, front / back, product type - a contradicting size counts against),
          the supplier (your BOM supplier, or the codes this supplier ships on the same sheet), RM Code (shipped) > Final RM Code
          (PO) > Match / PO-wise codes. The Final RM Code is replaced only when another code is clearly better (2+ points); a line
          with no code at all needs a strong, specific description match, else it stays unmapped.
       0) Settings SHIPMENT CODE (invoice / PO / unit price -> code) = the planner's word, first. Same PO + same description on 2+ codes (EPE 420 / 480): nothing in
          the description tells them apart and a unit price is NOT a material (user 3-Dec-2026, replaces 'unit price + Final RM Code decide'): lines of one invoice with
          that description and different Final RM Codes (Kibing 21-Nov) keep the MIS Final RM Code (same numbers as before), the line says UNCLEAR; every PO with this
          pattern = one WARNING + rows on Settings SHIPMENT CODE to answer."""
    CODE_=re.compile(r'^(RM|PM|CS)[A-Z0-9\-]{6,}$')
    grp_={}                                                        # same invoice + same description on 2+ lines whose Final RM Codes differ (as before 3-Dec-2026): the description cannot tell them apart
    for x in lines:
        if x.get('invoice') not in (None,'') and x['description']:
            grp_.setdefault((str(x['invoice']).strip().upper(),x['description'].upper()),[]).append(x)
    same_desc={}
    for (inv_,_d),xs in grp_.items():
        fcs={x['final_code'] for x in xs}
        if len(fcs)>=2 and all(c in cat for c in fcs) and all(len({y['final_code'] for y in xs if y.get('price')==x.get('price')})==1 for x in xs):
            for x in xs: same_desc[id(x)]=inv_
    IT_SHIP_BAD.clear(); IT_PRICE_Q.clear()                                             # same PO, same description, 2+ unit prices on 2+ codes: the planner decides (Settings SHIPMENT CODE)
    pp_={}
    for x in lines:
        if x.get('po') not in (None,'') and x.get('price') and x['description']:
            pp_.setdefault((_po_key(x['po']),x['description'].upper()),{}).setdefault(round(x['price'],4),[]).append(x)
    for (po_,_d),pr_ in sorted(pp_.items()):
        if len(pr_)>=2 and len({x['final_code'] for xs in pr_.values() for x in xs})>=2:
            for pr1,xs in sorted(pr_.items()):
                IT_PRICE_Q.append(dict(po=po_,price=pr1,code=xs[0]['final_code'],qty=sum(x['qty'] for x in xs),desc=xs[0]['description'][:40]))
    sheet_sup={}
    for x in lines:
        for c in (x['rm_code'],x['final_code']):
            if CODE_.match(c) and c in cat: sheet_sup.setdefault(c,set()).update(_sup_tokens(x['supplier']))
    kd_cache={}
    def keys(t):
        if t not in kd_cache: kd_cache[t]=(_desc_keys(t),_kind_of(t))
        return kd_cache[t]
    for x in lines:
        desc=x['description']; st=_sup_tokens(x['supplier']); ka,k1=keys(desc)
        ev={}
        for c,w in ((x['rm_code'],1.5),(x['final_code'],1.0),(x['match'],0.5)):
            if CODE_.match(c) and c in cat: ev[c]=ev.get(c,0)+w
        for c in x['po_codes']:
            if c in cat: ev[c]=ev.get(c,0)+0.5
        sup_ok=lambda c: bool(st) and (any(_sup_tokens(s_)&st for s_ in cat[c]['sup']) or bool(sheet_sup.get(c,set())&st))
        fams={_code_family(c) for c in ev}
        cands=set(ev)|{c for c in cat if (fams and _code_family(c) in fams) or (st and sup_ok(c))}
        sc={}
        for c in cands:
            kb,k2=keys(cat[c]['desc']); s_=_desc_score(desc,cat[c]['desc'])
            for f in ('dim','th','hs','wd','gsm','len'):
                if ka[f] and kb[f] and (ka[f]-kb[f]) and (kb[f]-ka[f]): s_-=3          # a size / thickness / HS / GSM that contradicts
            if k1 and k2: s_+=4 if k1==k2 else -6
            if sup_ok(c): s_+=1.5
            sc[c]=s_+ev.get(c,0)
        def fits(c):                       # same product type and nothing in the description contradicts it
            kb,k2=keys(cat[c]['desc'])
            return bool(k1 and k2 and k1==k2) and not any(ka[f] and kb[f] and (ka[f]-kb[f]) and (kb[f]-ka[f]) for f in ('dim','th','hs','wd','gsm','len','side'))
        def same_part(c):                  # same product type and side as the line, but another size / thickness / HS / GSM
            kb,k2=keys(cat[c]['desc'])
            if not (k1 and k2 and k1==k2) or (ka['side'] and kb['side'] and ka['side']!=kb['side']): return False
            return any(ka[f] and kb[f] and (ka[f]-kb[f]) and (kb[f]-ka[f]) for f in ('dim','th','hs','wd','gsm','len'))
        x['score']=None; x['final_score']=sc.get(x['final_code']); x['bom_desc']=''; x['bom_sup']=''; x['src']=''
        fc=x['final_code']
        ov_=ship_code_of(x)                                            # Settings SHIPMENT CODE (invoice / PO / unit price -> code): the planner's word beats MIS and the description
        if ov_ and ov_ in cat:
            best=ov_; sc.setdefault(best,0.0); how=f"Settings SHIPMENT CODE: {ov_} (Final RM Code {fc or '-'})"
        elif ov_: IT_SHIP_BAD.add(ov_); ov_=None
        if ov_: pass
        elif id(x) in same_desc:                               # same PO + same description on 2+ codes: the description (and the unit price) cannot say which one is right
            best=fc; sc.setdefault(best,0.0)
            how=f"UNCLEAR: invoice {same_desc[id(x)]} has this description on 2+ codes - MIS Final RM Code {fc} kept (a unit price does not identify a material). Wrong? Settings SHIPMENT CODE"
        else:                                                          # 1) description + supplier + codes
            if not sc: x['code']=None; x['how']='not a BOM material (no code, no matching supplier / description)'; continue
            order=sorted(sc,key=lambda c:-sc[c]); best=order[0]
            near=[c for c in order if sc[best]-sc[c]<1.0]
            for pref in (x['rm_code'],fc,x['match']):
                if pref in near: best=pref; break
            if fc in cat and best!=fc and sc[best]-sc[fc]<2.0: best=fc; how='Final RM Code kept (nothing clearly better)'
            elif fc in cat and best==fc: how='Final RM Code confirmed by description' + (' + supplier' if sup_ok(fc) else '')
            elif not ev:
                spec=any(ka[f] for f in ('dim','th','hs','wd','gsm','len','side'))
                if not (sc[best]>=6 and k1 and k1==keys(cat[best]['desc'])[1] and spec):
                    x['code']=None; x['how']='not a BOM material (description matches nothing clearly)'; continue
                how='mapped by description + supplier (no code on the line)'
            elif best==x['rm_code']: how=f"RM Code used - its description fits; Final RM Code {fc or '-'} does not"
            else: how=f"mapped by description + supplier (Final RM Code {fc or '-'}, RM Code {x['rm_code'] or '-'})"
        x['code']=best; x['how']=how; x['score']=sc[best]
        x['bom_desc']=cat[best]['desc']; x['bom_sup']=' / '.join(sorted(cat[best]['sup'])); x['src']=cat[best]['src']
    if IT_PRICE_Q: print(f"WARNING: {len({q_['po'] for q_ in IT_PRICE_Q})} PO(s) have the same description on 2+ material codes (the description cannot tell them apart): "+', '.join(sorted({q_['po'] for q_ in IT_PRICE_Q}))+' - MIS Final RM Code kept; answer on Settings SHIPMENT CODE',flush=True)
    if IT_SHIP_BAD: print('WARNING: Settings SHIPMENT CODE: '+', '.join(sorted(IT_SHIP_BAD))+' is not a BOM material of this run - row not used',flush=True)
    return lines

IT_HDR_KEYS=('final pending qty.','final pending qty','final rm code','rm code','final qty.','final ata2','final ata','revised eta port','supplier name','ppc grn')
def _it_sheet(names):
    """Your In_Transit sheet: 'In_Transit', else the same name written another way ('In Transit', 'IN-TRANSIT', 'PPC In Transit')."""
    k_=lambda s: re.sub(r'[^a-z0-9]','',str(s).lower())
    return (next((s for s in names if s=='In_Transit'),None) or next((s for s in names if k_(s)=='intransit'),None)
            or next((s for s in names if 'intransit' in k_(s)),None))
def _num_cell(v):
    """A quantity cell -> float; a number typed as text ('1,200') counts too. None when it is not a number."""
    if v is None or isinstance(v,bool): return None
    if isinstance(v,(int,float)): return float(v)
    s_=str(v).strip().replace(',','')
    return float(s_) if re.fullmatch(r'-?\d+(?:\.\d+)?',s_) else None
def _date_cell(v):
    """A date cell -> Timestamp (day): a real date, an Excel date number, or a date typed as text (2026-11-10, 10-Nov-2026, 10 Nov 26)."""
    if isinstance(v,(dt.datetime,dt.date)): return pd.Timestamp(v).normalize()
    if isinstance(v,(int,float)) and not isinstance(v,bool): return (pd.Timestamp('1899-12-30')+pd.Timedelta(days=int(v))) if 20000<v<80000 else None
    if isinstance(v,str):
        for f_ in ('%Y-%m-%d','%Y-%m-%d %H:%M:%S','%d-%b-%Y','%d-%b-%y','%d %b %Y','%d %b %y','%b %d, %Y','%d-%B-%Y'):
            try: return pd.Timestamp(dt.datetime.strptime(v.strip(),f_))
            except ValueError: pass
    return None
def _it_formulas(path, sn, rows_, cols_):
    """How many of these cells (Excel row numbers x column indexes) hold a formula: such a cell reads as empty when the file
       was last saved outside Excel (no saved result)."""
    try: wb=load_workbook(path,read_only=True)
    except Exception as _e_: _swallow(7926,_e_); return 0
    want=set(rows_); n=0
    for i,r in enumerate(wb[sn].iter_rows(max_row=max(want),values_only=True),1):
        if i in want: n+=sum(1 for j in cols_ if j is not None and j<len(r) and isinstance(r[j],str) and r[j].startswith('='))
    wb.close(); return n

def read_ppc_in_transit(path, cat=None, why=None, info=None):
    """Your PPC 'In_Transit' sheet (the PPC In_Transit columns + your own): one dict per shipment line with a quantity still
       pending - qty = Final Pending Qty. (else Final Qty. - PPC GRN), date = Final ATA2 / Final AtA (the plant arrival = port
       ETA + 5 days; else Revised ETA Port + 5). The material is traced by map_in_transit (supplier + description + RM Code +
       Final RM Code) against YOUR BOM. Returns the lines ([] = none pending), or None when there is no such sheet.
       Also reads: the sheet named another way ('In Transit'), title rows above the header, numbers / dates typed as text.
       why (list) gets the reason when nothing is read, and a NOTE for quantity formulas with no saved result; info (dict) the sheet."""
    why=[] if why is None else why; info={} if info is None else info; bn=os.path.basename(path)
    try: wb=load_workbook(path,read_only=True,data_only=True)
    except Exception as ex_: stop_run('reading MIS In Transit',ex_,file=path,sheet='In Transit')
    sn=_it_sheet(wb.sheetnames)
    if not sn: why.append(f"{bn} has no In_Transit sheet (its sheets: {', '.join(wb.sheetnames)})"); wb.close(); return None
    info['sheet']=sn; raw=[]; empty=0
    for i,r in enumerate(wb[sn].iter_rows(values_only=True),1):
        if not any(v not in (None,'') for v in r):
            empty+=1
            if empty>(500 if raw else 2000): break       # the sheet is formatted down to row 1,048,000
            continue
        empty=0; raw.append((i,tuple(r)))
    wb.close()
    if not raw: why.append(f'{bn} sheet {sn} is empty'); return []
    is_hdr=lambda r: sum(k_ in {_hnorm(v) for v in r} for k_ in IT_HDR_KEYS)>=2
    hi=next((k for k,(i,r) in enumerate(raw[:30]) if is_hdr(r)),0); info['header_row']=raw[hi][0]
    hdr=[_hnorm(h) for h in raw[hi][1]]
    ix=lambda *ns: next((hdr.index(n) for n in ns if n in hdr),None)
    ixf=lambda f: next((j for j,h in enumerate(hdr) if h and f(h)),None)
    g=lambda r,i: r[i] if (i is not None and i<len(r)) else None
    iC=ix('final rm code'); iC2=ix('rm code'); iC3=ix('match'); iPW=ix('po wise material desc.'); iQ=ix('final pending qty.','final pending qty')
    if iQ is None: iQ=ixf(lambda h:'pending' in h and 'qty' in h)
    iFQ=ix('final qty.','qty'); iG=ix('ppc grn'); iA2=ix('final ata2'); iA1=ix('final ata'); iE=ix('revised eta port'); iPO=ix('po'); iB=ix('hblno.','mbl'); iHB=ix('hblno.','hbl no.','hbl'); iMB=ix('mbl')
    iV=ix('vessel / voy'); iS=ix('status'); iPD=ix('pod'); iSup=ix('supplier name'); iInv=ix('invoice number'); iDs=ix('description'); iUR=ix('unit rate')
    iETD,iEB=ix('etd'),ix('eta as per booking'); has_=_ppc_it_has(iETD,iE,iEB,iHB,iMB,iA1)
    up=lambda v: str(v or '').strip().upper()
    out=[]; noq=[]; gr_used_={}
    for xr,r in raw[hi+1:]:
        q=_num_cell(g(r,iQ))
        if q is None:
            fq=_num_cell(g(r,iFQ)); gr=_num_cell(g(r,iG))
            if fq is None and any(g(r,j_) not in (None,'') for j_ in (iC,iC2,iSup)): noq.append(xr)
            q=(fq or 0.0)-(gr or 0.0)
        if not q or q<=0: continue
        mi_=_ppc_it_missing(g(r,iETD),g(r,iE),g(r,iEB),g(r,iHB),g(r,iMB),g(r,iA1),has_)   # = ppc_it_rows (1_MRP): ETD + ETA + BL# + Final AtA
        if mi_: PPC_NODATE.append(_ppc_nodate_txt(g(r,iDs),g(r,iInv),q,mi_)); continue
        d=_ppc_it_date(g(r,iA2),g(r,iA1),g(r,iE),iA2 is not None,iA1 is not None)
        if d is None: PPC_NODATE.append(_ppc_nodate_txt(g(r,iDs),g(r,iInv),q)); continue   # no arrival date = not counted (user, 21-Nov-2026: 1c)
        q-=gr_in_stock(g(r,iInv),[g(r,iC),g(r,iC2)],q,gr_used_)[0]        # SAP GR already in MB52 = counted twice: = 1_MRP `ppc_it_rows` (user 29-Nov-2026 '5 A')
        if q<=1e-6: continue
        out.append(dict(final_code=up(g(r,iC)),rm_code=up(g(r,iC2)),match=up(g(r,iC3)),po_codes=re.findall(r'\b(?:RM|PM|CS)[A-Z0-9]{6,}\b',up(g(r,iPW))),
                        description=' '.join(str(g(r,iDs) or '').split()),qty=float(q),date=d,
                        po=g(r,iPO),bl=g(r,iB),bls=_bl_set(g(r,iHB))|_bl_set(g(r,iMB)),vessel=' '.join(str(g(r,iV) or '').split()),status=' '.join(str(g(r,iS) or '').split()),pod=' '.join(str(g(r,iPD) or '').split()),
                        supplier=' '.join(str(g(r,iSup) or '').split()),invoice=g(r,iInv),price=_num_cell(g(r,iUR)),raw_code=str(g(r,iC) or '').strip()))
    if noq and _it_formulas(path,sn,noq,[iQ,iFQ]):
        why.append(f"{len(noq)} rows of {bn} sheet {sn} have a quantity formula with no saved result (the file was last saved outside Excel)"
                   f" - open {bn} in Excel and save it once")
    if not out and not why:
        why.append(f"{bn} sheet {sn}: no 'Final Pending Qty.' column (header row {raw[hi][0]})" if iQ is None and iFQ is None
                   else f"{bn} sheet {sn}: {len(raw)-hi-1} rows, none with a pending quantity above 0")
    return map_in_transit(out,cat or {})

def ppc_arrivals(DS, dates):
    """PPC In_Transit -> arrivals per MRP material and day (MRP units: the same code conversions as PPC In_Transit, e.g.
       RMTTT00000018 = 2 x RMTTT00000010). A late shipment (arrival before today, still pending) arrives today.
       why = why there are no arrivals (shown in the Inbound sheet 'PPC In Transit', the end of the console)."""
    why=[]; info={}
    none_=lambda lines_=None: dict(arr={},rows=[],skipped=[],src=None,fixes=[],lines=lines_ or [],why=why,sheet=info.get('sheet'))
    it_=it_src()                                   # in transit = MIS 'In Transit' (user 30-Nov-2026) - = 1_MRP `ppc_it_rows`
    if not it_:
        why.append("no MIS RM Dashboard found (in transit = its sheet 'In Transit')"); return none_()
    cat=in_transit_catalog(PPC_SRC[0],it_,DS)
    rows=read_ppc_in_transit(it_,cat,why,info)
    if rows is None: return none_()
    if not rows: return none_()
    fixes=[x for x in rows if x.get('code') and x['code']!=x['final_code']]
    d0=pd.Timestamp(dates[0]).normalize(); nd=len(dates); idx={pd.Timestamp(d).normalize():k for k,d in enumerate(dates)}
    alias=DS.get('alias') or {}; fac=DS.get('alias_factor') or {}; mats={b['mat'] for b in DS['blocks']}
    arr={}; used=[]; skipped=[]; sup={}
    for x in rows:
        c=x['code']
        x['mat']=None; x['qty_mrp']=None; x['arrive']=None; x['late']=False; x['in_mrp']=False
        if not c: skipped.append(f"{x['description'][:28]} - {x['supplier'][:24]} PO {x['po']} qty {x['qty']:,.0f}"); continue
        q0=to_bom(c,x['qty'],None,x['supplier'],'MIS In Transit ')      # YOUR BOM unit by the line's supplier (= 1_MRP normalize_in_transit)
        if q0 is None: skipped.append(f"{c} PO {x['po']} qty {x['qty']:,.0f} (UNIT ? - {sap_unit(c)} to {bom_unit(c)} not known, left out)"); continue
        m=alias.get(c,c); q=q0*fac.get(c,1.0)
        if x['date'] is None: skipped.append(f"{c} PO {x['po']} qty {x['qty']:,.0f} (no arrival date)"); continue
        x.update(mat=m,qty_mrp=q,arrive=max(x['date'],d0),late=x['date']<d0,in_mrp=m in mats)
        k=idx.get(max(x['date'],d0))
        if k is None: continue                                        # after the planning horizon
        arr.setdefault(m,[0.0]*nd)[k]+=q; used.append(x); sup.setdefault(m,{}).setdefault(k,set()).add(x['supplier'] or '?')
    if not arr:
        nd_=sum(1 for x in rows if x.get('code') and x['date'] is None); nm_=sum(1 for x in rows if not x.get('code'))
        why.append(f"{len(rows)} lines read from {os.path.basename(it_)}, none arrives in the planning period ({nd_} with no arrival date, {nm_} not BOM materials)")
    return dict(arr=arr,rows=used,skipped=skipped,src=os.path.basename(it_),fixes=fixes,lines=rows,why=why,sheet=info.get('sheet'),sup=sup)
def _ppc_arrivals_safe(DS, dates):
    """ppc_arrivals; an unexpected cell in the In_Transit sheet stops the run with the file / sheet named (rule 8)."""
    try: return ppc_arrivals(DS,dates)
    except Exception as ex_:           # no arrivals = wrong cover / stock-zero everywhere -> stop
        import traceback
        tb_=traceback.extract_tb(ex_.__traceback__)[-1]
        stop_run(f'placing the MIS In Transit arrivals (script line {tb_.lineno}, {tb_.name})',ex_,file=it_src(),sheet='In Transit')

def capture_run(DS, pp_rows, dates):
    """Per material its plan (every line, OEM included), stock (JW at the OEM included) and per (MIS customer, line) use;
       the module plan (and MW) per (MIS customer, line)."""
    n_=len(dates); mods={}
    for x in pp_rows or []:
        k=(_norm(x.get('mis_cust') or x.get('cust')),' '.join(str(x.get('line') or '').split()))
        a=mods.setdefault(k,dict(cust=[],mis=' '.join(str(x.get('mis_cust') or x.get('cust') or '').split()),line=k[1],v=[0.0]*n_,mw=[0.0]*n_))
        cu=' '.join(str(x.get('cust') or '').split())
        if cu and cu not in a['cust']: a['cust'].append(cu)
        for i,v in enumerate((x.get('v') or [])[:n_]): a['v'][i]+=float(v or 0)
        for i,v in enumerate((x.get('mw') or [])[:n_]): a['mw'][i]+=float(v or 0)
    bl={}
    for b in DS['blocks']:
        cl={}; disp={}
        for k,v in (b.get('cust_line') or {}).items():
            cu,ln=(k if isinstance(k,tuple) else (k,None))
            key=(_norm(cu),' '.join(str(ln or '').split()))
            disp.setdefault(key,(' '.join(str(cu or '').split()),' '.join(str(ln or '').split())))
            a=cl.setdefault(key,[0.0]*n_)
            for i,q in enumerate(list(v)[:n_]): a[i]+=float(q or 0)
        sup=[]                                      # stock by supplier = the 1_MRP supplier rows: MB52 batches, or the count by supplier
        for sp in b.get('sup') or []:
            nm=str(sp.get('name') or ''); st=float(sp.get('stock') or 0.0)
            sup.append((nm,st))                     # counted: already the count by supplier, rolled forward (apply_count_by_supplier)
        bl[b['mat']]=dict(plan=list(b.get('plan') or [0.0]*n_),cl=cl,disp=disp,
                          basis=str(b.get('plan_basis') or ''),stock=float(b.get('stock') or 0),
                          uom=b.get('uom'),common=b.get('common'),desc=b.get('desc'),sup=sup)
    return dict(dates=[pd.Timestamp(d).normalize() for d in dates],blocks=bl,mods=mods,alias=dict(DS.get('alias') or {}),ppc=_ppc_arrivals_safe(DS,dates))

def _hnorm(x): return ' '.join(str(x if x is not None else '').replace('\n',' ').split()).lower()
