# ===================== YOUR BOM (MRP.xlsx 'BOM' sheet) - new layout =====================
PP_MODELS={}       # Production Plan customer -> Module Model (to link the BOM's FG Material / customer group to your customers)
PP_CUSTS=[]        # every Production Plan customer name (to match the names in the PPC BOM 'Customers' column)
BOM_CUST_NOTE=set()   # console WARNING / NOTE lines already printed (once per run)
def load_pp_models(mrp_path):
    PP_MODELS.clear(); PP_CUSTS.clear()
    try:
        for r in pp_rows_std(wb_ro(mrp_path)['Production Plan']):
            if r and r[3] and ' '.join(str(r[3]).split()) not in PP_CUSTS: PP_CUSTS.append(' '.join(str(r[3]).split()))
            if r and r[3] and len(r)>7 and isinstance(r[7],str) and r[7].upper().startswith('BIN'): PP_MODELS.setdefault(' '.join(str(r[3]).split()),r[7])
    except Exception as _e_: _swallow(3235,_e_); pass
UPM_CACHE={}
class NotLines(frozenset):
    """Line keys a row is NOT for: `k in rows` is True for every line outside the set (a customer's own column next to its '(Imperial)' column)."""
    def __contains__(self, k): return not frozenset.__contains__(self, k)
def upm_read(path=None):
    """PPC sheet 'Usage per module' -> (column labels, rows). Header row: Category | Group | Material code | Description | Unit | one column per customer | 'Customers using it (count)' ...
       A row = dict(cat, group, code, name, uom, q = {column label: usage per module}). The sheet missing / unreadable = stop (rule 8)."""
    path=path or PPC_SRC[0]
    if not path or not os.path.exists(path): return [],[]
    if path in UPM_CACHE: return UPM_CACHE[path]
    try:
        w=wb_ro(path)
        if UPM_NAME not in w.sheetnames: raise ValueError(f"no sheet '{UPM_NAME}' in the PPC workbook - create it (Category, Group, Material code, Description, Unit, one column per customer)")
        rows=[list(r) for r in w[UPM_NAME].iter_rows(values_only=True)]
        hi=next(i for i,r in enumerate(rows[:10]) if r and ' '.join(str(r[0] or '').split()).lower()=='category' and any(' '.join(str(x or '').split()).lower()=='material code' for x in r))
        hl=[' '.join(str(x or '').split()) for x in rows[hi]]; low=[h.lower() for h in hl]
        ic,ig,im,idd,iu=low.index('category'),low.index('group') if 'group' in low else None,low.index('material code'),low.index('description') if 'description' in low else None,low.index('unit') if 'unit' in low else None
        j0=(iu if iu is not None else im)+1; j1=next((j for j in range(j0,len(hl)) if low[j].startswith('customers using')),len(hl))
        cols=[(j,hl[j]) for j in range(j0,j1) if hl[j]]
        if not cols: raise ValueError('no customer columns')
    except Exception as _e_: stop_run("reading the usage per module (BOM data)",_e_,file=path,sheet=UPM_NAME)
    out=[]
    for r in rows[hi+1:]:
        g=lambda i: (r[i] if i is not None and i<len(r) else None)
        c=str(g(im) or '').strip()
        if not c: continue
        q={lab:float(g(j)) for j,lab in cols if isinstance(g(j),(int,float)) and not isinstance(g(j),bool) and g(j)>0}
        out.append(dict(cat=str(g(ic) or '').strip(),group=' '.join(str(g(ig) or '').split()) or None,code=c,name=' '.join(str(g(idd) or '').split()),uom=' '.join(str(g(iu) or '').split()),q=q))
    UPM_CACHE[path]=([lab for _,lab in cols],out); return UPM_CACHE[path]
def upm_base(lab):
    """Column label without its ' (Imperial)' part."""
    return re.sub(r'\s*\(Imperial\)\s*$','',lab).strip()
def upm_plan_custs(base):
    """Plan customer names (Production Plan / Settings MIS LINK) of one column label ('Lucky 7' = 'Lucky 7 Solar Farm LLC'); none = the label itself."""
    if not PP_CUSTS and SETTINGS_SRC and SETTINGS_SRC[0]: load_pp_models(SETTINGS_SRC[0])
    hit=[c for c in dict.fromkeys(list(PP_CUSTS)+list(LINKS)) if usage_cust_label(c)==base]
    return hit or [base]
def upm_rows(path=None):
    """Rows of the PPC sheet 'Usage per module' in the field names the calculation reads (Customer / Component / Quantity / UoM / Lines ...): ONE row per plan customer and code.
       Column 'X (Imperial)' = the Imperial line only (Lines {'Imperial'}); column 'X' next to it = every other line (NotLines); a customer with one column = all lines."""
    path=path or PPC_SRC[0]; key=('rows',path)
    if key in UPM_CACHE: return UPM_CACHE[key]
    labs,rows=upm_read(path); imp={upm_base(l) for l in labs if l.lower().endswith('(imperial)')}; out=[]
    for x in rows:
        for lab,q in x['q'].items():
            b=upm_base(lab); lines=frozenset({'Imperial'}) if lab!=b else (NotLines({'Imperial'}) if b in imp else None)
            for cu in upm_plan_custs(b):
                out.append({'Customer':cu,'Module Model':PP_MODELS.get(cu) or '','Item':None,'Ict':None,'Component':x['code'],'Component desciption':x['name'],'Quantity':q,'UoM':x['uom'],
                            'Valid From':None,'Valid to':None,'MIS BOM Name':None,'Material group':x['group'] or x['cat'],'Line #':None,'Lines':lines,'Module type':x['cat']})
    UPM_CACHE[key]=out; return out
def upm_check(pp_rows):
    """Rule 8: a plan customer with modules but no column on 'Usage per module' = its demand is NOT counted (WARNING, once)."""
    labs,_=upm_read(); have={_norm(c) for l in labs for c in upm_plan_custs(upm_base(l))}
    for x in pp_rows or []:
        if sum(x['v']) and _norm(x['cust']) not in have:
            _swap_note(f"WARNING: PPC '{UPM_NAME}' has no column for plan customer '{x['cust']}' ({x['line']}) - its demand is NOT counted. Add a column (name = {usage_cust_label(x['cust'])}).")
UBOM_RM={}         # your BOM, raw materials: normalised customer -> {code: [per-module quantities]} (a code listed twice = two layers, added up)
UBOM_LKEYS={}      # customer -> line keys named by rows of its BOM that are for some lines only (those rows are worked out per line)
def load_user_bom_rm(mrp_path):
    """Raw-material lines of the PPC sheet 'Usage per module' (codes RM...): UBOM_RM = THE usage per module of every raw material."""
    UBOM_RM.clear(); UBOM_LKEYS.clear(); META={}
    for d in upm_rows(PPC_SRC[0] or mrp_path):
        c=d['Component']
        if not c.upper().startswith('RM') or not d.get('Customer'): continue
        UBOM_RM.setdefault(_norm(d['Customer']),{}).setdefault(c,[]).append((float(d['Quantity']),str(d.get('UoM') or '').strip().upper(),d.get('Lines')))
        if d.get('Lines'): UBOM_LKEYS.setdefault(_norm(d['Customer']),set()).update(d['Lines'])
        META.setdefault(c,dict(desc=d.get('Component desciption'),uom=d.get('UoM'),group=d.get('Material group'),mtype=d.get('Module type')))
    return META

def _swap_note(m_):
    if m_ not in BOM_CUST_NOTE: BOM_CUST_NOTE.add(m_); print(m_,flush=True)
UBOM_UNIT_ISSUES=[]   # (customer, code, your unit, MRP unit) that differ (the MRP unit IS your BOM unit since 26-Nov-2026: only a code listed in 2 units)
def ubom_rate(ucust_norm, block_code, alias, factor, buom=None, bname=None, line=None):
    """Usage per module of a planned material for one customer = PPC sheet 'Usage per module' (`upm_rows`). Codes that are alternates of the same material
       (alias / roll lengths, e.g. Busbar 4 x 0.4 and reflective 4 x 0.36) count ONCE (the largest). A row for some lines only (Imperial column) counts on those lines.
       None = customer not on the sheet."""
    rows=UBOM_RM.get(ucust_norm)
    if rows is None: return None
    if line in (None,''):                    # no line given: the customer's largest usage over its line groups (an Imperial column next to the customer's own column is NOT added up)
        ks={k for qs in rows.values() for _,_,ls_ in qs if ls_ for k in ls_}
        if ks: return max((ubom_rate(ucust_norm,block_code,alias,factor,buom,bname,k) or 0.0) for k in ks|{'(other)'})
    if oem_ignored(block_code,line): return 0.0     # Settings IGNORE FOR OEM: this material is not used on the OEM lines
    best=0.0; bu=str(buom or '').strip().upper()
    for c,qs in rows.items():
        if alias.get(c,c)!=block_code: continue
        tot=0.0
        for q,u,ls_ in qs:
            if ls_ and line not in (None,'') and _line_key(line) not in ls_: continue      # this row is for other lines only
            if bu and u and _usyn(u)!=_usyn(bu) and not (c!=block_code and c in factor):     # the sheet's unit differs from the MRP unit (= the BOM unit)
                if (ucust_norm,c,u,bu) not in UBOM_UNIT_ISSUES: UBOM_UNIT_ISSUES.append((ucust_norm,c,u,bu))
            tot+=q
        best=max(best,tot*(factor.get(c,1.0) if c!=block_code else 1.0))
    return best
def ubom_rate_any(ucust_norm, block_code, alias, factor, buom=None, bname=None):
    """Largest usage per module of the customer over all lines (a line-only BOM SWAP code is used on its line only)."""
    vs_=[ubom_rate(ucust_norm,block_code,alias,factor,buom,bname,l_) for l_ in [None]+bom_line_keys(ucust_norm)]
    return None if all(v_ is None for v_ in vs_) else max(v_ or 0.0 for v_ in vs_)


def ubom_checks(mrp_path, mis_path):
    """Units of 'Usage per module' that could not be converted to the MRP unit."""
    I=[]
    for cu,c,u,bu in UBOM_UNIT_ISSUES:
        I.append(dict(area='Usage per module',check='Unit not converted',sev='High',material=c,code=c,a_lab='Unit on the sheet',a=u,b_lab='MRP unit',b=bu,diff=None,
                      detail=f"{cu}: 'Usage per module' gives {c} in {u}, the MRP unit is {bu} - used without conversion",
                      action="Give this code ONE unit on the PPC sheet 'Usage per module'"))
    return I


BOM_ALIAS=[{},{}]  # alias / factor of this run (for the usage per module)
CS_LINES={}        # (customer, CS/PM code) -> [(qty, line keys or None)]: rows for some lines only
CS_RATE={}         # (normalised customer, CS/PM code) -> usage per module from the PPC sheet 'Usage per module'
def load_rates(alias, factor):
    """CS / PM usage per module straight from the PPC sheet 'Usage per module' (RM: `load_user_bom_rm`)."""
    CS_RATE.clear(); CS_LINES.clear(); BOM_ALIAS[0]=alias; BOM_ALIAS[1]=factor
    for d in upm_rows():
        c=d['Component']
        if c[:2].upper() not in ('CS','PM'): continue
        k=(_norm(d.get('Customer')),c); CS_RATE[k]=CS_RATE.get(k,0.0)+float(d['Quantity']); CS_LINES.setdefault(k,[]).append((float(d['Quantity']),d.get('Lines')))

CSPM_SRC_NOTE={}   # id(Settings CS/PM SOURCE row) -> what the run did with it (Settings sheet 'Note (this run)')
CSPM_MISSING=[]    # plan customers with modules, no CS / PM rows and no CS/PM SOURCE row (listed on the Settings sheet with an empty 'Use BOM of customer')
def _cps_match(nm):
    """Normalised plan customer of a name typed on Settings CS/PM SOURCE: plan / MIS LINK spelling, else the same 'Usage per module' column name ('Lucky 7' = 'Lucky 7 Solar Farm LLC'). None = not found."""
    n_=_norm(nm)
    if not n_: return None
    pool=list(dict.fromkeys(list(PP_CUSTS)+list(LINKS)+[d_['Customer'] for d_ in upm_rows() if d_.get('Customer')]))
    hit=next((c_ for c_ in pool if _norm(c_)==n_),None) or next((c_ for c_ in pool if _norm(usage_cust_label(c_))==_norm(usage_cust_label(nm))),None)
    return _norm(hit) if hit else None
def _cps_have():
    """Normalised customer -> line sets of its CS / PM rows on 'Usage per module' (None = all lines; NotLines = every line but Imperial)."""
    h_={}
    for (cu_,_c),qs_ in CS_LINES.items(): h_.setdefault(cu_,[]).extend(ls_ for _,ls_ in qs_)
    return h_
def _cps_covers(lines_, lk_):
    """True when CS / PM rows with these line sets give demand on plan line lk_ (None = any line)."""
    return any(ls_ is None or lk_ is None or lk_ in ls_ for ls_ in (lines_ or []))
def cspm_source(cust, line, have=None, warn=False):
    """ONE rule (user 4-Dec-2026): whose CS / PM rows of 'Usage per module' a plan customer uses on a line -> (normalised customer or None, how).
       Linked by CUSTOMER, never by module model / FG Material: 1) Settings CS/PM SOURCE row of the customer for this line, 2) its blank-line row,
       3) the customer's own CS / PM rows FOR THIS LINE (an Imperial-only column does not cover USA Line 1). None = CS / PM demand NOT counted
       (warn=True: console WARNING once, rule 8). have = {customer: [line sets of its CS / PM rows]} (default: CS_LINES)."""
    have=have if have is not None else _cps_have()
    cu_n=_norm(cust); lk_=_line_key(line) if line not in (None,'') else None
    own_=_cps_covers(have.get(cu_n),lk_)
    rows_=[x for x in CSPM_SOURCE if _cps_match(x['cust'])==cu_n]
    row_=next((x for x in rows_ if lk_ is not None and x['line_key']==lk_),None) or next((x for x in rows_ if x['line_key'] is None),None) or (rows_[0] if (rows_ and lk_ is None) else None)
    if row_ is not None:
        src_=_cps_match(row_['use'])
        if src_ and _cps_covers(have.get(src_),lk_):
            CSPM_SRC_NOTE[id(row_)]=f"used: CS / PM of {row_['use']}"+(' (instead of its own CS / PM rows)' if own_ else '')
            return src_,f"CS/PM SOURCE: BOM of {row_['use']}"
        why_=(f"'{row_['use']}' is not a customer" if not src_ else f"'{row_['use']}' has no CS / PM rows"+(f' for {line}' if lk_ else ''))
        CSPM_SRC_NOTE[id(row_)]=f"NOT used: {why_}"+(' - own CS / PM rows used' if own_ else ' - CS / PM NOT counted')
        if warn: _swap_note(f"WARNING: Settings CS/PM SOURCE row '{row_['cust']}' -> '{row_['use']}': {why_} on PPC '{UPM_NAME}' - "
                            +(f"its own CS / PM rows are used for '{cust}' ({line})." if own_ else f"CS / PM demand of '{cust}' ({line}) is NOT counted.")+" Type a customer that has a CS / PM column.")
        return (cu_n,'own column') if own_ else (None,'')
    if own_: return cu_n,'own column'
    if warn:
        if cust not in CSPM_MISSING: CSPM_MISSING.append(cust)
        _swap_note(f"WARNING: plan customer '{cust}' has no CS / PM rows on PPC '{UPM_NAME}' for {line} and no Settings CS/PM SOURCE row - its packaging / consumables demand on that line is NOT counted. Add a row (Customer | Line | Use BOM of customer).")
    return None,''
def cspm_source_check():
    """Settings CS/PM SOURCE rows whose customer / source customer is not found (NOTE, once)."""
    for x in CSPM_SOURCE:
        if not _cps_match(x['cust']): _swap_note(f"NOTE: Settings CS/PM SOURCE customer '{x['cust']}' is not a plan customer this run - row not used"); CSPM_SRC_NOTE[id(x)]='not a plan customer this run'

def usage_cust_label(nm):
    """Column name of a customer on 'Usage per module' (user 4-Dec-2026): company filler words and ' - project' left out ('Lucky 7 Solar Farm LLC' = Lucky 7,
       'PGR Ho-fel - Fundamental' = PGR Ho-fel); the 'Cleanera' spelling = 'Clenera'. Presentation only."""
    s_=re.split(r'\s+-\s+',re.sub(r'\([^)]*\)','',str(nm or '')))[0]
    w_=[x_ for x_ in s_.split() if x_.lower().strip('.,') not in ('solar','farm','llc','inc','corp','ltd')]
    return re.sub(r'(?i)^cleanera\b','Clenera',' '.join(w_) or str(nm or '').strip())
def usage_per_module_table():
    """4_Status 'Usage per module' = the PPC sheet of the same name (the ONLY BOM source, user 4-Dec-2026). Returns (columns, rows); a row = dict(code, name, uom, group, src, q = {column: qty}, cat)."""
    cols,rows=upm_read()
    return cols,[dict(code=x['code'],name=x['name'],uom=x['uom'],group=x['group'],src='PPC Usage per module',q=dict(x['q']),cat=x['cat']) for x in rows if x['q']]
def bom_line_keys(cu_n):
    """Lines a row of the customer's usage per module is for (Imperial column): its usage per module is worked out per line there."""
    return sorted(UBOM_LKEYS.get(cu_n,set()))
def bom_usage_src(mat, cs, pp_row):
    """(usage per module, source) from the PPC sheet 'Usage per module'; source '' when not used."""
    u=bom_usage(mat,cs,pp_row); return u,('Usage per module' if u else '')

def bom_usage(mat, cs, pp_row):
    """Usage per module of a material for one Production Plan row (customer / line), straight from the PPC sheet 'Usage per module'."""
    cu_n=_norm(pp_row.get('cust'))
    if cs:
        lk_=_line_key(pp_row.get('line')) if pp_row.get('line') not in (None,'') else None
        src_=cspm_source(pp_row.get('cust'),pp_row.get('line'))[0]      # own CS / PM rows, else Settings CS/PM SOURCE (= cspm_from_bom_pp)
        qs_=CS_LINES.get((src_,mat),[]) if src_ else []
        if lk_ is None:                      # no line given: the largest usage over the customer's line groups (Imperial column not added to its own column)
            ks_={k for _,ls_ in qs_ if ls_ for k in ls_}
            return max([sum(q_ for q_,ls_ in qs_ if not ls_ or k in ls_) for k in ks_|{'(other)'}]) if ks_ else sum(q_ for q_,_ in qs_)
        if oem_ignored(mat,pp_row.get('line')): return 0.0     # Settings IGNORE FOR OEM
        return sum(q_ for q_,ls_ in qs_ if not ls_ or lk_ in ls_)     # a row for other lines only does not count here
    return ubom_rate(cu_n,mat,BOM_ALIAS[0],BOM_ALIAS[1],None,None,pp_row.get('line')) or 0.0

def upm_cust_map():
    """MIS customer name (normalised) -> plan customer (normalised) that has columns on 'Usage per module' (Settings MIS LINK)."""
    ucu={}
    for cu_k,L_ in LINKS.items():
        if _norm(cu_k) in UBOM_RM: ucu.setdefault(_norm(L_.get('mis') or cu_k),_norm(cu_k)); ucu.setdefault(_norm(cu_k),_norm(cu_k))
    for k_ in UBOM_RM: ucu.setdefault(k_,k_)
    return ucu
def rm_plan_from_mis(DS, mis_path, modplan, lineplan=None):
    """Raw-material plan. RM USAGE ALWAYS COMES FROM MIS (your BOM is used for CS / PM only):
         plan = MIS usage per module (Total Plan Req: requirement / modules, all dates) x YOUR modules (Production Plan, via modplan).
       Only for MIS customers of a BOM Name that your Production Plan does not have is the MIS requirement (Total Plan Req) used as it is -
       and only on lines your Production Plan does not have (user 1-Dec-2026, checker: MIS 'Imperial Star' Banita (Encap)_IM came on top of
       the PPC 'Imperial' plan = Imperial counted twice). A line in your plan = your plan only (`_line_key`).
       Returns new blocks (copies of DS['blocks'] with plan, cust_plan, cust_line, plan_all and plan_basis set)."""
    import copy
    dates=DS['dates']; nd=len(dates); idx={pd.Timestamp(d).normalize():k for k,d in enumerate(dates)}
    wb=wb_ro(mis_path); req={}; reql={}; lineplan=lineplan or {}
    pp_lines={_line_key(ln) for cs_ in lineplan.values() for ls_ in cs_.values() for ln in ls_}   # lines of YOUR plan
    swp_={o_:(n_,(DS.get('alias_factor') or {}).get(o_,1.0)) for n_,o_ in CODE_SWAP.items()}   # MIS code -> your BOM code (x roll-length factor)
    for r in wb['Total Plan Req'].iter_rows(min_row=2,values_only=True):
        if not tp_ok(r,DS['plant']) or not isinstance(r[0],(dt.datetime,dt.date)) or not isinstance(r[14],(int,float)): continue
        c=str(r[10] or '').strip(); bn=str(r[4] or '').strip(); cu=' '.join(str(r[2] or '').split())
        if c in swp_:                                      # MIS requirement of a swapped tape code -> your BOM code, in its unit
            r=list(r); c,f_=swp_[c]; r[14]=r[14]*f_
        k=idx.get(pd.Timestamp(r[0]).normalize())
        if k is None: continue
        req.setdefault(c,{}).setdefault(bn,{}).setdefault(cu,[0.0]*nd)[k]+=r[14]
        ln_=' '.join(str(r[1] or '').split()); reql.setdefault((c,bn,cu),{}).setdefault(ln_,[0.0]*nd)[k]+=r[14]
    alias=DS.get('alias') or {}; fac=DS.get('alias_factor') or {}
    load_rates(alias,fac)                                       # usage per module = the PPC sheet 'Usage per module' ONLY (user 4-Dec-2026)
    ucu=upm_cust_map()                           # MIS customer -> your customer (normalised) on the sheet 'Usage per module'
    bom_unplanned_warn(modplan,ucu,alias)
    out=[]
    for b0 in DS['blocks']:
        b=copy.copy(b0); c=b['mat']
        plan=[0.0]*nd; cust={}; cl={}; used_rate=[]; used_mis=[]; pls=b['plan_lines']=[]     # plan_lines: ALERT Plan lines (formulas sheet)
        def addl(cu,ln,v,f=1.0):
            a_=cl.setdefault((cu,ln or None),[0.0]*nd)
            for k in range(nd): a_[k]+=f*v[k]
        bns_=set((req.get(c) or {}).keys())|{bn_ for bn_,cs_ in modplan.items() if any(ubom_rate_any(ucu.get(_norm(cu_)),c,alias,fac,b0.get('uom'),b0.get('common')) for cu_ in cs_)}
        for bn in sorted(bns_):                              # MIS BOM Names of this material + those where your BOM uses it
            covered={_norm(cu_) for cu_ in (modplan.get(bn) or {})}      # plan customers: demand = modules x 'Usage per module' (a part the sheet does not list = no demand), never the MIS requirement
            if modplan.get(bn) and (any(ubom_rate_any(ucu.get(_norm(cu_)),c,alias,fac,b0.get('uom'),b0.get('common')) for cu_ in modplan[bn])):
                for cu,v in modplan[bn].items():                    # usage per module = PPC sheet 'Usage per module' (`ubom_rate`)
                    cu_n=ucu.get(_norm(cu)); lines_=(lineplan.get(bn) or {}).get(cu)
                    rt_=lambda ln_: ((ubom_rate(cu_n,c,alias,fac,b0.get('uom'),b0.get('common'),ln_) if cu_n else None) or 0.0,'upm')
                    if lines_ and cu_n and (bom_line_keys(cu_n) or c in OEM_IGNORE):     # a line-only Settings row: usage per line (modules on no line = all-line usage)
                        rest_=[max(0.0,v[k]-sum(lv[k] for lv in lines_.values())) for k in range(nd)]
                        segs=[(ln,lv)+rt_(ln) for ln,lv in lines_.items()]+([(None,rest_)+rt_(None)] if any(x_>1e-9 for x_ in rest_) else [])
                        tot_=None
                    else:
                        r_,s_=rt_(None); segs=[(ln,lv,r_,s_) for ln,lv in (lines_ or {None:v}).items()]; tot_=(r_,s_)
                    if not any(r_ for _,_,r_,_ in segs): continue
                    arr=cust.setdefault(cu,[0.0]*nd)
                    if tot_:                                        # one rate: plan from the customer total, lines for the split
                        for k in range(nd): plan[k]+=tot_[0]*v[k]; arr[k]+=tot_[0]*v[k]
                    for ln,lv,r_,s_ in segs:
                        if not r_: continue
                        tag_=f'Usage per module ({cu})'
                        if tag_ not in used_rate: used_rate.append(tag_)
                        if not tot_:
                            for k in range(nd): plan[k]+=r_*lv[k]; arr[k]+=r_*lv[k]
                        addl(cu,ln,lv,r_); pls.append(dict(cu=cu,ln=ln,bn=bn,rate=r_,mods=list(lv),src=tag_))
            # MIS customers of this BOM Name that your Production Plan does not have: MIS requirement as it is
            for cu,v in ((req.get(c) or {}).get(bn) or {}).items():
                if _norm(cu) in covered or not any(v): continue
                lns_={ln:lv for ln,lv in (reql.get((c,bn,cu)) or {None:v}).items() if ln is None or _line_key(ln) not in pp_lines}
                if not any(any(lv) for lv in lns_.values()): continue
                if bn not in used_mis: used_mis.append(bn)
                arr=cust.setdefault(cu,[0.0]*nd)
                for ln,lv in lns_.items():
                    for k in range(nd): plan[k]+=lv[k]; arr[k]+=lv[k]
                    addl(cu,ln,lv); pls.append(dict(cu=cu,ln=ln,bn=bn,rate=1.0,mods=list(lv),src=f'MIS requirement {bn} (quantity, not modules)'))
        b['plan']=plan; b['cust_plan']=dict(sorted({k:v for k,v in cust.items() if any(v)}.items(),key=lambda kv:-sum(kv[1])))
        b['cust_line']=dict(sorted({k:v for k,v in cl.items() if any(v)}.items(),key=lambda kv:(-sum(cust.get(kv[0][0],[0])),kv[0][0],str(kv[0][1]))))
        b['plan_all']={pd.Timestamp(dates[k]).normalize():plan[k] for k in range(nd) if plan[k]}
        parts=[('Usage x your plan: '+', '.join(used_rate)) if used_rate else '',('MIS plan (not in your plan): '+', '.join(used_mis)) if used_mis else '']
        b['plan_basis']=' | '.join(p_ for p_ in parts if p_)
        out.append(b)
    return out

def bom_unplanned_warn(modplan, ucu, alias):
    """Rule 8 (never drop BOM demand silently): a code of 'Usage per module' that is no planned material (a suffix other than '-DCR', `BOM_UNPLANNED`) = WARNING when a plan customer
       with modules has it on the sheet (its demand is not counted)."""
    for c_,ds_ in BOM_UNPLANNED.items():
        who_=[]
        for bn_,cs_ in modplan.items():
            for cu_ in cs_:
                cu_n=ucu.get(_norm(cu_))
                if not cu_n or c_ not in (UBOM_RM.get(cu_n) or {}) or not any(cs_[cu_]): continue
                if cu_ not in who_: who_.append(cu_)
        if who_: _swap_note(f"WARNING: 'Usage per module' code {c_} ({ds_}) is not a material code the script plans (code with a suffix) - its demand is NOT counted for "
                            +', '.join(who_)+". Use the base code on the sheet.")

BOM_SRC_NAME=[None]

def is_az_line(ln):
    """Arizona-1 / Arizona-2 (PPC) / 'Arizona' (MIS): a line of the Arizona plant = IGNORED, in no calculation or output (user 1-Dec-2026)."""
    return _line_key(ln)=='Arizona'
def _line_key(x):
    """Common production-line key for your Production Plan and MIS: 'USA Line 3' / 'L3' -> 'L3'; Imperial*, Runergy*, Arizona* -> name."""
    t=' '.join(str(x or '').split()).lower()
    m=re.search(r'(?:usa\s*line|^l)\s*(\d+)',t)
    if m: return f'L{m.group(1)}'
    for k in ('imperial','runergy','arizona','inox'):
        if k in t: return k.capitalize()
    return ' '.join(str(x or '').split()) or '(blank)'

def mis_modules_by(mis_path, plant, dates):
    """MIS modules per day by (customer, line key), one count per plan line (date + line + customer + BOM + OA)."""
    wb=wb_ro(mis_path); idx={pd.Timestamp(d).normalize():k for k,d in enumerate(dates)}
    seen=set(); out={}
    for r in wb['Total Plan Req'].iter_rows(min_row=2,values_only=True):
        if not tp_ok(r,plant) or not isinstance(r[0],(dt.datetime,dt.date)) or not isinstance(r[3],(int,float)): continue
        k=idx.get(pd.Timestamp(r[0]).normalize())
        if k is None: continue
        key=(r[0],r[1],r[2],r[4],r[17] if len(r)>17 else None)
        if key in seen: continue
        seen.add(key); cu=' '.join(str(r[2] or '').split())
        out.setdefault((cu,_line_key(r[1])),[0.0]*len(dates))[k]+=r[3]
    return out

def make_plan_compare_xlsx(pp_rows, mis_by, dates, path):
    """Modules: your Production Plan vs MIS, by week - by customer and by production line."""

    AR='Calibri'; NAVY='1F3864'; hf=Font(name=AR,size=9,bold=True,color='FFFFFF'); hfill=PatternFill('solid',fgColor=NAVY)
    bf=Font(name=AR,size=9); bold=Font(name=AR,size=9,bold=True); amber=PatternFill('solid',fgColor='FFEB9C'); green=PatternFill('solid',fgColor='C6EFCE')
    nd=len(dates); per=[]
    for k,d in enumerate(dates):
        mon=pd.Timestamp(d)-pd.Timedelta(days=pd.Timestamp(d).weekday())
        if per and per[-1][0]==mon: per[-1][2]=k
        else: per.append([mon,k,k])
    wb=Workbook(); ws=wb.active; ws.title='Plan Compare'
    ws['A1']='Module plan compare - your Production Plan vs MIS Total Plan Req (modules per week)'; ws['A1'].font=Font(name=AR,size=14,bold=True,color=NAVY)
    ws['A2']=(f'From {pd.Timestamp(dates[0]):%d-%b-%Y}, {nd} days. MIS modules counted once per plan line (date + line + customer + BOM + OA). Your customers are matched to MIS customers '
              '(see Module Plan); lines matched as USA Line n = Ln, Imperial*, Runergy*, Arizona*. Difference = yours - MIS; amber = different. The MRP uses YOUR plan.')
    ws['A2'].font=Font(name=AR,size=9,italic=True); ws.merge_cells('A2:Z2'); ws['A2'].alignment=Alignment(wrap_text=True); ws.row_dimensions[2].height=28
    mine_c={}; mine_l={}
    for x in pp_rows or []:
        cu=x.get('mis_cust') or x.get('cust'); lk=_line_key(x.get('line'))
        for dct,key in ((mine_c,cu),(mine_l,lk)):
            a_=dct.setdefault(key,[0.0]*nd)
            for k,v in enumerate(x['v'][:nd]): a_[k]+=v
    mis_c={}; mis_l={}
    for (cu,lk),v in mis_by.items():
        for dct,key in ((mis_c,cu),(mis_l,lk)):
            a_=dct.setdefault(key,[0.0]*nd)
            for k in range(nd): a_[k]+=v[k]
    def table(top,title,keyname,mine,mis):
        ws.cell(top,1,title).font=Font(name=AR,size=12,bold=True,color=NAVY); h=top+1
        for j,t in enumerate([keyname,'Source','Match?','Total']): c=ws.cell(h,1+j,t); c.font=hf; c.fill=hfill; c.alignment=Alignment(horizontal='center')
        for w,(mon,a,z) in enumerate(per): c=ws.cell(h,5+w,mon.to_pydatetime()); c.number_format='dd-mmm'; c.font=hf; c.fill=hfill; c.alignment=Alignment(horizontal='center')
        keys=sorted(set(mine)|set(mis),key=lambda k_:-(sum(mine.get(k_,[0]))+sum(mis.get(k_,[0]))))
        keys=[k_ for k_ in keys if sum(mine.get(k_,[0]))+sum(mis.get(k_,[0]))>0]
        r=h+1; tm=[0.0]*len(per); tx=[0.0]*len(per); nd_diff=0
        for k_ in keys+['TOTAL']:
            if k_=='TOTAL': wm,wx=tm,tx
            else:
                a_=mine.get(k_,[0.0]*nd); b_=mis.get(k_,[0.0]*nd)
                wm=[sum(a_[a:z+1]) for _,a,z in per]; wx=[sum(b_[a:z+1]) for _,a,z in per]
                tm=[p+q for p,q in zip(tm,wm)]; tx=[p+q for p,q in zip(tx,wx)]
            diff=[p-q for p,q in zip(wm,wx)]; same=all(abs(d_)<0.5 for d_ in diff)
            for i_,(src,vals) in enumerate((('Your Production Plan',wm),('MIS',wx),('Difference',diff))):
                rr=r+i_; fnt=bold if (k_=='TOTAL' or src=='Difference') else bf
                ws.cell(rr,1,k_).font=fnt; ws.cell(rr,2,src).font=fnt
                c=ws.cell(rr,4,sum(vals)); c.number_format='#,##0;-#,##0;"-"'; c.font=fnt
                for w,v in enumerate(vals):
                    c=ws.cell(rr,5+w,v); c.number_format='#,##0;-#,##0;"-"'; c.font=fnt
                    if src=='Difference' and abs(v)>=0.5: c.fill=amber
                if src=='Difference':
                    c=ws.cell(rr,3,'Match' if same else 'Different'); c.font=bold; c.fill=green if same else amber
                    if not same: ws.cell(rr,4).fill=amber
            if not same and k_!='TOTAL': nd_diff+=1
            r+=3
        return r+1,nd_diff,len(keys)
    nxt,dc,nc=table(4,'By customer','Customer',mine_c,mis_c)
    _,dl,nl=table(nxt+1,'By production line','Production line',mine_l,mis_l)
    ws.cell(3,1,f'Different: {dc} of {nc} customers, {dl} of {nl} production lines.').font=Font(name=AR,size=10,bold=True,color='9C0006')
    ws.column_dimensions['A'].width=28; ws.column_dimensions['B'].width=20; ws.column_dimensions['C'].width=10; ws.column_dimensions['D'].width=11
    for w in range(len(per)): ws.column_dimensions[L(5+w)].width=9
    ws.freeze_panes='E6'; ws.sheet_view.zoomScale=90; wb.save(path)
    return dc,dl

def make_no_demand_xlsx(DS, mis_path, bom, modplan, path):
    """Materials with stock (or supply coming) but NO demand in the horizon:
       A) MRP materials whose plan is 0;  B) other RM codes with stock in MB52 (plant + warehouse) or JW that are neither in the MIS plan
       (Total Plan Req, horizon) nor in your BOM for a model that is planned, nor an alternate code of a planned material."""
    from openpyxl.styles import Border, Side
    from openpyxl.worksheet.table import Table, TableStyleInfo
    AR='Calibri'; NAVY='1F3864'; thin=Side(style='thin',color='BFBFBF'); bd=Border(left=thin,right=thin,top=thin,bottom=thin)
    dates=DS['dates']; d0=pd.Timestamp(dates[0]).normalize(); dN=pd.Timestamp(dates[-1]).normalize()
    mis=wb_ro(mis_path)
    plant=DS['plant'].upper(); stock={}; desc={}; uom={}; wh={}
    for r in mis['MB52'].iter_rows(min_row=2,values_only=True):
        pn=str(r[13] or '').strip().upper()
        if pn not in (plant,plant+' WAREHOUSE'): continue
        c=str(r[2] or '').strip(); q=r[14] if isinstance(r[14],(int,float)) else 0
        stock[c]=stock.get(c,0.0)+q; desc.setdefault(c,r[5]); uom.setdefault(c,r[7])
        if pn.endswith('WAREHOUSE'): wh[c]=wh.get(c,0.0)+q
    jw={}
    for r in mis['RM Status for OEM JW'].iter_rows(min_row=2,values_only=True):
        if r and r[1] and isinstance(r[11],(int,float)) and r[11]: jw[str(r[1]).strip()]=jw.get(str(r[1]).strip(),0.0)+r[11]
    intr={}
    for r in list(mis['In Transit'].iter_rows(values_only=True))[1:]:
        if len(r)>39 and isinstance(r[34],(int,float)) and r[34]>0 and it_ok(r): intr[str(r[39] or '').strip()]=intr.get(str(r[39] or '').strip(),0.0)+r[34]
    planned=set()
    for r in mis['Total Plan Req'].iter_rows(min_row=2,values_only=True):
        if tp_ok(r,DS['plant']) and isinstance(r[0],(dt.datetime,dt.date)) and d0<=pd.Timestamp(r[0]).normalize()<=dN and isinstance(r[14],(int,float)) and r[14]>0:
            planned.add(str(r[10] or '').strip())
    live_bn={bn for bn,cu in (modplan or {}).items() if any(any(v) for v in cu.values())}
    for d in bom or []:
        if str(d.get('MIS BOM Name') or '').strip() in live_bn and d.get('Component'): planned.add(str(d['Component']).strip())
    alias=DS.get('alias') or {}
    blocks={b['mat']:b for b in DS['blocks']}
    for c,dc in alias.items():
        if dc in blocks and sum(blocks[dc]['plan'])>0: planned.add(c)
    rows=[]
    for b in DS['blocks']:
        if sum(b['plan'])>0: continue
        sup=sum(b['transit'])+sum(b.get('openpo') or [0])
        if b['stock']>0 or sup>0:
            rows.append(('A  MRP material, plan = 0','PM / CS' if b.get('count_stock') else 'RM',b['common'],b['mat'],b.get('uom'),b['stock'],0.0,sum(b['transit']),sum(b.get('openpo') or [0]),
                         'In the MRP but no customer plan uses it in the horizon'+(' (check the BOM / MIS BOM Name)' if b.get('count_stock') else '')))
    for c in sorted(set(stock)|set(jw)):
        if not c.upper().startswith('RM') or c in blocks or c in planned: continue
        q=stock.get(c,0.0); j=jw.get(c,0.0)
        if q<=0 and j<=0: continue
        if c.upper().startswith('RMFCM'):     # cells: planned by bin / efficiency, not by one code - kept apart
            rows.append(('C  Cells (not planned by this MRP)','Cell',str(desc.get(c) or ''),c,uom.get(c),q,j,intr.get(c,0.0),0.0,
                         'Cells are not in the MIS plan; your BOM names one cell code per model, so other bins / efficiencies show here - check with production'))
            continue
        why='Alternate code of a material with no plan' if c in alias else 'Not in the MIS plan and not in your BOM for a planned model'
        rows.append(('B  Other RM with stock','RM',str(desc.get(c) or ''),c,uom.get(c),q,j,intr.get(c,0.0),0.0,why))
    wb=Workbook(); ws=wb.active; ws.title='No Demand'
    ws['A1']='Materials with no demand plan - stock or supply but nothing planned to use it'; ws['A1'].font=Font(name=AR,size=14,bold=True,color=NAVY)
    ws['A2']=(f'Horizon {d0:%d-%b-%Y} to {dN:%d-%b-%Y}. Demand = MIS plan (Total Plan Req) or your BOM for a planned model (your Production Plan). '
              'Stock = MB52 (or the PPC Count when counted); JW = RM Status for OEM JW (counted in the stock); CS / PM stock = PPC Count. Use it to stop new orders, re-use or return slow stock.')
    ws['A2'].font=Font(name=AR,size=9,italic=True); ws.merge_cells('A2:J2'); ws['A2'].alignment=Alignment(wrap_text=True); ws.row_dimensions[2].height=28
    H=['Group','Type','Material','Code','UOM','Stock','JW at OEM','In transit (PPC)','Open PO (PPC PR_PO)','Why no demand']
    for j,h in enumerate(H,1):
        c=ws.cell(4,j,h); c.font=Font(name=AR,size=9,bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor=NAVY); c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); c.border=bd
    rows.sort(key=lambda t:(t[0],-(t[5]+t[6]+t[7]+t[8])))
    for i,t in enumerate(rows):
        for j,v in enumerate(t,1):
            c=ws.cell(5+i,j,round(v,3) if isinstance(v,float) else v); c.font=Font(name=AR,size=9); c.border=bd; c.alignment=Alignment(vertical='top',wrap_text=j in (3,10))
            if j in (6,7,8,9): c.number_format='#,##0.##;-#,##0.##;"-"'
        if t[7] or t[8]:
            ws.cell(5+i,8).fill=PatternFill('solid',fgColor='FFEB9C')
            if t[8]: ws.cell(5+i,9).fill=PatternFill('solid',fgColor='FFEB9C')     # (re-assigning a cell's own fill crashes openpyxl)
    if rows: ws.add_table(Table(displayName='NoDemand',ref=f'A4:J{4+len(rows)}',tableStyleInfo=TableStyleInfo(name='TableStyleLight1',showRowStripes=True)))
    else: ws.cell(5,1,'Every material with stock has a demand plan').font=Font(name=AR,size=10,italic=True)
    ws.cell(3,1,f"{sum(1 for t in rows if t[0].startswith('A'))} MRP materials with plan 0; {sum(1 for t in rows if t[0].startswith('B'))} other RM codes with stock and no demand; "
                 f"{sum(1 for t in rows if t[0].startswith('C'))} cell codes (not planned here). "
                 "Amber = more is still coming (in transit / Open PO).").font=Font(name=AR,size=10,bold=True,color='9C0006')
    for j,w in enumerate([22,9,42,17,7,12,11,12,12,52],1): ws.column_dimensions[L(j)].width=w
    ws.freeze_panes='D5'; set_print(wb.active,'No Demand'); wb.save(path); return len(rows)

MOVE_DAYS=14   # days of expected out / in kept per run in the Movement Log
def read_movement_log(prev_path):
    """Movement Log rows kept in 1_MRP: one row per run date and material."""
    out=[]
    if not prev_path or not os.path.exists(prev_path): return out
    try: wb=wb_ro(prev_path)
    except Exception as _e_: _swallow(3705,_e_); return out
    if 'Movement Log' not in wb.sheetnames: return out
    rows=list(wb['Movement Log'].iter_rows(values_only=True))
    if not rows: return out
    h=list(rows[0])
    for r in rows[1:]:
        if not r or not r[0]: continue
        d=dict(zip(h,r))
        try:
            out.append(dict(date=pd.Timestamp(d['Date']).normalize(),code=str(d['Code']),material=d['Material'],uom=d['UOM'],stock=float(d['Stock'] or 0),
                            oem=(float(d['to OEM Stock']) if isinstance(d.get('to OEM Stock'),(int,float)) else None),
                            plan=[float(x) for x in str(d['Plan next days'] or '').split(';') if x!=''],
                            inb=[float(x) for x in str(d['In transit next days'] or '').split(';') if x!=''],
                            opo=[float(x) for x in str(d['Open PO next days'] or '').split(';') if x!=''],raw=d.get('Raw stock') or '',
                            sup=[(int(a),float(b),c) for a,b,c in (t.split('~',2) for t in str(d.get('In transit by supplier') or '').split('|') if t.count('~')==2)]))
        except Exception as _e_: _swallow(3720,_e_); continue
    return out

def movement_entries(DS):
    d0=pd.Timestamp(DS['dates'][0]).normalize(); out=[]
    for b in DS['blocks']:
        P=b['plan'][:MOVE_DAYS]; I=[a+c for a,c in zip(b['transit'],b['adhoc'])][:MOVE_DAYS]; O=(b.get('openpo') or [0.0]*MOVE_DAYS)[:MOVE_DAYS]
        ts=(DS.get('trans_sup') or {}).get(b['mat'],{})
        sup=[(k,q,sn) for sn,arr in ts.items() for k,q in enumerate(arr[:MOVE_DAYS]) if q>0]
        out.append(dict(date=d0,code=b['mat'],material=b['common'] if not b.get('count_stock') else b['desc'],uom=b.get('uom') or '',stock=float(b['stock']),
                        oem=0.0 if b.get('count_stock') else float(b.get('st_jw') or 0.0),plan=P,inb=I,opo=O,
                        cs=bool(b.get('count_stock')),raw=b.get('raw') or '',sup=sup))
    return out




NO_OEM_KEYS={'L1','L2','L3','L4'}
ATA_SHOW=4          # Arrival at plant: show the next 4 arrival dates, the rest as one total
PLAN_AVG_DAYS=globals().get('PLAN_AVG_DAYS',49)     # Action List daily plan = average of the next N days that have production (> 0) - fixed (user 21-Nov-2026), not a Settings row
def calc_layout(A, RM_):
    """Row positions on the two calculation sheets, decided before the Action List is written (its formulas point at them)."""
    tg=[]; r=2
    for x in A:
        for lk,u in sorted((x.get('tgt_use') or {}).items()):
            tg.append(dict(code=x['b']['mat'],lk=lk,use=u,row=r)); r+=1
    pl={}; r=3
    for x in A:
        if x['b']['mat'] in RM_: pl[x['b']['mat']]=r; r+=2
    r+=1; pll={}                       # per material and production line (MRP by Line)
    for x in A:
        m=x['b']['mat']
        if m not in RM_: continue
        for lk in dict.fromkeys(_line_key(ln) for (cu,ln) in RM_[m]['custs'] if ln):
            pll[(m,lk)]=r; r+=1
    PLAN_LINE_ROWS.clear(); PLAN_LINE_ROWS.update(pll)
    return tg,pl

def make_calc_target_xlsx(tg, path):
    """Calc Target: per material and line that runs a product using it today: usage per module x the line's daily target."""
    wb=Workbook(); ws=wb.active; ws.title='Calc Target'
    for j,h in enumerate(['Component','Line','Group','Usage per module (product run within the lead time)','Line daily target','Usage/Day (= D x E)'],1): ws.cell(1,j,h).font=Font(bold=True)
    for t in tg:
        r=t['row']; lab,v=EFF_TARGET.get(t['lk'],(t['lk'],0))
        ws.cell(r,1,t['code']); ws.cell(r,2,lab.split(' Production')[0]); ws.cell(r,3,'Lines 1-4' if t['lk'] in NO_OEM_KEYS else 'OEM line')
        ws.cell(r,4,round(t['use'],8)); ws.cell(r,5,f"={TGT_CELL[t['lk']]}" if t['lk'] in TGT_CELL else v); ws.cell(r,6,f'=D{r}*E{r}')
        if t['lk'] not in TGT_CELL: ws.cell(r,7,'no Settings target: highest planned day')
        ws.cell(r,8,t['lk'])
    for j,w in enumerate([17,30,11,14,12,14,34],1): ws.column_dimensions[L(j)].width=w
    wb.save(path)

def make_calc_plan_xlsx(A, RM_, pl, d0, path):
    """Calc Plan: per material 4 rows - plan with OEM (= MRP Daily Gross requirement), its running total, plan without OEM
       (= MRP Daily line rows of USA Lines 1-4), its running total. Inv. Days at daily plan = days until the running total passes the stock."""
    wb=Workbook(); ws=wb.active; ws.title='Calc Plan'
    ws.cell(1,1,f'Plan per day from MRP Daily (formulas) - Action List daily plan = average of the first {PLAN_AVG_DAYS} days (from today) with production > 0').font=Font(bold=True)
    any_=next(iter(RM_.values()),None)
    if not any_: wb.save(path); return
    C0,ND=any_['C0'],any_['ND']
    ws.cell(2,1,'Component'); ws.cell(2,2,'Row')
    for k in range(ND): ws.cell(2,3+k,(d0+pd.Timedelta(days=k)).to_pydatetime()).number_format='dd-mmm'
    for x in A:
        m=x['b']['mat']
        if m not in pl: continue
        rm=RM_[m]; r=pl[m]
        no_oem=[rr for rr,(cu,ln) in zip(rm['rc'],rm['custs']) if ln and _line_key(ln) in NO_OEM_KEYS]
        for i,lab in enumerate(['Plan with OEM','Plan without OEM (Lines 1-4)']):
            ws.cell(r+i,1,m); ws.cell(r+i,2,lab)
        for k in range(ND):
            src=L(C0+k)
            ws.cell(r,3+k,f"='MRP Daily'!{src}{rm['rp']}")
            ws.cell(r+1,3+k,('='+'+'.join(f"'MRP Daily'!{src}{rr}" for rr in no_oem)) if no_oem else 0)
    for (m,lk),r in PLAN_LINE_ROWS.items():          # one row per material and production line
        rm=RM_[m]; rows_l=[rr for rr,(cu,ln) in zip(rm['rc'],rm['custs']) if ln and _line_key(ln)==lk]
        ws.cell(r,1,m); ws.cell(r,2,f'Plan line {lk}')
        for k in range(ND): ws.cell(r,3+k,('='+'+'.join(f"'MRP Daily'!{L(C0+k)}{rr}" for rr in rows_l)) if rows_l else 0)
    ws.column_dimensions['A'].width=17; ws.column_dimensions['B'].width=28
    wb.save(path)



def al_group(h):
    if 'module plan' in h: return 'mp'
    if 'OEM' in h and ('arget' in h or 'lan' in h):
        return ('tg_' if 'arget' in h else 'pl_')+('wo' if 'without OEM' in h else 'w')
    if h in ('Status','Exception message','Action','Owner','Due','Status update','Comment'): return 'work'
    return 'base'
def al_hdr_light(h): return ('day by day' in h) or ('stock only' in h)
def al_hdr_color(h):
    """Action List header colours: PURPLE = daily target, GOLD = daily plan (light = stock only / day by day);
       the scenario (without / with OEM) is the coloured banner in row 3 and the end of the header text."""
    g=al_group(h)
    if g in ('tg_w','tg_wo','pl_w','pl_wo'):
        tgt=g.startswith('tg_')
        if al_hdr_light(h): return 'D9C3E9' if tgt else 'FFE699'
        return '7030A0' if tgt else 'BF8F00'
    return {'work':'595959','mp':'BF8F00'}.get(g,'1F3864')



SUMMARY_LINES=[]; DEF_SHEETS_SEEN=[set()]
def audit_workbook(path):
    DEF_SHEETS_SEEN[0]={str(r[0]).strip().lower() for r in DEFINITIONS}|{p_.strip().lower() for r in DEFINITIONS for p_ in re.split(r' / |, | \(',str(r[0]))}
    """Self-check after every run (your rules): (1) a material short in the plan is never labelled safe on a visible sheet;
       (2) every visible sheet lists materials in the same shortage-risk order as the ALERT sheet (Action List is checked like the others).
       Prints what breaks the rules AND which visible sheets were NOT checked and why."""
    try:
        wb=ro_book(path)                                     # no file handle left open: finalize_sheet_names swaps this file next (Windows)
        if 'ALERT' not in wb.sheetnames: print('NOTE: self-check skipped (no ALERT sheet)'); return
        order=[]; short=set(); STOCKOUT={ALERT_CLS[0][0],ALERT_CLS[1][0]}        # reference list = the ALERT rows (class, then first stock-zero day)
        for r in wb['ALERT'].iter_rows(min_row=ALERT_HR+1,values_only=True):
            cls_,code_=r[1],r[2]
            if not code_ or not isinstance(code_,str) or not re.match(r'^(JW)?(RM|PM)[A-Z]*\d+(-DCR)?$',code_.strip()): continue
            if code_ not in order: order.append(code_)
            if cls_ in STOCKOUT: short.add(code_)                                   # short in the plan (inside or after the transit lead time)
        if not order: print('NOTE: self-check skipped (ALERT sheet has no rows)'); return
        dup_={c for c in order if sum(1 for r in wb['ALERT'].iter_rows(min_row=ALERT_HR+1,min_col=3,max_col=3,values_only=True) if r[0]==c)>1}   # split in 2 ALERT rows (back glass 333 per WSA sheet)
        dup_|={c_ for v_ in SUBG.values() for c_,*_r in v_}           # Settings SUBSTITUTES: the substitute row sits under its material (sub_cover), not in risk order
        rank={c:i for i,c in enumerate([c for c in order if c not in dup_])}; safe={'In stock','In Stock','Excess','Above reorder','OK','No action','covered'}
        issues=[]; NOT_CHECKED=[]; CHECKED=[]
        SKIP={'Settings','Stock Count','BOM','Module Plan','MIS Layout','How it works','Definitions','Movement Log','In Transit Status','RM Issues',
              'Check','Stock Data','No Demand','Substitute Advice','ALERT (formulas)','ALERT Calc','ALERT Plan lines','ALERT Arrival lines','ETD alert'}   # these were hidden (never checked) before all sheets became visible; not in shortage order
        FREE={'ALERT',HEAT_NAME}     # Cover Heatmap: grouped RM / PM / CS (user, Nov 2026), risk order inside each group; ALERT: own order (alert class, first stock-zero day; back glass 333 per customer project): only the 'labelled safe' rule is checked
        for ws in wb.worksheets:
            if ws.sheet_state!='visible': continue
            seq=[]; bad=0; SEVL=[None]
            if ws.title in SKIP:                                         # your input copies / logs kept in source or date order
                NOT_CHECKED.append(f'{ws.title} (source / date order or log)'); continue
            zcol=set()                                                   # 'none' = safe ONLY in a stock-zero column (Short from / First stock-zero day); 'Next arrival none' is not a safe label
            for i,r in enumerate(ws.iter_rows(values_only=True),1):
                if any(isinstance(v,str) and v.strip() in ('Short from','First stock-zero day') for v in r):
                    zcol={j for j,v in enumerate(r) if isinstance(v,str) and v.strip() in ('Short from','First stock-zero day')}
                if not any(v not in (None,'') for v in r):              # blank row: next list starts
                    bad+=sum(1 for a_,b_ in zip(seq,seq[1:]) if rank[b_]<rank[a_]); seq=[]; continue
                sev_=r[0] if r and r[0] in ('High','Medium','Low') else None
                if sev_ and sev_!=SEVL[0]:                                 # Check sheet: each severity group is its own list
                    bad+=sum(1 for a_,b_ in zip(seq,seq[1:]) if rank[b_]<rank[a_]); seq=[]; SEVL[0]=sev_
                codes=[v for v in r[:5] if isinstance(v,str) and v in rank]
                if not codes and any(isinstance(v,str) and v.strip() and not CODE.match(v.strip()) for v in r[:2]) and not any(isinstance(v,(int,float)) for v in r[:6]):
                    bad+=sum(1 for a_,b_ in zip(seq,seq[1:]) if rank[b_]<rank[a_]); seq=[]; continue      # a title / header row: next table starts
                if not codes: continue
                sub_=any(isinstance(v,str) and '| supplier ' in v for v in r[:3])   # supplier sub-row (vp_subs): own risk per supplier, not the material's class
                if codes[0] in short and not sub_ and any(isinstance(v,str) and (v.strip() in safe or (v.strip()=='none' and j in zcol)) for j,v in enumerate(r)): issues.append(f'{ws.title} row {i}: {codes[0]} short but labelled safe')
                if codes[0] not in seq: seq.append(codes[0])                 # a material split in 2 rows (back glass 333 per WSA sheet) counts once
            bad+=sum(1 for a,b in zip(seq,seq[1:]) if rank[b]<rank[a])
            (CHECKED if ws.title not in FREE else NOT_CHECKED).append(ws.title if ws.title not in FREE else f'{ws.title} (order not checked - only the labelled-safe rule)')
            if bad and ws.title not in FREE: issues.append(f'{ws.title}: {bad} places out of shortage-risk order')
        print(('Self-check (shortage-risk rules): no problems found' if not issues else 'Self-check WARNING:\n  '+'\n  '.join(issues[:10]))
              +f"\n  Order checked on {len(CHECKED)} sheet(s): {', '.join(CHECKED)}\n  NOT checked ({len(NOT_CHECKED)}): {'; '.join(NOT_CHECKED)}")
        SUMMARY_LINES.append(f'Self-check order test NOT applied to {len(NOT_CHECKED)} sheet(s) (listed above in the Self-check lines)')
        miss_=[w_.title for w_ in wb.worksheets if w_.title!='Definitions' and w_.title.lower() not in DEF_SHEETS_SEEN[0]]
        if miss_: print('WARNING: sheets with NO row on the Definitions sheet: '+', '.join(miss_)); SUMMARY_LINES.append('Sheets without a Definitions row: '+', '.join(miss_))
        else: print('Definitions check: every sheet of this workbook has a row on the Definitions sheet')
    except Exception as ex_: print(f'NOTE: self-check skipped ({type(ex_).__name__})')


def run_summary(title, extra=()):
    """What this run did NOT count / skipped / swallowed - printed and appended to 7_Summary_<date>.txt next to the outputs."""
    L_=[f'--- RUN SUMMARY: {title} ---']
    L_+=list(extra)
    gu_=sorted(globals().get('GR_UNIT_SKIP') or ())
    if gu_: L_.append('WARNING: SAP GR not added to the count roll-forward - GR unit differs from the count unit and the code is not in your BOM (no conversion): '+', '.join(f'{c} ({u} vs {k})' for c,u,k in gu_)+'. Add the code to your BOM / PPC Count Quantity to convert it.')
    un_=sorted(UNIT_NONE.items())
    if un_: L_.append('WARNING: quantities LEFT OUT of the numbers - no conversion to your BOM unit (rule 8; 1_MRP Check "UNIT ?"): '+'; '.join(f'{c} {q:,.0f} {u} (BOM {b}, {src}, {n} line(s))' for (src,c,u,b),(n,q) in un_)+" - put the BOM units per unit on a PPC Count row (Base Unit, BOM UOM, Quantity)")
    L_+=[m_ for m_ in RUN_NOTES if m_.startswith(('WARNING','ERROR'))]
    L_+=[m_ for m_ in RUN_NOTES if m_.startswith('NOTE')]
    L_+=list(SUMMARY_LINES)
    if SWALLOWED:
        L_.append(f'{len(SWALLOWED)} silent error handler(s) caught an error this run (script line: count, error) - mostly file probing, but check any that look like data:')
        L_+=[f'  line {k}: x{v[0]} {v[1]}: {v[2]}' for k,v in sorted(SWALLOWED.items())]
    else: L_.append('No silent error handler caught an error this run.')
    for l_ in L_: _bi.print(l_)
    try:
        fp_=summary_path()
        with open(fp_,'a',encoding='utf-8') as h_: h_.write('\n'.join(L_)+'\n\n')
    except Exception as e_: _bi.print(f'NOTE: 7_Summary file not written ({e_})')

POST={'path':None,'wb':None}
def post_wb(path):
    """The finished workbook is opened ONCE for all finishing steps (dashboards, sheets, style) and saved once (post_flush)."""
    if POST['path']!=path or POST['wb'] is None: POST['wb']=load_workbook(path); POST['path']=path
    return POST['wb']
def post_flush(path):
    if POST['wb'] is not None and POST['path']==path: _safe_save(POST['wb'],path)
    POST['wb']=None; POST['path']=None

def _fix_views(wb):
    """Excel 'Repaired Records: View from /xl/worksheets/sheetN.xml' (user, Nov 2026): a sheet whose frozen pane was removed
       (_tidy_dashboard, no freeze) kept its <selection pane="..."> entries - pointing at panes that no longer exist, and doubled.
       Every sheet: no pane -> one plain selection; a pane -> one selection per pane that exists for that split (last one kept)."""
    from openpyxl.worksheet.views import Selection
    for ws_ in wb.worksheets:
        try:
            sv_=ws_.sheet_view; sel_=list(sv_.selection or [])
            act_=next((x.activeCell for x in reversed(sel_) if x.activeCell),None) or 'A1'
            pn_=sv_.pane
            if pn_ is None or not (pn_.xSplit or pn_.ySplit):
                sv_.pane=None; sv_.selection=[Selection(activeCell=act_,sqref=act_)]; continue
            ok_={'bottomRight','topRight','bottomLeft'} if (pn_.xSplit and pn_.ySplit) else ({'topRight'} if pn_.xSplit else {'bottomLeft'})
            keep_={}
            for x in sel_:
                if x.pane in ok_: keep_[x.pane]=x
            if not keep_: keep_={pn_.activePane or sorted(ok_)[0]:Selection(pane=pn_.activePane or sorted(ok_)[0],activeCell=act_,sqref=act_)}
            sv_.selection=[keep_[k] for k in ('topRight','bottomLeft','bottomRight') if k in keep_]
        except Exception as _e_: _swallow(0,_e_)
def _safe_save(wb, path):
    """Save to a temporary file first and replace the real file only when the save worked - a failing step never damages 1_MRP."""
    _fix_views(wb)
    print_a4_all(wb,'Daily Material Status' if os.path.basename(path).startswith(OUT_NAME['dms']) else 'MRP Daily')
    tmp_=path+'.saving.xlsx'
    try:
        wb.save(tmp_); _mv(tmp_,path)
    finally:
        if os.path.exists(tmp_):
            try: os.remove(tmp_)
            except OSError: pass



def strip_code(t):
    """Alternative text without material codes: 'RMJUB00000072 JB 500/30A: 115,961 (Pepper)' -> 'JB 500/30A: 115,961 (Pepper)'."""
    return re.sub(r'\b(RM|PM|CS)[A-Z]*\d{5,}\s*','',str(t or '')).strip() or None
def is_rm(code): return str(code or '').upper().startswith('RM')


def risk_info(x, d0):
    """Shortage risk of one material: first short day (projected stock incl. in transit < 0), lead time, class, short date."""
    w_=x.get('wins') or []; k=w_[0][0] if w_ else None; lt=int(x['b'].get('lt_used') or 0); td=x.get('pl_days')     # days at the module plan
    if x.get('no_demand'): return dict(k=None,lt=lt,cls='No demand',date=None)      # no demand = never Critical / At risk / Watch / Short
    cls=('ALERT' if (k is not None and k<lt) else ('Short later' if k is not None else ('Under lead time' if (td is not None and td<tgt_days(lt)) else ('OK' if x.get('pl_need') else 'No need'))))
    return dict(k=k,lt=lt,cls=cls,date=(d0+pd.Timedelta(days=k)) if k is not None else None)
SUBG={}    # Settings SUBSTITUTES between two MRP materials: main code -> [(substitute code, factor, use from, use until)] - NOT pooled (user 25-Nov-2026)
CUST_FIX_=[]     # customer spellings matched to the BOM
NODEM_=[]            # materials with no demand in this run (mat, name, why)
RISK_RANK={}       # material -> rank (0 = highest shortage risk), same order as the Action List, used by every sheet
def set_risk_rank(A, d0):
    """Rank all materials by shortage risk: ALERT (earliest first) > short later (earliest first) > under the lead time (lowest days) > the rest."""
    G={'ALERT':0,'Short later':1,'Under lead time':2,'Under lead time later':2.5,'OK':3,'No need':4,'No demand':5}   # same six groups as the ALERT sheet
    def key(x):
        ri=risk_info(x,d0); td=x.get('pl_days'); cl=ri['cls']; k_=ri['k']
        if cl=='OK':                                                  # ALERT class 'Under lead time': STORE stock alone covers < the lead time (in transit may cover it)
            st_=float(x['b'].get('stock') or 0.0); nd_=x.get('pl_need')
            if nd_ and max(0.0,st_)/nd_<tgt_days(x['b'].get('lt_used')): cl='Under lead time'
        if cl=='OK':                                                  # ALERT class 'Under lead time later': cover falls below the lead time within 16 weeks
            S_=x.get('S') or []; nd_=x.get('pl_need')
            t_=next((i for i in range(min(len(S_),ALERT_HORIZON)) if nd_ and S_[i]/nd_<tgt_days(x['b'].get('lt_used'))),None)
            if t_ is not None: cl='Under lead time later'; k_=t_
        return (G[cl],k_ if k_ is not None else 0,td if td is not None else 1e9,str(x['b'].get('common') or ''))
    RISK_RANK.clear(); RISK_RANK.update({x['b']['mat']:i for i,x in enumerate(sorted(A,key=key))})
def rrank(code): return RISK_RANK.get(code,10**6)
def short_lt_text(x, d0):
    """All periods with stock below zero that START inside the material transit lead time ('05-Nov → 07-Nov (3 d); 20-Nov → beyond 21-Mar');
       else the first stock-zero day after the transit lead time; else 'not short'. Returns (text, number of periods inside the transit lead time)."""
    if x.get('no_demand'): return 'No demand',0
    w_=x.get('wins') or []; lt_=int(x['b'].get('lt_used') or 0)
    if not w_: return 'not short',0
    D=lambda k: d0+pd.Timedelta(days=k)
    ins=[w for w in w_ if w[0]<lt_]
    if ins:
        return ';\n'.join(f"{D(a):%d-%b} → "+(f"beyond {D(z):%d-%b}" if op else f"{D(z):%d-%b} ({z-a+1} d)") for a,z,op in ins),len(ins)
    return f"{D(w_[0][0]):%d-%b} (after transit lead time {lt_} d)",0

