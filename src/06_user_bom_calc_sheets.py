# ===================== YOUR BOM (MRP.xlsx 'BOM' sheet) - new layout =====================
BOM_HDR_MAP={'customer name':'Customer','customer':'Customer','material code':'Component','component':'Component',
             'material description':'Component desciption','component desciption':'Component desciption','component description':'Component desciption',
             'per module consumption':'Quantity','quantity':'Quantity','uom':'UoM','module model':'Module Model','material group':'Material group',
             'module type':'Module type','valid from':'Valid From','valid to':'Valid to','mis bom name':'MIS BOM Name',
             'fg material':'FG Material','material':'Component','description':'Component desciption','qty per module':'Quantity','line #':'Line #',
             'customers':'Customer group','supplier code':'Supplier Code','line':'Line list'}
PP_MODELS={}       # Production Plan customer -> Module Model (to link the BOM's FG Material / customer group to your customers)
def _model_prefix(m):
    m=str(m or '').strip().upper(); i=m.find('-MC4')
    return m[:i+4] if i>0 else m[:22]
PP_CUSTS=[]        # every Production Plan customer name (to match the names in the PPC BOM 'Customers' column)
NO_FG='(no FG Material) '     # FG key of a PPC BOM block with a blank FG Material: this + its 'Customers' text (`bom_rows_std`)
BOM_CUST_NOTE=set()   # console WARNING / NOTE lines of `bom_cust_names` already printed (bom_rows_std runs several times)
def load_pp_models(mrp_path):
    PP_MODELS.clear(); PP_CUSTS.clear()
    try:
        for r in pp_rows_std(wb_ro(mrp_path)['Production Plan']):
            if r and r[3] and ' '.join(str(r[3]).split()) not in PP_CUSTS: PP_CUSTS.append(' '.join(str(r[3]).split()))
            if r and r[3] and len(r)>7 and isinstance(r[7],str) and r[7].upper().startswith('BIN'): PP_MODELS.setdefault(' '.join(str(r[3]).split()),r[7])
    except Exception as _e_: _swallow(3235,_e_); pass
def _bom_cust_plan(nm):
    """One name of the PPC BOM 'Customers' list -> the Production Plan spelling ('PGR-Ho Fel' = 'PGR Ho-fel - Fundamental'):
       same name; else same letters / digits, or one name starts with the other, ONE plan customer only; else the name as written."""
    k=_norm(nm); hit=[c for c in PP_CUSTS if _norm(c)==k]
    if hit: return hit[0]
    a=re.sub(r'[^a-z0-9]','',k)
    if len(a)<4: return nm
    b={c:re.sub(r'[^a-z0-9]','',_norm(c)) for c in PP_CUSTS}
    hit=[c for c,x in b.items() if x==a] or [c for c,x in b.items() if len(x)>=4 and (x.startswith(a) or a.startswith(x))]
    return hit[0] if len(hit)==1 else nm
def bom_cust_names(rows_d):
    """PPC BOM 'Customers' column (user 1-Dec-2026: every customer that uses the FG Material's BOM, comma separated) ->
       {FG Material: [plan customer names]}. A plan customer listed on NO FG Material keeps the MRP.xlsx 'Index' Module Model link
       (`PP_MODELS`, same model up to '-MC4'); a customer gets ONE FG Material (listed twice = first one + WARNING)."""
    if not PP_MODELS and not PP_CUSTS and SETTINGS_SRC and SETTINGS_SRC[0]: load_pp_models(SETTINGS_SRC[0])
    out={}; own={}
    for d in rows_d:
        fg=d.get('FG Material')
        if not fg or d.get('Customer') or fg in out: continue
        out[fg]=[]
        for nm in re.split(r'[,;\n]+',str(d.get('Customer group') or '')):
            nm=' '.join(nm.split())
            if not nm: continue
            cu=_bom_cust_plan(nm)
            if own.get(_norm(cu),fg)!=fg:
                m_=f"WARNING: PPC BOM 'Customers': {cu} is listed on {own[_norm(cu)]} AND {fg} - {own[_norm(cu)]} used (list a customer on ONE FG Material)"
                if m_ not in BOM_CUST_NOTE: BOM_CUST_NOTE.add(m_); print(m_,flush=True)
                continue
            if _norm(cu) in own: continue
            own[_norm(cu)]=fg; out[fg].append(cu)
            if cu==nm and PP_CUSTS and _norm(nm) not in {_norm(c) for c in PP_CUSTS}:
                m_=f"NOTE: PPC BOM 'Customers' name '{nm}' ({fg}) is not a customer of the module plan (no demand on it)"
                if m_ not in BOM_CUST_NOTE: BOM_CUST_NOTE.add(m_); print(m_,flush=True)
    for fg in out:                                       # Index Module Model link for plan customers on no list
        pre=_model_prefix(fg)
        for cu,mdl in PP_MODELS.items():
            if _model_prefix(mdl)==pre and _norm(cu) not in own: own[_norm(cu)]=fg; out[fg].append(cu)
    return out
def _row_names(t):
    return {_norm(_bom_cust_plan(' '.join(n.split()))):_bom_cust_plan(' '.join(n.split())) for n in re.split(r'[,;\n]+',str(t or '')) if n.strip()}
def _row_lines(t):
    return frozenset(_line_key(n) for n in re.split(r'[,;\n]+',str(t or '')) if n.strip())
def row_scope(d, d0):
    """(customers, lines) a PPC BOM row is for when its OWN 'Customers' / 'Line' columns are NARROWER than the FG Material's first row (user 3-Dec-2026, PMPKM00000527
       'Rowdy Creek, Banita / Imperial' under a Lucky 7 / Pepper BOM): ({normalised: plan name} of its own customers, or None = the FG's list, frozenset of line keys or None = all lines)."""
    c_=_row_names(d.get('Customer group')); c0=_row_names((d0 or {}).get('Customer group'))
    l_=_row_lines(d.get('Line list')); l0=_row_lines((d0 or {}).get('Line list'))
    return (c_ if c_ and set(c_)!=set(c0) else None),(l_ if l_ and l_!=l0 else None)
def bom_rows_std(rows):
    """Rows of your BOM sheet with standard field names, old layout (Customer / Component / Quantity) or new layout
       (Customer Name / Material Code / Per module Consumption). Returns (list of dicts) or None when no header is found."""
    for i,r in enumerate(rows[:10]):
        hl=[' '.join(str(x or '').split()).lower() for x in r]
        if ('component' in hl and 'quantity' in hl) or ('material code' in hl and 'per module consumption' in hl) or ('material' in hl and 'qty per module' in hl):
            idx={}
            for j,h in enumerate(hl):
                k=BOM_HDR_MAP.get(h)
                if k and k not in idx: idx[k]=j
            out=[]; rd=[]
            for r2 in rows[i+1:]:
                d={k:(r2[j] if j<len(r2) else None) for k,j in idx.items()}
                if not d.get('Component'): continue
                d['Component']=str(d['Component']).strip()
                if isinstance(d.get('Customer'),str): d['Customer']=' '.join(d['Customer'].split())
                if not d.get('FG Material') and not d.get('Customer') and str(d.get('Customer group') or '').strip():     # blank FG Material + a 'Customers' list (user 4-Dec-2026 'b',
                    d['FG Material']=NO_FG+' '.join(str(d['Customer group']).split())   # PGR-Ho Fel, Rowdy Creek / Banita) = its own block, keyed by that list
                rd.append(d)
            fgc=bom_cust_names(rd); fgl={}; main_fg={_norm(c_):f_ for f_,cs_ in fgc.items() for c_ in cs_}     # customer -> its main FG Material (a row for 'other' customers keeps their model)
            for d in rd:                                                  # the FG Material's own list (first row) = the rows that are NOT narrower
                if d.get('FG Material') and not d.get('Customer') and d['FG Material'] not in fgl: fgl[d['FG Material']]=d
            for d in rd:
                if d.get('Customer') or not d.get('FG Material'): out.append(d); continue
                # PPC 'Order' layout: one row per FG Material -> every customer of its 'Customers' list + plan customers with that Index model
                rc_,rl_=row_scope(d,fgl.get(d['FG Material']))
                for cu in (list(rc_.values()) if rc_ is not None else fgc.get(d['FG Material']) or []):     # a row with its OWN customer list = those customers (even if their main FG Material is another)
                    e=dict(d); e['Customer']=cu; e['Module Model']=PP_MODELS.get(cu) or main_fg.get(_norm(cu)) or d['FG Material']; e['Lines']=rl_; out.append(e)
                if not fgc.get(d['FG Material']): e=dict(d); e['Customer']=d['FG Material']; e['Module Model']=d['FG Material']; out.append(e)
            return out
    return None

UBOM_DEMAND=True   # False: raw-material demand = MIS Standard BOM; your BOM (MRP.xlsx) = ALTERNATIVE BOM, used when a standard material is short
UBOM_RM={}         # your BOM, raw materials: normalised customer -> {code: [per-module quantities]} (a code listed twice = two layers, added up)
UBOM_LKEYS={}      # customer -> line keys named by rows of its BOM that are for some lines only (those rows are worked out per line)
UBOM_ALT={}        # customer -> {alternative code: its standard code} from your BOM 'Line #' = '<standard>_Alt'
def load_user_bom_rm(mrp_path):
    """Raw-material lines of your BOM (codes RM...), for the parts the MIS BOM does not have (MIS BOM first, `mis_first_rate`)."""
    UBOM_RM.clear(); UBOM_ALT.clear(); UBOM_LKEYS.clear(); META={}
    if not mrp_path or not os.path.exists(mrp_path): return META
    try:
        rows=[list(r) for r in wb_ro(mrp_path)['BOM'].iter_rows(values_only=True)]
    except Exception as _e_: stop_run('reading your BOM (raw materials)',_e_,file=PPC_SRC[0] or mrp_path,sheet='BOM')
    for d in bom_rows_std(rows) or []:
        c=d['Component']
        if not c.upper().startswith('RM') or not isinstance(d.get('Quantity'),(int,float)) or not d.get('Customer'): continue
        ln_=str(d.get('Line #') or '').strip()
        if ln_.lower().endswith('_alt'):                                 # your BOM marks an alternative: Line # = '<standard code>_Alt'
            UBOM_ALT.setdefault(_norm(d['Customer']),{})[c]=ln_[:-4].strip()
        UBOM_RM.setdefault(_norm(d['Customer']),{}).setdefault(c,[]).append((float(d['Quantity']),str(d.get('UoM') or '').strip().upper(),d.get('Lines')))
        if d.get('Lines'): UBOM_LKEYS.setdefault(_norm(d['Customer']),set()).update(d['Lines'])
        META.setdefault(c,dict(desc=d.get('Component desciption'),uom=d.get('UoM'),group=d.get('Material group'),mtype=d.get('Module type')))
    return META

BOM_SWAP=[]        # Settings BOM SWAP rows: dict(cust, lines (set of line keys or None = all), frm, mis, use) - as typed
BOM_QUESTIONS=[]   # open questions of this run: PPC BOM and MIS Standard BOM use a different code for the same part (`bom_mis_questions`)
KNOWN_MATS=set()   # planned material codes of this run (MIS blocks); a BOM SWAP to a raw-material code outside it is NOT applied (its demand would be lost)
def _swap_note(m_):
    if m_ not in BOM_CUST_NOTE: BOM_CUST_NOTE.add(m_); print(m_,flush=True)
def _swap_target(s_):
    """Code a Settings BOM SWAP row puts in place of its PPC BOM code: 'MIS' = the MIS BOM code of the row, 'PPC' = none (PPC BOM is right).
       The code goes through the alias (other roll length / pack = same material); a raw-material code that is no planned material = not used + WARNING."""
    u_=str(s_.get('use') or '').strip()
    if not u_ or u_.upper()=='PPC': return None
    if u_.upper()=='MIS': u_=str(s_.get('mis') or '').strip()
    if not u_ or '+' in u_ or u_==s_['frm']: return None
    t_=(BOM_ALIAS[0] or {}).get(u_,u_)
    if KNOWN_MATS and t_.upper().startswith('RM') and t_ not in KNOWN_MATS:
        _swap_note(f"WARNING: Settings BOM SWAP {s_['cust']} {s_['frm']} -> {u_}: {u_} is not a planned material (no MIS / WSA row) - NOT used, {s_['frm']} kept. Type a planned code in Use.")
        return None
    return u_
def bom_swap_map(cu_n, line=None):
    """{PPC BOM code: code used} of Settings BOM SWAP for one plan customer (normalised) on one line; line None = only rows for all lines."""
    lk=_line_key(line) if line not in (None,'') else None; out={}
    for s_ in BOM_SWAP:
        if _norm(_bom_cust_plan(s_['cust']))!=cu_n or not (s_['lines'] is None or (lk is not None and lk in s_['lines'])): continue
        t_=_swap_target(s_)
        if t_: out[s_['frm']]=t_
    return out
def swap_codes(rows, cu_n, line=None):
    """A customer's BOM {code: quantities} with the Settings BOM SWAP of that line applied (same quantity, other code)."""
    m_=bom_swap_map(cu_n,line)
    if not m_ or rows is None: return rows
    out={}
    for c,v in rows.items():
        t_=m_.get(c,c)
        if t_!=c and t_ in rows: continue          # the BOM already lists the code used (e.g. its '_Alt' line): that line counts, once
        if isinstance(v,list): out.setdefault(t_,[]).extend(v)
        else: out[t_]=out.get(t_,0.0)+v
    return out
def check_bom_swap(pp_rows):
    """Settings BOM SWAP rows that cannot work: customer not in the plan, line not in the plan, PPC code not in that customer's BOM."""
    cus={_norm(x['cust']) for x in pp_rows or []}; lks={_line_key(x['line']) for x in pp_rows or []}
    for s_ in BOM_SWAP:
        cn=_norm(_bom_cust_plan(s_['cust']))
        if cus and cn not in cus: _swap_note(f"WARNING: Settings BOM SWAP customer '{s_['cust']}' is not a customer of the module plan - row not used")
        for lk in sorted(s_['lines'] or []):
            if lks and lk not in lks: _swap_note(f"WARNING: Settings BOM SWAP {s_['cust']}: line '{lk}' is not a line of the module plan ({', '.join(sorted(lks))}) - row not used on any line")
        if cn in UBOM_RM and s_['frm'].upper().startswith('RM') and s_['frm'] not in UBOM_RM[cn]:
            _swap_note(f"WARNING: Settings BOM SWAP {s_['cust']}: {s_['frm']} is not in its PPC BOM - row does nothing")
        _swap_target(s_)
def bom_mis_questions(mis_path, pp_rows):
    """PPC BOM vs MIS Standard BOM, per plan customer and line (user 1-Dec-2026 'always check my BOM and MIS BOM and ask me'):
       same part (MIS material group) with a different code = ONE question; your answer = Settings BOM SWAP (Use: MIS / PPC / a code).
       MIS BOM of a customer on a line = MIS 'Total Plan Req' BOM Name of its linked MIS customer on that line (line variants such as
       '_IM' included), else its MIS LINK BOM. Compared AFTER your BOM SWAP rows, so an answered question goes away. Raw materials only."""
    BOM_QUESTIONS.clear(); check_bom_swap(pp_rows)
    try:
        wb=wb_ro(mis_path); sb={}; mgrp={}
        for r in list(wb['Standard BOM'].iter_rows(values_only=True))[1:]:
            if r and len(r)>8 and r[2] and r[3]:
                sb.setdefault(str(r[2]).strip(),set()).add(str(r[3]).strip()); mgrp.setdefault(str(r[3]).strip(),str(r[8] or '').strip())
        bn_line={}
        for r in wb['Total Plan Req'].iter_rows(min_row=2,values_only=True):
            if not r or len(r)<11 or not r[2] or not r[4] or is_az_line(r[1]): continue
            mc_=re.sub(r'_[a-z]{1,4}$','',_norm(r[2]))                     # 'Banita (Encap)_IM' -> 'banita (encap)'
            bn_line.setdefault((mc_,_line_key(r[1])),set()).add(str(r[4]).strip())
        desc={}
        for r in wb['Common Name'].iter_rows(min_row=2,values_only=True):
            if r and r[0]: desc.setdefault(str(r[0]).strip(),' '.join(str(r[1] or '').split()))
    except Exception as _e_: _swallow(3301,_e_); return BOM_QUESTIONS
    alias=BOM_ALIAS[0] or {}
    for c_,g_ in list(mgrp.items()):                                     # planned code (alias, e.g. '-DCR' -> base) gets the group too
        if g_ and alias.get(c_): mgrp.setdefault(alias[c_],g_)
    def grp(c): return mgrp.get(c) or (MAT_GROUP.get(c) or (None,None))[1] or ''
    def base(c): return alias.get(c,c)
    seen={}
    for x in pp_rows or []:
        cu=x['cust']; cn=_norm(cu); lk=_line_key(x['line'])
        if cn not in UBOM_RM or not sum(x['v']): continue
        L_=next((v for k,v in LINKS.items() if _norm(k)==cn),None) or {}
        bns=bn_line.get((_norm(L_.get('mis') or cu),lk)) or ({L_['bom']} if L_.get('bom') else set())
        bns={b_ for b_ in bns if b_ in sb}
        if len(bns)!=1: continue                                            # no MIS BOM (or 2 on one line) = nothing to compare
        bn=next(iter(bns)); mis_c={base(c) for c in sb[bn] if c.upper().startswith('RM')}
        ppc_c={base(c) for c in swap_codes({k_:v_ for k_,v_ in UBOM_RM[cn].items() if any(not t_[2] or lk in t_[2] for t_ in v_)},cn,x['line']) if c.upper().startswith('RM')}     # rows for other lines only are left out
        bg_m={}; bg_p={}
        for c in mis_c: bg_m.setdefault(grp(c),set()).add(c)
        for c in ppc_c: bg_p.setdefault(grp(c),set()).add(c)
        for g_ in set(bg_m)&set(bg_p):
            alt_=UBOM_ALT.get(cn) or {}
            P={c for c in bg_p[g_]-bg_m[g_] if alt_.get(c) not in bg_p[g_]}; M=bg_m[g_]-bg_p[g_]     # an '_Alt' line goes with its standard code (one question)
            if not g_ or not P or not M: continue
            for f_ in sorted(P):
                if any(_norm(_bom_cust_plan(s_['cust']))==cn and s_['frm']==f_ and str(s_.get('use') or '').strip().upper()=='PPC'
                       and (s_['lines'] is None or lk in s_['lines']) for s_ in BOM_SWAP): continue     # you said: PPC BOM is right
                k_=(cu,f_,'+'.join(sorted(M)))
                e_=seen.setdefault(k_,dict(cust=cu,frm=f_,mis='+'.join(sorted(M)),group=g_,bns=set(),lines=set(),
                                           fdesc=desc.get(f_,''),mdesc=', '.join(desc.get(m_,'') for m_ in sorted(M))))
                e_['bns'].add(bn); e_['lines'].add(lk)
    all_l={}
    for x in pp_rows or []:
        if sum(x['v']): all_l.setdefault(x['cust'],set()).add(_line_key(x['line']))
    for e_ in seen.values():
        e_['line']='' if e_['lines']>=all_l.get(e_['cust'],set()) else ', '.join(sorted(LINE_DISP.get(l_,l_) for l_ in e_['lines']))
        e_['text']=(f"{e_['cust']}"+(f" ({e_['line']})" if e_['line'] else ' (all lines)')+f": {e_['group']} - PPC BOM uses {e_['frm']} {e_['fdesc']}, "
                    f"MIS BOM {' / '.join(sorted(e_['bns']))} uses {e_['mis']} {e_['mdesc']} - MIS used (MIS BOM first). Correct your PPC BOM, or Settings BOM SWAP Use = PPC to keep yours"
                    +('' if not KNOWN_MATS or all(m_ in KNOWN_MATS for m_ in e_['mis'].split('+')) else f" ({e_['mis']} is no planned material: answer PPC, or a planned code in Use)"))
        BOM_QUESTIONS.append(e_)
    BOM_QUESTIONS.sort(key=lambda e_:(e_['cust'],e_['group'],e_['line']))
    for e_ in BOM_QUESTIONS:
        m_='NOTE: BOM DIFFERENCE '+e_['text']+f"  -> Settings BOM SWAP: {e_['cust']} | {e_['line'] or '(blank)'} | {e_['frm']} | {e_['mis']} | MIS or PPC"
        if m_ not in BOM_CUST_NOTE: BOM_CUST_NOTE.add(m_); print(m_,flush=True)
    return BOM_QUESTIONS

UBOM_UNIT_ISSUES=[]   # (customer, code, your unit, MRP unit) that differ (the MRP unit IS your BOM unit since 26-Nov-2026: only a code listed in 2 units)
def ubom_rate(ucust_norm, block_code, alias, factor, buom=None, bname=None, line=None):
    """Your BOM usage per module of a planned material for one customer. Codes of your BOM that are alternates of the same
       material (alternate codes / roll lengths, e.g. Busbar 4 x 0.4 and reflective 4 x 0.36) count ONCE (the largest), a code
       listed twice (front + back layer) counts twice. None = customer not in your BOM."""
    rows=swap_codes(UBOM_RM.get(ucust_norm),ucust_norm,line) if UBOM_DEMAND else None     # Settings BOM SWAP of this line
    if rows is None: return None
    best=0.0; bu=str(buom or '').strip().upper()
    alts_={a for std_,al_ in ALT_BOM.items() for a,cs_ in al_.items()     # an alternative carries no demand ONLY when this customer's BOM
           if any(_norm(x)==ucust_norm for x in cs_) and std_ in rows}         # also lists its standard code; listed alone it IS the demand
    alts_|={a for a,std_ in (UBOM_ALT.get(ucust_norm) or {}).items() if std_ in rows}     # your BOM's '_Alt' rows
    for c,qs in rows.items():
        if alias.get(c,c)!=block_code or c in alts_: continue
        tot=0.0
        for q,u,ls_ in qs:
            if ls_ and line not in (None,'') and _line_key(line) not in ls_: continue      # this row is for other lines only (its own 'Line' column)
            if bu and u and _usyn(u)!=_usyn(bu) and not (c!=block_code and c in factor):     # your unit differs from the MRP unit (= your BOM unit)
                if (ucust_norm,c,u,bu) not in UBOM_UNIT_ISSUES: UBOM_UNIT_ISSUES.append((ucust_norm,c,u,bu))
            tot+=q
        best=max(best,tot*(factor.get(c,1.0) if c!=block_code else 1.0))
    return best
def ubom_rate_any(ucust_norm, block_code, alias, factor, buom=None, bname=None):
    """Largest usage per module of the customer over all lines (a line-only BOM SWAP code is used on its line only)."""
    vs_=[ubom_rate(ucust_norm,block_code,alias,factor,buom,bname,l_) for l_ in [None]+bom_line_keys(ucust_norm)]
    return None if all(v_ is None for v_ in vs_) else max(v_ or 0.0 for v_ in vs_)


def ubom_checks(mrp_path, mis_path):
    """Your BOM (raw materials) vs MIS master data: a code whose description has numbers (size, GSM, thickness...) that the MIS
       description of that code does not have = probably the wrong code; units your BOM uses that could not be converted."""
    I=[]; cn={}
    try:
        for r in wb_ro(mis_path)['Common Name'].iter_rows(min_row=2,values_only=True):
            if r and r[0]: cn[str(r[0]).strip()]=(r[1],r[3])
        rows=[list(r) for r in wb_ro(mrp_path)['BOM'].iter_rows(values_only=True)]
    except Exception as _e_: _swallow(3313,_e_); return I
    nums=lambda t: set(re.findall(r'\d+(?:\.\d+)?',str(t or '').upper().replace(',','.')))
    seen=set()
    for d in bom_rows_std(rows) or []:
        c=d['Component']
        if not c.upper().startswith('RM') or c not in cn: continue
        mine=nums(d.get('Component desciption')); mis_=nums(cn[c][0])
        extra=sorted(mine-mis_,key=lambda x:float(x))
        if extra and (c,tuple(extra)) not in seen:
            seen.add((c,tuple(extra))); cus=sorted({' '.join(str(x.get('Customer') or '').split()) for x in (bom_rows_std(rows) or []) if x['Component']==c and nums(x.get('Component desciption'))==mine})
            I.append(dict(area='Your BOM',check='Code and description do not match (MIS master)',sev='High',material=cn[c][1] or c,code=c,
                          a_lab='Your BOM description',a=' '.join(str(d.get('Component desciption') or '').split()),b_lab='MIS description of this code',b=' '.join(str(cn[c][0] or '').split()),diff=None,
                          detail=f"{', '.join(cus)}: your BOM has {', '.join(extra)} in the description, the MIS description of {c} does not - the code may be wrong. The MRP uses the CODE.",
                          action='Correct the code (or the description) in the BOM sheet of MRP.xlsx'))
    for e_ in BOM_QUESTIONS:
        I.append(dict(area='Your BOM',check='PPC BOM differs from MIS BOM - MIS used (MIS BOM first)',sev='Medium',material=e_['cust'],code=e_['frm'],
                      a_lab='PPC BOM code',a=e_['frm'],b_lab='MIS BOM code',b=e_['mis'],diff=None,detail=e_['text'],
                      action=f"Settings BOM SWAP row: {e_['cust']} | {e_['line'] or '(blank = all lines)'} | {e_['frm']} | {e_['mis']} | Use: PPC only if your PPC BOM is right (MIS is used now)"))
    for s_ in BOM_SWAP:
        if _swap_target(s_): I.append(dict(area='Your BOM',check='BOM SWAP used (Settings)',sev='Low',material=s_['cust'],code=s_['frm'],a_lab='PPC BOM code',a=s_['frm'],
                                           b_lab='Code used',b=_swap_target(s_),diff=None,detail=f"{s_['cust']} "+('all lines' if not s_['lines'] else 'lines '+', '.join(sorted(s_['lines'])))+f": {s_['frm']} -> {_swap_target(s_)}",
                                           action='Remove the Settings row when the PPC BOM is corrected'))
    for cu,c,u,bu in UBOM_UNIT_ISSUES:
        I.append(dict(area='Your BOM',check='Unit not converted',sev='High',material=c,code=c,a_lab='Your BOM unit',a=u,b_lab='MRP unit',b=bu,diff=None,
                      detail=f'{cu}: your BOM gives {c} per module in {u}, other rows of your BOM in {bu} - used without conversion',
                      action='Give this code ONE unit in the PPC BOM (UoM column)'))
    return I


ALT_BOM={}         # standard code -> {alternative code: set(customers)} from your alternative BOM
ALT_EXTRA={}       # code only in your BOM (no standard of that group) -> set(customers)
def build_alt_bom(mis_path, alias):
    """Your BOM = alternative BOM. For each customer: codes of your BOM that are not in the MIS Standard BOM of its module are
       alternatives of the standard code of the same material group (your Material Group, else the MIS group); several standard
       codes in one group -> the one the alternate is linked to (alias / same Common Name). No standard code of that group -> extra."""
    ALT_BOM.clear(); ALT_EXTRA.clear()
    try: rows=list(wb_ro(mis_path)['Standard BOM'].iter_rows(values_only=True))[1:]
    except Exception as _e_: _swallow(3342,_e_); return
    sb={}; mgrp={}
    for r in rows:
        if r and len(r)>8 and r[2] and r[3]:
            sb.setdefault(str(r[2]).strip(),{})[str(r[3]).strip()]=str(r[8] or ''); mgrp.setdefault(str(r[3]).strip(),str(r[8] or ''))
    def grp(c,mis_g=''):
        g_=mis_g or mgrp.get(c)                                 # MIS Standard BOM group of the code (any module) first
        if g_: return BOM_GROUP_MAP.get(str(g_).strip().lower(),str(g_).strip())
        ug=(MAT_GROUP.get(c) or (None,None))[1]
        if ug: return USER_GROUP_MAP.get(ug.lower(),ug.title())
        return BOM_GROUP_MAP.get(str(mis_g).strip().lower(),str(mis_g).strip())
    for cu,codes in UBOM_RM.items():
        L_=next((v for k,v in LINKS.items() if _norm(k)==cu),None); bn=(L_ or {}).get('bom')
        std=sb.get(str(bn or '').strip())
        if not std: continue
        sg={}
        for c,g in std.items(): sg.setdefault(grp(c,g),[]).append(c)
        name=next((k for k in LINKS if _norm(k)==cu),cu)
        for c in codes:
            if c in std or grp(c)=='Cell': continue
            if alias.get(c) in std and c in (BOM_ALIAS[1] or {}): continue    # same material, other roll length / pack (converted) - not an alternative
            cand=sg.get(grp(c)) or []
            if alias.get(c) in std: tgt=[alias[c]]
            elif len(cand)==1: tgt=cand
            elif cand: tgt=[x for x in cand if x not in codes] or cand
            else: ALT_EXTRA.setdefault(c,set()).add(name); continue
            for t in tgt: ALT_BOM.setdefault(t,{}).setdefault(c,set()).add(name)


BOM_ALIAS=[{},{}]  # alias / factor of this run (for your-BOM usage)
STD_RATE={}        # (planned material, MIS BOM name) -> usage per module from the MIS Standard BOM (layers added, alternate codes converted)
CS_LINES={}        # (customer, CS/PM code) -> [(qty, line keys or None)]: rows for some lines only
CS_RATE={}         # (normalised customer, CS/PM code) -> usage per module from your BOM;  ('model', Module Model, code) -> same by model
def load_rates(mis_path, mrp_path, alias, factor):
    """Usage per module straight from the BOMs (no requirement / module ratios)."""
    STD_RATE.clear(); CS_RATE.clear(); CS_LINES.clear(); MIS_BOM.clear(); MGRP.clear(); BOM_ALIAS[0]=alias; BOM_ALIAS[1]=factor
    try:
        for r in list(wb_ro(mis_path)['Standard BOM'].iter_rows(values_only=True))[1:]:
            if r and len(r)>5 and r[2] and r[3] and isinstance(r[5],(int,float)):
                c=str(r[3]).strip(); m=alias.get(c,c); f=factor.get(c,1.0) if m!=c else 1.0
                k=(m,str(r[2]).strip()); STD_RATE[k]=STD_RATE.get(k,0.0)+float(r[5])*f
                g_=str(r[8] or '').strip() if len(r)>8 else ''
                if g_: MGRP.setdefault(c,g_); MGRP.setdefault(m,g_)
                e_=MIS_BOM.setdefault(k[1],dict(codes=set(),groups=set())); e_['codes'].add(m)
                if g_: e_['groups'].add(g_)
    except Exception as _e_: stop_run('reading the usage per module (MIS Standard BOM)',_e_,file=mis_path,sheet='Standard BOM')
    try:
        for d in (bom_rows_std([list(r) for r in wb_ro(mrp_path)['BOM'].iter_rows(values_only=True)]) or [] if mrp_path and os.path.exists(mrp_path) else []):
            c=d['Component']
            if c[:2].upper() not in ('CS','PM') or not isinstance(d.get('Quantity'),(int,float)): continue
            k=(_norm(d.get('Customer')),c); CS_RATE[k]=CS_RATE.get(k,0.0)+float(d['Quantity']); CS_LINES.setdefault(k,[]).append((float(d['Quantity']),d.get('Lines')))
            mdl=str(d.get('Module Model') or '').strip()
            if mdl: CS_RATE.setdefault(('model',mdl,c),0.0); CS_RATE[('model',mdl,c)]=max(CS_RATE[('model',mdl,c)],CS_RATE[k])
    except Exception as _e_: stop_run('reading the usage per module (CS / PM, your BOM)',_e_,file=PPC_SRC[0] or mrp_path,sheet='BOM')

MIS_CUST_BOM={}    # MIS customer -> its main MIS BOM Name (module_plan_from_pp): customers of MIS that have no plan row still get a column on 4_Status 'Usage per module'
PP_ROWS_RUN=[]     # the Production Plan rows of this run (build_new_mrp): customer, line, MIS BOM Name, Module Model - for 4_Status 'Usage per module'
USAGE_COL_ORDER=['Lucky 7','Pepper','SB Energy G12R','Banita (Imperial)','Banita','Rowdy Creek (Imperial)','Rowdy Creek','PGR Ho-fel','Clenera Crimson','Clenera Snowflake','Desri']   # user 4-Dec-2026; a customer not listed = after these
def usage_cust_label(nm):
    """Column name of a customer on 'Usage per module' (user 4-Dec-2026): company filler words and ' - project' left out ('Lucky 7 Solar Farm LLC' = Lucky 7,
       'PGR Ho-fel - Fundamental' = PGR Ho-fel); the 'Cleanera' spelling = 'Clenera'. Presentation only."""
    s_=re.split(r'\s+-\s+',re.sub(r'\([^)]*\)','',str(nm or '')))[0]
    w_=[x_ for x_ in s_.split() if x_.lower().strip('.,') not in ('solar','farm','llc','inc','corp','ltd')]
    return re.sub(r'(?i)^cleanera\b','Clenera',' '.join(w_) or str(nm or '').strip())
def usage_per_module_cols():
    """The customer columns of 'Usage per module' = {label: pp_row dict for `bom_usage_src`}: every Production Plan customer (a line that runs another MIS BOM
       Name than the customer's own, e.g. Banita on Imperial = '_IM', is its own column 'Banita (Imperial)') + every MIS customer with no plan row
       (Clenera Crimson / Snowflake, Desri) with its MIS BOM Name. Order = USAGE_COL_ORDER, the rest after it."""
    cols={}
    for x_ in PP_ROWS_RUN:
        cu_=' '.join(str(x_.get('cust') or '').split()); lab_=usage_cust_label(cu_); base_=(LINKS.get(x_.get('cust')) or LINKS.get(cu_) or {}).get('bom')
        if x_.get('bom') and base_ and x_['bom']!=base_: lab_+=' ('+' '.join(str(x_.get('line') or '').replace('USA ','').split())+')'
        cols.setdefault(lab_,dict(cust=cu_,bom=x_.get('bom') or base_,line=x_.get('line'),model=x_.get('model')))
    mis_known={_norm(L_.get('mis')) for L_ in LINKS.values() if L_.get('mis')}
    for mc_,bn_ in MIS_CUST_BOM.items():
        lab_=usage_cust_label(mc_); n_=_norm(mc_)
        if not bn_ or str(bn_).endswith('_IM') or lab_ in cols or n_ in mis_known or any(n_.startswith(k_) or k_.startswith(n_) for k_ in mis_known): continue
        if any(_toks(mc_)&_toks(c_) for c_ in {x_.get('cust') for x_ in PP_ROWS_RUN} if c_): continue          # same words as a plan customer = that customer
        cols[lab_]=dict(cust=mc_,bom=bn_,line=None,model=None)
    key_=lambda l_: (USAGE_COL_ORDER.index(l_) if l_ in USAGE_COL_ORDER else 10**3, l_)
    return {l_:cols[l_] for l_ in sorted(cols,key=key_)}
def usage_per_module_table(codes):
    """4_Status 'Usage per module' (user 4-Dec-2026, = sheet '2 Usage per module' of the BOM analysis): per material the usage per module of every customer
       column, from the SAME function as the calculation (`bom_usage_src`: MIS Standard BOM first, your PPC BOM only for what MIS does not have + CS / PM,
       Settings BOM SWAP, BOM unit). codes = {code: (name, uom)}. Returns (columns, rows); a row = dict(code, name, uom, group, src, q = {column: qty}).
       A material no customer column uses is left out. '-DCR' codes are planned on their base code (one row), as in every output."""
    cols=usage_per_module_cols(); rows=[]
    for c_,(nm_,um_) in codes.items():
        cs_=c_[:2].upper() in ('CS','PM'); q_={}; srcs_=set()
        for lab_,pr_ in cols.items():
            u_,s_=bom_usage_src(c_,cs_,pr_)
            if u_: q_[lab_]=float(u_); srcs_.add(s_)
        if q_: rows.append(dict(code=c_,name=nm_,uom=um_,group=MGRP.get(c_) or '',src=' + '.join(sorted(srcs_)).replace('MIS Standard BOM','MIS BOM').replace('your BOM','PPC BOM' if not cs_ else 'PPC BOM (CS / PM)'),q=q_,cat=(count_item_of(c_) or {'CS':'Consumables','PM':'Packaging'}.get(c_[:2].upper(),'Raw Material'))))
    return cols,rows
MIS_BOM={}         # MIS BOM Name -> dict(codes = planned codes, groups = MIS material groups) of the MIS Standard BOM
MGRP={}            # code (raw and planned) -> MIS material group (Standard BOM column I, any BOM)
def _ppc_forced(cu_n, line=None):
    """Settings BOM SWAP rows with Use = PPC for this customer / line: {your PPC code: the MIS code it replaces} (planned codes)."""
    lk=_line_key(line) if line not in (None,'') else None; al=BOM_ALIAS[0] or {}; out={}
    for s_ in BOM_SWAP:
        if str(s_.get('use') or '').strip().upper()!='PPC' or _norm(_bom_cust_plan(s_['cust']))!=cu_n: continue
        if s_['lines'] is None or (lk is not None and lk in s_['lines']):
            out[al.get(s_['frm'],s_['frm'])]={al.get(x_.strip(),x_.strip()) for x_ in str(s_.get('mis') or '').split('+') if x_.strip()}
    return out
def bom_line_keys(cu_n):
    """Lines with a line-only Settings BOM SWAP row (any Use) for this customer: its usage per module is worked out per line there."""
    return sorted({lk for s_ in BOM_SWAP if _norm(_bom_cust_plan(s_['cust']))==cu_n and s_['lines'] for lk in s_['lines']}|UBOM_LKEYS.get(cu_n,set()))
def mis_first_rate(cu_n, c, bn, q_mis, line=None, alias=None, fac=None, buom=None, bname=None):
    """Usage per module of material c for one plan customer / line (user 1-Dec-2026 'scanning MIS BOM first ... then my BOM for material that
       can't find from MIS BOM'): MIS Standard BOM of its BOM Name first; your PPC BOM only for a part the MIS BOM does not have (no code of
       that MIS material group; a code with no MIS group: not listed by MIS). Settings BOM SWAP Use = PPC keeps your code instead of the MIS one.
       Returns (rate, 'mis' / 'your'); rate 0 = not used. A customer with no MIS BOM = your BOM, else the MIS rate."""
    alias=BOM_ALIAS[0] if alias is None else alias; fac=BOM_ALIAS[1] if fac is None else fac
    frc=_ppc_forced(cu_n,line)
    if any(c in v_ for v_ in frc.values()) and c not in frc: return 0.0,'your'          # MIS code replaced by your PPC code (Settings)
    qu=ubom_rate(cu_n,c,alias,fac,buom,bname,line) if cu_n else None
    if c in frc: return (qu or 0.0),'your'
    mb=MIS_BOM.get(str(bn or '').strip())
    if not mb: return ((qu,'your') if qu is not None else ((q_mis or 0.0),'mis'))
    if q_mis: return q_mis,'mis'
    if not qu: return 0.0,'mis'
    g_=MGRP.get(c) or ''
    if c in mb['codes'] or (g_ and g_ in mb['groups']): return 0.0,'mis'               # MIS has this part (other code): MIS wins
    return qu,'your'

def bom_usage_src(mat, cs, pp_row):
    """(usage per module, source) - source: 'your BOM' (MRP.xlsx), 'MIS Standard BOM', or '' when not used."""
    if cs: u=bom_usage(mat,cs,pp_row); return u,('your BOM' if u else '')
    u,s_=mis_first_rate(_norm(pp_row.get('cust')),mat,pp_row.get('bom'),STD_RATE.get((mat,str(pp_row.get('bom') or '').strip())),pp_row.get('line'))
    return u,(('your BOM' if s_=='your' else 'MIS Standard BOM') if u else '')

def bom_usage(mat, cs, pp_row):
    """Usage per module of a material for one Production Plan row (customer / module type), straight from the BOM."""
    cu_n=_norm(pp_row.get('cust')); m_=bom_swap_map(cu_n,pp_row.get('line'))         # Settings BOM SWAP of this customer / line
    if cs:
        src_=[f_ for f_,t_ in m_.items() if t_==mat]+([] if mat in m_ else [mat])
        lk_=_line_key(pp_row.get('line')) if pp_row.get('line') not in (None,'') else None
        cr_=lambda f_: sum(q_ for q_,ls_ in CS_LINES.get((cu_n,f_),[]) if not ls_ or lk_ is None or lk_ in ls_)     # a row for other lines only does not count here
        return (sum(cr_(f_) for f_ in src_) or (0.0 if mat in m_ else CS_RATE.get(('model',str(pp_row.get('model') or '').strip(),mat))) or 0.0)
    return mis_first_rate(cu_n,mat,pp_row.get('bom'),STD_RATE.get((mat,str(pp_row.get('bom') or '').strip())),pp_row.get('line'))[0]   # MIS BOM first, then your BOM

def rm_plan_from_mis(DS, mis_path, modplan, lineplan=None):
    """Raw-material plan. RM USAGE ALWAYS COMES FROM MIS (your BOM is used for CS / PM only):
         plan = MIS usage per module (Total Plan Req: requirement / modules, all dates) x YOUR modules (Production Plan, via modplan).
       Only for MIS customers of a BOM Name that your Production Plan does not have is the MIS requirement (Total Plan Req) used as it is -
       and only on lines your Production Plan does not have (user 1-Dec-2026, checker: MIS 'Imperial Star' Banita (Encap)_IM came on top of
       the PPC 'Imperial' plan = Imperial counted twice). A line in your plan = your plan only (`_line_key`).
       Returns new blocks (copies of DS['blocks'] with plan, cust_plan, cust_line, plan_all and plan_basis set)."""
    import copy
    dates=DS['dates']; nd=len(dates); idx={pd.Timestamp(d).normalize():k for k,d in enumerate(dates)}
    wb=wb_ro(mis_path); req={}; rate_t={}; seen_=set(); reql={}; lineplan=lineplan or {}
    pp_lines={_line_key(ln) for cs_ in lineplan.values() for ls_ in cs_.values() for ln in ls_}   # lines of YOUR plan
    swp_={o_:(n_,(DS.get('alias_factor') or {}).get(o_,1.0)) for n_,o_ in CODE_SWAP.items()}   # MIS code -> your BOM code (x roll-length factor)
    for r in wb['Total Plan Req'].iter_rows(min_row=2,values_only=True):
        if not tp_ok(r,DS['plant']) or not isinstance(r[0],(dt.datetime,dt.date)) or not isinstance(r[14],(int,float)): continue
        c=str(r[10] or '').strip(); bn=str(r[4] or '').strip(); cu=' '.join(str(r[2] or '').split())
        if c.upper().endswith('-DCR') and (DS.get('alias') or {}).get(c): c=DS['alias'][c]          # '-DCR' code = its material (user 1-Dec-2026)
        if c in swp_:                                      # MIS requirement of a swapped tape code -> your BOM code, in its unit
            r=list(r); c,f_=swp_[c]; r[14]=r[14]*f_
        if isinstance(r[3],(int,float)) and r[3]:          # MIS usage per module = requirement / modules (all dates)
            t_=rate_t.setdefault((c,bn),[0.0,0.0]); t_[0]+=r[14]
            pl_=(c,bn,r[0],r[1],r[2],r[17] if len(r)>17 else None)
            if pl_ not in seen_: seen_.add(pl_); t_[1]+=r[3]
        k=idx.get(pd.Timestamp(r[0]).normalize())
        if k is None: continue
        req.setdefault(c,{}).setdefault(bn,{}).setdefault(cu,[0.0]*nd)[k]+=r[14]
        ln_=' '.join(str(r[1] or '').split()); reql.setdefault((c,bn,cu),{}).setdefault(ln_,[0.0]*nd)[k]+=r[14]
    alias=DS.get('alias') or {}; fac=DS.get('alias_factor') or {}
    load_rates(mis_path,SETTINGS_SRC[0],alias,fac)
    mrate={k_:(a/b_) for k_,(a,b_) in rate_t.items() if b_}
    for k_,v_ in STD_RATE.items(): mrate[k_]=v_                 # usage per module = MIS Standard BOM quantity (not requirement / modules)
    ucu={}                                       # MIS customer -> your customer (normalised) that is in your BOM
    for cu_k,L_ in LINKS.items():
        if _norm(cu_k) in UBOM_RM: ucu.setdefault(_norm(L_.get('mis') or cu_k),_norm(cu_k)); ucu.setdefault(_norm(cu_k),_norm(cu_k))
    for k_ in UBOM_RM: ucu.setdefault(k_,k_)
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
            q=mrate.get((c,bn)); covered=set()
            if modplan.get(bn) and (q is not None or any(ubom_rate_any(ucu.get(_norm(cu_)),c,alias,fac,b0.get('uom'),b0.get('common')) for cu_ in modplan[bn])):
                for cu,v in modplan[bn].items():                    # MIS BOM first, your BOM for parts MIS does not have (`mis_first_rate`)
                    cu_n=ucu.get(_norm(cu)); covered.add(_norm(cu)); lines_=(lineplan.get(bn) or {}).get(cu)
                    rt_=lambda ln_: mis_first_rate(cu_n,c,bn,q,ln_,alias,fac,b0.get('uom'),b0.get('common'))
                    if lines_ and cu_n and bom_line_keys(cu_n):     # a line-only Settings row: usage per line (modules on no line = all-line usage)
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
                        tag_=(f'your BOM ({cu})' if s_=='your' else f'MIS {bn}')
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
    """Rule 8 (never drop BOM demand silently): a PPC BOM code that is no planned material ('-DCR' suffix, `BOM_UNPLANNED`) = WARNING only when a plan
       customer would take that part from YOUR BOM (`mis_first_rate` rule: no MIS BOM, or the MIS BOM has no code / group of its base material).
       A customer whose MIS BOM has the part = planned on the MIS code, no warning (user 3-Dec-2026: 10 PGR '-DCR' codes were a false alarm)."""
    for c_,ds_ in BOM_UNPLANNED.items():
        base_=c_[:-4] if c_.upper().endswith('-DCR') else c_; m_=alias.get(base_,base_); g_=MGRP.get(c_) or MGRP.get(base_) or MGRP.get(m_) or ''
        who_=[]
        for bn_,cs_ in modplan.items():
            mb_=MIS_BOM.get(str(bn_ or '').strip())
            for cu_ in cs_:
                cu_n=ucu.get(_norm(cu_))
                if not cu_n or c_ not in (UBOM_RM.get(cu_n) or {}) or not any(cs_[cu_]): continue
                if mb_ and (m_ in mb_['codes'] or base_ in mb_['codes'] or (g_ and g_ in mb_['groups'])): continue   # MIS BOM has this part: planned on the MIS code
                if cu_ not in who_: who_.append(cu_)
        if who_: _swap_note(f"WARNING: PPC BOM code {c_} ({ds_}) is not a material code the script plans (e.g. '-DCR' suffix) - its demand is NOT counted for "
                            +', '.join(who_)+" (no MIS BOM part for it). Use the base code in the PPC BOM.")

def bom_rate_checks(mis_path, bom, DS_rm, TD=None):
    TD=TD or LEAD_TIME_RM
    """Usage per module: MIS standard BOM (Total Plan Req) vs your BOM sheet, for raw materials in both.
       Both in your BOM unit (MIS converted where it is read, `to_bom`)."""
    I=[]; wb=wb_ro(mis_path)
    mis_rate={}; tot_={}; unit_={}; seen_=set()
    for r in wb['Total Plan Req'].iter_rows(min_row=2,values_only=True):
        if tp_ok(r,DS_rm['plant']) and isinstance(r[12],(int,float)):
            k_=(str(r[10]).strip(),str(r[4]).strip()); q14_=r[14]
            if k_[0] in _SWP_INV() and isinstance(q14_,(int,float)): q14_=q14_*_SWP_INV()[k_[0]][1]; k_=(_SWP_INV()[k_[0]][0],k_[1])   # MIS tape code -> your BOM code
            if isinstance(r[3],(int,float)) and r[3] and isinstance(q14_,(int,float)):
                tot_.setdefault(k_,[0.0,0.0]); tot_[k_][0]+=q14_
                pl_=(k_,r[0],r[1],r[2],r[17] if len(r)>17 else None)     # modules of one plan line counted once per material
                if pl_ not in seen_: seen_.add(pl_); tot_[k_][1]+=r[3]
            unit_.setdefault(k_,str(r[13] or '').strip())
    for k_,(rq,md) in tot_.items(): mis_rate[k_]=(rq/md,unit_.get(k_,''))   # requirement / modules (each plan line counts its modules once per material line)
    blocks={b['mat']:b for b in DS_rm['blocks']}
    grp={}; alt_={}
    for d in bom:
        c=str(d['Component'] or '').strip(); bn=str(d['MIS BOM Name'] or '').strip(); f_=1.0; is_alt=False
        if c in (DS_rm.get('alias') or {}): f_=(DS_rm.get('alias_factor') or {}).get(c,1.0); c=DS_rm['alias'][c]; is_alt=True
        if isinstance(d['Quantity'],(int,float)):
            k=(c,bn,str(d['Module Model'] or '').strip(),str(d['UoM'] or '').strip().upper(),str(d.get('Customer') or '').strip())   # per customer: customers sharing one MIS BOM name are NOT added up
            if is_alt: alt_[k]=max(alt_.get(k,0.0),float(d['Quantity'])*f_)   # alternative code (PPC BOM '_Alt' line / other roll length): used INSTEAD of the main code, never on top
            else: grp[k]=grp.get(k,0.0)+float(d['Quantity'])*f_
    for k,q in alt_.items(): grp.setdefault(k,q)            # only when the main code is not listed for that customer / model
    # MIS rate per module for the same material: sum of its standard BOM lines = requirement / modules
    for (c,bn,mdl,u,cu_),q in grp.items():
        if c not in blocks or (c,bn) not in mis_rate: continue
        b=blocks[c]; mr,mu=mis_rate[(c,bn)]
        if _usyn(u)!=_usyn(mu): continue                    # MIS is converted to your BOM unit where it is read (to_bom)
        conv=q
        if mr and abs(conv/mr-1)>0.05:
            ratio=conv/mr; P=[x*ratio for x in b['plan']]; T=[a+x for a,x in zip(b['transit'],b['adhoc'])]
            cv0=cover_days(float(b['stock']),b['plan'],T,b.get('openpo') or [0.0]*len(P))[1]; cv1=cover_days(float(b['stock']),P,T,b.get('openpo') or [0.0]*len(P))[1]
            I.append(dict(area='Plan',check='Usage per module: MIS BOM vs your BOM',sev='High' if (cv1<tgt_days(b.get('lt_used'))<=cv0 or (cv1<tgt_days(b.get('lt_used')) and cv1<cv0)) else 'Medium',
                          material=b['common'],code=c,a_lab=f'MIS per module ({mu})',a=round(mr,6),b_lab=f'Your BOM per module ({mu})',b=round(conv,6),diff=round(conv-mr,6),
                          detail=(f"{bn}: your BOM {q:.4g} {u}"+(f" ({cu_})" if cu_ else '')+
                                  f" vs MIS {mr:.5g} {mu} ({ratio-1:+.0%}). The MRP uses MIS for this part (MIS BOM first)."),
                          action='Information: if MIS is right, correct your PPC BOM; if your BOM is right, ask MIS to correct its Standard BOM (or Settings BOM SWAP Use = PPC)'))
    seen=set(); out=[]
    for x in I:
        k=(x['code'],x['detail'].split(':')[0],x['b'])     # one row per MIS BOM name and rate (customers with the same rate shown once)
        if k not in seen: seen.add(k); out.append(x)
    return out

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
            if not code_ or not isinstance(code_,str) or not re.match(r'^(JW)?(RM|PM)[A-Z]*\d+$',code_.strip()): continue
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
    print_a4_all(wb,'Daily Material Status' if '4_Status' in os.path.basename(path) else 'MRP Daily')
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

