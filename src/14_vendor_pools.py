# Settings ALLOWED VENDORS (vendor_pools), supplier names, "Arrival at plant" texts (ata_show / qty_days). Was 14_wsa_align.py: the aligned WSA plan was deleted 4-Dec-2026 (WSA frozen step 4).
def _vendor_rules(AD):
    """Settings ALLOWED VENDORS: {(customer, MRP material): [vendors, top row first]} - the customer under its Settings name and
       its MIS name (LINKS). Like 1_MRP, a customer may use all its vendors, top row used first (user 23-Nov-2026); no row = any vendor."""
    al=AD.get('alias') or {}; out={}
    for r_ in SET_CUSTSUP or []:
        cu=r_.get('Customer'); c=str(r_.get('Code') or '').strip(); v=' '.join(str(r_.get('Supplier') or '').split()).upper()
        if not (cu and c and v): continue
        L_=next((x for k,x in LINKS.items() if _norm(k)==_norm(cu)),None) or {}
        for n in {_norm(cu),_norm(L_.get('mis') or '')}-{''}:
            lst=out.setdefault((n,al.get(c,c)),[])
            if v not in lst: lst.append(v)
    return out
def cust_vendors(cu, mat):
    """Allowed vendors of a PLAN customer for one MRP material (Settings ALLOWED VENDORS), top row first; [] = no rule (any vendor). ONE function for
       the supplier rows (Action List, ALERT / 4_Status / 5_Web sub-rows: which customer's usage belongs to which supplier, user 2-Dec-2026)."""
    L_=next((v for k,v in LINKS.items() if _norm(k)==_norm(cu)),None) or {}
    ks={_norm(cu),_norm(L_.get('mis'))}-{''}; out=[]
    for r_ in SET_CUSTSUP or []:
        if not (r_.get('Customer') and r_.get('Code') and r_.get('Supplier')) or str(r_['Code']).strip()!=str(mat).strip() or _norm(r_['Customer']) not in ks: continue
        v=str(r_['Supplier']).strip().upper()
        if v not in out: out.append(v)
    return out
_VEND_FORM={'CO','LTD','LIMITED','INC','LLC','CORP','CORPORATION','COMPANY','PVT','PRIVATE','PLC','GMBH','BV','SA'}
SUP_SAME={}        # Settings SUPPLIER SAME AS (user 5-Dec-2026): {normalised name: normalised name it is the same vendor as}
VEND_ASK={}        # look-alike supplier names of this run NOT treated as one vendor (share a distinctive word) -> Settings SUPPLIER SAME AS + WARNING
def _vend_base(s):
    """Supplier name without punctuation and trailing company form: 'SHANGHAI HUITIAN NEW MATERIAL CO,.' = '... CO.,LTD' = 'SHANGHAI HUITIAN NEW MATERIAL'."""
    w=[x for x in re.split(r'[^A-Z0-9]+',str(s or '').upper()) if x]
    while len(w)>1 and w[-1] in _VEND_FORM: w.pop()
    return ' '.join(w)
def _vend_norm(s):
    n=_vend_base(s); return SUP_SAME.get(n,n)
def _vend_hit(a, b):
    """Same vendor? Settings 'FLAT' = batch Make 'FLAT' = 'FLAT (HONG KONG) CO., LIMITED'; KB = KIBING; punctuation / 'CO., LTD' ignored
       (user 5-Dec-2026, RTV: 'SHANGHAI HUITIAN NEW MATERIAL CO,.' and '... CO.,LTD' were two supplier rows); Settings SUPPLIER SAME AS for the rest."""
    a=str(a or '').upper().strip(); b=str(b or '').upper().strip()
    a=SUPPLIER_ALIAS.get(a,a); b=SUPPLIER_ALIAS.get(b,b)
    if not (a and b) or 'UNASSIGNED' in (a,b): return False
    if a in b or b in a: return True
    na,nb=_vend_norm(a),_vend_norm(b)
    if na and nb and (na in nb or nb in na): return True
    if a not in VP_UNKNOWN and b not in VP_UNKNOWN and _sup_tokens(a)&_sup_tokens(b):     # share a distinctive word but not matched: ask (Settings)
        VEND_ASK.setdefault(tuple(sorted((na,nb))),None)
    return False
VP_UNKNOWN=('','?','UNASSIGNED','OTHER / UNASSIGNED'); VP_MRP={}
def vendor_pools(dem, stock, arr, nd, vend):
    """Settings ALLOWED VENDORS on one projection - ONE rule for every output (user rule, Nov 2026:
       "all output workbooks must follow settings, e.g. allowed vendors by customer").
       dem   = {customer name or None: [demand per day]} (every line incl. OEM; None = not split by customer = any vendor)
       stock = {supplier name: qty today}; arr = {supplier name: [arrivals per day]}; vend(customer) = its allowed vendors, preferred first (list; a plain name = one vendor) or None.
       Pools: one per vendor a customer with demand is tied to (that vendor's stock + arrivals), FREE = stock / arrivals of unknown
       vendor (Settings: 'always allowed'), ANY = other vendors (only customers without a vendor rule may use them).
       A tied customer may use its vendors (every row of Settings, top row used first: 'Dow run out then use HU', user 23-Nov-2026) + FREE; a customer without a rule may use everything. Stock-zero day = the first day the
       customers tied to a vendor need more (up to that day) than that vendor + FREE supplied (up to that day), or the pooled
       projection is below zero - the 'up to that day' rule of every projection here (no fixed order of use).
       Returns None when no customer with demand has a rule, else dict(lock=[per day], eff=[per day], pools={label: [own balance:
       supply - demand of that vendor's customers, end of day]}, who={label: [customers]}, first=first day the rule makes short or
       None). eff = projection that follows the rule (< 0 = short by that much); lock = DEAD supply only (stock + arrivals no customer with demand may use; 0 = nothing); a short group (eff < 0) is NOT taken out of the other groups' stock. Sum of the pools = the pooled projection."""
    def vl(c):                                                        # allowed vendors of a customer, preferred first ([] = no rule)
        v=vend(c) if c is not None else None
        return [] if not v else ([v] if isinstance(v,str) else [x for x in v if x])
    tied=sorted({V for c,v in dem.items() if c is not None and any(x>1e-9 for x in v) for V in vl(c)})
    if not tied: return None
    def pool_of(name):
        n=' '.join(str(name or '').split()).upper()
        if n in VP_UNKNOWN: return 'FREE'
        return next((V for V in tied if _vend_hit(V,n)),'ANY')
    sup={p:[0.0]*nd for p in tied+['FREE','ANY']}; need={'ANY':[0.0]*nd}
    for n,q in stock.items(): sup[pool_of(n)][0]+=float(q or 0.0)
    for n,v in arr.items():
        p=pool_of(n)
        for k in range(min(nd,len(v))): sup[p][k]+=float(v[k] or 0.0)
    who={p:[] for p in tied+['ANY']}; gneed={}                        # gneed: customers with the same allowed vendors (same order) = one group
    for c,v in dem.items():
        vs=vl(c)
        if not vs:
            if c is not None and c not in who['ANY']: who['ANY'].append(c)
            for k in range(min(nd,len(v))): need['ANY'][k]+=float(v[k] or 0.0)
            continue
        for V in vs:
            if c not in who[V]: who[V].append(c)
        g=gneed.setdefault(tuple(vs),[0.0]*nd)
        for k in range(min(nd,len(v))): g[k]+=float(v[k] or 0.0)
    def cum(x):
        o=[]; t_=0.0
        for v in x: t_+=v; o.append(t_)
        return o
    G={g:cum(v) for g,v in gneed.items()}; Sc={V:cum(sup[V]) for V in tied}
    Ad=[a_-b_ for a_,b_ in zip(cum(need['ANY']),cum(sup['ANY']))]; Fc=cum(sup['FREE'])
    # Short on day K when some customers tied to vendors need more (up to K) than THEIR vendors + unknown-vendor supply (up to K) - Hall's
    # condition over every set of customer groups (a customer may use several vendors, user 23-Nov-2026 'both allowed, Dow run out then
    # use HU') - or when everything together is short (= the pooled projection). Customers without a rule never add a condition.
    gl=list(G); subs=[]
    if len(gl)<=10:
        for mask in range(1,1<<len(gl)):
            sg=[gl[i] for i in range(len(gl)) if mask>>i&1]; subs.append((sg,sorted({V for g in sg for V in g})))
    else: subs=[([g],list(g)) for g in gl]+[(gl,tied)]
    # Order of use (pools = display): groups with the fewest vendors first, each takes its first vendor until it is used up, then the next.
    order=sorted(gl,key=lambda g:(len(g),g))
    def alloc(K):
        rem={V:Sc[V][K] for V in tied}
        for g in order:
            left=G[g][K]
            for V in g:
                t_=min(max(rem[V],0.0),left); rem[V]-=t_; left-=t_
            if left>1e-9: rem[g[0]]-=left
        return rem
    dead=sum(need['ANY'])<=1e-6
    Dc=cum(sup['ANY']) if dead else [0.0]*nd
    dst=sum(float(q or 0.0) for n,q in stock.items() if pool_of(n)=='ANY') if dead else 0.0
    lock=[0.0]*nd; eff=[0.0]*nd; Sp=[0.0]*nd; short=[0.0]*nd
    for K in range(nd):
        S_=Sp[K]=Fc[K]+sum(Sc[V][K] for V in tied)-sum(G[g][K] for g in gl)-Ad[K]
        viol=max([0.0]+[sum(G[g][K] for g in sg)-sum(Sc[V][K] for V in U) for sg,U in subs])-Fc[K]
        eff[K]=min(S_-Dc[K],-viol) if viol>1e-6 else S_-Dc[K]
        short[K]=max(0.0,S_-eff[K])                                   # what the rule makes unusable for the short customers (first / console only)
        lock[K]=Dc[K]                                                  # the material row leaves out ONLY dead supply (no customer may use it); a short vendor group never pulls down the groups that can run (user 1-Dec-2026)
    al_=[alloc(K) for K in range(nd)]
    pools={**{V:[al_[K][V] for K in range(nd)] for V in tied},'any vendor':[-x for x in Ad],'unknown vendor':Fc}
    first=next((k for k in range(nd) if short[k]>0.5 and eff[k]<-0.5 and Sp[k]>-0.5),None)   # the rule makes the day short (pooled not short)
    dT=[x for x in sup['ANY']] if dead else [0.0]*nd
    if dead and nd: dT[0]-=dst                                        # arrivals only (day 1 also holds the stock)
    return dict(lock=lock,eff=eff,pools=pools,who={**{V:who[V] for V in tied},'any vendor':who['ANY'],'unknown vendor':[]},first=first,
                sup={lab:sum(x) for lab,x in (('any vendor' if p=='ANY' else 'unknown vendor' if p=='FREE' else p,v) for p,v in sup.items())},
                dead_st=dst,st_by=({n:float(q or 0.0) for n,q in stock.items() if pool_of(n)=='ANY'} if dead else {}),dead_T=dT,dead_cum=list(Dc),dead=bool(dead and any(abs(x)>1e-9 for x in sup['ANY'])),tied=list(tied))
def qty_days(q, need, uom=''):
    """ONE text for an arrival quantity: quantity AND its days of cover = qty / Usage/Day (user 29-Nov-2026: "Arrival qty in all Review need to
       show both quantity and inv day converted" + "Yes" for 1_MRP / 4_Status / 5_Web / 6_Email): '93,480 PC = 16.7 days'. No Usage/Day = quantity only."""
    q=float(str(q).replace(',','')); n_=f"{q:,.0f}"+(f" {uom}" if uom else '')
    return f"{n_} = {q/float(need):,.1f} days" if need and float(need)>1e-9 else n_
def ata_days(txt, need, uom=''):
    """'Arrival at plant (Final AtA)' text with every PPC arrival QUANTITY replaced by its days of cover = qty / Usage/Day (user 25-Nov-2026:
       "replace arrival quantity by cover days of that quantity"; DMS BOM Weekly + web page only - the ALERT / email keep quantities).
       'Sun 29-Nov: 93,480' -> 'Sun 29-Nov: 16.7 days'; 'Passed, not received: 1,234 (..)' and '+N more:  218,880  (..)' the same.
       No Usage/Day = text unchanged. PO / PR ETA texts are not touched (they keep quantities)."""
    if not txt or not need or float(need)<=1e-9: return txt
    f=lambda m_: f"{m_.group(1)}{qty_days(m_.group(2),need,uom)}"
    t=re.sub(r'((?:Mon|Tue|Wed|Thu|Fri|Sat|Sun) \d{2}-[A-Za-z]{3}: )([\d,]+(?:\.\d+)?)',f,str(txt))
    t=re.sub(r'(Passed, not received: )([\d,]+(?:\.\d+)?)',f,t)
    return re.sub(r'(\+\d+ more: +)([\d,]+(?:\.\d+)?)',f,t)
def eta_days(txt, need, uom=''):
    """'ETA - PO' / 'ETA - PR' text (`pr_po_text`) with every quantity replaced by its days of cover = qty / Usage/Day (user 25-Nov-2026:
       "also pr and po qty make it cover day with that qty"; same rule as `ata_days`). '10-Jan 400,000' -> '10-Jan 11.2 days';
       '+N more: 5,000 (..)' and 'No date: 800' the same. No Usage/Day = text unchanged. DMS BOM Weekly only."""
    if not txt or not need or float(need)<=1e-9: return txt
    f=lambda m_: f"{m_.group(1)}{qty_days(m_.group(2),need,uom)}"
    t=str(txt)
    for pat in (r'(\+\d+ more: +)([\d,]+(?:\.\d+)?)',r'(No date: )([\d,]+(?:\.\d+)?)'):
        t=re.sub(pat,f,t)
    return re.sub(r'(\b\d{2}-[A-Za-z]{3} )([\d,]+(?:\.\d+)?)(?![\d.]| days)',f,t)
def ata_show(txt, codes, need, uom=''):
    """'Arrival at plant (Final AtA)' as SHOWN - ONE rule for EVERY output (user 26-Nov-2026: "Arrival at plant (Final AtA) in 6_email
       should be same as 4_Status and 1_MRP"): 1_MRP ALERT / Action List (-> MRP by Line), 4_Status BOM Weekly (copied from the ALERT),
       5_Web, 6_Email. = the 4_Status rule of 25-Nov-2026: PPC In_Transit arrivals (`_ata_text`) with every quantity as its days of cover
       (`ata_days`); no arrival -> the dated open PO lines, then the PR lines ('PO ETA: dd-Mmm N days  ;  PR ETA: ...', `pr_po_text`,
       `eta_days`); nothing on any = None (blank). Information only - in no calculation. Every quantity =
       quantity AND days of cover ('Sun 29-Nov: 93,480 PC = 16.7 days', `qty_days`, user 29-Nov-2026)."""
    if txt and str(txt).strip(): return ata_days(txt,need,uom)
    codes=[c_ for c_ in (codes or []) if c_]
    t=[k_+' ETA: '+eta_days(x_,need,uom) for k_ in ('PO','PR') for x_ in [pr_po_text(codes,kind=k_,dated_only=True) if codes and PRPO_LINES else '-'] if x_ and x_!='-']
    return '  ;  '.join(t) or None
def _ata_text(shs, d0):
    """'Arrival at plant (Final AtA)' text of a list of shipments, one line each: dates already passed (not yet received) as one total,
       the next ATA_SHOW arrival dates (two per line), the rest as one total. None when nothing is on the way."""
    by_d={}
    for s_ in shs:
        if s_.get('raw') is not None: by_d[s_['raw']]=by_d.get(s_['raw'],0.0)+s_['qty']
    past_=[(d_,q_) for d_,q_ in sorted(by_d.items()) if q_ and d_<d0]; fut_=[(d_,q_) for d_,q_ in sorted(by_d.items()) if q_ and d_>=d0]
    ln_=[]
    if past_: ln_.append(f"Passed, not received: {sum(q for _,q in past_):,.0f}"+(f" ({past_[0][0]:%d-%b})" if len(past_)==1 else f" ({past_[0][0]:%d-%b} → {past_[-1][0]:%d-%b})"))
    nx_=[f"{d_:%a %d-%b}: {q_:,.0f}" for d_,q_ in fut_[:ATA_SHOW]]
    for i_ in range(0,len(nx_),2): ln_.append('   |   '.join(nx_[i_:i_+2]))
    if len(fut_)>ATA_SHOW: rest_=fut_[ATA_SHOW:]; ln_.append(f"+{len(rest_)} more:  {sum(q for _,q in rest_):,.0f}  ({rest_[0][0]:%d-%b} → {rest_[-1][0]:%d-%b})")
    return '\n'.join(ln_) or None
def vp_dead(m):
    """Stock today / arrivals per day of material m that no customer may use (Settings ALLOWED VENDORS, 1_MRP rule = vendor_pools):
       (dead stock, [dead arrivals per day], is_dead(supplier name)). (0, None, None) when the rule leaves everything usable."""
    vp=VP_MRP.get(m) or {}
    if not vp.get('dead'): return 0.0,None,None
    def is_dead(n):
        n=' '.join(str(n or '').split()).upper()
        return n not in VP_UNKNOWN and not any(_vend_hit(V,n) for V in vp.get('tied') or [])
    return float(vp.get('dead_st') or 0.0),(vp.get('dead_T') if any(abs(v)>1e-9 for v in (vp.get('dead_T') or [])) else None),is_dead
def vp_nc(m, ships=None, d0=None):
    """SHOW IT, DON'T COUNT IT (user 28-Nov-2026: "it is a physical fact ... ignore means don't count the stock and the arrival in
       calculation because it is no demand yet"): stock / in transit of material m that no customer with demand may use (`vp_dead`).
       Every shown stock / In transit / SAP / count / overdue / Arrival at plant field includes it; every calculation (cover, stock-zero,
       Inv. Days, projection, class) leaves it out. Returns dict(st=stock, it=in transit total, sups=[supplier names], txt=one line
       'Not counted (no customer demand yet): ...', txt_it=the in-transit part only, for 'Arrival at plant') or None."""
    dst,dT,is_dead=vp_dead(m)
    if not is_dead: return None
    sh_=[s_ for s_ in ((ships or {}).get(m) or []) if s_.get('raw') is not None and is_dead(s_.get('sup'))]
    vp=VP_MRP.get(m) or {}
    sups=sorted({str(s_.get('sup')) for s_ in sh_ if s_.get('sup')}|{str(n) for n,q in (vp.get('st_by') or {}).items() if is_dead(n) and abs(q)>1e-9})
    it=sum(dT or [])
    if dst<=1e-9 and it<=1e-9: return None
    t_=[]
    if dst>1e-9: t_.append(f"stock {dst:,.0f}")
    if it>1e-9:
        ds_=sorted(s_['raw'] for s_ in sh_)
        t_.append(f"in transit {it:,.0f}"+(f" ({ds_[0]:%d-%b})" if ds_ and ds_[0]==ds_[-1] else (f" ({ds_[0]:%d-%b} → {ds_[-1]:%d-%b})" if ds_ else '')))
    h_='Not counted (no customer demand yet'+(': '+', '.join(sups) if sups else '')+'): '
    return dict(st=float(dst),it=float(it),sups=sups,txt=h_+' + '.join(t_),txt_it=(h_+t_[-1] if it>1e-9 else None))
def _mrp_vendor_pools(b, P, T, stk, rules, ships, d0, nd):
    """vendor_pools on the 1_MRP projection of one material: demand per customer (b['cust_line'], OEM already out), stock by
       supplier (b['sup']: MB52 batches / count by supplier), in transit by supplier (b['sup'] transit, else the PPC In_Transit shipments);
       what cannot be named goes to 'unknown vendor' (stock) / 'not split by customer' (demand), so the pools add up to S."""
    m=b['mat']; dem={}; nv={}
    for k_,v_ in (b.get('cust_line') or {}).items():
        cu=(k_[0] if isinstance(k_,tuple) else k_); nm=' '.join(str(cu or '').split())
        a_=dem.setdefault(nm,[0.0]*nd)
        for k in range(min(nd,len(v_))): a_[k]+=float(v_[k] or 0.0)
        nv[nm]=list(rules.get((_norm(nm),m)) or []) or None
    r_=[P[k]-sum(v[k] for v in dem.values()) for k in range(nd)]
    if any(abs(x)>1e-6 for x in r_): dem[None]=r_
    st={}; av={}
    if b.get('sup'):
        for sp in b['sup']:
            n=str(sp.get('name') or ''); st[n]=st.get(n,0.0)+float(sp.get('stock') or 0.0)
            av.setdefault(n,[0.0]*nd); av[n]=[av[n][k]+float((sp.get('transit') or [0.0]*nd)[k] if k<len(sp.get('transit') or []) else 0.0) for k in range(nd)]
    else:
        for s_ in ships.get(m,[]):
            if s_.get('date') is None: continue
            k=(s_['date']-d0).days
            if 0<=k<nd: av.setdefault(str(s_.get('sup') or ''),[0.0]*nd)[k]+=float(s_['qty'])
    rs=stk-sum(st.values())
    if abs(rs)>1e-6: st['']=st.get('',0.0)+rs
    ra=[T[k]-sum(v[k] for v in av.values()) for k in range(nd)]
    if any(abs(x)>1e-6 for x in ra): av['']=[av.get('',[0.0]*nd)[k]+ra[k] for k in range(nd)]
    return vendor_pools(dem,st,av,nd,lambda c: nv.get(c))
def vp_console(VP, d0):
    """One console text for vendor_pools results {name: vp}: the rule and whether it moved a stock-zero day."""
    out=[]
    for nm,vp in VP.items():
        lk=vp['first']
        rt_=vp_rules_txt(vp)
        out.append(f"{nm} [{rt_}] -> "+(f"the rule makes {d0+pd.Timedelta(days=lk):%d-%b} a stock-zero day (the allowed vendors cannot cover every customer; pooled stock still positive)" if lk is not None else 'no stock-zero day changes'))
    return '; '.join(out)
def vp_rules_txt(vp):
    """Short text of a vendor_pools result: who uses which vendor (Settings) and the supply of each."""
    t=[]
    for lab,cs in vp['who'].items():
        if lab=='unknown vendor' and not vp['sup'].get(lab): continue
        if lab=='any vendor' and not cs and not vp['sup'].get(lab): continue
        t.append(f"{lab}: {', '.join(cs) or ('every customer' if lab=='unknown vendor' else 'no customer')} (stock + arrivals {vp['sup'].get(lab,0):,.0f})")
    return '; '.join(t)
