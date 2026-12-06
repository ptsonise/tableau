# 14b - 2_WSA output (user 4-Dec-2026: "bring the input WSA back, you read it, but just to build output WSA as the attached").
# The WSA file is read ONLY here, AFTER every other output is finished; its numbers never reach 1_MRP / 3_Inbound / 4_Status / 5_Web / 6_Email.
# Rebuilt from the retired step 2 (git e3c1964^ src/14_wsa_align.py). The numbers come from CAP[0] = `capture_run` of the main run.
# today's row, then previous Balance - Actual + Delivered. Rows before today keep the numbers they had (values).
# Delivered and the columns after it are copied as they are (the planner's own formulas such as =10000*4 or =A747-40 are kept).
# A sheet with two materials side by side (Potting Material, Tapes) becomes two sheets. The Dashboard's lookup column index is
# set to the new Plant + Port Days column. Edited at XML level: every other sheet, pivot, query and format stays as it is.
ALIGN_SHEET='PPC_Plan_Req'   # the plan table the rebuilt columns read (added to the aligned WSA file)
ARCHIVE_SHEET='Archive'      # delivery records of the deleted rows (before the 1st of the current month)
WSA_HDR=7                    # header row of every planning sheet
WSA_SLOTS=8                  # customer columns on every planning sheet (at least)
WSA_SPLIT_NAMES={'Potting Material':'Potting Material B','Tapes':'Tapes Perforated'}   # 2nd material of a two-material sheet
LABELS={('Tapes',0):'Tapes - Cell Fixation',('Tapes',1):'Tapes - Perforated 500m',('Potting Material',0):'Potting Material - Part A',('Potting Material',1):'Potting Material - Part B'}
SKIP={'Total_Plan_Req','Stock'}
LABELS.update({('Potting Material B',0):'Potting Material - Part B',('Tapes Perforated',0):'Tapes - Perforated 500m'})
ALIGN_COLS=['Date','Production line','Plan customer','MIS customer','WSA planning sheet','WSA column','Counted in Balance',
            'Modules','Qty per module','Requirement','MW','Unit','Material code(s)','Qty source']
ARCH_COLS=['Planning sheet','Required Plant Date','Delivered','Scheduled Delivery','PO','Shipper','Remarks','Booking Approval Date',
           'Readiness','ETD','BL#','Vessel ETA','Invoice','Reference','State']
WSA_FIX1=[('date','Required Plant Date',12),('day','Day',6),('bal','Balance',12),('plan','Planned modules per day',11),('dem','Demand',12)]
WSA_FIX2=[('actmod','Actual modules per day',10),('act','Actual',11),('mw','MW per day',9),('actmw','Actual MW per day',9),
          ('pdays','Plant Days',9),('pport','Plant + Port Days ETA +5 Days',11),('ppcit','PPC In Transit (arrivals)',11),('ppcsup','PPC In Transit (Supplier Name)',30),
          ('ppcpp','Plant + Port Days (PPC In Transit)',12),('dlv','Delivered',11),('sch','Scheduled Delivery',12),
          ('po','PO',13),('ship','Shipper',16),('rem','Remarks',22),('book','Booking Approval Date',12),('ready','Readiness',11),
          ('etd','ETD',11),('bl','BL#',18),('vessel','Vessel ETA',26),('status','Status',11),('inv','Invoice',13),('ref','Reference',13),
          ('rem2','Remarks 2',18),('vlock','Vendor rule: not usable (Settings ALLOWED VENDORS)',14),('vpool','Vendor rule: stock + arrivals - demand by allowed vendor (up to that day)',46)]
_ALIGN_SFX=re.compile(r'\s*\(aligned \d{4}-\d{2}-\d{2}\)$')

WSA_REFS=[None]              # the WSA planning blocks of this run (PO + BL# of every row): PPC In_Transit lines are matched to them
ALIGN_STAT={}                # align_wsa: ppc_sheets = [planning sheets with PPC arrivals, planning sheets]
_num=lambda x: float(x) if isinstance(x,(int,float)) and not isinstance(x,bool) else None
def cv(rows,r,c):
    if r<1 or c<1 or r>len(rows): return None
    row=rows[r-1]; return row[c-1] if c<=len(row) else None

def _wsa_lookup(src):
    """WSA 'Lookup' sheet: (MIS plant, MIS customer) -> customer column label; customer -> labels (any plant)."""
    by={}; bycu={}
    try:
        for r in wb_ro(src)['Lookup'].iter_rows(min_row=2,values_only=True):
            if not r or len(r)<4 or not r[1] or not r[2] or not r[3]: continue
            pl,cu,lab=_norm(r[1]),_norm(r[2]),' '.join(str(r[3]).split())
            by[(pl,cu)]=lab; bycu.setdefault(cu,Counter())[lab]+=1
    except Exception as ex_: print(f"NOTE: WSA 'Lookup' sheet not read ({type(ex_).__name__}: {ex_}) - customer columns named after the MIS customer")
    return by,bycu

def _plant_keys(line):
    """Plan production line -> the plant names the WSA Lookup uses ('USA Line 3' -> 'l3', 'Runergy' -> 'runergy l1' ...)."""
    n=_norm(line); m=re.match(r'^(?:usa\s*)?line\s*(\d+)$',n) or re.match(r'^l\s*(\d+)$',n)
    if m: return [f'l{m.group(1)}']
    if n.startswith('runergy') or n.startswith('runenergy'): return [n,'runergy l1','runergy l2','runergy']
    if n.startswith('imperial') or n.startswith('ic star'): return [n,'imperial star']
    if n.startswith('arizona'): return [n,'arizona']
    if n.startswith('inox'): return [n,'inox 1','inox 2']
    return [n]

def _hdr_role(h):
    """Planning-sheet header (normalised) -> field."""
    if not h: return None
    if h.startswith('required plant date'): return 'date'
    if h in ('d','day'): return 'day'
    if h.startswith('balance'): return 'bal'
    if h.startswith('planned modules') or h.startswith('modules per day'): return 'plan'
    if h.startswith('demand'): return 'dem'
    if h.startswith('actual modules'): return 'actmod'
    if h.startswith('actual mw'): return 'actmw'
    if h=='actual' or h.startswith('actual consum'): return 'act'
    if h.startswith('mw per day'): return 'mw'
    if h.startswith('plant days'): return 'pdays'
    if h.startswith('plant + port days (ppc'): return 'ppcpp'
    if h.startswith('ppc in transit (supplier'): return 'ppcsup'
    if h.startswith('ppc in transit'): return 'ppcit'
    if h.startswith('plant + port'): return 'pport'
    if h.startswith('delivered'): return 'dlv'
    if h.startswith('scheduled'): return 'sch'
    if h=='po' or h.startswith('po '): return 'po'
    if h.startswith('shipper'): return 'ship'
    if h.startswith('remarks'): return 'rem'
    if h.startswith('booking'): return 'book'
    if h.startswith('readiness'): return 'ready'
    if h=='etd' or h.startswith('etd '): return 'etd'
    if h.startswith('bl'): return 'bl'
    if h.startswith('vessel'): return 'vessel'
    if h.startswith('invoice'): return 'inv'
    if h.startswith('reference'): return 'ref'
    if h.startswith('status'): return 'status'
    if h.startswith('vendor rule: not usable'): return 'vlock'
    if h.startswith('vendor rule'): return 'vpool'
    return 'other'

WSA_QTY_ROLES=('bal','dem','act','dlv','sch','ppcit','vlock')     # planner sheet columns holding quantities (in the sheet unit)
def wsa_block_to_bom(rv, rf, hr, role, codes, uom, sheet, log=True):
    """UNIT = YOUR BOM UNIT on the planner's WSA sheet (user 26-Nov-2026, answer 8): a sheet typed in another unit than your BOM
       (Sealant 'DRUM(270KG/DRUM)', BOM KG) has every quantity cell of its rows (Balance, Demand, Actual, Delivered, Scheduled, ...)
       converted IN PLACE with `to_bom` - deliveries by the row's Shipper (Huitian = HU 270, Dowsil = DOW 250), the other cells by the
       main supplier. Only when the PPC Count gives that conversion; a unit label with no conversion (EVA 'Pcs' vs M2) stays as before.
       rf (formulas) of a converted cell is cleared so the value is used. Returns (unit label to use, note or '')."""
    c=next((x for x in codes if bom_unit(x)),None)
    if not c: return uom,''
    b=bom_unit(c); su=_usyn(re.split(r'[(\[]',str(uom or ''))[0])
    if not su or su==_usyn(b) or not _unit_tables()['fac'].get((c,su,_usyn(b))): return uom,''
    cs=role.get('ship'); n=0
    for r in range(hr+1,len(rv)+1):
        sh_=cv(rv,r,cs) if cs else None
        for k in WSA_QTY_ROLES:
            j=role.get(k)
            if not j: continue
            v=cv(rv,r,j)
            if not isinstance(v,(int,float)) or isinstance(v,bool) or not v: continue
            q=to_bom(c,v,su,sh_ if k in ('dlv','sch') else None,f'WSA sheet {sheet} ({k})',log=log)
            rv[r-1][j-1]=q; n+=1
            if rf is not None and r<=len(rf) and j<=len(rf[r-1]):     # your formula kept, times the factor ('=64+16' -> '=(64+16)*270'); else the value
                f_=rf[r-1][j-1]; rf[r-1][j-1]=(f"=({f_[1:]})*{q/v:g}" if (q is not None and isinstance(f_,str) and re.fullmatch(r'=[0-9.+\-*/() ]+',f_)) else None)   # constants only (a cell reference is converted already)
    return b,(f"your sheet unit {uom} -> {b} (x PPC Count 'Quantity' by Shipper; {n} cells)" if n else '')

def _wsa_read(wv, wf):
    """Planning blocks of a WSA file in any layout: the column of each field by its header, the customer columns (between
       Balance and Delivered), codes, unit, material name and the row of each date."""
    out=[]
    for sh in wv.sheetnames:
        if sh in SKIP or sh in (ALIGN_SHEET,ARCHIVE_SHEET): continue
        ws=wv[sh]
        if ws.sheet_state!='visible': continue
        rv=[list(r) for r in ws.iter_rows(values_only=True)]
        starts=sorted([(r+1,c+1) for r,row in enumerate(rv[:12]) for c,x in enumerate(row[:200]) if str(x).strip().startswith('Required Plant Date')],key=lambda x:x[1])
        if not starts: continue
        rf=[list(r) for r in wf[sh].iter_rows(values_only=True)]
        maxc=max(len(r) for r in rv)
        for bi,(hr,c0) in enumerate(starts):
            c1=(starts[bi+1][1]-1) if bi+1<len(starts) else maxc
            role={'date':c0}; cust=[]; dropped=[]
            for c in range(c0+1,c1+1):
                raw=cv(rv,hr,c); ro=_hdr_role(_hnorm(raw))
                if ro is None: continue
                if ro=='day' and c==c0+1: role['day']=c; continue
                if ro in ('other','day'):
                    if 'bal' in role and 'dlv' not in role: cust.append((c,' '.join(str(raw).split())))
                    elif 'dlv' in role: dropped.append(' '.join(str(raw).split()))
                    continue
                if ro=='rem' and 'rem' in role: ro='rem2'
                if ro=='act': role['act']=c; continue              # 'Actual consumption' twice (EPE 480): the last one is the one Balance uses
                role.setdefault(ro,c)
            if 'bal' not in role or 'sch' not in role or 'dem' not in role: continue
            if 'book' not in role and 'rem' in role and 'ready' in role:          # a Booking column without a header (EPE 420 GSM)
                for c in range(role['rem']+1,role['ready']):
                    if not _hnorm(cv(rv,hr,c)): role['book']=c; break
            codes=[]; uom=''; mname=''
            for r in range(1,hr):
                for c in range(c0,c1+1):
                    x=cv(rv,r,c)
                    if isinstance(x,str):
                        if CODE.match(x.strip()) and x.strip() not in codes: codes.append(x.strip())
                        if x.strip().startswith('Unit of Measurement'): uom=str(cv(rv,r,c+2) or '').strip()
                        if x.strip().startswith('Supplier & Material'): mname=str(cv(rv,r,c+2) or '').strip()
            uom,unote=wsa_block_to_bom(rv,rf,hr,role,codes,uom,sh)      # quantities in YOUR BOM unit (Sealant drums -> KG)
            dates={}
            for r in range(hr+1,len(rv)+1):
                x=cv(rv,r,c0)
                if isinstance(x,(dt.datetime,dt.date)): dates.setdefault(pd.Timestamp(x).normalize(),r)
            out.append(dict(sheet=sh,block=bi,nblocks=len(starts),label=LABELS.get((sh,bi)) or (sh if len(starts)==1 else f'{sh} #{bi+1}'),
                            hr=hr,c0=c0,c1=c1,role=role,cust=cust,dropped=dropped,codes=codes,uom=uom,unote=unote,mname=mname,dates=dates,rv=rv,rf=rf))
    return out

class _Styles:
    """styles.xml of the WSA file + the few cell formats the rebuilt sheets use (appended once, reused on the next run)."""
    def __init__(self, sty):
        import copy
        from lxml import etree
        self.E=etree; self.cp=copy; self.M='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
        self.st=etree.fromstring(sty); M=self.M
        self.nfs=self.st.find(M+'numFmts')
        if self.nfs is None: self.nfs=etree.Element(M+'numFmts',count='0'); self.st.insert(0,self.nfs)
        self.fonts=self.st.find(M+'fonts'); self.fills=self.st.find(M+'fills'); self.borders=self.st.find(M+'borders'); self.xfs=self.st.find(M+'cellXfs')
        self.dxfs=self.st.find(M+'dxfs')
        if self.dxfs is None:
            self.dxfs=etree.Element(M+'dxfs',count='0'); cs=self.st.find(M+'cellStyles')
            (cs if cs is not None else self.xfs).addnext(self.dxfs)
        self.f0=self.fonts.findall(M+'font')[0]
    @staticmethod
    def _sig(e): return (e.tag,tuple(sorted(e.attrib.items())),tuple(_Styles._sig(c) for c in e))
    def _add(self, parent, el, tag):
        M=self.M; kids=parent.findall(M+tag); sg=self._sig(el)
        for i,k in enumerate(kids):
            if self._sig(k)==sg: return i
        parent.append(el); parent.set('count',str(len(kids)+1)); return len(kids)
    def numfmt(self, code):
        M=self.M
        for e in self.nfs.findall(M+'numFmt'):
            if e.get('formatCode')==code: return int(e.get('numFmtId'))
        nid=max([163]+[int(e.get('numFmtId')) for e in self.nfs.findall(M+'numFmt')])+1
        self.E.SubElement(self.nfs,M+'numFmt',numFmtId=str(nid),formatCode=code); self.nfs.set('count',str(len(self.nfs.findall(M+'numFmt'))))
        return nid
    def font(self, bold=False, size=None, rgb=None):
        M=self.M; f=self.cp.deepcopy(self.f0)
        for ch in list(f):
            if ch.tag in (M+'b',M+'sz',M+'color') or (ch.tag==M+'scheme' and rgb): f.remove(ch)
        if bold: f.insert(0,self.E.Element(M+'b'))
        sz=self.E.Element(M+'sz'); sz.set('val',str(size or self._size0())); f.append(sz)
        if rgb: c=self.E.Element(M+'color'); c.set('rgb',rgb); f.append(c)
        else:
            c0=self.f0.find(M+'color')
            if c0 is not None: f.append(self.cp.deepcopy(c0))
        return self._add(self.fonts,f,'font')
    def _size0(self):
        s=self.f0.find(self.M+'sz'); return s.get('val') if s is not None else '11'
    def fill(self, rgb):
        M=self.M; f=self.E.Element(M+'fill'); p=self.E.SubElement(f,M+'patternFill',patternType='solid')
        self.E.SubElement(p,M+'fgColor',rgb=rgb); self.E.SubElement(p,M+'bgColor',indexed='64')
        return self._add(self.fills,f,'fill')
    def border(self):
        M=self.M; b=self.E.Element(M+'border')
        for side in ('left','right','top','bottom'):
            s=self.E.SubElement(b,M+side,style='thin'); self.E.SubElement(s,M+'color',rgb='FFBFBFBF')
        self.E.SubElement(b,M+'diagonal')
        return self._add(self.borders,b,'border')
    def xf(self, nf=0, font=0, fill=0, border=0, h=None, v=None, wrap=False):
        M=self.M; a={'numFmtId':str(nf),'fontId':str(font),'fillId':str(fill),'borderId':str(border),'xfId':'0'}
        if nf: a['applyNumberFormat']='1'
        if font: a['applyFont']='1'
        if fill: a['applyFill']='1'
        if border: a['applyBorder']='1'
        e=self.E.Element(M+'xf',**a)
        if h or v or wrap:
            e.set('applyAlignment','1'); al=self.E.SubElement(e,M+'alignment')
            if h: al.set('horizontal',h)
            if v: al.set('vertical',v)
            if wrap: al.set('wrapText','1')
        return self._add(self.xfs,e,'xf')
    def dxf(self, font_rgb, fill_rgb, bold=False):
        M=self.M; d=self.E.Element(M+'dxf'); f=self.E.SubElement(d,M+'font')
        if bold: self.E.SubElement(f,M+'b')
        self.E.SubElement(f,M+'color',rgb=font_rgb)
        p=self.E.SubElement(self.E.SubElement(d,M+'fill'),M+'patternFill'); self.E.SubElement(p,M+'bgColor',rgb=fill_rgb)
        return self._add(self.dxfs,d,'dxf')
    def yellow_xfs(self):
        """cellXfs indexes with a yellow fill (the planner's typed balances)."""
        M=self.M; fills=self.fills.findall(M+'fill'); out=set()
        for i,x in enumerate(self.xfs.findall(M+'xf')):
            try:
                pf=fills[int(x.get('fillId') or 0)].find(M+'patternFill'); fg=pf.find(M+'fgColor') if pf is not None else None
                if fg is not None and str(fg.get('rgb') or '').upper() in ('FFFFFF00','FFFF00'): out.add(str(i))
            except (IndexError,ValueError): pass
        return out
    def bytes(self): return self.E.tostring(self.st,xml_declaration=True,encoding='UTF-8',standalone=True)

def _xcell(ref, v=None, s=0, f=None):
    """One <c> element as text: formula + cached value, a number, a date (as serial), text (inline) or an empty styled cell."""
    from xml.sax.saxutils import escape
    sa=f' s="{s}"' if s else ''
    if isinstance(v,(dt.datetime,dt.date)): v=(pd.Timestamp(v).normalize()-pd.Timestamp('1899-12-30')).days
    if isinstance(v,float) and v!=v: v=None                        # NaN
    def num(x): return str(int(x)) if float(x)==int(x) and abs(x)<1e15 else repr(float(x))
    if f:
        fx='<f>'+escape(f)+'</f>'
        if isinstance(v,bool): return f'<c r="{ref}"{sa} t="b">{fx}<v>{int(v)}</v></c>'
        if isinstance(v,(int,float)): return f'<c r="{ref}"{sa}>{fx}<v>{num(v)}</v></c>'
        if isinstance(v,str): return f'<c r="{ref}"{sa} t="str">{fx}<v>{escape(v)}</v></c>'
        return f'<c r="{ref}"{sa}>{fx}</c>'
    if isinstance(v,bool): return f'<c r="{ref}"{sa} t="b"><v>{int(v)}</v></c>'
    if isinstance(v,(int,float)): return f'<c r="{ref}"{sa}><v>{num(v)}</v></c>'
    if isinstance(v,str) and v!='':
        sp=' xml:space="preserve"' if v!=v.strip() or '\n' in v else ''
        return f'<c r="{ref}"{sa} t="inlineStr"><is><t{sp}>{escape(v)}</t></is></c>'
    return f'<c r="{ref}"{sa}/>' if s else ''

def _carry_formula(fx, r_old, colmap, r_new):
    """The planner's formula in a delivery column, moved to the new layout: only constants (=10000*4) or references to cells of
       the same row (=A747-40) whose column exists in the new layout; anything else -> None (the value is copied instead)."""
    s=str(fx)[1:] if str(fx).startswith('=') else str(fx)
    if '!' in s or ':' in s or '"' in s or '[' in s: return None
    from openpyxl.utils import column_index_from_string as CI
    out=[]; pos=0
    for m in re.finditer(r'(\$?)([A-Z]{1,3})(\$?)(\d+)',s):
        if m.start()>0 and (s[m.start()-1].isalpha() or s[m.start()-1]=='_'): return None
        if int(m.group(4))!=r_old: return None
        nc=colmap.get(CI(m.group(2)))
        if nc is None: return None
        out.append(s[pos:m.start()]+m.group(1)+nc+m.group(3)+str(r_new)); pos=m.end()
    out.append(s[pos:])
    if re.search(r'[A-Za-z]{2,}\(',s): return None                     # functions: not moved
    return ''.join(out)

# ---------- front / back glass: one sheet per glass (user rule, Nov 2026) ----------
WSA_DROP_SHEETS=('Total_Plan_Req',)   # left out of 2_WSA, + every sheet hidden in your WSA file (`wsa_hidden_sheets`, user 4-Dec-2026)
_GQ_PLAN=('bal','dem','act','ppcit'); _GQ_DLV=('sch','dlv')
_GT=('po','ship','rem','book','ready','etd','bl','vessel','inv','ref','rem2')
def _gcell(rows,r,c): return rows[r-1][c-1] if (r and c and 0<r<=len(rows) and 0<c<=len(rows[r-1])) else None
def _gset(rows,r,c,v):
    while len(rows)<r: rows.append([])
    if len(rows[r-1])<c: rows[r-1].extend([None]*(c-len(rows[r-1])))
    rows[r-1][c-1]=v
def _glass_side(m, AD):
    """'F' (front glass: Front / HTAR / ARC) or 'B' (back glass: Back / Printed) by the MIS Common Name, else None."""
    t=str(((AD.get('blocks') or {}).get(m) or {}).get('common') or '')
    if _kind_of(t)!='GLASS': return None
    s=_desc_keys(t)['side']
    return next(iter(s)) if len(s)==1 else None
def _it_bl_index():
    """PPC In_Transit lines (all of them, material traced like 1_MRP) by BL number: (line, material, Final Qty.)."""
    ix={}; tail={}
    try: rows=list(wb_ro(MIS_PATH_[0])['In Transit'].iter_rows(values_only=True)) if MIS_PATH_[0] else []
    except Exception: rows=[]
    if len(rows)<2: return ix,tail
    I_=IT_CANON.index; iF,iQ,iQ0,iHB,iMB=I_('Final RM Code'),I_('Final Qty.'),I_('Qty'),I_('HBLNo.'),I_('MBL')
    for k,r in enumerate(rows[1:]):
        q=_num_cell(r[iQ]) if iQ<len(r) else None
        if q is None and iQ0<len(r): q=_num_cell(r[iQ0])
        c=str(r[iF] or '').strip().upper()
        if not c or not q: continue
        for b in _bl_set(r[iHB] if iHB<len(r) else None)|_bl_set(r[iMB] if iMB<len(r) else None):
            ix.setdefault(b,[]).append((k,c,q))
            if len(b)>=8: tail.setdefault(b[-8:],[]).append((k,c,q,b))
    return ix,tail
def _glass_shares(bl_cell, sides, ix, tail, A):
    """Front / back share of one planner row from the In_Transit lines of its BL numbers (None: no line of these glasses)."""
    per={}; seen=set()
    for b in _bl_set(bl_cell):
        hits=list(ix.get(b,[]))
        if len(b)>=8: hits+=[(k,c,q) for k,c,q,b2 in tail.get(b[-8:],[]) if b2!=b and (b2.endswith(b) or b.endswith(b2))]
        for k,c,q in hits:
            s=sides.get(A(c))
            if s and k not in seen: seen.add(k); per[s]=per.get(s,0.0)+q
    tot=sum(per.values())
    return {s:per.get(s,0.0)/tot for s in ('F','B')} if tot>0 else None
def _glass_part(B, side, codes, name, shares, note, block_no, dash, oname):
    """One glass of a planning block that counts front + back: every quantity of the planner's rows split - deliveries
       (Scheduled, Delivered) by the In_Transit lines of the row's BL# (shares), else 1:1; Balance / Demand / Actual / PPC
       arrivals of the kept rows 1:1 (one front + one back glass per module). Delivery text stays only on the rows whose
       shipment has this glass."""
    rv=[list(x) for x in B['rv']]; rf=[list(x) for x in B['rf']]; ro=B['role']
    for d,r in B['dates'].items():
        sd=(shares.get(r) or {}).get(side,0.5)
        has_q=any((_num(_gcell(B['rv'],r,ro[k])) or 0)!=0 for k in _GQ_DLV if k in ro)
        for k in _GQ_PLAN+_GQ_DLV:
            if k not in ro: continue
            v=_num(_gcell(B['rv'],r,ro[k]))
            if v is None: continue
            nv=round(v*(sd if k in _GQ_DLV else 0.5),6)
            _gset(rv,r,ro[k],None if (k in _GQ_DLV and v and not nv) else nv); _gset(rf,r,ro[k],None)     # none of this glass: blank
        if has_q and sd<=1e-9:
            for k in _GT:
                if k in ro: _gset(rv,r,ro[k],None); _gset(rf,r,ro[k],None)
    return dict(B,rv=rv,rf=rf,codes=list(codes),label=name,oname=oname,block=block_no,note=note,dash=dash,src_label=B['label'])
def _glass_split(blocks, AD):
    """Front and back glass on their own sheets (user rule, Nov 2026: 'I want front glass and back glass separated in different
       sheets' - one Balance per glass; the BOM uses both codes). A planning block with front + back glass becomes
       '<sheet> Front' + '<sheet> Back'. A block that lists one glass but counts its partner too (BL# lines of the other glass:
       Glass G12R Topcon Subanci = 356 front + 333 back) is split the same way: its own glass keeps the sheet ('<sheet> Front'),
       the partner gets '<sheet> Back' - the customer project keeps its own sheets (user rule, Nov 2026: 'follow the MRP daily
       settings ... which supplier goes with which customer'; a glass on 2+ sheets is split by customer and supplier in
       _wsa_shared). Delivery rows are split by the In_Transit lines of their BL#, else 1 front : 1 back. The new sheets carry
       'glass only' in A1, so the next run (on the aligned file) does not split them again. Returns (blocks, info); info['arch']
       splits the Archive records of the split blocks the same way."""
    al=AD.get('alias') or {}; A=lambda c: al.get(c,c)
    ix,tail=_it_bl_index()
    res=[]; info=dict(renames={},lines=[],src={},n_bl=0,n_11=0)
    word={'F':'front','B':'back'}
    def shares_of(B,sides):
        sh={}
        if 'bl' not in B['role']: return sh
        for d,r in B['dates'].items():
            has_q=any((_num(_gcell(B['rv'],r,B['role'][k])) or 0)!=0 for k in _GQ_DLV if k in B['role'])
            s_=_glass_shares(_gcell(B['rv'],r,B['role']['bl']),sides,ix,tail,A)
            if s_ is not None: sh[r]=s_
            if has_q: info['n_bl' if s_ is not None else 'n_11']+=1
        return sh
    def split(o,B,mats,sides,extra=''):
        sh_=B['sheet']; nm={'F':f'{sh_[:25]} Front','B':f'{sh_[:26]} Back'}
        shares=shares_of(B,sides)
        own=sides[A(mats[0])] if extra else 'F'; oth='B' if own=='F' else 'F'
        P=_glass_part(B,own,[c for c in mats if sides[A(c)]==own],nm[own],shares,f"({word[own]} glass only - {word[oth]} glass: sheet '{nm[oth]}')",0,True,nm[own])
        Q=_glass_part(B,oth,[c for c in sides if sides[c]==oth and (not extra or c not in mats)] if extra else [c for c in mats if sides[A(c)]==oth],
                      nm[oth],shares,f"({word[oth]} glass only - {word[own]} glass: sheet '{nm[own]}')",100,False,nm[oth])
        res.extend([(o,0,P),(o,1,Q)]); info['renames'][sh_]=nm[own]; info['src'][B['label']]=dict(F=nm['F'],B=nm['B'],sides=sides)
        info['lines'].append(f"{sh_} -> {nm[own]} ({', '.join(P['codes'])}) + {nm[oth]} ({', '.join(Q['codes'])}{extra})")
    for o,B in enumerate(blocks):
        mats=[c for c in B['codes'] if c in AD['blocks']]
        sides={A(c):_glass_side(c,AD) for c in mats}
        mk_=next((v for row in B['rv'][:max(B['hr']-1,0)] for v in row if isinstance(v,str) and 'glass only' in v.lower()),None)
        marked=mk_ is not None
        if marked:                                 # split by an earlier run: keep its note (and so the marker) in A1
            i_=mk_.lower().find('glass only'); j_=mk_.rfind('(',0,i_); B=dict(B,note=mk_[j_ if j_>=0 else i_:].strip())
            if re.search(r"its (front|back) glass RM|includes the (front|back) glass of sheet",mk_):
                info['lines'].append(f"WARNING: '{B['sheet']}' comes from an aligned file of an older version (a customer's glass added to "
                                     "another customer's sheet) - run the script on your own WSA file")
        if mats and all(sides.values()) and set(sides.values())=={'F','B'}:
            split(o,B,mats,sides)
        elif mats and not marked and all(sides.values()) and len(set(sides.values()))==1 and 'bl' in B['role']:
            own=next(iter(sides.values())); oth='B' if own=='F' else 'F'; cnt=Counter()
            for d,r in B['dates'].items():
                for b in _bl_set(_gcell(B['rv'],r,B['role']['bl'])):
                    for k,c,q in ix.get(b,[]):
                        if _glass_side(c,AD)==oth: cnt[A(c)]+=q
            if cnt:                                # its BL# lines carry the partner glass: this sheet counts front + back
                partner=cnt.most_common(1)[0][0]; s2=dict(sides); s2[partner]=oth
                split(o,B,mats,s2,extra=': its BL# lines')
            else: res.append((o,0,B))
        else: res.append((o,0,B))
    res.sort(key=lambda t:(t[0],t[1]))
    def arch(old):
        """Archive records of a block split in this run -> one record per glass (BL# lines, else 1:1)."""
        out=[]
        for r in old:
            sp=info['src'].get(str(r[0]))
            if not sp: out.append(r); continue
            s_=_glass_shares(r[10],sp['sides'],ix,tail,A) or {'F':0.5,'B':0.5}
            q_d,q_s=_num(r[2]),_num(r[3])
            for side in ('F','B'):
                f=s_.get(side,0.5)
                if (q_d or q_s) and f<=1e-9: continue
                n=list(r); n[0]=sp[side]
                if q_d: n[2]=round(q_d*f,6)
                if q_s: n[3]=round(q_s*f,6)
                out.append(n)
        return out
    info['arch']=arch
    return [B for _,_,B in res],info
def _ref_fix(text, renames, gone):
    """Formulas / defined names: references to a renamed sheet follow the new name; references to a removed sheet become
       #REF! (what Excel does when a sheet is deleted)."""
    for o,n in renames.items():
        text=text.replace(f"'{o}'!",f"'{n}'!").replace(f"&apos;{o}&apos;!",f"&apos;{n}&apos;!")
    cell=r"(?:\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)"
    for g in gone:
        q=re.escape(g); alt=[f"'{q}'",f"&apos;{q}&apos;"]
        if re.fullmatch(r'[A-Za-z_][A-Za-z0-9_.]*',g): alt.append(r"(?<![A-Za-z0-9_.'\s;&])"+q)
        text=re.sub('(?:'+'|'.join(alt)+')!'+cell,'#REF!',text)
    return text

def _out_sheet_name(B):
    """Name of a planning block's sheet in the aligned WSA file."""
    if B.get('oname'): return B['oname'][:31]
    if B['block']==0: return B['sheet']
    o=WSA_SPLIT_NAMES.get(B['sheet']) if B['block']==1 else None
    return (o or f"{B['sheet'][:27]} {B['block']+1}")[:31]
VP_WSA={}
WSA_PUT={}   # PPC In_Transit line -> the 2_WSA sheet it is put on (material on 2+ sheets), for 3_Inbound 'Shown on'
def _it_key(x): return '|'.join(str(x.get(k_) or '') for k_ in ('supplier','invoice','po','description','qty','mat','arrive'))
def _wsa_shared(blocks, AD, label_of, since=None):
    """A material on 2+ planning sheets (back glass 333: 'Glass G12R Topcon SB Back' + 'Glass G12R Topcon Subanci Back').
       User rule, Nov 2026: 'you have the demand of each customer - follow the MRP daily settings and definitions to calculate the
       WSA daily, so you know which supplier goes with which customer':
       - customers: each (customer, line) of the material goes to ONE sheet - the sheet with numbers in its customer column on the
         rows from the 1st of the month (`since`; the planner's sheets keep old customers on 2025 rows), else the sheet whose
         customers have the same first allowed vendor (Settings ALLOWED VENDORS), else the first sheet; demand not split by
         customer stays on the first sheet;
       - stock by supplier, as the 1_MRP supplier rows (MB52 batches / count by supplier): a supplier's stock goes to the sheet
         whose customers have it as FIRST allowed vendor (2+ sheets: by their demand); a supplier no customer is tied to and
         'Unassigned' stock go to the sheets with 'any vendor' customers (by demand), else the first sheet;
       - PPC In Transit arrivals: the sheet where you typed the PO + BL# when its customers may use that supplier (tied to it, or
         any vendor), else by supplier like the stock.
       Returns {material: dict(sheets, first, of={key: block}, stock={block: qty}, by_v={block: {vendor: qty}},
       cust={block: {vendor or '': [customers]}}, arr={block: [qty per day]}, sup={block: {day: {supplier names}}})}."""
    where={}
    for j,B in enumerate(blocks):
        for m in B['codes']:
            if m in AD['blocks'] and j not in where.setdefault(m,[]): where[m].append(j)
    shared={m:js for m,js in where.items() if len(js)>1}
    if not shared: return {}
    rules=_vendor_rules(AD); nd=len(AD['dates']); dix={d:i for i,d in enumerate(AD['dates'])}; PPC=AD.get('ppc') or {}
    def labs_of(B):
        out={}
        for d,r in B['dates'].items():
            for c,lab_ in B['cust']:
                if _num(_gcell(B['rv'],r,c)): out.setdefault(since is None or d>=since,set()).add(_norm(lab_))
        return out.get(True) or out.get(False) or set()          # the current customers; a sheet with none from `since`: all rows
    labs={j:labs_of(blocks[j]) for js in shared.values() for j in js}
    res={}
    for m,js in shared.items():
        a=AD['blocks'][m]; first=js[0]
        vend=lambda key: (rules.get((key[0],m)) or [None])[0]
        dem={key:sum(v) for key,v in a['cl'].items()}
        of={}
        for key in a['cl']:
            mo=AD['mods'].get(key); dn=a['disp'].get(key,key)
            mis_=mo['mis'] if mo else dn[0]; lab=label_of(mis_,mo['line'] if mo else dn[1]) or mis_
            hit=[j for j in js if _norm(lab) in labs[j]]
            if len(hit)==1: of[key]=hit[0]
        for key in a['cl']:
            if key in of: continue
            v=vend(key); hit=sorted({of[k] for k in of if v and vend(k)==v})
            of[key]=hit[0] if len(hit)==1 else first
        claim={}; anyw={}; cust={j:{} for j in js}
        for key,j in of.items():
            v=vend(key); w_=dem.get(key,0.0)+1e-9
            if v: claim.setdefault(v,{})[j]=claim.get(v,{}).get(j,0.0)+w_
            else: anyw[j]=anyw.get(j,0.0)+w_
            nm_=(AD['mods'].get(key) or {}).get('mis') or a['disp'].get(key,key)[0]
            lst=cust[j].setdefault(v or '',[])
            if nm_ and nm_ not in lst: lst.append(nm_)
        def tied(name):
            out={}
            for v,wd in claim.items():
                if _vend_hit(v,name):
                    for j,w_ in wd.items(): out[j]=out.get(j,0.0)+w_
            return out
        st={j:0.0 for j in js}; by_v={j:{} for j in js}
        def put(q,name,wts):
            s_=sum(wts.values())
            for j,w_ in wts.items(): st[j]+=q*w_/s_; by_v[j][name]=by_v[j].get(name,0.0)+q*w_/s_
        named=[(n,q) for n,q in (a.get('sup') or []) if n and n.upper()!='UNASSIGNED' and abs(q)>1e-9]
        tn=sum(q for _,q in named); stock=a['stock']
        if tn>stock+0.5 and tn>0: named=[(n,q*stock/tn) for n,q in named]; tn=stock     # count: the MRP stock is the total
        for n,q in named: put(q,n,tied(n) or anyw or {first:1.0})
        if abs(stock-tn)>1e-6: put(stock-tn,'other / unassigned',anyw or {first:1.0})
        arr={j:[0.0]*nd for j in js}; sup={j:{} for j in js}; arr_v={j:{} for j in js}
        for x in PPC.get('rows') or []:
            if x.get('mat')!=m: continue
            i=dix.get(x.get('arrive'))
            if i is None: continue
            sn=str(x.get('supplier') or ''); t_=tied(sn); ws_=set(x.get('wsa_sheets') or [])
            tr=[j for j in js if blocks[j]['label'] in ws_ or blocks[j].get('src_label') in ws_]
            ok=[j for j in tr if j in t_ or j in anyw]
            j=ok[0] if ok else (max(t_,key=t_.get) if t_ else (max(anyw,key=anyw.get) if anyw else (tr[0] if tr else first)))
            arr[j][i]+=x['qty_mrp']; sup[j].setdefault(i,set()).add(sn or '?'); WSA_PUT[_it_key(x)]=_out_sheet_name(blocks[j])   # 3_Inbound 'Shown on' = this sheet
            arr_v[j].setdefault(sn,[0.0]*nd)[i]+=x['qty_mrp']
        res[m]=dict(sheets=js,first=first,of=of,stock=st,by_v=by_v,cust=cust,arr=arr,sup=sup,arr_v=arr_v)
    return res
def _shared_txt(S_, jb, blocks):
    """Row 2 note of a sheet that shares its material: whose stock this is (Settings ALLOWED VENDORS) and what the other sheets hold."""
    fmt=lambda d: ', '.join(f'{n} {q:,.0f}' for n,q in sorted(d.items(),key=lambda t:-t[1]) if abs(q)>0.5) or '0'
    who='; '.join(f"{', '.join(v)} -> {k or 'any vendor'}" for k,v in sorted(S_['cust'][jb].items(),key=lambda t:(t[0]=='',t[0])))
    oth='; '.join(f"'{_out_sheet_name(blocks[j])}' {fmt(S_['by_v'][j])}" for j in S_['sheets'] if j!=jb)
    return f"stock by supplier (Settings ALLOWED VENDORS, as 1_MRP): here {fmt(S_['by_v'][jb])} for {who or 'no customer'}; other sheet: {oth}"

def align_wsa(src, AD, today=None, name_from=None):
    """Write the rebuilt WSA file as '2_WSA_<date>.xlsx' next to your WSA file (yours is only read). Returns (path, report rows)."""
    ALIGN_STAT['ppc_sheets']=[0,0]
    import zipfile, posixpath
    from collections import defaultdict
    from lxml import etree
    from openpyxl.formula.translate import Translator
    M_='http://schemas.openxmlformats.org/spreadsheetml/2006/main'; M='{%s}'%M_
    RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships'; PNS='http://schemas.openxmlformats.org/package/2006/relationships'
    CTN='http://schemas.openxmlformats.org/package/2006/content-types'
    from openpyxl.utils import column_index_from_string as _CI
    def CX_order(s__):
        m_=re.match(r'<c r="([A-Z]+)',s__); return _CI(m_.group(1)) if m_ else 0
    _ug=lambda u: next((g for g,ws in (('pc',('PC','PCS','NOS','SET','EA')),('m2',('M2','SQM','SQ')),('roll',('ROL','ROLL'))) if any(str(u).upper().startswith(w) for w in ws)),str(u).upper()[:2])
    d0=pd.Timestamp(today or base_d0()).normalize(); keep_from=d0.replace(day=1)
    dix={d:i for i,d in enumerate(AD['dates'])}; nd=len(AD['dates'])
    serial=lambda d: (pd.Timestamp(d).normalize()-pd.Timestamp('1899-12-30')).days
    nf_=name_from or src; stem=_ALIGN_SFX.sub('',os.path.splitext(os.path.basename(nf_))[0])
    stem=outfile_name('wsa')               # user, Nov 2026 (answer '1'): YOUR WSA FILE IS NEVER CHANGED -
    out=os.path.join(out_dir(),f'{stem}.xlsx')                                # the WSA daily is a new file each day (was: saved over your file, option 2):
    wv=load_workbook(src,data_only=True,read_only=True); wf=load_workbook(src,read_only=True)
    blocks,GS=_glass_split(_wsa_read(wv,wf),AD)
    HIDDEN_=wsa_hidden_sheets(src)                     # user 4-Dec-2026 'hidden sheets from input WSA are not needed': left out of 2_WSA
    blocks=[B for B in blocks if B['sheet'] not in HIDDEN_]
    look,lookcu=_wsa_lookup(src)
    lab_cache={}
    def label_of(mis,line):
        k=(_norm(mis),line)
        if k in lab_cache: return lab_cache[k]
        lab=next((look[(p,_norm(mis))] for p in _plant_keys(line) if (p,_norm(mis)) in look),None)
        if lab is None and _norm(mis) in lookcu: lab=lookcu[_norm(mis)].most_common(1)[0][0]
        lab_cache[k]=lab; return lab
    T=ALIGN_SHEET; q=lambda s_: str(s_).replace('"','""')
    z=zipfile.ZipFile(src); names_=set(z.namelist())
    wbx=etree.fromstring(z.read('xl/workbook.xml')); rels=etree.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    tg={r.get('Id'):r.get('Target') for r in rels}
    shs=wbx.find(M+'sheets'); sheet_el={s.get('name'):s for s in shs}
    part={s.get('name'):('xl/'+tg[s.get('{%s}id'%RNS)].lstrip('/').replace('xl/','',1)) for s in shs}
    for o_,n_ in GS['renames'].items():          # front + back glass sheet: the front glass keeps the sheet, under its new name
        if o_ in sheet_el and n_ not in sheet_el: sheet_el[o_].set('name',n_); sheet_el[n_]=sheet_el[o_]; part[n_]=part[o_]
    STY=_Styles(z.read('xl/styles.xml')); yellow=STY.yellow_xfs()
    report=[]; skipped=[]; unmatched=Counter(); misonly=Counter(); other=Counter(); unit_notes=[]; dropped=set(); arch_new=[]
    # ---------- 1) the plan table rows of every block (module plan x BOM) and the customer columns ----------
    work=[]; tab=[]; lab_tot=Counter(); hist_lab={}
    SHR=_wsa_shared(blocks,AD,label_of,keep_from)   # a material on 2+ sheets: customers, stock and arrivals by Settings ALLOWED VENDORS
    VRULES=_vendor_rules(AD); VP_WSA.clear()
    for jb,B in enumerate(blocks):
        mats=[c for c in B['codes'] if c in AD['blocks']]
        mine=lambda m,key: m not in SHR or SHR[m]['of'].get(key,SHR[m]['first'])==jb
        if not mats: skipped.append(f"{B['label']} (codes {', '.join(B['codes']) or 'none'} not in the MRP - sheet left as it is)"); continue
        U_=str(AD['blocks'][mats[0]].get('uom') or '').upper()
        if B['uom'] and U_ and _ug(B['uom'])!=_ug(U_) and not ({_ug(B['uom']),_ug(U_)}=={'pc','roll'}):
            unit_notes.append(f"{B['label']}: unit '{B['uom']}' -> '{U_}'")
        bid=B['label']; dropped.update(f"{B['sheet']}: {h}" for h in B['dropped'])
        stock=sum((SHR[m]['stock'][jb] if m in SHR else AD['blocks'][m]['stock']) for m in mats)   # JW at the OEM included (user 1-Dec-2026)
        def want_m(m,i):                                      # MRP plan of the material; shared: its customers on this sheet (+ the unsplit rest on the first sheet)
            a_=AD['blocks'][m]; tot_=a_['plan'][i]
            if m not in SHR: return tot_
            ks_=list(a_['cl'])
            return (sum(a_['cl'][k_][i] for k_ in ks_ if mine(m,k_))
                    +((tot_-sum(a_['cl'][k_][i] for k_ in ks_)) if SHR[m]['first']==jb else 0.0))
        want=[sum(want_m(m,i) for m in mats) for i in range(nd)]
        keys=sorted(set().union(*[{k_ for k_ in AD['blocks'][m]['cl'] if mine(m,k_)} for m in mats]))
        brow=[]; got=[0.0]*nd
        for key in keys:
            per={m:AD['blocks'][m]['cl'].get(key) for m in mats if mine(m,key) and any(AD['blocks'][m]['cl'].get(key) or [])}
            use=[sum(v[i] for v in per.values()) for i in range(nd)]
            if not any(u>1e-12 for u in use): continue
            inbal='Yes'                                       # every line counts (OEM included, user 1-Dec-2026)
            mo=AD['mods'].get(key)
            dn=next((AD['blocks'][m]['disp'][key] for m in per if key in AD['blocks'][m]['disp']),key)
            mis_d=mo['mis'] if mo else dn[0]; line_d=mo['line'] if mo else dn[1]
            lab=label_of(mis_d,line_d)
            if lab is None: unmatched[f"{mis_d} / {line_d}"]+=1; lab=mis_d          # not on the Lookup sheet: its own column
            if mo is None and inbal=='Yes': misonly[f"{bid}: {mis_d} ({line_d or 'no line'})"]+=1
            srcs=sorted({('PPC BOM' if f'your BOM ({dn[0]})' in AD['blocks'][m]['basis'] else 'MIS BOM') for m in per})
            for i in range(nd):
                u=use[i]; d=AD['dates'][i]
                if u<=1e-12 or d<d0: continue
                m_=mo['v'][i] if mo else 0.0; ok=m_>1e-12
                brow.append(dict(date=d,serial=serial(d),line=line_d,cust=', '.join(mo['cust']) if mo else '',mis=mis_d,block=bid,col=lab,inbal=inbal,
                                 mods=m_ if ok else None,qty=(u/m_) if ok else None,req=u,mw=((mo.get('mw') or [0.0]*nd)[i] if ok else None),
                                 unit=U_ or B['uom'],codes='+'.join(m for m in per if per[m][i]>1e-12),src=(' + '.join(srcs) if ok else 'MIS plan (no modules)')))
                if inbal=='Yes': got[i]+=u
        for i in range(nd):                                   # anything the customer split does not explain (keeps Demand = MRP plan)
            if abs(want[i]-got[i])>1e-6 and AD['dates'][i]>=d0:
                d=AD['dates'][i]; other[bid]+=1
                brow.append(dict(date=d,serial=serial(d),line='',cust='',mis='',block=bid,col='(not split by customer)',inbal='Yes',mods=None,qty=None,
                                 req=want[i]-got[i],mw=None,unit=U_ or B['uom'],codes='+'.join(mats),src='MRP plan'))
        for x in brow:
            lab_tot[x['col']]+=x['mods'] or 0.0
        for d,r in B['dates'].items():                        # customers with numbers on the rows kept before today
            if keep_from<=d<d0:
                for c,lab_ in B['cust']:
                    if _num(cv(B['rv'],r,c)): hist_lab.setdefault(_norm(lab_),lab_)
        ufix=bool(B['uom'] and U_ and _ug(B['uom'])!=_ug(U_) and not ({_ug(B['uom']),_ug(U_)}=={'pc','roll'}))   # your label is another unit: the numbers are in the MRP (SAP) unit
        kd_,km_=_kind_of(B['mname'] or ''),_kind_of(' '.join(str(AD['blocks'][m].get('common') or '') for m in mats))
        mfix=(AD['blocks'][mats[0]].get('desc') or AD['blocks'][mats[0]].get('common') or mats[0]) if (kd_ and km_ and kd_!=km_) else None   # e.g. 'Frame 72 cells' on the EVA sheet
        if not mfix and len(mats)==1 and mats[0] in CODE_SWAP: mfix=AD['blocks'][mats[0]].get('desc') or None   # tape planned under your BOM code: its description (roll length)
        if mfix: unit_notes.append(f"{B['label']}: material '{str(B['mname']).strip()}' -> '{mfix}'")
        vp=None                                               # Settings ALLOWED VENDORS on this sheet (one material per sheet)
        if len(mats)==1 and any(k_[1]==mats[0] for k_ in VRULES):
            m=mats[0]; a_=AD['blocks'][m]; dem_={}; nvend={}
            for k_ in a_['cl']:
                if not mine(m,k_): continue
                mo=AD['mods'].get(k_); nm_=(mo['mis'] if mo else a_['disp'].get(k_,k_)[0]) or k_[0]
                v_=dem_.setdefault(nm_,[0.0]*nd)
                for i in range(nd): v_[i]+=a_['cl'][k_][i]
                nvend[nm_]=list(VRULES.get((k_[0],m)) or VRULES.get((_norm(nm_),m)) or []) or None
            rest_=[want[i]-sum(v_[i] for v_ in dem_.values()) for i in range(nd)]
            if any(abs(x)>1e-6 for x in rest_): dem_[None]=rest_
            if m in SHR: st_={n_:q_ for n_,q_ in SHR[m]['by_v'][jb].items()}; av_={n_:list(v_) for n_,v_ in SHR[m]['arr_v'][jb].items()}
            else:
                named=[(n_,q_) for n_,q_ in (a_.get('sup') or []) if n_ and n_.upper()!='UNASSIGNED' and abs(q_)>1e-9]
                tn=sum(q_ for _,q_ in named)
                if tn>stock+0.5 and tn>0: named=[(n_,q_*stock/tn) for n_,q_ in named]; tn=stock
                st_={}
                for n_,q_ in named: st_[n_]=st_.get(n_,0.0)+q_
                if abs(stock-tn)>1e-6: st_['']=st_.get('',0.0)+stock-tn
                av_={}
                for x in (AD.get('ppc') or {}).get('rows') or []:
                    i=dix.get(x.get('arrive'))
                    if x.get('mat')!=m or i is None: continue
                    av_.setdefault(str(x.get('supplier') or ''),[0.0]*nd)[i]+=x['qty_mrp']
                pa_=((AD.get('ppc') or {}).get('arr') or {}).get(m) or [0.0]*nd
                r_=[pa_[i]-sum(v_[i] for v_ in av_.values()) for i in range(nd)]
                if any(abs(x)>1e-6 for x in r_): av_.setdefault('',[0.0]*nd); av_['']=[av_[''][i]+r_[i] for i in range(nd)]
            vp=vendor_pools(dem_,st_,av_,nd,lambda c: nvend.get(c))
            if vp: VP_WSA[bid]=vp
        work.append(dict(B=B,mats=mats,bid=bid,stock=stock,brow=brow,U=U_ or str(B['uom']).upper(),jb=jb,ufix=ufix,mfix=mfix,vp=vp,
                         shr=' | '.join(f"{m} {_shared_txt(SHR[m],jb,blocks)}" for m in mats if m in SHR)))
    seen=set(); slots=[]
    for lab in (sorted([l for l in lab_tot if l!='(not split by customer)'],key=lambda l:(-lab_tot[l],l))+list(hist_lab.values())):
        if _norm(lab) not in seen: seen.add(_norm(lab)); slots.append(lab)
    while len(slots)<WSA_SLOTS: slots.append('')
    canon={_norm(s_):s_ for s_ in slots if s_}
    for w in work:
        for x in w['brow']: x['col']=canon.get(_norm(x['col']),x['col'])
        tab+=w['brow']
    cols=WSA_FIX1+[(f'c{i}',lab,11) for i,lab in enumerate(slots)]+WSA_FIX2
    CX={k:j+1 for j,(k,_,_) in enumerate(cols)}; LC=L(len(cols)); XL=lambda k: L(CX[k])
    end_d=max([AD['dates'][-1]]+[max(w['B']['dates']) for w in work if w['B']['dates']])
    days=[keep_from+pd.Timedelta(days=k) for k in range((end_d-keep_from).days+1)]
    R0=WSA_HDR+1; rowof=lambda d: R0+(d-keep_from).days; t=rowof(d0); last=rowof(end_d)
    # ---------- 2) styles ----------
    fb=STY.font(bold=True); f14=STY.font(bold=True,size=14); fw=STY.font(bold=True,rgb='FF1F3864'); bd=STY.border()
    yel=STY.fill('FFFFFF00')
    HDRF={'g':STY.fill('FFD8E4BC'),'b':STY.fill('FFB7DEE8'),'s':STY.fill('FFD9D9D9'),'d':STY.fill('FFEBF1DE'),'p':STY.fill('FFFCE4D6')}
    SX=dict(title=STY.xf(font=f14),label=STY.xf(font=fb),info=STY.xf(),note=STY.xf(font=fw),
            date=STY.xf(nf=STY.numfmt('dd-mmm-yy'),border=bd,h='center'),text=STY.xf(border=bd),day=STY.xf(border=bd,h='center'),
            mod=STY.xf(nf=3,border=bd),days=STY.xf(nf=STY.numfmt('0.0'),border=bd,h='right'),mw=STY.xf(nf=STY.numfmt('0.000'),border=bd),
            tmod=STY.xf(nf=3,font=fb),tmw=STY.xf(nf=STY.numfmt('0.000'),font=fb),
            t_date=STY.xf(nf=STY.numfmt('dd-mmm-yy')),t_mod=STY.xf(nf=3),t_qty=STY.xf(nf=STY.numfmt('#,##0.0#####')),
            t_req=STY.xf(nf=STY.numfmt('#,##0.###')),t_mw=STY.xf(nf=STY.numfmt('0.000')),t_head=STY.xf(font=fb,wrap=True,v='center'))
    for k_,fl in HDRF.items(): SX['h'+k_]=STY.xf(font=fb,fill=fl,border=bd,h='center',v='center',wrap=True)
    def qfmt(u): return '#,##0' if _ug(u) in ('pc','roll') or str(u).upper().startswith(('SET','NOS','PCS')) else '#,##0.0'
    for code_ in ('#,##0','#,##0.0'):
        nfid=3 if code_=='#,##0' else STY.numfmt(code_)
        SX['q'+code_]=STY.xf(nf=nfid,border=bd); SX['bal'+code_]=STY.xf(nf=nfid,border=bd)
        SX['typed'+code_]=STY.xf(nf=nfid,font=fb,fill=yel,border=bd); SX['tot'+code_]=STY.xf(nf=nfid,font=fb)
    DX_NEG=STY.dxf('FF9C0006','FFFFC7CE'); DX_TODAY=STY.dxf('FF000000','FFFFF2CC',bold=True)
    hgroup=lambda k: 'b' if k.startswith('c') and k[1:].isdigit() else ('g' if k in ('date','day','bal','plan','dem') else ('s' if k in ('actmod','act','mw','actmw','pdays','pport') else ('p' if k in ('ppcit','ppcsup','ppcpp') else 'd')))
    PPC=AD.get('ppc') or {}; PARR=PPC.get('arr') or {}
    # ---------- 3) one standard sheet per block ----------
    def keyrow(B,d): return B['dates'].get(d)
    # your typed Delivered / Scheduled are in YOUR BOM code's unit (user, 13-Nov-2026: "check my BOM first ... the WSA plan uses that code")
    def ival(B,role,r): return cv(B['rv'],r,B['role'][role]) if (r and role in B['role']) else None
    def ifx(B,role,r): return cv(B['rf'],r,B['role'][role]) if (r and role in B['role']) else None
    def bal_styles(B):
        """style index of the planner's Balance cells on the rows kept before today (to keep their yellow 'typed' look)"""
        want_={f"{L(B['role']['bal'])}{r}" for d,r in B['dates'].items() if keep_from<=d<d0}
        if not want_: return {}
        res={}
        for _,c in etree.iterparse(z.open(part[B['sheet']]),tag=M+'c'):
            if c.get('r') in want_: res[c.get('r')]=c.get('s')
            c.clear()
        return res
    old_arch=[]
    if ARCHIVE_SHEET in wv.sheetnames:
        for r in wv[ARCHIVE_SHEET].iter_rows(min_row=2,values_only=True):
            r=list(r)+[None]*len(ARCH_COLS)
            if r[0] and isinstance(r[1],(dt.datetime,dt.date)): old_arch.append(r[:len(ARCH_COLS)])
    old_arch=GS['arch'](old_arch)                 # records of a block split into front / back glass: one per glass
    akey=lambda r: (str(r[0]),pd.Timestamp(r[1]).normalize(),_num(r[3]),str(r[4] or ''),str(r[10] or ''))
    arch_have={akey(r) for r in old_arch}; arch_old_by={}
    for r in old_arch: arch_old_by.setdefault(str(r[0]),[]).append(r)
    plan_sheets=[]          # (output sheet name, xml, last row)
    out_name={}
    for w in work:
        B=w['B']; bid=w['bid']; brow=w['brow']; qf=qfmt(w['U']); SQ=SX['q'+qf]; STYP=SX['typed'+qf]; SBAL=SX['bal'+qf]; STOT=SX['tot'+qf]
        oname=_out_sheet_name(B)
        out_name[(B['sheet'],B['block'])]=oname
        S_lab=defaultdict(float); S_mod=defaultdict(float); S_req=defaultdict(float); S_mw=defaultdict(float)
        for x in brow:
            s_=x['serial']
            if x['mods'] is not None: S_lab[(s_,str(x['col']).lower())]+=x['mods']
            if x['inbal']=='Yes':
                if x['mods'] is not None: S_mod[s_]+=x['mods']; S_mw[s_]+=x['mw'] or 0.0
                S_req[s_]+=(x['mods']*x['qty'] if x['mods'] is not None and x['qty'] is not None else x['req'])
        colmap={B['role'][k]:XL(k) for k in B['role'] if k in CX}
        for j,(c,lab_) in enumerate(B['cust']):
            k_=next((f'c{i}' for i,s_ in enumerate(slots) if s_ and _norm(s_)==_norm(lab_)),None)
            if k_: colmap[c]=XL(k_)
        bst=bal_styles(B)
        for d,ri in sorted(B['dates'].items()):                   # deleted rows (before the 1st of the month) with a delivery record -> Archive
            if d>=keep_from: continue
            vals={k_:ival(B,k_,ri) for k_ in ('dlv','sch','po','ship','rem','book','ready','etd','bl','vessel','inv','ref')}
            dl_=_num(vals['dlv']) or 0; sch_=_num(vals['sch']) or 0
            if not (dl_>0 or sch_>0 or vals['po'] or vals['bl'] or vals['vessel']): continue
            rem_=str(vals['rem'] or '')
            state='Cancelled' if 'canc' in rem_.lower() else ('Delivered' if dl_>0 else ('Not delivered' if sch_>0 else ''))
            arch_new.append([bid,d.to_pydatetime()]+[vals[k_] for k_ in ('dlv','sch','po','ship','rem','book','ready','etd','bl','vessel','inv','ref')]+[state])
        carried=sum((_num(r_[3]) or 0) for r_ in (arch_old_by.get(bid,[])+[a_ for a_ in arch_new if a_[0]==bid and akey(a_) not in arch_have]) if r_[14]=='Not delivered')
        # old numbers for the console report (today and the next 7 days of the sheet as it was)
        r_t=keyrow(B,d0); old_bal=_num(ival(B,'bal',r_t)); old_d7=sum(_num(ival(B,'dem',keyrow(B,d0+pd.Timedelta(days=k)))) or 0 for k in range(7))
        old_neg=next((d for d in sorted(B['dates']) if d>=d0 and (_num(ival(B,'bal',B['dates'][d])) or 0)<0),None)
        rowsx=[]
        # rows 1-6: material info
        title=' + '.join(dict.fromkeys(str(AD['blocks'][m].get('common') or m) for m in w['mats']))
        r1=_xcell('A1',f'{bid}  -  {title}'+(f"  {B['note']}" if B.get('note') else ''),SX['title'])
        SCH=XL('sch'); ARC=f'SUMIFS({ARCHIVE_SHEET}!$D:$D,{ARCHIVE_SHEET}!$A:$A,"{q(bid)}",{ARCHIVE_SHEET}!$O:$O,"Not delivered")'
        r2=(_xcell('A2',f'Stock on {d0:%d-%b-%y}',SX['label'])+_xcell('C2',round(w['stock'],3),STOT,f'C{t}')+
            _xcell('E2','MB52 + PPC count + JW at OEM'+(f" - {w['shr']}" if w['shr'] else ''),SX['note'])+
            _xcell(f"{XL('actmod')}2",f'Open deliveries dated before {keep_from:%d-%b-%y} (Archive, State = Not delivered):',SX['note'])+
            _xcell(f'{SCH}2',carried,STOT,ARC))
        r2=''.join(sorted(re.findall(r'<c [^>]*?(?:/>|>.*?</c>)',r2),key=CX_order))
        r3=(_xcell('A3','Supplier & Material',SX['label'])+_xcell('C3',w['mfix'] or B['mname'] or title,SX['info'])+
            _xcell(f"{XL('ppcit')}3",(f"PPC In Transit = {PPC['src']} sheet {PPC.get('sheet') or 'In_Transit'}: Final Pending Qty. on Final AtA (late = today); material traced by your WSA PO + BL#, description, supplier, RM Code (Inbound sheet 'PPC In Transit')" if PARR else 'PPC In Transit: EMPTY - '+'; '.join(PPC.get('why') or ['no PPC file / In_Transit sheet'])),SX['note']))
        vpn_=w.get('vp')
        r3+=_xcell(f"{XL('vlock')}3",('Settings ALLOWED VENDORS: '+vp_rules_txt(vpn_)+'. Customers without a vendor rule may use the other vendors\' surplus; a customer may use every vendor listed for it, top row first (+ stock of unknown vendor). '
                                       f"Column V (Plant + Port Days, PPC In Transit) subtracts column {XL('vlock')} = DEAD supply only (stock + arrivals no customer with demand may use; 0 = nothing). A vendor group that is short is NOT taken out of the other groups - see the vendor note column."
                                       if w.get('vp') else 'Settings ALLOWED VENDORS: no vendor rule for the customers of this sheet (any vendor).'),SX['note'])
        u4_=w['U'] if w['ufix'] else (B['uom'] or w['U'])          # user, Nov 2026: keep M2 (SAP) - a wrong label ('Pcs' on EVA / EPE 420) shows the MRP unit
        r4=_xcell('A4','Unit of Measurement',SX['label'])+_xcell('C4',u4_,SX['info'])+(_xcell('E4',f"MRP unit: {w['U']}",SX['info']) if w['U'] and _ug(u4_)!=_ug(w['U']) else (_xcell('E4',B['unote'],SX['info']) if B.get('unote') else ''))
        m0_=w['mats'][0] if w['mats'] else None; lt0_=max([tgt_days(LT_BY_CODE.get(str(m).upper())) for m in w['mats'] if LT_BY_CODE.get(str(m).upper())] or [LEAD_TIME_RM])   # = 1_MRP lead time
        u0_=usage_day([S_req.get(serial(d0+pd.Timedelta(days=k)),0.0) for k in range(lt0_)],lt0_)      # Usage/Day of THIS sheet (same rule as 1_MRP)
        if m0_ and u0_:                                   # safety stock + reorder point today = `ss_rop` (user 28-Nov-2026, same function as 1_MRP)
            q0_=ss_rop(m0_,u0_,lt0_); SC1_=L(_CI(SCH)+1)
            r4+=(_xcell(f"{XL('actmod')}4",f"Safety stock / Reorder point today (1_MRP 'MRP Daily', class {q0_['cls']}, service level {q0_['sl']:.0f} %, lead time {lt0_} d):",SX['note'])
                 +_xcell(f'{SCH}4',round(q0_['ss'],3),STOT)+_xcell(f'{SC1_}4',round(q0_['rop'],3),STOT))
            r4=''.join(sorted(re.findall(r'<c [^>]*?(?:/>|>.*?</c>)',r4),key=CX_order))
        r5=_xcell('A5','Material code(s)',SX['label'])+''.join(_xcell(f'{L(3+i)}5',c_,SX['info']) for i,c_ in enumerate(B['codes']))
        rowsx+= [f'<row r="1" ht="21" customHeight="1">{r1}</row>',f'<row r="2">{r2}</row>',f'<row r="3">{r3}</row>',f'<row r="4">{r4}</row>',f'<row r="5">{r5}</row>']
        # rows 8..: one per day
        drows=[]; bal=None; prevr=None; cum=0.0; cum_p=0.0; tot=defaultdict(float); new_vals={}
        PA_=lambda m: (SHR[m]['arr'][w['jb']] if m in SHR else PARR.get(m)) or [0.0]*nd      # shared material: the arrivals of this sheet
        parr=[sum(PA_(m)[i] for m in w['mats']) for i in range(nd)]
        ALIGN_STAT['ppc_sheets'][1]+=1; ALIGN_STAT['ppc_sheets'][0]+=int(any(parr))
        PSUP=PPC.get('sup') or {}       # supplier names of the PPC In_Transit lines arriving that day
        PS_=lambda m: (SHR[m]['sup'][w['jb']] if m in SHR else PSUP.get(m)) or {}
        psup=[' / '.join(sorted(set().union(*[PS_(m).get(i,set()) for m in w['mats']]))) for i in range(nd)]
        # SHOW IT, DON'T COUNT IT (user 28-Nov-2026, option A): arrivals of a vendor no customer with demand may use stay in column T / U
        # (physical fact); column AK holds them (= `vendor_pools` lock), so column V does not count them
        for d in days:
            r=rowof(d); ri=keyrow(B,d); cells=[]; s_=serial(d)
            cells.append(_xcell(f'A{r}',d.to_pydatetime(),SX['date'])); cells.append(_xcell(f'B{r}',d.strftime('%a'),SX['day']))
            _s=_num(ival(B,'sch',ri)) or 0.0; _rm=str(ival(B,'rem',ri) or ''); _dl=ival(B,'dlv',ri)
            if 'canc' not in _rm.lower() and (_dl is None or _dl==''): cum+=_s     # = SUMPRODUCT(Scheduled, Remarks without 'canc', Delivered blank) from row 8
            if d<d0:                                                    # rows kept before today: the numbers as they were
                st_=bst.get(f"{L(B['role']['bal'])}{ri}") if ri else None
                cells.append(_xcell(f'C{r}',ival(B,'bal',ri),STYP if st_ in yellow else SBAL))
                for k_,sty_ in (('plan',SX['mod']),('dem',SQ)): cells.append(_xcell(f'{XL(k_)}{r}',ival(B,k_,ri),sty_))
                hv={}
                for c,lab_ in B['cust']:
                    k_=next((f'c{i}' for i,s2 in enumerate(slots) if s2 and _norm(s2)==_norm(lab_)),None)
                    v_=_num(cv(B['rv'],ri,c)) if (k_ and ri) else None
                    if v_ is not None: hv[k_]=(hv.get(k_) or 0)+v_          # blank stays blank
                for i,s2 in enumerate(slots): cells.append(_xcell(f"{XL(f'c{i}')}{r}",hv.get(f'c{i}'),SX['mod']))
                for k_,sty_ in (('actmod',SX['mod']),('act',SQ),('mw',SX['mw']),('actmw',SX['mw']),('pdays',SX['days']),('pport',SX['days']),('ppcit',SQ),('ppcsup',SX['text']),('ppcpp',SX['days']),('vlock',SQ),('vpool',SX['text'])):
                    cells.append(_xcell(f'{XL(k_)}{r}',ival(B,k_,ri),sty_))
            else:                                                       # today and later: live formulas on PPC_Plan_Req
                ID=q(bid); dref=f'$A{r}'
                if d==d0: bal=round(w['stock'],3); cells.append(_xcell(f'C{r}',bal,STYP))
                else:
                    bal=bal-new_vals[(prevr,'act')]+(_num(ival(B,'dlv',keyrow(B,d-pd.Timedelta(days=1)))) or 0.0)
                    cells.append(_xcell(f'C{r}',bal,SBAL,f"C{prevr}-{XL('act')}{prevr}+{XL('dlv')}{prevr}"))
                pv=S_mod.get(s_,0.0); dv=S_req.get(s_,0.0); mv=S_mw.get(s_,0.0)
                cells.append(_xcell(f"{XL('plan')}{r}",pv,SX['mod'],f'SUMIFS({T}!$H:$H,{T}!$E:$E,"{ID}",{T}!$G:$G,"Yes",{T}!$A:$A,{dref})'))
                cells.append(_xcell(f"{XL('dem')}{r}",dv,SQ,f'SUMIFS({T}!$J:$J,{T}!$E:$E,"{ID}",{T}!$G:$G,"Yes",{T}!$A:$A,{dref})'))
                for i,s2 in enumerate(slots):
                    a_=f"{XL(f'c{i}')}"
                    if s2: cells.append(_xcell(f'{a_}{r}',S_lab.get((s_,s2.lower()),0.0),SX['mod'],f'SUMIFS({T}!$H:$H,{T}!$E:$E,"{ID}",{T}!$F:$F,{a_}${WSA_HDR},{T}!$A:$A,{dref})'))
                    else: cells.append(_xcell(f'{a_}{r}',None,SX['mod']))
                    if s2: tot[f'c{i}']+=S_lab.get((s_,s2.lower()),0.0)
                cells.append(_xcell(f"{XL('actmod')}{r}",pv,SX['mod'],f"{XL('plan')}{r}"))
                cells.append(_xcell(f"{XL('act')}{r}",dv,SQ,f"{XL('dem')}{r}"))
                cells.append(_xcell(f"{XL('mw')}{r}",mv,SX['mw'],f'SUMIFS({T}!$K:$K,{T}!$E:$E,"{ID}",{T}!$G:$G,"Yes",{T}!$A:$A,{dref})'))
                cells.append(_xcell(f"{XL('actmw')}{r}",mv,SX['mw'],f"{XL('mw')}{r}"))
                cells.append(_xcell(f"{XL('pdays')}{r}",(bal/dv) if dv else 'na',SX['days'],f'IFERROR(C{r}/{XL("dem")}{r},"na")'))
                U1,X1,T1=XL('sch'),XL('rem'),XL('dlv')
                cells.append(_xcell(f"{XL('pport')}{r}",((bal+carried+cum)/dv) if dv else 'na',SX['days'],
                                    f'IFERROR((C{r}+${U1}$2+SUMPRODUCT({U1}${R0}:{U1}{r},--ISERROR(SEARCH("canc",{X1}${R0}:{X1}{r})),--({T1}${R0}:{T1}{r}="")))/{XL("dem")}{r},"na")'))
                ii=dix.get(d); av=parr[ii] if ii is not None else 0.0; cum_p+=av; P1=XL('ppcit')
                cells.append(_xcell(f'{P1}{r}',av if av else None,SQ))
                cells.append(_xcell(f"{XL('ppcsup')}{r}",(psup[ii] or None) if ii is not None else None,SX['text']))
                VP_=w.get('vp'); lk_=(VP_['lock'][ii] if (VP_ and ii is not None) else 0.0)
                if VP_:                                          # Settings ALLOWED VENDORS: column V leaves out what no short customer may use
                    VL=XL('vlock')
                    cells.append(_xcell(f"{XL('ppcpp')}{r}",((bal+cum_p-lk_)/dv) if dv else 'na',SX['days'],
                                        f'IFERROR((C{r}+SUM({P1}${t}:{P1}{r})-{VL}{r})/{XL("dem")}{r},"na")'))
                    cells.append(_xcell(f'{VL}{r}',round(lk_,3) if ii is not None else None,SQ))
                    if ii is not None:
                        cells.append(_xcell(f"{XL('vpool')}{r}",' | '.join(f"{lab_} {(p_[ii] if abs(p_[ii])>=0.5 else 0.0):,.0f}" for lab_,p_ in VP_['pools'].items()
                                                                        if VP_['who'].get(lab_) or VP_['sup'].get(lab_)),SX['text']))
                else:
                    cells.append(_xcell(f"{XL('ppcpp')}{r}",((bal+cum_p)/dv) if dv else 'na',SX['days'],
                                        f'IFERROR((C{r}+SUM({P1}${t}:{P1}{r}))/{XL("dem")}{r},"na")'))
                new_vals[(r,'act')]=dv; tot['plan']+=pv; tot['dem']+=dv; tot['mw']+=mv; tot['ppcit']+=av
            # delivery columns: as they are (the planner's constants and same-row formulas kept)
            for k_ in ('dlv','sch','po','ship','rem','book','ready','etd','bl','vessel','inv','ref','rem2'):
                v_=ival(B,k_,ri); f_=ifx(B,k_,ri); fx=None
                if isinstance(f_,str) and f_.startswith('='): fx=_carry_formula(f_,ri,colmap,r)
                sty_=SX['date'] if (isinstance(v_,(dt.datetime,dt.date)) or k_ in ('book','ready','etd')) else (SQ if k_ in ('dlv','sch') else SX['text'])
                cells.append(_xcell(f'{XL(k_)}{r}',v_,sty_,fx))
                if k_ in ('dlv','sch') and d>=d0: tot[k_]+=_num(v_) or 0.0
            sch_=_num(ival(B,'sch',ri)) or 0; rem_=str(ival(B,'rem',ri) or ''); dl_=_num(ival(B,'dlv',ri)) or 0; po_=ival(B,'po',ri); ve_=ival(B,'vessel',ri)
            st_v='' if not sch_>0 else ('Cancelled' if 'canc' in rem_.lower() else ('Delivered' if dl_>0 else ('PO Pending' if str(po_ or '').lower()=='new po' else ('Open PO' if ve_ in (None,'') else 'In transit'))))
            U1,X1,T1,V1,AC1=XL('sch'),XL('rem'),XL('dlv'),XL('po'),XL('vessel')
            cells.append(_xcell(f"{XL('status')}{r}",st_v,SX['text'],
                                f'IF({U1}{r}>0,IF(ISNUMBER(SEARCH("canc",{X1}{r})),"Cancelled",IF({T1}{r}>0,"Delivered",IF({V1}{r}="NEW PO","PO Pending",IF({AC1}{r}="","Open PO","In transit")))),"")'))
            cells=sorted((c_ for c_ in cells if c_),key=CX_order)
            drows.append(f'<row r="{r}">'+''.join(cells)+'</row>'); prevr=r
        # row 6 totals (today and later) and row 7 headers
        tc=[_xcell('A6','Total from today',SX['label'])]
        for k_ in ('plan','dem','mw','ppcit','dlv','sch')+tuple(f'c{i}' for i,s2 in enumerate(slots) if s2):
            sty_=SX['tmw'] if k_=='mw' else (SX['tmod'] if k_=='plan' or k_.startswith('c') else STOT)
            tc.append(_xcell(f'{XL(k_)}6',tot.get(k_,0.0),sty_,f'SUM({XL(k_)}{t}:{XL(k_)}{last})'))
        tc=sorted((c_ for c_ in tc if c_),key=CX_order)
        rowsx.append('<row r="6">'+''.join(tc)+'</row>')
        rowsx.append(f'<row r="{WSA_HDR}" ht="45" customHeight="1">'+''.join(_xcell(f'{L(j+1)}{WSA_HDR}',h_ if h_ else None,SX['h'+hgroup(k_)]) for j,(k_,h_,_) in enumerate(cols))+'</row>')
        rowsx+=drows
        # sheet view: same zoom / tab selection as before, frozen at the header and column C, opens at today's row
        old_sv={}
        try:
            for _,e in etree.iterparse(z.open(part[B['sheet']]),tag=M+'sheetView'):
                old_sv={k:e.get(k) for k in ('tabSelected','zoomScale','zoomScaleNormal')}; break
        except Exception as _e_: _swallow(8850,_e_); pass
        if B['block']>0: old_sv.pop('tabSelected',None)
        sva=' '.join(f'{k}="{v}"' for k,v in old_sv.items() if v)
        top=max(R0,t-3)
        TODAY_F=("TODAY()" if d0>=pd.Timestamp(dt.date.today()).normalize() else f"DATE({d0.year},{d0.month},{d0.day})")   # base-date run: the stock row is "today"
        widths=''.join(f'<col min="{j+1}" max="{j+1}" width="{wd}" customWidth="1"/>' for j,(_,_,wd) in enumerate(cols))
        xml=('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
             f'<worksheet xmlns="{M_}" xmlns:r="{RNS}"><dimension ref="A1:{LC}{last}"/>'
             f'<sheetViews><sheetView {sva} workbookViewId="0"><pane xSplit="3" ySplit="{WSA_HDR}" topLeftCell="D{top}" activePane="bottomRight" state="frozen"/>'
             f'<selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight" activeCell="D{t}" sqref="D{t}"/></sheetView></sheetViews>'
             f'<sheetFormatPr defaultRowHeight="15"/><cols>{widths}</cols><sheetData>'+''.join(rowsx)+'</sheetData>'
             f'<autoFilter ref="A{WSA_HDR}:{LC}{last}"/>'
             f'<conditionalFormatting sqref="C{R0}:C{last} {XL("pdays")}{R0}:{XL("pport")}{last} {XL("ppcpp")}{R0}:{XL("ppcpp")}{last}"><cfRule type="cellIs" dxfId="{DX_NEG}" priority="1" operator="lessThan"><formula>0</formula></cfRule></conditionalFormatting>'
             f'<conditionalFormatting sqref="A{R0}:B{last}"><cfRule type="expression" dxfId="{DX_TODAY}" priority="2"><formula>$A{R0}={TODAY_F}</formula></cfRule></conditionalFormatting>'
             '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/></worksheet>').encode('utf-8')
        plan_sheets.append((oname,xml,last,B))
        new_neg=None; b_=round(w['stock'],3)
        for d in days:
            if d<d0: continue
            if d>d0: b_=b_-S_req.get(serial(d-pd.Timedelta(days=1)),0.0)+(_num(ival(B,'dlv',keyrow(B,d-pd.Timedelta(days=1)))) or 0.0)
            if b_<0: new_neg=d; break
        report.append(dict(label=bid,sheet=oname,codes='+'.join(w['mats']),old_bal=old_bal,new_bal=w['stock'],old_d7=old_d7,
                           new_d7=sum(S_req.get(serial(d0+pd.Timedelta(days=k)),0.0) for k in range(7)),old_neg=old_neg,new_neg=new_neg))
    # ---------- 4) PPC_Plan_Req and Archive ----------
    tab.sort(key=lambda x:(x['serial'],str(x['block']),x['inbal']!='Yes',str(x['col']),str(x['line'])))
    def plan_xml(rows):
        hdr='<row r="1">'+''.join(_xcell(f'{L(j+1)}1',h_,SX['t_head']) for j,h_ in enumerate(ALIGN_COLS))+_xcell('P1',
            f"Built by update_inbound.py on {dt.date.today():%d-%b-%Y}"+(f" (base date {d0:%d-%b-%Y} = your MB52 date)" if d0<pd.Timestamp(dt.date.today()).normalize() else '')+": module plan (PPC WSA_Arizona_OEM Prod Plan, every line) x quantity per module (MIS BOM first, PPC BOM for parts MIS does not have). "
            "The planning sheets read this table with SUMIFS (customer columns, Planned modules, Demand, MW), so a change here updates them at once. "
            "Every line counts in Balance, OEM lines included (user 1-Dec-2026). Rebuilt from today on every run.",SX['info'])+'</row>'
        body=[]
        for i,x in enumerate(rows,2):
            c=[_xcell(f'A{i}',x['date'].to_pydatetime(),SX['t_date']),_xcell(f'B{i}',x['line']),_xcell(f'C{i}',x['cust']),_xcell(f'D{i}',x['mis']),
               _xcell(f'E{i}',x['block']),_xcell(f'F{i}',x['col']),_xcell(f'G{i}',x['inbal']),_xcell(f'H{i}',x['mods'],SX['t_mod']),_xcell(f'I{i}',x['qty'],SX['t_qty'])]
            if x['mods'] is not None and x['qty'] is not None: c.append(_xcell(f'J{i}',x['mods']*x['qty'],SX['t_req'],f'H{i}*I{i}'))
            else: c.append(_xcell(f'J{i}',x['req'],SX['t_req']))
            c+=[_xcell(f'K{i}',x['mw'],SX['t_mw']),_xcell(f'L{i}',x['unit']),_xcell(f'M{i}',x['codes']),_xcell(f'N{i}',x['src'])]
            body.append(f'<row r="{i}">'+''.join(c)+'</row>')
        n=len(rows)+1; widths=[11,16,26,24,26,26,10,10,13,13,9,7,30,16,3,90]
        return (n,('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                f'<worksheet xmlns="{M_}" xmlns:r="{RNS}"><dimension ref="A1:P{n}"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
                '<cols>'+''.join(f'<col min="{j}" max="{j}" width="{w_}" customWidth="1"/>' for j,w_ in enumerate(widths,1))+'</cols><sheetData>'
                +hdr+''.join(body)+f'</sheetData><autoFilter ref="A1:N{n}"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>').encode('utf-8'))
    arch_add=[r for r in arch_new if akey(r) not in arch_have]
    arch=sorted(old_arch+arch_add,key=lambda r:(pd.Timestamp(r[1]),str(r[0])))
    def arch_xml(rows):
        hdr='<row r="1">'+''.join(_xcell(f'{L(j+1)}1',h_,SX['t_head']) for j,h_ in enumerate(ARCH_COLS))+_xcell('Q1',
            'Delivery records of the planning-sheet rows deleted by update_inbound.py (rows before the 1st of the month). Kept here so nothing is lost; not read by the script.',SX['info'])+'</row>'
        body=[]
        for i,r in enumerate(rows,2):
            c=[]
            for j,v in enumerate(r):
                sty_=SX['t_date'] if isinstance(v,(dt.datetime,dt.date)) else (SX['t_mod'] if j in (2,3) else 0)
                c.append(_xcell(f'{L(j+1)}{i}',v,sty_))
            body.append(f'<row r="{i}">'+''.join(c)+'</row>')
        n=len(rows)+1; widths=[26,12,11,12,13,16,22,12,11,11,18,26,13,13,13,3,90]
        return (n,('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                f'<worksheet xmlns="{M_}" xmlns:r="{RNS}"><dimension ref="A1:Q{max(n,1)}"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
                '<cols>'+''.join(f'<col min="{j}" max="{j}" width="{w_}" customWidth="1"/>' for j,w_ in enumerate(widths,1))+'</cols><sheetData>'
                +hdr+''.join(body)+f'</sheetData><autoFilter ref="A1:O{n}"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>').encode('utf-8'))
    # ---------- 4b) own-code materials with no planning sheet ('-DCR' codes, user 5-Dec-2026 'add a PGR Ho-fel column to 2_WSA') ----------
    # A '-DCR' code is its OWN material (never combined with its base code), so its demand cannot go into the PGR column of the base material's sheet.
    # They get ONE extra sheet named after the customer(s) that use them: per material Demand / Arrivals / Balance, same numbers as 1_MRP (`AD`).
    shown_={m_ for w_ in work for m_ in w_['mats']}
    dcr_=[m_ for m_ in sorted(AD['blocks']) if m_.upper().endswith('-DCR') and m_ not in shown_ and any(v_>1e-12 for v_ in AD['blocks'][m_]['plan'])]
    dcr_xml_=None; DCR_NAME=''
    if dcr_:
        cu_=set()
        for m_ in dcr_:
            for k_,v_ in AD['blocks'][m_]['cl'].items():
                if any(x_>1e-12 for x_ in v_):
                    mo_=AD['mods'].get(k_); cu_.update(str(c_).split(' - ')[0].strip() for c_ in ((mo_['cust'] if mo_ and mo_.get('cust') else [AD['blocks'][m_]['disp'].get(k_,k_)[0]])))
        DCR_NAME=re.sub(r"[\[\]:*?/\\]",'',', '.join(sorted(cu_)) or 'DCR materials')[:31]
        di_=[i for i,d in enumerate(AD['dates']) if d>=d0]; R1=WSA_HDR+1
        R_={}
        put=lambda r_,c_: R_.setdefault(r_,[]).append(c_)
        put(1,_xcell('A1',f"{DCR_NAME} - materials with their own code ('-DCR'), no planning sheet in your WSA file",SX['title']))
        put(2,_xcell('A2',"Same numbers as 1_MRP: Demand = module plan x Usage_BOM; Arrivals = MIS In Transit; Balance = stock typed on today's row (yellow), then Balance - Demand + Arrivals of the day before. The base code's sheet is NOT combined with these.",SX['info']))
        put(6,_xcell('A6','Total from today',SX['label'])); put(WSA_HDR,_xcell(f'A{WSA_HDR}','Required Plant Date',SX['hg'])); put(WSA_HDR,_xcell(f'B{WSA_HDR}','Day',SX['hg']))
        nl_=R1+len(di_)-1
        for n_,m_ in enumerate(dcr_):
            a_=AD['blocks'][m_]; c0=3+3*n_; u_=str(a_.get('uom') or '').upper(); qf=qfmt(u_); nm_=str(a_.get('common') or a_.get('desc') or m_)
            pl_=[float(a_['plan'][i]) for i in di_]; ar_=[float((PARR.get(m_) or [0.0]*nd)[i]) for i in di_]
            bal_=[float(a_.get('stock') or 0.0)]
            for k_ in range(1,len(di_)): bal_.append(bal_[-1]-pl_[k_-1]+ar_[k_-1])
            put(3,_xcell(f'{L(c0)}3',f'Unit {u_}',SX['info'])); put(4,_xcell(f'{L(c0)}4',m_,SX['label'])); put(5,_xcell(f'{L(c0)}5',nm_,SX['label']))
            put(6,_xcell(f'{L(c0)}6',sum(pl_),SX['tot'+qf],f'SUM({L(c0)}{R1}:{L(c0)}{nl_})')); put(6,_xcell(f'{L(c0+1)}6',sum(ar_),SX['tot'+qf],f'SUM({L(c0+1)}{R1}:{L(c0+1)}{nl_})'))
            put(WSA_HDR,_xcell(f'{L(c0)}{WSA_HDR}',f'{nm_} - Demand',SX['hb'])); put(WSA_HDR,_xcell(f'{L(c0+1)}{WSA_HDR}',f'{nm_} - Arrivals',SX['hp'])); put(WSA_HDR,_xcell(f'{L(c0+2)}{WSA_HDR}',f'{nm_} - Balance',SX['hd']))
            for k_,i in enumerate(di_):
                r_=R1+k_
                if n_==0: put(r_,_xcell(f'A{r_}',pd.Timestamp(AD['dates'][i]).to_pydatetime(),SX['date'])); put(r_,_xcell(f'B{r_}',pd.Timestamp(AD['dates'][i]).strftime('%a'),SX['day']))
                put(r_,_xcell(f'{L(c0)}{r_}',pl_[k_],SX['q'+qf])); put(r_,_xcell(f'{L(c0+1)}{r_}',ar_[k_],SX['q'+qf]))
                put(r_,_xcell(f'{L(c0+2)}{r_}',bal_[k_],SX['typed'+qf]) if k_==0 else
                    _xcell(f'{L(c0+2)}{r_}',bal_[k_],SX['bal'+qf],f'{L(c0+2)}{r_-1}-{L(c0)}{r_-1}+{L(c0+1)}{r_-1}'))
        ncol_=2+3*len(dcr_)
        sd_=''.join(f'<row r="{r_}"'+(' ht="60" customHeight="1"' if r_==WSA_HDR else '')+'>'+''.join(sorted(R_[r_],key=CX_order))+'</row>' for r_ in sorted(R_))
        dcr_xml_=('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                  f'<worksheet xmlns="{M_}" xmlns:r="{RNS}"><dimension ref="A1:{L(ncol_)}{nl_}"/><sheetViews><sheetView workbookViewId="0"><pane xSplit="2" ySplit="{WSA_HDR}" topLeftCell="C{R1}" activePane="bottomRight" state="frozen"/>'
                  f'<selection pane="bottomRight" activeCell="C{R1}" sqref="C{R1}"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>'
                  f'<cols><col min="1" max="2" width="12" customWidth="1"/><col min="3" max="{ncol_}" width="16" customWidth="1"/></cols><sheetData>'+sd_
                  +'</sheetData><pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/></worksheet>').encode('utf-8')
        print(f"  Sheet '{DCR_NAME}': {len(dcr_)} material(s) with their own '-DCR' code and no WSA planning sheet: {', '.join(dcr_)}")
    # ---------- 5) workbook: sheet list, parts, names ----------
    old_order=[s.get('name') for s in shs]; patched={}; drop=set(['xl/calcChain.xml'])
    ct=etree.fromstring(z.read('[Content_Types].xml'))
    gone=[]
    for nm_ in list(WSA_DROP_SHEETS)+sorted(HIDDEN_):   # Total_Plan_Req + every sheet hidden in your WSA file (user 4-Dec-2026)
        if nm_ not in sheet_el or nm_ not in part or sheet_el[nm_].getparent() is None: continue
        el_=sheet_el[nm_]; rid_=el_.get('{%s}id'%RNS); shs.remove(el_)
        for r_ in list(rels):
            if r_.get('Id')==rid_: rels.remove(r_)
        _drop_part(z,names_,part[nm_],drop)
        gone.append(nm_)
    def free_part():
        k_=1
        while f'xl/worksheets/sheet{k_}.xml' in names_ or f'xl/worksheets/sheet{k_}.xml' in patched: k_+=1
        return f'xl/worksheets/sheet{k_}.xml'
    def add_sheet(name, after_el=None):
        pth=free_part(); ids_=set(r.get('Id') for r in rels); n_=1
        while f'rId{n_}' in ids_: n_+=1
        etree.SubElement(rels,'{%s}Relationship'%PNS,Id=f'rId{n_}',Type=RNS+'/worksheet',Target=pth.replace('xl/','',1))
        e_=etree.Element(M+'sheet',name=name,sheetId=str(max(int(s.get('sheetId')) for s in shs)+1)); e_.set('{%s}id'%RNS,f'rId{n_}')
        if after_el is not None: after_el.addnext(e_)
        else: shs.append(e_)
        etree.SubElement(ct,'{%s}Override'%CTN,PartName='/'+pth,ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml')
        part[name]=pth; patched[pth]=b''; return e_
    redesigned=set()
    for oname,xml,last_,B in plan_sheets:
        if oname in part and oname==B['sheet']: patched[part[oname]]=xml; redesigned.add(oname)
        elif oname in part: patched[part[oname]]=xml; redesigned.add(oname)         # an earlier run's split sheet (input already redesigned)
        else:
            prev_el=sheet_el[B['sheet']]
            while prev_el.getnext() is not None and prev_el.getnext().get('name') in [p[0] for p in plan_sheets if p[3]['sheet']==B['sheet']]: prev_el=prev_el.getnext()
            add_sheet(oname,prev_el); patched[part[oname]]=xml; redesigned.add(oname)
    # replaced sheets lose their old comments / drawings / print settings (all on deleted rows)
    for oname in redesigned:
        rp=posixpath.join(posixpath.dirname(part[oname]),'_rels',posixpath.basename(part[oname])+'.rels')
        if rp in names_:
            for rel in etree.fromstring(z.read(rp)):
                if rel.get('TargetMode')=='External': continue
                tp=posixpath.normpath(posixpath.join(posixpath.dirname(part[oname]),rel.get('Target')))
                drop.add(tp)
            drop.add(rp)
    n_plan,pxml=plan_xml(tab)
    if T not in part: add_sheet(T)
    patched[part[T]]=pxml
    n_arch,axml=arch_xml(arch)
    if ARCHIVE_SHEET not in part: add_sheet(ARCHIVE_SHEET)
    patched[part[ARCHIVE_SHEET]]=axml
    if dcr_xml_ is not None and DCR_NAME not in part:
        after_=[e_ for e_ in shs if e_.get('name') in {p_[0] for p_ in plan_sheets}][-1]
        add_sheet(DCR_NAME,after_); patched[part[DCR_NAME]]=dcr_xml_
    for o in list(ct):
        pn=str(o.get('PartName') or '').lstrip('/')
        if pn in drop: ct.remove(o)
    new_order=[s.get('name') for s in shs]; idx_new={n:i for i,n in enumerate(new_order)}
    imap={i:idx_new[n] for i,n in enumerate(old_order) if n in idx_new}
    dns=wbx.find(M+'definedNames')
    if dns is None:
        dns=etree.Element(M+'definedNames'); cp_=wbx.find(M+'calcPr')
        if cp_ is not None: cp_.addprevious(dns)
        else: wbx.append(dns)
    red_old={i for i,n in enumerate(old_order) if n in redesigned or n in gone}
    for e in list(dns):
        ls=e.get('localSheetId')
        if ls is None: continue
        if int(ls) in red_old or e.get('name')=='_xlnm._FilterDatabase' and new_order[imap.get(int(ls),0)] in (T,ARCHIVE_SHEET): dns.remove(e); continue
        if int(ls) in imap: e.set('localSheetId',str(imap[int(ls)]))
    def qn(n): return "'"+n.replace("'","''")+"'"
    for oname,xml,last_,B in plan_sheets:
        etree.SubElement(dns,M+'definedName',name='_xlnm._FilterDatabase',localSheetId=str(idx_new[oname]),hidden='1').text=f"{qn(oname)}!$A${WSA_HDR}:${LC}${last_}"
    etree.SubElement(dns,M+'definedName',name='_xlnm._FilterDatabase',localSheetId=str(idx_new[T]),hidden='1').text=f"{T}!$A$1:$N${n_plan}"
    etree.SubElement(dns,M+'definedName',name='_xlnm._FilterDatabase',localSheetId=str(idx_new[ARCHIVE_SHEET]),hidden='1').text=f"{ARCHIVE_SHEET}!$A$1:$O${n_arch}"
    bv=wbx.find(f'{M}bookViews/{M}workbookView')
    if bv is not None:
        for a_ in ('activeTab','firstSheet'):
            if bv.get(a_) is not None: bv.set(a_,str(imap.get(int(bv.get(a_)),0)))
    cp_=wbx.find(M+'calcPr')
    if cp_ is None: cp_=etree.SubElement(wbx,M+'calcPr')
    cp_.set('fullCalcOnLoad','1')
    for r in list(rels):
        if str(r.get('Target') or '').endswith('calcChain.xml'): rels.remove(r)
    # ---------- 6) Dashboard: one lookup column for every planning sheet ----------
    dash_note=''
    if 'Dashboard' in part and part['Dashboard'] not in patched:
        try:
            droot=etree.fromstring(z.read(part['Dashboard'])); sd=droot.find(M+'sheetData'); masters={}
            for c in sd.iter(M+'c'):
                f=c.find(M+'f')
                if f is not None and f.get('t')=='shared' and f.get('ref') is not None: masters[f.get('si')]=(c.get('r'),f.text or '')
            for c in sd.iter(M+'c'):
                f=c.find(M+'f')
                if f is None or f.get('t')!='shared': continue
                mr,mt=masters.get(f.get('si'),(None,None))
                if mr is None: continue
                f.text=mt if c.get('r')==mr else Translator('='+mt,origin=mr).translate_formula(c.get('r'))[1:]
                for a_ in ('t','ref','si'):
                    if a_ in f.attrib: del f.attrib[a_]
            info_={}
            for w in work:
                B=w['B']
                if B.get('dash') is False: continue        # back glass of a split sheet: no Dashboard row of its own
                info_.setdefault(B['sheet'],[]).append((B['c0'],out_name[(B['sheet'],B['block'])]))
            for oname,xml,last_,B in plan_sheets: info_.setdefault(oname,[(1,oname)])
            sst_=[]; dash_fixed=[]
            if 'xl/sharedStrings.xml' in names_:
                sst_=[''.join(si.itertext()) for si in etree.fromstring(z.read('xl/sharedStrings.xml')).findall(M+'si')]
            pat=re.compile(r"('(?:[^']|'')+'|[A-Za-z0-9_.]+)!\$A:\$[A-Z]{1,3}")
            nfix=0; PP=CX['pport']
            for rowel in sd.iter(M+'row'):
                rr=int(rowel.get('r'))
                if rr<2: continue
                cells=rowel.findall(M+'c'); fx=[c.find(M+'f') for c in cells if c.find(M+'f') is not None and c.find(M+'f').text]
                hit={m.group(1).strip("'").replace("''","'") for f in fx for m in pat.finditer(f.text)}
                hit=[h_ for h_ in hit if h_ in info_]
                if not hit: continue
                acell=next((c for c in cells if c.get('r')==f'A{rr}'),None); av=None
                if acell is not None and acell.find(M+'v') is not None:
                    try: av=float(acell.find(M+'v').text)
                    except (TypeError,ValueError): av=None
                tgt={}
                for h_ in hit:                                   # the block the old column index pointed into (Potting B = column AW ...)
                    blks=sorted(info_[h_]); tgt[h_]=blks[0][1]
                    for c0_,nm_ in blks:
                        if av is not None and av>=c0_: tgt[h_]=nm_
                if len(set(tgt.values()))>1:                     # one row reading two sheets (EPE 420 GSM row read EVA 420 GSM in column D): use the sheet named in column B
                    bcell=next((c for c in cells if c.get('r')==f'B{rr}'),None); blab=''
                    if bcell is not None:
                        if bcell.get('t')=='s' and bcell.find(M+'v') is not None:
                            try: blab=sst_[int(bcell.find(M+'v').text)]
                            except (ValueError,IndexError): blab=''
                        elif bcell.get('t')=='inlineStr': blab=''.join(bcell.itertext())
                        elif bcell.find(M+'v') is not None: blab=bcell.find(M+'v').text or ''
                    own=next((v_ for v_ in tgt.values() if _norm(v_)==_norm(blab)),None)
                    if own:
                        for h_ in list(tgt):
                            if tgt[h_]!=own: dash_fixed.append(f"row {rr} '{blab}' read '{tgt[h_]}' -> '{own}'"); tgt[h_]=own
                def _sub(m):
                    h_=m.group(1).strip("'").replace("''","'")
                    return (qn(tgt[h_])+f'!$A:${LC}') if h_ in tgt else m.group(0)
                for f in fx: f.text=pat.sub(_sub,f.text)
                if acell is not None:
                    for ch in list(acell): acell.remove(ch)
                    if 't' in acell.attrib: del acell.attrib['t']
                    etree.SubElement(acell,M+'v').text=str(PP)
                nfix+=1
            # back-glass rows (user, Nov 2026: 'Dashboard rows for the back-glass sheets?' - 'Yes'): one row per '<x> Back' sheet that no
            # row reads yet = a copy of its front row (same formulas / format, reading the Back sheet), added below the table; a rerun on
            # the aligned file finds the rows and adds nothing
            import copy as _cp
            rows_=sorted(sd.findall(M+'row'),key=lambda e:int(e.get('r'))); read_={}; last_=1
            for rowel in rows_:
                rr=int(rowel.get('r')); used=False
                for c in rowel.findall(M+'c'):
                    f=c.find(M+'f')
                    if f is not None and f.text:
                        used=True
                        for m in pat.finditer(f.text): read_.setdefault(m.group(1).strip("'").replace("''","'"),rowel)
                    elif c.find(M+'v') is not None or c.find(M+'is') is not None: used=True
                if used and rr>1: last_=max(last_,rr)
            old_last=last_; back_add=[]
            for fname,rowel in sorted(read_.items(),key=lambda kv:int(kv[1].get('r'))):
                if not fname.endswith(' Front'): continue
                bk=[n_ for n_ in part if n_.endswith(' Back') and n_[:-5].startswith(fname[:-6])]
                if len(bk)!=1 or bk[0] in read_: continue
                bname=bk[0]; src_r=int(rowel.get('r')); last_+=1; nr=last_
                new=_cp.deepcopy(rowel); new.set('r',str(nr))
                for c in new.findall(M+'c'):
                    col_=re.match(r'[A-Z]+',c.get('r')).group(0); old_ref=c.get('r'); c.set('r',f'{col_}{nr}')
                    f=c.find(M+'f')
                    if f is not None and f.text:
                        for a_ in ('t','ref','si'):
                            if a_ in f.attrib: del f.attrib[a_]
                        t_=Translator('='+f.text,origin=old_ref).translate_formula(c.get('r'))[1:]
                        f.text=re.sub(r"('(?:[^']|'')+'|[A-Za-z0-9_.]+)!",lambda m:(qn(bname)+'!') if m.group(1).strip("'").replace("''","'")==fname else m.group(0),t_)
                        v_=c.find(M+'v')
                        if v_ is not None: c.remove(v_)                 # Excel calculates on open (fullCalcOnLoad)
                        if c.get('t') in ('str','e','n','b'): del c.attrib['t']
                    elif col_=='B':                                     # label = the old label + ' Back'
                        lab=''
                        if c.get('t')=='s' and c.find(M+'v') is not None:
                            try: lab=sst_[int(c.find(M+'v').text)]
                            except (ValueError,IndexError): lab=''
                        elif c.get('t')=='inlineStr': lab=''.join(c.itertext())
                        for ch in list(c): c.remove(ch)
                        c.set('t','inlineStr'); is_=etree.SubElement(c,M+'is'); etree.SubElement(is_,M+'t').text=(lab or fname[:-6])+' Back'
                pos_=next((i for i,e in enumerate(list(sd)) if int(e.get('r'))>=nr),None)
                if pos_ is not None and int(list(sd)[pos_].get('r'))==nr: sd.remove(list(sd)[pos_])   # an empty formatted row there
                pos_=next((i for i,e in enumerate(list(sd)) if int(e.get('r'))>nr),None)
                if pos_ is None: sd.append(new)
                else: sd.insert(pos_,new)
                back_add.append(f"row {nr} '{bname}' (copy of row {src_r})")
            if back_add:                                                # filter / conditional formats / size: cover the new rows
                def _ext(ref):
                    return ' '.join(re.sub(rf'^([A-Z]+\$?)(\d+):([A-Z]+\$?){old_last}$',lambda m:f"{m.group(1)}{m.group(2)}:{m.group(3)}{last_}",x_) for x_ in ref.split())
                for e in droot.iter(M+'autoFilter',M+'conditionalFormatting'):
                    k_='ref' if e.tag==M+'autoFilter' else 'sqref'
                    if e.get(k_): e.set(k_,_ext(e.get(k_)))
                for e in (wbx.find(M+'definedNames') if wbx.find(M+'definedNames') is not None else []):   # the hidden filter name follows the filter
                    if e.get('name')=='_xlnm._FilterDatabase' and re.match(r"'?Dashboard'?!",e.text or ''):
                        e.text=re.sub(rf'(\$[A-Z]+\$){old_last}$',lambda m:f"{m.group(1)}{last_}",e.text)
                dm=droot.find(M+'dimension')
                if dm is not None and dm.get('ref'):
                    m=re.match(r'([A-Z]+\d+):([A-Z]+)(\d+)$',dm.get('ref'))
                    if m and int(m.group(3))<last_: dm.set('ref',f"{m.group(1)}:{m.group(2)}{last_}")
            patched[part['Dashboard']]=etree.tostring(droot,xml_declaration=True,encoding='UTF-8',standalone=True)
            dash_note=f'Dashboard: {nfix} rows now read column {PP} (Plant + Port Days) of the new layout'+(('; fixed: '+'; '.join(dash_fixed)) if dash_fixed else '')+(('; back-glass rows added: '+'; '.join(back_add)) if back_add else '')
        except Exception as ex_: dash_note=f'NOTE: Dashboard not updated ({type(ex_).__name__}: {ex_})'
    if GS['renames'] or gone:
        own_=set(part[o_] for o_ in redesigned)|{part[T],part[ARCHIVE_SHEET]}; nref=0
        for nm_ in z.namelist():
            if not nm_.startswith(('xl/worksheets/sheet','xl/charts/chart')) or nm_ in drop or nm_ in own_: continue
            raw_=patched.get(nm_) or z.read(nm_)
            t_=raw_.decode('utf-8')
            if not any(k_ in t_ for k_ in list(GS['renames'])+gone): continue
            t2_=_ref_fix(t_,GS['renames'],gone)
            if t2_!=t_: patched[nm_]=t2_.encode('utf-8'); nref+=1
        for e in list(dns):
            if not e.text: continue
            t0_=e.text; e.text=_ref_fix(e.text,GS['renames'],gone)
            if e.text!=t0_ and not re.search(r"[A-Za-z_']",re.sub(r"#REF!|[A-Z]+\(|TRUE|FALSE",'',e.text)): dns.remove(e)   # nothing left but #REF!: name removed
    patched['xl/styles.xml']=STY.bytes()
    patched['xl/workbook.xml']=etree.tostring(wbx,xml_declaration=True,encoding='UTF-8',standalone=True)
    patched['xl/_rels/workbook.xml.rels']=etree.tostring(rels,xml_declaration=True,encoding='UTF-8',standalone=True)
    patched['[Content_Types].xml']=etree.tostring(ct,xml_declaration=True,encoding='UTF-8',standalone=True)
    tmp=out+'.tmp'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        seen_=set()
        for info in z.infolist():
            if info.filename in drop: continue
            data=patched.get(info.filename); seen_.add(info.filename)
            zo.writestr(info,data if data is not None else z.read(info.filename),compress_type=zipfile.ZIP_DEFLATED)
        for nm_,data in patched.items():
            if nm_ not in seen_: zo.writestr(nm_,data,compress_type=zipfile.ZIP_DEFLATED)
    z.close(); wv.close(); wf.close()
    try:                                                              # never replace anything with a broken file: every part must read back
        with zipfile.ZipFile(tmp) as zc:
            bad_=zc.testzip()
            if bad_: raise ValueError(f'damaged part {bad_}')
            for nm_ in zc.namelist():
                if nm_.endswith(('.xml','.rels')): etree.fromstring(zc.read(nm_))
    except Exception as ex_:
        try: os.remove(tmp)
        except OSError: pass
        raise RuntimeError(f'the aligned file did not pass its own check ({type(ex_).__name__}: {ex_}) - nothing was replaced')
    try:
        _mv(tmp,out)                                           # into the staging folder (safe save: commit_outputs moves it in at the end)
    except Exception as ex_:                                          # every way failed: your file stays as it is, the run goes on
        try: os.remove(tmp)
        except OSError: pass
        raise RuntimeError(f"could not save {os.path.basename(out)} ({type(ex_).__name__}: {ex_}) - is it open in Excel? Close it and run again; "
                           "your WSA file was NOT changed") from ex_
    # ---------- console ----------
    oct_open=[r for r in arch_add if r[-1]=='Not delivered' and pd.Timestamp(r[1])>=keep_from-pd.Timedelta(days=31)]
    print(f"WSA aligned: {os.path.basename(out)} - {len(plan_sheets)} planning sheets in one layout (header row {WSA_HDR}, columns A to {LC}), rows {keep_from:%d-%b-%y} to {end_d:%d-%b-%y}")
    print(f"  Customer columns (same on every sheet): {', '.join(s_ for s_ in slots if s_)}")
    if PPC.get('src'):
        rows_=PPC.get('rows') or []; late_=sum(1 for x in rows_ if x['late']); notm_=sorted({x['mat'] for x in rows_ if not x['in_mrp']})
        print(f"  PPC In Transit ({PPC['src']}, sheet {PPC.get('sheet') or 'In_Transit'}): {len(rows_)} shipment lines with a pending quantity ({late_} late - counted on today)"
              +(f"; {len(PPC['skipped'])} lines not mapped to a BOM material: "+'; '.join(PPC['skipped'][:4]) if PPC.get('skipped') else '')
              +(f"; codes not in the MRP: {', '.join(notm_)}" if notm_ else ''))
        if PPC.get('fixes'):
            print(f"  PPC In Transit: {len(PPC['fixes'])} lines traced to a different BOM code than their Final RM Code (your WSA PO + BL#, description, supplier, RM Code), e.g. "
                  +'; '.join(f"{x['final_code'] or '-'} -> {x['code']} {x['qty']:,.0f}" for x in PPC['fixes'][:3])+" - every line is on the Inbound sheet 'PPC In Transit'")
        chk_=[x for x in (PPC.get('lines') or []) if 'CHECK' in str(x.get('how'))]
        if chk_: print(f"  PPC In Transit: {len(chk_)} lines to CHECK - your WSA sheet has the shipment as another size / HS than the description says: "
                       +'; '.join(f"{x['description'][:40]} {x['qty']:,.0f} on {', '.join(x['wsa_sheets'])}" for x in chk_[:3]))
        for w_ in PPC.get('why') or []: print('  NOTE (PPC In Transit): '+w_)
    else: print("  PPC In Transit: NOT READ - "+'; '.join(PPC.get('why') or ['no PPC file with an In_Transit sheet'])+" - the PPC columns stay empty")
    print(f"  From today: live formulas on the sheet {T} ({len(tab):,} rows = module plan x BOM); Balance = stock typed on today's row (yellow), then Balance - Actual + Delivered")
    print("  Balance on today's row = stock 1_MRP uses (MB52, PPC count rolled forward, JW stock at the OEM)"
          "; Demand = module plan x BOM, every line (OEM included)")
    print(f"  Rows before {keep_from:%d-%b-%y} deleted; {len(arch_add)} delivery records from them moved to the sheet {ARCHIVE_SHEET}"
          +(f" ({len(oct_open)} of {keep_from-pd.Timedelta(days=1):%b-%y} with no Delivered quantity and not cancelled)" if oct_open else ''))
    splits=[f"{B['sheet']} -> {o}" for o,_,_,B in plan_sheets if o!=B['sheet'] and not B.get('src_label')]
    for l_ in GS['lines']:
        if l_.startswith('WARNING'): print('  '+l_)
    if [l_ for l_ in GS['lines'] if not l_.startswith('WARNING')]:
        print('  Front and back glass on their own sheets (one Balance per glass): '+'; '.join(l_ for l_ in GS['lines'] if not l_.startswith('WARNING')))
        print(f"    delivery rows split by the In_Transit lines of their BL#: {GS['n_bl']}; by 1 front : 1 back (no BL# line found): {GS['n_11']}")
    for m_,S_ in SHR.items():
        print(f"  {m_} on {len(S_['sheets'])} sheets - each customer on its own sheet, stock and PPC arrivals by supplier (Settings ALLOWED VENDORS, as 1_MRP): "
              +' | '.join(f"'{_out_sheet_name(blocks[j])}' stock "+(', '.join(f'{n} {q:,.0f}' for n,q in sorted(S_['by_v'][j].items(),key=lambda t:-t[1]) if abs(q)>0.5) or '0')
                          +f", PPC arrivals {sum(S_['arr'][j]):,.0f} ("+'; '.join(f"{', '.join(v)} -> {k or 'any vendor'}" for k,v in sorted(S_['cust'][j].items(),key=lambda t:(t[0]=='',t[0])))+')'
                          for j in S_['sheets']))
    if gone: print('  Sheets left out of the WSA daily file (not needed): '+', '.join(gone))
    if splits: print('  Two materials on one sheet -> second material on its own sheet: '+'; '.join(splits))
    if dash_note: print('  '+dash_note)
    w_=max(len(x['label']) for x in report) if report else 10
    fmt=lambda v: '-' if v is None else f'{v:,.0f}'
    print(f"  {'Block':<{w_}}  {'Balance today old -> new':>28}  {'Demand next 7 d old -> new':>30}  {'Balance < 0 from old -> new':>28}")
    for x in report:
        print(f"  {x['label']:<{w_}}  {fmt(x['old_bal']):>13} -> {fmt(x['new_bal']):<11}  {fmt(x['old_d7']):>14} -> {fmt(x['new_d7']):<12}  "
              f"{(x['old_neg'].strftime('%d-%b-%y') if x['old_neg'] is not None else 'never'):>12} -> {(x['new_neg'].strftime('%d-%b-%y') if x['new_neg'] is not None else 'never')}")
    if skipped: print('WARNING: 2_WSA sheet(s) NOT rebuilt - the numbers on them are OLD (material not in the MRP, e.g. not on Usage_BOM): '+'; '.join(skipped))
    if unmatched: print("  NOTE: plan customers not on the WSA 'Lookup' sheet (own column, named after the MIS customer): "+'; '.join(sorted(unmatched)))
    if misonly: print('  NOTE: MIS demand of customers not in the module plan (in Demand, no modules): '+'; '.join(sorted(misonly)))
    if other: print(f"  NOTE: demand not split by customer (row '(not split by customer)' on {T}): "+', '.join(f'{k} ({v} d)' for k,v in other.items()))
    if dropped: print('  NOTE: columns not in the standard layout (left out): '+'; '.join(sorted(dropped)))
    if unit_notes: print('  Labels fixed (your text did not fit the material; the numbers are in the SAP / MRP unit): '+'; '.join(unit_notes))
    if VP_WSA: print(f"  Settings ALLOWED VENDORS on {len(VP_WSA)} planning sheets (columns {XL('vlock')} / {XL('vpool')}; column V subtracts {XL('vlock')}): "+vp_console(VP_WSA,d0))
    return out,report

# ===================== Material Plan sheet: one column per day =====================


# ---------- find the WSA file + build 2_WSA (user 4-Dec-2026) ----------
def find_wsa_file():
    """The planner's WSA daily file = newest .xlsx with a 'Total_Plan_Req' sheet in the PPC folder / current folder / script folder. None = no 2_WSA today."""
    dirs=list(dict.fromkeys([os.path.dirname(os.path.abspath(PPC_SRC[0])) if PPC_SRC[0] else os.getcwd(),OUTDIR,os.path.abspath(os.getcwd()),os.path.dirname(os.path.abspath(__file__))]))
    c_=[os.path.join(d_,n_) for d_ in dirs if os.path.isdir(d_) for n_ in os.listdir(d_)
        if n_.lower().endswith('.xlsx') and not n_.startswith('~$') and not is_output_file(n_) and 'total_plan_req' in {s_.lower() for s_ in _sheetnames_raw(os.path.join(d_,n_))}]
    return max(c_,key=os.path.getmtime) if c_ else None

DASH_CODES={}   # sheet title -> {row: the WSA sheet's material code(s)} (RM dashboards: Code / Item name columns)
DASH_DEAD=[0]   # Dashboard rows removed by the last sort (they read a sheet left out of 2_WSA)
DASH_MAP={}     # old row -> new row of the last Dashboard sorted by _wsa_dashboard_to (risk order)
def sort_wsa_dashboard(path, d0):
    """The aligned WSA file's own 'Dashboard' sorted highest risk first (user answer Nov 2026: 'Yes' - the same order as the RM Material
       Dashboard of 4_Status). XML level: the rows move with their formulas (each formula's own-row references, e.g. $A5,
       follow the row) and every unquoted 'Dashboard!B5' reference in other sheets (hidden Summary Dashboard) is moved too. Cached values
       stay (Excel recalculates on open). Returns the number of rows moved."""
    import zipfile, shutil, tempfile
    from openpyxl import Workbook as _WB
    _wsa_dashboard_to(path,_WB().active,d0)                     # works out today's values + the risk order (DASH_MAP)
    mp=dict(DASH_MAP)
    z=zipfile.ZipFile(path); wbx=z.read('xl/workbook.xml').decode(); rels=z.read('xl/_rels/workbook.xml.rels').decode()
    rid=re.search(r'<sheet[^>]*name="Dashboard"[^>]*r:id="([^"]+)"',wbx).group(1)
    tg=(re.search(r'Id="%s"[^>]*Target="([^"]+)"'%rid,rels) or re.search(r'Target="([^"]+)"[^>]*Id="%s"'%rid,rels)).group(1)
    dpath='xl/'+tg.replace('/xl/','').lstrip('/')
    ref_rx=re.compile(r'(?<![!\w$:])(\$?[A-Z]{1,3}\$?)(\d+)(?![\d(])')
    def _fix_f(m_):
        segs=re.split(r"('[^']*'|\"[^\"]*\"|&quot;.*?&quot;)",m_.group(2))      # sheet names / text in quotes are never cell references
        f=''.join(sg if k_%2 else ref_rx.sub(lambda q: q.group(1)+str(mp.get(int(q.group(2)),int(q.group(2)))),sg) for k_,sg in enumerate(segs))
        return m_.group(1)+f+m_.group(3)
    out={}
    x=z.read(dpath).decode('utf8')
    sd=re.search(r'<sheetData>(.*)</sheetData>',x,re.S)
    parts=re.findall(r'(<row [^>]*?r="(\d+)"(?:[^>]*/>|.*?</row>))',sd.group(1),re.S)
    # a row that reads a sheet left out of 2_WSA (hidden in your WSA file, user 4-Dec-2026) has #REF! formulas: the row goes, the rows under it move up
    pos=lambda r_: mp.get(r_,r_)
    dead=sorted(pos(int(rn)) for txt,rn in parts if re.search(r'<f[^>]*>[^<]*#REF![^<]*</f>',txt))
    import bisect
    if dead:
        mp={int(rn):pos(int(rn))-bisect.bisect_left(dead,pos(int(rn))) for txt,rn in parts if pos(int(rn)) not in dead}
        last_=max([int(rn) for _,rn in parts]+[1])
        for r_ in range(1,last_+40):                              # empty rows / ranges past the last row move up too
            mp.setdefault(r_,r_-bisect.bisect_left(dead,r_))
        mp={o_:n_ for o_,n_ in mp.items() if o_!=n_}
        parts=[(txt,rn) for txt,rn in parts if not re.search(r'<f[^>]*>[^<]*#REF![^<]*</f>',txt)]
        DASH_DEAD[:]=[len(dead)]
    newp=[]
    for txt,rn in parts:
        rn=int(rn); nr=mp.get(rn,rn)
        if nr!=rn:
            txt=re.sub(r'(<row [^>]*?r=")%d(")'%rn,r'\g<1>%d\2'%nr,txt,count=1)
            txt=re.sub(r'(<c r="[A-Z]{1,3})%d(")'%rn,r'\g<1>%d\2'%nr,txt)
            txt=re.sub(r'(<f[^>]*>)([^<]*)(</f>)',_fix_f,txt)
        newp.append((nr,txt))
    newp.sort(key=lambda t:t[0])
    out[dpath]=x[:sd.start(1)]+''.join(t for _,t in newp)+x[sd.end(1):]
    if dead:                                                     # dimension / autofilter / conditional formats / merges follow the removed rows
        def _rng(m_):
            return m_.group(1)+re.sub(r'([A-Z]{1,3})(\d+)',lambda q: q.group(1)+str(max(1,mp.get(int(q.group(2)),int(q.group(2))))),m_.group(2))+m_.group(3)
        hd_,tl_=out[dpath].split('<sheetData>',1); bd_,tl_=tl_.split('</sheetData>',1)
        out[dpath]=re.sub(r'(<dimension ref=")([^"]+)(")',_rng,hd_)+'<sheetData>'+bd_+'</sheetData>'+re.sub(r'(\b(?:ref|sqref)=")([^"]+)(")',_rng,tl_)
    def _f1(m_):                                                 # Dashboard F1 = day 1 of the date row (user rule: base date = MB52 date)
        c_=m_.group(0); b_=pd.Timestamp(d0).normalize()
        if b_<pd.Timestamp(dt.date.today()).normalize():
            return re.sub(r'<f[^>]*>(?:TODAY\(\)|DATE\(\d+,\d+,\d+\))</f>(?:<v>[^<]*</v>)?',f'<f>DATE({b_.year},{b_.month},{b_.day})</f><v>{(b_-pd.Timestamp("1899-12-30")).days}</v>',c_)
        return re.sub(r'<f>DATE\(\d+,\d+,\d+\)</f>(?:<v>[^<]*</v>)?','<f ca="1">TODAY()</f>',c_)   # an earlier base-date run: live again
    if not mp and not dead:                                      # rows already in risk order: only F1 may need the base date / TODAY() again
        x1=re.sub(r'<c r="F1"[^>]*>.*?</c>',_f1,x,count=1)
        if x1==x: z.close(); return 0
        out[dpath]=x1
    else: out[dpath]=re.sub(r'<c r="F1"[^>]*>.*?</c>',_f1,out[dpath],count=1)
    ext_rx=re.compile(r"(?<![\w'])(Dashboard!\$?[A-Z]{1,3}\$?)(\d+)(?!\d)")
    for n in z.namelist():                                       # other sheets pointing at Dashboard cells
        if n.startswith('xl/worksheets/') and n.endswith('.xml') and n!=dpath:
            t=z.read(n).decode('utf8')
            if 'Dashboard!' not in t: continue
            t2=ext_rx.sub(lambda q: q.group(1)+str(mp.get(int(q.group(2)),int(q.group(2)))),t)
            if t2!=t: out[n]=t2
    tmp=path[:-5]+'.sorting.xlsx'
    with zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as zo:
        for it in z.infolist(): zo.writestr(it,out[it.filename].encode('utf8') if it.filename in out else z.read(it.filename))
    z.close()
    try:
        with zipfile.ZipFile(tmp) as zt_: zt_.testzip()
        ro_book(tmp)['Dashboard']                                    # read-back check before it replaces the file (no handle left open)
        _mv(tmp,path)                                                # the 2_WSA in the staging folder (safe save); OneDrive: retried
    finally:
        if os.path.exists(tmp):                                      # never leave '<stem>.sorting.xlsx' behind (the next run could read it)
            try: os.remove(tmp)
            except OSError as e_: _swallow(0,e_)
    return len(mp)
CAT_COL=[False]
def _wsa_dashboard_to(wsa_path, dst, d0):
    """'RM Material Dashboard' = the Dashboard sheet of the daily WSA file (user, Nov 2026: "copy dashboard from daily wsa to daily
       material status"). Its formulas VLOOKUP the planning sheets of the WSA file, which another workbook cannot see, and its saved results
       are from the last time Excel calculated it - so every formula is worked out here the same way: date row 1 = TODAY() + 1 per column,
       IFERROR(VLOOKUP(date, '<sheet>'!A:.., column, 0), fallback) on the planning sheet's numbers (the script's own values for today on).
       Same layout: fonts / fills / borders / number formats, column widths, frozen pane, zoom, the 4 colour rules (NA grey, < 5 red,
       < 15 green, > 15 gold). Returns the number of materials, None when the file has no Dashboard."""
    import zipfile
    from copy import copy as _cp
    from openpyxl.formatting.rule import CellIsRule, FormulaRule
    def _styles_light(archive, wb):                              # read-only load WITH fonts / fills / borders (the speed patch drops them)
        from openpyxl.utils.indexed_list import IndexedList
        node=_oxl_fromstring(archive.read('xl/styles.xml'))
        for ch in list(node):
            if ch.tag.rsplit('}',1)[-1] not in ('numFmts','cellXfs','fonts','fills','borders'): node.remove(ch)
        ss=_OxlStylesheet.from_tree(node)
        wb._borders=IndexedList(ss.borders); wb._fonts=IndexedList(ss.fonts); wb._fills=IndexedList(ss.fills)
        wb._cell_styles=ss.cell_styles; wb._number_formats=ss.number_formats; wb._date_formats=ss.date_formats
        wb._timedelta_formats=ss.timedelta_formats; wb._alignments=ss.alignments; wb._protections=ss.protections
        return wb
    _prev=_oxl_reader.apply_stylesheet; _oxl_reader.apply_stylesheet=_styles_light
    try: wf=ro_book(wsa_path)                                     # no file handle left open: sort_wsa_dashboard swaps this file (Windows)
    finally: _oxl_reader.apply_stylesheet=_prev
    if 'Dashboard' not in wf.sheetnames: return None
    wv=ro_book(wsa_path,data_only=True); src=list(wf['Dashboard'].iter_rows())
    hdr={}; tab={}
    rx=re.compile(r"^=IFERROR\(VLOOKUP\(([A-Z]+)\$1,'?(.+?)'?!\$A:\$[A-Z]+,\$A(\d+)(-1)?,0\),\"(.*?)\"\)$")
    def table(nm):
        if nm not in tab:
            t_={}
            if nm in wv.sheetnames:
                for r_ in wv[nm].iter_rows(values_only=True):
                    if r_ and isinstance(r_[0],(dt.datetime,dt.date)): t_.setdefault(pd.Timestamp(r_[0]).normalize(),r_)
            tab[nm]=t_
        return tab[nm]
    nmat=0; buf={}; rsheet={}
    for row in src:
        for c in row:
            if not hasattr(c,'column') or c.column is None: continue
            v=c.value; out=v
            if c.row==1 and isinstance(v,str) and v.startswith('='):
                if v.upper()=='=TODAY()' or re.match(r'^=DATE\(\d+,\d+,\d+\)$',v.upper()): out=pd.Timestamp(d0).to_pydatetime()   # DATE() = a base-date run (F1)
                else:
                    m_=re.match(r'^=([A-Z]+)1\+(\d+)$',v)
                    out=(pd.Timestamp(hdr[m_.group(1)])+pd.Timedelta(days=int(m_.group(2)))).to_pydatetime() if m_ and m_.group(1) in hdr else None
                hdr[c.column_letter]=out
            elif isinstance(v,str) and v.startswith('='):
                m_=rx.match(v); out=None
                if m_:
                    rsheet.setdefault(c.row,m_.group(2).replace('&amp;','&'))
                    a_=src[c.row-1][0].value
                    idx=(int(a_) if isinstance(a_,(int,float)) else None)
                    if idx is not None and m_.group(4): idx-=1
                    fb=m_.group(5) or None; dd_=hdr.get(m_.group(1)); out=fb
                    if idx and dd_ is not None:
                        r_=table(m_.group(2)).get(pd.Timestamp(dd_).normalize())
                        if r_ is not None and idx-1<len(r_):
                            x_=r_[idx-1]
                            out=fb if (isinstance(x_,str) and x_.startswith('#')) else (0 if x_ is None else x_)
            buf.setdefault(c.row,[]).append((c,out))
        if row and getattr(row[0],'row',1)>1 and isinstance(getattr(row[0],'value',None),(int,float)): nmat+=1
    # highest risk on top (user, Nov 2026: "All dashboard, sort from highest risk to lowest"): first day the cover (days) goes below 1 (stock-zero day),
    # then below 5, then the lowest 'Today's Morning stock'; rows with no plan last; row 1 (dates) and rows without a material stay put
    def _risk(rn):
        vs=[o for c,o in buf[rn] if c.column>=6]; nums=[v for v in vs if isinstance(v,(int,float)) and not isinstance(v,bool)]
        dv=next((o for c,o in buf[rn] if c.column==4),None)
        if not nums and not isinstance(dv,(int,float)): return (1,0,0,0)
        neg=next((i for i,v in enumerate(vs) if isinstance(v,(int,float)) and v<1),10**6)     # stock-zero day (below 1), as the BOM dashboards
        lo=next((i for i,v in enumerate(vs) if isinstance(v,(int,float)) and v<RISK_DAYS),10**6)
        return (0,neg,lo,dv if isinstance(dv,(int,float)) else 1e9)
    data=[rn for rn in sorted(buf) if rn>1 and isinstance(next((o for c,o in buf[rn] if c.column==1),None),(int,float))]
    to={rn:rn for rn in buf}
    for new_,old_ in zip(data,sorted(data,key=_risk)): to[old_]=new_
    DASH_MAP.clear(); DASH_MAP.update({o_:n_ for o_,n_ in to.items() if o_!=n_})
    for rn,cells in buf.items():
        for c,out in cells:
            n_=dst.cell(to[rn],c.column,out)
            if c.has_style:
                n_.font=_cp(c.font); n_.fill=_cp(c.fill); n_.border=_cp(c.border); n_.alignment=_cp(c.alignment); n_.number_format=c.number_format
    # Category in column C (user, Nov 2026: "rm material dashboard add category") = item_category of the WSA sheet's material code(s)
    sh_codes={}
    for g_ in (WSA_REFS[0] or []): sh_codes.setdefault(str(g_.get('sheet')),[]).extend(g_.get('codes') or [])
    h_=dst.cell(1,3,'Category'); h_._style=_cp(dst.cell(1,2)._style)
    mrp_m={str(x_['b']['mat']).strip() for x_ in (AL_ORDER_ or []) if not x_.get('sup_row')}      # the sheet's MRP material(s) only (not old / alias codes; checker finding)
    for rn in data:
        cl_=sh_codes.get(rsheet.get(rn,''),[]); cm_=[c_ for c_ in cl_ if c_ in mrp_m] or cl_
        cs_=list({str(k_).strip().lower():str(k_).strip() for k_ in reversed([item_category(c_) for c_ in cm_]) if k_ not in (None,'','-')}.values())[::-1]   # one per name, any case
        k_=dst.cell(to[rn],3,' / '.join(cs_) or '-'); k_._style=_cp(dst.cell(to[rn],2)._style); k_.alignment=Alignment(horizontal='left',vertical='center')
        DASH_CODES.setdefault(dst.title,{})[to[rn]]=list(dict.fromkeys(str(c_).strip() for c_ in cm_))     # code + item name columns of the dark design
    CAT_COL[0]=True
    try:                                                            # column widths, frozen pane, zoom, colour rules from the sheet's own XML
        z_=zipfile.ZipFile(wsa_path); wbx=z_.read('xl/workbook.xml').decode(); rels=z_.read('xl/_rels/workbook.xml.rels').decode()
        rid=re.search(r'<sheet[^>]*name="Dashboard"[^>]*r:id="([^"]+)"',wbx).group(1)
        tg=(re.search(r'Id="%s"[^>]*Target="([^"]+)"'%rid,rels) or re.search(r'Target="([^"]+)"[^>]*Id="%s"'%rid,rels)).group(1)
        x_=z_.read('xl/'+tg.replace('/xl/','').lstrip('/')).decode()
        for a_,b_,w_ in re.findall(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"',x_):
            for j_ in range(int(a_),min(int(b_),dst.max_column)+1): dst.column_dimensions[L(j_)].width=float(w_)
        for r_,h_ in re.findall(r'<row r="(\d+)"[^>]*?ht="([\d.]+)"[^>]*customHeight="1"',x_): dst.row_dimensions[int(r_)].height=float(h_)
        dst.column_dimensions['C'].width=18                       # Category column (was a thin spacer)   # row heights (rotated dates in row 1)
        if re.search(r'<sheetView[^>]*showGridLines="0"',x_): dst.sheet_view.showGridLines=False                # gridlines as in the source
        pn=re.search(r'<pane xSplit="(\d+)" ySplit="(\d+)"',x_)
        if pn: dst.freeze_panes=f"{L(int(pn.group(1))+1)}{int(pn.group(2))+1}"
        zm=re.search(r'<sheetView[^>]*zoomScale="(\d+)"',x_)
        if zm: dst.sheet_view.zoomScale=int(zm.group(1))
        sq=re.search(r'<conditionalFormatting sqref="([^"]+)"',x_)
        rng=sq.group(1) if sq else f"D2:{L(dst.max_column)}{dst.max_row}"
    except Exception as ex_:
        print(f'NOTE: Dashboard layout not fully copied ({type(ex_).__name__}: {ex_})'); rng=f"D2:{L(dst.max_column)}{dst.max_row}"
    tl=rng.split()[0].split(':')[0]
    dst.conditional_formatting.add(rng,FormulaRule(formula=[f'NOT(ISERROR(SEARCH("NA",{tl})))'],fill=PatternFill('solid',bgColor='BFBFBF'),font=Font(color='BFBFBF'),stopIfTrue=True))
    dst.conditional_formatting.add(rng,CellIsRule(operator='lessThan',formula=['5'],fill=PatternFill('solid',bgColor='FF0000'),font=Font(color='000000'),stopIfTrue=True))
    dst.conditional_formatting.add(rng,CellIsRule(operator='lessThan',formula=['15'],fill=PatternFill('solid',bgColor='00B050'),font=Font(color='006100'),stopIfTrue=True))
    dst.conditional_formatting.add(rng,CellIsRule(operator='greaterThan',formula=['15'],fill=PatternFill('solid',bgColor='BF8F00'),font=Font(color='FFFFFF')))
    return nmat


WSA_FILE=[None]; WSA_BUILT=[None]
def write_wsa_output():
    """2_WSA_<date>.xlsx = the planner's WSA workbook rebuilt from the numbers of THIS run (`CAP[0]`). Your WSA file is only read.
       No WSA file in the folder = no 2_WSA today (NOTE); a file that is found but not readable = stop (rule 8)."""
    src=find_wsa_file(); WSA_FILE[0]=src
    if not src: print('NOTE: no WSA file (sheet Total_Plan_Req) found - no 2_WSA today'); return None
    if not CAP[0]: stop_run('building 2_WSA',RuntimeError('the numbers of the run were not captured'),file=src)
    t_=time.time(); out,_rep=align_wsa(src,CAP[0],name_from=src)
    if out:
        DASH_DEAD[:]=[0]; ns_=sort_wsa_dashboard(out,base_d0())
        print(f"2_WSA saved: {os.path.basename(out)} (your WSA file {os.path.basename(src)} was only read; {len(wsa_hidden_sheets(src))} hidden sheets left out"
              +(f", {DASH_DEAD[0]} Dashboard rows of those sheets removed" if DASH_DEAD[0] else '')+f"; Dashboard sorted highest risk first, {ns_} rows moved) - {time.time()-t_:.0f} s",flush=True)
    return out

def wsa_hidden_sheets(path):
    """Sheets hidden (or very hidden) in your WSA file = not needed in 2_WSA (user 4-Dec-2026)."""
    import zipfile, html
    with zipfile.ZipFile(path) as z_: x_=z_.read('xl/workbook.xml').decode('utf-8')
    return {html.unescape(re.search(r'name="([^"]*)"',e_).group(1)) for e_ in re.findall(r'<(?:\w+:)?sheet\b[^>]*>',x_) if re.search(r'state="(?:hidden|veryHidden)"',e_)}
def _drop_part(z, names_, pth, drop):
    """A removed sheet's part + everything only it uses (drawing -> chart -> style / colors, pivot table, table -> query table, comments),
       followed down. Workbook-level parts (pivot cache, connections, external links, shared strings) stay."""
    import posixpath
    from lxml import etree
    if pth in drop or pth not in names_: return
    drop.add(pth); rp_=posixpath.join(posixpath.dirname(pth),'_rels',posixpath.basename(pth)+'.rels')
    if rp_ not in names_: return
    drop.add(rp_)
    for rel in etree.fromstring(z.read(rp_)):
        if rel.get('TargetMode')=='External': continue
        t_=posixpath.normpath(posixpath.join(posixpath.dirname(pth),rel.get('Target'))) if not rel.get('Target','').startswith('/') else rel.get('Target').lstrip('/')
        if not any(k_ in t_ for k_ in ('pivotCache','connections','externalLink','sharedStrings','styles.xml','theme')): _drop_part(z,names_,t_,drop)
