def add_scen_cols(main_f, l14_f):
    """4_Status shows the without-OEM scenario too (user 2-Dec-2026 'add in the 4.status all scenarios, I want to see without oem scenarios in it'):
       on '02 Direct Materials' and '03 Indirect Materials' the 4 AGING ANALYSIS columns of 4b_Status_L1-4 (same calculation, USA Lines 1-4, no JW) are copied
       to the right of the group, matched by item code + item name (supplier sub-rows by their parent code). Own header names (no duplicate header). Presentation only."""
    import copy
    from openpyxl.utils import get_column_letter as L
    wm_=load_workbook(main_f); wl_=load_workbook(l14_f); n_=0
    for sn_ in (sheet_new('dms','Material Status'),sheet_new('dms','Indirect Materials')):
        if sn_ not in wm_.sheetnames or sn_ not in wl_.sheetnames: continue
        a_,b_=wm_[sn_],wl_[sn_]
        def grp(w_):
            c0_=next((c_ for c_ in range(1,w_.max_column+1) if str(w_.cell(1,c_).value or '').strip().upper()=='AGING ANALYSIS'),None)
            if not c0_: return None
            c1_=c0_
            while c1_+1<=w_.max_column and not str(w_.cell(1,c1_+1).value or '').strip(): c1_+=1
            return c0_,c1_
        ga_,gb_=grp(a_),grp(b_)
        if not ga_ or not gb_ or ga_[1]-ga_[0]!=gb_[1]-gb_[0]: print(f'NOTE: {sn_}: AGING ANALYSIS group not found - without-OEM columns not added to wsa_mrp'); continue
        pk_=pick_take(a_)                                                      # customer picker columns leave the end of the sheet; `status_extras` puts them back last (user 4-Dec-2026 'move AD, AE to AV, AW')
        if pk_: PICK_SAVED[sn_]=pk_
        hu_=lambda w_: next((c_ for c_ in range(1,w_.max_column+1) if str(w_.cell(2,c_).value or '').strip()=='Usage/Day'),None)
        src_=([(hu_(a_),hu_(b_))] if hu_(a_) and hu_(b_) else [])+[(ga_[0]+i_,gb_[0]+i_) for i_ in range(ga_[1]-ga_[0]+1)]   # user 4-Dec-2026 'Usage/Day (without OEM) before column AF' = first column of the without-OEM band
        def keyed(w_):
            d_={}; par_=''
            for r_ in range(3,w_.max_row+1):
                code_=str(w_.cell(r_,2).value or '').strip(); par_=code_ or par_
                d_.setdefault((code_ if code_ else par_+'|sub',str(w_.cell(r_,3).value or '').strip()),r_)
            return d_
        kb_=keyed(b_); ka_=keyed(a_); w_n=len(src_); at_=a_.max_column+1
        for i_,(cs_,cb_) in enumerate(src_):
            cd_=at_+i_
            a_.column_dimensions[L(cd_)].width=a_.column_dimensions[L(cs_)].width or 11
            for r_ in range(1,a_.max_row+1): a_.cell(r_,cd_)._style=copy.copy(a_.cell(r_,cs_ if r_>1 else ga_[0])._style)
            a_.cell(2,cd_).value=str(a_.cell(2,cs_).value)+' (without OEM)'
            if a_.cell(2,cs_).value=='Usage/Day':
                from openpyxl.comments import Comment
                a_.cell(2,cd_).comment=Comment('Usage/Day of the without-OEM scenario (module plan of USA Lines 1-4 only, no JW stock at the OEM): the same rule as Usage/Day.','4_Status')
            for k_,r_ in ka_.items():
                rb_=kb_.get(k_)
                if rb_ is not None:
                    a_.cell(r_,cd_).value=b_.cell(rb_,cb_).value; a_.cell(r_,cd_).number_format=b_.cell(rb_,cb_).number_format; n_+=1
        h_=a_.cell(1,at_); h_.value='AGING - WITHOUT OEM'; a_.merge_cells(start_row=1,start_column=at_,end_row=1,end_column=at_+w_n-1)
        a_.cell(1,ga_[0]).value='AGING - WITH OEM'
        # band headers of 02 + 03 (user 4-Dec-2026 'merge S1 to Y1 and group column when open the output, same for N1 to R1, J1 to M1'): row-1 label merged over its band,
        # band = label column .. the column before the next row-1 label; the band's first column stays visible, the rest is ONE collapsed outline group (like the Usage/Day parts)
        hdr_=[c_ for c_ in range(1,a_.max_column+1) if str(a_.cell(1,c_).value or '').strip()]
        for lab_ in ('STORE · stock','WAREHOUSE · supply','PRODUCTION','AGING - WITHOUT OEM'):
            c0_=next((c_ for c_ in hdr_ if str(a_.cell(1,c_).value).strip()==lab_),None)
            if not c0_: print(f'NOTE: {sn_}: band header {lab_!r} not found - not merged / grouped'); continue
            c1_=min([c_ for c_ in hdr_ if c_>c0_]+[a_.max_column+1])-1
            for m_ in [m_ for m_ in a_.merged_cells.ranges if m_.min_row==1 and m_.min_col==c0_]: a_.unmerge_cells(str(m_))
            for c_ in range(c0_+1,c1_+1): a_.cell(1,c_)._style=copy.copy(a_.cell(1,c0_)._style)
            if c1_>c0_: a_.merge_cells(start_row=1,start_column=c0_,end_row=1,end_column=c1_)
            g0_=c0_+(2 if lab_=='AGING - WITHOUT OEM' and src_[0][0]!=ga_[0] else 1)   # without OEM: Usage/Day + Short from stay visible
            for c_ in range(g0_,c1_+1): cd_=a_.column_dimensions[L(c_)]; cd_.outline_level=1; cd_.hidden=True
            if c1_>=g0_: a_.column_dimensions[L(c1_+1)].collapsed=True; a_.column_dimensions.max_outline=1
    wm_.save(main_f)
    return n_
PICK_SAVED={}        # 4_Status 02 / 03: customer picker groups taken off the sheet by `add_scen_cols`, put back last by `status_extras`
def pick_take(w_, hr=2):
    """Take the customer picker columns (`cust_filter_cols`: 'Customer (filter key)' + 'Show', + 'Customers' list) off a 4_Status sheet when they are its
       LAST columns, so later columns are appended before them (user 4-Dec-2026 'move AD, AE to AV, AW' = picker at the right end). Returns
       (groups, cover column, last row) for `pick_put`; groups = the picker groups (material row + its '↳' sub-rows, customers from the key, cover of
       the material row) = the same `cust_filter_cols` input. None = no picker at the end. Presentation only."""
    hd_={str(w_.cell(hr,c_).value or '').strip():c_ for c_ in range(1,w_.max_column+1)}
    hk=hd_.get('Customer (filter key)'); jn=hd_.get('Item name'); jcv=hd_.get('Days of cover (stock only)')
    if not hk or not jn or not jcv or any(str(w_.cell(hr,c_).value or '').strip() not in ('','Customers') for c_ in range(hk+2,w_.max_column+1)): return None
    hs=hk+1; groups=[]
    for n in range(hr+1,w_.max_row+1):
        if w_.cell(n,hs).value is None: continue
        cu_=[x_ for x_ in str(w_.cell(n,hk).value or '').split('|') if x_]
        if groups and str(w_.cell(n,jn).value or '').lstrip().startswith('\u21b3') and groups[-1][1]==n-1: groups[-1][1]=n
        else: groups.append([n,n,cu_,w_.cell(n,jcv).value])
    for k_ in [k_ for k_ in w_._cells if k_[1]>=hk]: del w_._cells[k_]
    for c_ in range(hk,hk+4):
        if L(c_) in w_.column_dimensions: del w_.column_dimensions[L(c_)]
    w_.data_validations.dataValidation=[d_ for d_ in w_.data_validations.dataValidation if f'{L(hk)}1' not in d_.sqref]
    return ([tuple(g_) for g_ in groups],jcv,max((g_[1] for g_ in groups),default=hr)) if groups else None
def pick_put(w_, pk_, hr=2):
    """Put the customer picker back as the last columns of the sheet (`cust_filter_cols`, same groups / cover / filter Show = 1)."""
    if pk_: cust_filter_cols(w_,hr,pk_[0],pk_[1],w_.max_column+1,pk_[2])
def status_type_sort(w_, pk_, hr=2):
    """4_Status 02 + 03 rows grouped by column A 'Material type': RM first, then PM, then CS (user 4-Dec-2026 'Direct and indirect, column A group by RM first
       then PM then CS'). Stable: inside a type the rows keep their order (risk); a material keeps its '↳' supplier / substitute sub-rows under it. Moves cell
       values, styles, notes, row heights and the Item name merges (C:D); the customer picker (`pk_`, put back after this) gets the new row numbers. Presentation only."""
    jn=next((c_ for c_ in range(1,w_.max_column+1) if str(w_.cell(hr,c_).value or '').strip()=='Item name'),None)
    last=max((r_ for r_ in range(hr+1,w_.max_row+1) if str(w_.cell(r_,2).value or '').strip()),default=hr)
    if not jn or last<=hr+1: return pk_
    grp=[]
    for r_ in range(hr+1,last+1):
        if grp and str(w_.cell(r_,jn).value or '').lstrip().startswith('\u21b3'): grp[-1].append(r_)
        else: grp.append([r_])
    ordr={'RM':0,'PM':1,'CS':2}
    new=[r_ for g_ in sorted(grp,key=lambda g_: ordr.get(str(w_.cell(g_[0],1).value or '').strip(),3)) for r_ in g_]
    mp={o_:n_ for n_,o_ in enumerate(new,hr+1)}
    if all(o_==n_ for o_,n_ in mp.items()): return pk_
    mg=[(m_.min_row,m_.min_col,m_.max_row,m_.max_col) for m_ in w_.merged_cells.ranges if hr<m_.min_row<=last]
    for r1,c1,r2,c2 in mg: w_.unmerge_cells(start_row=r1,start_column=c1,end_row=r2,end_column=c2)
    snap={k_:c_ for k_,c_ in w_._cells.items() if hr<k_[0]<=last}
    dims={r_:(w_.row_dimensions[r_].height,w_.row_dimensions[r_].hidden) for r_ in range(hr+1,last+1)}
    for k_ in snap: del w_._cells[k_]
    for (r_,c_),o_ in snap.items():
        n_=w_.cell(mp[r_],c_); n_._value=o_._value; n_.data_type=o_.data_type; n_._style=o_._style
        if o_.comment: n_.comment=o_.comment
    for r_,(h_,hd_) in dims.items(): w_.row_dimensions[mp[r_]].height=h_; w_.row_dimensions[mp[r_]].hidden=hd_
    for r1,c1,r2,c2 in mg: w_.merge_cells(start_row=mp[r1],start_column=c1,end_row=mp[r1]+r2-r1,end_column=c2)
    if not pk_: return pk_
    return ([(mp.get(a_,a_),mp.get(b_,b_),cu_,v_) for a_,b_,cu_,v_ in pk_[0]],pk_[1],max(mp.get(b_,b_) for _,b_,_,_ in pk_[0]))
STATUS_COL_W=11      # 4_Status Direct + Indirect Materials: every column width (user 4-Dec-2026)
ROP_HEADS=('Transit lead time (days)','Service level (ABC x XYZ class)','Safety stock (days of cover)','Reorder point (ROP)','Open PO (not shipped, PPC PR_PO)',
           'Inventory position (stock + in transit + open PO)','Order by','Order qty','Order qty cover (days)',
           'Order by (proposal)','Order qty (proposal)')
ROP_NOTES={'Transit lead time (days)':'Transit lead time of the material = every day threshold (Settings TRANSIT LEAD TIME > lead time log median > fallback 49 RM / 14 CS-PM).',
           'Service level (ABC x XYZ class)':'Class from ABC (value) x XYZ (weekly demand variation), PM for packaging; service level % = Settings SAFETY STOCK table; z = normal value of that %.',
           'Safety stock (days of cover)':'Safety stock / Usage/Day (unrounded) = days of usage the safety stock covers (user 4-Dec-2026). Safety stock = z x SQRT(lead time x daily-usage std^2 + Usage/Day^2 x lead-time std^2) - `ss_rop`, the same quantity as 1_MRP MRP Daily row Safety stock.',
           'Reorder point (ROP)':'Usage/Day x lead time + safety stock (`ss_rop`). Usage/Day = the unrounded value of the Usage/Day column.',
           'Open PO (not shipped, PPC PR_PO)':'PPC PR_PO PO lines not shipped yet with a delivery date (net of SAP GR + MIS In Transit; a supplier no customer may use is left out).',
           'Inventory position (stock + in transit + open PO)':'Stock the shortage dates use + MIS in transit + open PO (supply no customer may use is not counted).',
           'Order by':'Inventory position <= reorder point: today (order now). Else today + (inventory position - reorder point) / Usage/Day = the day the position reaches the reorder point.',
           'Order qty':'Order-up-to level - inventory position on the order date; order-up-to = reorder point + Usage/Day x lead time (ROP_ORDER_LT_X). Order now = ROP + Usage/Day x lead time - position; later = Usage/Day x lead time; then rounded UP to whole weeks of Usage/Day (cover = multiple of 7 days). No MOQ / pack size.',
           'Order qty cover (days)':'Order qty / Usage/Day (unrounded) = days of usage the Order qty covers; always a multiple of 7 (ORDER_COVER_STEP): the Order qty is rounded UP to whole weeks of Usage/Day.',
           'Order by (proposal)':f'Scenario: the same order-up-to level, ordered in lots of {ROP_ORDER_COVER_DAYS} days of usage. Order when the inventory position falls to order-up-to - Usage/Day x {ROP_ORDER_COVER_DAYS} (= reorder point + Usage/Day x (lead time - {ROP_ORDER_COVER_DAYS})): today if it is already there, else today + (position - that level) / Usage/Day. Earlier than Order by when the lead time is over {ROP_ORDER_COVER_DAYS} days.',
           'Order qty (proposal)':f'Scenario: Usage/Day x {ROP_ORDER_COVER_DAYS}, rounded up = always {ROP_ORDER_COVER_DAYS} days of cover (ROP_ORDER_COVER_DAYS). A position far below the reorder point needs more than one lot.'}
def rop_vals(code, need, lt, stock, it, sup=None, subst=None):
    """The REORDER POINT columns of one 4_Status row (user 4-Dec-2026 'I want reorder point in 4_status so that I could know when and what qty to order'):
       safety stock + reorder point = `ss_rop` (the ONE function); inventory position = counted stock + counted in transit + open PO not shipped
       (`prpo_open_po`, dated lines, dead supplier out); order by = the day the position falls to the reorder point at Usage/Day; order qty = up to
       reorder point + Usage/Day x lead time x ROP_ORDER_LT_X, rounded up to whole weeks (ORDER_COVER_STEP, user 5-Dec-2026); cover = order qty / Usage/Day = 7, 14, 21 ... Scenario (user 4-Dec-2026 'keep the exist calc, add 2 more
       column for adjust scenario ... coverage days is always 21 days'): same order-up-to level in lots of Usage/Day x ROP_ORDER_COVER_DAYS, ordered when
       the position falls to order-up-to - one lot. Safety stock shown as days of cover = ss / Usage/Day (user 4-Dec-2026). Returns the 11 values of ROP_HEADS ('-' without a Usage/Day)."""
    d0=pd.Timestamp(ALERT_D0[0] or dt.date.today()).normalize(); L_=tgt_days(lt)
    if not isinstance(need,(int,float)) or isinstance(need,bool) or need<=0: return [L_,'-','-','-','-','-','no demand','-','-','no demand','-']
    sr=ss_rop(code,need,lt)
    po=sum(float(z['qty'] or 0) for z in prpo_open_po([subst or code],sup=sup) if z.get('date') is not None and not z.get('dead'))
    pos=max(0.0,float(stock or 0.0))+float(it or 0.0)+po; upto=sr['rop']+need*L_*ROP_ORDER_LT_X
    if pos<=sr['rop']: when=d0; qty=upto-pos
    else: when=d0+pd.Timedelta(days=int((pos-sr['rop'])//need)); qty=need*L_*ROP_ORDER_LT_X
    wk_=max(1,math.ceil(round(qty/need/ORDER_COVER_STEP,6)))*ORDER_COVER_STEP      # user 5-Dec-2026 'Order qty cover (days) divisible by 7': order qty rounded UP to whole weeks of Usage/Day
    qty=need*wk_
    lot=math.ceil(need*ROP_ORDER_COVER_DAYS); trig=upto-need*ROP_ORDER_COVER_DAYS          # scenario: order one lot when the position falls to order-up-to - one lot
    when_l=d0 if pos<=trig else d0+pd.Timedelta(days=int((pos-trig)//need))
    return [L_,f"{sr['cls']} {sr['sl']:g} % (z {sr['z']:.2f})",round(sr['ss']/need,1),round(sr['rop']),round(po),round(pos),when.to_pydatetime(),math.ceil(qty),
            wk_,when_l.to_pydatetime(),lot]
def status_rop_rows(dms_f):
    """The REORDER POINT values of 4_Status 02 + 03, row by row = {sheet: {row: 8 values}} (`rop_vals`). Runs BEFORE the without-OEM scenario run
       (it overwrites the supplier rows / SS_STATS of the main run); `status_extras` writes them after it. Material row = its ALERT row (counted
       stock / in transit, unrounded Usage/Day), supplier / substitute sub-row = its `vp_subs` / `subst_subs` numbers, 03 = the sheet's own
       stock / in transit / fixed Usage/Day."""
    wb_=ro_book(dms_f); out={}
    for sn_ in (sheet_new('dms','Material Status'),sheet_new('dms','Indirect Materials')):
        if sn_ not in wb_.sheetnames: continue
        rows=[list(r_) for r_ in wb_[sn_].iter_rows(values_only=True)]
        if len(rows)<3: continue
        hd={str(v_ or '').strip():j for j,v_ in enumerate(rows[1])}
        jc,jn,ju,js,ji=(hd.get(k_) for k_ in ('Item code','Item name','Usage/Day','Estimated stock today','In transit'))
        if None in (jc,jn,ju): print(f'NOTE: {sn_}: Item code / Usage/Day column not found - REORDER POINT not added'); continue
        num=lambda r_,j: (r_[j] if j is not None and j<len(r_) and isinstance(r_[j],(int,float)) and not isinstance(r_[j],bool) else 0.0)
        alert_=lambda c_: next((a for a in ALERT_ROWS if str(a.get('code') or '').strip().upper()==c_ and not a.get('where') and not a.get('sup_row')),None)
        d_=out.setdefault(sn_,{}); par=None
        for i_,r_ in enumerate(rows[2:],3):
            code=' '.join(str(r_[jc] or '').split()).upper(); nm=str(r_[jn] or '')
            if not code: continue
            if not nm.lstrip().startswith('↳'):
                par=code; a_=alert_(code) if sn_==sheet_new('dms','Material Status') else None
                d_[i_]=(rop_vals(code,a_.get('need'),a_.get('lt'),a_.get('stock'),a_.get('tr_tot')) if a_ is not None else
                        rop_vals(code,num(r_,ju) or None,LT_BY_CODE.get(code) or LEAD_TIME_CSPM,num(r_,js),num(r_,ji)))
            elif par:
                a_=alert_(par)
                sb=next((x_ for x_ in (vp_subs(a_)+subst_subs(a_) if a_ else []) if ' '.join(vp_sub_name(x_).split())==' '.join(nm.split())),None)
                if sb is None: d_[i_]=['-']*len(ROP_HEADS)
                elif sb.get('nc'): d_[i_]=[tgt_days(sb.get('lt'))]+['-']*5+['not counted: no customer may use this vendor','-','-','-','-']
                elif sb.get('sub'): d_[i_]=rop_vals(sb['sub'],sb.get('need'),sb.get('lt'),(sb.get('ev') or {}).get('stock'),(sb.get('ev') or {}).get('tr_tot'),subst=sb['sub'])
                else: d_[i_]=rop_vals(par,sb.get('need'),sb.get('lt'),sb.get('st'),sb.get('it'),sup=sb.get('sup'))
    return out
def usage_sheet(wb_, usage):
    """4_Status sheet 'Usage per module' (user 4-Dec-2026, = sheet '2 Usage per module' of the BOM analysis): one row per material, one column per customer
       = usage per module in the BOM unit (blank = the customer does not use it, grey), then count / used by / not used by / same qty? / min / max / source. Green = same code and qty
       for every customer, yellow = same code, qty differs or only some customers, red = one customer. Values of `usage_per_module_table`, no new number."""
    import copy
    cols,rows=usage
    n_=sheet_new('dms','Usage per module')
    if n_ in wb_.sheetnames: del wb_[n_]
    w_=wb_.create_sheet(n_); lab_=list(cols); nc_=len(lab_); j0_=6
    heads=['Category','Group','Material code','Description','Unit']+lab_+['Customers using it (count)','Used by','Not used by','Who uses this code? / qty the same?','Min','Max','Source']
    for j_,h_ in enumerate(heads,1):
        c_=w_.cell(1,j_,h_); c_.font=Font(name='Calibri',size=9,bold=True,color='FFFFFF'); c_.fill=PatternFill('solid',fgColor='1F2937'); c_.alignment=Alignment(wrap_text=True,vertical='center',horizontal='center' if j_>=j0_ and j_<j0_+nc_ else None)
    w_.row_dimensions[1].height=36
    FG={'g':'D1FAE5','y':'FEF3C7','r':'FEE2E2'}; GREY=PatternFill('solid',fgColor='F3F4F6')
    cat_o={'Raw Material':0,'Packaging':1,'Consumables':2}
    for r_,x_ in enumerate(sorted(rows,key=lambda x_:(cat_o.get(x_['cat'],9),x_['cat'],str(x_['group']),x_['code'])),2):
        q_=x_['q']; used=[l_ for l_ in lab_ if l_ in q_]; unused=[l_ for l_ in lab_ if l_ not in q_]; vs=[q_[l_] for l_ in used]
        same=max(vs)-min(vs)<=1e-9*max(1.0,max(vs))
        if len(used)==1: how='ONE customer column only'; k='r'
        elif not unused: how='ALL customers, same qty' if same else 'ALL customers, DIFFERENT qty'; k='g' if same else 'y'
        else: how=f'SOME customers ({len(used)} of {nc_}), same qty' if same else f'SOME customers ({len(used)} of {nc_}), DIFFERENT qty'; k='y' if same else 'r'
        vals=[x_['cat'],x_['group'] or None,x_['code'],x_['name'],x_['uom']]+[q_.get(l_) for l_ in lab_]+[len(used),', '.join(used),', '.join(unused) or None,how,min(vs),max(vs),x_['src']]
        for j_,v_ in enumerate(vals,1):
            c_=w_.cell(r_,j_,v_); c_.font=Font(name='Calibri',size=9)
            if j0_<=j_<j0_+nc_:
                c_.alignment=Alignment(horizontal='center')
                if v_ is None: c_.fill=GREY
                else: c_.number_format='0.######'
            elif j_ in (j0_+nc_+3,): c_.fill=PatternFill('solid',fgColor=FG[k]); c_.alignment=Alignment(wrap_text=True,vertical='top')
    for j_,wd_ in enumerate([12,18,22,38,7]+[11]*nc_+[9,50,50,34,9,9,24],1): w_.column_dimensions[L(j_)].width=wd_
    for j_ in range(j0_+nc_,len(heads)+1):                                    # user 4-Dec-2026 'group column N to T': the summary columns (count .. Source) = ONE collapsed outline group
        cd_=w_.column_dimensions[L(j_)]; cd_.outline_level=1; cd_.hidden=True
    w_.column_dimensions[L(len(heads)+1)].collapsed=True
    w_.freeze_panes=w_.cell(2,j0_); w_.auto_filter.ref=f'A1:{L(len(heads))}{max(2,len(rows)+1)}'; w_.sheet_properties.tabColor='E3120B'
    bom_=sheet_new('dms','BOM'); ind_=sheet_new('dms','Indirect Materials')       # user 5-Dec-2026 'Usage per module move next to sheet bom and sheet tab color same as bom': tab right after BOM, BOM's tab colour (was after Indirect Materials, 4-Dec-2026)
    if bom_ in wb_.sheetnames:
        if wb_[bom_].sheet_properties.tabColor is not None: w_.sheet_properties.tabColor=copy.copy(wb_[bom_].sheet_properties.tabColor)
        wb_.move_sheet(w_,offset=wb_.sheetnames.index(bom_)+1-wb_.sheetnames.index(n_))
    elif ind_ in wb_.sheetnames: wb_.move_sheet(w_,offset=wb_.sheetnames.index(ind_)+1-wb_.sheetnames.index(n_))
    return len(rows)
def ungroup_cols(w_):
    """No column outline groups on 4_Status Direct / Indirect Materials / Reorder Point (user 5-Dec-2026 'No need group column in direct indirect and reorder anymore'):
       every group is removed and its columns are shown (a hidden column without a group button could not be opened again). Presentation only."""
    for cd_ in w_.column_dimensions.values(): cd_.outline_level=0; cd_.hidden=False; cd_.collapsed=False
    w_.column_dimensions.max_outline=0
ROP_KEEP=18       # 'Reorder Point' sheet keeps columns A:R of 02 / 03 (user 5-Dec-2026) + the REORDER POINT band (ROP_HEADS, was AI:AS)
def rop_band_take(w_, at_, n_):
    """Cut the REORDER POINT band (columns at_ .. at_+n_-1, all rows) off a 4_Status sheet; returns {(row, k): (value, style, note)} (k = 0..n_-1) for `rop_sheet`."""
    import copy
    st={}
    if any(r_.min_row==1 and r_.min_col==at_ for r_ in w_.merged_cells.ranges): w_.unmerge_cells(start_row=1,start_column=at_,end_row=1,end_column=at_+n_-1)
    for (r_,j_),c_ in list(w_._cells.items()):
        if at_<=j_<at_+n_:
            st[(r_,j_-at_)]=(c_._value,copy.copy(c_._style),c_.comment.text if c_.comment else None); del w_._cells[(r_,j_)]
    for j_ in range(at_,at_+n_):
        if L(j_) in w_.column_dimensions: del w_.column_dimensions[L(j_)]
    return st
def rop_sheet(wb_, band_):
    """4_Status sheet 'Reorder Point' (user 5-Dec-2026 'create new sheet Reorder Point, combines indirect and direct sheet, keep columns A to R and AI to AS'):
       Direct Materials + Indirect Materials rows in ONE list = columns A:R of the sheet (matched by header name) + the REORDER POINT band (`rop_vals`
       values, cut off 02 / 03 by `rop_band_take`). Rows grouped RM, PM, CS (a material keeps its sub-rows). Presentation only, no new number."""
    import copy
    from openpyxl.comments import Comment
    from openpyxl.cell.cell import MergedCell
    srcs=[(sn_,wb_[sn_]) for sn_ in (sheet_new('dms','Material Status'),sheet_new('dms','Indirect Materials')) if sn_ in wb_.sheetnames and band_.get(sn_)]
    if not srcs: return 0
    nb=len(ROP_HEADS); mname,mw=srcs[0]; NJ=ROP_KEEP+nb
    heads=[str(mw.cell(2,j_).value or '').strip() for j_ in range(1,ROP_KEEP+1)]
    d=wb_.create_sheet(sheet_new('dms','Reorder Point'),index=max(wb_.sheetnames.index(sn_) for sn_,_ in srcs)+1)
    def put(r_,j_,c_,band=None):                                                    # copy value / style / note of source cell c_ (or band tuple) to d(r_, j_)
        if band is not None: v_,sty,note=band
        elif c_ is None: return
        else: v_=None if isinstance(c_,MergedCell) else c_._value; sty=copy.copy(c_._style); note=c_.comment.text if c_.comment else None
        n_=d.cell(r_,j_); n_.value=v_                                          # setter = right data type (text / number / date / formula)
        n_._style=sty
        if note: n_.comment=Comment(note,'4_Status'); n_.comment.width=320; n_.comment.height=120
    for j_ in range(1,ROP_KEEP+1):
        for r_ in (1,2): put(r_,j_,mw._cells.get((r_,j_)))
    for k_ in range(nb):
        for r_ in (1,2):
            if (r_,k_) in band_[mname]: put(r_,ROP_KEEP+1+k_,None,band_[mname][(r_,k_)])
    for rg_ in mw.merged_cells.ranges:                                                # band labels of row 1 (STORE .. AGING)
        if rg_.min_row==1 and rg_.max_col<=ROP_KEEP: d.merge_cells(start_row=1,start_column=rg_.min_col,end_row=1,end_column=rg_.max_col)
    d.merge_cells(start_row=1,start_column=ROP_KEEP+1,end_row=1,end_column=NJ)
    grp=[]                                                                           # (type, sheet, source rows) one material + its '↳' sub-rows
    for sn_,w_ in srcs:
        hs={str(w_.cell(2,j_).value or '').strip():j_ for j_ in range(1,w_.max_column+1)}
        jn=hs.get('Item name'); rows=sorted({r_ for (r_,_) in band_[sn_] if r_>=3})
        for r_ in rows:
            if grp and grp[-1][1] is w_ and str(w_.cell(r_,jn).value or '').lstrip().startswith('\u21b3'): grp[-1][3].append(r_)
            else: grp.append([str(w_.cell(r_,1).value or '').strip(),w_,hs,[r_]])
    ordr={'RM':0,'PM':1,'CS':2}; grp.sort(key=lambda g_: ordr.get(g_[0],3))
    r_new=2; rmap={}
    for _,w_,hs,rows in grp:
        for r_ in rows:
            r_new+=1; rmap[(id(w_),r_)]=r_new
            for j_,h_ in enumerate(heads,1):
                js=hs.get(h_) if w_ is not mw else j_
                if js: put(r_new,j_,w_._cells.get((r_,js)))
            for k_ in range(nb):
                if (r_,k_) in band_[w_.title]: put(r_new,ROP_KEEP+1+k_,None,band_[w_.title][(r_,k_)])
            if w_.row_dimensions[r_].height: d.row_dimensions[r_new].height=w_.row_dimensions[r_].height
    for sn_,w_ in srcs:                                                              # item name merge C:D of the data rows
        for rg_ in w_.merged_cells.ranges:
            if rg_.min_row>=3 and rg_.max_col<=ROP_KEEP and (id(w_),rg_.min_row) in rmap:
                r2=rmap[(id(w_),rg_.min_row)]; d.merge_cells(start_row=r2,start_column=rg_.min_col,end_row=r2,end_column=rg_.max_col)
    for j_ in range(1,NJ+1): d.column_dimensions[L(j_)].width=STATUS_COL_W
    ungroup_cols(d)                                                                  # no column groups (user 5-Dec-2026)
    ln_=max([math.ceil(len(str(d.cell(2,j_).value or ''))/(STATUS_COL_W-1)) for j_ in range(1,NJ+1)]+[2])
    d.row_dimensions[2].height=max(mw.row_dimensions[2].height or 0,12*ln_)
    if mw.row_dimensions[1].height: d.row_dimensions[1].height=mw.row_dimensions[1].height
    d.freeze_panes=mw.freeze_panes; d.auto_filter.ref=f'A2:{L(NJ)}{max(3,r_new)}'; d.sheet_properties.tabColor='E3120B'
    d.sheet_view.showGridLines=mw.sheet_view.showGridLines; d.sheet_view.zoomScale=mw.sheet_view.zoomScale
    return r_new-2
def status_extras(dms_f, mrp_f, rop, usage=None):
    """Last step of 4_Status (user 4-Dec-2026), after the without-OEM columns: (1) 02 + 03: columns F:H (Line, Category, Item Category) = ONE
       collapsed outline group; (2) 02 + 03: band 'REORDER POINT · when / what to order' at the right end (`ROP_HEADS`, values of `status_rop_rows`,
       header notes = `ROP_NOTES`, row-1 look of 'AGING - WITHOUT OEM'), then every column width STATUS_COL_W; (3) 1_MRP sheets 16 'Module Plan' + 21 'ALERT Plan lines' (= 'Lines Plan', rows 1-3 left out) + 09 'MRP Daily' + 17 'BOM' copied in as they are. Presentation of `ss_rop`, no new rule."""
    import copy, io
    from openpyxl.comments import Comment
    wb_=load_workbook(dms_f); n_=0; band_={}
    for sn_ in (sheet_new('dms','Material Status'),sheet_new('dms','Indirect Materials')):
        if sn_ not in wb_.sheetnames: continue
        w_=wb_[sn_]
        if str(w_.cell(2,1).value or '').strip()=='Sr.':                       # user 4-Dec-2026 'replace column A by a column I can filter RM / PM / CS': column A = material type (`_heat_grp` = the ONE RM / PM / CS rule), supplier / substitute sub-rows too (so the filter keeps them)
            w_.cell(2,1).value='Material type'; w_.cell(2,1).comment=Comment('RM = RAW MATERIALS, PM = PACKAGING MATERIALS, CS = CONSUMABLES (same rule as the BOM Dashboard groups: PPC Count Item, consumables list). Filter this column.','4_Status')
            for r_ in range(3,w_.max_row+1):
                cd_=str(w_.cell(r_,2).value or '').strip()
                if cd_: w_.cell(r_,1).value=('RM','PM','CS')[_heat_grp({'code':cd_})]; w_.cell(r_,1).alignment=Alignment(horizontal='center')
        pk_=pick_take(w_) or PICK_SAVED.pop(sn_,None)                         # customer picker = the LAST 2 columns (user 4-Dec-2026 'move AD, AE to AV, AW'), after the REORDER POINT band
        vals=(rop or {}).get(sn_)
        if not vals: pick_put(w_,status_type_sort(w_,pk_)); ungroup_cols(w_); continue
        at_=w_.max_column+1; src_=at_-1
        for i_,h_ in enumerate(ROP_HEADS):
            j_=at_+i_
            for r_ in range(1,w_.max_row+1): w_.cell(r_,j_)._style=copy.copy(w_.cell(r_,src_)._style)
            c_=w_.cell(2,j_,h_); c_.comment=Comment(ROP_NOTES[h_],'4_Status'); c_.comment.width=320; c_.comment.height=120
        ag_=next((c_ for c_ in range(1,at_) if str(w_.cell(1,c_).value or '').strip()=='AGING - WITHOUT OEM'),None)
        for j_ in range(at_,at_+len(ROP_HEADS)):                             # band header = the look of 'AGING - WITHOUT OEM' (user 4-Dec-2026)
            if ag_: w_.cell(1,j_)._style=copy.copy(w_.cell(1,ag_)._style)
        w_.cell(1,at_).value='REORDER POINT · when / what to order'; w_.merge_cells(start_row=1,start_column=at_,end_row=1,end_column=at_+len(ROP_HEADS)-1)
        for r_,v_ in vals.items():
            for i_,x_ in enumerate(v_):
                c_=w_.cell(r_,at_+i_,x_); c_.number_format='dd-mmm-yy' if ROP_HEADS[i_].startswith('Order by') else ('0' if ROP_HEADS[i_]=='Order qty cover (days)' else '0.0' if ROP_HEADS[i_]=='Safety stock (days of cover)' else ('#,##0' if isinstance(x_,(int,float)) else 'General'))
            for k_ in (6,9):                                                   # Order by + Order by (proposal): today = red bold (order now)
                if isinstance(v_[k_],dt.datetime) and v_[k_].date()<=dt.date.today(): w_.cell(r_,at_+k_).font=Font(name='Calibri',size=9,bold=True,color='C00000')
            n_+=1
        pk_=status_type_sort(w_,pk_)
        band_[sn_]=rop_band_take(w_,at_,len(ROP_HEADS))                      # user 5-Dec-2026 'Reorder Point sheet, keep A:R + AI:AS, remove AI:AS from direct + indirect': the band leaves 02 / 03 (it is built on the 'Reorder Point' sheet below)
        if w_.auto_filter.ref: w_.auto_filter.ref=re.sub(r':[A-Z]+(\d+)$',lambda m_: ':'+L(at_-1)+m_.group(1),w_.auto_filter.ref)
        pick_put(w_,pk_)
        for j_ in range(1,w_.max_column+1): w_.column_dimensions[L(j_)].width=STATUS_COL_W
        ungroup_cols(w_)     # every column the same width (user 4-Dec-2026 'all column same width size 11')
        ln_=max([math.ceil(len(str(w_.cell(2,j_).value or ''))/(STATUS_COL_W-1)) for j_ in range(1,w_.max_column+1)]+[2])
        w_.row_dimensions[2].height=max(w_.row_dimensions[2].height or 0,12*ln_)               # header row tall enough for the wrapped names at that width
    try: rop_sheet(wb_,band_)
    except Exception as ex_: import traceback; traceback.print_exc(); print(f'WARNING: wsa_mrp Reorder Point sheet not added ({type(ex_).__name__}: {ex_})')
    try:                                                                      # 1_MRP sheets 16 + 21, values and look as they are
        with open(mrp_f,'rb') as h_: wm_=load_workbook(io.BytesIO(h_.read()))
        for o_ in ('BOM','Module Plan','ALERT Plan lines','MRP Daily'):    # user 4-Dec-2026 'move sheet BOM before sheet Module Plan'   # + '09 Daily' (user 4-Dec-2026 '4_status, i want sheet 09 from mrp') + '17 BOM' (user 4-Dec-2026 'want sheet bom from 1_mrp')
            s_=sheet_new('mrp',o_)
            if s_ not in wm_.sheetnames: print(f'NOTE: 1_MRP sheet {s_} not found - not copied to wsa_mrp'); continue
            n_o=sheet_new('dms',o_)                                         # runs after finalize_sheet_names: the final 4_Status name ('Lines Plan')
            if n_o in wb_.sheetnames: del wb_[n_o]
            k_=3 if o_=='ALERT Plan lines' else 2                      # user 4-Dec-2026: 'Lines Plan' without rows 1-3 (title, note, blank) = header in row 1; BOM / Module Plan / MRP Daily without rows 1-2 (user 4-Dec-2026 'delete row 1,2')
            up_=lambda a_: re.sub(r'([A-Z]+)(\d+)',lambda m_: m_.group(1)+str(max(1,int(m_.group(2))-k_)),a_)
            d_=wb_.create_sheet(n_o); _copy_sheet_to(wm_[s_],d_,k_)
            if wm_[s_].freeze_panes: d_.freeze_panes=up_(wm_[s_].freeze_panes)
            if wm_[s_].auto_filter.ref: d_.auto_filter.ref=up_(wm_[s_].auto_filter.ref)
            for cf_ in wm_[s_].conditional_formatting:                 # colour rules (MRP Daily: Inv. Days red / yellow / green, stock < 0)
                for ru_ in cf_.rules: d_.conditional_formatting.add(up_(str(cf_.sqref)),ru_)
    except Exception as ex_: print(f'NOTE: 1_MRP Module Plan / ALERT Plan lines / MRP Daily / BOM not copied to wsa_mrp ({type(ex_).__name__}: {ex_})')
    if usage and usage[1]:
        try: print(f'wsa_mrp: Usage per module sheet: {usage_sheet(wb_,usage)} materials x {len(usage[0])} customers',flush=True)
        except Exception as ex_: import traceback; traceback.print_exc(); print(f'WARNING: wsa_mrp Usage per module not added ({type(ex_).__name__}: {ex_})')
    wb_.save(dms_f); xlsx_font(dms_f)
    return n_
def make_status_l14(mis, prev):
    """4b_Status_L1-4 (user 2-Dec-2026 "4.status is too complicated due to with and without oem. Splits in 2 outputs, one for only line 1 to 4 ignore JW
       stock at the OEM, and one for all including oem"): the SAME calculation as the main run (build_daily_stock -> build_new_mrp -> 4_Status), run a
       second time with `SCEN_L14` on = module plan of USA Lines 1-4 only + no JW stock at the OEM (`plan_line_ok`, `ppc_plan_sheet`, `build_daily_stock`).
       Runs LAST (it overwrites the run globals, which are put back); its 1_MRP is a temp file that is thrown away. 4_Status (main) = all lines + JW."""
    import tempfile, shutil, io, contextlib
    tmp_=tempfile.mkdtemp(prefix='l14_'); out_=os.path.join(tmp_,outfile_name('mrp','xlsx'))
    keep_=dict(rows=list(ALERT_ROWS),d0=ALERT_D0[0],nodem=list(NODEM_),notes=len(RUN_NOTES),sl=len(SUMMARY_LINES),sw=dict(SWALLOWED)); q0_=_QUIET[0]; buf_=io.StringIO()
    STOCK_EST_MAIN.clear(); STOCK_EST_MAIN.update({k_:dict(v_) for k_,v_ in STOCK_EST.items()}); SCEN_L14[0]=True; _QUIET[0]=True
    try:
        with contextlib.redirect_stdout(buf_):
            ADDED_MATS.clear()                                       # the first resolve_substitutes of the main run saw none (it fills them later in build_daily_stock)
            prepare_mis(mis,USER_MRP,prev); SUBS_ISSUES[:]=resolve_substitutes(mis) if SUBS else []
            ds_=build_daily_stock(mis); attach_suppliers(ds_)
            build_new_mrp(ds_,mis,out_,prev_path=prev,TD=LEAD_TIME_RM,old_mrp=USER_MRP)
        f_=os.path.join(tmp_,outfile_name('dms','xlsx'))
        if not os.path.exists(f_): raise RuntimeError('the scenario run wrote no 4_Status file: '+' | '.join(l_ for l_ in buf_.getvalue().splitlines() if 'NOTE' in l_ or 'ERROR' in l_)[-400:])
        finalize_sheet_names(('dms',f_))
        wb_=load_workbook(f_); lab_='USA Lines 1-4 only: OEM plan and JW stock at the OEM are NOT counted (4_Status = all lines + JW)'      # the scenario is named on every sheet
        for w_ in wb_.worksheets:
            c_=w_['A1']; c_.value=('MATERIAL  ·  '+lab_) if str(c_.value or '')=='MATERIAL' else lab_; c_.font=Font(name='Calibri',size=10,bold=True,color='E3120B'); c_.alignment=Alignment(horizontal='left',vertical='center',wrap_text=False)
        wb_.save(f_)                                                                 # temp file only: NO 4b_Status output (user 4-Dec-2026 'no need 4b_ output file anymore')
        add_scen_cols(os.path.join(out_dir(),outfile_name('dms','xlsx')),f_)      # 4_Status also shows the without-OEM aging columns
        n_=sum(1 for r_ in ALERT_ROWS if not r_.get('sup_row'))
    finally:
        SCEN_L14[0]=False; STOCK_EST_MAIN.clear(); _QUIET[0]=q0_; ALERT_ROWS[:]=keep_['rows']; ALERT_D0[0]=keep_['d0']; NODEM_[:]=keep_['nodem']; del RUN_NOTES[keep_['notes']:]
        del SUMMARY_LINES[keep_['sl']:]; SWALLOWED.clear(); SWALLOWED.update(keep_['sw'])
        shutil.rmtree(tmp_,ignore_errors=True)
    return n_
if __name__=='__main__':
    t0=time.time()
    run_input_check()       # INPUT CHECK first (src/02b): one report; ERROR = run stops, --check-only = only this
    # ---------- ONE RUN (4-Dec-2026, WSA frozen step 4): every number from MIS, the PPC workbook and Settings. No WSA file, no aligned copy, no second step. ----------
    # Settings FIRST: every rule (targets, line thresholds, lead limits ...) is fixed before anything is calculated.
    if not MIS: die('No MIS RM Dashboard found (needs the sheets MB52 and Standard BOM) in the folder - nothing can be calculated without it.')
    MRP_DAILY_OUT=os.path.join(out_dir(),outfile_name('mrp','xlsx'))       # safe save: the staging folder (commit_outputs moves it in)
    _prevs=sorted([os.path.join(OUTDIR,n_) for n_ in os.listdir(OUTDIR) if re.match(out_rx('mrp')+'_',n_) and n_.endswith('.xlsx') and not n_.startswith('~$')],key=os.path.getmtime)
    _today_mrp=os.path.join(OUTDIR,outfile_name('mrp','xlsx'))
    PREV_MRP=_today_mrp if os.path.exists(_today_mrp) else (_prevs[-1] if _prevs else None)
    SETTINGS_SRC[0]=read_settings([USER_MRP,PREV_MRP])
    ETD_FLAGS[2]=(f'SHIPS WITHIN {ETD_SOON} DAYS',)+ETD_FLAGS[2][1:]; ALERT_CLS[3]=(ALERT_CLS[3][0],ALERT_CLS[3][1],ALERT_CLS[3][2],f'falls below its lead time within {HZW()} - expedite / order before the date')   # texts follow the Settings numbers
    print(f'Settings read from {os.path.basename(SETTINGS_SRC[0])}' if SETTINGS_SRC[0] else 'NOTE: no Settings sheet found (PPC workbook, MRP.xlsx or last 1_MRP) - script defaults used',
          f'- every day threshold = the material transit lead time (Settings TRANSIT LEAD TIME, else lead time log (MIS receipts, 2+), else RM {LEAD_TIME_RM} / packaging {LEAD_TIME_CSPM} days)')
    OUT=os.path.join(out_dir(),outfile_name('inb','xlsx'))              # 3_Inbound (written in the staging folder)
    try:
        outn=MRP_DAILY_OUT; prev=PREV_MRP
        prepare_mis(MIS,USER_MRP,prev)                             # MIS without Total Plan Req / Daily Dashboard: rebuilt from your plan + Standard BOM
        SUBS_ISSUES[:]=resolve_substitutes(MIS) if SUBS else []
        MIS_PATH_[0]=MIS; DSn=build_daily_stock(MIS); attach_suppliers(DSn)
        rn=build_new_mrp(DSn,MIS,outn,prev_path=prev,TD=LEAD_TIME_RM,old_mrp=USER_MRP)
        try:
            om_=materials_calc(CAP[0]); write_inbound(OUT,om_,CAP[0].get('ppc'))
            nb_=sum(1 for x in om_ if x['per']['pi'] or x['per']['pd'])
            print(f"Inbound 'Materials': {len(om_)} materials calculated the planning-sheet way ({nb_} go below zero; periods on 'Below zero')")
        except Exception as ex_: stop_run('writing 3_Inbound (Materials / Below zero / PPC In Transit)',ex_,file=OUT)
        if ALERT_ROWS or ALERT_D0[0] is not None:            # the ETD alert sheet (Inbound copy of the 1_MRP sheet)
            try: add_alert_inbound(OUT,ALERT_ROWS,ALERT_D0[0])
            except Exception as ex_: print(f'NOTE: ETD alert sheet not added to the Inbound file ({type(ex_).__name__}: {ex_})')
        print(f"NEW MRP saved: {outn} - {rn['crit']} critical, {rn['risk']} at risk, {rn['watch']} watch, {rn['ok']} OK, {rn['nodem']} no demand; "
              f"Check: {rn['check'].get('High',0)} high issues; CS / PM: {rn['cs']} components from {rn['bom_rows']} BOM rows"
              +(f" (BOM taken from {os.path.basename(PPC_SRC[0]) if PPC_SRC[0] else os.path.basename(rn['bom_src'])})" if rn['bom_src'] else ' - no BOM yet: fill the BOM sheet'))
        finalize_sheet_names(('inb',OUT),('mrp',outn),('dms',os.path.join(os.path.dirname(os.path.abspath(outn)),outfile_name('dms','xlsx'))))    # the three files are final: numbered sheets (before the email names 4_Status)
        try:                                                     # the daily email to top management (user, Nov 2026)
            dir_=os.path.dirname(os.path.abspath(outn)); dms_=os.path.join(dir_,outfile_name('dms','xlsx'))
            write_daily_email(ALERT_ROWS,ALERT_D0[0],dir_,dms=dms_ if os.path.exists(dms_) else None)
        except Exception as ex_: import traceback; traceback.print_exc(); print(f'NOTE: daily email not written ({type(ex_).__name__}: {ex_})')
        try: write_material_daily_update(ALERT_ROWS,ALERT_D0[0],os.path.dirname(os.path.abspath(outn)))     # 5_Web (+ 'Review' tab = old 8_Review, user 29-Nov-2026)
        except Exception as ex_: print(f'NOTE: Material Daily Update not written ({type(ex_).__name__}: {ex_})')
        WSA_BUILT[0]=None
        try: WSA_BUILT[0]=write_wsa_output()                    # 2_WSA (user 4-Dec-2026): the WSA file is read ONLY here, after the main outputs; BEFORE 4b_Status_L1-4 (its scenario run overwrites CAP[0])
        except SystemExit: raise
        except Exception as ex_: stop_run('building 2_WSA from your WSA file',ex_,file=WSA_FILE[0])
        ROP_ROWS={}; USAGE_PM=None
        try: USAGE_PM=usage_per_module_table()                                 # BEFORE the scenario run (user 4-Dec-2026 'usage per module' sheet)
        except Exception as ex_: import traceback; traceback.print_exc(); print(f'WARNING: wsa_mrp Usage per module not calculated ({type(ex_).__name__}: {ex_})')
        try: ROP_ROWS=status_rop_rows(os.path.join(out_dir(),outfile_name('dms','xlsx')))      # BEFORE the scenario run (it overwrites the supplier rows / SS_STATS)
        except Exception as ex_: import traceback; traceback.print_exc(); print(f'WARNING: wsa_mrp reorder point not calculated ({type(ex_).__name__}: {ex_})')
        try: print(f'without-OEM scenario (USA Lines 1-4 only, no JW stock at the OEM) added to wsa_mrp: {make_status_l14(MIS,prev)} ALERT rows',flush=True)                      # 4b_Status_L1-4: the same run for USA Lines 1-4 without JW stock at the OEM (user 2-Dec-2026)
        except Exception as ex_: import traceback; traceback.print_exc(); print(f'WARNING: without-OEM columns not added to wsa_mrp ({type(ex_).__name__}: {ex_})')
        try: print(f"wsa_mrp: REORDER POINT on {status_extras(os.path.join(out_dir(),outfile_name('dms','xlsx')),outn,ROP_ROWS,USAGE_PM)} rows, F:H grouped, + 1_MRP Module Plan / Lines Plan / MRP Daily / BOM",flush=True)   # user 4-Dec-2026
        except Exception as ex_: import traceback; traceback.print_exc(); print(f'WARNING: wsa_mrp reorder point / extra sheets not added ({type(ex_).__name__}: {ex_})')
    except PermissionError as ex_:                               # outputs are written in the staging folder: a lock here is an input / temp file
        print(f'ERROR building 1_MRP: a file was locked ({ex_}) - close it and run again. No output file was changed.')
    except SystemExit: raise
    except Exception as ex_:                     # never leave half-built files
        import traceback
        tb_=traceback.extract_tb(ex_.__traceback__)[-1]
        print(f'ERROR building 1_MRP: {type(ex_).__name__}: {ex_} (line {tb_.lineno}, {tb_.name}). No output file was changed (the previous set is kept).')
    print(f'Run took {time.time()-t0:.0f} s',flush=True)
    _ERRS=lambda: [m_ for m_ in RUN_NOTES if m_.startswith('ERROR')]
    if not _ERRS() and commit_outputs(['inb','mrp']+(['wsa'] if WSA_BUILT[0] else [])): lt_log_save()   # lead time log only after a good save   # safe save: all new files checked, previous set -> backup, new set in
    run_summary('1_MRP + Inbound',extra=[f"Materials with no demand (no status / action): {', '.join(c_+' '+n_[:20] for c_,n_,w_ in NODEM_)}"] if NODEM_ else [])
    if _ERRS(): sys.exit(1)        # an ERROR above = this run is not complete (exit code 1 for a scheduled run)
