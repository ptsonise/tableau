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
        if not ga_ or not gb_ or ga_[1]-ga_[0]!=gb_[1]-gb_[0]: print(f'NOTE: {sn_}: AGING ANALYSIS group not found - without-OEM columns not added to 4_Status'); continue
        def keyed(w_):
            d_={}; par_=''
            for r_ in range(3,w_.max_row+1):
                code_=str(w_.cell(r_,2).value or '').strip(); par_=code_ or par_
                d_.setdefault((code_ if code_ else par_+'|sub',str(w_.cell(r_,3).value or '').strip()),r_)
            return d_
        kb_=keyed(b_); ka_=keyed(a_); w_n=ga_[1]-ga_[0]+1; at_=a_.max_column+1
        for i_ in range(w_n):
            cs_=ga_[0]+i_; cd_=at_+i_
            a_.column_dimensions[L(cd_)].width=a_.column_dimensions[L(cs_)].width or 11
            for r_ in range(1,a_.max_row+1): a_.cell(r_,cd_)._style=copy.copy(a_.cell(r_,cs_)._style)
            a_.cell(2,cd_).value=str(a_.cell(2,cs_).value)+' (without OEM)'
            for k_,r_ in ka_.items():
                rb_=kb_.get(k_)
                if rb_ is not None:
                    a_.cell(r_,cd_).value=b_.cell(rb_,gb_[0]+i_).value; a_.cell(r_,cd_).number_format=b_.cell(rb_,gb_[0]+i_).number_format; n_+=1
        h_=a_.cell(1,at_); h_.value='AGING ANALYSIS - WITHOUT OEM (USA Lines 1-4, no JW)'; a_.merge_cells(start_row=1,start_column=at_,end_row=1,end_column=at_+w_n-1)
    wm_.save(main_f)
    return n_
def make_status_l14(mis, bw, prev):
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
            ds_=build_daily_stock(mis); attach_wsa(ds_)
            build_new_mrp(ds_,bw,mis,out_,prev_path=prev,TD=LEAD_TIME_RM,old_mrp=USER_MRP)
        f_=os.path.join(tmp_,outfile_name('dms','xlsx'))
        if not os.path.exists(f_): raise RuntimeError('the scenario run wrote no 4_Status file: '+' | '.join(l_ for l_ in buf_.getvalue().splitlines() if 'NOTE' in l_ or 'ERROR' in l_)[-400:])
        finalize_sheet_names(('dms',f_))
        wb_=load_workbook(f_); lab_='USA Lines 1-4 only: OEM plan and JW stock at the OEM are NOT counted (4_Status = all lines + JW)'      # the scenario is named on every sheet
        for w_ in wb_.worksheets:
            c_=w_['A1']; c_.value=('MATERIAL  ·  '+lab_) if str(c_.value or '')=='MATERIAL' else lab_; c_.font=Font(name='Calibri',size=10,bold=True,color='E3120B'); c_.alignment=Alignment(horizontal='left',vertical='center',wrap_text=False)
        wb_.save(f_); shutil.move(f_,os.path.join(out_dir(),outfile_name('dms4','xlsx')))
        add_scen_cols(os.path.join(out_dir(),outfile_name('dms','xlsx')),os.path.join(out_dir(),outfile_name('dms4','xlsx')))      # 4_Status also shows the without-OEM aging columns
        n_=sum(1 for r_ in ALERT_ROWS if not r_.get('sup_row'))
    finally:
        SCEN_L14[0]=False; STOCK_EST_MAIN.clear(); _QUIET[0]=q0_; ALERT_ROWS[:]=keep_['rows']; ALERT_D0[0]=keep_['d0']; NODEM_[:]=keep_['nodem']; del RUN_NOTES[keep_['notes']:]
        del SUMMARY_LINES[keep_['sl']:]; SWALLOWED.clear(); SWALLOWED.update(keep_['sw'])
        shutil.rmtree(tmp_,ignore_errors=True)
    return n_
if __name__=='__main__':
    t0=time.time()
    run_input_check()       # INPUT CHECK first (src/02b): one report; ERROR = run stops, --check-only = only this
    # ---------- Settings FIRST: every rule (targets, line thresholds, lead limits ...) is fixed before anything is calculated,
    #            so the Inbound file and 1_MRP use the same values. Your PPC workbook Settings (else MRP.xlsx) first, else the last 1_MRP. ----------
    MRP_DAILY_OUT=os.path.join(out_dir(),outfile_name('mrp','xlsx'))       # safe save: the staging folder (commit_outputs moves it in)
    if ALIGN_WSA and (not MIS or NO_MRP):
        print('NOTE: the WSA planning columns were not rebuilt - that needs the MIS RM Dashboard in the folder'+(' and no --no-mrp' if NO_MRP else ''))
        ALIGN_WSA=False
    if ALIGN_WSA:      # step 1 only calculates (outputs to a temporary folder), step 2 = normal run on the aligned WSA file
        import tempfile, shutil, subprocess
        ALIGN_MODE[0]=True; _ALIGN_TMP=tempfile.mkdtemp(prefix='align_wsa_')
        ROWS_CACHE_DIR=tempfile.mkdtemp(prefix='wsa_rows_'); os.environ['WSA_ROWS_CACHE']=ROWS_CACHE_DIR
        SRC_USER=SRC; SRC=os.path.join(_ALIGN_TMP,os.path.basename(SRC_USER)); shutil.copy2(SRC_USER,SRC)   # a copy: the aligned file may replace the file you ran it on
        MRP_DAILY_OUT=os.path.join(_ALIGN_TMP,os.path.basename(MRP_DAILY_OUT)); OUT=os.path.join(_ALIGN_TMP,os.path.basename(OUT))
        print(f'ALIGN WSA - step 1 of 2: rebuilding the planning columns of {os.path.basename(SRC_USER)} from the module plan x BOM and the stock (MB52 / PPC count) - about 20 s ...',flush=True)
        _QUIET[0]=True
    _prevs=sorted([os.path.join(OUTDIR,n_) for n_ in os.listdir(OUTDIR) if re.match(out_rx('mrp')+'_',n_) and n_.endswith('.xlsx') and not n_.startswith('~$')],key=os.path.getmtime)
    _today_mrp=os.path.join(OUTDIR,outfile_name('mrp','xlsx'))
    PREV_MRP=_today_mrp if os.path.exists(_today_mrp) else (_prevs[-1] if _prevs else None)
    SETTINGS_SRC[0]=read_settings([USER_MRP,PREV_MRP])
    ETD_FLAGS[2]=(f'SHIPS WITHIN {ETD_SOON} DAYS',)+ETD_FLAGS[2][1:]; ALERT_CLS[3]=(ALERT_CLS[3][0],ALERT_CLS[3][1],ALERT_CLS[3][2],f'falls below its lead time within {HZW()} - expedite / order before the date')   # texts follow the Settings numbers
    print(f'Settings read from {os.path.basename(SETTINGS_SRC[0])}' if SETTINGS_SRC[0] else 'NOTE: no Settings sheet found (PPC workbook, MRP.xlsx or last 1_MRP) - script defaults used',
          f'- every day threshold = the material transit lead time (Settings TRANSIT LEAD TIME, else lead time log (MIS receipts, 2+) / WSA history, else RM {LEAD_TIME_RM} / packaging {LEAD_TIME_CSPM} days)')
    print('Reading the plan (materials and codes)...',flush=True)
    _tpc=('Date','Common Name.Common Name','Standard BOM.Material Code','Standard BOM.UOM')
    try: d=pd.read_excel(SRC,sheet_name='Total_Plan_Req',usecols=lambda c: str(c).strip() in _tpc)
    except ValueError:                     # the aligned WSA file has no Total_Plan_Req (it was a copy of the MIS plan): the MIS one
        try: d=pd.read_excel(MIS,sheet_name='Total Plan Req',usecols=lambda c: str(c).strip() in _tpc) if MIS else None
        except ValueError: d=None
        if d is None: die("No plan found: no 'Total_Plan_Req' sheet in the WSA file and no 'Total Plan Req' sheet in the MIS RM Dashboard")
    d.columns=[str(c).strip() for c in d.columns]
    d['Date']=pd.to_datetime(d['Date'],errors='coerce'); d=d.dropna(subset=['Date','Common Name.Common Name'])
    plan_end=d['Date'].max().to_pydatetime()
    codes_by_name=d.groupby('Common Name.Common Name')['Standard BOM.Material Code'].first().astype(str).to_dict()
    codes_by_name={k_:_bom_code_of(v_,MIS) for k_,v_ in codes_by_name.items()}   # MIS tape code -> your BOM code (same rule as CODE_SWAP)
    uom_name={k_:(bom_unit(codes_by_name.get(k_)) or u_) for k_,u_ in d.groupby('Common Name.Common Name')['Standard BOM.UOM'].first().to_dict().items()}   # YOUR BOM unit first
    print('Reading the planning sheets...',flush=True)
    G,skipped=extract_fast(SRC,plan_end); WSA_REFS[0]=G
    if not G: die('No planning sheets found (visible sheets with a "Required Plant Date" header)')
    for s in skipped: print('WARNING: planning sheet skipped -',s)
    print(f'Planning sheets read: {len(G)} blocks')
    name2grp={}; name2grps={}; grp_mats={}     # a material can be on 2+ sheets (back glass 333: SB Back + Subanci Back - by customer and supplier)
    for g in G:
        for n,c in codes_by_name.items():
            if c in g['codes']:
                name2grp.setdefault(n,g['label']); name2grps.setdefault(n,[]).append(g['label']); grp_mats.setdefault(g['label'],[]).append(n)
    ginfo={g['label']:g for g in G}
    def pool_g(n):
        """The planning sheet of a material; on 2+ sheets: one pooled view like the 1_MRP material row (balance = total of the
           sheets, days = total balance / total demand on the stock date); 'multi' = the sheets (their own periods)."""
        gs=[ginfo[l] for l in name2grps.get(n) or [] if l in ginfo]
        if len(gs)<2: return ginfo.get(name2grp.get(n,n))
        ais=[g_.get('asof_info') or {} for g_ in gs]; dems=[(g_.get('dem_by_date') or {}).get(g_['asof']) for g_ in gs]
        ai={}
        if all(a_.get('balance') is not None for a_ in ais):
            ai['balance']=sum(a_['balance'] for a_ in ais)
            if all(dm_ for dm_ in dems):
                ai['plantdays']=ai['balance']/sum(dems)
                if all(a_.get('ppcport') is not None for a_ in ais): ai['ppcport']=sum(a_['ppcport']*dm_ for a_,dm_ in zip(ais,dems))/sum(dems)
        lr_=[g_['last_receipt'] for g_ in gs if g_.get('last_receipt')]; d_lr=max((x_[0] for x_ in lr_),default=None)
        return dict(gs[0],label=' + '.join(g_['label'] for g_ in gs),sheet=' + '.join(g_['sheet'] for g_ in gs),asof=max(g_['asof'] for g_ in gs),
                    asof_info=ai,multi=gs,
                    last_receipt=(d_lr,sum(x_[1] for x_ in lr_ if x_[0]==d_lr)) if lr_ else None)
    STOCK_DATE=Counter(g['asof'] for g in G).most_common(1)[0][0]
    # The frozen WSA delivery rows (user 3-Dec-2026, WSA frozen step 3: sheets Inbound / To chase / By Week / Changes retired) are kept ONLY as the
    # ETD -> plant history of the lead-time fallback ('median frozen WSA', src/12). Open PO = sheet 'ETD alert' (PPC PR_PO), shipments = 'PPC In Transit' (MIS).
    deliv=[]
    for g in G:
        for x in g['inbound']:
            for n in (sorted(grp_mats.get(g['label']) or []) or [g['label']]): deliv.append(dict(name=n,date=x['date'],etd=x['etd']))
    mats=sorted({n for g in G for n in (sorted(grp_mats.get(g['label']) or []) or [g['label']])})
    mat_date={}
    for g in G:
        for n in (sorted(grp_mats.get(g['label']) or []) or [g['label']]): mat_date.setdefault(n,g['asof'])
    # ---------- styles ----------
    AR='Calibri'; hf=Font(name=AR,bold=True,color='FFFFFF',size=10); hfill=PatternFill('solid',fgColor='1F3864'); bf=Font(name=AR,size=10); bold=Font(name=AR,size=10,bold=True)
    blue=Font(name=AR,size=10,color='0000FF'); ctr=Alignment(horizontal='center',wrap_text=True)
    ttl=Font(name=AR,bold=True,size=12); num='#,##0;(#,##0);-'; dfy='dd-mmm-yy'
    def hrow(ws,r,labels,start=1):
        for j,h in enumerate(labels):
            c=ws.cell(r,start+j,h); c.font=hf; c.fill=hfill; c.alignment=ctr
    wb=Workbook(); sm=wb.active; sm.title='Summary'; rd=wb.create_sheet('Read me')
    # ================= Summary =================
    sm['A1']='Inbound summary'; sm['A1'].font=ttl
    sm['A2']=("Per material, from its planning sheet as the script rebuilds it (stock, module plan demand, MIS In Transit arrivals) at the sheet stock date. "
              "Open PO = sheet 'ETD alert' (PPC PR_PO); shipments = sheet 'PPC In Transit' (MIS). Your frozen WSA delivery rows are no longer shown (3-Dec-2026)."); sm['A2'].font=bf
    sm['A4']='Source file'; sm['B4']=os.path.basename(SRC); sm['A5']='Generated'; sm['B5']=dt.datetime.now().replace(microsecond=0); sm['B5'].number_format='dd-mmm-yy hh:mm'
    sm['A6']='Report date'; sm['B6']=STOCK_DATE; sm['B6'].number_format=dfy
    for a_ in ('A4','A5','A6'): sm[a_].font=bold
    for b_ in ('B4','B5','B6'): sm[b_].font=bf
    MR=8
    hrow(sm,MR,['Material','UOM','Sheet stock date','Last actual receipt (info)','Last receipt qty (info)','Sheet balance at stock date','Sheet Plant Days at stock date',
                'Plant Days < 0 (from → to)','Sheet Plant + Port Days (PPC In Transit) at stock date','Plant + Port Days (PPC In Transit) < 0 (from → to)']); sm.row_dimensions[MR].height=44
    for i,n in enumerate(mats):
        r=MR+1+i; f=lambda s: sm.cell(r,s)
        f(1).value=n; f(1).font=bf
        gl=pool_g(n)
        f(2).value=uom_name.get(n,gl['uom'] if gl else None); f(2).font=bf
        f(3).value=mat_date[n]; f(3).font=blue; f(3).number_format=dfy
        lr=gl.get('last_receipt') if gl else None
        if lr:
            c=f(4); c.value=lr[0]; c.font=blue; c.number_format=dfy
            c=f(5); c.value=lr[1]; c.font=blue; c.number_format=num
        ai=(gl.get('asof_info') or {}) if gl else {}
        for k_,key_,fm_ in ((6,'balance',num),(7,'plantdays','0.0'),(9,'ppcport','0.0')):
            if ai.get(key_) is not None:
                c=f(k_); c.value=ai[key_]; c.font=blue; c.number_format=fm_
        if gl:                                                    # from -> to dates where the day columns are below zero
            gl1=gl.get('multi') or [gl]                           # a material on 2+ sheets: the periods of each sheet
            for k_,key_ in ((8,'pd'),(10,'pi')):
                t_=[]; neg_=False
                for g1_ in gl1:
                    bzp=below_zero_periods(g1_)
                    if key_=='pi' and (g1_.get('asof_info') or {}).get('ppcport') is None and not bzp[key_]: continue      # no PPC column on this sheet
                    t_.append(periods_text(bzp[key_]) if len(gl1)==1 else f"{g1_['label']}: {periods_text(bzp[key_])}"); neg_|=bool(bzp[key_])
                if not t_: continue
                c=f(k_); c.value='\n'.join(t_); c.font=Font(name=AR,size=10,color='C00000' if neg_ else '008000')
                c.alignment=Alignment(wrap_text=True,vertical='top')
    for c_,w_ in zip('ABCDEFGHIJ',[44,10,14,16,16,16,16,40,18,40]): sm.column_dimensions[c_].width=w_
    sm.freeze_panes=f'B{MR+1}'
    # ================= Below zero: from / to dates where Plant Days or Plant + Port Days (PPC In Transit) < 0 =================
    bz=wb.create_sheet('Below zero',1)
    bz['A1']='Below zero - the dates (from → to) where a planning sheet\'s Plant Days or Plant + Port Days (PPC In Transit) are less than 0'; bz['A1'].font=ttl
    bz['A2']=('Plant Days = Balance / Demand (stock only, no arrival counted). '
              'Plant + Port Days (PPC In Transit) = (Balance + MIS In Transit arrivals by that day) / Demand. '
              'From the sheet stock date to the last date of the sheet; a day with no demand keeps the state of the day before. '
              'Until end of sheet = Yes: still below zero on the last date of the sheet. Next arrival = MIS In Transit (PPC In Transit).'); bz['A2'].font=bf
    hrow(bz,4,['Planning sheet','Materials','UOM','Sheet stock date','Below zero','From','To','Days','Lowest days value','Until end of sheet',
               'Next arrival on / after From','Next arrival qty','Source']); bz.row_dimensions[4].height=32
    bzr=[]
    for lab_,g_ in ginfo.items():
        bzp=below_zero_periods(g_); mats_=sorted(grp_mats.get(lab_) or []) or [lab_]
        for key_,meas_ in (('pd','Plant Days < 0'),('pi','Plant + Port Days (PPC In Transit) < 0')):
            for p_ in bzp[key_]:
                pa=sorted((d_,q_) for d_,q_ in (g_.get('ppcit_by_date') or {}).items() if d_>=p_['fr'])
                nx=(pa[0][0],pa[0][1],'PPC In Transit') if pa else (None,None,'')
                bzr.append((lab_,', '.join(mats_),g_['uom'],g_['asof'],meas_,p_['fr'],p_['to'],(p_['to']-p_['fr']).days+1,p_['low'],
                            'Yes' if p_['open'] else '')+nx)
    bzr.sort(key=lambda t_:(t_[5],t_[4],t_[0]))
    for i,t_ in enumerate(bzr):
        for j,v in enumerate(t_,1):
            c=bz.cell(5+i,j,v); c.font=bf
            if j in (4,6,7,11): c.number_format=dfy
            elif j==9: c.number_format='0.0'
            elif j in (8,12): c.number_format=num
        if t_[4].startswith('Plant + Port'): bz.cell(5+i,5).font=Font(name=AR,size=10,bold=True,color='C55A11')
    if not bzr: bz.cell(5,1,'No planning sheet goes below zero from its stock date.').font=bf
    for c_,w_ in zip('ABCDEFGHIJKLM',[30,34,8,13,22,12,12,7,12,11,16,14,14]): bz.column_dimensions[c_].width=w_
    bz.freeze_panes='A5'; bz.auto_filter.ref=f'A4:M{4+max(1,len(bzr))}'
    # ---------- planning-sheet numbers for 1_MRP (Check: stock / demand vs the sheet; lead-time fallback history) ----------
    BW=dict(deliv=deliv,sheets={lab:dict(asof=g_['asof'],bal=g_['bal_by_date'].get(g_['asof']),dem=g_.get('dem_by_date',{}),uom=g_['uom'],
                                          members=sorted(grp_mats.get(lab) or []) or [lab],sheet=g_['sheet']) for lab,g_ in ginfo.items()})
    # ================= Read me =================
    lines=['Inbound workbook - what each sheet means','',
     "ETD alert  - open PO lines (PPC PR_PO) whose ETD has passed or is close (same sheet as 1_MRP).",
     'Summary    - per material: the planning sheet at its stock date (balance, Plant Days, Plant + Port Days with MIS In Transit) and the below-zero periods.',
     'Below zero - one row per period (from → to) where Plant Days or Plant + Port Days (PPC In Transit) are below 0, with the next MIS In Transit arrival.','',
     'Retired 3-Dec-2026 (your WSA file is frozen): the sheets Inbound, To chase, By Week and Changes (they listed the WSA delivery rows).']
    for i,t in enumerate(lines):
        c=rd.cell(1+i,1,t); c.font=ttl if i==0 else bf
    rd.column_dimensions['A'].width=160
    wb.save(OUT)
    print(f'Saved: {OUT}')
    if MIS:      # ---------- the new MRP (MIS + WSA only) ----------
        try:
            outn=MRP_DAILY_OUT; prev=PREV_MRP                         # Settings were already read at the start of the run
            prepare_mis(MIS,USER_MRP,prev)                             # MIS without Total Plan Req / Daily Dashboard: rebuilt from your plan + Standard BOM
            SUBS_ISSUES[:]=resolve_substitutes(MIS) if SUBS else []
            MIS_PATH_[0]=MIS; DSn=build_daily_stock(MIS); attach_wsa(DSn)
            rn=build_new_mrp(DSn,BW,MIS,outn,prev_path=prev,TD=LEAD_TIME_RM,old_mrp=USER_MRP)
            if CAP[0]:                                         # the WSA calculation for the BOM materials without a WSA sheet -> Inbound
                try:
                    al_=CAP[0].get('alias') or {}
                    cov_={al_.get(c_,c_) for g_ in G for c_ in g_['codes']}
                    om_=other_materials_calc(CAP[0],cov_)
                    wof_={}
                    for g_ in G:
                        for c_ in g_['codes']:
                            if g_['label'] not in wof_.setdefault(al_.get(c_,c_),[]): wof_[al_.get(c_,c_)].append(g_['label'])
                    add_other_materials(OUT,om_,CAP[0].get('ppc'),wof_)
                    nb_=sum(1 for x in om_ if x['per']['pi'] or x['per']['pd'])
                    print(f"Other materials (no WSA sheet): {len(om_)} calculated the WSA way - Inbound sheet 'Other materials' ({nb_} go below zero; periods also on 'Below zero')")
                except Exception as ex_: print(f'NOTE: Other materials not added to the Inbound file ({type(ex_).__name__}: {ex_})')
            if ALERT_ROWS or ALERT_D0[0] is not None:            # the same ALERT sheet as 1_MRP: first tab of the Inbound file (WSA daily)
                try: add_alert_inbound(OUT,ALERT_ROWS,ALERT_D0[0])
                except Exception as ex_: print(f'NOTE: ALERT sheet not added to the Inbound file ({type(ex_).__name__}: {ex_})')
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
            try: print(f'4b_Status_L1-4 saved (USA Lines 1-4 only, no JW stock at the OEM): {make_status_l14(MIS,BW,prev)} ALERT rows',flush=True)                      # 4b_Status_L1-4: the same run for USA Lines 1-4 without JW stock at the OEM (user 2-Dec-2026)
            except Exception as ex_: import traceback; traceback.print_exc(); print(f'WARNING: 4b_Status_L1-4 not written ({type(ex_).__name__}: {ex_}) - the previous file is kept')
        except _CaptureDone: pass                                    # step 1 of the alignment: numbers captured, no 1_MRP needed
        except PermissionError as ex_:                               # outputs are written in the staging folder: a lock here is an input / temp file
            print(f'ERROR building 1_MRP: a file was locked ({ex_}) - close it and run again. No output file was changed.')
        except SystemExit: raise
        except Exception as ex_:                     # never leave half-built files; the Inbound file is already saved
            import traceback
            tb_=traceback.extract_tb(ex_.__traceback__)[-1]
            print(f'ERROR building 1_MRP: {type(ex_).__name__}: {ex_} (line {tb_.lineno}, {tb_.name}). No output file was changed (the previous set is kept).')
        finally:
            finalize_sheet_names(('inb',OUT))                          # no MIS / the build stopped: the Inbound file is final too (nothing happens when it is numbered already)
    print(f'Planning sheets: {len(G)} ({len(mats)} materials), report date {STOCK_DATE:%d-%b-%Y}; took {time.time()-t0:.0f} s')
    _ERRS=lambda: [m_ for m_ in RUN_NOTES if m_.startswith('ERROR')]
    if not ALIGN_WSA:                  # ONE summary of every WARNING / NOTE / ERROR of this run, at the very end (also when 1_MRP failed / no MIS)
        if not _ERRS() and commit_outputs(['inb']+(['mrp'] if MIS else [])): lt_log_save()   # lead time log only after a good save   # safe save (run without --no-align / step 2: nothing here, the parent commits)
        run_summary('1_MRP + Inbound' if MIS else 'Inbound',extra=[f"Materials with no demand (no status / action): {', '.join(c_+' '+n_[:20] for c_,n_,w_ in NODEM_)}"] if NODEM_ else [])
        if _ERRS(): sys.exit(1)        # an ERROR above = this run is not complete (exit code 1 for a scheduled run)
    if ALIGN_WSA:      # 2_WSA output retired (user 3-Dec-2026, WSA frozen step 3): the aligned WSA file is only the step-2 input, in a temp folder
        _QUIET[0]=False; _aligned=None; _t1=time.time(); _WSA_WORK=tempfile.mkdtemp(prefix='wsa_work_')
        if ALIGN[0] is None: print('ERROR: the WSA file was not aligned - 1_MRP could not be calculated (see the ERROR above)')
        else:
            try: _aligned,_rep=align_wsa(SRC,ALIGN[0],_WSA_WORK)
            except SystemExit: raise
            except Exception as ex_:
                import traceback
                tb_=traceback.extract_tb(ex_.__traceback__)[-1]
                print(f'ERROR aligning the WSA file: {type(ex_).__name__}: {ex_} (line {tb_.lineno}, {tb_.name}) - no output file is changed')
        _release(SRC); shutil.rmtree(_ALIGN_TMP,ignore_errors=True)
        _rc=1
        if _aligned:
            print('Step 2 of 2: 3_Inbound, 1_MRP and the status files from the aligned WSA plan ...',flush=True)
            _cmd=[sys.executable,os.path.abspath(__file__),_aligned,'--no-align','--validated','--mis',MIS]+(['--mrp',USER_MRP] if USER_MRP else [])   # step 2 writes into this run's staging folder (env UPD_STAGE); this process commits
            if WSA_PUT:
                import json as _js; os.environ['UPD_WSA_PUT']=_js.dumps(WSA_PUT)      # step 2: 3_Inbound 'Shown on' = the aligned WSA sheet of each shipment
            _t2=time.time(); sys.stdout.flush(); _rc=subprocess.call(_cmd); _t3=time.time()
            if _rc: print(f'ERROR: step 2 (3_Inbound + 1_MRP) did not finish (exit code {_rc}) - see the ERROR / RUN STOPPED message above')
            print(f"Timing: step 1 (calculation) {_t1-t0:.0f} s, aligned WSA plan {_t2-_t1:.0f} s, step 2 (3_Inbound + 1_MRP) {_t3-_t2:.0f} s - total {_t3-t0:.0f} s",flush=True)
        else:
            print('#'*100+"\nWARNING: THE WSA PLAN WAS NOT ALIGNED IN THIS RUN (see the ERROR line above) - 3_Inbound / 1_MRP not built.\n"
                  "  No output file was changed (the previous set is kept); fix the ERROR and run the script again.\n"+'#'*100,flush=True)
        shutil.rmtree(ROWS_CACHE_DIR,ignore_errors=True); shutil.rmtree(_WSA_WORK,ignore_errors=True)
        _x=[]
        if (ALIGN[0] or {}).get('ppc'):
            _p=(ALIGN[0] or {}).get('ppc') or {}
            if _p.get('skipped'): _x.append(f"{len(_p['skipped'])} PPC In_Transit line(s) not mapped to a BOM material, NOT counted: "+'; '.join(_p['skipped'][:6]))
            _k,_n=ALIGN_STAT.get('ppc_sheets') or (0,0)
            if _n and _k<_n: _x.append(f'PPC arrivals reach only {_k} of {_n} planning sheets ({_n-_k} sheet(s) get no arrivals)')
            _chk=[l_ for l_ in (_p.get('rows') or []) if 'CHECK' in str(l_.get('how'))]
            if _chk: _x.append(f'{len(_chk)} In_Transit line(s) marked CHECK (your WSA sheet has another size / HS) - see Inbound sheet PPC In Transit')
        if not _aligned: _x.insert(0,"WSA plan not aligned in this run (see the ERROR line) - no output file was changed; fix it and run again")
        if not _rc and _aligned and not _ERRS() and commit_outputs(['inb','mrp']): lt_log_save()   # lead time log only after a good save   # safe save: all new files checked, previous set -> backup, new set in
        run_summary('step 1 - aligned WSA plan',extra=_x)
        sys.exit(_rc or (1 if _ERRS() else 0))
