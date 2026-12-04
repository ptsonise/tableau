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
            for c_ in range(c0_+1,c1_+1): cd_=a_.column_dimensions[L(c_)]; cd_.outline_level=1; cd_.hidden=True
            if c1_>c0_: a_.column_dimensions[L(c1_+1)].collapsed=True; a_.column_dimensions.max_outline=1
    wm_.save(main_f)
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
        try: print(f'without-OEM scenario (USA Lines 1-4 only, no JW stock at the OEM) added to 4_Status: {make_status_l14(MIS,prev)} ALERT rows',flush=True)                      # 4b_Status_L1-4: the same run for USA Lines 1-4 without JW stock at the OEM (user 2-Dec-2026)
        except Exception as ex_: import traceback; traceback.print_exc(); print(f'WARNING: without-OEM columns not added to 4_Status ({type(ex_).__name__}: {ex_})')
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
