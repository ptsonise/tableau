# CLAUDE.md

Short rules for the raw-material planner (USA solar module plant). Code = `src/*.py` (17 files, loaded by `update_inbound.py`). Loaded every session - keep it short.
**Full detail per feature (function names, examples, history): `docs/RULES_DETAIL.md`** - read the section you need before
changing that area. New rule = one line here + detail there. Old history: `git log -p`.

## Code map (READ ONLY THE FILE YOU NEED - never `update_inbound.py` / `dist/`; find a function: `grep -n "def name" src/*.py`)
`src/*.py` run in name order in ONE shared namespace (same as the old single file). New code goes in the file that owns the area.
01 setup/config/constants | 02 workbook cache, in transit read (MIS In Transit) | 02b input check (`validate_inputs`, `INPUT_SPEC`) | 03 daily stock, MIS rebuild | 04 inventory, in transit, substitute advice |
05 Check sheets, CS/PM | 06 user BOM, calc sheets | 07 ALERT | 08 RM issues, stock dashboard | 09 daily email, 5_Web html, DMS |
10 DMS weekly, GR / PO readers, count history | 11 Settings, supplier map, module plan | 12 build_new_mrp | 13 map In_Transit, glass |
14 vendor pools / arrival text (`vendor_pools`, `ata_show`) | 14b 2_WSA output (`write_wsa_output`, `align_wsa`) | 15 main run. `python build_single.py` -> `dist/update_inbound.py` = ONE file for the planner's PC (git-ignored).

## Top rules (never break)
1. **The WSA file feeds ONLY the 2_WSA output** (user 4-Dec-2026 'bring the input WSA back ... just to build output WSA as the attached'; was frozen / dropped 3-4-Dec-2026). `write_wsa_output` (src/14b) runs LAST, after every other output is final; it reads the WSA file (sheet `Total_Plan_Req`, `find_wsa_file`) and fills the planner's own sheets with the numbers of THIS run (`CAP[0]`). NO other output / calculation reads it: 1_MRP, 3_Inbound, 4_Status, 5_Web, 6_Email are the same with or without it (control: `regress.py`). No WSA file = no 2_WSA + NOTE; found but unreadable = stop (rule 8). Every other number comes from MIS / PPC / Settings. Outputs carry the run date.
2. **One logic, one place** (was 'two places' while the aligned WSA plan existed; deleted 4-Dec-2026): a mapping / calculation rule lives once; show 1_MRP + 3_Inbound in the before/after of a change. Only presentation the user placed on one sheet stays there.
3. **Numbers register** (below): USER numbers never change without asking; `python check_rules.py` must PASS.
4. **Test before saying done**: run before/after on the real inputs, compare every sheet; only expected cells change.
5. **Never commit Excel inputs / outputs** (company data). Outputs go to `output/` (git-ignored).
6. **Delete unused code** (user rule) - no dead functions / constants. Do not rebuild deleted sheets / pages (list in RULES_DETAIL).
7. **One calculation = one function, every output** (user 26-Nov-2026): a fix to a value fixes it in EVERY output that shows it (1_MRP,
   3_Inbound, 4_Status, 5_Web, 6_Email, 7_Summary) without being asked, e.g. 'Arrival at plant' = `ata_show`. `python check_align.py` must PASS.
8. **No silent wrong numbers** (user 29-Nov-2026): an input FOUND but not readable (file, sheet, column) = `stop_run(step, err, file, sheet)`
   (never NOTE / `_swallow`); a file NOT THERE keeps its fallback + WARNING. MRP.xlsx found but unreadable = stop too (`_mrp_readable`). Warnings go to the ONE `run_summary` at the end; ERROR = exit 1.
9. **Input check first** (user 29-Nov-2026): `validate_inputs` (src/02b) runs before anything is read; one report. ERROR (calc sheet / column /
   number / date wrong) = stop; WARNING (info sheet, duplicate key, file age, row not read) = go on. A new input / column the code reads = one line in `INPUT_SPEC`.

## Inputs / outputs / run
Inputs (script folder): `MIS RM Dashboard - WSA.xlsx`,
`PPC*.xlsx` (**also Settings, Index, Common Name, Material Group, Batch Master** - moved from MRP.xlsx, user 1-Dec-2026: PPC with a Settings sheet = `USER_MRP`, MRP.xlsx ignored / not needed; WSA_Arizona_OEM Prod Plan, **Usage per module (the ONLY BOM source, user 4-Dec-2026)**, Count, GR (new layout 30-Nov-2026: 'Quantity' + 'Unit of Entry' + 'Movement Type', `gr_cols`), MB52, PR / PO, Pending GR, PM_CS_Usage), MB52.xlsx only
when PPC has no MB52 sheet. Outputs: 1_MRP, 2_WSA (needs the WSA file `WSA - Raw Material planning per day.xlsx` in the folder; read only for it), Inbound, 4_Status (.xlsx), 6_Email (.html + .eml),
7_Summary, 5_Web (.html = the ONLY web page). Run `python update_inbound.py` (Python 3.9+, ~60 s);
`--keep-old`, `--check-only` (input check only, exit 1 = ERROR), `--max-age N`.
**Safe save** (user 29-Nov-2026, src/01): every output is written to `_new_outputs/` (`out_dir()`), never straight to the output folder; at the end of a
GOOD run `commit_outputs` reads every file back (`verify_output`), then previous set -> `backup/` (one set), new set in (renames, rolled back on failure).
Every file swap = `_mv` (retries ~30 s, `MV_WAITS`: OneDrive / antivirus hold a just-written file, WinError 5 / 32; user 30-Nov-2026 FAILED run); reading an OUTPUT that is swapped later = `ro_book` (no open handle - Windows cannot replace a file the script holds; 1-Dec-2026 cause). An output open in Excel (`locked_outputs`, before the run and before the move) = message + exit 1, nothing changed. Failed run = no output changed
(only `7_Summary_<date>_FAILED.txt`). New output code: write to `out_dir()`, read previous files from `OUTDIR`; never delete outputs yourself.

**Output numbers** (one table `OUT_NAME` in `src/01`; the planner says "fix 3 ..."): 1_MRP (.xlsx) | 2_WSA (.xlsx, your WSA workbook rebuilt, src/14b) | 3_Inbound (.xlsx) |
4_Status (.xlsx, FILE NAME `wsa_mrp_<date>.xlsx` since 4-Dec-2026, user 'Rename 4_status output to wsa_mrp' = `OUT_NAME['dms']`; an old 4_Status_<date> file is still recognised (`_OUT_OLDER`) and moves to backup; this file keeps calling it 4_Status = ALL lines + JW; 4b_Status_L1-4 (.xlsx) = USA Lines 1-4 only, no JW at the OEM, user 2-Dec-2026; 01 Dashboard (BOM Weekly) + 02 Direct Materials (Material Status) + 03 Indirect Materials (PPC CS_Usage)) | 5_Web (.html) | 6_Email (.html + .eml Outlook draft) | 7_Summary (.txt) (retired, `RETIRED_KINDS` moves old files to backup: 8 = 8_Review, now the 5_Web 'Review' tab). Each ends `_<run date>`. Old long names are still cleaned up.
**Sheet numbers** (table `OUT_SHEETS` in `src/01`, priority order = tab order, e.g. '1_MRP 02' = `02 ETD`): the code builds with the long sheet names
(the sheet names written in this file are the long ones); `finalize_sheet_names` renames the finished files (formulas follow). Previous-day files are read
back through `old_names_copy`. New sheet = add it to the table.

## Calculation rules (detail: RULES_DETAIL 'Key rules')
- **Demand** = module plan (PPC 'WSA_Arizona_OEM Prod Plan', user 1-Dec-2026: EVERY line counts - USA Line 1-4, OEM Imperial / Runergy (Arizona ignored);
  `read_block_plan` stops at the monthly summary) x qty per module = **the PPC sheet 'Usage per module' ONLY** (user 4-Dec-2026 'from now on only use this sheet Usage per module from PPC to get BOM data';
  replaces 'MIS BOM first' + the PPC 'BOM' sheet; deleted: MIS Standard BOM rates, PPC BOM reader, Settings BOM SWAP, BOM-vs-MIS-BOM questions, alternative BOM). Sheet = Category | Group | Material code | Description | Unit |
  one column per customer (name = `usage_cust_label` of the plan customer: 'Lucky 7' = 'Lucky 7 Solar Farm LLC') | summary columns; `upm_read` / `upm_rows` (src/06): ONE row per plan customer and code feeds RM (`load_user_bom_rm`, `ubom_rate`) AND CS / PM
  (`load_rates`, `cspm_from_bom_pp`, `bom_usage`). A column 'X (Imperial)' = the Imperial line only; column 'X' next to it = every other line (`NotLines`); a customer with one column = all lines. No line given = the largest over the line groups, never the sum.
  A plan customer with modules and no column = WARNING (`upm_check`), demand not counted; a code the sheet does not list = no demand (MIS requirement is used only for MIS customers that have no plan row, as before). The sheet missing = stop (INPUT_SPEC, rule 8).
  **CS/PM SOURCE** (user 4-Dec-2026): CS / PM rows of a plan customer = Settings 'CS/PM SOURCE' row (Customer | Line blank = all | Use BOM of customer; line row first) > its own column for that line > NOT counted + console WARNING (`cspm_source`, src/06; linked by customer, never by Module Model / FG Material).
  Descriptions on the sheet are the planner's (tape roll lengths are read from the MIS Common Name description when the sheet text has no width / length). MIS Standard BOM stays only for item categories (`load_mis_cat`).
- **Stock** = MB52 (Unrestricted + QI) + JW stock at the OEM (negative JW = 0 + WARNING) + **'-DCR' codes = their OWN materials** (user 4-Dec-2026 'dont ignore -DCR materials, it is different code, do not combine, e.g. only PGR Ho-fel uses *-DCR'; replaces 'count -dcr' of 1-Dec-2026: no `DCR_OF`, no folding into the base code, nor the base into the -DCR: same MIS Common Name is no alias, `_al`; code patterns accept '-DCR', `IT_CODE`): stock / count / in transit / plan of RMxxx-DCR are its own, demand only from the 'Usage per module' column of the customers that list the -DCR code), MB52 replaced by PPC Count (main table, 'Physical Count Qty_BOM' + 'Count date') rolled forward
  (count - usage + MIS PPC GRN + SAP GR receipts since count). BASE DATE = MB52 file date when older than today. Count by supplier: usage by count share
  of the suppliers a customer with demand may use; a DEAD supplier (312 FLAT) keeps its count (`count_dead_sup`, user 28-Nov-2026).
- **PPC GR sheet (SAP GR)** - two uses only: (1) `gr_in_stock` (user 29-Nov-2026 '5 A'): the part of a pending In Transit line whose invoice ('Reference') + material is
  posted on GR on / before the MB52 date leaves in transit (counted material: only GR AFTER its count date); (2) **Count + SAP GR** (user 1-Dec-2026, RTV counted 24-Nov showed 0 KG,
  208 DR received in SAP, MIS PPC GRN 0): count roll-forward adds SAP GR posted after the count date (`sap_gr_since_count`, `to_bom` unit, supplier = MIS In Transit of the PO,
  else Batch Master); a receipt MIS already shows is not added again. A receipt goes to ITS OWN supplier; usage beyond the count comes out of the receipts.
  **Invoice match** (user 3-Dec-2026, both uses): `_inv_key` = invoice numbers without spaces / hyphens, '81118801-1/-2' = 81118801-1 + -2 ('HTWRE..' = 'HT-WRE..'); SAP and MIS keys
  sharing a number = one group; MIS 'PPC GRN' covers the OLDEST SAP postings, only the rest ('unseen', `_gr_unseen`) leaves in transit / adds to the count; no invoice match = same PO + qty.
- **OEM COUNTS** (user 1-Dec-2026 "dont ignore OEM production plan", replaces 'OEM in NO calculation'): OEM plan AND JW stock at the OEM are in every
  calculation (plan, stock, Balance). Supplier rows hold the JW stock of the OEM customers that may use that supplier (`jwq_` in src/12, user 2-Dec-2026; the material row = the sum). The without-OEM scenario (USA Lines 1-4, no JW) is shown ONLY on the Action List and in the separate file `4b_Status_L1-4` (below) = presentation.
- **IGNORE FOR OEM** (user 4-Dec-2026): Settings section 'IGNORE FOR OEM' (one material code per row) = `OEM_IGNORE`; on OEM lines (Imperial, Runergy; `oem_ignored`, src/01) usage per module = 0 (`ubom_rate`, `bom_usage`, `cspm_from_bom_pp`) and the JW stock at the OEM = 0 (src/03); USA Lines 1-4 unchanged. CS_Usage fixed-rate codes (Indirect sheet) have no line = not affected.
- **ARIZONA IGNORED** (user 1-Dec-2026 "ignore Arizona plant"): Arizona lines (PPC Arizona-1 / -2, MIS 'Arizona', `is_az_line`) are in NO calculation
  or output - dropped at the source (`ppc_plan_sheet`, MIS rows via `plan_line_ok`); Arizona stock is not read. Module Models on the PPC 'Index' sheet = the planner's.
- **Open PO = PPC PR_PO ONLY** (user 3-Dec-2026, WSA frozen step 1 of 3): open PO not shipped yet = `prpo_open_po` (PO lines of `read_pr_po`:
  net of SAP GR + MIS In Transit; 'Delivery Date' = plant arrival date; ETD = delivery date - transit lead time). **ETA before today = delivered** (user 5-Dec-2026 'PO ETA and PR ETA before today = Still to be delivered (qty) 0, ignore in all calc'): a PO / PR line whose date is before the run date is left out in `read_pr_po` (no 'Date passed' / 'ETA passed' text, no Check 'past its delivery date'; its qty still uses up its PO pool, so it never shows as 'No date'). ONE source for MRP Daily 'Open PO' row + cover 3
  (`prpo_by_day`, `attach_prpo`; dead supplier left out), ETD alert (`build_etd_late`, 1_MRP + 3_Inbound), email section 2, Check 'Open PO', 5_Web open PO table. No delivery date = left out + Check + WARNING.
- **In transit = MIS 'In Transit' ONLY** (user 30-Nov-2026, was PPC In_Transit; PPC In_Transit not read; `it_src`; labels still say 'PPC In Transit'). A line counts only with ETD + ETA + BL# + Final AtA; qty = Final Pending Qty;
  date = Final ATA2 only when Final AtA has a date. In Transit dates are the latest.
- **Material of a shipment**: supplier + description first (PPC Final RM Code overridden + CHECK if it doesn't fit);
  same invoice + same description on 2+ Final RM Codes = UNCLEAR (a unit price does NOT identify a material, user 3-Dec-2026): MIS Final RM Code kept. **Settings DESCRIPTION CODE** (Supplier blank = any | Description text | Use code; the first row whose text is in the shipment description beats MIS + scoring; `desc_code_of`) - the table lists the descriptions the script cannot decide (no BOM material / the same text on 2+ codes, `IT_DESC_Q`) + one WARNING.
- **Substitutes = separate materials everywhere** (own stock / plan / transit); substitute cover shown as presentation only (`sub_cover`).
  Still folded: busbar 016/032/005/033, tape roll lengths (CODE_SWAP, BOM code = the material), CS/PM '_Alt' lines.
- **Settings ALLOWED VENDORS in every projection** (`vendor_pools`); customer goes with supplier at the SOURCE of every list;
  DEAD supply (vendor no customer with demand may use, e.g. 312 FLAT) = **SHOW IT, DON'T COUNT IT** (user 28-Nov-2026): every stock / In transit / SAP / count /
  overdue / Arrival at plant field shows it (`vp_nc`, `stock_show`); every cover / stock-zero / projection / class leaves it out from day 1.
- **MRP Daily supplier blocks** (Plan allocated to lines / Stock / In transit / Open PO / Inv. Days per supplier, user 4-Dec-2026 'yes'): 2+ active suppliers OR a Settings ALLOWED VENDORS rule with 1 active supplier (`vend_rule_sup`, src/04; was glass with 2+ only). Supplier row = own stock only (no JW / unassigned), so its Inv. Days differ from the material row.
- **MRP Daily line rows never name a vendor the customer may not use** (user 2-Dec-2026, RTV PGR = DOW only showed Huitian): allocation '-' = 'from: none - no stock / arrival of a vendor this customer may use' (src/03), not the material's one supplier.
- **Short vendor group never pulls down the others** (user 1-Dec-2026, RTV: PGR allowed DOW only, DOW 0, others HU 286k showed 'stock zero from 10-Dec' for the whole material): `vendor_pools` `lock` = DEAD supply only; the material row = pooled projection minus dead supply. The short group shows on its own supplier sub-row / aligned WSA vendor note (`first`, `pools`), not on the material row.
- **Front / back glass = two materials** (280 / 268 own codes; 333 = back glass pooled row + supplier sub-rows).
- **Unit = your BOM unit everywhere** (PPC BOM UoM; `to_bom` = ONE conversion where a quantity enters: PPC Count 'Quantity' by supplier,
  EA=NOS=PC, LITER=L; unknown supplier = main + Check; no conversion = 'UNIT ?' on Check, left out). Not in your BOM = SAP unit.
- **Every day threshold = the material's transit lead time** (Settings TRANSIT LEAD TIME > median of the **lead time log** (2+ shipments) > fallback 49 RM / 14 CS-PM).
  **Lead time log** (user 3-Dec-2026; MIS In Transit has NO history - received lines leave it, Final AtA of an open line is a forecast):
  `lead_time_history.csv` in the output folder, kept between runs (not an output: never moved to backup; written after a GOOD commit only, `lt_log_save`).
  Each run adds MIS In Transit lines with a receipt for the first time (PPC GRN > 0 or SAP GR, `LT_RCV`): ETD -> Final AtA, traced code (`lt_log_update`);
  a row never changes; the planner may delete a row (outlier). Lead-time std (safety stock) = the same source.
- **Safety stock / reorder point = `ss_rop`** (user 28-Nov-2026, option A, replaces 'SS = lead time of usage'): service level per ABC x XYZ
  (Settings SAFETY STOCK table), lead-time std from the same history as the lead time (log only); ONE function for MRP Daily / Weekly rows, ALERT (formulas), Material Status, RM Issues.
- **Usage/Day** = average plan per production day over the lead time. Daily targets / OEM columns = Action List only.
- **Stock never below 0** in every cover / stock-zero calculation (`floor_path`). NOT in the Inbound 'Materials' formulas (Balance, Plant
  Days, column V) or MRP Daily/Weekly projection rows - ask before changing.
- **Daily cover / week box** = days the stock lasts from that day (`bom_day_cover`), one source for all strips and dashboards.
- **CONSUMABLES** = user's 7 codes (`CONSUMABLE_CODES`); else PM / RM by PPC Count Item (`item_category` = one rule).
- **Arrival at plant (Final AtA)** = `ata_show` everywhere: every arrival = quantity AND days of cover ('93,480 PC = 16.7 days', `qty_days`, user 29-Nov-2026;
  also 4_Status PO / PR ETA columns, 5_Web Calendar / Weeks `qd`); none -> PO ETA, then PR ETA; nothing = blank.
- **Days-of-cover names**: 'Days of cover (stock only)', '(+ next arrival only)', '(+ all in transit)'.

## Output layout rules (detail: RULES_DETAIL 'ALERT', 'Dashboards', 'Daily email')
- **1_MRP**: ALERT first tab (Material Status moved to 4_Status, user 30-Nov-2026); ALERT (formulas) / Calc / line sheets; ETD alert; NO dashboard sheets;
  no hidden sheets. ALERT = band row 1, header row 2, data from row 3 (`ALERT_HR`=2; NO summary boxes, class cards or note, user 27-Nov-2026). No 'Action' column on any sheet. No INVENTORY / QUALITY on ALERT / Material Status.
- **1_MRP sheets 1-5** (ALERT, ETD alert, Action List, ALERT (formulas), RM Issues = '05 Issues', moved back from 4_Status user 1-Dec-2026) = 5_Web look (`web_style_mrp`, user 27-Nov-2026; news-app look 29-Nov-2026: red tab, Georgia red title, red group labels over a black rule, Georgia item names); presentation only.
- **3_Inbound** = ETD alert, Materials, Below zero, PPC In Transit, Read me (no Summary / Other materials since 4-Dec-2026); no ALERT sheets. **WSA delivery rows retired** (user 3-Dec-2026, WSA frozen step 3,
  option 'retire'): NO 'Inbound' / 'To chase' / 'By Week' / 'Changes' sheets, no 'Plant + Port Days' (scheduled deliveries), no Action List 'In transit (total qty, WSA RM Planning)',
  no Check 'in transit MIS vs WSA' (deleted, do not rebuild). Open PO = 'ETD alert', shipments = 'PPC In Transit'.
- **Excel font** (user 30-Nov-2026): EVERY cell of every .xlsx output (1_MRP, 3_Inbound, 4_Status) = Calibri 9 (`OUT_FONT`, `xlsx_font`: zip edit of the
  font table at the end, so bold / italic / colours and cached values stay; overrides the Georgia / Segoe names of the web look in Excel).
- **4_Status sheet names have NO number** (user 2-Dec-2026: 'Dashboard', 'Direct Materials', 'Indirect Materials'; `PLAIN_SHEETS` in src/01; other files keep numbers; the '01 / 02 / 03' below = tab order). **All 3 sheets open filtered after the run** (Show = 1 = cover < 22 days, `cust_filter_cols`; 02 and 03 too, 2-Dec-2026).
- **4_Status** = 3 sheets + 2 copied from 1_MRP (Module Plan, ALERT Plan lines; user 4-Dec-2026) ('01 Dashboard' = BOM Weekly, renamed from '01 Weekly' user 1-Dec-2026; '02 Direct Materials' = Material Status, was '02 Status'; '03 Indirect Materials', user 1-Dec-2026), all in the 5_Web news-app look (user 29-Nov-2026 '4_Status too': red tab, red group labels over a black rule, Georgia names; Material Status via `web_news_sheet`). RM Issues = 1_MRP (user 1-Dec-2026; `load_rmi_prev` = newest 1_MRP / 4_Status; 5_Web Review reads it from 1_MRP).
  **Check columns** (user 1-Dec-2026 'so that I could check'): both sheets show Estimated stock today, In transit, Usage/Day, Days of cover (+ all in transit) (01: `DMS_CHECK` = visible row 1, In transit next to stock); right after Usage/Day = its parts (`usage_part_cols`: window + production days = ALERT row `usage_parts`, the call inside `usage_day`; module plan in window + module plan per day (÷ production days) + 'modules (N/day) × usage per module = qty' per customer = `usage_by_customer` from the verified plan lines `r['plan_l']`; plan need; Usage/Day = plan need ÷ production days); headers carry `CHECK_DEF` as an Excel note; a dead-supplier row (`vp_nc`) has the not-counted note on its stock (the only row where the shown numbers do not divide out). 02 Direct Materials: 'Item Category' after Category (= 01) and 'Stock' reads 'Estimated stock today' (`_ms_dashboard_cols`).
  **03 Indirect Materials** (user 1-Dec-2026, `_indirect_sheet`): PPC 'CS_Usage' codes NOT on 02 (a CS_Usage code in your BOM stays direct), SAME columns / look as 02; stock = count rolled forward (else MB52, every batch); a code is left off 03 only when it IS on 02 (a BOM code with no 02 row, e.g. Glue Nozzle, stays on 03), Usage/Day = CS_Usage 'Per Day Consu.' (fixed rate, no module plan), In transit = MIS; risk ALERT / Short later / Under lead time / OK / No demand vs lead time (fallback 14).
  **4b_Status_L1-4 is NO LONGER AN OUTPUT FILE** (user 4-Dec-2026 'no need 4b_ output file anymore'): the scenario run (`make_status_l14`) writes a temp file only, its aging columns go into 4_Status (`add_scen_cols`); an old 4b file moves to backup (`RETIRED_KINDS`). Rest of this paragraph = how the scenario is calculated.
  **4b_Status_L1-4** (user 2-Dec-2026 '4.status is too complicated due to with and without oem. Splits in 2 outputs'; replaces the 3 'Inv. days with / without OEM' columns, deleted): the SAME 3 sheets / columns as 4_Status, from a SECOND run of the same calculation (`make_status_l14`, runs last, `SCEN_L14`): module plan of USA Lines 1-4 only (`plan_line_ok`, `ppc_plan_sheet`), no JW stock at the OEM (`build_daily_stock`); same materials (`all_lines` list), same plant stock (count roll-forward uses the main run's usage, `STOCK_EST_MAIN`) = main stock minus JW; A1 of every sheet names the scenario; its 1_MRP is a temp file. 4_Status stays all lines + JW (the main logic, emailed, read by 5_Web / check_align). Back glass 333 = ONE pooled row (the WSA sheets' demand is all lines). Control: pass with SCEN off = 4_Status cell by cell. **Without-OEM columns inside 4_Status** (user 2-Dec-2026 'add in the 4.status all scenarios'): `add_scen_cols` (src/15) copies the 4 AGING ANALYSIS columns of 4b onto sheets 02 + 03 of 4_Status (group 'AGING ANALYSIS - WITHOUT OEM', headers '... (without OEM)', matched by code + name; material not in the scenario = blank). Presentation only, original cells unchanged. **Customer picker** (user 2-Dec-2026 'button to choose customer, check less than 22 days of each customer'): `cust_filter_cols` (src/10) on 01 Dashboard + 02 Direct Materials (also 4b): drop-down cell in row 1 (All customers / each customer with module plan demand = `plan_l`) + 'Show' column (cover < PRINT_MAX_COVER AND customer uses the material); autofilter Show = 1, user presses Ctrl+Alt+L after picking (Excel has no button without macros). Cover = the material's own (stock shared by its customers), no new number.
  **Customer + Line** (user 3-Dec-2026 'right after item name', all 3 sheets, also 4b): short customer names + production lines of the module plan lines with demand (`plan_cust_lines`; supplier sub-row = its own customers `vp_subs` 'cl'; 03 CS_Usage has no plan = '-'). **Supplier sub-row on 02 / 03 shows its material's item code** (`_ms_sub_codes`, LAST step: earlier steps find sub-rows by 'no code'; check_align skips '↳' rows). 01 Dashboard outline group = last 6 weeks + 4 filter keys + customer list (user 'AO to AY' before the 2 new columns = AQ:BA), expanded.
  **Substitute sub-row** (user 3-Dec-2026, EPE 420 -> EPE 480): under a main material on 01 + 02 (also 4b) one sub-row per Settings SUBSTITUTE = the substitute's OWN ALERT numbers (`subst_subs`, same dict shape as `vp_subs`; its 'next (EPE 480 own):' line, its code in Item code, Customer / Line = the main material's); the 'next:' line of a material with a substitute (and of the substitute) reads 'next (EPE 420 own):' = `next_arrival_text` (5_Web too, same text; check_align accepts the label). 4_Status only (ALERT / 5_Web keep the 'Covered by' text).
  **ETA - PO / ETA - PR** on 02 + 03 (user 1-Dec-2026 'same as sheet 01'): right after 'Overdue in transit', visible, = `pr_po_text` + `eta_days` with the UNROUNDED Usage/Day (`_ms_eta_cols`; 03 in `_indirect_sheet`).
  **Band headers on 02 + 03** (user 4-Dec-2026, `add_scen_cols`): row 1 merged over each band (J:M, N:R, S:Y, AF:AI), the band's first column visible, the rest ONE collapsed outline group; Z1 = 'AGING - WITH OEM', AF1 = 'AGING - WITHOUT OEM'.
  **4-Dec-2026 layout of 02 + 03** (RULES_DETAIL): Usage/Day (without OEM) first in the without-OEM band (AD); 'Transit lead time (days)'; 'Safety stock (days of cover)' = ss / Usage/Day; customer picker = LAST 2 columns (AT:AU, `pick_take` / `pick_put`); rows grouped by Material type RM, PM, CS (stable = risk order inside, sub-rows stay under their material, `status_type_sort`); letters below are the old ones (now shifted). Sheet BOM before Module Plan.
  **REORDER POINT band + F:H group + 2 copied sheets** (user 4-Dec-2026, `status_rop_rows` + `status_extras`, src/15, last step of 4_Status): 02 + 03 end with 'REORDER POINT · when / what to order' (AJ:AT, after AGING - WITHOUT OEM AF:AI; row-1 label = the AGING look; AK:AQ = one collapsed column group (AJ + AR:AT visible; AJ in the group would join AGING AG:AI); every column of 02 + 03 width 11 = `STATUS_COL_W`, header row 2 tall enough to wrap, user 4-Dec-2026): Lead time, Service level (class), Safety stock + Reorder point = `ss_rop` (= MRP Daily), Open PO (`prpo_open_po`, dated, dead out), Inventory position = counted stock + in transit + open PO, Order by = today if position <= ROP else today + (position - ROP) / Usage/Day, Order qty = up to ROP + Usage/Day x lead time x `ROP_ORDER_LT_X`, Order qty rounded UP to whole weeks of Usage/Day (`ORDER_COVER_STEP` 7, user 5-Dec-2026), AR 'Order qty cover (days)' = order qty / Usage/Day = 7, 14, 21 ...; SCENARIO AS:AT (user 4-Dec-2026 'keep the exist calc, add 2 more column'): 'Order by (proposal)' / 'Order qty (proposal)' (renamed from '(21-day lots)' user 5-Dec-2026) = same order-up-to level in lots of Usage/Day x `ROP_ORDER_COVER_DAYS`, order when position <= order-up-to - one lot; per supplier / substitute sub-row too. Values computed BEFORE the scenario run (it overwrites supplier rows / SS_STATS). F:H (Line, Category, Item Category) = one collapsed group on 02 + 03. 1_MRP '16 ModulePlan' + '21 AlertPlan' + '09 Daily' copied in as 'Module Plan' + 'Lines Plan' (rows 1-3 left out = header row 1, user 4-Dec-2026) + 'MRP Daily' + '17 BOM' = 'BOM' (sheets 4-7; colour rules copied too; BOM / Module Plan / MRP Daily without rows 1-2, user 4-Dec-2026). BOM 'MIS BOM Name' = Index Module Model, else the customer's Settings MIS LINK (`read_user_inputs`).
  **PR sheet DELETED** (user 5-Dec-2026 'delete sheet PR'; was 4-Dec-2026 Direct + Indirect combined, `pr_sheet`) - do not rebuild.
  **Usage per module sheet** (user 4-Dec-2026, tab after 'Indirect Materials'; `usage_per_module_table` src/06, `usage_sheet` src/15): a copy of the PPC input sheet of the same name + computed summary columns (count / used by / not used by / same qty? / min / max / source = ONE collapsed column group, N:T today). Presentation only.
  **Column A = 'Material type'** (user 4-Dec-2026 'replace column A by a column I can filter RM / PM / CS', 02 + 03, `status_extras`): replaces 'Sr.'; RM / PM / CS by `_heat_grp` (the one RM / PM / CS rule), sub-rows too; the autofilter already covers A.
  **Dashboard column A = 'Material type'** (user 4-Dec-2026 'make column A same as column A at direct sheet'): RM / PM / CS (`_heat_grp`, sub-rows too, width 11, same note as 02), new first column inserted in `_dms_two_rows`; Item name is now column B.
  **Count date** (user 30-Nov-2026) after 'Physical count' on sheets 01 + 02 + 03 = `count_date` (Stock Check count date, else PPC Count date; only next to a counted qty).
  **Material Status** (user 30-Nov-2026): moved from 1_MRP (built there, copied in `make_daily_material_status`, then deleted from 1_MRP); table only, NO summary boxes / cards / notes under it (deleted, do not rebuild).
  Sheet 1: 'BOM Material Dashboard - Weekly' (columns = `DMS_WEEKLY_KEEP`, 5_Web look (user 27-Nov-2026),
  ONE row per material + supplier / substitute sub-rows (user 4-Dec-2026 'i dont need row like row 5 anymore': the grey detail row 'Stock zero from → to' + 'next:' under each material is DELETED in `_dms_two_rows`, do not rebuild; was two rows, user 27-Nov-2026): row = Item name, UOM, Estimated stock today, In transit, Usage/Day, Days of cover (+ all in transit) (`DMS_CHECK`, 1-Dec-2026; the Usage/Day parts = own collapsed group, also on 02),
  Days of cover, week chips; stock-zero text / arrival text stay in the collapsed columns (Short from, Arrival at plant) and on the supplier sub-rows; all other columns stay as ONE collapsed
  outline group; filter Days of cover < 22 on the VISIBLE 'Cover (filter key)' + 'Material (filter key)' (item name on the material, detail and supplier rows: filter 1 material, user 1-Dec-2026) right of the weeks, not printed (sub-rows hide with their material), print rows-fit A4 = `_dms_two_rows`). **Row outline** (user 4-Dec-2026): supplier / substitute sub-rows = ONE row group under their material (expanded, button above = material row; outline button 1 = one row per material); RM / PM / CS label rows stay outside.
- **2_WSA output** (user 4-Dec-2026, `src/14b`, restored from git `e3c1964^` `align_wsa`): `2_WSA_<run date>.xlsx` = the planner's WSA workbook, VISIBLE sheets only (user 4-Dec-2026 'hidden sheets from input WSA are not needed': every sheet hidden in the WSA file is left out + the parts only it uses, `wsa_hidden_sheets` / `_drop_part`; a Dashboard row reading one is removed in `sort_wsa_dashboard`; 4-Dec-2026 file: 76 -> 30 sheets; own formulas, Dashboard sorted highest risk first) rebuilt each run from `CAP[0]` (= `capture_run`: plan, stock, arrivals of THIS run, MIS / PPC); the WSA file is only read. Written before `commit_outputs(['inb','mrp','wsa'])`; no WSA file = no 2_WSA. It must not change any other output. **No aligned WSA plan in the other outputs** (deleted 4-Dec-2026, WSA frozen step 4). Planning layout = MIS / PPC: one material row + supplier sub-rows (`vp_subs`); back glass 333 = ONE pooled row + FLAT / KIBING sub-rows (user 4-Dec-2026, each sub-row = the old WSA sheet row). `materials_calc` (src/02) gives 3_Inbound 'Materials' / 'Below zero' (Balance = stock - prior demand).
- **5_Web.html** = only web page; news-app look (user 29-Nov-2026, Economist app screenshot: white, serif headlines, red kicker, top section tabs with red underline, bottom icon bar; own title, no brand copied); light theme; shows every BOM Weekly row and column (`DMS_INFO`), PO / PR ETA,
  Calendar + Weeks tabs (red = RM only); round red '↑' back-to-top button above the bottom bar after ~1 screen of scrolling (page + material page); 'AA' text size (85-150 %, default 115 %, content only); Summary detail lines = bullets (one per stock-zero period / arrival, same text) + Share pill on home + material page (user 29-Nov-2026). Presentation only.
  NO 'Reports' tab / Excel viewer inside 5_Web (deleted user 30-Nov-2026, do not rebuild); ☰ menu = views + material search only.
- **Daily email**: user's 18-Nov layout, no signature, no counts, facts only; short tables (user 3-Dec-2026): Critical = Material / Customer (SHORT name, NO production line, user 3-Dec-2026; `cust_short`, `EMAIL_CUST_FILLER`) / Cover / Stock zero / Situation (never blank: in transit / PO / PR ETA days late vs stock-out, or 'No PO and no PR yet'; no 'not covered' text, user 3-Dec-2026); ETD = Material / Customer / Deliveries / quantity / Next ETD / PO delivery date (PPC PR_PO, dead supplier left out) / Situation (user 5-Dec-2026: same `note` text as Critical, from the material's ALERT row `_etd_arow`); NO Supplier, NO Arrival-at-plant column, NO 'Needs attention'. **Formal + Outlook** (user 5-Dec-2026 'formal like html email but can open in outlook', replaces 3-Dec 'HTML only'): `6_Email_<date>.html` = formal look, every style INLINE (`EM_ST`, Calibri, navy headings; Outlook ignores `<style>`), ONE CARD PER ROW at every width (user 5-Dec-2026 Outlook iOS screenshot 'I dont want table like this': no tables, no media query; red bar = critical, navy = ETD) + `6_Email_<date>.eml` = the same html, 'X-Unsent: 1' = Outlook opens a new draft with the subject (`write_email_eml`); no To / Cc file (user adds recipients).
- **5_Web 'Review' tab** (`review_panel_html`, was 8_Review.html; moved user 29-Nov-2026): challenges 4_Status only - EXACTLY 3 questions each for S&OP / Production / Supply chain manager + planner answers (S&OP + Supply chain = RM only, Production = all materials), from ALERT rows + the finished 4_Status; no new number. NO 'Supply plan' / 'Logistics' / 'Holiday risk' call-outs (deleted user 30-Nov-2026, do not rebuild). Detail: RULES_DETAIL '5_Web Review tab'.
  News style (user 29-Nov-2026, weekly S&OP meeting): headline = the finding (count + date), question small under it, why-it-matters line, red 'Decision needed'; top story + 'Headlines' list on top.
  Readable layout (user 29-Nov-2026): folding cards (red open), each line = numbered bold material name + red flag tags + one bullet per fact, lists as sub-bullets; same text. Arrival quantities = quantity AND days (`qty_days`, as every output).
  Material page (user 29-Nov-2026): pills Overview / Arrival / Weeks / **Review** = only the Review lines that name that material (same text; `_rv_it` keeps the row).
- **Supplier sub-rows** (user 28-Nov-2026): a material with Settings ALLOWED VENDORS (even ONE supplier, user 2-Dec-2026: 356 / 280 / 268 like 312) gets one sub-row per supplier under its row on ALERT,
  Material Status, 4_Status BOM Weekly (directly under the material row) and 5_Web Summary = `vp_subs` = the Action List supplier rows (`vendor_pools`); no code / Sr. (checks skip them). **Calculation per supplier** (user 2-Dec-2026 'I want calculation for each supplier, not combine', every output): a sub-row has its OWN Usage/Day (+ its parts, ETA PO / PR, SAP / count), days of cover, risk, stock-zero, arrivals as days = the usage of the customers whose FIRST allowed vendor it is (`px['pl_need']` in src/12, `cust_vendors`); a customer with no vendor rule is split over the usable suppliers by stock + in transit; a supplier no customer may use = no usage ('-', not counted). Its stock-zero projection takes off the SAME plan (its share of customers without a vendor rule too, user 3-Dec-2026). Own days do NOT add up to the material row (each supplier's production days differ). 333 = already one row per WSA sheet. Same vendor under 2 names (open PO 'Huitian' = In Transit 'SHANGHAI HUITIAN ...') = ONE row (`_sup_key` uses `_vend_hit`, user 1-Dec-2026); punctuation + trailing CO / LTD / LIMITED / INC ignored (`_vend_base`; 5-Dec-2026 RTV 'CO,.' vs 'CO.,LTD' = 2 rows); the rest = Settings **SUPPLIER SAME AS** (name | same as; look-alike pairs not matched = listed there + WARNING, `VEND_ASK`).
- **ETA - PO / PR columns, Pending GRN, POD / STATUS, Arrival at plant as days of cover** = information only, in no calculation (the PR_PO PO lines themselves = Open PO, cover 3 only).
- **A4 print**: ALERT / Action List `print_a4`; BOM Weekly `print_rows_fit`.

## Numbers register (enforced by `check_rules.py`)
USER = planner decided: never change without asking. DEFAULT = unconfirmed: don't change silently, ask when it matters.
A number not listed = DEFAULT; add it here + `check_rules.py` when touched. Change code + this table + check_rules.py in ONE commit.

| Number | Value | Owner |
|---|---|---|
| Every day threshold | material's transit lead time | USER |
| `COV_RED_DAYS` | 7 | USER |
| Web colours / weeks | red <7, light red 7-21, grey 21+ / 16 weeks | USER |
| `BOARD_MAX_DAYS` | 63 | DEFAULT |
| `CONSUMABLE_CODES` | 7 codes | USER |
| `LEAD_TIME_RM` / `LEAD_TIME_CSPM` fallback | 49 / 14 | USER |
| `PLAN_AVG_DAYS` | 49 | USER |
| `CUST_TARGET_DEFAULT` | Pepper 3000, Lucky 7 3000, Crimson 3600, SB 3600, Snowflake 4000 OEM | USER |
| `ALERT_HORIZON` / `RISK_DAYS` / `RELEASE_WINDOW` / `ETD_SOON` | 112 / 5 / 7 / 7 | USER |
| `RESCHED_OUT_X` / `SHORT_HORIZON` / `ATA_SHOW` / `MOVE_DAYS` | 3 / 60 / 4 / 14 | USER |
| `DASH_STEP2` / `DASH_BLUE1` / `DASH_BLUE2` / `DASH_MIN_LT` | 14 / 14 / 39 / 14 | USER |
| `PRINT_MAX_COVER` | < 22 days | USER |
| `PRINT_MIN_SCALE` | 55 % | DEFAULT |
| `INPUT_MAX_AGE_DAYS` (input file age warning; Settings row / `--max-age`) | 2 days | DEFAULT |
| Safety stock method (`ss_rop`) | service level: z x sqrt(LT x sd_day^2 + Usage/Day^2 x sd_LT^2); ROP = Usage/Day x LT + SS | USER |
| `SS_SL` service level % | AX 98, AY 97, AZ 95, BX/BY 95, BZ 92, C* 90, PM 90 | DEFAULT |
| `SS_LT_SD_PCT` (lead time log < 2 shipments) | 25 % of lead time | DEFAULT |
| `ROP_ORDER_LT_X` (4_Status order qty = Usage/Day x lead time x this) | 1 | DEFAULT |
| `ORDER_COVER_STEP` (4_Status Order qty in whole weeks: cover divisible by this) | 7 | USER |
| `ROP_ORDER_COVER_DAYS` (4_Status scenario lot = Usage/Day x this) | 21 | USER |
| `IT_STATUS_ONLY` / `UNLIMITED_CODES` | False / none (Settings UNLIMITED MATERIALS only, blank = none, 4-Dec-2026) | USER |
| PPC line without ATA (no Final AtA column) | Revised ETA Port + 5 | USER |
| PPC In_Transit line needs | ETD + ETA + BL# + Final AtA | USER |
| Status WATCH | lead time + 14 | USER |
| Tracing / In_Transit read stop | 2+ points / 500 empty rows | USER |

## How to work on this repo
1. Get a concrete symptom first (material code, sheet, value shown, value expected). Don't guess.
2. Reproduce with the real input files (uploaded by the user; not in the repo).
3. Prove the fix: `python regress.py baseline <inputs folder>` on the OLD code, then `python regress.py check` on the new (output/regress/,
   same day; = `compare_outputs.py`: sheets, rows, column totals, every cell value + formula); before/after table for affected materials.
4. Python 3.9+: no same-kind quotes inside f-string expressions. Check:
   `/usr/bin/python3.11 -c "import ast,glob;[ast.parse(open(p).read()) for p in glob.glob('src/*.py')]"` and `python check_rules.py` (PASS).
   After the run: `python check_align.py` (PASS = same material, same field, same value in every output).
5. LOGIC changes only (calculation, mapping, projection, date, stock, plan, vendor rule): run the `output-checker` subagent (tell it
   the before-script, e.g. `HEAD~1`), fix proven findings, max 3 rounds; show its verdict. Not for text / label / colour / layout.
6. **A symptom material is only an EXAMPLE.** Find the root cause, fix the RULE for ALL materials with the same pattern, no hardcoded
   codes in every output. Show before/after for every material that changed + similar ones that did not change and why.
   Prompt template the user sends:
   > Symptom (example only): material ___, sheet ___, shows ___, expected ___. Find the root cause in the logic and fix the rule for
   > ALL materials with the same pattern. No hardcoded codes. Apply to every output. Show a before/after table of every
   > material that changed, plus any similar material that did not change and why. Build the recommended option.

## Working with the user
- First correct the user's grammar (US English), restate as a developer requirement, then answer. Simple language.
- After every script change: run `python build_single.py` and send the tested `dist/update_inbound.py` + fresh 1_MRP / Inbound outputs, one line on what changed.
- **Conflict with a rule = say so FIRST** (user 28-Nov-2026, after the 'next:' line was built as quantities): before building any text / column that shows a number of a rule above (arrivals, cover, stock, unit), check it against 'Calculation rules'. If the request conflicts with a rule, say so in the first reply and build the rule-compliant option; use the rule's own function, never copy a similar display from another output. A check must test against the rule's source (e.g. the real 'Arrival at plant' column), not against another output built the same way.
- Fewer messages: when choices are open, build the recommended option and say so; ask only when the answer changes the numbers.
- Say when a new session is better (context summarized + task done, big new feature, new day's run). Handover: branch -> PR to
  master on request, the 5 input files to upload, open points below.

## Known data quirks (NOT bugs)
MB52.xlsx date = Windows file date. PPC Count second list at row 170 = scratch (user 29-Nov-2026), ignored. MRP Daily supplier rows stop at 0 (unserved demand
not shown there, user 29-Nov-2026 'no'). 
268 = back glass, 280 = front. 'Clenera' vs 'Cleanera' Crimson = fix on Settings. 
updated yet. DMS 'Other Materials' mostly 'No demand' (PPC Count col K XLOOKUP).

## Open points (ask the user; remove when answered)
- PPC 'PO' sheet has NO delivery date column: 88 open PO lines (glass 333 469,811 / 312 336,900 / 356 57,000, CS / PM) have no date when the PO has no PR line -> left out of cover 3 + ETD alert (Check + WARNING). Ask: add the delivery date (ME2M / EKET schedule line) to the SAP PO export.
- WSA frozen step 4 DONE (4-Dec-2026): WSA file dropped. Check with the planner: tape RMTAP00000018 lead time fell from the old WSA median 45 to the 49-day fallback (set 45 in Settings TRANSIT LEAD TIME if wanted); invoice MSBV260239-1 EPE 420 vs 480 is no longer overridden by the WSA PO + BL# (MIS Final RM Code decides: one shipment moved to EPE 480). Ask: is the MIS code right?
- Substitute RTV drum RMRTV00000006-DCR (DR) / RMRTV00000013 (ML): no KG conversion known -> substitute cover blank. Ask: KG per DR / per ML (PPC Count row).
- A counted material whose SAP GR is posted BEFORE its count date is also in stock twice (count + pending line). Not in 5 A. Ask: drop those too?
- Usage per module: a plan customer without a column on the sheet = its demand is not counted (WARNING `upm_check`). Ask: add the column. Index Module Model + `cspm_from_bom` (no-plan fallback) are no longer needed for BOM data - delete next if still unused.
- Speed (~70 s): which outputs are opened daily + 'Timing:' line from user's PC - not answered.
