# RULES_DETAIL.md - full rule detail for update_inbound.py

Read the section you need when a task touches that area. CLAUDE.md (repo root) holds the short version that loads every session.
This file = the full CLAUDE.md of 26-Nov-2026 (before the trim), unchanged below. New detail goes here; the one-line rule goes in CLAUDE.md.


Context for Claude sessions working on this repo. Read it before answering questions about the script.
Trimmed Nov 2026: this file holds the rules that apply TODAY. Change history, proofs and old numbers are in git
(`git log -p CLAUDE.md`; the full pre-trim version is the commit before "Trim CLAUDE.md").

## What this is
`update_inbound.py` is one script for the raw-material planner (USA plant, solar modules). Inputs (same folder as the script):

| Input | Used for |
|---|---|
| `WSA - Raw Material planning per day.xlsx` | Planner's sheets per material: deliveries (PO, BL, ETD/ETA, status), WSA demand/balance |
| `MRP.xlsx` -> **PPC file** (user 1-Dec-2026 'moved all sheets from MRP to PPC, i will delete MRP input') | Settings, Index, Common Name, Material Group, Batch Master are now sheets of the PPC workbook. src/02: a PPC file with a 'Settings' sheet = `USER_MRP` (every reader of these sheets unchanged; `_RedirWB` base = the PPC file itself); an MRP.xlsx still in the folder is NOT read (NOTE); no Settings in PPC = old MRP.xlsx search. Input check opens the PPC file once (book shared for key 'MRP'). Test 1-Dec-2026: old code + MRP.xlsx vs new code without MRP.xlsx = same numbers in every output (only the 'Read this run from' / note texts differ). Old text: Planner's workbook: **Settings** sheet (targets, OEM customers, substitutes, ALLOWED VENDORS, transit lead times) + **Index** sheet (table 'Customer \| OA \| Module Model' = plan customer -> Module Model, `index_models`, 1-Dec-2026). Settings only is valid (`_is_user_mrp`) |
| `MIS RM Dashboard - WSA.xlsx` | MIS: Total Plan Req, Standard BOM, In Transit, RM Status (OEM JW), master data |
| PPC sheet `MB52` (else `MB52.xlsx`) | SAP stock (Unrestricted + Quality Inspection). User 20-Nov-2026: "Find MB52 sheet from PPC from now on" (`ppc_mb52_sheet`, `USER_MB52_SHEET`); MB52.xlsx only when the PPC file has no MB52 sheet. MIS MB52 gives names/keys only |
| `PPC*.xlsx` (optional) | **Module plan** = `WSA_Arizona_OEM Prod Plan` (user 1-Dec-2026, replaces WSA Plan / OEM Plan / Revised Plan): blocks side by side, one per line (USA Line 1-4, OEM lines Imperial / Runergy-1 / Runergy-2, Arizona-1 / -2), line name over 'Wp / Customer / Qty / MW', one row per date (`read_block_plan`); the daily table ends where the dates stop going forward (the monthly MW summary under it is NOT plan). EVERY line counts. No Module Model on it. PPC BOM 'Customers' column (user 1-Dec-2026 'customers use same BOM') = every plan customer that uses that FG Material's BOM, comma separated (`bom_cust_names`): each name -> the plan spelling (`_bom_cust_plan`: same name, else same letters / digits or one starts with the other, one match only; 'PGR-Ho Fel' = 'PGR Ho-fel - Fundamental'); each listed customer gets the FG Material's rows (`bom_rows_std`). A plan customer on NO list keeps the MRP.xlsx 'Index' Module Model link (`index_models` / `PP_MODELS`, same model up to '-MC4'); listed on 2 FG Materials = first one + WARNING; a listed name not in the plan = NOTE. No list and no model = MIS Standard BOM via MIS LINK (console NOTE). First effect (1-Dec-2026 inputs): Banita + Rowdy Creek moved from MIS Standard BOM (Banita (Encap): G12R Frame RMALF00000131, JB RMJUB00000167) to the BIN-21-625 PPC BOM (Frame 30HS RMALF00000206, JB RMJUB00000072); PGR Ho-fel got the BIN-08-585 PPC BOM (packaging included). **BOM SWAP + BOM QUESTION** (user 1-Dec-2026 'Banita and Rowdy Creek need 131 and 167 ... can I have a settings ... always check my bom and mis bom and ask me'): `bom_mis_questions` (src/06, run before the RM plan) - per plan customer + line: MIS BOM = 'Total Plan Req' BOM Name of the linked MIS customer on that line ('_IM' etc. stripped from the customer), else MIS LINK BOM; PPC codes (after BOM SWAP) vs MIS 'Standard BOM' codes grouped by the MIS material group (alias folded); a group with a different code on both sides = one question per PPC code (lines merged; all the customer's lines = blank). Shown: console + 7_Summary 'NOTE: BOM QUESTION', 1_MRP Check (High, 'PPC BOM and MIS BOM differ - which one?'), Settings BOM SWAP rows with empty Use. Settings section 'BOM SWAP' (read_settings sec 'w'): Customer (plan spelling via `_bom_cust_plan`) | Line (blank = all; `_line_key`) | PPC BOM code | MIS BOM code | Use: MIS = the MIS code of the row, PPC = PPC BOM right (question stops), or a code. Applied by `swap_codes` / `bom_swap_map` in `ubom_rate` (+ `ubom_rate_any`), `bom_usage` (RM + CS), `cspm_from_bom_pp`, and per line in `rm_plan_from_mis` (a customer with a line-only row gets usage per line; modules on no line = all-line usage) -> 1_MRP and 2_WSA PPC_Plan_Req. Low Check row 'BOM SWAP used'. Test 1-Dec-2026: Banita + Rowdy Creek frame 206 -> 131 (all lines), JB 072 -> 167 (Imperial only) = the MIS split; open question PGR EPE 024 / 045 vs MIS RMEVA00000122-DCR. Safety (checker 1-Dec-2026): a swap target goes through the alias; a raw-material target that is no planned material (`KNOWN_MATS` = MIS blocks, e.g. MIS-only '-DCR' code) is NOT applied + WARNING (demand would be lost); a target the customer's BOM already lists (its '_Alt' line) = that line counts once (no double); `check_bom_swap` warns for a customer / line not in the plan (e.g. 'IM') or a PPC code not in that BOM; an '_Alt' line is not asked separately from its standard code. Check sheet summary counts every area (incl. 'Your BOM'). PPC BOM code with a suffix ('RMEVA00000122-DCR'): CODE does not match it, so it is never planned -> WARNING 'not a material code the script plans' (src/03, rule 8), use the base code (user 1-Dec-2026 PGR: EPE 024 x 5.1 was wrong = EPE 440 053 x 2.55 + EVA 440 122 x 2.55). -DCR STOCK (user 1-Dec-2026 'Yes count -dcr'): src/03 after the tape step: every alias code ending '-DCR' (linked by MIS Common Name, not a tape / Adhoc conversion) adds its MB52 stock (main + warehouse) and JW to its material, factor 1 (`DCR_OF`, alias_factor 1 so it is not 'alternate stock not counted'); unit differs (RTV 006-DCR DR vs KG) = WARNING, not counted. Counted material (PPC Count) = the count only: the physical count covers the -DCR rolls on the shelf (checker 1-Dec-2026: EPE 053 counted 20-Nov held the DCR rolls; 17-Nov Daily Count put the DCR busbar under the base code) - Check row '-DCR stock in the physical count'; not counted -> Check '-DCR stock counted on its material'. SAP (MB52) column includes the -DCR codes. Stock Data lists the -DCR MB52 / JW lines of materials that are not counted. In transit already followed the alias. MB52 source = PPC MB52 sheet when present: a -DCR row only on MIS MB52 (1-Dec-2026: RMALF00000119-DCR 10,000 SET) is not seen. **MIS BOM FIRST** (user 1-Dec-2026 'BOM in MIS is now more updated than mine ... scanning MIS BOM first to calculate then go to my BOM for material that can't find from MIS BOM'): `mis_first_rate(cu_n, c, bn, q_mis, line)` in `rm_plan_from_mis` (per customer; per line when the customer has a line-only Settings row, `bom_line_keys`) and `bom_usage` / `bom_usage_src` (Action List). Order: Settings BOM SWAP Use = PPC (`_ppc_forced`: your code used, its MIS code 0) > MIS rate (STD_RATE / Total Plan Req rate of the BOM Name) > your BOM rate only when the MIS BOM (`MIS_BOM[bn]` codes + groups, `MGRP` = Standard BOM column I) has neither the code nor its group; no MIS BOM for the customer = your BOM. CS / PM: MIS Standard BOM has no CS/PM codes (RM only) -> your BOM. MIS '-DCR' codes: Total Plan Req / added materials use the base code (src/03 extra_, rm_plan req via alias). First effect (1-Dec-2026 real inputs): 15 RM changed - frame / JB back to MIS 131 / 167 for Banita + Rowdy, PGR EPE 024 -> MIS EPE 440 053 + EVA 440 122 (2.55 each), busbar 0.029 -> 0.026, RTV / potting / tapes per MIS; labels + EVA strip 127 stay on your BOM. Checker fixes 1-Dec-2026: a '-DCR' code uses its base code's unit + conversions (`_ucode` in bom_unit / to_bom: MIS RTV 006-DCR 0.00122 DR x 270 = 0.3294 KG); Action List `cust_row(cu, line)` passes the BOM Name of the target's line ('_IM' -> JB 167 for the Imperial targets); BOM DIFFERENCE groups also for planned alias codes (PGR EPE 024 vs MIS 122). Testing tip: never `git stash` while a run is loading src/. Testing tip: an openpyxl-saved MRP.xlsx copy loses cached formula values (TRANSIT LEAD TIME '=7*9' became blank) - replace formulas by their values in a test copy. Missing sheet in a found PPC = ERROR (`INPUT_SPEC`); **qty per module** = `BOM`; physical count = `Count`; `GR` (reference only); `In_Transit`; `PM_CS_Usage` |

Outputs: `1_MRP_<date>.xlsx`, `3_Inbound_<date>.xlsx`, `4_Status_<date>.xlsx`, `4b_Status_L1-4_<date>.xlsx`,
`6_Email_<date>.html`, `7_Summary_<date>.txt`, `5_Web_<date>.html` (the ONLY web page). Run: `python update_inbound.py` (Python 3.9+, pandas, openpyxl, lxml),
~50-100 s. Every run aligns the WSA planning sheets in a TEMPORARY copy (step 1 = calculation + `align_wsa(src, AD, dest)` into a
`wsa_work_` temp folder, step 2 = normal run on that copy, then the copy is deleted; `--no-align` skips = numbers differ, `--keep-old` keeps older outputs). Last console line: 'Timing: ...'.

**THE PLANNER'S WSA FILE IS NEVER CHANGED** (user 11-Nov-2026, option A; frozen since 3-Dec-2026). **2_WSA OUTPUT RETIRED** (user 3-Dec-2026
'Step 3: retire the 2_WSA output', WSA frozen step 3): the aligned copy is no longer saved; 'wsa' is in `RETIRED_KINDS` (an older 2_WSA file goes
to `backup/` at the next good run), `commit_outputs(['inb','mrp'])`. Deleted with it: `sort_wsa_dashboard` / `_wsa_dashboard_to` / `DASH_MAP` /
`DASH_CODES` / `CAT_COL` (Dashboard sort of the 2_WSA file), `_ref_formula_counts` (#REF! check), `_wsa_tidy` / `WSA_OLD_DIR` (leftovers of older
versions), the 'WSA DAILY BUILT' console lines; check_align '2_WSA row 4 vs MRP Daily' check. Test 3-Dec-2026 (regress, real inputs): 1_MRP,
4_Status, 5_Web, 6_Email SAME; 3_Inbound only '02 Summary'!B4 Source file ('2_WSA_<date>.xlsx' -> your WSA file name); 7_Summary without the
2_WSA lines. Why step 2 still runs on the aligned copy: `--no-align` (your frozen file as it is) changed 283k cells of 1_MRP (333 split per
sheet, stock, usage, in transit) - open point.

**ONE LOGIC, TWO PLACES (standing rule; was 'two daily outputs' until 2_WSA was retired 3-Dec-2026).** The aligned WSA plan (internal step-2 input -> 3_Inbound) and 1_MRP must tell the same story.
Every calculation / mapping rule asked for one is applied to BOTH in the SAME change, without being asked; say in the reply how, and
show both in the before/after comparison. Only presentation choices the user placed on one sheet stay there. If a rule cannot apply to
the other output, say why and ask. Shared logic (one source, check both when changing):

| Logic | Aligned WSA plan (internal) | 1_MRP |
|---|---|---|
| Stock = MB52 + PPC count rolled forward + JW at the OEM | Balance on today's row (`align_capture`) | `b['stock']` |
| Demand = module plan x BOM, every line (OEM included) | `PPC_Plan_Req` SUMIFS | `b['plan']` |
| In transit = PPC In_Transit ONLY, pending qty, plant arrival date (late lines on today) | PPC In_Transit -> column T | PPC In_Transit via `ppc_it_rows` (`ships`) |
| Material of a shipment = your WSA PO + BL# first, then description + supplier + RM Code | `ppc_arrivals` / `read_ppc_in_transit` | `normalize_in_transit` (both use `map_in_transit`) |
| Front / back glass = two materials | one sheet per glass (`_glass_split`) | per material |
| Supplier <-> customer = Settings ALLOWED VENDORS; stock by supplier = MB52 batches / count by supplier | 333 on 2 sheets (`_wsa_shared`) | supplier rows, `allocate_lines` |
| ALLOWED VENDORS on the projection (`vendor_pools`) | AK / AL columns, V subtracts the lock | `_mrp_vendor_pools` -> `x['S']` minus lock |
| ALERT list (`alert_eval`, `alert_why`, `build_alert_rows`, built ONCE) | NO ALERT sheets in Inbound (user 21-Nov-2026: "Daily inbound, delete all sheet alert"; `add_alert_inbound` adds only 'ETD alert') | first tab 'ALERT' (`write_alert_sheet`) |

## Key rules (how the numbers should behave)

### Demand, stock, plan
- **Demand = module plan x qty per module**, by customer and line (not the WSA sheet demand). Plan = PPC `WSA_Arizona_OEM Prod Plan`,
  every line (`ppc_plan_sheet()` / `read_block_plan()`; see Inputs).
  Without a PPC file: `Production Plan` sheet of MRP.xlsx. Qty per module = PPC `BOM` for the customers it lists, else MIS Standard BOM.
  Plan customer -> MRP customer only through `LINKS` / Settings MIS LINK (`link_override()`), never exact spelling.
- **Stock = MB52**, replaced by the PPC `Count` sheet ONLY (newest date column with a number; a 0 there is a real 0), rolled forward
  (count - usage + GR since count). No PPC file = no counts (WARNING). MRP.xlsx / old 1_MRP 'Stock Count' are never read for counts.
  PPC Count = its MAIN table only (`_count_main_table` cuts a second list; the list at row 170 = scratch, user 29-Nov-2026). Count sheet layout since 19-Nov-2026: the count column is
  'Physical Count Qty_BOM' (BOM unit; text 'no counting' = not counted) + ONE 'Count date' column (user 19-Nov-2026: "must read Physical
  Count Qty_BOM and Count date"). `_count_main_table` puts Qty_BOM / Quantity into the 'Count Closing Stock (BUN)' column renamed
  'Physical Count Qty' (MRP unit stays: RTV 006 plans in DR, 39,460 KG / 270 = 146 DR; CS / PM use Qty_BOM). 'SAP Closing Stock (BUN)' is not a count.
  Same Key + Qty_BOM + Count date as an earlier row = duplicate, counted once + NOTE (ribbon 036 rows 16/17). A material counted under
  2+ codes rolls forward from the OLDEST count date of the codes with stock > 0 (busbar 047 17-Nov; alias counted 0 on 19-Nov does not reset it).
- **4_Status Count date** (user 30-Nov-2026 "insert Count date into sheet 01 and 03"): `count_date(code)` in src/07 next to `stock_src` = STOCK_EST date
  (the count the 'Physical count' column shows; multi-code material = oldest count with stock), else PPC Count 'Count date'. BOM Weekly: `_bom_weekly_keep`
  (in `DMS_WEEKLY_KEEP`, so 5_Web shows it too); Material Status: `_ms_count_date` on the 4_Status copy. '-' when not counted. Presentation only.
- **PPC GR layout** (user 30-Nov-2026 'GR updated with new layout'): `gr_cols` = ONE column rule for `read_ppc_gr` + `_gr_double_index` (5 A):
  quantity 'Qty in unit of entry', else 'Quantity' (new layout, unit = 'Unit of Entry'; `UNIT_SHEETS` 'a|b' unit columns); sign Debit/Credit 'H' = minus,
  else Movement Type 102 / 122 / 162 = minus (`GR_REV_MVT`, DEFAULT), else the qty's own sign; invoice = 'Reference' (`GR_INV_HEADS`).
- **PPC sheet `GR` = REFERENCE ONLY** (user 20-Nov-2026: "GR sheet is for reference only, don't count it in any calculation yet"):
  `read_ppc_gr` -> `GR_REF` (Qty in unit of entry on Posting Date; material via MIS MB52 Final Material Code + alias). Received since count
  stays 'PPC GRN' on 'GR. Date' of PPC In_Transit (`GR_LINES`; was MIS In Transit until 21-Nov-2026); in transit is NOT reduced by SAP GR (tried and reverted 20-Nov: SAP GR is a day
  ahead of MIS, so receipts were counted twice). 4_Status columns after 'Pending GRN Qty' (BOM Weekly in `DMS_WEEKLY_KEEP`,
  BOM Daily, RM dashboards): `GRR_HEAD` 'SAP GR since count (PPC GR, reference)' (`gr_ref_since`; not counted = '-') and `GRL_HEAD`
  'Last SAP GR (posting date)' (`gr_ref_last`). 333 on 2 sheets shows the material total on both.
- **A receipt always goes to ITS OWN supplier** (user 21-Nov-2026 answer '2'): `read_gr_lines` keeps each PPC GRN line's 'Supplier Name'
  (`GR_SUP`); `estimate_counted_stock` stores the receipts since the count by supplier (`STOCK_EST[m]['rec_sup']`); `apply_count_by_supplier`
  splits only count - usage by the count share and adds every receipt to the supplier row of its supplier (first word match; no row = new
  row). 21-Nov: FLAT invoice 81117080 (5,400 x 312 + 5,400 x 333) -> FLAT only (312 KIBING 51,219; 333 SB Back 51,981 / Subanci Back 42,700).
- **BASE DATE = MB52 file date** (= the PPC file save date when MB52 comes from PPC) when older than today (`base_d0()`): everything is calculated from it, a count dated on / after it is
  taken as on it; an old MB52 = today's stock (no roll-forward). File names keep the run date. Console 'BASE DATE ...'.
- **OEM counts** (user 1-Dec-2026 "dont ignore OEM production plan" + "count JW stock too"; replaces the 28-Nov-2026 'OEM in NO calculation' rule):
  the OEM lines of the plan sheet (Imperial, Runergy-1, Runergy-2) are demand like USA Lines 1-4, and the **JW stock at the OEM** (MIS
  'RM Status for OEM JW' col L) is in `b['stock']` (= 'Estimated stock today' everywhere, 2_WSA Balance). No OEM step, no `oem_names` / `jw_out`
  / `WSA_OEM_IN_BALANCE` any more (deleted). Why: OEM is now by LINE, and Banita / Rowdy Creek / Pepper / Lucky 7 run on both USA and OEM lines -
  the old by-customer rule dropped their USA-line plan too. A NEGATIVE JW total of a code = 0 + WARNING (not stock; RTV -437.4 on 1-Dec-2026).
  Supplier rows never hold JW: the supplier split uses `plant_stock(b)` (= stock - JW). Action List only (presentation): 'Stock' = stock incl. JW
  (formula = Stock Data 'Stock' + 'to OEM'), 'to OEM Stock' = the JW part; with-OEM columns = all lines + Stock; without-OEM columns = USA Lines
  1-4 (`NO_OEM_LINES`) + Stock - to OEM Stock. Settings CUSTOMER DAILY TARGET 'OEM' column = Action List with / without OEM target only.
  **Line BOM variant** (checker 1-Dec-2026): MIS runs 'Imperial Star' with '500 TC G2G_G12R_USA_35HS_IM' (JB 167, not 072); a plan customer on a
  line where MIS uses a variant of its linked BOM (same MIS customer + BOM name + a suffix) gets that BOM for that line only (`line_variant`,
  customer name unchanged = ALLOWED VENDORS still apply). MIS-only requirement rows count only on lines the PPC plan does not have (no double Imperial).
- **Arizona ignored** (user 1-Dec-2026 "ignore Arizona plant"; replaced the same day's 'Arizona = own plant' + 1_MRP '26 Arizona' sheet, deleted -
  do not rebuild): `is_az_line(ln)` (= `_line_key` 'Arizona'). PPC Arizona-1 / -2 rows are dropped in `ppc_plan_sheet` (not in any plan, model, link,
  target, 2_WSA, ALERT); MIS Total Plan Req 'Arizona' rows fail `plan_line_ok` (not in the MIS plan, Check compare, MIS-only requirement or link votes
  through `tp_ok`). MIS RM Status 'USA ARIZONA' stock is not read (USA stock = MB52 plant 1602 + JW only).
- **Substitutes = SEPARATE materials on EVERY sheet** (user 25-Nov-2026: "Show material and its substitutions, e.g. EPE 480 and EPE 420,
  SEPARATELY on every sheet and dashboard: each with its own stock, plan, in transit and arrivals ... when calculating inv days show when and
  what quantity is covered by which material and its substitution code"). A Settings SUBSTITUTES code that is itself an MRP material (own
  block: EPE 480 RMEPE00000024 for EPE 420 RMEPE00000045, label 012 for 098) is NEVER folded into the other code (alias loop in `prepare_mis`:
  `if c_ in blocks: continue`) - not its stock, not its count, not its PPC In_Transit lines, not its WSA column T. Nothing is pooled any more
  (POOLG / group target / grp_* helpers deleted): Action List, MRP Daily / Weekly, MRP by Line, RM Issues, ALERT, dashboards = own numbers.
  `SUBG` (main -> [(sub, factor, use from, use until)]) feeds `sub_cover` (end of `build_alert_rows`): day by day, stock never below 0, the
  main code uses its own stock + arrivals, the substitute's stock + arrivals LEFT AFTER ITS OWN PLAN cover the rest -> `r['subcov']` (Days of
  cover per code, own cover to, substitute periods + qty, stock-zero periods with it) + `r['subnote']` (ALERT name note, email Situation).
  Shown: ALERT note, 4_Status BOM Weekly column `SUB_HEAD` 'Covered by substitute' after 'Days of cover (stock only)', web page Details 'Covered by
  substitute', email Notes. The substitute row sits right under its material on the ALERT (self-check exempt). Presentation only - classes,
  dates and projections are each code's own. 25-Nov: EPE 420 own zero 07-Dec (was 23-Dec pooled); EPE 480 counted 22,235 (was SAP 340,072 and
  its count added to 420), in transit 436,622 (2 x 218,311, 0.60 MM lines MSBV260229-3/-4, were on 420).
  Still folded (same material, other code): busbar 016 / 032 / 005 / 033 (not MRP blocks), tape roll lengths (CODE_SWAP), CS/PM '_Alt'.
- **CS / PM '_Alt' lines = the SAME material** (user 20-Nov-2026: "532 is alternate of 004, separately creates confusion"): PPC BOM 'Line #'
  = '<standard>_Alt' (PMPKM00000532 -> PMPKM00000004) -> `cspm_alt_fold` / `CSPM_ALT`: the alt line is used only when that customer / model
  has no standard line (never on top - it doubled the wrapping-roll demand), its count stock (`cspm_alt_stock`), MB52 and GR since count
  (`estimate_counted_stock`) go to the standard code; one row on every sheet, not offered on Substitute Advice. RM busbars 047 / 048 are
  two materials (both in every module); their Settings SUBSTITUTES (016 / 032, 005 / 033) are already in their stock (PACK_FACTORS alias).
- **Settings UNLIMITED MATERIALS empty = the script list `UNLIMITED_CODES` (523 / 338) stays** (user 22-Nov-2026); help sentences under
  UNLIMITED / ALLOWED VENDORS are not read as rows. MIS LINK overrides of customers not in this run's plan are still written to the Settings sheet.
- **Action List supplier rows** (glass per supplier + every material with a Settings ALLOWED VENDORS rule, user 28-Nov-2026: RTV 006 DOW / HU):
  'Usage per module by customer' = only the customers allowed that vendor (a customer with 2 vendor rows is on both); none ->
  'no customer may use this vendor' + Priority 'No demand' (312 FLAT). Settings name = batch Make by `_vend_hit` ('HU' = SHANGHAI HUITIAN, one row).
  Projection of a supplier row: 333 = its WSA sheet; dead supply (312) = pooled minus `dead_cum`; else = `vendor_pools` pools[vendor] (own
  balance; RTV DOW is used first by Pepper / Lucky 7, then HU), stock-zero floored from its own stock. Customers ('Lines' column) = every customer whose Settings rows allow
  that vendor, deduplicated (312 KIBING was 'SB Energy G12R, SB Energy G12R').
- **Count by supplier: usage since the count NOT from a dead supplier** (user 28-Nov-2026 '2 = yes', checker finding: FLAT 312 was charged 5,046 PC
  of usage by count share although no customer may use it -> KIBING too high, 312 'Days of cover (stock only)' 13.9 instead of 13.0):
  `apply_count_by_supplier` splits count - usage over the suppliers a customer with demand may use (count share); a supplier `count_dead_sup`
  marks dead (= the `vendor_pools` dead rule, known before the projection: every customer with demand tied, plan fully split, OEM out) keeps its
  count; only when the usable suppliers are used up does the rest come from it (never below 0). Same split in 1_MRP and 2_WSA (AK lock = dead
  stock + arrivals: 62,604 -> 67,650 on 25-Nov). Stock Check supplier rows: Usage since count = count + received - estimate (adds up per row).
  312 on 25-Nov: KIBING 72,960 -> 67,914, FLAT 44,604 -> 49,650. RTV 006 (no dead supplier) unchanged: still count share.
- **One supplier = one supplier row** (user 1-Dec-2026 "rtv sealant, huitian and shanghai huitian is same supplier why have duplicate row?"): the supplier split (`_sup_key` in src/03, feeds b['sup'] = MRP Daily supplier rows, Action List supplier rows, `vp_subs`, 2_WSA) maps a name to its MB52 batch make; with no make, it reuses a supplier entry already there for the SAME vendor by `_vend_hit` (= the Settings ALLOWED VENDORS rule) instead of a new row. RTV: open PO 'Huitian' 172,800 + MIS In Transit 'SHANGHAI HUITIAN NEW MATERIAL CO.,LTD' 482,760 were two rows, both SHOWING 482,760 in transit; now one row. Material numbers unchanged.
- **Supplier sub-rows on ALERT / Material Status / 4_Status / 5_Web** (user 28-Nov-2026: "a material with Settings ALLOWED VENDORS rules gets one
  sub-row per supplier under the material row (= Action List supplier rows). Numbers come from vendor_pools, no new calculation"): `vp_subs(r)`
  (src/07) = the Action List supplier rows of the ALERT row's material; `vp_sub_name` = '   ↳ <supplier> · <customers>'. No Code / Sr. on a
  sub-row, so check_align, the risk-order self-check, the ALERT usage column, 8_Review and the email skip it. Shown: stock (own, physical),
  in transit (own PPC lines), Stock zero from → to (`wins_txt` = the ALERT text rule; dead supply = 'not counted: no customer demand yet'),
  Arrival at plant (`sup_ata` = Action List: `ata_show` of its own arrivals with the material's Usage/Day; a supplier no customer may use
  (312 FLAT) = the `vp_nc` 'Not counted ... in transit N' line, never days of cover - checker finding 28-Nov-2026). Customers = plan names, every Settings row. Days of cover: since 2-Dec-2026 EVERY sub-row has its own Usage/Day / days of cover / risk (user 'I want calculation for each supplier, not combine'; was 'no Usage/Day per supplier'): src/12 gives each supplier row `plan_sub` = module plan x usage per module of the customers whose FIRST Settings vendor it is (`cust_vendors`, top row used first; a customer with a second vendor moves there only when the first is used up = 'used up dd-Mmm'); a customer with no rule is split by stock + in transit over usable suppliers; dead supplier (312 FLAT) = no usage, '-', 'No demand'. `vp_subs` adds `ev` (= `alert_eval` on the supplier's own S, days = own stock / own Usage/Day), `up` / `ub` (Usage/Day parts, `sub_up_vals`), `sap` / `cnt`, `nxd`, `ovd`; PO / PR ETA = the supplier's own open lines (`pr_po_text(sup=)`). Shown on ALERT, Action List, 4_Status 01 + 02 (and 4b), 5_Web.
  ALERT: under the row; ALERT (formulas) compares with `ALERT_POS[i]` (the ALERT row of that material). Material Status: under the row
  (4_Status `_data_rows` skips sub-rows). 4_Status BOM Weekly: after the detail row, name / UOM / stock + one merged line 'in transit | stock zero |
  next:', same filter key as its material (`_dms_two_rows`). 5_Web: Summary tab, field `vs`. 333: none (its rows are already one per WSA sheet /
  supplier); 356 / 268 / 280: one supplier, none. A supplier whose `vendor_pools` pool is used first and runs empty with no stock-zero day
  (RTV DOW, then HU) shows 'used up dd-Mmm (its customers move to their next allowed vendor)' (user 28-Nov-2026 '3 = yes'; text only).
- **Settings ALLOWED VENDORS in every projection** (`vendor_pools`): a customer tied to a vendor uses only that vendor + unknown-vendor
  stock; customers without a rule use everything. A customer with 2+ vendor rows may use ALL of them, top row used first (user 23-Nov-2026 "Both allowed. Dow run out then use HU": `vendor_pools` = Hall's condition over groups of customers with the same vendor list; pools shown by order of use; RTV 006 Lucky 7 / Pepper DOW then HU, SB HU). Still first vendor only (no customer has 2 rows there today): `_wsa_shared` sheet split, glass supplier rows (`vend_of`), `bom_use_of` sheet filter. 333 in 1_MRP takes
  the split from the aligned sheets (`_wsa_sheet_series` / `_vp_from_sheets`). FLAT stock stays with Subanci (user decision).
  **DEAD supply** (user 18-Nov-2026 "why doesn't estimated stock follow?"): stock / arrivals of a vendor NO customer with demand may use
  (312 FLAT) are out of every CALCULATION from day 1 (`vendor_pools` `dead_st` / `dead_T`, in `lock` = WSA AK; `vp_dead(m)`): days of cover,
  stock-zero, Inv. Days, Action List days, Projected available balance, class, Stock Check 'Used in MRP' of that supplier row = 0.
  **SHOW IT, DON'T COUNT IT** (user 28-Nov-2026: "it is a physical fact ... ignore means don't count the stock and the arrival in calculation
  because it is no demand yet"; replaces the 18 / 22 / 28-Nov removal from the displays): `vp_nc(m)` = the not-counted stock / in transit + text.
  Shown physical: ALERT / Material Status / 4_Status / 5_Web 'Estimated stock today' (`stock_show(r)` = r['stock'] + nc; r['stock'] stays the
  counted number for every calculation), SAP stock / Physical count (`stock_src`, all suppliers), In transit (r['it']), Overdue, Action List Stock /
  In transit (its Inv. Days formulas subtract the not-counted part), MRP Daily / Weekly stock + In transit rows (the Projected available
  balance formula subtracts it per day, `NCd`), 'Arrival at plant' = counted arrivals + one line 'Not counted (no customer demand yet: <supplier>):
  in transit N (dd-Mmm → dd-Mmm)' (`txt_it`). ALERT 'Estimated stock today' has an Excel note with the full text. 2_WSA (user option A): column
  T / U list those arrivals; AK = the full lock (dead stock + arrivals), so V does not count them; the planner's C / R / S formulas do (pooled,
  not changed). 3_Inbound 'PPC In Transit': 'Counted on' = arrival date, 'Shown on' + '- not counted in cover / stock-zero: no customer demand yet'.
  Supplier row of a dead-supply material (Action List, e.g. 312 - KIBING) = pooled projection minus `dead_cum` (= ALERT). 3_Inbound 'Shown on' of a
  material on 2+ sheets = the sheet `_wsa_shared` puts the line on (`WSA_PUT`, passed to step 2 by env UPD_WSA_PUT). Check 'MIS plan vs WSA
  sheet demand': both sides every line (OEM included). WSA Balance C / Plant Days R / Plant + Port Days S stay pooled (planner's formulas; not asked).
- **Tapes: YOUR BOM CODE = THE MATERIAL** (`prepare_mis` `CODE_SWAP`): MIS tape code not in your PPC BOM while the BOM lists ONE other
  roll length of the same tape -> planned under the BOM code (RMTTT00000010 -> 018 x0.5, RMTAP00000025 -> 018 x2.5); MIS plan, In
  Transit and checks converted; the planner's typed WSA rows are already in the BOM code's unit (not converted). Item name = the MIS Common Name
  with YOUR BOM roll length (`swap_name`, set in `build_new_mrp` AFTER the WSA capture - earlier it breaks the alias / sheet link; user 20-Nov-2026:
  MIS names 010 and 018 both 'Cell Fixation Tap-T50' -> shown 'Cell Fixation Tap-100m').
- **Unit = your BOM unit** (section 'UNIT = YOUR BOM UNIT'); a WSA label with no known conversion ('Pcs' on EVA = M2, "keep m2") / product-type
  text of another group is corrected to the MRP unit / description (`ufix`, `mfix`).
- **Check 'Usage per module: MIS BOM vs your BOM'** (`bom_rate_checks`) compares per customer and uses an alternative code only when the
  main code is not listed. **Check 'Stock vs WSA balance'** compares own stock (no JW).

### Usage/Day and day thresholds
- **Usage/Day** (`x['pl_need']`) = average plan per production day (plan > 0) over the material's TRANSIT LEAD TIME (`usage_day(P, lt_of(b))`);
  every line incl. OEM, each substitute code on its own. 'Inv. Days' = stock / Usage/Day; 'Inv. Days incl. in transit' = (own stock + in transit) / Usage/Day
  (`x['pl_days']`). Names are used everywhere. The 16-week HORIZON of 'below 21 days within 16 weeks' stays.
- **Every day threshold = the material's TRANSIT LEAD TIME** (`tgt_days(lt)` = `lt_used`): target days `b['td']`, ALERT 'under N days'
  / 'Below lead time from' (class labels UNDER LEAD TIME / UNDER LEAD TIME LATER), reorder = Usage/Day x (lt + lt), look-ahead, daily
  report, heatmap colours, RM Issues gap, line threshold `LINE_LT` (longest lead time of its materials). `lt_used` = Settings
  'TRANSIT LEAD TIME' table (`LT_OVERRIDE`, column F 'Your lead time', read from MRP.xlsx Settings) > median ETD -> plant days from the
  WSA deliveries > fallback Settings LEAD_TIME_RM 49 / LEAD_TIME_CSPM 14 (`LT_TABLE` writes the table). WSA Plant Days unchanged.
  **Lead time log (user 3-Dec-2026, WSA frozen step 2)**: request 'lead time from MIS In Transit history (ETD -> Final AtA)'. First build (commit eeb007d,
  reverted) took every MIS line with Final AtA <= today: checker finding - 297 of 299 lines still pending, Final AtA = forecast, Final ATA2 = run date, so
  'days' = run date - ETD of open shipments (SS 312 113k -> 339k). User chose option 'build own log': `ppc_it_rows` records every raw MIS line with a
  receipt (PPC GRN > 0, or SAP GR posted = `gr_in_stock` qty, before that line can be dropped) in `LT_RCV` (raw Final AtA, ETD, invoice, PO, description);
  `normalize_in_transit` keeps the traced code per (invoice, PO, description) in `LT_TRACE`; `lt_log_update` (src/12, in `build_new_mrp`) reads
  OUTDIR/lead_time_history.csv (found but unreadable = `stop_run`), adds new keys (code + invoice + PO; Final AtA <= stock date, days > 0) and returns
  {code: days}. Order per material: Settings 'Your lead time' > log median (`LT_LOG_MIN` = 2 shipments) > frozen WSA median > fallback; `lt_sd` from
  the same source (Source column 'MIS log' / 'WSA history'). `lt_log_save` (src/15, after `commit_outputs` True and `STAGE['done']`: not the alignment
  child, not a failed run) writes it (temp + `_mv`; open in Excel = WARNING, next run adds the rows again). Settings TRANSIT LEAD TIME columns D / E / I =
  'History ...' / 'Shipments in history' / 'History std'. First run (3-Dec-2026 inputs): 10 shipments (206, 244, 312 x1; 333 x3, 356 x2, RTV 006 x2,
  all Final AtA 01-Dec); used lead time unchanged (every one has 'Your lead time'); std 333 5.5 -> 4.7, 356 13.5 -> none (2 x 57 d = std 0 -> 25 %),
  RTV none -> none: safety stock / reorder point of 333 + 356 only (1_MRP + 2_WSA row 4). Second run same day = 0 new rows.
  Dashboard colours `DAY_BINS(lt)`; Shortage Watch has no Status column (user 14-Nov-2026). Dead code is deleted (user:
  "delete all script that you ignore") - do not keep unused functions / constants.
- **Daily targets and OEM columns = Action List ONLY.** Every other sheet follows the module plan. Action List shows BOTH scenarios
  (do not ask again): daily TARGET ('Below 21 Days From' / 'Days Late' use `x['cw']`, with OEM target) and MODULE PLAN gold band
  (`x['cw_p']` = ALERT 'Below 21 days from' / 'Days late'; copied to MRP by Line). Status follows the plan. Stock-zero periods on the Action
  List = 'Short from -> to (with in transit)' only ('Short From (Stock = 0)' stays on RM Issues).
- **MRP Daily / Weekly**: 'Firm receipt (Open PO, no vessel)' and 'Days of cover (... + Open PO)' rows exist only for materials with an
  Open PO (rowmap `ro` / `rj` = None otherwise - guard every use); Supplier column = the single real supplier (`b['_sup1']`); supplier blocks
  only with 2+ suppliers (`multi_sup`). 'Inv. Days' rows = projected stock at day end / Usage/Day from that day.

### ALERT, Stock Management, Material Status
- **ALERT = no summary boxes (old rows 1-9), no class cards / definition note (old rows 65-70)** (user 27-Nov-2026: 'dont need info from row 1 to 9 and 65 to 70'): `ALERT_HR`=2, data from row 3; every reader uses `ALERT_HR`, ALERT (formulas) refs follow `AO`.
- **ALERT = first tab of 1_MRP** (NOT in Inbound since 21-Nov-2026; ALERT (formulas) / Calc / Plan lines / Arrival lines also 1_MRP only) (`build_alert_rows` -> `alert_eval`, stored in `ALERT_ROWS` / `ALERT_D0`).
  Stock-zero day = S < 0 (stock + MIS in transit - plan; on a WSA sheet = Plant + Port Days (PPC In Transit) below 1). Listed when days
  of stock < REPORT_DAYS (21), or zero days inside the lead time, or below 21 days within 16 weeks (RM AND packaging). Classes:
  STOCK-OUT IN LEAD TIME (red) / STOCK-OUT LATER (orange, RELEASE_WINDOW) / UNDER 21 DAYS (yellow) / UNDER 21 DAYS LATER (blue).
  Columns include 'Below 21 days from', 'Why (cause)' (`alert_why`), 'Days late', 'Arrival at plant (Final AtA)'. Layout (`write_alert_sheet`):
  group band row 1 / header row 2 / data from row 3, 'Sr.' in A, code in C, D 'Item name' (MIS Common Name), E 'Category', 23 columns:
  A-F, STORE G-J (Estimated stock today, SAP stock (MB52), Physical count, Days of stock), PRODUCTION K-L, TRANSIT LEAD TIME M-P,
  BELOW 21 DAYS Q-S, WAREHOUSE T-W; summary boxes, 4 class cards, definitions line below. **No INVENTORY / QUALITY** (reorder / status /
  on hold) on the ALERT or Material Status (the fields are still computed in `alert_stock_fields`). **No 'Action' column on any sheet**
  (ALERT, RM Issues, Check) - do not add action-text columns again. Packaging stays on the ALERT.
- **Stock columns = ONE rule** (`stock_src` / `sup_split` / `alert_stock_src`): 'Estimated stock today' = PPC count rolled forward, not
  counted = SAP (MB52) = the stock every shortage date uses (JW out). 333 per WSA sheet = the suppliers whose estimate adds up to the
  sheet (`_subset_match`). A material with stock from 2+ suppliers = one Stock Check row PER SUPPLIER (`b['sup_sap']`, `b['sup_cnt']`).
- **`item_category(m)`** = ONE rule: PPC Count 'Item Category' / 'Item' (header accepted either way) first, then Material Group col E >
  MIS Standard BOM Understanding Name > MRP.xlsx Material Group col A > '-'.
- **CONSUMABLES = the user's list** (`CONSUMABLE_CODES`, `is_consumable(code)`: RMTAP00000018, RMTAP00000025, RMTTT00000018, RMTTT00000009,
  RMLAB00000097 / 098 / 121, or their BOM alias). Wins over the PPC Count Item: CS group on dashboards, label 'CS - Consumable', OFF RM
  Issues. Other groups by PPC Count Item (`count_items`): Packaging (or RMLAB prefix, `is_pm_like`) = PM, else RM; code not on Count
  takes its alias code's Item. `is_rm` / lead times unchanged.
- **Count by supplier = the SAME unit as the material's count** (user 26-Nov-2026 'Fix'; `pcb_` loop in src/03): Qty_BOM when its unit is the MRP unit, else the count's own unit (RTV: 'Today Stock Qty' in DR, not Qty_BOM in KG). Stock Check supplier rows add up to the total (no 'Unassigned' leftover); the supplier split (`apply_count_by_supplier`) follows, so drum sizes count (HU 270 kg, DOW 250 kg).
- **Stock Check**: 'Usage / day (next 7 days, roll-forward only)' is NOT the Usage/Day of the other sheets (it only rolls the count forward; header says so, user 26-Nov-2026). 'Shortage risk' = the ALERT label (`alert_label(code)`; RM Issues still uses `risk_info`); rows in ALERT order;
  columns Item name, Category, Estimated stock, Lines / Project Name / Usage per module by customer / Module (P..S). 'Received since
  count' = `gr_between(code, count date, today)` from PPC GRN on MIS 'GR. Date' (Excel number -> `_any_date`). The CURRENT MONTH band was
  removed (user) - do not add it back.
- **'ALERT (formulas)' + 'ALERT Calc' + 'ALERT Plan lines' / 'ALERT Arrival lines'** (1_MRP only, `write_alert_formulas`, `alert_lines()`):
  the user can recheck the ALERT with Excel formulas; every row is verified against `r['P']` / `r['Tp']` (a row that does not add up gets
  per-day projection lines + console NOTE); 'Check vs ALERT' compares each column with the ALERT's own letters; no cached values
  (fullCalcOnLoad); use the `_xlfn.MINIFS` prefix; the line sheets get no per-cell font (speed).
- **Stock Management ('Material Status' sheet)**: `add_stock_mgmt_dashboard`, rows = EVERY material in AL_ORDER (RM + PM + CS, also No
  demand); column F 'UOM' (`_add_uom_col`). The Action List stays in 1_MRP (built in memory, other sheets use it).
  MOVED to 4_Status (user 30-Nov-2026: "Move Material Status sheet from 1_MRP to 4_Status then delete line 65 to 78"): still built in 1_MRP
  (feeds `_heat_ms_fill` + the hidden 4_Status 'Materials Status'), copied as the last 4_Status sheet ('02 Status' since 1-Dec-2026, was '03 Status'; `web_news_sheet`), then
  deleted from 1_MRP (1_MRP numbers shift: 02 ETD, 03 Actions ...). Rows 65-78 = KEY RISK HIGHLIGHTS / SHORTAGE TIMELINE / SHORTAGE WATCH
  boxes, STORE / WAREHOUSE / PRODUCTION cards and the 2 note lines under the table: deleted (with the 'line CRITICAL' count and the unused
  unit-price read). check_align reads Material Status from 4_Status.
  All 1_MRP sheets are visible. Self-check skips Check / Stock Data / No Demand / Substitute Advice (not in shortage order).
- **Action List = RM Issues look** (title 20 pt navy, header row 4 light grey, Calibri 10; 'Priority' column = RM Issues rule: High = zero
  inside lead time, Medium = short later, Low = under 21 d, OK, No demand; no stock-source columns - they are on Stock Data).

### Dashboards
- **One risk order on every dashboard** (`bom_risk_key` on `bom_day_cover`; RM dashboards `_risk`): first day the daily cover (days the stock lasts from that day, `bom_day_cover`) goes below 1, then below 5, then lowest cover today; no demand last; inside the RM / PM / CS groups.
- **NO dashboard sheets in 1_MRP** (user 21-Nov-2026: "Daily mrp, delete all dashboard sheet"): both BOM dashboards are still built in 1_MRP
  (4_Status copies them), then deleted from 1_MRP right after `make_daily_material_status`.
- **MRP by Line** (`make_line_view_xlsx`): NO merged cells - the material columns (Component, Stock, module-plan Usage/Day ...) are
  repeated on every line row (user 21-Nov-2026 "Why Mrp by line empty": a later openpyxl save kept only the first row of a merge, so a line
  filter showed blanks). Dates in the Action List columns get 'dd-mmm-yy'.
  Column D 'Line stops because of' (user 21-Nov-2026) = 'code name' of the material(s) that stop the line on 'Line stops on'
  (`line_run_days` `stop_by`, scenario 't'); Component is column E.
- **BOM Material Dashboard - Weekly** (`HEAT_NAME`, `add_cover_heatmap`, same rows as the ALERT) (the **- Daily** sheet is deleted, see the last bullet): weekly value = the daily cover on that week's date (`bom_day_cover(r)[7w]`,
  colours `DAY_BINS`, short = below 1). Column A Code, B Item name, C Category; E..G Stock / SAP stock / Physical count and next columns
  from Material Status (`HEAT_MS_COLS`, `_heat_ms_fill`); 'Short from' in bold red. Final layout
  `_heat_final`: no title / note rows (header row 2, data row 3), 9 pt, columns E..'Days incl. in transit' outline level 1. Groups
  RM -> PM -> CS (`mgrp`, RMLAB checked first); a band row per non-empty group. Colours (1_MRP): softer dark (DASH_BG / DASH_TAB
  33383F, DAY_NA 474D57, bands 2B5A84, DASH_RED FF8A80). The all-light theme was rejected for 1_MRP.
- **DMS BOM Weekly columns = the user's own edited file** (user 23-Nov-2026 'format output same as it'; supersedes the 23-Nov screenshot layout): Item name, Component Description from BOM, Item Category, UOM, Estimated stock today, SAP stock (MB52), Physical count, Days of cover, Usage/Day, First stock-zero day, Item name (repeated, also on band rows), Stock zero from -> to, Arrival at plant, Pending GRN Qty, SAP GR since count, Last SAP GR, 16 weeks; zoom 90, no 'Source:' note. Look since 27-Nov-2026 = 5_Web page (see 'BOM WEEKLY LOOK' bullet at the end). Presentation only.
- **4_Status 'BOM Material Dashboard - Weekly' = TWO ROWS PER MATERIAL** (user 27-Nov-2026: "each header is its own column, too wide for A4"; changes the old 'one line per data row, 19 high'; this sheet only). `_dms_two_rows` (src/10) is the LAST step, after `_dms_info_capture` (rows shift).
  Row 1 (18 high) = numbers only: Item name, UOM, Estimated stock today, Days of cover (stock only), week chips. Row 2 (15 high) = detail line merged over A..last week column: `Stock zero from → to` cell text in red (or grey 'no stock-zero day') + `     |     ` + `next_arrival_text` in grey
  ('next: Sun 29-Nov: 16.7 days   |   Tue 01-Dec: 8.3 days | ... +5 more:  39.1 days  (14-Dec → 08-Jan)' = EXACTLY the 'Arrival at plant (Final AtA)' column text, `ata_show` (days of cover, next ATA_SHOW dates, '+N more' total, PO / PR ETA when nothing in transit; user 28-Nov-2026 "match the Arrival at plant column"; blank column = 'next: none'); `next_arrival_text` (src/09) = the SAME function the 5_Web Summary 'next:' line prints (`nxl` in the web data). No value is calculated in the sheet step; the matching ALERT row is found by code + stock-zero text + days (333 = 2 rows).
  The warning triangle U+26A0 in the detail line = its OWN rich-text run (font 'Segoe UI Symbol', amber F5A623, colors written as FFRRGGBB): Segoe UI has no such glyph and Windows Excel's fallback font drew it black while an iPhone shows its yellow emoji (user 28-Nov-2026). Any new text with U+26A0 on a sheet does the same. Since 3-Dec-2026 `xlsx_font` (src/01) does it for EVERY cell of every .xlsx output (ALERT, headers, 4_Status 02 / 03, ETD ...): the triangle becomes its own amber run, the rest keeps the cell's bold / colour; no per-sheet code needed (`xlsx_font` also keeps a 'Segoe UI Symbol' run out of the Calibri 9 override).
  Every other column (Component Description, Item Category, SAP stock, Physical count, substitute, Usage/Day, First stock-zero day, repeated Item name, Stock zero, Arrival at plant, PO / PR ETA, Pending GRN, POD, STATUS, GR) keeps its values (check_align reads them) as ONE collapsed Excel outline group (+ button).
  Filter 'Days of cover < PRINT_MAX_COVER' = hidden last column 'Cover (filter key)' that carries the days of cover on BOTH rows: a re-applied filter shows / hides the material and its detail row together. Print = `print_rows_fit` unchanged (hidden columns count 0 wide): 90 % / 5 pages -> 60 % / 1 page on the 27-Nov run.
  `check_align.py` fields 'Weekly detail row: Stock zero from → to' (= ALERT) and 'Weekly detail row: next arrival' (= 5_Web) must PASS. Plus the independent check "4_Status 'next:' line = the Arrival at plant column text": word for word the real column cell of the same row. Do not add a third row per material or put calculations in the sheet step.
- **4_Status sheets, 1-Dec-2026** (user: "Copy Item Category, Estimated stock today from 01 Weekly to 03 Status. Then rename 01 Weekly to 01 Dashboard. Move 02 Issues to 1_MRP. Also, in 4_Status, at all sheet, add column related to this formula so that I could check"): '01 Dashboard' (OUT_SHEETS 'Dashboard') + '02 Status'. RM Issues = 1_MRP sheet '05 Issues' (no longer deleted from 1_MRP, no longer copied; `web_style_mrp` spec; `load_rmi_prev` reads the newest dated 1_MRP / 4_Status, same date 1_MRP first, an old '02 Issues' sheet included; `_review_status_read(st, mrp)`); 6_Email attaches 4_Status only, so RM Issues is no longer in the attachment. Check columns: 01 `DMS_WEEKLY_KEEP` + 'In transit' (moved next to Estimated stock today) + 'Days of cover (+ all in transit)' (bold, red < COV_RED_DAYS), `DMS_CHECK` visible on row 1 (5_Web Details shows them too); 02 already had them; `check_notes` puts `CHECK_DEF` (src/08, also the Definitions text) on the Usage/Day + Days of cover (+ all in transit) headers and the `vp_nc` text on 'Estimated stock today' of a dead-supplier row (shown, not counted: e.g. G12R Front Glass 312 FLAT, (73,250 - 49,650 + 712,500 - 275,100) / 6,203.5 = 74.3). 02 Status: `_ms_dashboard_cols` = 'Item Category' after Category (`item_of`, = 01) + header 'Stock' -> 'Estimated stock today' (same number, no second column). check_align: 01 In transit / Days of cover (+ all in transit) / Item Category vs 02 + ALERT. Presentation only.
  Usage/Day parts (user 1-Dec-2026 "to calc usage/day, what calculation you need, I want that next to usage/day"): `usage_parts(P, lt)` (src/01) = ONE calculation, `usage_day` returns its ud; `build_alert_rows` stores r['up'] (+ r['usage_src']). `usage_part_cols` (src/09) puts `UP_HEADS` right after Usage/Day on 01 + 02: window 'dd-Mmm → dd-Mmm (N d)' (stock date + transit lead time - 1), production days (plan > 0), plan need in window (module plan × usage per module, BOM unit), Row -> ALERT row by code + same Usage/Day (333 per WSA sheet); no match = blank. Module plan (user 1-Dec-2026 "I dont see module plan?"): `usage_by_customer(r)` sums the ALERT row's verified plan lines `r['plan_l']` (`alert_lines`: customer x line x day, modules x usage per module, OEM out) on the window's production days -> 'Module plan in window (modules)' + 'Modules × usage per module (by customer)' ('Cust: N modules × rate UOM = qty UOM (your BOM)'; a MIS-requirement line = quantity, not in the modules); lines not adding up to the plan need = '-' + console NOTE. Columns: window | production days | modules | module plan per day (= modules ÷ production days, user 1-Dec-2026 "I want module plan per day also"; per customer '(N/day)' in the text) | by customer | plan need. Usage/Day = Σ customer (modules per day × usage per module) = plan need ÷ production days.
  Grouping + filter (user 1-Dec-2026 "sheet 01 group column M to R and sheet 02 group column P to U. Layout in sheet 01 is ok but I find it difficult when I want to filter 1 material"): the 6 `UP_HEADS` columns = one collapsed outline group on both sheets (01: not in `DMS_CHECK`, so `_dms_two_rows` groups them; 02: in `make_daily_material_status`). 01 filter keys right of the weeks, both VISIBLE: 'Cover (filter key)' (the < PRINT_MAX_COVER filter - was hidden, could not be cleared from a header) + 'Material (filter key)' = item name on the material, detail and supplier rows; print area stops before them (`print_rows_fit` call skips '(filter key)' headers). Tested 1-Dec-2026: 43 / 43 rows Σ customer qty = plan need and plan need ÷ production days = Usage/Day on both sheets.
- **4_Status = TWO visible sheets** (HISTORY - until 30-Nov-2026; user 18-Nov-2026, RM Issues added 19-Nov): 'BOM Material Dashboard - Weekly' + 'RM Issues' (MOVED here from 1_MRP on 19-Nov-2026: copied in `make_daily_material_status`, deleted from 1_MRP after it; your Owner / Status / Date Closed come from the newest 4_Status, `load_rmi_prev`) with columns `DMS_WEEKLY_KEEP` only
  (Item name, 'Component Description from BOM' (PPC BOM Description, `BOM_DESC`; user 19-Nov), Item Category, UOM, Estimated stock today, Inv. Days, Usage/Day, First stock-zero day, Stock zero from → to, 'Arrival at plant (Final AtA)' (replaced Next arrival, user 19-Nov)) +
  the week columns (`_bom_weekly_keep`); no other sheet in the file. Header row 2 = centered, wrapped, 42 high, autofilter
  (`_dms_weekly_header`, user 18-Nov-2026 screenshot) - the ONLY wrapped row; data rows stay one line. Shortage Watch / Materials Status / ALERT are built then deleted (15-Nov).
- **'ETA - PO' + 'ETA - PR'** (two columns, user 24-Nov-2026 'Segregate PR and PO ETA': PO next to AtA, PR after it; first request "Deep dive sheet pr_po in ppc then insert EtA next to AtA in bom material dashboard"; DMS BOM Weekly ONLY, columns right after 'Arrival at plant (Final AtA)', `PO_HEAD` / `PR_HEAD` in `DMS_WEEKLY_KEEP`; information - in no calculation, not in 1_MRP / 2_WSA): PPC sheet `PR_PO` (SAP purchase requisitions + PO schedule lines; header row 1; Delivery Date `yyyymmdd`) -> `read_pr_po` -> `PRPO_LINES`, text by `pr_po_text`. Per line (Deletion Indicator skipped): **PO part** = Quantity ordered minus SAP GR on that PO + material (PPC `GR` sheet, oldest delivery date first) minus PPC In_Transit pending on that PO + material (that one is under AtA); **PR part** = Quantity requested - Quantity ordered (no PO yet). Text per column (`pr_po_text(kind=)`): 'Date passed: total', next `ATA_SHOW` dates 'dd-Mmm qty', rest as one total. Material = MB52 Final Material Code + alias, qty x alias factor (like `read_ppc_gr`); a supplier no customer may use (`vp_dead`) is left out. Read inside `make_daily_material_status` (In_Transit lines must be loaded). ETA assumed = PR_PO Delivery Date; In_Transit 'Revised ETA Port' (shipments already on the way) was NOT used - offer it if wanted.
- **PPC of 25-Nov-2026 has separate `PO` + `PR` sheets (no `PR_PO`)** (`read_pr_po` reads either layout): PR sheet = Delivery Date + Purchase order (+ item); PO sheet = open qty 'Still to be delivered (qty)' (already net of SAP GR; its 'Delivery Date' column is EMPTY and its 'Deletion Indicator' is an age, not a flag). PO part = PR line with a PO, qty = min(ordered, PO sheet open qty of that PO item) minus In_Transit pending; open PO qty with no date = 'No date: qty' (PO column only).
- **'Arrival at plant (Final AtA)' = ONE text in EVERY output** (`ata_show(txt, codes, need)`, user 26-Nov-2026: "Arrival at plant (Final AtA) in 6_email should be same as 4_Status and 1_MRP"; the 4_Status rule of 25-Nov-2026 "leave blank if nothing on the way ... update info from eta - po" + "need PR ETA also" now holds everywhere): 1_MRP ALERT (-> 4_Status BOM Weekly, which copies the ALERT), Action List (-> MRP by Line), 5_Web card + Details, 6_Email. PPC In_Transit arrivals (`_ata_text`) with each quantity as days of cover (`ata_days`); none -> 'PO ETA: ...' from the DATED open PO lines, then '  ;  PR ETA: ...' from the DATED open PR lines (`pr_po_text`, `eta_days`); nothing on any = blank (no 'nothing on the way' text any more). `read_pr_po` runs in `build_new_mrp` right after `CAP[0]` (needs the traced PPC lines), before the first text. The ALERT box 'Nothing on the way' still counts rows with no PPC In_Transit arrival (`r['ata']`). Empty arrival cells stay blank on the BOM Weekly (no '-'). Information only.
- **'Pending GRN Qty'** (user 18-Nov-2026, DMS ONLY, information - in no calculation): PPC sheet 'Pending GR' (`read_pending_gr`: PO.No,
  Invoice No, Supplier Name) matched to PPC In_Transit lines on PO + Invoice + supplier first word (`pending_grn`); qty = the line's Final
  Pending Qty in MRP unit, material = the traced code (`map_in_transit`; one invoice can be EPE + EVA). Column after 'Arrival at plant (Final AtA)' (BOM
  Weekly, in `DMS_WEEKLY_KEEP`) / after the in transit supplier column (BOM Daily, RM dashboards). Unmatched rows -> console NOTE.
- **4_Status '02 Direct Materials' + '03 Indirect Materials', 1-Dec-2026** (user: "rename 02 Status to 02 Direct Materials. Check PPC, sheet CS usage, deep dive this sheet and then create a sheet name 03 Indirect Materials, same as 02"): OUT_SHEETS 'dms' = Dashboard, Direct Materials (built as 'Material Status'), Indirect Materials. `cs_usage_rows` reads PPC 'CS_Usage' (or 'PM_CS_Usage'; header row = the row with 'Code'; missing 'Code' / 'Per Day Consu.' = `stop_run`; INPUT_SPEC line, '#N/A' usage = WARNING): code, Material Description, Base Unit of Measure (SAP unit), Item, Where, Per Day Consu. (> 0 = Usage/Day, else No demand). `_indirect_sheet` copies the finished 02 header (bands, headers, widths, the collapsed Usage/Day-parts group, header notes) and the style of its first material row, then `web_news_sheet` = 02. Rows = CS_Usage codes not on 02 / not direct (CS_Usage of 1-Dec: 63 codes, 7 on 02, 56 on 03 - a code is left off 03 only when it IS on 02: Glue / Potting Nozzle are in your BOM but have no 02 row, checker 1-Dec-2026). Numbers (same rules as the old 'Other materials'): Estimated stock today = PPC count (`read_phys_counts`, base unit) - Usage/Day x days since the count + `gr_between`, never below 0; not counted = MB52 Unrestricted + QI (all batches; the PPC CS_Usage 'SAP Stock' formula takes only the FIRST batch, e.g. Cap 397 vs 118,988); In transit / Next arrival / Overdue = MIS In Transit `ships`; Usage/Day parts = 'fixed rate: PPC CS_Usage Per Day Consu.' + '-'; Short from = first day stock + arrivals - Usage/Day < 0 within ALERT_HORIZON; Days of cover = stock / Usage/Day, (+ all in transit) = (stock + in transit) / Usage/Day; Shortage risk = ALERT (short within lead time) / Short later / Under lead time / OK / No demand, lead time = LT_BY_CODE else LEAD_TIME_CSPM; sorted like 02 (class, short date, days). Count data quirk: the PPC Count lists CST000002179 / 2180 twice (row with non-breaking spaces counted 0 on 23-Nov + a 'no counting' row): the count rule reads the counted row.
- **4_Status 02 + 03 'ETA - PO' / 'ETA - PR', 1-Dec-2026** (user: "I want eta po and eta pr also added to sheet 02 and 03 same as sheet 01 dashboards"): `_ms_eta_cols` (02, before `usage_part_cols` so the Usage/Day group stays in place) inserts both columns right after 'Overdue in transit' inside the WAREHOUSE · supply band, VISIBLE (on 01 they sit in the collapsed group); text = `pr_po_text` (`_add_it_sup_col`, WSA sheet of a 333 row from its item name) then `eta_days` with the UNROUNDED Usage/Day of the row's ALERT row (`HEAT_NEED`, = 01; the rounded cell gave 0.1-day differences). 03 = the same two calls per row in `_indirect_sheet` (Usage/Day = CS_Usage Per Day Consu.). Check: 02 = 01 on all 55 shared rows. Information only.
- **4_Status** (`make_daily_material_status`, history): sheets 'Shortage Watch' (FIRST tab, user 14-Nov-2026: the ALERT columns without Sr. / Alert + 'Item Category' after Category, same rows and order as the ALERT,
  read from the workbook's ALERT sheet, one-line text, no frozen panes / wrap; `_shortage_watch`), 'Materials Status' (HIDDEN; Direct Material + OTHER MATERIALS band; Other Materials
  = PPC Count materials not in the BOM, need = 'Material Req Qty per Day'), 'ALERT' (HIDDEN, no class cards), BOM Weekly (opens first),
  (BOM Daily / RM Material Dashboard / RM Material Dashboard - MIS are NOT built any more - see the 'NO HIDDEN SHEETS' bullet at the end). Every dashboard has Code + Item name; 'In transit supplier name (qty)' column after 'In transit'
  (`_add_it_sup_col`, DMS only). Both Material Status / ALERT copies: `_remap_rows` (no group band, header row 1). Consumable Unit = PPC sheet `PM_CS_Usage`, or `CS_Usage` when the planner renamed it (Nov 2026; column 'Code' + 'Consumable Unit ...'). Usage-per-module column at
  the end of both Status sheets; Direct Material has no STORE / WAREHOUSE / PRODUCTION cards (1_MRP keeps them).
  **Look of DMS dashboards = the user's 'WSA Material Coverage' page** (`_coverage_light`, DAILY FILE ONLY): white page, THREE cover colours
  (red under 7 days `COV_RED_DAYS`, amber under 21 days, green covered, blank = no plan / na); then `_tidy_dashboard`: NO freeze panes, NO
  wrapped text, every row 15 high except header row 4, one width per day column, supplier column capped at 48. Do not add frozen panes /
  wrap back. (`_fix_views` in `_safe_save` drops selections of panes that do not exist - Excel 'Repaired Records'.)

### Aligned WSA plan (internal temp file since 3-Dec-2026, was the 2_WSA output; `align_wsa`)
- Every visible planning block -> one sheet in ONE layout (`WSA_FIX1` + `WSA_SLOTS`=8 customer columns + `WSA_FIX2`): rows 1-6 info (A2
  stock, A3 'Supplier & Material', A4 unit, A5 codes, A6 totals), header row `WSA_HDR`=7, one row per day from the 1st of the current month
  (`keep_from`) to 31-Mar-27. Columns A..E Date / Day / Balance / Planned / Demand; F..M customers; N..S Actual modules, Actual, MW, Actual
  MW, Plant Days, Plant + Port Days (S); T 'PPC In Transit (arrivals)', U supplier name, V 'Plant + Port Days (PPC In Transit)';
  W Delivered, X Scheduled Delivery .. AF Vessel ETA, AG Status, AH Invoice, AI Reference, AJ Remarks 2, AK 'Vendor rule: not usable', AL own
  balance per vendor (by header: `XL(k)`; with 9+ customers V moves right). Opens at today's row, frozen D8, autofilter row 7, red < 0.
  Two-block sheets split (`WSA_SPLIT_NAMES`); 'Stock' and 'Total_Plan_Req' sheets dropped (`WSA_DROP_SHEETS`); recognised by
  Total_Plan_Req OR PPC_Plan_Req (`_WSA_MARK`); no Total_Plan_Req -> plan end / names / codes / UOM from MIS 'Total Plan Req'.
- Rows before today = copied values; today and later = formulas. Balance today = typed own stock; C(r) = C(r-1) - Actual(r-1) + Delivered(r-1).
  D / E / customers / MW = SUMIFS on `PPC_Plan_Req`. Plant Days = C/E. Plant + Port Days = (C + Scheduled row 2 + SUMPRODUCT(open
  Scheduled, remarks without 'canc', Delivered blank)) / E. V = IFERROR((C + SUM(T today..r)) / E, "na"). X2 = SUMIFS(Archive, State 'Not
  delivered'). Archive sheet accumulates (deduped). Every formula has its cached value (mirrored in Python); calcChain removed; before
  replacing anything the file must read back (ZIP + XML parse) or the run reports 'ERROR aligning ... nothing was replaced'.
- **Front / back glass on their own sheets** (`_glass_split`, side by `_glass_side`): '<sheet> Front' + '<sheet> Back' (280 / 268; SB
  312 / 333; Subanci 356 / 333); quantities split by the BL#'s PPC In_Transit lines (`_it_bl_index`), else 1:1; marker in A1 = never split
  again. **One material on 2+ sheets** (`_wsa_shared`, today back glass 333): each customer on its own sheet (customers = labels with
  numbers from the 1st of the month; supplier goes to the sheet whose customers have it as FIRST allowed vendor; other stock -> any-vendor
  customers (Encap), else first sheet; PPC arrivals by the PO + BL# the planner typed if allowed, else by supplier). An aligned file of
  the older merged version is detected by its A1 notes -> WARNING: run on the planner's own WSA file.
- **PPC In Transit** (`read_ppc_in_transit`, `ppc_arrivals`): reads PPC sheet `In_Transit` (stops after 500 empty rows); qty = Final Pending
  Qty (else Final Qty - GRN), date = Final ATA2 / Final AtA. Robust reading (`_it_sheet` name variants, header row = first row with 2+
  known headers, text numbers / dates). When nothing arrives `ppc['why']` explains in T3 of every sheet, Inbound 'PPC In Transit' and a
  last WARNING line. `_hdr_role` 'ppcsup' is checked before 'ppcit'.
- **MATERIAL of a shipment = traced to your BOM** (`map_in_transit`, `in_transit_catalog`): your WSA FIRST (`wsa_ref_index` / `wsa_find`:
  PO + HBLNo./MBL suffix match > BL > PO; codes of the matched sheets that fit the description decide), else scoring by description + supplier
  (`SUPPLIER_ALIAS`) + RM Code evidence; Final RM Code replaced only when another code is 2+ points better; 'not a BOM material' for weak
  matches; CHECK (red) only when the WSA sheet has the same part in another size / HS. 1_MRP uses the same tracing (`IT_FIX` -> Check
  'MIS Final RM Code does not match the shipment - traced code used'). Inbound sheet 'PPC In Transit' = the trace of every line.
  **Copied description = the unit price decides** (user 21-Nov-2026 'go'): 2+ lines of ONE invoice with the SAME description but
  DIFFERENT 'Unit Rate', each price with its own Final RM Code -> Final RM Code used, before the WSA / description step (`map_in_transit`
  step 0, `IT_COPIED`, console NOTE). 21-Nov: Kibing KB-WSA-260716B-5 / -6 (both lines 'HTAR', 4.02 = 312 front, 4.07 = 333 back) ->
  36,000 front + 36,000 back (was 72,000 front).
- **IN TRANSIT = MIS 'In Transit' ONLY since 30-Nov-2026** (user: "from now on, get data from sheet In Transit of MIS"): `it_src()` = the MIS file,
  ONE source for 1_MRP (`ppc_it_rows` now filters the MIS rows `_CachedWB` hands it) and 2_WSA (`ppc_arrivals` -> `read_ppc_in_transit` on the MIS
  file, sheet found by `_it_sheet`). Every rule below (date, ETD + ETA + BL# + AtA gate, quantity, 5 A) is unchanged; PPC In_Transit is no
  longer read and INPUT_SPEC checks MIS 'In Transit'. On 30-Nov the two sheets held the same 299 lines (only 1_MRP '06 Transit' ETD / ATD / ETA
  now show as dates: MIS saves real dates, PPC saved serial numbers). Labels / column names still say 'PPC In Transit' (formulas find them by name).
  History - **was PPC In_Transit ONLY** (user 21-Nov-2026: "Script find in transit from PPC only. Ignore mis in transit"): `_CachedWB`
  hands every reader of the MIS 'In Transit' sheet the PPC 'In_Transit' rows (`ppc_it_rows`, same columns as MIS): 1_MRP projection,
  ALERT, dashboards, email, Check, In Transit Status, received since count (PPC GRN / GR. Date), glass split by BL#, ETD alert. Same rules as
  WSA column T (`read_ppc_in_transit`, mirrored exactly; date = `_ppc_it_date` for both): Final ATA2 ONLY when Final AtA holds a date too
  (PPC fills ATA2 with the file date when AtA is blank), else Revised ETA Port + 5; NO date = the pending line is NOT counted until a date
  is entered (user 21-Nov-2026 answer '1c'; console NOTE lists them - 21-Nov: RTV 006 air invoices HT-WRE-20261113-15..18, 4 x 16 DR
  'At ORIGIN'); quantity = Final Pending Qty., else Final Qty. - PPC GRN (text numbers read).
  **A pending line counts only with ETD + ETA (Revised ETA Port, else ETA as Per Booking) + BL# (HBLNo. or MBL) + Final AtA** (user 21-Nov-2026:
  "must be enough information: ETD, ETA, shipping documents, ATA"; `_ppc_it_missing` / `PPC_IT_NEED`, same gate in `ppc_it_rows` and
  `read_ppc_in_transit`; missing lines in the console NOTE with the missing fields; a column missing from the sheet = not checked + WARNING).
  Lines with ETD / ATD after the file date (not departed, 'AT ORIGIN') still count when all 4 are filled (user 21-Nov-2026: "Keep them in" - do not ask again).
  No PPC In_Transit = no in transit + WARNING (MIS is NOT a fallback). Console 'IN TRANSIT = <PPC file> sheet In_Transit ONLY (N lines ...)'.
  Labels say 'PPC In_Transit' (sheet name 'RM Material Dashboard - MIS' kept). Function / variable names with 'mis' stay (MISBL,
  `_mis_date_of`, `build_mis_intransit`): they now read PPC rows. MIS is still read for plan, BOM, master data, MB52 names, RM Status.
- **PPC In_Transit dates are the latest**: the planner's typed WSA rows can be older and the script does NOT move them (offer only if
  asked): 1_MRP Check 'Same shipment, different arrival date' ("PPC In_Transit is the latest: move the WSA row to dd-mmm"); Inbound
  column AQ + 'To chase' reason when PPC is 3+ days off - both RETIRED 3-Dec-2026 (WSA frozen step 3; `_mis_date_of` deleted).
- **Other BOM materials** (no WSA sheet): `CAP[0]` = `align_capture`; `other_materials_calc()` + `add_other_materials()` -> Inbound sheet
  'Other materials' + 'Below zero' rows. Solar cells are not in the MRP. Pine wood pallets stock 0 = a real count.
- **Inbound 'Below zero'** (`below_zero_periods()`): periods where Plant Days < 0 / Plant + Port Days < 0; Summary R/S + sheet. Glass 333
  deliveries of both sheets = 'G12R Back Glass' (`grp_mats`, `name2grps`, `pool_g`; 1_MRP Check `_sheet_pools`).
- **ETD alert** (`ETD_LATE`, `write_etd_late_sheet`, sheet 'ETD alert' in BOTH Inbound and 1_MRP): every open WSA delivery row (not
  cancelled; + Archive 'Not delivered') with an ETD whose BL# is not on PPC In_Transit. `_etd_flag`: ARRIVES AFTER STOCK-OUT > ETD PASSED
  > SHIPS WITHIN `ETD_SOON` (7) DAYS > ON PLAN. A date in the BL# column = no BL# (`_bl_txt`). In no projection.

### Daily email (`write_daily_email`, `6_Email_<date>.html` only) - the email the user sends
Layout = the user's 18-Nov-2026 sample: Dear all, intro (sources + base date), (no 'Needs attention' block since 3-Dec-2026),
lead-in line, '1. Critical' + one line ('Materials will run out of stock within the transit lead time. ' + reschedule sentence), sub-tables
'1.1 Raw Materials' / '1.2 Packaging' / '1.3 Consumables' (older layout, see 3-Dec below: Material / Supplier / Cover today / 'Stock zero from → to (⚠ = starts
inside the transit lead time)' = ALERT `r['per']` in red, no wrap / 'Arrival at plant (Final AtA)' = `ata_show` (= 4_Status / 1_MRP, user 26-Nov-2026) / Situation), '2. Upcoming ETD Alert' + one line
+ '2.x' tables Material / Supplier / Deliveries / Quantity / Next ETD / WSA plant date (numbers follow the sections / groups that have rows), Notes. NO signature (user 18-Nov-2026: Outlook adds it). Aptos 9 pt, no emoji. Tables split into Raw material / Packaging / Consumables (empty ones not printed; `is_pk`
= the `mgrp` rule). NO Summary section, NO counts in the subject / text, NO Overdue / Order-this-week tables, NO 'Alert' / 'Runs out'
columns on the ETD table; ETD rows = FUTURE ETDs that ARRIVE AFTER THE STOCK-OUT only, one line per material; facts only (no advice text).
**3-Dec-2026 short layout** (user 'email short'): Critical columns = Material / 'Customer: line' / Cover / Stock zero from → to (first 2 periods + '+N more' (user 3-Dec-2026, was 3)) / Situation; ETD columns = Material / 'Customer: line' / Deliveries / quantity / Next ETD / WSA plant date. NO Supplier and NO 'Arrival at plant' column, NO 'Needs attention' (`_email_suppliers`, `ppc_bom_suppliers`, `WSA_SHIPPER` deleted). 'Customer: line' = customers + production lines of the module plan lines `plan_l` that use the material from its first stock-out day on (none then = all lines); customers with the same lines share one text line. **3-Dec-2026 (2nd cut, 'remove line, keep customer, short name')**: column 'Customer: line' -> 'Customer' = short names only; Cover = '27 d', header 'Stock zero (⚠ = inside lead time)' (user 3-Dec-2026 'cover too long') (`cust_short` drops `EMAIL_CUST_FILLER` words: 'Pepper Solar Farm LLC' = Pepper, 'Banita (Encap)' = Banita (bracket text dropped), 'Clenera Crimson' = Crimson, 'SB Energy G12R' = SB; nothing left = full name), comma separated, no production line. Email only.
**Situation: PO / PR** (user 2-Dec-2026, reworked 3-Dec-2026 'dont leave blank, no need mention not covered days, focus on PR PO ETA ETD days late, no PO or no PR yet'; `note` + `prpo_note`): NEVER blank. Parts in order: 'In transit arrives N days late (stock-out, next arrival)' (next arrival AFTER the stock-out = `nx_after` in src/07, also the 5_Web Review "late" list; fixed 3-Dec-2026: `nx` = first arrival from today hid a late shipment when another one landed before the stock-out), 'N overdue', substitute note, then open PO / PR (`_prpo_by`, same source as 'ETA - PO / PR'): 'PO ETA dd-Mmm is N days late (stock-out dd-Mmm)' / 'is before the stock-out' / 'passed N days ago' / 'open, no ETA date'; no PO but a PR = 'No PO yet; PR ETA ...'; neither = 'No PO and no PR yet'. The old 'Not covered: N days' / 'In transit is not enough' texts are deleted (the stock-zero column has the periods). Information only.
**HTML only, phone page** (user 3-Dec-2026 'Email can't read. Give me the html format only so that I can open in iPhone'): the .eml Outlook draft,
`Daily_Email_Settings.txt` (To / Cc), `_email_settings` and the 4_Status attachment are deleted. ONE file `6_Email_<date>.html`: viewport meta,
16 px system font, subject as the page title + h1, `EMAIL_CSS`: wide screen = normal table, phone (< 640 px) = one card per row (column 1 = card
title, the others 'header: value' from `data-l`, red left border; red column stays red). Same words and numbers as before (checked word by word,
only 'the attached' dropped from the Notes line). Old `.eml` files of earlier runs still go to backup (`_FINAL_RX`).

- **BOM usage on the web page** (user 22-Nov-2026): `bom_use_of(code, where)` (one source) = line 'BOM usage N UOM / module' on the row / card + 'BOM usage per module by customer (source)' in Details. Presentation only.

- **DETAILS like WSA on 5_Web** (user 22-Nov-2026 "have detail like wsa has"): Details also hold the projected-stock chart (`det_data`: ALERT `S` = stock + PPC arrivals - plan, and stock-only line, PPC arrival ticks, stock-zero day, `DET_DAYS`=112 days), table 'PPC In_Transit arrivals' (ALERT `Tp`) and 'Open PO - not shipped yet, PPC PR_PO' (= the ETD alert rows of the code, `ETD_LATE`, supplier rule + dead supplier out; user 3-Dec-2026, was 'Open WSA deliveries' from 2_WSA). Shared `DET_CSS` / `DET_JS` / `det_inject`. Presentation only.

- **Line allocation reads Settings vendor names like 2_WSA** (user 26-Nov-2026 'A yes'; `allocate_lines` `src_of` = `_vend_hit`): Customer Supplier / Vendor Priority 'HU' = supplier row 'SHANGHAI HUITIAN ...', 'KB' = KIBING. Before, an exact-name match left SB Energy lines 3/4 RTV with NO supplier and Pepper / Lucky 7 with DOW only: MRP Daily HU 749 vs 2_WSA 716 on 27-Nov. Now the supplier rows add up to the material every day. Two plan lines with the same line key ('Arizona' + 'Arizona -Desri') ADD their demand (was overwritten: RTV supplier rows did not add up from 01-Feb; line short dates 1-5 days late for RTV 006 / 019, busbar 048, frame 131, tape 025). Vendor Priority code removed (never filled: `vpri` was always empty).
- **Stock Check 'Received since count' per supplier = that supplier's own receipts** (user 26-Nov-2026 'B yes'; `b['sup_rec']` from `apply_count_by_supplier`): 333 FLAT 0 / KIBING 7,200 (was 3,078 / 4,122 by count share).
- **Action List supplier rows (glass with 2+ suppliers) = their OWN arrivals** (user 26-Nov-2026 'Own'): 'Arrival at plant (Final AtA)' of a supplier row = only that supplier's PPC In_Transit lines (`_vend_hit`), like its stock / in-transit columns; the material row keeps all arrivals.
- **CUSTOMER GOES WITH SUPPLIER = one rule at the SOURCE of every list** (user 22-Nov-2026, 4 complaints in a row: "just a rule customer go with supplier ... this error repeated for years"; fix it at the source, never patch one page): (1) 2_WSA columns T / U: since 28-Nov-2026 they SHOW arrivals of a vendor no customer of that sheet may use (312 FLAT on 'Glass G12R Topcon SB Front', user option A 'show it, don't count it'); column AK holds them (full lock), so column V does not count them; (2) web page: BOM usage = only the customers of THAT sheet (`bom_use_of(code, where)`, `_cust_vendor`, customers without a Settings daily target but listed in your PPC BOM are included - Pepper), 'Open WSA deliveries' / WSA arrivals tables drop shippers the card's customers may not use (`usage_vendors`, `vend_ok`). Any NEW list of arrivals / deliveries / suppliers must apply this rule before it is written.
- **Inv. Days incl. NEXT ARRIVAL ONLY** (user 21-Nov-2026: "Web page and pictures, I also want to see inv day with the next arrival only"):
  `alert_eval` `days_nx` = (Estimated stock today + qty of the first arrival in T, late lines on the base date) / Usage/Day. Shown on
  5_Web (Details, panel column 'Days of cover (+ next arrival only)').
  Presentation only: in no Excel output and no calculation.
### Housekeeping
- **Safe save** (user 29-Nov-2026: "Write to a temp file, then rename it only after a successful save. Delete the old outputs only after all
  new files are verified, and keep the last good set in a backup folder. If a file is open in Excel, show a clear message and make no changes.")
  `src/01`: `stage_start` (end of the input setup in src/02, not for --check-only): `locked_outputs` (output + backup folder; Windows = file cannot
  be opened for writing, 3 tries / 2 s; elsewhere Excel's `~$` owner file) -> `ERROR: OUTPUT FILE OPEN ... NOTHING WAS CHANGED` + exit 1; then an
  empty `_new_outputs/` next to the outputs (same disk = rename; one left by a killed run is removed). `out_dir()` = that folder: 3_Inbound,
  1_MRP (+ 4_Status next to it), 5_Web, 6_Email, 7_Summary are written there. Previous files are still read from `OUTDIR` (PREV_MRP,
  RM Issues carry-over). Step 2 of the alignment gets env `UPD_STAGE` / `UPD_OUTDIR` (writes into the parent's folder, OUTDIR = the
  real folder); the process that made the folder commits. `commit_outputs(required)` (only when no ERROR, step 2 exit 0): `verify_output` every new
  file (.xlsx zip CRC + opens with sheets, .html ends `</html>`, .txt UTF-8) + each required kind there (3_Inbound, 1_MRP);
  locks checked again; then old `backup/` aside, previous files of the kinds made today -> `backup/`, new set in (`_mv`, 4 tries for OneDrive);
  any failure puts back what moved. A kind not made today keeps its old file in place. `--keep-old` = older dates stay in the output folder
  (same-name files still go to backup). Not committed (atexit `_stage_drop`): `_new_outputs/` removed, outputs untouched, the summary kept as
  `7_Summary_<date>_FAILED.txt` (not for an open file). `output_kind` = exact script names only (old long names too); `Daily_Email_Settings.txt` (not read since 3-Dec-2026)
  stays in the output folder. Replaced: `delete_old_outputs`, the 1_MRP / email / web / review delete loops, `_wsa_save` '(2)' copy,
  `_put_file` in-place write, `_wsa_backup` stub, 'DO NOT USE' list on a run stop.
- **Run stop** (user 29-Nov-2026, reliability audit H1-H9 + H11): an input that was FOUND but could not be read stops the run with
  `stop_run(step, err, file, sheet, why)` (`src/01`). `RunStop` is a BaseException, so no `except Exception` in a build step turns it
  back into a NOTE; `_run_stop_hook` prints one `ERROR: RUN STOPPED - ...` block (step | file | sheet | error),
  writes 7_Summary ('--- RUN SUMMARY: STOPPED ---', kept as _FAILED.txt), removes step 1's temp folders; exit code 1. No output is changed (safe save).
  A file that is NOT THERE keeps its documented fallback (no PPC = MB52 stock,
  no in transit, WARNING). Stops: units (`_unit_tables`), PPC In_Transit read / no header / missing column `IT_NEED` (headers matched exact,
  then by `_hnorm` without the final dot), PPC file that cannot be opened (`find_ppc`), physical counts, your BOM, Standard BOM / CS rates,
  PPC Count Item Category, batch suppliers (MB52 + In_Transit), glass batch split, RM Issues carry-over (old 4_Status unreadable), GRN
  receipts, count estimate, count roll-forward, Settings, Production Plan, ALLOWED VENDORS per material, ALERT list / sheet, final 1_MRP
  save, shipment catalog, 2_WSA column T arrivals. Everything else stays a NOTE / WARNING.
- **Input check** (user 29-Nov-2026: "check each required file and sheet exists, required columns found by header name, key columns no blank or
  non-numeric values, dates valid, duplicate keys, warn when an input file is older than a threshold I can set; one clear report; stop on blocking
  errors, keep going on warnings; --check-only"). `run_input_check` = first line of the main run (src/15); `validate_inputs` + `INPUT_SPEC` in src/02b.
  One `INPUT_SPEC` line per sheet: file (WSA / PPC / MIS / MRP / MB52), sheet name(s), `use` 'calc' (problem = ERROR) or 'info' (= WARNING), `need`,
  `cols` (by header name: spaces / case / final dot ignored; 'a|b' = either; header row = top-10 row with most of them), `key` (not blank),
  `num` (number or blank; `ok_txt` e.g. Count 'no counting'), `date` / `date_req`, `dup` (always WARNING), `row` (column that makes a data row),
  `orphan` (BOM Material without FG Material = 'NOT read'), `pos` (MIS sheets read by column POSITION: header must sit there), `sev` override.
  Severity follows what the code does: Total_Plan_Req rows with no BOM match (127 OEM Desri rows, 29-Nov) and In_Transit dates = WARNING (the code
  leaves them out on purpose); PPC Count / BOM / MB52 / WSA Plan / MIS numbers, missing calc columns, Settings basic / advanced numbers that are
  text (read_settings would use the default silently), no planning sheet = ERROR. Dates: date cell, Excel serial, text, SAP yyyymmdd (PR 'Delivery Date').
  WSA planning sheets (as `extract_fast`): text in 'Required Plant Date' next to numbers + same date twice in a block = WARNING.
  File age = `file_data_date` (Excel saved date) vs today; limit = `--max-age N` > Settings row 'Input file max age (days)' (column A / B, optional,
  read by the check only) > `INPUT_MAX_AGE_DAYS` 2; MRP.xlsx (master data) has no age limit. ERROR -> `stop_run('checking the inputs')` (7_Summary
  STOPPED, exit 1). `--check-only` = report only, no output file, exit 0 / 1. Step 2 of the alignment gets `--validated` (no second check) and the
  warnings in env `UPD_INPUT_WARN`, so they are in the final run summary once. Real inputs 29-Nov: 0 errors, 8 warnings, outputs identical.
- **One summary at the end**: step 2's `run_summary` runs at the very end of the run (also Inbound-only runs and a failed 1_MRP), so every
  NOTE / WARNING / ERROR printed after the 1_MRP build is in 7_Summary. Old 7_Summary files are deleted without waiting for today's (it is
  always written at the end). Any `ERROR` line = exit code 1 (step 1 also when step 2 failed).
- **`compare_outputs.py <before folder> <after folder>`**: every output file, every sheet, every cell (value / formula AND cached value);
  html / txt by line; .eml by header, text part and the attached 4_Status cell by cell. Run-time stamps (times of day, 'N s', today's
  date-times, MIME boundaries) are reported apart. PASS = same output. Use it for rule 4 (before = `git worktree add <dir> HEAD`).


### UNIT = YOUR BOM UNIT (user 26-Nov-2026 - BUILT 26-Nov-2026)
User: "I want to see unit of measure in my bom only. If you see other unit you must ask me how to convert into my bom unit, e.g. RTV 1 DR of HU = 270 kg, 1 DR of DOW = 250 kg".
Answers (26-Nov-2026): 1 RTV006 shown in KG (BOM); DR -> KG by supplier: HU 270, DOW 250 (= PPC Count 'Quantity' column per row) | 2 BOX -> PC = 1,000
(laser labels CST1710 / CST1334; SAP stock 7 / 65 boxes now 7,000 / 65,000 PC) | 3 EA = NOS | 4 NOS = PC | 5 LITER = L | 6 ROLL -> KG from Count
'Quantity' (14.45 / 21.8) OK as is | 7 not in your BOM (RMALF131, RMJUB167): keep SET (SAP unit) | 8 2_WSA follows too: the planner's drum-typed Sealant
sheet converted to KG (deliveries by shipper factor) | 9 unknown supplier of a DR line = 270 (HU, main) + flagged on Check | 10 a unit with no conversion =
run continues, line shown 'UNIT ?' on Check and LEFT OUT of the numbers (never guessed).
**Code (src/02)**: `bom_unit(code)` = PPC BOM 'UoM' (blank / 'None' = not in your BOM -> SAP unit stays); `sap_unit(code)` = raw MB52 unit (PPC, MIS), MIS
Common Name, PPC Count base unit; `to_bom(code, qty, unit, sup, src)` = THE conversion: same unit / synonym (`UNIT_SYN`: EA=NOS=PCS=PC, LITER=L, ROLL=ROL,
DRUM=DR) unchanged; else x PPC Count 'Quantity' of the row with that Base Unit + BOM UOM (`_unit_tables`, per 'Supplier Code'); supplier by `_sup_pick`
(one supplier = it; SAP batch '1HU0..' / name word 'HUITIAN' starting with the code; unknown = first Count row = main supplier, logged); none -> None.
Applied where quantities ENTER, once: `_CachedWB.__getitem__` -> `_unit_rows` (`UNIT_SHEETS`: MB52 [stock, batch = supplier], MIS Total Plan Req +
Standard BOM [rates, plan], Common Name [label], RM Status for OEM JW [JW], PPC PR / PO / GR [ETA columns, GR reference]; unit cells relabelled to your
BOM unit), `normalize_in_transit` (1_MRP: Final Pending / Final Qty / PPC GRN by the traced material + supplier), `ppc_arrivals` (2_WSA, same rule),
`wsa_block_to_bom` (src/13: the planner's WSA sheet cells Balance / Demand / Actual / Delivered / Scheduled / ... when the Count has the conversion of the
sheet unit, e.g. 'DRUM(270KG/DRUM)' -> KG; deliveries by Shipper; used by `_wsa_read` (2_WSA, Archive) AND `extract_fast` (1_MRP Open PO WSA); E4 says
'your sheet unit ... -> KG'). Count = Qty_BOM (its BOM UOM = MRP unit). MRP unit (`b['uom']`) = your BOM unit first. PACK_KG / BLOCK_INFO deleted.
**Check** (`unit_bom_checks`, src/05): one row per (source, code, unit, supplier, factor): 'Converted to your BOM unit' (Low; Medium when the supplier is
not known = main supplier used) and 'UNIT ? - no conversion, left out of the numbers' (High). Proof 26-Nov-2026: count 62.52 DR x 270 + 24 DR x 250 =
22,880 KG; stock rolled forward 18,036 KG (was 68.58 DR); in transit 1,820 DR = 491,400 KG; labels SAP 7 / 65 BOX = 7,000 / 65,000 PC; check_align PASS.

## 5_Web Reports - DELETED (user 30-Nov-2026: "Delete script build tab report inside 5.web")
Built 29-Nov-2026, deleted 30-Nov-2026: `web_reports`, `_xl_recalc_start` / `_xl_recalc_done` (Excel / LibreOffice on a copy), `_xl_read` / `_xl_layout` /
`_xl_styles` / `_xl_cell_text` / `_xl_fill` / `_xl_sheets`, `WEB_RPT_KINDS` / `WEB_RPT_TITLE`, `WEB_RECALC_TIMEOUT`, the packed `rzN` sheet data, the
'Reports' tab + bottom-bar item + feed cards, the Excel-style viewer and the Reports / sheet lists of the ☰ menu. Do NOT rebuild. The ☰ menu stays
(views + material search, 'Search a view or material'); 1_MRP / 2_WSA / 3_Inbound / 4_Status are opened as files. Old code: `git log -p`.

## 5_Web back-to-top button (user 29-Nov-2026: "I want a button to scroll up to the top")
Round red '↑' (`#top`, src/09 page template), right side above the bottom icon bar, z-index above the material page. Shows after ~0.8 screen of scrolling of the page or of the open material page (`#ov`, own scroll); tap = smooth scroll of that view to the top. Every tab. Presentation only.

## 5_Web text size + Share buttons (user 29-Nov-2026: "5_Web add a button to increase / decrease font size and a share button" + Economist article screenshot, top-right 'AA' + share)
One pill (`.acts`, src/09 page template) = 'AA' + share icon: on the home page right of the intro line (`.subr`), on the material page right of the back button (`.bt`). 'AA' opens a small box: A (smaller) / % / A (larger) / Reset; steps 85-100-115-130-150 % (`FZS`), DEFAULT 115 % (`FZ0`, user 30-Nov-2026 'default font 115%'; Reset = 115 %), remembered on the device (localStorage 'fz2', new key so the new default reaches every phone once). It scales the CONTENT only (CSS `zoom` via body class `fz` + `--fz`: intro, lists, Summary, Calendar, Weeks, Review, Reports list, material page except its button bar); the masthead, tabs, bottom bar, Menu and the Excel viewer (own zoom) stay; long words / no-wrap spans wrap so the page stays phone-width at 150 % (tested every tab). Share = the phone's share sheet (`navigator.share`): home = title 'Material Daily Update <date>' + the intro line; material page = name + 'Days of cover (stock only)' + the stock-zero text + the 'next:' line (`nxl` = `next_arrival_text`, same text as the page; no new number); page opened from a web address = its link, opened as a file = the 5_Web file attached when the phone allows it (read once at page load: `navigator.share` must be called straight in the tap, no `await` before it, or iOS refuses it - user 29-Nov-2026 'I click share and see Share not available here'). Share sheet missing or refused (file preview / in-app viewer) = own 'Share' panel (`shPanel`): the same text + Copy (clipboard, else select + copy) / Email (mailto) / Message (sms). Presentation only.

## 5_Web Review tab (4_Status challenge panel, user 28-Nov-2026; was the separate 8_Review file until 29-Nov-2026)
User: "4_Status is the only report to the supply chain manager, production manager and S&OP manager to challenge my output report. 3 critical
most important questions only each person." `review_panel_html` (src/09), the 'Review' tab of 5_Web (user 29-Nov-2026 "Move 8_Review to a new tab inside 5_Web"; 8_Review file = deleted page, do not rebuild; old files go to backup/ via `RETIRED_KINDS`): EXACTLY 3 questions per manager about what
4_Status shows; the planner's answer = ALERT rows (= BOM Weekly) + the finished 4_Status read back (`_review_status_read`: BOM Weekly stock
columns, RM Issues). Rule-based, offline. RM Issues read from 1_MRP since 1-Dec-2026. Presentation only, no new number.
- **S&OP**: 1 commit the plan for `REVIEW_WEEKS` (4) weeks = class 0/1 with first stock-zero inside; 2 MW at risk + customers = open RM Issues by
  Production Impact (MW), Project (not added up: they overlap); 3 orders to release this week = class 1, first stock-zero - lead time <= `RELEASE_WINDOW`.
- **Production**: 1 line stop in `COV_RED_DAYS` days (class 0) + next arrival (`ata_show`); 2 substitute (`subcov`) for class 0;
  3 stock trust = SAP MB52 vs physical count more than `REVIEW_GAP` (50 %) apart, at-risk materials first.
- **Supply chain**: 1 class 0 with nothing in PPC In_Transit (+ PO / PR ETA from `ata_show`); 2 class 0 whose next arrival is after the first
  stock-zero day (days late); 3 overdue (`ovd`) + Pending GRN (`pending_grn_qty`).
- Scope (user 28-Nov-2026): S&OP + Supply chain = raw materials only (`_heat_grp`==0 = the 4_Status RM group; RM Issues are RM already); Production = all materials (RM, PM, CS).
- **Supply plan / Logistics / Holiday risk call-outs - DELETED** (user 30-Nov-2026: "Delete holiday risk, supply plan risk and logistic risk from
  review in 5.web"): `_review_risks`, `_review_holidays`, `_rv_qd`, `port_country` / `PORT_COUNTRY`, `holidays_on`, `HOLIDAYS` / `HOLIDAY_DEFAULT`, the
  1_MRP Settings 'HOLIDAYS' table and the `HOL_PRE_DAYS` / `HOL_POST_DAYS` / `US_HOL_POST_DAYS` rows are gone. The Review tab = the 3 x 3 questions only.
  An old 'HOLIDAYS' section in MRP.xlsx Settings is skipped (never read as another section). Do not rebuild. Old code: `git log -p`.
- **Material page 'Review' pill** (user 29-Nov-2026: "review tab next to Weeks tab when I go inside; just about the material that I click"): 4th pill after
  Overview / Arrival / Weeks. Every Review line is built with `_rv_it(row, text)` (a str that keeps its ALERT row(s); text unchanged, so the Review tab is
  byte-identical); `review_panel_html` returns (tab HTML, {id(row): lines}) and each material gets the question / risk heading + its own line. Status
  per line: a block that is red only because of 'AT RISK' lines shows a line without it as Watch. Extra material-only line: Production Q2 'no substitute
  on Settings' (the tab joins those names in one line). 4_Status Item name -> row by name; RM Issues 'Material (code + code)' -> rows by code.
  No line = 'No Review question or risk call-out names this material today.' Presentation only, no new number.
  Substitute first (user 29-Nov-2026: "EPE 420 ... substitution material"): the line that carries the material's `subcov` text goes to the top; a
  material with a substitute but no such line (not critical) gets a 'Covered by substitute' card with the same `subcov` text (= Overview Details).
- **Layout** (user 29-Nov-2026: "Review in 5_Web is difficult to read"): intro + colour legend (At risk / Watch / OK counts) + 'At a glance' box (one row per card: status dot, question, item count, tap = jump + open). Each question = a folding card (`<details>`, red open, Watch / OK closed; header = status chip, Q#, 'N items'). Each answer line (`line()` in `review_panel_html`) = numbered material name in bold (CSS counter, Review tab only) + flags as red tags ('AT RISK · stock zero ..', 'ARRIVES AFTER THE STOCK-OUT', 'at risk') + **one bullet per fact** (user 29-Nov-2026: "still hard to read; order it and use bullet points, not all on one row"; break at '; ' / ', ' before a lower-case label / POL / POD / STATUS / ES Status / WSA row / Pending GRN / ETD passed / Not counted, and at '. Then' / '. With', never inside brackets, `tsp`) + **sub-bullets for lists** (`sub`): stock-zero windows, holidays, substitute covers ('; '), customers ('customers A x%, B y%'), arrivals ('|' and the ata_show line, one arrival each), vessel '(POL → POD, booked ETA, now, arrival at plant)'. US-holiday port ETA / arrival dates in date order; 'No substitute' names joined by '; ' (names hold commas). Same words and numbers as before (checked word by word). Material page Review pill uses the same line; substitute line = class `sbl`.
- **News style** (user 29-Nov-2026: "rewrite the Review text in a journalistic style; I use it in the weekly S&OP meeting, leadership must understand fast"): every card = red status chip + **headline that states the finding** (count + earliest date / largest value already in the lines: 'Plan not safe to commit: 4 raw materials run dry by 22-Dec - first on 25-Nov'; `_pl` = singular / plural + verb) + the manager's question in small grey ('Asked ...'; still EXACTLY 3 per manager) + one 'why it matters' sentence + red 'Decision needed' box (only when there is something to decide). Top of the tab: red kicker 'S&OP brief · stock as of <base date>' + top story (first red manager headline, tap = jump) + one-line count lede; 'At a glance' = 'Headlines' (headline text). Detail lines unchanged (material page unchanged). No new number.
- **Arrival quantity AND days** (user 29-Nov-2026: "Arrival qty in all Review need to show both quantity and inv day converted"): every arrival
  quantity in the Review tab (+ material page Review pill) = '93,480 PC = 16.7 days' (`qty_days`, src/14 = the `ata_days` division qty / Usage/Day;
  `ata_show(.., qty=True, uom=)` for the arrival list, `qty_days` for the overdue lines). User 29-Nov-2026 "Yes, and same for calendar and week tab in 5_Web": the SAME format in every output - `ata_show` (1_MRP ALERT /
  Action List / Material Status, 4_Status 'Arrival at plant' + 'next:' line, 5_Web Summary, 6_Email), 4_Status 'ETA - PO' / 'ETA - PR'
  (`_eta_cols_days`, unit from the sheet's UOM column) and the 5_Web Calendar / Weeks arrival + PO / PR ETA lines (JS `qd` = `qty_days`). Not changed: 'Not counted (no customer demand yet)' in transit (show it, don't
  count it = quantity only) and the substitute's own arrivals inside the `subcov` text. No Usage/Day = quantity only.
- Every answer lists EVERY material and every customer (user 28-Nov-2026: no '+N more on 4_Status', no '...'; e.g. the Subanci glass 356 was hidden). REVIEW_* numbers = DEFAULT. Old 8_Review files deleted.

## Numbers register (added 21-Nov-2026; enforced by `check_rules.py`)
Every hard-coded threshold / fallback has an OWNER. **USER** = the planner decided it: never change it without asking first.
**DEFAULT** = nobody confirmed it: do not change it silently, do not quote it as the planner's rule, and ask the planner to confirm it
when it matters. A number NOT in this table = treat as DEFAULT and add it here (and to `check_rules.py`) when you touch it.
After agreeing a change: update the code, this table and `check_rules.py` in the SAME commit. `python check_rules.py` must PASS.

| Number | Value | Owner | Note |
|---|---|---|---|
| Every day threshold = the material's transit lead time | rule | USER (Nov 2026) | target days, ALERT 'under lead time', reorder, look-ahead |
| `COV_RED_DAYS` red cover | 7 days | USER 12-Nov | "Red is under 7 days" |
| Web pages: list rule (= the material's transit lead time, `in_lead_time`; was `DASH_HTML_MAX_DAYS` 21) / weeks (`DASH_HTML_WEEKS`, `WSA_HTML_WEEKS`) / colours / width | lead time / 16 (scroll sideways) / red <7 (incl. zero), light red 7-21, grey 21+ (all 3 pages, 22-Nov) / week column 56 px fixed, material column 2/3 | USER 22-Nov | both pages (WSA web page too) |
| `BOARD_MAX_DAYS` Shortage_Board day strip | 63 days | DEFAULT | strip = longest lead time of the listed rows, capped here |
| `CONSUMABLE_CODES` | 7 codes | USER | |
| `LEAD_TIME_RM` fallback | 49 | USER 21-Nov | only when the Settings row is missing (Settings row wins) |
| `LEAD_TIME_CSPM` fallback | 14 | USER 21-Nov | |
| `PLAN_AVG_DAYS` Action List daily plan | 49 days | USER 21-Nov | fixed in the code, NOT a Settings row |
| `CUST_TARGET_DEFAULT` | Pepper 3000, Lucky 7 3000, Crimson 3600, SB 3600, Snowflake 4000 OEM | USER 21-Nov | only when Settings has no CUSTOMER DAILY TARGET |
| `ALERT_HORIZON` / `RISK_DAYS` / `RELEASE_WINDOW` / `ETD_SOON` | 112 / 5 / 7 / 7 | USER 21-Nov | Settings rows |
| `RESCHED_OUT_X` / `SHORT_HORIZON` / `ATA_SHOW` / `MOVE_DAYS` | 3 / 60 / 4 / 14 | USER 21-Nov | |
| `DASH_STEP2` / `DASH_BLUE1` / `DASH_BLUE2` / `DASH_MIN_LT` | 14 / 14 / 39 / 14 | USER 21-Nov | 1_MRP dark colours |
| `PRINT_MAX_COVER` DMS BOM Weekly filter | Days of cover (stock only) < 22 | USER 25-Nov | rows hidden by the autofilter, print / PDF shows only these |
| Safety stock method `ss_rop` | z x SQRT(LT x sd_day^2 + Usage/Day^2 x sd_LT^2); ROP = Usage/Day x LT + SS | USER 28-Nov | option A 'service level', replaces SS = lead time of usage |
| `SS_SL` service level % per ABC x XYZ | AX 98, AY 97, AZ 95, BX 95, BY 95, BZ 92, CX/CY/CZ 90, PM 90 | DEFAULT 28-Nov | Settings 'SAFETY STOCK' table |
| `SS_LT_SD_PCT` | 25 % of lead time | DEFAULT 28-Nov | lead-time std when the WSA ETD -> plant history has < 2 deliveries; Settings ADVANCED row |
| `PRINT_MIN_SCALE` A4 print zoom floor | 55 % | DEFAULT 25-Nov | ALERT / Action List / BOM Weekly print (`print_a4`) |
| `IT_STATUS_ONLY` / `UNLIMITED_CODES` | False / PMPKM338, 523 | USER 21-Nov | |
| PPC line without ATA | Revised ETA Port + 5 days | USER 21-Nov | since the ETD+ETA+BL#+AtA rule: only when the sheet has NO Final AtA column |
| PPC In_Transit line counts only with | ETD + ETA + BL# + Final AtA | USER 21-Nov | `PPC_IT_NEED`; STATUS text still not used |
| Status WATCH | lead time + 14 | USER 21-Nov | line CRITICAL (2/3 of lead time) retired 30-Nov-2026 with the Material Status boxes |
| Tracing / In_Transit read stop | 2+ points better / 500 empty rows | USER 21-Nov | |

### Safety stock / reorder point (`ss_rop`, user 28-Nov-2026)
Request: "Deep dive into advance settings now, i want it back in mrp daily because I want to calc safety stock reorder points" -> option A
(service level) + 'everywhere'. Before: reorder = Usage/Day x (LT + LT), i.e. safety stock = one lead time of usage, in two copies (07 / 08).
- `ss_rop(code, need, lt)` in `src/01`: d = Usage/Day of the row (`usage_day`), L = `tgt_days(lt)`; sd_day = `demand_cv` (std / mean of the
  plan on production days of the same window) x d; sd_LT = population std of the WSA ETD -> plant days (`lt_sd`, 2+ deliveries and std >= 1 day: a 0 std = the planner's fixed planned offset, not real variation), else
  `SS_LT_SD_PCT` % of L; class = ABC (value) + XYZ (weekly CV) from `segment`, PM for packaging; z = NormalDist of `SS_SL[class]`.
  SS = z x SQRT(L x sd_day^2 + d^2 x sd_LT^2) = d x z x SQRT(L x cv^2 + sd_LT^2); ROP = d x L + SS. Inputs per code in `SS_STATS` (`build_new_mrp`).
- Used by: Material Status 'reorder level' + status (`alert_stock_fields`), ALERT (formulas) column I (`ss_xl` constants, live), RM Issues /
  Stock dashboard status, 1_MRP 'MRP Daily' + 'MRP Weekly' rows 'Safety stock (<class> <z> z)' + 'Reorder point' per day (Usage/Day of that
  day's window; weekly = end of week) and amber on 'Projected available balance' when 0 <= balance < reorder point (conditional format,
  before the plain rule), 2_WSA row 4 (safety stock + reorder point today, sheet Usage/Day from column E demand).
- ONE lead-time std per run: step 1 (your own WSA file) writes it to `lt_sd.json` in the run's WSA_ROWS_CACHE folder, step 2 (aligned
  file, other delivery list) reads it, so 2_WSA row 4 = 1_MRP (output-checker 28-Nov-2026: 312 / 333 / EPE 420 differed). Median lead time NOT shared.
  `check_align.py` compares 2_WSA row 4 with MRP Daily as SS / ROP (independent of the sheet's Usage/Day).
- Settings: table 'SAFETY STOCK - service level %' (class | X | Y | Z, PM in X; values 50..<100 read), ADVANCED row 'Lead-time variation for
  safety stock ...', TRANSIT LEAD TIME column I 'WSA history std (days, safety stock)' (information).

Old Settings rows (target days A/B/C/packaging/Z, line CRITICAL, daily report, look-ahead, safety, days of cover, weeks) are NOT read;
user 21-Nov-2026: "delete rows" -> removed from MRP.xlsx Settings (cleaned copy sent); the script does not write them.

## Known data quirks (NOT script bugs)
- MB52.xlsx has no save date inside -> the file date = the Windows file date (an uploaded copy gets today's date).
- WSA sheet `Glass G12R Topcon Subanci` (planner's original) lists only 356 but its Demand / deliveries count front + back glass (MIS: 356
  + 333); on the planner's original file the Check 'Plan' mismatch for glass is expected (the aligned file splits it).
- 268 = back glass (printed, with hole), 280 = front (HTAR) per MIS Common Name. SAP numbers the user quotes can come from newer files.
- Customer spelling `Clenera Crimson` vs `Cleanera Crimson`: fix it on the Settings sheet.
- "In PPC In_Transit, not in WSA" shipments on the Check sheet = the planner has not added them to the WSA sheets yet.
- 4_Status 'Other Materials': PPC Count column K ('Material Req Qty per Day') is an XLOOKUP into the PPC 'Usage' table and has
  numbers only for BOM materials, so most rows show 'No demand'.

## How to work on this repo
1. **Get a concrete symptom first**: material code, sheet, value shown, value expected. Don't guess at fixes.
2. **Reproduce with the real input files** (the user uploads them; they are not in the repo).
3. **Prove the fix**: run the script before and after, then compare every sheet of the outputs. Only the expected cells may change.
   The console output should stay the same unless the fix is meant to change it.
4. Keep fixes small and explain them in plain language, with a before/after table for the affected materials.
5. **Never commit the Excel input or output files** (company data).
   **Python 3.9+**: no quotes of the same kind inside an f-string expression (3.12+ only). Check every change with
   `/usr/bin/python3.11 -c "import ast;ast.parse(open('update_inbound.py').read())"`, and run `python check_rules.py` (must PASS;
   a FAIL = a registered number moved - see 'Numbers register').
   After the run: `python check_align.py` (must PASS) = every field shown in 2+ outputs (stock, SAP, count, Usage/Day, days of cover,
   lead time, first stock-zero day, stock zero from -> to, Arrival at plant, next arrival, in transit; 1_MRP ALERT / Material Status /
   Action List, 3_Inbound, 4_Status, 5_Web, 6_Email) has the same value for the same material. A DIFF = one output has its own copy of a
   rule: move it to the ONE shared function, never patch one output (user 26-Nov-2026).
6. **Independent check (user rule, Nov 2026, lightened 14-Nov-2026 to save usage)**: run the `output-checker` subagent
   (`.claude/agents/output-checker.md`; tell it the before-script, e.g. `HEAD~1`) ONLY for LOGIC changes (a calculation, mapping, projection,
   date, stock, plan or vendor rule). Do NOT run it for text, label, colour, layout or width changes - for those do step 3 only. Fix every
   proven finding and re-run the checker, at most 3 rounds. Send the files only on PASS, or say plainly which findings are still open.
   Show the checker's verdict and findings table in the reply. State in the reply whether the checker was run and why / why not.

## Working with the user
- Correct the grammar and vocabulary in the user's message first (US English), then restate the request as a developer requirement, then answer.
- **Two daily outputs, one logic** (top of this file): prove both outputs in the comparison.
- **After every change to `update_inbound.py`, send the updated file to the user (attachment) in the same reply**, after it is tested, with one
  line on what changed. Also send the output files (`1_MRP_<date>.xlsx`, `3_Inbound_<date>.xlsx`) from a fresh run on the latest inputs,
  put in `output/` (git-ignored - never commit or push them).
- Use simple, clear language. Planning terms (MRP, MB52, JW, OEM, BL, ETA) are fine.
- **Say when a new session is better** (standing rule): at the end of a reply, with the reason, when the conversation was already summarized
  once and the task is done; a big new feature is next on a long context; or the next request is a new topic / a new day's run. Handover:
  the work is on the session branch until merged into `master` (a new session starts from master, so offer a pull request; create it only
  when asked), the 5 input files to upload (the planner's own WSA file - the script never changes it), and the open points below.
- The user wants fewer messages per result: when a request has open choices, build the recommended option and say so, instead of asking
  (ask only when the answer changes the numbers).

- **Line stop for a 1-line, 1-source material** (user 29-Nov-2026, RMJUB167 'covered here' while the line stopped 01-Dec): `allocate_lines`
  skips it (pooled = exact); `build_new_mrp` now fills its stop with the `line_run_days` pooled rule (first day projected stock < 0 AND the
  line needs it), so MRP by Line 'Short from', MRP Daily line rows (red) and line run days use the same day.
- **SAP GR already in MB52 = not in transit** (user 29-Nov-2026 '5 A'; 20-Nov invoice 81117083, 3,600 front 312 + 3,600 back 333 counted
  twice): `gr_in_stock` (src/02) = the ONE calculation use of PPC GR. The PART of a pending PPC In_Transit line that PPC GR already posted
  is taken off in transit: same invoice (`GR_INV_HEADS`, = INPUT_SPEC; real PPC = 'Reference') + the line's Final RM Code or RM Code, GR
  qty with Posting Date (`_any_date`: date / Excel serial / text) on / before the MB52 date (`file_data_date` of the MB52 source, else BASE
  DATE), net ('H' = minus; no Debit/Credit column = the qty's own sign). Partial GR = only that qty leaves (checker 29-Nov: 1,000 ROL GR
  on a 23,040 tape line removed all of it); one GR qty is used once over the lines of the invoice + material (sheet order, `used` per
  reader). ONLY for a material with NO PPC count (raw PPC code; the run's alias is not built yet when In_Transit is read - a line on an
  alias code of a counted material is not protected, none on 29-Nov). Called by `ppc_it_rows` (1_MRP + every MIS-In-Transit reader) and
  `read_ppc_in_transit` (2_WSA column T). One NOTE lists the lines (`gr_double_note`). PPC GR = INPUT_SPEC `use='calc'` (wrong date /
  qty = ERROR). No invoice column = WARNING, check not done. 29-Nov real data: only 0.04 leftovers matched (EPE 045 / EVA 099, counted).
- **Broken MRP.xlsx** (user 29-Nov-2026): found but not a readable Excel file = `stop_run` (`_mrp_readable`, rule 8); was 'no MRP.xlsx' + MIS plan only.

## Open points (ask the user; remove when answered)
- Count-rolled material with SAP GR posted BEFORE its count date + line still pending = in the count AND in transit. Not in 5 A; ask.
- SPEED (user, 12-Nov-2026: "The script is too slow"): 68-74 s on the real files (step 1 11-13 / aligned WSA 17-20 / step 2 39-43); no single
  hotspot (30 saves + 28 loads in step 2, `make_daily_material_status` ~1/3). Real gains need (a) dropping outputs / sheets the user does not
  open, or (b) a calc / presentation split. Asked which outputs they open daily + the 'Timing:' line from their PC (not answered).

- **5_Web_<date>.html** (`write_material_daily_update`, named 'Material Daily Update' by the user 22-Nov-2026; was Match_Centre, user 22-Nov-2026 "new dashboard inspired by OneFootball match page" + 4 app screenshots): 4th web page, one material = one 'match' (list of cards -> match screen: dark scoreboard header Inv. Days today vs Inv. Days + 21 d arrivals, arrivals = goals, stock-outs = red cards; pills Overview / Arrival / Weeks (user 23-Nov-2026 "weeks view tab next to arrival": the same 16 week cards for this material only, `wkHtml(rs,one)`, always open) (BOM usage tab DELETED 23-Nov-2026 "move per module to overview details": Per module + customer lines are now a row in Overview Details; the "Arrival at plant" block of that tab is gone; user 22-Nov-2026: Stats + 'Will it last?' + bell deleted, Ticker renamed Arrival); Overview = 'Coverage' (was Recent form; user 22-Nov-2026; design = the Shortage_Board week strip, user 22-Nov-2026 'Apply this design': one box per week up to the longest lead time of the listed rows, green triangle = PPC arrival that week, day / month under it, weeks after the row's own lead-time week faded) = Inv. Days per week; no 'D+N' day offsets anywhere, dates only (user 22-Nov-2026 'D+ is confusing') (whole number rounded down, red < 7, light red 7-21, grey 21+), Details, Top arrivals = quantity AND days (`qd`, user 30-Nov-2026 'top arrive convert qty to inv days'; Live table DELETED user 30-Nov-2026, do not rebuild); header 'vs' = the material name). Same rows / order as Material_Shortage; dark header only on the match screen (user's reference), page light. Presentation only; older ones deleted.

- **WEB PAGES = LIGHT THEME ONLY, WAAREE LOOK** (user 22-Nov-2026: "Keep light theme only. No more dark"; "Delete png, no need"): Material_Shortage / 2_WSA / Shortage_Board use Poppins, brand green (#2B7A3E, white page #FFFFFF), yellow #F5A623 accent, gradient bar + WAAREE wordmark; NO light/dark button, NO dark CSS. Chat_Update pictures / text were removed (`write_chat_update` deleted).

- **5_Web bars = ONE week strip** (user 22-Nov-2026 "fix this and I want all the bar look like this"): list cards, Coverage and Arrival tab all use `wkb(r)` (boxes + green triangle row + date); the old runway bar is gone. Triangle row is a flex box (line-height 0) so it never overlaps the date. Presentation only.

- **5_Web Arrival tab: 'Days of cover that day (after usage)'** (user 22-Nov-2026 "Bar tell red but below all green"; replaces "Days of cover (+ arrivals up to this one)", which did NOT subtract usage and showed 7.5 / 22.8 / 30.4 under a red week strip) = the daily cover on the arrival day, the SAME number the week-strip boxes use (`bom_day_cover` -> `r.cv[day]`, stock after usage incl. that arrival / that day's demand); below 1 = '0 · still short'; NOT capped at 60 (`ac`, output-checker finding); an arrival on a day without demand (Sunday) takes the next production day's cover + '(first production day dd-Mon)'. Presentation only. The scoreboard 'Days of cover (+ next arrival only)' and the 'incl. next arrival only' figures still ignore usage (user-defined, unchanged).

- **STOCK NEVER GOES BELOW 0 in every cover / stock-zero calculation** (user 23-Nov-2026 "How can you assume arrival can cover the zero inv in the past", then "go ahead with what I said"): demand lost on a stock-zero day is NOT owed; stock restarts from 0 at the next arrival. One source: `floor_path` / `floor_wins` (stock after each day floored at 0; stock-zero day = floored stock + net flow < 0). Used by `bom_day_cover` (week strips, daily cover, risk order, BOM dashboards, 4_Status), `alert_eval` windows (ALERT 'Stock zero from -> to', zero days in lead time, class), Action List / RM Issues `wins` ('Short from -> to'), supplier rows, `det_data` (Details chart), ALERT Calc formulas (Projected stock = MAX(0, ...), Stock zero = IF(prev + arrivals - plan < 0)), 2_WSA.html week cells of a sheet with an ALERT row, and the 5_Web Arrival tab ('Days of cover after this arrival (stock never below 0)'; 356: 29 Nov +30,000 = 4.7, 01 Dec +80,000 = 18.3). NOT floored (planner's own WSA formulas): 2_WSA.xlsx Balance C / Plant Days / Plant + Port Days / column V, MRP Daily / Weekly projection rows - ask before changing. Projection S itself (`x['S']`, 'Below 21 days from') still carries the shortage; the first below-lead-time day is the same either way. Presentation + stock-zero logic.

- **Web page header = cropped banner only** (user 22-Nov-2026 "delete this, I want header like this"): 5_Web + Shortage_Board show the banner image cropped below "Powering America with" (`.banw`), NO separate logo block (`MDU_LOGO_B64` deleted). Presentation only.

- **Header = text in the banner style, no banner image** (user 22-Nov-2026 "this text designed like above, then delete above"): white band, page title in a blue-green gradient pill (white bold), green sub line; banner image and `MDU_BANNER_B64` deleted (both web pages). **5_Web: summary line + "within 21 days" panel moved to a new bottom-bar tab "Summary" next to All** (All / Summary / Runs out / Low cover); Shortage_Board keeps its panel. Presentation only.

- **DAYS OF COVER NAMES** (user 22-Nov-2026 "Name like this: for all same calculation"): one name per calculation on every sheet and web page: 'Days of cover (stock only)' (was Inv. Days / Inv. Days today), 'Days of cover (+ next arrival only)' (was Inv. Days + 21 days arrival), 'Days of cover (+ all in transit)' (was Inv. Days incl. in transit), 'Days of cover (+ next arrival only)' (web pages). NOT renamed (other calculations): MRP Daily / Weekly projection rows 'Inv. Days (stock + in transit ...)', Action List 'Inv. Days at line daily target / plan ...'. Number-format / red-highlight checks accept both prefixes. Names only, no numbers changed.

- **5_Web Summary panel = LAYOUT C** (user 22-Nov-2026 "new labels but this style design"): per material a number row (name + group, 3 'Days of cover' columns) and a detail line under it (stock-zero periods in red, 'next: <date> · qty (+N more, total in 21 d)'). It lived only on branch epic-goldberg-d2dw2a and was never merged; now cherry-picked with the new names. Presentation only.

- **NEXT ARRIVAL ONLY replaces '+ arrivals next 21 d'** (user 23-Nov-2026 "Calc next arrival only from now on"): the Shortage_Board / 5_Web column, scoreboard and Summary panel (`dw`) now = `days_nx` = (Estimated stock today + first arrival, late lines on the base date) / Usage/Day; label 'Days of cover (+ next arrival only)', 'Cover + next arrival:', '<qty> next arrival'. The 21-day arrival sum is gone from those pages. Presentation only (no Excel / calculation change).

- **WEEK BOX / DAILY COVER = HOW MANY DAYS THE STOCK LASTS FROM THAT DAY** (user 23-Nov-2026 "make the week box mean how many days the stock lasts from that day"; RTV showed 357 / 282 on 25-Dec / 01-Jan because the old rule was that morning's stock / that SINGLE day's demand - a rule copied from the planner's WSA column V, never decided by the user for the boxes): `bom_day_cover` now uses the stock that morning (incl. that day's arrival, floored at 0) and uses it up day by day on the PLANNED demand of the next days (holidays / ramps count, zero-demand days count as days that pass, no later arrivals); last day fractional; after the LAST DAY WITH PLANNED DEMAND the rest of the stock runs at Usage/Day (`r['need']`; empty days after the plan end do NOT count as days that last - output-checker round 1: 431 edge protector read 162, 356 front glass 107; now 82 / 21). 'na' = no demand that day. Below 1 = same as before (day's demand not covered), so stock-zero days and the red < 7 rule are unchanged. One source for week strips on all web pages, BOM Weekly / Daily (Excel), 4_Status, risk order, Arrival tab. NOT changed (planner's own WSA formulas): 2_WSA.xlsx Plant Days / Plant + Port Days / column V stay single-day (stock / that day's demand), so on a sheet WITHOUT an ALERT row the 2_WSA.html week cell is still column V. Ask before changing those.

- **TRACING ORDER = SUPPLIER + MATERIAL DESCRIPTION FIRST** (user 23-Nov-2026: "I set rule always read suppliers and material description first"; do NOT ask the planner to correct PPC Final RM Code): a PPC Final RM Code that does not fit the supplier + description is overridden by the traced code and marked CHECK (23-Nov: FLAT invoices 81114864 / 81114865 are 2272 x 1128 "with hole" = 268, PPC says 333). Only exception: identical copied description with different unit prices (unit price + Final RM Code decide, user 21-Nov).

- **WEB PAGES LIST = WITHIN THE MATERIAL'S TRANSIT LEAD TIME** (user 23-Nov-2026 "falls within 21 days: change this rule to within transit lead time"): on all 4 web pages (Material_Shortage, Shortage_Board, 5_Web, 2_WSA) a material is listed when Days of cover (stock only) <= ITS OWN transit lead time (`in_lead_time(r)`, `r['lt']`), not <= 21; the arrival window of the panel / 'Next PPC arrival within the transit lead time' = base date .. base date + its lead time (`a21` keeps its name, `[:lt]`); texts say 'within the transit lead time'. `DASH_HTML_MAX_DAYS` is deleted (no 21 anywhere on the pages except the colour bands 7-21 / 21+, USER 22-Nov). Presentation + selection; no Excel output changes.

- **WEB LIST ALSO = ORDER-NOW STOCK-OUT** (user 23-Nov-2026 "want to see" pallet 535, 18.7 days vs lead time 14, runs out 09-Dec): `in_lead_time(r)` lists a material when Days of cover (stock only) <= its transit lead time OR its first stock-zero day (`k0`) <= lead time + `RELEASE_WINDOW` (7, the ALERT 'ORDER NOW' window, USER) - no new number. Adds pallet 535 and tape RMTTT00000018 (46.8 d vs 45, out 05-Jan). 2_WSA.html rows carry the flag `inl`. Sheets without an ALERT row have `a21=[]` (not listed). Presentation + selection only.

- **5_WEB = NEWS-APP LOOK + REVIEW TAB** (user 29-Nov-2026: "Move 8_Review to a new tab inside 5_Web. I want 5_Web designed the same as the app economist.com" + screenshot): white page, serif headlines (Source Serif 4, Georgia fallback) + Inter UI text, red accent #E3120B; sticky masthead = page title 'Material Daily Update' in red serif + base-date pill with red dot (own title, no Economist name / logo); top section tabs All / Runs out / Low cover / Summary / Calendar / Weeks / Review with a red underline on the active one; bottom bar with icons Today / Summary / Calendar / Weeks / Review (active = grey box, red); material cards = flat articles (red kicker = status, grey when not 'Stock-out in lead time'; serif title; thin rule between); detail = article head (kicker, serif headline, 'Stock zero' standfirst, the two days-of-cover numbers) + underlined Overview / Arrival / Weeks tabs. Week colours (red <7, light red 7-21, grey 21+) unchanged = USER. Replaces the Poppins / gradient-pill header bullets below for 5_Web. Review tab = `review_panel_html` (same questions / answers / bullets as the old 8_Review: proven identical 29-Nov-2026). Presentation only; the page data block is unchanged.
- **ONLY ONE WEB PAGE: 5_Web** (user 23-Nov-2026 "Keep material daily update web page only and delete all script build other web page"): `write_html_dashboard` (Material_Shortage), `write_shortage_board` (Shortage_Board), `write_wsa_html` (2_WSA_<date>.html), the shared `_WEB_CSS` / `_WEB_JS` / `_WEB_TOP` / `_WEB_SRCH`, `DASH_HTML_WEEKS`, `WSA_HTML_WEEKS` and their check_rules entries are DELETED - do not rebuild them. `wsa_html_sheets` became `wsa_open_deliveries` (deleted 3-Dec-2026 with `WSA_DLV` / `wsa_alert_match`: the Details open PO table reads PPC PR_PO). The writer deletes older Material_Shortage / Material_Dashboard / Shortage_Board / 2_WSA_<date>.html files (exact names, `.html` only - never the 2_WSA .xlsx). Every rule above that names those pages now applies to 5_Web only (list rule `in_lead_time`, week strip, panel, Details, names, colours). Colour rule check in `check_rules.py` now reads the 5_Web code.

- **NO REPORTS INSIDE 5_Web** (user 30-Nov-2026 "Delete script build tab report inside 5.web"): the 'Reports' tab, the Excel-style viewer and the packed 1_MRP / 2_WSA / 3_Inbound / 4_Status sheets are deleted (see '5_Web Reports - DELETED'). Do not rebuild.
- **NO HIDDEN SHEETS BUILT** (user 23-Nov-2026 "Delete script for all sheet that hidden in output"): 4_Status has exactly 2 sheets (BOM Material Dashboard - Weekly + RM Issues). The script that built the 3 hidden ones - 'BOM Material Dashboard - Daily' (`_bom_daily_sheet`, `DAILY_NAME`, `HEAT_ROWS`, its Definitions row), 'RM Material Dashboard' + 'RM Material Dashboard - MIS' (`_dark_rm_dashboard`, `DASH_MIS`, `_wdt_close`, `_WDT_CACHE`, the `use_v` / `cache` parts of `_wsa_dashboard_to`) - is DELETED; do not rebuild it. 1_MRP / Inbound have no hidden sheets. 2_WSA.xlsx keeps the 46 hidden sheets of the PLANNER's own file (carried over, not built by the script; your file is never changed). Not touched: sheets built in 4_Status and deleted again before saving (Materials Status, ALERT, Shortage Watch - they feed the Weekly dashboard).

- **5_Web 'Calendar' tab** (user 23-Nov-2026 "Create a web page calendars show stock zero"; built inside the ONE web page, not a new page): bottom-bar tab Calendar = one grid of the NEXT 4 WEEKS (`CAL_DAYS`=28, user 23-Nov-2026 'next 4 weeks only') from TODAY (user 23-Nov-2026 '4 weeks start from today'; `M.to` = today - base date, so late lines on the base date are not shown); a red day = at least one listed material at stock zero, NO counts (user 'I want material not counting'): the material names are listed by day under the grid, with the PPC arrivals of that day (green triangle on the day, '+qty UOM' per material; user 23-Nov-2026 'add arrivals by day') ( `zd` = days where `bom_day_cover` < 1, never-below-0 rule, same as `runs`); tap a day = only that day; tap a name = match screen; search box filters. Each material's Overview has its own 'Stock-zero calendar'. Presentation only (`calHtml`, `calDraw`).

- **5_Web 'Weeks' tab** (user 23-Nov-2026 "Build a new calendar with week view, next 16 weeks"; second calendar next to 'Calendar', same ONE web page): bottom-bar tab Weeks = 16 week cards (`WEEK_VIEW_WEEKS`=16, Monday of THIS week onward, days before today faded), each with 7 day boxes (red = a listed material at stock zero, amber triangle = PPC arrival, no counts); tap a week to open its materials (stock-zero runs listed one by one, e.g. "23 Nov – 25 Nov, 28 Nov", + arrivals with dates), week 1 open by default; tap a name = match screen; search box filters. Data: `zd` / `aw` per row cover DET_DAYS + 16 weeks. Presentation only (`wkDraw`).

- **WEB PAGE ALWAYS SHOWS THE BOM MATERIAL DASHBOARD** (user 25-Nov-2026: "all info I want to see in BOM material dashboard must be seen in web page always"; standing rule): 5_Web Overview has a card 'BOM Material Dashboard' = every info column of that material's row on the DMS 'BOM Material Dashboard - Weekly' sheet, read from the FINISHED sheet (`_dms_info_capture` after `_bom_weekly_keep` -> `DMS_INFO[(code, item name)]` -> web row `bd`), so a column added to `DMS_WEEKLY_KEEP` appears on the web page with no other change; empty = '-'. The 16 week columns = the Weeks tab (same `bom_day_cover`). Console line '5_Web: BOM Material Dashboard columns shown for N of M'. List rule unchanged (`in_lead_time`). Presentation only.

- **SUBSTITUTE COVER ON THE HEAT MAP + EVERY WEB TAB** (user 25-Nov-2026: "if material is covered by substitute, heat map at the right also reflected" and "EPE 420 covered by EPE 480 ... must mention in all other tabs so that I could know the arrival of substitutes and how the substitutes covering"): `sub_cover` also stores `cv_sub` on the main row (daily cover INCL. the substitute, same meaning as `bom_day_cover`: that morning's own stock first, then the substitute's stock left after its own plan, Use from / until respected, no later arrivals, tail at Usage/Day), `sub_zero`, `sub_x` (substitute arrivals + daily use) and `sub_give` on the substitute row. BOM Material Dashboard - Weekly week cells of the main material = `cv_sub` (italic bold where it adds days; DMS cell comment 'Incl. substitute ...: X days. Own stock only: Y days.', `HEAT_SUBNOTE` -> `_dms_info_capture`). 25-Nov: EPE 420 weeks 8/5/0/0 -> 15/18/11/6. NOT changed: ALERT class / dates, 'Days of cover (stock only)', 'First stock-zero day', 'Stock zero from -> to', risk order (each code's own). Web page: list card + Overview + Arrival strip 'With substitute', 'Substitute' card (Overview, Weeks), Arrival events (substitute arrivals, 'Covered by', 'Stock-out even with', 'Own stock-out'), Weeks / Calendar (blue = own stock zero covered by the substitute; 'covered by' / 'used for' lines), header events.
- **WEB PAGE = ALL MATERIALS, BOM DASHBOARD ORDER** (user 25-Nov-2026: "I want web dashboard show all materials like bom dashboard output"; supersedes the 23-Nov list rule for the list): 5_Web lists every row of the DMS BOM Weekly sheet in its row order (`DMS_ORDER`). `in_lead_time` (flag `il`) still drives the Summary panel, the 'Low cover' filter and the 'N need action' count.
- **PO ETA + PR ETA ON THE WEB PAGE** (user 25-Nov-2026 "I also need PO ETA and PR ETA info. What I can find in BOM dashboard, web page must be also"): `_prpo_by(codes, kind)` = ONE source for the DMS 'ETA - PO' / 'ETA - PR' text (`pr_po_text`) and the web row `pp` ([day offset, 'PO'/'PR', qty]) + `pu` (PO qty without a date). Arrival tab: block with the BOM dashboard columns Arrival at plant / ETA - PO / ETA - PR / Pending GRN, then dated 'PO ETA +qty' (purple) / 'PR ETA +qty' (grey) events, 'PO, no delivery date'; Weeks tab lines 'PO ETA ... · PR ETA ...'. Information only - in no cover / stock-zero number (same as the dashboard).
- **DAYS OF COVER PER PO / PR ETA** (user 25-Nov-2026 "web dashboard also can tell how many coverage days with each PR ETA and PO ETA"): web row `ppc` (per `pp` line: cover on its ETA day, next production day if no demand) + `wkp` (week strip) = `bom_day_cover` on a scenario S / Tp with EVERY dated open PO + PR line added on its ETA (date passed = base date; undated PO qty not in it). Because the daily cover counts no later arrivals, the number on an ETA day = PPC arrivals + all PO / PR up to that day. Shown: Arrival events 'Days of cover if it arrives N (with PPC arrivals + earlier PO / PR)', strip 'If the open PO + PR lines arrive on their ETA' (Arrival tab + Overview Coverage). Information only - in no Excel output, class or stock-zero date. 25-Nov Barcode 2x0.5: own stock-out 09-Jan; PO 07-Jan +150,000 -> 8 days, 14-Jan 8.1, 21-Jan 14.2, 28-Jan 20.3, 01-Mar 23.3.
- **OVERVIEW + ARRIVAL STRIPS = NEXT 16 WEEKS** (user 25-Nov-2026 "want overview and arrival show next 16 weeks as well"): 5_Web Overview 'Coverage' and the Arrival tab use `w16` = `WEEK_VIEW_WEEKS` (16) week boxes, scroll sideways (`.w16s`, 40 px boxes; page width unchanged); the 'With substitute' / 'If the open PO + PR lines arrive' strips there are 16 weeks too (`wk16`, `wa16`, `wks16`, `wkp16`, same `bom_day_cover`). List cards keep the shorter strip (NW = longest lead time of the listed rows). Presentation only.
- **Since 29-Nov-2026: quantity AND days** ('Sun 29-Nov: 93,480 PC = 16.7 days', `qty_days`; user: "show both quantity and inv day converted" + "Yes, and same for calendar and week tab") - the two rules below now add the quantity (+ BOM unit) in front of the days; the days are unchanged.
- **ARRIVAL AT PLANT = DAYS OF COVER, NOT QUANTITY** (user 25-Nov-2026 "web dashboard and BOM material dashboard, Arrival at plant (Final AtA), replace arrival quantity by cover days of that quantity"; since 26-Nov-2026 in EVERY output via `ata_show`): `ata_days(txt, need)` turns every PPC In_Transit quantity into qty / Usage/Day ('Sun 29-Nov: 93,480' -> 'Sun 29-Nov: 16.7 days'; 'Passed, not received' and '+N more' too); PO / PR ETA texts the same (`eta_days`). Need = the row's Usage/Day (ALERT `r['need']`, Action List `pl_need`). Web page shows 'PR ETA' on its own line after ';'; the Excel cell stays one line. No Usage/Day (no demand) = quantities kept. The 'ALERT Arrival lines' sheet keeps the quantities (formula check).
- **PO / PR ETA = DAYS OF COVER + WRAPPED TABLE A..S** (user 25-Nov-2026, picture: "table design from column A to S inspired by Material Status 'Arrival at plant', arrange the info as my picture; also PR and PO qty make it cover day"): DMS BOM Weekly 'ETA - PO' / 'ETA - PR' and the fallback 'PO ETA: ... ;' / 'PR ETA: ...' inside 'Arrival at plant' show qty / Usage/Day (`eta_days`, same rule as `ata_days`; '10-Jan 400,000' -> '10-Jan 37.8 days'; no Usage/Day = quantity kept; `_eta_cols_days`, web page 'BOM Material Dashboard' card copies the text). PR ETA follows PO ETA on the SAME line ('  ;  '; the web `brk` breaks it). Information only; ALERT / email / 1_MRP unchanged. Checker not run (presentation + information columns, no calculation).
- **BOM WEEKLY LOOK = 5_Web page** (user 27-Nov-2026: "design sheet weekly in 4_Status like web page summary style"; REPLACES the 1_MRP 'Material Status' look of 25-Nov-2026): `_dms_weekly_style`: white page, no grid, light grey row lines only, band row 1 = one coloured title per group (MATERIAL ink / STORE blue / COVER green / SHORTAGE red / WAREHOUSE purple) + blue->green gradient title over the week columns, header row 2 muted grey bold 9 pt with a group-colour underline (only wrapped row, 45 high), Segoe UI, ONE line per cell, EVERY data row 19 high. Material name bold; 'Days of cover' bold, red under `COV_RED_DAYS`; First stock-zero day / Stock zero from -> to red; PO ETA purple; substitute blue; week cells = web chips (old red / amber / green -> `C9372C` / `F6C4C4` / `E9EDE9`, same bins, white gap). Group band rows keep fill E8ECF1 (`_dms_cover_filter` finds them by it). Do not wrap data rows again. Presentation only.
- **A4 LANDSCAPE PRINT** (user 25-Nov-2026 "print A4 landscape each sheet BOM material dashboard, alert sheet and action sheet. Find best format"): `print_a4_all` (called in `_safe_save`) -> `print_a4` on 1_MRP 'ALERT' + 'Action List' and DMS 'BOM Material Dashboard - Weekly': A4 landscape, page cuts ONLY between column groups (band-row merges; Action List `PRINT_AL_GROUPS`; BOM Weekly WAREHOUSE cut before 'Pending GRN Qty'), code / name columns + band and header rows repeat on every page, zoom = largest that gives the fewest pages wide (floor `PRINT_MIN_SCALE`, 8 % width safety), pages across then down (first sheets = highest-risk materials complete), header sheet name + date, footer file + 'Page x of y', no gridlines. 25-Nov: ALERT 2 wide x 3 tall at 58 %, Action List 3 x 5 at 60 %, BOM Weekly 3 x 2 at 57 %. Print settings only.
- **DMS BOM WEEKLY: E..S WIDTH 11 + FILTER < 22 DAYS** (user 25-Nov-2026 "column width 11 from column E to S. pdf, I want to print Days of cover (stock only) less than 22 days only"): end of `_dms_weekly_style` sets columns E..S to width 11 (long texts cut at the width; full text in the cell / web page) and `_dms_cover_filter` puts the autofilter 'Days of cover (stock only)' < `PRINT_MAX_COVER` (22) on the sheet and hides the other material rows ('-' / no demand hidden too); a group band row stays when one of its materials shows; legend rows under the table stay. Excel 'Clear filter' shows all. 25-Nov: 19 materials, 2 pages (59 %). Values unchanged; the web page still lists every material.
- **BOM WEEKLY PRINT = ALL ROWS ON ONE PAGE HEIGHT, COLUMNS ACROSS PAGES** (user 25-Nov-2026 "pdf fit rows in page, I don't want to fit everything in 1 page"; replaces the 3-pages-wide cut AND the one-page try of the same day, for this sheet only): `print_rows_fit` (from `print_a4_all`) = A4 landscape, zoom = largest (max 100 %) at which every shown row fits the page height (Excel 'Fit all rows on one page'; 91 % on 25-Nov), columns cut between band groups (a group wider than a page is cut by column), Item name repeats. ALERT / Action List keep `print_a4`. Print settings only.
- **'Covered by substitute' TEXT** (column renamed from 'Covered by substitute (code, when, qty)', user 25-Nov-2026; text order = the user's own sample): `sub_cover` text = '11.0 days of cover (stock only): own 4.4 + EPE 480 6.6.' (user sample 25-Nov-2026, total first) > 'Then <sub> <code> covers dd-Mmm → dd-Mmm qty UOM; ... (total ..; its stock .. + arrivals ..).' > 'With <sub>: stock zero ...'. NO 'own stock + own arrivals cover to' sentence. Text only; no number changed (also ALERT note / email / web page `subcov`).
- **POD + In transit STATUS** (user 25-Nov-2026 "bom material dashboard and web dashboard has info about POD and STATUS column from in transit"): PPC In_Transit columns POD / STATUS of the lines counted as in transit for the material (same lines + WSA-sheet / supplier split as 'Pending GRN Qty'; `read_ppc_in_transit` keeps `pod`, `it_pod_status` / `pod_text` / `status_text`). DMS BOM Weekly columns `POD_HEAD` 'POD (port of discharge)' + `STS_HEAD` 'In transit STATUS' right after 'Pending GRN Qty' (WAREHOUSE group, in `DMS_WEEKLY_KEEP`; so also on the web page 'BOM Material Dashboard' card and the Arrival-tab block). POD = one port: its name; 2+ ports 'PORT: dates'; STATUS = 'status text: arrival dates' per distinct status (4 dates + '+N more'; ' | ' inside the PPC text -> '; '); '-' = nothing in transit. Columns E..S stay width 11 (user rule), so STATUS is cut on screen / print (full text in the cell and on the web page). Information only - in no calculation; ALERT / email / 1_MRP unchanged.

- **CALENDAR / WEEKS RED = RM ONLY** (user 25-Nov-2026 "Web, calendar and week tab, only red when rm material is at stock zero"): 5_Web Calendar + Weeks tabs colour a day red (or blue = covered by substitute) only for a material in group RM (`r.g=='RM'`, `_heat_grp`); PM / CS stock-zero days are still listed under the day / week (grey square, grey text), the day stays uncoloured but tappable. A single material's own calendar (Overview) is unchanged. 25-Nov: 29 + 30 Nov no longer red (only PM / CS at zero). Presentation only.
- **4_Status = NEW 5_Web NEWS-APP LOOK too** (user 29-Nov-2026 "4_Status too"): BOM Weekly (`_dms_weekly_style`): tab red, band row 1 = white with the group name as a red label over a black rule (thin grey line where a group starts; coloured / gradient bands gone), header underline black, Item name + 'Days of cover (stock only)' number in Georgia bold, section lines (RAW MATERIALS ...) Georgia bold on the same E8ECF1 fill (the key `_dms_cover_filter` reads), ink / grey / line = 0D0D0D / 5C5C5C / DCDCDC (also the detail / supplier rows of `_dms_two_rows`). Week chip colours unchanged (USER). Column widths unchanged (the user's own widths). RM Issues = `web_news_sheet(ws, 4, None, (1, 2))` (src/08, split out of `web_style_mrp`, = 1_MRP sheets 1-5): red Georgia title, Material in Georgia bold; light-yellow cells = the planner's input columns (Owner, Status, Date Closed) keep their yellow.
- **1_MRP SHEETS 1-5 = NEW 5_Web NEWS-APP LOOK** (user 29-Nov-2026: "Make the 1_MRP sheets match the new 5_Web look"; replaces the band / tab colours of the bullet below): `web_style_mrp` - tab red E3120B; first title row Georgia 16 bold red; group band = white, group name in red bold over a black medium rule (the 5_Web section rule + red kicker), thin grey line where a group starts (the coloured / gradient group bands are gone); header = muted grey 5C5C5C bold over a black underline; Item name / Component description in Georgia bold 9 (= 5_Web card title; column 15 % wider so a name keeps its line count); ink 0D0D0D, row lines DCDCDC. Status chips (light red / grey), red numbers and purple / blue text families unchanged. Values / formulas proven identical (regress PASS).
- **1_MRP SHEETS 1-5 LOOK = 5_Web Summary tab** (user 27-Nov-2026: "design sheet 1 to sheet 5 of 1_MRP like 5_Web summary tab style"): `web_style_mrp(path,specs)` (src/08, called in `build_new_mrp` right before `post_flush`; specs = header row, band row, title rows per sheet) uses the `_dms_weekly_style` palette: Segoe UI, white page, no grid, light grey row lines, one coloured group band (STORE blue / PRODUCTION green / WAREHOUSE purple / TRANSIT LEAD TIME red / BELOW + INVENTORY orange; dark title = blue->green gradient), muted grey 9 pt header with group-colour underline, old status fills -> web chips (light red / grey), old font colours -> web families. Row heights are kept (wrapped lines stay visible, min 19). Values, formulas, columns, merges, filters, print setup unchanged (checked: 0 value diffs on all 25 sheets). The 4_Status copy of Material Status is made earlier and is not touched. Presentation only.

## 5_Web Summary bullets (user 30-Nov-2026: 'Summary in 5_Web also as bullet points')
The Summary tab detail row (`#w21`, src/09) shows the SAME text as before, one bullet per item: 'Stock zero' + one bullet per stock-zero period (`per` split on ' · '); 'next:' + one bullet per arrival (`nxl` = `next_arrival_text` split on ' | '); 'next: none' stays one line. Supplier sub-rows: stock / in transit / stock zero as bullets + the same 'next:' bullets. Presentation only, no number changed.

## SAP GR vs MIS invoice match (user 3-Dec-2026, 'build it' after the checker)
Symptom: 333 / 356 FLAT invoices 81118801 / 81118798 (SAP 'Reference' '81118801-1/-2', MIS '81118801-1/81118801-2') and RTV Huitian (SAP 'HTWRE20261113-20', MIS 'HT-WRE-20261113-20')
were received in SAP (in stock) and still fully in transit (no exact text match). Also: an invoice with MIS PPC GRN > 0 skipped EVERY SAP GR of it (333 81118798: MIS 3,420 = SAP 28-Nov, SAP 9,180 on 02-Dec lost).
Rule (src/02): `_inv_ids` / `_inv_key` (split on / , ; & +, a short '-2' part takes the prefix of the first, then only letters + digits); `_gr_unseen` groups SAP + MIS keys sharing a number
(per material), MIS 'PPC GRN' (`_mis_grn_index`, the RAW MIS sheet - wb_ro's 'In Transit' is built from `gr_in_stock`) covers the oldest SAP postings; the rest = unseen.
`gr_in_stock` takes the unseen qty posted on / before MB52 (counted: after the count date); `sap_gr_since_count` adds the unseen share (`gr_unseen_part`); no MIS invoice match = old PO + qty rule.
Effect 3-Dec-2026 inputs: in transit 333 -21,780, 356 -21,780 (81118798: 9,180 of 10,260, not all), RTV -8,640 KG (first stock-zero 08-Mar -> 06-Mar); stocks unchanged. 1_MRP = 2_WSA column T.
Same day: supplier sub-row projection (src/12, `pv_` branch) subtracts its share of the customers WITHOUT a vendor rule (`free_` x share) = the plan of its Usage/Day
(RTV Huitian: 'no stock-zero day' -> 12-Mar; Banita has no RTV rule). PPC BOM '-DCR' WARNING moved to `bom_unplanned_warn` (src/06, after the MIS BOM is read): only when a plan
customer would take that part from YOUR BOM (no MIS BOM / MIS BOM without its code or group) - the 10 PGR codes were covered by MIS (no warning now).
Checker round 1 (3-Dec-2026): 4_Status 'ETA - PO' showed the received glass again as open PO 'No date' (+21,780 on 356 / 333): the PPC PO sheet was pulled before the 02-Dec GRs and
`read_pr_po` takes MIS in transit off the open PO. Fix: `GR_OFF_PO` (src/02, filled by `ppc_it_rows` = what `gr_in_stock` took off, per PO + code + supplier) is added to the in transit of
`read_pr_po` (`to_bom`, alias) - 356 back to 57,000; 333 484,661 -> 469,811 (KB-WSA-260923B-4 14,850, the same double since 29-Nov, PO 6000005473 still fully open on the PO sheet).
Information only. Risk: a PO sheet pulled AFTER the GR would now show that qty too low. `_inv_ids`: a cell whose parts include one shorter than 6 characters
('INV/26-27/02638') = ONE invoice number (no unrelated merge on 'INV').

## Count + SAP GR (user 1-Dec-2026)
Symptom: 1_MRP '20 AlertCalc' RTV RMRTV00000006 stock today 0 KG ('09 Daily' the same). Not a unit problem (DR x 270 / 250 KG by supplier was right): counted 24-Nov 22,880 KG,
usage 7 d x 4,376 = 30,634 KG, receipts 0 because MIS In Transit 'PPC GRN' was 0 for the 13 SAP GR (208 DR = 56,160 KG, posted 28 / 30-Nov). User chose 'Count + SAP GR'.
Rule: `read_ppc_gr` (src/10) reads PPC GR in YOUR BOM unit (`to_bom`: 'Unit of Entry', supplier = MIS In Transit supplier of the PO, else `batch_make`) into GR_SAP + GR_REF;
`estimate_counted_stock` adds `sap_gr_since_count` (Posting Date after the count date up to the base date; skipped when MIS shows the receipt: `GR_MIS_INV` = same invoice key,
or same PO + material + qty - invoices are written differently, '81118798-1/-2' vs '81118798-1/81118798-2'). `gr_in_stock` (src/02): a counted material's pending In Transit line
loses the SAP GR posted after its count date (no double). `apply_count_by_supplier`: when usage since the count > the count, the receipts are scaled to the plant stock
(supplier rows add up to the total). 4_Status 'SAP GR since count (PPC GR)' now in the BOM unit (was unit of entry, 'reference').
Effect 1-Dec-2026 inputs (1_MRP = 2_WSA): RTV 006 0 -> 48,406 KG; JB 123 52,900 -> 216,900; EPE 024 22,235 -> 240,547; glass 268 / 280 +9,750; 312 KIBING +13,200 (FLAT 450 shown, dead);
333 KIBING +13,200, FLAT +15,885 (MIS 3,420 not doubled); 356 stays 0 (usage > count + receipts). All other materials unchanged.
Checker round 1 (1-Dec-2026, 3 findings fixed): `received_since_count` = ONE receipt rule for every roll-forward (BOM `estimate_counted_stock`, 4_Status '03 Indirect
Materials', 'Other materials'): MIS PPC GRN + SAP GR; a code not in your BOM takes SAP GR only in the count unit (CST000001015 PAC vs EA = left out, 7_Summary WARNING,
`GR_UNIT_SKIP`). Effect: T11000000461 208 -> 608 NOS, CST000001013 0 (ALERT) -> 100 BOX, C11000000576 318 -> 348 PAC. Stock Check supplier rows show the REAL receipt
(RTV Huitian received 56,160, used 24,634 + Dow 6,000 = 30,634 = 19 StockData). Texts (Stock Check A2, How it works, Definitions, 5_Web Review) say 'MIS PPC GRN + SAP GR'.
Not proven (checker): RTV MIS invoices 'HT-WRE-20261113-20' vs SAP 'HTWRE20261113-19' and MIS GRN in DR vs SAP KG - a future GR of a pending line may match neither key.


## 4b_Status_L1-4 (user 2-Dec-2026)
User: "4.status is too complicated due to with and without oem. Splits in 2 outputs, one for only line 1 to 4 ignore JW stock at the OEM, and one for all including oem". 4_Status = all lines + JW (main logic, the 3 'Inv. days with / without OEM' columns of 2-Dec-2026 deleted: `OEM_DAYS_HEADS`, `oem_days_cols`, ALERT `inv_wo` / `inv_nojw`). 4b_Status_L1-4 = `make_status_l14` (src/15), called after 5_Web: `SCEN_L14[0]=True`, then prepare_mis / resolve_substitutes / build_daily_stock / attach_wsa / build_new_mrp into a temp 1_MRP, its 4_Status file is renamed + labelled (A1) and moved to `out_dir()`; run globals (ALERT_ROWS, NODEM_, RUN_NOTES, SUMMARY_LINES, SWALLOWED) are put back. Scenario switches: `plan_line_ok` + `ppc_plan_sheet` (OEM lines out; the LIST of materials uses `all_lines=True`: an OEM-only code must stay its own material, else it became an alias of a same-name material and its count was added), `jw` + 'to OEM' stock lines (no JW), `estimate_counted_stock` (usage per day since the count = main run, `STOCK_EST_MAIN`: stock today = main - JW exactly). Stale state fixed for a 2nd pass: `ADDED_MATS.clear()` before `resolve_substitutes`. Checks 2-Dec-2026: pass with SCEN off = 4_Status 0 cell differences on 3 sheets; Barcode label plan 1-21 Dec all lines 394,600 / L1-4 263,400 = raw PPC plan; stock difference = MIS JW for the 5 JW materials. Name '4b_' so `4_Status_*` globs (check_align, email) never pick it. Costs ~+20 s per run. Back glass 333 (2 WSA sheets): the per-sheet rows read the aligned 2_WSA demand (all lines) = not the scenario, so 4b has ONE pooled row for it (`build_alert_rows`, `SCEN_L14`): stock 84,000 / usage 12,003 / cover 89 d vs 4_Status 2 sheet rows.

## Open PO = PPC PR_PO (user 3-Dec-2026: "the WSA input file is no longer updated ... step 1: open POs that have not shipped yet come from PPC PR_PO")
- Source: `read_pr_po` (PPC 'PR_PO', or 'PR' + 'PO' sheets) PO lines = SAP open qty minus SAP GR minus MIS In Transit pending on that PO + material. `prpo_open_po(codes)` = the
  ONE accessor (alias / '_Alt' codes, supplier rule: `dead` = a supplier no customer of the material may use). PR lines (no PO yet) = information only ('ETA - PR').
- 'Delivery Date' = plant arrival date (the same meaning as the 'ETA - PO' column since 24-Nov-2026). ETD = delivery date - the material's transit lead time (`LT_BY_CODE`).
- MRP Daily 'Firm receipt (Open PO, PPC PR_PO)' row + 'Inv. Days (stock + in transit + Open PO)' + cover 3 (`cover_days`) + planned orders: `prpo_by_day` on the delivery
  date (passed date = day 0), set by `attach_prpo` right after `read_pr_po` in build_new_mrp; dead-supplier lines taken off once the vendor pools are known. Every material (RM and CS / PM).
- ETD alert (`build_etd_late`, after the vendor pools; sheet `write_etd_late_sheet`, 1_MRP + 3_Inbound): one row per dated open PO line of a material in the MRP; columns Supplier / PO /
  Quantity / ETD / Delivery date / Transit lead time / Expected arrival (ETD passed: base date + lead time) / Delay. Flags unchanged (`ETD_FLAGS`, `ETD_SOON`). Dead supplier: shown with a note, not in the email.
- Email section 2 = the same rows (future ETD, arrives after the stock-out); last column 'PO delivery date'. 5_Web Details 'Open PO' table = the same rows of the code.
- Check 'Open PO': 'Open PO past its delivery date' (High, delivery date < base date) and 'Open PO with no delivery date' (Low, one row per material) + one WARNING in 7_Summary.
  The old 'WSA Open PO already shipping in MIS?' check is deleted (PR_PO is already net of MIS In Transit).
- First run (3-Dec-2026 inputs): none of the 113 WSA ETD-alert rows was an open SAP PO (52 'NEW PO' / 'Approved for booking', 31 no PO number, 30 POs closed in SAP);
  ETD alert 113 -> 18 rows, ALERT classes unchanged, 2_WSA + 4_Status unchanged.
- Input check: PR_PO / PO sheets are `calc` (wrong column / number / date = ERROR); found but unreadable = `stop_run`. WSA file: no file-age warning (frozen).
- Step 2 (lead time log) and step 3 (2_WSA output, WSA delivery rows) done 3-Dec-2026 - see below.

### WSA frozen step 3b - WSA delivery rows retired (user 3-Dec-2026 'Yes do it', option 'Retire them (Recommended)')
- 3_Inbound: deleted the sheets 'Inbound', 'To chase', 'By Week', 'Changes' (every row = a frozen WSA scheduled delivery). Kept: ETD alert (PPC PR_PO),
  Summary (per material: sheet stock date, last receipt, balance, Plant Days, Plant + Port Days (PPC In Transit) + their below-zero periods; no formulas),
  Below zero ('Plant Days' + 'Plant + Port Days (PPC In Transit)'; next arrival = MIS In Transit for both), PPC In Transit, Other materials, Read me.
  Gone: 'Plant + Port Days' (frozen scheduled deliveries, 19 Below zero rows on 3-Dec), short / long lead flags (`SHORT_LEAD` 20 / `LONG_LEAD` 75, USER numbers
  of the retired Date check, + their Settings rows; your PPC Settings rows are now ignored), Inbound AQ 'PPC date 3+ days off', `--prev`.
- 1_MRP: Action List column 'In transit (total qty, WSA RM Planning)' deleted (= ALERT 'In transit' from MIS); Check section 'Supply - in transit MIS vs WSA'
  (`build_mis_intransit`, `make_intransit_xlsx`) and Check 'In transit' rows 'Same shipment, different material / quantity / arrival date', 'In WSA, not in
  PPC In_Transit', 'In PPC In_Transit, not in WSA' deleted (152 -> 52 High Check rows counted on 3-Dec; Check 'Top issues' shows the next ones). Dead code
  deleted: `wsa_pd` / `wsa_ppd` / `wsa_sheet` / `wsa_pd7` (set, never shown), `clean_status`, `port_of`, `ymd`, `_mis_bl_dates`, BarChart import, 'pp' in `below_zero_periods`.
- Kept from the frozen WSA file: `BW = dict(deliv, sheets)` - `deliv` (name, plant date, ETD) = the 'median frozen WSA' lead-time fallback (src/12); `sheets` = Check
  'Stock vs WSA balance' / 'MIS plan vs WSA sheet demand' (aligned sheets = script numbers). Test 3-Dec-2026 (regress): 4_Status, 5_Web, 6_Email SAME; 1_MRP only
  Action List (column gone, rest identical), Check, Settings (2 rows); 3_Inbound as above; check_align PASS.
