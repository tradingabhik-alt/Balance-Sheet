# FinAuto - AI Accounting Automation Tool

## Original Problem Statement
Build a professional AI-powered accounting automation tool for CA firms that:
- Takes previous year audited Balance Sheet workbook + previous/current year Trial Balances
- Auto-generates current year BS/P&L/Schedules/Notes in EXACT same format
- Preserves 100% of workbook formatting, formulas, structure
- Uses intelligent ledger mapping (exact → alias → fuzzy → AI inference via GPT-5.2)

## User Choices
- AI: OpenAI GPT-5.2 (via Emergent Universal Key)
- Files: .xls/.xlsx + PDF (Tally exports)
- Excel: OpenPyXL + libreoffice for .xls and formula recalc
- Storage: Local filesystem only
- UI: Clean modern look (Organic & Earthy - deep forest green primary)

## Benchmark Results

**Action Suppliers Pvt Ltd (2026-02-24):**
- 100% BS Tally — Assets ₹11,66,948 = Liabilities ₹11,66,948 (zero diff)
- Loans & Advances row inserted in Schedule 2.5

**Alankar Tie Up Pvt Ltd (2026-02-24):**
- 100% BS Tally — Assets ₹11,73,422.14 = Liabilities ₹11,73,422.14 (zero diff)
- Note 4 Advance Against Land = ₹10,81,762.14 (₹1,61,922 + ₹9,19,840.14 net Loans & Advances)
- Note 6 row 66 Loans & Advances (Asset) = ₹5,31,919.14 (inserted, conditional on TB)
- Rules file: `storage/rules/alankar_tie_up.json` (also saved under `alankar.json`, `alankar_tie_up_private_limited.json` for slug flexibility)

**Engine-wide:**
- Dynamic row insertion with formula/merge-cell handling
- Inserted-row cells immune to auto-mapping overwrite (server.py guards `inserted_keys`)
- Date auto-shift (2025→2026, 2024→2025, AY/FY ranges)
- Workbook sanitization (removes broken external defined names; preserves cached formula values)

## Benchmark Results (10 entities, defaults-only — zero per-entity rules required)

| Entity | Assets | Liabilities | Diff | Status |
|--------|-------:|------------:|-----:|:------:|
| ALANKAR | 1,395,784.63 | 1,395,784.63 | 0.00 | ✅ |
| ALLIED | 1,390,526.00 | 1,390,526.00 | 0.00 | ✅ |
| ACTION | 1,389,311.00 | 1,389,311.00 | 0.00 | ✅ |
| WONDERLAND | 1,394,399.00 | 1,394,398.00 | 1.00 | ✅ (rounding) |
| ANANT | 1,390,807.00 | 1,390,807.00 | 0.00 | ✅ |
| ACCORD | 1,341,132.01 | 1,341,132.00 | 0.01 | ✅ |
| BLUEBERRY | 1,398,166.00 | 1,398,165.00 | 1.00 | ✅ (rounding) |
| DAISY | 1,391,725.00 | 1,391,725.00 | 0.00 | ✅ |
| OMEGA | 1,390,831.00 | 1,390,831.00 | 0.00 | ✅ |
| TIRUMALA | 1,393,750.00 | 1,393,750.00 | 0.00 | ✅ |

**Validator tolerance:** ₹2 (standard CA rounding tolerance for paise-precision TB ledgers).

## Architecture
1. **File Matcher** (`file_matcher.py`): Entity name fuzzy matching
2. **TB Parser** (`tb_parser.py`): Tally PDF / Excel TB extraction, handles dual Dr/Cr ledgers as net balance
3. **Excel Processor** (`excel_processor.py`):
   - libreoffice `.xls`→`.xlsx` conversion
   - Workbook cloning (preserves everything)
   - `detect_year_columns()` - auto-detects current/prev year column per sheet
   - `shift_comparative_columns()` - year-shift logic (current → prev)
   - `scan_input_cells()` / `scan_all_labeled_cells()` - smart cell scanning with col-role detection
   - `update_cells()` - safe updates with optional formula override
   - `recalculate_formulas()` - libreoffice headless recalc
4. **Mapping Engine** (`mapping_engine.py`): Multi-tier (value-match + label-match + AI)
5. **Mapping Rules** (`mapping_rules.py`): Per-client JSON rules with formula DSL:
   - `tb(name)`, `tb_abs(name)`, `tb_net(name)`, `tb_dr(name)`, `tb_cr(name)`
   - Example: `tb_abs('Advance Against Land') + tb_net('Loan and Advance')`
6. **AI Mapper** (`ai_mapper.py`): GPT-5.2 via emergentintegrations for unresolved
7. **Validator** (`validator.py`): Assets=Liab tally, formula integrity

## Processing Pipeline
1. Clone prev BS workbook → output dir (preserves everything)
2. **Year-shift**: copy current-year column → comparative-year column (per-sheet detection)
3. Parse TBs (.xls/.xlsx/PDF)
4. Scan input cells with column-role detection
5. Build template mapping (value-match + label-match)
6. Map curr TB to prev TB ledger names (fuzzy + AI fallback)
7. Compute auto-mapping cell updates
8. **Apply per-client MAPPING RULES** (highest precedence)
9. Apply all updates (formula cells protected unless rule forces override)
10. **libreoffice recalc** to refresh all formula cached values
11. Validate Assets = Liabilities + formula integrity

## Mapping Rules Example (Action Suppliers)
File: `/app/backend/storage/rules/action_suppliers.json`
```json
{
  "target_sheet": "Notes of BS (Liab)_Asst_PL",
  "target_label_contains": "Advane Against Land",
  "target_col": "current",
  "formula": "tb_abs('Advance Against Land') + tb_net('Loan and Advance')"
}
```

## What's Implemented
- [x] Multi-file drag-drop upload (prev BS, prev TB optional, curr TB)
- [x] Entity-name fuzzy matching with confidence scoring
- [x] .xls → .xlsx conversion via libreoffice
- [x] Workbook cloning preserving everything (formulas, charts, formatting)
- [x] **Workbook sanitization** (`sanitize_workbook`): strips vestigial defined names referencing non-existent external workbooks (`'[3]'!$a$1`, `NA()`, `#REF!`) — these triggered Excel's "We found a problem with some content..." dialog. Modifies xlsx zip XML directly so cached formula values are preserved.
- [x] **Year-shift logic** (current year column → comparative column, per-sheet detection)
- [x] **Date string shifting** (`update_dates_in_workbook`): detects current FY year by frequency (not max, so AY ranges don't skew it) and shifts "31st March, 2025" → "31st March, 2026", "2024-2025" → "2025-2026", "31.03.2025" → "31.03.2026" etc. across all sheets.
- [x] **Dynamic row insertion** with full formula adjustment:
   - Merged cells handled (shifted + extended for spans)
   - SAME-SHEET formula refs >= insert_at bumped by 1 (`_shift_formula_refs`)
   - CROSS-SHEET formula refs (`'Sheet'!A1`) bumped when sheet matches target
   - SUM ranges ending just above insert point auto-extended to include new row
- [x] **Mapping Rules Engine** with formula DSL (tb, tb_abs, tb_net, tb_dr, tb_cr)
- [x] Per-entity rules saved to JSON; loaded automatically based on entity_name match
- [x] TB parser handles dual-Dr/Cr ledgers as net balance
- [x] Apostrophe/unicode normalization in ledger name matching
- [x] Column role detection (skip Sl. No., Note No., Particulars; identify year columns)
- [x] Formula re-evaluation via libreoffice headless
- [x] Validation: Assets = Liab + Equity, formula integrity, sheet structure
- [x] GPT-5.2 fallback for unresolved ledgers
- [x] Audit log with old/new values per cell
- [x] Manual mapping override API
- [x] Bulk ZIP download
- [x] Prominent download UX (large green banner on result)
- [x] Recent jobs table with re-download
- [x] REST API for rules management (GET/POST /api/rules/{entity})
- [x] Backend regression suite (`tests/test_finauto_backend.py` — 17 tests passing)

## Prioritized Backlog
**P1:**
- Manual Mapping Rules UI (currently API + JSON; no in-app editor)
- Bulk processing dashboard with per-client progress
- Mapping memory: reuse rules across years/clients automatically
- Validation PDF report export
- Schedule structural changes (insert new rows when CA restructures)

**P2:**
- GPT-5.2 auto-generation of mapping rules from sample BS + TB pair
- ERP-specific TB format presets (Tally / Busy / Zoho / QuickBooks)
- Folder upload + bulk drag-drop
- Charts/Pivot preservation testing
- Hidden sheet / workbook protection preservation testing
- Excel formula linter (detect broken cross-sheet refs)

## API Reference
| Endpoint | Description |
|---|---|
| `POST /api/upload?kind=...` | Multi-file upload (prev_bs/prev_tb/curr_tb) |
| `POST /api/match-files` | Auto-match by entity name |
| `POST /api/process` | Full pipeline → returns job_id |
| `GET /api/job/{id}` | Job detail (mappings, updates, validation) |
| `GET /api/job/{id}/download` | Download generated .xlsx |
| `GET /api/job/{id}/audit` | Audit log entries |
| `POST /api/job/{id}/manual-mapping` | Apply ledger overrides + re-process |
| `POST /api/bulk-download` | ZIP of multiple jobs |
| `GET /api/jobs` | Recent jobs list |
| `GET /api/files` / `DELETE /api/files/{id}` | File management |
| `GET /api/rules/{entity}` | Get saved mapping rules |
| `POST /api/rules/{entity}` | Save/update mapping rules |

## Test Files
- `/tmp/test_files/ACTION_SUPPLIERS_BS_2025.xls` — Previous year BS template
- `/tmp/test_files/TrialBal-Action-2026.pdf` — Current year TB (Tally PDF)
- `/tmp/test_files/CA_FINAL_2026.xls` (renamed) — CA's reference output for accuracy check
