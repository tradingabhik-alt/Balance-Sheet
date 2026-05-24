# FinAuto - AI Accounting Automation Tool

## Original Problem Statement
Build a professional AI-powered accounting automation tool for CA firms and audit offices that:
- Takes previous year audited Balance Sheet workbook(s), previous & current year Trial Balances as input
- Automatically generates current year BS/P&L/Schedules/Notes in EXACTLY the same format/structure
- Preserves 100% of original workbook formatting, formulas, layout, charts, sheet structure
- Uses intelligent ledger mapping (exact → alias → fuzzy → AI inference via GPT-5.2)
- Supports multi-file upload, batch processing, validation, audit trail, ZIP download

## User Choices
- **AI**: OpenAI GPT-5.2 (via Emergent Universal Key)
- **Files**: Both .xls/.xlsx + PDF (Tally exports)
- **Excel Library**: OpenPyXL (with libreoffice .xls→.xlsx conversion)
- **Storage**: Local filesystem only
- **UI**: Clean modern look (Organic & Earthy theme - deep forest green primary)

## Tech Stack
- **Frontend**: React 19 + Tailwind + Shadcn UI + Phosphor Icons + react-dropzone + Cabinet Grotesk / IBM Plex Sans
- **Backend**: FastAPI + Motor (MongoDB) + emergentintegrations (GPT-5.2)
- **Excel**: openpyxl, xlrd (1.2 for .xls reading), libreoffice headless
- **PDF**: pdfplumber (word-position based Tally text parsing)
- **Matching**: rapidfuzz

## Personas
- **Audit Partner / CA**: Uploads previous year workbook + TB, wants current year output identical in format
- **Audit Junior / Article**: Reviews mapping confidence, manually corrects unmapped ledgers
- **Office Admin**: Bulk processes 50+ clients during audit season

## Core Requirements (static)
1. Workbook cloning preserves: formulas, formatting, sheet order, charts, named ranges, print settings
2. Multi-tier mapping: exact → alias → historical → rapidfuzz fuzzy → GPT-5.2 AI fallback
3. AI NEVER fabricates values — only classifies/maps/infers groups
4. Validation: Assets=Liabilities tally, formula integrity, schedule totals
5. Confidence-tiered review (High auto, Medium review, Low manual)
6. Audit log with old/new values per cell, source ledgers, confidence

## What's Implemented (2026-02-24)
- [x] Multi-file drag-drop upload (prev BS, prev TB optional, curr TB)
- [x] Entity-name fuzzy matching with confidence scoring
- [x] .xls → .xlsx conversion via libreoffice
- [x] Workbook cloning (file copy) preserving everything
- [x] Smart cell scanner that filters Note refs, Sl. No., year-like values
- [x] Trial Balance parsing: .xlsx, .xls, Tally-format PDF (word-position based)
- [x] Multi-tier mapping engine: value-match (when prev TB) + label-match (when only curr TB)
- [x] GPT-5.2 inference for unresolved ledgers (emergentintegrations)
- [x] Validation engine: Assets=Liabilities, formula integrity, sheet structure
- [x] MongoDB persistence: files, jobs, audit_log collections
- [x] Pre-modification snapshot for rollback safety
- [x] Manual mapping override + re-apply
- [x] Bulk ZIP download
- [x] Job dashboard with stats, mappings, cell-update preview, confidence pills
- [x] Recent jobs table with quick re-download

## Tested & Working (per testing_agent_v3 iteration 1: 17/18 pass)
- File upload (all 3 kinds, accepts .xls/.xlsx/.pdf)
- Auto file matching by entity name
- End-to-end processing pipeline
- Workbook download (136 formulas preserved)
- Audit log fetch
- Bulk ZIP download
- Manual mapping endpoint

## Prioritized Backlog
**P0 (Next):**
- Improve validator regex to robustly detect Assets=Liab totals across formats
- Strengthen PDF TB parser to filter out MCA company-info noise (DONE)
- Manual mapping UI (currently only API)

**P1:**
- Bulk processing dashboard with progress tracker per client
- Mapping memory cache (reuse across batches)
- Validation PDF report export
- Auto-detect schedule sheets (charts of accounts mapping)

**P2:**
- Folder upload support
- Charts/Pivot preservation testing
- Hidden sheet/workbook protection preservation testing
- ERP-specific TB format presets (Tally / Busy / Zoho / QuickBooks)
- Confidence-tier auto-routing (manual queue for low-confidence)
- Excel formula linter (detect broken cross-sheet refs after value updates)

## Files Layout
```
/app/backend/
├── server.py              # FastAPI app + all /api endpoints
├── file_matcher.py        # Entity name extraction + fuzzy file matching
├── tb_parser.py           # TB readers (.xlsx/.xls/PDF Tally)
├── excel_processor.py     # libreoffice convert + clone + scan_input_cells + update_cells
├── mapping_engine.py      # build_template_mapping + map_curr_to_prev + compute_cell_updates
├── ai_mapper.py           # GPT-5.2 via emergentintegrations
├── validator.py           # Assets=Liab tally + formula integrity
└── storage/
    ├── uploads/           # Uploaded files (file_id.<ext>)
    ├── outputs/           # Generated workbooks
    └── snapshots/         # Pre-modification snapshots for rollback

/app/frontend/src/
├── App.js                 # Main dashboard
├── FileUploader.jsx       # Drag-drop component
├── MatchPreview.jsx       # File matching preview table
├── JobResult.jsx          # Job stats + mappings + updates
└── components/ui/         # Shadcn components
```

## API Reference
| Endpoint | Description |
|---|---|
| `POST /api/upload?kind={prev_bs\|prev_tb\|curr_tb}` | Multi-file upload |
| `POST /api/match-files` | Auto-match by entity name |
| `POST /api/process` | Full pipeline → returns job_id |
| `GET /api/job/{id}` | Job detail (mappings, updates, validation) |
| `GET /api/job/{id}/download` | Download generated .xlsx |
| `GET /api/job/{id}/audit` | Audit log entries |
| `POST /api/job/{id}/manual-mapping` | Apply overrides + re-process |
| `POST /api/bulk-download` | ZIP of multiple jobs |
| `GET /api/jobs` | Recent jobs list |
| `GET /api/files` | Uploaded files list |
| `DELETE /api/files/{id}` | Remove uploaded file |
