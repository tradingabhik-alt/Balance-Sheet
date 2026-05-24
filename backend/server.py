"""
FastAPI server for AI Accounting Automation Tool.
"""
import os
import uuid
import zipfile
import io
import shutil
import logging
from pathlib import Path
from datetime import datetime, timezone
from typing import List, Dict, Optional

from fastapi import FastAPI, APIRouter, UploadFile, File, HTTPException, BackgroundTasks
from fastapi.responses import FileResponse, StreamingResponse
from starlette.middleware.cors import CORSMiddleware
from motor.motor_asyncio import AsyncIOMotorClient
from pydantic import BaseModel, Field, ConfigDict
from dotenv import load_dotenv

# Local modules
from file_matcher import auto_match_files, extract_entity_name, resolve_entity_name
from tb_parser import parse_trial_balance, aggregate_by_ledger
from excel_processor import (convert_xls_to_xlsx, clone_workbook, scan_input_cells,
                              scan_all_labeled_cells, update_cells, recalculate_formulas,
                              shift_comparative_columns, detect_year_columns,
                              update_dates_in_workbook, sanitize_workbook)
from mapping_engine import build_template_mapping, map_curr_to_prev_ledgers, compute_cell_updates
from ai_mapper import ai_resolve_mappings
from validator import validate_workbook
from mapping_rules import apply_rules, apply_row_insertions, load_rules, load_insert_rules, save_rules


ROOT_DIR = Path(__file__).parent
load_dotenv(ROOT_DIR / ".env")

STORAGE_DIR = Path(os.environ.get("STORAGE_DIR", "/app/backend/storage"))
UPLOADS_DIR = STORAGE_DIR / "uploads"
OUTPUTS_DIR = STORAGE_DIR / "outputs"
SNAPSHOTS_DIR = STORAGE_DIR / "snapshots"
for d in (UPLOADS_DIR, OUTPUTS_DIR, SNAPSHOTS_DIR):
    d.mkdir(parents=True, exist_ok=True)

# MongoDB
mongo_url = os.environ["MONGO_URL"]
db_client = AsyncIOMotorClient(mongo_url)
db = db_client[os.environ["DB_NAME"]]

app = FastAPI(title="FinAuto - AI Accounting Automation")
api = APIRouter(prefix="/api")

logging.basicConfig(level=logging.INFO,
                    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s")
logger = logging.getLogger("finauto")


# ----------------- Models -----------------

class FileMeta(BaseModel):
    model_config = ConfigDict(extra="ignore")
    file_id: str
    filename: str
    kind: str  # 'prev_bs' | 'prev_tb' | 'curr_tb'
    size: int


class MatchRequest(BaseModel):
    prev_bs_ids: List[str]
    prev_tb_ids: List[str]
    curr_tb_ids: List[str]


class ProcessRequest(BaseModel):
    prev_bs_id: str
    prev_tb_id: Optional[str] = None
    curr_tb_id: str
    entity_name: Optional[str] = None
    use_ai: bool = True


class BulkProcessRequest(BaseModel):
    """
    Process multiple BS+TB pairs in one go.
    Either pass explicit pairs, OR pass file ID lists and we auto-match by entity name.
    """
    pairs: Optional[List[Dict[str, Optional[str]]]] = None  # [{"prev_bs_id": "...", "curr_tb_id": "...", "entity_name": "...", "prev_tb_id": "..."}]
    prev_bs_ids: Optional[List[str]] = None
    prev_tb_ids: Optional[List[str]] = None
    curr_tb_ids: Optional[List[str]] = None
    use_ai: bool = False


# ----------------- Helpers -----------------

def _save_file(upload: UploadFile, file_id: str) -> Path:
    ext = Path(upload.filename).suffix.lower()
    dst = UPLOADS_DIR / f"{file_id}{ext}"
    with open(dst, "wb") as f:
        shutil.copyfileobj(upload.file, f)
    return dst


def _get_file_path(file_id: str) -> Path:
    """Strict-match by stem (file_id without extension). Raises HTTPException(404)."""
    for p in UPLOADS_DIR.iterdir():
        if p.stem == file_id:
            return p
    raise HTTPException(404, f"File not found: {file_id}")


# ----------------- Endpoints -----------------

@api.get("/")
async def root():
    return {"app": "FinAuto", "version": "1.0", "status": "ok"}


@api.post("/upload")
async def upload_files(
    kind: str,
    files: List[UploadFile] = File(...),
):
    """
    Upload one or more files of given kind.
    kind: prev_bs | prev_tb | curr_tb
    """
    if kind not in ("prev_bs", "prev_tb", "curr_tb"):
        raise HTTPException(400, f"Invalid kind: {kind}")

    uploaded = []
    for f in files:
        file_id = uuid.uuid4().hex[:12]
        path = _save_file(f, file_id)
        size = path.stat().st_size
        # Resolve entity name at upload time so filename-hash files still match correctly.
        try:
            entity_name = resolve_entity_name(f.filename, str(path))
        except Exception:
            entity_name = None
        meta = {
            "file_id": file_id,
            "filename": f.filename,
            "kind": kind,
            "size": size,
            "uploaded_at": datetime.now(timezone.utc).isoformat(),
            "path": str(path),
            "entity_name": entity_name,
        }
        await db.files.insert_one(meta)
        uploaded.append({
            "file_id": file_id,
            "filename": f.filename,
            "kind": kind,
            "size": size,
            "entity_name": entity_name,
        })

    return {"uploaded": uploaded}


@api.post("/match-files")
async def match_files(req: MatchRequest):
    """Auto-match BS workbooks with prev/curr TBs by entity name."""
    bs_files = [
        {"file_id": d["file_id"], "filename": d["filename"], "path": d.get("path"), "entity_name": d.get("entity_name")}
        async for d in db.files.find({"file_id": {"$in": req.prev_bs_ids}}, {"_id": 0})
    ]
    prev_tb_files = [
        {"file_id": d["file_id"], "filename": d["filename"], "path": d.get("path"), "entity_name": d.get("entity_name")}
        async for d in db.files.find({"file_id": {"$in": req.prev_tb_ids}}, {"_id": 0})
    ]
    curr_tb_files = [
        {"file_id": d["file_id"], "filename": d["filename"], "path": d.get("path"), "entity_name": d.get("entity_name")}
        async for d in db.files.find({"file_id": {"$in": req.curr_tb_ids}}, {"_id": 0})
    ]

    matches = auto_match_files(bs_files, prev_tb_files, curr_tb_files)
    return {"matches": matches}


@api.post("/process")
async def process_workbook(req: ProcessRequest):
    """
    Full processing pipeline for ONE client:
    1. Clone prev BS workbook
    2. Parse prev TB + curr TB
    3. Build template mapping (cell → prev ledger)
    4. Map curr TB ledgers to prev TB ledgers (with AI fallback)
    5. Compute cell updates
    6. Apply updates to cloned workbook
    7. Validate
    """
    job_id = uuid.uuid4().hex[:12]
    started = datetime.now(timezone.utc)

    try:
        prev_bs_path = str(_get_file_path(req.prev_bs_id))
        prev_tb_path = str(_get_file_path(req.prev_tb_id)) if req.prev_tb_id else None
        curr_tb_path = str(_get_file_path(req.curr_tb_id))

        logger.info(f"[{job_id}] Processing: prev_bs={prev_bs_path}")

        # 1. Convert .xls to .xlsx if needed (libreoffice)
        prev_bs_xlsx = prev_bs_path
        if prev_bs_path.lower().endswith(".xls"):
            prev_bs_xlsx = convert_xls_to_xlsx(prev_bs_path, str(SNAPSHOTS_DIR))

        # 2. Clone workbook
        entity_label = (req.entity_name or "client").replace(" ", "_")[:30]
        output_filename = f"{entity_label}_FinAuto_{job_id}.xlsx"
        output_path = OUTPUTS_DIR / output_filename
        clone_workbook(prev_bs_xlsx, str(output_path))

        # Snapshot for potential rollback
        snapshot_path = SNAPSHOTS_DIR / f"{job_id}_snapshot.xlsx"
        shutil.copy2(output_path, snapshot_path)

        # 2a. Strip broken defined names (vestigial external-workbook refs that
        # cause Excel to display "We found a problem with some content..." on open)
        sanitize_stats = sanitize_workbook(str(output_path))
        logger.info(f"[{job_id}] Sanitized: removed {sanitize_stats['removed_defined_names']} broken defined names")

        # 2b. Detect year columns per sheet, then YEAR-SHIFT
        sheet_year_cols = detect_year_columns(str(output_path))
        shifted = shift_comparative_columns(str(output_path), per_sheet=sheet_year_cols)
        logger.info(f"[{job_id}] Year-shifted {shifted} cells. Year cols: {sheet_year_cols}")

        # 2b-ii. Shift date strings forward by 1 year (31st March 2025 → 31st March 2026, etc.)
        date_shift = update_dates_in_workbook(str(output_path))
        logger.info(f"[{job_id}] Date-shifted {date_shift['shifted_cells']} cells (current_year={date_shift['current_year']})")

        # 2c. Parse current TB early for row-insertion decisions
        prev_tb_early = parse_trial_balance(prev_tb_path) if prev_tb_path else []
        curr_tb_early = parse_trial_balance(curr_tb_path)

        # 2d. Apply ROW-INSERTION rules (structural changes from CA template)
        # Defaults apply to ALL entities; entity-specific overrides (if any) merge on top.
        insert_rules = load_insert_rules(req.entity_name)
        inserted_rows = []
        if insert_rules:
            inserted_rows = apply_row_insertions(insert_rules, str(output_path), curr_tb_early, sheet_year_cols)
            logger.info(f"[{job_id}] Inserted {len(inserted_rows)} new rows: {[r['label'] for r in inserted_rows]}")

        # 3. Parse TBs (already done early for row-insertion)
        prev_tb = prev_tb_early
        curr_tb = curr_tb_early
        logger.info(f"[{job_id}] Parsed prev_tb={len(prev_tb)} curr_tb={len(curr_tb)}")

        # 4. Scan input cells in BS (CURRENT YEAR column only, to avoid overwriting shifted comparatives)
        input_cells = scan_input_cells(str(output_path), sheet_year_cols=sheet_year_cols)
        logger.info(f"[{job_id}] Found {len(input_cells)} numeric input cells (current year col only)")

        # 5. Build template mapping (BS cell → prev TB ledger, with curr TB label fallback)
        template_mapping = build_template_mapping(input_cells, prev_tb, curr_tb)
        mapped_cells = sum(1 for t in template_mapping if t["mapped_ledgers"])

        # 6. Map curr TB to prev TB ledgers
        ledger_mapping = map_curr_to_prev_ledgers(prev_tb, curr_tb)

        # 7. AI resolution for unmapped (optional)
        ai_used = False
        if req.use_ai:
            unmapped = [m for m in ledger_mapping if m["needs_ai"] and m["prev_ledger"]]
            if unmapped:
                used_curr = {m["curr_ledger"] for m in ledger_mapping if m["curr_ledger"]}
                available_curr = [c["ledger"] for c in curr_tb if c["ledger"] not in used_curr]
                if available_curr:
                    ai_results = await ai_resolve_mappings(
                        [{"prev_ledger": m["prev_ledger"], "prev_balance": m["prev_balance"]}
                         for m in unmapped[:50]],
                        available_curr[:200],
                    )
                    ai_used = bool(ai_results)
                    # Apply AI suggestions to ledger_mapping
                    curr_by_name = {c["ledger"]: c for c in curr_tb}
                    for ai in ai_results:
                        prev_n = ai.get("prev_ledger")
                        curr_n = ai.get("curr_ledger")
                        if not curr_n or curr_n not in curr_by_name:
                            continue
                        for m in ledger_mapping:
                            if m["prev_ledger"] == prev_n:
                                m["curr_ledger"] = curr_n
                                m["curr_balance"] = curr_by_name[curr_n]["balance"]
                                m["similarity"] = float(ai.get("similarity", 60))
                                m["confidence"] = "medium"
                                m["match_type"] = "ai"
                                m["ai_reasoning"] = ai.get("reasoning", "")
                                break

        # 8. Compute cell updates
        updates = compute_cell_updates(template_mapping, ledger_mapping, curr_tb)
        updates_to_apply = [u for u in updates if not u.get("carry_forward")]

        # 8a. Inserted-row cells must never be overwritten by auto-mapping or rules —
        # they hold the value we computed during structural row insertion.
        inserted_keys = {(r["sheet"], r["coord"]) for r in inserted_rows}
        if inserted_keys:
            updates_to_apply = [u for u in updates_to_apply if (u["sheet"], u["coord"]) not in inserted_keys]

        # 8b. Apply per-entity MAPPING RULES (defaults + optional entity override)
        rules = load_rules(req.entity_name)
        rule_updates = []
        if rules:
            # Scan ALL labeled cells (including formulas) so rules can target formula cells
            all_cells = scan_all_labeled_cells(str(output_path))
            rule_updates = apply_rules(rules, all_cells, curr_tb, sheet_year_cols=sheet_year_cols)
            # Drop any rule update that targets an inserted-row cell (insert wins)
            rule_updates = [u for u in rule_updates if (u["sheet"], u["coord"]) not in inserted_keys]
            # Rules take precedence: remove auto-updates for the same cells
            rule_keys = {(u["sheet"], u["coord"]) for u in rule_updates}
            updates_to_apply = [u for u in updates_to_apply if (u["sheet"], u["coord"]) not in rule_keys]
            updates_to_apply.extend([u for u in rule_updates if not u.get("carry_forward")])
            logger.info(f"[{job_id}] Applied {len(rule_updates)} rule-based updates")

        # 9. Apply updates
        update_cells(str(output_path), updates_to_apply)

        # 9b. Force formula re-evaluation so cached values are populated for validation/preview
        recalculate_formulas(str(output_path))

        # 10. Validate
        validation = validate_workbook(str(output_path))

        # 11. Store job
        job_doc = {
            "job_id": job_id,
            "entity_name": req.entity_name,
            "prev_bs_id": req.prev_bs_id,
            "prev_tb_id": req.prev_tb_id,
            "curr_tb_id": req.curr_tb_id,
            "output_filename": output_filename,
            "output_path": str(output_path),
            "snapshot_path": str(snapshot_path),
            "started_at": started.isoformat(),
            "completed_at": datetime.now(timezone.utc).isoformat(),
            "stats": {
                "input_cells": len(input_cells),
                "mapped_cells": mapped_cells,
                "unmapped_cells": len(input_cells) - mapped_cells,
                "prev_ledgers": len(prev_tb),
                "curr_ledgers": len(curr_tb),
                "ai_used": ai_used,
            },
            "validation": validation,
            "status": "ok" if validation["ok"] else "warning",
        }

        # Truncate heavy fields before storing
        await db.jobs.insert_one({**job_doc,
                                  "ledger_mapping": ledger_mapping,
                                  "updates": updates,
                                  "template_mapping": template_mapping})

        # Audit log entries
        audit_entries = []
        for u in updates_to_apply:
            audit_entries.append({
                "job_id": job_id,
                "sheet": u["sheet"],
                "coord": u["coord"],
                "label": u["label"],
                "old_value": u["old_value"],
                "new_value": u["new_value"],
                "confidence": u["confidence"],
                "source_ledgers": u["source_ledgers"],
                "timestamp": datetime.now(timezone.utc).isoformat(),
            })
        if audit_entries:
            await db.audit_log.insert_many(audit_entries)

        return {
            "job_id": job_id,
            "status": job_doc["status"],
            "stats": job_doc["stats"],
            "validation": validation,
            "output_filename": output_filename,
            "preview_count": min(len(ledger_mapping), 100),
        }

    except HTTPException:
        raise
    except Exception as e:
        logger.exception(f"[{job_id}] Processing failed")
        await db.jobs.insert_one({
            "job_id": job_id,
            "status": "failed",
            "error": str(e),
            "started_at": started.isoformat(),
        })
        raise HTTPException(500, f"Processing failed: {e}")


@api.get("/jobs")
async def list_jobs():
    docs = await db.jobs.find({},
                              {"_id": 0, "ledger_mapping": 0,
                               "updates": 0, "template_mapping": 0}).sort("started_at", -1).limit(50).to_list(50)
    return {"jobs": docs}


@api.post("/process-bulk")
async def process_bulk(req: BulkProcessRequest):
    """
    Process MANY BS+TB pairs in one shot.

    Two ways to call:
      1. Explicit pairs list: [{"prev_bs_id", "curr_tb_id", "entity_name", "prev_tb_id"?}, ...]
      2. File ID lists → auto-match BS↔TB by entity-name fuzzy matching (uses /match-files logic)

    Runs sequentially (LibreOffice subprocess is heavy, parallel = OOM).
    Returns per-pair status so the UI can show progress + tally / download per row.
    """
    # Resolve pairs
    pairs: List[Dict] = []
    if req.pairs:
        pairs = [dict(p) for p in req.pairs]
    elif req.prev_bs_ids and req.curr_tb_ids:
        # Auto-match by entity name
        bs_files = [d async for d in db.files.find({"file_id": {"$in": req.prev_bs_ids}}, {"_id": 0})]
        prev_tb_files = [d async for d in db.files.find({"file_id": {"$in": req.prev_tb_ids or []}}, {"_id": 0})]
        curr_tb_files = [d async for d in db.files.find({"file_id": {"$in": req.curr_tb_ids}}, {"_id": 0})]
        matches = auto_match_files(bs_files, prev_tb_files, curr_tb_files)
        for m in matches:
            bs = m.get("prev_bs") or {}
            curr_tb = m.get("curr_tb") or {}
            prev_tb = m.get("prev_tb") or {}
            if bs.get("file_id") and curr_tb.get("file_id"):
                pairs.append({
                    "prev_bs_id": bs["file_id"],
                    "curr_tb_id": curr_tb["file_id"],
                    "prev_tb_id": prev_tb.get("file_id"),
                    "entity_name": m.get("entity_name"),
                })
    else:
        raise HTTPException(400, "Provide either 'pairs' or ('prev_bs_ids' + 'curr_tb_ids')")

    if not pairs:
        return {"results": [], "count": 0, "summary": {"tallied": 0, "failed": 0, "total": 0}}

    results = []
    tallied = failed = 0
    for idx, pair in enumerate(pairs):
        entity = pair.get("entity_name") or f"client_{idx + 1}"
        try:
            single = ProcessRequest(
                prev_bs_id=pair["prev_bs_id"],
                curr_tb_id=pair["curr_tb_id"],
                prev_tb_id=pair.get("prev_tb_id"),
                entity_name=entity,
                use_ai=req.use_ai,
            )
            result = await process_workbook(single)
            tally_ok = bool(result.get("validation", {}).get("ok"))
            if tally_ok:
                tallied += 1
            else:
                failed += 1
            results.append({
                "index": idx,
                "entity_name": entity,
                "job_id": result.get("job_id"),
                "status": result.get("status"),
                "tally_ok": tally_ok,
                "validation": result.get("validation"),
                "output_filename": result.get("output_filename"),
            })
        except Exception as e:
            failed += 1
            logger.exception(f"Bulk pair {idx} ({entity}) failed")
            results.append({
                "index": idx,
                "entity_name": entity,
                "status": "failed",
                "tally_ok": False,
                "error": str(e),
            })

    return {
        "results": results,
        "count": len(results),
        "summary": {"tallied": tallied, "failed": failed, "total": len(results)},
    }


@api.get("/job/{job_id}")
async def get_job(job_id: str):
    doc = await db.jobs.find_one({"job_id": job_id}, {"_id": 0})
    if not doc:
        raise HTTPException(404, "Job not found")
    return doc


@api.get("/job/{job_id}/audit")
async def get_audit_log(job_id: str):
    docs = await db.audit_log.find({"job_id": job_id}, {"_id": 0}).to_list(5000)
    return {"entries": docs}


@api.get("/job/{job_id}/download")
async def download_output(job_id: str):
    doc = await db.jobs.find_one({"job_id": job_id})
    if not doc or "output_path" not in doc:
        raise HTTPException(404, "Output not found")
    path = doc["output_path"]
    if not os.path.exists(path):
        raise HTTPException(404, "Output file missing")
    return FileResponse(
        path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=doc["output_filename"],
    )


@api.post("/job/{job_id}/manual-mapping")
async def update_manual_mapping(job_id: str, payload: Dict):
    """
    Update mappings manually and re-apply.
    payload: { "ledger_overrides": [{"prev_ledger": "...", "curr_ledger": "...", "curr_balance": 123}, ...] }
    """
    doc = await db.jobs.find_one({"job_id": job_id})
    if not doc:
        raise HTTPException(404, "Job not found")

    overrides = payload.get("ledger_overrides", [])
    ledger_mapping = doc.get("ledger_mapping", [])

    for ov in overrides:
        for m in ledger_mapping:
            if m.get("prev_ledger") == ov.get("prev_ledger"):
                m["curr_ledger"] = ov.get("curr_ledger")
                m["curr_balance"] = ov.get("curr_balance", 0)
                m["confidence"] = "manual"
                m["match_type"] = "manual"
                break

    # Restore from snapshot and re-apply
    snapshot = doc.get("snapshot_path")
    output_path = doc.get("output_path")
    if snapshot and os.path.exists(snapshot):
        shutil.copy2(snapshot, output_path)

    template_mapping = doc.get("template_mapping", [])
    updates = compute_cell_updates(template_mapping, ledger_mapping)
    updates_to_apply = [u for u in updates if not u.get("carry_forward")]
    update_cells(output_path, updates_to_apply)
    recalculate_formulas(output_path)

    validation = validate_workbook(output_path)

    await db.jobs.update_one(
        {"job_id": job_id},
        {"$set": {
            "ledger_mapping": ledger_mapping,
            "updates": updates,
            "validation": validation,
            "status": "ok" if validation["ok"] else "warning",
            "updated_at": datetime.now(timezone.utc).isoformat(),
        }},
    )
    return {"job_id": job_id, "validation": validation}


@api.post("/bulk-download")
async def bulk_download(payload: Dict):
    """Download multiple job outputs as a ZIP."""
    job_ids = payload.get("job_ids", [])
    if not job_ids:
        raise HTTPException(400, "No job ids")

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        async for doc in db.jobs.find({"job_id": {"$in": job_ids}}):
            path = doc.get("output_path")
            if path and os.path.exists(path):
                zf.write(path, doc.get("output_filename", os.path.basename(path)))
    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/zip",
        headers={"Content-Disposition": f"attachment; filename=finauto_bulk_{uuid.uuid4().hex[:6]}.zip"},
    )


@api.get("/rules/{entity_name}")
async def get_rules(entity_name: str):
    """Get saved mapping rules for an entity."""
    rules = load_rules(entity_name)
    return {"entity_name": entity_name, "rules": rules}


@api.post("/rules/{entity_name}")
async def update_rules(entity_name: str, payload: Dict):
    """Save mapping rules for an entity."""
    rules = payload.get("rules", [])
    path = save_rules(entity_name, rules)
    return {"entity_name": entity_name, "rules": rules, "path": path}


@api.delete("/files/{file_id}")
async def delete_file(file_id: str):
    doc = await db.files.find_one({"file_id": file_id})
    if not doc:
        raise HTTPException(404, "Not found")
    p = doc.get("path")
    if p and os.path.exists(p):
        os.remove(p)
    await db.files.delete_one({"file_id": file_id})
    return {"deleted": file_id}


@api.get("/files")
async def list_files():
    docs = await db.files.find({}, {"_id": 0, "path": 0}).sort("uploaded_at", -1).to_list(200)
    return {"files": docs}


# Register router
app.include_router(api)

app.add_middleware(
    CORSMiddleware,
    allow_credentials=True,
    allow_origins=os.environ.get("CORS_ORIGINS", "*").split(","),
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.on_event("shutdown")
async def shutdown_db_client():
    db_client.close()
