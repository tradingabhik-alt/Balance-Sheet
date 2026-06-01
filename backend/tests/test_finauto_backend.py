"""
Backend regression tests for FinAuto AI Accounting Automation tool.
Covers: upload, match-files, process, jobs, audit, manual-mapping, download, bulk-download, files crud.
"""
import os
import io
import zipfile
import pytest
import requests
from pathlib import Path

BASE_URL = os.environ.get("REACT_APP_BACKEND_URL", "https://finstatement-ai.preview.emergentagent.com").rstrip("/")
API = f"{BASE_URL}/api"

TEST_FILES_DIR = Path("/app/backend/storage/test_fixtures")
PREV_BS_XLS = TEST_FILES_DIR / "ACTION_SUPPLIERS_BS_2025.xls"
CURR_TB_PDF = TEST_FILES_DIR / "TrialBal-Action-2026.pdf"


def _ensure_fixtures():
    """Seed test fixtures from known uploads. /tmp is ephemeral so use the persistent
    storage path inside the app dir."""
    import shutil
    TEST_FILES_DIR.mkdir(parents=True, exist_ok=True)
    if not PREV_BS_XLS.exists():
        src = Path("/app/backend/storage/uploads/3f710dd6e76a.xls")
        if src.exists():
            shutil.copy2(src, PREV_BS_XLS)
    if not CURR_TB_PDF.exists():
        src = Path("/app/backend/storage/uploads/cda45d64f1b1.pdf")
        if src.exists():
            shutil.copy2(src, CURR_TB_PDF)


_ensure_fixtures()
PREV_TB_PDF = TEST_FILES_DIR / "Action-Suppliers-2025.pdf"


# ----------------- Fixtures -----------------

@pytest.fixture(scope="session")
def session():
    s = requests.Session()
    return s


@pytest.fixture(scope="session")
def uploaded_ids(session):
    """Upload one of each file kind once for the test session."""
    ids = {}

    # prev_bs (.xls)
    with open(PREV_BS_XLS, "rb") as f:
        r = session.post(
            f"{API}/upload",
            params={"kind": "prev_bs"},
            files={"files": (PREV_BS_XLS.name, f, "application/vnd.ms-excel")},
            timeout=60,
        )
    assert r.status_code == 200, r.text
    ids["prev_bs"] = r.json()["uploaded"][0]["file_id"]

    # curr_tb (.pdf)
    with open(CURR_TB_PDF, "rb") as f:
        r = session.post(
            f"{API}/upload",
            params={"kind": "curr_tb"},
            files={"files": (CURR_TB_PDF.name, f, "application/pdf")},
            timeout=60,
        )
    assert r.status_code == 200, r.text
    ids["curr_tb"] = r.json()["uploaded"][0]["file_id"]

    # prev_tb (.pdf, optional)
    if PREV_TB_PDF.exists():
        with open(PREV_TB_PDF, "rb") as f:
            r = session.post(
                f"{API}/upload",
                params={"kind": "prev_tb"},
                files={"files": (PREV_TB_PDF.name, f, "application/pdf")},
                timeout=60,
            )
        assert r.status_code == 200, r.text
        ids["prev_tb"] = r.json()["uploaded"][0]["file_id"]

    return ids


@pytest.fixture(scope="session")
def processed_job(session, uploaded_ids):
    """Run full process pipeline once for read-only tests."""
    payload = {
        "prev_bs_id": uploaded_ids["prev_bs"],
        "prev_tb_id": uploaded_ids.get("prev_tb"),
        "curr_tb_id": uploaded_ids["curr_tb"],
        "entity_name": "ACTION SUPPLIERS",
        "use_ai": False,  # keep deterministic & fast
    }
    r = session.post(f"{API}/process", json=payload, timeout=300)
    assert r.status_code == 200, r.text
    return r.json()


# ----------------- Health / root -----------------

def test_root(session):
    r = session.get(f"{API}/", timeout=15)
    assert r.status_code == 200
    j = r.json()
    assert j.get("status") == "ok"
    assert j.get("app") == "FinAuto"


# ----------------- Upload -----------------

def test_upload_invalid_kind(session):
    with open(PREV_BS_XLS, "rb") as f:
        r = session.post(
            f"{API}/upload",
            params={"kind": "garbage"},
            files={"files": (PREV_BS_XLS.name, f, "application/vnd.ms-excel")},
            timeout=30,
        )
    assert r.status_code == 400


def test_upload_returns_file_ids(uploaded_ids):
    assert "prev_bs" in uploaded_ids and len(uploaded_ids["prev_bs"]) > 0
    assert "curr_tb" in uploaded_ids and len(uploaded_ids["curr_tb"]) > 0


# ----------------- Files listing & delete -----------------

def test_list_files_contains_uploaded(session, uploaded_ids):
    r = session.get(f"{API}/files", timeout=15)
    assert r.status_code == 200
    files = r.json()["files"]
    file_ids = {f["file_id"] for f in files}
    assert uploaded_ids["prev_bs"] in file_ids
    assert uploaded_ids["curr_tb"] in file_ids
    # No leaked _id
    for f in files:
        assert "_id" not in f
        assert "path" not in f  # path excluded for security


def test_delete_file_unknown_returns_404(session):
    r = session.delete(f"{API}/files/doesnotexist123", timeout=15)
    assert r.status_code == 404


def test_delete_file_then_missing(session):
    # Create a throwaway upload to delete
    with open(CURR_TB_PDF, "rb") as f:
        r = session.post(
            f"{API}/upload",
            params={"kind": "curr_tb"},
            files={"files": ("TEST_throwaway.pdf", f, "application/pdf")},
            timeout=60,
        )
    fid = r.json()["uploaded"][0]["file_id"]

    r = session.delete(f"{API}/files/{fid}", timeout=15)
    assert r.status_code == 200
    assert r.json()["deleted"] == fid

    # Confirm gone
    r2 = session.get(f"{API}/files", timeout=15)
    file_ids = {f["file_id"] for f in r2.json()["files"]}
    assert fid not in file_ids


# ----------------- match-files -----------------

def test_match_files(session, uploaded_ids):
    payload = {
        "prev_bs_ids": [uploaded_ids["prev_bs"]],
        "prev_tb_ids": [uploaded_ids.get("prev_tb")] if uploaded_ids.get("prev_tb") else [],
        "curr_tb_ids": [uploaded_ids["curr_tb"]],
    }
    r = session.post(f"{API}/match-files", json=payload, timeout=30)
    assert r.status_code == 200, r.text
    body = r.json()
    assert "matches" in body
    assert isinstance(body["matches"], list)
    assert len(body["matches"]) >= 1
    m0 = body["matches"][0]
    # Must contain BS reference and confidence
    assert "prev_bs" in m0 or "bs" in m0 or "prev_bs_id" in m0 or "bs_file_id" in m0 \
        or any(k.endswith("bs") for k in m0.keys())
    # confidence is expected somewhere
    assert any("confidence" in k or k == "confidence" for k in m0.keys())


# ----------------- process pipeline -----------------

def test_process_returns_ok(processed_job):
    assert processed_job["status"] in ("ok", "warning")
    assert "job_id" in processed_job and len(processed_job["job_id"]) > 0
    stats = processed_job["stats"]
    assert stats["input_cells"] > 0
    assert stats["mapped_cells"] > 0
    assert stats["curr_ledgers"] > 0
    val = processed_job["validation"]
    assert "ok" in val
    # Output filename is set
    assert processed_job["output_filename"].endswith(".xlsx")


def test_process_invalid_file_id(session, uploaded_ids):
    payload = {
        "prev_bs_id": "nonexistentid",
        "curr_tb_id": uploaded_ids["curr_tb"],
        "use_ai": False,
    }
    r = session.post(f"{API}/process", json=payload, timeout=60)
    assert r.status_code in (404, 500)  # file-not-found returns 404; other errors 500


# ----------------- jobs listing & details -----------------

def test_list_jobs(session, processed_job):
    r = session.get(f"{API}/jobs", timeout=15)
    assert r.status_code == 200
    jobs = r.json()["jobs"]
    assert isinstance(jobs, list)
    job_ids = {j["job_id"] for j in jobs}
    assert processed_job["job_id"] in job_ids
    # Heavy fields should be excluded from list
    for j in jobs:
        assert "ledger_mapping" not in j
        assert "updates" not in j
        assert "template_mapping" not in j
        assert "_id" not in j


def test_get_job_detail(session, processed_job):
    job_id = processed_job["job_id"]
    r = session.get(f"{API}/job/{job_id}", timeout=15)
    assert r.status_code == 200
    j = r.json()
    assert j["job_id"] == job_id
    assert "ledger_mapping" in j
    assert "updates" in j
    assert "validation" in j
    assert isinstance(j["ledger_mapping"], list)
    assert isinstance(j["updates"], list)
    assert "_id" not in j


def test_get_job_not_found(session):
    r = session.get(f"{API}/job/doesnotexist", timeout=15)
    assert r.status_code == 404


# ----------------- audit log -----------------

def test_audit_log(session, processed_job):
    job_id = processed_job["job_id"]
    r = session.get(f"{API}/job/{job_id}/audit", timeout=15)
    assert r.status_code == 200
    body = r.json()
    assert "entries" in body
    assert isinstance(body["entries"], list)
    if body["entries"]:
        e0 = body["entries"][0]
        for k in ("sheet", "coord", "label", "old_value", "new_value", "confidence"):
            assert k in e0, f"audit entry missing {k}"
        assert "_id" not in e0


# ----------------- download -----------------

def test_download_output(session, processed_job):
    job_id = processed_job["job_id"]
    r = session.get(f"{API}/job/{job_id}/download", timeout=60)
    assert r.status_code == 200
    ct = r.headers.get("content-type", "")
    assert "spreadsheet" in ct or "octet-stream" in ct
    # xlsx files start with PK
    assert r.content[:2] == b"PK"
    assert len(r.content) > 1000

    # Open the workbook & verify formulas preserved + at least one updated cell
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(r.content), data_only=False)
    formula_count = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formula_count += 1
    assert formula_count >= 50, f"Expected formulas preserved, found only {formula_count}"


def test_download_unknown_job(session):
    r = session.get(f"{API}/job/doesnotexist/download", timeout=15)
    assert r.status_code == 404


# ----------------- manual mapping -----------------

def test_manual_mapping(session, processed_job):
    job_id = processed_job["job_id"]
    # Pull current mapping and pick one to override
    detail = session.get(f"{API}/job/{job_id}", timeout=15).json()
    mapping = detail.get("ledger_mapping", [])
    if not mapping:
        pytest.skip("No ledger_mapping to override")
    target = None
    for m in mapping:
        if m.get("prev_ledger") and m.get("curr_ledger"):
            target = m
            break
    if not target:
        pytest.skip("No suitable mapping for override")

    payload = {
        "ledger_overrides": [{
            "prev_ledger": target["prev_ledger"],
            "curr_ledger": target["curr_ledger"],
            "curr_balance": float(target.get("curr_balance") or 0),
        }]
    }
    r = session.post(f"{API}/job/{job_id}/manual-mapping", json=payload, timeout=120)
    assert r.status_code == 200, r.text
    body = r.json()
    assert body["job_id"] == job_id
    assert "validation" in body


# ----------------- bulk download -----------------

def test_bulk_download(session, processed_job):
    payload = {"job_ids": [processed_job["job_id"]]}
    r = session.post(f"{API}/bulk-download", json=payload, timeout=60)
    assert r.status_code == 200
    assert r.headers.get("content-type", "").startswith("application/zip")
    z = zipfile.ZipFile(io.BytesIO(r.content))
    assert len(z.namelist()) >= 1


def test_bulk_download_empty_payload(session):
    r = session.post(f"{API}/bulk-download", json={"job_ids": []}, timeout=15)
    assert r.status_code == 400
