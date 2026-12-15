#!/usr/bin/env python3
"""Verify real presentation artifacts on disk (SHA256) and assemble contract-safe result.json."""

from __future__ import annotations

import argparse
import hashlib
import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def verify_artifact(path_str: str) -> Dict[str, Any]:
    p = Path(path_str)
    if not p.exists() or not p.is_file():
        return {"path": str(p), "exists": False, "bytes": 0, "sha256": None}
    sz = p.stat().st_size
    if sz == 0:
        return {"path": str(p), "exists": False, "bytes": 0, "sha256": None, "error": "empty_zero_byte_file"}
    return {"path": str(p), "exists": True, "bytes": sz, "sha256": sha256_file(p)}


def main() -> int:
    parser = argparse.ArgumentParser(description="Build Harbor contract-safe result.json for Academic PPT tasks.")
    parser.add_argument("--case-json", required=True)
    parser.add_argument("--status", default="completed", choices=["completed", "partial", "failed"])
    parser.add_argument("--summary", required=True)
    parser.add_argument("--editable-source", action="append", default=[])
    parser.add_argument("--export-file", action="append", default=[])
    parser.add_argument("--evidence-map-json", default="")
    parser.add_argument("--changelog-json", default="")
    parser.add_argument("--audit-json", default="")
    parser.add_argument("--uncertainty", action="append", default=[])
    parser.add_argument("--extra-fields-json", default="", help="Optional JSON file with extra contract fields to merge safely")
    parser.add_argument("--out", required=True)
    args = parser.parse_args()

    case_data = json.loads(Path(args.case_json).read_text(encoding="utf-8-sig"))
    case_id = case_data.get("case_id") or case_data.get("id") or "UNKNOWN_CASE"

    editable_records = [verify_artifact(p) for p in args.editable_source]
    export_records = [verify_artifact(p) for p in args.export_file]
    missing_files = [r["path"] for r in editable_records + export_records if not r["exists"]]

    effective_status = args.status
    if missing_files and effective_status == "completed":
        effective_status = "partial"

    ev_map = json.loads(Path(args.evidence_map_json).read_text(encoding="utf-8-sig")) if (args.evidence_map_json and Path(args.evidence_map_json).exists()) else None
    clog = json.loads(Path(args.changelog_json).read_text(encoding="utf-8-sig")) if (args.changelog_json and Path(args.changelog_json).exists()) else None
    audit = json.loads(Path(args.audit_json).read_text(encoding="utf-8-sig")) if (args.audit_json and Path(args.audit_json).exists()) else None

    uncertainties: List[Any] = list(args.uncertainty)
    if ev_map and ev_map.get("uncertainties"):
        uncertainties.extend(ev_map["uncertainties"])
    if missing_files:
        uncertainties.append({"severity": "warning", "reason": f"Missing declared output artifacts: {missing_files}"})

    result: Dict[str, Any] = {
        "schema_version": "1.0.0",
        "case_id": case_id,
        "status": effective_status,
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "summary": args.summary,
        "editable_source": editable_records,
        "exports": export_records,
        "slide_evidence_map": args.evidence_map_json if ev_map else None,
        "sources": ev_map.get("sources", []) if ev_map else [],
        "provenance_and_changes": {
            "evidence_map_path": args.evidence_map_json if ev_map else None,
            "mapped_slide_count": ev_map.get("slide_count") if ev_map else None,
            "change_log_path": args.changelog_json if clog else None,
            "change_log_summary": clog.get("summary") if clog else None,
        },
        "audit_summary": {
            "audit_path": args.audit_json if audit else None,
            "overall_status": audit.get("overall_status") if audit else None,
            "checks": {k: v.get("status") for k, v in (audit.get("checks") or {}).items()} if audit else None,
        },
        "uncertainties": uncertainties,
    }

    if args.extra_fields_json and Path(args.extra_fields_json).exists():
        extra_data = json.loads(Path(args.extra_fields_json).read_text(encoding="utf-8-sig"))
        if isinstance(extra_data, dict):
            protected = {"schema_version", "case_id", "status", "generated_at_utc", "editable_source", "exports", "audit_summary"}
            for ek, ev in extra_data.items():
                if ek not in protected:
                    result[ek] = ev

    # Check output_contract compliance
    contract = case_data.get("output_contract")
    expected_keys: List[str] = []
    if isinstance(contract, dict):
        expected_keys = list(contract.get("required_fields", [])) or list(contract.get("fields", [])) or [k for k in contract if k not in {"required_fields", "fields", "description", "schema"}]
    elif isinstance(contract, list):
        expected_keys = [str(k) for k in contract]
    missing_keys = [k for k in expected_keys if k not in result]
    if expected_keys:
        result["output_contract_check"] = {"expected_keys": expected_keys, "missing_keys": missing_keys}

    out_p = Path(args.out)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "written": str(out_p),
        "case_id": case_id,
        "status": effective_status,
        "verified_editable": sum(1 for r in editable_records if r["exists"]),
        "verified_exports": sum(1 for r in export_records if r["exists"]),
        "missing_files": missing_files,
        "missing_contract_keys": missing_keys,
    }, ensure_ascii=False, indent=2))
    return 0 if not missing_files else 1


if __name__ == "__main__":
    raise SystemExit(main())
