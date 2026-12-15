#!/usr/bin/env python3
"""Environment, PPTX template, paper input, font & Office renderer pre-flight probe."""

from __future__ import annotations

import argparse
import importlib
import json
import os
import platform
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any, Dict, List


def probe_module(name: str) -> Dict[str, Any]:
    try:
        mod = importlib.import_module(name)
        return {"available": True, "version": getattr(mod, "__version__", "unknown")}
    except Exception as exc:
        return {"available": False, "error": str(exc)}


def probe_cli(names: List[str]) -> Dict[str, Any]:
    for n in names:
        found = shutil.which(n)
        if found:
            return {"available": True, "command": n, "path": found}
    return {"available": False, "tried": names}


def discover_fonts() -> Dict[str, Any]:
    if not shutil.which("fc-list"):
        return {"fc_list_available": False, "latin_sans": [], "cjk_fonts": []}
    latin, cjk = [], []
    try:
        p1 = subprocess.run(["fc-list", ":", "family"], capture_output=True, text=True, timeout=8, check=False)
        if p1.returncode == 0:
            fams = sorted({ln.split(",")[0].strip() for ln in p1.stdout.splitlines() if ln.strip()})
            latin = [f for f in fams if any(k in f.lower() for k in ("arial", "helvetica", "liberation", "dejavu", "calibri", "carlito", "noto sans"))][:20]
        p2 = subprocess.run(["fc-list", ":lang=zh", "family"], capture_output=True, text=True, timeout=8, check=False)
        if p2.returncode == 0:
            cjk = sorted({ln.split(",")[0].strip() for ln in p2.stdout.splitlines() if ln.strip()})[:15]
    except Exception:
        pass
    return {"fc_list_available": True, "latin_sans": latin, "cjk_fonts": cjk}


def classify_inputs(input_dir: Path) -> Dict[str, Any]:
    out: Dict[str, Any] = {
        "input_dir": str(input_dir),
        "exists": input_dir.exists(),
        "case_json": None,
        "task_md_preview": None,
        "pdfs": [],
        "pptx_files": [],
        "tables": [],
        "images": [],
        "other_files": [],
    }
    if not input_dir.exists():
        return out
    for p in sorted(input_dir.rglob("*")):
        if not p.is_file():
            continue
        rel = str(p.relative_to(input_dir))
        info = {"path": str(p), "rel_path": rel, "bytes": p.stat().st_size}
        suf = p.suffix.lower()
        if p.name == "case.json":
            try:
                out["case_json"] = json.loads(p.read_text(encoding="utf-8-sig"))
            except Exception as exc:
                out["case_json"] = {"parse_error": str(exc)}
        elif p.name == "task.md":
            txt = p.read_text(encoding="utf-8-sig", errors="replace")
            out["task_md_preview"] = txt[:3000]
        elif suf == ".pdf":
            out["pdfs"].append(info)
        elif suf in {".pptx", ".potx"}:
            out["pptx_files"].append(info)
        elif suf in {".csv", ".tsv", ".xlsx", ".xls", ".json"}:
            out["tables"].append(info)
        elif suf in {".png", ".jpg", ".jpeg", ".svg", ".webp"}:
            out["images"].append(info)
        else:
            out["other_files"].append(info)
    return out


def main() -> int:
    parser = argparse.ArgumentParser(description="Probe Harbor runtime environment, inputs, PPTX templates & LibreOffice.")
    parser.add_argument("--input-dir", default="/input")
    parser.add_argument("--work-dir", default="/app/work")
    parser.add_argument("--output-dir", default="/app/output")
    parser.add_argument("--out", required=True)
    args = parser.parse_args()

    Path(args.work_dir).mkdir(parents=True, exist_ok=True)
    Path(args.output_dir).mkdir(parents=True, exist_ok=True)

    report = {
        "schema_version": "1.0.0",
        "platform": {"system": platform.system(), "python": sys.version.split()[0], "cwd": os.getcwd()},
        "python_packages": {
            "python_pptx": probe_module("pptx"),
            "pymupdf": probe_module("fitz"),
            "pdfplumber": probe_module("pdfplumber"),
            "pillow": probe_module("PIL"),
            "numpy": probe_module("numpy"),
            "matplotlib": probe_module("matplotlib"),
            "pandas": probe_module("pandas"),
            "openpyxl": probe_module("openpyxl"),
        },
        "cli_tools": {
            "libreoffice": probe_cli(["soffice", "libreoffice"]),
            "pdftoppm": probe_cli(["pdftoppm"]),
            "pdftotext": probe_cli(["pdftotext"]),
            "tesseract": probe_cli(["tesseract"]),
            "fc_list": probe_cli(["fc-list"]),
        },
        "fonts": discover_fonts(),
        "inputs": classify_inputs(Path(args.input_dir)),
    }

    out_p = Path(args.out)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "status": "ok",
        "out": str(out_p),
        "pdfs": len(report["inputs"]["pdfs"]),
        "pptx_files": len(report["inputs"]["pptx_files"]),
        "python_pptx": report["python_packages"]["python_pptx"]["available"],
        "libreoffice": report["cli_tools"]["libreoffice"]["available"],
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
