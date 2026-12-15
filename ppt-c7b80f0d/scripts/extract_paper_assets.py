#!/usr/bin/env python3
"""Faithful research paper extractor for Paper-to-PPT workflows.

Extracts from PDF / Markdown / TXT / CSV / JSON:
  - Per-page text (with OCR fallback via tesseract on scanned pages < 40 chars)
  - Detected section headings
  - Indexed Figure & Table captions (`Fig. 1`, `Figure 2`, `Table 1`, `图 1`, `表 1`) with page numbers
  - Extracted embedded raster images (saved to --extract-images-dir)
  - Optional full-page PNG renders (--render-pages-dir)
  - Optional precision region cropping (--crop-box page:x0,y0,x1,y1:filename.png) for vector figures/equations!
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional


FIG_TAB_RE = re.compile(
    r"(?im)^\s*((?:Fig(?:ure|\.)?|Table|Tab\.?|Algorithm|图|表)\s*[S]?\d+[A-Za-z]?)\s*[:.\-—]?\s*(.{5,260})$"
)
HEADING_RE = re.compile(
    r"(?m)^\s*(?:(\d+(?:\.\d+)?)\s+([A-Z][A-Za-z0-9 ,\-:/]{2,65})|(#{1,4}\s+.+)|((?:Abstract|Introduction|Background|Related Work|Methods?|Methodology|Experiments?|Results?|Discussion|Limitations?|Conclusion|References)\s*))$"
)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def parse_captions(text: str, page_num: int) -> List[Dict[str, Any]]:
    found: List[Dict[str, Any]] = []
    seen = set()
    for m in FIG_TAB_RE.finditer(text):
        label = re.sub(r"\s+", " ", m.group(1).strip())
        cap = re.sub(r"\s+", " ", m.group(2).strip())
        key = (label.lower(), page_num)
        if key not in seen:
            seen.add(key)
            kind = "table" if any(k in label.lower() for k in ("tab", "表")) else "figure"
            found.append({"label": label, "kind": kind, "page": page_num, "caption": cap})
    return found


def parse_headings(text: str, page_num: int) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    for m in HEADING_RE.finditer(text):
        raw = re.sub(r"\s+", " ", m.group(0).strip())
        if 3 <= len(raw) <= 80:
            out.append({"heading": raw, "page": page_num})
    return out


def extract_pdf(
    pdf_path: Path,
    render_pages_dir: Optional[Path] = None,
    extract_images_dir: Optional[Path] = None,
    crop_boxes: Optional[List[str]] = None,
    dpi: int = 180,
) -> Dict[str, Any]:
    try:
        import pymupdf as fitz  # type: ignore
    except ImportError:
        import fitz  # type: ignore

    doc = fitz.open(str(pdf_path))
    if doc.is_encrypted and not doc.authenticate(""):
        doc.close()
        return {
            "status": "blocked_encrypted",
            "file": str(pdf_path),
            "sha256": sha256_file(pdf_path),
            "error": "PDF is password-encrypted and cannot be read without credentials.",
        }

    pages_out: List[Dict[str, Any]] = []
    all_captions: List[Dict[str, Any]] = []
    all_headings: List[Dict[str, Any]] = []
    all_tables: List[Dict[str, Any]] = []
    extracted_images: List[Dict[str, Any]] = []
    rendered_pages: List[str] = []
    cropped_figures: List[Dict[str, Any]] = []

    if render_pages_dir:
        render_pages_dir.mkdir(parents=True, exist_ok=True)
    if extract_images_dir:
        extract_images_dir.mkdir(parents=True, exist_ok=True)

    tesseract_bin = shutil.which("tesseract")
    seen_xrefs = set()

    for p_idx in range(len(doc)):
        page = doc[p_idx]
        p_num = p_idx + 1
        text = page.get_text("text") or ""
        ocr_used = False

        if render_pages_dir:
            pix = page.get_pixmap(dpi=dpi)
            rp = render_pages_dir / f"page_{p_num:03d}.png"
            pix.save(str(rp))
            rendered_pages.append(str(rp))

        # OCR fallback for scanned pages (always write temp PNG to writable system tempdir, never read-only /input!)
        if len(text.strip()) < 40 and tesseract_bin:
            pix_ocr = page.get_pixmap(dpi=220)
            tmp_png: Optional[Path] = None
            try:
                with tempfile.NamedTemporaryFile(prefix=f"_ocr_p{p_num:03d}_", suffix=".png", delete=False) as tf_ocr:
                    tmp_png = Path(tf_ocr.name)
                pix_ocr.save(str(tmp_png))
                proc = subprocess.run([tesseract_bin, str(tmp_png), "stdout"], capture_output=True, text=True, timeout=25, check=False)
                if proc.returncode == 0 and proc.stdout.strip():
                    text = proc.stdout
                    ocr_used = True
            except Exception:
                pass
            finally:
                if tmp_png is not None:
                    try:
                        tmp_png.unlink(missing_ok=True)
                    except Exception:
                        pass

        caps = parse_captions(text, p_num)
        heads = parse_headings(text, p_num)
        all_captions.extend(caps)
        all_headings.extend(heads)

        # Structured table extraction via PyMuPDF find_tables() (guard against vector-heavy pages > 1200 drawings)
        if hasattr(page, "find_tables"):
            try:
                if len(page.get_drawings()) <= 1200:
                    tf = page.find_tables()
                    for t_idx, tb in enumerate(tf.tables, start=1):
                        raw_rows = tb.extract() or []
                        cleaned_rows = [[(str(c).strip() if c is not None else "") for c in row] for row in raw_rows if any(c is not None and str(c).strip() for c in row)]
                        if len(cleaned_rows) >= 2:
                            all_tables.append({
                                "page": p_num,
                                "table_index": t_idx,
                                "row_count": len(cleaned_rows),
                                "col_count": max(len(r) for r in cleaned_rows),
                                "rows": cleaned_rows[:40],
                            })
            except Exception:
                pass

        if extract_images_dir:
            for img_i, img_info in enumerate(page.get_images(full=True), start=1):
                xref = img_info[0]
                if xref in seen_xrefs:
                    continue
                seen_xrefs.add(xref)
                try:
                    base_img = doc.extract_image(xref)
                    w, h = int(base_img.get("width", 0)), int(base_img.get("height", 0))
                    if w < 120 or h < 80:
                        continue  # skip tiny icons/logos
                    ext = base_img.get("ext", "png")
                    out_img = extract_images_dir / f"p{p_num:02d}_img{img_i:02d}.{ext}"
                    out_img.write_bytes(base_img["image"])
                    extracted_images.append({"page": p_num, "path": str(out_img), "width": w, "height": h, "xref": xref})
                except Exception:
                    continue

        pages_out.append({
            "page": p_num,
            "char_count": len(text),
            "ocr_used": ocr_used,
            "text": text,
        })

    # Optional precision cropping of vector figures / equations from PDF pages:
    # format: page:x0,y0,x1,y1:filename.png (normalized 0..1 coordinates)
    if crop_boxes:
        crop_dir = extract_images_dir or render_pages_dir or pdf_path.parent
        crop_dir.mkdir(parents=True, exist_ok=True)
        for spec_s in crop_boxes:
            parts = spec_s.split(":")
            if len(parts) < 3:
                continue
            p_num = int(parts[0])
            coords = [float(v) for v in parts[1].split(",")]
            fname = parts[2]
            if 1 <= p_num <= len(doc) and len(coords) == 4:
                pg = doc[p_num - 1]
                r = pg.rect
                clip = fitz.Rect(
                    r.x0 + coords[0] * r.width,
                    r.y0 + coords[1] * r.height,
                    r.x0 + coords[2] * r.width,
                    r.y0 + coords[3] * r.height,
                )
                pix = pg.get_pixmap(clip=clip, dpi=max(200, dpi))
                out_c = crop_dir / fname
                pix.save(str(out_c))
                cropped_figures.append({"page": p_num, "box_norm": coords, "path": str(out_c), "width": pix.width, "height": pix.height})

    n_pages = len(doc)
    doc.close()
    return {
        "status": "ok",
        "file": str(pdf_path),
        "sha256": sha256_file(pdf_path),
        "format": "pdf",
        "page_count": n_pages,
        "headings": all_headings,
        "captions": all_captions,
        "tables": all_tables,
        "extracted_images": extracted_images,
        "cropped_figures": cropped_figures,
        "rendered_pages": rendered_pages,
        "pages": pages_out,
    }


def extract_text_file(path: Path) -> Dict[str, Any]:
    txt = path.read_text(encoding="utf-8-sig", errors="replace")
    return {
        "status": "ok",
        "file": str(path),
        "sha256": sha256_file(path),
        "format": path.suffix.lower().lstrip(".") or "txt",
        "page_count": 1,
        "headings": parse_headings(txt, 1),
        "captions": parse_captions(txt, 1),
        "extracted_images": [],
        "cropped_figures": [],
        "rendered_pages": [],
        "pages": [{"page": 1, "char_count": len(txt), "ocr_used": False, "text": txt}],
    }


def extract_csv_file(path: Path) -> Dict[str, Any]:
    delim = "\t" if path.suffix.lower() == ".tsv" else ","
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f, delimiter=delim)
        rows = list(reader)
        cols = list(reader.fieldnames or [])
    return {
        "status": "ok",
        "file": str(path),
        "sha256": sha256_file(path),
        "format": path.suffix.lower().lstrip("."),
        "columns": cols,
        "row_count": len(rows),
        "sample_rows": rows[:25],
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract text, captions, figures and cropped regions from research papers.")
    parser.add_argument("--file", required=True, help="Input paper PDF / MD / TXT / CSV / TSV")
    parser.add_argument("--render-pages-dir", default="", help="Optional directory to render PDF pages as PNGs")
    parser.add_argument("--extract-images-dir", default="", help="Optional directory to save embedded/cropped images")
    parser.add_argument("--crop-box", action="append", default=[], help="Optional crop: page:x0,y0,x1,y1:out.png (0..1 norm)")
    parser.add_argument("--dpi", type=int, default=180)
    parser.add_argument("--out", required=True, help="Output paper_extracted.json path")
    args = parser.parse_args()

    p = Path(args.file)
    if not p.exists():
        raise FileNotFoundError(f"Paper file not found: {p}")

    suf = p.suffix.lower()
    if suf == ".pdf":
        res = extract_pdf(
            p,
            render_pages_dir=Path(args.render_pages_dir) if args.render_pages_dir else None,
            extract_images_dir=Path(args.extract_images_dir) if args.extract_images_dir else None,
            crop_boxes=args.crop_box,
            dpi=args.dpi,
        )
    elif suf in {".csv", ".tsv"}:
        res = extract_csv_file(p)
    else:
        res = extract_text_file(p)

    out_p = Path(args.out)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "status": res.get("status"),
        "file": str(p),
        "pages": res.get("page_count"),
        "captions": len(res.get("captions", [])),
        "extracted_images": len(res.get("extracted_images", [])),
        "cropped_figures": len(res.get("cropped_figures", [])),
    }, ensure_ascii=False, indent=2))
    return 0 if res.get("status") == "ok" else 1


if __name__ == "__main__":
    raise SystemExit(main())
