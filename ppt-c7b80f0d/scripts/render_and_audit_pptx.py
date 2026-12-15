#!/usr/bin/env python3
"""Office Renderer (LibreOffice -> PDF -> per-slide PNG) + 13-Point Cross-Format Academic PPTX Auditor.

Exports real PDF & per-slide PNG previews when LibreOffice is available, and always runs
complete structural, template-master, evidence-typing, GroupShape, notes-duplication, font-floor,
bounds-overflow, shape-overlap, image-aspect-ratio, and PPTX<->PDF text parity audits.
"""

from __future__ import annotations

import argparse
import io
import json
import re
import shutil
import subprocess
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple


EMU_PER_INCH = 914400.0


def tokenize(text: str) -> Set[str]:
    words = set(re.findall(r"[a-z0-9]{2,}", text.lower()))
    cjk = set(re.findall(r"[\u4e00-\u9fff]{2}", text))
    return words | cjk


def jaccard(a: str, b: str) -> float:
    ta, tb = tokenize(a), tokenize(b)
    return round(len(ta & tb) / max(1, len(ta | tb)), 3) if (ta and tb) else 0.0


def convert_pptx_to_pdf(pptx_path: Path, out_pdf: Path) -> Dict[str, Any]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return {"ok": False, "skipped": True, "reason": "LibreOffice (soffice/libreoffice) not found in PATH."}
    out_pdf.parent.mkdir(parents=True, exist_ok=True)
    try:
        proc = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_pdf.parent), str(pptx_path)],
            capture_output=True,
            text=True,
            timeout=120,
            check=False,
        )
    except subprocess.TimeoutExpired:
        return {"ok": False, "backend": soffice, "error": "LibreOffice conversion timed out after 120s."}
    generated = out_pdf.parent / f"{pptx_path.stem}.pdf"
    if proc.returncode == 0 and generated.exists() and generated.stat().st_size > 200:
        if generated.resolve() != out_pdf.resolve():
            shutil.move(str(generated), str(out_pdf))
        return {"ok": True, "backend": soffice, "path": str(out_pdf)}
    return {"ok": False, "backend": soffice, "error": (proc.stderr or proc.stdout).strip()[:400]}


def render_pdf_to_pngs(pdf_path: Path, png_dir: Path, dpi: int = 150) -> Dict[str, Any]:
    if not pdf_path.exists():
        return {"ok": False, "skipped": True, "reason": "PDF not available."}
    png_dir.mkdir(parents=True, exist_ok=True)
    paths: List[str] = []
    try:
        try:
            import pymupdf as fitz  # type: ignore
        except ImportError:
            import fitz  # type: ignore
        doc = fitz.open(str(pdf_path))
        for i in range(len(doc)):
            pix = doc[i].get_pixmap(dpi=dpi)
            p = png_dir / f"slide_{i + 1:02d}.png"
            pix.save(str(p))
            paths.append(str(p))
        doc.close()
        return {"ok": True, "backend": "pymupdf", "dpi": dpi, "pngs": paths}
    except Exception as exc:
        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            pref = png_dir / "slide"
            try:
                proc = subprocess.run([pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(pref)], capture_output=True, text=True, timeout=120, check=False)
                if proc.returncode == 0:
                    paths = [str(p) for p in sorted(png_dir.glob("slide*.png"))]
                    return {"ok": True, "backend": "pdftoppm", "dpi": dpi, "pngs": paths}
            except subprocess.TimeoutExpired:
                return {"ok": False, "error": "pdftoppm timed out after 120s."}
        return {"ok": False, "error": str(exc)}


def _shape_has_image(sh: Any) -> bool:
    if getattr(sh, "shape_type", None) == 13:
        return True
    if getattr(sh, "shape_type", None) == 14:
        try:
            _ = sh.image.blob
            return True
        except Exception:
            return False
    return False


def _effective_crop_ar(sh_obj: Any, nat_w: int, nat_h: int) -> float:
    """Compute effective natural aspect ratio accounting for OOXML a:srcRect crops."""
    l_f, r_f, t_f, b_f = 0.0, 0.0, 0.0, 0.0
    try:
        a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
        src_rect = sh_obj._element.find(f".//{{{a_ns}}}srcRect")
        if src_rect is not None:
            l_f = int(src_rect.get("l", 0)) / 100000.0
            r_f = int(src_rect.get("r", 0)) / 100000.0
            t_f = int(src_rect.get("t", 0)) / 100000.0
            b_f = int(src_rect.get("b", 0)) / 100000.0
    except Exception:
        pass
    eff_w = max(1.0, nat_w * max(0.05, 1.0 - l_f - r_f))
    eff_h = max(1.0, nat_h * max(0.05, 1.0 - t_f - b_f))
    return eff_w / eff_h


def _srgb_lum(rgb_tuple: Tuple[int, int, int]) -> float:
    def _lin(v: float) -> float:
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    return 0.2126 * _lin(rgb_tuple[0] / 255.0) + 0.7152 * _lin(rgb_tuple[1] / 255.0) + 0.0722 * _lin(rgb_tuple[2] / 255.0)


def _contrast_ratio(c1: Tuple[int, int, int], c2: Tuple[int, int, int]) -> float:
    l1, l2 = _srgb_lum(c1), _srgb_lum(c2)
    return (max(l1, l2) + 0.05) / (min(l1, l2) + 0.05)


def _shape_fill_rgb(sh_obj: Any) -> Optional[Tuple[int, int, int]]:
    try:
        if sh_obj.fill and sh_obj.fill.type == 1:
            rgb = sh_obj.fill.fore_color.rgb
            if rgb is not None:
                return (rgb[0], rgb[1], rgb[2])
    except Exception:
        pass
    return None


def iter_all_shapes(shapes):
    for sh in shapes:
        yield sh
        if getattr(sh, "shape_type", None) == 6 and hasattr(sh, "shapes"):
            yield from iter_all_shapes(sh.shapes)


def audit_pptx_structure(
    pptx_path: Path,
    min_slides: Optional[int] = None,
    max_slides: Optional[int] = None,
    evidence_map_path: Optional[Path] = None,
) -> Tuple[Dict[str, Any], str]:
    from pptx import Presentation  # type: ignore

    prs = Presentation(str(pptx_path))
    sw = float(prs.slide_width)
    sh = float(prs.slide_height)
    n_slides = len(prs.slides)
    checks: Dict[str, Any] = {}

    checks["pptx_valid_openable"] = {
        "status": "PASS" if n_slides > 0 else "FAIL",
        "slide_count": n_slides,
        "slide_masters": len(prs.slide_masters),
        "slide_layouts": len(prs.slide_layouts),
        "size_in": [round(sw / EMU_PER_INCH, 3), round(sh / EMU_PER_INCH, 3)],
        "detail": f"Valid PPTX: {n_slides} slide(s), {len(prs.slide_masters)} master(s), {len(prs.slide_layouts)} layout(s).",
    }

    sc_ok = True
    sc_notes = []
    if min_slides is not None and n_slides < min_slides:
        sc_ok = False
        sc_notes.append(f"below min_slides={min_slides}")
    if max_slides is not None and n_slides > max_slides:
        sc_ok = False
        sc_notes.append(f"exceeds max_slides={max_slides}")
    checks["slide_count_compliance"] = {
        "status": "PASS" if sc_ok else "WARN",
        "slide_count": n_slides,
        "detail": f"{n_slides} slides within constraints." if sc_ok else f"{n_slides} slides ({', '.join(sc_notes)}).",
    }

    empty_text_slides = []
    ghost_placeholders = []
    missing_notes_slides = []
    duplicate_notes_slides = []
    tiny_fonts = []
    out_of_bounds = []
    overlaps = []
    distorted_images = []
    low_contrast = []
    total_text_shapes = 0

    all_pptx_text_parts: List[str] = []

    for si, slide in enumerate(prs.slides, start=1):
        slide_texts: List[str] = []
        content_boxes: List[Tuple[str, float, float, float, float]] = []
        slide_bg_rgb: Tuple[int, int, int] = (255, 255, 255)
        try:
            if slide.background and slide.background.fill and slide.background.fill.type == 1:
                br = slide.background.fill.fore_color.rgb
                if br is not None:
                    slide_bg_rgb = (br[0], br[1], br[2])
        except Exception:
            pass
        bg_rects: List[Tuple[float, float, float, float, Tuple[int, int, int]]] = []
        for bg_sh in slide.shapes:
            if getattr(bg_sh, "shape_type", None) in (1, 14):
                frgb = _shape_fill_rgb(bg_sh)
                if frgb is not None:
                    bg_rects.append((float(bg_sh.left), float(bg_sh.top), float(bg_sh.width), float(bg_sh.height), frgb))

        for sh_obj in iter_all_shapes(slide.shapes):
            l, t, w, h = float(sh_obj.left), float(sh_obj.top), float(sh_obj.width), float(sh_obj.height)
            # Bounds check (with 0.08 in tolerance for decorative full-bleed banners)
            tol = 0.08 * EMU_PER_INCH
            if l < -tol or t < -tol or (l + w) > sw + tol or (t + h) > sh + tol:
                out_of_bounds.append(f"Slide {si}: {sh_obj.name}")

            if sh_obj.has_text_frame:
                txt = sh_obj.text_frame.text.strip()
                if txt:
                    if w < 0.25 * EMU_PER_INCH or h < 0.18 * EMU_PER_INCH:
                        out_of_bounds.append(f"Slide {si}: {sh_obj.name} (collapsed zero-xfrm {w/EMU_PER_INCH:.2f}x{h/EMU_PER_INCH:.2f}in)")
                    total_text_shapes += 1
                    slide_texts.append(txt)
                    if "click to add" in txt.lower():
                        ghost_placeholders.append(f"Slide {si}: {sh_obj.name}")
                    # Exclude background/decorative shapes from overlap check
                    if w < sw * 0.96 and h < sh * 0.90:
                        content_boxes.append((f"text:{sh_obj.name}", l, t, w, h))
                    eff_bg = _shape_fill_rgb(sh_obj) or slide_bg_rgb
                    if eff_bg == slide_bg_rgb:
                        cx, cy = l + w * 0.5, t + h * 0.5
                        for rx, ry, rw, rh, rrgb in reversed(bg_rects):
                            if rx <= cx <= rx + rw and ry <= cy <= ry + rh:
                                eff_bg = rrgb
                                break
                    for p in sh_obj.text_frame.paragraphs:
                        for r in p.runs:
                            if not r.text.strip():
                                continue
                            if r.font and r.font.size:
                                pt_val = round(r.font.size.pt, 1)
                                if pt_val < 9.5:
                                    tiny_fonts.append(f"Slide {si}: {pt_val}pt")
                            try:
                                if r.font and r.font.color and r.font.color.type == 1 and r.font.color.rgb is not None:
                                    fg = r.font.color.rgb
                                    cr = _contrast_ratio((fg[0], fg[1], fg[2]), eff_bg)
                                    if cr < 3.0:
                                        low_contrast.append(f"Slide {si}: {sh_obj.name} ({cr:.2f}:1)")
                            except Exception:
                                pass

            if _shape_has_image(sh_obj):  # PICTURE or PicturePlaceholder
                content_boxes.append((f"img:{sh_obj.name}", l, t, w, h))
                try:
                    from PIL import Image  # type: ignore

                    with Image.open(io.BytesIO(sh_obj.image.blob)) as im:
                        nat_ar = _effective_crop_ar(sh_obj, im.size[0], im.size[1])
                    ren_ar = w / max(1.0, h)
                    err_pct = abs(ren_ar - nat_ar) / max(0.01, nat_ar)
                    if err_pct > 0.08:
                        distorted_images.append(f"Slide {si}: {sh_obj.name} ({err_pct:.1%} distortion)")
                except Exception:
                    pass

            if sh_obj.has_table:
                content_boxes.append((f"table:{sh_obj.name}", l, t, w, h))
                total_text_shapes += 1
                for r_t in sh_obj.table.rows:
                    for c_t in r_t.cells:
                        ct = c_t.text.strip()
                        if ct:
                            slide_texts.append(ct)

        all_pptx_text_parts.extend(slide_texts)
        if not slide_texts:
            empty_text_slides.append(si)

        # Pairwise overlap check between distinct content boxes (ignore background card behind its textbox!)
        for a_i in range(len(content_boxes)):
            n1, x1, y1, w1, h1 = content_boxes[a_i]
            for b_i in range(a_i + 1, len(content_boxes)):
                n2, x2, y2, w2, h2 = content_boxes[b_i]
                # Only flag text-vs-img, text-vs-table, img-vs-table, or text-vs-text overlaps (not card frames)
                if n1.startswith("text:Rounded Rectangle") or n2.startswith("text:Rounded Rectangle"):
                    continue
                ox = min(x1 + w1, x2 + w2) - max(x1, x2)
                oy = min(y1 + h1, y2 + h2) - max(y1, y2)
                if ox > 0.15 * EMU_PER_INCH and oy > 0.15 * EMU_PER_INCH:
                    overlaps.append(f"Slide {si}: {n1} <-> {n2}")

        # Speaker notes presence & non-duplication check
        notes_txt = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes_txt = slide.notes_slide.notes_text_frame.text.strip()
        if not notes_txt:
            missing_notes_slides.append(si)
        elif si > 1 and slide_texts:
            ov = jaccard(" ".join(slide_texts), notes_txt)
            if ov > 0.65:
                duplicate_notes_slides.append(f"Slide {si} (Jaccard={ov})")

    checks["editable_text_present"] = {
        "status": "PASS" if (total_text_shapes > 0 and not empty_text_slides and not ghost_placeholders) else "WARN",
        "total_text_shapes": total_text_shapes,
        "empty_slides": empty_text_slides,
        "ghost_placeholders": ghost_placeholders,
        "detail": f"{total_text_shapes} editable text/table shapes, 0 empty slides, 0 ghost placeholders."
        if (not empty_text_slides and not ghost_placeholders)
        else f"empty_slides={empty_text_slides}, ghost_placeholders={ghost_placeholders}",
    }
    checks["speaker_notes_quality"] = {
        "status": "PASS" if (not missing_notes_slides and not duplicate_notes_slides) else "WARN",
        "missing_notes_slides": missing_notes_slides,
        "duplicate_notes_slides": duplicate_notes_slides,
        "detail": "All slides have distinct, non-duplicative speaker notes."
        if (not missing_notes_slides and not duplicate_notes_slides)
        else f"missing={missing_notes_slides}, duplicate={duplicate_notes_slides}",
    }
    checks["font_size_legibility"] = {
        "status": "PASS" if not tiny_fonts else "WARN",
        "detail": "All explicit run font sizes >= 9.5pt." if not tiny_fonts else f"Tiny fonts detected: {tiny_fonts[:8]}",
    }
    checks["shape_bounds_overflow"] = {
        "status": "PASS" if not out_of_bounds else "FAIL",
        "detail": "All shapes within slide canvas bounds." if not out_of_bounds else f"Out-of-bounds shapes: {out_of_bounds[:8]}",
    }
    checks["shape_overlap_check"] = {
        "status": "PASS" if not overlaps else "WARN",
        "detail": "Zero content shape collisions detected." if not overlaps else f"Potential overlaps: {overlaps[:8]}",
    }
    checks["image_aspect_ratio_check"] = {
        "status": "PASS" if not distorted_images else "FAIL",
        "detail": "All embedded images preserve native (crop-aware) aspect ratio (<= 8% error)." if not distorted_images else f"Distorted images: {distorted_images}",
    }
    checks["wcag_color_contrast"] = {
        "status": "PASS" if not low_contrast else "WARN",
        "detail": "All explicit foreground/background text pairs meet >= 3.0:1 readability." if not low_contrast else f"Low contrast runs: {low_contrast[:8]}",
    }

    # Evidence map coverage & template-master/evidence-type discipline check (#13)
    if evidence_map_path and evidence_map_path.exists():
        ev = json.loads(evidence_map_path.read_text(encoding="utf-8-sig"))
        mapped_n = len(ev.get("slides") or [])
        sourced_n = sum(1 for s in (ev.get("slides") or []) if s.get("source_refs"))
        typed_n = sum(
            1 for s in (ev.get("slides") or [])
            if any(isinstance(r, dict) and r.get("evidence_type") for r in (s.get("source_refs") or []))
        )
        checks["evidence_map_coverage"] = {
            "status": "PASS" if (mapped_n == n_slides and sourced_n >= max(1, n_slides - 1)) else "WARN",
            "mapped_slides": mapped_n,
            "sourced_slides": sourced_n,
            "detail": f"{mapped_n}/{n_slides} slides mapped, {sourced_n}/{n_slides} carry explicit paper source_refs.",
        }
        checks["template_master_and_evidence_typing"] = {
            "status": "PASS" if (len(prs.slide_masters) >= 1 and typed_n >= max(1, n_slides - 2)) else "WARN",
            "slide_masters": len(prs.slide_masters),
            "evidence_typed_slides": typed_n,
            "detail": f"{len(prs.slide_masters)} Slide Master(s) intact; {typed_n}/{n_slides} slides carry explicit evidence_type tags.",
        }
    return checks, " ".join(all_pptx_text_parts)


def audit_rendered_pdf_pngs(pdf_path: Path, png_paths: List[str], expected_slides: int, pptx_text_blob: str = "") -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    if pdf_path.exists():
        try:
            try:
                import pymupdf as fitz  # type: ignore
            except ImportError:
                import fitz  # type: ignore
            doc = fitz.open(str(pdf_path))
            pages = len(doc)
            pdf_text = "\n".join((doc[i].get_text("text") or "").strip() for i in range(pages))
            chars = len(pdf_text.strip())
            doc.close()
            out["pdf_export_sanity"] = {
                "status": "PASS" if (pages == expected_slides and chars > 0) else "WARN",
                "pages": pages,
                "selectable_text_chars": chars,
                "detail": f"{pages} PDF page(s) matching {expected_slides} slides, {chars} selectable text chars.",
            }
            # Cross-format PPTX <-> PDF text parity check (#12)
            pptx_toks = tokenize(pptx_text_blob)
            pdf_toks = tokenize(pdf_text)
            recall = round(len(pptx_toks & pdf_toks) / max(1, len(pptx_toks)), 3) if pptx_toks else 1.0
            out["pptx_pdf_text_parity"] = {
                "status": "PASS" if recall >= 0.78 else "WARN",
                "token_recall": recall,
                "detail": f"PPTX->PDF text token recall={recall:.1%} ({len(pptx_toks & pdf_toks)}/{len(pptx_toks)} tokens preserved).",
            }
        except Exception as exc:
            out["pdf_export_sanity"] = {"status": "WARN", "detail": f"PDF inspection error: {exc}"}
            out["pptx_pdf_text_parity"] = {"status": "SKIPPED", "detail": f"PDF text parity skipped: {exc}"}
    else:
        out["pdf_export_sanity"] = {"status": "SKIPPED", "detail": "PDF export skipped (LibreOffice unavailable in current host)."}
        out["pptx_pdf_text_parity"] = {"status": "SKIPPED", "detail": "PDF text parity skipped (no PDF rendered)."}

    if png_paths:
        try:
            from PIL import Image  # type: ignore
            import numpy as np  # type: ignore

            blank_slides = []
            for idx, pp in enumerate(png_paths, start=1):
                arr = np.asarray(Image.open(pp).convert("RGB"))
                if float(np.any(arr < 245, axis=2).mean()) < 0.005:
                    blank_slides.append(idx)
            out["png_visual_sanity"] = {
                "status": "PASS" if (len(png_paths) == expected_slides and not blank_slides) else "WARN",
                "png_count": len(png_paths),
                "blank_slides": blank_slides,
                "detail": f"{len(png_paths)} non-blank slide PNG preview(s) verified.",
            }
        except Exception as exc:
            out["png_visual_sanity"] = {"status": "WARN", "detail": f"PNG check error: {exc}"}
    else:
        out["png_visual_sanity"] = {"status": "SKIPPED", "detail": "Slide PNG rendering skipped (no PDF rendered)."}
    return out


def main() -> int:
    parser = argparse.ArgumentParser(description="Render PPTX to PDF/PNG (via LibreOffice) and run 13-point cross-format academic PPTX audit.")
    parser.add_argument("--pptx", required=True, help="Input editable .pptx path")
    parser.add_argument("--out-pdf", default="", help="Optional output .pdf preview path")
    parser.add_argument("--out-png-dir", default="", help="Optional output directory for per-slide PNG previews")
    parser.add_argument("--evidence-map", default="", help="Optional slide_evidence_map.json for coverage audit")
    parser.add_argument("--min-slides", type=int, default=None)
    parser.add_argument("--max-slides", type=int, default=None)
    parser.add_argument("--dpi", type=int, default=150)
    parser.add_argument("--out-audit", required=True, help="Output pptx_audit.json path")
    args = parser.parse_args()

    pptx_path = Path(args.pptx)
    if not pptx_path.exists():
        raise FileNotFoundError(f"PPTX not found: {pptx_path}")

    pdf_path = Path(args.out_pdf) if args.out_pdf else pptx_path.with_suffix(".pdf")
    png_dir = Path(args.out_png_dir) if args.out_png_dir else (pptx_path.parent / "slides_png")

    pdf_res = convert_pptx_to_pdf(pptx_path, pdf_path)
    png_res = render_pdf_to_pngs(pdf_path, png_dir, dpi=args.dpi) if pdf_res.get("ok") else {"ok": False, "skipped": True, "pngs": []}

    checks, pptx_text_blob = audit_pptx_structure(
        pptx_path,
        min_slides=args.min_slides,
        max_slides=args.max_slides,
        evidence_map_path=Path(args.evidence_map) if args.evidence_map else None,
    )
    n_slides = checks["pptx_valid_openable"]["slide_count"]
    checks.update(audit_rendered_pdf_pngs(pdf_path, png_res.get("pngs") or [], expected_slides=n_slides, pptx_text_blob=pptx_text_blob))

    statuses = [c["status"] for c in checks.values()]
    overall = "FAIL" if "FAIL" in statuses else ("PASS_WITH_WARNINGS" if "WARN" in statuses else "PASS")

    report = {
        "schema_version": "1.0.0",
        "overall_status": overall,
        "files": {
            "pptx": str(pptx_path),
            "pdf": str(pdf_path) if pdf_path.exists() else None,
            "png_dir": str(png_dir) if png_res.get("ok") else None,
            "pngs": png_res.get("pngs") or [],
        },
        "render_backends": {"pdf": pdf_res, "png": png_res},
        "checks": checks,
    }

    out_a = Path(args.out_audit)
    out_a.parent.mkdir(parents=True, exist_ok=True)
    out_a.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if overall != "FAIL" else 1


if __name__ == "__main__":
    raise SystemExit(main())
