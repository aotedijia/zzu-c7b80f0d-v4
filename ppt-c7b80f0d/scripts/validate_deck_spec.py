#!/usr/bin/env python3
"""Pre-build validator for deck_spec.json against paper evidence & PPTX template profile.

Fatal errors (exit 1):
  - Empty slides list, duplicate slide_number, missing slide title,
    missing local figure image file, invalid layout_index outside template bounds.

Non-blocking warnings (exit 0 unless --strict):
  - Slide count outside target/preset budget
  - Dense slides (>5 bullets or overly long bullet strings)
  - Missing or copy-pasted speaker notes (Jaccard overlap > 0.62 with slide text)
  - Missing source_refs or evidence_type on content slides
  - Figure/Table citation mismatch against extracted paper captions (catches hallucinated Fig. X!)
  - Missing Limitations / Conclusion coverage
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Set


FIG_REF_RE = re.compile(r"(?i)(?:\b((?:Fig(?:ure|\.)?|Table|Tab\.?)\s*[S]?\d+)|((?:图|表)\s*[S]?\d+))")
NUM_METRIC_RE = re.compile(r"(?i)(?<!Section\s)(?<!Sec\.\s)(?<!Eq\.\s)(?<!v)(?<![A-Za-z0-9.])(\d+\.\d+%?|\d{2,}%)")
OVERCLAIM_RE = re.compile(r"(?i)(?:\b(proves conclusively|solves completely|100% accurate|eliminates all|always outperforms|first ever without exception)\b|(绝对证明|完全解决|100%\s*准确|彻底消除|全面超越所有))")


def tokenize(text: str) -> Set[str]:
    words = set(re.findall(r"[a-z0-9]{2,}", text.lower()))
    cjk = set(re.findall(r"[\u4e00-\u9fff]{2}", text))
    return words | cjk


def jaccard_overlap(a: str, b: str) -> float:
    ta, tb = tokenize(a), tokenize(b)
    if not ta or not tb:
        return 0.0
    return round(len(ta & tb) / max(1, len(ta | tb)), 3)


def flatten_notes(notes_field: Any) -> str:
    if isinstance(notes_field, str):
        return notes_field.strip()
    if isinstance(notes_field, dict):
        return " ".join(str(v).strip() for v in notes_field.values() if v and str(v).strip())
    return ""


def normalize_fig_label(raw: str) -> str:
    s = raw.lower().replace("figure", "fig").replace("table", "tab").replace("图", "fig").replace("表", "tab").replace(".", "")
    return re.sub(r"\s+", "", s)


def validate_deck(
    spec: Dict[str, Any],
    paper_extracted: Optional[Dict[str, Any]] = None,
    template_profile: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    errors: List[str] = []
    warnings: List[str] = []

    slides = spec.get("slides") or []
    if not isinstance(slides, list) or len(slides) == 0:
        errors.append("deck_spec must contain at least one slide in 'slides'.")
        return {"status": "FAIL", "errors": errors, "warnings": warnings, "metrics": {}}

    # Load presets if available
    preset_path = Path(__file__).resolve().parent.parent / "references" / "deck_presets.json"
    presets = json.loads(preset_path.read_text(encoding="utf-8")) if preset_path.exists() else {}
    dlim = presets.get("density_limits") or {}
    max_bullets = int(dlim.get("max_bullets_per_slide", 5))
    max_words = int(dlim.get("max_words_per_bullet", 22))
    max_jaccard = float(dlim.get("max_notes_slide_jaccard", 0.62))

    # Pacing / slide count check
    target_n = spec.get("target_slide_count")
    max_n = spec.get("max_slides")
    if target_n and abs(len(slides) - int(target_n)) > 2:
        warnings.append(f"Slide count ({len(slides)}) deviates from target_slide_count ({target_n}).")
    if max_n and len(slides) > int(max_n):
        warnings.append(f"Slide count ({len(slides)}) exceeds max_slides ({max_n}); condense secondary slides.")

    # Known Figure/Table labels & source numeric corpus from extracted paper
    known_figs: Set[str] = set()
    paper_full_text = ""
    if paper_extracted:
        for cap in paper_extracted.get("captions") or []:
            known_figs.add(normalize_fig_label(str(cap.get("label", ""))))
        paper_full_text = "\n".join(str(p.get("text", "")) for p in (paper_extracted.get("pages") or []))

    max_layout_idx = (template_profile.get("layout_count", 0) - 1) if template_profile else None

    sections_seen: Set[str] = set()
    sourced_slides = 0
    notes_present = 0
    high_overlap_slides: List[int] = []
    dense_slides: List[int] = []
    unverified_fig_refs: List[str] = []
    unverified_numbers: List[str] = []
    overclaim_hits: List[str] = []
    evidence_type_warnings: List[str] = []

    for idx, sl in enumerate(slides, start=1):
        snum = sl.get("slide_number", idx)
        sec = str(sl.get("section") or "content").strip().lower()
        sections_seen.add(sec)

        title = str(sl.get("title") or "").strip()
        if not title:
            errors.append(f"Slide {snum} missing required 'title'.")
        elif len(title) > int(dlim.get("max_title_chars", 78)):
            warnings.append(f"Slide {snum} title is long ({len(title)} chars); shorten to crisp action headline.")

        if max_layout_idx is not None and sl.get("layout_index") is not None:
            li = int(sl["layout_index"])
            if li < 0 or li > max_layout_idx:
                errors.append(f"Slide {snum} requests layout_index={li}, but template only has layouts 0..{max_layout_idx}.")

        bullets = list(sl.get("bullets") or [])
        for col_key in ("left_bullets", "right_bullets"):
            if sl.get(col_key):
                bullets.extend(sl[col_key])

        if len(bullets) > max_bullets + (2 if (sl.get("left_bullets") and sl.get("right_bullets")) else 0):
            dense_slides.append(snum)
        for bi, b in enumerate(bullets, start=1):
            btxt = str(b).strip()
            if len(btxt.split()) > max_words or len(btxt) > 140:
                warnings.append(f"Slide {snum} bullet {bi} is too verbose ({len(btxt.split())} words); condense to speakable phrase.")

        # Figure(s) path check (single 'figure' or side-by-side 'figures')
        fig = sl.get("figure")
        figs_list: List[Dict[str, Any]] = []
        if isinstance(fig, dict):
            figs_list.append(fig)
        if isinstance(sl.get("figures"), list):
            figs_list.extend(f for f in sl["figures"] if isinstance(f, dict))
        for fi_obj in figs_list:
            if fi_obj.get("image_path"):
                img_p = Path(str(fi_obj["image_path"]))
                if not img_p.exists():
                    errors.append(f"Slide {snum} references missing figure image: {img_p}")

        # Speaker notes presence & anti-duplication check
        notes_str = flatten_notes(sl.get("speaker_notes"))
        slide_body = " ".join([title, str(sl.get("subtitle") or ""), *(str(b) for b in bullets)])
        if notes_str:
            notes_present += 1
            if sec != "title":
                ov = jaccard_overlap(slide_body, notes_str)
                if ov > max_jaccard:
                    high_overlap_slides.append(snum)
        else:
            warnings.append(f"Slide {snum} has empty speaker_notes; add transition, emphasis & Q&A evidence.")

        # Evidence provenance & figure/table citation cross-check
        refs = sl.get("source_refs") or []
        if refs:
            sourced_slides += 1
        elif sec != "title":
            warnings.append(f"Slide {snum} lacks 'source_refs' tying its claim back to paper page/section/figure.")

        if known_figs:
            cap_blob = " ".join(str(fi_obj.get("caption", "")) for fi_obj in figs_list)
            text_to_scan = slide_body + " " + cap_blob + " " + " ".join(str(r.get("figure_or_table", "")) for r in refs if isinstance(r, dict))
            for m in FIG_REF_RE.finditer(text_to_scan):
                ref_lbl = m.group(1) or m.group(2) or ""
                norm = normalize_fig_label(ref_lbl)
                if norm and norm not in known_figs:
                    unverified_fig_refs.append(f"Slide {snum}: '{ref_lbl}'")

        # Numerical fidelity cross-check, overclaim guard & schematic-as-data guard (non-blocking)
        tbl = sl.get("table") if isinstance(sl.get("table"), dict) else None
        tbl_blob = " ".join(" ".join(str(c) for c in row) for row in (tbl.get("rows") or [])) if tbl else ""
        claim_blob = str(sl.get("claim") or "")
        all_slide_text = f"{slide_body} {claim_blob} {tbl_blob}"
        if paper_full_text and sec != "title":
            for nm in NUM_METRIC_RE.finditer(all_slide_text):
                tok = nm.group(1)
                bare = tok.rstrip("%")
                if tok not in paper_full_text and bare not in paper_full_text:
                    entry = f"Slide {snum}: {tok}"
                    if entry not in unverified_numbers:
                        unverified_numbers.append(entry)
        for om in OVERCLAIM_RE.finditer(all_slide_text):
            hit_txt = om.group(1) or om.group(2) or om.group(0)
            overclaim_hits.append(f"Slide {snum}: '{hit_txt}'")
        if sec in {"results", "experiments", "evaluation"} and figs_list:
            ev_types = {str(f.get("evidence_type") or "").lower() for f in figs_list if f.get("evidence_type")}
            if ev_types == {"schematic"} and not tbl:
                evidence_type_warnings.append(f"Slide {snum} is a '{sec}' slide showing only a 'schematic' figure; verify experimental data is not misrepresented.")

    if dense_slides:
        warnings.append(f"Slides {dense_slides} exceed recommended bullet density (<= {max_bullets} bullets/slide).")
    if high_overlap_slides:
        warnings.append(f"Slides {high_overlap_slides} have speaker notes closely duplicating on-slide text (Jaccard > {max_jaccard}); add transition/emphasis/Q&A notes.")
    if unverified_fig_refs:
        warnings.append(f"Figure/Table citations not found in extracted paper captions: {unverified_fig_refs[:8]}. Verify numbering against actual paper.")
    if unverified_numbers:
        warnings.append(f"Numeric metrics not verbatim in extracted paper text (verify rounding/units): {unverified_numbers[:8]}.")
    if overclaim_hits:
        warnings.append(f"Overclaim phrasing detected (soften to match paper evidence): {overclaim_hits[:6]}.")
    if evidence_type_warnings:
        warnings.extend(evidence_type_warnings[:4])
    if len(slides) >= 6 and not (sections_seen & {"limitations", "limitation", "conclusion", "takeaways", "summary"}):
        warnings.append("Deck appears to omit a Limitations/Conclusion slide; include scope boundaries and honest caveats.")

    status = "FAIL" if errors else ("PASS_WITH_WARNINGS" if warnings else "PASS")
    return {
        "status": status,
        "errors": errors,
        "warnings": warnings,
        "metrics": {
            "slide_count": len(slides),
            "sections": sorted(sections_seen),
            "sourced_slides": sourced_slides,
            "source_coverage": round(sourced_slides / len(slides), 4),
            "notes_coverage": round(notes_present / len(slides), 4),
            "high_overlap_notes_slides": high_overlap_slides,
            "unverified_fig_refs": unverified_fig_refs,
            "unverified_numbers": unverified_numbers,
            "overclaim_hits": overclaim_hits,
        },
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate deck_spec.json before building PPTX.")
    parser.add_argument("--spec", required=True, help="Path to deck_spec.json")
    parser.add_argument("--paper-extracted", default="", help="Optional paper_extracted.json for caption cross-check")
    parser.add_argument("--template-profile", default="", help="Optional template_profile.json for layout bounds check")
    parser.add_argument("--out", default="", help="Optional validation JSON output path")
    parser.add_argument("--strict", action="store_true", help="Exit non-zero on warnings too")
    args = parser.parse_args()

    spec = json.loads(Path(args.spec).read_text(encoding="utf-8-sig"))
    paper = json.loads(Path(args.paper_extracted).read_text(encoding="utf-8-sig")) if args.paper_extracted else None
    tmpl = json.loads(Path(args.template_profile).read_text(encoding="utf-8-sig")) if args.template_profile else None
    report = validate_deck(spec, paper_extracted=paper, template_profile=tmpl)

    if args.out:
        p = Path(args.out)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if report["status"] == "FAIL":
        return 1
    if args.strict and report["status"] == "PASS_WITH_WARNINGS":
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
