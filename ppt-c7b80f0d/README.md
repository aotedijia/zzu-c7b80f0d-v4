# Paper-to-Academic-PPT Skill (`paper-to-academic-ppt`)

An Agent-callable Skill for transforming primary research papers into **structured, claim-driven, evidence-mapped, template-compliant editable academic presentations (`.pptx`)** with real cropped figures, native tables, non-duplicative speaker notes, source-preserving `.pptx` editing, and LibreOffice PDF/PNG visual auditing.

## Failure-Mode → Deterministic Guard Matrix

| Common Baseline Agent Failure | Deterministic Guard in This Skill | Verifiable Evidence Artifact |
|---|---|---|
| Raw paper paragraphs pasted onto slides; lost narrative or wrong slide budget | 1-slide-1-claim `deck_spec.json` + pacing/density rules (`validate_deck_spec.py`) | `deck_validation.json` |
| Hallucinated `Fig. X` / `Table Y` citations or confusing schematics with experimental data | `extract_paper_assets.py` indexes actual paper captions & crops real figures; `validate_deck_spec.py` cross-checks cited numbers + `evidence_type` | `paper_extracted.json`, `slide_evidence_map.json` |
| Blank `Presentation()` destroying institutional template Slide Masters, footers & theme | `inspect_pptx_template.py` profiles real layouts/placeholders; `build_deck.py --template` builds directly on the target master & strips empty ghost placeholders | `template_profile.json`, `pptx_audit.json` |
| Missing speaker notes or verbatim copy-paste of on-slide bullets | 3-part notes schema (`transition`, `emphasis`, `qa_backup`) + Jaccard overlap check in validator & PPTX auditor | `pptx_audit.json` (`speaker_notes_quality`) |
| Overflowing textboxes, stretched figures, broken CJK/PDF fonts, or unverified renders | Box-dimension-aware bullet fitting, long-title scaling, metric-compatible font resolution (`Calibri→Carlito`, `Arial→Liberation Sans`, CJK `Noto Sans CJK SC`), `add_fitted_picture` aspect lock, LibreOffice PDF + per-slide PNG render + 13-point cross-format audit | `pptx_audit.json` (`shape_bounds_overflow`, `image_aspect_ratio_check`, `pptx_pdf_text_parity`) |

## Script & Resource Inventory (Version, Path, Source, Dependencies, Usage Conditions)

| Path | Version | Source | Runtime Dependencies | Usage Condition |
|---|---|---|---|---|
| `SKILL.md` | 1.2.0 | Original (this Skill) | None | Agent entry point, mode decision matrix & refinement-driven playbook |
| `SUBMISSION.md` | 1.2.0 | Original | None | Required submission overview (好任务 / 好作品 / 好效果) |
| `scripts/env_and_input_probe.py` | 1.0.0 | Original | Python 3.9+ stdlib | Step 0: inspect `/input/case.json`, `task.md`, PDFs, `.pptx` templates, fonts & LibreOffice |
| `scripts/extract_paper_assets.py` | 1.1.0 | Original | `pymupdf` (+ optional `tesseract` OCR) | Step 1a: extract paper text, headings, Fig/Table captions, structured PDF `tables`, embedded & cropped figure PNGs |
| `scripts/inspect_pptx_template.py` | 1.1.0 | Original | `python-pptx` | Step 1b: inspect Slide Masters, `a:clrScheme` theme colors, footer band, layouts, placeholders, fonts & existing slides |
| `scripts/validate_deck_spec.py` | 1.2.0 | Original | Python 3.9+ stdlib | Validate slide count, bullet density, notes non-duplication, EN/ZH caption citations, numeric fidelity, overclaim & schematic-as-data guards |
| `scripts/build_deck.py` | 1.2.0 | Original | `python-pptx`, `Pillow` | Compile `deck_spec.json` reusing native template placeholders (`a:clrScheme` + `a:fontScheme` + metric-compatible fonts + width/height-aware overflow protection + 10-row highlight-preserving tables) + `slide_evidence_map.json` |
| `scripts/edit_pptx.py` | 1.2.0 | Original | `python-pptx`, `Pillow` | Source-preserving in-place `.pptx` editor (10 ops incl. 4:3/16:9-safe `add_image`, footer-safe `insert_slide`, `GroupShape` & run-level table `replace_text`, auto CJK fonts) |
| `scripts/render_and_audit_pptx.py` | 1.2.0 | Original | `python-pptx`, `Pillow`, `numpy`, `pymupdf` + `soffice`/`libreoffice` | Render `.pptx` → PDF + per-slide PNGs and run 13-point cross-format structural/visual audit (`pptx_pdf_text_parity`, `template_master_and_evidence_typing`) |
| `scripts/build_result_json.py` | 1.0.0 | Original | Python 3.9+ stdlib | Verify artifacts (SHA256) & assemble Harbor contract-safe `result.json` |
| `references/academic_deck_grammar.md` | 1.0.0 | Original | None | 1-slide-1-claim rewriting, evidence types, density limits & non-duplicative notes standard |
| `references/deck_presets.json` | 1.0.0 | Original | None | 5/10/15/25/30-min talk pacing presets, typography floors & CJK fallback fonts |
| `references/deck_spec_template.json` | 1.0.0 | Original | None | Reusable blank starter template for `deck_spec.json` |
| `references/output_contract_guide.md` | 1.0.0 | Original | None | Harbor runtime & output contract reference |
| `references/troubleshooting.md` | 1.0.0 | Original | None | Deterministic handling for 7 paper-to-PPT failure modes |
| `examples/minimal_paper_ppt_example/*` | 1.2.0 | Original (synthetic only) | Same as above | Illustrative walkthrough & labeled `sample_output_result_example.json` (NOT formal test outputs) |
| `tests/run_self_test.py` | 1.2.0 | Original | `python-pptx`, `Pillow`, `numpy`, `pymupdf` | Automated verification suite (native placeholder reuse, 4:3/16:9 safety, 10-row tables, EN/ZH guards, 13-point audit & CLI parity) |

## Installation & Font Setup (Outside Preconfigured Harbor Containers)

```bash
pip install python-pptx pymupdf pillow numpy
sudo apt-get update && sudo apt-get install -y \
  libreoffice-impress poppler-utils tesseract-ocr \
  fonts-liberation fonts-dejavu fonts-noto-cjk
```

## Quick Verification

```bash
python3 tests/run_self_test.py
```

See [examples/minimal_paper_ppt_example/README.md](examples/minimal_paper_ppt_example/README.md) for a minimal synthetic walkthrough.

## Scope & Limitations

- **In scope**: Paper-to-academic-PPT narrative structuring, figure/table caption indexing & cropping, institutional `.pptx` template master/layout preservation, native editable tables, non-duplicative speaker notes, page-level evidence mapping, source-preserving `.pptx` editing, and LibreOffice PDF/PNG rendering audit.
- **Out of scope**: Independent statistical re-analysis of raw paper datasets, original scientific figure redesign from scratch, and full manuscript copyediting.
