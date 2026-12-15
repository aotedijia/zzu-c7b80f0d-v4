---
name: paper-to-academic-ppt
description: Convert primary research papers (PDF/Markdown/tables) into structured, claim-driven, editable academic presentations (.pptx) preserving institutional Slide Masters/layouts/native placeholders/a:clrScheme/a:fontScheme/footers, metric-compatible cross-platform fonts, real cropped paper figures, native editable tables, non-duplicative speaker notes, numerical fidelity & evidence-type checks, page-level evidence mapping (slide_evidence_map.json), source-preserving PPTX editing, and LibreOffice PDF/PNG rendering with 13-point cross-format auditing.
---

# Paper-to-Academic-PPT Skill (`paper-to-academic-ppt`)

Transform real research papers and institutional `.pptx` templates (or starting decks) into **narrative-driven, evidence-traceable, template-compliant, editable academic presentations** with verified PDF/PNG slide previews.

## Core Scientific & Presentation Integrity Rules (Mandatory)

1. **Read actual input files first — never invent facts, figures, or venues.** Always extract `/input/case.json`, `/input/task.md`, actual paper PDF(s), and any `.pptx` template/starting deck before outlining slides. Never fabricate figure numbers, benchmark numbers, authors, or citations.
2. **Rewrite into a speakable 1-slide-1-claim narrative — never paste raw paragraphs.** Structure slides along **Title → Research Problem/Gap → Core Idea/Method → Setup → Core Quantitative Results → Ablation/Analysis → Limitations & Takeaways**, strictly respecting the requested audience, talk duration, and slide count limit.
3. **Distinguish evidence types & preserve exact paper citations.** Tag every slide's `source_refs` (`file`, `page`, `section`, `figure_or_table`, `evidence_type`: `experimental_data` | `schematic` | `prior_work` | `method` | `limitation`, `quote`). Never present a conceptual schematic as experimental data or attribute prior-work baselines to the paper's own method.
4. **Embed real cropped paper figures & native editable tables.** Extract embedded figures or crop vector figures at ≥ 180 DPI via `extract_paper_assets.py`; insert them via `build_deck.py` with exact aspect-ratio preservation (zero stretching).
5. **Preserve actual `.pptx` template Slide Masters, Layouts, native placeholders, theme & footers.** Always run `inspect_pptx_template.py` on `/input/<template.pptx>` and pass `--template` to `build_deck.py` (which reuses native `TITLE`, `BODY`, and `Two Content` placeholders, inherits `a:clrScheme` + `a:fontScheme`, maps unavailable proprietary fonts to metric-compatible Linux equivalents, and clamps content above template footers) — or edit a starting deck in place via `edit_pptx.py`.
6. **Generate distinct, non-duplicative speaker notes.** Every slide's `speaker_notes` must cover **Transition + Oral Emphasis + Q&A Evidence** — never copy-paste the on-slide bullets (`validate_deck_spec.py` & `render_and_audit_pptx.py` audit Jaccard overlap).
7. **Build early, then refine using audit metrics (and visual previews when available) (64 requests / 900s).** Produce a complete first pass early (`.pptx` + `.pdf` + slide `.png` previews + `slide_evidence_map.json` + `result.json`), inspect `pptx_audit.json` (bounds, crop-aware aspect ratio, WCAG contrast, text parity, notes duplication) **and** inspect rendered slide PNGs (`slides_png/slide_XX.png`) if your runtime supports image viewing, then refine any dense bullets, cropped figures, numeric/citation mismatches, or flat speaker notes before finalizing.

## Quick Mode Decision Table

| Case Requirement | Primary Pipeline | Key Deliverables |
|---|---|---|
| **A. Paper → New Deck Using Template `.pptx`** | `extract_paper_assets.py` + `inspect_pptx_template.py` → `validate_deck_spec.py` → `build_deck.py --template` → `render_and_audit_pptx.py` | `<deck>.pptx`, `<deck>.pdf`, `slides_png/*.png`, `slide_evidence_map.json`, `pptx_audit.json` |
| **B. Paper → New Deck (No Template Provided)** | `extract_paper_assets.py` → `validate_deck_spec.py` → `build_deck.py` → `render_and_audit_pptx.py` | `<deck>.pptx`, `<deck>.pdf`, `slides_png/*.png`, `slide_evidence_map.json`, `pptx_audit.json` |
| **C. Revise / Edit Starting `.pptx` Deck In Place** | `inspect_pptx_template.py` → `edit_pptx.py` → `render_and_audit_pptx.py` | `<edited>.pptx`, `<edited>.pdf`, `slides_png/*.png`, `change_log.json`, `pptx_audit.json` |

## Skill Paths

```bash
SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
```

Workspace: `/app/work`. Final deliverables: `/app/output`.

---

## Step-by-Step Execution Playbook

### Step 0: Probe Environment, Input Contract, Fonts & LibreOffice

```bash
python3 "$SKILL_DIR/scripts/env_and_input_probe.py" \
  --input-dir /input \
  --work-dir /app/work \
  --output-dir /app/output \
  --out /app/work/probe_report.json
```

Read `case_id`, `output_contract`, required output filenames, audience/time/slide-count constraints, paper PDF(s), `.pptx` template/starting deck, installed fonts, and LibreOffice availability.

### Step 1: Extract Paper Content, Captions & Figures + Inspect Template `.pptx`

```bash
# 1a. Extract paper text, section headings, Figure/Table captions, embedded images & page PNGs
python3 "$SKILL_DIR/scripts/extract_paper_assets.py" \
  --file /input/<paper.pdf> \
  --render-pages-dir /app/work/pdf_pages \
  --extract-images-dir /app/work/extracted_figures \
  --out /app/work/paper_extracted.json

# (Optional: crop vector figures or equations from specific PDF pages using 0..1 normalized boxes)
# python3 "$SKILL_DIR/scripts/extract_paper_assets.py" \
#   --file /input/<paper.pdf> \
#   --extract-images-dir /app/work/extracted_figures \
#   --crop-box "4:0.08,0.10,0.92,0.52:fig2_results.png" \
#   --out /app/work/paper_crops.json

# 1b. Inspect actual .pptx template or starting deck (if present in /input)
python3 "$SKILL_DIR/scripts/inspect_pptx_template.py" \
  --pptx /input/<template_or_deck.pptx> \
  --out /app/work/template_profile.json
```

### Step 2: Build New Deck (Mode A/B) or Edit Starting Deck (Mode C)

#### Mode A/B: Build Editable Academic PPTX from `deck_spec.json`

1. **Author `/app/work/deck_spec.json`** following [academic_deck_grammar.md](references/academic_deck_grammar.md) and [deck_spec_template.json](references/deck_spec_template.json):
   - Set exact `case_id`, `audience`, `duration_minutes`, `target_slide_count`, and `sources`.
   - For each slide in `slides[]`: `slide_number`, `section`, `layout_type` (`title`, `content`, `two_column`, `figure_focus`, `table_slide`, `comparison`, `summary_limitations`), `layout_index` (matching `template_profile.json` when using a template), concise action `title` (state the slide's verifiable claim directly in the headline), `claim` (recorded in `slide_evidence_map.json`; templated slides reuse native template body/two-column placeholders cleanly without stamping extra boxes), ≤ 5 concise `bullets` (or `left_bullets`/`right_bullets`), optional single `figure` (`image_path`, `caption`, `evidence_type`) OR side-by-side multi-figure `figures: [...]` (2–3 panels), optional native `table` (`headers`, `rows`, `highlight_row`), 3-part `speaker_notes` (`transition`, `emphasis`, `qa_backup`), and `source_refs[]`. (`build_deck.py` automatically inherits `a:clrScheme` + `a:fontScheme`, fits narrow columns without overflow, enforces WCAG header contrast, avoids template footers, and preserves `highlight_row` on large tables.)

2. **Validate Slide Plan Against Paper Captions, Numeric Fidelity, Evidence Types, Notes Non-Duplication & Template Bounds**:

```bash
python3 "$SKILL_DIR/scripts/validate_deck_spec.py" \
  --spec /app/work/deck_spec.json \
  --paper-extracted /app/work/paper_extracted.json \
  --template-profile /app/work/template_profile.json \
  --out /app/work/deck_validation.json
```

(Omit `--template-profile` if no template was provided. Non-fatal density/notes/citation warnings print without blocking execution.)

3. **Build Editable `.pptx` + Page-Level `slide_evidence_map.json`**:

```bash
python3 "$SKILL_DIR/scripts/build_deck.py" \
  --spec /app/work/deck_spec.json \
  --template /input/<template.pptx> \
  --out-pptx /app/output/<presentation>.pptx \
  --out-evidence /app/output/slide_evidence_map.json
```

(Omit `--template` when no template `.pptx` is provided in `/input`.)

#### Mode C: Source-Preserving In-Place Edit on Starting `.pptx` Deck

Apply atomic operations (`update_title`, `update_bullets`, `replace_text` incl. `GroupShape` & formatting-preserving table cells, `update_notes`, `replace_image`, `add_image`, `insert_slide`, `add_citation_strip`, `delete_slide`, `reorder_slides`) preserving Slide Masters, theme, CJK fonts, and untouched slides:

```bash
python3 "$SKILL_DIR/scripts/edit_pptx.py" \
  --input-pptx /input/<starting_deck.pptx> \
  --ops /app/work/edit_ops.json \
  --out-pptx /app/output/<revised_presentation>.pptx \
  --out-changelog /app/output/change_log.json
```

### Step 3: Render Real PDF/PNG Slide Previews & Run 13-Point Cross-Format PPTX Audit

```bash
python3 "$SKILL_DIR/scripts/render_and_audit_pptx.py" \
  --pptx /app/output/<presentation>.pptx \
  --out-pdf /app/output/<presentation>.pdf \
  --out-png-dir /app/output/slides_png \
  --evidence-map /app/output/slide_evidence_map.json \
  --dpi 150 \
  --out-audit /app/output/pptx_audit.json
```

Inspect `pptx_audit.json` (and rendered `slides_png/*.png` when image viewing is available) to verify zero out-of-bounds shapes, zero distorted figures, WCAG-compliant text contrast, zero ghost placeholders, high `pptx_pdf_text_parity` (no dropped glyphs on PDF export), distinct speaker notes, and exact slide count; refine any rough slides and re-run Step 3.

### Step 4: Assemble Contract-Verified `/app/output/result.json`

```bash
python3 "$SKILL_DIR/scripts/build_result_json.py" \
  --case-json /input/case.json \
  --status completed \
  --summary "<concise factual summary of deck structure, template preservation, evidence mapping & render audit>" \
  --editable-source /app/output/<presentation>.pptx \
  --export-file /app/output/<presentation>.pdf \
  --evidence-map-json /app/output/slide_evidence_map.json \
  --audit-json /app/output/pptx_audit.json \
  --out /app/output/result.json
```

## References

- [references/academic_deck_grammar.md](references/academic_deck_grammar.md) — 1-slide-1-claim rewriting, evidence-type rules, density limits & non-duplicative notes formula.
- [references/deck_presets.json](references/deck_presets.json) — 5/10/15/25/30-min talk pacing presets, typography floors & CJK fallback fonts.
- [references/deck_spec_template.json](references/deck_spec_template.json) — Reusable blank starter template for `deck_spec.json`.
- [references/output_contract_guide.md](references/output_contract_guide.md) — Harbor runtime & output contract reference.
- [references/troubleshooting.md](references/troubleshooting.md) — Deterministic handling for 7 paper-to-PPT failure modes.
- [examples/minimal_paper_ppt_example/README.md](examples/minimal_paper_ppt_example/README.md) — Synthetic illustrative walkthrough with labeled example output.
