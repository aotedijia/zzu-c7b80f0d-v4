# Minimal Paper-to-PPT Example (Illustrative Synthetic Walkthrough Only)

> **Important**: All files in this directory are **synthetic illustrative examples** demonstrating the Skill's CLI interface and end-to-end pipeline. They are **NOT** formal test cases or prepared answers. No binary `.pptx`/`.pdf`/`.png` files are stored in the Skill package.

## Included Files
- `sample_paper.md` — Synthetic mini-paper with Problem, Method (`Fig. 1` schematic), Experimental Results (`Table 1` & `Fig. 2`), and Limitations.
- `sample_deck_spec.json` — 6-slide, 10-minute conference presentation spec with 1-slide-1-claim headlines, explicit `evidence_type`, native table, non-duplicative 3-part speaker notes, and page-level `source_refs`.
- `sample_edit_ops.json` — Source-preserving in-place edit operations for `edit_pptx.py`.
- `sample_output_result_example.json` — Labeled illustrative `result.json` output matching `scripts/build_result_json.py` (stamped `_example_notice`; NOT a formal test result).

## Example CLI Commands

```bash
# 1. Extract paper structure & caption index
python3 scripts/extract_paper_assets.py \
  --file examples/minimal_paper_ppt_example/sample_paper.md \
  --out /tmp/ppt_demo/paper_extracted.json

# 2. Validate deck spec against extracted captions & notes non-duplication
python3 scripts/validate_deck_spec.py \
  --spec examples/minimal_paper_ppt_example/sample_deck_spec.json \
  --paper-extracted /tmp/ppt_demo/paper_extracted.json \
  --out /tmp/ppt_demo/deck_validation.json

# 3. Build editable PPTX + slide_evidence_map.json
python3 scripts/build_deck.py \
  --spec examples/minimal_paper_ppt_example/sample_deck_spec.json \
  --out-pptx /tmp/ppt_demo/demo_talk.pptx \
  --out-evidence /tmp/ppt_demo/slide_evidence_map.json

# 4. Render PDF/PNG (if LibreOffice installed) & run 13-point cross-format PPTX audit
python3 scripts/render_and_audit_pptx.py \
  --pptx /tmp/ppt_demo/demo_talk.pptx \
  --evidence-map /tmp/ppt_demo/slide_evidence_map.json \
  --out-audit /tmp/ppt_demo/pptx_audit.json

# 5. Source-preserving in-place PPTX edit
python3 scripts/edit_pptx.py \
  --input-pptx /tmp/ppt_demo/demo_talk.pptx \
  --ops examples/minimal_paper_ppt_example/sample_edit_ops.json \
  --out-pptx /tmp/ppt_demo/demo_talk_edited.pptx \
  --out-changelog /tmp/ppt_demo/change_log.json
```
