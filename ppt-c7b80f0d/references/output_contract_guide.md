# Output Contract & Harbor Verification Guide (Academic PPT)

## Runtime Paths
- Skill installation: `/skills/weekly-skill` (`$SKILL_DIR`)
- Inputs: `/input/case.json`, `/input/task.md`, actual paper PDF(s)/materials, and optional `.pptx` template or starting deck.
- Workspace: `/app/work`
- Final deliverables: `/app/output`

## Mandatory Deliverables
1. **Editable Presentation Source**: Real `.pptx` deck (`/app/output/<deck_name>.pptx`) built on the actual template master/layouts (or edited in place from the starting deck), with selectable native text, editable tables, aspect-ratio-preserved figures, and non-duplicative speaker notes.
2. **Real Rendered Previews**: Exported `.pdf` + per-slide `.png` previews (`/app/output/<deck_name>.pdf`, `/app/output/slides_png/slide_01.png`, ...) via `render_and_audit_pptx.py` + `pptx_audit.json`.
3. **Page-Level Evidence & Edit Records**:
   - `slide_evidence_map.json` (every slide mapped to paper page, section, figure/table number, `evidence_type`, and exact quote)
   - `change_log.json` (when editing an existing starting `.pptx` deck)
4. **Structured `/app/output/result.json`**: Built via `build_result_json.py`, containing exact `case_id`, every key requested in `/input/case.json`'s `output_contract`, verified SHA256 hashes, honest `status` (`completed`/`partial`/`failed`), `sources`, `uncertainties`, and `audit_summary`.

## Scientific & Presentation Integrity
- Never copy-paste paper paragraphs verbatim onto slides; distill into concise speakable bullets + rich non-duplicative speaker notes.
- Never fabricate figure numbers, benchmark scores, units, or author names. Distinguish `experimental_data`, `schematic`, `prior_work`, and `limitation`.
- Never submit binary files inside the Skill package itself; runtime `.pptx`/`.pdf`/`.png` outputs are generated fresh at execution time under `/app/output`.
