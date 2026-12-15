# Academic Paper-to-PPT Narrative, Evidence & Template Grammar

## 1. Narrative Rewriting (One Slide = One Verifiable Claim)

Never slice paper paragraphs chronologically onto slides. Restructure the paper into a speakable argument arc:
1. **Title Slide (`section: "title"`)**: Paper title, authors, venue/date (verbatim from paper — never invent venues), and presenter/context.
2. **Problem & Research Gap (`section: "problem"`)**: Why does this problem matter? What specific failure of prior work motivates this paper? Tag prior work clearly (`evidence_type: "prior_work"`).
3. **Core Idea & Method (`section: "method"`)**: Key conceptual breakthrough + system/experimental workflow. Clearly label architectural/conceptual diagrams as `evidence_type: "schematic"` — NEVER present a schematic as experimental data.
4. **Experimental Setup (`section: "setup"`)**: Datasets, benchmarks, biological models, controls, sample sizes (`n`), and key evaluation metrics with exact units.
5. **Core Quantitative Results (`section: "results"`)**: 1–3 claim-driven slides pairing exact numbers/tables or cropped real paper figures (`Fig. N`, `Table M`) with concise takeaways (`evidence_type: "experimental_data"`).
6. **Ablation / Mechanism Analysis (`section: "ablation"`)**: Why does the method work? Sensitivity, error analysis, or mechanistic validation.
7. **Limitations & Takeaways (`section: "limitations"` / `"conclusion"`)**: Honest boundaries, failure regimes, untested conditions (`evidence_type: "limitation"`), and concrete takeaways.

## 2. Information Density & Anti-Overflow Rules

- **Action-Title Rule**: Slide titles should state the slide's claim (≤ 12 English words or ≤ 26 Chinese characters), not vague labels like "Results 2".
- **Bullet Discipline**: At most **3–5 bullets per slide**; each bullet **≤ 18 English words or ≤ 32 Chinese characters**. Move full sentences, derivations, and caveats into `speaker_notes`.
- **Visual Breathing Room**: Keep ≥ 25% whitespace. Never squeeze huge tables (> 6 columns or > 7 rows) onto one slide — extract the key comparison rows and note `"Excerpt from Table N (full table in paper p. X)"`.

## 3. Non-Duplicative Speaker Notes Formula

Speaker notes MUST add speaking value rather than repeating on-slide bullets (`notes_overlap_ratio` audited by `validate_deck_spec.py` & `render_and_audit_pptx.py`):
- **Transition**: 1 sentence bridging from the previous slide's claim.
- **Oral Emphasis**: What to point at on the figure/table and why it matters quantitatively.
- **Q&A Backup Evidence**: Exact experimental conditions, control comparisons, sample sizes, or caveats if asked by reviewers/audience.

## 4. Template Master & Cross-Machine Font Discipline

- When `/input/` provides a `.pptx` template, ALWAYS run `inspect_pptx_template.py` first and pass `--template /input/<template.pptx>` to `build_deck.py` so the Slide Master, Slide Layouts, theme colors, footers, and slide numbers are preserved intact.
- Use standard cross-platform fonts (`Arial`, `Helvetica`, `Liberation Sans`, `DejaVu Sans`, `Noto Sans CJK SC`) so LibreOffice PDF export and cross-machine PowerPoint playback never reflow or drop glyphs.
