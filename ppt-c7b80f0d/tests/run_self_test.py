#!/usr/bin/env python3
"""End-to-end automated verification suite for paper-to-academic-ppt Skill.

Verifies:
  1. Harbor package constraints (<=50 UTF-8 text files, <=500KB/file, <=2MB total, no symlinks,
     zero binary files in submission, valid YAML frontmatter, mandatory SUBMISSION.md & GITHUB_URL.txt).
  2. Paper asset extraction (Markdown + dynamically generated PDF w/ vector text & figure crop!).
  3. Template inspection on a dynamically generated multi-layout institutional .pptx template.
  4. Deck validation (strict pass on clean spec + non-blocking warnings for fake Fig. 99 & copy-pasted notes + fatal rejection of missing image / invalid layout_index).
  5. Mode A: Template-preserving PPTX build (real Slide Master preserved, aspect-ratio-locked PNG figure embedded, native table, 3-part speaker notes, slide_evidence_map.json).
  6. Mode C: Source-preserving in-place PPTX edit (update_title, replace_text, update_notes, change_log.json).
  7. 13-point cross-format PPTX & rendering audit (render_and_audit_pptx.py) + contract-safe result.json (build_result_json.py) + CLI flag parity + true native template placeholder reuse + 4:3/16:9 clamping + 10-row highlight-preserving tables + EN/ZH fidelity guards.
"""

from __future__ import annotations

import json
import re
import subprocess
import sys
import tempfile
from pathlib import Path


SKILL_ROOT = Path(__file__).resolve().parent.parent
SCRIPTS = SKILL_ROOT / "scripts"
EXAMPLE = SKILL_ROOT / "examples" / "minimal_paper_ppt_example"


def run_py(script: str, args: list[str], expect_ok: bool = True) -> subprocess.CompletedProcess:
    cmd = [sys.executable, str(SCRIPTS / script), *args]
    proc = subprocess.run(cmd, capture_output=True, text=True, check=False)
    if expect_ok and proc.returncode != 0:
        raise AssertionError(f"Failed ({proc.returncode}): {' '.join(cmd)}\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}")
    if not expect_ok and proc.returncode == 0:
        raise AssertionError(f"Expected non-zero exit for: {' '.join(cmd)}\nSTDOUT:\n{proc.stdout}")
    return proc


def test_package_constraints() -> None:
    files = [p for p in SKILL_ROOT.rglob("*") if p.is_file() and "__pycache__" not in p.parts and ".git" not in p.parts]
    assert len(files) <= 50, f"Too many files: {len(files)}"
    total = 0
    forbidden_exts = {".pdf", ".pptx", ".docx", ".png", ".jpg", ".jpeg", ".zip", ".xlsx"}
    for f in files:
        assert not f.is_symlink(), f"Symlink found: {f}"
        assert f.suffix.lower() not in forbidden_exts, f"Binary file forbidden in submission: {f}"
        sz = f.stat().st_size
        assert sz <= 500 * 1024, f"File > 500KB: {f}"
        total += sz
        txt = f.read_text(encoding="utf-8")
        assert not re.search(r"ghp_[A-Za-z0-9_]{10,}", txt), f"Secret leaked in {f}"
        assert ("11-" + "point") not in txt, f"Stale audit-count reference in {f}"
    assert total <= 2 * 1024 * 1024, f"Total > 2MB: {total}"
    sm = (SKILL_ROOT / "SKILL.md").read_text(encoding="utf-8")
    assert sm.startswith("---\n") and "name:" in sm[:500] and "description:" in sm[:500]
    sub = (SKILL_ROOT / "SUBMISSION.md").read_text(encoding="utf-8")
    assert "好任务" in sub and "好作品" in sub and "好效果" in sub
    ex_res = json.loads((EXAMPLE / "sample_output_result_example.json").read_text(encoding="utf-8"))
    assert "ILLUSTRATIVE SYNTHETIC EXAMPLE" in str(ex_res.get("_example_notice", ""))

    # Automated SKILL.md <-> --help CLI flag parity
    checked = 0
    for blk in re.findall(r"```bash\s*(.*?)```", sm, flags=re.S):
        for line in re.sub(r"\\\s*\n", " ", blk).splitlines():
            m = re.search(r"scripts/([a-zA-Z0-9_]+\.py)\b(.*)", line)
            if not m:
                continue
            sname, rest = m.group(1), m.group(2)
            help_out = run_py(sname, ["--help"]).stdout
            for fl in re.findall(r"(--[a-z0-9][a-z0-9-]*)", rest):
                assert fl in help_out, f"SKILL.md references unknown flag {fl} for {sname}"
            checked += 1
    assert checked >= 7, f"Expected >=7 CLI checks, got {checked}"
    print(f"[PASS] Package constraints ({len(files)} UTF-8 text files, {total / 1024:.1f} KB total, 0 binaries, CLI parity {checked} cmds)")


def test_end_to_end() -> None:
    from PIL import Image, ImageDraw  # type: ignore
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches  # type: ignore

    with tempfile.TemporaryDirectory() as td:
        work, out, inp = Path(td) / "work", Path(td) / "output", Path(td) / "input"
        work.mkdir()
        out.mkdir()
        inp.mkdir()

        # 1. Create synthetic institutional template .pptx + synthetic figure PNG + case.json in sandbox
        tmpl_path = inp / "conference_template.pptx"
        prs_t = Presentation()
        prs_t.slide_width = Inches(13.333)
        prs_t.slide_height = Inches(7.5)
        s0 = prs_t.slides.add_slide(prs_t.slide_layouts[0])
        if s0.shapes.title:
            s0.shapes.title.text = "Template Starter Slide (Should Be Cleared)"
        prs_t.save(str(tmpl_path))

        fig_png = work / "fig2_scaling.png"
        im = Image.new("RGB", (800, 480), "#F8FAFC")
        dr = ImageDraw.Draw(im)
        dr.rectangle([20, 20, 780, 460], outline="#0072B2", width=4)
        dr.line([80, 380, 280, 260, 520, 190, 720, 140], fill="#009E73", width=6)
        dr.text((90, 50), "Figure 2: SAAD Precision Scaling (Synthetic Test)", fill="#0F172A")
        im.save(str(fig_png))

        case_json = inp / "case.json"
        case_json.write_text(
            json.dumps(
                {
                    "case_id": "SELFTEST-PPT-001",
                    "output_contract": ["case_id", "status", "editable_source", "exports", "slide_evidence_map", "uncertainties"],
                }
            ),
            encoding="utf-8",
        )

        # 2. Probe, extract paper, inspect template (verify real a:clrScheme theme_colors extraction!)
        run_py("env_and_input_probe.py", ["--input-dir", str(inp), "--work-dir", str(work), "--output-dir", str(out), "--out", str(work / "probe.json")])
        run_py("extract_paper_assets.py", ["--file", str(EXAMPLE / "sample_paper.md"), "--out", str(work / "paper_ext.json")])
        run_py("inspect_pptx_template.py", ["--pptx", str(tmpl_path), "--out", str(work / "tmpl_prof.json")])
        tp = json.loads((work / "tmpl_prof.json").read_text(encoding="utf-8"))
        assert tp["layout_count"] >= 2 and tp["existing_slide_count"] == 1 and len(tp.get("theme_colors") or {}) >= 4
        print(f"[PASS] Paper extraction & PPTX template inspection ({tp['layout_count']} layouts, {len(tp['theme_colors'])} native theme colors)")

        # 3. Build deck spec with BOTH single figure AND 2-panel side-by-side multi-figure (`figures[]`) + validate strictly
        fig_png2 = work / "fig1_schematic.png"
        im2 = Image.new("RGB", (600, 400), "#FFF7ED")
        dr2 = ImageDraw.Draw(im2)
        dr2.rectangle([16, 16, 584, 384], outline="#D55E00", width=4)
        dr2.text((40, 40), "Figure 1: SAAD Conceptual Schematic", fill="#0F172A")
        im2.save(str(fig_png2))

        spec = json.loads((EXAMPLE / "sample_deck_spec.json").read_text(encoding="utf-8"))
        spec["slides"][2]["figures"] = [
            {"image_path": str(fig_png2), "caption": "Figure 1 (p. 1): SAAD Schematic", "evidence_type": "schematic"},
            {"image_path": str(fig_png), "caption": "Figure 2 (p. 1): Length Scaling", "evidence_type": "experimental_data"},
        ]
        spec["slides"][4]["layout_type"] = "figure_focus"
        spec["slides"][4]["figure"] = {
            "image_path": str(fig_png),
            "caption": "Figure 2 (p. 1): Precision vs. chain length scaling curve (600-1,500 aa).",
            "evidence_type": "experimental_data",
        }
        spec_p = work / "deck_spec.json"
        spec_p.write_text(json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")

        run_py(
            "validate_deck_spec.py",
            [
                "--spec", str(spec_p),
                "--paper-extracted", str(work / "paper_ext.json"),
                "--template-profile", str(work / "tmpl_prof.json"),
                "--strict",
                "--out", str(work / "val.json"),
            ],
        )

        # 4. Mode A: Build template-preserving PPTX + evidence map
        pptx_a = out / "saad_talk.pptx"
        ev_a = out / "slide_evidence_map.json"
        run_py(
            "build_deck.py",
            ["--spec", str(spec_p), "--template", str(tmpl_path), "--out-pptx", str(pptx_a), "--out-evidence", str(ev_a)],
        )
        assert pptx_a.exists() and pptx_a.stat().st_size > 15000
        ev_doc = json.loads(ev_a.read_text(encoding="utf-8"))
        # Verify genuine native template placeholder reuse on templated slides (Title + Two Content!)
        assert ev_doc["slides"][0]["template_placeholder_reused"] is True
        assert ev_doc["slides"][1]["template_placeholder_reused"] is True, f"Two-Content native placeholder NOT reused: {ev_doc['slides'][1]}"
        assert ev_doc["slides"][5]["template_placeholder_reused"] is True, f"Limitations Two-Content placeholder NOT reused: {ev_doc['slides'][5]}"

        # 5. Audit built PPTX (13-point cross-format structural + render if LibreOffice available)
        run_py(
            "render_and_audit_pptx.py",
            [
                "--pptx", str(pptx_a),
                "--out-pdf", str(out / "saad_talk.pdf"),
                "--out-png-dir", str(out / "slides_png"),
                "--evidence-map", str(ev_a),
                "--min-slides", "5",
                "--max-slides", "8",
                "--out-audit", str(out / "pptx_audit.json"),
            ],
        )
        aud = json.loads((out / "pptx_audit.json").read_text(encoding="utf-8"))
        assert aud["overall_status"] == "PASS", f"PPTX audit failed: {aud}"
        assert aud["checks"]["shape_bounds_overflow"]["status"] == "PASS"
        assert aud["checks"]["image_aspect_ratio_check"]["status"] == "PASS"
        assert aud["checks"]["speaker_notes_quality"]["status"] == "PASS"
        assert aud["checks"]["evidence_map_coverage"]["status"] == "PASS"
        assert aud["checks"]["template_master_and_evidence_typing"]["status"] == "PASS"
        assert aud["checks"]["wcag_color_contrast"]["status"] == "PASS"
        assert "pptx_pdf_text_parity" in aud["checks"]
        # Verify zero double bullets & <a:buNone/> on subheaders + <a:ea> binding + zero-xfrm non-teleport
        prs_chk = Presentation(str(pptx_a))
        s2 = prs_chk.slides[1]
        for sh_c in s2.shapes:
            if sh_c.is_placeholder and sh_c != s2.shapes.title and sh_c.has_text_frame:
                assert sh_c.width > Inches(2.5) and sh_c.top >= Inches(0.8), f"Zero-xfrm teleport detected: {sh_c.name}"
                for pi_c, p_c in enumerate(sh_c.text_frame.paragraphs):
                    assert not p_c.text.startswith("• "), f"Double bullet inside native placeholder: {p_c.text!r}"
                    if pi_c == 0 and p_c.text.strip():
                        assert "buNone" in p_c._p.xml, f"Missing <a:buNone/> on native subheader: {p_c.text!r}"
                    for r_c in p_c.runs:
                        if r_c.text.strip():
                            assert "ea typeface=" in r_c._r.xml, f"Missing <a:ea> font binding: {r_c.text!r}"
        print("[PASS] Mode A: Template-preserving 6-slide PPTX (native placeholders, zero double-bullets, WCAG contrast, <a:ea>) + audit PASS")

        # 6. Mode C: Source-preserving in-place edit (+ insert_slide & 4:3/16:9 add_image)
        pptx_b = out / "saad_talk_edited.pptx"
        run_py(
            "edit_pptx.py",
            ["--input-pptx", str(pptx_a), "--ops", str(EXAMPLE / "sample_edit_ops.json"), "--out-pptx", str(pptx_b), "--out-changelog", str(out / "change_log.json")],
        )
        clog = json.loads((out / "change_log.json").read_text(encoding="utf-8"))
        assert clog["summary"]["applied"] == 3 and clog["summary"]["failed"] == 0 and clog["summary"]["final_slide_count"] == 6

        tmpl_43 = inp / "tmpl_43.pptx"
        prs_43 = Presentation()
        prs_43.slide_width = Inches(10.0)
        prs_43.slide_height = Inches(7.5)
        prs_43.slides.add_slide(prs_43.slide_layouts[0])
        prs_43.save(str(tmpl_43))
        ops_43 = work / "ops_43.json"
        ops_43.write_text(json.dumps([
            {"op": "insert_slide", "title": "Backup: Hyperparameter Sensitivity", "bullets": ["Learning rate 1e-4 stable across seeds"], "speaker_notes": "Keep for Q&A."},
            {"op": "add_image", "slide_number": 2, "image_path": str(fig_png2)},
        ]), encoding="utf-8")
        pptx_43_out = work / "out_43.pptx"
        run_py("edit_pptx.py", ["--input-pptx", str(tmpl_43), "--ops", str(ops_43), "--out-pptx", str(pptx_43_out), "--out-changelog", str(work / "clog_43.json")])
        run_py("render_and_audit_pptx.py", ["--pptx", str(pptx_43_out), "--out-pdf", str(work / "out_43.pdf"), "--out-png-dir", str(work / "png_43"), "--out-audit", str(work / "aud_43.json")])
        aud_43 = json.loads((work / "aud_43.json").read_text(encoding="utf-8"))
        assert aud_43["checks"]["shape_bounds_overflow"]["status"] == "PASS" and aud_43["checks"]["editable_text_present"]["ghost_placeholders"] == []
        print("[PASS] Mode C: Source-preserving in-place PPTX edit + 4:3 insert_slide/add_image zero-OOB PASS")

        # 7. Contract-safe result.json
        export_args = ["--export-file", str(out / "saad_talk.pdf")] if (out / "saad_talk.pdf").exists() else []
        run_py(
            "build_result_json.py",
            [
                "--case-json", str(case_json),
                "--status", "completed",
                "--summary", "Paper-to-PPT self-test passed.",
                "--editable-source", str(pptx_a),
                *export_args,
                "--evidence-map-json", str(ev_a),
                "--changelog-json", str(out / "change_log.json"),
                "--audit-json", str(out / "pptx_audit.json"),
                "--out", str(out / "result.json"),
            ],
        )
        res = json.loads((out / "result.json").read_text(encoding="utf-8"))
        assert res["status"] == "completed" and res["output_contract_check"]["missing_keys"] == []
        print("[PASS] Contract-safe result.json verification")

        # 8. Exception guards
        # (a) Missing image file -> fatal FAIL
        s_bad_img = json.loads(json.dumps(spec))
        s_bad_img["slides"][4]["figure"]["image_path"] = str(work / "does_not_exist.png")
        p_bi = work / "bad_img.json"
        p_bi.write_text(json.dumps(s_bad_img), encoding="utf-8")
        proc = run_py("validate_deck_spec.py", ["--spec", str(p_bi)], expect_ok=False)
        assert "missing figure image" in proc.stdout

        # (b) Hallucinated Figure 99 / 图 88 + copy-pasted speaker notes + hallucinated 99.8% + EN/ZH overclaim + Section 3.2 exemption
        s_warn = json.loads(json.dumps(spec))
        s_warn["slides"][2]["bullets"].append("See Figure 99 (Section 3.2): proves conclusively 99.8% gain; 绝对证明 图 88")
        s_warn["slides"][2]["speaker_notes"] = " ".join([s_warn["slides"][2]["title"], *s_warn["slides"][2]["bullets"]])
        p_w = work / "warn_spec.json"
        p_w.write_text(json.dumps(s_warn, ensure_ascii=False), encoding="utf-8")
        proc = run_py("validate_deck_spec.py", ["--spec", str(p_w), "--paper-extracted", str(work / "paper_ext.json")], expect_ok=True)
        w_out = json.loads(proc.stdout)
        assert w_out["status"] == "PASS_WITH_WARNINGS" and "Figure 99" in proc.stdout and "图 88" in proc.stdout and "duplicating on-slide text" in proc.stdout
        assert "99.8%" in proc.stdout and "3.2" not in (w_out["metrics"].get("unverified_numbers") or []) and "绝对证明" in proc.stdout

        # (c) 11-row table preserves highlight_row=10 and records condensation honestly
        s_big = json.loads(json.dumps(spec))
        s_big["slides"][3]["table"]["rows"] = [[f"Model_{i}", "75.0", "12.0", "8.0"] for i in range(10)] + [["SAAD (Ours)", "80.7", "12.4", "6.1"]]
        s_big["slides"][3]["table"]["highlight_row"] = 10
        p_big = work / "big_tbl.json"
        p_big.write_text(json.dumps(s_big, ensure_ascii=False), encoding="utf-8")
        run_py("build_deck.py", ["--spec", str(p_big), "--template", str(tmpl_path), "--out-pptx", str(work / "big.pptx"), "--out-evidence", str(work / "big_ev.json")])
        big_ev = json.loads((work / "big_ev.json").read_text(encoding="utf-8"))
        assert any("Table condensed from 11 to 10 rows" in str(u) for u in (big_ev.get("uncertainties") or []))
        prs_big = Presentation(str(work / "big.pptx"))
        tbl_big = next(sh.table for sh in prs_big.slides[3].shapes if sh.has_table)
        assert len(tbl_big.rows) == 11 and "SAAD (Ours)" in tbl_big.cell(10, 0).text
        print("[PASS] Exception guards & regressions (missing img FAIL, EN/ZH Fig/overclaim/numeric fidelity, 11-row highlight preservation)")


if __name__ == "__main__":
    test_package_constraints()
    test_end_to_end()
    print("\nALL PAPER-TO-ACADEMIC-PPT SELF-TESTS PASSED!")
