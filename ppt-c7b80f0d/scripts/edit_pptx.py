#!/usr/bin/env python3
"""Source-preserving in-place PPTX editor for starting decks & post-review revisions.

Preserves Slide Masters, Slide Layouts, theme styling, and untouched slides/shapes while
applying atomic edits and generating a verifiable change_log.json.

Supported operations:
  update_title, update_bullets, replace_text, update_notes, replace_image,
  add_image, insert_slide, add_citation_strip, delete_slide, reorder_slides.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import subprocess
from pathlib import Path
from typing import Any, Dict, List


def has_cjk(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" for ch in text)


def pick_font(text_blob: str) -> str:
    if has_cjk(text_blob):
        if shutil.which("fc-list"):
            try:
                proc = subprocess.run(["fc-list", ":lang=zh", "family"], capture_output=True, text=True, timeout=5, check=False)
                if proc.returncode == 0 and proc.stdout.strip():
                    fams = [ln.split(",")[0].strip() for ln in proc.stdout.splitlines() if ln.strip()]
                    for pref in ("Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei", "Source Han Sans SC", "Microsoft YaHei", "SimHei"):
                        if pref in fams:
                            return pref
                    return fams[0]
            except Exception:
                pass
        return "Microsoft YaHei"
    return "Arial"


def iter_all_shapes(shapes):
    for sh in shapes:
        yield sh
        if getattr(sh, "shape_type", None) == 6 and hasattr(sh, "shapes"):
            yield from iter_all_shapes(sh.shapes)


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def get_slide(prs: Any, slide_number: int):
    idx = int(slide_number) - 1
    if idx < 0 or idx >= len(prs.slides):
        return None
    return prs.slides[idx]


def apply_ops(prs: Any, ops: List[Dict[str, Any]]) -> Dict[str, Any]:
    from pptx.dml.color import RGBColor  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore

    initial_count = len(prs.slides)
    records: List[Dict[str, Any]] = []
    modified_slides = set()

    for idx, op in enumerate(ops):
        action = str(op.get("op") or op.get("action") or "").strip().lower()
        rec: Dict[str, Any] = {"index": idx, "op": action, "status": "applied", "reason": op.get("reason", "")}

        if action == "update_title":
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                target_sh = sl.shapes.title or next((s for s in sl.shapes if s.has_text_frame and s.text_frame.text.strip()), None)
                if target_sh is None:
                    rec["status"], rec["error"] = "failed", f"No title shape found on slide {sn}."
                else:
                    rec["slide_number"] = sn
                    rec["before"] = target_sh.text_frame.text
                    # Preserve run formatting on first paragraph
                    p0 = target_sh.text_frame.paragraphs[0]
                    if p0.runs:
                        p0.runs[0].text = str(op["new_title"])
                        for extra_r in p0.runs[1:]:
                            extra_r.text = ""
                    else:
                        p0.text = str(op["new_title"])
                    rec["after"] = target_sh.text_frame.text
                    modified_slides.add(sn)

        elif action == "update_bullets":
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                body_sh = next(
                    (s for s in sl.shapes if s.has_text_frame and s != sl.shapes.title and "Source:" not in s.text_frame.text and "Key Claim:" not in s.text_frame.text),
                    None,
                )
                if body_sh is None:
                    rec["status"], rec["error"] = "failed", f"No body text shape found on slide {sn}."
                else:
                    rec["slide_number"] = sn
                    rec["before"] = body_sh.text_frame.text[:300]
                    tf = body_sh.text_frame
                    # Capture existing font style from first run if present
                    bullets_raw = op.get("bullets") or []
                    fname, fsize = pick_font(" ".join(str(b) for b in bullets_raw)), Pt(15)
                    for p in tf.paragraphs:
                        for r in p.runs:
                            if r.font.name:
                                fname = r.font.name
                            if r.font.size:
                                fsize = r.font.size
                            break
                        break
                    is_ph = bool(getattr(body_sh, "is_placeholder", False))
                    tf.clear()
                    tf.word_wrap = True
                    from pptx.oxml.ns import qn  # type: ignore
                    from pptx.oxml.xmlchemy import OxmlElement  # type: ignore
                    for bi, b in enumerate(op.get("bullets") or []):
                        p = tf.paragraphs[0] if bi == 0 else tf.add_paragraph()
                        b_s = str(b).strip()
                        if is_ph:
                            p.text = b_s.lstrip("•▪- ").strip() if b_s.startswith(("• ", "▪ ", "- ")) else b_s
                        else:
                            p.text = f"• {b_s}" if not b_s.startswith(("•", "-", "▪")) else b_s
                        p.space_after = Pt(6)
                        for r in p.runs:
                            r.font.name = fname
                            r.font.size = fsize
                            try:
                                rPr = r._r.get_or_add_rPr()
                                ea = rPr.find(qn("a:ea"))
                                if ea is None:
                                    ea = OxmlElement("a:ea")
                                    latin = rPr.find(qn("a:latin"))
                                    if latin is not None:
                                        latin.addnext(ea)
                                    else:
                                        rPr.append(ea)
                                ea.set("typeface", fname)
                            except Exception:
                                pass
                    rec["after"] = tf.text[:300]
                    modified_slides.add(sn)

        elif action == "replace_text":
            find_s, repl_s = str(op.get("find", "")), str(op.get("replace", ""))
            scope_sn = op.get("slide_number")
            hits = 0
            for s_i, sl in enumerate(prs.slides, start=1):
                if scope_sn is not None and s_i != int(scope_sn):
                    continue
                for sh in iter_all_shapes(sl.shapes):
                    if sh.has_text_frame:
                        for p in sh.text_frame.paragraphs:
                            if find_s in p.text:
                                if any(find_s in r.text for r in p.runs):
                                    for r in p.runs:
                                        if find_s in r.text:
                                            r.text = r.text.replace(find_s, repl_s)
                                            hits += 1
                                else:
                                    p.text = p.text.replace(find_s, repl_s)
                                    hits += 1
                                modified_slides.add(s_i)
                    if sh.has_table:
                        for row in sh.table.rows:
                            for cell in row.cells:
                                for p_c in cell.text_frame.paragraphs:
                                    if find_s in p_c.text:
                                        if any(find_s in r_c.text for r_c in p_c.runs):
                                            for r_c in p_c.runs:
                                                if find_s in r_c.text:
                                                    r_c.text = r_c.text.replace(find_s, repl_s)
                                                    hits += 1
                                        else:
                                            p_c.text = p_c.text.replace(find_s, repl_s)
                                            hits += 1
                                        modified_slides.add(s_i)
            if hits == 0:
                rec["status"], rec["error"] = "failed", f"Text {find_s!r} not found."
            else:
                rec["before"], rec["after"], rec["matched_count"] = find_s, repl_s, hits

        elif action == "update_notes":
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                rec["slide_number"] = sn
                ns = sl.notes_slide
                rec["before"] = ns.notes_text_frame.text[:250]
                ns.notes_text_frame.text = str(op.get("new_notes") or "")
                rec["after"] = ns.notes_text_frame.text[:250]
                modified_slides.add(sn)

        elif action == "replace_image":
            sn = int(op.get("slide_number", 1))
            img_p = Path(str(op.get("image_path") or ""))
            sl = get_slide(prs, sn)
            if sl is None or not img_p.exists():
                rec["status"], rec["error"] = "failed", f"Invalid slide {sn} or missing image {img_p}."
            else:
                old_pic = next((s for s in sl.shapes if s.shape_type == 13), None)
                if old_pic is None:
                    rec["status"], rec["error"] = "failed", f"No picture shape on slide {sn}."
                else:
                    from PIL import Image  # type: ignore

                    l, t, max_w, max_h = old_pic.left, old_pic.top, old_pic.width, old_pic.height
                    sp = old_pic._element
                    sp.getparent().remove(sp)
                    with Image.open(str(img_p)) as im:
                        iw, ih = im.size
                    aspect = iw / max(1, ih)
                    if (max_w / max(1, max_h)) > aspect:
                        nh = max_h
                        nw = int(nh * aspect)
                    else:
                        nw = max_w
                        nh = int(nw / aspect)
                    sl.shapes.add_picture(str(img_p), l + (max_w - nw) // 2, t + (max_h - nh) // 2, width=nw, height=nh)
                    rec["slide_number"] = sn
                    rec["after"] = str(img_p)
                    modified_slides.add(sn)

        elif action == "add_image":
            sn = int(op.get("slide_number", 1))
            img_p = Path(str(op.get("image_path") or ""))
            sl = get_slide(prs, sn)
            if sl is None or not img_p.exists():
                rec["status"], rec["error"] = "failed", f"Invalid slide {sn} or missing image {img_p}."
            else:
                from PIL import Image  # type: ignore

                sw_in = prs.slide_width / 914400.0
                sh_in = prs.slide_height / 914400.0
                l_in = float(op.get("left_in", round(sw_in * 0.51, 3)))
                t_in = float(op.get("top_in", round(sh_in * 0.20, 3)))
                mw_in = float(op.get("width_in", round(sw_in * 0.44, 3)))
                mh_in = float(op.get("height_in", round(sh_in * 0.62, 3)))
                l_in = max(0.15, min(l_in, sw_in - 1.2))
                t_in = max(0.15, min(t_in, sh_in - 1.2))
                mw_in = max(0.8, min(mw_in, sw_in - l_in - 0.15))
                mh_in = max(0.8, min(mh_in, sh_in - t_in - 0.15))
                with Image.open(str(img_p)) as im:
                    iw, ih = im.size
                aspect = iw / max(1, ih)
                if (mw_in / max(0.1, mh_in)) > aspect:
                    nh, nw = mh_in, mh_in * aspect
                else:
                    nw, nh = mw_in, mw_in / aspect
                sl.shapes.add_picture(str(img_p), Inches(l_in + (mw_in - nw) / 2.0), Inches(t_in + (mh_in - nh) / 2.0), width=Inches(nw), height=Inches(nh))
                rec["slide_number"] = sn
                rec["after"] = str(img_p)
                modified_slides.add(sn)

        elif action == "insert_slide":
            layouts = prs.slide_layouts
            li = int(op.get("layout_index", min(1, len(layouts) - 1)))
            li = max(0, min(li, len(layouts) - 1))
            sl = prs.slides.add_slide(layouts[li])
            title_s = str(op.get("title") or "New Slide").strip()
            bullets_s = list(op.get("bullets") or [])
            fn_ins = pick_font(title_s + " " + " ".join(str(b) for b in bullets_s))
            kept_ins = set()
            if sl.shapes.title is not None:
                kept_ins.add(sl.shapes.title.placeholder_format.idx)
                sl.shapes.title.text = title_s
                for p in sl.shapes.title.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.name = fn_ins
            else:
                tb_t = sl.shapes.add_textbox(Inches(0.6), Inches(0.3), Inches(prs.slide_width / 914400.0 - 1.2), Inches(0.75))
                p0 = tb_t.text_frame.paragraphs[0]
                p0.text = title_s
                for r in p0.runs:
                    r.font.name = fn_ins
                    r.font.size = Pt(22)
                    r.font.bold = True
            sh_ins_in = prs.slide_height / 914400.0
            if bullets_s:
                bph = next((ph for ph in sl.placeholders if ph != sl.shapes.title and any(k in str(ph.placeholder_format.type).upper() for k in ("BODY", "OBJECT"))), None)
                is_ins_ph = False
                if bph is not None:
                    kept_ins.add(bph.placeholder_format.idx)
                    if (bph.top + bph.height) > Inches(sh_ins_in - 0.65):
                        cur_l, cur_t, cur_w = int(bph.left), int(bph.top), int(bph.width)
                        new_h = int(max(Inches(1.8), Inches(sh_ins_in - 0.65) - bph.top))
                        bph.left, bph.top, bph.width, bph.height = cur_l, cur_t, cur_w, new_h
                    tf_b = bph.text_frame
                    is_ins_ph = True
                else:
                    tf_b = sl.shapes.add_textbox(Inches(0.65), Inches(1.4), Inches(prs.slide_width / 914400.0 - 1.3), Inches(max(2.0, sh_ins_in - 2.1))).text_frame
                tf_b.clear()
                tf_b.word_wrap = True
                from pptx.oxml.ns import qn  # type: ignore
                from pptx.oxml.xmlchemy import OxmlElement  # type: ignore
                for bi, b in enumerate(bullets_s):
                    p = tf_b.paragraphs[0] if bi == 0 else tf_b.add_paragraph()
                    bs = str(b).strip()
                    if is_ins_ph:
                        p.text = bs.lstrip("•▪- ").strip() if bs.startswith(("• ", "▪ ", "- ")) else bs
                    else:
                        p.text = f"• {bs}" if not bs.startswith(("•", "-", "▪")) else bs
                    for r in p.runs:
                        r.font.name = fn_ins
                        r.font.size = Pt(15)
                        try:
                            rPr = r._r.get_or_add_rPr()
                            ea = rPr.find(qn("a:ea"))
                            if ea is None:
                                ea = OxmlElement("a:ea")
                                latin = rPr.find(qn("a:latin"))
                                if latin is not None:
                                    latin.addnext(ea)
                                else:
                                    rPr.append(ea)
                            ea.set("typeface", fn_ins)
                        except Exception:
                            pass
            for ph_u in list(sl.placeholders):
                if ph_u.placeholder_format.idx in kept_ins:
                    continue
                if any(k in str(ph_u.placeholder_format.type).upper() for k in ("FOOTER", "SLIDE_NUMBER", "DATE")):
                    continue
                sp_u = ph_u._element
                if sp_u.getparent() is not None:
                    sp_u.getparent().remove(sp_u)
            if op.get("speaker_notes"):
                sl.notes_slide.notes_text_frame.text = str(op["speaker_notes"])
            if op.get("insert_at") is not None:
                pos = max(0, min(int(op["insert_at"]) - 1, len(prs.slides) - 1))
                sld_id_lst = prs.slides._sldIdLst
                new_el = sld_id_lst[-1]
                sld_id_lst.remove(new_el)
                sld_id_lst.insert(pos, new_el)
            rec["slide_number"] = int(op.get("insert_at") or len(prs.slides))
            rec["after"] = title_s
            modified_slides.add(rec["slide_number"])

        elif action == "add_citation_strip":
            sn = int(op.get("slide_number", 1))
            sl = get_slide(prs, sn)
            if sl is None:
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                sw_in = prs.slide_width / 914400.0
                sh_in = prs.slide_height / 914400.0
                tb = sl.shapes.add_textbox(Inches(0.55), Inches(sh_in - 0.44), Inches(sw_in - 1.5), Inches(0.32))
                p = tb.text_frame.paragraphs[0]
                cit_txt = str(op.get("citation") or "")
                p.text = cit_txt
                for r in p.runs:
                    r.font.name = pick_font(cit_txt)
                    r.font.size = Pt(10.0)
                    r.font.italic = True
                    r.font.color.rgb = RGBColor(0x47, 0x55, 0x69)
                rec["slide_number"] = sn
                rec["after"] = p.text
                modified_slides.add(sn)

        elif action == "delete_slide":
            sn = int(op.get("slide_number", 1))
            idx_del = sn - 1
            if idx_del < 0 or idx_del >= len(prs.slides):
                rec["status"], rec["error"] = "failed", f"Slide {sn} out of range."
            else:
                sld_id_lst = prs.slides._sldIdLst
                sld_id = sld_id_lst[idx_del]
                prs.part.drop_rel(sld_id.rId)
                sld_id_lst.remove(sld_id)
                rec["slide_number"] = sn
                rec["after"] = "deleted"

        elif action == "reorder_slides":
            order = [int(x) - 1 for x in (op.get("new_order") or [])]
            if sorted(order) != list(range(len(prs.slides))):
                rec["status"], rec["error"] = "failed", f"Invalid new_order {op.get('new_order')} for {len(prs.slides)} slides."
            else:
                sld_id_lst = prs.slides._sldIdLst
                elems = list(sld_id_lst)
                for e in elems:
                    sld_id_lst.remove(e)
                for oi in order:
                    sld_id_lst.append(elems[oi])
                rec["after"] = op.get("new_order")
        else:
            rec["status"], rec["error"] = "failed", f"Unsupported op '{action}'."

        records.append(rec)

    return {
        "schema_version": "1.0.0",
        "source_preserving": True,
        "summary": {
            "initial_slide_count": initial_count,
            "final_slide_count": len(prs.slides),
            "total_operations": len(ops),
            "applied": sum(1 for r in records if r["status"] == "applied"),
            "failed": sum(1 for r in records if r["status"] == "failed"),
            "modified_slide_numbers": sorted(modified_slides),
        },
        "operations": records,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Apply source-preserving edits to an existing PPTX deck.")
    parser.add_argument("--input-pptx", required=True)
    parser.add_argument("--ops", required=True)
    parser.add_argument("--out-pptx", required=True)
    parser.add_argument("--out-changelog", required=True)
    args = parser.parse_args()

    from pptx import Presentation  # type: ignore

    in_p = Path(args.input_pptx)
    prs = Presentation(str(in_p))
    raw_ops = json.loads(Path(args.ops).read_text(encoding="utf-8-sig"))
    ops = raw_ops["operations"] if isinstance(raw_ops, dict) and "operations" in raw_ops else raw_ops

    clog = apply_ops(prs, ops)
    clog["input_pptx"] = str(in_p)
    clog["input_pptx_sha256"] = sha256_file(in_p)

    out_p = Path(args.out_pptx)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_p))
    clog["output_pptx"] = str(out_p)
    clog["output_pptx_sha256"] = sha256_file(out_p)

    out_c = Path(args.out_changelog)
    out_c.parent.mkdir(parents=True, exist_ok=True)
    out_c.write_text(json.dumps(clog, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(clog["summary"], ensure_ascii=False, indent=2))
    return 0 if clog["summary"]["failed"] == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
