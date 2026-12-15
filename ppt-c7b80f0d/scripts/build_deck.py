#!/usr/bin/env python3
"""Template-preserving Academic PPTX Builder from deck_spec.json.

Features:
  - Loads actual institutional/conference --template .pptx (preserving Slide Master, Slide
    Layouts, theme colors, footers & slide numbers while clearing template sample slides)
    OR builds a clean 16:9 widescreen academic presentation when no template is supplied.
  - Supports layout types: title, content, two_column, figure_focus, table_slide,
    comparison, summary_limitations.
  - Inserts cropped/extracted paper figures with exact aspect-ratio preservation (zero
    stretching), native editable PPTX tables, structured 3-part non-duplicative speaker
    notes, bottom source-citation strip, and emits slide_evidence_map.json.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import subprocess
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


def extract_master_theme_fonts(prs: Any) -> Dict[str, str]:
    """Read native a:fontScheme major/minor font families from the template Slide Master."""
    fonts: Dict[str, str] = {}
    try:
        master = prs.slide_masters[0]
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        for rel in master.part.rels.values():
            if "theme" in rel.reltype:
                root = ET.fromstring(rel.target_part.blob)
                fs = root.find(".//a:fontScheme", ns)
                if fs is not None:
                    for key, tag in (("major_latin", ".//a:majorFont/a:latin"), ("minor_latin", ".//a:minorFont/a:latin"), ("major_ea", ".//a:majorFont/a:ea"), ("minor_ea", ".//a:minorFont/a:ea")):
                        el = fs.find(tag, ns)
                        if el is not None and el.attrib.get("typeface"):
                            tf = el.attrib["typeface"].strip()
                            if tf and not tf.startswith("+"):
                                fonts[key] = tf
                break
    except Exception:
        pass
    return fonts


def _srgb_lum(rgb: Any) -> float:
    def _lin(c: float) -> float:
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * _lin(rgb[0] / 255.0) + 0.7152 * _lin(rgb[1] / 255.0) + 0.0722 * _lin(rgb[2] / 255.0)


def contrast_ratio(rgb1: Any, rgb2: Any) -> float:
    l1, l2 = _srgb_lum(rgb1), _srgb_lum(rgb2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def contrast_rgb(bg_rgb: Any):
    """Return high-contrast WCAG dark or white RGBColor for the given background RGBColor."""
    from pptx.dml.color import RGBColor  # type: ignore

    dark = RGBColor(0x0F, 0x17, 0x2A)
    white = RGBColor(0xFF, 0xFF, 0xFF)
    return dark if contrast_ratio(bg_rgb, dark) >= contrast_ratio(bg_rgb, white) else white


def ensure_dark_on_light(rgb: Any, bg_rgb: Any = None, min_ratio: float = 4.6):
    """Darken primary/accent ink until it meets WCAG AA (>=4.6:1) on light slide surfaces."""
    from pptx.dml.color import RGBColor  # type: ignore

    bg = bg_rgb if bg_rgb is not None else RGBColor(0xF8, 0xFA, 0xFC)
    cur = rgb
    for _ in range(12):
        if contrast_ratio(cur, bg) >= min_ratio:
            return cur
        cur = RGBColor(max(0, int(cur[0] * 0.78)), max(0, int(cur[1] * 0.78)), max(0, int(cur[2] * 0.78)))
    return cur


def set_ph_rect(ph: Any, left: Any = None, top: Any = None, width: Any = None, height: Any = None) -> None:
    """Safely update placeholder geometry without triggering python-pptx's zero-xfrm teleport bug."""
    ol, ot, ow, oh = ph.left, ph.top, ph.width, ph.height
    ph.left = ol if left is None else int(left)
    ph.top = ot if top is None else int(top)
    ph.width = ow if width is None else int(width)
    ph.height = oh if height is None else int(height)


def set_run_font(run: Any, font_name: str) -> None:
    """Bind both Latin (<a:latin>) and East Asian (<a:ea>) font families in valid OOXML order."""
    from lxml import etree  # type: ignore

    run.font.name = font_name
    rPr = run._r.get_or_add_rPr()
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ea_tag = f"{{{a_ns}}}ea"
    ea = rPr.find(ea_tag)
    if ea is None:
        ea = etree.Element(ea_tag)
        latin = rPr.find(f"{{{a_ns}}}latin")
        if latin is not None:
            latin.addnext(ea)
        else:
            rPr.append(ea)
    ea.set("typeface", font_name)


def suppress_paragraph_bullet(para: Any) -> None:
    """Emit <a:buNone/> on a paragraph so subheaders inside native BODY placeholders never show a bullet dot."""
    from lxml import etree  # type: ignore

    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    pPr = para._p.get_or_add_pPr()
    for tag in ("buChar", "buAutoNum", "buBlip", "buNone"):
        old = pPr.find(f"{{{a_ns}}}{tag}")
        if old is not None:
            pPr.remove(old)
    etree.SubElement(pPr, f"{{{a_ns}}}buNone")


def title_font_pt(title_txt: str, base_pt: float = 23.0) -> float:
    eff_len = sum(1.8 if ord(ch) > 0x2E80 else 1.0 for ch in title_txt)
    if eff_len > 74:
        return max(16.0, base_pt - 6.0)
    if eff_len > 56:
        return max(18.0, base_pt - 3.5)
    if eff_len > 44:
        return max(19.5, base_pt - 2.0)
    return base_pt


def prepare_table_rows(rows_raw: List[Any], hl_idx: Any, max_rows: int = 10) -> Tuple[List[Any], Any, Optional[str]]:
    """Keep up to max_rows rows without silently dropping highlight_row; report any condensation honestly."""
    if len(rows_raw) <= max_rows:
        return list(rows_raw), hl_idx, None
    kept = list(rows_raw[:max_rows])
    new_hl = hl_idx
    if hl_idx is not None:
        h_i = int(hl_idx)
        if max_rows <= h_i < len(rows_raw):
            kept = list(rows_raw[: max_rows - 1]) + [rows_raw[h_i]]
            new_hl = max_rows - 1
    note = f"Table condensed from {len(rows_raw)} to {len(kept)} rows for slide legibility (highlighted row preserved)."
    return kept, new_hl, note


def extract_master_theme_colors(prs: Any) -> Dict[str, str]:
    """Read native a:clrScheme hex colors from the template's primary Slide Master."""
    colors: Dict[str, str] = {}
    try:
        master = prs.slide_masters[0]
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        for rel in master.part.rels.values():
            if "theme" in rel.reltype:
                root = ET.fromstring(rel.target_part.blob)
                clr = root.find(".//a:clrScheme", ns)
                if clr is not None:
                    for child in clr:
                        tag = child.tag.split("}")[-1]
                        srgb = child.find("a:srgbClr", ns)
                        sysclr = child.find("a:sysClr", ns)
                        val = srgb.attrib.get("val") if srgb is not None else (sysclr.attrib.get("lastClr") if sysclr is not None else None)
                        if val and len(val) == 6:
                            colors[tag] = "#" + val.upper()
                break
    except Exception:
        pass
    return colors


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def has_cjk(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" for ch in text)


def _fc_list_families(lang: str = "") -> List[str]:
    if not shutil.which("fc-list"):
        return []
    try:
        cmd = ["fc-list", f":lang={lang}", "family"] if lang else ["fc-list", ":", "family"]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=6, check=False)
        if proc.returncode == 0 and proc.stdout.strip():
            fams: List[str] = []
            for ln in proc.stdout.splitlines():
                for part in ln.split(","):
                    p = part.strip()
                    if p and p not in fams:
                        fams.append(p)
            return fams
    except Exception:
        pass
    return []


def pick_font(raw_blob: str, override: str = "", tmpl_latin: str = "", tmpl_ea: str = "") -> str:
    if override:
        return override
    if has_cjk(raw_blob):
        zh_fams = _fc_list_families("zh")
        if zh_fams:
            if tmpl_ea and tmpl_ea in zh_fams:
                return tmpl_ea
            for pref in ("Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei", "Source Han Sans SC", "Microsoft YaHei", "SimHei"):
                if pref in zh_fams:
                    return pref
            return zh_fams[0]
        return tmpl_ea or "Microsoft YaHei"

    all_fams = _fc_list_families("")
    if all_fams:
        if tmpl_latin and tmpl_latin in all_fams:
            return tmpl_latin
        # Metric-compatible open-source equivalents prevent LibreOffice PDF line-wrap drift
        metric_map = {
            "calibri": ("Carlito", "Liberation Sans", "DejaVu Sans"),
            "aptos": ("Carlito", "Liberation Sans", "DejaVu Sans"),
            "cambria": ("Caladea", "Liberation Serif", "DejaVu Serif"),
            "arial": ("Liberation Sans", "DejaVu Sans", "Noto Sans"),
            "helvetica": ("Liberation Sans", "DejaVu Sans", "Noto Sans"),
            "segoe ui": ("Liberation Sans", "DejaVu Sans", "Noto Sans"),
            "times new roman": ("Liberation Serif", "DejaVu Serif"),
        }
        for cand in metric_map.get(tmpl_latin.lower(), ("Liberation Sans", "Carlito", "DejaVu Sans", "Noto Sans")):
            if cand in all_fams:
                return cand
    return tmpl_latin or "Arial"


def hex_to_rgb(hex_str: str):
    from pptx.dml.color import RGBColor  # type: ignore

    h = hex_str.strip().lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def clear_existing_slides(prs: Any) -> None:
    """Remove starter/sample slides from a template PPTX while keeping all Slide Masters & Layouts intact."""
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        rId = sld_id.rId
        prs.part.drop_rel(rId)
        sld_id_lst.remove(sld_id)


def remove_unused_body_placeholders(slide: Any, keep_idxs: set) -> None:
    """Delete empty unused placeholders so LibreOffice never renders 'Click to add text' boxes."""
    for sh in list(slide.placeholders):
        idx = sh.placeholder_format.idx
        ptype = str(sh.placeholder_format.type).upper()
        if idx in keep_idxs:
            continue
        if any(k in ptype for k in ("FOOTER", "SLIDE_NUMBER", "DATE")):
            continue
        sp = sh._element
        parent = sp.getparent()
        if parent is not None:
            parent.remove(sp)


def format_speaker_notes(notes_field: Any) -> str:
    if isinstance(notes_field, str):
        return notes_field.strip()
    if isinstance(notes_field, dict):
        parts: List[str] = []
        if notes_field.get("transition"):
            parts.append(f"[Transition] {str(notes_field['transition']).strip()}")
        if notes_field.get("emphasis"):
            parts.append(f"[Oral Emphasis] {str(notes_field['emphasis']).strip()}")
        if notes_field.get("qa_backup"):
            parts.append(f"[Q&A Evidence] {str(notes_field['qa_backup']).strip()}")
        for k, v in notes_field.items():
            if k not in {"transition", "emphasis", "qa_backup"} and v and str(v).strip():
                parts.append(f"[{k}] {str(v).strip()}")
        return "\n".join(parts)
    return ""


def compact_citation(source_refs: List[Dict[str, Any]]) -> str:
    if not source_refs:
        return ""
    bits: List[str] = []
    for r in source_refs[:3]:
        if isinstance(r, str):
            bits.append(r)
            continue
        parts = []
        if r.get("file"):
            parts.append(Path(str(r["file"])).name)
        if r.get("section"):
            parts.append(str(r["section"]))
        if r.get("page"):
            parts.append(f"p.{r['page']}")
        if r.get("figure_or_table"):
            parts.append(str(r["figure_or_table"]))
        if r.get("evidence_type"):
            parts.append(f"[{r['evidence_type']}]")
        if parts:
            bits.append(" ".join(parts))
    return "Source: " + " ; ".join(bits) if bits else ""


def add_fitted_picture(slide: Any, img_path: Path, left_in: float, top_in: float, max_w_in: float, max_h_in: float) -> Tuple[float, float, float, float]:
    """Insert an image preserving exact aspect ratio, centered inside the target box."""
    from PIL import Image  # type: ignore
    from pptx.util import Inches  # type: ignore

    with Image.open(str(img_path)) as im:
        iw, ih = im.size
    aspect = iw / max(1, ih)
    if max_w_in / max(0.1, max_h_in) > aspect:
        h = max_h_in
        w = h * aspect
    else:
        w = max_w_in
        h = w / aspect
    x = left_in + (max_w_in - w) / 2.0
    y = top_in + (max_h_in - h) / 2.0
    slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))
    return x, y, w, h


def populate_bullets(
    tf: Any,
    bullets: List[str],
    font_name: str,
    font_pt: float,
    text_color: Any,
    subheader: str = "",
    accent_color: Any = None,
    box_w_in: float = 0.0,
    box_h_in: float = 0.0,
    is_placeholder: bool = False,
) -> None:
    from pptx.util import Pt  # type: ignore

    tf.clear()
    tf.word_wrap = True
    first_para = True

    # Width- & height-aware adaptive font sizing (prevents overflow inside narrow columns & 4:3 boxes)
    eff_pt = font_pt
    line_sp = 1.18
    after_pt = 7.0
    if box_w_in > 0.5 and box_h_in > 0.5 and bullets:
        for cand_pt in (font_pt, font_pt - 1.0, font_pt - 2.0, font_pt - 3.0, 12.5):
            pt_try = max(12.5, cand_pt)
            chars_per_line = max(14.0, (box_w_in * 72.0 - 12.0) / (pt_try * 0.55))
            est_lines = 1.4 if subheader else 0.0
            for b in bullets:
                eff_chars = sum(1.85 if ord(ch) > 0x2E80 else 1.0 for ch in str(b).strip()) + 3.0
                est_lines += max(1.0, (eff_chars / chars_per_line))
            est_h_in = (est_lines * pt_try * 1.24 + len(bullets) * 6.0) / 72.0
            eff_pt = pt_try
            if est_h_in <= box_h_in * 0.94:
                break
        if eff_pt <= 13.0:
            line_sp = 1.12
            after_pt = 4.5
    else:
        total_chars = sum(len(str(b)) for b in bullets)
        if len(bullets) >= 5 or total_chars > 360:
            eff_pt = max(13.0, font_pt - 1.5)
        if total_chars > 520:
            eff_pt = max(12.5, font_pt - 2.5)

    if subheader:
        p = tf.paragraphs[0]
        first_para = False
        p.text = subheader
        p.space_after = Pt(5)
        if is_placeholder:
            suppress_paragraph_bullet(p)
        for r in p.runs:
            set_run_font(r, font_name)
            r.font.size = Pt(eff_pt + 1.5)
            r.font.bold = True
            r.font.color.rgb = accent_color or text_color

    for b in bullets:
        p = tf.paragraphs[0] if first_para else tf.add_paragraph()
        first_para = False
        b_str = str(b).strip()
        if is_placeholder:
            # Native BODY/OBJECT placeholders already supply template bullets; strip redundant prefix to prevent "•  •"
            p.text = b_str.lstrip("•▪").strip() if b_str.startswith(("•", "▪")) else b_str
        else:
            p.text = f"• {b_str}" if not b_str.startswith(("•", "-", "▪")) else b_str
        p.space_after = Pt(after_pt)
        p.line_spacing = line_sp
        for r in p.runs:
            set_run_font(r, font_name)
            r.font.size = Pt(eff_pt)
            r.font.color.rgb = text_color


def pick_layout(prs: Any, sl: Dict[str, Any], has_template: bool) -> Any:
    layouts = prs.slide_layouts
    if sl.get("layout_index") is not None:
        idx = int(sl["layout_index"])
        if 0 <= idx < len(layouts):
            return layouts[idx]
    ltype = str(sl.get("layout_type") or sl.get("section") or "content").lower()
    if ltype == "title":
        return layouts[0]
    if not has_template:
        # Use Blank layout (index 6 in default python-pptx) for clean custom styling
        return layouts[min(6, len(layouts) - 1)]
    # When using a real template, choose Title + Content or Two Content or Title Only
    if ltype in {"two_column", "comparison"}:
        for lo in layouts:
            if any(k in (lo.name or "").lower() for k in ("two", "comparison")):
                return lo
    if ltype in {"figure_focus", "table_slide"}:
        for lo in layouts:
            if "title only" in (lo.name or "").lower():
                return lo
    if len(layouts) > 1:
        return layouts[1]
    return layouts[0]


def build_presentation(spec: Dict[str, Any], template_path: Optional[Path], font_override: str = "") -> Tuple[Any, Dict[str, Any]]:
    from pptx import Presentation  # type: ignore
    from pptx.enum.shapes import MSO_SHAPE  # type: ignore
    from pptx.enum.text import PP_ALIGN  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore

    preset_path = Path(__file__).resolve().parent.parent / "references" / "deck_presets.json"
    presets = json.loads(preset_path.read_text(encoding="utf-8")) if preset_path.exists() else {}
    theme = presets.get("fallback_theme") or {}

    c_primary = hex_to_rgb(theme.get("primary", "#1E3A8A"))
    c_accent = hex_to_rgb(theme.get("accent", "#0072B2"))
    c_highlight = hex_to_rgb(theme.get("highlight", "#D55E00"))
    c_positive = hex_to_rgb(theme.get("positive", "#009E73"))
    c_dark = hex_to_rgb(theme.get("text_dark", "#0F172A"))
    c_muted = hex_to_rgb(theme.get("text_muted", "#475569"))
    c_surface = hex_to_rgb(theme.get("surface_light", "#F8FAFC"))
    c_border = hex_to_rgb(theme.get("border", "#CBD5E1"))
    c_white = hex_to_rgb("#FFFFFF")

    raw_blob = json.dumps(spec, ensure_ascii=False)
    has_template = bool(template_path and template_path.exists())
    inherited_theme: Dict[str, str] = {}
    inherited_fonts: Dict[str, str] = {}
    if has_template:
        prs = Presentation(str(template_path))
        clear_existing_slides(prs)
        inherited_theme = extract_master_theme_colors(prs)
        inherited_fonts = extract_master_theme_fonts(prs)
        if inherited_theme.get("dk2") or inherited_theme.get("accent1"):
            c_primary = hex_to_rgb(inherited_theme.get("dk2") or inherited_theme["accent1"])
        if inherited_theme.get("accent1"):
            c_accent = hex_to_rgb(inherited_theme["accent1"])
        if inherited_theme.get("accent2"):
            c_highlight = hex_to_rgb(inherited_theme["accent2"])
        if inherited_theme.get("accent3"):
            c_positive = hex_to_rgb(inherited_theme["accent3"])
        if inherited_theme.get("dk1"):
            c_dark = hex_to_rgb(inherited_theme["dk1"])
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

    font_name = pick_font(
        raw_blob,
        override=font_override,
        tmpl_latin=inherited_fonts.get("minor_latin", ""),
        tmpl_ea=inherited_fonts.get("minor_ea", ""),
    )
    c_on_primary = contrast_rgb(c_primary)
    c_primary_ink = ensure_dark_on_light(c_primary)
    c_accent_ink = ensure_dark_on_light(c_accent)
    c_highlight_ink = ensure_dark_on_light(c_highlight)
    c_positive_ink = ensure_dark_on_light(c_positive)
    is_zh_deck = has_cjk(raw_blob)
    auto_uncertainties: List[Dict[str, Any]] = []

    sw_in = prs.slide_width / 914400.0
    sh_in = prs.slide_height / 914400.0

    slides_spec = spec.get("slides") or []
    evidence_entries: List[Dict[str, Any]] = []

    for idx, sl in enumerate(slides_spec, start=1):
        ltype = str(sl.get("layout_type") or ("title" if idx == 1 and str(sl.get("section", "")).lower() == "title" else "content")).lower()
        layout = pick_layout(prs, sl, has_template=has_template)
        slide = prs.slides.add_slide(layout)
        kept_phs = set()

        title_txt = str(sl.get("title") or f"Slide {idx}").strip()
        subtitle_txt = str(sl.get("subtitle") or "").strip()
        claim_txt = str(sl.get("claim") or "").strip()
        bullets = list(sl.get("bullets") or [])
        left_bullets = list(sl.get("left_bullets") or [])
        right_bullets = list(sl.get("right_bullets") or [])
        fig_spec = sl.get("figure") if isinstance(sl.get("figure"), dict) else None
        figs_multi = [f for f in (sl.get("figures") or []) if isinstance(f, dict) and f.get("image_path") and Path(str(f["image_path"])).exists()]
        tbl_spec = sl.get("table") if isinstance(sl.get("table"), dict) else None
        source_refs = list(sl.get("source_refs") or [])

        # ---- TITLE SLIDE ----
        reused_native_ph = False
        if ltype == "title":
            if has_template and slide.shapes.title is not None:
                t_sh = slide.shapes.title
                kept_phs.add(t_sh.placeholder_format.idx)
                if sw_in > 11.5 and (t_sh.width / 914400.0) < sw_in * 0.74:
                    set_ph_rect(t_sh, left=Inches(0.8), width=Inches(sw_in - 1.6))
                t_sh.text = title_txt
                t_sh.text_frame.word_wrap = True
                cover_pt = title_font_pt(title_txt, base_pt=32.0)
                for p in t_sh.text_frame.paragraphs:
                    for r in p.runs:
                        set_run_font(r, font_name)
                        r.font.size = Pt(cover_pt)
                        r.font.bold = True
                sub_ph = next((ph for ph in slide.placeholders if "SUBTITLE" in str(ph.placeholder_format.type).upper() or ph.placeholder_format.idx == 1), None)
                if sub_ph is not None and (subtitle_txt or claim_txt):
                    kept_phs.add(sub_ph.placeholder_format.idx)
                    if sw_in > 11.5 and (sub_ph.width / 914400.0) < sw_in * 0.74:
                        set_ph_rect(sub_ph, left=Inches(0.8), width=Inches(sw_in - 1.6))
                    sub_ph.text = "\n".join(x for x in (subtitle_txt, claim_txt) if x)
                    sub_ph.text_frame.word_wrap = True
                    for p in sub_ph.text_frame.paragraphs:
                        for r in p.runs:
                            set_run_font(r, font_name)
                            r.font.size = Pt(16.0)
                remove_unused_body_placeholders(slide, kept_phs)
            else:
                # Clean fallback academic title slide
                banner = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(sw_in), Inches(0.32))
                banner.fill.solid()
                banner.fill.fore_color.rgb = c_primary
                banner.line.fill.background()

                accent_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.85), Inches(1.2), Inches(0.08))
                accent_bar.fill.solid()
                accent_bar.fill.fore_color.rgb = c_highlight
                accent_bar.line.fill.background()

                tb = slide.shapes.add_textbox(Inches(0.8), Inches(2.1), Inches(sw_in - 1.6), Inches(2.2))
                tf = tb.text_frame
                tf.word_wrap = True
                p0 = tf.paragraphs[0]
                p0.text = title_txt
                for r in p0.runs:
                    set_run_font(r, font_name)
                    r.font.size = Pt(30)
                    r.font.bold = True
                    r.font.color.rgb = c_primary_ink

                if subtitle_txt or claim_txt:
                    tb2 = slide.shapes.add_textbox(Inches(0.8), Inches(4.4), Inches(sw_in - 1.6), Inches(1.6))
                    tf2 = tb2.text_frame
                    tf2.word_wrap = True
                    if subtitle_txt:
                        ps = tf2.paragraphs[0]
                        ps.text = subtitle_txt
                        ps.space_after = Pt(10)
                        for r in ps.runs:
                            set_run_font(r, font_name)
                            r.font.size = Pt(16)
                            r.font.color.rgb = c_muted
                    if claim_txt:
                        pc = tf2.add_paragraph() if subtitle_txt else tf2.paragraphs[0]
                        pc.text = claim_txt
                        for r in pc.runs:
                            set_run_font(r, font_name)
                            r.font.size = Pt(15)
                            r.font.italic = True
                            r.font.color.rgb = c_accent_ink
        else:
            # ---- CONTENT SLIDE HEADER ----
            content_top = 1.35
            reused_native_ph = False
            if has_template and slide.shapes.title is not None:
                t_sh = slide.shapes.title
                kept_phs.add(t_sh.placeholder_format.idx)
                # Safely expand under-scaled 4:3 title placeholders on 16:9 widescreen templates
                if sw_in > 11.5 and (t_sh.width / 914400.0) < sw_in * 0.74:
                    set_ph_rect(t_sh, left=Inches(0.55), top=Inches(0.28), width=Inches(sw_in - 1.1), height=Inches(0.82))
                t_sh.text = title_txt
                t_sh.text_frame.word_wrap = True
                t_pt = title_font_pt(title_txt, base_pt=24.0)
                for p in t_sh.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.LEFT
                    for r in p.runs:
                        set_run_font(r, font_name)
                        r.font.size = Pt(t_pt)
                        r.font.bold = True
                t_bottom = (t_sh.top + t_sh.height) / 914400.0
                content_top = max(1.22, min(1.85, t_bottom + 0.14))
            else:
                hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(sw_in), Inches(1.02))
                hdr.fill.solid()
                hdr.fill.fore_color.rgb = c_primary
                hdr.line.fill.background()

                tb_t = slide.shapes.add_textbox(Inches(0.55), Inches(0.14), Inches(sw_in - 1.4), Inches(0.76))
                tf_t = tb_t.text_frame
                tf_t.word_wrap = True
                pt0 = tf_t.paragraphs[0]
                pt0.text = title_txt
                for r in pt0.runs:
                    set_run_font(r, font_name)
                    r.font.size = Pt(title_font_pt(title_txt, base_pt=23.0))
                    r.font.bold = True
                    r.font.color.rgb = c_on_primary

                # Slide number pill in header
                tb_n = slide.shapes.add_textbox(Inches(sw_in - 0.9), Inches(0.28), Inches(0.55), Inches(0.42))
                pn = tb_n.text_frame.paragraphs[0]
                pn.alignment = PP_ALIGN.RIGHT
                pn.text = f"{idx}/{len(slides_spec)}"
                for r in pn.runs:
                    set_run_font(r, font_name)
                    r.font.size = Pt(12)
                    r.font.bold = True
                    r.font.color.rgb = c_on_primary
                content_top = 1.20

            # Keep templated slides faithful to native placeholders (no redundant rounded-rect banner unless opted in or no template!)
            show_claim_banner = bool(claim_txt and ltype != "title" and ((not has_template) or sl.get("show_claim_banner")))
            if show_claim_banner:
                cb_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.55), Inches(content_top), Inches(sw_in - 1.1), Inches(0.46))
                cb_box.fill.solid()
                cb_box.fill.fore_color.rgb = c_surface
                cb_box.line.color.rgb = c_accent
                cb_box.line.width = Pt(1.0)
                tf_c = cb_box.text_frame
                tf_c.word_wrap = True
                pc0 = tf_c.paragraphs[0]
                pc0.text = f"{'核心结论：' if is_zh_deck else 'Key Claim: '}{claim_txt}"
                for r in pc0.runs:
                    set_run_font(r, font_name)
                    r.font.size = Pt(13.0)
                    r.font.bold = True
                    r.font.color.rgb = c_primary_ink
                content_top += 0.58

            # Detect template footer/slide-number placeholders so content & citation strip never collide with footers
            footer_tops = [
                sh_p.top / 914400.0
                for sh_p in slide.placeholders
                if any(k in str(sh_p.placeholder_format.type).upper() for k in ("FOOTER", "SLIDE_NUMBER", "DATE"))
                and (sh_p.top / 914400.0) > sh_in * 0.75
            ]
            cit_y = (min(footer_tops) - 0.34) if footer_tops else (sh_in - 0.44)
            content_bottom = min(sh_in - 0.68, cit_y - 0.14)
            avail_h = max(2.2, content_bottom - content_top)
            avail_w = sw_in - 1.1

            # ---- BODY CONTENT BY LAYOUT TYPE ----
            if len(figs_multi) >= 2:
                # Multi-figure side-by-side layout (2-3 panels, aspect-ratio preserved + individual captions)
                n_f = min(3, len(figs_multi))
                gap_f = 0.24
                slot_w = (avail_w - gap_f * (n_f - 1)) / n_f
                bullets_h = 1.15 if bullets else 0.0
                fig_area_h = max(1.6, avail_h - bullets_h - (0.14 if bullets else 0.0))
                cap_h = 0.44
                for fi_i, fobj in enumerate(figs_multi[:n_f]):
                    sx = 0.55 + fi_i * (slot_w + gap_f)
                    fx, fy, fw, fh = add_fitted_picture(slide, Path(str(fobj["image_path"])), sx, content_top, slot_w, max(1.2, fig_area_h - cap_h - 0.06))
                    if fobj.get("caption"):
                        ev_tag = f"[{fobj['evidence_type']}] " if fobj.get("evidence_type") else ""
                        tb_cap = slide.shapes.add_textbox(Inches(sx), Inches(fy + fh + 0.05), Inches(slot_w), Inches(cap_h))
                        tf_cap = tb_cap.text_frame
                        tf_cap.word_wrap = True
                        pcap = tf_cap.paragraphs[0]
                        pcap.alignment = PP_ALIGN.CENTER
                        pcap.text = f"{ev_tag}{fobj['caption']}"
                        for r in pcap.runs:
                            set_run_font(r, font_name)
                            r.font.size = Pt(10.5)
                            r.font.italic = True
                            r.font.color.rgb = c_muted
                if bullets:
                    b_top = content_top + fig_area_h + 0.10
                    b_h = max(0.85, content_bottom - b_top)
                    tb_b = slide.shapes.add_textbox(Inches(0.55), Inches(b_top), Inches(avail_w), Inches(b_h))
                    populate_bullets(tb_b.text_frame, bullets, font_name, 13.5, c_dark, box_w_in=avail_w, box_h_in=b_h)

            elif fig_spec and fig_spec.get("image_path") and Path(str(fig_spec["image_path"])).exists():
                # Split layout: bullets left (42%) + fitted figure right (55%)
                img_p = Path(str(fig_spec["image_path"]))
                if bullets:
                    left_w = avail_w * 0.42
                    right_x = 0.55 + left_w + 0.30
                    right_w = avail_w - left_w - 0.30
                    tb_b = slide.shapes.add_textbox(Inches(0.55), Inches(content_top), Inches(left_w), Inches(avail_h))
                    populate_bullets(tb_b.text_frame, bullets, font_name, 15.0, c_dark, subheader=sl.get("bullets_header", ""), accent_color=c_accent_ink, box_w_in=left_w, box_h_in=avail_h)
                else:
                    right_x, right_w = 0.55, avail_w

                cap_h = 0.48 if fig_spec.get("caption") else 0.0
                fx, fy, fw, fh = add_fitted_picture(slide, img_p, right_x, content_top, right_w, max(1.6, avail_h - cap_h - 0.08))
                if fig_spec.get("caption"):
                    ev_tag = f"[{fig_spec['evidence_type']}] " if fig_spec.get("evidence_type") else ""
                    tb_cap = slide.shapes.add_textbox(Inches(right_x), Inches(fy + fh + 0.06), Inches(right_w), Inches(cap_h))
                    tf_cap = tb_cap.text_frame
                    tf_cap.word_wrap = True
                    pcap = tf_cap.paragraphs[0]
                    pcap.alignment = PP_ALIGN.CENTER
                    pcap.text = f"{ev_tag}{fig_spec['caption']}"
                    for r in pcap.runs:
                        set_run_font(r, font_name)
                        r.font.size = Pt(11.0)
                        r.font.italic = True
                        r.font.color.rgb = c_muted

            elif tbl_spec and tbl_spec.get("headers") and tbl_spec.get("rows"):
                headers_t = [str(h) for h in tbl_spec["headers"]]
                rows_t, hl_idx, t_note = prepare_table_rows(list(tbl_spec["rows"]), tbl_spec.get("highlight_row"), max_rows=10)
                if t_note:
                    auto_uncertainties.append({"slide_number": idx, "severity": "info", "reason": t_note})
                n_r, n_c = len(rows_t) + 1, len(headers_t)
                row_h_unit = 0.35 if len(rows_t) > 6 else 0.42
                cell_pt = 10.5 if len(rows_t) > 6 else 12.0
                tbl_h = min(avail_h * (0.64 if bullets else 0.90), row_h_unit * n_r + 0.22)
                tbl_shape = slide.shapes.add_table(n_r, n_c, Inches(0.55), Inches(content_top), Inches(avail_w), Inches(tbl_h))
                tbl = tbl_shape.table

                for ci, htxt in enumerate(headers_t):
                    cell = tbl.cell(0, ci)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = c_primary
                    cell.text = htxt
                    for p in cell.text_frame.paragraphs:
                        p.alignment = PP_ALIGN.CENTER
                        for r in p.runs:
                            set_run_font(r, font_name)
                            r.font.size = Pt(max(11.0, cell_pt + 0.5))
                            r.font.bold = True
                            r.font.color.rgb = c_on_primary

                for ri, rdata in enumerate(rows_t, start=1):
                    is_hl = (hl_idx is not None and (ri - 1) == int(hl_idx))
                    for ci in range(n_c):
                        val = str(rdata[ci]) if ci < len(rdata) else ""
                        cell = tbl.cell(ri, ci)
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = hex_to_rgb("#DCFCE7") if is_hl else (c_surface if ri % 2 == 0 else c_white)
                        cell.text = val
                        for p in cell.text_frame.paragraphs:
                            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER
                            for r in p.runs:
                                set_run_font(r, font_name)
                                r.font.size = Pt(cell_pt)
                                r.font.bold = is_hl
                                r.font.color.rgb = c_dark

                if bullets:
                    b_top = content_top + tbl_h + 0.18
                    b_h = max(0.95, content_bottom - b_top)
                    tb_b = slide.shapes.add_textbox(Inches(0.55), Inches(b_top), Inches(avail_w), Inches(b_h))
                    populate_bullets(tb_b.text_frame, bullets, font_name, 14.0, c_dark, box_w_in=avail_w, box_h_in=b_h)

            elif left_bullets or right_bullets:
                # Reuse native template Two-Content placeholders whenever present (clamp cleanly above footer!)
                dual_phs = (
                    sorted(
                        [ph for ph in slide.placeholders if ph.placeholder_format.idx not in kept_phs and any(k in str(ph.placeholder_format.type).upper() for k in ("BODY", "OBJECT"))],
                        key=lambda p: p.left,
                    )
                    if has_template
                    else []
                )
                if len(dual_phs) >= 2:
                    reused_native_ph = True
                    kept_phs.add(dual_phs[0].placeholder_format.idx)
                    kept_phs.add(dual_phs[1].placeholder_format.idx)
                    # Safely expand under-scaled 4:3 two-column placeholders on 16:9 widescreen templates
                    r_edge = (dual_phs[1].left + dual_phs[1].width) / 914400.0
                    if sw_in > 11.5 and r_edge < sw_in * 0.78:
                        col_w_in = (avail_w - 0.36) / 2.0
                        set_ph_rect(dual_phs[0], left=Inches(0.55), top=Inches(content_top), width=Inches(col_w_in), height=Inches(avail_h))
                        set_ph_rect(dual_phs[1], left=Inches(0.55 + col_w_in + 0.36), top=Inches(content_top), width=Inches(col_w_in), height=Inches(avail_h))
                    else:
                        for dph in dual_phs[:2]:
                            new_top = Inches(content_top) if dph.top < Inches(content_top) else dph.top
                            new_h = max(Inches(1.5), Inches(content_bottom) - new_top) if (new_top + dph.height) > Inches(content_bottom) else dph.height
                            if new_top != dph.top or new_h != dph.height:
                                set_ph_rect(dph, top=new_top, height=new_h)
                    right_hdr_color = c_highlight_ink if str(sl.get("section", "")).lower() in {"limitations", "limitation"} else c_positive_ink
                    populate_bullets(dual_phs[0].text_frame, left_bullets, font_name, 14.5, c_dark, subheader=sl.get("left_title", ""), accent_color=c_accent_ink, box_w_in=dual_phs[0].width / 914400.0, box_h_in=dual_phs[0].height / 914400.0, is_placeholder=True)
                    populate_bullets(dual_phs[1].text_frame, right_bullets, font_name, 14.5, c_dark, subheader=sl.get("right_title", ""), accent_color=right_hdr_color, box_w_in=dual_phs[1].width / 914400.0, box_h_in=dual_phs[1].height / 914400.0, is_placeholder=True)
                else:
                    col_w = (avail_w - 0.36) / 2.0
                    lcard = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.55), Inches(content_top), Inches(col_w), Inches(avail_h))
                    lcard.fill.solid()
                    lcard.fill.fore_color.rgb = c_surface
                    lcard.line.color.rgb = c_border
                    tb_l = slide.shapes.add_textbox(Inches(0.72), Inches(content_top + 0.14), Inches(col_w - 0.34), Inches(avail_h - 0.28))
                    populate_bullets(tb_l.text_frame, left_bullets, font_name, 14.5, c_dark, subheader=sl.get("left_title", "Key Points"), accent_color=c_accent_ink, box_w_in=col_w - 0.34, box_h_in=avail_h - 0.28)

                    rx = 0.55 + col_w + 0.36
                    rcard = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(rx), Inches(content_top), Inches(col_w), Inches(avail_h))
                    rcard.fill.solid()
                    rcard.fill.fore_color.rgb = c_surface
                    rcard.line.color.rgb = c_highlight if str(sl.get("section", "")).lower() in {"limitations", "limitation"} else c_border
                    tb_r = slide.shapes.add_textbox(Inches(rx + 0.17), Inches(content_top + 0.14), Inches(col_w - 0.34), Inches(avail_h - 0.28))
                    right_hdr_color = c_highlight_ink if str(sl.get("section", "")).lower() in {"limitations", "limitation"} else c_positive_ink
                    populate_bullets(tb_r.text_frame, right_bullets, font_name, 14.5, c_dark, subheader=sl.get("right_title", "Evidence / Scope"), accent_color=right_hdr_color, box_w_in=col_w - 0.34, box_h_in=avail_h - 0.28)

            else:
                # Standard bullet content — genuinely reuse native template body placeholder (clamped above footer!)
                body_ph = None
                if has_template:
                    body_ph = next((ph for ph in slide.placeholders if ph.placeholder_format.idx not in kept_phs and any(k in str(ph.placeholder_format.type).upper() for k in ("BODY", "OBJECT"))), None)
                if body_ph is not None:
                    reused_native_ph = True
                    kept_phs.add(body_ph.placeholder_format.idx)
                    if sw_in > 11.5 and (body_ph.width / 914400.0) < sw_in * 0.74:
                        set_ph_rect(body_ph, left=Inches(0.55), top=Inches(content_top), width=Inches(avail_w), height=Inches(avail_h))
                    else:
                        new_top = Inches(content_top) if body_ph.top < Inches(content_top) else body_ph.top
                        new_h = max(Inches(1.8), Inches(content_bottom) - new_top) if (new_top + body_ph.height) > Inches(content_bottom) else body_ph.height
                        if new_top != body_ph.top or new_h != body_ph.height:
                            set_ph_rect(body_ph, top=new_top, height=new_h)
                    populate_bullets(body_ph.text_frame, bullets, font_name, 16.0, c_dark, box_w_in=body_ph.width / 914400.0, box_h_in=body_ph.height / 914400.0, is_placeholder=True)
                else:
                    tb_b = slide.shapes.add_textbox(Inches(0.65), Inches(content_top), Inches(avail_w - 0.2), Inches(avail_h))
                    populate_bullets(tb_b.text_frame, bullets, font_name, 16.0, c_dark, box_w_in=avail_w - 0.2, box_h_in=avail_h)

            if has_template:
                remove_unused_body_placeholders(slide, kept_phs)

            # Bottom compact evidence citation strip (auto-positioned above template footer placeholders!)
            cit = compact_citation(source_refs)
            if cit:
                tb_cit = slide.shapes.add_textbox(Inches(0.55), Inches(cit_y), Inches(sw_in - 1.5), Inches(0.30))
                tf_cit = tb_cit.text_frame
                tf_cit.word_wrap = True
                pcit = tf_cit.paragraphs[0]
                pcit.text = cit
                for r in pcit.runs:
                    set_run_font(r, font_name)
                    r.font.size = Pt(10.0)
                    r.font.italic = True
                    r.font.color.rgb = c_muted

        # ---- STRUCTURED SPEAKER NOTES ----
        notes_txt = format_speaker_notes(sl.get("speaker_notes"))
        if notes_txt:
            ns = slide.notes_slide
            ns.notes_text_frame.text = notes_txt

        evidence_entries.append({
            "slide_number": idx,
            "section": sl.get("section", "content"),
            "layout_type": ltype,
            "layout_used": layout.name,
            "template_placeholder_reused": bool(has_template and (ltype == "title" or reused_native_ph)),
            "title": title_txt,
            "claim": claim_txt,
            "has_figure": bool((fig_spec and fig_spec.get("image_path")) or figs_multi),
            "figure_count": len(figs_multi) if figs_multi else (1 if (fig_spec and fig_spec.get("image_path")) else 0),
            "has_table": bool(tbl_spec and tbl_spec.get("rows")),
            "has_speaker_notes": bool(notes_txt),
            "source_refs": source_refs,
        })

    evidence_map = {
        "schema_version": "1.1.0",
        "case_id": spec.get("case_id"),
        "deck_title": spec.get("deck_title"),
        "audience": spec.get("audience"),
        "duration_minutes": spec.get("duration_minutes"),
        "template_used": str(template_path) if has_template else None,
        "template_sha256": sha256_file(template_path) if has_template else None,
        "template_theme_colors": inherited_theme if has_template else None,
        "template_theme_fonts": inherited_fonts if has_template else None,
        "font_used": font_name,
        "slide_count": len(evidence_entries),
        "sources": spec.get("sources", []),
        "slides": evidence_entries,
        "uncertainties": list(spec.get("uncertainties", [])) + auto_uncertainties,
    }
    return prs, evidence_map


def main() -> int:
    parser = argparse.ArgumentParser(description="Build editable academic PPTX from deck_spec.json.")
    parser.add_argument("--spec", required=True, help="Path to deck_spec.json")
    parser.add_argument("--template", default="", help="Optional institutional/conference .pptx template")
    parser.add_argument("--out-pptx", required=True, help="Output editable .pptx path")
    parser.add_argument("--out-evidence", required=True, help="Output slide_evidence_map.json path")
    parser.add_argument("--font-name", default="", help="Optional explicit font family override")
    args = parser.parse_args()

    spec = json.loads(Path(args.spec).read_text(encoding="utf-8-sig"))
    tmpl_str = args.template or str(spec.get("template_pptx") or "").strip()
    tmpl_path = Path(tmpl_str) if tmpl_str else None
    if tmpl_path and not tmpl_path.exists():
        raise FileNotFoundError(f"Specified template PPTX not found: {tmpl_path}")

    prs, ev_map = build_presentation(spec, template_path=tmpl_path, font_override=args.font_name)

    out_pptx = Path(args.out_pptx)
    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    ev_map["output_pptx"] = str(out_pptx)
    ev_map["output_pptx_sha256"] = sha256_file(out_pptx)

    out_ev = Path(args.out_evidence)
    out_ev.parent.mkdir(parents=True, exist_ok=True)
    out_ev.write_text(json.dumps(ev_map, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps({
        "status": "ok",
        "pptx": str(out_pptx),
        "slides": ev_map["slide_count"],
        "template_preserved": bool(tmpl_path),
        "font_used": ev_map["font_used"],
        "evidence_map": str(out_ev),
    }, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
