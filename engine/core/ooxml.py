"""Stateless OOXML, typography, vector geometry, and image fitting primitives.

All theme-dependent styling (accent color, fonts, panel colors, readability floors)
is passed explicitly via ``RenderContext`` rather than module-level mutable globals.
"""

from __future__ import annotations

from dataclasses import dataclass
import math
import os
import re
from typing import List, Optional, Tuple

from lxml import etree
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Cm, Pt

# Standard 16:9 widescreen dimensions
SLIDE_W_CM = 33.8667
SLIDE_H_CM = 19.05
SLIDE_W_EMU = Cm(33.866667)
SLIDE_H_EMU = Cm(19.05)

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
NSMAP = {"a": A_NS, "p": P_NS}

# Neutral base colors shared across themes
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)
DARK_SLATE = RGBColor(0x44, 0x54, 0x6A)
ACCENT_CYAN = RGBColor(0x00, 0xB0, 0xF0)
LIGHT_GRAY_BG = RGBColor(0xE9, 0xEA, 0xEC)
DEFAULT_INNER_GRAY = RGBColor(0xF2, 0xF3, 0xF5)
DEFAULT_BODY_TEXT = RGBColor(0x2B, 0x30, 0x38)
PLACEHOLDER_BG = RGBColor(0xF5, 0xF7, 0xFA)
PLACEHOLDER_BORDER = RGBColor(0xB8, 0xC4, 0xD4)
MUTED_TEXT = RGBColor(0x5A, 0x67, 0x7A)

DEFAULT_FONT = "微软雅黑"


@dataclass
class RenderContext:
    """Explicit per-deck rendering context injected into all primitives."""

    accent_color: RGBColor
    font_cn: str = DEFAULT_FONT
    font_en: str = DEFAULT_FONT
    inner_panel_color: RGBColor = DEFAULT_INNER_GRAY
    body_text_color: RGBColor = DEFAULT_BODY_TEXT
    min_global_pt: float = 14.0
    min_body_pt: float = 16.0


def parse_hex_color(val: Optional[str], default: RGBColor) -> RGBColor:
    if not val:
        return default
    s = str(val).strip().lstrip("#")
    if len(s) == 6:
        try:
            return RGBColor(int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
        except ValueError:
            return default
    return default


def set_run_font(
    run,
    size_pt: float,
    bold: bool = False,
    color: RGBColor = BLACK,
    font_cn: str = DEFAULT_FONT,
    font_en: str = DEFAULT_FONT,
    highlight_hex: Optional[str] = None,
) -> None:
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font_en
    rPr = run._r.get_or_add_rPr()
    # OOXML CT_TextCharacterProperties requires <a:highlight> BEFORE <a:latin>/<a:ea>/<a:cs>
    if highlight_hex:
        h_hex = str(highlight_hex).strip().lstrip("#").upper()
        for old_hl in rPr.findall(f"{{{A_NS}}}highlight"):
            rPr.remove(old_hl)
        hl = etree.Element(f"{{{A_NS}}}highlight")
        etree.SubElement(hl, f"{{{A_NS}}}srgbClr", val=h_hex)
        inserted = False
        for idx, child in enumerate(list(rPr)):
            local = child.tag.split("}")[-1]
            if local in (
                "uLnTx",
                "uLn",
                "uFillTx",
                "uFill",
                "latin",
                "ea",
                "cs",
                "sym",
                "hlinkClick",
                "hlinkMouseOver",
                "rtl",
                "extLst",
            ):
                rPr.insert(idx, hl)
                inserted = True
                break
        if not inserted:
            rPr.append(hl)
    for tag, typeface in (("latin", font_en), ("ea", font_cn), ("cs", font_en)):
        el = rPr.find(f"{{{A_NS}}}{tag}")
        if el is None:
            el = etree.SubElement(rPr, f"{{{A_NS}}}{tag}")
        el.attrib["typeface"] = typeface


def add_markdown_runs(
    p,
    text: str,
    size_pt: float,
    ctx: RenderContext,
    base_bold: bool = False,
    color: RGBColor = BLACK,
    font_cn: Optional[str] = None,
    font_en: Optional[str] = None,
    highlight_hex: Optional[str] = None,
    accent_color: Optional[RGBColor] = None,
) -> None:
    """Parse inline **bold** and ==accent== markup inside a paragraph."""
    acc = accent_color if accent_color is not None else ctx.accent_color
    fcn = font_cn or ctx.font_cn
    fen = font_en or ctx.font_en
    tokens = re.split(r"(\*\*.*?\*\*|==.*?==)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            r = p.add_run()
            r.text = tok[2:-2]
            set_run_font(r, size_pt, bold=True, color=color, font_cn=fcn, font_en=fen, highlight_hex=highlight_hex)
        elif tok.startswith("==") and tok.endswith("==") and len(tok) > 4:
            r = p.add_run()
            r.text = tok[2:-2]
            set_run_font(r, size_pt, bold=True, color=acc, font_cn=fcn, font_en=fen, highlight_hex=highlight_hex)
        else:
            r = p.add_run()
            r.text = tok
            set_run_font(r, size_pt, bold=base_bold, color=color, font_cn=fcn, font_en=fen, highlight_hex=highlight_hex)


def set_no_line(shape) -> None:
    shape.line.fill.background()


def set_no_shadow(shape) -> None:
    """Explicitly suppress theme default shape shadow (<a:effectLst/>)."""
    spPr = shape._element.spPr
    for old in spPr.findall(f"{{{A_NS}}}effectLst"):
        spPr.remove(old)
    etree.SubElement(spPr, f"{{{A_NS}}}effectLst")


def set_solid_line(shape, color: RGBColor, width_pt: float = 0.75) -> None:
    shape.line.color.rgb = color
    shape.line.width = Pt(width_pt)


def apply_card_shadow(
    shape,
    blur_pt: float = 5.0,
    alpha_pct: int = 40,
    dist_pt: float = 0.0,
    dir_deg: float = 90.0,
) -> None:
    """Inject clean outer shadow via OOXML <a:effectLst>."""
    spPr = shape._element.spPr
    for old in spPr.findall(f"{{{A_NS}}}effectLst"):
        spPr.remove(old)
    eff = etree.SubElement(spPr, f"{{{A_NS}}}effectLst")
    blur_emu = str(int(round(blur_pt * 12700)))
    attrs = {
        "blurRad": blur_emu,
        "algn": "ctr",
        "rotWithShape": "0",
    }
    if dist_pt > 0:
        attrs["dist"] = str(int(round(dist_pt * 12700)))
        attrs["dir"] = str(int(round(dir_deg * 60000)))
    shdw = etree.SubElement(eff, f"{{{A_NS}}}outerShdw", **attrs)
    clr = etree.SubElement(shdw, f"{{{A_NS}}}prstClr", val="black")
    etree.SubElement(clr, f"{{{A_NS}}}alpha", val=str(int(alpha_pct * 1000)))


def set_text_frame_margins(
    tf,
    left_cm: float = 0.12,
    right_cm: float = 0.12,
    top_cm: float = 0.06,
    bottom_cm: float = 0.06,
    word_wrap: bool = True,
) -> None:
    tf.margin_left = Cm(left_cm)
    tf.margin_right = Cm(right_cm)
    tf.margin_top = Cm(top_cm)
    tf.margin_bottom = Cm(bottom_cm)
    tf.word_wrap = word_wrap


def set_line_spacing(p, multiple: float) -> None:
    pPr = p._p.get_or_add_pPr()
    for old in pPr.findall(f"{{{A_NS}}}lnSpc"):
        pPr.remove(old)
    lnSpc = etree.SubElement(pPr, f"{{{A_NS}}}lnSpc")
    etree.SubElement(lnSpc, f"{{{A_NS}}}spcPct", val=str(int(round(multiple * 100000))))


def set_para_spacing(p, before_pt: float = 0.0, after_pt: float = 0.0) -> None:
    p.space_before = Pt(before_pt)
    p.space_after = Pt(after_pt)


def visual_cjk_len(text: str) -> float:
    """Estimate text width in full-width CJK character units (ignoring ** and == markup)."""
    clean = text.replace("**", "").replace("==", "")
    total = 0.0
    for ch in clean:
        if ord(ch) > 127:
            total += 1.0
        elif ch in "ilI.,;:!'| ":
            total += 0.35
        else:
            total += 0.56
    return total


def estimate_wrapped_lines(text: str, box_w_cm: float, font_pt: float, pad_x_cm: float = 0.24) -> int:
    usable_cm = max(box_w_cm - pad_x_cm, 1.0)
    char_cm = font_pt * 0.03528 * 1.05
    chars_per_line = max(usable_cm / char_cm, 1.0)
    lines = 0
    for seg in text.split("\n"):
        vlen = visual_cjk_len(seg)
        lines += max(1, math.ceil(vlen / chars_per_line))
    return lines


def estimate_text_height_cm(
    text: str,
    box_w_cm: float,
    font_pt: float,
    line_spacing: float = 1.2,
    pad_y_cm: float = 0.14,
    pad_x_cm: float = 0.24,
) -> float:
    n_lines = estimate_wrapped_lines(text, box_w_cm, font_pt, pad_x_cm=pad_x_cm)
    line_h_cm = font_pt * 0.03528 * max(line_spacing, 1.08) * 1.16
    return n_lines * line_h_cm + pad_y_cm


def add_orthogonal_arrow(
    slide,
    points: List[Tuple[float, float]],
    color: RGBColor,
    thickness_cm: float = 0.075,
    arrow_head: bool = True,
    head_size_cm: float = 0.28,
) -> None:
    """Draw a pixel-exact orthogonal polyline + optional triangle arrowhead."""
    if len(points) < 2:
        return
    half_t = thickness_cm / 2.0

    pts = list(points)
    head_dir = None
    tip_x, tip_y = pts[-1]
    if arrow_head:
        px, py = pts[-2]
        dx, dy = tip_x - px, tip_y - py
        trim = head_size_cm * 0.65
        if abs(dx) >= abs(dy):
            head_dir = "right" if dx > 0 else "left"
            pts[-1] = (tip_x - trim if dx > 0 else tip_x + trim, tip_y)
        else:
            head_dir = "down" if dy > 0 else "up"
            pts[-1] = (tip_x, tip_y - trim if dy > 0 else tip_y + trim)

    for (x1, y1), (x2, y2) in zip(pts[:-1], pts[1:]):
        if abs(x2 - x1) >= abs(y2 - y1):
            lx = min(x1, x2) - half_t
            rw = abs(x2 - x1) + thickness_cm
            ly = y1 - half_t
            rh = thickness_cm
        else:
            lx = x1 - half_t
            rw = thickness_cm
            ly = min(y1, y2) - half_t
            rh = abs(y2 - y1) + thickness_cm
        if rw > 0.01 and rh > 0.01:
            seg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(lx), Cm(ly), Cm(rw), Cm(rh))
            seg.fill.solid()
            seg.fill.fore_color.rgb = color
            set_no_line(seg)
            set_no_shadow(seg)

    if arrow_head and head_dir:
        w = head_size_cm
        h = head_size_cm
        if head_dir == "down":
            cx, cy, rot = tip_x, tip_y - h / 2.0, 180.0
        elif head_dir == "up":
            cx, cy, rot = tip_x, tip_y + h / 2.0, 0.0
        elif head_dir == "right":
            cx, cy, rot = tip_x - w / 2.0, tip_y, 90.0
        else:
            cx, cy, rot = tip_x + w / 2.0, tip_y, 270.0
        tri = slide.shapes.add_shape(
            MSO_SHAPE.ISOSCELES_TRIANGLE, Cm(cx - w / 2.0), Cm(cy - h / 2.0), Cm(w), Cm(h)
        )
        tri.rotation = rot
        tri.fill.solid()
        tri.fill.fore_color.rgb = color
        set_no_line(tri)
        set_no_shadow(tri)


def add_rounded_rect(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    fill_color: RGBColor,
    border_color: Optional[RGBColor] = None,
    border_pt: float = 1.0,
    radius_adj: float = 0.04,
    shadow: bool = False,
    shadow_blur_pt: float = 3.5,
    shadow_alpha_pct: int = 18,
    shadow_dist_pt: float = 1.2,
):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(h))
    try:
        sh.adjustments[0] = radius_adj
    except Exception:
        pass
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill_color
    if border_color is not None:
        set_solid_line(sh, border_color, border_pt)
    else:
        set_no_line(sh)
    if shadow:
        apply_card_shadow(sh, blur_pt=shadow_blur_pt, alpha_pct=shadow_alpha_pct, dist_pt=shadow_dist_pt)
    else:
        set_no_shadow(sh)
    return sh


def add_tag_badge(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    ctx: RenderContext,
    fill_color: Optional[RGBColor] = None,
    text_color: RGBColor = WHITE,
    size_pt: float = 14.5,
    shape_type: str = "rect",
):
    """Draw a flat colored badge (rect | pill | hexagon)."""
    fclr = fill_color if fill_color is not None else ctx.accent_color
    if shape_type == "hexagon":
        sh = slide.shapes.add_shape(MSO_SHAPE.HEXAGON, Cm(x), Cm(y), Cm(w), Cm(h))
        try:
            sh.adjustments[0] = 0.16
        except Exception:
            pass
    elif shape_type == "pill":
        sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(h))
        try:
            sh.adjustments[0] = 0.45
        except Exception:
            pass
    else:
        sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = fclr
    set_no_line(sh)
    set_no_shadow(sh)
    tf = sh.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    set_text_frame_margins(tf, 0.10, 0.10, 0.02, 0.02)
    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        set_line_spacing(p, 1.08)
        set_para_spacing(p, 0, 0)
        add_markdown_runs(p, line, size_pt=size_pt, ctx=ctx, base_bold=True, color=text_color)
    return sh


def resolve_image_path(img_path: Optional[str], base_dir: str) -> Optional[str]:
    if not img_path:
        return None
    if os.path.isabs(img_path):
        return img_path
    cand = os.path.normpath(os.path.join(base_dir, img_path))
    if os.path.exists(cand):
        return cand
    return img_path


def compute_contained_rect(
    img_path: Optional[str],
    box_x: float,
    box_y: float,
    box_w: float,
    box_h: float,
    base_dir: str,
    crop: Optional[List[float]] = None,
) -> Tuple[float, float, float, float]:
    """Compute aspect-ratio-locked (rx, ry, rw, rh) inside a bounding box."""
    resolved = resolve_image_path(img_path, base_dir)
    if not resolved or not os.path.exists(resolved):
        return (box_x, box_y, box_w, box_h)
    with Image.open(resolved) as im:
        px_w, px_h = im.size
    cl, ct, cr, cb = (crop + [0, 0, 0, 0])[:4] if crop else (0.0, 0.0, 0.0, 0.0)
    eff_w = max(px_w * max(1.0 - cl - cr, 0.05), 1.0)
    eff_h = max(px_h * max(1.0 - ct - cb, 0.05), 1.0)
    aspect = eff_w / eff_h
    if box_w / max(box_h, 0.05) >= aspect:
        rh = box_h
        rw = rh * aspect
    else:
        rw = box_w
        rh = rw / aspect
    rx = box_x + (box_w - rw) / 2.0
    ry = box_y + (box_h - rh) / 2.0
    return (rx, ry, rw, rh)


def add_contained_picture(
    slide,
    img_path: Optional[str],
    box_x: float,
    box_y: float,
    box_w: float,
    box_h: float,
    base_dir: str,
    warnings: List[str],
    ctx: RenderContext,
    border: bool = False,
    border_color: RGBColor = BLACK,
    border_pt: float = 0.75,
    crop: Optional[List[float]] = None,
    placeholder_text: Optional[str] = None,
) -> Tuple[float, float, float, float]:
    """Place an image strictly aspect-ratio-preserving ('contain') centered in box."""
    resolved = resolve_image_path(img_path, base_dir)
    if not resolved or not os.path.exists(resolved):
        label = placeholder_text or (f"[缺失图片: {os.path.basename(img_path)}]" if img_path else "[图片占位]")
        if img_path:
            warnings.append(f"Missing image '{img_path}' -> rendered placeholder box.")
        sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(box_x), Cm(box_y), Cm(box_w), Cm(box_h))
        sh.fill.solid()
        sh.fill.fore_color.rgb = PLACEHOLDER_BG
        set_solid_line(sh, PLACEHOLDER_BORDER, 1.0)
        set_no_shadow(sh)
        tf = sh.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_text_frame_margins(tf, 0.16, 0.16, 0.08, 0.08)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        add_markdown_runs(p, label, size_pt=14, ctx=ctx, color=MUTED_TEXT)
        return (box_x, box_y, box_w, box_h)

    rx, ry, rw, rh = compute_contained_rect(resolved, box_x, box_y, box_w, box_h, base_dir, crop=crop)
    pic = slide.shapes.add_picture(resolved, Cm(rx), Cm(ry), width=Cm(rw), height=Cm(rh))
    if crop:
        cl, ct, cr, cb = (crop + [0, 0, 0, 0])[:4]
        pic.crop_left = cl
        pic.crop_top = ct
        pic.crop_right = cr
        pic.crop_bottom = cb
    if border:
        set_solid_line(pic, border_color, border_pt)
    return (rx, ry, rw, rh)


def add_textbox(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    ctx: RenderContext,
    size_pt: float = 16.0,
    bold: bool = False,
    color: RGBColor = BLACK,
    align: PP_ALIGN = PP_ALIGN.CENTER,
    valign: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    bg_color: Optional[RGBColor] = None,
    border_color: Optional[RGBColor] = None,
    border_pt: float = 0.75,
    line_spacing: float = 1.15,
    highlight_hex: Optional[str] = None,
    pad_x_cm: float = 0.10,
    pad_y_cm: float = 0.04,
    word_wrap: bool = True,
):
    sh = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    if bg_color is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = bg_color
    if border_color is not None:
        set_solid_line(sh, border_color, border_pt)
    tf = sh.text_frame
    tf.vertical_anchor = valign
    set_text_frame_margins(tf, pad_x_cm, pad_x_cm, pad_y_cm, pad_y_cm, word_wrap=word_wrap)
    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        set_line_spacing(p, line_spacing)
        set_para_spacing(p, 0, 0)
        add_markdown_runs(
            p,
            line,
            size_pt=size_pt,
            ctx=ctx,
            base_bold=bold,
            color=color,
            highlight_hex=highlight_hex,
        )
    return sh
