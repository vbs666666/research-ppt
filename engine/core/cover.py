"""Unified, theme-agnostic editable cover slide renderer.

Replaces legacy standalone ``prepend_cover.py`` and reads its entire color palette
directly from ``theme_spec.cover_palette`` (with safe fallbacks).
"""

from __future__ import annotations

import os
from typing import Any, Dict, List

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Cm, Pt

from .base_theme import ThemeSpec
from .ooxml import (
    SLIDE_W_CM,
    WHITE,
    RenderContext,
    add_contained_picture,
    add_textbox,
    resolve_image_path,
    set_no_line,
    set_no_shadow,
    set_run_font,
    set_text_frame_margins,
    visual_cjk_len,
)


def _pick_blank_layout(prs: Presentation):
    """Prefer a genuinely blank slide layout so cover never inherits content bars/placeholders."""
    for layout in prs.slide_layouts:
        if len(layout.placeholders) == 0 and len(layout.shapes) == 0:
            return layout
    for layout in prs.slide_layouts:
        if "blank" in (layout.name or "").lower():
            return layout
    return prs.slide_layouts[0]


def render_cover_slide(
    prs: Presentation,
    cover_spec: Dict[str, Any],
    theme_spec: ThemeSpec,
    ctx: RenderContext,
    base_dir: str,
    warnings: List[str],
    prepend: bool = False,
) -> None:
    """Render an editable cover slide matching the active theme's palette."""
    layout = _pick_blank_layout(prs)
    slide = prs.slides.add_slide(layout)

    # Strip any inherited placeholder shapes (e.g. title placeholder if fallback layout was used)
    for ph in list(slide.placeholders):
        sp = ph._element
        sp.getparent().remove(sp)

    primary = theme_spec.cover_color("primary", ctx.accent_color)
    primary_light = theme_spec.cover_color("primary_light", RGBColor(0xEB, 0xF3, 0xFA))
    line_clr = theme_spec.cover_color("line", RGBColor(0xC8, 0xCC, 0xD0))
    border_clr = theme_spec.cover_color("border", RGBColor(0xC5, 0xC9, 0xCE))
    dark_clr = theme_spec.cover_color("dark", RGBColor(0x1A, 0x1A, 0x1A))
    muted_clr = theme_spec.cover_color("muted", RGBColor(0x4A, 0x52, 0x5D))

    title = str(cover_spec.get("title", "")).strip()
    subtitle_en = str(cover_spec.get("subtitle_en", "")).strip()
    subtitle_cn = str(cover_spec.get("subtitle_cn", "")).strip()
    badge = str(cover_spec.get("badge", "")).strip()
    meta1 = str(cover_spec.get("meta1", "")).strip()
    meta2 = str(cover_spec.get("meta2", "")).strip()
    banner_raw = str(cover_spec.get("banner", "")).strip()
    banner_caption = str(cover_spec.get("banner_caption", "")).strip()

    title_size_pt = float(cover_spec.get("title_size_pt", 40.0))
    subtitle_en_size_pt = float(cover_spec.get("subtitle_en_size_pt", 20.0))
    subtitle_cn_size_pt = float(cover_spec.get("subtitle_cn_size_pt", 21.0))

    resolved_banner = resolve_image_path(banner_raw, base_dir) if banner_raw else None
    has_banner = bool(resolved_banner and os.path.isfile(resolved_banner))
    if banner_raw and not has_banner:
        warnings.append(f"Cover slide: missing banner image '{banner_raw}', omitted showcase card.")

    # Top thin primary accent bar across full 16:9 width (strictly no logo)
    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(0.0), Cm(0.0), Cm(SLIDE_W_CM), Cm(0.28))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = primary
    set_no_line(top_bar)
    set_no_shadow(top_bar)

    y_offset = 0.0 if has_banner else 2.60

    # Left vertical accent bar next to title block
    vbar_h = 7.90 if (meta1 or meta2) else 5.40
    vbar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(1.30), Cm(1.90 + y_offset), Cm(0.32), Cm(vbar_h))
    vbar.fill.solid()
    vbar.fill.fore_color.rgb = primary
    set_no_line(vbar)
    set_no_shadow(vbar)

    # Optional category pill badge + minimalist horizontal rule
    if badge:
        pill_w = max(8.5, min(15.5, visual_cjk_len(badge) * 0.60 + 2.0))
        pill = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(2.10), Cm(1.86 + y_offset), Cm(pill_w), Cm(0.92))
        pill.fill.solid()
        pill.fill.fore_color.rgb = primary
        set_no_line(pill)
        set_no_shadow(pill)
        ptf = pill.text_frame
        ptf.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_text_frame_margins(ptf, 0.18, 0.18, 0.04, 0.04, word_wrap=False)
        pp = ptf.paragraphs[0]
        pp.alignment = PP_ALIGN.CENTER
        pr = pp.add_run()
        pr.text = badge
        set_run_font(pr, 16.0, bold=True, color=WHITE, font_cn=ctx.font_cn, font_en=ctx.font_en)

        rule_x = 2.10 + pill_w + 0.35
        rule_w = max(1.0, 32.57 - rule_x)
        rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(rule_x), Cm(2.30 + y_offset), Cm(rule_w), Cm(0.05))
        rule.fill.solid()
        rule.fill.fore_color.rgb = line_clr
        set_no_line(rule)
        set_no_shadow(rule)

    # Main Title + Subtitles
    add_textbox(
        slide,
        2.05,
        2.98 + y_offset,
        30.80,
        1.90,
        title,
        ctx=ctx,
        size_pt=title_size_pt,
        bold=True,
        color=primary,
        align=PP_ALIGN.LEFT,
        valign=MSO_ANCHOR.MIDDLE,
        line_spacing=1.08,
        pad_x_cm=0.05,
        word_wrap=False,
    )
    if subtitle_en:
        add_textbox(
            slide,
            2.05,
            4.92 + y_offset,
            30.80,
            1.10,
            subtitle_en,
            ctx=ctx,
            size_pt=subtitle_en_size_pt,
            bold=True,
            color=dark_clr,
            align=PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.15,
            pad_x_cm=0.05,
            word_wrap=False,
        )
    if subtitle_cn:
        cn_y = (6.10 if subtitle_en else 5.10) + y_offset
        add_textbox(
            slide,
            2.05,
            cn_y,
            30.80,
            1.05,
            subtitle_cn,
            ctx=ctx,
            size_pt=subtitle_cn_size_pt,
            bold=False,
            color=muted_clr,
            align=PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.15,
            pad_x_cm=0.05,
            word_wrap=False,
        )

    # Optional Author / Metadata box
    meta_lines = []
    if meta1:
        meta_lines.append((meta1, 16.0, True, dark_clr))
    if meta2:
        meta_lines.append((meta2, 16.0, False, muted_clr))
    if meta_lines:
        box_h = 2.15 if len(meta_lines) >= 2 else 1.25
        meta_box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Cm(2.10), Cm(7.68 + y_offset), Cm(30.47), Cm(box_h)
        )
        try:
            meta_box.adjustments[0] = 0.08
        except Exception:
            pass
        meta_box.fill.solid()
        meta_box.fill.fore_color.rgb = primary_light
        set_no_line(meta_box)
        set_no_shadow(meta_box)

        tb = slide.shapes.add_textbox(Cm(2.45), Cm(7.80 + y_offset), Cm(29.85), Cm(box_h - 0.25))
        tf = tb.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_text_frame_margins(tf, 0.05, 0.05, 0.04, 0.04, word_wrap=True)
        for idx, (txt, sz, bld, clr) in enumerate(meta_lines):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = txt
            set_run_font(r, sz, bold=bld, color=clr, font_cn=ctx.font_cn, font_en=ctx.font_en)

    # Optional bottom panoramic showcase card
    if has_banner and resolved_banner:
        img_card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Cm(1.30), Cm(10.45), Cm(31.27), Cm(7.50))
        try:
            img_card.adjustments[0] = 0.03
        except Exception:
            pass
        img_card.fill.solid()
        img_card.fill.fore_color.rgb = WHITE
        img_card.line.color.rgb = border_clr
        img_card.line.width = Pt(1.0)
        set_no_shadow(img_card)

        img_top = 10.75
        img_max_h = 6.90
        if banner_caption:
            add_textbox(
                slide,
                1.65,
                10.66,
                30.50,
                0.78,
                banner_caption,
                ctx=ctx,
                size_pt=16.5,
                bold=True,
                color=primary,
                align=PP_ALIGN.LEFT,
                valign=MSO_ANCHOR.MIDDLE,
                line_spacing=1.10,
            )
            img_top = 11.65
            img_max_h = 6.00

        add_contained_picture(
            slide,
            resolved_banner,
            1.65,
            img_top,
            30.55,
            img_max_h,
            base_dir=base_dir,
            warnings=warnings,
            ctx=ctx,
        )

    if prepend:
        sldIdLst = prs.slides._sldIdLst
        cover_sldId = sldIdLst[-1]
        sldIdLst.remove(cover_sldId)
        sldIdLst.insert(0, cover_sldId)
