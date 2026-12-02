"""Shared inner block primitives (figure, figure_row, figure_mosaic, bullets,
flow_callout, text_banner) and vertical block layout/slot-size calculator.
"""

from __future__ import annotations

import math
from typing import Any, Dict, List, Optional, Tuple

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Cm

from .ooxml import (
    ACCENT_CYAN,
    BLACK,
    DARK_SLATE,
    LIGHT_GRAY_BG,
    WHITE,
    RenderContext,
    add_contained_picture,
    add_markdown_runs,
    add_rounded_rect,
    add_textbox,
    compute_contained_rect,
    estimate_text_height_cm,
    parse_hex_color,
    set_line_spacing,
    set_no_line,
    set_no_shadow,
    set_para_spacing,
    set_run_font,
    set_solid_line,
    set_text_frame_margins,
)

CM_PER_INCH = 2.54


def is_fixed_height_block(block: Dict[str, Any]) -> bool:
    btype = block.get("type", "figure")
    if "height_cm" in block:
        return True
    return btype in ("bullets", "flow_callout", "text_banner")


def compute_fixed_block_height(block: Dict[str, Any], avail_w: float) -> float:
    if "height_cm" in block:
        return float(block["height_cm"])
    btype = block.get("type")
    if btype == "text_banner":
        sz = float(block.get("font_size_pt", 16))
        txt = block.get("text", "")
        prefix = "• " if block.get("bullet") else ""
        return estimate_text_height_cm(prefix + txt, avail_w, sz, line_spacing=1.25, pad_y_cm=0.12)
    if btype == "flow_callout":
        top_h = estimate_text_height_cm(block.get("top_text", ""), avail_w, float(block.get("top_size_pt", 16)), 1.15, 0.24)
        bot_h = estimate_text_height_cm(block.get("bottom_text", ""), avail_w, float(block.get("bottom_size_pt", 18)), 1.15, 0.24)
        arrow_h = 0.80
        return max(top_h, 0.95) + arrow_h + max(bot_h, 0.95)
    if btype == "bullets":
        panel_pad_x = 0.44 if block.get("panel_bg") else 0.0
        panel_pad_y = 0.36 if block.get("panel_bg") else 0.0
        side_w = 1.65 if block.get("side_tag") else 0.0
        txt_w = max(avail_w - side_w - panel_pad_x, 2.0)
        sz = float(block.get("font_size_pt", 16))
        ls = float(block.get("line_spacing", 1.38))
        total = 0.14 + panel_pad_y
        if block.get("heading"):
            total += estimate_text_height_cm(block["heading"], txt_w, float(block.get("heading_size_pt", 18)), 1.15, 0.14)
        bstyle = block.get("bullet_style", "none")
        for item in block.get("items", []):
            txt = f"{item['lead']}—{item['text']}" if isinstance(item, dict) else str(item)
            prefix = "✓ " if bstyle == "check" else ("▸ " if bstyle in ("arrow", "dot", "numbered") else "")
            total += estimate_text_height_cm(prefix + txt, txt_w, sz, ls, pad_y_cm=0.07)
        if block.get("side_tag"):
            total = max(total, 3.10)
        return total
    return 2.0


def compute_block_allocations(
    blocks: List[Dict[str, Any]],
    inner_y: float,
    inner_w: float,
    inner_h: float,
    gap: float,
    expand_single_panel: bool = False,
) -> Tuple[List[Tuple[float, float]], List[str]]:
    """Compute (y, h) for every block inside a card without drawing shapes.

    Used by both layout rendering and the 1:1 figure slot-size calculator.
    """
    notes: List[str] = []
    if not blocks:
        return [], notes

    total_gaps = gap * (len(blocks) - 1)
    usable_h = max(inner_h - total_gaps, 1.0)

    heights: List[Optional[float]] = []
    fixed_sum = 0.0
    flex_weight_sum = 0.0
    for blk in blocks:
        if is_fixed_height_block(blk):
            fh = compute_fixed_block_height(blk, inner_w)
            heights.append(fh)
            fixed_sum += fh
        else:
            heights.append(None)
            flex_weight_sum += float(blk.get("weight", 1.0))

    cur_y = inner_y
    eff_gap = gap
    if flex_weight_sum == 0:
        if fixed_sum > usable_h:
            scale = usable_h / fixed_sum
            heights = [float(h_val) * scale for h_val in heights]  # type: ignore
            notes.append(f"fixed blocks scaled ({scale:.2f}x) to fit.")
        elif len(blocks) == 1 and blocks[0].get("type") == "bullets" and (
            blocks[0].get("side_tag") or (expand_single_panel and blocks[0].get("panel_bg"))
        ):
            heights = [usable_h]
        else:
            spare = usable_h - fixed_sum
            if len(blocks) == 1:
                cur_y = inner_y + spare / 2.0
            else:
                extra_gap = min(spare / (len(blocks) + 1), 0.70)
                eff_gap += extra_gap
                cur_y = inner_y + (spare - extra_gap * (len(blocks) - 1)) / 2.0
    else:
        rem_for_flex = usable_h - fixed_sum
        if rem_for_flex < 1.2 * sum(1 for hv in heights if hv is None):
            notes.append(f"tight vertical space ({rem_for_flex:.2f}cm left for figures).")
            rem_for_flex = max(rem_for_flex, 1.0)
        for i, blk in enumerate(blocks):
            if heights[i] is None:
                heights[i] = rem_for_flex * (float(blk.get("weight", 1.0)) / flex_weight_sum)

    rects: List[Tuple[float, float]] = []
    for bh in heights:
        rects.append((cur_y, float(bh)))
        cur_y += float(bh) + eff_gap
    return rects, notes


def compute_figure_image_slots(
    blocks: List[Dict[str, Any]],
    inner_x: float,
    inner_y: float,
    inner_w: float,
    inner_h: float,
    gap: float,
    expand_single_panel: bool = False,
) -> List[Dict[str, Any]]:
    """Return exact drawable image slot sizes (cm & inches) for figure-bearing blocks."""
    allocs, _ = compute_block_allocations(
        blocks, inner_y, inner_w, inner_h, gap, expand_single_panel=expand_single_panel
    )
    slots: List[Dict[str, Any]] = []
    for b_idx, (blk, (by, bh)) in enumerate(zip(blocks, allocs)):
        btype = blk.get("type", "figure")
        if btype == "figure":
            t_h = 0.0
            if blk.get("title"):
                t_sz = float(blk.get("title_size_pt", 16))
                t_prefix = "• " if blk.get("title_bullet") else ""
                t_h = estimate_text_height_cm(t_prefix + blk["title"], inner_w, t_sz, 1.12, 0.10) + 0.06
            c_h = 0.0
            if blk.get("caption"):
                c_sz = float(blk.get("caption_size_pt", 14))
                c_h = estimate_text_height_cm(blk["caption"], inner_w, c_sz, 1.15, 0.08) + 0.06
            img_h = max(bh - t_h - c_h, 0.8)
            slots.append(
                {
                    "block_index": b_idx,
                    "type": "figure",
                    "title": blk.get("title", ""),
                    "w_cm": round(inner_w, 2),
                    "h_cm": round(img_h, 2),
                    "w_in": round(inner_w / CM_PER_INCH, 2),
                    "h_in": round(img_h / CM_PER_INCH, 2),
                }
            )
        elif btype == "figure_row":
            items = blk.get("items", [])
            if not items:
                continue
            t_h = 0.0
            if blk.get("title"):
                t_h = estimate_text_height_cm(blk["title"], inner_w, float(blk.get("title_size_pt", 16)), 1.12, 0.10) + 0.06
            bc_h = 0.0
            if blk.get("bottom_caption"):
                bc_h = estimate_text_height_cm(blk["bottom_caption"], inner_w, float(blk.get("caption_size_pt", 14)), 1.15, 0.08) + 0.06
            max_row_h = max(bh - t_h - bc_h, 0.8)
            sep = blk.get("separator")
            default_gap = 1.15 if sep == "double_arrow" else (0.90 if sep else 0.24)
            rgap = float(blk.get("gap_cm", default_gap))
            weights = [float(it.get("weight", 1.0)) for it in items]
            w_sum = sum(weights)
            avail_w = inner_w - rgap * (len(items) - 1)
            max_sub_h = 0.0
            max_cap_h = 0.0
            slot_ws = []
            for idx, it in enumerate(items):
                sw = avail_w * (weights[idx] / w_sum)
                slot_ws.append(sw)
                if it.get("subtitle"):
                    max_sub_h = max(max_sub_h, estimate_text_height_cm(it["subtitle"], sw, float(it.get("subtitle_size_pt", 15)), 1.10, 0.10))
                if it.get("caption"):
                    max_cap_h = max(max_cap_h, estimate_text_height_cm(it["caption"], sw, float(it.get("caption_size_pt", 14)), 1.10, 0.08))
            img_h = max(
                max_row_h - (max_sub_h + 0.06 if max_sub_h > 0 else 0.0) - (max_cap_h + 0.06 if max_cap_h > 0 else 0.0),
                0.6,
            )
            for idx, sw in enumerate(slot_ws):
                slots.append(
                    {
                        "block_index": b_idx,
                        "item_index": idx,
                        "type": "figure_row_item",
                        "title": items[idx].get("subtitle", blk.get("title", "")),
                        "w_cm": round(sw, 2),
                        "h_cm": round(img_h, 2),
                        "w_in": round(sw / CM_PER_INCH, 2),
                        "h_in": round(img_h / CM_PER_INCH, 2),
                    }
                )
    return slots


def render_block(
    slide,
    block: Dict[str, Any],
    x: float,
    y: float,
    w: float,
    h: float,
    base_dir: str,
    warnings: List[str],
    slide_idx: int,
    ctx: RenderContext,
) -> None:
    btype = block.get("type", "figure")
    if btype == "figure":
        render_figure(slide, block, x, y, w, h, base_dir, warnings, slide_idx, ctx)
    elif btype == "figure_row":
        render_figure_row(slide, block, x, y, w, h, base_dir, warnings, slide_idx, ctx)
    elif btype == "figure_mosaic":
        render_figure_mosaic(slide, block, x, y, w, h, base_dir, warnings, slide_idx, ctx)
    elif btype == "bullets":
        render_bullets(slide, block, x, y, w, h, warnings, slide_idx, ctx)
    elif btype == "flow_callout":
        render_flow_callout(slide, block, x, y, w, h, ctx)
    elif btype == "text_banner":
        render_text_banner(slide, block, x, y, w, h, ctx)
    else:
        warnings.append(f"Slide {slide_idx}: unknown block type '{btype}'")


def render_figure(slide, block, x, y, w, h, base_dir, warnings, slide_idx, ctx: RenderContext):
    title = block.get("title")
    t_h = 0.0
    t_gap = 0.06
    if title:
        t_sz = float(block.get("title_size_pt", 16))
        t_prefix = "• " if block.get("title_bullet") else ""
        t_h = estimate_text_height_cm(t_prefix + title, w, t_sz, line_spacing=1.12, pad_y_cm=0.10)

    caption = block.get("caption")
    cap_h = 0.0
    c_gap = 0.06
    if caption:
        c_sz = float(block.get("caption_size_pt", 14))
        cap_h = estimate_text_height_cm(caption, w, c_sz, line_spacing=1.15, pad_y_cm=0.08)

    max_img_h = max(h - (t_h + t_gap if title else 0.0) - (cap_h + c_gap if caption else 0.0), 0.8)
    _, _, _, actual_img_h = compute_contained_rect(
        block.get("image"), x, y, w, max_img_h, base_dir=base_dir, crop=block.get("crop")
    )

    group_h = actual_img_h + (t_h + t_gap if title else 0.0) + (cap_h + c_gap if caption else 0.0)
    cur_y = y + max(0.0, (h - group_h) / 2.0)

    if title:
        t_sz = float(block.get("title_size_pt", 16))
        t_prefix = "• " if block.get("title_bullet") else ""
        add_textbox(
            slide,
            x,
            cur_y,
            w,
            t_h,
            t_prefix + title,
            ctx=ctx,
            size_pt=t_sz,
            bold=bool(block.get("title_bold", False)),
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
        )
        cur_y += t_h + t_gap

    rx, ry, rw, rh = add_contained_picture(
        slide,
        block.get("image"),
        x,
        cur_y,
        w,
        actual_img_h,
        base_dir=base_dir,
        warnings=warnings,
        ctx=ctx,
        border=bool(block.get("border", False)),
        border_color=parse_hex_color(block.get("border_color"), BLACK),
        crop=block.get("crop"),
        placeholder_text=block.get("placeholder"),
    )

    sb = block.get("scale_bar")
    if sb:
        bar_w = rw * float(sb.get("width_frac", 0.12))
        bar_x = rx + rw - bar_w - 0.18
        bar_y = ry + rh - 0.22
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(bar_x), Cm(bar_y), Cm(bar_w), Cm(0.08))
        line.fill.solid()
        line.fill.fore_color.rgb = WHITE
        set_no_line(line)
        lbl = sb.get("label", "")
        if lbl:
            add_textbox(
                slide,
                bar_x - 0.50,
                bar_y - 0.62,
                bar_w + 1.00,
                0.56,
                lbl,
                ctx=ctx,
                size_pt=float(sb.get("size_pt", 14)),
                color=WHITE,
                align=PP_ALIGN.CENTER,
            )

    hnote = block.get("highlight_note")
    if hnote:
        if isinstance(hnote, str):
            hnote = {"text": hnote}
        nt_text = hnote.get("text", "")
        nt_sz = float(hnote.get("size_pt", 15))
        nw = rw * float(hnote.get("rw", 0.92))
        nh = estimate_text_height_cm(nt_text, nw, nt_sz, 1.1, 0.14)
        nx = rx + rw * float(hnote.get("rx", 0.04))
        ny = ry + rh * float(hnote.get("ry", 0.55))
        add_textbox(
            slide,
            nx,
            ny,
            nw,
            nh,
            nt_text,
            ctx=ctx,
            size_pt=nt_sz,
            color=BLACK,
            align=PP_ALIGN.CENTER,
            highlight_hex=hnote.get("bg", "FFFF00"),
        )

    for lb in block.get("labels", []):
        lx = rx + rw * float(lb.get("rx", 0.0))
        ly = ry + rh * float(lb.get("ry", 0.0))
        lw = rw * float(lb.get("rw", 0.30))
        lh = rh * float(lb.get("rh", 0.12))
        bg = parse_hex_color(lb.get("bg"), WHITE) if lb.get("bg", "FFFFFF") else None
        fg = parse_hex_color(lb.get("color"), BLACK)
        add_textbox(
            slide,
            lx,
            ly,
            lw,
            lh,
            lb.get("text", ""),
            ctx=ctx,
            size_pt=float(lb.get("size_pt", 14)),
            color=fg,
            bg_color=bg,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            pad_x_cm=0.04,
            pad_y_cm=0.02,
        )

    if caption:
        c_sz = float(block.get("caption_size_pt", 14))
        cap_bg = parse_hex_color(block.get("caption_bg"), WHITE) if block.get("caption_bg") else None
        add_textbox(
            slide,
            x,
            ry + rh + c_gap,
            w,
            cap_h,
            caption,
            ctx=ctx,
            size_pt=c_sz,
            color=BLACK,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            bg_color=cap_bg,
        )


def render_figure_row(slide, block, x, y, w, h, base_dir, warnings, slide_idx, ctx: RenderContext):
    items = block.get("items", [])
    if not items:
        return

    title = block.get("title")
    t_h = 0.0
    t_gap = 0.06
    if title:
        t_sz = float(block.get("title_size_pt", 16))
        t_h = estimate_text_height_cm(title, w, t_sz, 1.12, 0.10)

    bottom_cap = block.get("bottom_caption")
    bcap_h = 0.0
    bc_gap = 0.06
    if bottom_cap:
        bcap_h = estimate_text_height_cm(bottom_cap, w, float(block.get("caption_size_pt", 14)), 1.15, 0.08)

    max_row_h = max(h - (t_h + t_gap if title else 0.0) - (bcap_h + bc_gap if bottom_cap else 0.0), 0.8)

    n = len(items)
    sep = block.get("separator")
    default_gap = 1.15 if sep == "double_arrow" else (0.90 if sep else 0.24)
    gap = float(block.get("gap_cm", default_gap))
    weights = [float(it.get("weight", 1.0)) for it in items]
    total_w = sum(weights)
    avail_row_w = w - gap * (n - 1)

    slot_specs = []
    max_sub_h = 0.0
    max_cap_h = 0.0
    for idx, it in enumerate(items):
        slot_w = avail_row_w * (weights[idx] / total_w)
        sub_h = 0.0
        if it.get("subtitle"):
            sub_h = estimate_text_height_cm(it["subtitle"], slot_w, float(it.get("subtitle_size_pt", 15)), 1.10, 0.10)
        cap_h = 0.0
        if it.get("caption"):
            cap_h = estimate_text_height_cm(it["caption"], slot_w, float(it.get("caption_size_pt", 14)), 1.10, 0.08)
        max_sub_h = max(max_sub_h, sub_h)
        max_cap_h = max(max_cap_h, cap_h)
        slot_specs.append((slot_w, sub_h, cap_h))

    img_band_max_h = max(
        max_row_h - (max_sub_h + 0.06 if max_sub_h > 0 else 0.0) - (max_cap_h + 0.06 if max_cap_h > 0 else 0.0),
        0.6,
    )
    actual_img_hs = []
    for idx, it in enumerate(items):
        slot_w = slot_specs[idx][0]
        _, _, _, rh_i = compute_contained_rect(
            it.get("image"), 0, 0, slot_w, img_band_max_h, base_dir=base_dir, crop=it.get("crop")
        )
        actual_img_hs.append(rh_i)
    used_img_band_h = max(actual_img_hs) if actual_img_hs else img_band_max_h

    used_row_h = used_img_band_h + (max_sub_h + 0.06 if max_sub_h > 0 else 0.0) + (max_cap_h + 0.06 if max_cap_h > 0 else 0.0)
    group_h = used_row_h + (t_h + t_gap if title else 0.0) + (bcap_h + bc_gap if bottom_cap else 0.0)
    cur_y = y + max(0.0, (h - group_h) / 2.0)

    if title:
        t_sz = float(block.get("title_size_pt", 16))
        add_textbox(
            slide,
            x,
            cur_y,
            w,
            t_h,
            title,
            ctx=ctx,
            size_pt=t_sz,
            bold=bool(block.get("title_bold", False)),
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
        )
        cur_y += t_h + t_gap

    img_top_y = cur_y + (max_sub_h + 0.06 if max_sub_h > 0 else 0.0)
    cur_x = x
    for idx, it in enumerate(items):
        slot_w, sub_h, cap_h = slot_specs[idx]

        sub = it.get("subtitle")
        if sub:
            sub_sz = float(it.get("subtitle_size_pt", 15))
            sub_bg = parse_hex_color(it.get("subtitle_bg"), LIGHT_GRAY_BG) if it.get("subtitle_bg") else None
            add_textbox(
                slide,
                cur_x,
                cur_y + (max_sub_h - sub_h) / 2.0,
                slot_w,
                sub_h,
                sub,
                ctx=ctx,
                size_pt=sub_sz,
                color=BLACK,
                bg_color=sub_bg,
                align=PP_ALIGN.CENTER,
            )

        rx, ry, rw, rh = add_contained_picture(
            slide,
            it.get("image"),
            cur_x,
            img_top_y,
            slot_w,
            used_img_band_h,
            base_dir=base_dir,
            warnings=warnings,
            ctx=ctx,
            border=bool(it.get("border", False)),
            crop=it.get("crop"),
            placeholder_text=it.get("placeholder"),
        )

        ol = it.get("overlay_label")
        if ol:
            ol_sz = float(it.get("overlay_size_pt", 14))
            ol_h = estimate_text_height_cm(ol, rw, ol_sz, 1.08, 0.08)
            ol_y = ry + rh - ol_h - 0.04
            ol_bg = parse_hex_color(it.get("overlay_bg"), BLACK) if it.get("overlay_bg") else None
            ol_clr = parse_hex_color(it.get("overlay_color"), WHITE)
            add_textbox(
                slide,
                rx,
                ol_y,
                rw,
                ol_h,
                ol,
                ctx=ctx,
                size_pt=ol_sz,
                color=ol_clr,
                bg_color=ol_bg,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.BOTTOM,
                pad_x_cm=0.06,
                pad_y_cm=0.02,
                line_spacing=1.08,
            )

        hnote = it.get("highlight_note")
        if hnote:
            if isinstance(hnote, str):
                hnote = {"text": hnote}
            nt_text = hnote.get("text", "")
            nt_sz = float(hnote.get("size_pt", 15))
            nw = rw * float(hnote.get("rw", 0.94))
            nh = estimate_text_height_cm(nt_text, nw, nt_sz, 1.1, 0.14)
            nx = rx + (rw - nw) / 2.0
            ny = ry + rh * float(hnote.get("ry", 0.52))
            add_textbox(
                slide,
                nx,
                ny,
                nw,
                nh,
                nt_text,
                ctx=ctx,
                size_pt=nt_sz,
                color=BLACK,
                align=PP_ALIGN.CENTER,
                highlight_hex=hnote.get("bg", "FFFF00"),
            )

        cap = it.get("caption")
        if cap:
            cap_sz = float(it.get("caption_size_pt", 14))
            add_textbox(
                slide,
                cur_x,
                img_top_y + used_img_band_h + 0.05,
                slot_w,
                cap_h,
                cap,
                ctx=ctx,
                size_pt=cap_sz,
                color=BLACK,
                align=PP_ALIGN.CENTER,
            )

        if sep and idx < n - 1:
            sep_cx = cur_x + slot_w + gap / 2.0
            sep_cy = img_top_y + used_img_band_h / 2.0
            if sep == "plus":
                sz_cm = 0.72
                pl = slide.shapes.add_shape(
                    MSO_SHAPE.MATH_PLUS, Cm(sep_cx - sz_cm / 2), Cm(sep_cy - sz_cm / 2), Cm(sz_cm), Cm(sz_cm)
                )
                pl.fill.solid()
                pl.fill.fore_color.rgb = BLACK
                set_no_line(pl)
            elif sep == "arrow":
                aw, ah = 0.65, 0.45
                ar = slide.shapes.add_shape(
                    MSO_SHAPE.RIGHT_ARROW, Cm(sep_cx - aw / 2), Cm(sep_cy - ah / 2), Cm(aw), Cm(ah)
                )
                ar.fill.solid()
                ar.fill.fore_color.rgb = ctx.accent_color
                set_no_line(ar)
                set_no_shadow(ar)
            elif sep == "double_arrow":
                aw, ah = min(gap - 0.16, 1.05), 0.44
                ar = slide.shapes.add_shape(
                    MSO_SHAPE.LEFT_RIGHT_ARROW, Cm(sep_cx - aw / 2), Cm(sep_cy - ah / 2), Cm(aw), Cm(ah)
                )
                ar.fill.solid()
                ar.fill.fore_color.rgb = ctx.accent_color
                set_no_line(ar)
                set_no_shadow(ar)

        cur_x += slot_w + gap

    if bottom_cap:
        add_textbox(
            slide,
            x,
            cur_y + used_row_h + bc_gap,
            w,
            bcap_h,
            bottom_cap,
            ctx=ctx,
            size_pt=float(block.get("caption_size_pt", 14)),
            color=BLACK,
            align=PP_ALIGN.CENTER,
        )


def render_figure_mosaic(slide, block, x, y, w, h, base_dir, warnings, slide_idx, ctx: RenderContext):
    cur_y = y
    rem_h = h

    title = block.get("title")
    title_side = block.get("title_position", "full")
    left_frac = float(block.get("left_frac", 0.44))
    gap = float(block.get("gap_cm", 0.20))
    left_w = (w - gap) * left_frac
    right_w = w - gap - left_w
    right_x = x + left_w + gap

    if title and title_side == "full":
        t_sz = float(block.get("title_size_pt", 16))
        t_h = estimate_text_height_cm(title, w, t_sz, 1.12, 0.08)
        add_textbox(slide, x, cur_y, w, t_h, title, ctx=ctx, size_pt=t_sz, align=PP_ALIGN.CENTER)
        cur_y += t_h + 0.06
        rem_h -= t_h + 0.06

    ly, lh = cur_y, rem_h
    if title and title_side == "left":
        t_sz = float(block.get("title_size_pt", 16))
        t_h = estimate_text_height_cm(title, left_w, t_sz, 1.12, 0.08)
        add_textbox(slide, x, ly, left_w, t_h, title, ctx=ctx, size_pt=t_sz, align=PP_ALIGN.CENTER)
        ly += t_h + 0.06
        lh -= t_h + 0.06

    add_contained_picture(
        slide,
        block.get("main_image"),
        x,
        ly,
        left_w,
        max(lh, 0.8),
        base_dir=base_dir,
        warnings=warnings,
        ctx=ctx,
        border=bool(block.get("border", False)),
        placeholder_text=block.get("main_placeholder", "[主图]"),
    )

    ry, rh = cur_y, rem_h
    rtitle = block.get("right_title") or (title if title_side == "right" else None)
    if rtitle:
        t_sz = float(block.get("title_size_pt", 16))
        t_h = estimate_text_height_cm(rtitle, right_w, t_sz, 1.12, 0.08)
        add_textbox(slide, right_x, ry, right_w, t_h, rtitle, ctx=ctx, size_pt=t_sz, align=PP_ALIGN.CENTER)
        ry += t_h + 0.06
        rh -= t_h + 0.06

    grid_imgs = block.get("grid_images", [])
    rows = int(block.get("rows", 2))
    cols = int(block.get("cols", max(1, math.ceil(len(grid_imgs) / max(rows, 1)))))
    cell_gap = 0.12
    cell_w = (right_w - cell_gap * (cols - 1)) / cols
    cell_h = (max(rh, 0.8) - cell_gap * (rows - 1)) / rows

    for i, img in enumerate(grid_imgs[: rows * cols]):
        r_idx = i // cols
        c_idx = i % cols
        cx = right_x + c_idx * (cell_w + cell_gap)
        cy = ry + r_idx * (cell_h + cell_gap)
        img_p = img.get("image") if isinstance(img, dict) else img
        ph_t = img.get("placeholder") if isinstance(img, dict) else f"[{i + 1}]"
        add_contained_picture(
            slide, img_p, cx, cy, cell_w, cell_h, base_dir=base_dir, warnings=warnings, ctx=ctx, placeholder_text=ph_t
        )


def render_bullets(slide, block, x, y, w, h, warnings, slide_idx, ctx: RenderContext):
    txt_x, txt_y, txt_w, txt_h = x, y, w, h

    panel_bg = block.get("panel_bg")
    if panel_bg:
        pcolor = ctx.inner_panel_color if panel_bg is True else parse_hex_color(str(panel_bg), ctx.inner_panel_color)
        add_rounded_rect(slide, x, y, w, h, fill_color=pcolor, border_color=None, radius_adj=0.04, shadow=False)
        txt_x = x + 0.24
        txt_w = max(w - 0.48, 2.0)
        txt_y = y + 0.28
        txt_h = max(h - 0.48, 0.8)

    side_tag = block.get("side_tag")
    if side_tag:
        tag_w = 1.48
        tag_h = max(txt_h - 0.10, 2.20)
        tag_y = txt_y + (txt_h - tag_h) / 2.0
        cx = txt_x + tag_w / 2.0
        cy = tag_y + tag_h / 2.0
        sh = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Cm(cx - tag_h / 2.0), Cm(cy - tag_w / 2.0), Cm(tag_h), Cm(tag_w)
        )
        sh.rotation = 270.0
        sh.fill.solid()
        sh.fill.fore_color.rgb = ctx.accent_color
        set_solid_line(sh, DARK_SLATE, 0.5)
        tf = sh.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_text_frame_margins(tf, 0.08, 0.08, 0.04, 0.04)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        add_markdown_runs(p, side_tag, size_pt=float(block.get("side_tag_size_pt", 14)), ctx=ctx, color=WHITE)

        txt_x = txt_x + tag_w + 0.22
        txt_w = max(txt_w - tag_w - 0.22, 2.0)

    sh = slide.shapes.add_textbox(Cm(txt_x), Cm(txt_y), Cm(txt_w), Cm(txt_h))
    tf = sh.text_frame
    valign_str = block.get("valign", "middle" if side_tag else "top")
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE if valign_str == "middle" else MSO_ANCHOR.TOP
    set_text_frame_margins(tf, 0.10, 0.10, 0.06, 0.06)

    sz = float(block.get("font_size_pt", 16))
    ls = float(block.get("line_spacing", 1.38))
    bstyle = block.get("bullet_style", "none")
    para_after = float(block.get("item_spacing_pt", 4.0 if bstyle == "check" else 2.0))
    first_para = True

    heading = block.get("heading")
    if heading:
        p = tf.paragraphs[0]
        first_para = False
        p.alignment = PP_ALIGN.LEFT
        set_line_spacing(p, 1.15)
        set_para_spacing(p, 0, 3)
        add_markdown_runs(p, heading, size_pt=float(block.get("heading_size_pt", 18)), ctx=ctx, base_bold=True, color=BLACK)

    items = block.get("items", [])
    indent_prefix = "    " if heading and bstyle in ("arrow", "dot", "check") else ""
    bullet_clr = parse_hex_color(block.get("bullet_color"), ctx.accent_color if bstyle in ("arrow", "check") else BLACK)
    text_clr = parse_hex_color(block.get("color"), ctx.body_text_color if panel_bg else BLACK)

    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if first_para else tf.add_paragraph()
        first_para = False
        p.alignment = PP_ALIGN.LEFT
        set_line_spacing(p, ls)
        set_para_spacing(p, 0, para_after if idx < len(items) - 1 else 0)

        if bstyle == "arrow":
            sym = f"{indent_prefix}▸ "
        elif bstyle == "dot":
            sym = f"{indent_prefix}• "
        elif bstyle == "check":
            sym = f"{indent_prefix}✓ "
        elif bstyle == "numbered":
            sym = f"{idx + 1}. "
        else:
            sym = ""

        if isinstance(item, dict):
            lead = item.get("lead", "")
            body = item.get("text", "")
            lead_bold = bool(item.get("lead_bold", False))
            if sym:
                r0 = p.add_run()
                r0.text = sym
                set_run_font(r0, sz, bold=(bstyle == "check"), color=bullet_clr, font_cn=ctx.font_cn, font_en=ctx.font_en)
            if lead:
                r1 = p.add_run()
                r1.text = f"{lead}—"
                set_run_font(r1, sz, bold=lead_bold, color=text_clr, font_cn=ctx.font_cn, font_en=ctx.font_en)
            add_markdown_runs(p, body, size_pt=sz, ctx=ctx, color=text_clr)
        else:
            if sym:
                r0 = p.add_run()
                r0.text = sym
                set_run_font(r0, sz, bold=(bstyle == "check"), color=bullet_clr, font_cn=ctx.font_cn, font_en=ctx.font_en)
            add_markdown_runs(p, str(item), size_pt=sz, ctx=ctx, color=text_clr)

    est_h = compute_fixed_block_height(block, w)
    if est_h > h + 0.35:
        warnings.append(
            f"Slide {slide_idx}: bullets block estimated height {est_h:.2f}cm > allocated {h:.2f}cm; shorten text."
        )


def render_flow_callout(slide, block, x, y, w, h, ctx: RenderContext):
    arrow_h = 0.78
    top_sz = float(block.get("top_size_pt", 16))
    bot_sz = float(block.get("bottom_size_pt", 18))
    top_est = estimate_text_height_cm(block.get("top_text", ""), w, top_sz, 1.12, 0.20)
    bot_est = estimate_text_height_cm(block.get("bottom_text", ""), w, bot_sz, 1.12, 0.20)
    box_avail = max(h - arrow_h, 1.6)
    top_h = box_avail * (top_est / max(top_est + bot_est, 0.1))
    bot_h = box_avail - top_h

    add_textbox(
        slide,
        x,
        y,
        w,
        top_h,
        block.get("top_text", ""),
        ctx=ctx,
        size_pt=top_sz,
        bold=True,
        color=BLACK,
        align=PP_ALIGN.LEFT,
        valign=MSO_ANCHOR.MIDDLE,
        border_color=DARK_SLATE,
        border_pt=0.75,
        pad_x_cm=0.18,
    )

    aw, ah = 0.76, 0.62
    arr = slide.shapes.add_shape(
        MSO_SHAPE.DOWN_ARROW,
        Cm(x + (w - aw) / 2.0),
        Cm(y + top_h + (arrow_h - ah) / 2.0),
        Cm(aw),
        Cm(ah),
    )
    arr.fill.solid()
    arr.fill.fore_color.rgb = parse_hex_color(block.get("arrow_color"), ACCENT_CYAN)
    set_no_line(arr)

    add_textbox(
        slide,
        x,
        y + top_h + arrow_h,
        w,
        bot_h,
        block.get("bottom_text", ""),
        ctx=ctx,
        size_pt=bot_sz,
        bold=True,
        color=BLACK,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        border_color=DARK_SLATE,
        border_pt=0.75,
        pad_x_cm=0.14,
    )


def render_text_banner(slide, block, x, y, w, h, ctx: RenderContext):
    prefix = "• " if block.get("bullet") else ""
    align_str = block.get("align", "center")
    align = PP_ALIGN.LEFT if align_str == "left" else (PP_ALIGN.RIGHT if align_str == "right" else PP_ALIGN.CENTER)
    bg = parse_hex_color(block.get("bg"), WHITE) if block.get("bg") else None
    border = parse_hex_color(block.get("border_color"), DARK_SLATE) if block.get("border") else None
    add_textbox(
        slide,
        x,
        y,
        w,
        h,
        prefix + block.get("text", ""),
        ctx=ctx,
        size_pt=float(block.get("font_size_pt", 16)),
        bold=bool(block.get("bold", False)),
        color=parse_hex_color(block.get("color"), BLACK),
        align=align,
        valign=MSO_ANCHOR.MIDDLE,
        bg_color=bg,
        border_color=border,
    )


def layout_and_render_blocks(
    slide,
    blocks: List[Dict[str, Any]],
    inner_x: float,
    inner_y: float,
    inner_w: float,
    inner_h: float,
    gap: float,
    card_title: str,
    base_dir: str,
    warnings: List[str],
    slide_idx: int,
    ctx: RenderContext,
    expand_single_panel: bool = False,
) -> None:
    if not blocks:
        return
    allocs, notes = compute_block_allocations(
        blocks, inner_y, inner_w, inner_h, gap, expand_single_panel=expand_single_panel
    )
    for note in notes:
        warnings.append(f"Slide {slide_idx} card '{card_title}': {note}")

    for blk, (by, bh) in zip(blocks, allocs):
        for sz_key in ("title_size_pt", "caption_size_pt", "font_size_pt", "heading_size_pt", "top_size_pt", "bottom_size_pt"):
            if sz_key in blk:
                val_pt = float(blk[sz_key])
                if val_pt < ctx.min_global_pt:
                    warnings.append(
                        f"Slide {slide_idx} card '{card_title}': {sz_key}={val_pt}pt < {ctx.min_global_pt:g}pt hard floor."
                    )
                elif sz_key == "font_size_pt" and blk.get("type") in ("bullets", "text_banner") and val_pt < ctx.min_body_pt:
                    warnings.append(
                        f"Slide {slide_idx} card '{card_title}': body {sz_key}={val_pt}pt < {ctx.min_body_pt:g}pt body floor."
                    )
        render_block(slide, blk, inner_x, by, inner_w, bh, base_dir, warnings, slide_idx, ctx)
