"""General Report Theme Renderer (通用汇报模版, NO logo) — 100% self-contained."""

from __future__ import annotations

from typing import Any, Dict, List, Optional, Tuple

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Cm

from engine.core.base_theme import BaseThemeRenderer, ThemeSpec
from engine.core.blocks import (
    compute_figure_image_slots,
    layout_and_render_blocks,
    render_block,
    render_bullets,
    render_figure,
    render_figure_row,
)
from engine.core.ooxml import (
    BLACK,
    SLIDE_W_CM,
    WHITE,
    add_markdown_runs,
    add_orthogonal_arrow,
    add_rounded_rect,
    add_tag_badge,
    add_textbox,
    estimate_text_height_cm,
    set_line_spacing,
    set_no_line,
    set_no_shadow,
    set_para_spacing,
    set_run_font,
    set_solid_line,
    set_text_frame_margins,
    visual_cjk_len,
)

MARGIN_X_CM = 1.10
CONTENT_W_CM = SLIDE_W_CM - 2 * MARGIN_X_CM  # 31.6667 cm
BADGE_X_CM = 1.10
BADGE_Y_CM = 0.50
BADGE_SIZE_CM = 1.75
CONTENT_TOP_CM = 2.62
CONTENT_BOTTOM_PN_CM = 17.98
CONTENT_BOTTOM_NOPN_CM = 18.52


def _format_section_badge(raw_num: Optional[str]) -> str:
    if raw_num is None:
        return ""
    s = str(raw_num).strip()
    if not s:
        return ""
    if s.isdigit() and len(s) == 1:
        return f"0{s}"
    return s


class GeneralThemeRenderer(BaseThemeRenderer):
    """Academic royal-blue (#01498B) minimalist no-logo theme."""

    def __init__(self, spec: ThemeSpec) -> None:
        super().__init__(spec)
        self.blue = spec.color("primary", RGBColor(0x01, 0x49, 0x8B))
        self.line_gray = spec.color("line_gray", RGBColor(0xC8, 0xCC, 0xD0))
        self.card_border = spec.color("card_border", RGBColor(0xC5, 0xC9, 0xCE))
        self.flow_border = spec.color("flow_border", RGBColor(0x59, 0x59, 0x59))
        self.panel_gray = spec.color("panel_gray", RGBColor(0xEE, 0xEF, 0xF1))
        self.shaded_gray = spec.color("shaded_gray", RGBColor(0xE4, 0xE6, 0xEA))
        self.ribbon_a = spec.color("ribbon_a", RGBColor(0xE3, 0xE5, 0xE9))
        self.ribbon_b = spec.color("ribbon_b", RGBColor(0xD5, 0xD9, 0xE0))
        self.text_dark = spec.color("text_dark", RGBColor(0x1A, 0x1A, 0x1A))
        self.text_muted = spec.color("text_muted", RGBColor(0x4A, 0x52, 0x5D))

    def _render_header(self, slide, slide_spec: Dict[str, Any], slide_idx: int, warnings: List[str]) -> None:
        raw_title = slide_spec.get("title", "")
        sec_num = slide_spec.get("section_number")
        if isinstance(raw_title, dict):
            if sec_num is None:
                sec_num = raw_title.get("number")
            topic = str(raw_title.get("topic", "")).strip()
            ms = str(raw_title.get("milestone", "")).strip()
            sep = str(slide_spec.get("title_sep", self.spec.defaults.get("title_sep", "-")))
            title_text = f"{topic}{sep}{ms}" if ms else topic
        else:
            title_text = str(raw_title).strip()

        badge_text = _format_section_badge(sec_num)
        hide_badge = bool(slide_spec.get("hide_badge", False)) or not badge_text

        title_sz = float(slide_spec.get("title_size_pt", self.spec.typography.get("title_pt", 28)))
        header_y = BADGE_Y_CM
        header_h = BADGE_SIZE_CM

        if not hide_badge:
            badge_w = max(BADGE_SIZE_CM, visual_cjk_len(badge_text) * 0.72 + 0.65)
            base_badge = float(self.spec.typography.get("badge_pt", 26))
            badge_sz = base_badge if len(badge_text) <= 2 else (22.0 if len(badge_text) <= 3 else 18.0)
            add_tag_badge(
                slide,
                BADGE_X_CM,
                header_y,
                badge_w,
                header_h,
                badge_text,
                ctx=self.ctx,
                fill_color=self.blue,
                text_color=WHITE,
                size_pt=badge_sz,
                shape_type="rect",
            )
            title_x = BADGE_X_CM + badge_w + 0.36
        else:
            title_x = MARGIN_X_CM

        max_title_w = (SLIDE_W_CM - MARGIN_X_CM) - title_x
        est_title_w = visual_cjk_len(title_text) * (title_sz * 0.03528 * 1.02) + 0.18

        add_textbox(
            slide,
            title_x,
            header_y,
            max_title_w,
            header_h,
            title_text,
            ctx=self.ctx,
            size_pt=title_sz,
            bold=True,
            color=BLACK,
            align=PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.MIDDLE,
            pad_x_cm=0.04,
            pad_y_cm=0.04,
        )

        if est_title_w > max_title_w:
            warnings.append(f"Slide {slide_idx}: 标题 '{title_text}' 在 {title_sz:g}pt 下可能折行。")

        line_start_x = title_x + est_title_w + 0.26
        line_end_x = SLIDE_W_CM - MARGIN_X_CM
        if line_end_x - line_start_x >= 1.0:
            line_h = 0.045
            line_y = header_y + header_h / 2.0 - line_h / 2.0
            rule = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Cm(line_start_x), Cm(line_y), Cm(line_end_x - line_start_x), Cm(line_h)
            )
            rule.fill.solid()
            rule.fill.fore_color.rgb = self.line_gray
            set_no_line(rule)
            set_no_shadow(rule)

    def _estimate_summary_height(self, summary_spec: Any, w: float) -> Tuple[float, float, float]:
        if isinstance(summary_spec, str):
            summary_spec = {"label": "核心目标", "text": summary_spec}
        text = str(summary_spec.get("text", "")).strip()
        text_sz = float(summary_spec.get("font_size_pt", 16.0))
        ls = float(summary_spec.get("line_spacing", 1.30))
        badge_h = 0.88
        badge_overlap = badge_h / 2.0
        pad_x = 0.42
        pad_top = badge_overlap + 0.24
        pad_bot = 0.24
        text_h = estimate_text_height_cm(text, w - 2 * pad_x, text_sz, line_spacing=ls, pad_y_cm=0.08, pad_x_cm=0.10)
        box_h = float(summary_spec.get("height_cm", max(pad_top + text_h + pad_bot, 2.05)))
        return badge_overlap + box_h, badge_overlap, box_h

    def _render_summary_box(
        self, slide, summary_spec: Any, x: float, y: float, w: float, slide_idx: int, warnings: List[str]
    ) -> float:
        if isinstance(summary_spec, str):
            summary_spec = {"label": "核心目标", "text": summary_spec}

        label = str(summary_spec.get("label", "研究目标")).strip()
        text = str(summary_spec.get("text", "")).strip()
        text_sz = float(summary_spec.get("font_size_pt", 16.0))
        ls = float(summary_spec.get("line_spacing", 1.30))

        badge_h = 0.88
        badge_w = max(3.60, min(visual_cjk_len(label) * 0.65 + 1.25, 7.80))
        total_h, badge_overlap, box_h = self._estimate_summary_height(summary_spec, w)

        badge_x_offset = float(summary_spec.get("label_offset_cm", 2.40))
        badge_x = x + min(badge_x_offset, max(w - badge_w - 0.5, 0.5))

        pad_x = 0.42
        pad_top = badge_overlap + 0.24
        pad_bot = 0.24
        box_y = y + badge_overlap

        add_rounded_rect(
            slide,
            x,
            box_y,
            w,
            box_h,
            fill_color=WHITE,
            border_color=self.card_border,
            border_pt=1.0,
            radius_adj=0.10,
            shadow=True,
            shadow_blur_pt=3.5,
            shadow_alpha_pct=18,
            shadow_dist_pt=1.2,
        )

        if label:
            add_tag_badge(
                slide,
                badge_x,
                y,
                badge_w,
                badge_h,
                label,
                ctx=self.ctx,
                fill_color=self.blue,
                text_color=WHITE,
                size_pt=16.0,
                shape_type="rect",
            )

        add_textbox(
            slide,
            x + pad_x,
            box_y + pad_top - 0.06,
            w - 2 * pad_x,
            box_h - pad_top - pad_bot + 0.12,
            text,
            ctx=self.ctx,
            size_pt=text_sz,
            bold=bool(summary_spec.get("bold", False)),
            color=self.text_dark,
            align=PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=ls,
            pad_x_cm=0.05,
            pad_y_cm=0.04,
        )

        if text_sz < self.ctx.min_body_pt:
            warnings.append(f"Slide {slide_idx}: summary_box font_size_pt={text_sz:g}pt < {self.ctx.min_body_pt:g}pt.")

        return total_h

    def _estimate_footer_height(self, footer_spec: Dict[str, Any]) -> float:
        items = footer_spec.get("items", [])
        n = len(items)
        est_seg_w = (CONTENT_W_CM - 1.85) / max(n, 1) - 1.35
        fsz = float(footer_spec.get("font_size_pt", 16.0))
        max_h = 1.82
        for it in items:
            t = it.get("text", "") if isinstance(it, dict) else str(it)
            max_h = max(max_h, estimate_text_height_cm(t, max(est_seg_w, 3.0), fsz, 1.15, 0.34, 0.20))
        return float(footer_spec.get("height_cm", min(max(max_h, 1.85), 2.48)))

    def _render_footer_strip(
        self, slide, strip_spec: Dict[str, Any], x: float, y: float, w: float, h: float, slide_idx: int, warnings: List[str]
    ) -> None:
        label = str(strip_spec.get("label", "科学\n问题"))
        items = strip_spec.get("items", [])
        if not items:
            return

        badge_w = float(strip_spec.get("badge_w_cm", 1.80))
        badge_sz = float(strip_spec.get("badge_size_pt", 16.0))
        add_tag_badge(
            slide, x, y, badge_w, h, label, ctx=self.ctx, fill_color=self.blue, text_color=WHITE, size_pt=badge_sz
        )

        seg_start_x = x + badge_w + 0.12
        avail_w = w - badge_w - 0.12
        n = len(items)

        adj = 0.40
        tip_depth = adj * h
        channel_gap = 0.10
        overlap = max(tip_depth - channel_gap, 0.0)
        seg_w = (avail_w + overlap * (n - 1)) / n

        item_sz = float(strip_spec.get("font_size_pt", 16.0))
        if item_sz < self.ctx.min_body_pt:
            warnings.append(f"Slide {slide_idx}: footer_strip font_size_pt={item_sz:g}pt < {self.ctx.min_body_pt:g}pt.")

        for idx, it in enumerate(items):
            text = it.get("text", "") if isinstance(it, dict) else str(it)
            seg_x = seg_start_x + idx * (seg_w - overlap)
            shape_kind = MSO_SHAPE.PENTAGON if idx == 0 else MSO_SHAPE.CHEVRON
            sh = slide.shapes.add_shape(shape_kind, Cm(seg_x), Cm(y), Cm(seg_w), Cm(h))
            try:
                sh.adjustments[0] = adj
            except Exception:
                pass
            sh.fill.solid()
            sh.fill.fore_color.rgb = self.ribbon_a if (idx % 2 == 0) else self.ribbon_b
            set_no_line(sh)
            set_no_shadow(sh)

            l_pad = 0.30 if idx == 0 else (tip_depth + 0.24)
            r_pad = tip_depth + 0.18
            tf = sh.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            set_text_frame_margins(tf, l_pad, r_pad, 0.08, 0.08)
            for l_idx, line in enumerate(text.split("\n")):
                p = tf.paragraphs[0] if l_idx == 0 else tf.add_paragraph()
                p.alignment = PP_ALIGN.CENTER
                set_line_spacing(p, 1.15)
                set_para_spacing(p, 0, 0)
                add_markdown_runs(p, line, size_pt=item_sz, ctx=self.ctx, base_bold=True, color=self.text_dark)

    def _compute_card_inner_rect(self, card: Dict[str, Any], x: float, y: float, w: float, total_h: float) -> Tuple[float, float, float, float]:
        cur_y = y + 0.32
        title = str(card.get("title", ""))
        hide_header = bool(card.get("hide_header", False)) or not title
        header_style = card.get("header_style", "pill")
        if not hide_header:
            if header_style == "bar":
                bar_h = float(card.get("header_h_cm", 1.02))
                cur_y = y + bar_h + 0.22
            else:
                pill_h = float(card.get("header_h_cm", 0.94))
                cur_y += pill_h + 0.18
        subtitle = card.get("subtitle")
        if subtitle:
            sub_sz = float(card.get("subtitle_size_pt", self.spec.typography.get("subtitle_pt", 16)))
            sub_pad_x = 0.34
            sub_h = estimate_text_height_cm(subtitle, w - 2 * sub_pad_x, sub_sz, line_spacing=1.22, pad_y_cm=0.10, pad_x_cm=0.10)
            cur_y += sub_h + 0.18
        pad_x = float(card.get("pad_x_cm", 0.36))
        pad_bot = float(card.get("pad_bottom_cm", 0.30))
        return x + pad_x, cur_y, w - 2 * pad_x, max((y + total_h - pad_bot) - cur_y, 1.0)

    def _build_card(
        self,
        slide,
        card: Dict[str, Any],
        x: float,
        y: float,
        w: float,
        total_h: float,
        base_dir: str,
        warnings: List[str],
        slide_idx: int,
    ) -> None:
        add_rounded_rect(
            slide,
            x,
            y,
            w,
            total_h,
            fill_color=WHITE,
            border_color=self.card_border,
            border_pt=1.0,
            radius_adj=0.032,
            shadow=True,
            shadow_blur_pt=4.0,
            shadow_alpha_pct=20,
            shadow_dist_pt=1.4,
        )

        cur_y = y + 0.32
        title = str(card.get("title", ""))
        hide_header = bool(card.get("hide_header", False)) or not title
        header_style = card.get("header_style", "pill")
        default_hdr_sz = float(self.spec.typography.get("card_header_pt", 18))

        if not hide_header:
            if header_style == "bar":
                bar_h = float(card.get("header_h_cm", 1.02))
                hdr = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(bar_h))
                hdr.fill.solid()
                hdr.fill.fore_color.rgb = self.blue
                set_no_line(hdr)
                tf = hdr.text_frame
                tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                set_text_frame_margins(tf, 0.16, 0.16, 0.04, 0.04)
                p = tf.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER
                hdr_sz = float(card.get("title_size_pt", default_hdr_sz))
                add_markdown_runs(p, title, size_pt=hdr_sz, ctx=self.ctx, base_bold=True, color=WHITE)
                cur_y = y + bar_h + 0.22
            else:
                pill_sz = float(card.get("title_size_pt", default_hdr_sz))
                pill_h = float(card.get("header_h_cm", 0.94))
                est_w = visual_cjk_len(title) * (pill_sz * 0.03528 * 1.12) + 1.50
                pill_w = max(4.10, min(est_w, w - 0.72))
                pill_x = x + (w - pill_w) / 2.0
                add_tag_badge(
                    slide,
                    pill_x,
                    cur_y,
                    pill_w,
                    pill_h,
                    title,
                    ctx=self.ctx,
                    fill_color=self.blue,
                    text_color=WHITE,
                    size_pt=pill_sz,
                    shape_type="rect",
                )
                cur_y += pill_h + 0.18

        subtitle = card.get("subtitle")
        if subtitle:
            sub_sz = float(card.get("subtitle_size_pt", self.spec.typography.get("subtitle_pt", 16)))
            sub_pad_x = 0.34
            sub_h = estimate_text_height_cm(subtitle, w - 2 * sub_pad_x, sub_sz, line_spacing=1.22, pad_y_cm=0.10, pad_x_cm=0.10)
            add_textbox(
                slide,
                x + sub_pad_x,
                cur_y,
                w - 2 * sub_pad_x,
                sub_h,
                subtitle,
                ctx=self.ctx,
                size_pt=sub_sz,
                bold=True,
                color=self.text_dark,
                align=PP_ALIGN.CENTER,
                valign=MSO_ANCHOR.MIDDLE,
                line_spacing=1.22,
                pad_x_cm=0.06,
                pad_y_cm=0.04,
            )
            cur_y += sub_h + 0.18

        blocks = card.get("blocks", [])
        if not blocks:
            return

        if card.get("inner_panel"):
            patched = []
            for blk in blocks:
                b = dict(blk)
                if b.get("type") == "bullets" and "panel_bg" not in b:
                    b["panel_bg"] = True
                patched.append(b)
            blocks = patched

        pad_x = float(card.get("pad_x_cm", 0.36))
        pad_bot = float(card.get("pad_bottom_cm", 0.30))
        inner_x = x + pad_x
        inner_w = w - 2 * pad_x
        inner_h = max((y + total_h - pad_bot) - cur_y, 1.0)
        gap = float(card.get("block_gap_cm", 0.20))

        layout_and_render_blocks(
            slide,
            blocks,
            inner_x,
            cur_y,
            inner_w,
            inner_h,
            gap,
            title,
            base_dir,
            warnings,
            slide_idx,
            self.ctx,
            expand_single_panel=True,
        )

    def _render_cards_layout(
        self,
        slide,
        slide_spec: Dict[str, Any],
        slide_idx: int,
        base_dir: str,
        content_bottom: float,
        warnings: List[str],
    ) -> None:
        cur_y = CONTENT_TOP_CM

        summary_spec = slide_spec.get("summary_box") or slide_spec.get("goal_box")
        if summary_spec:
            sh_used = self._render_summary_box(
                slide, summary_spec, MARGIN_X_CM, cur_y, CONTENT_W_CM, slide_idx, warnings
            )
            cur_y += sh_used + 0.42

        footer_spec = slide_spec.get("footer_strip")
        cards_bottom = content_bottom
        if footer_spec and footer_spec.get("items"):
            strip_h = self._estimate_footer_height(footer_spec)
            strip_y = content_bottom - strip_h
            cards_bottom = strip_y - 0.36
            self._render_footer_strip(
                slide, footer_spec, MARGIN_X_CM, strip_y, CONTENT_W_CM, strip_h, slide_idx, warnings
            )

        columns = slide_spec.get("columns", [])
        if not columns:
            return

        connector = slide_spec.get("col_connector")
        default_gap = 1.12 if connector == "arrow" else 0.50
        col_gap = float(slide_spec.get("col_gap_cm", default_gap))
        stack_gap = float(slide_spec.get("stack_gap_cm", 0.32))
        cards_total_h = max(cards_bottom - cur_y, 2.5)

        n_cols = len(columns)
        weights = [float(c.get("width", 1.0)) for c in columns]
        avail_w = CONTENT_W_CM - col_gap * (n_cols - 1)
        w_sum = sum(weights)

        cur_x = MARGIN_X_CM
        for idx, (col, wt) in enumerate(zip(columns, weights)):
            col_w = avail_w * (wt / w_sum)
            if "cards" in col:
                subcards = col["cards"]
                h_weights = [float(sc.get("height_weight", 1.0)) for sc in subcards]
                hw_sum = sum(h_weights)
                avail_col_h = cards_total_h - stack_gap * (len(subcards) - 1)
                sc_y = cur_y
                for sc, hwt in zip(subcards, h_weights):
                    sc_h = avail_col_h * (hwt / hw_sum)
                    self._build_card(slide, sc, cur_x, sc_y, col_w, sc_h, base_dir, warnings, slide_idx)
                    sc_y += sc_h + stack_gap
            else:
                self._build_card(slide, col, cur_x, cur_y, col_w, cards_total_h, base_dir, warnings, slide_idx)

            if connector == "arrow" and idx < n_cols - 1:
                aw = min(col_gap - 0.28, 0.78)
                ah = 0.56
                ax = cur_x + col_w + (col_gap - aw) / 2.0
                ay = cur_y + (cards_total_h - ah) / 2.0
                ar = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Cm(ax), Cm(ay), Cm(aw), Cm(ah))
                ar.fill.solid()
                ar.fill.fore_color.rgb = self.blue
                set_no_line(ar)
                set_no_shadow(ar)

            cur_x += col_w + col_gap

    def _render_logic_flow(
        self,
        slide,
        slide_spec: Dict[str, Any],
        slide_idx: int,
        base_dir: str,
        content_bottom: float,
        warnings: List[str],
    ) -> None:
        flow = slide_spec.get("flow", {})
        side_panel = slide_spec.get("side_panel", {})

        top_y = CONTENT_TOP_CM
        route_reserve_h = 0.88 if side_panel.get("items") else 0.0
        panel_bot_y = content_bottom - route_reserve_h
        total_h = max(panel_bot_y - top_y, 8.0)

        has_side = bool(side_panel.get("items"))
        left_frac = float(slide_spec.get("left_frac", 0.575)) if has_side else 1.0
        mid_gap = 0.65 if has_side else 0.0

        fx = MARGIN_X_CM
        fw = (CONTENT_W_CM - mid_gap) * left_frac
        sx = fx + fw + mid_gap
        sw = CONTENT_W_CM - fw - mid_gap

        outer_gutter = 0.50
        inner_x = fx + outer_gutter
        inner_w = fw - 2 * outer_gutter
        flow_cx = fx + fw / 2.0

        # 1. Top Node
        top_node = flow.get("top_node", {})
        top_text = str(top_node.get("text", "")).strip()
        top_tag = str(top_node.get("tag", "")).strip()
        top_sz = float(top_node.get("font_size_pt", 16.0))
        top_w = float(top_node.get("width_cm", min(7.60, inner_w * 0.46)))
        top_est_h = estimate_text_height_cm(top_text, top_w - 0.44, top_sz, line_spacing=1.28, pad_y_cm=0.45, pad_x_cm=0.14)
        top_h = float(top_node.get("height_cm", max(min(top_est_h, 3.65), 2.35)))
        top_x = flow_cx - top_w / 2.0
        top_box_y = top_y + 0.15

        tb = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(top_x), Cm(top_box_y), Cm(top_w), Cm(top_h))
        tb.fill.solid()
        tb.fill.fore_color.rgb = WHITE
        set_solid_line(tb, self.flow_border, 1.0)
        set_no_shadow(tb)
        tf = tb.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_text_frame_margins(tf, 0.22, 0.22, 0.12, 0.12)
        for l_idx, line in enumerate(top_text.split("\n")):
            p = tf.paragraphs[0] if l_idx == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.LEFT
            set_line_spacing(p, 1.22)
            set_para_spacing(p, 0, 0)
            add_markdown_runs(p, line, size_pt=top_sz, ctx=self.ctx, base_bold=bool(top_node.get("bold", True)), color=self.text_dark)

        if top_tag:
            tag_h = 0.78
            tag_w = max(3.20, min(visual_cjk_len(top_tag) * 0.58 + 1.25, (fx + fw) - (top_x + top_w) - 0.65))
            tag_x = top_x + top_w + 0.52
            tag_y = top_box_y + 0.02
            add_orthogonal_arrow(
                slide,
                [(top_x + top_w, tag_y + tag_h / 2.0), (tag_x + 0.18, tag_y + tag_h / 2.0)],
                color=self.blue,
                thickness_cm=0.075,
                arrow_head=False,
            )
            add_tag_badge(
                slide,
                tag_x,
                tag_y,
                tag_w,
                tag_h,
                top_tag,
                ctx=self.ctx,
                fill_color=self.blue,
                text_color=WHITE,
                size_pt=14.0,
                shape_type="hexagon",
            )

        # 2. Bottom Converging Node
        bot_node = flow.get("bottom_node", {})
        if isinstance(bot_node, str):
            bot_node = {"text": bot_node}
        bot_text = str(bot_node.get("text", "核心科学问题")).strip()
        bot_sz = float(bot_node.get("font_size_pt", 18.0))
        bot_h = float(bot_node.get("height_cm", 1.28))
        bot_w = float(bot_node.get("width_cm", max(5.80, min(visual_cjk_len(bot_text) * 0.65 + 2.0, inner_w * 0.52))))
        bot_x = flow_cx - bot_w / 2.0
        bot_y = panel_bot_y - bot_h - 0.10

        add_tag_badge(
            slide, bot_x, bot_y, bot_w, bot_h, bot_text, ctx=self.ctx, fill_color=self.blue, text_color=WHITE, size_pt=bot_sz
        )

        # 3. Parallel Middle Branches
        branches = flow.get("branches", [])
        n_br = len(branches)
        if n_br > 0:
            br_gap = float(flow.get("branch_gap_cm", 0.65))
            br_weights = [float(b.get("weight", 1.0)) for b in branches]
            br_wsum = sum(br_weights)
            br_avail_w = inner_w - br_gap * (n_br - 1)

            br_tag_h = 0.78
            br_tag_y = top_box_y + top_h + 0.48
            br_card_top = br_tag_y + br_tag_h + 0.16
            br_card_bot = bot_y - 0.50
            br_card_h = max(br_card_bot - br_card_top, 3.2)

            cur_bx = inner_x
            for b_idx, (br, bwt) in enumerate(zip(branches, br_weights)):
                bw = br_avail_w * (bwt / br_wsum)
                btag = str(br.get("tag", "")).strip()
                default_align = "left" if b_idx == 0 else ("right" if b_idx == n_br - 1 else "center")
                talign = br.get("tag_align", default_align)

                tw = max(3.00, min(visual_cjk_len(btag) * 0.58 + 1.15, bw * 0.46)) if btag else 0.0
                if talign == "left":
                    tx = cur_bx + 0.06
                elif talign == "right":
                    tx = cur_bx + bw - tw - 0.06
                else:
                    tx = cur_bx + (bw - tw) / 2.0

                if b_idx == 0 and n_br >= 2:
                    safe_left = (tx + tw + 0.35) if (btag and talign == "left") else (cur_bx + bw * 0.45)
                    safe_right = top_x - 0.38
                    if safe_right >= safe_left:
                        arrow_drop_x = (safe_left + safe_right) / 2.0
                        start_pt = (top_x, top_box_y + top_h * 0.52)
                        add_orthogonal_arrow(
                            slide,
                            [start_pt, (arrow_drop_x, start_pt[1]), (arrow_drop_x, br_card_top)],
                            color=self.blue,
                            thickness_cm=0.075,
                            arrow_head=True,
                            head_size_cm=0.28,
                        )
                    else:
                        arrow_drop_x = max(cur_bx + bw * 0.65, top_x + 0.45)
                        add_orthogonal_arrow(
                            slide,
                            [(arrow_drop_x, top_box_y + top_h), (arrow_drop_x, br_card_top)],
                            color=self.blue,
                            thickness_cm=0.075,
                            arrow_head=True,
                            head_size_cm=0.28,
                        )
                elif b_idx == n_br - 1 and n_br >= 2:
                    safe_left = top_x + top_w + 0.38
                    safe_right = (tx - 0.35) if (btag and talign == "right") else (cur_bx + bw * 0.55)
                    if safe_right >= safe_left:
                        arrow_drop_x = (safe_left + safe_right) / 2.0
                        start_pt = (top_x + top_w, top_box_y + top_h * 0.52)
                        add_orthogonal_arrow(
                            slide,
                            [start_pt, (arrow_drop_x, start_pt[1]), (arrow_drop_x, br_card_top)],
                            color=self.blue,
                            thickness_cm=0.075,
                            arrow_head=True,
                            head_size_cm=0.28,
                        )
                    else:
                        arrow_drop_x = min(cur_bx + bw * 0.35, top_x + top_w - 0.45)
                        add_orthogonal_arrow(
                            slide,
                            [(arrow_drop_x, top_box_y + top_h), (arrow_drop_x, br_card_top)],
                            color=self.blue,
                            thickness_cm=0.075,
                            arrow_head=True,
                            head_size_cm=0.28,
                        )
                else:
                    arrow_drop_x = cur_bx + bw * 0.50
                    add_orthogonal_arrow(
                        slide,
                        [(flow_cx, top_box_y + top_h), (arrow_drop_x, br_card_top)],
                        color=self.blue,
                        thickness_cm=0.075,
                        arrow_head=True,
                        head_size_cm=0.28,
                    )

                if btag:
                    add_tag_badge(
                        slide,
                        tx,
                        br_tag_y,
                        tw,
                        br_tag_h,
                        btag,
                        ctx=self.ctx,
                        fill_color=self.blue,
                        text_color=WHITE,
                        size_pt=14.0,
                        shape_type="hexagon",
                    )

                well = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(cur_bx), Cm(br_card_top), Cm(bw), Cm(br_card_h))
                well.fill.solid()
                well.fill.fore_color.rgb = self.panel_gray
                set_no_line(well)
                set_no_shadow(well)

                boxes = br.get("boxes", [])
                if boxes:
                    bpad = 0.20
                    bgap = 0.16
                    bx_in = cur_bx + bpad
                    bw_in = bw - 2 * bpad
                    avail_bh = br_card_h - 2 * bpad - bgap * (len(boxes) - 1)

                    est_hs = []
                    for bx_item in boxes:
                        if isinstance(bx_item, str):
                            bx_item = {"text": bx_item}
                        btxt = str(bx_item.get("text", ""))
                        bsz = float(bx_item.get("font_size_pt", 16.0))
                        if "weight" in bx_item:
                            est_hs.append(float(bx_item["weight"]))
                        else:
                            est_hs.append(max(estimate_text_height_cm(btxt, bw_in - 0.30, bsz, 1.24, 0.30, 0.10), 1.5))
                    eh_sum = sum(est_hs)

                    by_cur = br_card_top + bpad
                    for bx_item, eh in zip(boxes, est_hs):
                        if isinstance(bx_item, str):
                            bx_item = {"text": bx_item}
                        bh = avail_bh * (eh / eh_sum)
                        bstyle = bx_item.get("style", "bordered")
                        bsz = float(bx_item.get("font_size_pt", 16.0))
                        if bsz < self.ctx.min_body_pt:
                            warnings.append(f"Slide {slide_idx}: flow box font_size_pt={bsz:g}pt < {self.ctx.min_body_pt:g}pt.")

                        box_sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(bx_in), Cm(by_cur), Cm(bw_in), Cm(bh))
                        box_sh.fill.solid()
                        if bstyle == "shaded":
                            box_sh.fill.fore_color.rgb = self.shaded_gray
                            set_no_line(box_sh)
                            txt_clr = self.text_muted
                        else:
                            box_sh.fill.fore_color.rgb = WHITE
                            set_solid_line(box_sh, self.flow_border, 1.0)
                            txt_clr = self.text_dark
                        set_no_shadow(box_sh)

                        btf = box_sh.text_frame
                        btf.vertical_anchor = MSO_ANCHOR.MIDDLE
                        set_text_frame_margins(btf, 0.18, 0.18, 0.10, 0.10)
                        btxt = str(bx_item.get("text", ""))
                        for l_idx, line in enumerate(btxt.split("\n")):
                            p = btf.paragraphs[0] if l_idx == 0 else btf.add_paragraph()
                            p.alignment = PP_ALIGN.LEFT
                            set_line_spacing(p, float(bx_item.get("line_spacing", 1.25)))
                            set_para_spacing(p, 0, 2)
                            add_markdown_runs(
                                p, line, size_pt=bsz, ctx=self.ctx, base_bold=bool(bx_item.get("bold", False)), color=txt_clr
                            )

                        by_cur += bh + bgap

                mid_y = br_card_top + br_card_h * 0.50
                bot_cy = bot_y + bot_h / 2.0
                if b_idx == 0 and n_br >= 2:
                    gx = fx + 0.08
                    add_orthogonal_arrow(
                        slide,
                        [(cur_bx, mid_y), (gx, mid_y), (gx, bot_cy), (bot_x, bot_cy)],
                        color=self.blue,
                        thickness_cm=0.075,
                        arrow_head=False,
                    )
                elif b_idx == n_br - 1 and n_br >= 2:
                    gx = fx + fw - 0.08
                    add_orthogonal_arrow(
                        slide,
                        [(cur_bx + bw, mid_y), (gx, mid_y), (gx, bot_cy), (bot_x + bot_w, bot_cy)],
                        color=self.blue,
                        thickness_cm=0.075,
                        arrow_head=False,
                    )
                else:
                    add_orthogonal_arrow(
                        slide,
                        [(cur_bx + bw / 2.0, br_card_bot), (cur_bx + bw / 2.0, bot_y)],
                        color=self.blue,
                        thickness_cm=0.075,
                        arrow_head=True,
                        head_size_cm=0.26,
                    )

                cur_bx += bw + br_gap

        # 4. Right Zone: Stacked Visual Panel
        if has_side:
            sp_items = side_panel.get("items", [])
            panel_bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(sx), Cm(top_y), Cm(sw), Cm(total_h))
            panel_bg.fill.solid()
            panel_bg.fill.fore_color.rgb = self.panel_gray
            set_no_line(panel_bg)
            set_no_shadow(panel_bg)

            route_y = panel_bot_y + 0.56
            sp_cx = sx + sw / 2.0
            add_orthogonal_arrow(
                slide,
                [(flow_cx, bot_y + bot_h), (flow_cx, route_y), (sp_cx, route_y), (sp_cx, panel_bot_y + 0.04)],
                color=self.blue,
                thickness_cm=0.08,
                arrow_head=True,
                head_size_cm=0.30,
            )

            sp_pad = 0.26
            sp_gap = 0.22
            n_sp = len(sp_items)
            sp_weights = [float(it.get("weight", 1.0)) for it in sp_items]
            sp_wsum = sum(sp_weights)
            avail_sp_h = total_h - 2 * sp_pad - sp_gap * (n_sp - 1)

            cy = top_y + sp_pad
            for it, swt in zip(sp_items, sp_weights):
                ih = avail_sp_h * (swt / sp_wsum)
                ix = sx + sp_pad
                iw = sw - 2 * sp_pad

                card_sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(ix), Cm(cy), Cm(iw), Cm(ih))
                card_sh.fill.solid()
                card_sh.fill.fore_color.rgb = WHITE
                set_no_line(card_sh)
                set_no_shadow(card_sh)

                c_pad_x = 0.24
                c_pad_y = 0.14
                inner_cx = ix + c_pad_x
                inner_cw = iw - 2 * c_pad_x
                inner_cy = cy + c_pad_y
                inner_ch = ih - 2 * c_pad_y

                it_title = it.get("title", "")
                if it_title:
                    ts = float(it.get("title_size_pt", 16.0))
                    if ts < self.ctx.min_body_pt:
                        warnings.append(f"Slide {slide_idx}: side_panel item title_size_pt={ts:g}pt < {self.ctx.min_body_pt:g}pt.")
                    th = estimate_text_height_cm(it_title, inner_cw, ts, 1.15, 0.08, 0.08)
                    add_textbox(
                        slide,
                        inner_cx,
                        inner_cy,
                        inner_cw,
                        th,
                        it_title,
                        ctx=self.ctx,
                        size_pt=ts,
                        bold=True,
                        color=self.text_dark,
                        align=PP_ALIGN.CENTER,
                        valign=MSO_ANCHOR.MIDDLE,
                        line_spacing=1.15,
                        pad_x_cm=0.04,
                        pad_y_cm=0.02,
                    )
                    inner_cy += th + 0.08
                    inner_ch = max(inner_ch - th - 0.08, 0.8)

                if "block" in it:
                    render_block(slide, it["block"], inner_cx, inner_cy, inner_cw, inner_ch, base_dir, warnings, slide_idx, self.ctx)
                elif "items" in it and it.get("type", "figure_row") == "figure_row":
                    blk = {
                        "type": "figure_row",
                        "items": it["items"],
                        "separator": it.get("separator"),
                        "gap_cm": it.get("gap_cm", 1.10 if it.get("separator") == "double_arrow" else 0.24),
                    }
                    render_figure_row(slide, blk, inner_cx, inner_cy, inner_cw, inner_ch, base_dir, warnings, slide_idx, self.ctx)
                elif it.get("type") == "bullets":
                    render_bullets(slide, it, inner_cx, inner_cy, inner_cw, inner_ch, warnings, slide_idx, self.ctx)
                else:
                    blk = {
                        "type": "figure",
                        "image": it.get("image"),
                        "placeholder": it.get("placeholder", "[相关示意/实验图]"),
                        "border": bool(it.get("border", False)),
                        "crop": it.get("crop"),
                        "caption": it.get("caption"),
                    }
                    render_figure(slide, blk, inner_cx, inner_cy, inner_cw, inner_ch, base_dir, warnings, slide_idx, self.ctx)

                cy += ih + sp_gap

    def build_slide(
        self,
        prs: Presentation,
        slide_spec: Dict[str, Any],
        slide_idx: int,
        base_dir: str,
        show_page_number: bool,
        page_num_display: int,
        warnings: List[str],
    ) -> None:
        layout = prs.slide_layouts[0]
        slide = prs.slides.add_slide(layout)

        self._render_header(slide, slide_spec, slide_idx, warnings)

        content_bottom = CONTENT_BOTTOM_PN_CM if show_page_number else CONTENT_BOTTOM_NOPN_CM
        layout_mode = str(slide_spec.get("layout", "")).strip().lower()
        if layout_mode == "logic_flow" or "flow" in slide_spec:
            self._render_logic_flow(slide, slide_spec, slide_idx, base_dir, content_bottom, warnings)
        else:
            self._render_cards_layout(slide, slide_spec, slide_idx, base_dir, content_bottom, warnings)

        if show_page_number:
            pn_pt = float(self.spec.typography.get("pagenum_pt", 14))
            pn = slide.shapes.add_textbox(Cm(30.60), Cm(18.18), Cm(2.17), Cm(0.62))
            ptf = pn.text_frame
            ptf.vertical_anchor = MSO_ANCHOR.BOTTOM
            set_text_frame_margins(ptf, 0.04, 0.04, 0.0, 0.0)
            pp = ptf.paragraphs[0]
            pp.alignment = PP_ALIGN.RIGHT
            r = pp.add_run()
            r.text = str(page_num_display)
            set_run_font(r, pn_pt, bold=False, color=self.text_muted, font_cn=self.ctx.font_cn, font_en=self.ctx.font_en)

    def compute_slot_sizes(
        self,
        slide_spec: Dict[str, Any],
        show_page_number: Optional[bool] = None,
    ) -> List[Dict[str, Any]]:
        show_pn = self.spec.default_show_page_number if show_page_number is None else bool(show_page_number)
        content_bottom = CONTENT_BOTTOM_PN_CM if show_pn else CONTENT_BOTTOM_NOPN_CM
        layout_mode = str(slide_spec.get("layout", "")).strip().lower()
        all_slots: List[Dict[str, Any]] = []

        if layout_mode == "logic_flow" or "flow" in slide_spec:
            side_panel = slide_spec.get("side_panel", {})
            sp_items = side_panel.get("items", [])
            if not sp_items:
                return []
            top_y = CONTENT_TOP_CM
            panel_bot_y = content_bottom - 0.88
            total_h = max(panel_bot_y - top_y, 8.0)
            left_frac = float(slide_spec.get("left_frac", 0.575))
            mid_gap = 0.65
            fw = (CONTENT_W_CM - mid_gap) * left_frac
            sw = CONTENT_W_CM - fw - mid_gap
            sp_pad, sp_gap = 0.26, 0.22
            sp_weights = [float(it.get("weight", 1.0)) for it in sp_items]
            sp_wsum = sum(sp_weights)
            avail_sp_h = total_h - 2 * sp_pad - sp_gap * (len(sp_items) - 1)
            for idx, (it, swt) in enumerate(zip(sp_items, sp_weights)):
                ih = avail_sp_h * (swt / sp_wsum)
                iw = sw - 2 * sp_pad
                inner_cw = iw - 0.48
                inner_ch = ih - 0.28
                it_title = it.get("title", "")
                if it_title:
                    th = estimate_text_height_cm(it_title, inner_cw, float(it.get("title_size_pt", 16.0)), 1.15, 0.08, 0.08)
                    inner_ch = max(inner_ch - th - 0.08, 0.8)
                blk = it.get("block") or (
                    {"type": "figure_row", "items": it["items"], "separator": it.get("separator")}
                    if "items" in it
                    else {"type": "figure", "image": it.get("image")}
                )
                for slot in compute_figure_image_slots([blk], 0.0, 0.0, inner_cw, inner_ch, 0.16):
                    slot["zone"] = "side_panel"
                    slot["panel_index"] = idx
                    slot["card_title"] = it_title
                    all_slots.append(slot)
            return all_slots

        cur_y = CONTENT_TOP_CM
        summary_spec = slide_spec.get("summary_box") or slide_spec.get("goal_box")
        if summary_spec:
            sh_used, _, _ = self._estimate_summary_height(summary_spec, CONTENT_W_CM)
            cur_y += sh_used + 0.42

        footer_spec = slide_spec.get("footer_strip")
        cards_bottom = content_bottom
        if footer_spec and footer_spec.get("items"):
            strip_h = self._estimate_footer_height(footer_spec)
            cards_bottom = content_bottom - strip_h - 0.36

        columns = slide_spec.get("columns", [])
        if not columns:
            return []

        connector = slide_spec.get("col_connector")
        default_gap = 1.12 if connector == "arrow" else 0.50
        col_gap = float(slide_spec.get("col_gap_cm", default_gap))
        stack_gap = float(slide_spec.get("stack_gap_cm", 0.32))
        cards_total_h = max(cards_bottom - cur_y, 2.5)

        weights = [float(c.get("width", 1.0)) for c in columns]
        avail_w = CONTENT_W_CM - col_gap * (len(columns) - 1)
        w_sum = sum(weights)

        cur_x = MARGIN_X_CM
        for c_idx, (col, wt) in enumerate(zip(columns, weights)):
            col_w = avail_w * (wt / w_sum)
            card_list: List[Tuple[int, Dict[str, Any], float, float]] = []
            if "cards" in col:
                subcards = col["cards"]
                h_weights = [float(sc.get("height_weight", 1.0)) for sc in subcards]
                hw_sum = sum(h_weights)
                avail_col_h = cards_total_h - stack_gap * (len(subcards) - 1)
                sy = cur_y
                for sc_idx, (sc, hwt) in enumerate(zip(subcards, h_weights)):
                    sc_h = avail_col_h * (hwt / hw_sum)
                    card_list.append((sc_idx, sc, sy, sc_h))
                    sy += sc_h + stack_gap
            else:
                card_list.append((0, col, cur_y, cards_total_h))

            for sc_idx, card, cy, ch in card_list:
                ix, iy, iw, ih = self._compute_card_inner_rect(card, cur_x, cy, col_w, ch)
                gap = float(card.get("block_gap_cm", 0.20))
                for slot in compute_figure_image_slots(card.get("blocks", []), ix, iy, iw, ih, gap, expand_single_panel=True):
                    slot["column_index"] = c_idx
                    slot["card_index"] = sc_idx
                    slot["card_title"] = str(card.get("title", ""))
                    all_slots.append(slot)
            cur_x += col_w + col_gap

        return all_slots
