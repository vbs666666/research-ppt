"""Starter skeleton renderer — copy ``themes/_skeleton/`` to ``themes/<id>/`` to add a new theme."""

from __future__ import annotations

from typing import Any, Dict, List, Optional

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Cm

from engine.core.base_theme import BaseThemeRenderer, ThemeSpec
from engine.core.blocks import compute_figure_image_slots, layout_and_render_blocks
from engine.core.ooxml import (
    BLACK,
    SLIDE_W_CM,
    WHITE,
    add_rounded_rect,
    add_textbox,
    set_no_line,
    set_no_shadow,
    set_run_font,
    set_text_frame_margins,
)

MARGIN_X_CM = 1.10
CONTENT_W_CM = SLIDE_W_CM - 2 * MARGIN_X_CM
CONTENT_TOP_CM = 2.60
CONTENT_BOTTOM_CM = 18.00


class SkeletonThemeRenderer(BaseThemeRenderer):
    """Minimal clean starter theme renderer."""

    def __init__(self, spec: ThemeSpec) -> None:
        super().__init__(spec)
        self.primary = spec.color("primary", RGBColor(0x1B, 0x5E, 0x20))
        self.line_gray = spec.color("line_gray", RGBColor(0xCF, 0xD8, 0xDC))
        self.card_border = spec.color("card_border", RGBColor(0xCF, 0xD8, 0xDC))
        self.text_muted = spec.color("text_muted", RGBColor(0x54, 0x6E, 0x7A))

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
        slide = prs.slides.add_slide(prs.slide_layouts[0])

        title_text = str(slide_spec.get("title", "")).strip()
        title_sz = float(slide_spec.get("title_size_pt", self.spec.typography.get("title_pt", 28)))
        add_textbox(
            slide,
            MARGIN_X_CM,
            0.55,
            CONTENT_W_CM,
            1.45,
            title_text,
            ctx=self.ctx,
            size_pt=title_sz,
            bold=True,
            color=BLACK,
            align=PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.MIDDLE,
        )

        rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(MARGIN_X_CM), Cm(2.12), Cm(CONTENT_W_CM), Cm(0.06))
        rule.fill.solid()
        rule.fill.fore_color.rgb = self.primary
        set_no_line(rule)
        set_no_shadow(rule)

        columns = slide_spec.get("columns", [])
        if columns:
            col_gap = float(slide_spec.get("col_gap_cm", 0.50))
            weights = [float(c.get("width", 1.0)) for c in columns]
            avail_w = CONTENT_W_CM - col_gap * (len(columns) - 1)
            w_sum = sum(weights)
            card_h = CONTENT_BOTTOM_CM - CONTENT_TOP_CM
            cur_x = MARGIN_X_CM
            for col, wt in zip(columns, weights):
                col_w = avail_w * (wt / w_sum)
                add_rounded_rect(
                    slide,
                    cur_x,
                    CONTENT_TOP_CM,
                    col_w,
                    card_h,
                    fill_color=WHITE,
                    border_color=self.card_border,
                    border_pt=1.0,
                    radius_adj=0.03,
                    shadow=False,
                )
                ctitle = str(col.get("title", ""))
                inner_top = CONTENT_TOP_CM + 0.30
                if ctitle:
                    add_textbox(
                        slide,
                        cur_x + 0.30,
                        inner_top,
                        col_w - 0.60,
                        0.90,
                        ctitle,
                        ctx=self.ctx,
                        size_pt=float(self.spec.typography.get("card_header_pt", 18)),
                        bold=True,
                        color=self.primary,
                        align=PP_ALIGN.LEFT,
                    )
                    inner_top += 1.05
                layout_and_render_blocks(
                    slide,
                    col.get("blocks", []),
                    cur_x + 0.32,
                    inner_top,
                    col_w - 0.64,
                    max(CONTENT_BOTTOM_CM - 0.30 - inner_top, 1.0),
                    0.20,
                    ctitle,
                    base_dir,
                    warnings,
                    slide_idx,
                    self.ctx,
                )
                cur_x += col_w + col_gap

        if show_page_number:
            pn = slide.shapes.add_textbox(Cm(30.60), Cm(18.18), Cm(2.17), Cm(0.62))
            ptf = pn.text_frame
            ptf.vertical_anchor = MSO_ANCHOR.BOTTOM
            set_text_frame_margins(ptf, 0.04, 0.04, 0.0, 0.0)
            pp = ptf.paragraphs[0]
            pp.alignment = PP_ALIGN.RIGHT
            r = pp.add_run()
            r.text = str(page_num_display)
            set_run_font(r, 14, color=self.text_muted, font_cn=self.ctx.font_cn, font_en=self.ctx.font_en)

    def compute_slot_sizes(
        self, slide_spec: Dict[str, Any], show_page_number: Optional[bool] = None
    ) -> List[Dict[str, Any]]:
        columns = slide_spec.get("columns", [])
        if not columns:
            return []
        col_gap = float(slide_spec.get("col_gap_cm", 0.50))
        weights = [float(c.get("width", 1.0)) for c in columns]
        avail_w = CONTENT_W_CM - col_gap * (len(columns) - 1)
        w_sum = sum(weights)
        slots: List[Dict[str, Any]] = []
        for c_idx, (col, wt) in enumerate(zip(columns, weights)):
            col_w = avail_w * (wt / w_sum)
            inner_top = CONTENT_TOP_CM + (1.35 if col.get("title") else 0.30)
            ih = max(CONTENT_BOTTOM_CM - 0.30 - inner_top, 1.0)
            for s in compute_figure_image_slots(col.get("blocks", []), 0.0, inner_top, col_w - 0.64, ih, 0.20):
                s["column_index"] = c_idx
                s["card_title"] = str(col.get("title", ""))
                slots.append(s)
        return slots
