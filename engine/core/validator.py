"""Pre-build Deck Spec Validator: enforces L1 Invariants + L3 Active Static Guardrails.

- L1 Invariants come directly from ``theme.yaml`` (single source of truth) and
  universal presentation constraints (font readability floor, non-empty slides,
  title single-line width, image asset availability).
- L3 Static Guardrails are loaded dynamically from ``guardrails/active.yaml``.
  Disabling or deleting a rule in ``active.yaml`` immediately retires its check.
"""

from __future__ import annotations

from dataclasses import dataclass, field
import os
import re
from typing import Any, Dict, Iterable, List, Optional, Tuple
import yaml

from .base_theme import BaseThemeRenderer, ThemeSpec
from .ooxml import resolve_image_path, visual_cjk_len


@dataclass
class ValidationResult:
    errors: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    checked_guardrails: List[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return len(self.errors) == 0

    def to_dict(self) -> Dict[str, Any]:
        return {
            "ok": self.ok,
            "errors": self.errors,
            "warnings": self.warnings,
            "checked_guardrails": self.checked_guardrails,
        }


def load_active_guardrails(plugin_root: str) -> List[Dict[str, Any]]:
    path = os.path.join(plugin_root, "guardrails", "active.yaml")
    if not os.path.isfile(path):
        return []
    with open(path, "r", encoding="utf-8") as f:
        data = yaml.safe_load(f) or {}
    rules = data.get("guardrails", [])
    return [r for r in rules if isinstance(r, dict) and r.get("enabled", True)]


def _extract_slide_title_text(slide_spec: Dict[str, Any]) -> str:
    raw = slide_spec.get("title", "")
    if isinstance(raw, dict):
        parts = [str(raw.get("number", "")).strip(), str(raw.get("topic", "")).strip(), str(raw.get("milestone", "")).strip()]
        return " ".join(p for p in parts if p)
    return str(raw).strip()


def _iter_all_cards(slide_spec: Dict[str, Any]) -> Iterable[Tuple[int, Dict[str, Any]]]:
    for c_idx, col in enumerate(slide_spec.get("columns", [])):
        if isinstance(col, dict) and "cards" in col:
            for sc in col.get("cards", []):
                if isinstance(sc, dict):
                    yield c_idx, sc
        elif isinstance(col, dict):
            yield c_idx, col


def _iter_all_texts(obj: Any) -> Iterable[str]:
    if isinstance(obj, str):
        yield obj
    elif isinstance(obj, list):
        for it in obj:
            yield from _iter_all_texts(it)
    elif isinstance(obj, dict):
        for k, v in obj.items():
            if k in ("image", "main_image", "banner", "asset_base_dir", "template", "template_style", "type", "layout"):
                continue
            yield from _iter_all_texts(v)


def _walk_font_sizes(obj: Any, slide_idx: int, min_global: float, min_body: float, errors: List[str], warnings: List[str]) -> None:
    if isinstance(obj, list):
        for it in obj:
            _walk_font_sizes(it, slide_idx, min_global, min_body, errors, warnings)
        return
    if not isinstance(obj, dict):
        return
    obj_type = obj.get("type", "")
    for key, val in obj.items():
        if key.endswith("_size_pt") and isinstance(val, (int, float)):
            fval = float(val)
            if fval < min_global:
                errors.append(
                    f"[L1] Slide {slide_idx}: {key}={fval:g}pt 低于全局可读性硬底线 ({min_global:g}pt)。"
                )
            elif key == "font_size_pt" and obj_type in ("bullets", "text_banner") and fval < min_body:
                warnings.append(
                    f"[L1] Slide {slide_idx}: 正文块 {key}={fval:g}pt 低于推荐正文底线 ({min_body:g}pt)。"
                )
        elif isinstance(val, (dict, list)):
            _walk_font_sizes(val, slide_idx, min_global, min_body, errors, warnings)


def _walk_images(obj: Any, slide_idx: int, base_dir: str, warnings: List[str]) -> None:
    if isinstance(obj, list):
        for it in obj:
            _walk_images(it, slide_idx, base_dir, warnings)
        return
    if not isinstance(obj, dict):
        return
    for key in ("image", "main_image", "banner"):
        val = obj.get(key)
        if isinstance(val, str) and val.strip():
            resolved = resolve_image_path(val.strip(), base_dir)
            if not resolved or not os.path.exists(resolved):
                warnings.append(f"[L1] Slide {slide_idx}: 图片路径不存在 '{val}'（将渲染占位框）。")
    for k, v in obj.items():
        if isinstance(v, (dict, list)):
            _walk_images(v, slide_idx, base_dir, warnings)


def _run_static_guardrail(
    rule: Dict[str, Any],
    deck_spec: Dict[str, Any],
    errors: List[str],
    warnings: List[str],
) -> None:
    rid = str(rule.get("id", "unknown"))
    severity = str(rule.get("severity", "warn")).lower()
    target_list = errors if severity == "error" else warnings
    detector = str(rule.get("detector", "")).strip()
    patterns = [str(p) for p in rule.get("patterns", []) if str(p).strip()]
    slides = deck_spec.get("slides", [])

    if detector == "closing_slide_title":
        if deck_spec.get("allow_closing_slide"):
            return
        for idx, s in enumerate(slides, 1):
            if not isinstance(s, dict):
                continue
            title = _extract_slide_title_text(s)
            for pat in patterns:
                if re.search(pat, title, re.IGNORECASE):
                    target_list.append(
                        f"[L3:{rid}] Slide {idx}: 疑似致谢/结束页标题 '{title}'。默认不生成尾页（如确需保留请设 allow_closing_slide: true）。"
                    )
                    break

    elif detector == "title_regex":
        for idx, s in enumerate(slides, 1):
            if not isinstance(s, dict):
                continue
            title = _extract_slide_title_text(s)
            for pat in patterns:
                if re.search(pat, title, re.IGNORECASE):
                    target_list.append(
                        f"[L3:{rid}] Slide {idx}: 标题 '{title}' 命中冗余/自问自答模式 '{pat}'，请直接陈述核心事实。"
                    )
                    break

    elif detector == "text_regex":
        for idx, s in enumerate(slides, 1):
            if not isinstance(s, dict):
                continue
            for txt in _iter_all_texts(s):
                for pat in patterns:
                    if re.search(pat, txt, re.IGNORECASE):
                        target_list.append(
                            f"[L3:{rid}] Slide {idx}: 文案命中禁止/黑话表达 '{pat}' -> '{txt[:32]}'。"
                        )
                        break

    elif detector == "card_multi_figure":
        max_figs = int(rule.get("max_figures_in_multi_col_card", 1))
        for idx, s in enumerate(slides, 1):
            if not isinstance(s, dict):
                continue
            cols = s.get("columns", [])
            if len(cols) < 2:
                continue
            for c_idx, card in _iter_all_cards(s):
                blocks = card.get("blocks", [])
                fig_blocks = [b for b in blocks if isinstance(b, dict) and b.get("type") in ("figure", "figure_row")]
                if len(fig_blocks) > max_figs and len(cols) >= 2:
                    # Only warn if the card looks like it's packing multiple independent charts in a half-page card
                    chart_like = sum(
                        1
                        for b in fig_blocks
                        if any(
                            kw in str(b.get("title", "") + str(b.get("placeholder", "")))
                            for kw in ("柱状", "折线", "散点", "曲线", "帕累托", "消融", "对比", "统计", "量化", "定量", "chart", "plot")
                        )
                    )
                    if chart_like >= 2:
                        target_list.append(
                            f"[L3:{rid}] Slide {idx} 第 {c_idx + 1} 栏卡片 '{card.get('title', '')}': "
                            f"多栏半页卡片内堆叠了 {chart_like} 个统计图表块，容易导致图字拥挤，建议拆页或保持一卡一主图。"
                        )


def validate_spec(
    deck_spec: Dict[str, Any],
    theme_spec: ThemeSpec,
    renderer: BaseThemeRenderer,
    base_dir: str,
    plugin_root: str,
) -> ValidationResult:
    """Validate a deck spec against L1 Invariants + theme hooks + L3 Active Static Guardrails."""
    res = ValidationResult()

    slides = deck_spec.get("slides")
    if not isinstance(slides, list) or not slides:
        res.errors.append("[L1] JSON 规格缺少非空的 'slides' 列表。")
        return res

    title_max_cjk = theme_spec.limits.get("title_max_cjk")

    for idx, slide_spec in enumerate(slides, 1):
        if not isinstance(slide_spec, dict):
            res.errors.append(f"[L1] Slide {idx}: 必须是 JSON 对象。")
            continue

        # L1: Universal font-size readability audit
        _walk_font_sizes(
            slide_spec, idx, theme_spec.min_global_pt, theme_spec.min_body_pt, res.errors, res.warnings
        )

        # L1: Image path audit
        _walk_images(slide_spec, idx, base_dir, res.warnings)

        # L1: Title single-line width limit from theme.yaml (skip cover slides)
        if slide_spec.get("layout") != "cover" and title_max_cjk:
            t_txt = _extract_slide_title_text(slide_spec)
            t_len = visual_cjk_len(t_txt)
            if t_len > float(title_max_cjk):
                res.warnings.append(
                    f"[L1] Slide {idx}: 标题宽约 {t_len:.1f} 中文字宽 > 模版上限 {title_max_cjk}，单行可能折行 -> '{t_txt}'"
                )

        # Theme-specific hook
        t_errs, t_warns = renderer.validate_slide(slide_spec, idx)
        res.errors.extend(t_errs)
        res.warnings.extend(t_warns)

    # Top-level cover image audit if present
    if isinstance(deck_spec.get("cover"), dict):
        _walk_images(deck_spec["cover"], 0, base_dir, res.warnings)

    # L3: Active static guardrails loaded dynamically from guardrails/active.yaml
    for rule in load_active_guardrails(plugin_root):
        if str(rule.get("check_mode", "")).lower() == "static":
            res.checked_guardrails.append(str(rule.get("id", "unknown")))
            _run_static_guardrail(rule, deck_spec, res.errors, res.warnings)

    return res
