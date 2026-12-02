"""Top-level Deck Builder, 1:1 Slot-Size Calculator, and Clean Plugin Exporter."""

from __future__ import annotations

import json
import os
import shutil
from typing import Any, Dict, List, Optional, Sequence, Union

from pptx import Presentation

from .core.base_theme import build_base_pptx_for_theme
from .core.cover import render_cover_slide
from .core.validator import validate_spec
from .registry import ThemeRegistry


def _load_spec(spec_or_path: Union[str, Dict[str, Any]]) -> tuple[Dict[str, Any], str]:
    if isinstance(spec_or_path, dict):
        return spec_or_path, os.getcwd()
    with open(spec_or_path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return data, os.path.dirname(os.path.abspath(spec_or_path))


def build_deck(
    spec_or_path: Union[str, Dict[str, Any]],
    output_path: str,
    registry: ThemeRegistry,
    theme_override: Optional[str] = None,
    template_pptx_override: Optional[str] = None,
    strict: bool = False,
) -> Dict[str, Any]:
    """Validate and compile a deck spec JSON into a standardized PPTX."""
    spec, spec_dir = _load_spec(spec_or_path)

    base_dir = spec_dir
    if spec.get("asset_base_dir"):
        abd = str(spec["asset_base_dir"])
        base_dir = abd if os.path.isabs(abd) else os.path.normpath(os.path.join(spec_dir, abd))

    raw_theme = theme_override or spec.get("template") or spec.get("template_style")
    renderer = registry.load_renderer(raw_theme)
    theme_spec = renderer.spec

    # Pre-build validation (L1 + Theme hook + L3 Active Static Guardrails)
    val = validate_spec(spec, theme_spec, renderer, base_dir, registry.plugin_root)
    if strict and not val.ok:
        raise ValueError("Pre-build validation failed:\n" + "\n".join(val.errors))

    # Ensure base.pptx exists (self-healing if newly added or cleaned)
    template_pptx = template_pptx_override or theme_spec.base_pptx_path
    if not os.path.isfile(template_pptx):
        template_pptx = build_base_pptx_for_theme(theme_spec, renderer, out_path=template_pptx)

    prs = Presentation(template_pptx)
    prs.core_properties.title = str(spec.get("deck_title") or theme_spec.default_deck_title)
    prs.core_properties.author = str(spec.get("author", ""))
    prs.core_properties.comments = ""

    show_pn = bool(spec.get("show_page_number", theme_spec.default_show_page_number))
    pn_start = int(spec.get("page_number_start", 1))
    build_warnings: List[str] = list(val.warnings)

    # Optional top-level cover slide
    if isinstance(spec.get("cover"), dict):
        render_cover_slide(prs, spec["cover"], theme_spec, renderer.ctx, base_dir, build_warnings, prepend=False)

    slides = spec.get("slides", [])
    if not slides:
        raise ValueError("Spec JSON contains no slides in 'slides' list.")

    content_idx = 0
    for idx, slide_spec in enumerate(slides, start=1):
        if slide_spec.get("layout") == "cover":
            render_cover_slide(prs, slide_spec, theme_spec, renderer.ctx, base_dir, build_warnings, prepend=False)
            continue
        content_idx += 1
        pn_val = pn_start + content_idx - 1
        renderer.build_slide(prs, slide_spec, idx, base_dir, show_pn, pn_val, build_warnings)

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    prs.save(output_path)

    return {
        "ok": val.ok,
        "theme_id": theme_spec.id,
        "output_path": os.path.abspath(output_path),
        "slide_count": len(prs.slides),
        "validation_errors": val.errors,
        "warnings": build_warnings,
        "checked_guardrails": val.checked_guardrails,
    }


def compute_deck_slot_sizes(
    slide_spec: Dict[str, Any],
    theme_id: str,
    registry: ThemeRegistry,
    show_page_number: Optional[bool] = None,
) -> Dict[str, Any]:
    """Return exact physical dimensions (cm & inches) for figure slots on a slide."""
    renderer = registry.load_renderer(theme_id)
    slots = renderer.compute_slot_sizes(slide_spec, show_page_number=show_page_number)
    return {
        "theme_id": renderer.spec.id,
        "slots": slots,
        "tip": "绘制 matplotlib/Pillow 图表时请直接将 figsize 设为 (w_in, h_in)，DPI 设为 300，即可 1:1 无缩放嵌入。",
    }


def export_plugin(
    plugin_root: str,
    out_dir: str,
    exclude_themes: Optional[Sequence[str]] = None,
    include_themes: Optional[Sequence[str]] = None,
    include_skeleton: bool = True,
) -> Dict[str, Any]:
    """Export a clean, shareable copy of the plugin with selected themes removed/kept."""
    src_root = os.path.abspath(plugin_root)
    dst_root = os.path.abspath(out_dir)

    if dst_root == src_root or dst_root.startswith(src_root + os.sep):
        raise ValueError("导出目录不能位于插件源目录内部。")

    src_reg = ThemeRegistry(src_root)
    all_ids = [s.id for s in src_reg.list_specs()]

    excl = {x.strip().lower() for x in (exclude_themes or []) if x.strip()}
    incl = {x.strip().lower() for x in (include_themes or []) if x.strip()}

    kept_ids = []
    removed_ids = []
    for tid in all_ids:
        tl = tid.lower()
        keep = True
        if incl and tl not in incl:
            keep = False
        if tl in excl:
            keep = False
        (kept_ids if keep else removed_ids).append(tid)

    if not kept_ids:
        raise ValueError(f"过滤后没有任何剩余模版（原有: {all_ids}，排除: {sorted(excl)}）。")

    if os.path.exists(dst_root):
        shutil.rmtree(dst_root)

    def _ignore(dirpath: str, names: List[str]) -> set[str]:
        ignored = {n for n in names if n in ("__pycache__", ".DS_Store", ".pytest_cache") or n.endswith(".pyc")}
        if os.path.abspath(dirpath) == os.path.join(src_root, "themes"):
            for n in names:
                if n.startswith("_") and not include_skeleton:
                    ignored.add(n)
                elif not n.startswith("_") and not n.startswith(".") and n not in kept_ids:
                    ignored.add(n)
        return ignored

    shutil.copytree(src_root, dst_root, ignore=_ignore)

    # Self-verify exported plugin loads cleanly
    dst_reg = ThemeRegistry(dst_root)
    verified_ids = [s.id for s in dst_reg.list_specs()]
    for tid in verified_ids:
        dst_reg.load_renderer(tid)

    return {
        "ok": True,
        "output_dir": dst_root,
        "kept_themes": verified_ids,
        "removed_themes": removed_ids,
    }
