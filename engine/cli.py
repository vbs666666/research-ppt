#!/usr/bin/env python3
"""Unified CLI for the modular research-ppt plugin engine.

Subcommands:
    list-themes     Dynamically discover all installed themes under themes/
    theme-spec      Show theme.yaml, guide.md, and example path for one theme
    slot-size       Compute exact 1:1 physical figure slot sizes (cm & inches)
    validate        Run L1 + L3 static pre-build validation on a deck spec JSON
    build           Validate and compile a deck spec JSON into a PPTX
    verify          Run OOXML, notes, font-size, figure-scale checks & PNG render
    make-template   Generate/refresh base.pptx for one or all installed themes
    export          Export a clean shareable plugin bundle (excluding chosen themes)
"""

from __future__ import annotations

import argparse
import json
import os
import sys

PLUGIN_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PLUGIN_ROOT not in sys.path:
    sys.path.insert(0, PLUGIN_ROOT)

from engine.builder import build_deck, compute_deck_slot_sizes, export_plugin
from engine.core.base_theme import build_base_pptx_for_theme
from engine.core.validator import load_active_guardrails, validate_spec
from engine.core.verifier import verify_deck
from engine.registry import ThemeRegistry


def _cmd_list_themes(args: argparse.Namespace, reg: ThemeRegistry) -> int:
    summaries = reg.list_summaries()
    if args.json:
        print(json.dumps({"themes": summaries}, ensure_ascii=False, indent=2))
        return 0
    if not summaries:
        print("[WARN] 当前 themes/ 目录下没有可用模版。")
        return 0
    print(f"当前已安装 {len(summaries)} 套模版：")
    for s in summaries:
        print(f"  - {s['id']} ({s['name']}) v{s['version']}: {s['description']}")
        if s.get("recommended_for"):
            print(f"      适用：{s['recommended_for']}")
    return 0


def _cmd_theme_spec(args: argparse.Namespace, reg: ThemeRegistry) -> int:
    info = reg.get_bundle_info(args.theme_id)
    if args.json:
        print(json.dumps(info, ensure_ascii=False, indent=2))
        return 0
    t = info["theme"]
    print(f"=== 模版：{t.get('id')} ({t.get('name')}) ===")
    print(f"示例文件：{info.get('example_path')}")
    print(f"母版状态：{'已生成' if info.get('base_pptx_exists') else '缺失（将自动生成）'}")
    print("\n--- guide.md ---")
    print(info.get("guide_markdown", "").strip())
    return 0


def _cmd_slot_size(args: argparse.Namespace, reg: ThemeRegistry) -> int:
    raw = args.slide_spec
    if os.path.isfile(raw):
        with open(raw, "r", encoding="utf-8") as f:
            data = json.load(f)
        if "slides" in data and isinstance(data["slides"], list):
            idx = max(0, args.slide_index - 1)
            slide_spec = data["slides"][idx]
        else:
            slide_spec = data
    else:
        slide_spec = json.loads(raw)

    show_pn = None
    if args.show_page_number is not None:
        show_pn = args.show_page_number.lower() in ("1", "true", "yes")
    res = compute_deck_slot_sizes(slide_spec, args.theme_id, reg, show_page_number=show_pn)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def _cmd_validate(args: argparse.Namespace, reg: ThemeRegistry) -> int:
    with open(args.spec, "r", encoding="utf-8") as f:
        spec = json.load(f)
    base_dir = os.path.dirname(os.path.abspath(args.spec))
    if spec.get("asset_base_dir"):
        abd = str(spec["asset_base_dir"])
        base_dir = abd if os.path.isabs(abd) else os.path.normpath(os.path.join(base_dir, abd))
    raw_theme = args.theme or spec.get("template") or spec.get("template_style")
    renderer = reg.load_renderer(raw_theme)
    val = validate_spec(spec, renderer.spec, renderer, base_dir, reg.plugin_root)
    if args.json:
        print(json.dumps(val.to_dict(), ensure_ascii=False, indent=2))
    else:
        print(f"模版：{renderer.spec.id} | 已检查 L3 规则：{val.checked_guardrails}")
        for e in val.errors:
            print(f"[ERR] {e}")
        for w in val.warnings:
            print(f"[WARN] {w}")
        if val.ok and not val.warnings:
            print("[OK] 预检全部通过，0 错误 0 警告。")
    return 0 if val.ok else 2


def _cmd_build(args: argparse.Namespace, reg: ThemeRegistry) -> int:
    res = build_deck(
        args.spec,
        args.output,
        reg,
        theme_override=args.theme,
        template_pptx_override=args.template_pptx,
        strict=args.strict,
    )
    verify_res = None
    if args.verify_dir:
        spec_obj = reg.get_spec(res["theme_id"])
        verify_res = verify_deck(
            res["output_path"],
            out_dir=args.verify_dir,
            width=args.width,
            min_global_pt=spec_obj.min_global_pt,
            min_body_pt=spec_obj.min_body_pt,
            render_pngs=True,
        )

    if args.json:
        payload = {"build": res}
        if verify_res is not None:
            payload["verify"] = verify_res
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(f"[OK] Built PPTX ({res['theme_id']}): {res['output_path']} ({res['slide_count']} slides)")
        for e in res["validation_errors"]:
            print(f"[ERR] {e}")
        if res["warnings"]:
            print(f"[WARN] {len(res['warnings'])} preflight warning(s):")
            for w in res["warnings"]:
                print(f"  - {w}")
        else:
            print("[OK] Preflight passed with 0 warnings.")
        if verify_res is not None:
            print(f"=== Post-Build Verification ({'PASS' if verify_res['ok'] else 'FAIL'}) ===")
            for e in verify_res["errors"]:
                print(f"[ERR] {e}")
            for w in verify_res["warnings"]:
                print(f"[WARN] {w}")
            for p in verify_res["rendered_pngs"]:
                print(f"  [PNG] {p}")

    ok = res["ok"] and (verify_res["ok"] if verify_res is not None else True)
    return 0 if ok else 2


def _cmd_verify(args: argparse.Namespace, reg: ThemeRegistry) -> int:
    min_global = 14.0
    min_body = 16.0
    if args.theme:
        ts = reg.get_spec(args.theme)
        min_global = ts.min_global_pt
        min_body = ts.min_body_pt
    res = verify_deck(
        args.pptx,
        out_dir=args.out_dir,
        width=args.width,
        min_global_pt=min_global,
        min_body_pt=min_body,
        render_pngs=bool(args.out_dir and not args.no_render),
    )
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(f"=== Verify {args.pptx} ({res['slide_count']} slides, min_font={res['min_font_pt']}pt) ===")
        for e in res["errors"]:
            print(f"[ERR] {e}")
        for w in res["warnings"]:
            print(f"[WARN] {w}")
        if res["ok"] and not res["warnings"]:
            print("[OK] 全部检测通过。")
        for p in res["rendered_pngs"]:
            print(f"  [PNG] {p}")
    return 0 if res["ok"] else 2


def _cmd_make_template(args: argparse.Namespace, reg: ThemeRegistry) -> int:
    targets = [s.id for s in reg.list_specs()] if args.theme == "all" else [reg.resolve_id(args.theme)]
    built = []
    for tid in targets:
        renderer = reg.load_renderer(tid)
        out = build_base_pptx_for_theme(renderer.spec, renderer)
        built.append({"theme_id": tid, "base_pptx": out})
        if not args.json:
            print(f"[OK] Generated base.pptx for '{tid}': {out}")
    if args.json:
        print(json.dumps({"built": built}, ensure_ascii=False, indent=2))
    return 0


def _cmd_list_guardrails(args: argparse.Namespace, reg: ThemeRegistry) -> int:
    rules = load_active_guardrails(reg.plugin_root)
    if args.json:
        print(json.dumps({"active_guardrails": rules}, ensure_ascii=False, indent=2))
        return 0
    print(f"当前生效的 L3 模型纠偏规则（{len(rules)} 条）：")
    for r in rules:
        print(f"  - [{r.get('check_mode')}] {r.get('id')}: {r.get('rule')}")
    return 0


def _cmd_export(args: argparse.Namespace, reg: ThemeRegistry) -> int:
    res = export_plugin(
        reg.plugin_root,
        args.out_dir,
        exclude_themes=args.exclude,
        include_themes=args.include,
        include_skeleton=not args.no_skeleton,
    )
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    else:
        print(f"[OK] Exported clean plugin bundle -> {res['output_dir']}")
        print(f"  保留模版：{res['kept_themes']}")
        print(f"  剔除模版：{res['removed_themes']}")
    return 0


def main() -> None:
    parser = argparse.ArgumentParser(description="Unified CLI for research-ppt plugin.")
    sub = parser.add_subparsers(dest="command", required=True)

    p_list = sub.add_parser("list-themes", help="List all installed themes dynamically.")
    p_list.add_argument("--json", action="store_true")

    p_spec = sub.add_parser("theme-spec", help="Show theme.yaml and guide.md for a theme.")
    p_spec.add_argument("theme_id")
    p_spec.add_argument("--json", action="store_true")

    p_slot = sub.add_parser("slot-size", help="Compute 1:1 physical figure slot sizes (cm & in).")
    p_slot.add_argument("theme_id")
    p_slot.add_argument("slide_spec", help="Inline JSON string or path to slide/deck spec JSON.")
    p_slot.add_argument("--slide-index", type=int, default=1, help="1-based slide index if deck JSON passed.")
    p_slot.add_argument("--show-page-number", default=None)

    p_val = sub.add_parser("validate", help="Pre-build validate a deck spec JSON.")
    p_val.add_argument("spec")
    p_val.add_argument("--theme", default=None)
    p_val.add_argument("--json", action="store_true")

    p_build = sub.add_parser("build", help="Compile a deck spec JSON into PPTX.")
    p_build.add_argument("spec")
    p_build.add_argument("output")
    p_build.add_argument("--theme", default=None)
    p_build.add_argument("--template-pptx", default=None)
    p_build.add_argument("--strict", action="store_true")
    p_build.add_argument("--verify-dir", default=None, help="Optionally verify and render slide PNGs here.")
    p_build.add_argument("--width", type=int, default=1920)
    p_build.add_argument("--json", action="store_true")

    p_ver = sub.add_parser("verify", help="Validate built PPTX and render slide PNGs.")
    p_ver.add_argument("pptx")
    p_ver.add_argument("out_dir", nargs="?", default=None)
    p_ver.add_argument("--theme", default=None)
    p_ver.add_argument("--width", type=int, default=1920)
    p_ver.add_argument("--no-render", action="store_true")
    p_ver.add_argument("--json", action="store_true")

    p_mk = sub.add_parser("make-template", help="Generate/rebuild base.pptx for theme(s).")
    p_mk.add_argument("--theme", default="all", help="Theme ID or 'all'.")
    p_mk.add_argument("--json", action="store_true")

    p_gr = sub.add_parser("list-guardrails", help="List currently active L3 model guardrails.")
    p_gr.add_argument("--json", action="store_true")

    p_exp = sub.add_parser("export", help="Export a clean shareable plugin copy.")
    p_exp.add_argument("out_dir")
    p_exp.add_argument("--exclude", nargs="*", default=[])
    p_exp.add_argument("--include", nargs="*", default=[])
    p_exp.add_argument("--no-skeleton", action="store_true")
    p_exp.add_argument("--json", action="store_true")

    args = parser.parse_args()
    reg = ThemeRegistry(PLUGIN_ROOT)

    dispatch = {
        "list-themes": _cmd_list_themes,
        "theme-spec": _cmd_theme_spec,
        "slot-size": _cmd_slot_size,
        "validate": _cmd_validate,
        "build": _cmd_build,
        "verify": _cmd_verify,
        "make-template": _cmd_make_template,
        "list-guardrails": _cmd_list_guardrails,
        "export": _cmd_export,
    }
    try:
        rc = dispatch[args.command](args, reg)
    except Exception as exc:
        print(f"[ERR] {exc}", file=sys.stderr)
        sys.exit(1)
    sys.exit(rc)


if __name__ == "__main__":
    main()
