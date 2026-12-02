#!/usr/bin/env python3
"""Zero-dependency Python stdlib MCP Server (JSON-RPC 2.0 over stdio) for research-ppt.

Exposes theme discovery, spec retrieval, 1:1 slot-size calculation, pre-build
validation, build+verify compilation, and theme management tools without requiring
any third-party ``mcp`` package.

Supports both MCP standard newline-delimited JSON and Content-Length framing.
"""

from __future__ import annotations

import json
import os
import sys
from typing import Any, Dict, List, Optional, Tuple

PLUGIN_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PLUGIN_ROOT not in sys.path:
    sys.path.insert(0, PLUGIN_ROOT)

from engine.builder import build_deck, compute_deck_slot_sizes, export_plugin
from engine.core.base_theme import build_base_pptx_for_theme
from engine.core.validator import load_active_guardrails, validate_spec
from engine.core.verifier import verify_deck
from engine.registry import ThemeRegistry

SERVER_INFO = {"name": "research_ppt_engine", "version": "2.0.0"}

TOOLS: List[Dict[str, Any]] = [
    {
        "name": "list_templates",
        "description": "动态列出当前插件 themes/ 目录下全部可用汇报模版（id、名称、简介、适用场景与支持的版式），以及生效中的 L3 防呆条目数量。",
        "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
    },
    {
        "name": "get_template_spec",
        "description": "按需读取指定模版的完整 theme.yaml 参数、guide.md 使用指南、example.json 路径以及当前生效的 L3 防呆清单。",
        "inputSchema": {
            "type": "object",
            "properties": {
                "theme_id": {"type": "string", "description": "模版 ID 或别名（通过 list_templates 获取）。"},
            },
            "required": ["theme_id"],
            "additionalProperties": False,
        },
    },
    {
        "name": "compute_slot_size",
        "description": "精准计算单页 SlideSpec 中各图表插槽在 PPT 里的实际物理尺寸（cm 与 inches），供 matplotlib/Pillow 1:1 绘图直接设定 figsize。",
        "inputSchema": {
            "type": "object",
            "properties": {
                "theme_id": {"type": "string", "description": "模版 ID。"},
                "slide_spec": {"type": "object", "description": "单页 SlideSpec JSON 对象。"},
                "show_page_number": {"type": "boolean", "description": "是否开启页码（省略则使用模版默认值）。"},
            },
            "required": ["theme_id", "slide_spec"],
            "additionalProperties": False,
        },
    },
    {
        "name": "validate_spec",
        "description": "编译前对 DeckSpec JSON 执行 L1 硬格式契约 + L3 当前生效静态防呆检查。",
        "inputSchema": {
            "type": "object",
            "properties": {
                "spec_path": {"type": "string", "description": "DeckSpec JSON 文件的绝对路径。"},
                "theme_override": {"type": "string", "description": "可选：覆盖 JSON 中声明的模版 ID。"},
            },
            "required": ["spec_path"],
            "additionalProperties": False,
        },
    },
    {
        "name": "build_and_verify",
        "description": "一键完成预检校验、确定性编译 PPTX、OOXML 校验、备注与字号底线审计、1:1 图片缩放检查，并可选导出逐页高清预览 PNG。",
        "inputSchema": {
            "type": "object",
            "properties": {
                "spec_path": {"type": "string", "description": "DeckSpec JSON 文件绝对路径。"},
                "output_path": {"type": "string", "description": "输出 .pptx 文件绝对路径。"},
                "preview_dir": {"type": "string", "description": "可选：导出逐页 slide_N.png 预览图的目录绝对路径。"},
                "theme_override": {"type": "string", "description": "可选：覆盖模版 ID。"},
                "strict": {"type": "boolean", "description": "为 true 时遇到 L1 错误直接中止编译（默认 false）。"},
                "screenshot_width": {"type": "integer", "description": "预览图宽度像素（默认 1920）。"},
            },
            "required": ["spec_path", "output_path"],
            "additionalProperties": False,
        },
    },
    {
        "name": "manage_theme",
        "description": "模版管理与插件维护工具：支持重建 base.pptx（make_template）、查看生效 L3 防呆清单（list_guardrails）以及去敏打包导出（export_plugin）。",
        "inputSchema": {
            "type": "object",
            "properties": {
                "action": {
                    "type": "string",
                    "enum": ["make_template", "list_guardrails", "export_plugin"],
                    "description": "操作类型。",
                },
                "theme_id": {"type": "string", "description": "用于 make_template：模版 ID 或 'all'（默认 'all'）。"},
                "out_dir": {"type": "string", "description": "用于 export_plugin：导出目标绝对路径。"},
                "exclude_themes": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "用于 export_plugin：需要剔除的模版 ID 列表。",
                },
                "include_themes": {
                    "type": "array",
                    "items": {"type": "string"},
                    "description": "用于 export_plugin：仅保留的模版 ID 列表。",
                },
            },
            "required": ["action"],
            "additionalProperties": False,
        },
    },
]


def _handle_tool_call(name: str, args: Dict[str, Any]) -> Dict[str, Any]:
    # Refresh registry on every call so hot-added or hot-deleted themes take effect immediately
    reg = ThemeRegistry(PLUGIN_ROOT)

    if name == "list_templates":
        guardrails = load_active_guardrails(PLUGIN_ROOT)
        return {
            "plugin_root": PLUGIN_ROOT,
            "themes": reg.list_summaries(),
            "active_guardrails_count": len(guardrails),
        }

    if name == "get_template_spec":
        info = reg.get_bundle_info(args["theme_id"])
        info["active_guardrails"] = load_active_guardrails(PLUGIN_ROOT)
        return info

    if name == "compute_slot_size":
        return compute_deck_slot_sizes(
            args["slide_spec"],
            args["theme_id"],
            reg,
            show_page_number=args.get("show_page_number"),
        )

    if name == "validate_spec":
        spec_path = args["spec_path"]
        with open(spec_path, "r", encoding="utf-8") as f:
            spec = json.load(f)
        base_dir = os.path.dirname(os.path.abspath(spec_path))
        if spec.get("asset_base_dir"):
            abd = str(spec["asset_base_dir"])
            base_dir = abd if os.path.isabs(abd) else os.path.normpath(os.path.join(base_dir, abd))
        raw_theme = args.get("theme_override") or spec.get("template") or spec.get("template_style")
        renderer = reg.load_renderer(raw_theme)
        val = validate_spec(spec, renderer.spec, renderer, base_dir, PLUGIN_ROOT)
        out = val.to_dict()
        out["theme_id"] = renderer.spec.id
        return out

    if name == "build_and_verify":
        build_res = build_deck(
            args["spec_path"],
            args["output_path"],
            reg,
            theme_override=args.get("theme_override"),
            strict=bool(args.get("strict", False)),
        )
        ts = reg.get_spec(build_res["theme_id"])
        preview_dir = args.get("preview_dir")
        ver_res = verify_deck(
            build_res["output_path"],
            out_dir=preview_dir,
            width=int(args.get("screenshot_width", 1920)),
            min_global_pt=ts.min_global_pt,
            min_body_pt=ts.min_body_pt,
            render_pngs=bool(preview_dir),
        )
        return {"build": build_res, "verify": ver_res}

    if name == "manage_theme":
        action = args["action"]
        if action == "make_template":
            tid_arg = args.get("theme_id", "all")
            targets = [s.id for s in reg.list_specs()] if tid_arg == "all" else [reg.resolve_id(tid_arg)]
            built = []
            for tid in targets:
                renderer = reg.load_renderer(tid)
                out = build_base_pptx_for_theme(renderer.spec, renderer)
                built.append({"theme_id": tid, "base_pptx": out})
            return {"ok": True, "built": built}
        if action == "list_guardrails":
            return {"active_guardrails": load_active_guardrails(PLUGIN_ROOT)}
        if action == "export_plugin":
            out_dir = args.get("out_dir")
            if not out_dir:
                raise ValueError("export_plugin 需要提供 out_dir 参数。")
            return export_plugin(
                PLUGIN_ROOT,
                out_dir,
                exclude_themes=args.get("exclude_themes"),
                include_themes=args.get("include_themes"),
            )
        raise ValueError(f"Unsupported action: {action}")

    raise ValueError(f"Unknown tool: {name}")


def _read_message() -> Tuple[Optional[Dict[str, Any]], str]:
    """Read one JSON-RPC message; auto-detects Content-Length vs newline-delimited framing."""
    stream = sys.stdin.buffer
    while True:
        line = stream.readline()
        if not line:
            return None, "jsonl"
        stripped = line.strip()
        if not stripped:
            continue
        if stripped.lower().startswith(b"content-length:"):
            length = int(stripped.split(b":", 1)[1].strip())
            while True:
                hdr = stream.readline()
                if not hdr or hdr in (b"\r\n", b"\n"):
                    break
            body = stream.read(length)
            return json.loads(body.decode("utf-8")), "lsp"
        return json.loads(stripped.decode("utf-8")), "jsonl"


def _write_message(payload: Dict[str, Any], framing: str) -> None:
    encoded = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    out = sys.stdout.buffer
    if framing == "lsp":
        header = f"Content-Length: {len(encoded)}\r\n\r\n".encode("ascii")
        out.write(header + encoded)
    else:
        out.write(encoded + b"\n")
    out.flush()


def main() -> None:
    while True:
        try:
            msg, framing = _read_message()
        except Exception as exc:
            print(f"[mcp_server] read error: {exc}", file=sys.stderr)
            break
        if msg is None:
            break

        method = msg.get("method")
        req_id = msg.get("id")
        params = msg.get("params") or {}

        # Notifications have no id and expect no response
        if req_id is None:
            continue

        try:
            if method == "initialize":
                client_ver = params.get("protocolVersion", "2024-11-05")
                result = {
                    "protocolVersion": client_ver,
                    "capabilities": {"tools": {}},
                    "serverInfo": SERVER_INFO,
                }
            elif method == "ping":
                result = {}
            elif method == "tools/list":
                result = {"tools": TOOLS}
            elif method == "resources/list":
                result = {"resources": []}
            elif method == "prompts/list":
                result = {"prompts": []}
            elif method == "tools/call":
                tool_name = params.get("name", "")
                tool_args = params.get("arguments") or {}
                data = _handle_tool_call(tool_name, tool_args)
                result = {
                    "content": [{"type": "text", "text": json.dumps(data, ensure_ascii=False, indent=2)}],
                    "isError": False,
                }
            else:
                _write_message(
                    {"jsonrpc": "2.0", "id": req_id, "error": {"code": -32601, "message": f"Method not found: {method}"}},
                    framing,
                )
                continue

            _write_message({"jsonrpc": "2.0", "id": req_id, "result": result}, framing)
        except Exception as exc:
            if method == "tools/call":
                _write_message(
                    {
                        "jsonrpc": "2.0",
                        "id": req_id,
                        "result": {"content": [{"type": "text", "text": f"Error: {exc}"}], "isError": True},
                    },
                    framing,
                )
            else:
                _write_message(
                    {"jsonrpc": "2.0", "id": req_id, "error": {"code": -32000, "message": str(exc)}},
                    framing,
                )


if __name__ == "__main__":
    main()
