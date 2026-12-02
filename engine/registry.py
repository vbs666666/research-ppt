"""Dynamic hot-pluggable theme discovery and loader.

Zero hardcoded theme names: simply dropping or deleting a directory under
``themes/<id>/`` adds or removes that theme cleanly with zero residue.
"""

from __future__ import annotations

import importlib.util
import inspect
import os
from typing import Any, Dict, List, Optional, Type

from .core.base_theme import BaseThemeRenderer, ThemeSpec


class ThemeRegistry:
    """Scans ``<plugin_root>/themes/*/theme.yaml`` on demand."""

    def __init__(self, plugin_root: str) -> None:
        self.plugin_root = os.path.abspath(plugin_root)
        self.themes_dir = os.path.join(self.plugin_root, "themes")
        self._specs: Dict[str, ThemeSpec] = {}
        self._alias_map: Dict[str, str] = {}
        self.refresh()

    def refresh(self) -> None:
        self._specs.clear()
        self._alias_map.clear()
        if not os.path.isdir(self.themes_dir):
            return
        for entry in sorted(os.listdir(self.themes_dir)):
            if entry.startswith("_") or entry.startswith("."):
                continue
            tdir = os.path.join(self.themes_dir, entry)
            yaml_path = os.path.join(tdir, "theme.yaml")
            if not os.path.isdir(tdir) or not os.path.isfile(yaml_path):
                continue
            spec = ThemeSpec.from_yaml(yaml_path)
            self._specs[spec.id] = spec
            self._alias_map[spec.id.lower()] = spec.id
            self._alias_map[spec.name.lower()] = spec.id
            for alias in spec.aliases:
                self._alias_map[alias.lower()] = spec.id

    def list_specs(self) -> List[ThemeSpec]:
        return [self._specs[k] for k in sorted(self._specs.keys())]

    def list_summaries(self) -> List[Dict[str, Any]]:
        return [s.to_summary_dict() for s in self.list_specs()]

    def resolve_id(self, raw: Optional[str]) -> str:
        available = sorted(self._specs.keys())
        if not available:
            raise RuntimeError(f"未在 '{self.themes_dir}' 发现任何可用模版（每个模版需包含 theme.yaml）。")
        if not raw:
            if len(available) == 1:
                return available[0]
            raise ValueError(
                f"未指定模版 ID。当前可用模版: {', '.join(available)}。请在 JSON 顶层设置 \"template\" 或通过参数指定。"
            )
        key = str(raw).strip().lower()
        if key in self._alias_map:
            return self._alias_map[key]
        raise ValueError(
            f"未知模版 '{raw}'。当前已安装模版: {', '.join(available)}。"
        )

    def get_spec(self, raw: Optional[str]) -> ThemeSpec:
        tid = self.resolve_id(raw)
        return self._specs[tid]

    def load_renderer(self, raw: Optional[str]) -> BaseThemeRenderer:
        spec = self.get_spec(raw)
        rpath = spec.renderer_path
        if not os.path.isfile(rpath):
            raise FileNotFoundError(f"模版 '{spec.id}' 缺少渲染器文件: {rpath}")

        mod_name = f"_research_ppt_theme_{spec.id}"
        module_spec = importlib.util.spec_from_file_location(mod_name, rpath)
        if module_spec is None or module_spec.loader is None:
            raise ImportError(f"无法加载模版渲染器: {rpath}")
        module = importlib.util.module_from_spec(module_spec)
        module_spec.loader.exec_module(module)

        renderer_cls: Optional[Type[BaseThemeRenderer]] = None
        for _, obj in inspect.getmembers(module, inspect.isclass):
            if issubclass(obj, BaseThemeRenderer) and obj is not BaseThemeRenderer:
                renderer_cls = obj
                break
        if renderer_cls is None:
            raise TypeError(f"模版 '{spec.id}' 的 renderer.py 中未找到继承 BaseThemeRenderer 的渲染类。")
        return renderer_cls(spec)

    def get_bundle_info(self, raw: str) -> Dict[str, Any]:
        spec = self.get_spec(raw)
        guide_text = ""
        if os.path.isfile(spec.guide_path):
            with open(spec.guide_path, "r", encoding="utf-8") as f:
                guide_text = f.read()
        return {
            "theme": spec.raw,
            "guide_markdown": guide_text,
            "example_path": spec.example_path if os.path.isfile(spec.example_path) else None,
            "base_pptx_exists": os.path.isfile(spec.base_pptx_path),
        }
