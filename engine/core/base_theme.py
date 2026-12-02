"""Theme specification schema, abstract renderer base, and generic PPTX master builder."""

from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass, field
import os
import shutil
import tempfile
from typing import Any, Dict, List, Optional, Tuple
import zipfile

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
import yaml

from .ooxml import (
    A_NS,
    DEFAULT_BODY_TEXT,
    DEFAULT_FONT,
    DEFAULT_INNER_GRAY,
    NSMAP,
    P_NS,
    SLIDE_H_EMU,
    SLIDE_W_EMU,
    WHITE,
    RenderContext,
    parse_hex_color,
)


@dataclass
class ThemeSpec:
    """Single source of truth parsed from ``themes/<id>/theme.yaml``."""

    id: str
    name: str
    description: str
    theme_dir: str
    aliases: List[str] = field(default_factory=list)
    version: str = "1.0.0"
    recommended_for: str = ""
    palette: Dict[str, str] = field(default_factory=dict)
    master_colors: Dict[str, str] = field(default_factory=dict)
    cover_palette: Dict[str, str] = field(default_factory=dict)
    typography: Dict[str, Any] = field(default_factory=dict)
    limits: Dict[str, Any] = field(default_factory=dict)
    defaults: Dict[str, Any] = field(default_factory=dict)
    layouts: List[Dict[str, Any]] = field(default_factory=list)
    raw: Dict[str, Any] = field(default_factory=dict)

    @property
    def base_pptx_path(self) -> str:
        return os.path.join(self.theme_dir, "base.pptx")

    @property
    def guide_path(self) -> str:
        return os.path.join(self.theme_dir, "guide.md")

    @property
    def example_path(self) -> str:
        return os.path.join(self.theme_dir, "example.json")

    @property
    def renderer_path(self) -> str:
        return os.path.join(self.theme_dir, "renderer.py")

    @property
    def font_cn(self) -> str:
        return str(self.typography.get("font_cn", DEFAULT_FONT))

    @property
    def font_en(self) -> str:
        return str(self.typography.get("font_en", self.font_cn))

    @property
    def min_global_pt(self) -> float:
        return float(self.typography.get("min_global_pt", 14.0))

    @property
    def min_body_pt(self) -> float:
        return float(self.typography.get("min_body_pt", 16.0))

    @property
    def default_show_page_number(self) -> bool:
        return bool(self.defaults.get("show_page_number", True))

    @property
    def default_deck_title(self) -> str:
        return str(self.defaults.get("deck_title", f"{self.name}汇报"))

    def color(self, key: str, fallback: RGBColor) -> RGBColor:
        return parse_hex_color(self.palette.get(key), fallback)

    def cover_color(self, key: str, fallback: RGBColor) -> RGBColor:
        return parse_hex_color(self.cover_palette.get(key, self.palette.get(key)), fallback)

    def to_summary_dict(self) -> Dict[str, Any]:
        return {
            "id": self.id,
            "name": self.name,
            "aliases": self.aliases,
            "version": self.version,
            "description": self.description,
            "recommended_for": self.recommended_for,
            "layouts": [lt.get("id") for lt in self.layouts if isinstance(lt, dict)],
            "default_show_page_number": self.default_show_page_number,
        }

    @classmethod
    def from_yaml(cls, yaml_path: str) -> "ThemeSpec":
        with open(yaml_path, "r", encoding="utf-8") as f:
            data = yaml.safe_load(f) or {}
        theme_dir = os.path.dirname(os.path.abspath(yaml_path))
        theme_id = str(data.get("id") or os.path.basename(theme_dir)).strip()
        if not theme_id:
            raise ValueError(f"Theme YAML missing 'id': {yaml_path}")
        return cls(
            id=theme_id,
            name=str(data.get("name", theme_id)),
            description=str(data.get("description", "")).strip(),
            theme_dir=theme_dir,
            aliases=[str(a).strip() for a in data.get("aliases", []) if str(a).strip()],
            version=str(data.get("version", "1.0.0")),
            recommended_for=str(data.get("recommended_for", "")).strip(),
            palette=dict(data.get("palette", {})),
            master_colors=dict(data.get("master_colors", {})),
            cover_palette=dict(data.get("cover_palette", {})),
            typography=dict(data.get("typography", {})),
            limits=dict(data.get("limits", {})),
            defaults=dict(data.get("defaults", {})),
            layouts=list(data.get("layouts", [])),
            raw=data,
        )


class BaseThemeRenderer(ABC):
    """Contract every hot-pluggable theme renderer under ``themes/<id>/renderer.py`` implements."""

    def __init__(self, spec: ThemeSpec) -> None:
        self.spec = spec
        self.ctx = self.build_context()

    def build_context(self) -> RenderContext:
        primary = self.spec.color("primary", RGBColor(0x01, 0x49, 0x8B))
        inner_gray = self.spec.color("inner_gray", DEFAULT_INNER_GRAY)
        body_text = self.spec.color("text_body", DEFAULT_BODY_TEXT)
        return RenderContext(
            accent_color=primary,
            font_cn=self.spec.font_cn,
            font_en=self.spec.font_en,
            inner_panel_color=inner_gray,
            body_text_color=body_text,
            min_global_pt=self.spec.min_global_pt,
            min_body_pt=self.spec.min_body_pt,
        )

    @abstractmethod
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
        """Render a single content slide into ``prs``."""

    def compute_slot_sizes(
        self,
        slide_spec: Dict[str, Any],
        show_page_number: Optional[bool] = None,
    ) -> List[Dict[str, Any]]:
        """Compute exact physical slot sizes (cm & inches) for figure blocks on a slide."""
        return []

    def customize_layout_xml(self, layout_bytes: bytes) -> bytes:
        """Customize ``ppt/slideLayouts/slideLayout1.xml`` when generating ``base.pptx``.

        Default implementation produces a clean blank 16:9 layout with no stray placeholders.
        """
        root = etree.fromstring(layout_bytes)
        root.attrib["type"] = "blank"
        cSld = root.find("p:cSld", NSMAP)
        if cSld is not None:
            cSld.attrib["name"] = f"{self.spec.name}版式"
            spTree = cSld.find("p:spTree", NSMAP)
            if spTree is not None:
                for sp in list(spTree.findall("p:sp", NSMAP)):
                    spTree.remove(sp)
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    def validate_slide(self, slide_spec: Dict[str, Any], slide_idx: int) -> Tuple[List[str], List[str]]:
        """Optional theme-specific pre-build validation hook. Returns (errors, warnings)."""
        return [], []


def _apply_theme_xml(theme_bytes: bytes, spec: ThemeSpec) -> bytes:
    root = etree.fromstring(theme_bytes)
    clr_scheme = root.find(".//a:clrScheme", NSMAP)
    if clr_scheme is not None and spec.master_colors:
        clr_scheme.attrib["name"] = f"ResearchPPT_{spec.id}"
        for key, hex_val in spec.master_colors.items():
            node = clr_scheme.find(f"a:{key}", NSMAP)
            if node is not None:
                for child in list(node):
                    node.remove(child)
                srgb = etree.SubElement(node, f"{{{A_NS}}}srgbClr")
                srgb.attrib["val"] = str(hex_val).strip().lstrip("#").upper()

    font_scheme = root.find(".//a:fontScheme", NSMAP)
    if font_scheme is not None:
        font_scheme.attrib["name"] = "UnifiedThemeFont"
        for group_name in ("majorFont", "minorFont"):
            grp = font_scheme.find(f"a:{group_name}", NSMAP)
            if grp is None:
                continue
            lat = grp.find("a:latin", NSMAP)
            if lat is not None:
                lat.attrib["typeface"] = spec.font_en
            ea = grp.find("a:ea", NSMAP)
            if ea is not None:
                ea.attrib["typeface"] = spec.font_cn
            for f in grp.findall("a:font", NSMAP):
                if f.attrib.get("script") in ("Hans", "Hant"):
                    f.attrib["typeface"] = spec.font_cn

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _clean_master_xml(master_bytes: bytes) -> bytes:
    root = etree.fromstring(master_bytes)
    spTree = root.find("p:cSld/p:spTree", NSMAP)
    if spTree is not None:
        for sp in list(spTree.findall("p:sp", NSMAP)):
            ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NSMAP)
            if ph is not None and ph.attrib.get("type", "") in ("dt", "ftr", "sldNum"):
                spTree.remove(sp)
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def build_base_pptx_for_theme(
    spec: ThemeSpec,
    renderer: BaseThemeRenderer,
    out_path: Optional[str] = None,
) -> str:
    """Generate a clean 16:9 ``base.pptx`` strictly driven by ``theme.yaml`` and renderer."""
    target = out_path or spec.base_pptx_path
    prs = Presentation()
    prs.slide_width = SLIDE_W_EMU
    prs.slide_height = SLIDE_H_EMU
    prs.core_properties.title = f"{spec.name}母版"
    prs.core_properties.author = ""
    prs.core_properties.comments = ""

    os.makedirs(os.path.dirname(os.path.abspath(target)), exist_ok=True)
    with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as tf:
        tmp_raw = tf.name
    prs.save(tmp_raw)

    with tempfile.NamedTemporaryFile(suffix=".pptx", delete=False) as tf2:
        tmp_out = tf2.name

    try:
        with zipfile.ZipFile(tmp_raw, "r") as zin, zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "ppt/theme/theme1.xml":
                    data = _apply_theme_xml(data, spec)
                elif item.filename == "ppt/slideMasters/slideMaster1.xml":
                    data = _clean_master_xml(data)
                elif item.filename == "ppt/slideLayouts/slideLayout1.xml":
                    data = renderer.customize_layout_xml(data)
                zout.writestr(item, data)
        shutil.move(tmp_out, target)
    finally:
        if os.path.exists(tmp_raw):
            os.remove(tmp_raw)
        if os.path.exists(tmp_out):
            os.remove(tmp_out)

    return target
