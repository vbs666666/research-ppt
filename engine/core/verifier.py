"""Post-build PPTX Verifier: OOXML schema validation, speaker-notes check,
font-size readability audit, 1:1 figure scale audit, and high-res PNG rendering.
"""

from __future__ import annotations

import io
import os
import subprocess
from typing import Any, Dict, List, Optional, Tuple
import xml.etree.ElementTree as ET
import zipfile

from PIL import Image
from pptx import Presentation

A_NS_MAP = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}


def count_slides(pptx_path: str) -> int:
    with zipfile.ZipFile(pptx_path, "r") as z:
        return sum(
            1 for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")
        )


def check_notes_empty(pptx_path: str) -> List[Tuple[str, str]]:
    non_empty = []
    with zipfile.ZipFile(pptx_path, "r") as z:
        for n in sorted(z.namelist()):
            if n.startswith("ppt/notesSlides/notesSlide") and n.endswith(".xml"):
                root = ET.fromstring(z.read(n))
                txts = [t.text.strip() for t in root.findall(".//a:t", A_NS_MAP) if t.text and t.text.strip()]
                if txts:
                    non_empty.append((n, " ".join(txts)))
    return non_empty


def check_font_sizes(
    pptx_path: str,
    min_global_pt: float = 14.0,
    min_body_pt: float = 16.0,
) -> Tuple[Optional[float], List[Tuple[int, float, str]], List[Tuple[int, float, str]]]:
    below_global = []
    below_body = []
    min_seen: Optional[float] = None
    with zipfile.ZipFile(pptx_path, "r") as z:
        slide_files = sorted(
            [n for n in z.namelist() if n.startswith("ppt/slides/slide") and n.endswith(".xml")],
            key=lambda s: int("".join(ch for ch in os.path.basename(s) if ch.isdigit()) or "0"),
        )
        for sf in slide_files:
            s_num = int("".join(ch for ch in os.path.basename(sf) if ch.isdigit()) or "0")
            root = ET.fromstring(z.read(sf))
            for r in root.findall(".//a:r", A_NS_MAP):
                t_el = r.find("a:t", A_NS_MAP)
                txt = (t_el.text or "").strip() if t_el is not None else ""
                if not txt:
                    continue
                rPr = r.find("a:rPr", A_NS_MAP)
                sz_attr = rPr.attrib.get("sz") if rPr is not None else None
                if sz_attr is None:
                    continue
                pt = int(sz_attr) / 100.0
                if min_seen is None or pt < min_seen:
                    min_seen = pt
                is_pagenum = txt.replace("-", "").strip().isdigit() and len(txt) <= 6
                if pt < min_global_pt:
                    below_global.append((s_num, pt, txt[:28]))
                elif pt < min_body_pt and not is_pagenum:
                    below_body.append((s_num, pt, txt[:28]))
    return min_seen, below_global, below_body


def check_image_scales(pptx_path: str, warn_scale: float = 0.88) -> List[Tuple[int, float, float, float, float, float]]:
    shrunk = []
    prs = Presentation(pptx_path)
    for si, slide in enumerate(prs.slides, 1):
        for sh in slide.shapes:
            if sh.shape_type == 13:  # PICTURE
                rw_in = sh.width / 914400.0
                rh_in = sh.height / 914400.0
                im = Image.open(io.BytesIO(sh.image.blob))
                dpi = im.info.get("dpi", (300, 300))
                dx = float(dpi[0]) if dpi and dpi[0] and float(dpi[0]) >= 150 else 300.0
                nat_w = im.width / dx
                nat_h = im.height / dx
                scale = rw_in / max(nat_w, 1e-3)
                if scale < warn_scale:
                    shrunk.append((si, scale, rw_in, rh_in, nat_w, nat_h))
    return shrunk


def verify_deck(
    pptx_path: str,
    out_dir: Optional[str] = None,
    width: int = 1920,
    min_global_pt: float = 14.0,
    min_body_pt: float = 16.0,
    warn_scale: float = 0.88,
    render_pngs: bool = True,
) -> Dict[str, Any]:
    """Run full post-build audit and optional slide screenshot rendering via officecli."""
    errors: List[str] = []
    warnings: List[str] = []
    rendered_pngs: List[str] = []

    if not os.path.isfile(pptx_path):
        return {
            "ok": False,
            "errors": [f"PPTX file not found: {pptx_path}"],
            "warnings": [],
            "slide_count": 0,
            "min_font_pt": None,
            "rendered_pngs": [],
        }

    cli_env = {**os.environ, "OFFICECLI_NO_AUTO_RESIDENT": "1"}
    subprocess.run(["officecli", "close", pptx_path], capture_output=True, text=True)

    # 1. OOXML schema validation
    val_res = subprocess.run(["officecli", "validate", pptx_path], capture_output=True, text=True, env=cli_env)
    ooxml_out = (val_res.stdout or "").strip()
    if val_res.returncode != 0:
        err_msg = (val_res.stderr or ooxml_out or "officecli validate failed").strip()
        errors.append(f"OOXML validation failed: {err_msg}")

    # 2. Speaker notes check
    notes = check_notes_empty(pptx_path)
    if notes:
        warnings.append(f"发现非空演讲者备注: {notes}")

    # 3. Font-size readability audit
    min_seen, below_global, below_body = check_font_sizes(pptx_path, min_global_pt, min_body_pt)
    if below_global:
        for s_num, pt, txt in below_global[:15]:
            errors.append(f"Slide {s_num}: 文本字号 {pt:.1f}pt < 硬底线 {min_global_pt:g}pt -> '{txt}'")
    if below_body:
        for s_num, pt, txt in below_body[:15]:
            warnings.append(
                f"Slide {s_num}: 非页码文本 {pt:.1f}pt < 推荐正文底线 {min_body_pt:g}pt（若为次要图注/占位符可接受）-> '{txt}'"
            )

    # 4. Embedded figure scale-ratio audit
    shrunk_imgs = check_image_scales(pptx_path, warn_scale=warn_scale)
    for si, sc, rw, rh, nw, nh in shrunk_imgs:
        warnings.append(
            f"Slide {si}: 嵌图缩放比 {sc:.2f}x < {warn_scale:.2f}x（渲染 {rw:.2f}x{rh:.2f}in vs 原始 {nw:.2f}x{nh:.2f}in），可能偏小。"
        )

    # 5. Slide count & PNG screenshot rendering
    n_slides = count_slides(pptx_path)
    if render_pngs and out_dir:
        os.makedirs(out_dir, exist_ok=True)
        for i in range(1, n_slides + 1):
            out_png = os.path.join(out_dir, f"slide_{i}.png")
            r = subprocess.run(
                [
                    "officecli",
                    "view",
                    pptx_path,
                    "screenshot",
                    "--start",
                    str(i),
                    "--end",
                    str(i),
                    "-o",
                    out_png,
                    "--screenshot-width",
                    str(width),
                ],
                capture_output=True,
                text=True,
                env=cli_env,
            )
            if r.returncode != 0:
                errors.append(f"Slide {i} PNG 渲染失败: {(r.stderr or r.stdout).strip()}")
            else:
                rendered_pngs.append(out_png)

    return {
        "ok": len(errors) == 0,
        "ooxml_output": ooxml_out,
        "slide_count": n_slides,
        "min_font_pt": min_seen,
        "errors": errors,
        "warnings": warnings,
        "rendered_pngs": rendered_pngs,
    }
