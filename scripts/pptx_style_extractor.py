#!/usr/bin/env python3
"""
PPTX Style Extractor — extracts visual design system from PowerPoint files.

Three-layer architecture:
  Layer 1: raw_style_profile.json  — structured data (program-consumable)
  Layer 2: style_brief.md          — LLM-readable analysis document
  Layer 3: generation_rules.yaml   — injectable into SVG generation prompts (LLM produces this)

Design goal: reverse-engineer a PPT's Design System by analyzing
  - Color roles via frequency + context association
  - Typography hierarchy via size/weight/position clustering
  - Text semantic roles via multi-dimensional feature crossing
  - Layout patterns via spatial distribution analysis
  - Logic relationships via explicit shapes + implicit encoding

Usage:
  python pptx_style_extractor.py presentation.pptx [--brief-only]

Dependencies: python-pptx, pyyaml
"""

import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path
from typing import Optional

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

# ─── Constants ───────────────────────────────────────────────────────────────

SLIDE_SIZES = {
    (12192000, 6858000): "16:9",
    (9144000, 6858000):  "4:3",
    (12192000, 7315200): "16:10",
}

ROUNDED_RECT_PRESETS = {"roundRect", "round2", "round1", "snipRoundRect"}
ARROW_PRESETS = {
    "rightArrow", "leftArrow", "downArrow", "upArrow",
    "leftRightArrow", "upDownArrow", "circularArrow",
    "notchedRightArrow", "chevron", "flowChartProcess",
    "flowChartAlternateProcess", "flowChartPredefinedProcess",
    "bentArrow", "stripedRightArrow",
}
CONNECTOR_PRESETS = {"straightConnector1", "bentConnector2", "bentConnector3", "curvedConnector2", "curvedConnector3"}

# XML namespaces
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


# ─── Helpers ─────────────────────────────────────────────────────────────────

def emu_to_pct(emu: int, total: int) -> float:
    """Convert EMU to percentage of total slide dimension."""
    if total <= 0:
        return 0.0
    return round(emu / total * 100, 2)


def emu_to_pt(emu: Optional[int]) -> Optional[float]:
    """Convert EMU font size to points (1pt = 12700 EMU)."""
    if emu is None:
        return None
    return round(emu / 12700, 1)


def safe_color(rgb_obj) -> Optional[str]:
    """Safely extract 6-char hex from python-pptx RGBColor, or None."""
    if rgb_obj is None:
        return None
    try:
        s = str(rgb_obj)
        if s and len(s) == 6 and re.match(r'^[0-9A-Fa-f]{6}$', s):
            return s.upper()
    except Exception:
        pass
    return None


def extract_xml_color(element, ns_base: str, theme_colors: Optional[dict] = None) -> Optional[str]:
    """
    Extract actual color hex from an OOXML element that may contain:
    - <a:srgbClr val="FF0000"/>  → direct color
    - <a:schemeClr val="accent1"/> → theme color (need theme)
    - <a:prstClr val="black"/>    → preset color name
    Theme colors are the most common. If theme_colors is not provided,
    only direct srgbClr values are returned.
    """
    if element is None:
        return None

    srgb = element.find(qn("a:srgbClr"))
    if srgb is not None:
        val = srgb.get("val")
        return val.upper() if val and len(val) == 6 else None

    scheme = element.find(qn("a:schemeClr"))
    if scheme is not None and theme_colors:
        scheme_val = scheme.get("val")
        return theme_colors.get(scheme_val)

    prst = element.find(qn("a:prstClr"))
    if prst is not None:
        preset = prst.get("val")
        # Common preset colors
        preset_map = {
            "black": "000000", "white": "FFFFFF", "red": "FF0000",
            "green": "008000", "blue": "0000FF", "yellow": "FFFF00",
            "orange": "FFA500", "purple": "800080",
            "darkBlue": "00008B", "lightBlue": "ADD8E6",
            "darkRed": "8B0000", "darkGreen": "006400", "darkGray": "A9A9A9",
            "gray": "808080", "lightGray": "D3D3D3",
        }
        return preset_map.get(preset)

    return None


def extract_theme_colors(pptx_path: str) -> dict:
    """
    Extract theme color scheme from PPTX theme files.
    Returns {scheme_name: hex_color} mapping.
    """
    import zipfile
    import defusedxml.minidom

    theme_colors = {}
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            theme_files = [n for n in zf.namelist() if "theme" in n.lower() and n.endswith(".xml")]
            for theme_path in theme_files[:1]:  # Usually 1-2 theme files
                content = zf.read(theme_path)
                dom = defusedxml.minidom.parseString(content)
                clr_schemes = dom.getElementsByTagName("a:clrScheme")
                for scheme in clr_schemes:
                    for child in scheme.childNodes:
                        if child.nodeType != child.ELEMENT_NODE:
                            continue
                        tag = child.tagName  # e.g., "a:dk1" or "{ns}dk1"
                        # Strip namespace prefix: "a:dk1" → "dk1", "{ns}dk1" → "dk1"
                        name = tag.split("}")[-1].split(":")[-1]
                        srgb = child.getElementsByTagName("a:srgbClr")
                        if srgb:
                            val = srgb[0].getAttribute("val")
                            if val:
                                theme_colors[name] = val.upper()
                        else:
                            sys_clr = child.getElementsByTagName("a:sysClr")
                            if sys_clr:
                                val = sys_clr[0].getAttribute("lastClr")
                                if val:
                                    theme_colors[name] = val.upper()
                # ── Fix 2: Add standard aliases (bg1=lt1, tx1=dk1, bg2=lt2, tx2=dk2) ──
                if "lt1" in theme_colors:
                    theme_colors["bg1"] = theme_colors["lt1"]
                if "dk1" in theme_colors:
                    theme_colors["tx1"] = theme_colors["dk1"]
                if "lt2" in theme_colors:
                    theme_colors["bg2"] = theme_colors["lt2"]
                if "dk2" in theme_colors:
                    theme_colors["tx2"] = theme_colors["dk2"]
    except Exception:
        pass  # Theme extraction is best-effort; fallback to direct colors only
    return theme_colors


def is_number_text(text: str) -> bool:
    """Check if text represents a numeric metric (pure number, percentage, currency)."""
    cleaned = text.strip().replace(",", "").replace(" ", "")
    # Direct numeric
    try:
        float(cleaned)
        return True
    except ValueError:
        pass
    # Suffix-stripped numeric: "32%", "$5B", "3.2x", "1.2万"
    cleaned2 = re.sub(r'[%$¥€£xX倍亿万兆kKmMbB]+$', '', cleaned)
    try:
        float(cleaned2)
        return True
    except ValueError:
        pass
    return False


def text_length_category(char_count: int) -> str:
    if char_count <= 5:
        return "very_short"
    if char_count <= 15:
        return "short"
    if char_count <= 60:
        return "medium"
    return "long"


def parse_xml_bool(val) -> Optional[bool]:
    """Parse OOXML boolean attribute (1/0/true/false)."""
    if val is None:
        return None
    return val in ("1", "true", "True")


# ─── Main Extractor ──────────────────────────────────────────────────────────

class PPTXStyleExtractor:
    """Extract visual style profile from a PowerPoint file."""

    def __init__(self, pptx_path: str):
        self.pptx_path = Path(pptx_path)
        self.pres = Presentation(pptx_path)
        self.sw = self.pres.slide_width   # EMU
        self.sh = self.pres.slide_height  # EMU
        self.theme_colors = extract_theme_colors(str(pptx_path))

        ratio_key = (self.sw, self.sh)
        self.aspect_ratio = SLIDE_SIZES.get(ratio_key, f"{self.sw}x{self.sh}")

        # Preload layout placeholder defRPr for font size fallback
        self._layout_def_rpr = self._load_layout_def_rpr()

        # Accumulators for global analysis
        self.slides_data: list = []
        self._color_counter = Counter()          # (hex, context) → count
        self._font_counter = defaultdict(Counter)  # context → (name, size) → count
        self._all_texts: list = []               # all text elements for role classification
        self._all_shapes: list = []              # shape stats for layout analysis

    def _load_layout_def_rpr(self) -> dict:
        """Load layout-level defRPr font sizes for placeholder fallback.
        Returns {(layout_name, placeholder_idx): {"sz_pt": float, "b": bool}}
        """
        import zipfile
        import defusedxml.minidom

        layout_styles = {}
        try:
            with zipfile.ZipFile(str(self.pptx_path), "r") as zf:
                layout_files = [n for n in zf.namelist()
                               if "slideLayout" in n and n.endswith(".xml")]
                for lf in layout_files:
                    try:
                        layout_name = lf.split("/")[-1].replace(".xml", "")
                        xml = zf.read(lf)
                        dom = defusedxml.minidom.parseString(xml)
                        shapes = dom.getElementsByTagName("p:sp")
                        for shape in shapes:
                            # Find placeholder element
                            nvPr = shape.getElementsByTagName("p:nvPr")
                            if not nvPr:
                                continue
                            ph_list = nvPr[0].getElementsByTagName("p:ph")
                            if not ph_list:
                                continue
                            ph = ph_list[0]
                            idx = ph.getAttribute("idx")
                            if not idx:
                                continue
                            # Get defRPr from txBody
                            txBody = shape.getElementsByTagName("p:txBody")
                            if txBody:
                                lstStyle = txBody[0].getElementsByTagName("a:lstStyle")
                                if lstStyle:
                                    defRPr_list = lstStyle[0].getElementsByTagName("a:defRPr")
                                    if defRPr_list:
                                        defRPr = defRPr_list[0]
                                        sz_emu = defRPr.getAttribute("sz")
                                        b_val = defRPr.getAttribute("b")
                                        if sz_emu:
                                            layout_styles[(layout_name, idx)] = {
                                                "sz_pt": int(sz_emu) / 100,
                                                "b": b_val == "1",
                                            }
                    except Exception:
                        continue
        except Exception:
            pass
        return layout_styles

    # ── Public API ───────────────────────────────────────────────────────────

    def extract(self) -> dict:
        """Full extraction pipeline. Returns complete style_profile dict."""
        for slide_idx, slide in enumerate(self.pres.slides):
            self.slides_data.append(self._extract_slide(slide_idx, slide))

        color_system    = self._analyze_color_system()
        typography      = self._analyze_typography()
        text_roles      = self._classify_text_roles()
        layout_patterns = self._analyze_layout_patterns()
        logic           = self._detect_logic_relationships()
        motifs          = self._detect_motifs()
        samples         = self._select_samples()

        return {
            "meta": {
                "source_file":    self.pptx_path.name,
                "slide_count":    len(self.slides_data),
                "slide_dim_emu":  [self.sw, self.sh],
                "aspect_ratio":   self.aspect_ratio,
            },
            "color_system":       color_system,
            "typography_system":  typography,
            "text_role_system":   text_roles,
            "layout_patterns":    layout_patterns,
            "logic_relationships": logic,
            "motifs":             motifs,
            "slides":             self.slides_data,
            "samples":            samples,
        }

    # ── Per-Slide Extraction ─────────────────────────────────────────────────

    def _extract_slide(self, idx: int, slide) -> dict:
        bg_color = None
        try:
            bg = slide.background
            if bg is not None:
                bg_fill = bg.fill
                if bg_fill is not None:
                    bg_color = safe_color(bg_fill.fore_color.rgb)
        except Exception:
            pass

        elements = []
        current_layout_name = slide.slide_layout.name if slide.slide_layout else "unknown"
        for shape in slide.shapes:
            el = self._extract_shape(shape, idx, current_layout_name)
            if el:
                elements.append(el)

        groups = self._spatial_group(elements)
        pattern_info = self._classify_slide_layout(elements, groups, idx)

        return {
            "index":          idx + 1,
            "layout_name":    slide.slide_layout.name if slide.slide_layout else "unknown",
            "background":     bg_color,
            "element_count":  len(elements),
            "elements":       elements,
            "groups":         groups,
            "layout_pattern": pattern_info,
        }

    def _extract_shape(self, shape, slide_idx: int, layout_name: str = "") -> Optional[dict]:
        """Extract all relevant visual & textual data from a single shape."""
        sh_type = shape.shape_type

        # Skip pure groups (children handled individually by python-pptx)
        if sh_type == MSO_SHAPE_TYPE.GROUP:
            return None

        bbox = {
            "x_emu":  shape.left,
            "y_emu":  shape.top,
            "w_emu":  shape.width,
            "h_emu":  shape.height,
            "x_pct":  emu_to_pct(shape.left, self.sw),
            "y_pct":  emu_to_pct(shape.top, self.sh),
            "w_pct":  emu_to_pct(shape.width, self.sw),
            "h_pct":  emu_to_pct(shape.height, self.sh),
        }

        # --- Get shape type name ---
        try:
            type_name = sh_type.name
        except Exception:
            type_name = "UNKNOWN"

        # --- Fill color --- try python-pptx first, then XML fallback for scheme colors
        fill_color = None
        sp_pr = shape._element.find(qn("p:spPr"))
        try:
            f = shape.fill
            if f is not None and f.type is not None:
                fill_color = safe_color(f.fore_color.rgb)
        except Exception:
            pass
        if fill_color is None and sp_pr is not None:
            sf = sp_pr.find(qn("a:solidFill"))
            if sf is not None:
                fill_color = extract_xml_color(sf, qn("a:solidFill"), self.theme_colors)

        # --- Border --- try python-pptx first, then XML fallback
        border_color = None
        border_width = None
        border_style = None
        try:
            line = shape.line
            if line is not None and line.fill is not None and line.fill.type is not None:
                border_color = safe_color(line.fill.fore_color.rgb)
        except Exception:
            pass

        # Deeper border/fill analysis via XML (catches theme/scheme colors python-pptx misses)
        sp_pr = shape._element.find(qn("p:spPr"))
        if sp_pr is not None:
            # Try XML fill if python-pptx didn't get a color
            if fill_color is None:
                sf = sp_pr.find(qn("a:solidFill"))
                if sf is not None:
                    fill_color = extract_xml_color(sf, qn("a:solidFill"), self.theme_colors)
            # Try XML border also for scheme colors
            ln = sp_pr.find(qn("a:ln"))
            if ln is not None:
                w_val = ln.get("w")
                if w_val:
                    border_width = int(w_val)
                prst_dash = ln.find(qn("a:prstDash"))
                if prst_dash is not None:
                    border_style = prst_dash.get("val", "solid")
                elif border_color:
                    border_style = "solid"
            elif border_color:
                border_style = "solid"

        # --- Shape subtype (preset geometry) ---
        shape_subtype = None
        if sp_pr is not None:
            prst_geom = sp_pr.find(qn("a:prstGeom"))
            if prst_geom is not None:
                shape_subtype = prst_geom.get("prst")

        # --- Placeholder type ---
        placeholder_type = None
        placeholder_idx = None
        try:
            nv_pr = shape._element.find(qn("p:nvSpPr"))
            if nv_pr is not None:
                nvPr = nv_pr.find(qn("p:nvPr"))
                if nvPr is not None:
                    ph = nvPr.find(qn("p:ph"))
                    if ph is not None:
                        placeholder_type = ph.get("type")
                        placeholder_idx = ph.get("idx")
        except Exception:
            pass

        # --- Text extraction ---
        texts = []
        if shape.has_text_frame:
            tf = shape.text_frame
            for para in tf.paragraphs:
                # Paragraph-level alignment
                para_align = None
                try:
                    if para.alignment is not None:
                        para_align = para.alignment.name
                except Exception:
                    pass

                for run in para.runs:
                    text = run.text
                    if not text or not text.strip():
                        continue
                    content = text.strip()
                    char_count = len(content)

                    # Font properties — try run-level first, fall back to paragraph-level,
                    # then placeholder-level (defRPr in layout), then shape-level XML
                    font_name = run.font.name
                    font_size_pt = emu_to_pt(run.font.size) if run.font.size else None
                    font_bold = run.font.bold   # True / False / None
                    font_italic = run.font.italic

                    # ── Fix 1: Fallback font size from paragraph defRPr ──
                    if font_size_pt is None:
                        try:
                            pPr = para._p.find(qn("a:pPr"))
                            if pPr is not None:
                                defRPr = pPr.find(qn("a:defRPr"))
                                if defRPr is not None:
                                    sz_attr = defRPr.get("sz")
                                    if sz_attr:
                                        font_size_pt = emu_to_pt(int(sz_attr))
                                    if font_bold is None:
                                        b_attr = defRPr.get("b")
                                        if b_attr is not None:
                                            font_bold = b_attr == "1"
                        except Exception:
                            pass

                    # ── Fix 1 continued: Fallback from layout defRPr for this placeholder ──
                    if font_size_pt is None and placeholder_idx:
                        for key, style in self._layout_def_rpr.items():
                            if key[1] == placeholder_idx:
                                font_size_pt = style["sz_pt"]
                                if font_bold is None and style.get("b"):
                                    font_bold = True
                                break

                    # ── Fix 1 continued: Fallback from run rPr XML for scheme/sysClr sizes ──
                    if font_size_pt is None:
                        try:
                            rPr = run._r.find(qn("a:rPr"))
                            if rPr is not None:
                                sz_attr = rPr.get("sz")
                                if sz_attr:
                                    font_size_pt = emu_to_pt(int(sz_attr))
                        except Exception:
                            pass

                    # ── Fix 2: Font color — also check schemeClr in rPr directly (not just solidFill) ──
                    font_color = None
                    try:
                        if run.font.color and run.font.color.rgb:
                            font_color = safe_color(run.font.color.rgb)
                    except Exception:
                        pass

                    if font_color is None:
                        # Try rPr → solidFill → srgbClr / schemeClr
                        try:
                            rPr = run._r.find(qn("a:rPr"))
                            if rPr is not None:
                                sf = rPr.find(qn("a:solidFill"))
                                if sf is not None:
                                    font_color = extract_xml_color(sf, qn("a:solidFill"), self.theme_colors)
                        except Exception:
                            pass

                    if font_color is None:
                        # Try rPr → schemeClr directly (some PPTX have <a:schemeClr> as direct child of rPr)
                        try:
                            rPr = run._r.find(qn("a:rPr"))
                            if rPr is not None:
                                scheme_clr = rPr.find(qn("a:schemeClr"))
                                if scheme_clr is not None and self.theme_colors:
                                    sc_val = scheme_clr.get("val")
                                    font_color = self.theme_colors.get(sc_val)
                        except Exception:
                            pass

                    text_el = {
                        "content":       content,
                        "length":        char_count,
                        "length_cat":    text_length_category(char_count),
                        "is_numeric":    is_number_text(content),
                        "font_name":     font_name,
                        "font_size_pt":  font_size_pt,
                        "font_bold":     font_bold,
                        "font_italic":   font_italic,
                        "font_color":    font_color,
                        "alignment":     para_align,
                        "is_first":      len(texts) == 0,
                    }

                    texts.append(text_el)

                    # Track globally
                    self._track_color(font_color, "text")
                    if font_name:
                        self._font_counter["text"][(font_name, font_size_pt)] += 1

                    # Store for role classification
                    self._all_texts.append({
                        **text_el,
                        "slide_idx":         slide_idx,
                        "shape_name":        shape.name,
                        "shape_type":        type_name,
                        "shape_subtype":     shape_subtype,
                        "placeholder_type":  placeholder_type,
                        "placeholder_idx":   placeholder_idx,
                        "fill_color":        fill_color,
                        "border_color":      border_color,
                        "border_style":      border_style,
                        "bbox":              bbox,
                    })

        # --- Track colors globally ---
        if fill_color:
            self._track_color(fill_color, "shape_fill")
        if border_color:
            self._track_color(border_color, "shape_border")

        # --- Track shape stats for layout analysis ---
        if bbox["w_pct"] > 0 and bbox["h_pct"] > 0:
            self._all_shapes.append({
                "slide_idx":     slide_idx,
                "bbox":          bbox,
                "type_name":     type_name,
                "shape_subtype": shape_subtype,
                "fill_color":    fill_color,
                "border_color":  border_color,
                "border_style":  border_style,
            })

        el = {
            "name":             shape.name,
            "shape_id":         shape.shape_id,
            "type":             type_name,
            "shape_subtype":    shape_subtype,
            "placeholder":      placeholder_type,
            "placeholder_idx":  placeholder_idx,
            "bbox":             bbox,
            "fill_color":       fill_color,
            "border_color":     border_color,
            "border_width_emu": border_width,
            "border_style":     border_style,
            "text_count":       len(texts),
            "texts":            texts,
        }

        # --- Rotation ---
        try:
            rot = shape.rotation
            if rot and rot != 0.0:
                el["rotation"] = round(rot, 1)
        except Exception:
            pass

        return el

    def _track_color(self, hex_val: Optional[str], context: str):
        if hex_val:
            self._color_counter[(hex_val, context)] += 1

    # ── Spatial Grouping ─────────────────────────────────────────────────────

    def _spatial_group(self, elements: list) -> list:
        """
        Group elements by spatial containment (shape-box contains text-box).
        Returns list of group dicts: {container, children[], group_bbox}.
        """
        if not elements:
            return []

        containers = []
        orphans = []

        for el in elements:
            has_visual = (
                el.get("fill_color") is not None
                or el.get("border_color") is not None
                or el.get("shape_subtype") is not None
            )
            has_text = len(el.get("texts", [])) > 0

            if has_visual:
                containers.append(el)
            elif has_text:
                orphans.append(el)
            # Elements with neither visual nor text are invisible → skip

        grouped = set()
        groups = []

        # Assign children to containers
        for container in containers:
            cb = container["bbox"]
            group_children = []
            for orphan in orphans:
                if id(orphan) in grouped:
                    continue
                if self._bbox_contains(cb, orphan["bbox"]):
                    group_children.append(orphan)
                    grouped.add(id(orphan))

            groups.append({
                "container":  container,
                "children":   group_children,
                "group_bbox": cb,
                "role_hint":  self._infer_group_role(container, group_children),
            })

        # Standalone text elements (no container)
        for orphan in orphans:
            if id(orphan) not in grouped:
                groups.append({
                    "container":  None,
                    "children":   [orphan],
                    "group_bbox": orphan["bbox"],
                    "role_hint":  "standalone_text",
                })

        return groups

    @staticmethod
    def _bbox_contains(outer: dict, inner: dict) -> bool:
        """Check if outer bounding box fully contains inner box (5% tolerance)."""
        ox, oy, ow, oh = outer["x_emu"], outer["y_emu"], outer["w_emu"], outer["h_emu"]
        ix, iy, iw, ih = inner["x_emu"], inner["y_emu"], inner["w_emu"], inner["h_emu"]
        tol = 0.05
        return (
            ox - tol * ow <= ix
            and oy - tol * oh <= iy
            and ox + ow + tol * ow >= ix + iw
            and oy + oh + tol * oh >= iy + ih
        )

    @staticmethod
    def _infer_group_role(container: dict, children: list) -> str:
        """Infer the semantic role of a spatial group."""
        sub = container.get("shape_subtype", "")
        placeholder = container.get("placeholder", "")
        texts = container.get("texts", []) + [t for c in children for t in c.get("texts", [])]

        if sub in ARROW_PRESETS:
            return "flow_connector"
        if sub in CONNECTOR_PRESETS:
            return "connector"
        if placeholder == "title" or placeholder == "ctrTitle":
            return "title_placeholder"
        if placeholder == "body":
            return "body_placeholder"

        has_numeric = any(t.get("is_numeric") for t in texts)
        large_text = any((t.get("font_size_pt") or 0) >= 36 for t in texts)

        if has_numeric and large_text:
            return "data_callout"
        if len(texts) >= 2 and any(t.get("font_bold") for t in texts):
            return "content_card"
        if texts:
            return "text_block"

        return "visual_element"

    # ── Color System Analysis ────────────────────────────────────────────────

    def _analyze_color_system(self) -> dict:
        if not self._color_counter:
            return {"total_unique": 0, "design_colors": [], "palette": {}, "noise_colors": [], "semantic_encoding": []}

        # Aggregate by hex (merge across contexts)
        hex_total = Counter()
        hex_ctx = defaultdict(set)
        for (hex_v, ctx), count in self._color_counter.items():
            hex_total[hex_v] += count
            hex_ctx[hex_v].add(ctx)

        total_occ = sum(hex_total.values()) or 1

        colors = []
        for hex_v, count in hex_total.most_common(40):
            pct = round(count / total_occ * 100, 1)
            colors.append({
                "hex":            hex_v,
                "occurrences":    count,
                "frequency_pct":  pct,
                "contexts":       sorted(hex_ctx[hex_v]),
                "is_design":      pct > 0.5,  # > 0.5% → likely intentional
            })

        palette = self._infer_color_roles(colors)

        # Identify semantic color pairs (e.g., gray→blue→white progress encoding)
        semantic_colors = self._detect_semantic_colors()

        return {
            "total_unique":      len(hex_total),
            "design_colors":     [c for c in colors if c["is_design"]],
            "noise_colors":      [c for c in colors if not c["is_design"]],
            "palette":           palette,
            "semantic_encoding": semantic_colors,
        }

    def _infer_color_roles(self, colors: list) -> dict:
        """Infer semantic color roles from usage patterns."""
        palette = {
            "primary":        None,  # most frequent overall
            "background":     None,  # very high frequency shape_fill
            "card_fill":      None,  # shape_fill only, moderate frequency
            "accent":         None,  # appears in BOTH text + shape_fill, low freq
            "text_primary":   None,  # most common text color
            "text_secondary": None,  # second text color
            "text_muted":     None,  # third text color (often lightest)
            "border":         None,  # most common border color
            "emphasis":       None,  # bold text color that stands out
        }

        design = [c for c in colors if c["is_design"]]
        fill_colors  = [c for c in design if "shape_fill" in c["contexts"]]
        text_colors  = [c for c in design if "text" in c["contexts"]]
        border_colors = [c for c in design if "shape_border" in c["contexts"]]

        # Primary: highest frequency overall
        if design:
            palette["primary"] = design[0]["hex"]

        # Text hierarchy: most frequent → primary, second → secondary, etc.
        if text_colors:
            palette["text_primary"] = text_colors[0]["hex"]
        if len(text_colors) >= 2:
            palette["text_secondary"] = text_colors[1]["hex"]
        if len(text_colors) >= 3:
            palette["text_muted"] = text_colors[2]["hex"]

        # Accent: in BOTH text and shape_fill, but relatively low frequency
        for c in design:
            ctx = c["contexts"]
            if "text" in ctx and "shape_fill" in ctx:
                if 2 < c["frequency_pct"] < 20:
                    palette["accent"] = c["hex"]
                    break

        # Background: very high frequency shape_fill
        for c in fill_colors:
            if c["frequency_pct"] > 20:
                palette["background"] = c["hex"]
                break

        # Card fill: shape_fill only (not used as text color), moderate frequency
        for c in fill_colors:
            if "text" not in c["contexts"]:
                if 3 < c["frequency_pct"] < 25:
                    palette["card_fill"] = c["hex"]
                    break

        # Border
        if border_colors:
            palette["border"] = border_colors[0]["hex"]

        # Emphasis: different from text_primary, used for bold/key text
        for c in design:
            ctx = c["contexts"]
            if "text" in ctx:
                if palette["text_primary"] and c["hex"] != palette["text_primary"]:
                    if c["frequency_pct"] > 2:
                        palette["emphasis"] = c["hex"]
                        break

        return palette

    def _detect_semantic_colors(self) -> list:
        """
        Detect color-meaning associations.
        e.g., gray fill = completed, blue fill = active, white+dashed = planned.
        """
        semantic = []
        # Look at slides with multiple rounded rects of different fills
        for sd in self.slides_data:
            elements = sd.get("elements", [])
            rects = [
                e for e in elements
                if (e.get("shape_subtype") or "").startswith("round")
                and e.get("fill_color")
            ]
            if len(rects) >= 2:
                fills = [r["fill_color"] for r in sorted(rects, key=lambda r: r["bbox"]["x_pct"])]
                unique = list(dict.fromkeys(fills))  # preserve order, deduplicate
                if len(unique) >= 2:
                    semantic.append({
                        "slide": sd["index"],
                        "type":  "color_progression",
                        "fills": unique,
                        "style_variations": [
                            {"fill": r["fill_color"], "border_style": r.get("border_style")}
                            for r in sorted(rects, key=lambda r: r["bbox"]["x_pct"])
                        ],
                    })
                    break  # one example is enough for the brief
        return semantic

    # ── Typography Analysis ──────────────────────────────────────────────────

    def _analyze_typography(self) -> dict:
        """Analyze global font usage to identify type hierarchy."""
        all_fonts = Counter()
        for ctx_counter in self._font_counter.values():
            all_fonts.update(ctx_counter)

        # Group by size
        size_groups = defaultdict(list)
        for (name, size_pt), count in all_fonts.items():
            if size_pt is not None:
                size_groups[size_pt].append({"name": name, "count": count})

        # Categorize
        title_candidates   = [(sz, entries) for sz, entries in size_groups.items() if sz >= 22]
        body_candidates    = [(sz, entries) for sz, entries in size_groups.items() if 12 <= sz < 22]
        caption_candidates = [(sz, entries) for sz, entries in size_groups.items() if sz < 12]

        def best(candidates: list) -> Optional[dict]:
            if not candidates:
                return None
            candidates.sort(key=lambda x: -sum(e["count"] for e in x[1]))
            best_sz, best_entries = candidates[0]
            best_entry = max(best_entries, key=lambda e: e["count"])
            return {"name": best_entry["name"], "size": best_sz}

        title  = best(title_candidates)
        body   = best(body_candidates)
        caption = best(caption_candidates)

        # Dominant font family
        name_counter = Counter()
        for (name, _), count in all_fonts.items():
            if name:
                name_counter[name] += count

        return {
            "title_font":   title,
            "body_font":    body,
            "caption_font": caption,
            "all_sizes":    sorted(size_groups.keys(), reverse=True),
            "dominant_family": name_counter.most_common(1)[0][0] if name_counter else None,
            "all_fonts_in_use": sorted(name_counter.keys()),
        }

    # ── Text Role Classification ─────────────────────────────────────────────

    def _classify_text_roles(self) -> dict:
        """Classify every text element into a semantic role using multi-dimensional features."""
        roles = defaultdict(list)

        for te in self._all_texts:
            role, confidence = self._classify_single_text(te)
            roles[role].append({
                "content":     te["content"][:80],
                "confidence":  confidence,
                "slide":       te["slide_idx"] + 1,
                "font_name":   te["font_name"],
                "font_size_pt": te["font_size_pt"],
                "font_bold":   te["font_bold"],
                "font_color":  te["font_color"],
                "fill_color":  te["fill_color"],
                "placeholder": te["placeholder_type"],
                "shape_subtype": te["shape_subtype"],
                "bbox":        te["bbox"],
            })

        # Aggregate per role
        role_defs = {}
        for role_name, entries in roles.items():
            if not entries:
                continue
            sizes = [e["font_size_pt"] for e in entries if e["font_size_pt"]]
            colors = [e["font_color"] for e in entries if e["font_color"]]
            bolds = [e["font_bold"] for e in entries if e["font_bold"] is not None]
            fills = [e["fill_color"] for e in entries if e["fill_color"]]
            placements = [e["placeholder"] for e in entries if e["placeholder"]]

            role_defs[role_name] = {
                "count":            len(entries),
                "avg_size":         round(sum(sizes) / len(sizes), 1) if sizes else None,
                "size_range":       [min(sizes), max(sizes)] if sizes else None,
                "dominant_color":   Counter(colors).most_common(1)[0][0] if colors else None,
                "bold_ratio":       round(sum(1 for b in bolds if b) / len(bolds), 2) if bolds else None,
                "container_fills":  Counter(fills).most_common(3),
                "placeholder_types": Counter(placements).most_common(3),
            }

        return {
            "roles":             dict(roles),
            "role_definitions":  role_defs,
            "emphasis_hierarchy": self._emphasis_rank(roles),
        }

    def _classify_single_text(self, te: dict) -> tuple:
        """Classify one text element. Returns (role_str, confidence_float)."""
        y        = te["bbox"]["y_pct"]
        x        = te["bbox"]["x_pct"]
        w        = te["bbox"]["w_pct"]
        size     = te["font_size_pt"] or 14
        bold     = te["font_bold"]
        color    = te["font_color"]
        content  = te["content"]
        length   = te["length"]
        fill     = te["fill_color"]
        sub      = te["shape_subtype"]
        ph       = te["placeholder_type"]
        ph_idx   = te.get("placeholder_idx")
        is_first = te["is_first"]

        # ── Very high confidence rules ──

        # Source note: bottom of slide, small
        if y > 84 and size <= 12:
            return ("source_note", 0.95)

        # Page title: top-of-slide body placeholder with idx=11 is title in this PPT style
        if ph in ("title", "ctrTitle"):
            return ("page_title", 0.97)
        # ── Fix 3: body placeholder idx=11 is used as page title in many PPT templates ──
        if ph == "body" and ph_idx == "11" and y < 15:
            return ("page_title", 0.93)
        if y < 12 and size >= 24 and bold:
            return ("page_title", 0.95)
        # ── Fix 3 continued: top-of-slide body placeholder even with unknown size ──
        if y < 12 and ph == "body":
            return ("page_title", 0.88)
        if y < 14 and size >= 22:
            return ("page_title", 0.85)

        # Key metric: very large number in a card
        if size >= 36 and te["is_numeric"]:
            if fill or sub:
                return ("key_metric", 0.93)
        if size >= 28 and te["is_numeric"] and bold:
            return ("key_metric", 0.85)

        # Section divider: huge centered text
        if size >= 30 and 25 < y < 70 and bold:
            return ("section_title", 0.90)

        # Subtitle / deck: under title, medium-large
        if 22 <= size <= 28 and 10 < y < 30 and not bold:
            return ("subtitle", 0.80)
        if 22 <= size <= 28 and bold:
            return ("subtitle", 0.75)

        # ── Medium confidence rules ──

        # Card title: inside a visual shape, bold, first text in shape
        if is_first and bold and size >= 15 and (fill or sub):
            return ("card_title", 0.85)
        if bold and size >= 16 and length <= 20 and fill:
            return ("card_title", 0.78)

        # Key insight: larger than body, bold, typically in hero card
        if 20 <= size <= 26 and bold and length < 50:
            if fill or sub:
                return ("key_insight", 0.78)

        # Bullet item: starts with number or bullet character
        if re.match(r'^[\d一二三四五六七八九十]+[\.、\)）\s]', content):
            return ("bullet_item", 0.80)
        if content.startswith("•") or content.startswith("- "):
            return ("bullet_item", 0.80)

        # Caption: small text
        if size <= 12:
            return ("caption", 0.75)

        # Label/tag: very short, bold, in a small shape
        if length <= 5 and bold and size <= 16 and fill:
            return ("label_tag", 0.70)

        # ── Default ──
        if 12 <= size <= 18:
            return ("body_text", 0.65)
        return ("body_text", 0.50)

    @staticmethod
    def _emphasis_rank(roles: dict) -> list:
        """Rank roles by visual emphasis (size × bold boost)."""
        def score(name, entries):
            if not entries:
                return 0
            sizes = [e["font_size_pt"] or 14 for e in entries]
            bolds = [e["font_bold"] or False for e in entries]
            avg_sz = sum(sizes) / len(sizes)
            bold_r = sum(1 for b in bolds if b) / len(bolds)
            return avg_sz * (1 + bold_r * 0.5)

        ranked = [(name, score(name, ents)) for name, ents in roles.items()]
        ranked.sort(key=lambda r: -r[1])
        return [{"role": name, "emphasis": round(s, 1)} for name, s in ranked]

    # ── Layout Pattern Analysis ──────────────────────────────────────────────

    def _classify_slide_layout(self, elements: list, groups: list, slide_idx: int) -> dict:
        """Classify a single slide's layout pattern."""
        # Detect explicit features
        has_arrow = any(
            e.get("shape_subtype") in ARROW_PRESETS
            for e in elements
        )
        has_connector = any(
            e.get("shape_subtype") in CONNECTOR_PRESETS
            for e in elements
        )
        has_diagram = any(
            e.get("type") == "DIAGRAM" or e.get("type") == "SMART_ART"
            for e in elements
        )

        # Content groups (non-empty containers)
        content_groups = [
            g for g in groups
            if g["container"] is not None or len(g.get("children", [])) > 0
        ]
        bboxes = [g["group_bbox"] for g in content_groups]
        n = len(bboxes)

        # ── Explicit signals first ──

        if has_arrow:
            return {"pattern": "horizontal_flow", "confidence": 0.92, "signal": "explicit_arrows"}

        if has_connector and n >= 3:
            return {"pattern": "connected_flow", "confidence": 0.88, "signal": "explicit_connectors"}

        if has_diagram:
            return {"pattern": "diagram", "confidence": 0.90}

        # ── Spatial analysis ──

        # Cover/section: few groups, some large text
        large_texts = [
            t for e in elements for t in e.get("texts", [])
            if (t.get("font_size_pt") or 0) >= 28
        ]
        if n <= 3 and large_texts:
            return {"pattern": "cover_or_section", "confidence": 0.82, "signal": "sparse_large_text"}

        # Hero + Grid: one large bbox on top + 2-4 smaller below
        if n >= 3:
            sorted_by_y = sorted(bboxes, key=lambda b: b["y_pct"])
            top = sorted_by_y[0]
            rest = sorted_by_y[1:]
            if top["h_pct"] > 12 and all(r["h_pct"] < 35 for r in rest) and len(rest) >= 2:
                return {"pattern": "hero_plus_grid", "confidence": 0.72, "signal": "large_top_card"}

        # Column detection: equal-sized bboxes in same row
        if n >= 2:
            cols = self._detect_column_layout(bboxes)
            if cols:
                return {"pattern": f"{cols}_column", "confidence": 0.78, "signal": "equal_spaced_columns"}

            # Two-column asymmetric
            if n == 2:
                w1, w2 = bboxes[0]["w_pct"], bboxes[1]["w_pct"]
                if abs(w1 - w2) < 8:
                    return {"pattern": "two_column_equal", "confidence": 0.72}
                else:
                    return {"pattern": "two_column_asymmetric", "confidence": 0.70}

        # List: multiple vertical text blocks
        if n >= 3 and all(b["w_pct"] > 40 for b in bboxes):
            y_positions = [b["y_pct"] for b in bboxes]
            if len(y_positions) == len(set(round(y, 0) for y in y_positions)):  # all distinct y
                return {"pattern": "vertical_list", "confidence": 0.68, "signal": "stacked_wide_blocks"}

        return {"pattern": "mixed", "confidence": 0.50}

    @staticmethod
    def _detect_column_layout(bboxes: list) -> Optional[int]:
        """Detect if bboxes form a uniform column layout in the same horizontal band."""
        if len(bboxes) < 2:
            return None

        # Group by y-center band
        y_groups = defaultdict(list)
        for b in bboxes:
            y_center = b["y_pct"] + b["h_pct"] / 2
            band = round(y_center / 15) * 15
            y_groups[band].append(b)

        for band, row_bboxes in y_groups.items():
            cnt = len(row_bboxes)
            if 2 <= cnt <= 6:
                xs = sorted(b["x_pct"] for b in row_bboxes)
                gaps = [xs[i+1] - (xs[i] + row_bboxes[i]["w_pct"]) for i in range(cnt - 1)]
                # Equal spacing: gap std dev < 5%
                if gaps and all(g > -5 for g in gaps):
                    avg_gap = sum(gaps) / len(gaps)
                    if avg_gap < 20:  # reasonable gap
                        return cnt

        return None

    def _analyze_layout_patterns(self) -> dict:
        """Global layout pattern distribution."""
        pattern_counts = Counter()
        for sd in self.slides_data:
            pat = sd.get("layout_pattern", {}).get("pattern", "unknown")
            pattern_counts[pat] += 1

        total = len(self.slides_data)
        return {
            "distribution": {
                pat: {"count": count, "pct": round(count / total * 100)}
                for pat, count in pattern_counts.most_common()
            },
            "dominant": pattern_counts.most_common(1)[0][0] if pattern_counts else "unknown",
            "available": sorted(pattern_counts.keys()),
        }

    # ── Logic Relationship Detection ─────────────────────────────────────────

    def _detect_logic_relationships(self) -> dict:
        """Detect explicit and implicit logical relationships across slides."""
        explicit = []
        implicit = []

        for sd in self.slides_data:
            sidx = sd["index"]
            elements = sd.get("elements", [])

            # Explicit: arrows
            arrows = [e for e in elements if e.get("shape_subtype") in ARROW_PRESETS]
            if arrows:
                explicit.append({
                    "slide": sidx,
                    "type": "arrow_flow",
                    "count": len(arrows),
                    "directions": [e["shape_subtype"] for e in arrows],
                })

            # Explicit: connectors/lines
            connectors = [e for e in elements if e.get("shape_subtype") in CONNECTOR_PRESETS]
            if connectors:
                explicit.append({
                    "slide": sidx,
                    "type": "connector_lines",
                    "count": len(connectors),
                })

            # Explicit: numbered/bullet sequences
            numbered = [
                t for e in elements for t in e.get("texts", [])
                if re.match(r'^(步骤|阶段|Step|Phase|第[一二三四五六七八九十\d]+[步阶段])\s*[：:]', t["content"])
                   or re.match(r'^[一二三四五六七八九十\d]+[\.、\)）\s]', t["content"])
            ]
            if len(numbered) >= 2:
                explicit.append({
                    "slide": sidx,
                    "type":  "numbered_sequence",
                    "sample": [t["content"][:50] for t in numbered[:5]],
                })

            # Explicit: timeline/diagram shapes
            diagram = [e for e in elements if e.get("type") in ("DIAGRAM", "SMART_ART")]
            if diagram:
                explicit.append({
                    "slide": sidx,
                    "type":  "smartart_or_diagram",
                    "items": [d["name"] for d in diagram],
                })

            # Implicit: color progression (different fills on similar shapes, left→right)
            similar_shapes = [
                e for e in elements
                if e.get("fill_color") and (e.get("shape_subtype") or "").startswith("round")
            ]
            if len(similar_shapes) >= 2:
                sorted_s = sorted(similar_shapes, key=lambda e: e["bbox"]["x_pct"])
                fills = [s["fill_color"] for s in sorted_s]
                borders = [s.get("border_style") for s in sorted_s]
                if len(set(fills)) == len(fills) and len(fills) >= 2:
                    implicit.append({
                        "slide": sidx,
                        "type":  "color_encoded_progression",
                        "fills_sequence": fills,
                        "border_styles": borders,
                        "likely_meaning": "progress/completion encoding (e.g., gray=done, color=active, white+dashed=planned)",
                    })

            # Implicit: spatial ordering → logical flow
            groups = sd.get("groups", [])
            containers = [g for g in groups if g["container"] is not None and g.get("role_hint") in ("content_card", "data_callout")]
            if len(containers) >= 3:
                sorted_c = sorted(containers, key=lambda g: g["group_bbox"]["x_pct"])
                widths = [c["group_bbox"]["w_pct"] for c in sorted_c]
                if len(set(round(w, 1) for w in widths)) == 1:
                    implicit.append({
                        "slide": sidx,
                        "type":  "equal_width_sequence",
                        "count": len(containers),
                        "suggests": "parallel_items_or_left_to_right_progression",
                    })

        return {
            "explicit":  explicit,
            "implicit":  implicit,
            "summary": {
                "has_arrow_flow":     any(e["type"] == "arrow_flow" for e in explicit),
                "has_numbered_steps": any(e["type"] == "numbered_sequence" for e in explicit),
                "has_color_encoding": any(e["type"] == "color_encoded_progression" for e in implicit),
                "has_spatial_flow":   any(e["type"] == "equal_width_sequence" for e in implicit),
            },
        }

    # ── Motif Detection ──────────────────────────────────────────────────────

    def _detect_motifs(self) -> dict:
        """Detect recurring visual motifs across all slides."""
        motifs = {
            "rounded_corners":    False,
            "dashed_borders":     False,
            "left_accent_bar":    False,
            "icon_circles":       False,
            "data_callout_cards": False,
            "full_bleed_images":  False,
            "dark_section_dividers": False,
            "thin_separator_lines":  False,
        }

        for sd in self.slides_data:
            for e in sd.get("elements", []):
                sub = e.get("shape_subtype") or ""
                bbox = e["bbox"]

                if sub in ROUNDED_RECT_PRESETS:
                    motifs["rounded_corners"] = True

                if e.get("border_style") == "dash":
                    motifs["dashed_borders"] = True

                # Data callout: large number in a card
                for t in e.get("texts", []):
                    if t.get("is_numeric") and (t.get("font_size_pt") or 0) >= 36:
                        if e.get("fill_color") or e.get("border_color"):
                            motifs["data_callout_cards"] = True

                # Full-bleed: shape covers > 45% of slide
                if bbox["w_pct"] > 45 and bbox["h_pct"] > 45:
                    if e.get("fill_color") or e.get("type") == "PICTURE":
                        motifs["full_bleed_images"] = True

                # Dark divider: full-width dark shape
                if bbox["w_pct"] > 90 and bbox["h_pct"] < 30:
                    fill = e.get("fill_color")
                    if fill:
                        # Heuristic: dark color (any of first 3 chars low)
                        try:
                            r = int(fill[0:2], 16)
                            g = int(fill[2:4], 16)
                            b = int(fill[4:6], 16)
                            if r < 50 and g < 50 and b < 50:
                                motifs["dark_section_dividers"] = True
                        except Exception:
                            pass

                # Thin line: very narrow rectangle
                if sub == "rect" and (bbox["w_pct"] < 5 and bbox["h_pct"] > 20 or bbox["h_pct"] < 3 and bbox["w_pct"] > 40):
                    if e.get("border_color") or e.get("fill_color"):
                        motifs["thin_separator_lines"] = True

            # Left accent bar detection: narrow filled rect adjacent to a text box
            groups = sd.get("groups", [])
            for i, g1 in enumerate(groups):
                if g1["container"] is None:
                    continue
                b1 = g1["group_bbox"]
                for g2 in groups[i+1:]:
                    if g2["container"] is None:
                        continue
                    b2 = g2["group_bbox"]
                    # Check if one is a narrow vertical bar (w < 8%, h > 20%) next to a wider card
                    if b1["w_pct"] < 8 and b1["h_pct"] > 20 and b2["w_pct"] > 15:
                        # Check adjacency
                        gap = b2["x_pct"] - (b1["x_pct"] + b1["w_pct"])
                        if 0 < gap < 5:
                            motifs["left_accent_bar"] = True
                            break

        return motifs

    # ── Sample Selection ─────────────────────────────────────────────────────

    def _select_samples(self) -> list:
        """Select representative slides for the style brief (cap at 8)."""
        selected = set()

        # Always first and last
        if self.slides_data:
            selected.add(0)
            if len(self.slides_data) > 1:
                selected.add(len(self.slides_data) - 1)

        # One per layout pattern (up to 8 total)
        seen_patterns = {}
        for i, sd in enumerate(self.slides_data):
            if len(selected) >= 8:
                break
            pat = sd.get("layout_pattern", {}).get("pattern", "unknown")
            if pat not in seen_patterns:
                seen_patterns[pat] = i
                selected.add(i)

        def reason(idx: int) -> str:
            if idx == 0:
                return "cover"
            if idx == len(self.slides_data) - 1:
                return "end"
            return "layout_representative"

        samples = []
        for idx in sorted(selected):
            sd = self.slides_data[idx]
            samples.append({
                "slide":    idx + 1,
                "reason":   reason(idx),
                "pattern":  sd.get("layout_pattern", {}).get("pattern", "unknown"),
                "layout":   sd["layout_name"],
            })

        return samples


# ─── Layer 2: Style Brief Generator ──────────────────────────────────────────

class StyleBriefGenerator:
    """Generate LLM-readable Markdown style brief from extracted profile."""

    def __init__(self, profile: dict):
        self.p = profile

    def generate(self) -> str:
        parts = [
            self._header(),
            self._overview(),
            self._color_palette(),
            self._typography(),
            self._text_roles(),
            self._layout_patterns(),
            self._logic_relationships(),
            self._motifs(),
            self._slide_samples(),
            self._generation_hints(),
        ]
        return "\n\n".join(parts)

    def _header(self) -> str:
        m = self.p["meta"]
        return f"""# PPT Style Brief: `{m['source_file']}`

> 📐 自动提取的设计系统分析 | {m['slide_count']} 页 | {m['aspect_ratio']} | {len(self.p['samples'])} 页采样"""

    def _overview(self) -> str:
        m = self.p["meta"]
        lp = self.p["layout_patterns"]
        samples = self.p["samples"]
        return f"""## 📋 Overview

| 属性 | 值 |
|------|-----|
| 文件 | `{m['source_file']}` |
| 页数 | {m['slide_count']} |
| 比例 | {m['aspect_ratio']} |
| 主导布局 | **{lp.get('dominant', 'unknown')}** |
| 可用布局 | {', '.join(lp.get('available', []))} |
| 采样页 | {', '.join(f"#{s['slide']}({s['reason']})" for s in samples)} |"""

    def _color_palette(self) -> str:
        cs = self.p["color_system"]
        palette = cs.get("palette", {})
        design = cs.get("design_colors", [])
        sem = cs.get("semantic_encoding", [])

        lines = ["## 🎨 Color Palette", ""]

        # Palette roles table
        role_emoji = {
            "primary":        "🔷",
            "background":     "⬜",
            "card_fill":      "📄",
            "accent":         "🔶",
            "emphasis":       "❗",
            "text_primary":   "✏️",
            "text_secondary": "📝",
            "text_muted":     "💬",
            "border":         "🔲",
        }

        lines.append("### 推断的角色分配")
        lines.append("")
        lines.append("| Role | Hex | Swatch |")
        lines.append("|------|-----|--------|")

        for role_name in ["primary", "background", "card_fill", "accent", "emphasis",
                           "text_primary", "text_secondary", "text_muted", "border"]:
            hex_v = palette.get(role_name)
            if hex_v:
                emoji = role_emoji.get(role_name, "▪️")
                swatch = f"![#{hex_v}](https://singlecolorimage.com/{hex_v}/32x16)"
                lines.append(f"| {emoji} {role_name} | `#{hex_v}` | {swatch} |")

        lines.append("")
        lines.append("### 设计色板 (按频率排序)")
        lines.append("")
        lines.append("| # | Hex | Freq % | Used In |")
        lines.append("|---|-----|--------|---------|")
        for i, c in enumerate(design[:12]):
            ctx = ", ".join(c["contexts"])
            lines.append(f"| {i+1} | `#{c['hex']}` | {c['frequency_pct']}% | {ctx} |")

        # Semantic encoding
        if sem:
            lines.append("")
            lines.append("### 颜色语义编码 (从形状样式推断)")
            for s in sem:
                lines.append(f"- Slide {s['slide']}: 序列 `{' → '.join(s['fills'])}` — {s['type']}")
                if "style_variations" in s:
                    lines.append(f"  - 样式变化: {s['style_variations']}")

        return "\n".join(lines)

    def _typography(self) -> str:
        ts = self.p["typography_system"]
        lines = ["## 🔤 Typography", ""]

        dom = ts.get("dominant_family")
        if dom:
            lines.append(f"**主导字体**: `{dom}`")
        lines.append("")

        lines.append("| 层级 | 字体 | 字号 |")
        lines.append("|------|------|------|")
        for key, label in [("title_font", "标题"), ("body_font", "正文"), ("caption_font", "注释")]:
            entry = ts.get(key)
            if entry:
                lines.append(f"| {label} | {entry['name']} | **{entry['size']}pt** |")

        all_sizes = ts.get("all_sizes", [])
        if all_sizes:
            lines.append(f"\n所有检测到的字号: {all_sizes}")

        all_fonts = ts.get("all_fonts_in_use", [])
        if all_fonts:
            lines.append(f"所有字体: {', '.join(f'`{f}`' for f in all_fonts)}")

        return "\n".join(lines)

    def _text_roles(self) -> str:
        tr = self.p["text_role_system"]
        defs = tr.get("role_definitions", {})
        hier = tr.get("emphasis_hierarchy", [])

        lines = ["## 📝 Text Style System", ""]
        lines.append("### 视觉层级 (从强到弱)")
        lines.append("")
        lines.append("| # | Role | Count | Avg Size | Dominant Color | Bold % |")
        lines.append("|---|------|-------|----------|----------------|--------|")
        for i, item in enumerate(hier):
            role = item["role"]
            rd = defs.get(role, {})
            size = rd.get("avg_size", "?")
            color = rd.get("dominant_color", "?")
            count = rd.get("count", 0)
            bold = rd.get("bold_ratio")
            bold_s = f"{bold:.0%}" if bold is not None else "?"
            lines.append(f"| {i+1} | **{role}** | {count} | {size}pt | `{color}` | {bold_s} |")

        lines.append("")
        lines.append("### 角色详细规格")
        lines.append("")

        for role_name, rd in defs.items():
            lines.append(f"#### `{role_name}`")
            lines.append(f"- 数量: {rd['count']} 处")
            lines.append(f"- 字号: {rd['avg_size']}pt (范围 {rd['size_range']})")
            lines.append(f"- 颜色: `{rd['dominant_color']}`")
            lines.append(f"- Bold 占比: {rd.get('bold_ratio')}")
            if rd.get("container_fills"):
                lines.append(f"- 所在容器背景: {rd['container_fills']}")
            if rd.get("placeholder_types"):
                lines.append(f"- 占位符类型: {rd['placeholder_types']}")
            lines.append("")

        return "\n".join(lines)

    def _layout_patterns(self) -> str:
        lp = self.p["layout_patterns"]
        dist = lp.get("distribution", {})
        lines = ["## 📐 Layout Patterns", ""]
        lines.append("| Pattern | Count | % |")
        lines.append("|---------|-------|---|")
        for pat, info in dist.items():
            lines.append(f"| {pat} | {info['count']} | {info['pct']}% |")
        lines.append(f"\n**主导**: {lp.get('dominant', 'unknown')}")
        return "\n".join(lines)

    def _logic_relationships(self) -> str:
        lr = self.p["logic_relationships"]
        exp = lr.get("explicit", [])
        imp = lr.get("implicit", [])
        summary = lr.get("summary", {})

        lines = ["## 🔗 Logic Relationships", ""]

        lines.append("### 检测摘要")
        for key, label in [
            ("has_arrow_flow", "箭头流程"),
            ("has_numbered_steps", "编号步骤"),
            ("has_color_encoding", "颜色编码"),
            ("has_spatial_flow", "空间排列流程"),
        ]:
            val = summary.get(key, False)
            icon = "✅" if val else "❌"
            lines.append(f"- {icon} {label}")

        lines.append("")

        if exp:
            lines.append("### 显式逻辑")
            for item in exp[:8]:
                detail = item.get("sample") or item.get("count") or item.get("directions") or ""
                lines.append(f"- **Slide {item['slide']}** — {item['type']}: {detail}")
        else:
            lines.append("### 显式逻辑: (无)")

        lines.append("")

        if imp:
            lines.append("### 隐式逻辑")
            for item in imp[:8]:
                lines.append(f"- **Slide {item['slide']}** — {item['type']}")
                if item.get("fills_sequence"):
                    lines.append(f"  - 颜色序列: `{' → '.join(item['fills_sequence'])}`")
                if item.get("likely_meaning"):
                    lines.append(f"  - 可能含义: {item['likely_meaning']}")
                if item.get("suggests"):
                    lines.append(f"  - 暗示: {item['suggests']}")
        else:
            lines.append("### 隐式逻辑: (无 — 需 LLM 从采样页进一步推理)")
            lines.append("")

        return "\n".join(lines)

    def _motifs(self) -> str:
        motifs = self.p["motifs"]
        lines = ["## 🖼️ Visual Motifs", ""]

        labels = {
            "rounded_corners":         "圆角卡片",
            "dashed_borders":          "虚线边框",
            "left_accent_bar":         "左侧彩色分类竖条",
            "icon_circles":            "图标圆形容器",
            "data_callout_cards":      "数据突出展示卡",
            "full_bleed_images":       "全幅出血图片",
            "dark_section_dividers":    "深色章节分隔页",
            "thin_separator_lines":     "细分隔线",
        }

        detected = []
        undetected = []
        for key, label in labels.items():
            (detected if motifs.get(key) else undetected).append(label)

        if detected:
            lines.append("**✅ 检测到:**")
            for m in detected:
                lines.append(f"- {m}")
            lines.append("")

        if undetected:
            lines.append("**⚠️ 未检测到** (可能需要 LLM 从采样页视觉分析):")
            for m in undetected:
                lines.append(f"- {m}")

        lines.append("")
        lines.append("*注: 部分母题（图标圆形背景、装饰性元素）需要配合缩略图视觉分析。*")

        return "\n".join(lines)

    def _slide_samples(self) -> str:
        lines = ["## 📑 Slide Samples (详细)", ""]

        for sample in self.p["samples"]:
            sn = sample["slide"]
            sd = self.p["slides"][sn - 1]
            lines.append(f"### Slide {sn} — {sample['reason']} ({sample['pattern']})")
            lines.append(f"- Layout: `{sd['layout_name']}`")
            lines.append(f"- Background: `{sd.get('background', 'inherit')}`")
            lines.append(f"- Elements: {sd['element_count']}, Groups: {len(sd['groups'])}")
            lines.append("")

            lines.append("| # | Shape | Type | Fill | Border | Subtype | Key Text |")
            lines.append("|---|-------|------|------|--------|---------|----------|")
            for i, el in enumerate(sd["elements"]):
                name = el["name"][:18]
                stype = el["type"][:12]
                fill = f"`{el.get('fill_color','-')}`" if el.get("fill_color") else "-"
                border = f"`{el.get('border_color','-')}`" if el.get("border_color") else "-"
                sub = el.get("shape_subtype", "-") or "-"

                # Summarize texts
                t_summaries = []
                for t in el.get("texts", []):
                    sz = t.get("font_size_pt") or "?"
                    content = t["content"][:25]
                    t_summaries.append(f"{sz}pt: {content}")
                text_str = "; ".join(t_summaries[:3])

                lines.append(f"| {i+1} | {name} | {stype} | {fill} | {border} | {sub} | {text_str[:70]} |")

            lines.append("")

        return "\n".join(lines)

    def _generation_hints(self) -> str:
        """Actionable constraints for SVG generation prompt."""
        cs = self.p["color_system"]
        ts = self.p["typography_system"]
        tr = self.p["text_role_system"]
        lp = self.p["layout_patterns"]
        lr = self.p["logic_relationships"]
        motifs = self.p["motifs"]
        palette = cs.get("palette", {})
        defs = tr.get("role_definitions", {})

        lines = [
            "## ⚡ Generation Rules",
            "",
            "> 以下规则可直接注入 SVG 生成 prompt，确保新生成的幻灯片风格一致。",
            "",
            "---",
            "",
            "### 🎨 颜色",
        ]

        rules = []
        if palette.get("primary"):
            rules.append(f"- 主色 `#{palette['primary']}` — 用于标题、深色背景")
        if palette.get("background"):
            rules.append(f"- 背景色 `#{palette['background']}` — 页面背景")
        if palette.get("card_fill"):
            rules.append(f"- 卡片背景 `#{palette['card_fill']}`")
        if palette.get("accent"):
            rules.append(f"- 强调色 `#{palette['accent']}` — 关键数据、重点标注 (≤10% 面积)")
        if palette.get("text_primary"):
            rules.append(f"- 正文色 `#{palette['text_primary']}`")
        if palette.get("text_secondary"):
            rules.append(f"- 辅助文字 `#{palette['text_secondary']}`")
        if palette.get("text_muted"):
            rules.append(f"- 弱化文字 `#{palette['text_muted']}`")
        lines.extend(rules)

        lines.append("")
        lines.append("### 🔤 字体")
        dom = ts.get("dominant_family")
        if dom:
            lines.append(f"- 统一字体: `{dom}`")
        for key, label in [("title_font", "页面标题"), ("body_font", "正文"), ("caption_font", "注释/来源")]:
            f = ts.get(key)
            if f:
                lines.append(f"- {label}: {f['name']} {f['size']}pt")

        lines.append("")
        lines.append("### 📝 文字层级")
        for role_name, rd in defs.items():
            lines.append(f"- **{role_name}**: {rd['avg_size']}pt, color=`{rd['dominant_color']}`, bold={'yes' if (rd.get('bold_ratio') or 0) > 0.5 else 'no'}")

        lines.append("")
        lines.append("### 📐 布局")
        lines.append(f"- 主导模式: **{lp.get('dominant', 'mixed')}**")
        lines.append(f"- 可用模式: {', '.join(lp.get('available', ['mixed']))}")

        lines.append("")
        lines.append("### 🖼️ 母题")
        for label, key in [
            ("圆角卡片", "rounded_corners"),
            ("虚线边框", "dashed_borders"),
            ("左侧分类色条", "left_accent_bar"),
            ("数据大数字展示", "data_callout_cards"),
        ]:
            if motifs.get(key):
                lines.append(f"- ✅ {label}")

        lines.append("")
        lines.append("### 🔗 逻辑表达")
        summary = lr.get("summary", {})
        if summary.get("has_arrow_flow"):
            lines.append("- 使用箭头形状表达流程/递进")
        if summary.get("has_numbered_steps"):
            lines.append("- 使用编号表达步骤序列")
        if summary.get("has_color_encoding"):
            lines.append("- 用不同颜色/边框样式编码状态 (已完成/进行中/未开始)")

        return "\n".join(lines)


# ─── CLI ─────────────────────────────────────────────────────────────────────

def main():
    if len(sys.argv) < 2:
        print(__doc__)
        print("Usage: python pptx_style_extractor.py <input.pptx> [--brief-only]")
        print("")
        print("Outputs:")
        print("  <input>_style_profile.json   Layer 1: full structured data")
        print("  <input>_style_brief.md       Layer 2: LLM-readable style brief")
        sys.exit(1)

    pptx_path = sys.argv[1]
    brief_only = "--brief-only" in sys.argv

    if not Path(pptx_path).exists():
        print(f"Error: '{pptx_path}' not found")
        sys.exit(1)

    print(f"🔍 Extracting style from: {pptx_path}")

    # Layer 1: Extract
    extractor = PPTXStyleExtractor(pptx_path)
    profile = extractor.extract()

    # Layer 1: JSON output
    if not brief_only:
        json_path = Path(pptx_path).stem + "_style_profile.json"
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(profile, f, ensure_ascii=False, indent=2, default=str)
        print(f"  ✅ {json_path}")
    else:
        json_path = None

    # Layer 2: Style Brief
    brief_path = Path(pptx_path).stem + "_style_brief.md"
    generator = StyleBriefGenerator(profile)
    brief = generator.generate()
    with open(brief_path, "w", encoding="utf-8") as f:
        f.write(brief)
    print(f"  ✅ {brief_path}")

    # Summary
    print(f"")

