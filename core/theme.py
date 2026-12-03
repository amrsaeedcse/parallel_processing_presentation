"""True-to-Template Design System for HLFET — Parallel List Scheduling (Group 6).

Faithfully reproduces `templates/master_template.pptx` (Minimal 3D Technology Consulting):
  - Canvas     : 20.00" x 11.25" (16:9 High-DPI), PURE #000000 BLACK dominant canvas.
  - Palette    : Pure Black (#000000), Pure White (#FFFFFF), Crisp Light Card (#F0F0F0),
                 Cyber Teal (#10B5BF), Electric Neon Cyan (#36F4FF), subtle Charcoal (#11161C),
                 and surgical Signal Coral (#ED7843 — warning / High-CCR highlight only).
  - Typography : Poppins (Light, Regular, Medium, SemiBold, Bold — bundled in `fonts/`)
                 + Consolas (Monospace for Pseudocode, b-level formulas & Big-O).
  - Motifs     : 11 clean abstract assets loaded directly IN MEMORY from `master_template.pptx`
                 (all gamepads, headphones, stock portraits, phone mockups & credits excluded).
"""

from __future__ import annotations

import io
import math
import zipfile
from functools import lru_cache
from pathlib import Path
from typing import Dict, Optional

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

REPO_ROOT = Path(__file__).resolve().parent.parent
MASTER_TEMPLATE_PATH = REPO_ROOT / "templates" / "master_template.pptx"

CANVAS_W = Inches(20.0)
CANVAS_H = Inches(11.25)
MARGIN_X = 1.10
MARGIN_Y = 0.72

# Exact fonts from master_template.pptx Slide 18 Resource Page (bundled in fonts/)
FONT_DISPLAY = "Poppins"
FONT_TITLE = "Poppins"
FONT_BODY = "Poppins Light"
FONT_BODY_REG = "Poppins"
FONT_CODE = "Consolas"

# Exact template palette — Pure Black + Pure White + Cyber Teal + Neon Cyan
COLORS: Dict[str, str] = {
    "OBSIDIAN": "000000",       # Pure black primary canvas (exact template background)
    "SURFACE_DARK": "0B0F14",   # Subtle obsidian surface (code / table alternate rows)
    "SURFACE_EDGE": "1F2A33",   # Subtle structural hairline on black
    "CYBER_TEAL": "10B5BF",     # Signature template teal (cards, hairlines, numbers, accents)
    "NEON_CYAN": "36F4FF",      # Electric cyan highlight (active nodes, critical path glow)
    "SIGNAL_CORAL": "ED7843",   # Surgical warning accent (High-CCR failure / bottleneck only)
    "LIGHT_CARD": "F0F0F0",     # Exact template crisp off-white card (Slides 6, 8, 11, 17)
    "WHITE": "FFFFFF",          # Primary titles & high-contrast body on black
    "TEXT_SOFT": "D2DCE2",      # Soft crisp body copy on black
    "MUTED_GRAY": "7A8A94",     # Subtle footers, gridlines, idle axis ticks
    "IDLE_DARK": "141A21",      # Subtle dark track for Gantt idle space
    "INK_DARK": "000000",       # Pure black ink on #F0F0F0 & #10B5BF cards (exact template!)
    "SUCCESS_MINT": "36F4FF",   # Kept on-palette (Electric Cyan)
    "DEEP_NAVY": "0F1A38",      # Template subtle midnight blue accent
}

# Clean abstract assets inside master_template.pptx (loaded in memory — zero gamepads/photos)
# Dotted waves & ribbons pair PNG fallback with their original 1–2.3 MB lossless VECTOR .svg!
MOTIFS: Dict[str, str] = {
    "wave_mesh": "ppt/media/image1.png",       # Slide 1 glowing cyan dotted wave mesh
    "black_fade": "ppt/media/image4.png",      # Slide 1/4 smooth black gradient fade mask
    "topo_ribbon": "ppt/media/image6.png",     # Slide 2 cyan wireframe wave ribbon
    "scan_overlay": "ppt/media/image11.png",   # Slide 3/7/13 subtle dark banner overlay
    "circuit_pcb": "ppt/media/image13.png",    # Slide 4 dark teal microchip circuit board
    "wave_vortex": "ppt/media/image18.png",    # Slide 6 sweeping 3D dotted cyan vortex
    "chrome_gear": "ppt/media/image21.png",    # Slide 8/14 3D holographic metallic gear
    "chrome_sphere": "ppt/media/image31.png",  # Slide 11 3D metallic wireframe orbital sphere
    "dot_cone": "ppt/media/image37.png",       # Slide 14 dotted perspective matrix cone
    "wave_ribbon": "ppt/media/image39.png",    # Slide 16 flowing cyan particle ribbon
    "chrome_bolt": "ppt/media/image42.png",    # Slide 18 3D metallic lightning bolt
}

# Paired lossless vector SVGs inside templates/master_template.pptx (infinite resolution!)
SVG_MOTIFS: Dict[str, str] = {
    "wave_mesh": "ppt/media/image2.svg",       # 1.05 MB crisp vector dotted wave mesh
    "topo_ribbon": "ppt/media/image7.svg",     # 658 KB crisp vector cyan wireframe ribbon
    "wave_vortex": "ppt/media/image19.svg",    # 1.67 MB crisp vector 3D dotted vortex
    "dot_cone": "ppt/media/image38.svg",       # 901 KB crisp vector dotted matrix cone
    "wave_ribbon": "ppt/media/image40.svg",    # 2.30 MB crisp vector particle ribbon
}

_PPT_CLR_SCHEME = {
    "dk1": "000000",
    "lt1": "FFFFFF",
    "dk2": "0F1A38",
    "lt2": "F0F0F0",
    "accent1": "10B5BF",
    "accent2": "36F4FF",
    "accent3": "ED7843",
    "accent4": "D2DCE2",
    "accent5": "7A8A94",
    "accent6": "1F2A33",
    "hlink": "36F4FF",
    "folHlink": "10B5BF",
}


def rgb(color_key_or_hex: str) -> RGBColor:
    hex_str = COLORS.get(color_key_or_hex, color_key_or_hex).lstrip("#").upper()
    return RGBColor.from_string(hex_str)


def _hex(color_key_or_hex: str) -> str:
    return COLORS.get(color_key_or_hex, color_key_or_hex).lstrip("#").upper()


def new_presentation() -> Presentation:
    prs = Presentation()
    prs.slide_width = CANVAS_W
    prs.slide_height = CANVAS_H
    return prs


def apply_theme_fonts(prs: Presentation) -> None:
    """Embed locked Minimal 3D Tech palette & Poppins font scheme into theme1.xml."""
    try:
        master = prs.slide_masters[0]
        theme_part = None
        for rel in master.part.rels.values():
            if "theme" in rel.reltype:
                theme_part = rel.target_part
                break
        if theme_part is None:
            return
        root = etree.fromstring(theme_part.blob)
        a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"

        clr_scheme = root.find(f".//{{{a_ns}}}clrScheme")
        if clr_scheme is not None:
            clr_scheme.set("name", "HLFET Minimal 3D Tech")
            for slot, hex_val in _PPT_CLR_SCHEME.items():
                slot_el = clr_scheme.find(f"{{{a_ns}}}{slot}")
                if slot_el is not None:
                    for ch in list(slot_el):
                        slot_el.remove(ch)
                    srgb = etree.SubElement(slot_el, f"{{{a_ns}}}srgbClr")
                    srgb.set("val", hex_val)

        font_scheme = root.find(f".//{{{a_ns}}}fontScheme")
        if font_scheme is not None:
            font_scheme.set("name", "Poppins Minimal")
            for tag in ("majorFont", "minorFont"):
                f_el = font_scheme.find(f"{{{a_ns}}}{tag}/{{{a_ns}}}latin")
                if f_el is not None:
                    f_el.set("typeface", FONT_DISPLAY)

        theme_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    except Exception:
        pass


def set_slide_background(slide, color: str = "OBSIDIAN") -> None:
    """Set pure #000000 black background matching master_template.pptx."""
    cSld = slide._element.find(qn("p:cSld"))
    existing = cSld.find(qn("p:bg"))
    if existing is not None:
        cSld.remove(existing)
    hx = _hex(color)
    bg_xml = (
        f'<p:bg {nsdecls("p", "a")}>'
        f'<p:bgPr><a:solidFill><a:srgbClr val="{hx}"/></a:solidFill><a:effectLst/></p:bgPr>'
        f"</p:bg>"
    )
    cSld.insert(0, etree.fromstring(bg_xml))


def add_blank_slide(prs: Presentation, bg: str = "OBSIDIAN"):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_background(slide, color=bg)
    return slide


def set_shape_fill(shape, color: Optional[str], alpha_pct: float = 100.0) -> None:
    spPr = shape._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill"):
        el = spPr.find(qn(tag))
        if el is not None:
            spPr.remove(el)
    if color is None:
        fill_el = etree.fromstring(f'<a:noFill {nsdecls("a")}/>')
    else:
        hx = _hex(color)
        alpha_xml = ""
        if alpha_pct < 99.9:
            alpha_xml = f'<a:alpha val="{int(round(max(0.0, min(100.0, alpha_pct)) * 1000))}"/>'
        fill_el = etree.fromstring(
            f'<a:solidFill {nsdecls("a")}><a:srgbClr val="{hx}">{alpha_xml}</a:srgbClr></a:solidFill>'
        )
    insert_idx = 0
    for i, ch in enumerate(spPr):
        if etree.QName(ch).localname in ("xfrm", "custGeom", "prstGeom"):
            insert_idx = i + 1
    spPr.insert(insert_idx, fill_el)


def set_shape_border(
    shape,
    color: Optional[str],
    width_pt: float = 1.5,
    alpha_pct: float = 100.0,
    dash: Optional[str] = None,
) -> None:
    spPr = shape._element.spPr
    existing = spPr.find(qn("a:ln"))
    if existing is not None:
        spPr.remove(existing)
    if not color or width_pt <= 0:
        ln_el = etree.fromstring(f'<a:ln {nsdecls("a")}><a:noFill/></a:ln>')
    else:
        hx = _hex(color)
        w_emu = int(round(width_pt * 12700))
        alpha_xml = ""
        if alpha_pct < 99.9:
            alpha_xml = f'<a:alpha val="{int(round(max(0.0, min(100.0, alpha_pct)) * 1000))}"/>'
        dash_xml = f'<a:prstDash val="{dash}"/>' if dash else ""
        ln_el = etree.fromstring(
            f'<a:ln {nsdecls("a")} w="{w_emu}">'
            f'<a:solidFill><a:srgbClr val="{hx}">{alpha_xml}</a:srgbClr></a:solidFill>'
            f"{dash_xml}</a:ln>"
        )
    spPr.append(ln_el)


def set_run_spacing(run, spc_hundredths_pt: int) -> None:
    """Set exact OOXML character tracking (`a:rPr spc=...`, e.g. 1100 for wide subtitle like Slide 1)."""
    rPr = run._r.get_or_add_rPr()
    rPr.set("spc", str(int(spc_hundredths_pt)))


@lru_cache(maxsize=64)
def _load_motif_bytes(name: str, opacity: float = 1.0, darken: float = 0.0, fade_bottom: bool = False) -> bytes:
    if name not in MOTIFS:
        raise ValueError(f"Unknown motif {name!r}. Valid: {list(MOTIFS)}")
    with zipfile.ZipFile(MASTER_TEMPLATE_PATH, "r") as zf:
        raw = zf.read(MOTIFS[name])

    if opacity >= 0.99 and darken <= 0.01 and not fade_bottom:
        return raw

    im = Image.open(io.BytesIO(raw)).convert("RGBA")
    if darken > 0.01:
        r, g, b, a = im.split()
        factor = max(0.0, 1.0 - darken)
        r = r.point(lambda p: int(p * factor))
        g = g.point(lambda p: int(p * factor))
        b = b.point(lambda p: int(p * factor))
        im = Image.merge("RGBA", (r, g, b, a))

    if fade_bottom:
        # Smooth vertical alpha fade into pure black at bottom edge (matching Slide 4 PCB fade)
        w, h = im.size
        r, g, b, a = im.split()
        grad = Image.new("L", (1, h))
        for y in range(h):
            t = y / max(1, h - 1)
            val = int(255 * (1.0 - max(0.0, (t - 0.35) / 0.65) ** 1.6))
            grad.putpixel((0, y), max(0, min(255, val)))
        grad = grad.resize((w, h))
        # Multiply existing alpha with vertical gradient
        a_bytes = bytes((pa * pg) // 255 for pa, pg in zip(a.tobytes(), grad.tobytes()))
        a = Image.frombytes("L", (w, h), a_bytes)
        im = Image.merge("RGBA", (r, g, b, a))

    if opacity < 0.99:
        r, g, b, a = im.split()
        a = a.point(lambda p: int(p * max(0.0, min(1.0, opacity))))
        im = Image.merge("RGBA", (r, g, b, a))

    buf = io.BytesIO()
    im.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


@lru_cache(maxsize=16)
def _load_svg_bytes(name: str) -> Optional[bytes]:
    member = SVG_MOTIFS.get(name)
    if not member:
        return None
    with zipfile.ZipFile(MASTER_TEMPLATE_PATH, "r") as zf:
        return zf.read(member)


def _get_or_create_svg_part(slide, name: str, svg_bytes: bytes):
    """Store each vector SVG once per presentation package so file size stays tiny."""
    pkg = slide.part.package
    cache = getattr(pkg, "_hlfet_svg_parts", None)
    if cache is None:
        cache = {}
        pkg._hlfet_svg_parts = cache
    if name not in cache:
        idx = len(cache) + 1
        partname = PackURI(f"/ppt/media/motif_vec_{idx}_{name}.svg")
        svg_part = Part(partname, "image/svg+xml", pkg, svg_bytes)
        cache[name] = svg_part
    return cache[name]


def _attach_svg_and_alpha(slide, pic, name: str, opacity: float) -> None:
    """Attach exact PowerPoint `<a:alphaModFix>` and lossless `<asvg:svgBlip>` to `<a:blip>`."""
    blip = pic._element.find(f".//{qn('a:blip')}")
    if blip is None:
        return
    if opacity < 0.995:
        amt = int(round(max(0.0, min(1.0, opacity)) * 100000))
        alpha_el = etree.fromstring(f'<a:alphaModFix {nsdecls("a")} amt="{amt}"/>')
        blip.insert(0, alpha_el)

    svg_bytes = _load_svg_bytes(name)
    if svg_bytes:
        svg_part = _get_or_create_svg_part(slide, name, svg_bytes)
        svg_rid = slide.part.relate_to(svg_part, RT.IMAGE)
        ext_lst = blip.find(qn("a:extLst"))
        if ext_lst is None:
            ext_lst = etree.SubElement(blip, qn("a:extLst"))
        ext_xml = (
            f'<a:ext {nsdecls("a")} uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}">'
            f'<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" '
            f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            f'r:embed="{svg_rid}"/></a:ext>'
        )
        ext_lst.append(etree.fromstring(ext_xml))


def add_motif(
    slide,
    name: str,
    left: float,
    top: float,
    width: Optional[float] = None,
    height: Optional[float] = None,
    opacity: float = 1.0,
    darken: float = 0.0,
    fade_bottom: bool = False,
    obj_name: Optional[str] = None,
):
    """Place a clean motif — automatically using infinite-resolution native SVG for all dotted waves/ribbons!"""
    has_svg = name in SVG_MOTIFS
    # When SVG is attached, keep PNG crisp and let OOXML `<a:alphaModFix>` control exact opacity on BOTH!
    png_opacity = 1.0 if has_svg else round(opacity, 2)
    data = _load_motif_bytes(name, png_opacity, round(darken, 2), fade_bottom)
    kwargs = {}
    if width is not None:
        kwargs["width"] = Inches(width)
    if height is not None:
        kwargs["height"] = Inches(height)
    pic = slide.shapes.add_picture(io.BytesIO(data), Inches(left), Inches(top), **kwargs)
    pic.name = obj_name or f"Motif_{name}"
    if has_svg:
        _attach_svg_and_alpha(slide, pic, name, opacity)
    return pic


def add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str = "",
    font_size: float = 18.0,
    bold: bool = False,
    italic: bool = False,
    color: str = "WHITE",
    font_name: str = FONT_BODY,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    line_spacing: float = 1.24,
    char_spacing: int = 0,
    margin: float = 0.0,
    word_wrap: bool = True,
    name: str = "TextBox",
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = word_wrap
    tf.vertical_anchor = valign
    m_emu = Inches(margin)
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = m_emu

    if text:
        for idx, line in enumerate(text.split("\n")):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.alignment = align
            p.line_spacing = line_spacing
            r = p.add_run()
            r.text = line
            r.font.name = font_name
            r.font.size = Pt(font_size)
            r.font.bold = bold
            r.font.italic = italic
            r.font.color.rgb = rgb(color)
            if char_spacing:
                set_run_spacing(r, char_spacing)
    return tb


def add_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    fill: Optional[str] = "OBSIDIAN",
    fill_alpha: float = 100.0,
    border: Optional[str] = "CYBER_TEAL",
    border_width: float = 1.5,
    border_alpha: float = 100.0,
    radius: float = 0.06,
    name: str = "Card",
):
    """Template-native card: crisp #F0F0F0 white, solid #10B5BF teal, or pure #000000 outlined."""
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius > 0 else MSO_SHAPE.RECTANGLE
    card = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    card.name = name
    if radius > 0:
        try:
            card.adjustments[0] = radius
        except Exception:
            pass
    set_shape_fill(card, fill, alpha_pct=fill_alpha)
    set_shape_border(card, border, width_pt=border_width, alpha_pct=border_alpha)
    tf = card.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.32)
    tf.margin_right = Inches(0.32)
    tf.margin_top = Inches(0.24)
    tf.margin_bottom = Inches(0.24)
    return card


def add_pill(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    fill: Optional[str] = "OBSIDIAN",
    border: Optional[str] = "CYBER_TEAL",
    text_color: str = "CYBER_TEAL",
    font_size: float = 13.0,
    bold: bool = True,
    font_name: str = FONT_TITLE,
    name: str = "Pill",
):
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    pill.name = name
    try:
        pill.adjustments[0] = 0.48
    except Exception:
        pass
    set_shape_fill(pill, fill, alpha_pct=96.0 if fill else 0.0)
    set_shape_border(pill, border, width_pt=1.2 if border else 0.0, alpha_pct=95.0)
    tf = pill.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.14)
    tf.margin_right = Inches(0.14)
    tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = font_name
    r.font.size = Pt(font_size)
    r.font.bold = bold
    r.font.color.rgb = rgb(text_color)
    return pill


def add_hairline(
    slide,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    color: str = "CYBER_TEAL",
    width_pt: float = 1.5,
    alpha_pct: float = 100.0,
    dash: Optional[str] = None,
    name: str = "Hairline",
):
    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    conn.name = name
    set_shape_border(conn, color, width_pt=width_pt, alpha_pct=alpha_pct, dash=dash)
    return conn


def add_arrow_connector(
    slide,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    color: str = "CYBER_TEAL",
    width_pt: float = 2.0,
    alpha_pct: float = 100.0,
    dash: Optional[str] = None,
    clip_start: float = 0.0,
    clip_end: float = 0.0,
    name: str = "Arrow",
):
    dx, dy = x2 - x1, y2 - y1
    dist = math.hypot(dx, dy)
    if dist > 1e-4:
        ux, uy = dx / dist, dy / dist
        x1 += ux * clip_start
        y1 += uy * clip_start
        x2 -= ux * clip_end
        y2 -= uy * clip_end

    conn = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    conn.name = name
    set_shape_border(conn, color, width_pt=width_pt, alpha_pct=alpha_pct, dash=dash)
    ln = conn._element.spPr.find(qn("a:ln"))
    if ln is not None:
        ln.append(etree.fromstring(f'<a:tailEnd {nsdecls("a")} type="triangle" w="med" len="med"/>'))
    return conn


def add_circle_node(
    slide,
    cx: float,
    cy: float,
    diameter: float,
    title: str,
    subtitle: str = "",
    fill: Optional[str] = "OBSIDIAN",
    fill_alpha: float = 92.0,
    border: str = "CYBER_TEAL",
    border_width: float = 2.0,
    title_color: str = "WHITE",
    sub_color: str = "NEON_CYAN",
    title_size: float = 20.0,
    sub_size: float = 13.0,
    name: str = "CircleNode",
):
    r = diameter / 2.0
    circ = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - r), Inches(cy - r), Inches(diameter), Inches(diameter))
    circ.name = name
    set_shape_fill(circ, fill, alpha_pct=fill_alpha)
    set_shape_border(circ, border, width_pt=border_width, alpha_pct=100.0)
    tf = circ.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.03)
    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    r1 = p1.add_run()
    r1.text = title
    r1.font.name = FONT_TITLE
    r1.font.size = Pt(title_size)
    r1.font.bold = True
    r1.font.color.rgb = rgb(title_color)
    if subtitle:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = subtitle
        r2.font.name = FONT_CODE
        r2.font.size = Pt(sub_size)
        r2.font.bold = True
        r2.font.color.rgb = rgb(sub_color)
    return circ


def add_minimal_part_tag(slide, part_tag: str, right_x: float = 18.90, top_y: float = 0.56):
    """Subtle clean typographic section tag top-right (zero bulky SaaS chrome)."""
    if not part_tag:
        return None
    return add_textbox(
        slide,
        left=right_x - 6.2,
        top=top_y,
        width=6.2,
        height=0.38,
        text=part_tag.upper(),
        font_size=12.5,
        bold=True,
        color="CYBER_TEAL",
        font_name=FONT_TITLE,
        align=PP_ALIGN.RIGHT,
        char_spacing=180,
        name="MinimalPartTag",
    )


def add_template_header(
    slide,
    title_white: str,
    title_teal: str = "",
    part_tag: str = "",
    subtitle: str = "",
    top_y: float = 0.52,
    size: Optional[float] = None,
):
    """Exact master_template.pptx bold uppercase Poppins header on pure #000000 black."""
    shapes = []
    full_len = len(title_white) + (len(title_teal) + 1 if title_teal else 0)
    t_size = size or (34.0 if full_len > 36 else (40.0 if full_len > 28 else 46.0))
    title_w = 12.8 if part_tag else 17.8

    tb = slide.shapes.add_textbox(Inches(MARGIN_X), Inches(top_y), Inches(title_w), Inches(0.84))
    tb.name = "TemplateHeaderTitle"
    tf = tb.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    if title_white:
        r1 = p.add_run()
        r1.text = title_white
        r1.font.name = FONT_DISPLAY
        r1.font.size = Pt(t_size)
        r1.font.bold = True
        r1.font.color.rgb = rgb("WHITE")
    if title_teal:
        r2 = p.add_run()
        r2.text = (" " if title_white and not title_white.endswith(" ") else "") + title_teal
        r2.font.name = FONT_DISPLAY
        r2.font.size = Pt(t_size)
        r2.font.bold = True
        r2.font.color.rgb = rgb("CYBER_TEAL")
    shapes.append(tb)

    tag_sh = add_minimal_part_tag(slide, part_tag, top_y=top_y + 0.10)
    if tag_sh is not None:
        shapes.append(tag_sh)

    if subtitle:
        sub = add_textbox(
            slide, MARGIN_X, top_y + 0.80, 17.8, 0.42,
            text=subtitle, font_size=16.5, color="TEXT_SOFT", font_name=FONT_BODY, name="TemplateHeaderSub"
        )
        shapes.append(sub)
    return shapes


def add_footer(slide, right_text: str = "GROUP 6  ·  HLFET", left_text: str = "DISTRIBUTED & PARALLEL PROCESSING"):
    """Ultra-clean subtle bottom line — zero visual noise."""
    l_tb = add_textbox(
        slide, MARGIN_X, 10.66, 9.5, 0.34,
        text=left_text, font_size=11.0, color="MUTED_GRAY", font_name=FONT_TITLE, char_spacing=120, name="FooterL"
    )
    r_tb = add_textbox(
        slide, 11.5, 10.66, 20.0 - MARGIN_X - 11.5, 0.34,
        text=right_text.upper(), font_size=11.0, bold=True, color="CYBER_TEAL",
        font_name=FONT_TITLE, align=PP_ALIGN.RIGHT, char_spacing=120, name="FooterR"
    )
    return [l_tb, r_tb]
