"""True-to-Template Studio Layout Builders (`L01`–`L17`) for HLFET (Group 6).

Every layout directly mirrors `templates/master_template.pptx` (Minimal 3D Technology Consulting):
  - Pure #000000 black canvas (zero generic dark-navy dashboard boxes!)
  - Crisp #F0F0F0 off-white cards, solid #10B5BF Cyber Teal cards, and #000000 outlined surfaces
  - Massive editorial Poppins display typography + Poppins Light clean body + Consolas code
  - Fast native PowerPoint `cover_left` / `cover_up` / `cover_down` transitions (`spd="fast"`)
  - Clean in-memory motifs (wave_mesh, topo_ribbon, circuit_pcb, wave_vortex, chrome_gear,
    chrome_sphere, dot_cone, wave_ribbon, chrome_bolt, scan_overlay) — zero gamepads/photos.
"""

from __future__ import annotations

from typing import Dict, List, Optional, Sequence, Tuple

from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

from core.animations import SlideAnimator
from core.theme import (
    FONT_BODY,
    FONT_BODY_REG,
    FONT_CODE,
    FONT_DISPLAY,
    FONT_TITLE,
    MARGIN_X,
    add_arrow_connector,
    add_blank_slide,
    add_card,
    add_circle_node,
    add_footer,
    add_hairline,
    add_minimal_part_tag,
    add_motif,
    add_pill,
    add_template_header,
    add_textbox,
    rgb,
    set_shape_border,
    set_shape_fill,
)


# ---------------------------------------------------------------------------
# Embeddable HLFET Primitives (DAG Diagram + Gantt Chart — Pure Black Aesthetic)
# ---------------------------------------------------------------------------
def add_dag_diagram(
    slide,
    nodes: Dict[str, dict],
    edges: Sequence[Tuple],
    box_left: float,
    box_top: float,
    box_w: float,
    box_h: float,
    node_diameter: float = 1.02,
    show_blevel: bool = True,
    show_labels: bool = False,
    critical_color: str = "NEON_CYAN",
) -> Tuple[List, Dict[str, object]]:
    """Draw a sleek high-contrast vector DAG directly on pure #000000 black.

    `nodes[nid]`: `{x (0..1), y (0..1), w, blevel?, critical?, warn?, label?}`.
    `edges`: `(u, v)` or `(u, v, comm)` or `(u, v, comm, is_warn_or_crit)`.
    """
    pad_x = node_diameter * 0.78
    pad_y = node_diameter * 0.70
    usable_w = max(0.5, box_w - 2 * pad_x)
    usable_h = max(0.5, box_h - 2 * pad_y)

    centers: Dict[str, Tuple[float, float]] = {}
    for nid, info in nodes.items():
        cx = box_left + pad_x + float(info["x"]) * usable_w
        cy = box_top + pad_y + float(info["y"]) * usable_h
        centers[nid] = (cx, cy)

    radius = node_diameter / 2.0
    edge_shapes = []
    for edge in edges:
        u, v = edge[0], edge[1]
        comm = edge[2] if len(edge) >= 3 else None
        is_warn = bool(edge[3]) if len(edge) >= 4 else False
        is_crit = (not is_warn) and bool(nodes[u].get("critical")) and bool(nodes[v].get("critical"))

        arr_color = "SIGNAL_CORAL" if is_warn else (critical_color if is_crit else "CYBER_TEAL")
        arr_w = 2.8 if (is_warn or is_crit) else 1.5
        arr_alpha = 100.0 if (is_warn or is_crit) else 72.0

        x1, y1 = centers[u]
        x2, y2 = centers[v]
        arr = add_arrow_connector(
            slide, x1, y1, x2, y2,
            color=arr_color,
            width_pt=arr_w,
            alpha_pct=arr_alpha,
            clip_start=radius + 0.04,
            clip_end=radius + 0.06,
            name=f"Edge_{u}_{v}",
        )
        edge_shapes.append(arr)

        if comm is not None:
            mx = (x1 + x2) / 2.0
            my = (y1 + y2) / 2.0
            pill = add_pill(
                slide, mx - 0.36, my - 0.17, 0.72, 0.34,
                text=f"c={comm}",
                fill="SIGNAL_CORAL" if is_warn else "OBSIDIAN",
                border=None if is_warn else "CYBER_TEAL",
                text_color="INK_DARK" if is_warn else "CYBER_TEAL",
                font_size=11.0,
                font_name=FONT_CODE,
                name=f"Comm_{u}_{v}",
            )
            edge_shapes.append(pill)

    node_shapes: Dict[str, object] = {}
    for nid, info in nodes.items():
        cx, cy = centers[nid]
        is_crit = bool(info.get("critical"))
        is_warn = bool(info.get("warn"))
        if is_warn:
            n_fill, n_bord, t_col, s_col = "OBSIDIAN", "SIGNAL_CORAL", "WHITE", "SIGNAL_CORAL"
        elif is_crit:
            n_fill, n_bord, t_col, s_col = "LIGHT_CARD", critical_color, "INK_DARK", "INK_DARK"
        else:
            n_fill, n_bord, t_col, s_col = "OBSIDIAN", "CYBER_TEAL", "WHITE", "CYBER_TEAL"

        circ = add_circle_node(
            slide, cx, cy, node_diameter,
            title=nid,
            subtitle=f"w={info['w']}",
            fill=n_fill,
            fill_alpha=100.0,
            border=n_bord,
            border_width=2.6 if (is_crit or is_warn) else 1.8,
            title_color=t_col,
            sub_color=s_col,
            title_size=18.5 if node_diameter >= 0.92 else 14.5,
            sub_size=12.5 if node_diameter >= 0.92 else 10.5,
            name=f"Node_{nid}",
        )
        node_shapes[nid] = circ

        if show_blevel and info.get("blevel") is not None:
            bw, bh = 0.74, 0.31
            add_pill(
                slide,
                left=cx + radius + 0.06,
                top=cy - bh / 2.0,
                width=bw,
                height=bh,
                text=f"b={info['blevel']}",
                fill="NEON_CYAN" if is_crit else "CYBER_TEAL",
                border=None,
                text_color="INK_DARK",
                font_size=11.0,
                font_name=FONT_CODE,
                name=f"BLevel_{nid}",
            )

        if show_labels and info.get("label"):
            add_textbox(
                slide,
                left=cx - 0.92,
                top=cy + radius + 0.03,
                width=1.84,
                height=0.32,
                text=info["label"],
                font_size=11.0,
                color="TEXT_SOFT",
                font_name=FONT_BODY,
                align=PP_ALIGN.CENTER,
                name=f"Label_{nid}",
            )

    return edge_shapes, node_shapes


def add_gantt_chart(
    slide,
    num_procs: int,
    makespan: int,
    bars: Sequence[Tuple[str, int, float, float, str]],
    left: float,
    top: float,
    width: float,
    height: float,
    proc_labels: Optional[Sequence[str]] = None,
    tick_step: Optional[int] = None,
    highlight_end_color: str = "NEON_CYAN",
) -> Tuple[List, List]:
    """Draw a sleek template-matched Gantt chart directly on pure #000000 black.

    `bars`: list of `(task_id, proc_1based, start, end, style)` where `style` is:
      - `"white"` (crisp #F0F0F0 white card — Critical Path!)
      - `"teal"`  (solid #10B5BF Cyber Teal — Parallel Task)
      - `"outline"` (#000000 black with 1.5pt #10B5BF border — Secondary Parallel Task)
      - `"coral"` (surgical #ED7843 — High-CCR delayed / bottleneck task)
      - `"delay"` (dashed subtle wait/comm indicator)
    """
    label_w = 0.92
    axis_h = 0.48
    plot_x = left + label_w
    plot_w = width - label_w - 0.16
    plot_h = height - axis_h
    lane_gap = 0.18
    lane_h = (plot_h - lane_gap * (num_procs - 1)) / num_procs

    frame_shapes = []
    step = tick_step or (1 if makespan <= 12 else 2)
    t_vals = list(range(0, makespan + 1, step))
    if t_vals[-1] != makespan:
        t_vals.append(makespan)

    for t in t_vals:
        gx = plot_x + (t / makespan) * plot_w
        is_end = (t == makespan)
        gl = add_hairline(
            slide, gx, top - 0.04, gx, top + plot_h + 0.04,
            color=highlight_end_color if is_end else "SURFACE_EDGE",
            width_pt=1.8 if is_end else 0.75,
            alpha_pct=100.0 if is_end else 70.0,
            dash="dash" if is_end else None,
            name=f"GridT_{t}",
        )
        frame_shapes.append(gl)
        tk = add_textbox(
            slide, gx - 0.30, top + plot_h + 0.08, 0.60, 0.34,
            text=str(t),
            font_size=12.5,
            bold=is_end,
            color=highlight_end_color if is_end else "MUTED_GRAY",
            font_name=FONT_CODE,
            align=PP_ALIGN.CENTER,
            name=f"Tick_{t}",
        )
        frame_shapes.append(tk)

    labels = list(proc_labels) if proc_labels else [f"P{i+1}" for i in range(num_procs)]
    for i in range(num_procs):
        ly = top + i * (lane_h + lane_gap)
        lbl = add_textbox(
            slide, left, ly + (lane_h - 0.44) / 2.0, 0.78, 0.44,
            text=labels[i],
            font_size=18.0,
            bold=True,
            color="CYBER_TEAL",
            font_name=FONT_TITLE,
            align=PP_ALIGN.RIGHT,
            valign=MSO_ANCHOR.MIDDLE,
            name=f"ProcLbl_{i+1}",
        )
        track = add_card(
            slide, plot_x, ly, plot_w, lane_h,
            fill="IDLE_DARK",
            fill_alpha=75.0,
            border="SURFACE_EDGE",
            border_width=0.75,
            radius=0.06,
            name=f"ProcTrack_{i+1}",
        )
        frame_shapes.extend([lbl, track])

    bar_shapes = []
    style_specs = {
        "white":   ("LIGHT_CARD", "WHITE", "INK_DARK", "INK_DARK", 1.2),
        "teal":    ("CYBER_TEAL", "NEON_CYAN", "INK_DARK", "INK_DARK", 1.2),
        "outline": ("OBSIDIAN", "CYBER_TEAL", "WHITE", "CYBER_TEAL", 1.6),
        "coral":   ("SIGNAL_CORAL", "WHITE", "INK_DARK", "INK_DARK", 1.2),
        "delay":   ("OBSIDIAN", "SIGNAL_CORAL", "SIGNAL_CORAL", "SIGNAL_CORAL", 1.5),
    }

    for idx, (tid, p_idx, start, end, st) in enumerate(bars):
        ly = top + (p_idx - 1) * (lane_h + lane_gap) + 0.05
        bh = lane_h - 0.10
        bx = plot_x + (start / makespan) * plot_w + 0.02
        bw = max(0.30, ((end - start) / makespan) * plot_w - 0.04)

        fill_c, bord_c, t_c, s_c, bw_pt = style_specs.get(st, style_specs["teal"])
        bar = add_card(
            slide, bx, ly, bw, bh,
            fill=fill_c,
            fill_alpha=100.0 if st != "delay" else 40.0,
            border=bord_c,
            border_width=bw_pt,
            radius=0.08,
            name=f"GanttBar_{idx+1}_{tid}",
        )
        if st == "delay":
            set_shape_border(bar, "SIGNAL_CORAL", width_pt=1.5, dash="dash")

        tf = bar.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = Inches(0.04)
        tf.margin_top = tf.margin_bottom = Inches(0.02)
        p1 = tf.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        r1 = p1.add_run()
        r1.text = tid
        r1.font.name = FONT_TITLE
        r1.font.size = Pt(16.5 if (bw >= 0.95 and bh >= 0.85) else 12.5)
        r1.font.bold = True
        r1.font.color.rgb = rgb(t_c)

        if bw >= 0.88 and bh >= 0.85:
            p2 = tf.add_paragraph()
            p2.alignment = PP_ALIGN.CENTER
            r2 = p2.add_run()
            r2.text = f"[{int(start)}–{int(end)}]"
            r2.font.name = FONT_CODE
            r2.font.size = Pt(11.0)
            r2.font.bold = True
            r2.font.color.rgb = rgb(s_c)
        bar_shapes.append(bar)

    return frame_shapes, bar_shapes


# ---------------------------------------------------------------------------
# L01 — Exact Template Slide 1 Hero Cover (PURE ZEN: 4K Vector SVG Dots + Centered Title ONLY)
# ---------------------------------------------------------------------------
def L01_cover(
    prs,
    title: str,
    tracked_subtitle: str,
    tagline: str = "",
    group_label: str = "Distributed & Parallel Processing  ·  Group 6",
    team_names: Sequence[str] = (),
    transition: str = "fade",
):
    """Exact 1:1 calm minimalist Slide 1 cover matching master_template.pptx & Canva video."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    # Exact Slide 1 lossless vector SVG `wave_mesh` at exact template opacity (43%)
    add_motif(slide, "wave_mesh", left=-0.6, top=-1.8, width=21.2, opacity=0.43, obj_name="CoverWaveMeshSVG")
    # Subtle edge darkening matching Slide 1's calm vignette
    add_motif(slide, "black_fade", left=4.4, top=-4.4, width=11.2, height=20.0, opacity=0.42, obj_name="CoverEdgeFade")

    # Massive centered white hero word (`TECHNOLOGY` 161pt -> `HLFET` 156pt)
    hero = add_textbox(
        slide, 1.0, 3.65, 18.0, 2.55,
        text=title,
        font_size=156.0,
        bold=True,
        color="WHITE",
        font_name=FONT_DISPLAY,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        name="CoverHeroTitle",
    )

    # Wide-tracked Cyber Teal subtitle directly below (`CONSULTING` style)
    sub = add_textbox(
        slide, 0.8, 6.28, 18.4, 0.65,
        text=tracked_subtitle.upper(),
        font_size=22.0,
        bold=True,
        color="CYBER_TEAL",
        font_name=FONT_TITLE,
        align=PP_ALIGN.CENTER,
        char_spacing=460,
        name="CoverTrackedSub",
    )

    # One whisper-quiet line at bottom (keeps 90% negative space calm & clean; 8 names live on Slide 2!)
    foot = add_textbox(
        slide, 2.0, 9.85, 16.0, 0.42,
        text=group_label.upper(),
        font_size=12.5,
        bold=False,
        color="MUTED_GRAY",
        font_name=FONT_TITLE,
        align=PP_ALIGN.CENTER,
        char_spacing=360,
        name="CoverQuietFooter",
    )

    # Exact Canva video choreography (~1.0s smooth overlapping By-Character reveal!)
    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.type_fade(hero, trigger="on_load", duration_ms=280, letter_pct=28000)
    anim.type_fade(sub, trigger="with_previous", duration_ms=200, delay_ms=180, letter_pct=9000)
    anim.fade_in(foot, trigger="with_previous", duration_ms=380, delay_ms=520)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L02 — Exact Template Slide 2 Table of Contents (NO BOXES — Numbers + Lines!)
# ---------------------------------------------------------------------------
def L02_toc_roadmap(
    prs,
    title_line1: str,
    title_line2: str,
    items: Sequence[Tuple[str, str, str]],
    footer_right: str = "GROUP 6  ·  ROADMAP",
    transition: str = "cover_left",
):
    """Exact Template Slide 2 aesthetic: huge white title + open teal numbers & horizontal hairlines."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    add_motif(slide, "topo_ribbon", left=11.6, top=-2.6, width=10.5, opacity=0.38, obj_name="TocRibbonSVG")

    hdr = add_textbox(
        slide, MARGIN_X, 0.72, 10.5, 2.05,
        text=f"{title_line1}\n{title_line2}",
        font_size=62.0,
        bold=True,
        color="WHITE",
        font_name=FONT_DISPLAY,
        line_spacing=1.02,
        name="TocTitle",
    )
    add_footer(slide, right_text=footer_right)

    anim_items = []
    cols = 4
    gap_x = 0.55
    col_w = (17.8 - gap_x * (cols - 1)) / cols
    row_ys = [3.55, 7.05]

    for idx, (num, topic, owner) in enumerate(items[:8]):
        c = idx % cols
        r = idx // cols
        x = MARGIN_X + c * (col_w + gap_x)
        y = row_ys[r]

        n_tb = add_textbox(
            slide, x, y, 2.2, 0.85,
            text=f"{num}.",
            font_size=46.0,
            bold=True,
            color="CYBER_TEAL",
            font_name=FONT_DISPLAY,
            name=f"TocNum_{num}",
        )
        line = add_hairline(slide, x, y + 0.94, x + col_w, y + 0.94, color="CYBER_TEAL", width_pt=1.5, name=f"TocLine_{num}")
        t_tb = add_textbox(
            slide, x, y + 1.12, col_w, 0.96,
            text=topic,
            font_size=21.0,
            bold=True,
            color="WHITE",
            font_name=FONT_TITLE,
            line_spacing=1.18,
            name=f"TocTopic_{num}",
        )
        o_tb = add_textbox(
            slide, x, y + 2.12, col_w, 0.42,
            text=owner,
            font_size=14.0,
            color="TEXT_SOFT",
            font_name=FONT_BODY,
            name=f"TocOwner_{num}",
        )
        anim_items.extend([n_tb, line, t_tb, o_tb])

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.type_fade(hdr, trigger="on_load", duration_ms=220, letter_pct=14000)
    anim.wave(anim_items, effect="fade", duration_ms=260, step_ms=22, start_delay_ms=140)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L03 — Exact Template Slide 3 / 7 / 13 Cinematic Banner (`INTRODUCTION`!)
# ---------------------------------------------------------------------------
def L03_cinematic_banner(
    prs,
    title: str,
    subtitle: str,
    backdrop_motif: str = "circuit_pcb",
    top_kicker: str = "",
    transition: str = "cover_down",
):
    """Exact Template Slide 3 INTRODUCTION banner: calm darkened backdrop + letter-by-letter white title + crisp rule."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    if backdrop_motif == "circuit_pcb":
        add_motif(slide, "circuit_pcb", left=-1.5, top=-0.2, width=23.0, opacity=0.26, darken=0.52, obj_name="BannerBackdrop")
    else:
        add_motif(slide, backdrop_motif, left=-0.6, top=-1.8, width=21.2, opacity=0.38, obj_name="BannerBackdropSVG")
    add_motif(slide, "scan_overlay", left=0.0, top=0.0, width=20.0, height=11.25, opacity=0.45, obj_name="BannerOverlay")

    kicker = None
    if top_kicker:
        kicker = add_textbox(
            slide, 2.0, 2.78, 16.0, 0.44,
            text=top_kicker.upper(),
            font_size=13.5,
            bold=True,
            color="CYBER_TEAL",
            font_name=FONT_TITLE,
            align=PP_ALIGN.CENTER,
            char_spacing=400,
            name="BannerKicker",
        )

    t_size = 108.0 if len(title) <= 14 else (84.0 if len(title) <= 24 else 68.0)
    main = add_textbox(
        slide, 1.2, 3.45, 17.6, 2.15,
        text=title.upper(),
        font_size=t_size,
        bold=True,
        color="WHITE",
        font_name=FONT_DISPLAY,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        name="BannerTitle",
    )

    line = add_hairline(slide, 6.35, 6.08, 13.65, 6.08, color="WHITE", width_pt=1.5, alpha_pct=90.0, name="BannerRule")

    sub = add_textbox(
        slide, 2.5, 6.58, 15.0, 1.15,
        text=subtitle,
        font_size=25.0,
        color="CYBER_TEAL",
        font_name=FONT_BODY,
        align=PP_ALIGN.CENTER,
        line_spacing=1.32,
        name="BannerSub",
    )

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    if kicker is not None:
        anim.fade_in(kicker, trigger="on_load", duration_ms=280)
    anim.type_fade(main, trigger="on_load" if kicker is None else "with_previous", duration_ms=240, letter_pct=18000)
    anim.wipe_in(line, direction="right", trigger="with_previous", duration_ms=380, delay_ms=220)
    anim.fade_in(sub, trigger="with_previous", duration_ms=340, delay_ms=360)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L04 — Exact Template Slide 4 Circuit PCB Band + 4 Floating Numbered Circles
# ---------------------------------------------------------------------------
def L04_circuit_pillars(
    prs,
    title_top_light: str,
    title_bottom_teal: str,
    pillars: Sequence[Tuple[str, str, str]],
    bottom_caption: str = "",
    part_tag: str = "",
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_left",
):
    """Exact Template Slide 4 from video frames 00:09-00:10: pure black title above + calm PCB band behind 4 circles."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    # Calm horizontal circuit PCB band strictly behind the 4 circles (leaves top title on pure #000000 black!)
    add_motif(slide, "circuit_pcb", left=0.0, top=2.95, width=20.0, height=3.35, opacity=0.32, darken=0.42, fade_bottom=True, obj_name="CircuitBand")

    add_minimal_part_tag(slide, part_tag)
    t1 = add_textbox(
        slide, MARGIN_X, 0.48, 14.0, 0.86,
        text=title_top_light.upper(),
        font_size=48.0,
        bold=False,
        color="WHITE",
        font_name=FONT_BODY,
        name="CircuitTitle1",
    )
    t2 = add_textbox(
        slide, MARGIN_X, 1.24, 17.8, 0.96,
        text=title_bottom_teal.upper(),
        font_size=52.0,
        bold=True,
        color="CYBER_TEAL",
        font_name=FONT_DISPLAY,
        name="CircuitTitle2",
    )
    add_footer(slide, right_text=footer_right)

    circles = []
    details = []
    col_w = 4.05
    gap = (17.8 - 4 * col_w) / 3.0
    for idx, (num, heading, body) in enumerate(pillars[:4]):
        x = MARGIN_X + idx * (col_w + gap)
        cx = x + col_w / 2.0
        circ = add_circle_node(
            slide, cx, 4.45, 1.76,
            title=num,
            fill="OBSIDIAN",
            fill_alpha=68.0,
            border="WHITE",
            border_width=1.4,
            title_color="WHITE",
            title_size=30.0,
            name=f"CircNum_{idx+1}",
        )
        hd = add_textbox(
            slide, x + 0.05, 5.72, col_w - 0.10, 0.92,
            text=heading,
            font_size=24.0,
            bold=True,
            color="CYBER_TEAL",
            font_name=FONT_TITLE,
            align=PP_ALIGN.CENTER,
            line_spacing=1.12,
            name=f"CircHead_{idx+1}",
        )
        bd = add_textbox(
            slide, x + 0.05, 6.76, col_w - 0.10, 2.25,
            text=body,
            font_size=16.0,
            color="WHITE",
            font_name=FONT_BODY,
            align=PP_ALIGN.CENTER,
            line_spacing=1.30,
            name=f"CircBody_{idx+1}",
        )
        circles.append(circ)
        details.extend([hd, bd])

    cap = None
    if bottom_caption:
        cap = add_textbox(
            slide, 2.6, 9.35, 14.8, 0.85,
            text=bottom_caption,
            font_size=16.0,
            color="TEXT_SOFT",
            font_name=FONT_BODY,
            align=PP_ALIGN.CENTER,
            line_spacing=1.28,
            name="CircuitBottomCap",
        )

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.wave(circles, effect="fade", duration_ms=280, step_ms=65, start_delay_ms=0)
    anim.type_fade(t1, trigger="with_previous", duration_ms=220, delay_ms=80, letter_pct=16000)
    anim.type_fade(t2, trigger="with_previous", duration_ms=200, delay_ms=160, letter_pct=10000)
    anim.wave(details, effect="fly_bottom", duration_ms=280, step_ms=40, start_delay_ms=260)
    if cap is not None:
        anim.fade_in(cap, trigger="with_previous", duration_ms=300, delay_ms=540)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L05 — Exact Template Slide 5 Open 2x2 Editorial (NO BOXES — Bold + Hairlines!)
# ---------------------------------------------------------------------------
def L05_quad_open(
    prs,
    quads: Sequence[Tuple[str, str, str]],
    center_motif: str = "chrome_bolt",
    part_tag: str = "",
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_left",
):
    """Exact Template Slide 5: 4 open-black bold headings with crisp horizontal hairlines (`quads`: `(title, body, line_color)`)."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    if center_motif == "chrome_bolt":
        add_motif(slide, "chrome_bolt", left=9.15, top=2.40, width=1.70, opacity=0.92, obj_name="QuadCenterMotif")
    elif center_motif == "chrome_sphere":
        add_motif(slide, "chrome_sphere", left=7.75, top=3.20, width=4.50, opacity=0.88, obj_name="QuadCenterMotif")
    elif center_motif:
        add_motif(slide, center_motif, left=7.90, top=3.20, width=4.20, opacity=0.80, obj_name="QuadCenterMotif")

    add_minimal_part_tag(slide, part_tag, top_y=0.36)
    add_footer(slide, right_text=footer_right)

    coords = [
        (1.12, 0.98, PP_ALIGN.LEFT),
        (12.25, 0.98, PP_ALIGN.RIGHT),
        (1.12, 5.95, PP_ALIGN.LEFT),
        (12.25, 5.95, PP_ALIGN.RIGHT),
    ]
    anim_items = []
    for idx, (title, body, line_col) in enumerate(quads[:4]):
        x, y, al = coords[idx]
        w = 6.65
        hd = add_textbox(
            slide, x, y, w, 1.45,
            text=title,
            font_size=36.0,
            bold=True,
            color="WHITE",
            font_name=FONT_DISPLAY,
            align=al,
            valign=MSO_ANCHOR.BOTTOM,
            line_spacing=1.10,
            name=f"QuadHead_{idx+1}",
        )
        ln = add_hairline(slide, x, y + 1.68, x + w, y + 1.68, color=line_col, width_pt=1.8, name=f"QuadLine_{idx+1}")
        bd = add_textbox(
            slide, x, y + 1.92, w, 2.10,
            text=body,
            font_size=17.0,
            color="TEXT_SOFT",
            font_name=FONT_BODY,
            align=al,
            line_spacing=1.32,
            name=f"QuadBody_{idx+1}",
        )
        anim_items.extend([hd, ln, bd])

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.stagger(anim_items, effect="fade", duration_ms=260, step_ms=42)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L06 — Exact Template Slide 6 (`PROBLEM & SOLUTION` — White Card + Teal Card + Huge Right Title)
# ---------------------------------------------------------------------------
def L06_white_teal_split(
    prs,
    right_title_line1: str,
    right_title_line2: str,
    right_summary: str,
    white_top: Tuple[str, str],
    white_bottom: Tuple[str, str],
    teal_top: Tuple[str, str],
    teal_bottom: Tuple[str, str],
    part_tag: str = "",
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_left",
):
    """Exact Template Slide 6: Left #F0F0F0 white card + Middle #10B5BF teal card + Right bold white title on black."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    add_motif(slide, "wave_vortex", left=8.2, top=2.2, width=12.8, opacity=0.30, obj_name="SplitVortexSVG")
    add_minimal_part_tag(slide, part_tag)
    add_footer(slide, right_text=footer_right)

    # Card 1: Pure #F0F0F0 off-white (exact Slide 6 proportions!)
    c1 = add_card(slide, 1.12, 1.45, 4.95, 8.35, fill="LIGHT_CARD", border=None, border_width=0, radius=0.06, name="SplitWhiteCard")
    add_textbox(slide, 1.44, 1.88, 4.31, 0.72, text=white_top[0], font_size=21.5, bold=True, color="CYBER_TEAL", font_name=FONT_TITLE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name="WTopH")
    add_textbox(slide, 1.48, 2.74, 4.23, 2.35, text=white_top[1], font_size=15.5, color="INK_DARK", font_name=FONT_BODY_REG, align=PP_ALIGN.CENTER, line_spacing=1.30, name="WTopB")
    add_hairline(slide, 2.15, 5.52, 5.04, 5.52, color="CYBER_TEAL", width_pt=1.5, name="WDiv")
    add_textbox(slide, 1.44, 5.88, 4.31, 0.72, text=white_bottom[0], font_size=21.5, bold=True, color="CYBER_TEAL", font_name=FONT_TITLE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name="WBotH")
    add_textbox(slide, 1.48, 6.76, 4.23, 2.45, text=white_bottom[1], font_size=15.5, color="INK_DARK", font_name=FONT_BODY_REG, align=PP_ALIGN.CENTER, line_spacing=1.30, name="WBotB")

    # Card 2: Solid #10B5BF Cyber Teal (exact Slide 6!)
    c2 = add_card(slide, 6.52, 1.45, 4.95, 8.35, fill="CYBER_TEAL", border=None, border_width=0, radius=0.06, name="SplitTealCard")
    add_textbox(slide, 6.84, 1.88, 4.31, 0.72, text=teal_top[0], font_size=21.5, bold=True, color="INK_DARK", font_name=FONT_TITLE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name="TTopH")
    add_textbox(slide, 6.88, 2.74, 4.23, 2.35, text=teal_top[1], font_size=15.5, color="INK_DARK", font_name=FONT_BODY_REG, align=PP_ALIGN.CENTER, line_spacing=1.30, name="TTopB")
    add_hairline(slide, 7.55, 5.52, 10.44, 5.52, color="INK_DARK", width_pt=1.5, name="TDiv")
    add_textbox(slide, 6.84, 5.88, 4.31, 0.72, text=teal_bottom[0], font_size=21.5, bold=True, color="INK_DARK", font_name=FONT_TITLE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name="TBotH")
    add_textbox(slide, 6.88, 6.76, 4.23, 2.45, text=teal_bottom[1], font_size=15.5, color="INK_DARK", font_name=FONT_BODY_REG, align=PP_ALIGN.CENTER, line_spacing=1.30, name="TBotB")

    # Right bold white title floating directly on pure #000000 black
    max_line_len = max(len(right_title_line1), len(right_title_line2))
    rt_size = 52.0 if max_line_len >= 11 else 62.0
    rt = add_textbox(
        slide, 11.85, 3.15, 7.05, 2.55,
        text=f"{right_title_line1}\n{right_title_line2}",
        font_size=rt_size,
        bold=True,
        color="WHITE",
        font_name=FONT_DISPLAY,
        align=PP_ALIGN.RIGHT,
        line_spacing=1.08,
        name="SplitRightTitle",
    )
    rs = add_textbox(
        slide, 12.25, 6.18, 6.65, 2.45,
        text=right_summary,
        font_size=17.0,
        color="TEXT_SOFT",
        font_name=FONT_BODY,
        align=PP_ALIGN.RIGHT,
        line_spacing=1.35,
        name="SplitRightSub",
    )

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.fly_in(c1, direction="bottom", trigger="on_load", duration_ms=340)
    anim.fly_in(c2, direction="bottom", trigger="with_previous", duration_ms=340, delay_ms=110)
    anim.type_fade(rt, trigger="with_previous", duration_ms=220, delay_ms=140, letter_pct=14000)
    anim.fade_in(rs, trigger="with_previous", duration_ms=320, delay_ms=380)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L07 — Pure Black Code / Formula Terminal + Right Open Hairline Insights
# ---------------------------------------------------------------------------
def L07_code_formula(
    prs,
    title_white: str,
    title_teal: str,
    code_title: str,
    code_lines: Sequence[str],
    insights: Sequence[Tuple[str, str]],
    part_tag: str = "",
    subtitle: str = "",
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_left",
):
    """Left sleek #0B0F14 monospace terminal framed in #10B5BF + Right open-black hairline insights (NO boxes!)."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    hdr = add_template_header(slide, title_white, title_teal, part_tag=part_tag, subtitle=subtitle)
    add_footer(slide, right_text=footer_right)

    term = add_card(
        slide, MARGIN_X, 2.22, 10.65, 7.80,
        fill="SURFACE_DARK",
        border="CYBER_TEAL",
        border_width=1.5,
        radius=0.04,
        name="CodeTerm",
    )
    add_textbox(
        slide, MARGIN_X + 0.34, 2.46, 9.95, 0.42,
        text=code_title,
        font_size=14.5,
        bold=True,
        color="CYBER_TEAL",
        font_name=FONT_CODE,
        name="CodeTermTitle",
    )
    add_hairline(slide, MARGIN_X + 0.34, 2.98, MARGIN_X + 10.30, 2.98, color="SURFACE_EDGE", width_pt=1.0, name="CodeTermRule")

    tb = slide.shapes.add_textbox(Inches(MARGIN_X + 0.34), Inches(3.18), Inches(9.95), Inches(6.60))
    tb.name = "CodeTermBody"
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for idx, line in enumerate(code_lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.line_spacing = 1.32
        p.space_after = Pt(4)
        r = p.add_run()
        r.text = line
        r.font.name = FONT_CODE
        r.font.size = Pt(16.0)
        st = line.strip()
        if st.startswith("//") or st.startswith("#"):
            r.font.color.rgb = rgb("MUTED_GRAY")
            r.font.italic = True
        elif any(st.startswith(kw) for kw in ("PHASE", "BASE", "RECURSIVE", "STEP", "RESULT", "INPUT", "OUTPUT")):
            r.font.color.rgb = rgb("NEON_CYAN")
            r.font.bold = True
        else:
            r.font.color.rgb = rgb("WHITE")

    # Right open-black insights separated by crisp #10B5BF hairlines (true to Template Slide 5!)
    ins_shapes = []
    n_ins = len(insights)
    slot_h = 7.80 / max(1, n_ins)
    rx = MARGIN_X + 11.25
    rw = 17.80 - 11.25
    for idx, (ih, ib) in enumerate(insights):
        y = 2.25 + idx * slot_h
        h_tb = add_textbox(slide, rx, y, rw, 0.56, text=ih, font_size=23.0, bold=True, color="WHITE", font_name=FONT_TITLE, name=f"InsH_{idx+1}")
        ln = add_hairline(slide, rx, y + 0.64, rx + rw, y + 0.64, color="CYBER_TEAL", width_pt=1.5, name=f"InsL_{idx+1}")
        b_tb = add_textbox(slide, rx, y + 0.80, rw, slot_h - 0.95, text=ib, font_size=16.5, color="TEXT_SOFT", font_name=FONT_BODY, line_spacing=1.30, name=f"InsB_{idx+1}")
        ins_shapes.extend([h_tb, ln, b_tb])

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.fly_in(term, direction="left", trigger="with_previous", duration_ms=340, delay_ms=120)
    anim.wave(ins_shapes, effect="fade", duration_ms=260, step_ms=42, start_delay_ms=220)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L08 — Exact Template Slide 8 (`KEY COMPONENTS` — Gear Left + White/Black/Teal Triad + Bottom Title)
# ---------------------------------------------------------------------------
def L08_triad_cards(
    prs,
    bottom_title: str,
    bottom_summary: str,
    cards_data: Sequence[Tuple[str, str]],
    part_tag: str = "",
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_left",
):
    """Exact Template Slide 8: 3D Chrome Gear bottom-left + 3 contrast cards (White, Black-Outlined, Teal) + Bold title bottom-right."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    gear = add_motif(slide, "chrome_gear", left=0.45, top=4.75, width=4.35, opacity=0.82, obj_name="TriadGear")
    add_motif(slide, "wave_vortex", left=-1.8, top=-1.5, width=7.5, opacity=0.25, obj_name="TriadVortexSVG")
    add_minimal_part_tag(slide, part_tag)
    add_footer(slide, right_text=footer_right)

    # Exact Slide 8 card triad across top-right (x=5.0 .. 18.9)
    specs = [
        ("LIGHT_CARD", None, 0.0, "CYBER_TEAL", "INK_DARK"),
        ("OBSIDIAN", "CYBER_TEAL", 1.8, "WHITE", "TEXT_SOFT"),
        ("CYBER_TEAL", None, 0.0, "INK_DARK", "INK_DARK"),
    ]
    cw = 4.35
    gap = 0.42
    start_x = 5.05
    card_shapes = []

    for idx, (head, body) in enumerate(cards_data[:3]):
        fill_c, bord_c, bw, hc, bc = specs[idx]
        x = start_x + idx * (cw + gap)
        card = add_card(slide, x, 1.50, cw, 5.15, fill=fill_c, border=bord_c, border_width=bw, radius=0.07, name=f"TriadCard_{idx+1}")
        add_textbox(
            slide, x + 0.30, 1.90, cw - 0.60, 1.15,
            text=head,
            font_size=24.0,
            bold=True,
            color=hc,
            font_name=FONT_TITLE,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.15,
            name=f"TriadHead_{idx+1}",
        )
        add_textbox(
            slide, x + 0.32, 3.20, cw - 0.64, 3.15,
            text=body,
            font_size=16.0,
            color=bc,
            font_name=FONT_BODY_REG if fill_c != "OBSIDIAN" else FONT_BODY,
            align=PP_ALIGN.CENTER,
            line_spacing=1.32,
            name=f"TriadBody_{idx+1}",
        )
        card_shapes.append(card)

    bt = add_textbox(
        slide, 5.6, 7.25, 13.30, 1.25,
        text=bottom_title.upper(),
        font_size=64.0,
        bold=True,
        color="WHITE",
        font_name=FONT_DISPLAY,
        align=PP_ALIGN.RIGHT,
        name="TriadBottomTitle",
    )
    bs = add_textbox(
        slide, 7.2, 8.65, 11.70, 1.35,
        text=bottom_summary,
        font_size=17.0,
        color="TEXT_SOFT",
        font_name=FONT_BODY,
        align=PP_ALIGN.RIGHT,
        line_spacing=1.32,
        name="TriadBottomSub",
    )

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.zoom_in(gear, trigger="on_load", duration_ms=360)
    anim.wave(card_shapes, effect="fly_bottom", duration_ms=320, step_ms=95, start_delay_ms=90)
    anim.type_fade(bt, trigger="with_previous", duration_ms=220, delay_ms=220, letter_pct=15000)
    anim.fade_in(bs, trigger="with_previous", duration_ms=300, delay_ms=420)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L09 — Pure Black HLFET DAG Stage + Right Open Hairline Breakdown
# ---------------------------------------------------------------------------
def L09_dag_stage(
    prs,
    title_white: str,
    title_teal: str,
    nodes: Dict[str, dict],
    edges: Sequence[Tuple],
    side_points: Sequence[Tuple[str, str]],
    part_tag: str = "",
    subtitle: str = "",
    show_blevel: bool = True,
    show_labels: bool = False,
    animate_order: Optional[Sequence[str]] = None,
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_left",
):
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    hdr = add_template_header(slide, title_white, title_teal, part_tag=part_tag, subtitle=subtitle)
    add_footer(slide, right_text=footer_right)

    # Subtle pure-black framed DAG canvas (1px #1F2A33 hairline — zero navy fill!)
    stage = add_card(
        slide, MARGIN_X, 2.15, 11.30, 7.95,
        fill="OBSIDIAN",
        border="SURFACE_EDGE",
        border_width=1.2,
        radius=0.04,
        name="DagStageFrame",
    )
    edge_shapes, node_shapes = add_dag_diagram(
        slide, nodes, edges,
        box_left=MARGIN_X + 0.15,
        box_top=2.30,
        box_w=11.00,
        box_h=7.65,
        node_diameter=1.00,
        show_blevel=show_blevel,
        show_labels=show_labels,
    )

    # Right open-black breakdown with crisp #10B5BF hairlines
    rx = MARGIN_X + 11.80
    rw = 17.80 - 11.80
    n_p = len(side_points)
    slot_h = 7.95 / max(1, n_p)
    side_shapes = []
    for idx, (sh, sb) in enumerate(side_points):
        y = 2.20 + idx * slot_h
        h_tb = add_textbox(slide, rx, y, rw, 0.54, text=sh, font_size=21.0, bold=True, color="NEON_CYAN" if idx == 0 else "WHITE", font_name=FONT_TITLE, name=f"DagSideH_{idx+1}")
        ln = add_hairline(slide, rx, y + 0.60, rx + rw, y + 0.60, color="NEON_CYAN" if idx == 0 else "CYBER_TEAL", width_pt=1.5, name=f"DagSideL_{idx+1}")
        b_tb = add_textbox(slide, rx, y + 0.74, rw, slot_h - 0.88, text=sb, font_size=15.5, color="TEXT_SOFT", font_name=FONT_BODY, line_spacing=1.28, name=f"DagSideB_{idx+1}")
        side_shapes.extend([h_tb, ln, b_tb])

    ordered_nodes = [node_shapes[nid] for nid in animate_order if nid in node_shapes] if animate_order else list(node_shapes.values())

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.fade_in(stage, trigger="with_previous", duration_ms=240, delay_ms=60)
    anim.wave(ordered_nodes, effect="zoom", duration_ms=240, step_ms=65, start_delay_ms=140)
    anim.wave(edge_shapes, effect="fade", duration_ms=200, step_ms=25, start_delay_ms=320)
    anim.wave(side_shapes, effect="fade", duration_ms=240, step_ms=40, start_delay_ms=380)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L10 — Pure Black Animated HLFET Gantt Chart + Open Bottom KPI Strip
# ---------------------------------------------------------------------------
def L10_gantt_stage(
    prs,
    title_white: str,
    title_teal: str,
    num_procs: int,
    makespan: int,
    bars: Sequence[Tuple[str, int, float, float, str]],
    kpis: Sequence[Tuple[str, str]],
    part_tag: str = "",
    subtitle: str = "",
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_left",
):
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    hdr = add_template_header(slide, title_white, title_teal, part_tag=part_tag, subtitle=subtitle)
    add_footer(slide, right_text=footer_right)

    # Clean minimal legend pills
    add_pill(slide, 13.00, 1.50, 2.75, 0.38, "■ Critical Path", fill="LIGHT_CARD", border=None, text_color="INK_DARK", font_size=12.0, name="LegCrit")
    add_pill(slide, 16.00, 1.50, 2.90, 0.38, "■ Parallel Tasks", fill="CYBER_TEAL", border=None, text_color="INK_DARK", font_size=12.0, name="LegPar")

    _, bar_shapes = add_gantt_chart(
        slide, num_procs, makespan, bars,
        left=MARGIN_X,
        top=2.22,
        width=17.80,
        height=5.45,
    )

    # Bottom open-black KPI strip (exact Slide 2 number + hairline style — zero bulky boxes!)
    kpi_shapes = []
    n_k = len(kpis)
    gap = 0.55
    kw = (17.80 - gap * (n_k - 1)) / max(1, n_k)
    for idx, (val, lbl) in enumerate(kpis):
        x = MARGIN_X + idx * (kw + gap)
        v_tb = add_textbox(
            slide, x, 8.10, kw, 0.96,
            text=val,
            font_size=48.0,
            bold=True,
            color="NEON_CYAN" if idx in (0, n_k - 1) else "CYBER_TEAL",
            font_name=FONT_DISPLAY,
            align=PP_ALIGN.LEFT,
            name=f"GanttKpiV_{idx+1}",
        )
        ln = add_hairline(slide, x, 9.15, x + kw, 9.15, color="CYBER_TEAL", width_pt=1.5, name=f"GanttKpiL_{idx+1}")
        l_tb = add_textbox(
            slide, x, 9.30, kw, 0.72,
            text=lbl,
            font_size=15.0,
            color="WHITE",
            font_name=FONT_BODY,
            align=PP_ALIGN.LEFT,
            name=f"GanttKpiLbl_{idx+1}",
        )
        kpi_shapes.extend([v_tb, ln, l_tb])

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.wave(bar_shapes, effect="wipe_right", duration_ms=280, step_ms=85, start_delay_ms=140)
    anim.wave(kpi_shapes, effect="fade", duration_ms=260, step_ms=35, start_delay_ms=480)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L11 — Exact Template Slide 11 (`STATISTICS` — Crisp White Card Left + Black Native Chart Right)
# ---------------------------------------------------------------------------
def L11_white_card_chart(
    prs,
    card_title: str,
    card_sections: Sequence[Tuple[str, str]],
    categories: Sequence[str],
    series_list: Sequence[Tuple[str, Sequence[float]]],
    chart_title: str = "",
    chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED,
    part_tag: str = "",
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_left",
):
    """Exact Template Slide 11: Chrome Sphere peeking from edges + #F0F0F0 white card left + chart on pure black right."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    add_motif(slide, "chrome_sphere", left=-2.8, top=6.6, width=6.2, opacity=0.48, obj_name="StatSphereBL")
    add_motif(slide, "chrome_sphere", left=17.8, top=7.4, width=3.4, opacity=0.45, obj_name="StatSphereBR")
    add_minimal_part_tag(slide, part_tag)
    add_footer(slide, right_text=footer_right)

    # Left crisp #F0F0F0 white rounded card (exact Slide 11!)
    wcard = add_card(slide, 1.12, 1.25, 7.65, 8.75, fill="LIGHT_CARD", border=None, border_width=0, radius=0.05, name="StatWhiteCard")
    add_textbox(
        slide, 1.55, 1.72, 6.80, 1.10,
        text=card_title.upper(),
        font_size=48.0,
        bold=True,
        color="INK_DARK",
        font_name=FONT_DISPLAY,
        align=PP_ALIGN.CENTER,
        name="StatCardTitle",
    )
    n_s = len(card_sections)
    sec_h = 6.20 / max(1, n_s)
    for idx, (sh, sb) in enumerate(card_sections):
        sy = 3.15 + idx * sec_h
        add_textbox(slide, 1.65, sy, 6.60, 0.56, text=sh, font_size=23.0, bold=True, color="CYBER_TEAL", font_name=FONT_TITLE, align=PP_ALIGN.CENTER, name=f"StatSecH_{idx+1}")
        add_textbox(slide, 1.65, sy + 0.60, 6.60, sec_h - 0.72, text=sb, font_size=15.5, color="INK_DARK", font_name=FONT_BODY_REG, align=PP_ALIGN.CENTER, line_spacing=1.28, name=f"StatSecB_{idx+1}")

    if chart_title:
        add_textbox(
            slide, 9.35, 1.35, 9.55, 0.55,
            text=chart_title.upper(),
            font_size=20.0,
            bold=True,
            color="CYBER_TEAL",
            font_name=FONT_TITLE,
            align=PP_ALIGN.LEFT,
            name="StatChartTitle",
        )

    chart_data = CategoryChartData()
    chart_data.categories = list(categories)
    for s_name, vals in series_list:
        chart_data.add_series(s_name, vals)

    chart_shape = slide.shapes.add_chart(
        chart_type, Inches(9.20), Inches(2.05), Inches(9.75), Inches(7.90), chart_data
    )
    chart_shape.name = "TemplateNativeChart"
    chart = chart_shape.chart
    chart.has_legend = len(series_list) > 1
    if chart.has_legend:
        chart.legend.include_in_layout = False
        chart.legend.font.name = FONT_TITLE
        chart.legend.font.size = Pt(13.5)
        chart.legend.font.color.rgb = rgb("WHITE")

    palette = ["CYBER_TEAL", "SIGNAL_CORAL", "LIGHT_CARD", "NEON_CYAN"]
    for idx, ser in enumerate(chart.series):
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = rgb(palette[idx % len(palette)])
        ser.has_data_labels = True
        dl = ser.data_labels
        dl.font.name = FONT_CODE
        dl.font.size = Pt(12.5)
        dl.font.bold = True
        dl.font.color.rgb = rgb("WHITE")
        if chart_type in (XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.BAR_CLUSTERED):
            dl.position = XL_LABEL_POSITION.OUTSIDE_END

    try:
        cat_ax = chart.category_axis
        cat_ax.tick_labels.font.name = FONT_TITLE
        cat_ax.tick_labels.font.size = Pt(14.5)
        cat_ax.tick_labels.font.color.rgb = rgb("WHITE")
        cat_ax.has_major_gridlines = False

        val_ax = chart.value_axis
        val_ax.tick_labels.font.name = FONT_CODE
        val_ax.tick_labels.font.size = Pt(12.5)
        val_ax.tick_labels.font.color.rgb = rgb("MUTED_GRAY")
        val_ax.major_gridlines.format.line.color.rgb = rgb("SURFACE_EDGE")
    except Exception:
        pass

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.fly_in(wcard, direction="left", trigger="on_load", duration_ms=340)
    anim.fade_in(chart_shape, trigger="with_previous", duration_ms=380, delay_ms=180)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L12 — Monochrome + Cyber Teal Native Comparison / Trace Table on Pure Black
# ---------------------------------------------------------------------------
def L12_comparison_table(
    prs,
    title_white: str,
    title_teal: str,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    highlight_row: Optional[int] = 0,
    col_widths: Optional[Sequence[float]] = None,
    part_tag: str = "",
    subtitle: str = "",
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_left",
):
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    hdr = add_template_header(slide, title_white, title_teal, part_tag=part_tag, subtitle=subtitle)
    add_footer(slide, right_text=footer_right)

    n_rows = len(rows) + 1
    n_cols = len(headers)
    tbl_w = 17.80
    row_h = min(1.18, 7.80 / n_rows)
    tbl_h = row_h * n_rows
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(MARGIN_X), Inches(2.22), Inches(tbl_w), Inches(tbl_h))
    shape.name = "CleanTable"
    table = shape.table

    if col_widths:
        for i, w in enumerate(col_widths):
            table.columns[i].width = Inches(w)
    else:
        for i in range(n_cols):
            table.columns[i].width = Inches(tbl_w / n_cols)

    font_sz = 14.0 if n_rows >= 9 else 16.0

    def _cell(cell, txt: str, fill_c: str, txt_c: str, bold: bool, sz: float, align=PP_ALIGN.CENTER):
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.14)
        cell.margin_right = Inches(0.12)
        cell.margin_top = Inches(0.05)
        cell.margin_bottom = Inches(0.05)
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(fill_c)
        tcPr = cell._tc.get_or_add_tcPr()
        for side in ("lnL", "lnR", "lnT", "lnB"):
            old = tcPr.find(qn(f"a:{side}"))
            if old is not None:
                tcPr.remove(old)
            b_hex = "1F2A33" if side == "lnB" else "000000"
            ln = etree.fromstring(
                f'<a:{side} {nsdecls("a")} w="12700"><a:solidFill><a:srgbClr val="{b_hex}"/></a:solidFill></a:{side}>'
            )
            tcPr.append(ln)
        p = cell.text_frame.paragraphs[0]
        p.alignment = align
        r = p.add_run()
        r.text = txt
        r.font.name = FONT_TITLE if bold else FONT_BODY_REG
        r.font.size = Pt(sz)
        r.font.bold = bold
        r.font.color.rgb = rgb(txt_c)

    for c_idx, h_txt in enumerate(headers):
        _cell(table.cell(0, c_idx), h_txt, "CYBER_TEAL", "INK_DARK", True, font_sz + 0.5, PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER)

    for r_idx, r_data in enumerate(rows):
        is_hl = (highlight_row is not None and r_idx == highlight_row)
        bg = "LIGHT_CARD" if is_hl else ("OBSIDIAN" if r_idx % 2 == 0 else "SURFACE_DARK")
        for c_idx, val in enumerate(r_data):
            tc = "INK_DARK" if is_hl else ("CYBER_TEAL" if c_idx == 0 else "WHITE")
            _cell(
                table.cell(r_idx + 1, c_idx),
                val,
                bg,
                tc,
                bold=(is_hl or c_idx == 0),
                sz=font_sz,
                align=PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER,
            )

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.fly_in(shape, direction="bottom", trigger="with_previous", duration_ms=360, delay_ms=160)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L13 — Exact Template Slide 10 (`MARKET RESEARCH` — Huge Left Title + 3 Overlapping Metric Rings!)
# ---------------------------------------------------------------------------
def L13_metric_rings(
    prs,
    title_line1: str,
    title_line2: str,
    description: str,
    rings: Sequence[Tuple[str, str, str]],
    bottom_notes: Sequence[str],
    part_tag: str = "",
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_left",
):
    """Exact Template Slide 10: Huge left white title + 3 bold circular metric rings on right (`(big_val, label, border_col)`)."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    add_motif(slide, "wave_vortex", left=10.5, top=-2.2, width=11.0, opacity=0.25, obj_name="RingsVortexSVG")
    add_minimal_part_tag(slide, part_tag)
    add_footer(slide, right_text=footer_right)

    lt = add_textbox(
        slide, MARGIN_X, 1.95, 7.6, 2.35,
        text=f"{title_line1}\n{title_line2}",
        font_size=64.0,
        bold=True,
        color="WHITE",
        font_name=FONT_DISPLAY,
        line_spacing=1.04,
        name="RingsTitle",
    )
    ld = add_textbox(
        slide, MARGIN_X, 4.65, 7.1, 2.25,
        text=description,
        font_size=17.5,
        color="TEXT_SOFT",
        font_name=FONT_BODY,
        line_spacing=1.35,
        name="RingsDesc",
    )

    # Bottom mini formulas on pure black
    ln = add_hairline(slide, MARGIN_X, 7.35, 7.8, 7.35, color="CYBER_TEAL", width_pt=1.5, name="RingsRule")
    nb = add_textbox(
        slide, MARGIN_X, 7.60, 7.2, 2.35,
        text="\n".join(bottom_notes),
        font_size=15.0,
        color="CYBER_TEAL",
        font_name=FONT_CODE,
        line_spacing=1.55,
        name="RingsFormulas",
    )

    # 3 crisp overlapping rings matching Template Slide 10 geometry
    ring_pos = [
        (13.65, 3.35, 3.65),  # Top center ring
        (11.65, 6.75, 3.65),  # Bottom left ring
        (15.75, 6.45, 3.65),  # Bottom right ring
    ]
    ring_shapes = []
    for idx, (val, lbl, b_col) in enumerate(rings[:3]):
        cx, cy, diam = ring_pos[idx]
        ring = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - diam / 2.0), Inches(cy - diam / 2.0), Inches(diam), Inches(diam))
        ring.name = f"MetricRing_{idx+1}"
        set_shape_fill(ring, "OBSIDIAN", alpha_pct=88.0)
        set_shape_border(ring, b_col, width_pt=14.0, alpha_pct=96.0)
        tf = ring.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = Inches(0.25)
        p1 = tf.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        r1 = p1.add_run()
        r1.text = val
        r1.font.name = FONT_DISPLAY
        r1.font.size = Pt(46.0)
        r1.font.bold = True
        r1.font.color.rgb = rgb("WHITE")
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = lbl
        r2.font.name = FONT_BODY
        r2.font.size = Pt(16.5)
        r2.font.color.rgb = rgb(b_col if b_col != "LIGHT_CARD" else "TEXT_SOFT")
        ring_shapes.append(ring)

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.type_fade(lt, trigger="on_load", duration_ms=220, letter_pct=14000)
    anim.fade_in(ld, trigger="with_previous", duration_ms=300, delay_ms=160)
    anim.wipe_in(ln, direction="right", trigger="with_previous", duration_ms=300, delay_ms=240)
    anim.fade_in(nb, trigger="with_previous", duration_ms=300, delay_ms=320)
    anim.wave(ring_shapes, effect="zoom", duration_ms=320, step_ms=100, start_delay_ms=160)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L14 — Exact Template Slide 14 (`OUR HISTORY` — Dramatic 3D Visual Left + Bold Editorial Right)
# ---------------------------------------------------------------------------
def L14_spotlight(
    prs,
    kicker: str,
    title_line1: str,
    title_line2: str,
    body_paragraphs: Sequence[str],
    motif_name: str = "chrome_sphere",
    part_tag: str = "",
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_left",
):
    """Exact Template Slide 14: Dot cone + large 3D chrome motif on left, bold editorial copy right-aligned on pure black."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    add_motif(slide, "dot_cone", left=-1.4, top=1.4, width=9.2, opacity=0.34, obj_name="SpotConeSVG")
    hero_art = add_motif(slide, motif_name, left=0.85, top=1.65, width=6.65, opacity=0.84, obj_name="SpotHeroArt")
    add_minimal_part_tag(slide, part_tag)
    add_footer(slide, right_text=footer_right)

    kk = add_textbox(
        slide, 8.2, 1.85, 10.70, 0.44,
        text=kicker.upper(),
        font_size=14.5,
        bold=True,
        color="CYBER_TEAL",
        font_name=FONT_TITLE,
        align=PP_ALIGN.RIGHT,
        char_spacing=320,
        name="SpotKicker",
    )
    ht = add_textbox(
        slide, 8.0, 2.45, 10.90, 2.50,
        text=f"{title_line1}\n{title_line2}",
        font_size=64.0,
        bold=True,
        color="WHITE",
        font_name=FONT_DISPLAY,
        align=PP_ALIGN.RIGHT,
        line_spacing=1.05,
        name="SpotTitle",
    )
    ln = add_hairline(slide, 11.4, 5.20, 18.90, 5.20, color="CYBER_TEAL", width_pt=1.8, name="SpotRule")

    body_shapes = []
    for idx, para in enumerate(body_paragraphs):
        pb = add_textbox(
            slide, 8.6, 5.55 + idx * 1.48, 10.30, 1.35,
            text=para,
            font_size=18.5,
            color="WHITE" if idx == 0 else "TEXT_SOFT",
            font_name=FONT_BODY_REG if idx == 0 else FONT_BODY,
            align=PP_ALIGN.RIGHT,
            line_spacing=1.32,
            name=f"SpotBody_{idx+1}",
        )
        body_shapes.append(pb)

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.zoom_in(hero_art, trigger="on_load", duration_ms=380)
    anim.fade_in(kk, trigger="with_previous", duration_ms=260, delay_ms=60)
    anim.type_fade(ht, trigger="with_previous", duration_ms=220, delay_ms=120, letter_pct=16000)
    anim.wipe_in(ln, direction="left", trigger="with_previous", duration_ms=300, delay_ms=280)
    anim.wave(body_shapes, effect="fade", duration_ms=280, step_ms=90, start_delay_ms=340)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L15 — Exact Template Slide 15 (`STATEMENT / QUOTE` + Optional References)
# ---------------------------------------------------------------------------
def L15_big_statement(
    prs,
    statement: str,
    attribution: str,
    references: Optional[Sequence[str]] = None,
    part_tag: str = "",
    transition: str = "cover_up",
):
    """Exact Template Slide 15: Massive centered uppercase statement on pure black + teal attribution."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    add_motif(slide, "wave_mesh", left=-0.6, top=-1.8, width=21.2, opacity=0.32, obj_name="StmtWaveSVG")
    add_minimal_part_tag(slide, part_tag)

    st_tb = add_textbox(
        slide, 1.8, 1.75, 16.4, 4.35,
        text=statement.upper(),
        font_size=50.0,
        bold=True,
        color="WHITE",
        font_name=FONT_DISPLAY,
        align=PP_ALIGN.CENTER,
        valign=MSO_ANCHOR.MIDDLE,
        line_spacing=1.18,
        name="BigStatement",
    )
    at_tb = add_textbox(
        slide, 2.5, 6.28, 15.0, 0.55,
        text=attribution,
        font_size=19.0,
        bold=True,
        color="CYBER_TEAL",
        font_name=FONT_BODY_REG,
        align=PP_ALIGN.CENTER,
        name="BigAttrib",
    )

    ref_shapes = []
    if references:
        ln = add_hairline(slide, 2.2, 7.45, 17.8, 7.45, color="SURFACE_EDGE", width_pt=1.0, name="RefRule")
        r_hdr = add_textbox(slide, 2.2, 7.68, 15.6, 0.38, text="ACADEMIC REFERENCES", font_size=12.0, bold=True, color="CYBER_TEAL", font_name=FONT_TITLE, char_spacing=260, name="RefHdr")
        r_body = add_textbox(
            slide, 2.2, 8.12, 15.6, 2.40,
            text="\n".join(f"[{i+1}]  {r}" for i, r in enumerate(references)),
            font_size=13.5,
            color="TEXT_SOFT",
            font_name=FONT_BODY,
            line_spacing=1.42,
            name="RefBody",
        )
        ref_shapes = [ln, r_hdr, r_body]

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.word_fade(st_tb, trigger="on_load", duration_ms=240, word_pct=18000)
    anim.fade_in(at_tb, trigger="with_previous", duration_ms=300, delay_ms=420)
    anim.wave(ref_shapes, effect="fade", duration_ms=260, step_ms=70, start_delay_ms=520)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L16 — Exact Template Slide 16 (`OUR PROCESS` — Wave Ribbon + Crisp White Line + Dots, NO BOXES!)
# ---------------------------------------------------------------------------
def L16_process_rail(
    prs,
    title_line1: str,
    title_line2: str,
    steps: Sequence[Tuple[str, str]],
    part_tag: str = "",
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_left",
):
    """Exact Template Slide 16: Wave ribbon top-right + huge left title + crisp white rail & teal dots (ZERO boxes!)."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    add_motif(slide, "wave_ribbon", left=8.5, top=-2.6, width=13.5, opacity=0.42, obj_name="ProcessWaveRibbonSVG")
    add_minimal_part_tag(slide, part_tag)
    add_footer(slide, right_text=footer_right)

    ht = add_textbox(
        slide, MARGIN_X, 1.35, 10.2, 2.50,
        text=f"{title_line1}\n{title_line2}",
        font_size=68.0,
        bold=True,
        color="WHITE",
        font_name=FONT_DISPLAY,
        line_spacing=1.04,
        name="ProcTitle",
    )

    rail_y = 5.45
    rail = add_hairline(slide, MARGIN_X + 0.15, rail_y, 20.0 - MARGIN_X - 0.15, rail_y, color="WHITE", width_pt=1.6, name="ProcRail")

    n = min(5, len(steps))
    gap = 0.45
    cw = (17.80 - gap * (n - 1)) / n
    step_shapes = []
    for idx, (s_head, s_body) in enumerate(steps[:n]):
        x = MARGIN_X + idx * (cw + gap)
        dot = add_circle_node(
            slide, x + 0.18, rail_y, 0.30,
            title="",
            fill="CYBER_TEAL" if idx < n - 1 else "NEON_CYAN",
            border="WHITE",
            border_width=1.5,
            name=f"ProcDot_{idx+1}",
        )
        sh = add_textbox(
            slide, x, rail_y + 0.42, cw, 0.92,
            text=s_head,
            font_size=24.0,
            bold=True,
            color="CYBER_TEAL" if idx < n - 1 else "NEON_CYAN",
            font_name=FONT_TITLE,
            line_spacing=1.15,
            name=f"ProcHead_{idx+1}",
        )
        sb = add_textbox(
            slide, x, rail_y + 1.48, cw, 2.85,
            text=s_body,
            font_size=16.0,
            color="WHITE",
            font_name=FONT_BODY,
            line_spacing=1.34,
            name=f"ProcBody_{idx+1}",
        )
        step_shapes.extend([dot, sh, sb])

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.type_fade(ht, trigger="on_load", duration_ms=220, letter_pct=14000)
    anim.wipe_in(rail, direction="right", trigger="with_previous", duration_ms=380, delay_ms=140)
    anim.wave(step_shapes, effect="fade", duration_ms=260, step_ms=48, start_delay_ms=240)
    anim.apply()
    return slide


# ---------------------------------------------------------------------------
# L17 — Exact Template Slide 17 (`GET IN TOUCH` — Stacked Alternating Horizontal Pill Bars!)
# ---------------------------------------------------------------------------
def L17_pill_rows(
    prs,
    title: str,
    subtitle: str,
    rows: Sequence[Tuple[str, str]],
    right_motif: str = "chrome_sphere",
    part_tag: str = "",
    footer_right: str = "GROUP 6  ·  HLFET",
    transition: str = "cover_up",
):
    """Exact Template Slide 17: Bold white title + 4 alternating horizontal pill bars (White / Outlined / Teal / Outlined)."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    art = add_motif(slide, right_motif, left=13.7, top=2.6, width=5.6, opacity=0.78, obj_name="PillRightMotif")
    add_minimal_part_tag(slide, part_tag)
    add_footer(slide, right_text=footer_right)

    t_sz = 44.0 if len(title) > 22 else 54.0
    ht = add_textbox(
        slide, MARGIN_X, 0.96, 13.5, 0.95,
        text=title.upper(),
        font_size=t_sz,
        bold=True,
        color="WHITE",
        font_name=FONT_DISPLAY,
        word_wrap=False,
        name="PillRowsTitle",
    )
    sub = add_textbox(
        slide, MARGIN_X, 1.98, 12.8, 0.50,
        text=subtitle,
        font_size=17.0,
        color="TEXT_SOFT",
        font_name=FONT_BODY,
        name="PillRowsSub",
    )

    bar_styles = [
        ("LIGHT_CARD", None, 0.0, "CYBER_TEAL", "INK_DARK"),
        ("OBSIDIAN", "WHITE", 1.5, "WHITE", "TEXT_SOFT"),
        ("CYBER_TEAL", None, 0.0, "INK_DARK", "INK_DARK"),
        ("OBSIDIAN", "CYBER_TEAL", 1.5, "CYBER_TEAL", "WHITE"),
    ]
    bar_shapes = []
    for idx, (lbl, desc) in enumerate(rows[:4]):
        fill_c, bord_c, bw, lc, dc = bar_styles[idx % 4]
        y = 2.95 + idx * 1.72
        bar = add_card(slide, MARGIN_X, y, 12.0, 1.34, fill=fill_c, border=bord_c, border_width=bw, radius=0.18, name=f"PillRow_{idx+1}")
        add_textbox(
            slide, MARGIN_X + 0.38, y + 0.14, 3.85, 1.06,
            text=lbl,
            font_size=22.0,
            bold=True,
            color=lc,
            font_name=FONT_TITLE,
            valign=MSO_ANCHOR.MIDDLE,
            name=f"PillLbl_{idx+1}",
        )
        add_textbox(
            slide, MARGIN_X + 4.35, y + 0.14, 7.30, 1.06,
            text=desc,
            font_size=16.5,
            color=dc,
            font_name=FONT_BODY_REG if fill_c in ("LIGHT_CARD", "CYBER_TEAL") else FONT_BODY,
            valign=MSO_ANCHOR.MIDDLE,
            line_spacing=1.22,
            name=f"PillDesc_{idx+1}",
        )
        bar_shapes.append(bar)

    anim = SlideAnimator(slide, transition=transition, transition_speed="med")
    anim.type_fade(ht, trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.fade_in(sub, trigger="with_previous", duration_ms=260, delay_ms=120)
    anim.wave(bar_shapes, effect="fly_left", duration_ms=300, step_ms=80, start_delay_ms=180)
    anim.zoom_in(art, trigger="with_previous", duration_ms=380, delay_ms=120)
    anim.apply()
    return slide
