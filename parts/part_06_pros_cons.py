"""Part 06 — Advantages, Disadvantages & Structural Limitations (High-CCR Counterexample).

Owner: Amr Khaled Husseini Mohamed Tawfik
Slides: 3 (Target: 3, Hard Cap: 4)
Mini-DAG #2 verified in AGENTS.md Section 6.3.
"""

from __future__ import annotations

from pptx.enum.text import MSO_ANCHOR

from core.animations import SlideAnimator
from core.layouts import L05_quad_open, L08_triad_cards, add_dag_diagram, add_gantt_chart
from core.theme import (
    FONT_BODY,
    FONT_DISPLAY,
    FONT_TITLE,
    MARGIN_X,
    add_blank_slide,
    add_card,
    add_footer,
    add_hairline,
    add_template_header,
    add_textbox,
)

# Verified Mini-DAG #2 (AGENTS.md Section 6.3 — High-CCR Communication Failure Counterexample)
CCR_NODES = {
    "T1": {"x": 0.50, "y": 0.08, "w": 2, "blevel": 8, "warn": True},
    "T2": {"x": 0.18, "y": 0.50, "w": 2, "blevel": 4, "warn": True},
    "T3": {"x": 0.82, "y": 0.50, "w": 4, "blevel": 6, "critical": False},
    "T4": {"x": 0.50, "y": 0.92, "w": 2, "blevel": 2, "warn": True},
}
CCR_EDGES = [
    ("T1", "T2", 8, True),   # Heavy edge c=8 (split by HLFET!)
    ("T1", "T3", 1, False),  # Cheap edge c=1
    ("T2", "T4", 1, False),  # Cheap edge c=1
    ("T3", "T4", 8, True),   # Heavy edge c=8
]


def _build_high_ccr_proof_slide(prs):
    """Slide 2 (Custom Visual Proof): Mini-DAG #2 — High-CCR Makespan Explosion (9 -> 15, +67%)."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    hdr = add_template_header(
        slide,
        "HIGH-CCR FAILURE:",
        "VISUAL COUNTEREXAMPLE",
        part_tag="PART 06  ·  AMR KHALED",
        subtitle="Ignoring heavy edge c(T1, T2) = 8 forces cross-processor transfer and blows makespan up by +67%",
    )
    add_footer(slide, right_text="PART 06  ·  AMR KHALED")

    dag_frame = add_card(
        slide, MARGIN_X, 2.20, 7.65, 7.85,
        fill="OBSIDIAN", border="SURFACE_EDGE", border_width=1.2, radius=0.04, name="CcrDagFrame"
    )
    edges_sh, nodes_sh = add_dag_diagram(
        slide, CCR_NODES, CCR_EDGES,
        box_left=MARGIN_X + 0.25, box_top=2.45, box_w=7.15, box_h=7.35,
        node_diameter=0.96, show_blevel=True, show_labels=False,
    )

    rx = MARGIN_X + 8.15
    rw = 17.80 - 8.15

    # Top Gantt: HLFET (Comm-Blind) -> Actual Makespan = 15
    h_lbl = add_textbox(
        slide, rx, 2.18, rw, 0.44,
        text="HLFET (IGNORES c_ij)  —  ACTUAL MAKESPAN = 15",
        font_size=16.5, bold=True, color="SIGNAL_CORAL", font_name=FONT_TITLE, name="CcrHlfetLbl"
    )
    hlfet_real = [
        ("T1", 1, 0,  2,  "outline"),
        ("T3", 1, 2,  6,  "outline"),
        ("COMM c=8", 2, 2, 10, "delay"),
        ("T2", 2, 10, 12, "coral"),
        ("T4", 1, 13, 15, "coral"),
    ]
    _, h_bars = add_gantt_chart(
        slide, 2, 15, hlfet_real,
        left=rx, top=2.68, width=rw, height=2.45, tick_step=3, highlight_end_color="SIGNAL_CORAL"
    )

    # Bottom Gantt: Comm-Aware Schedule -> Actual Makespan = 9
    c_lbl = add_textbox(
        slide, rx, 5.45, rw, 0.44,
        text="COMM-AWARE (KEEPS HEAVY PAIRS LOCAL)  —  MAKESPAN = 9",
        font_size=16.5, bold=True, color="NEON_CYAN", font_name=FONT_TITLE, name="CcrOptLbl"
    )
    opt_real = [
        ("T1", 1, 0, 2, "white"),
        ("T2", 1, 2, 4, "white"),
        ("T3", 2, 3, 7, "teal"),
        ("T4", 2, 7, 9, "teal"),
    ]
    _, o_bars = add_gantt_chart(
        slide, 2, 15, opt_real,
        left=rx, top=5.95, width=rw, height=2.45, tick_step=3, highlight_end_color="MUTED_GRAY"
    )

    ln = add_hairline(slide, rx, 8.75, rx + rw, 8.75, color="SIGNAL_CORAL", width_pt=1.6, name="CcrRule")
    big_pen = add_textbox(
        slide, rx, 8.92, 3.4, 1.05,
        text="+67%",
        font_size=48.0, bold=True, color="SIGNAL_CORAL", font_name=FONT_DISPLAY, name="CcrBigPen"
    )
    pen_txt = add_textbox(
        slide, rx + 3.35, 9.02, rw - 3.35, 1.00,
        text="HLFET sees b(T3)=6 > b(T2)=4, keeps T3 on P1, and pushes T2 to P2 — paying the full c(T1,T2)=8 network stall!",
        font_size=15.0, color="WHITE", font_name=FONT_BODY, line_spacing=1.28, valign=MSO_ANCHOR.MIDDLE, name="CcrPenTxt"
    )

    anim = SlideAnimator(slide, transition="cover_left", transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.fade_in(dag_frame, trigger="with_previous", duration_ms=220, delay_ms=60)
    anim.wave(list(nodes_sh.values()), effect="zoom", duration_ms=220, step_ms=60, start_delay_ms=120)
    anim.wave(edges_sh, effect="fade", duration_ms=180, step_ms=30, start_delay_ms=280)
    anim.fade_in(h_lbl, trigger="with_previous", duration_ms=220, delay_ms=260)
    anim.wave(h_bars, effect="wipe_right", duration_ms=240, step_ms=70, start_delay_ms=340)
    anim.fade_in(c_lbl, trigger="with_previous", duration_ms=220, delay_ms=560)
    anim.wave(o_bars, effect="wipe_right", duration_ms=240, step_ms=70, start_delay_ms=640)
    anim.wipe_in(ln, direction="right", trigger="with_previous", duration_ms=260, delay_ms=820)
    anim.zoom_in(big_pen, trigger="with_previous", duration_ms=280, delay_ms=860)
    anim.fade_in(pen_txt, trigger="with_previous", duration_ms=260, delay_ms=900)
    anim.apply()
    return slide


def build_part_06(prs) -> list:
    slides = []

    # Slide 1: Template Slide 5 Open 2x2 Editorial — Genuine Strengths (NO BOXES!)
    s1 = L05_quad_open(
        prs,
        quads=[
            (
                "Ultra-Fast O(V^2)",
                "One bottom-up pass plus a single heap loop gives near-zero compile-time scheduling overhead even for large DAGs.",
                "CYBER_TEAL",
            ),
            (
                "100% Deterministic",
                "Identical input graphs and tie-breaking rules always yield identical, reproducible, verifiable processor schedules.",
                "CYBER_TEAL",
            ),
            (
                "Strong Low-CCR Quality",
                "When communication delay is negligible (shared memory), static b-level routinely reaches optimal or near-optimal SLR.",
                "CYBER_TEAL",
            ),
            (
                "Simple & Lightweight",
                "Under 20 lines of core logic and O(V+E) memory — making HLFET the standard academic baseline for DAG schedulers.",
                "CYBER_TEAL",
            ),
        ],
        center_motif="chrome_bolt",
        part_tag="PART 06  ·  AMR KHALED",
        footer_right="PART 06  ·  AMR KHALED",
        transition="cover_left",
    )
    s1.notes_slide.notes_text_frame.text = (
        "Before criticizing HLFET, we must appreciate its genuine strengths: O(V^2) speed, complete determinism, "
        "minimal code complexity, and optimal makespan under zero or negligible communication cost."
    )
    slides.append(s1)

    # Slide 2: Visual Proof — High-CCR Counterexample (Mini-DAG #2)
    s2 = _build_high_ccr_proof_slide(prs)
    s2.notes_slide.notes_text_frame.text = (
        "Now watch HLFET break on a simple 4-node DAG when Communication-to-Computation Ratio (CCR) is high. "
        "Edges T1->T2 and T3->T4 cost 8 units over the network. Because HLFET ignores communication, it sees b(T3)=6 > b(T2)=4, "
        "keeps T3 on P1, and splits T2 onto P2 — triggering an 8-unit network stall that pushes makespan from 9 to 15 (+67% worse!)."
    )
    slides.append(s2)

    # Slide 3: Template Slide 8 — Gear + Triad Cards (Structural Limitations)
    s3 = L08_triad_cards(
        prs,
        bottom_title="STRUCTURAL LIMITS",
        bottom_summary=(
            "Beyond communication blindness, three architectural assumptions restrict where HLFET can be deployed safely."
        ),
        cards_data=[
            (
                "Homogeneous\nProcessors Only",
                "Assumes every core executes w(n_i) at identical speed — breaks on heterogeneous CPU+GPU or mixed cloud nodes.",
            ),
            (
                "Non-Insertion\nIdle Waste",
                "Assigns strictly after avail[p] without checking earlier idle slots, leaving usable processor gaps unfilled.",
            ),
            (
                "Estimated-Time\nDrift Sensitivity",
                "Relies on offline runtime estimates; cache misses, I/O spikes, or branching skew static schedules at runtime.",
            ),
        ],
        part_tag="PART 06  ·  AMR KHALED",
        footer_right="PART 06  ·  AMR KHALED",
        transition="cover_left",
    )
    s3.notes_slide.notes_text_frame.text = (
        "Alongside high-CCR failures, HLFET assumes homogeneous processors, uses a non-insertion policy that wastes earlier "
        "idle holes, and is fragile when actual runtimes deviate from static estimates. Next, Ali compares HLFET against "
        "the other four course algorithms designed to overcome these exact limits."
    )
    slides.append(s3)

    return slides
