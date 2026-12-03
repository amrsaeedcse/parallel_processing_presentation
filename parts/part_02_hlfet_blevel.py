"""Part 02 — HLFET Core Idea & Static b-level Priority Calculation.

Owner: Amr Abdelazeem Saeed Mohamed (Group 6 & Repo Lead)
Slides: 3 (Target: 3, Hard Cap: 4)
"""

from __future__ import annotations

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from core.animations import SlideAnimator
from core.layouts import L07_code_formula, L14_spotlight, add_dag_diagram, add_gantt_chart
from core.theme import (
    FONT_BODY,
    FONT_CODE,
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

# Verified Mini-DAG #1 (AGENTS.md Section 6.2 — P = 2 Homogeneous Processors)
MINI_NODES = {
    "T1": {"x": 0.50, "y": 0.05, "w": 2, "blevel": 14, "critical": True},
    "T2": {"x": 0.16, "y": 0.36, "w": 3, "blevel": 12, "critical": True},
    "T3": {"x": 0.52, "y": 0.36, "w": 6, "blevel": 8,  "critical": False},
    "T4": {"x": 0.86, "y": 0.36, "w": 5, "blevel": 7,  "critical": False},
    "T5": {"x": 0.16, "y": 0.69, "w": 7, "blevel": 9,  "critical": True},
    "T6": {"x": 0.52, "y": 0.94, "w": 2, "blevel": 2,  "critical": True},
}
MINI_EDGES = [
    ("T1", "T2"), ("T1", "T3"), ("T1", "T4"),
    ("T2", "T5"),
    ("T3", "T6"), ("T4", "T6"), ("T5", "T6"),
]


def _build_visual_proof_slide(prs):
    """Slide 3 (Custom True-to-Template Visual Proof): Mini-DAG #1 — HLFET (15) vs Naive Greedy (19)."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    hdr = add_template_header(
        slide,
        "WHY b-LEVEL WINS:",
        "VISUAL PROOF (P = 2)",
        part_tag="PART 02  ·  AMR ABDELAZEEM",
        subtitle="Mini-DAG #1: Choosing small T2 (w=3, b=12) ahead of heavy T3 (w=6, b=8) cuts makespan by 21%",
    )
    add_footer(slide, right_text="PART 02  ·  AMR ABDELAZEEM")

    # Left: Mini-DAG #1 directly on pure black with thin structural frame
    dag_frame = add_card(
        slide, MARGIN_X, 2.20, 7.65, 7.85,
        fill="OBSIDIAN", border="SURFACE_EDGE", border_width=1.2, radius=0.04, name="MiniDagFrame"
    )
    edges_sh, nodes_sh = add_dag_diagram(
        slide, MINI_NODES, MINI_EDGES,
        box_left=MARGIN_X + 0.12, box_top=2.35, box_w=7.40, box_h=7.55,
        node_diameter=0.88, show_blevel=True, show_labels=False,
    )

    # Right Top: HLFET Schedule (Makespan = 15)
    rx = MARGIN_X + 8.15
    rw = 17.80 - 8.15
    h_lbl = add_textbox(
        slide, rx, 2.18, rw, 0.44,
        text="HLFET (STATIC b-LEVEL)  —  MAKESPAN = 15",
        font_size=16.5, bold=True, color="NEON_CYAN", font_name=FONT_TITLE, name="HlfetLbl"
    )
    hlfet_bars = [
        ("T1", 1, 0,  2,  "white"),
        ("T2", 1, 2,  5,  "white"),
        ("T3", 2, 2,  8,  "teal"),
        ("T5", 1, 5,  12, "white"),
        ("T4", 2, 8,  13, "outline"),
        ("T6", 1, 13, 15, "white"),
    ]
    _, hlfet_bar_sh = add_gantt_chart(
        slide, 2, 19, hlfet_bars,
        left=rx, top=2.68, width=rw, height=2.45, tick_step=5, highlight_end_color="MUTED_GRAY"
    )

    # Right Middle: Naive Longest-Ready-Task-First Schedule (Makespan = 19)
    n_lbl = add_textbox(
        slide, rx, 5.45, rw, 0.44,
        text="NAIVE LONGEST-READY-FIRST  —  MAKESPAN = 19",
        font_size=16.5, bold=True, color="SIGNAL_CORAL", font_name=FONT_TITLE, name="NaiveLbl"
    )
    naive_bars = [
        ("T1", 1, 0,  2,  "outline"),
        ("T3", 1, 2,  8,  "teal"),
        ("T4", 2, 2,  7,  "teal"),
        ("T2", 2, 7,  10, "coral"),
        ("T5", 1, 10, 17, "coral"),
        ("T6", 1, 17, 19, "coral"),
    ]
    _, naive_bar_sh = add_gantt_chart(
        slide, 2, 19, naive_bars,
        left=rx, top=5.95, width=rw, height=2.45, tick_step=5, highlight_end_color="SIGNAL_CORAL"
    )

    # Bottom Right Impact Strip (exact Slide 2 number + hairline aesthetic — zero bulky boxes!)
    ln = add_hairline(slide, rx, 8.75, rx + rw, 8.75, color="CYBER_TEAL", width_pt=1.5, name="ProofRule")
    big_gain = add_textbox(
        slide, rx, 8.92, 3.2, 1.05,
        text="-21%",
        font_size=48.0, bold=True, color="NEON_CYAN", font_name=FONT_DISPLAY, name="ProofBigNum"
    )
    gain_txt = add_textbox(
        slide, rx + 3.15, 9.02, rw - 3.15, 1.00,
        text="Makespan drops from 19 down to 15.\nHLFET unlocks T5(w=7) five units earlier by seeing the hidden chain behind T2.",
        font_size=15.0, color="WHITE", font_name=FONT_BODY, line_spacing=1.28, valign=MSO_ANCHOR.MIDDLE, name="ProofGainTxt"
    )

    anim = SlideAnimator(slide, transition="cover_left", transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.fade_in(dag_frame, trigger="with_previous", duration_ms=220, delay_ms=60)
    anim.wave(list(nodes_sh.values()), effect="zoom", duration_ms=220, step_ms=55, start_delay_ms=120)
    anim.wave(edges_sh, effect="fade", duration_ms=180, step_ms=22, start_delay_ms=280)
    anim.fade_in(h_lbl, trigger="with_previous", duration_ms=220, delay_ms=260)
    anim.wave(hlfet_bar_sh, effect="wipe_right", duration_ms=240, step_ms=65, start_delay_ms=340)
    anim.fade_in(n_lbl, trigger="with_previous", duration_ms=220, delay_ms=560)
    anim.wave(naive_bar_sh, effect="wipe_right", duration_ms=240, step_ms=65, start_delay_ms=640)
    anim.wipe_in(ln, direction="right", trigger="with_previous", duration_ms=260, delay_ms=820)
    anim.zoom_in(big_gain, trigger="with_previous", duration_ms=280, delay_ms=860)
    anim.fade_in(gain_txt, trigger="with_previous", duration_ms=260, delay_ms=900)
    anim.apply()
    return slide


def build_part_02(prs) -> list:
    slides = []

    # Slide 1: Template Slide 14 Spotlight — Introducing HLFET (Adam, Chandy & Dickson, 1974)
    s1 = L14_spotlight(
        prs,
        kicker="ADAM, CHANDY & DICKSON  ·  1974",
        title_line1="HLFET",
        title_line2="CORE IDEA",
        body_paragraphs=[
            "Highest Level First with Estimated Times — the classic critical-path static list scheduler.",
            "Instead of picking the heaviest single ready task, HLFET looks ahead to the exit node and prioritizes whichever task sits on the longest remaining computational chain.",
            "Why 'Estimated Times'? Priorities are computed once offline using known task execution weights w(n_i), completely ignoring inter-processor communication cost (c_ij = 0).",
        ],
        motif_name="chrome_sphere",
        part_tag="PART 02  ·  AMR ABDELAZEEM",
        footer_right="PART 02  ·  AMR ABDELAZEEM",
        transition="cover_left",
    )
    s1.notes_slide.notes_text_frame.text = (
        "Introduced by Adam, Chandy, and Dickson in 1974, HLFET stands for Highest Level First with Estimated Times. "
        "Its key insight is look-ahead prioritization: never judge a task only by its own duration — judge it by "
        "how much work still depends on it down to the exit node."
    )
    slides.append(s1)

    # Slide 2: Formula & Mathematical Properties of Static b-level
    s2 = L07_code_formula(
        prs,
        title_white="STATIC b-LEVEL",
        title_teal="PRIORITY FORMULA",
        code_title="RECURSIVE BOTTOM-LEVEL DEFINITION (c_ij = 0)",
        code_lines=[
            "// Base Case — Exit node(s) with no outgoing edges",
            "BASE CASE:",
            "  b-level(n_exit) = w(n_exit)",
            "",
            "// Recursive Step — Reverse Topological Order (Bottom-Up)",
            "RECURSIVE FORMULA:",
            "  b-level(n_i) = w(n_i) + max { b-level(n_j) }",
            "                          n_j in succ(n_i)",
            "",
            "// Explicit HLFET Simplification",
            "  Communication edge weight c(n_i, n_j) is set to 0.",
            "  Priorities are STATIC: computed once, never updated.",
            "",
            "RESULT:",
            "  max_{u in V} b-level(u) == Critical Path Length (T_inf)",
        ],
        insights=[
            (
                "Bottom-Up Evaluation",
                "Start at exit nodes and propagate maximum path sums upward in a single O(V + E) reverse-topological pass.",
            ),
            (
                "Critical-Path Lower Bound",
                "The highest b-level in the DAG equals T_inf — the theoretical minimum makespan even with infinite processors.",
            ),
            (
                "Static vs. Dynamic",
                "Ignoring communication delays makes b-level constant before runtime, eliminating dynamic re-ranking overhead.",
            ),
        ],
        part_tag="PART 02  ·  AMR ABDELAZEEM",
        subtitle="Measuring the longest remaining computation chain from each task to program completion",
        footer_right="PART 02  ·  AMR ABDELAZEEM",
        transition="cover_left",
    )
    s2.notes_slide.notes_text_frame.text = (
        "Mathematically, static b-level is defined recursively from the exit node upward: "
        "b-level of an exit node equals its own execution weight; for any other node, it equals its weight plus "
        "the maximum b-level among its immediate successors. Notice communication cost c_ij is completely excluded."
    )
    slides.append(s2)

    # Slide 3: Visual Proof — Mini-DAG #1 (HLFET 15 vs Naive 19)
    s3 = _build_visual_proof_slide(prs)
    s3.notes_slide.notes_text_frame.text = (
        "Here is visual proof of why b-level outperforms naive greedy scheduling on two processors. "
        "When T1 finishes, a longest-ready-first heuristic sees T3(6) and T4(5) and delays small T2(3), "
        "which pushes T5(7) late and inflates makespan to 19. HLFET sees b(T2)=12 > b(T3)=8, schedules T2 immediately, "
        "and cuts makespan from 19 down to 15 — a 21% improvement. Next, Ahmed turns this math into exact pseudocode."
    )
    slides.append(s3)

    return slides
