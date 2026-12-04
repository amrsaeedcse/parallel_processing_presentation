"""Part 02 — HLFET Core Idea & Static b-level Priority Calculation.

Owner: Amr Abdelazeem Saeed Mohamed (Group 6 & Repo Lead)
Slides: 3 (Target: 3, Hard Cap: 4)
  - Slide 1: HLFET Core Idea — Breaking down the name & look-ahead intuition (crisp, scannable, zero wall of text)
  - Slide 2: Static b-level Formula — Textbook-clean math + live 4-node visual showing WHY max() is used (zero code syntax!)
  - Slide 3: Visual Proof (Mini-DAG #1, Section 6.2) — HLFET (Makespan 15) vs Naive Longest-Ready-First (Makespan 19, -21%)
"""

from __future__ import annotations

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from core.animations import SlideAnimator
from core.layouts import add_dag_diagram, add_gantt_chart
from core.theme import (
    FONT_BODY,
    FONT_BODY_REG,
    FONT_DISPLAY,
    FONT_TITLE,
    MARGIN_X,
    add_blank_slide,
    add_card,
    add_footer,
    add_hairline,
    add_minimal_part_tag,
    add_motif,
    add_pill,
    add_template_header,
    add_textbox,
)

# Tiny 4-node teaching diamond for Slide 2 (shows WHY b-level takes max, not sum!)
DEMO_NODES = {
    "A": {"x": 0.50, "y": 0.08, "w": 2, "blevel": 10, "critical": True},
    "B": {"x": 0.18, "y": 0.50, "w": 4, "blevel": 7,  "critical": False},
    "C": {"x": 0.82, "y": 0.50, "w": 5, "blevel": 8,  "critical": True},
    "D": {"x": 0.50, "y": 0.92, "w": 3, "blevel": 3,  "critical": True},
}
DEMO_EDGES = [
    ("A", "B"), ("A", "C"),
    ("B", "D"), ("C", "D"),
]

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


def _build_slide1_core_idea(prs):
    """Slide 1: Clean, executive breakdown of HLFET (Adam, Chandy & Dickson, 1974)."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    add_motif(slide, "dot_cone", left=-1.4, top=1.3, width=8.8, opacity=0.30, obj_name="P2SpotConeSVG")
    art = add_motif(slide, "chrome_sphere", left=0.75, top=2.45, width=5.95, opacity=0.84, obj_name="P2Sphere")
    add_minimal_part_tag(slide, "PART 02  ·  AMR ABDELAZEEM")
    add_footer(slide, right_text="PART 02  ·  AMR ABDELAZEEM")

    # Clean left-aligned editorial header on right side (far easier to scan than right-aligned prose!)
    rx = 7.75
    rw = 11.15
    kicker = add_textbox(
        slide, rx, 1.25, rw, 0.42,
        text="ADAM, CHANDY & DICKSON  ·  1974",
        font_size=13.5, bold=True, color="CYBER_TEAL", font_name=FONT_TITLE, char_spacing=320, name="P2Kicker"
    )
    title = add_textbox(
        slide, rx, 1.75, rw, 1.20,
        text="HLFET CORE IDEA",
        font_size=62.0, bold=True, color="WHITE", font_name=FONT_DISPLAY, name="P2Title"
    )
    sub = add_textbox(
        slide, rx, 2.98, rw, 0.56,
        text="Highest Level First with Estimated Times — look ahead before you schedule.",
        font_size=19.0, color="TEXT_SOFT", font_name=FONT_BODY, name="P2Sub"
    )

    # 3 crisp open-black pillars separated by clean Cyber Teal hairlines (ZERO paragraphs/orphans!)
    pillars = [
        (
            "01  ·  Highest Level First (Look-Ahead)",
            "Never judge a task by its own runtime alone. Prioritize whichever ready task sits at the top of the longest remaining path to the exit.",
        ),
        (
            "02  ·  With Estimated Times (Static Offline)",
            "All task weights w(i) are known before execution. Priorities are computed once offline and stay fixed throughout scheduling.",
        ),
        (
            "03  ·  Zero Communication & First Free Core",
            "Assumes homogeneous processors with negligible transfer cost (c = 0) and assigns each top-ranked ready task to the earliest idle core.",
        ),
    ]
    p_shapes = []
    for idx, (ph, pb) in enumerate(pillars):
        y = 4.05 + idx * 2.02
        ln = add_hairline(slide, rx, y, rx + rw, y, color="CYBER_TEAL" if idx < 2 else "NEON_CYAN", width_pt=1.5, name=f"P2Rule_{idx+1}")
        h_tb = add_textbox(
            slide, rx, y + 0.16, rw, 0.52,
            text=ph, font_size=22.0, bold=True, color="NEON_CYAN" if idx == 0 else "WHITE", font_name=FONT_TITLE, name=f"P2Head_{idx+1}"
        )
        b_tb = add_textbox(
            slide, rx, y + 0.72, rw, 1.05,
            text=pb, font_size=16.5, color="TEXT_SOFT", font_name=FONT_BODY, line_spacing=1.28, name=f"P2Body_{idx+1}"
        )
        p_shapes.extend([ln, h_tb, b_tb])

    anim = SlideAnimator(slide, transition="cover_left", transition_speed="med")
    anim.zoom_in(art, trigger="on_load", duration_ms=360)
    anim.fade_in(kicker, trigger="with_previous", duration_ms=240, delay_ms=60)
    anim.type_fade(title, trigger="with_previous", duration_ms=220, delay_ms=100, letter_pct=15000)
    anim.fade_in(sub, trigger="with_previous", duration_ms=280, delay_ms=260)
    anim.wave(p_shapes, effect="fade", duration_ms=260, step_ms=50, start_delay_ms=300)
    anim.apply()
    return slide


def _build_slide2_blevel_formula(prs):
    """Slide 2: Crisp Textbook Formula Card (ZERO code syntax!) + Live 4-Node Visual Explanation."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    hdr = add_template_header(
        slide,
        "STATIC b-LEVEL",
        "PRIORITY METRIC",
        part_tag="PART 02  ·  AMR ABDELAZEEM",
        subtitle="Bottom-up longest computation path from each task to the exit node (ignoring communication cost)",
    )
    add_footer(slide, right_text="PART 02  ·  AMR ABDELAZEEM")

    # Left: Crisp #F0F0F0 Off-White Textbook Math Card (matching Template Slide 11 — ZERO code box!)
    card = add_card(
        slide, MARGIN_X, 2.22, 9.65, 7.80,
        fill="LIGHT_CARD", border=None, border_width=0, radius=0.05, name="FormulaWhiteCard"
    )

    add_textbox(
        slide, MARGIN_X + 0.48, 2.62, 8.70, 0.46,
        text="1. EXIT TASK  (NO SUCCESSORS)",
        font_size=14.0, bold=True, color="CYBER_TEAL", font_name=FONT_TITLE, char_spacing=180, name="FmlLbl1"
    )
    add_textbox(
        slide, MARGIN_X + 0.48, 3.12, 8.70, 0.72,
        text="b-level(exit)  =  w(exit)",
        font_size=30.0, bold=True, color="INK_DARK", font_name=FONT_DISPLAY, name="FmlEq1"
    )
    add_hairline(slide, MARGIN_X + 0.48, 4.02, MARGIN_X + 9.15, 4.02, color="CYBER_TEAL", width_pt=1.5, name="FmlDiv1")

    add_textbox(
        slide, MARGIN_X + 0.48, 4.30, 8.70, 0.46,
        text="2. ANY OTHER TASK  (COMPUTED BOTTOM-UP)",
        font_size=14.0, bold=True, color="CYBER_TEAL", font_name=FONT_TITLE, char_spacing=180, name="FmlLbl2"
    )
    add_textbox(
        slide, MARGIN_X + 0.48, 4.82, 8.70, 0.85,
        text="b-level(i)  =  w(i)  +  max  b-level(j)",
        font_size=30.0, bold=True, color="INK_DARK", font_name=FONT_DISPLAY, name="FmlEq2"
    )
    add_textbox(
        slide, MARGIN_X + 0.48, 5.62, 8.70, 0.46,
        text="for every direct successor  j  of task  i",
        font_size=16.0, italic=True, color="CYBER_TEAL", font_name=FONT_BODY_REG, name="FmlSub2"
    )
    add_hairline(slide, MARGIN_X + 0.48, 6.28, MARGIN_X + 9.15, 6.28, color="CYBER_TEAL", width_pt=1.5, name="FmlDiv2")

    # Plain-English meaning of every symbol
    legend = [
        ("w(i)", "Estimated execution time of task i"),
        ("max", "Pick the longest branch — parallel branches run concurrently, not summed!"),
        ("Static", "Communication cost is ignored (c = 0), so b-level is computed once offline."),
        ("Max b-level", "Equals Critical Path Length (T∞) — the theoretical fastest makespan."),
    ]
    for idx, (sym, desc) in enumerate(legend):
        ly = 6.56 + idx * 0.78
        add_pill(
            slide, MARGIN_X + 0.48, ly + 0.04, 1.75, 0.46,
            text=sym, fill="OBSIDIAN", border=None, text_color="NEON_CYAN", font_size=13.0, name=f"SymPill_{idx+1}"
        )
        add_textbox(
            slide, MARGIN_X + 2.42, ly, 6.75, 0.62,
            text=desc, font_size=15.0, color="INK_DARK", font_name=FONT_BODY_REG, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18, name=f"SymDesc_{idx+1}"
        )

    # Right: Live 4-Node Visual Example proving WHY max() is used!
    rx = MARGIN_X + 10.15
    rw = 17.80 - 10.15
    demo_lbl = add_textbox(
        slide, rx, 2.22, rw, 0.48,
        text="QUICK INTUITION: WHY max(), NOT SUM?",
        font_size=17.0, bold=True, color="NEON_CYAN", font_name=FONT_TITLE, name="DemoHdr"
    )
    demo_frame = add_card(
        slide, rx, 2.78, rw, 5.25,
        fill="OBSIDIAN", border="SURFACE_EDGE", border_width=1.2, radius=0.04, name="DemoFrame"
    )
    d_edges, d_nodes = add_dag_diagram(
        slide, DEMO_NODES, DEMO_EDGES,
        box_left=rx + 0.35, box_top=2.95, box_w=rw - 0.70, box_h=4.90,
        node_diameter=0.88, show_blevel=True, show_labels=False,
    )

    # Crisp 3-line bottom-up math walkthrough directly below the 4-node diamond
    walk_rule = add_hairline(slide, rx, 8.28, rx + rw, 8.28, color="CYBER_TEAL", width_pt=1.5, name="DemoRule")
    walk_txt = add_textbox(
        slide, rx, 8.46, rw, 1.60,
        text=(
            "1. Start at exit D:   b(D) = 3\n"
            "2. Branches B & C:  b(B) = 4 + 3 = 7   |   b(C) = 5 + 3 = 8\n"
            "3. Entry A takes max:  b(A) = 2 + max(7, 8) = 10  (Critical Path)"
        ),
        font_size=15.5, color="WHITE", font_name=FONT_BODY_REG, line_spacing=1.42, name="DemoWalk"
    )

    anim = SlideAnimator(slide, transition="cover_left", transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.fly_in(card, direction="left", trigger="with_previous", duration_ms=340, delay_ms=100)
    anim.fade_in(demo_lbl, trigger="with_previous", duration_ms=240, delay_ms=160)
    anim.fade_in(demo_frame, trigger="with_previous", duration_ms=240, delay_ms=180)
    anim.wave(
        [d_nodes["D"], d_nodes["B"], d_nodes["C"], d_nodes["A"]],
        effect="zoom", duration_ms=240, step_ms=80, start_delay_ms=240,
    )
    anim.wave(d_edges, effect="fade", duration_ms=200, step_ms=35, start_delay_ms=420)
    anim.wipe_in(walk_rule, direction="right", trigger="with_previous", duration_ms=280, delay_ms=520)
    anim.fade_in(walk_txt, trigger="with_previous", duration_ms=280, delay_ms=580)
    anim.apply()
    return slide


def _build_slide3_visual_proof(prs):
    """Slide 3: Visual Proof — Mini-DAG #1 (HLFET Makespan 15 vs Naive Longest-Ready-First 19)."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    hdr = add_template_header(
        slide,
        "WHY b-LEVEL WINS:",
        "VISUAL PROOF (2 CORES)",
        part_tag="PART 02  ·  AMR ABDELAZEEM",
        subtitle="Scheduling smaller T2 (w=3, b=12) ahead of heavier T3 (w=6) & T4 (w=5) cuts total makespan by 21%",
    )
    add_footer(slide, right_text="PART 02  ·  AMR ABDELAZEEM")

    dag_frame = add_card(
        slide, MARGIN_X, 2.20, 7.65, 7.85,
        fill="OBSIDIAN", border="SURFACE_EDGE", border_width=1.2, radius=0.04, name="MiniDagFrame"
    )
    edges_sh, nodes_sh = add_dag_diagram(
        slide, MINI_NODES, MINI_EDGES,
        box_left=MARGIN_X + 0.12, box_top=2.35, box_w=7.40, box_h=7.55,
        node_diameter=0.88, show_blevel=True, show_labels=False,
    )

    rx = MARGIN_X + 8.15
    rw = 17.80 - 8.15

    # Top Gantt: HLFET (Makespan = 15)
    h_lbl = add_textbox(
        slide, rx, 2.18, rw, 0.44,
        text="HLFET (HIGHEST b-LEVEL FIRST)  —  FINISHES AT t = 15",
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

    # Bottom Gantt: Naive Longest-Ready-Task-First (Makespan = 19)
    n_lbl = add_textbox(
        slide, rx, 5.45, rw, 0.44,
        text="NAIVE LONGEST-TASK-FIRST  —  FINISHES AT t = 19",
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

    ln = add_hairline(slide, rx, 8.75, rx + rw, 8.75, color="CYBER_TEAL", width_pt=1.5, name="ProofRule")
    big_gain = add_textbox(
        slide, rx, 8.90, 3.2, 1.05,
        text="-21%",
        font_size=48.0, bold=True, color="NEON_CYAN", font_name=FONT_DISPLAY, name="ProofBigNum"
    )
    gain_txt = add_textbox(
        slide, rx + 3.15, 8.98, rw - 3.15, 1.02,
        text="Makespan drops from 19 down to 15.\nHLFET unlocks heavy T5 (w=7) five time units earlier by spotting the deep chain behind T2.",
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
    s1 = _build_slide1_core_idea(prs)
    s1.notes_slide.notes_text_frame.text = (
        "Introduced by Adam, Chandy, and Dickson in 1974, HLFET stands for Highest Level First with Estimated Times. "
        "Its entire philosophy breaks into three clear rules: look ahead along the longest remaining path, compute priorities "
        "once offline from estimated durations, and assign each top ready task to the first free core assuming zero comm cost."
    )

    s2 = _build_slide2_blevel_formula(prs)
    s2.notes_slide.notes_text_frame.text = (
        "Here is how static b-level is calculated bottom-up. For an exit task, b-level is just its own weight. "
        "For any other task, we add its weight to the MAXIMUM b-level of its direct successors. "
        "Look at the 4-node diamond on the right: A has two parallel branches B(7) and C(8). We take max(7,8) = 8, "
        "NOT 7+8, because B and C run concurrently on two cores — so the longer branch determines total completion time!"
    )

    s3 = _build_slide3_visual_proof(prs)
    s3.notes_slide.notes_text_frame.text = (
        "Finally, here is visual proof of why b-level beats naive greedy scheduling on two cores. "
        "A longest-task-first scheduler picks heavy T3(6) and T4(5) first, pushing T2(3) and its hidden chain T5(7) late to t=19. "
        "HLFET sees b(T2)=12 > b(T3)=8, runs small T2 immediately, unlocks T5 five units earlier, and finishes at t=15 — 21% faster!"
    )

    return [s1, s2, s3]
