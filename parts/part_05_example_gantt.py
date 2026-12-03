"""Part 05 — Worked Example (Part B): Scheduling Trace, Gantt Chart & Performance Metrics.

Owner: Omar Mohamed Fawzy Fahmy Morsi Aboelenein
Slides: 3 (Target: 3, Hard Cap: 4)
All numbers locked to AGENTS.md Section 6.1 (Single Source of Truth).
"""

from __future__ import annotations

from core.layouts import L10_gantt_stage, L12_comparison_table, L13_metric_rings

# Exact verified HLFET schedule on Canonical 9-Task DAG (AGENTS.md Section 6.1)
CANONICAL_GANTT_BARS = [
    ("T1", 1, 0,  2,  "white"),
    ("T2", 1, 2,  6,  "white"),
    ("T3", 2, 2,  5,  "teal"),
    ("T4", 3, 2,  7,  "outline"),
    ("T5", 1, 6,  12, "white"),
    ("T6", 2, 6,  9,  "teal"),
    ("T7", 3, 7,  11, "outline"),
    ("T8", 1, 12, 15, "white"),
    ("T9", 1, 15, 17, "white"),
]


def build_part_05(prs) -> list:
    slides = []

    # Slide 1: Step-by-Step 9-Row Execution Trace Table
    s1 = L12_comparison_table(
        prs,
        title_white="STEP-BY-STEP",
        title_teal="SCHEDULING TRACE",
        headers=["Step", "Ready Queue (b-level)", "Chosen", "Proc", "[Start, End]", "Key Event"],
        rows=[
            ["1", "T1(17)", "T1", "P1", "[0, 2]", "Entry task starts at t=0"],
            ["2", "T2(15), T3(11), T4(11)", "T2", "P1", "[2, 6]", "Highest b-level (critical path)"],
            ["3", "T3(11), T4(11)", "T3", "P2", "[2, 5]", "Tie-break: T3 < T4"],
            ["4", "T4(11)", "T4", "P3", "[2, 7]", "All 3 cores now busy"],
            ["5", "T5(11), T6(8)", "T5", "P1", "[6, 12]", "Unlocked when T2 finishes at t=6"],
            ["6", "T6(8)", "T6", "P2", "[6, 9]", "P2 waited [5,6] for T2 output"],
            ["7", "T7(6)", "T7", "P3", "[7, 11]", "Unlocked when T4 finishes at t=7"],
            ["8", "T8(5)", "T8", "P1", "[12, 15]", "Waits for T5(12) & T6(9)"],
            ["9", "T9(2)", "T9", "P1", "[15, 17]", "Exit task finishes -> C_max = 17"],
        ],
        highlight_row=8,
        col_widths=[1.1, 4.4, 1.5, 1.3, 2.2, 7.3],
        part_tag="PART 05  ·  OMAR FAWZY",
        subtitle="Exact Phase 2 execution on P1, P2, P3 using Part 04's static b-level priority queue",
        footer_right="PART 05  ·  OMAR MOHAMED FAWZY",
        transition="cover_left",
    )
    s1.notes_slide.notes_text_frame.text = (
        "Walking through all nine scheduling decisions: at Step 2, T2 takes P1; at Step 3, T3 beats T4 by lower task ID "
        "and takes P2; at Step 6, notice P2 sits idle from t=5 to t=6 waiting for T2 to complete before T6 can start. "
        "By Step 9, T9 completes at t=17."
    )
    slides.append(s1)

    # Slide 2: Full Animated Gantt Chart across P1, P2, P3
    s2 = L10_gantt_stage(
        prs,
        title_white="ANIMATED",
        title_teal="GANTT CHART (P = 3)",
        num_procs=3,
        makespan=17,
        bars=CANONICAL_GANTT_BARS,
        kpis=[
            ("17", "Makespan (C_max)"),
            ("32", "Sequential Work (T1)"),
            ("19", "Total Idle Units"),
            ("1.00", "SLR (Optimal Bound)"),
        ],
        part_tag="PART 05  ·  OMAR FAWZY",
        subtitle="Entire Critical Path (T1->T2->T5->T8->T9) runs back-to-back on P1 with zero stalls",
        footer_right="PART 05  ·  OMAR MOHAMED FAWZY",
        transition="cover_left",
    )
    s2.notes_slide.notes_text_frame.text = (
        "Visualizing the schedule as a Gantt chart makes HLFET's behavior crystal clear: "
        "P1 executes the entire critical path back-to-back without a single bubble from 0 to 17, "
        "while P2 and P3 absorb the parallel branches T3, T4, T6, and T7."
    )
    slides.append(s2)

    # Slide 3: Template Slide 10 Overlapping Metric Rings — Quantitative Evaluation
    s3 = L13_metric_rings(
        prs,
        title_line1="PERFORMANCE",
        title_line2="METRICS",
        description=(
            "Evaluating our HLFET schedule across standard parallel processing benchmarks confirms "
            "that HLFET hits the exact theoretical lower bound (SLR = 1.00) when communication cost is zero."
        ),
        rings=[
            ("1.00", "SLR (Optimal!)", "NEON_CYAN"),
            ("1.88x", "Speedup (S_3)", "CYBER_TEAL"),
            ("62.7%", "Efficiency (E_3)", "LIGHT_CARD"),
        ],
        bottom_notes=[
            "Speedup    S_3 = T1 / C_max = 32 / 17 = 1.88x",
            "Efficiency E_3 = S_3 / P    = 1.88 / 3 = 62.7%",
            "SLR        = C_max / T_inf  = 17 / 17 = 1.00 (Optimal)",
            "Idle Time  = (3 x 17) - 32  = 19 units (37.3%)",
        ],
        part_tag="PART 05  ·  OMAR FAWZY",
        footer_right="PART 05  ·  OMAR MOHAMED FAWZY",
        transition="cover_left",
    )
    s3.notes_slide.notes_text_frame.text = (
        "Quantitatively, we achieve 1.88x speedup, 62.7% processor efficiency, and an optimal Schedule Length Ratio "
        "of 1.00 because C_max equals T_inf. Idle time is 19 units purely due to the DAG's serial entry/exit bottlenecks. "
        "Now Amr Khaled will examine where this ideal picture breaks down."
    )
    slides.append(s3)

    return slides
