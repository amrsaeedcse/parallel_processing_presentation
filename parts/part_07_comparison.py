"""Part 07 — Comparative Analysis (HLFET vs. ETF, MCP, HEFT, LPT).

Owner: Ali Mohamed Ali Abdallah Omara
Slides: 3 (Target: 3, Hard Cap: 4)
"""

from __future__ import annotations

from pptx.enum.chart import XL_CHART_TYPE

from core.layouts import L06_white_teal_split, L11_white_card_chart, L12_comparison_table


def build_part_07(prs) -> list:
    slides = []

    # Slide 1: Comprehensive 5-Algorithm Course Matrix
    s1 = L12_comparison_table(
        prs,
        title_white="COURSE ALGORITHMS",
        title_teal="MATRIX",
        headers=["Algorithm", "Task Model", "Processors", "Priority Metric", "Comm-Aware", "Complexity"],
        rows=[
            ["HLFET (Group 6)", "Dependent DAG", "Homogeneous", "Static b-level", "No (c_ij = 0)", "O(V^2)"],
            ["ETF", "Dependent DAG", "Homogeneous", "Earliest Start (EST)", "Yes", "O(P · V^2)"],
            ["MCP", "Dependent DAG", "Homogeneous", "ALAP Start Time", "Yes", "O(V^2 log V)"],
            ["HEFT", "Dependent DAG", "Heterogeneous", "Upward Rank (avg)", "Yes", "O(E · P)"],
            ["LPT", "Independent", "Homogeneous", "Task Exec Time", "N/A", "O(V log V)"],
        ],
        highlight_row=0,
        col_widths=[2.9, 2.7, 2.6, 3.6, 2.7, 3.3],
        part_tag="PART 07  ·  ALI MOHAMED",
        subtitle="Direct architectural comparison across all five parallel list schedulers studied in this course",
        footer_right="PART 07  ·  ALI MOHAMED",
        transition="cover_left",
    )
    s1.notes_slide.notes_text_frame.text = (
        "Comparing all five course algorithms side-by-side highlights the exact design trade-offs: "
        "LPT handles independent tasks only; HLFET adds DAG awareness via static b-level at O(V^2); "
        "ETF and MCP pay higher complexity to model communication delays; and HEFT extends b-level to heterogeneous nodes."
    )
    slides.append(s1)

    # Slide 2: Template Slide 11 — White Card + Pure Black Chart (Low CCR vs High CCR SLR Trade-Off)
    s2 = L11_white_card_chart(
        prs,
        card_title="CCR IMPACT",
        card_sections=[
            (
                "Low CCR (Compute-Bound)",
                "When communication cost is tiny (CCR = 0.1), HLFET achieves near-identical SLR (~1.05) to ETF, MCP, and HEFT at a fraction of the runtime cost.",
            ),
            (
                "High CCR (Network-Bound)",
                "When data transfer dominates (CCR = 5.0), HLFET's comm-blind decisions inflate SLR sharply (~1.72), while comm-aware ETF, MCP & HEFT stay tight (~1.12–1.20).",
            ),
            (
                "Benchmark Source",
                "Illustrative trend matching Kwok & Ahmad (ACM Computing Surveys, 1999) DAG scheduling evaluation.",
            ),
        ],
        categories=["HLFET", "ETF", "MCP", "HEFT"],
        series_list=[
            ("Low CCR (0.1) — SLR", [1.05, 1.04, 1.03, 1.02]),
            ("High CCR (5.0) — SLR", [1.72, 1.18, 1.20, 1.12]),
        ],
        chart_title="SCHEDULE LENGTH RATIO (SLR — LOWER IS BETTER)",
        chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED,
        part_tag="PART 07  ·  ALI MOHAMED",
        footer_right="PART 07  ·  ALI MOHAMED",
        transition="cover_left",
    )
    s2.notes_slide.notes_text_frame.text = (
        "This chart summarizes the central empirical finding from Kwok and Ahmad's survey. "
        "Under Low CCR, HLFET ties ETF, MCP, and HEFT while running faster. Under High CCR, ignoring communication "
        "causes HLFET's Schedule Length Ratio to spike, making comm-aware schedulers essential."
    )
    slides.append(s2)

    # Slide 3: Template Slide 6 — High-Contrast White vs Teal Split (Head-to-Head Verdict)
    s3 = L06_white_teal_split(
        prs,
        right_title_line1="HEAD-TO-HEAD",
        right_title_line2="VERDICT",
        right_summary=(
            "No single list scheduler wins everywhere — choosing the right algorithm depends on "
            "dependencies, communication ratio, and hardware uniformity."
        ),
        white_top=(
            "HLFET Beats LPT",
            "On dependent DAGs, LPT's myopic task-length sorting misses critical chains; HLFET's b-level wins decisively.",
        ),
        white_bottom=(
            "HLFET Rivals ETF & MCP",
            "At Low CCR (shared memory), HLFET delivers nearly equal makespan without paying O(P·V^2) or O(V^2 log V) overhead.",
        ),
        teal_top=(
            "ETF & MCP Win High CCR",
            "When network latency matters, ETF's earliest-start scan and MCP's ALAP ordering avoid costly cross-node stalls.",
        ),
        teal_bottom=(
            "HEFT Wins Mixed CPUs",
            "On heterogeneous CPU+GPU clusters, HEFT's average-cost upward rank + insertion EFT completely outclasses HLFET.",
        ),
        part_tag="PART 07  ·  ALI MOHAMED",
        footer_right="PART 07  ·  ALI MOHAMED",
        transition="cover_left",
    )
    s3.notes_slide.notes_text_frame.text = (
        "Our verdict is clear: HLFET beats LPT whenever dependencies exist and competes with ETF and MCP under low CCR, "
        "but yields to ETF/MCP at high CCR and to HEFT on heterogeneous hardware. Next, Omar Mashhour maps this directly to real systems."
    )
    slides.append(s3)

    return slides
