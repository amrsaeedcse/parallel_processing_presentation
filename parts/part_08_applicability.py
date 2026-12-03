"""Part 08 — Applicability in Parallel & Distributed Systems, Case Studies & Legacy.

Owner: Omar Ahmed Abdelaziz Mashhour
Slides: 3 (Target: 3, Hard Cap: 4)
"""

from __future__ import annotations

from core.layouts import L05_quad_open, L16_process_rail, L17_pill_rows


def build_part_08(prs) -> list:
    slides = []

    # Slide 1: Template Slide 5 Open 2x2 Editorial — Sweet Spot (Teal) vs Danger Zone (Coral)
    s1 = L05_quad_open(
        prs,
        quads=[
            (
                "Sweet Spot: Shared-Memory Multicore",
                "SMP servers, multicore CPUs, and OpenMP static task graphs where shared L3/RAM makes inter-core IPC cost near zero.",
                "CYBER_TEAL",
            ),
            (
                "Danger Zone: Distributed WAN & MPI",
                "Multi-node clusters and geo-distributed clouds where high network latency (High CCR) violates HLFET's c_ij = 0 model.",
                "SIGNAL_CORAL",
            ),
            (
                "Sweet Spot: Static Compute Pipelines",
                "Compile-time DSP/image pipelines and deterministic real-time workloads with predictable, profiled task durations.",
                "CYBER_TEAL",
            ),
            (
                "Danger Zone: Heterogeneous & Dynamic",
                "Hybrid CPU+GPU accelerators, edge tiers, or unpredictable I/O workloads where static estimates rapidly drift.",
                "SIGNAL_CORAL",
            ),
        ],
        center_motif="chrome_sphere",
        part_tag="PART 08  ·  OMAR MASHHOUR",
        footer_right="PART 08  ·  OMAR AHMED MASHHOUR",
        transition="cover_left",
    )
    s1.notes_slide.notes_text_frame.text = (
        "Mapping HLFET to real systems: its true sweet spot is shared-memory parallel processing — SMP, OpenMP task graphs, "
        "and static compute-bound pipelines with low CCR. In distributed WAN clusters or heterogeneous GPU nodes, "
        "network latency and speed mismatch place HLFET straight in the danger zone."
    )
    slides.append(s1)

    # Slide 2: Template Slide 16 — Glowing Process Rail (Algorithmic Legacy 1974 -> Today)
    s2 = L16_process_rail(
        prs,
        title_line1="ALGORITHMIC",
        title_line2="LEGACY",
        steps=[
            (
                "1974 · HLFET",
                "Adam et al. proved static bottom-level (b-level) look-ahead captures critical paths in O(V^2).",
            ),
            (
                "1989 · ETF / MCP",
                "Added explicit inter-processor communication delays c_ij to solve multi-node high-CCR clusters.",
            ),
            (
                "2002 · HEFT",
                "Generalized HLFET's b-level directly into Upward Rank (avg compute + avg comm) for heterogeneous systems.",
            ),
            (
                "Today · DAG Engines",
                "Critical-path priority heuristics power scientific workflow engines like Pegasus, HTCondor DAGMan & Ray.",
            ),
        ],
        part_tag="PART 08  ·  OMAR MASHHOUR",
        footer_right="PART 08  ·  OMAR AHMED MASHHOUR",
        transition="cover_left",
    )
    s2.notes_slide.notes_text_frame.text = (
        "Even when engineers deploy HEFT or Pegasus today, they are standing on HLFET's shoulders: "
        "HEFT's upward rank is literally HLFET's static b-level generalized with average heterogeneous execution "
        "and communication weights."
    )
    slides.append(s2)

    # Slide 3: Template Slide 17 — Stacked Alternating Pill Rows (4-Point Engineering Decision Checklist)
    s3 = L17_pill_rows(
        prs,
        title="WHEN TO CHOOSE HLFET",
        subtitle="A practical 4-point engineering checklist — if all 4 hold, HLFET is your fastest optimal choice",
        rows=[
            ("1. HOMOGENEOUS?", "All compute cores share identical execution speed (no mixed CPU + GPU asymmetry)."),
            ("2. STATIC DAG?", "Dependencies and estimated task durations w(n_i) are profiled and known before execution."),
            ("3. LOW CCR (<< 1)?", "Shared-memory or high-bandwidth interconnect keeps inter-task transfer cost negligible."),
            ("4. FAST PLANNER?", "You need ultra-low O(V^2) scheduling overhead or a clean baseline — otherwise upgrade to ETF or HEFT."),
        ],
        right_motif="chrome_gear",
        part_tag="PART 08  ·  OMAR MASHHOUR",
        footer_right="PART 08  ·  OMAR AHMED MASHHOUR",
        transition="cover_up",
    )
    s3.notes_slide.notes_text_frame.text = (
        "Here is our practical four-point engineering decision guide: homogeneous hardware, known static DAG, low CCR, "
        "and a need for ultra-fast O(V^2) scheduling. If all four are yes, choose HLFET; if communication or heterogeneity "
        "breaks those assumptions, step up directly to ETF or HEFT."
    )
    slides.append(s3)

    return slides
