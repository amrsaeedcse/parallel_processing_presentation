"""Part 03 — Algorithm Mechanics, Pseudocode & Complexity Analysis.

Owner: Ahmed Hassan Mohamed Mostafa
Slides: 3 (Target: 3, Hard Cap: 4)
"""

from __future__ import annotations

from pptx.enum.chart import XL_CHART_TYPE

from core.layouts import L07_code_formula, L11_white_card_chart, L16_process_rail


def build_part_03(prs) -> list:
    slides = []

    # Slide 1: Clean Consolas Pseudocode + Core Phases
    s1 = L07_code_formula(
        prs,
        title_white="ALGORITHM",
        title_teal="PSEUDOCODE",
        code_title="HLFET(DAG G = (V, E, w), Homogeneous Processors P)",
        code_lines=[
            "INPUT:  DAG G=(V, E, w), number of processors P",
            "OUTPUT: Static non-preemptive schedule {(u, proc, start, end)}",
            "",
            "PHASE 1 — Static Priority Calculation [O(V + E)]",
            "  1. Compute b-level(u) for all u in V bottom-up from exits",
            "  2. ReadyPQ <- max-heap of all entry tasks (in_deg[u] == 0)",
            "  3. Initialize avail[1..P] <- 0",
            "",
            "PHASE 2 — List Scheduling Loop [O(V log V + V*P)]",
            "  4. while ReadyPQ is not empty:",
            "  5.   u <- extract_max(ReadyPQ)   // highest static b-level",
            "  6.   p <- argmin_{k in 1..P} max(avail[k], data_ready[u])",
            "  7.   start <- max(avail[p], data_ready[u]); end <- start + w[u]",
            "  8.   avail[p] <- end; record (u, p, start, end)",
            "  9.   for v in succ(u): decrement in_deg[v]; if 0 push v",
        ],
        insights=[
            (
                "Zero Backtracking",
                "Every task is extracted and scheduled exactly once — making the algorithm strictly one-pass and deterministic.",
            ),
            (
                "Data-Ready Constraint",
                "A task starts at max(avail[p], max finish time of parents) — honoring precedence even when a processor is already idle.",
            ),
            (
                "Clean Separation",
                "Phase 1 depends only on graph topology; Phase 2 depends only on the priority queue and processor clock array.",
            ),
        ],
        part_tag="PART 03  ·  AHMED HASSAN",
        subtitle="Complete two-phase executable specification from bottom-up b-level to processor mapping",
        footer_right="PART 03  ·  AHMED HASSAN",
        transition="cover_left",
    )
    s1.notes_slide.notes_text_frame.text = (
        "Turning Amr's static b-level formula into code takes just nine lines. Phase 1 computes b-levels bottom-up "
        "and seeds a max-heap with entry nodes. Phase 2 repeatedly pops the highest b-level ready task, maps it to "
        "the earliest available processor, and unlocks any successors whose remaining in-degree hits zero."
    )
    slides.append(s1)

    # Slide 2: Template Slide 16 — Glowing Process Rail (Implementation Subtleties — NO BOXES!)
    s2 = L16_process_rail(
        prs,
        title_line1="EXECUTION",
        title_line2="MECHANICS",
        steps=[
            (
                "1. Unlocking",
                "Track remaining in-degree per node. A successor enters ReadyPQ only when its last predecessor finishes.",
            ),
            (
                "2. Max-Heap",
                "Maintain ready tasks in a binary heap keyed by static b-level for O(log V) insert and extract-max.",
            ),
            (
                "3. Tie-Breaking",
                "Equal b-levels must break deterministically (e.g., lower Task ID or higher out-degree) to avoid ambiguity.",
            ),
            (
                "4. Non-Insertion",
                "Appends strictly after avail[p] — HLFET never scans backwards to backfill earlier idle gaps.",
            ),
        ],
        part_tag="PART 03  ·  AHMED HASSAN",
        footer_right="PART 03  ·  AHMED HASSAN",
        transition="cover_left",
    )
    s2.notes_slide.notes_text_frame.text = (
        "Four implementation details determine exact schedule behavior: in-degree unlocking, max-heap ordering, "
        "deterministic tie-breaking — which we will see live in Part 04 when T3 and T4 tie at b=11 — and the "
        "non-insertion policy, meaning HLFET never backfills earlier idle gaps."
    )
    slides.append(s2)

    # Slide 3: Template Slide 11 — White Card + Pure Black Chart (Time & Space Complexity)
    s3 = L11_white_card_chart(
        prs,
        card_title="COMPLEXITY",
        card_sections=[
            (
                "Time: O(V^2) Worst-Case",
                "Bottom-up b-level O(V + E) + heap O(V log V) + processor scan O(V * P). For dense graphs E ~ V^2 -> O(V^2); sparse graphs -> O(V log V + E).",
            ),
            (
                "Space: O(V + E)",
                "Stores adjacency list, in-degree array, static b-level table, ready heap, and P processor clocks.",
            ),
            (
                "Why So Fast?",
                "Unlike ETF O(P * V^2) or MCP O(V^2 log V), HLFET never evaluates all (task, processor) pairs per step.",
            ),
        ],
        categories=["V = 10", "V = 50", "V = 100", "V = 200"],
        series_list=[
            ("HLFET  O(V^2)", [100, 2500, 10000, 40000]),
            ("ETF  O(P·V^2), P=4", [400, 10000, 40000, 160000]),
            ("MCP  O(V^2 log V)", [332, 14109, 66438, 305754]),
        ],
        chart_title="SCHEDULING OPERATIONS GROWTH (P = 4 PROCESSORS)",
        chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED,
        part_tag="PART 03  ·  AHMED HASSAN",
        footer_right="PART 03  ·  AHMED HASSAN",
        transition="cover_left",
    )
    s3.notes_slide.notes_text_frame.text = (
        "Summing every stage gives O(V + E) for b-level, O(V log V) for the priority queue, and O(V*P) or O(V log P) "
        "for processor selection — giving O(V^2) worst case on dense graphs. As the chart shows, HLFET scales far cheaper "
        "than ETF and MCP. Now Omar Arafa will trace this algorithm on our canonical 9-task DAG."
    )
    slides.append(s3)

    return slides
