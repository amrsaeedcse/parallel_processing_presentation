"""Part 04 — Worked Example (Part A): Canonical 9-Task DAG & Static b-level Trace.

Owner: Omar Mounir Mohamed Arafa
Slides: 3 (Target: 3, Hard Cap: 4)
All numbers locked to AGENTS.md Section 6.1 (Single Source of Truth).
"""

from __future__ import annotations

from core.layouts import L09_dag_stage, L17_pill_rows

# Canonical 9-Task Parallel Image/Data Analytics Pipeline (AGENTS.md Section 6.1)
CANONICAL_NODES_RAW = {
    "T1": {"x": 0.50, "y": 0.05, "w": 2, "critical": False, "label": "Ingest"},
    "T2": {"x": 0.16, "y": 0.29, "w": 4, "critical": False, "label": "Feature A"},
    "T3": {"x": 0.50, "y": 0.29, "w": 3, "critical": False, "label": "Filter B"},
    "T4": {"x": 0.84, "y": 0.29, "w": 5, "critical": False, "label": "Edge C"},
    "T5": {"x": 0.14, "y": 0.55, "w": 6, "critical": False, "label": "Transform"},
    "T6": {"x": 0.45, "y": 0.55, "w": 3, "critical": False, "label": "Histogram"},
    "T7": {"x": 0.78, "y": 0.55, "w": 4, "critical": False, "label": "Segment"},
    "T8": {"x": 0.30, "y": 0.77, "w": 3, "critical": False, "label": "Fusion"},
    "T9": {"x": 0.52, "y": 0.94, "w": 2, "critical": False, "label": "Export"},
}

CANONICAL_NODES_RANKED = {
    "T1": {"x": 0.50, "y": 0.05, "w": 2, "blevel": 17, "critical": True,  "label": "Ingest"},
    "T2": {"x": 0.16, "y": 0.29, "w": 4, "blevel": 15, "critical": True,  "label": "Feature A"},
    "T3": {"x": 0.50, "y": 0.29, "w": 3, "blevel": 11, "critical": False, "label": "Filter B"},
    "T4": {"x": 0.84, "y": 0.29, "w": 5, "blevel": 11, "critical": False, "label": "Edge C"},
    "T5": {"x": 0.14, "y": 0.55, "w": 6, "blevel": 11, "critical": True,  "label": "Transform"},
    "T6": {"x": 0.45, "y": 0.55, "w": 3, "blevel": 8,  "critical": False, "label": "Histogram"},
    "T7": {"x": 0.78, "y": 0.55, "w": 4, "blevel": 6,  "critical": False, "label": "Segment"},
    "T8": {"x": 0.30, "y": 0.77, "w": 3, "blevel": 5,  "critical": True,  "label": "Fusion"},
    "T9": {"x": 0.52, "y": 0.94, "w": 2, "blevel": 2,  "critical": True,  "label": "Export"},
}

CANONICAL_EDGES = [
    ("T1", "T2"), ("T1", "T3"), ("T1", "T4"),
    ("T2", "T5"), ("T2", "T6"),
    ("T3", "T6"), ("T3", "T7"),
    ("T4", "T7"),
    ("T5", "T8"), ("T6", "T8"),
    ("T7", "T9"), ("T8", "T9"),
]


def build_part_04(prs) -> list:
    slides = []

    # Slide 1: Canonical 9-Task DAG Introduction (Setup before b-level)
    s1 = L09_dag_stage(
        prs,
        title_white="CANONICAL",
        title_teal="9-TASK PIPELINE DAG",
        nodes=CANONICAL_NODES_RAW,
        edges=CANONICAL_EDGES,
        side_points=[
            ("Workload Context", "Parallel Image/Data Analytics Pipeline decomposed into 9 dependent stages (T1 Ingest -> T9 Export) with 12 precedence edges."),
            ("Hardware Model", "P = 3 identical Homogeneous Processors (P1, P2, P3) with ignored communication cost (c_ij = 0)."),
            ("Sequential Baseline", "Total computation work T1 = sum w(T_i) = 2+4+3+5+6+3+4+3+2 = 32 time units on 1 processor."),
        ],
        part_tag="PART 04  ·  OMAR ARAFA",
        subtitle="Unified benchmark DAG shared across Parts 04 & 05 — branching, merging & tie-breaking in one graph",
        show_blevel=False,
        show_labels=True,
        animate_order=["T1", "T2", "T3", "T4", "T5", "T6", "T7", "T8", "T9"],
        footer_right="PART 04  ·  OMAR MOUNIR ARAFA",
        transition="cover_left",
    )
    s1.notes_slide.notes_text_frame.text = (
        "Let us trace HLFET live on our canonical 9-task parallel image analytics pipeline. "
        "T1 ingests data, fans out into three branches T2, T3, T4, merges through T5–T8, and finishes at T9 Export. "
        "Sequential work T1 is 32 time units, and we are scheduling onto 3 homogeneous processors with c_ij = 0."
    )
    slides.append(s1)

    # Slide 2: Animated Bottom-Up b-level Computation
    s2 = L09_dag_stage(
        prs,
        title_white="BOTTOM-UP",
        title_teal="b-LEVEL TRACE",
        nodes=CANONICAL_NODES_RANKED,
        edges=CANONICAL_EDGES,
        side_points=[
            ("Layers 5 & 4 (Bottom)", "b(T9) = 2  |  b(T8) = 3 + 2 = 5\nb(T7) = 4 + 2 = 6"),
            ("Layer 3 (Mid Merge)", "b(T6) = 3 + b(T8) = 8\nb(T5) = 6 + b(T8) = 11"),
            ("Layers 2 & 1 (Top)", "b(T4)=5+6=11  |  b(T3)=3+max(8,6)=11\nb(T2)=4+max(11,8)=15  |  b(T1)=2+15=17"),
        ],
        part_tag="PART 04  ·  OMAR ARAFA",
        subtitle="Propagating longest remaining path upward from exit node T9 to entry node T1",
        show_blevel=True,
        show_labels=False,
        animate_order=["T9", "T8", "T7", "T6", "T5", "T4", "T3", "T2", "T1"],
        footer_right="PART 04  ·  OMAR MOUNIR ARAFA",
        transition="cover_left",
    )
    s2.notes_slide.notes_text_frame.text = (
        "Watch the bottom-up traversal starting at exit T9(2). Moving up: T8 gets 5, T7 gets 6. "
        "At layer 3, T6 gets 8 and T5 gets 11. At layer 2, T3 and T4 both evaluate to 11 — creating a live tie — "
        "while T2 reaches 15 because it feeds T5. Finally entry T1 gets 17, revealing the critical path in bright white and cyan."
    )
    slides.append(s2)

    # Slide 3: Template Slide 17 — Stacked Priority Rows & Critical Path Lower Bound
    s3 = L17_pill_rows(
        prs,
        title="PRIORITY QUEUE & CRITICAL PATH",
        subtitle="Final static ranking handed directly into Phase 2 processor assignment (Part 05)",
        rows=[
            ("T1 (17)  ->  T2 (15)", "Highest priorities. Notice T2 (w=4) outranks heavier T4 (w=5) because b(T2)=15 > b(T4)=11."),
            ("T3 = T4 = T5 (11)", "Three-way b-level tie! Deterministic tie-break by lower Task ID orders T3 ahead of T4 when both unlock."),
            ("T6(8) · T7(6) · T8(5)", "Merge stages finish in descending b-level order down to exit node T9(2) once predecessors complete."),
            ("CRITICAL PATH = 17", "T1(2) -> T2(4) -> T5(6) -> T8(3) -> T9(2) = 17 units — absolute theoretical lower bound T_inf."),
        ],
        right_motif="chrome_sphere",
        part_tag="PART 04  ·  OMAR ARAFA",
        footer_right="PART 04  ·  OMAR MOUNIR ARAFA",
        transition="cover_up",
    )
    s3.notes_slide.notes_text_frame.text = (
        "Here is our final priority ordering ready for Phase 2. Two key takeaways: first, T2 beats heavier T4 "
        "thanks to look-ahead; second, the critical path T1->T2->T5->T8->T9 sets a hard lower bound T_inf = 17. "
        "Now Omar Fawzy will execute Phase 2 and build the Gantt chart."
    )
    slides.append(s3)

    return slides
