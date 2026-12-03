"""Part 01 — Problem Context, DAG Model & List Scheduling.

Owner: Omar Abdelsalam Abdelfattah Mohamed Afifi
Slides: 3 (Target: 3, Hard Cap: 4)
"""

from __future__ import annotations

from core.layouts import L04_circuit_pillars, L06_white_teal_split, L08_triad_cards


def build_part_01(prs) -> list:
    slides = []

    # Slide 1: Template Slide 4 — Circuit PCB + 4 Floating Pillars
    s1 = L04_circuit_pillars(
        prs,
        title_top_light="WHAT IS",
        title_bottom_teal="PARALLEL DAG SCHEDULING?",
        pillars=[
            ("1.", "Minimize Makespan", "Finish the entire parallel application in the shortest total execution time C_max."),
            ("2.", "NP-Complete", "Finding an optimal DAG schedule on P >= 2 processors is NP-complete — heuristics are mandatory."),
            ("3.", "Precedence Order", "Subtasks depend on predecessor outputs; a task cannot execute until all parent edges complete."),
            ("4.", "Static Planning", "Compute the entire mapping offline using estimated task runtimes before program launch."),
        ],
        bottom_caption="Goal: Coordinate dependent subtasks of a single parallel program across multiple cores with minimal idle time.",
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        footer_right="PART 01  ·  OMAR ABDELSALAM",
        transition="cover_left",
    )
    s1.notes_slide.notes_text_frame.text = (
        "When we parallelize one heavy application — such as an image pipeline or scientific simulation — "
        "its subtasks form a dependency graph. Finding the absolute minimum makespan on two or more processors "
        "is NP-complete, which is why practical systems rely on fast list scheduling heuristics."
    )
    slides.append(s1)

    # Slide 2: Template Slide 6 — High-Contrast White vs Teal Split (OS vs DAG Scheduling)
    s2 = L06_white_teal_split(
        prs,
        right_title_line1="OS vs. DAG",
        right_title_line2="SCHEDULING",
        right_summary=(
            "A common misconception is confusing HLFET with OS CPU schedulers like Round Robin. "
            "They operate at completely different layers with opposite goals."
        ),
        white_top=(
            "OS Schedulers (RR / SJF)",
            "Manage independent processes & threads dynamically at runtime with no known dependency graph.",
        ),
        white_bottom=(
            "Preemptive & Fair",
            "Time-slice CPU cores to optimize fairness and user responsiveness, paying context-switch overhead.",
        ),
        teal_top=(
            "Parallel DAG (HLFET)",
            "Schedules dependent subtasks of ONE parallel program offline using known estimated execution times.",
        ),
        teal_bottom=(
            "Non-Preemptive & Fast",
            "Runs each task to completion on an assigned processor to minimize total makespan (C_max).",
        ),
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        footer_right="PART 01  ·  OMAR ABDELSALAM",
        transition="cover_left",
    )
    s2.notes_slide.notes_text_frame.text = (
        "Contrast OS thread schedulers like Round Robin against parallel DAG schedulers like HLFET. "
        "Round Robin shares CPU time fairly across unrelated, dynamic programs via preemption. "
        "HLFET statically coordinates dependent stages of a single application without preemption to minimize makespan."
    )
    slides.append(s2)

    # Slide 3: Template Slide 8 — Gear + White/Black/Teal Triad (System Model & Two-Phase List Scheduling)
    s3 = L08_triad_cards(
        prs,
        bottom_title="SYSTEM MODEL",
        bottom_summary=(
            "List scheduling splits this NP-complete problem into two clean phases: "
            "Phase 1 assigns a priority to every task; Phase 2 maps ready tasks onto free processors."
        ),
        cards_data=[
            (
                "Task Graph DAG\nG = (V, E, w)",
                "Nodes V are tasks with estimated times w(n_i). Directed acyclic edges E enforce precedence (no cycles or deadlocks).",
            ),
            (
                "P Homogeneous\nProcessors",
                "All P processors run at identical speed. HLFET assumes negligible inter-processor communication (c_ij = 0).",
            ),
            (
                "Two-Phase List\nScheduling",
                "Phase 1: Rank tasks by priority metric.\nPhase 2: Pop highest ready task -> assign to available processor.",
            ),
        ],
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        footer_right="PART 01  ·  OMAR ABDELSALAM",
        transition="cover_left",
    )
    s3.notes_slide.notes_text_frame.text = (
        "Formally, HLFET targets a DAG G=(V, E, w) running on P identical homogeneous processors assuming c_ij = 0. "
        "Because every list scheduler depends on how Phase 1 ranks tasks, Amr will now introduce HLFET's exact priority metric."
    )
    slides.append(s3)

    return slides
