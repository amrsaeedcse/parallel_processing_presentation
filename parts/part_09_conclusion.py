"""Part 09 (Shared / Coordinator-Owned): Final Engineering Statement, References & Q&A Banner."""

from __future__ import annotations

from core.layouts import L03_cinematic_banner, L15_big_statement


def build_part_09(prs) -> list:
    slides = []

    s1 = L15_big_statement(
        prs,
        statement=(
            "STATIC b-LEVEL LOOK-AHEAD SOLVES ZERO-COMM DAGS IN O(V^2) — "
            "AND EXPLAINS WHY MODERN COMM-AWARE & HETEROGENEOUS SCHEDULERS EXIST."
        ),
        attribution="— Group 6 Engineering Verdict  ·  HLFET (Highest Level First with Estimated Times)",
        references=[
            "T. L. Adam, K. M. Chandy, and J. R. Dickson, 'A Comparison of List Schedules for Parallel Processing Systems,' Communications of the ACM, 17(12):685–690, 1974.",
            "Y.-K. Kwok and I. Ahmad, 'Static Scheduling Algorithms for Allocating Directed Task Graphs to Multiprocessors,' ACM Computing Surveys, 31(4):406–471, 1999.",
            "H. Topcuoglu, S. Hariri, and M.-Y. Wu, 'Performance-Effective and Low-Complexity Task Scheduling for Heterogeneous Computing,' IEEE TPDS, 13(3):260–274, 2002.",
        ],
        part_tag="CONCLUSION  ·  GROUP 6",
        transition="cover_up",
    )
    s1.notes_slide.notes_text_frame.text = (
        "To summarize our entire technical arc in one sentence: HLFET proves that static b-level look-ahead solves "
        "zero-communication homogeneous DAGs at minimal O(V^2) cost, while its high-CCR and homogeneous boundaries "
        "directly explain the evolution of ETF, MCP, and HEFT."
    )
    slides.append(s1)

    s2 = L03_cinematic_banner(
        prs,
        title="THANK YOU",
        subtitle="Group 6  ·  Questions & Live Discussion on HLFET, DAGs, CCR & Course Algorithms",
        backdrop_motif="wave_mesh",
        top_kicker="DISTRIBUTED & PARALLEL PROCESSING  ·  HLFET",
        transition="cover_down",
    )
    s2.notes_slide.notes_text_frame.text = (
        "Thank you for your attention! All 8 members of Group 6 are ready for your questions."
    )
    slides.append(s2)

    return slides
