"""Part 00 (Shared / Coordinator-Owned): Cover, Table of Contents Roadmap & Cinematic Introduction Banner."""

from __future__ import annotations

from core.layouts import L01_cover, L02_toc_roadmap, L03_cinematic_banner

TEAM_NAMES = [
    "Omar Abdelsalam Afifi",
    "Amr Abdelazeem Saeed (Lead)",
    "Ahmed Hassan Mostafa",
    "Omar Mounir Arafa",
    "Omar Mohamed Fawzy",
    "Amr Khaled Tawfik",
    "Ali Mohamed Omara",
    "Omar Ahmed Mashhour",
]

ROADMAP_ITEMS = [
    ("01", "Problem & DAG Model", "Omar Abdelsalam"),
    ("02", "HLFET & Static b-level", "Amr Abdelazeem (Lead)"),
    ("03", "Algorithm & Complexity", "Ahmed Hassan"),
    ("04", "Example A: DAG & b-level", "Omar Mounir Arafa"),
    ("05", "Example B: Gantt & KPIs", "Omar Mohamed Fawzy"),
    ("06", "Strengths & Failure Modes", "Amr Khaled"),
    ("07", "Algorithm Comparison", "Ali Mohamed"),
    ("08", "Real-World Applicability", "Omar Ahmed Mashhour"),
]


def build_part_00(prs) -> list:
    slides = []

    s1 = L01_cover(
        prs,
        title="HLFET",
        tracked_subtitle="Highest Level First with Estimated Times",
        tagline="Static Critical-Path List Scheduling for Dependent Task Graphs (DAGs) on Homogeneous Processors",
        group_label="Distributed & Parallel Processing  ·  Group 6",
        team_names=TEAM_NAMES,
        transition="fade",
    )
    s1.notes_slide.notes_text_frame.text = (
        "Good morning everyone. We are Group 6, presenting HLFET — Highest Level First with Estimated Times — "
        "a classic static list scheduling algorithm for dependent DAG workloads on homogeneous multiprocessors."
    )
    slides.append(s1)

    s2 = L02_toc_roadmap(
        prs,
        title_line1="TABLE OF",
        title_line2="CONTENTS",
        items=ROADMAP_ITEMS,
        footer_right="GROUP 6  ·  8-PART ROADMAP",
        transition="cover_left",
    )
    s2.notes_slide.notes_text_frame.text = (
        "Our presentation follows one continuous engineering story across 8 tightly scoped parts — "
        "moving from formal DAG modeling and static b-level intuition to one unified 9-task worked example, "
        "Gantt chart performance analysis, a High-CCR counterexample, head-to-head comparison against ETF/MCP/HEFT/LPT, "
        "and real-world applicability."
    )
    slides.append(s2)

    s3 = L03_cinematic_banner(
        prs,
        title="INTRODUCTION",
        subtitle="Parallel Task Scheduling, DAG Dependencies & Static List Scheduling",
        backdrop_motif="circuit_pcb",
        top_kicker="DISTRIBUTED & PARALLEL PROCESSING  ·  GROUP 6",
        transition="cover_down",
    )
    s3.notes_slide.notes_text_frame.text = (
        "Let us begin with the fundamental scheduling problem HLFET solves and how it differs from OS CPU scheduling."
    )
    slides.append(s3)

    return slides
