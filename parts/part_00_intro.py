"""Part 00 (Shared / Coordinator-Owned): Cover & Table of Contents Roadmap."""

from __future__ import annotations

import re

from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

from core.layouts import L01_cover, L02_toc_roadmap

_LRE = "\u202A"
_PDF = "\u202C"

_LTR_SPAN_RE = re.compile(
    r"(?:O\([^)]+\)|[A-Za-z]\s*=\s*\([^)]+\)|\([A-Za-z][A-Za-z0-9\s\-+×²/=≥,.:]*\)|[A-Za-z][A-Za-z0-9_.\-²]*(?:\s*(?:=|≥|->)\s*[A-Za-z0-9_.\-²]+|\s+[A-Za-z0-9_.\-²]+)*)"
)


def _set_rtl_notes(slide, blocks: list[tuple[str, bool]]) -> None:
    """Write clean RTL Egyptian Arabic speaker notes with isolated LTR runs for English & math terms."""
    tf = slide.notes_slide.notes_text_frame
    tf.clear()
    for index, (text, is_heading) in enumerate(blocks):
        p = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        is_arabic = any("\u0600" <= ch <= "\u06ff" for ch in text)
        p.alignment = PP_ALIGN.RIGHT
        p._p.get_or_add_pPr().set("rtl", "1" if is_arabic else "0")
        p.space_before = Pt(4 if is_heading else 0)
        p.space_after = Pt(6 if is_heading else 10)
        p.line_spacing = 1.25

        if not is_arabic:
            run = p.add_run()
            run.text = f"{_LRE}{text}{_PDF}"
            run.font.name = "Arial"
            run.font.size = Pt(14)
            run.font.bold = is_heading
            rpr = run._r.get_or_add_rPr()
            rpr.set("rtl", "0")
            rpr.set("lang", "en-US")
            continue

        pos = 0
        for match in _LTR_SPAN_RE.finditer(text):
            if match.start() > pos:
                ar_run = p.add_run()
                ar_run.text = text[pos : match.start()]
                ar_run.font.name = "Arial"
                ar_run.font.size = Pt(14)
                ar_run.font.bold = is_heading
                ar_rpr = ar_run._r.get_or_add_rPr()
                ar_rpr.set("rtl", "1")
                ar_rpr.set("lang", "ar-EG")
            en_run = p.add_run()
            en_run.text = f"{_LRE}{match.group(0)}{_PDF}"
            en_run.font.name = "Arial"
            en_run.font.size = Pt(14)
            en_run.font.bold = is_heading
            en_rpr = en_run._r.get_or_add_rPr()
            en_rpr.set("rtl", "0")
            en_rpr.set("lang", "en-US")
            pos = match.end()
        if pos < len(text):
            tail_run = p.add_run()
            tail_run.text = text[pos:]
            tail_run.font.name = "Arial"
            tail_run.font.size = Pt(14)
            tail_run.font.bold = is_heading
            tail_rpr = tail_run._r.get_or_add_rPr()
            tail_rpr.set("rtl", "1")
            tail_rpr.set("lang", "ar-EG")


TEAM_NAMES = [
    "Omar Abdelsalam Afifi",
    "Amr Abdelazeem Saeed",
    "Ahmed Hassan Mostafa",
    "Omar Mounir Arafa",
    "Omar Mohamed Fawzy",
    "Amr Khaled Tawfik",
    "Ali Mohamed Omara",
    "Omar Ahmed Mashhour",
]

ROADMAP_ITEMS = [
    ("01", "Problem & DAG Model", "Omar Abdelsalam"),
    ("02", "HLFET & Static b-level", "Amr Abdelazeem"),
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
    _set_rtl_notes(s1, [
        ("السلام عليكم النهارده هنتكلم عن خوارزمية Highest Level First with Estimated Times.", False),
        ("هنتكلم عنها أعمق شوية: نثبّت الأول الـ System Model والفرضيات اللي بتشتغل تحتها، وبعدين نشوف بالأرقام إمتى بتطلع حل Optimal وإمتى بالظبط بتقع، ونربطها بباقي خوارزميات الكورس والواقع العملي.", False),
    ])
    slides.append(s1)

    s2 = L02_toc_roadmap(
        prs,
        title_line1="TABLE OF",
        title_line2="CONTENTS",
        items=ROADMAP_ITEMS,
        footer_right="GROUP 6  ·  8-PART ROADMAP",
        transition="cover_left",
    )
    _set_rtl_notes(s2, [
        ("عشان تكون الصورة واضحة من الأول، البرزنتيشن بتاعتنا مبنية كقصة واحدة على 8 أجزاء:", False),
        ("في Part 1 هنعرّف مشكلة الـ Parallel DAG Scheduling، ونفرقها عن الـ OS Scheduling، ونحدد الـ System Model.", False),
        ("بعد كده هنشرح فكرة الـ HLFET ومعادلة الـ Static b-level، وبعدها ندخل على الـ Pseudocode والـ Complexity بتاعتها في O(V²).", False),
        ("وبعد كده في Part 4,5 هناخد مثال عملي من 9 تاسكات على 3 Cores، نحسبه خطوة بخطوة ونرسم الـ Gantt Chart ونقيّم الأداء بالـ Speedup والـ Efficiency والـ SLR.", False),
        ("وفي الجزء الأخير، هنشوف بالأرقام إزاي HLFET بتقع لما تكلفة النقل تزيد (High-CCR)، وبعد كده هنقارن الالجوريزم بباقي الالجورزمز زي الـ ETF و MCP و HEFT و LPT، وفي النهاية هنقفل بتطبيقها في الأنظمة الحقيقية.", False),
    ])
    slides.append(s2)

    return slides
