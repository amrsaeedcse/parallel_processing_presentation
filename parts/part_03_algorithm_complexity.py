"""Part 03 — Algorithm Mechanics, Pseudocode & Complexity Analysis.

Owner: Ahmed Hassan Mohamed Mostafa
Slides: 3 (Target: 3, Hard Cap: 4)
"""

from __future__ import annotations

import re

from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

from core.layouts import L07_code_formula, L11_white_card_chart, L16_process_rail

_LRE = "\u202A"
_RLE = "\u202B"
_PDF = "\u202C"

# Match Big-O formulas, parenthesized English terms, and Latin spans to keep strictly LTR inside RTL Arabic lines
_LTR_SPAN_RE = re.compile(
    r"(?:O\([^)]+\)|\([A-Za-z][A-Za-z0-9\s\-+×²/]*\)|[A-Za-z][A-Za-z0-9_.\-²]*(?:\s+[A-Za-z0-9_.\-²]+)*)"
)


def _set_spaced_notes(slide, blocks: list[tuple[str, bool]]) -> None:
    """Write spacious RTL Arabic/bilingual notes with clean bidirectional runs for English & Big-O terms."""
    text_frame = slide.notes_slide.notes_text_frame
    text_frame.clear()
    for index, (text, is_heading) in enumerate(blocks):
        paragraph = text_frame.paragraphs[0] if index == 0 else text_frame.add_paragraph()
        is_arabic = any("\u0600" <= char <= "\u06ff" for char in text)
        # Keep every line right-aligned for cohesive RTL reading in Presenter View;
        # keep pure-English headings LTR internally so "1. Unlocking" and "O(V + E)" never mirror.
        paragraph.alignment = PP_ALIGN.RIGHT
        paragraph_properties = paragraph._p.get_or_add_pPr()
        paragraph_properties.set("rtl", "1" if is_arabic else "0")
        paragraph.space_before = Pt(4 if is_heading else 0)
        paragraph.space_after = Pt(6 if is_heading else 10)
        paragraph.line_spacing = 1.25

        if not is_arabic:
            run = paragraph.add_run()
            run.text = f"{_LRE}{text}{_PDF}"
            run.font.name = "Arial"
            run.font.size = Pt(14)
            run.font.bold = is_heading
            rpr = run._r.get_or_add_rPr()
            rpr.set("rtl", "0")
            rpr.set("lang", "en-US")
            continue

        # Split mixed Arabic + English/math text into properly tagged RTL & LTR runs
        pos = 0
        for match in _LTR_SPAN_RE.finditer(text):
            if match.start() > pos:
                ar_run = paragraph.add_run()
                ar_run.text = text[pos : match.start()]
                ar_run.font.name = "Arial"
                ar_run.font.size = Pt(14)
                ar_run.font.bold = is_heading
                ar_rpr = ar_run._r.get_or_add_rPr()
                ar_rpr.set("rtl", "1")
                ar_rpr.set("lang", "ar-EG")
            en_run = paragraph.add_run()
            en_run.text = f"{_LRE}{match.group(0)}{_PDF}"
            en_run.font.name = "Arial"
            en_run.font.size = Pt(14)
            en_run.font.bold = is_heading
            en_rpr = en_run._r.get_or_add_rPr()
            en_rpr.set("rtl", "0")
            en_rpr.set("lang", "en-US")
            pos = match.end()
        if pos < len(text):
            tail_run = paragraph.add_run()
            tail_run.text = text[pos:]
            tail_run.font.name = "Arial"
            tail_run.font.size = Pt(14)
            tail_run.font.bold = is_heading
            tail_rpr = tail_run._r.get_or_add_rPr()
            tail_rpr.set("rtl", "1")
            tail_rpr.set("lang", "ar-EG")


def build_part_03(prs) -> list:
    slides = []

    # Slide 1: Simple execution recipe, using the b-levels introduced in Part 02.
    s1 = L07_code_formula(
        prs,
        title_white="ALGORITHM",
        title_teal="PSEUDOCODE",
        code_title="HLFET — turn priorities into a schedule",
        code_lines=[
            "INPUT: Task graph, b-level scores from Part 02, and P processors",
            "OUTPUT: A processor and start/finish time for every task",
            "",
            "1. READY  = tasks whose parents have all been scheduled",
            "2. Choose the READY task with the highest b-level",
            "3. Pick the processor where it can start soonest",
            "4. START  = later of: processor free time, parent finish time",
            "5. FINISH = START + task time; save the placement",
            "6. Add newly unblocked tasks to READY; repeat",
            "",
            "Continue until every task has a place in the schedule.",
        ],
        insights=[
            (
                "READY means unblocked",
                "A task becomes ready after all its parents have been placed in the schedule.",
            ),
            (
                "Respect dependencies",
                "It still waits until its parents finish, even if a processor is free earlier.",
            ),
            (
                "One placement at a time",
                "Once placed, a task stays put. This is the schedule we will trace in Part 04.",
            ),
        ],
        part_tag="PART 03  ·  AHMED HASSAN",
        subtitle="Use Part 02's priorities to decide which ready task runs next",
        footer_right="PART 03  ·  AHMED HASSAN",
        transition="cover_left",
    )
    _set_spaced_notes(s1, [
        ("الهدف من السلايد", True),
        ("بعد ما حسبنا الـ b-level لكل تاسك في Part 02، هنا بنحوّل الأولويات دي لجدول تنفيذ فعلي على عدد P من الـ processors.", False),
        ("خطوات الـ Loop من 1 لـ 6", True),
        ("1. بنجمع في قائمة READY كل التاسكات اللي الـ parents بتوعها اتجدولوا خلاص.", False),
        ("2. بنسحب من READY التاسك صاحبة أعلى b-level، وبنختارلها الـ processor اللي تقدر تبدأ عليه بدري.", False),
        ("3. وقت البداية START بيكون المتأخر بين حاجتين: وقت ما الـ processor يفضى، أو وقت ما آخر parent يخلص — لأن حتى لو الـ processor فاضي بدري، لازم نستنى كل اللي قبلها يخلص.", False),
        ("4. بنحسب وقت النهاية FINISH بجمع START مع وقت التاسك، ونسجل مكانها في الجدول، ونضيف التاسكات الجديدة اللي اتفتحت لقائمة READY ونكرر لحد ما كله يخلص.", False),
        ("READY means unblocked", True),
        ("التاسك بتبقى جاهزة أول ما كل اللي قبلها يتجدولوا.", False),
        ("Respect dependencies", True),
        ("بنحترم الاعتمادية ومبنبدأش أي تاسك قبل ما الـ parents يخلصوا.", False),
        ("One placement at a time", True),
        ("أي تاسك بتتحط في مكانها مبتتغيرش تاني، وده نفس الجدول اللي هنعمله trace في Part 04.", False),
    ])
    slides.append(s1)

    # Slide 2: Four practical rules that make the schedule unambiguous.
    s2 = L16_process_rail(
        prs,
        title_line1="EXECUTION",
        title_line2="MECHANICS",
        steps=[
            (
                "1. Unlocking",
                "A task joins READY after all its parent tasks have been placed in the schedule.",
            ),
            (
                "2. Priority Queue",
                "Keep READY tasks ordered by b-level; choose the one with the highest priority.",
            ),
            (
                "3. Tie-Breaking",
                "If priorities tie, choose the lower task number. Part 04 uses this for T3 and T4.",
            ),
            (
                "4. Non-Insertion",
                "A task is added after the processor's current work; HLFET does not go back to fill an earlier idle gap.",
            ),
        ],
        part_tag="PART 03  ·  AHMED HASSAN",
        footer_right="PART 03  ·  AHMED HASSAN",
        transition="cover_left",
    )
    _set_spaced_notes(s2, [
        ("1. Unlocking", True),
        ("التاسك مبتدخلش قائمة READY غير لما كل الـ parents بتوعها يتجدولوا.", False),
        ("2. Priority Queue", True),
        ("بنحافظ على التاسكات الجاهزة مترتبة بالـ b-level جوا Priority Queue عشان نسحب أعلى أولوية علطول.", False),
        ("3. Tie-Breaking", True),
        ("لو اتنين تاسك تساووا في الـ b-level، بنختار صاحبة الرقم الأصغر عشان القرار يبقى ثابت، وده هيظهر مع T3 و T4 في Part 04.", False),
        ("4. Non-Insertion", True),
        ("أي تاسك جديدة بتتضاف بعد شغل الـ processor الحالي؛ الخوارزمية مبترجعش لورا تملى فجوات فاضية قديمة (idle gaps) عشان متضيعش وقت في التدوير.", False),
    ])
    slides.append(s2)

    # Slide 3: Keep the complexity story to what is needed to understand its practical cost.
    s3 = L11_white_card_chart(
        prs,
        card_title="COMPLEXITY",
        card_sections=[
            (
                "Priority pass: O(V + E)",
                "Visit each task and link once to calculate the priorities.",
            ),
            (
                "Queue + processor checks",
                "O(V log V) to order tasks, plus O(V × P) to check processors.",
            ),
            (
                "Total time and memory",
                "Time: O(V log V + E + V×P). Sparse graph, fixed P: O(V log V + E). Dense graph, P≤V: O(V²). Memory: O(V + E + P).",
            ),
        ],
        categories=["V = 10", "V = 50", "V = 100", "V = 200"],
        series_list=[
            ("HLFET work (approx. V²)", [100, 2500, 10000, 40000]),
        ],
        chart_title="ILLUSTRATIVE WORK AS TASK COUNT GROWS (P = 4)",
        chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED,
        part_tag="PART 03  ·  AHMED HASSAN",
        footer_right="PART 03  ·  AHMED HASSAN",
        transition="cover_left",
    )
    _set_spaced_notes(s3, [
        ("Priority pass — O(V + E)", True),
        ("بنعدي على كل تاسك وسهم مرة واحدة عشان نحسب الأولويات.", False),
        ("Queue + processor checks — O(V log V + V × P)", True),
        ("ترتيب التاسكات في الـ Queue بياخد O(V log V)، وفحص الـ processors لكل تاسك بياخد O(V × P).", False),
        ("Total Time Complexity", True),
        ("المعادلة الكاملة للوقت هي O(V log V + E + V × P). لو الجراف خفيف (Sparse) بتتبسط لـ O(V log V + E)، ولو كثيف (Dense) وعدد الـ processors أقل من أو يساوي V بتوصل لأسوأ حالة وهي O(V²) — وزي ما واضح في الرسم، ده أسرع بكتير من ETF و MCP.", False),
        ("Total Memory Complexity", True),
        ("الذاكرة المطلوبة بتاخد O(V + E + P) بس.", False),
    ])
    slides.append(s3)

    return slides
