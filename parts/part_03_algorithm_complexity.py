"""Part 03 — Algorithm Mechanics, Pseudocode & Complexity Analysis.

Owner: Ahmed Hassan Mohamed Mostafa
Slides: 3 (Target: 3, Hard Cap: 4)
"""

from __future__ import annotations

from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

from core.layouts import L07_code_formula, L11_white_card_chart, L16_process_rail


def _set_spaced_notes(slide, blocks: list[tuple[str, bool]]) -> None:
    """Write spacious RTL Arabic notes and keep standalone formulas LTR."""
    text_frame = slide.notes_slide.notes_text_frame
    text_frame.clear()
    for index, (text, is_heading) in enumerate(blocks):
        paragraph = text_frame.paragraphs[0] if index == 0 else text_frame.add_paragraph()
        paragraph.text = text
        is_arabic = any("\u0600" <= char <= "\u06ff" for char in text)
        paragraph.alignment = PP_ALIGN.RIGHT if is_arabic else PP_ALIGN.LEFT
        paragraph_properties = paragraph._p.get_or_add_pPr()
        paragraph_properties.set("rtl", "1" if is_arabic else "0")
        paragraph.space_before = Pt(2 if is_heading else 0)
        paragraph.space_after = Pt(7 if is_heading else 12)
        paragraph.line_spacing = 1.25
        for run in paragraph.runs:
            run.font.name = "Arial"
            run.font.size = Pt(14)
            run.font.bold = is_heading
            run_properties = run._r.get_or_add_rPr()
            run_properties.set("rtl", "1" if is_arabic else "0")
            run_properties.set("lang", "ar-EG" if is_arabic else "en-US")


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
        ("السلايد الأول: خطوات الخوارزمية", True),
        ("الهدف", True),
        ("بعد ما حسبنا قيمة الأولوية لكل مهمة في الجزء الثاني، هنا بنحوّل الأولويات دي لجدول تنفيذ فعلي على مجموعة من المعالجات.", False),
        ("خطوات التنفيذ", True),
        ("١. بنحط في قائمة المهام الجاهزة كل مهمة اتحدد مكان المهام السابقة لها في الجدول.", False),
        ("٢. بنختار المهمة الجاهزة صاحبة أعلى أولوية، وبعدها نحدد المعالج اللي يسمح لها تبدأ بدري.", False),
        ("٣. وقت البداية هو المتأخر بين وقت ما المعالج يفضى ووقت ما آخر مهمة سابقة تخلص. كده بنحترم الاعتمادية حتى لو فيه معالج فاضي.", False),
        ("٤. بنحسب وقت النهاية بإضافة وقت تنفيذ المهمة لوقت بدايتها، ونسجل مكانها. بعدين بنضيف المهام اللي بقت جاهزة ونكرر لحد ما كل المهام تتجدول.", False),
        ("معنى المهمة الجاهزة", True),
        ("المهمة تبقى جاهزة لما كل المهام السابقة لها يتحدد مكانها في الجدول. ده مش معناه إنها تبدأ فورًا؛ لازم تستنى لحد ما يخلصوا.", False),
        ("احترام الاعتمادية", True),
        ("مبنبدأش أي مهمة قبل ما كل المهام السابقة لها تخلص.", False),
        ("تثبيت مكان المهمة", True),
        ("بعد ما المهمة تتحط في الجدول، مكانها مبيتغيرش. وده نفس الجدول اللي هنتتبعه خطوة بخطوة في الجزء الرابع.", False),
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
        ("السلايد الثاني: قواعد التنفيذ", True),
        ("أولًا: دخول المهمة لقائمة الجاهزين", True),
        ("المهمة مبتدخلش القائمة غير لما يتحدد مكان كل المهام السابقة لها في الجدول.", False),
        ("ثانيًا: اختيار المهمة", True),
        ("بنرتب المهام الجاهزة حسب الأولوية، وبنختار صاحبة الأولوية الأعلى في كل مرة.", False),
        ("ثالثًا: كسر التعادل", True),
        ("لو مهمتين اتساووا في الأولوية، بنختار صاحبة الرقم الأصغر عشان القرار يبقى ثابت. هنشوف ده مع المهمتين ٣ و٤ في الجزء الرابع.", False),
        ("رابعًا: عدم الرجوع للفجوات", True),
        ("الخوارزمية بتحط المهمة بعد الشغل الحالي على المعالج، ومبترجعش تفحص الفجوات القديمة. ده بيبسّط الاختيار، لكنه ممكن يسيب فترات خمول فاضية.", False),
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
        ("السلايد الثالث: التعقيد", True),
        ("معاني الرموز", True),
        ("V", False),
        ("عدد المهام.", False),
        ("E", False),
        ("عدد الروابط بين المهام.", False),
        ("P", False),
        ("عدد المعالجات.", False),
        ("حساب الأولويات", True),
        ("O(V + E)", False),
        ("بنمر على كل مهمة وكل رابط مرة واحدة لحساب الأولويات.", False),
        ("ترتيب الجاهزين وفحص المعالجات", True),
        ("O(V log V + V × P)", False),
        ("ترتيب المهام الجاهزة بياخد الحد الأول، وفحص المعالجات لكل مهمة بياخد الحد الثاني.", False),
        ("التعقيد الكلي للوقت", True),
        ("O(V log V + E + V × P)", False),
        ("في الشبكة قليلة الروابط ومع عدد معالجات ثابت:", False),
        ("O(V log V + E)", False),
        ("في الشبكة الكثيفة، إذا كان عدد المعالجات لا يتجاوز عدد المهام:", False),
        ("O(V²)", False),
        ("الرسم يوضح نمو الشغل مع زيادة عدد المهام. مقارنة هذه الخوارزمية بالخوارزميات الأخرى تأتي في الجزء السابع.", False),
        ("تعقيد الذاكرة", True),
        ("O(V + E + P)", False),
        ("نحتاج هذه المساحة لتخزين المهام والروابط والأولويات وقائمة الجاهزين وحالة المعالجات.", False),
    ])
    slides.append(s3)

    return slides
