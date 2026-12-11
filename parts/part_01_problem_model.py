"""Part 01 — Problem Context, DAG Model & List Scheduling.

Owner: Omar Abdelsalam Abdelfattah Mohamed Afifi
Slides: 3 (Target: 3, Hard Cap: 4)
  - Slide 1: What is Parallel DAG Scheduling? (Circuit PCB + 4 Floating Pillars)
  - Slide 2: OS vs. DAG Scheduling (High-Contrast White vs. Teal Split)
  - Slide 3: System Model & Two-Phase List Scheduling (3D Gear + White/Black/Teal Triad)
"""

from __future__ import annotations

import re

from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

from core.layouts import L04_circuit_pillars, L06_white_teal_split, L08_triad_cards

_LRE = "\u202A"
_PDF = "\u202C"

_LTR_SPAN_RE = re.compile(
    r"(?:[A-Za-z]\s*=\s*\([^)]+\)|\([A-Za-z][A-Za-z0-9\s\-+×²/=≥,.]*\)|[A-Za-z][A-Za-z0-9_.\-²]*(?:\s*(?:=|≥|->)\s*[A-Za-z0-9_.\-²]+|\s+[A-Za-z0-9_.\-²]+)*)"
)


def _set_rtl_notes(slide, blocks: list[tuple[str, bool]]) -> None:
    """Write clean RTL Arabic/bilingual speaker notes with separate LTR runs for English & math terms."""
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


def build_part_01(prs) -> list:
    slides = []

    # Slide 1: Template Slide 4 — Circuit PCB + 4 Floating Pillars
    s1 = L04_circuit_pillars(
        prs,
        title_top_light="WHAT IS",
        title_bottom_teal="PARALLEL DAG SCHEDULING?",
        pillars=[
            ("1.", "Minimize Makespan", "Finish the entire parallel application in the shortest possible total execution time."),
            ("2.", "NP-Complete", "Finding the optimal DAG schedule on P ≥ 2 cores is NP-complete — fast heuristics are essential."),
            ("3.", "Precedence Order", "Subtasks depend on parent outputs; a task only unlocks once every parent finishes."),
            ("4.", "Balanced Cores", "Keep multiple processors busy together with minimal idle waiting time."),
        ],
        bottom_caption="Goal: Coordinate dependent subtasks of a single parallel program across multiple cores as fast as possible.",
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        footer_right="PART 01  ·  OMAR ABDELSALAM",
        transition="cover_left",
    )
    _set_rtl_notes(s1, [
        ("الافتتاحية (ليه الموضوع ده مهم؟)", True),
        ("لما يكون عندنا برنامج تقيل زي معالجة صور أو محاكاة علمية، بنقسمه لمجموعة subtasks مرتبطة ببعض ونشغّلها على أكتر من Core عشان نخلّص البرنامج كله في أقل وقت ممكن.", False),
        ("1. Minimize Makespan", True),
        ("هدفنا الأساسي نقلّل إجمالي وقت البرنامج من أول تاسك لحد آخر تاسك (Makespan).", False),
        ("2. NP-Complete", True),
        ("مشكلة إيجاد الجدول المثالي على 2 Cores أو أكتر هي مسألة NP-Complete — يعني مينفعش نجرّب كل الاحتمالات، فلازم نستخدم heuristics ذكية وسريعة.", False),
        ("3. Precedence Order", True),
        ("التاسكات هنا معتمدة على بعض؛ مينفعش تاسك تبدأ قبل ما كل اللي قبلها (parents) يخلصوا.", False),
        ("4. Balanced Cores", True),
        ("عشان نستفيد فعلاً من الـ Parallelism لازم نوزع الشغل صح ونقلّل وقت انتظار الكورز الفاضية.", False),
    ])
    slides.append(s1)

    # Slide 2: Template Slide 6 — High-Contrast White vs Teal Split (OS vs DAG Scheduling)
    s2 = L06_white_teal_split(
        prs,
        right_title_line1="OS vs. DAG",
        right_title_line2="SCHEDULING",
        right_summary=(
            "Don't confuse parallel task scheduling with OS CPU schedulers like Round Robin — "
            "they solve opposite problems at different layers."
        ),
        white_top=(
            "OS Schedulers (RR / SJF)",
            "Manage independent processes and threads dynamically at runtime with no dependency graph.",
        ),
        white_bottom=(
            "Preemptive & Fair",
            "Time-slice CPU cores for fairness and user responsiveness, paying context-switch overhead.",
        ),
        teal_top=(
            "Parallel DAG Scheduling",
            "Schedules dependent subtasks of ONE parallel program using its known task graph.",
        ),
        teal_bottom=(
            "Non-Preemptive & Fast",
            "Runs each subtask to completion on its assigned core to minimize total Makespan.",
        ),
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        footer_right="PART 01  ·  OMAR ABDELSALAM",
        transition="cover_left",
    )
    _set_rtl_notes(s2, [
        ("نقطة تمييز مهمة قدام الدكتورة", True),
        ("ناس كتير بتفتكر إن الجدولة هنا شبه Round Robin أو SJF بتوع الـ Operating System — بس الفرق جوهري جداً.", False),
        ("OS Schedulers (RR / SJF)", True),
        ("بتدير برامج مستقلة ملهاش علاقة ببعض بتوصل وقت التشغيل (Dynamic)، وبتشتغل Preemptive يعني تقطع البروسيس وتبدّل بينهم عشان العدالة وسرعة الاستجابة.", False),
        ("Parallel DAG Scheduling", True),
        ("بتدير أجزاء معتمدة على بعض لبرنامج واحد بس، وبتشتغل Non-Preemptive — التاسك بتخش على الـ Core وتكمل للآخر من غير تقطيع عشان نقلّل إجمالي وقت البرنامج (Makespan).", False),
    ])
    slides.append(s2)

    # Slide 3: Template Slide 8 — 3D Gear + White/Black/Teal Triad (System Model & List Scheduling)
    s3 = L08_triad_cards(
        prs,
        bottom_title="SYSTEM MODEL",
        bottom_summary=(
            "Every list scheduler shares Phase 2 —\n"
            "the real challenge is Phase 1: how should we rank task priorities?"
        ),
        cards_data=[
            (
                "Task Graph DAG\nG = (V, E, w)",
                "Nodes V are subtasks with weights w(i). Directed acyclic edges E enforce precedence with zero cycles or deadlocks.",
            ),
            (
                "P Homogeneous\nProcessors",
                "All P identical cores run at equal speed, assuming negligible transfer delay between cores (c\u00a0=\u00a00).",
            ),
            (
                "Two-Phase List\nScheduling",
                "Phase 1: Assign task priorities.\n\nPhase 2: Map each top ready task to a free core.",
            ),
        ],
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        footer_right="PART 01  ·  OMAR ABDELSALAM",
        transition="cover_left",
    )
    _set_rtl_notes(s3, [
        ("الـ System Model اللي هنشتغل عليه طول البرزنتشن", True),
        ("1. Task Graph DAG — G = (V, E, w)", True),
        ("البرنامج بيتحول لـ Directed Acyclic Graph: كل نود في V هي تاسك ليها وقت تنفيذ متوقع w(i)، وكل سهم في E معناه اعتمادية ومن غير أي cycles عشان ميحصلش deadlock.", False),
        ("2. P Homogeneous Processors (c = 0)", True),
        ("عندنا عدد P من الـ Cores متطابقين في السرعة، وبنفترض إن وقت نقل البيانات بينهم مهمل (c = 0).", False),
        ("3. Two-Phase List Scheduling (تسليم لـ Part 02)", True),
        ("فكرة الـ List Scheduling بتقسم الحل لمرحلتين: Phase 1 ندي كل تاسك أولوية، و Phase 2 ناخد أعلى تاسك جاهزة ونحطها على أول Core فاضي. التحدي الحقيقي كله في Phase 1: نحسب الأولوية دي إزاي؟ وده اللي هيجاوب عليه عمرو عبدالعظيم دلوقتي مع خوارزمية HLFET.", False),
    ])
    slides.append(s3)

    return slides
