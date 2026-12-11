"""Part 05 — Worked Example (Part B): Scheduling Trace, Gantt Chart & Performance Metrics.

Owner: Omar Mohamed Fawzy Fahmy Morsi Aboelenein
Slides: 3 (Target: 3, Hard Cap: 4)
All numbers locked to AGENTS.md Section 6.1 (Single Source of Truth).
"""

from __future__ import annotations

import re

from pptx.enum.text import PP_ALIGN

from core.layouts import L10_gantt_stage, L12_comparison_table, L13_metric_rings

_LRE = "\u202A"
_RLE = "\u202B"
_PDF = "\u202C"

# Match Latin/numeric/math spans (equations, arrows, underscored identifiers, T∞) to isolate as LTR inside RTL lines
_LTR_SPAN_RE = re.compile(
    r"[A-Za-z0-9][A-Za-z0-9_.\-/:%∞]*(?:(?:\s*(?:->|=|/|\bx\b)\s*|\s+)[A-Za-z0-9][A-Za-z0-9_.\-/:%∞]*)*"
)


def _set_rtl_notes(slide, text: str) -> None:
    """Write Arabic/bilingual speaker notes with proper RTL direction, right alignment, and Unicode bidi controls."""
    formatted_lines = []
    for line in text.split("\n"):
        if line.strip():
            isolated = _LTR_SPAN_RE.sub(lambda m: f"{_LRE}{m.group(0)}{_PDF}", line)
            formatted_lines.append(f"{_RLE}{isolated}{_PDF}")
        else:
            formatted_lines.append("")

    tf = slide.notes_slide.notes_text_frame
    tf.text = "\n".join(formatted_lines)
    for p in tf.paragraphs:
        p.alignment = PP_ALIGN.RIGHT
        p._p.get_or_add_pPr().set("rtl", "1")

# Exact verified HLFET schedule on Canonical 9-Task DAG (AGENTS.md Section 6.1)
CANONICAL_GANTT_BARS = [
    ("T1", 1, 0,  2,  "white"),
    ("T2", 1, 2,  6,  "white"),
    ("T3", 2, 2,  5,  "teal"),
    ("T4", 3, 2,  7,  "outline"),
    ("T5", 1, 6,  12, "white"),
    ("T6", 2, 6,  9,  "teal"),
    ("T7", 3, 7,  11, "outline"),
    ("T8", 1, 12, 15, "white"),
    ("T9", 1, 15, 17, "white"),
]


def build_part_05(prs) -> list:
    slides = []

    # Slide 1: Step-by-Step 9-Row Execution Trace Table
    s1 = L12_comparison_table(
        prs,
        title_white="STEP-BY-STEP",
        title_teal="SCHEDULING TRACE",
        headers=["Step", "Ready Queue (b-level)", "Chosen", "Proc", "[Start, End]", "Key Event"],
        rows=[
            ["1", "T1(17)", "T1", "P1", "[0, 2]", "Entry task starts at t=0"],
            ["2", "T2(15), T3(11), T4(11)", "T2", "P1", "[2, 6]", "Highest b-level (critical path)"],
            ["3", "T3(11), T4(11)", "T3", "P2", "[2, 5]", "Tie-break: T3 < T4"],
            ["4", "T4(11)", "T4", "P3", "[2, 7]", "All 3 cores now busy"],
            ["5", "T5(11), T6(8)", "T5", "P1", "[6, 12]", "Unlocked when T2 finishes at t=6"],
            ["6", "T6(8)", "T6", "P2", "[6, 9]", "P2 waited [5,6] for T2 output"],
            ["7", "T7(6)", "T7", "P3", "[7, 11]", "Unlocked when T4 finishes at t=7"],
            ["8", "T8(5)", "T8", "P1", "[12, 15]", "Waits for T5(12) & T6(9)"],
            ["9", "T9(2)", "T9", "P1", "[15, 17]", "Exit task finishes -> C_max = 17"],
        ],
        highlight_row=8,
        col_widths=[1.1, 4.4, 1.5, 1.3, 2.2, 7.3],
        part_tag="PART 05  ·  OMAR FAWZY",
        subtitle="Exact Phase 2 execution on P1, P2, P3 using Part 04's static b-level priority queue",
        footer_right="PART 05  ·  OMAR MOHAMED FAWZY",
        transition="cover_left",
    )
    _set_rtl_notes(
        s1,
        "بعد ما جهزنا في Phase 1 الـ Static b-level لكل Task ورتّبناهم في الـ Priority Queue\n"
        "دلوقتي هنبدأ في Phase 2\n"
        "فيها بنطبّق الـ HLFET فعلياً\n"
        "ونوزع الـ 9 Tasks على الـ 3 Homogeneous Processors اللي عندنا وهما P1 و P2 و P3\n"
        "خلينا نمشي مع الجدول خطوة بخطوة ونركز على أهم الأحداث\n\n"
        "- في Step 1 عندنا بس T1 في الـ Ready Queue بقيمة b-level بتساوي 17\n"
        "فبتبدأ على P1 من 0 لـ 2\n\n"
        "- أول ما T1 تخلص عند 2 بتفتحلي 3 Tasks مع بعض\n"
        "وهما T2 بـ 15 و T3 بـ 11 و T4 بـ 11\n\n"
        "- في Step 2 بنختار أعلى b-level وهي T2 لأنها على الـ Critical Path\n"
        "وبتدخل على P1 من 2 لـ 6\n\n"
        "- في Step 3 بيقابلنا هنا Tie-Break يعني تعادل بين T3 و T4 لأن الاتنين الـ b-level بتاعهم 11\n"
        "وزي ما اتفقنا في الـ Mechanics بنفك التعادل بالأصغر في رقم الـ ID\n"
        "فـ T3 تسبق وتاخد P2 من 2 لـ 5\n"
        "وفي Step 4 تدخل T4 على P3 من 2 لـ 7\n"
        "وبكده الـ 3 Cores بقوا شغالين بالتوازي\n\n"
        "- لما T2 تخلص عند 6 بتفتح T5 بـ 11 و T6 بـ 8\n"
        "فـ T5 الأعلى بتكمل على P1 من 6 لـ 12\n"
        "أما T6 فبتدخل على P2 من 6 لـ 9\n"
        "وهنا نلاحظ تريكة مهمة إن P2 كان فاضي من عند 5 بعد ما خلّص T3\n"
        "بس اضطر يستنى وحدة وقت من 5 لـ 6\n"
        "عشان T6 معتمدة على داتا جاية من T2 اللي مخلصتش غير عند 6\n"
        "وده تطبيق للـ Data-Ready Constraint\n\n"
        "- بعد كده في Step 7 لما T4 تخلص عند 7 بتفتح T7\n"
        "فتشتغل على P3 من 7 لـ 11\n\n"
        "- في Step 8 عندنا T8 مستنية الاتنين اللي قبلها يخلصوا\n"
        "يعني T5 عند 12 و T6 عند 9\n"
        "فتبدأ عند الأكبر فيهم اللي هو 12 على P1 وتخلص عند 15\n\n"
        "- وأخيراً في Step 9 الـ Exit Task T9 تبدأ عند 15 وتخلص عند 17\n"
        "وبكده يبقى إجمالي وقت التنفيذ أو الـ Makespan اللي هو C_max بتاعنا هو 17 وحدة وقت",
    )
    slides.append(s1)

    # Slide 2: Full Animated Gantt Chart across P1, P2, P3
    s2 = L10_gantt_stage(
        prs,
        title_white="ANIMATED",
        title_teal="GANTT CHART (P = 3)",
        num_procs=3,
        makespan=17,
        bars=CANONICAL_GANTT_BARS,
        kpis=[
            ("17", "Makespan (C_max)"),
            ("32", "Sequential Work (T1)"),
            ("19", "Total Idle Units"),
            ("1.00", "SLR (Optimal Bound)"),
        ],
        part_tag="PART 05  ·  OMAR FAWZY",
        subtitle="Entire Critical Path (T1->T2->T5->T8->T9) runs back-to-back on P1 with zero stalls",
        footer_right="PART 05  ·  OMAR MOHAMED FAWZY",
        transition="cover_left",
    )
    _set_rtl_notes(
        s2,
        "عشان نشوف الجدول ده بشكل أوضح دي رسمة الـ Gantt Chart\n"
        "بتورينا التنفيذ الزمني على الـ 3 Processors من لحظة 0 لحد 17\n"
        "أهم حاجة نلاحظها هنا هي\n\n"
        "- عند P1 هتلاقيه هو الـ Critical Path بالكامل T1 -> T2 -> T5 -> T8 -> T9\n"
        "لو بصينا عليه هنلاقي إنه اشتغل ورا بعضه من 0 لـ 17 بـ Zero Stalls\n"
        "يعني ولا ثانية انتظار أو تعطيل واحدة على المسار الحرج\n"
        "وده اللي خلّى الـ HLFET ينجح هنا\n\n"
        "- في نفس الوقت P2 و P3 شالوا الـ Parallel Tasks التانية في الخلفية\n"
        "عندنا T3 و T6 على P2\n"
        "وعندنا T4 و T7 على P3\n"
        "وهتلاقي الفجوة الصغيرة اللي اتكلمنا عنها على P2 بين 5 و 6 وهي مستنية T2\n\n"
        "- وفي الآخر تحت ملخص الأرقام الأساسية من الرسمة دي\n"
        "خلصنا في Makespan = 17 من أصل شغل كلي 32 وحدة وقت\n"
        "مع 19 وحدة وقت Idle\n"
        "وقدرنا نوصل لـ SLR = 1.00\n"
        "وخلينا في السلايد الجاية نفهم الأرقام دي معناها إيه بالظبط",
    )
    slides.append(s2)

    # Slide 3: Template Slide 10 Overlapping Metric Rings — Quantitative Evaluation
    s3 = L13_metric_rings(
        prs,
        title_line1="PERFORMANCE",
        title_line2="METRICS",
        description=(
            "Evaluating our HLFET schedule across standard parallel processing benchmarks confirms "
            "that HLFET hits the exact theoretical lower bound (SLR = 1.00) when communication cost is zero."
        ),
        rings=[
            ("1.00", "SLR (Optimal!)", "NEON_CYAN"),
            ("1.88x", "Speedup (S_3)", "CYBER_TEAL"),
            ("62.7%", "Efficiency (E_3)", "LIGHT_CARD"),
        ],
        bottom_notes=[
            "Speedup    S_3 = T1 / C_max = 32 / 17 = 1.88x",
            "Efficiency E_3 = S_3 / P    = 1.88 / 3 = 62.7%",
            "SLR        = C_max / T_inf  = 17 / 17 = 1.00 (Optimal)",
            "Idle Time  = (3 x 17) - 32  = 19 units (37.3%)",
        ],
        part_tag="PART 05  ·  OMAR FAWZY",
        footer_right="PART 05  ·  OMAR MOHAMED FAWZY",
        transition="cover_left",
    )
    _set_rtl_notes(
        s3,
        "عشان نقيّم كفاءة الجدول اللي طلّعه الـ HLFET بشكل علمي\n"
        "بنحسب أهم مقاييس الأداء في الـ Parallel Processing\n\n"
        "- أول حاجة الـ Speedup أو S_3\n"
        "وده بيقيس إحنا سرّعنا البرنامج كام مرة لما استخدمنا 3 Processors بدل واحد\n"
        "بنقسم الـ Sequential Work اللي هو T1 على الـ Makespan اللي هو C_max\n"
        "الـ T1 هو مجموع أوقات الـ 9 Tasks لو اشتغلوا ورا بعض على بروسيسور واحد بس وكان 32\n"
        "والـ C_max هو الوقت الفعلي اللي خلصنا فيه على الـ 3 Processors وكان 17\n"
        "فبيطلع 1.88x يعني سرّعنا البرنامج تقريباً مرتين إلا شوية\n\n"
        "- تاني حاجة الـ Efficiency أو E_3 ودي بتقيس استغلالنا للـ Hardware\n"
        "بنقسم الـ Speedup على عدد البروسيسورات P اللي هو 3 فتطلع 62.7%\n"
        "وبالتبعية الـ Idle Time هو الوقت اللي البروسيسورات كانت واقفة فيه فاضية\n"
        "بيكون إجمالي الوقت المتاح للـ 3 Cores يعني 3 x 17 = 51 ناقص الشغل الفعلي 32\n"
        "يدينا 19 وحدة وقت يعني 37.3% من الوقت\n\n"
        "- تالت وأهم مقياس لذكاء الألجوريثم هو الـ SLR اختصار Schedule Length Ratio\n"
        "بنقسم فيه الـ Makespan اللي هو C_max على الـ T∞\n"
        "والـ T∞ هو طول الـ Critical Path أو أقصر وقت ممكن نظرياً حتى لو جبت عدد لا نهائي من البروسيسورات\n"
        "وكان 17\n"
        "فـ 17 / 17 = 1.00 وده معناه إن الحل Optimal تماماً\n\n"
        "- وهنا ممكن يجي في بالنا سؤال مهم جداً\n"
        "إزاي بنقول إن الحل Optimal وإن SLR = 1.00\n"
        "وفي نفس الوقت عندنا 19 وحدة Idle والـ Efficiency 62.7% بس؟\n"
        "الإجابة ببساطة إن الـ Idle Time ده مش عيب أو تقصير في الـ HLFET\n"
        "ده ناتج عن طبيعة الـ Dependencies في الـ DAG نفسه\n"
        "لأن بداية البرنامج T1 ونهايته T8 و T9 أجزاء تسلسلية مينفعش يشتغل معاها حاجة تانية\n"
        "فـ P2 و P3 مجبرين يقفوا فاضيين\n"
        "لكن من ناحية الجدولة مستحيل أي ألجوريثم تاني يخلص الـ DAG ده في أقل من 17 وحدة وقت",
    )
    slides.append(s3)

    return slides
