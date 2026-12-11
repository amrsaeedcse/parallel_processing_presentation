"""Part 04 — Worked Example (Part A): Canonical 9-Task DAG & Static b-level Trace.

Owner: Omar Mounir Mohamed Arafa
Slides: 3 (Target: 3, Hard Cap: 4)
All numbers locked to AGENTS.md Section 6.1 (Single Source of Truth).
"""

from __future__ import annotations

import re

from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

from core.layouts import L09_dag_stage, L17_pill_rows

_LRE = "\u202A"
_PDF = "\u202C"

# Keep parenthesized English terms, Latin phrases/IDs, and arithmetic expressions strictly LTR inside RTL Arabic lines.
_LTR_SPAN_RE = re.compile(
    r"(?:\([A-Za-z][A-Za-z0-9\s\-+×²/]*\)"
    r"|\d+(?:\s*[+\-=]\s*\d+)+"
    r"|[A-Za-z][A-Za-z0-9_.\-]*(?:\s+[A-Za-z0-9_.\-]+)*)"
)


def _set_rtl_notes(slide, paragraphs: list[tuple[str, bool]]) -> None:
    """Write RTL Arabic speaker notes with clean bidirectional runs for English and math terms."""
    text_frame = slide.notes_slide.notes_text_frame
    text_frame.clear()
    for index, (text, is_heading) in enumerate(paragraphs):
        paragraph = text_frame.paragraphs[0] if index == 0 else text_frame.add_paragraph()
        paragraph.alignment = PP_ALIGN.RIGHT
        ppr = paragraph._p.get_or_add_pPr()
        ppr.set("rtl", "1")
        paragraph.space_before = Pt(4 if is_heading else 0)
        paragraph.space_after = Pt(8 if is_heading else 10)
        paragraph.line_spacing = 1.25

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
    _set_rtl_notes(s1, [
        ("1️⃣ السلايد الأولى (Slide 13) — تعريف الجراف والمسألة", True),
        ("دلوقتي بقى بعد ما شوفنا خطوات الـ HLFET والـ Pseudocode بتاعه، هنطبقه بإيدينا خطوة بخطوة على مثال عملي", False),
        (
            "الجراف اللي قدامنا ده هو الـ Canonical DAG بتاعنا، وبيمثل Pipeline لمعالجة الصور متقسم لـ 9 تاسكات معتمدة على بعض، "
            "من T1 لحد T9، وبيربطهم 12 ايدج . البداية من فوق عند T1 اللي بتستقبل الداتا، وبعدين بتتفرع لـ 3 فروع بالتوازي: "
            "T2 و T3 و T4، وترجع تتجمع تدريجياً من T5 لـ T8 لحد ما نطلع النتيجة النهائية تحت عند T9.",
            False,
        ),
        (
            "إحنا هنشغل البرنامج ده على 3 بروسيسورز (Homogeneous) ليهم نفس السرعة بالظبط، وزي ما اتفقنا في الـ HLFET بنعتبر الكوست "
            "بتاعه نقل الداتا بينهم بصفر. ولو جمعنا أوقات الـ 9 تاسكات دول كلهم هنلاقيهم 32 لو اشتغلوا ورا بعض على بروسيسور واحد.. "
            "هدفنا بقى نشوف إزاي هنقلل الـ 32 دي لأقصى حاجه ممكنه.",
            False,
        ),
    ])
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
    _set_rtl_notes(s2, [
        ("2️⃣ السلايد التانية (Slide 14) — حساب الـ b-level من تحت لفوق", True),
        (
            "عشان نبدأ Phase 1، أول حاجة بنعملها إننا نحسب الـ Static b-level لكل تاسك.. وبما إن الـ b-level بيقيس أطول باث متبقي "
            "لحد نهاية البرنامج، فإحنا بنبدأ الحساب من تحت لفوق (Bottom-Up).",
            False,
        ),
        ("نبص تحت خالص عند T9: مفيش أي تاسك بعدها، فالـ b-level بتاعها هو وقتها بس، يعني بـ 2.", False),
        ("نطلع خطوة لفوق لـ T8 و T7، والاتنين بيسلموا T9: فـ T8 وقتها 3 + 2 تبقى 5، و T7 وقتها 4 + 2 تبقى 6.", False),
        ("نطلع للمستوى اللي بعده عند T6 و T5، والاتنين بيسلموا T8 اللي جايبة 5: فـ T6 تاخد 3 + 5 تبقى 8، و T5 تاخد 6 + 5 تبقى 11.", False),
        ("نركز بقى في المستوى التاني بتاع التفرع:", False),
        ("• عندنا T4 بتسلم T7 بس، فتاخد 5 + 6 تبقى 11.", False),
        (
            "• طب T3؟ طالع منها سهمين، واحد رايح لـ T6 بـ 8، والتاني رايح لـ T7 بـ 6.. في الحالة دي بناخد الـ Max يعني السكة الأطول "
            "اللي هي 8، ونجمع عليها وقت T3 اللي هو 3، فتطلع برضه بـ 11! وهنا نلاحظ إن حصل تعادل .",
            False,
        ),
        ("• أما T2 فطالع منها سهمين لـ 11 و 8، فتاخد الكبير 11 زائد وقتها 4 تطلع بـ 15، لأنها شايلة وراها تاسك تقيلة هي T5.", False),
        (
            "وأخيراً فوق خالص عند T1، تاخد أكبر فرع تحتها اللي هو 15 زائد وقتها 2، فتدينا 17.. وبكده بقا معانا أطول مسار في الجراف "
            "باللون الأبيض واللبني.",
            False,
        ),
    ])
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
    _set_rtl_notes(s3, [
        ("3️⃣ السلايد التالتة (Slide 15) — الأولويات والمسار الحرج وتسليم المايك", True),
        ("لما نرتب المهام تنازلياً من الكبير للصغير، بيطلع معانا الـ Priority Queue النهائي ، ومنه بنطلع بـ 3 ملاحظات مهمة جداً:", False),
        (
            "• أول ملاحظة: بصوا على T2 و T4.. رغم إن T2 وقتها 4 بس و T4 أتقل منها ووقتها 5، إلا إن الـ HLFET خلى T2 أهم وأداها أولوية "
            "15 مقابل 11 لـ T4.. ليه؟ لأنه بص لقدام ولقط إن ورا T2 سلسلة أتقل بكتير، فلو أخرناها البرنامج كله هيتعطل.",
            False,
        ),
        (
            "• تاني ملاحظة: عندنا تعادل ثلاثي  بين T3 و T4 و T5.. ولما T1 تخلص في البداية، T3 و T4 هيفتحوا مع بعض في نفس اللحظة بنفس "
            "الأولوية 11، فبنكسر التعادل أو الـ Tie-breaking بقاعدة ثابتة وهي إن التاسك صاحبة الـ ID الأصغر تدخل الأول، يعني T3 قبل T4.",
            False,
        ),
        (
            "• تالت وأهم ملاحظة: إن الـ Critical Path بتاعنا اللي هو T1 بعدين T2 بعدين T5 ثم T8 ثم T9 مجموعه 17 وحدة زمنية.. والـ 17 "
            "دي هي الحد الأدنى النظري اللي مستحيل أي خوارزمية تنزل تحته حتى لو جبنا عدد لا نهائي من البروسيسورز، لأن الخمس مهام دول "
            "معتمدين على بعض ورا بعض.",
            False,
        ),
        ("دلوقتي هيكمل زميلي عمر عشان ياخد الترتيب ده وينفذ بيه Phase 2 ويرسم الـ Gantt Chart.", False),
    ])
    slides.append(s3)

    return slides
