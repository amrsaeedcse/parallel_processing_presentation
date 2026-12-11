"""Part 01 — Problem Context, DAG Model & List Scheduling.

Owner: Omar Abdelsalam Abdelfattah Mohamed Afifi
Slides: 3 (Target: 3, Hard Cap: 4)
  - Slide 1: What is Parallel DAG Scheduling? (4 core pillars on Circuit PCB)
  - Slide 2: OS vs. DAG Scheduling (High-contrast White vs. Teal Split)
  - Slide 3: System Model & Two-Phase List Scheduling (3 clean pillars + live 4-node DAG visual)
"""

from __future__ import annotations

import re

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from core.animations import SlideAnimator
from core.layouts import (
    L04_circuit_pillars,
    L06_white_teal_split,
    add_dag_diagram,
)
from core.theme import (
    FONT_BODY,
    FONT_BODY_REG,
    FONT_TITLE,
    MARGIN_X,
    add_blank_slide,
    add_card,
    add_footer,
    add_hairline,
    add_pill,
    add_template_header,
    add_textbox,
)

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


# Simple 4-node conceptual DAG for Slide 3 (introduces Nodes, Edges & Parallelism without b-levels)
MODEL_DAG_NODES = {
    "T1": {"x": 0.50, "y": 0.06, "w": 2, "label": "Load Data"},
    "T2": {"x": 0.18, "y": 0.46, "w": 4, "label": "Branch A"},
    "T3": {"x": 0.82, "y": 0.46, "w": 3, "label": "Branch B"},
    "T4": {"x": 0.50, "y": 0.86, "w": 2, "label": "Merge"},
}
MODEL_DAG_EDGES = [
    ("T1", "T2"),
    ("T1", "T3"),
    ("T2", "T4"),
    ("T3", "T4"),
]


def _build_slide3_system_model(prs):
    """Slide 3: Formal System Model & Two-Phase List Scheduling + Live Conceptual DAG."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    hdr = add_template_header(
        slide,
        "SYSTEM MODEL",
        "& LIST SCHEDULING",
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        subtitle="Modeling one parallel program as a task graph G = (V, E, w) mapped onto P identical cores",
    )
    add_footer(slide, right_text="PART 01  ·  OMAR ABDELSALAM")

    # Left: 3 crisp open-black executive pillars (matches Part 02 Slide 1 visual refinement)
    lx = MARGIN_X
    lw = 9.45
    pillars = [
        (
            "01  ·  Task Graph DAG  G = (V, E, w)",
            "Nodes V are subtasks with known estimated runtimes w(i). Directed acyclic edges E enforce precedence with zero cycles or deadlocks.",
        ),
        (
            "02  ·  P Homogeneous Processors  (c = 0)",
            "All P cores execute at identical speed. HLFET assumes negligible communication cost (c = 0) between tasks on different cores.",
        ),
        (
            "03  ·  Two-Phase List Scheduling",
            "Split an NP-complete problem into two fast steps: first rank every task offline, then assign each top ready task to the earliest free core.",
        ),
    ]
    p_shapes = []
    for idx, (ph, pb) in enumerate(pillars):
        y = 2.38 + idx * 2.28
        ln = add_hairline(
            slide, lx, y, lx + lw, y,
            color="CYBER_TEAL" if idx < 2 else "NEON_CYAN",
            width_pt=1.5, name=f"P1Rule_{idx+1}",
        )
        h_tb = add_textbox(
            slide, lx, y + 0.16, lw, 0.50,
            text=ph, font_size=21.5, bold=True,
            color="NEON_CYAN" if idx == 2 else "WHITE",
            font_name=FONT_TITLE, name=f"P1Head_{idx+1}",
        )
        b_tb = add_textbox(
            slide, lx, y + 0.72, lw, 1.18,
            text=pb, font_size=16.0, color="TEXT_SOFT",
            font_name=FONT_BODY, line_spacing=1.28, name=f"P1Body_{idx+1}",
        )
        p_shapes.extend([ln, h_tb, b_tb])

    # Crisp Two-Phase Pill Flow at bottom-left (visually handing off Phase 1 -> Part 02!)
    pill1 = add_pill(
        slide, lx, 9.18, 4.15, 0.58,
        text="PHASE 1: Assign Priorities",
        fill="LIGHT_CARD", border=None, text_color="INK_DARK",
        font_size=14.0, name="P1Phase1Pill",
    )
    arr_tb = add_textbox(
        slide, lx + 4.22, 9.16, 0.72, 0.58,
        text="→", font_size=24.0, bold=True, color="NEON_CYAN",
        font_name=FONT_TITLE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        name="P1PhaseArrow",
    )
    pill2 = add_pill(
        slide, lx + 5.00, 9.18, 4.45, 0.58,
        text="PHASE 2: Map Ready Task to Core",
        fill="CYBER_TEAL", border=None, text_color="INK_DARK",
        font_size=14.0, name="P1Phase2Pill",
    )

    # Right: Live 4-node conceptual DAG visual (makes DAG & precedence instantly tangible!)
    rx = MARGIN_X + 10.10
    rw = 17.80 - 10.10
    dag_lbl = add_textbox(
        slide, rx, 2.24, rw, 0.46,
        text="CONCEPTUAL PARALLEL TASK GRAPH (DAG)",
        font_size=16.5, bold=True, color="NEON_CYAN", font_name=FONT_TITLE, name="P1DagHdr",
    )
    dag_frame = add_card(
        slide, rx, 2.78, rw, 5.38,
        fill="OBSIDIAN", border="SURFACE_EDGE", border_width=1.2, radius=0.04, name="P1DagFrame",
    )
    d_edges, d_nodes = add_dag_diagram(
        slide, MODEL_DAG_NODES, MODEL_DAG_EDGES,
        box_left=rx + 0.35, box_top=2.88, box_w=rw - 0.70, box_h=5.00,
        node_diameter=0.88, show_blevel=False, show_labels=True,
    )

    leg_rule = add_hairline(slide, rx, 8.38, rx + rw, 8.38, color="CYBER_TEAL", width_pt=1.5, name="P1DagRule")
    leg_txt = add_textbox(
        slide, rx, 8.54, rw, 1.48,
        text=(
            "• Circle (V): Subtask with known runtime w(i)\n"
            "• Arrow (E): Dependency — child waits for parent (c = 0)\n"
            "• Parallelism: T2 & T3 run concurrently once T1 finishes"
        ),
        font_size=15.0, color="WHITE", font_name=FONT_BODY_REG, line_spacing=1.38, name="P1DagLegend",
    )

    anim = SlideAnimator(slide, transition="cover_left", transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.wave(p_shapes, effect="fade", duration_ms=240, step_ms=45, start_delay_ms=100)
    anim.wave([pill1, arr_tb, pill2], effect="zoom", duration_ms=240, step_ms=75, start_delay_ms=340)
    anim.fade_in(dag_lbl, trigger="with_previous", duration_ms=220, delay_ms=180)
    anim.fade_in(dag_frame, trigger="with_previous", duration_ms=220, delay_ms=200)
    anim.wave(
        [d_nodes["T1"], d_nodes["T2"], d_nodes["T3"], d_nodes["T4"]],
        effect="zoom", duration_ms=240, step_ms=80, start_delay_ms=260,
    )
    anim.wave(d_edges, effect="fade", duration_ms=200, step_ms=35, start_delay_ms=460)
    anim.wipe_in(leg_rule, direction="right", trigger="with_previous", duration_ms=260, delay_ms=540)
    anim.fade_in(leg_txt, trigger="with_previous", duration_ms=260, delay_ms=600)
    anim.apply()
    return slide


def build_part_01(prs) -> list:
    slides = []

    # Slide 1: Template Slide 4 — Circuit PCB + 4 Floating Pillars
    s1 = L04_circuit_pillars(
        prs,
        title_top_light="WHAT IS",
        title_bottom_teal="PARALLEL DAG SCHEDULING?",
        pillars=[
            ("1.", "Minimize Makespan", "Finish the entire parallel application in the shortest possible total execution time."),
            ("2.", "NP-Complete Problem", "Finding an optimal DAG schedule on P ≥ 2 cores is NP-complete — fast heuristics are mandatory."),
            ("3.", "Precedence Order", "Subtasks depend on parent outputs; a task only unlocks once all predecessors complete."),
            ("4.", "Static Planning", "Compute the entire core mapping offline using known estimated runtimes before launch."),
        ],
        bottom_caption="Goal: Coordinate dependent subtasks of a single parallel program across multiple cores with minimal idle time.",
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        footer_right="PART 01  ·  OMAR ABDELSALAM",
        transition="cover_left",
    )
    _set_rtl_notes(s1, [
        ("الهدف من السلايد", True),
        ("لما يكون عندنا برنامج تقيل زي معالجة صور أو محاكاة علمية، بنقسمه لمجموعة subtasks مرتبطة ببعض في شكل DAG ونوزعها على أكتر من Core عشان نخلّص البرنامج كله في أقل وقت ممكن (Makespan).", False),
        ("1. Minimize Makespan", True),
        ("الهدف الأساسي هو تقليل إجمالي وقت التنفيذ من أول تاسك لحد ما آخر تاسك تخلص.", False),
        ("2. NP-Complete Problem", True),
        ("إيجاد أفضل جدول مثالي لـ DAG على 2 Cores أو أكتر مسألة NP-Complete، عشان كده في الواقع بنعتمد على heuristics سريعة زي الـ List Scheduling.", False),
        ("3. Precedence Order", True),
        ("التاسكات هنا مش مستقلة — كل تاسك بتعتمد على مخرجات التاسكات اللي قبلها، ومينفعش تبدأ غير لما كل الـ parents بتوعها يخلصوا.", False),
        ("4. Static Planning", True),
        ("أوقات التاسكات معروفة مسبقاً (Estimated Times)، فبنحسب الجدول كله offline مرة واحدة قبل ما البرنامج يشتغل.", False),
    ])
    slides.append(s1)

    # Slide 2: Template Slide 6 — High-Contrast White vs Teal Split (OS vs DAG Scheduling)
    s2 = L06_white_teal_split(
        prs,
        right_title_line1="OS vs. DAG",
        right_title_line2="SCHEDULING",
        right_summary=(
            "Don't confuse HLFET with OS CPU schedulers like Round Robin — "
            "they operate at completely different layers with opposite goals."
        ),
        white_top=(
            "OS Schedulers (RR / SJF)",
            "Manage independent processes and threads dynamically at runtime with no known dependency graph.",
        ),
        white_bottom=(
            "Preemptive & Fair",
            "Time-slice CPU cores to optimize fairness and user responsiveness, paying context-switch overhead.",
        ),
        teal_top=(
            "Parallel DAG (HLFET)",
            "Schedules dependent subtasks of ONE parallel program offline using known estimated times.",
        ),
        teal_bottom=(
            "Non-Preemptive & Fast",
            "Runs each task to completion on its assigned core to minimize total Makespan.",
        ),
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        footer_right="PART 01  ·  OMAR ABDELSALAM",
        transition="cover_left",
    )
    _set_rtl_notes(s2, [
        ("الفرق الجوهري قدام الدكتورة", True),
        ("أكبر لبس بيحصل إن الناس تخلط بين HLFET وبين خوارزميات الـ OS زي Round Robin و SJF، مع إن الاتنين بيحلوا مشكلتين مختلفتين تماماً.", False),
        ("OS Schedulers (RR / SJF)", True),
        ("بتدير برامج و threads مستقلة عن بعضها بتوصل dynamically وقت التشغيل، وبتشتغل Preemptive (تقطع التاسك وتعمل context switch) عشان تحقق العدالة وسرعة الاستجابة للمستخدم.", False),
        ("Parallel DAG (HLFET)", True),
        ("بتنظم أجزاء مرتبطة ببعض (dependent subtasks) لبرنامج واحد بس، بتخطط offline قبل التشغيل، وبتشتغل Non-Preemptive (التاسك بتكمل للآخر على الـ Core بتاعها) بهدف واحد بس: تقليل الـ Makespan.", False),
    ])
    slides.append(s2)

    # Slide 3: System Model & Two-Phase List Scheduling + Live Conceptual DAG
    s3 = _build_slide3_system_model(prs)
    _set_rtl_notes(s3, [
        ("الـ System Model الرسمي", True),
        ("هنا بنحدد الافتراضات اللي هنمشي عليها طول العرض، زي ما باين في الرسمة اليمين:", False),
        ("1. Task Graph DAG — G = (V, E, w)", True),
        ("كل دايرة (V) هي تاسك ليها وقت تنفيذ متوقع w(i)، وكل سهم (E) معناه اعتمادية (Precedence) ومن غير أي cycles عشان ميحصلش deadlock. في الرسمة مثلاً T2 و T3 يقدروا يشتغلوا Parallel أول ما T1 تخلص.", False),
        ("2. P Homogeneous Processors (c = 0)", True),
        ("عندنا عدد P من الـ Cores متطابقين في السرعة، وبنفترض إن تكلفة نقل البيانات بين الـ Cores مهملة (c = 0).", False),
        ("3. Two-Phase List Scheduling", True),
        ("الـ List Scheduling بيقسّم المشكلة لمرحلتين: Phase 1 ندي كل تاسك أولوية، و Phase 2 نمسك أعلى تاسك جاهزة ونحطها على أول Core فاضي. والسؤال المهم دلوقتي: نحسب الأولوية في Phase 1 إزاي؟ وده اللي هيشرحه عمرو عبدالعظيم في Part 02 مع HLFET.", False),
    ])
    slides.append(s3)

    return slides
