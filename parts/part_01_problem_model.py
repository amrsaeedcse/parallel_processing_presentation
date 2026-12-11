"""Part 01 — Problem Context, DAG Model & List Scheduling.

Owner: Omar Abdelsalam Abdelfattah Mohamed Afifi
Slides: 3 (Target: 3, Hard Cap: 4)
  - Slide 1: What is Parallel DAG Scheduling? (Problem Context Banner + 3 High-Contrast Challenge Cards)
  - Slide 2: OS vs. DAG Scheduling (High-Contrast White vs. Teal Split)
  - Slide 3: System Model & Two-Phase List Scheduling (Inputs White Card -> Two-Phase Engine Architecture)
"""

from __future__ import annotations

import re

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from core.animations import SlideAnimator
from core.layouts import L06_white_teal_split
from core.theme import (
    FONT_BODY,
    FONT_BODY_REG,
    FONT_TITLE,
    MARGIN_X,
    add_blank_slide,
    add_card,
    add_footer,
    add_hairline,
    add_motif,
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


def _build_slide1_problem_context(prs):
    """Slide 1: Clear executive framing of Parallel DAG Scheduling (zero empty number circles)."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    add_motif(slide, "circuit_pcb", left=0.0, top=2.10, width=20.0, opacity=0.14, obj_name="P1BgCircuit")
    hdr = add_template_header(
        slide,
        "WHAT IS PARALLEL",
        "DAG SCHEDULING?",
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        subtitle="Coordinating dependent subtasks of one heavy application across multiple processor cores",
    )
    add_footer(slide, right_text="PART 01  ·  OMAR ABDELSALAM")

    # Top context banner explaining the real-world problem in plain English
    banner = add_card(
        slide, MARGIN_X, 2.25, 17.80, 1.52,
        fill="OBSIDIAN", border="CYBER_TEAL", border_width=1.4, radius=0.04, name="P1ProblemBanner",
    )
    banner_bar = add_card(
        slide, MARGIN_X + 0.02, 2.27, 0.14, 1.48,
        fill="NEON_CYAN", border=None, border_width=0, radius=0.0, name="P1BannerBar",
    )
    banner_lbl = add_textbox(
        slide, MARGIN_X + 0.42, 2.40, 17.0, 0.38,
        text="THE CORE PROBLEM",
        font_size=13.0, bold=True, color="NEON_CYAN", font_name=FONT_TITLE, char_spacing=240, name="P1BannerKicker",
    )
    banner_txt = add_textbox(
        slide, MARGIN_X + 0.42, 2.78, 17.0, 0.88,
        text=(
            "A heavy program — such as an image pipeline or scientific simulation — is divided into smaller subtasks "
            "linked by dependencies. Scheduling decides which processor runs each subtask, and in what exact order."
        ),
        font_size=16.5, color="WHITE", font_name=FONT_BODY, line_spacing=1.28, name="P1BannerBody",
    )

    # 3 crisp, high-contrast executive cards (White / Obsidian-Teal / Solid Cyber Teal — matching template language)
    card_specs = [
        (
            "LIGHT_CARD", None, 0,
            "PRIMARY GOAL", "OBSIDIAN", "NEON_CYAN",
            "Minimize Total Makespan", "INK_DARK",
            (
                "Finish the entire parallel application in the shortest possible total time — from the first "
                "task's start to the final task's completion — while keeping all cores busy with minimal idle gaps."
            ),
            "INK_DARK",
        ),
        (
            "OBSIDIAN", "CYBER_TEAL", 1.8,
            "KEY CONSTRAINT", "CYBER_TEAL", "INK_DARK",
            "Respect Task Dependencies", "WHITE",
            (
                "Subtasks cannot run in arbitrary order. Because later stages need outputs produced by earlier "
                "stages, a task can only begin after every predecessor it depends on has completely finished."
            ),
            "TEXT_SOFT",
        ),
        (
            "CYBER_TEAL", None, 0,
            "WHY HEURISTICS?", "OBSIDIAN", "WHITE",
            "NP-Complete Challenge", "INK_DARK",
            (
                "Finding the mathematically optimal schedule on two or more processors is NP-complete. "
                "Testing every possible ordering is infeasible, so practical systems rely on fast heuristics."
            ),
            "INK_DARK",
        ),
    ]

    card_w = 5.66
    gap = 0.41
    card_shapes = []
    for idx, (fill, bord, bw, tag, tag_fill, tag_col, title, title_col, body, body_col) in enumerate(card_specs):
        cx = MARGIN_X + idx * (card_w + gap)
        cy = 4.18
        ch = 5.65
        c_box = add_card(
            slide, cx, cy, card_w, ch,
            fill=fill, border=bord, border_width=bw, radius=0.05, name=f"P1GoalCard_{idx+1}",
        )
        c_pill = add_pill(
            slide, cx + 0.42, cy + 0.45, 2.35, 0.46,
            text=tag, fill=tag_fill, border=None, text_color=tag_col,
            font_size=12.0, name=f"P1GoalTag_{idx+1}",
        )
        c_title = add_textbox(
            slide, cx + 0.42, cy + 1.18, card_w - 0.84, 0.96,
            text=title, font_size=24.0, bold=True, color=title_col,
            font_name=FONT_TITLE, line_spacing=1.15, name=f"P1GoalTitle_{idx+1}",
        )
        div_col = "CYBER_TEAL" if fill == "LIGHT_CARD" else ("OBSIDIAN" if fill == "CYBER_TEAL" else "CYBER_TEAL")
        c_rule = add_hairline(
            slide, cx + 0.42, cy + 2.28, cx + card_w - 0.42, cy + 2.28,
            color=div_col, width_pt=1.5, name=f"P1GoalRule_{idx+1}",
        )
        c_body = add_textbox(
            slide, cx + 0.42, cy + 2.54, card_w - 0.84, 2.75,
            text=body, font_size=16.0, color=body_col,
            font_name=FONT_BODY_REG, line_spacing=1.36, name=f"P1GoalBody_{idx+1}",
        )
        card_shapes.append([c_box, c_pill, c_title, c_rule, c_body])

    anim = SlideAnimator(slide, transition="cover_left", transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.fade_in(banner, trigger="with_previous", duration_ms=240, delay_ms=80)
    anim.fade_in(banner_bar, trigger="with_previous", duration_ms=200, delay_ms=100)
    anim.fade_in(banner_lbl, trigger="with_previous", duration_ms=220, delay_ms=120)
    anim.fade_in(banner_txt, trigger="with_previous", duration_ms=260, delay_ms=160)
    for idx, grp in enumerate(card_shapes):
        anim.fly_in(grp[0], direction="bottom", trigger="with_previous", duration_ms=300, delay_ms=240 + idx * 120)
        anim.wave(grp[1:], effect="fade", duration_ms=220, step_ms=35, start_delay_ms=340 + idx * 120)
    anim.apply()
    return slide


def _build_slide3_system_model(prs):
    """Slide 3: Clean horizontal architecture (Inputs White Card -> Two-Phase List Scheduling Engine)."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    hdr = add_template_header(
        slide,
        "SYSTEM MODEL",
        "& LIST SCHEDULING",
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        subtitle="What we are given as input, and how two-phase list scheduling turns it into a parallel schedule",
    )
    add_footer(slide, right_text="PART 01  ·  OMAR ABDELSALAM")

    # Left: Crisp #F0F0F0 White Card — THE 3 SYSTEM MODEL INPUTS
    lx = MARGIN_X
    lw = 8.15
    in_card = add_card(
        slide, lx, 2.22, lw, 7.80,
        fill="LIGHT_CARD", border=None, border_width=0, radius=0.05, name="P1InputsCard",
    )
    in_kicker = add_textbox(
        slide, lx + 0.46, 2.52, lw - 0.92, 0.40,
        text="INPUTS  ·  FORMAL SYSTEM MODEL",
        font_size=13.5, bold=True, color="CYBER_TEAL", font_name=FONT_TITLE, char_spacing=200, name="P1InKicker",
    )

    input_items = [
        (
            "1. Directed Acyclic Task Graph — G = (V, E, w)",
            "Every node in V is a subtask with an estimated execution time w(i). Every directed arrow in E enforces execution order, with no cycles so deadlocks cannot occur.",
        ),
        (
            "2. Homogeneous Multicore Processors (P Cores)",
            "All P processors are identical and run at the exact same speed, so any core executes a given subtask in the same amount of time.",
        ),
        (
            "3. Zero Communication Cost Assumption",
            "Data transfer delay between cores is treated as negligible (zero), modeling tightly coupled shared-memory multicore machines.",
        ),
    ]
    in_shapes = [in_kicker]
    for idx, (ih, ib) in enumerate(input_items):
        iy = 3.12 + idx * 2.26
        if idx > 0:
            div = add_hairline(
                slide, lx + 0.46, iy - 0.22, lx + lw - 0.46, iy - 0.22,
                color="CYBER_TEAL", width_pt=1.4, name=f"P1InRule_{idx}",
            )
            in_shapes.append(div)
        h_tb = add_textbox(
            slide, lx + 0.46, iy, lw - 0.92, 0.50,
            text=ih, font_size=19.0, bold=True, color="INK_DARK", font_name=FONT_TITLE, name=f"P1InHead_{idx+1}",
        )
        b_tb = add_textbox(
            slide, lx + 0.46, iy + 0.52, lw - 0.92, 1.38,
            text=ib, font_size=15.0, color="INK_DARK", font_name=FONT_BODY_REG, line_spacing=1.30, name=f"P1InBody_{idx+1}",
        )
        in_shapes.extend([h_tb, b_tb])

    # Center Connector Arrow (Inputs -> Engine)
    mid_arr = add_textbox(
        slide, lx + lw + 0.10, 5.48, 0.85, 0.95,
        text="→", font_size=44.0, bold=True, color="NEON_CYAN",
        font_name=FONT_TITLE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name="P1FlowRightArrow",
    )

    # Right: Two-Phase List Scheduling Engine
    rx = lx + lw + 1.05
    rw = 17.80 - (lw + 1.05)
    eng_lbl = add_textbox(
        slide, rx, 2.22, rw, 0.44,
        text="TWO-PHASE LIST SCHEDULING PARADIGM",
        font_size=15.5, bold=True, color="NEON_CYAN", font_name=FONT_TITLE, char_spacing=140, name="P1EngHdr",
    )

    # Phase 1 Box (Highlighted Solid Cyber Teal — hands off straight to Part 02!)
    p1_box = add_card(
        slide, rx, 2.82, rw, 2.75,
        fill="CYBER_TEAL", border=None, border_width=0, radius=0.05, name="P1Phase1Box",
    )
    p1_pill = add_pill(
        slide, rx + 0.42, 3.12, 3.45, 0.46,
        text="PHASE 1  ·  PRIORITY RANKING",
        fill="OBSIDIAN", border=None, text_color="NEON_CYAN", font_size=12.0, name="P1Phase1Pill",
    )
    p1_title = add_textbox(
        slide, rx + 0.42, 3.74, rw - 0.84, 0.52,
        text="Rank Every Task by Priority",
        font_size=22.0, bold=True, color="INK_DARK", font_name=FONT_TITLE, name="P1Phase1Title",
    )
    p1_body = add_textbox(
        slide, rx + 0.42, 4.30, rw - 0.84, 1.12,
        text="Score every subtask in the graph so the most critical, bottleneck-clearing tasks are always selected before less urgent work.",
        font_size=15.2, color="INK_DARK", font_name=FONT_BODY_REG, line_spacing=1.30, name="P1Phase1Body",
    )

    # Down Arrow (Phase 1 -> Phase 2)
    down_arr = add_textbox(
        slide, rx, 5.64, rw, 0.54,
        text="↓", font_size=32.0, bold=True, color="NEON_CYAN",
        font_name=FONT_TITLE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name="P1FlowDownArrow",
    )

    # Phase 2 Box (Obsidian + Cyber Teal Border)
    p2_box = add_card(
        slide, rx, 6.24, rw, 2.68,
        fill="OBSIDIAN", border="CYBER_TEAL", border_width=1.8, radius=0.05, name="P1Phase2Box",
    )
    p2_pill = add_pill(
        slide, rx + 0.42, 6.54, 3.55, 0.46,
        text="PHASE 2  ·  PROCESSOR MAPPING",
        fill="CYBER_TEAL", border=None, text_color="INK_DARK", font_size=12.0, name="P1Phase2Pill",
    )
    p2_title = add_textbox(
        slide, rx + 0.42, 7.16, rw - 0.84, 0.52,
        text="Map Ready Tasks to Free Cores",
        font_size=22.0, bold=True, color="WHITE", font_name=FONT_TITLE, name="P1Phase2Title",
    )
    p2_body = add_textbox(
        slide, rx + 0.42, 7.72, rw - 0.84, 1.08,
        text="Once a task's parents finish, it enters the Ready List. Repeatedly take the highest-ranked ready task and assign it to the earliest free core.",
        font_size=15.2, color="TEXT_SOFT", font_name=FONT_BODY_REG, line_spacing=1.30, name="P1Phase2Body",
    )

    # Crisp Handoff Banner right under Phase 2 -> sets up Part 02!
    hand_rule = add_hairline(slide, rx, 9.18, rx + rw, 9.18, color="NEON_CYAN", width_pt=1.5, name="P1HandRule")
    hand_txt = add_textbox(
        slide, rx, 9.32, rw, 0.72,
        text="Every list scheduler shares Phase 2 — the real question is Phase 1: how should we compute task priorities?",
        font_size=15.5, bold=True, color="WHITE", font_name=FONT_BODY, line_spacing=1.24, name="P1HandTxt",
    )

    anim = SlideAnimator(slide, transition="cover_left", transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.fly_in(in_card, direction="left", trigger="with_previous", duration_ms=320, delay_ms=100)
    anim.wave(in_shapes, effect="fade", duration_ms=200, step_ms=30, start_delay_ms=220)
    anim.zoom_in(mid_arr, trigger="with_previous", duration_ms=240, delay_ms=340)
    anim.fade_in(eng_lbl, trigger="with_previous", duration_ms=220, delay_ms=360)
    anim.fly_in(p1_box, direction="right", trigger="with_previous", duration_ms=300, delay_ms=420)
    anim.wave([p1_pill, p1_title, p1_body], effect="fade", duration_ms=200, step_ms=40, start_delay_ms=520)
    anim.zoom_in(down_arr, trigger="with_previous", duration_ms=220, delay_ms=600)
    anim.fly_in(p2_box, direction="right", trigger="with_previous", duration_ms=300, delay_ms=640)
    anim.wave([p2_pill, p2_title, p2_body], effect="fade", duration_ms=200, step_ms=40, start_delay_ms=740)
    anim.wipe_in(hand_rule, direction="right", trigger="with_previous", duration_ms=260, delay_ms=820)
    anim.fade_in(hand_txt, trigger="with_previous", duration_ms=260, delay_ms=880)
    anim.apply()
    return slide


def build_part_01(prs) -> list:
    slides = []

    # Slide 1: Problem Context Banner + 3 High-Contrast Challenge Cards
    s1 = _build_slide1_problem_context(prs)
    _set_rtl_notes(s1, [
        ("المقدمة (إيه هي المشكلة أصلاً؟)", True),
        ("لما يكون عندي برنامج تقيل زي معالجة صور أو محاكاة علمية، بنقسمه لمجموعة subtasks مرتبطة ببعض، والجدولة (Scheduling) هي القرار اللي بيحدد أنهي Core هيشغل أنهي تاسك وبأنهي ترتيب.", False),
        ("1. Minimize Total Makespan (الهدف الأساسي)", True),
        ("عاوزين البرنامج كله يخلص في أقل وقت إجمالي ممكن — من لحظة بداية أول تاسك لحد ما آخر تاسك تخلص — ونحافظ على الكورز شغالة بأقل وقت فاضي.", False),
        ("2. Respect Task Dependencies (القيد الأساسي)", True),
        ("التاسكات هنا مينفعش تشتغل بأي ترتيب عشوائي؛ لأن فيه مراحل بتحتاج ناتج مراحل قبلها، فالتاسك متبدأش غير لما كل اللي قبلها يخلصوا.", False),
        ("3. NP-Complete Challenge (ليه بنحتاج Heuristics؟)", True),
        ("إيجاد الحل المثالي رياضياً على 2 Cores أو أكتر مسألة NP-Complete — يعني تجربة كل الاحتمالات مستحيلة عملياً، فبنلجأ لـ heuristics سريعة وذكية.", False),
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

    # Slide 3: System Model Inputs -> Two-Phase List Scheduling Engine
    s3 = _build_slide3_system_model(prs)
    _set_rtl_notes(s3, [
        ("الـ System Model والـ Two-Phase List Scheduling", True),
        ("على الشمال الـ 3 مدخلات اللي بنشتغل عليهم طول البرزنتشن:", False),
        ("1. Directed Acyclic Task Graph — G = (V, E, w)", True),
        ("كل نود هي تاسك بوقت تنفيذ متوقع w(i)، وكل سهم معناه اعتمادية، ومن غير أي cycles عشان ميحصلش deadlock.", False),
        ("2. Homogeneous Multicore Processors (P Cores)", True),
        ("عندنا عدد P من الكورز المتطابقة في السرعة، يعني أي تاسك بتاخد نفس الوقت على أي Core.", False),
        ("3. Zero Communication Cost Assumption", True),
        ("بنفترض إن وقت نقل البيانات بين الكورز مهمل (صفر)، وده بيناسب أجهزة الـ Shared-Memory Multicore.", False),
        ("على اليمين: Two-Phase List Scheduling (تسليم لـ Part 02)", True),
        ("الحل بيتقسم لمرحلتين: Phase 1 ندي كل تاسك أولوية بحيث التاسكات الأهم تبقى في الأول، و Phase 2 كل ما تاسك تبقى جاهزة في الـ Ready List ناخد أعلى واحدة ونحطها على أول Core فاضي. كل خوارزميات الـ List Scheduling متفقة في Phase 2 — والسؤال الحقيقي هو Phase 1: نحسب الأولويات إزاي؟ وده اللي هيشرحه عمرو دلوقتي مع HLFET.", False),
    ])
    slides.append(s3)

    return slides
