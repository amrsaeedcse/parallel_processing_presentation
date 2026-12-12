"""Part 01 — Problem Context, DAG Model & List Scheduling.

Owner: Omar Abdelsalam Abdelfattah Mohamed Afifi
Slides: 3 (Target: 3, Hard Cap: 4)
  - Slide 1: What is Parallel DAG Scheduling? (Plain-English DAG Definition + Conceptual Mini-DAG + 3 Rigorous Pillars)
  - Slide 2: OS vs. DAG Scheduling (True 4-Row Head-to-Head White vs. Teal Comparison — RR/SRTF Precision)
  - Slide 3: System Model & Two-Phase List Scheduling (Formal Inputs White Card -> Two-Phase Engine w/ Crisp Vector Arrows)
"""

from __future__ import annotations

import re

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from core.animations import SlideAnimator
from core.theme import (
    FONT_BODY,
    FONT_BODY_REG,
    FONT_TITLE,
    MARGIN_X,
    add_arrow_connector,
    add_blank_slide,
    add_card,
    add_circle_node,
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
    r"(?:O\([^)]+\)|[A-Za-z]\s*=\s*\([^)]+\)|[A-Za-z]+\([^)]+\)|\([A-Za-z][A-Za-z0-9\s\-+×²/=≥,.:]*\)|[A-Za-z][A-Za-z0-9_.\-²]*(?:\s*(?:=|≥|->)\s*[A-Za-z0-9_.\-²]+|\s+[A-Za-z0-9_.\-²]+)*)"
)


def _set_rtl_notes(slide, blocks: list[tuple[str, bool]]) -> None:
    """Write clean RTL Egyptian Arabic speaker notes with separate LTR runs for English & math terms."""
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
    """Slide 1: Crystal-clear DAG definition + Conceptual 4-Node Mini-DAG + 3 Rigorous Pillars."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    add_motif(slide, "circuit_pcb", left=0.0, top=2.10, width=20.0, opacity=0.14, obj_name="P1BgCircuit")
    hdr = add_template_header(
        slide,
        "WHAT IS PARALLEL",
        "DAG SCHEDULING?",
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        subtitle="Breaking one heavy program into dependent subtasks and mapping them onto multiple cores",
    )
    add_footer(slide, right_text="PART 01  ·  OMAR ABDELSALAM")

    # Top definition banner: Left plain-English DAG definition | Right live conceptual 4-node visual DAG
    banner = add_card(
        slide, MARGIN_X, 2.08, 17.80, 2.28,
        fill="OBSIDIAN", border="CYBER_TEAL", border_width=1.5, radius=0.04, name="P1DagDefBanner",
    )
    banner_lbl = add_textbox(
        slide, MARGIN_X + 0.40, 2.28, 9.20, 0.40,
        text="WHAT DOES DAG MEAN?  ·  DIRECTED ACYCLIC GRAPH",
        font_size=13.5, bold=True, color="NEON_CYAN", font_name=FONT_TITLE, char_spacing=180, name="P1BannerKicker",
    )
    banner_txt = add_textbox(
        slide, MARGIN_X + 0.40, 2.74, 9.20, 1.40,
        text=(
            "A DAG models one parallel program as subtasks (nodes) linked by one-way arrows (dependencies). "
            "\"Acyclic\" means zero loops — execution always flows cleanly forward from start to finish without deadlocks."
        ),
        font_size=16.0, color="WHITE", font_name=FONT_BODY, line_spacing=1.30, name="P1BannerBody",
    )

    # Vertical hairline separating definition from conceptual visual DAG
    v_div = add_hairline(
        slide, MARGIN_X + 9.85, 2.30, MARGIN_X + 9.85, 4.14,
        color="CYBER_TEAL", width_pt=1.2, alpha_pct=55.0, name="P1BannerVDiv",
    )

    # Right half of banner: Sleek conceptual 4-node horizontal DAG (no weights/b-levels — zero overlap w/ Part 02!)
    dag_cap = add_textbox(
        slide, MARGIN_X + 10.10, 2.16, 7.45, 0.28,
        text="VISUAL DAG  ·  ONE-WAY DEPENDENCIES, ZERO LOOPS",
        font_size=11.0, bold=True, color="CYBER_TEAL", font_name=FONT_TITLE,
        align=PP_ALIGN.CENTER, char_spacing=140, name="P1MiniDagCap",
    )

    d_size = 0.72
    r_clip = d_size / 2.0 + 0.05
    p_load = (MARGIN_X + 10.95, 3.41)
    p_opa = (MARGIN_X + 13.80, 2.90)
    p_opb = (MARGIN_X + 13.80, 3.92)
    p_join = (MARGIN_X + 16.65, 3.41)

    arr_1a = add_arrow_connector(
        slide, p_load[0], p_load[1], p_opa[0], p_opa[1],
        color="NEON_CYAN", width_pt=2.2, clip_start=r_clip, clip_end=r_clip + 0.02, name="P1MiniArr1A",
    )
    arr_1b = add_arrow_connector(
        slide, p_load[0], p_load[1], p_opb[0], p_opb[1],
        color="CYBER_TEAL", width_pt=2.2, clip_start=r_clip, clip_end=r_clip + 0.02, name="P1MiniArr1B",
    )
    arr_a2 = add_arrow_connector(
        slide, p_opa[0], p_opa[1], p_join[0], p_join[1],
        color="NEON_CYAN", width_pt=2.2, clip_start=r_clip, clip_end=r_clip + 0.02, name="P1MiniArrA2",
    )
    arr_b2 = add_arrow_connector(
        slide, p_opb[0], p_opb[1], p_join[0], p_join[1],
        color="CYBER_TEAL", width_pt=2.2, clip_start=r_clip, clip_end=r_clip + 0.02, name="P1MiniArrB2",
    )

    n_load = add_circle_node(
        slide, p_load[0], p_load[1], d_size,
        title="Load", fill="LIGHT_CARD", fill_alpha=100.0, border="NEON_CYAN", border_width=2.2,
        title_color="INK_DARK", title_size=11.0, name="P1MiniLoad",
    )
    n_opa = add_circle_node(
        slide, p_opa[0], p_opa[1], d_size,
        title="Op A", fill="OBSIDIAN", fill_alpha=100.0, border="NEON_CYAN", border_width=2.0,
        title_color="WHITE", title_size=11.0, name="P1MiniOpA",
    )
    n_opb = add_circle_node(
        slide, p_opb[0], p_opb[1], d_size,
        title="Op B", fill="OBSIDIAN", fill_alpha=100.0, border="CYBER_TEAL", border_width=2.0,
        title_color="WHITE", title_size=11.0, name="P1MiniOpB",
    )
    n_join = add_circle_node(
        slide, p_join[0], p_join[1], d_size,
        title="Join", fill="CYBER_TEAL", fill_alpha=100.0, border="NEON_CYAN", border_width=2.2,
        title_color="INK_DARK", title_size=11.0, name="P1MiniJoin",
    )
    for node_sh in (n_load, n_opa, n_opb, n_join):
        node_sh.text_frame.word_wrap = False
    par_lbl = add_textbox(
        slide, MARGIN_X + 12.95, 3.27, 1.70, 0.28,
        text="parallel", font_size=10.0, bold=True, italic=True, color="NEON_CYAN",
        font_name=FONT_BODY_REG, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name="P1MiniParLbl",
    )

    # 3 crisp, rigorous cards answering: The Rule, The Goal, and Why Heuristics (NP-Hard + special cases)
    card_specs = [
        (
            "LIGHT_CARD", None, 0,
            "1. THE RULE", "OBSIDIAN", "NEON_CYAN",
            "Respect Dependencies", "INK_DARK",
            (
                "A subtask cannot start until every parent pointing to it finishes — while independent branches "
                "(like Op A and Op B above) can execute in parallel on separate cores."
            ),
            "INK_DARK",
        ),
        (
            "OBSIDIAN", "CYBER_TEAL", 1.8,
            "2. THE GOAL", "CYBER_TEAL", "INK_DARK",
            "Minimize Makespan", "WHITE",
            (
                "Makespan (C_max) is the total time from the entry task's start until the final exit task finishes — "
                "bounded below by the longest dependent chain (the Critical Path)."
            ),
            "TEXT_SOFT",
        ),
        (
            "CYBER_TEAL", None, 0,
            "3. WHY HEURISTICS?", "OBSIDIAN", "WHITE",
            "NP-Hard on P ≥ 2 Cores", "INK_DARK",
            (
                "Optimal general DAG scheduling is NP-Hard (decision version: NP-Complete). Only narrow cases "
                "(e.g., unit-time trees via Hu 1961) are polynomial — so real systems use fast heuristics."
            ),
            "INK_DARK",
        ),
    ]

    card_w = 5.66
    gap = 0.41
    card_shapes = []
    for idx, (fill, bord, bw, tag, tag_fill, tag_col, title, title_col, body, body_col) in enumerate(card_specs):
        cx = MARGIN_X + idx * (card_w + gap)
        cy = 4.62
        ch = 5.42
        c_box = add_card(
            slide, cx, cy, card_w, ch,
            fill=fill, border=bord, border_width=bw, radius=0.05, name=f"P1GoalCard_{idx+1}",
        )
        c_pill = add_pill(
            slide, cx + 0.42, cy + 0.42, 2.75, 0.46,
            text=tag, fill=tag_fill, border=None, text_color=tag_col,
            font_size=12.0, name=f"P1GoalTag_{idx+1}",
        )
        c_title = add_textbox(
            slide, cx + 0.42, cy + 1.12, card_w - 0.84, 0.84,
            text=title, font_size=23.5, bold=True, color=title_col,
            font_name=FONT_TITLE, line_spacing=1.15, name=f"P1GoalTitle_{idx+1}",
        )
        div_col = "CYBER_TEAL" if fill == "LIGHT_CARD" else ("OBSIDIAN" if fill == "CYBER_TEAL" else "CYBER_TEAL")
        c_rule = add_hairline(
            slide, cx + 0.42, cy + 2.12, cx + card_w - 0.42, cy + 2.12,
            color=div_col, width_pt=1.5, name=f"P1GoalRule_{idx+1}",
        )
        c_body = add_textbox(
            slide, cx + 0.42, cy + 2.38, card_w - 0.84, 2.76,
            text=body, font_size=15.5, color=body_col,
            font_name=FONT_BODY_REG, line_spacing=1.35, name=f"P1GoalBody_{idx+1}",
        )
        card_shapes.append([c_box, c_pill, c_title, c_rule, c_body])

    anim = SlideAnimator(slide, transition="cover_left", transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.fade_in(banner, trigger="with_previous", duration_ms=240, delay_ms=80)
    anim.fade_in(banner_lbl, trigger="with_previous", duration_ms=220, delay_ms=110)
    anim.fade_in(banner_txt, trigger="with_previous", duration_ms=260, delay_ms=150)
    anim.fade_in(v_div, trigger="with_previous", duration_ms=200, delay_ms=170)
    anim.fade_in(dag_cap, trigger="with_previous", duration_ms=200, delay_ms=190)
    anim.wave([n_load, n_opa, n_opb, n_join], effect="zoom", duration_ms=220, step_ms=55, start_delay_ms=210)
    anim.wave([arr_1a, arr_1b, arr_a2, arr_b2, par_lbl], effect="fade", duration_ms=180, step_ms=30, start_delay_ms=330)
    for idx, grp in enumerate(card_shapes):
        anim.fly_in(grp[0], direction="bottom", trigger="with_previous", duration_ms=300, delay_ms=380 + idx * 115)
        anim.wave(grp[1:], effect="fade", duration_ms=220, step_ms=32, start_delay_ms=470 + idx * 115)
    anim.apply()
    return slide


def _build_slide2_os_vs_dag(prs):
    """Slide 2: True 4-Row Head-to-Head Comparison (OS CPU Schedulers vs. Static Parallel DAG Scheduling)."""
    slide = add_blank_slide(prs, bg="OBSIDIAN")
    add_motif(slide, "wave_mesh", left=10.0, top=1.6, width=10.5, opacity=0.22, obj_name="P1CmpWave")
    hdr = add_template_header(
        slide,
        "OS vs. DAG",
        "SCHEDULING",
        part_tag="PART 01  ·  OMAR ABDELSALAM",
        subtitle="Why static parallel DAG scheduling is fundamentally different from OS CPU schedulers like RR & SRTF",
    )
    add_footer(slide, right_text="PART 01  ·  OMAR ABDELSALAM")

    # Column geometry: Criteria rail (left) | Crisp White Card (OS) | VS badge | Solid Teal Card (Parallel DAG)
    crit_x = MARGIN_X
    crit_w = 2.65
    os_x = crit_x + crit_w + 0.35
    col_w = 6.95
    vs_x = os_x + col_w + 0.15
    dag_x = vs_x + 0.75

    top_y = 2.28
    card_h = 7.72

    # Two high-contrast comparison cards
    os_card = add_card(
        slide, os_x, top_y, col_w, card_h,
        fill="LIGHT_CARD", border=None, border_width=0, radius=0.05, name="P1OsCmpCard",
    )
    dag_card = add_card(
        slide, dag_x, top_y, col_w, card_h,
        fill="CYBER_TEAL", border=None, border_width=0, radius=0.05, name="P1DagCmpCard",
    )

    # Column Headers (RR / SRTF are both strictly preemptive — zero SJF precision trap!)
    os_hdr = add_textbox(
        slide, os_x + 0.38, top_y + 0.32, col_w - 0.76, 0.56,
        text="OS CPU SCHEDULERS (RR / SRTF)",
        font_size=20.0, bold=True, color="CYBER_TEAL", font_name=FONT_TITLE, name="P1OsHdr",
    )
    dag_hdr = add_textbox(
        slide, dag_x + 0.38, top_y + 0.32, col_w - 0.76, 0.56,
        text="STATIC PARALLEL DAG SCHEDULING",
        font_size=19.5, bold=True, color="INK_DARK", font_name=FONT_TITLE, name="P1DagHdr",
    )
    vs_badge = add_pill(
        slide, vs_x - 0.04, top_y + 0.34, 0.68, 0.48,
        text="VS", fill="OBSIDIAN", border="NEON_CYAN", text_color="NEON_CYAN",
        font_size=14.0, name="P1VsBadge",
    )

    # 4 Strictly Aligned Comparison Rows
    rows = [
        (
            "TASK TYPE",
            "Independent Processes",
            "Unrelated apps & threads with no shared dependency graph.",
            "Dependent Subtasks",
            "Interconnected stages of ONE parallel program (a DAG).",
        ),
        (
            "WHEN DECIDED",
            "Dynamic (At Runtime)",
            "Processes arrive unpredictably while the OS is running.",
            "Static (Offline, Pre-Launch)",
            "In static schedulers like HLFET, the DAG and w(i) are known upfront.",
        ),
        (
            "EXECUTION",
            "Preemptive (Time-Sliced)",
            "Interrupts & switches tasks (RR / SRTF), paying context-switch cost.",
            "Non-Preemptive",
            "Each task runs straight to completion with zero context-switch overhead.",
        ),
        (
            "PRIMARY GOAL",
            "Fairness & Responsiveness",
            "Give every user program a fair share of CPU time quickly.",
            "Minimize Total Makespan",
            "Finish the entire parallel application in the shortest total time.",
        ),
    ]

    row_shapes = []
    row_y0 = top_y + 1.12
    row_h = 1.60
    for idx, (crit, os_t, os_d, dag_t, dag_d) in enumerate(rows):
        ry = row_y0 + idx * row_h

        # Horizontal dividers inside both cards
        div_os = add_hairline(
            slide, os_x + 0.38, ry - 0.08, os_x + col_w - 0.38, ry - 0.08,
            color="CYBER_TEAL", width_pt=1.2, name=f"P1CmpDivOs_{idx+1}",
        )
        div_dag = add_hairline(
            slide, dag_x + 0.38, ry - 0.08, dag_x + col_w - 0.38, ry - 0.08,
            color="OBSIDIAN", width_pt=1.2, name=f"P1CmpDivDag_{idx+1}",
        )

        # Left criterion label pill
        c_pill = add_pill(
            slide, crit_x, ry + 0.34, crit_w, 0.54,
            text=crit, fill="OBSIDIAN", border="CYBER_TEAL", text_color="NEON_CYAN",
            font_size=13.0, name=f"P1CritPill_{idx+1}",
        )

        # OS side cell
        os_tb_t = add_textbox(
            slide, os_x + 0.38, ry + 0.08, col_w - 0.76, 0.42,
            text=os_t, font_size=18.5, bold=True, color="INK_DARK", font_name=FONT_TITLE, name=f"P1OsRowT_{idx+1}",
        )
        os_tb_d = add_textbox(
            slide, os_x + 0.38, ry + 0.52, col_w - 0.76, 0.88,
            text=os_d, font_size=14.5, color="INK_DARK", font_name=FONT_BODY_REG, line_spacing=1.22, name=f"P1OsRowD_{idx+1}",
        )

        # DAG side cell
        dag_tb_t = add_textbox(
            slide, dag_x + 0.38, ry + 0.08, col_w - 0.76, 0.42,
            text=dag_t, font_size=18.5, bold=True, color="INK_DARK", font_name=FONT_TITLE, name=f"P1DagRowT_{idx+1}",
        )
        dag_tb_d = add_textbox(
            slide, dag_x + 0.38, ry + 0.52, col_w - 0.76, 0.88,
            text=dag_d, font_size=14.5, color="INK_DARK", font_name=FONT_BODY_REG, line_spacing=1.22, name=f"P1DagRowD_{idx+1}",
        )
        row_shapes.append([div_os, div_dag, c_pill, os_tb_t, os_tb_d, dag_tb_t, dag_tb_d])

    anim = SlideAnimator(slide, transition="cover_left", transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.fly_in(os_card, direction="left", trigger="with_previous", duration_ms=300, delay_ms=80)
    anim.fly_in(dag_card, direction="right", trigger="with_previous", duration_ms=300, delay_ms=140)
    anim.fade_in(os_hdr, trigger="with_previous", duration_ms=220, delay_ms=200)
    anim.zoom_in(vs_badge, trigger="with_previous", duration_ms=220, delay_ms=220)
    anim.fade_in(dag_hdr, trigger="with_previous", duration_ms=220, delay_ms=240)
    for idx, grp in enumerate(row_shapes):
        anim.wave(grp, effect="fade", duration_ms=220, step_ms=22, start_delay_ms=300 + idx * 110)
    anim.apply()
    return slide


def _build_slide3_system_model(prs):
    """Slide 3: Clean horizontal architecture (Formal Inputs White Card -> Two-Phase List Scheduling Engine)."""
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
        slide, lx, 2.22, lw, 7.86,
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
            "Every node in V is a subtask with an estimated execution time w(i). Every directed edge in E enforces precedence, with no cycles so deadlocks cannot occur.",
        ),
        (
            "2. Homogeneous Multicore Processors (P Cores)",
            "All P processors are identical in speed, so w(i) is the same on every core (unlike heterogeneous CPU+GPU models).",
        ),
        (
            "3. Zero Communication Cost — c(i, j) = 0",
            "Inter-core data transfer delay is treated as negligible (c_ij = 0), modeling tightly coupled shared-memory SMP machines.",
        ),
    ]
    in_shapes = [in_kicker]
    for idx, (ih, ib) in enumerate(input_items):
        iy = 3.12 + idx * 2.28
        if idx > 0:
            div = add_hairline(
                slide, lx + 0.46, iy - 0.22, lx + lw - 0.46, iy - 0.22,
                color="CYBER_TEAL", width_pt=1.4, name=f"P1InRule_{idx}",
            )
            in_shapes.append(div)
        h_tb = add_textbox(
            slide, lx + 0.46, iy, lw - 0.92, 0.50,
            text=ih, font_size=18.5, bold=True, color="INK_DARK", font_name=FONT_TITLE, name=f"P1InHead_{idx+1}",
        )
        b_tb = add_textbox(
            slide, lx + 0.46, iy + 0.52, lw - 0.92, 1.38,
            text=ib, font_size=15.0, color="INK_DARK", font_name=FONT_BODY_REG, line_spacing=1.30, name=f"P1InBody_{idx+1}",
        )
        in_shapes.extend([h_tb, b_tb])

    # Center Bold Vector Arrow Connector (Inputs -> Engine)
    mid_arr = add_arrow_connector(
        slide,
        lx + lw + 0.14, 5.95,
        lx + lw + 0.96, 5.95,
        color="NEON_CYAN", width_pt=3.6, alpha_pct=100.0,
        name="P1FlowRightArrow",
    )

    # Right: Two-Phase List Scheduling Engine
    rx = lx + lw + 1.12
    rw = 17.80 - (lw + 1.12)
    eng_lbl = add_textbox(
        slide, rx, 2.22, rw, 0.44,
        text="TWO-PHASE LIST SCHEDULING PARADIGM",
        font_size=15.5, bold=True, color="NEON_CYAN", font_name=FONT_TITLE, char_spacing=140, name="P1EngHdr",
    )

    # Phase 1 Box (Highlighted Solid Cyber Teal — hands off straight to Part 02!)
    p1_box = add_card(
        slide, rx, 2.80, rw, 2.66,
        fill="CYBER_TEAL", border=None, border_width=0, radius=0.05, name="P1Phase1Box",
    )
    p1_pill = add_pill(
        slide, rx + 0.42, 3.06, 3.45, 0.46,
        text="PHASE 1  ·  PRIORITY RANKING",
        fill="OBSIDIAN", border=None, text_color="NEON_CYAN", font_size=12.0, name="P1Phase1Pill",
    )
    p1_title = add_textbox(
        slide, rx + 0.42, 3.64, rw - 0.84, 0.50,
        text="Rank Every Task by Priority",
        font_size=22.0, bold=True, color="INK_DARK", font_name=FONT_TITLE, name="P1Phase1Title",
    )
    p1_body = add_textbox(
        slide, rx + 0.42, 4.18, rw - 0.84, 1.12,
        text="Score every subtask in the DAG so bottleneck-clearing tasks on critical chains are selected before less urgent work.",
        font_size=15.0, color="INK_DARK", font_name=FONT_BODY_REG, line_spacing=1.28, name="P1Phase1Body",
    )

    # Bold Vector Down Arrow Connector (Phase 1 -> Phase 2)
    down_arr = add_arrow_connector(
        slide,
        rx + rw / 2.0, 5.56,
        rx + rw / 2.0, 6.12,
        color="NEON_CYAN", width_pt=3.6, alpha_pct=100.0,
        name="P1FlowDownArrow",
    )

    # Phase 2 Box (Obsidian + Cyber Teal Border)
    p2_box = add_card(
        slide, rx, 6.22, rw, 2.66,
        fill="OBSIDIAN", border="CYBER_TEAL", border_width=1.8, radius=0.05, name="P1Phase2Box",
    )
    p2_pill = add_pill(
        slide, rx + 0.42, 6.48, 3.55, 0.46,
        text="PHASE 2  ·  PROCESSOR MAPPING",
        fill="CYBER_TEAL", border=None, text_color="INK_DARK", font_size=12.0, name="P1Phase2Pill",
    )
    p2_title = add_textbox(
        slide, rx + 0.42, 7.06, rw - 0.84, 0.50,
        text="Map Ready Tasks to Free Cores",
        font_size=22.0, bold=True, color="WHITE", font_name=FONT_TITLE, name="P1Phase2Title",
    )
    p2_body = add_textbox(
        slide, rx + 0.42, 7.60, rw - 0.84, 1.12,
        text="Once all parents finish, a task enters the Ready List. HLFET assigns the highest-ranked ready task to the earliest free core (non-insertion).",
        font_size=15.0, color="TEXT_SOFT", font_name=FONT_BODY_REG, line_spacing=1.28, name="P1Phase2Body",
    )

    # Crisp, Technically Rigorous Handoff Banner -> sets up Part 02 without overstating Phase 2 uniformity!
    hand_rule = add_hairline(slide, rx, 9.10, rx + rw, 9.10, color="NEON_CYAN", width_pt=1.5, name="P1HandRule")
    hand_txt = add_textbox(
        slide, rx, 9.22, rw, 0.92,
        text=(
            "Static list schedulers share this two-phase blueprint — differing in Phase 1 ranking "
            "and Phase 2 comm/insertion rules. Next: HLFET's Phase 1 metric!"
        ),
        font_size=14.8, bold=True, color="WHITE", font_name=FONT_BODY, line_spacing=1.24, name="P1HandTxt",
    )

    anim = SlideAnimator(slide, transition="cover_left", transition_speed="med")
    anim.type_fade(hdr[0], trigger="on_load", duration_ms=200, letter_pct=11000)
    anim.fly_in(in_card, direction="left", trigger="with_previous", duration_ms=320, delay_ms=100)
    anim.wave(in_shapes, effect="fade", duration_ms=200, step_ms=30, start_delay_ms=220)
    anim.wipe_in(mid_arr, direction="right", trigger="with_previous", duration_ms=240, delay_ms=340)
    anim.fade_in(eng_lbl, trigger="with_previous", duration_ms=220, delay_ms=360)
    anim.fly_in(p1_box, direction="right", trigger="with_previous", duration_ms=300, delay_ms=420)
    anim.wave([p1_pill, p1_title, p1_body], effect="fade", duration_ms=200, step_ms=40, start_delay_ms=520)
    anim.wipe_in(down_arr, direction="down", trigger="with_previous", duration_ms=220, delay_ms=600)
    anim.fly_in(p2_box, direction="right", trigger="with_previous", duration_ms=300, delay_ms=640)
    anim.wave([p2_pill, p2_title, p2_body], effect="fade", duration_ms=200, step_ms=40, start_delay_ms=740)
    anim.wipe_in(hand_rule, direction="right", trigger="with_previous", duration_ms=260, delay_ms=820)
    anim.fade_in(hand_txt, trigger="with_previous", duration_ms=260, delay_ms=880)
    anim.apply()
    return slide


def build_part_01(prs) -> list:
    slides = []

    # Slide 1 (Deck Slide 3): DAG Definition + Conceptual Mini-DAG + 3 Rigorous Pillars
    s1 = _build_slide1_problem_context(prs)
    _set_rtl_notes(s1, [
        ("أول حاجة، يعني إيه أصلًا DAG؟ هي اختصار Directed Acyclic Graph — يعني رسم بياني موجه ومن غير أي Loops.", False),
        ("لو بصينا على الرسمة اللي على اليمين، تخيل برنامج بيبدأ بـ Load، بعد كده Op A و Op B يقدروا يشتغلوا Parallel على كورين مختلفين في نفس الوقت، وفي الآخر Join تجمع النتيجة. وطالما مفيش سهم بيرجع لورا، فمستحيل يحصل Deadlock.", False),
        ("وعشان نجدول الـ DAG ده صح، فيه 3 حاجات أساسيين:", False),
        ("أولًا القاعدة: أي تاسك ممنوع تبدأ غير لما كل اللي قبلها يخلصوا، والفروع المستقلة تشتغل بالتوازي.", False),
        ("ثانيًا الهدف: نقلل الـ Makespan أو C_max — يعني إجمالي الوقت من أول تاسك لآخر تاسك، مع العلم إن أقل وقت ممكن نظريًا بيحدده أطول سلسلة معتمدة على بعض اللي بنسميها الـ Critical Path.", False),
        ("ثالثًا ليه بنستخدم Heuristics؟ لأن إيجاد الحل الأمثل لـ DAG عام على 2 Cores أو أكتر مسألة NP-Hard، فمستحيل نجرّب كل الاحتمالات، وبنلجأ لـ Heuristics سريعة زي HLFET.", False),
    ])
    slides.append(s1)

    # Slide 2 (Deck Slide 4): True 4-Row Head-to-Head Comparison (OS vs. Static Parallel DAG)
    s2 = _build_slide2_os_vs_dag(prs)
    _set_rtl_notes(s2, [
        ("قبل ما ندخل في الالجوريزم، مهم نفرّق بين الـ OS Scheduling زي Round Robin و SRTF وبين الـ Static Parallel DAG Scheduling، لأن في 4 فروق أساسيين:", False),
        ("أول فرق نوع التاسكات: الـ OS بيدير برامج مستقلة ملهاش علاقة ببعض، إنما هنا كلها Subtasks معتمدة على بعض لبرنامج واحد.", False),
        ("تاني فرق وقت القرار: الـ OS شغال Dynamic وقت التشغيل، إنما هنا شغالين Static قبل ما البرنامج يبدأ لأن الـ DAG وأوقات التاسكات w(i) معروفة مسبقًا.", False),
        ("تالت فرق طريقة التنفيذ: الـ OS شغال Preemptive بيقطع البرامج ويبدّل بينها وبيدفع Context-Switch Overhead، إنما هنا Non-Preemptive، التاسك بتكمل للآخر على نفس الـ Core من غير تقطيع.", False),
        ("ورابع فرق الهدف: الـ OS هدفه العدالة وسرعة الاستجابة، إنما هدفنا هنا نخلّص البرنامج كله في أقل Makespan ممكن.", False),
    ])
    slides.append(s2)

    # Slide 3 (Deck Slide 5): System Model Inputs -> Two-Phase List Scheduling Engine
    s3 = _build_slide3_system_model(prs)
    _set_rtl_notes(s3, [
        ("على الشمال ده الـ System Model اللي HLFET شغالة عليه:", False),
        ("أول حاجة الـ DAG نفسه G = (V, E, w) — النودز V هي التاسكات بأوقاتها المتوقعة w(i)، والأسهم E هي الاعتماديات من غير Loops.", False),
        ("تاني حاجة عندنا عدد P من الـ Homogeneous Cores — يعني كل البروسيسورات نفس السرعة بالظبط.", False),
        ("تالت حاجة بنفترض إن وقت نقل البيانات بين الكورز مهمل يعني c(i, j) = 0، وده مناسب لأجهزة الـ Shared-Memory SMP.", False),
        ("على اليمين بقى إزاي الـ List Scheduling بيشتغل على مرحلتين:", False),
        ("في Phase 1 بندي لكل تاسك أولوية عشان التاسكات المهمة تسبق، وفي Phase 2 أول ما تاسك كل اللي قبلها يخلصوا بتدخل الـ Ready List، وHLFET بتاخد أعلى واحدة وتحطها على أول Core فاضي بنظام Non-Insertion يعني مبتدورش على فراغات قديمة.", False),
        ("عمومًا خوارزميات الـ Static List Scheduling بتشترك في المرحلتين دول، وبتختلف في طريقة حساب أولوية Phase 1 وقواعد Phase 2 زي النقل والـ Insertion. ودلوقتي هنشوف HLFET بتحسب أولوية Phase 1 إزاي مع الـ Static b-level.", False),
    ])
    slides.append(s3)

    return slides
