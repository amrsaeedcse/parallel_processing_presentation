# AGENTS.md — HLFET Parallel List Scheduling (Group 6)

> **Universal Agent & Contributor Contract** (Antigravity, Claude Code, Cursor, Codex, and all AI/human contributors).
> Read this entire file **before** creating or modifying any file in this repository.

---

## 1. Project Mission & Context

- **Course / Subject:** Distributed and Parallel Processing — Scheduling Algorithms Presentation Activity
- **Group:** **Group 6** *(Directly compared against Group 1 on the same algorithm!)*
- **Assigned Algorithm:** **HLFET — Highest Level First with Estimated Times**
- **System Model:** **Dependent Tasks (DAG)** on **Homogeneous Processors** (ignoring communication cost $c_{ij} = 0$)
- **Team Size:** **8 Members** (each member owns **one** dedicated Python part module)
- **Engineering Philosophy (Zero Fluff, High Signal):**
  - **One unified visual theme** locked to `templates/master_template.pptx` (*Minimal 3D Technology Consulting* — all gamepads, headphones, and stock photos permanently excluded; keeping only the sleek black/cyan/coral palette, glowing dotted wave lines, circuit texture, and clean 3D geometric motifs).
  - **One continuous narrative & Single Canonical DAG** — Parts 04 and 05 share the exact same verified 9-task DAG and exact numbers; zero contradiction, zero repetition.
  - **Animation-First (#1 Priority):** Smooth native PowerPoint OOXML transitions (`cover_left` / `fade`) and progressive DAG / Gantt / card animations via `core/animations.py`.
  - **Strict part isolation:** Every teammate (and their AI agent) edits **ONLY their own `parts/part_0N_*.py`** file.

---

## 2. Mandatory Agent Startup Protocol (Do This BEFORE Writing Any Code)

Every AI agent (Antigravity, Claude Code, Cursor, Codex) **MUST** do these steps before creating or editing any slide code:

1. **Read & Follow Project Skills First:** Read `.agents/skills/pptx/SKILL.md` in full (and `.agents/skills/pdf/SKILL.md` whenever reading course PDFs).
   - *Stack Override:* Use **Python (`python-pptx` + `core/`)** instead of `pptxgenjs` so all 8 parts compile into one unified animated `.pptx` via `build.py`.
2. **Inspect the Shared Core:** Read `core/theme.py`, `core/layouts.py`, and `core/animations.py` so every slide strictly obeys the locked colors, typography (`Poppins` bundled in `fonts/` + `Consolas`), 9 clean in-memory motifs, and native OOXML animations. The 12 layouts (`L01`–`L12`) plus `add_dag_diagram()` and `add_gantt_chart()` are your toolkit — custom on-theme diagrams are welcome inside your own part file.
3. **Respect Scope, Neighbors & Slide Cap:** Confirm your single file (`parts/part_0N_*.py`) in Section 3, obey the Non-Overlap Matrix in Section 5, use the **verified numbers** in Section 6, and stay strictly at **3 slides target (4 absolute max, zero blank divider slides)**.
4. **Build, Validate & Visually QA:** Build your part (`python build.py --part N --validate`) and visually inspect every rendered slide via `.\scripts\render_qa.ps1` before finishing.

---

## 3. Team Roster & Strict Part Ownership (8 Members)

| Part # | Team Member | Assigned Topic | Owned File (ONLY edit this file) |
| :---: | :--- | :--- | :--- |
| **01** | **Omar Abdelsalam Abdelfattah Mohamed Afifi** | Problem Context, DAG Model & List Scheduling | `parts/part_01_problem_model.py` |
| **02** | **Amr Abdelazeem Saeed Mohamed** *(Group 6 & Repo Lead)* | HLFET Core Idea & Static `b-level` Priority Calculation | `parts/part_02_hlfet_blevel.py` |
| **03** | **Ahmed Hassan Mohamed Mostafa** | Algorithm Mechanics, Pseudocode & Complexity Analysis | `parts/part_03_algorithm_complexity.py` |
| **04** | **Omar Mounir Mohamed Arafa** | Worked Example (Part A): Canonical DAG & `b-level` Trace | `parts/part_04_example_blevel.py` |
| **05** | **Omar Mohamed Fawzy Fahmy Morsi Aboelenein** | Worked Example (Part B): Trace, Gantt Chart & Metrics | `parts/part_05_example_gantt.py` |
| **06** | **Amr Khaled Husseini Mohamed Tawfik** | Strengths & Visual Failure Modes (High-CCR / Static Limits) | `parts/part_06_pros_cons.py` |
| **07** | **Ali Mohamed Ali Abdallah Omara** | Comparative Analysis (HLFET vs. ETF, MCP, HEFT, LPT) | `parts/part_07_comparison.py` |
| **08** | **Omar Ahmed Abdelaziz Mashhour** | Applicability in Parallel & Distributed Systems & Case Studies | `parts/part_08_applicability.py` |

### Shared / Coordinator-Only Files (DO NOT modify inside individual part tasks)
- `core/theme.py` — Locked palette, fonts (`Poppins` bundled in `fonts/` + `Consolas`), 9 clean in-memory motifs, drawing primitives.
- `core/layouts.py` — Template-matched `L01`–`L12` layouts + `add_dag_diagram()` & `add_gantt_chart()`.
- `core/animations.py` — Native PowerPoint OOXML animations & slide transitions (`pml.xsd`-valid).
- `parts/part_00_intro.py` & `parts/part_09_conclusion.py` — Shared Cover, Roadmap, Conclusion & References.
- `build.py` — Master deck compiler (full build or single-part preview + validation + hard slide cap).
- `AGENTS.md` — This contract file.

---

## 4. Non-Negotiable Rules (Hard Constraints)

### Rule 1 — Strict File & Ownership Isolation
- When asked to work on Member *N*'s part, **ONLY edit `parts/part_0N_*.py`** (and optional `assets/part_0N/`).
- **NEVER** edit another teammate's part file or modify `core/` / `build.py` during an individual part task.

### Rule 2 — Tight, Zero-Fluff Slide Budget (3 Slides Target / 4 Absolute Max)
- **Target:** **Exactly 3 high-signal slides** per member (24 content slides total across 8 members + 3 shared intro/outro = **27 slides total**, ideal for a ~15-minute lecture slot!).
- **NO Blank Section-Divider Slides:** Never waste 1 of your 3 slides on a title-only divider. Use the `part_tag` badge in `add_slide_header()` (e.g., `PART 02  ·  AMR ABDELAZEEM`) to mark your section cleanly!
- **Hard Cap:** **4 slides maximum** — `build.py` automatically rejects any part returning > 4 slides. Move deep spoken narration into `slide.notes_slide.notes_text_frame.text`.

### Rule 3 — Single Locked Visual Language (Zero Clipart, Zero Gamepads)
- Strictly import all colors, fonts, motifs, panels, DAG/Gantt builders, and layouts from `core/theme.py` and `core/layouts.py`.
- **Never** invent random hex colors, foreign fonts, decorative AI accent stripes under titles, or wall-of-text bullet dumps.
- **Never** reference excluded template images (gamepads/controllers, headphones, stock portraits, Credits slide). Only use the **9 clean motifs** exposed in `core/theme.py` (`MOTIFS`).
- Vary layouts across your 3 slides (never repeat the exact same layout back-to-back).

### Rule 4 — Animation-First Policy (Priority #1)
- Every slide **MUST** use `SlideAnimator` from `core/animations.py` with a smooth transition (`cover_left` or `fade`) and clean staggered/step-by-step reveals (e.g., DAG nodes zooming in bottom-up, Gantt bars wiping right in execution order).
- Always run `python build.py --part N --validate` so OOXML stays 100% repair-free in PowerPoint.

### Rule 5 — Zero Content Overlap & Seamless Narrative Flow
- Treat Parts 01–08 as **one continuous engineering story**, NOT 8 disconnected mini-decks!
- **NEVER re-define "What is DAG scheduling?" or "What is HLFET?"** after Parts 01–02.
- Follow the exact handoff boundaries in Section 5 and use the exact shared notation & numbers in Section 6.

---

## 5. Content Scope & Non-Overlap Matrix (All 8 Parts)

| Part | Owner & Topic | MUST Cover (3-Slide Target Scope) | MUST NOT Re-Explain (Out of Scope) | Narrative Bridge |
| :---: | :--- | :--- | :--- | :--- |
| **01** | **Omar Abdelsalam**<br>*Problem & System Model* | **S1:** Why parallel task scheduling matters (minimize Makespan $C_{\max}$, NP-complete) + crisp contrast vs. OS CPU schedulers (Round Robin/SJF = independent, dynamic, preemptive vs. DAG = dependent, static, non-preemptive).<br>**S2:** Formal System Model: DAG $G=(V,E,w)$ + $P$ Homogeneous Processors + zero communication assumption ($c_{ij}=0$).<br>**S3:** Two-Phase List Scheduling paradigm (Phase 1: Priority Assignment → Phase 2: Processor Selection). | HLFET's `b-level` formula (P2); pseudocode/Big-O (P3); worked 9-task DAG (P4–P5); pros/cons (P6). | **Opens technical story** → hands off to **HLFET's priority metric (P2)**. |
| **02** | **Amr Abdelazeem**<br>*HLFET Core Idea & Static `b-level`* | **S1:** Introducing **HLFET** (Adam, Chandy & Dickson, 1974): *"Highest Level First with Estimated Times"* — look-ahead critical-path intuition.<br>**S2:** Formal recursive **Static Bottom-Level (`b-level`)** formula: $b(n_i) = w(n_i) + \max_{n_j \in \text{succ}(n_i)} b(n_j)$, bottom-up from exit node, explicitly ignoring $c_{ij}=0$.<br>**S3:** **Visual Proof (Mini-DAG #1, Section 6.2):** Side-by-side comparison showing HLFET (`Makespan=15`) beating Naive Longest-Ready-First (`Makespan=19`, 21% faster). | Full pseudocode & complexity derivation (P3); the 9-task Canonical DAG (P4–P5); High-CCR failure counterexample (P6); full 5-algorithm table (P7). | Builds on **P1's two-phase model** → hands `b-level` into **execution mechanics (P3)**. |
| **03** | **Ahmed Hassan**<br>*Algorithm Steps, Pseudocode & Complexity* | **S1:** Complete step-by-step HLFET algorithm & clean `Consolas` pseudocode (bottom-up `b-level` → Ready Priority Queue → First Available Processor).<br>**S2:** Implementation subtleties: Ready List unlocking when in-degree hits 0, **Tie-Breaking** rules (e.g., lower task ID / more successors), and **Non-Insertion** policy (no backfilling earlier idle gaps).<br>**S3:** Exact **Time & Space Complexity** breakdown: $O(V+E)$ topo/b-level + $O(V\log V)$ priority queue + $O(V\cdot P)$ or $O(V\log P)$ assignment → $O(V^2)$ worst-case / $O(V\log V + E)$ sparse — why scheduling overhead is minimal. | Re-deriving `b-level` intuition (P2); executing the 9-task example (P4–P5); pros/cons debate (P6). | Turns **P2's math** into executable algorithm → hands off to **live trace (P4)**. |
| **04** | **Omar Mounir Arafa**<br>*Worked Example A: Canonical DAG & `b-level`* | **S1:** Introduce our **Single Canonical 9-Task DAG** (Section 6.1 — Parallel Image/Data Pipeline, $T_1..T_9$, $P=3$ homogeneous processors).<br>**S2:** Animated **Bottom-Up `b-level` Computation** layer-by-layer ($T_9 \to T_8,T_7 \to T_6,T_5 \to T_4,T_3,T_2 \to T_1$).<br>**S3:** Ranked Priority Table + **Critical Path** ($T_1 \to T_2 \to T_5 \to T_8 \to T_9$, length $T_\infty = 17$, highlighting tie $b(T_3)=b(T_4)=11$). | Processor assignment trace & Gantt chart (P5); speedup/SLR calculation (P5); pros/cons (P6). | Feeds the **exact ranked priority table** straight into **P5's live scheduling**. |
| **05** | **Omar Mohamed Fawzy**<br>*Worked Example B: Trace, Gantt & Metrics* | **S1:** Step-by-step **Scheduling Trace Table** (Steps 1–9: Ready Queue snapshot, Chosen Task, Processor $P_1/P_2/P_3$, `[Start, Finish]`) on the **exact Canonical DAG from P4**.<br>**S2:** Animated **Gantt Chart** (`L10_gantt_stage`) across $P_1, P_2, P_3$ showing Critical Path on $P_1$ and idle gaps on $P_2, P_3$.<br>**S3:** Quantitative Performance Analysis: $T_1=32$, Makespan $C_{\max}=17$, Speedup $S_3=1.88\times$, Efficiency $E_3=62.7\%$, **SLR $= 1.00$ (Optimal)**, Idle $= 19$. | Re-computing `b-level` from scratch (P4); High-CCR failure proof (P6); comparing vs ETF/HEFT (P7). | Proves HLFET's strength on zero-comm DAGs → bridges to **where it breaks (P6)**. |
| **06** | **Amr Khaled**<br>*Advantages, Disadvantages & Limitations* | **S1:** Genuine Engineering Strengths: extreme simplicity, deterministic schedules, ultra-low $O(V^2)$ complexity, near-optimal under low/zero communication.<br>**S2:** **Visual Proof — The High-CCR Failure Mode (Mini-DAG #2, Section 6.3):** 4-node DAG where ignoring $c_{12}=8$ explodes actual makespan from **9 → 15 (+67% worse!)**.<br>**S3:** Structural Limitations: Homogeneous-only assumption, **Non-Insertion** idle-hole waste, and sensitivity to inaccurate *Estimated Times*. | Full 5-algorithm comparison matrix (P7); real-world deployment/cloud guide (P8). | Exposes HLFET's blind spots → motivates **comparing against course alternatives (P7)**. |
| **07** | **Ali Mohamed**<br>*Comparative Analysis (Course Algorithms)* | **S1:** Comprehensive Matrix (`L06_comparison_table`): **HLFET vs. ETF vs. MCP vs. HEFT vs. LPT** across Task Model, Processor Model, Priority Metric, Comm Awareness, Complexity.<br>**S2:** Visual Trade-off Chart (`L11_chart_and_metrics`): **Scheduling Overhead vs. Makespan Quality** under Low CCR vs. High CCR.<br>**S3:** Head-to-Head Verdict: when HLFET beats LPT (dependencies) & competes with ETF/MCP (low CCR) vs. when ETF/MCP/HEFT dominate (high CCR / heterogeneous). | Re-proving the 4-node CCR counterexample (P6); real-world OpenMP/Pegasus systems & decision checklist (P8). | Positions HLFET among all 5 course algorithms → bridges to **real-world systems (P8)**. |
| **08** | **Omar Ahmed Mashhour**<br>*Applicability & Real-World Systems* | **S1:** **Sweet Spot (Where HLFET Shines):** Shared-memory multicore / SMP / OpenMP task graphs, compile-time static scheduling, compute-bound pipelines (low CCR), and fast research baseline.<br>**S2:** **Danger Zone (Distributed Systems):** Geo-distributed clusters, high network latency (high CCR), heterogeneous CPU+GPU nodes, dynamic unpredictable workloads.<br>**S3:** **Legacy & Engineering Decision Checklist:** How HLFET's `b-level` evolved into HEFT's upward rank (Pegasus, scientific DAG workflows) + crisp 4-point *"When to choose HLFET"* guide. | Repeating textbook definitions (P1–P2) or the 5-algorithm table (P7). | **Closes the engineering story** → hands directly to Conclusion & Q&A (`part_09`). |

---

## 6. Computer-Verified Shared Examples & Exact Numbers (SINGLE SOURCE OF TRUTH)

> All numbers below were mathematically verified by simulation. **NEVER alter these numbers** so Parts 02, 04, 05, and 06 stay 100% consistent!

### 6.1 Canonical 9-Task DAG (Parts 04 & 05 — $P = 3$ Homogeneous Processors)
**Context:** Parallel Image/Data Analytics Pipeline (`T1..T9`), zero communication cost ($c_{ij}=0$).
- **Tasks & Weights $w(T_i)$:**
  `T1=2` (Ingest), `T2=4` (Feature A), `T3=3` (Filter B), `T4=5` (Edge C), `T5=6` (Transform), `T6=3` (Histogram), `T7=4` (Segment), `T8=3` (Fusion), `T9=2` (Export).
- **Directed Edges $E$:**
  `T1→T2, T1→T3, T1→T4, T2→T5, T2→T6, T3→T6, T3→T7, T4→T7, T5→T8, T6→T8, T7→T9, T8→T9`.
- **Exact Static `b-levels` (Bottom-Up):**
  - `b(T9) = 2`
  - `b(T8) = 3 + 2 = 5`
  - `b(T7) = 4 + 2 = 6`
  - `b(T6) = 3 + b(T8) = 8`
  - `b(T5) = 6 + b(T8) = 11`
  - `b(T4) = 5 + b(T7) = 11` *(tie with T3!)*
  - `b(T3) = 3 + max(b(T6)=8, b(T7)=6) = 11` *(tie with T4!)*
  - `b(T2) = 4 + max(b(T5)=11, b(T6)=8) = 15`
  - `b(T1) = 2 + max(15, 11, 11) = 17`
- **Critical Path:** `T1 → T2 → T5 → T8 → T9` (length $T_\infty = 17$).
- **Exact HLFET Schedule (Tie-break: lower task ID, lowest free processor index):**
  1. `T1` → **P1 `[0, 2]`** *(Ready: T1(17))*
  2. `T2` → **P1 `[2, 6]`** *(Ready: T2(15), T3(11), T4(11))*
  3. `T3` → **P2 `[2, 5]`** *(Ready: T3(11), T4(11) — tie-break T3 < T4)*
  4. `T4` → **P3 `[2, 7]`** *(Ready: T4(11))*
  5. `T5` → **P1 `[6, 12]`** *(Ready at t=6: T5(11), T6(8))*
  6. `T6` → **P2 `[6, 9]`** *(Ready at t=6: T6(8); P2 idle [5,6] waiting on T2)*
  7. `T7` → **P3 `[7, 11]`** *(Ready at t=7: T7(6))*
  8. `T8` → **P1 `[12, 15]`** *(Ready at t=12: T8(5))*
  9. `T9` → **P1 `[15, 17]`** *(Ready at t=15: T9(2))*
- **Exact Performance Metrics:**
  - Sequential Work $T_1 = 32$ | Critical Path $T_\infty = 17$ | **Makespan $C_{\max} = 17$**
  - **Speedup $S_3 = 32 / 17 = 1.88\times$** | **Efficiency $E_3 = 62.7\%$** | **SLR $= 17 / 17 = 1.00$ (Optimal!)** | **Total Idle $= 19$ units**

### 6.2 Mini-DAG #1 — Why `b-level` Beats Naive Longest-Ready-First (Part 02 — $P = 2$)
- **Tasks:** `T1(2)→{T2(3), T3(6), T4(5)}`, `T2(3)→T5(7)`, `{T3, T4, T5}→T6(2)`.
- **b-levels:** `b(T1)=14, b(T2)=12, b(T5)=9, b(T3)=8, b(T4)=7, b(T6)=2`.
- **HLFET Schedule (`Makespan = 15`):** `P1: T1[0,2], T2[2,5], T5[5,12], T6[13,15]` | `P2: T3[2,8], T4[8,13]`.
- **Naive Longest-Ready-First (`Makespan = 19`):** `P1: T1[0,2], T3[2,8], T5[10,17], T6[17,19]` | `P2: T4[2,7], T2[7,10]`.
- **Result:** HLFET picks smaller `T2(w=3)` before heavier `T3(w=6)` & `T4(w=5)` → **21% shorter makespan (15 vs 19)!**

### 6.3 Mini-DAG #2 — High-CCR Communication Failure Counterexample (Part 06 — $P = 2$)
- **Tasks:** `T1(2)`, `T2(2)`, `T3(4)`, `T4(2)`.
- **Edges with Communication Costs:** `c(T1,T2)=8` (heavy!), `c(T1,T3)=1`, `c(T2,T4)=1`, `c(T3,T4)=8` (heavy!).
- **HLFET (ignores comm):** `b(T3)=6 > b(T2)=4` → places `T1, T3, T4` on `P1` and splits `T2` onto `P2`! Splitting heavy edge `c(T1,T2)=8` delays `T2` to `[10,12]` and `T4` to `[13,15]` → **Actual Makespan = 15**.
- **Comm-Aware Schedule:** Keeps heavy pairs local (`P1: T1[0,2], T2[2,4]`; `P2: T3[3,7], T4[7,9]`) → **Actual Makespan = 9 (40% faster!)**.

---

## 7. Locked Visual Theme & Toolkit (`LOCKED` ✅)

- **Reference Template:** `templates/master_template.pptx` (*Minimal 3D Technology Consulting*, `20.00" × 11.25"` 16:9).
- **Fonts (Exact Template Font Bundled in `fonts/`):** `Poppins` (`Light`, `Regular`, `Medium`, `SemiBold`, `Bold` — install once from `fonts/`) + `Consolas` (Pseudocode/Math/Complexity). Save final deck with **Embed All Characters** for the lecture hall PC.
- **Locked Palette (`core/theme.py` — 100% True to `master_template.pptx`):**
  - `OBSIDIAN` `#000000` (Pure black primary canvas — NO generic dark-navy boxes!)
  - `WHITE` `#FFFFFF` (Bold editorial titles & crisp copy) | `TEXT_SOFT` `#D2DCE2`
  - `LIGHT_CARD` `#F0F0F0` (Exact template crisp white cards with `#000000` `INK_DARK` text)
  - `CYBER_TEAL` `#10B5BF` (Signature solid teal cards, hairlines, numbers, parallel tasks)
  - `NEON_CYAN` `#36F4FF` (Electric highlights, Critical Path glow, active badges)
  - `SIGNAL_CORAL` `#ED7843` (**Surgical warning accent only:** High-CCR failure edges / danger zone hairlines — NEVER giant orange cards!)
- **11 Clean In-Memory Motifs (`add_motif(slide, name, ...)`):**
  `wave_mesh`, `black_fade`, `topo_ribbon`, `scan_overlay`, `circuit_pcb`, `wave_vortex`, `chrome_gear`, `chrome_sphere`, `dot_cone`, `wave_ribbon`, `chrome_bolt`.
- **17 True-to-Template Layouts (`core/layouts.py`) + Embeddable HLFET Primitives:**
  `L01_cover`, `L02_toc_roadmap`, `L03_cinematic_banner`, `L04_circuit_pillars`, `L05_quad_open`, `L06_white_teal_split`, `L07_code_formula`, `L08_triad_cards`, `L09_dag_stage`, `L10_gantt_stage`, `L11_white_card_chart`, `L12_comparison_table`, `L13_metric_rings`, `L14_spotlight`, `L15_big_statement`, `L16_process_rail`, `L17_pill_rows` + `add_dag_diagram()` & `add_gantt_chart()`.

---

## 8. Standard Module Signature & Before Finishing

Every member file `parts/part_0N_<slug>.py` exposes one function:
```python
def build_part_0N(prs) -> list:
    """Append 3 slides (hard cap 4) for Part N to `prs` and return the created slide list."""
```
Before finishing your part:
1. Verify ONLY `parts/part_0N_*.py` was edited and total slides are **3 (max 4)** with zero overlap against Section 5.
2. Run `python build.py --part N --validate` (must exit 0 with zero OOXML errors).
3. Render & visually inspect every slide:
   ```powershell
   .\scripts\render_qa.ps1 -InputPptx dist\part_0N_preview.pptx -OutDir dist\qa_part_0N
   ```
