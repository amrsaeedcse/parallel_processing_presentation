# HLFET — Highest Level First with Estimated Times (Group 6)

Unified **8-member** Distributed & Parallel Processing presentation built with **Vibe-Coding Python (`python-pptx` + native OOXML animations)**, locked to `templates/master_template.pptx` (*Minimal 3D Technology Consulting* — Cyber Teal, Neon Cyan, Obsidian & Signal Coral).

> **Every contributor & AI agent MUST read [`AGENTS.md`](./AGENTS.md) and `.agents/skills/pptx/SKILL.md` before editing any file.**

---

## Quick Start for Team Members (5 Steps)

1. **Clone & install Python dependencies:**
   ```bash
   git clone https://github.com/amrsaeedcse/parallel_processing_presentation.git
   cd parallel_processing_presentation
   pip install -r requirements.txt
   ```
2. **Install bundled `Poppins` fonts (once):**
   Open `fonts/`, select all 5 `Poppins-*.ttf` files, right-click → **Install**.
3. **Create your own branch (zero merge conflicts!):**
   ```bash
   git checkout -b part-0N-your-topic
   ```
4. **Edit ONLY your owned file (`parts/part_0N_*.py`)** — or prompt your AI coding agent (Antigravity / Cursor / Claude Code / Codex):
   > *"Read `AGENTS.md` and `.agents/skills/pptx/SKILL.md`, inspect `core/`, and build Part N (`parts/part_0N_*.py`) with exactly 3 high-signal animated slides (max 4, no blank divider slides) following the locked theme, verified DAG numbers, and non-overlap rules."*
5. **Build, Validate & Visually Inspect your part:**
   ```powershell
   python build.py --part N --validate
   .\scripts\render_qa.ps1 -InputPptx dist\part_0N_preview.pptx -OutDir dist\qa_part_0N
   ```

---

## Team Part Ownership (Group 6 — 8 Members)

| Part | Member | Topic | File |
| :---: | :--- | :--- | :--- |
| **01** | Omar Abdelsalam Abdelfattah Mohamed Afifi | Problem Context, DAG Model & List Scheduling | `parts/part_01_problem_model.py` |
| **02** | **Amr Abdelazeem Saeed Mohamed** *(Lead)* | HLFET Core Idea & Static `b-level` Priority | `parts/part_02_hlfet_blevel.py` |
| **03** | Ahmed Hassan Mohamed Mostafa | Algorithm Steps, Pseudocode & Complexity | `parts/part_03_algorithm_complexity.py` |
| **04** | Omar Mounir Mohamed Arafa | Worked Example (A): Canonical DAG & `b-level` | `parts/part_04_example_blevel.py` |
| **05** | Omar Mohamed Fawzy Fahmy Morsi Aboelenein | Worked Example (B): Trace, Gantt & Metrics | `parts/part_05_example_gantt.py` |
| **06** | Amr Khaled Husseini Mohamed Tawfik | Strengths & Failure Modes (High-CCR / Limits) | `parts/part_06_pros_cons.py` |
| **07** | Ali Mohamed Ali Abdallah Omara | Comparative Analysis (HLFET vs ETF/MCP/HEFT/LPT) | `parts/part_07_comparison.py` |
| **08** | Omar Ahmed Abdelaziz Mashhour | Applicability in Parallel & Distributed Systems | `parts/part_08_applicability.py` |

## Full Deck Compilation (Repo Lead)
```powershell
python build.py --validate
.\scripts\render_qa.ps1
```
Produces `dist/HLFET_Group6_Parallel_Scheduling.pptx` combining Intro + Parts 01–08 + Conclusion, automatically enforcing the **≤ 4 slides per member** hard cap.
