"""Master Presentation Compiler for HLFET — Parallel List Scheduling (Group 6).

Usage:
    python build.py                        # Build complete 8-member unified presentation
    python build.py --part 2               # Build only Part 2 into dist/part_02_preview.pptx
    python build.py --part 2 --validate    # Build + run OOXML validate.py automatically
    python build.py --list                 # Show all 8 team parts and owned files
"""

from __future__ import annotations

import argparse
import importlib
import subprocess
import sys
from pathlib import Path

from core.theme import apply_theme_fonts, new_presentation

REPO_ROOT = Path(__file__).resolve().parent
DIST_DIR = REPO_ROOT / "dist"
VALIDATE_SCRIPT = REPO_ROOT / ".agents" / "skills" / "pptx" / "scripts" / "office" / "validate.py"

TARGET_SLIDES_PER_PART = 3
MAX_SLIDES_PER_PART = 4

PARTS_REGISTRY = {
    1: ("parts.part_01_problem_model", "build_part_01", "Omar Abdelsalam Abdelfattah Mohamed Afifi", "Problem Context, DAG Model & List Scheduling"),
    2: ("parts.part_02_hlfet_blevel", "build_part_02", "Amr Abdelazeem Saeed Mohamed", "HLFET Core Idea & Static b-level Priority"),
    3: ("parts.part_03_algorithm_complexity", "build_part_03", "Ahmed Hassan Mohamed Mostafa", "Algorithm Mechanics, Pseudocode & Complexity"),
    4: ("parts.part_04_example_blevel", "build_part_04", "Omar Mounir Mohamed Arafa", "Worked Example (A): Canonical DAG & b-level"),
    5: ("parts.part_05_example_gantt", "build_part_05", "Omar Mohamed Fawzy Fahmy Morsi Aboelenein", "Worked Example (B): Trace, Gantt & Metrics"),
    6: ("parts.part_06_pros_cons", "build_part_06", "Amr Khaled Husseini Mohamed Tawfik", "Strengths & Visual Failure Modes (High-CCR)"),
    7: ("parts.part_07_comparison", "build_part_07", "Ali Mohamed Ali Abdallah Omara", "Comparative Analysis (HLFET vs Course Algos)"),
    8: ("parts.part_08_applicability", "build_part_08", "Omar Ahmed Abdelaziz Mashhour", "Applicability in Parallel & Distributed Systems"),
}


def _run_part(prs, part_num: int) -> int:
    mod_name, fn_name, owner, topic = PARTS_REGISTRY[part_num]
    mod = importlib.import_module(mod_name)
    fn = getattr(mod, fn_name)
    before = len(prs.slides)
    returned = fn(prs)
    after = len(prs.slides)
    added = after - before
    if returned is not None and len(returned) != added:
        print(f"[WARN] Part {part_num:02d} returned {len(returned)} slides, actual added={added}")
    if added > MAX_SLIDES_PER_PART:
        raise ValueError(
            f"RULE 2 VIOLATION in Part {part_num:02d} ({owner}): "
            f"produced {added} slides (hard cap is {MAX_SLIDES_PER_PART} max; target {TARGET_SLIDES_PER_PART})."
        )
    print(f"  Part {part_num:02d} | {added:2d} slide(s) | {topic} ({owner})")
    return added


def build_deck(part_only: int | None = None, out_path: Path | None = None) -> Path:
    DIST_DIR.mkdir(parents=True, exist_ok=True)
    prs = new_presentation()

    if part_only is not None:
        if part_only not in PARTS_REGISTRY:
            raise SystemExit(f"Invalid --part {part_only}. Must be 1..8.")
        print(f"Building single-part preview: Part {part_only:02d}")
        _run_part(prs, part_only)
        target = out_path or (DIST_DIR / f"part_{part_only:02d}_preview.pptx")
    else:
        print("Building full unified deck (Intro + Parts 01-08 + Conclusion):")
        intro_mod = importlib.import_module("parts.part_00_intro")
        before = len(prs.slides)
        intro_mod.build_part_00(prs)
        print(f"  Part 00 | {len(prs.slides) - before:2d} slide(s) | Cover & 8-Part Engineering Roadmap")

        for num in sorted(PARTS_REGISTRY):
            _run_part(prs, num)

        outro_mod = importlib.import_module("parts.part_09_conclusion")
        before = len(prs.slides)
        outro_mod.build_part_09(prs)
        print(f"  Part 09 | {len(prs.slides) - before:2d} slide(s) | Engineering Takeaways, References & Q&A")
        target = out_path or (DIST_DIR / "HLFET_Group6_Parallel_Scheduling.pptx")

    apply_theme_fonts(prs)
    prs.save(str(target))
    print(f"\nSaved: {target} ({len(prs.slides)} total slide(s))")
    return target


def run_validation(pptx_path: Path) -> int:
    if not VALIDATE_SCRIPT.exists():
        print(f"[WARN] validate.py not found at {VALIDATE_SCRIPT}")
        return 1
    print(f"\nRunning OOXML validation on {pptx_path.name} ...")
    res = subprocess.run([sys.executable, str(VALIDATE_SCRIPT), str(pptx_path)])
    return res.returncode


def main() -> int:
    parser = argparse.ArgumentParser(description="Build HLFET Group 6 Parallel List Scheduling PPTX presentation.")
    parser.add_argument("--part", type=int, choices=range(1, 9), metavar="1..8", help="Build only one member part")
    parser.add_argument("--out", type=Path, help="Optional custom output .pptx path")
    parser.add_argument("--validate", action="store_true", help="Run .agents/skills/pptx validate.py after build")
    parser.add_argument("--list", action="store_true", help="List all 8 parts and owners")
    args = parser.parse_args()

    if args.list:
        print("HLFET Parallel List Scheduling (Group 6) — Team Parts:")
        for num, (mod_name, _, owner, topic) in PARTS_REGISTRY.items():
            file_path = mod_name.replace(".", "/") + ".py"
            print(f"  Part {num:02d} | {file_path:40s} | {topic:46s} | {owner}")
        return 0

    out_file = build_deck(part_only=args.part, out_path=args.out)
    if args.validate:
        return run_validation(out_file)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
