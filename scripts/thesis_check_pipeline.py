from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
from pathlib import Path


PYTHON = Path(r"C:\Users\HONG\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe")


def script_dir() -> Path:
    return Path(__file__).resolve().parent


def emit(text: str, *, stderr: bool = False) -> None:
    stream = sys.stderr if stderr else sys.stdout
    try:
        stream.write(text)
    except UnicodeEncodeError:
        stream.buffer.write(text.encode("utf-8", errors="replace"))


def run(cmd: list[str], *, check: bool = False) -> subprocess.CompletedProcess[str]:
    proc = subprocess.run(cmd, text=True, capture_output=True, encoding="utf-8", errors="replace")
    if proc.stdout:
        emit(proc.stdout)
    if proc.stderr:
        emit(proc.stderr, stderr=True)
    if check and proc.returncode != 0:
        raise SystemExit(proc.returncode)
    return proc


def parse_issue_count(output: str) -> int | None:
    if not output:
        return None
    start = output.find("{")
    if start == -1:
        return None
    try:
        data = json.loads(output[start:])
    except json.JSONDecodeError:
        return None
    return data.get("issue_count")


def default_render_dir(input_path: Path) -> Path:
    return input_path.with_name(f"{input_path.stem}_thesis-format-render")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Read-only thesis-format DOCX check pipeline.")
    parser.add_argument("input", type=Path, help="Input .docx file")
    parser.add_argument("--render-dir", type=Path, help="Output directory for Word-rendered PDF/PNGs")
    parser.add_argument("--no-render", action="store_true", help="Skip Word/PDF/PNG visual render check")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    input_path = args.input.resolve()
    if not input_path.exists():
        print(f"ERROR: input not found: {input_path}", file=sys.stderr)
        return 2
    if input_path.suffix.lower() != ".docx":
        print("ERROR: input must be .docx", file=sys.stderr)
        return 2

    base = script_dir()
    audit_script = base / "thesis_format_audit.py"
    quick_script = base / "thesis_docx_format.py"
    render_script = base / "thesis_render_check.py"

    print(f"CHECK_INPUT: {input_path}")

    if quick_script.exists():
        print("CHECK_STEP: quick structure classification")
        run([str(PYTHON), str(quick_script), str(input_path), "--audit"])

    issue_count: int | None = None
    if audit_script.exists():
        print("CHECK_STEP: thesis-format style audit")
        proc = subprocess.run(
            [str(PYTHON), str(audit_script), str(input_path), "--summary"],
            text=True,
            capture_output=True,
            encoding="utf-8",
            errors="replace",
            env={**os.environ, "PYTHONIOENCODING": "utf-8"},
        )
        if proc.stdout:
            emit(proc.stdout)
        if proc.stderr:
            emit(proc.stderr, stderr=True)
        if proc.returncode != 0:
            return proc.returncode
        issue_count = parse_issue_count(proc.stdout)
        if issue_count is not None:
            print(f"CHECK_ISSUES: {issue_count}")

    if not args.no_render and render_script.exists():
        print("CHECK_STEP: Word/PDF/PNG visual render")
        render_dir = (args.render_dir or default_render_dir(input_path)).resolve()
        proc = run([str(PYTHON), str(render_script), str(input_path), "--output-dir", str(render_dir), "--emit-pdf"])
        if proc.returncode not in (0, 10):
            return proc.returncode

    if issue_count == 0:
        print("CHECK_RESULT: PASS_STRUCTURE_AND_STYLE")
    elif issue_count is None:
        print("CHECK_RESULT: COMPLETED_WITHOUT_STRUCTURED_ISSUE_COUNT")
    else:
        print("CHECK_RESULT: ISSUES_FOUND")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
