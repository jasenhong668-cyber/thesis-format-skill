from __future__ import annotations

import argparse
import shutil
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


def run(cmd: list[str], *, allow_render_skip: bool = False) -> int:
    proc = subprocess.run(cmd, text=True, capture_output=True, encoding="utf-8", errors="replace")
    if proc.stdout:
        emit(proc.stdout)
    if proc.stderr:
        emit(proc.stderr, stderr=True)
    if allow_render_skip and proc.returncode == 10:
        return 0
    return proc.returncode


def unique_output_path(input_path: Path) -> Path:
    base = input_path.with_name(f"{input_path.stem}_thesis-format-fixed.docx")
    if not base.exists():
        return base
    for i in range(1, 100):
        candidate = input_path.with_name(f"{input_path.stem}_thesis-format-fixed-{i}.docx")
        if not candidate.exists():
            return candidate
    raise SystemExit("Could not choose a unique output path.")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Create a thesis-format fixed DOCX, then run the check pipeline.")
    parser.add_argument("input", type=Path, help="Input .docx file")
    parser.add_argument("-o", "--out", type=Path, help="Output .docx path")
    parser.add_argument("--overwrite", action="store_true", help="Allow replacing --out")
    parser.add_argument("--no-render", action="store_true", help="Skip final Word/PDF/PNG visual render check")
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

    output_path = (args.out.resolve() if args.out else unique_output_path(input_path))
    if output_path == input_path:
        print("ERROR: refusing to overwrite the input file.", file=sys.stderr)
        return 2
    if output_path.exists() and not args.overwrite:
        print(f"ERROR: output already exists: {output_path}", file=sys.stderr)
        return 2

    base = script_dir()
    format_script = base / "thesis_docx_format.py"
    finalize_script = base / "thesis_word_finalize.py"
    check_script = base / "thesis_check_pipeline.py"

    print(f"FIX_INPUT: {input_path}")
    print(f"FIX_OUTPUT: {output_path}")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    # Keep a byte-for-byte pre-format backup beside the output for recovery.
    backup_path = output_path.with_suffix(".source-backup.docx")
    shutil.copy2(input_path, backup_path)
    print(f"FIX_BACKUP: {backup_path}")

    code = run([str(PYTHON), str(format_script), str(input_path), "--out", str(output_path), *(["--overwrite"] if args.overwrite else [])])
    if code != 0:
        return code

    if finalize_script.exists():
        print("FIX_STEP: Word field/TOC finalization")
        code = run([str(PYTHON), str(finalize_script), str(output_path)])
        if code != 0:
            print("WARNING: Word finalization failed; output DOCX still exists but TOC/fields may need manual update.", file=sys.stderr)

    if check_script.exists():
        print("FIX_STEP: check fixed output")
        cmd = [str(PYTHON), str(check_script), str(output_path)]
        if args.no_render:
            cmd.append("--no-render")
        code = run(cmd, allow_render_skip=True)
        if code != 0:
            return code

    print(f"FIX_RESULT: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
