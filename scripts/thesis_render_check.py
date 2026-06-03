from __future__ import annotations

import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


RENDER_DOCX = Path(
    r"C:\Users\HONG\.codex\plugins\cache\openai-primary-runtime\documents\26.521.10419\skills\documents\render_docx.py"
)
PYTHON = Path(r"C:\Users\HONG\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe")
WORKSPACE_ROOT = Path(r"E:\codex\5.26")


def candidate_soffice_paths() -> list[Path]:
    paths: list[Path] = []
    found = shutil.which("soffice") or shutil.which("soffice.exe")
    if found:
        paths.append(Path(found))
    for base in (Path(r"C:\Program Files"), Path(r"C:\Program Files (x86)")):
        paths.extend(
            [
                base / "LibreOffice" / "program" / "soffice.exe",
                base / "LibreOffice 7" / "program" / "soffice.exe",
                base / "LibreOffice 24" / "program" / "soffice.exe",
                base / "OpenOffice 4" / "program" / "soffice.exe",
            ]
        )
    # Keep order, remove duplicates.
    deduped: list[Path] = []
    seen: set[str] = set()
    for path in paths:
        key = str(path).lower()
        if key not in seen:
            seen.add(key)
            deduped.append(path)
    return deduped


def find_soffice() -> Path | None:
    for path in candidate_soffice_paths():
        if path.exists():
            return path
    return None


def find_pdftoppm() -> Path | None:
    found = shutil.which("pdftoppm") or shutil.which("pdftoppm.exe")
    if found:
        return Path(found)
    roots = [
        WORKSPACE_ROOT / "tools" / "poppler",
        Path(r"C:\Program Files"),
        Path(r"C:\Program Files (x86)"),
    ]
    for root in roots:
        if root.exists():
            for path in root.rglob("pdftoppm.exe"):
                return path
    return None


def export_pdf_with_word(input_path: Path, output_dir: Path) -> Path | None:
    output_dir.mkdir(parents=True, exist_ok=True)
    temp_docx = output_dir / "word-render-input.docx"
    pdf_path = output_dir / "word-export.pdf"
    shutil.copy2(input_path, temp_docx)
    if pdf_path.exists():
        pdf_path.unlink()

    ps = rf"""
$ErrorActionPreference = 'Stop'
$doc = '{str(temp_docx).replace("'", "''")}'
$pdf = '{str(pdf_path).replace("'", "''")}'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$opened = $null
try {{
  $opened = $word.Documents.Open($doc, $false, $true, $false)
  $opened.ExportAsFixedFormat($pdf, 17)
}} finally {{
  if ($opened -ne $null) {{ $opened.Close($false) }}
  $word.Quit()
}}
"""
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps],
        text=True,
        capture_output=True,
        timeout=180,
    )
    if proc.returncode != 0:
        if proc.stdout:
            print(proc.stdout, end="")
        if proc.stderr:
            print(proc.stderr, end="", file=sys.stderr)
        return None
    return pdf_path if pdf_path.exists() and pdf_path.stat().st_size > 0 else None


def render_pdf_with_poppler(pdf_path: Path, output_dir: Path, dpi: int = 150) -> list[Path]:
    pdftoppm = find_pdftoppm()
    if pdftoppm is None:
        print("RENDER_SKIPPED: pdftoppm.exe was not found.")
        print("Download Poppler for Windows and place it under E:\\codex\\5.26\\tools\\poppler, or add pdftoppm.exe to PATH.")
        return []
    for old in output_dir.glob("page-*.png"):
        old.unlink()
    prefix = output_dir / "page"
    proc = subprocess.run(
        [str(pdftoppm), "-png", "-r", str(dpi), str(pdf_path), str(prefix)],
        text=True,
        capture_output=True,
    )
    if proc.returncode != 0:
        if proc.stdout:
            print(proc.stdout, end="")
        if proc.stderr:
            print(proc.stderr, end="", file=sys.stderr)
        return []
    return sorted(output_dir.glob("page-*.png"), key=lambda p: [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", p.name)])


def scan_sparse_pages(pages: list[Path]) -> list[tuple[str, str, float]]:
    try:
        from PIL import Image
    except Exception:
        print("PAGE_SCAN_SKIPPED: Pillow is unavailable.")
        return []

    findings: list[tuple[str, str, float]] = []
    for path in pages:
        img = Image.open(path).convert("L")
        hist = img.histogram()
        total = img.size[0] * img.size[1]
        nonwhite = sum(hist[:245])
        ratio = nonwhite / total
        if ratio < 0.002:
            findings.append((path.name, "blank-like", ratio))
        elif ratio < 0.01:
            findings.append((path.name, "sparse", ratio))
    return findings


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Render a DOCX for thesis-format visual QA when LibreOffice/soffice is available."
    )
    parser.add_argument("input", type=Path, help="Input .docx file")
    parser.add_argument("--output-dir", type=Path, help="Directory for rendered page PNGs")
    parser.add_argument("--emit-pdf", action="store_true", help="Also keep the intermediate PDF")
    parser.add_argument("--prefer-libreoffice", action="store_true", help="Use LibreOffice before Microsoft Word")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    input_path = args.input.resolve()
    if not input_path.exists():
        print(f"ERROR: input file not found: {input_path}", file=sys.stderr)
        return 2
    output_dir = (args.output_dir or input_path.with_name(input_path.stem + "_rendered")).resolve()

    if not args.prefer_libreoffice:
        pdf_path = export_pdf_with_word(input_path, output_dir)
        if pdf_path:
            pages = render_pdf_with_poppler(pdf_path, output_dir)
            if pages:
                print(f"RENDER_OK_WORD: {len(pages)} page image(s) written to {output_dir}")
                print(f"PDF: {pdf_path}")
                findings = scan_sparse_pages(pages)
                if findings:
                    for name, kind, ratio in findings:
                        print(f"PAGE_SCAN: {name} {kind} {ratio:.5f}")
                else:
                    print("PAGE_SCAN_OK: no blank-like or sparse pages detected.")
                return 0
            print("RENDER_SKIPPED: Word exported PDF, but PDF-to-PNG rendering is unavailable.")
            return 10
        print("WORD_EXPORT_FAILED: Microsoft Word COM export did not produce a PDF; trying LibreOffice if available.", file=sys.stderr)

    if not RENDER_DOCX.exists():
        print(f"ERROR: render_docx.py not found: {RENDER_DOCX}", file=sys.stderr)
        return 2

    soffice = find_soffice()
    if soffice is None:
        print("RENDER_SKIPPED: neither Microsoft Word export nor LibreOffice/soffice rendering is available.")
        print("Close the target document in Word and retry, or install LibreOffice/add soffice.exe to PATH.")
        return 10

    env = os.environ.copy()
    env["PATH"] = str(soffice.parent) + os.pathsep + env.get("PATH", "")

    cmd = [
        str(PYTHON),
        str(RENDER_DOCX),
        str(input_path),
        "--output_dir",
        str(output_dir),
    ]
    if args.emit_pdf:
        cmd.append("--emit_pdf")

    proc = subprocess.run(cmd, env=env, text=True, capture_output=True)
    if proc.stdout:
        print(proc.stdout, end="")
    if proc.stderr:
        print(proc.stderr, end="", file=sys.stderr)
    if proc.returncode != 0:
        print(f"RENDER_FAILED: render_docx.py exited with {proc.returncode}", file=sys.stderr)
        return proc.returncode

    pages = sorted(output_dir.glob("page-*.png"))
    print(f"RENDER_OK: {len(pages)} page image(s) written to {output_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
