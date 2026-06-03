from __future__ import annotations

import argparse
import subprocess
import sys
from pathlib import Path


def ps_quote(path: Path) -> str:
    return str(path).replace("'", "''")


def finalize_with_word(docx_path: Path) -> int:
    ps = f"""
$ErrorActionPreference = 'Stop'
$path = '{ps_quote(docx_path)}'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $null
try {{
  $doc = $word.Documents.Open($path, $false, $false, $false)
  foreach ($field in $doc.Fields) {{ $null = $field.Update() }}
  foreach ($toc in $doc.TablesOfContents) {{ $toc.Update() }}
  foreach ($story in $doc.StoryRanges) {{
    $range = $story
    while ($range -ne $null) {{
      foreach ($field in $range.Fields) {{ $null = $field.Update() }}
      $range = $range.NextStoryRange
    }}
  }}
  $doc.Save()
}} finally {{
  if ($doc -ne $null) {{ $doc.Close($true) }}
  $word.Quit()
}}
"""
    proc = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps],
        text=True,
        capture_output=True,
        timeout=240,
    )
    if proc.stdout:
        print(proc.stdout, end="")
    if proc.stderr:
        print(proc.stderr, end="", file=sys.stderr)
    return proc.returncode


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Finalize a DOCX with Microsoft Word: update fields/TOC and save.")
    parser.add_argument("input", type=Path, help="DOCX file to finalize in place")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    docx_path = args.input.resolve()
    if not docx_path.exists():
        print(f"ERROR: input not found: {docx_path}", file=sys.stderr)
        return 2
    if docx_path.suffix.lower() != ".docx":
        print("ERROR: input must be .docx", file=sys.stderr)
        return 2
    code = finalize_with_word(docx_path)
    if code == 0:
        print(f"WORD_FINALIZE_OK: {docx_path}")
    else:
        print(f"WORD_FINALIZE_FAILED: {code}", file=sys.stderr)
    return code


if __name__ == "__main__":
    raise SystemExit(main())
