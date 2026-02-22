"""
build_book.py

Full build pipeline:
  1. Regenerate Front_Matter.docx
  2. Regenerate all 26 Chapter .docx files
  3. Tag chapters with Heading 1 / Heading 2 styles (for Word TOC)
  4. Assemble into The_Enterprise_Control_Plane_COMPLETE.docx with page numbers

Usage: python build_book.py
"""

import subprocess
import sys
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

GENERATE_SCRIPTS = [
    "generate_front_matter.py",
    "generate_ch1.py",
    "generate_ch2.py",
    "generate_ch3.py",
    "generate_ch4.py",
    "generate_ch5.py",
    "generate_ch6.py",
    "generate_ch7.py",
    "generate_ch8.py",
    "generate_ch9.py",
    "generate_ch10.py",
    "generate_ch11.py",
    "generate_ch12.py",
    "generate_ch13.py",
    "generate_ch14.py",
    "generate_ch15.py",
    "generate_ch16.py",
    "generate_ch17.py",
    "generate_ch18.py",
    "generate_ch19.py",
    "generate_ch20.py",
    "generate_ch21.py",
    "generate_ch22.py",
    "generate_ch23.py",
    "generate_ch24.py",
    "generate_ch25.py",
    "generate_ch26.py",
]


def run(script, label=None):
    label = label or script
    path = os.path.join(BASE_DIR, script)
    print(f"\n[{label}]")
    result = subprocess.run([sys.executable, path], capture_output=True, text=True)
    if result.stdout.strip():
        print(result.stdout.strip())
    if result.returncode != 0:
        print(f"ERROR in {script}:")
        print(result.stderr)
        sys.exit(1)


def main():
    total = len(GENERATE_SCRIPTS)

    # ── Step 1 & 2: Generate all source documents ──────────────────────────────
    print("=" * 60)
    print("STEP 1/3: Generating source documents")
    print("=" * 60)
    for i, script in enumerate(GENERATE_SCRIPTS, 1):
        run(script, label=f"{i:02d}/{total}  {script}")

    # ── Step 2: Tag chapter headings ───────────────────────────────────────────
    print("\n" + "=" * 60)
    print("STEP 2/3: Tagging heading styles")
    print("=" * 60)
    run("tag_headings.py")

    # ── Step 3: Assemble final book ────────────────────────────────────────────
    print("\n" + "=" * 60)
    print("STEP 3/3: Assembling final book")
    print("=" * 60)
    run("assemble_book.py")

    print("\n" + "=" * 60)
    print("BUILD COMPLETE")
    print(f"  Output: {os.path.join(BASE_DIR, 'The_Enterprise_Control_Plane_COMPLETE.docx')}")
    print("  Open in Word -> Ctrl+A -> F9 to populate the TOC and page numbers.")
    print("=" * 60)


if __name__ == "__main__":
    main()
