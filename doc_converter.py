p"""
Document Converter - PDF ↔ Word
================================
Converts between PDF and Microsoft Word (.docx) formats.

Usage (interactive menu):
    python doc_converter.py

Usage (command line):
    python doc_converter.py --to-pdf  report.docx
    python doc_converter.py --to-word invoice.pdf
    python doc_converter.py --to-pdf  report.docx --output ./converted/
"""

import os
import sys
import shutil
import subprocess
import argparse
from pathlib import Path


# ──────────────────────────────────────────────────────────
# WORD → PDF  (uses LibreOffice for perfect formatting)
# ──────────────────────────────────────────────────────────

def find_libreoffice():
    """Find the LibreOffice executable on this system."""
    for cmd in ["libreoffice", "soffice"]:
        path = shutil.which(cmd)
        if path:
            return path
    # Fallback hard-coded locations
    for path in [
        "/usr/bin/libreoffice",
        "/usr/bin/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
    ]:
        if os.path.exists(path):
            return path
    return None


def word_to_pdf(input_path: str, output_dir: str = None) -> str:
    """
    Convert Word (.docx / .doc) → PDF using LibreOffice.
    Returns the output PDF file path.
    """
    input_path = Path(input_path).resolve()
    if not input_path.exists():
        raise FileNotFoundError(f"File not found: {input_path}")
    if input_path.suffix.lower() not in (".docx", ".doc"):
        raise ValueError("Input must be a .docx or .doc file")

    lo = find_libreoffice()
    if not lo:
        raise EnvironmentError(
            "LibreOffice not found.\n"
            "Download it free from: https://www.libreoffice.org/download/"
        )

    out_dir = Path(output_dir).resolve() if output_dir else input_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    result = subprocess.run(
        [lo, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(input_path)],
        capture_output=True, text=True
    )
    if result.returncode != 0:
        raise RuntimeError(f"LibreOffice error:\n{result.stderr.strip()}")

    output_path = out_dir / (input_path.stem + ".pdf")
    if not output_path.exists():
        raise RuntimeError("Conversion appeared to succeed but the output file was not created.")
    return str(output_path)


# ──────────────────────────────────────────────────────────
# PDF → WORD  (uses pdfplumber + python-docx)
# ──────────────────────────────────────────────────────────

def pdf_to_word(input_path: str, output_dir: str = None) -> str:
    """
    Convert PDF → Word (.docx) by extracting text and rebuilding the document.
    Returns the output .docx file path.

    Note: Complex PDF layouts (tables, columns, images) are extracted as plain
    text paragraphs. For pixel-perfect conversion, install Adobe Acrobat or
    Microsoft Word (Windows only).
    """
    try:
        import pdfplumber
    except ImportError:
        raise EnvironmentError(
            "pdfplumber not installed.\n"
            "Run: pip install pdfplumber"
        )
    try:
        from docx import Document
        from docx.shared import Pt, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
    except ImportError:
        raise EnvironmentError(
            "python-docx not installed.\n"
            "Run: pip install python-docx"
        )

    input_path = Path(input_path).resolve()
    if not input_path.exists():
        raise FileNotFoundError(f"File not found: {input_path}")
    if input_path.suffix.lower() != ".pdf":
        raise ValueError("Input must be a .pdf file")

    out_dir = Path(output_dir).resolve() if output_dir else input_path.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    doc = Document()

    # ── Document styles ──
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    # Title
    title = doc.add_heading(input_path.stem, level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    subtitle = doc.add_paragraph(f"Converted from: {input_path.name}")
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.runs[0].font.color.rgb = RGBColor(0x88, 0x88, 0x88)
    subtitle.runs[0].font.size = Pt(9)

    doc.add_paragraph()  # spacer

    # ── Extract each page ──
    with pdfplumber.open(str(input_path)) as pdf:
        total_pages = len(pdf.pages)
        for i, page in enumerate(pdf.pages):
            # Page divider
            if i > 0:
                doc.add_page_break()

            label = doc.add_paragraph(f"Page {i + 1} of {total_pages}")
            label.runs[0].bold = True
            label.runs[0].font.color.rgb = RGBColor(0x44, 0x72, 0xC4)

            # Extract tables first
            tables = page.extract_tables()
            if tables:
                for tbl_data in tables:
                    if not tbl_data:
                        continue
                    rows = len(tbl_data)
                    cols = max(len(r) for r in tbl_data)
                    word_table = doc.add_table(rows=rows, cols=cols)
                    word_table.style = "Light Grid Accent 1"
                    for r_idx, row in enumerate(tbl_data):
                        for c_idx, cell_text in enumerate(row):
                            if c_idx < cols:
                                word_table.rows[r_idx].cells[c_idx].text = str(cell_text or "")
                    doc.add_paragraph()

            # Extract plain text (excluding table zones)
            text = page.extract_text(x_tolerance=3, y_tolerance=3)
            if text:
                for line in text.split("\n"):
                    line = line.strip()
                    if not line:
                        continue
                    # Simple heuristic: short ALL-CAPS lines → heading
                    if len(line) < 80 and line.isupper():
                        doc.add_heading(line, level=2)
                    else:
                        doc.add_paragraph(line)

    output_path = out_dir / (input_path.stem + ".docx")
    doc.save(str(output_path))
    return str(output_path)


# ──────────────────────────────────────────────────────────
# BATCH CONVERSION
# ──────────────────────────────────────────────────────────

def batch_convert(folder: str, direction: str, output_dir: str = None):
    """
    Convert all matching files in a folder.
    direction: 'to-pdf' or 'to-word'
    """
    folder = Path(folder)
    if direction == "to-pdf":
        files = list(folder.glob("*.docx")) + list(folder.glob("*.doc"))
        convert = word_to_pdf
    else:
        files = list(folder.glob("*.pdf"))
        convert = pdf_to_word

    if not files:
        print(f"No matching files found in {folder}")
        return

    print(f"Found {len(files)} file(s) to convert.\n")
    success, failed = 0, 0
    for f in files:
        try:
            out = convert(str(f), output_dir)
            print(f"  ✅  {f.name}  →  {Path(out).name}")
            success += 1
        except Exception as e:
            print(f"  ❌  {f.name}  →  ERROR: {e}")
            failed += 1

    print(f"\nDone: {success} converted, {failed} failed.")


# ──────────────────────────────────────────────────────────
# INTERACTIVE MENU
# ──────────────────────────────────────────────────────────

def run_menu():
    print("\n" + "=" * 52)
    print("   📄   Document Converter  —  PDF ↔ Word")
    print("=" * 52)

    while True:
        print("""
What do you want to do?
  1.  Word (.docx) → PDF
  2.  PDF  → Word  (.docx)
  3.  Batch: whole folder Word → PDF
  4.  Batch: whole folder PDF  → Word
  5.  Exit
""")
        choice = input("Enter choice (1-5): ").strip()

        if choice == "5":
            print("\nGoodbye! 👋\n")
            break

        elif choice in ("1", "2", "3", "4"):
            if choice in ("3", "4"):
                path = input("Enter folder path: ").strip().strip("\"'")
                out  = input("Output folder (Enter = same folder): ").strip() or None
                direction = "to-pdf" if choice == "3" else "to-word"
                batch_convert(path, direction, out)
            else:
                path = input("Enter full file path: ").strip().strip("\"'")
                out  = input("Output folder (Enter = same folder): ").strip() or None
                try:
                    print("\n⏳  Converting …")
                    result = word_to_pdf(path, out) if choice == "1" else pdf_to_word(path, out)
                    print(f"✅  Saved: {result}\n")
                except Exception as e:
                    print(f"❌  Error: {e}\n")
        else:
            print("Please enter a number between 1 and 5.")


# ──────────────────────────────────────────────────────────
# COMMAND-LINE INTERFACE
# ──────────────────────────────────────────────────────────

def run_cli():
    parser = argparse.ArgumentParser(
        description="Document Converter — PDF ↔ Word (.docx)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python doc_converter.py --to-pdf  report.docx
  python doc_converter.py --to-word invoice.pdf
  python doc_converter.py --to-pdf  report.docx  -o ./output/
  python doc_converter.py --to-word invoice.pdf  -o ./output/
  python doc_converter.py --batch-to-pdf  ./my_docs/
  python doc_converter.py --batch-to-word ./my_pdfs/  -o ./converted/
        """,
    )
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--to-pdf",        metavar="FILE",   help="Convert Word → PDF")
    group.add_argument("--to-word",       metavar="FILE",   help="Convert PDF → Word")
    group.add_argument("--batch-to-pdf",  metavar="FOLDER", help="Batch convert folder Word → PDF")
    group.add_argument("--batch-to-word", metavar="FOLDER", help="Batch convert folder PDF → Word")
    parser.add_argument("--output", "-o", metavar="DIR",    help="Output directory")

    args = parser.parse_args()

    try:
        if args.to_pdf:
            print(f"⏳  Converting Word → PDF: {args.to_pdf}")
            out = word_to_pdf(args.to_pdf, args.output)
            print(f"✅  Saved: {out}")

        elif args.to_word:
            print(f"⏳  Converting PDF → Word: {args.to_word}")
            out = pdf_to_word(args.to_word, args.output)
            print(f"✅  Saved: {out}")

        elif args.batch_to_pdf:
            batch_convert(args.batch_to_pdf, "to-pdf", args.output)

        elif args.batch_to_word:
            batch_convert(args.batch_to_word, "to-word", args.output)

    except (FileNotFoundError, ValueError, EnvironmentError, RuntimeError) as e:
        print(f"❌  Error: {e}", file=sys.stderr)
        sys.exit(1)


# ──────────────────────────────────────────────────────────
# ENTRY POINT
# ──────────────────────────────────────────────────────────

if __name__ == "__main__":
    if len(sys.argv) > 1:
        run_cli()
    else:
        run_menu()
