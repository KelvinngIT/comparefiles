#!/usr/bin/env python3
"""
File & Folder Comparator
Supports: .txt, code files, .docx, .xlsx, .pdf, and directories
"""

import argparse
import os
import sys
from pathlib import Path
from difflib import unified_diff, HtmlDiff
from typing import List, Tuple, Optional

from rich.console import Console
from rich.syntax import Syntax
from rich.panel import Panel
from rich.table import Table

console = Console()

# ---------- Extractors ----------

def extract_text_file(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8", errors="replace")
    except Exception as e:
        console.print(f"[red]Error reading {path}: {e}[/red]")
        return ""


def extract_docx(path: Path) -> str:
    try:
        from docx import Document
        doc = Document(path)
        paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
        # Also extract tables
        for table in doc.tables:
            for row in table.rows:
                row_text = " | ".join(cell.text.strip() for cell in row.cells)
                if row_text.strip():
                    paragraphs.append(row_text)
        return "\n".join(paragraphs)
    except Exception as e:
        console.print(f"[red]Error reading Word file {path}: {e}[/red]")
        return ""


def extract_xlsx(path: Path) -> str:
    try:
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True)
        lines = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            lines.append(f"=== Sheet: {sheet_name} ===")
            for row in ws.iter_rows(values_only=True):
                row_vals = [str(cell) if cell is not None else "" for cell in row]
                if any(v.strip() for v in row_vals):
                    lines.append("\t".join(row_vals))
            lines.append("")
        return "\n".join(lines)
    except Exception as e:
        console.print(f"[red]Error reading Excel file {path}: {e}[/red]")
        return ""


def extract_pdf(path: Path) -> str:
    try:
        from pypdf import PdfReader
        reader = PdfReader(path)
        pages = []
        for i, page in enumerate(reader.pages, 1):
            text = page.extract_text() or ""
            if text.strip():
                pages.append(f"--- Page {i} ---\n{text}")
        return "\n\n".join(pages)
    except Exception as e:
        console.print(f"[red]Error reading PDF {path}: {e}[/red]")
        return ""


def get_content(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return extract_docx(path)
    elif suffix in (".xlsx", ".xlsm"):
        return extract_xlsx(path)
    elif suffix == ".pdf":
        return extract_pdf(path)
    else:
        # Treat everything else as text / code
        return extract_text_file(path)


# ---------- Diff helpers ----------

def show_diff(text1: str, text2: str, name1: str, name2: str, context: int = 3):
    lines1 = text1.splitlines(keepends=True)
    lines2 = text2.splitlines(keepends=True)

    diff = list(unified_diff(
        lines1, lines2,
        fromfile=name1,
        tofile=name2,
        n=context,
        lineterm=""
    ))

    if not diff:
        console.print(Panel("[green]Files are identical[/green]", title="Result"))
        return

    # Pretty print with rich
    console.print(Panel(f"[bold]Diff: {name1} → {name2}[/bold]", style="blue"))
    for line in diff:
        if line.startswith("+++") or line.startswith("---"):
            console.print(f"[bold cyan]{line}[/bold cyan]")
        elif line.startswith("+"):
            console.print(f"[green]{line}[/green]")
        elif line.startswith("-"):
            console.print(f"[red]{line}[/red]")
        elif line.startswith("@@"):
            console.print(f"[yellow]{line}[/yellow]")
        else:
            console.print(line)


def generate_html_diff(text1: str, text2: str, name1: str, name2: str, output: Path):
    html_diff = HtmlDiff(wrapcolumn=80)
    html = html_diff.make_file(
        text1.splitlines(),
        text2.splitlines(),
        fromdesc=name1,
        todesc=name2,
        context=True,
        numlines=3
    )
    output.write_text(html, encoding="utf-8")
    console.print(f"[green]HTML report saved to:[/green] {output}")


# ---------- Folder comparison ----------

def compare_folders(dir1: Path, dir2: Path, ignore: List[str] = None):
    ignore = ignore or [".git", "__pycache__", ".DS_Store", "node_modules", ".venv"]

    def walk(path: Path):
        files = {}
        for root, dirs, filenames in os.walk(path):
            # Filter ignored dirs
            dirs[:] = [d for d in dirs if d not in ignore]
            for f in filenames:
                if f in ignore:
                    continue
                full = Path(root) / f
                rel = full.relative_to(path)
                files[str(rel)] = full
        return files

    files1 = walk(dir1)
    files2 = walk(dir2)

    only1 = sorted(set(files1) - set(files2))
    only2 = sorted(set(files2) - set(files1))
    common = sorted(set(files1) & set(files2))

    table = Table(title="Folder Comparison Summary")
    table.add_column("Category", style="cyan")
    table.add_column("Count", justify="right")
    table.add_row("Only in first folder", str(len(only1)))
    table.add_row("Only in second folder", str(len(only2)))
    table.add_row("Common files", str(len(common)))
    console.print(table)

    if only1:
        console.print("\n[bold red]Only in first folder:[/bold red]")
        for f in only1:
            console.print(f"  - {f}")

    if only2:
        console.print("\n[bold green]Only in second folder:[/bold green]")
        for f in only2:
            console.print(f"  + {f}")

    # Compare content of common files
    console.print("\n[bold]Comparing common files...[/bold]")
    differences = 0
    for rel in common:
        p1 = files1[rel]
        p2 = files2[rel]

        # Skip binary comparison for simplicity (you can extend this)
        try:
            content1 = get_content(p1)
            content2 = get_content(p2)
            if content1 != content2:
                differences += 1
                console.print(f"\n[yellow]≠ {rel}[/yellow]")
                show_diff(content1, content2, str(p1), str(p2), context=2)
        except Exception as e:
            console.print(f"[red]Could not compare {rel}: {e}[/red]")

    if differences == 0 and not only1 and not only2:
        console.print(Panel("[green]Folders are identical[/green]"))
    else:
        console.print(f"\n[bold]Found {differences} differing file(s)[/bold]")


# ---------- Main ----------

def main():
    parser = argparse.ArgumentParser(
        description="Compare Word, Excel, PDF, code, text files or folders",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python compare.py report_v1.docx report_v2.docx
  python compare.py data1.xlsx data2.xlsx --html diff.html
  python compare.py old.pdf new.pdf
  python compare.py src/ backup_src/ --folder
  python compare.py main.py main_old.py
        """
    )
    parser.add_argument("path1", type=Path, help="First file or folder")
    parser.add_argument("path2", type=Path, help="Second file or folder")
    parser.add_argument("--folder", "-f", action="store_true",
                        help="Force folder comparison mode")
    parser.add_argument("--html", type=Path, metavar="FILE",
                        help="Also generate an HTML side-by-side report")
    parser.add_argument("--context", "-c", type=int, default=3,
                        help="Number of context lines in diff (default: 3)")

    args = parser.parse_args()

    path1: Path = args.path1
    path2: Path = args.path2

    if not path1.exists():
        console.print(f"[red]Path does not exist: {path1}[/red]")
        sys.exit(1)
    if not path2.exists():
        console.print(f"[red]Path does not exist: {path2}[/red]")
        sys.exit(1)

    # Folder mode
    if args.folder or (path1.is_dir() and path2.is_dir()):
        if not path1.is_dir() or not path2.is_dir():
            console.print("[red]Both paths must be directories for folder comparison[/red]")
            sys.exit(1)
        compare_folders(path1, path2)
        return

    # File mode
    if path1.is_dir() or path2.is_dir():
        console.print("[red]One path is a directory. Use --folder for folder comparison.[/red]")
        sys.exit(1)

    console.print(f"[bold]Comparing:[/bold]\n  {path1}\n  {path2}\n")

    content1 = get_content(path1)
    content2 = get_content(path2)

    if not content1 and not content2:
        console.print("[yellow]Both files appear empty or could not be read.[/yellow]")
        return

    show_diff(content1, content2, path1.name, path2.name, context=args.context)

    if args.html:
        generate_html_diff(content1, content2, path1.name, path2.name, args.html)


if __name__ == "__main__":
    main()
