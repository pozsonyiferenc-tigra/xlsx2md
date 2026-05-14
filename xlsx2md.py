#!/usr/bin/env python3
"""XLSX → Markdown konverter.

Önálló kis program, ami egy XLSX fájlt strukturált Markdown formátumba alakít.
Hasznos, ha egy táblázatot LLM-mel akarsz feldolgoztatni vagy GitHub/Wiki-be
átírni: a Markdown szöveges, kereshető, diffelhető — szemben a bináris XLSX-szel.

Használat:
    python3 xlsx2md.py input.xlsx
    python3 xlsx2md.py input.xlsx --output result.md
    python3 xlsx2md.py input.xlsx --per-sheet
    python3 xlsx2md.py input.xlsx --skip-columns "Megjegyzés" "Belső azonosító"
    python3 xlsx2md.py input.xlsx --name "Saját dokumentum-cím"

Függőség: openpyxl  (pip install openpyxl)

Alapértelmezés:
  • Minden munkalap egyetlen MD fájlba kerül, tartalomjegyzékkel.
  • Üres sorok kihagyva.
  • Pipe és sortörés karakterek a cellákban escape-elve.
"""

import argparse
import sys
from pathlib import Path
from typing import List, Optional

try:
    import openpyxl
except ImportError:
    print("HIBA: az openpyxl csomag nincs telepítve.")
    print("  Telepítés:  pip3 install openpyxl   (vagy  pip install openpyxl)")
    sys.exit(1)


# ─────────────────────────────────────────────────────────────────────────────
# Render
# ─────────────────────────────────────────────────────────────────────────────

def _cell_escape(s: str) -> str:
    """Markdown tábla-cellában: pipe + sortörés escape-elés."""
    return s.replace("|", "\\|").replace("\r", "").replace("\n", " ").strip()


def render_sheet(ws, skip_columns: Optional[List[str]] = None) -> str:
    """Egy openpyxl munkalapot Markdown táblázattá alakít.

    - Üres sorok kihagyása
    - skip_columns: oszlopnevek listája (header-egyezés alapján kimaradnak)
    """
    skip = {c.strip() for c in (skip_columns or []) if c and c.strip()}

    rows: List[List[str]] = []
    for row in ws.iter_rows(values_only=True):
        cells = [str(c) if c is not None else "" for c in row]
        if any(c.strip() for c in cells):
            rows.append(cells)

    if not rows:
        return "_(üres munkalap)_\n"

    header = rows[0]

    # Oszlop-kihagyás header alapján
    if skip:
        keep_idx = [i for i, h in enumerate(header) if h.strip() not in skip]
        if len(keep_idx) < len(header):
            header = [header[i] for i in keep_idx]
            rows = [header] + [
                [(r[i] if i < len(r) else "") for i in keep_idx]
                for r in rows[1:]
            ]

    # Markdown tábla
    out = []
    out.append("| " + " | ".join(_cell_escape(c) for c in header) + " |")
    out.append("| " + " | ".join("---" for _ in header) + " |")
    for row in rows[1:]:
        padded = row + [""] * (len(header) - len(row))
        cells = [_cell_escape(c) for c in padded[: len(header)]]
        out.append("| " + " | ".join(cells) + " |")
    return "\n".join(out)


def _safe_filename(name: str) -> str:
    """Munkalap-névből biztonságos fájlnév-rész."""
    safe = "".join(c if c.isalnum() or c in "-_." else "_" for c in name).strip("_")
    return safe or "sheet"


def _anchor(name: str) -> str:
    """GitHub-stílusú anchor egy heading-hez."""
    return name.lower().replace(" ", "-").replace("/", "-")


# ─────────────────────────────────────────────────────────────────────────────
# Konverzió
# ─────────────────────────────────────────────────────────────────────────────

def convert_xlsx(
    input_path: Path,
    output_path: Optional[Path] = None,
    per_sheet: bool = False,
    skip_columns: Optional[List[str]] = None,
    project_name: Optional[str] = None,
) -> List[Path]:
    """XLSX fájl konverzió. Visszaadja a létrehozott MD fájl(ok) listáját."""
    if not input_path.exists():
        raise FileNotFoundError(f"A bemeneti fájl nem létezik: {input_path}")
    if input_path.suffix.lower() != ".xlsx":
        print(f"FIGYELEM: a {input_path.name} kiterjesztése nem .xlsx — próbálom mégis")

    title = project_name or input_path.stem

    try:
        wb = openpyxl.load_workbook(input_path, read_only=True, data_only=True)
    except Exception as e:
        raise RuntimeError(f"openpyxl: a fájl nem nyitható meg: {e}")

    sheet_names = wb.sheetnames
    print(f"  {len(sheet_names)} munkalap: {', '.join(sheet_names)}")

    written: List[Path] = []

    if per_sheet:
        # Minden sheet külön MD-be
        base_dir = output_path.parent if output_path else input_path.parent
        base_dir.mkdir(parents=True, exist_ok=True)
        for sheet_name in sheet_names:
            out = base_dir / f"{input_path.stem}_{_safe_filename(sheet_name)}.md"
            content = []
            content.append(f"# {title} — {sheet_name}")
            content.append("")
            content.append(f"> Forrás: `{input_path.name}` | munkalap: `{sheet_name}`")
            if skip_columns:
                content.append(f"> Kihagyott oszlopok: {', '.join(skip_columns)}")
            content.append("")
            content.append(render_sheet(wb[sheet_name], skip_columns))
            content.append("")
            out.write_text("\n".join(content), encoding="utf-8")
            print(f"  → {out}")
            written.append(out)
    else:
        # Egy MD, minden sheet egymás után tartalomjegyzékkel
        out = output_path or (input_path.parent / f"{input_path.stem}.md")
        out.parent.mkdir(parents=True, exist_ok=True)
        content = []
        content.append(f"# {title}")
        content.append("")
        content.append(f"> Forrás: `{input_path.name}` | {len(sheet_names)} munkalap")
        if skip_columns:
            content.append(f"> Kihagyott oszlopok: {', '.join(skip_columns)}")
        content.append("")
        content.append("## Tartalomjegyzék")
        content.append("")
        for i, sn in enumerate(sheet_names, 1):
            content.append(f"{i}. [{sn}](#{_anchor(sn)})")
        content.append("")
        content.append("---")
        content.append("")
        for sn in sheet_names:
            content.append(f"## {sn}")
            content.append("")
            content.append(render_sheet(wb[sn], skip_columns))
            content.append("")
            content.append("---")
            content.append("")
        out.write_text("\n".join(content), encoding="utf-8")
        print(f"  → {out}")
        written.append(out)

    wb.close()
    return written


# ─────────────────────────────────────────────────────────────────────────────
# CLI
# ─────────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="XLSX → Markdown konverter",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""\
Példák:
  python3 xlsx2md.py input.xlsx
  python3 xlsx2md.py input.xlsx --output result.md
  python3 xlsx2md.py input.xlsx --per-sheet
  python3 xlsx2md.py input.xlsx --skip-columns "Megjegyzés" "Belső ID"
  python3 xlsx2md.py input.xlsx --name "Saját dokumentum-cím"
""",
    )
    parser.add_argument("input", type=Path, help="A bemeneti XLSX fájl")
    parser.add_argument(
        "--output", "-o", type=Path, default=None,
        help="Kimeneti MD fájl (default: <input>.md az XLSX mellett)"
    )
    parser.add_argument(
        "--per-sheet", action="store_true",
        help="Sheet-enként külön MD fájl (<input>_<sheetname>.md)"
    )
    parser.add_argument(
        "--skip-columns", nargs="+", default=[], metavar="OSZLOP",
        help="Kihagyandó oszlopok (header-egyezés alapján), pl. \"Belső ID\""
    )
    parser.add_argument(
        "--name", type=str, default=None,
        help="Projekt/dokumentum-cím a fejlécbe (default: a fájl neve)"
    )
    args = parser.parse_args()

    print(f"XLSX beolvasása: {args.input}")
    try:
        written = convert_xlsx(
            input_path=args.input,
            output_path=args.output,
            per_sheet=args.per_sheet,
            skip_columns=args.skip_columns,
            project_name=args.name,
        )
        print()
        total_bytes = sum(p.stat().st_size for p in written)
        print(f"Kész — {len(written)} fájl, összesen {total_bytes:,} byte.")
    except (FileNotFoundError, RuntimeError) as e:
        print(f"HIBA: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
