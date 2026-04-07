import os
import sys
import argparse
from copy import copy
from openpyxl import load_workbook, Workbook
from openpyxl.cell.cell import MergedCell


# ---------------------------------------------------------------------------
# Excel merge
# ---------------------------------------------------------------------------

def copy_sheet(source_sheet, target_sheet):
    for col_letter, col_dim in source_sheet.column_dimensions.items():
        target_sheet.column_dimensions[col_letter].width = col_dim.width
        target_sheet.column_dimensions[col_letter].hidden = col_dim.hidden

    for row_idx, row_dim in source_sheet.row_dimensions.items():
        target_sheet.row_dimensions[row_idx].height = row_dim.height
        target_sheet.row_dimensions[row_idx].hidden = row_dim.hidden

    for merged_range in source_sheet.merged_cells.ranges:
        target_sheet.merge_cells(str(merged_range))

    for row in source_sheet.iter_rows():
        for cell in row:
            if isinstance(cell, MergedCell):
                continue
            target_cell = target_sheet.cell(row=cell.row, column=cell.column)
            target_cell.value = cell.value
            if cell.has_style:
                target_cell.font = copy(cell.font)
                target_cell.border = copy(cell.border)
                target_cell.fill = copy(cell.fill)
                target_cell.number_format = cell.number_format
                target_cell.protection = copy(cell.protection)
                target_cell.alignment = copy(cell.alignment)


def merge_excel_files(file_paths: list[str], output_path: str):
    merged_wb = Workbook()
    merged_wb.remove(merged_wb.active)

    for file_path in file_paths:
        file_label = os.path.splitext(os.path.basename(file_path))[0]
        print(f"Processing: {file_path}")
        wb = load_workbook(file_path)

        for sheet_name in wb.sheetnames:
            target_name = sheet_name
            if target_name in merged_wb.sheetnames:
                target_name = f"{sheet_name} ({file_label})"[:31]

            target_sheet = merged_wb.create_sheet(title=target_name)
            copy_sheet(wb[sheet_name], target_sheet)
            print(f"  + '{target_name}'")

    merged_wb.save(output_path)
    print(f"\nSaved: {output_path}")


# ---------------------------------------------------------------------------
# Excel to PDF
# ---------------------------------------------------------------------------

def _font_path(filename: str) -> str:
    """Resolve bundled font path (works both in source and PyInstaller binary)."""
    if getattr(sys, "frozen", False):
        base = os.path.join(sys._MEIPASS, "assets")  # type: ignore[attr-defined]
    else:
        base = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets")
    return os.path.join(base, filename)


def sheet_to_pdf(file_path: str, output_path: str):
    from fpdf import FPDF
    from fpdf.enums import XPos, YPos, TableCellFillMode, WrapMode
    from fpdf.fonts import FontFace
    from fpdf.drawing import DeviceRGB

    FONT_SIZE = 8
    HEADER_SIZE = 11
    PAGE_W_MM = 297  # A4 landscape width
    MARGIN_MM = 10
    USABLE_W_MM = PAGE_W_MM - 2 * MARGIN_MM

    font_latin = _font_path("NotoSans-Regular.ttf")
    font_deva = _font_path("NotoSansDevanagari-Regular.ttf")

    pdf = FPDF(orientation="landscape", format="A4")
    pdf.set_margins(MARGIN_MM, MARGIN_MM, MARGIN_MM)
    pdf.set_auto_page_break(auto=True, margin=MARGIN_MM)
    pdf.add_font("NotoSans", "", font_latin)
    pdf.add_font("NotoSansDevanagari", "", font_deva)
    pdf.set_fallback_fonts(["NotoSansDevanagari"])

    wb = load_workbook(file_path, data_only=True)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        pdf.add_page()

        # Sheet title
        pdf.set_font("NotoSans", size=HEADER_SIZE)
        pdf.set_text_color(47, 84, 150)
        pdf.cell(0, 8, sheet_name, new_x=XPos.LMARGIN, new_y=YPos.NEXT)
        pdf.set_text_color(0, 0, 0)
        pdf.ln(1)

        # Collect non-empty rows
        rows = []
        for row in ws.iter_rows(values_only=True):
            cells = [("" if v is None else str(v).replace("\n", " ").strip()) for v in row]
            if any(cells):
                rows.append(cells)

        if not rows:
            pdf.set_font("NotoSans", size=FONT_SIZE)
            pdf.cell(0, 6, "(empty sheet)", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
            continue

        max_cols = max(len(r) for r in rows)
        rows = [r + [""] * (max_cols - len(r)) for r in rows]

        # Column widths proportional to max char length
        col_chars = [max(len(row[ci]) for row in rows) for ci in range(max_cols)]
        col_chars = [max(c, 3) for c in col_chars]
        total_chars = sum(col_chars)
        col_widths_raw = [USABLE_W_MM * c / total_chars for c in col_chars]

        # Enforce a minimum width per column; scale font down if table is too wide
        MIN_COL_MM = 8
        font_size = FONT_SIZE
        if any(w < MIN_COL_MM for w in col_widths_raw):
            # Try scaling font down to make columns fit (floor at 5pt)
            scale = min(col_widths_raw) / MIN_COL_MM
            font_size = max(5, int(FONT_SIZE * scale))
            # Recompute with scaled minimum
            min_col = MIN_COL_MM * (font_size / FONT_SIZE)
            col_widths_raw = [max(w, min_col) for w in col_widths_raw]
            # Re-normalise to usable width
            total_w = sum(col_widths_raw)
            if total_w > USABLE_W_MM:
                col_widths_raw = [w * USABLE_W_MM / total_w for w in col_widths_raw]

        col_widths = tuple(col_widths_raw)
        pdf.set_font("NotoSans", size=font_size)

        heading_style = FontFace(
            color=DeviceRGB(1, 1, 1),
            fill_color=DeviceRGB(68/255, 114/255, 196/255),
        )

        with pdf.table(
            col_widths=col_widths,
            first_row_as_headings=True,
            headings_style=heading_style,
            cell_fill_color=DeviceRGB(238/255, 243/255, 251/255),
            cell_fill_mode=TableCellFillMode.ROWS,
            line_height=5,
            wrapmode=WrapMode.WORD,
        ) as table:
            for row_data in rows:
                row = table.row()
                for val in row_data:
                    row.cell(val)

    pdf.output(output_path)
    print(f"Saved: {output_path}")


# ---------------------------------------------------------------------------
# File helpers
# ---------------------------------------------------------------------------

def collect_files(inputs: list[str]) -> list[str]:
    files = []
    for path in inputs:
        if os.path.isdir(path):
            files.extend(sorted(
                os.path.join(path, f)
                for f in os.listdir(path)
                if f.endswith(".xlsx") and not f.startswith("~$")
            ))
        elif path.endswith(".xlsx"):
            files.append(path)
        else:
            print(f"Skipping (not an .xlsx file): {path}", file=sys.stderr)
    return files


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Excel utility: merge workbooks or export sheets to PDF.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    # -- merge subcommand --
    merge_p = sub.add_parser(
        "merge",
        help="Merge multiple Excel files into one workbook.",
        epilog="""
examples:
  excel-merger merge file1.xlsx file2.xlsx
  excel-merger merge ./data/ -o combined.xlsx
        """,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    merge_p.add_argument("inputs", nargs="+", help=".xlsx files or directories")
    merge_p.add_argument("-o", "--output", default="merged.xlsx", help="Output .xlsx path")

    # -- pdf subcommand --
    pdf_p = sub.add_parser(
        "pdf",
        help="Export all sheets of an Excel file to a single PDF (one sheet = one page).",
        epilog="""
examples:
  excel-merger pdf report.xlsx
  excel-merger pdf report.xlsx -o report.pdf
        """,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    pdf_p.add_argument("input", help="Source .xlsx file")
    pdf_p.add_argument("-o", "--output", default=None, help="Output .pdf path")

    args = parser.parse_args()

    if args.command == "merge":
        files = collect_files(args.inputs)
        if not files:
            print("No .xlsx files found.", file=sys.stderr)
            sys.exit(1)
        print(f"Found {len(files)} file(s) to merge.\n")
        os.makedirs(os.path.dirname(os.path.abspath(args.output)), exist_ok=True)
        merge_excel_files(files, args.output)

    elif args.command == "pdf":
        if not args.input.endswith(".xlsx"):
            print("Input must be an .xlsx file.", file=sys.stderr)
            sys.exit(1)
        output = args.output or (os.path.splitext(args.input)[0] + ".pdf")
        os.makedirs(os.path.dirname(os.path.abspath(output)), exist_ok=True)
        print(f"Converting: {args.input}")
        sheet_to_pdf(args.input, output)


if __name__ == "__main__":
    main()
