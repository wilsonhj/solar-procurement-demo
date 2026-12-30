"""Compare synthetic PV module ratings and record an explicit source choice."""

import argparse
import csv
from collections import defaultdict
from math import isfinite
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.worksheet import Worksheet

from workbook import normalize_archive, safe_excel_text

SAMPLE = Path(__file__).parent / "examples" / "modules.csv"
COLUMNS = ["supplier", "model", "condition", "power_wp", "source"]


def read_ratings(path: Path) -> dict[tuple[str, str, str], dict[str, float]]:
    groups = defaultdict(dict)
    seen = set()
    with path.open(encoding="utf-8-sig", newline="") as stream:
        rows = csv.reader(stream, strict=True)
        if next(rows, []) != COLUMNS:
            raise ValueError(f"Expected CSV header {','.join(COLUMNS)}")
        for row in rows:
            if len(row) != len(COLUMNS) or not all(item.strip() for item in row):
                raise ValueError(f"Line {rows.line_num} needs five nonempty fields")
            supplier, model, condition, raw, source = (item.strip() for item in row)
            power = float(raw)
            if not isfinite(power) or power <= 0:
                raise ValueError(f"Invalid rating on line {rows.line_num}")
            if source in seen:
                raise ValueError(f"Found duplicate source ID {source!r}")
            seen.add(source)
            groups[supplier, model, condition][source] = power
    if not groups:
        raise ValueError("CSV contains no ratings")
    return dict(groups)


def style(sheet: Worksheet) -> None:
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="164D56")
        sheet.column_dimensions[cell.column_letter].width = (
            32 if cell.value == "Source" else 19
        )


def export(source: Path, output: Path, *, select: str | None = None) -> None:
    if output.suffix.lower() != ".xlsx" or output.resolve() == source.resolve():
        raise ValueError("Choose a separate .xlsx output file")
    groups = read_ratings(source)
    book = Workbook()
    comparison = book.active
    comparison.title = "Comparison"
    evidence = book.create_sheet("Evidence")
    headers = ["Supplier", "Model", "Condition", "Power (Wp)"]
    comparison.append([*headers, "Status", "Source"])
    evidence.append([*headers, "Source"])

    selected = False
    for key, ratings in sorted(groups.items()):
        labels = [safe_excel_text(label) for label in key]
        for name, value in sorted(ratings.items()):
            evidence.append([*labels, value, safe_excel_text(name)])

        sources = ", ".join(sorted(ratings))
        if len(set(ratings.values())) == 1:
            power = next(iter(ratings.values()))
            status = "Single source" if len(ratings) == 1 else "Agreed"
        elif select is not None and select in ratings:
            power, status, sources = ratings[select], "Reviewed", select
            selected = True
        else:
            power, status = None, "Needs review"
        comparison.append([*labels, power, status, safe_excel_text(sources)])
        if power is None:
            for cell in comparison[comparison.max_row]:
                cell.fill = PatternFill("solid", fgColor="FFE5AF")

    if select is not None and not selected:
        raise ValueError("Select a source ID from a disputed group")
    for sheet in book:
        style(sheet)
    book.save(output)
    normalize_archive(output)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--input", type=Path, default=SAMPLE, help="synthetic ratings CSV"
    )
    parser.add_argument("--output", type=Path, default=Path("comparison.xlsx"))
    parser.add_argument("--select", help="source ID to use for one disputed rating")
    args = parser.parse_args()
    try:
        export(args.input, args.output, select=args.select)
    except (ValueError, OSError, csv.Error) as error:
        parser.error(str(error))
    print(f"Wrote {args.output}")
