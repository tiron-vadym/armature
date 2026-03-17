import argparse
import csv
from pathlib import Path

from openpyxl import Workbook, load_workbook


# Canonical map for common Cyrillic/Latin look-alike letters.
CANONICAL_CHAR_MAP = {
    "a": "a",
    "а": "a",
    "b": "b",
    "в": "b",
    "c": "c",
    "с": "c",
    "e": "e",
    "е": "e",
    "h": "h",
    "н": "h",
    "i": "i",
    "і": "i",
    "ї": "i",
    "й": "i",
    "k": "k",
    "к": "k",
    "m": "m",
    "м": "m",
    "o": "o",
    "о": "o",
    "p": "p",
    "р": "p",
    "t": "t",
    "т": "t",
    "x": "x",
    "х": "x",
    "y": "y",
    "у": "y",
}


def normalize_text(value: object) -> str:
    """Convert text to canonical searchable form for robust matching."""
    source = str(value or "").lower()
    chars = []
    for char in source:
        canonical = CANONICAL_CHAR_MAP.get(char, char)
        if canonical.isalnum():
            chars.append(canonical)
    return "".join(chars)


def contains_keyword(cell_value: object, keyword: str) -> bool:
    """Return True when keyword is found in a cell using normalized matching."""
    return normalize_text(keyword) in normalize_text(cell_value)


def build_default_output_path(input_path: Path, keyword: str) -> Path:
    """Build default output path near input with a safe keyword suffix."""
    safe_keyword = "".join(ch for ch in keyword if ch.isalnum()) or "keyword"
    return input_path.with_name(f"{input_path.stem}_filtered_{safe_keyword}{input_path.suffix}")


def resolve_output_path(input_path: Path, output_arg: str | None, keyword: str) -> Path:
    """Resolve output path and enforce extension compatibility with input file."""
    if not output_arg:
        return build_default_output_path(input_path, keyword)

    output_path = Path(output_arg)
    input_ext = input_path.suffix.lower()
    output_ext = output_path.suffix.lower()

    # Prevent mislabeled files (e.g. CSV content saved as .xlsx).
    if output_ext and output_ext != input_ext:
        raise ValueError(
            f"Output extension '{output_ext}' must match input extension '{input_ext}'. "
            "Use matching extensions to keep file format valid."
        )

    if not output_ext:
        output_path = output_path.with_suffix(input_ext)

    return output_path


def filter_xlsx(input_path: Path, output_path: Path, keyword: str, column_index: int) -> int:
    """Filter XLSX rows by keyword in a selected column and save matched rows."""
    source_wb = load_workbook(input_path, data_only=True, read_only=True)
    source_ws = source_wb.active

    output_wb = Workbook()
    output_ws = output_wb.active
    output_ws.title = "Зведений пошук"

    rows = source_ws.iter_rows(values_only=True)
    header = next(rows, None)
    if header is None:
        output_wb.save(output_path)
        return 0

    output_ws.append(header)

    matched_count = 0
    target_idx = column_index - 1
    for row in rows:
        cell = row[target_idx] if target_idx < len(row) else None
        if contains_keyword(cell, keyword):
            output_ws.append(row)
            matched_count += 1

    output_wb.save(output_path)
    return matched_count


def detect_csv_dialect(input_path: Path) -> type[csv.Dialect]:
    """Detect CSV dialect from file sample using Sniffer."""
    with input_path.open("r", encoding="utf-8-sig", newline="") as csv_file:
        sample = csv_file.read(4096)
    return csv.Sniffer().sniff(sample or ",")


def filter_csv(input_path: Path, output_path: Path, keyword: str, column_index: int) -> int:
    """Filter CSV rows by keyword in a selected column and save matched rows."""
    dialect = detect_csv_dialect(input_path)
    target_idx = column_index - 1

    matched_count = 0
    with input_path.open("r", encoding="utf-8-sig", newline="") as in_file, output_path.open(
        "w", encoding="utf-8", newline=""
    ) as out_file:
        reader = csv.reader(in_file, dialect)
        writer = csv.writer(out_file, dialect)

        header = next(reader, None)
        if header is None:
            return 0

        writer.writerow(header)

        for row in reader:
            cell = row[target_idx] if target_idx < len(row) else None
            if contains_keyword(cell, keyword):
                writer.writerow(row)
                matched_count += 1

    return matched_count


def parse_args() -> argparse.Namespace:
    """Parse and validate CLI arguments."""
    parser = argparse.ArgumentParser(
        description="Filter Excel or CSV rows by keyword with Cyrillic/Latin normalization."
    )
    parser.add_argument("--input", required=True, help="Path to input .xlsx or .csv file")
    parser.add_argument("--keyword", required=True, help="Keyword to search (e.g. Арматура)")
    parser.add_argument("--output", help="Path to output file (default is auto-generated)")
    parser.add_argument(
        "--column",
        type=int,
        default=1,
        help="1-based index of column where the keyword is searched (default: 1)",
    )
    return parser.parse_args()


def main() -> None:
    """Run CLI flow: validate input, filter file, and print result info."""
    args = parse_args()
    input_path = Path(args.input)

    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")
    if args.column < 1:
        raise ValueError("--column must be >= 1")

    ext = input_path.suffix.lower()
    output_path = resolve_output_path(input_path, args.output, args.keyword)

    if ext == ".xlsx":
        matched = filter_xlsx(input_path, output_path, args.keyword, args.column)
    elif ext == ".csv":
        matched = filter_csv(input_path, output_path, args.keyword, args.column)
    else:
        raise ValueError("Supported file types: .xlsx, .csv")

    print(f"Done. Matched rows: {matched}")
    print(f"Saved to: {output_path}")


if __name__ == "__main__":
    main()
