
from __future__ import annotations

import argparse
import json
import re
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


SECTION_ROW = 1
METRIC_NAME_ROW = 2
METADATA_ROWS = {
    3: "focus",
    4: "source",
    5: "role",
}
DEFAULT_INPUT_NAME = "Scoreboard Test.xlsx"
EXCEL_ERRORS = {
    "#NULL!",
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#NUM!",
    "#N/A",
    "#GETTING_DATA",
}


def clean_text(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, str):
        text = re.sub(r"\s+", " ", value.replace("\r", "\n")).strip()
        return text or None
    return str(value)


def slugify(value: str | None) -> str:
    text = clean_text(value) or "unnamed_metric"
    text = text.lower()
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return text.strip("_") or "unnamed_metric"


def jsonable(value: Any) -> Any:
    if isinstance(value, datetime):
        if value.time() == time(0, 0):
            return value.date().isoformat()
        return value.isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.isoformat()
    return value


def value_type(value: Any) -> str:
    if value is None:
        return "blank"
    if isinstance(value, bool):
        return "boolean"
    if isinstance(value, datetime):
        return "datetime" if value.time() != time(0, 0) else "date"
    if isinstance(value, date):
        return "date"
    if isinstance(value, (int, float)):
        return "number"
    if isinstance(value, str) and value in EXCEL_ERRORS:
        return "error"
    return "string"


def is_formula(value: Any) -> bool:
    return isinstance(value, str) and value.startswith("=")



def is_meaningful(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        return clean_text(value) is not None
    return True


def extract_hyperlink_formula(formula: str | None) -> dict[str, str] | None:
    if not formula:
        return None
    match = re.match(
        r'^=HYPERLINK\("([^"]+)"\s*,\s*"([^"]*)"\)$',
        formula,
        flags=re.IGNORECASE,
    )
    if not match:
        return None
    return {"url": match.group(1), "label": match.group(2)}


def resolve_input_path(raw_path: str) -> Path:
    requested = Path(raw_path)
    script_dir = Path(__file__).resolve().parent
    candidates = [
        requested,
        script_dir / requested,
        script_dir.parent / requested,
    ]
    for candidate in candidates:
        if candidate.exists():
            return candidate.resolve()
    raise FileNotFoundError(
        f"Could not find {raw_path!r}. Pass the workbook path explicitly."
    )


def column_hidden(ws: Any, column_index: int) -> bool:
    letter = get_column_letter(column_index)
    return bool(ws.column_dimensions[letter].hidden)


def column_width(ws: Any, column_index: int) -> float | None:
    letter = get_column_letter(column_index)
    width = ws.column_dimensions[letter].width
    return float(width) if width is not None else None


def build_merged_cell_map(ws: Any) -> tuple[list[dict[str, Any]], dict[tuple[int, int], dict[str, Any]]]:
    ranges: list[dict[str, Any]] = []
    by_cell: dict[tuple[int, int], dict[str, Any]] = {}

    for merged in ws.merged_cells.ranges:
        top_left = ws.cell(merged.min_row, merged.min_col)
        item = {
            "range": str(merged),
            "top_left_cell": top_left.coordinate,
            "value": jsonable(top_left.value),
            "value_type": value_type(top_left.value),
            "min_row": merged.min_row,
            "max_row": merged.max_row,
            "min_column": merged.min_col,
            "max_column": merged.max_col,
        }
        ranges.append(item)
        for row in range(merged.min_row, merged.max_row + 1):
            for col in range(merged.min_col, merged.max_col + 1):
                by_cell[(row, col)] = item

    return ranges, by_cell


def cell_payload(ws_formula: Any, ws_values: Any, row: int, col: int) -> dict[str, Any]:
    f_cell = ws_formula.cell(row, col)
    v_cell = ws_values.cell(row, col)
    raw_value = f_cell.value
    formula = raw_value if is_formula(raw_value) else None
    final_value = v_cell.value if formula else raw_value

    payload: dict[str, Any] = {
        "cell": f_cell.coordinate,
        "row": row,
        "column": get_column_letter(col),
        "column_index": col,
        "value": jsonable(final_value),
        "value_type": value_type(final_value),
    }
    if formula:
        payload["formula"] = formula
        payload["cached_value"] = jsonable(v_cell.value)
        payload["cached_value_type"] = value_type(v_cell.value)
        if isinstance(v_cell.value, str) and v_cell.value in EXCEL_ERRORS:
            payload["error"] = v_cell.value
        link = extract_hyperlink_formula(formula)
        if link:
            payload["hyperlink"] = link
    elif getattr(f_cell, "hyperlink", None):
        payload["hyperlink"] = {"url": f_cell.hyperlink.target}

    return payload


def cell_has_content(ws_formula: Any, ws_values: Any, row: int, col: int) -> bool:
    return is_content(ws_formula.cell(row, col).value) or is_content(ws_values.cell(row, col).value)


def cell_has_meaningful_content(ws_formula: Any, ws_values: Any, row: int, col: int) -> bool:
    return is_meaningful(ws_formula.cell(row, col).value) or is_meaningful(ws_values.cell(row, col).value)


def metadata_value(
    ws_formula: Any,
    ws_values: Any,
    row: int,
    col: int,
) -> str | None:
    f_value = ws_formula.cell(row, col).value
    v_value = ws_values.cell(row, col).value
    return clean_text(v_value if is_formula(f_value) else f_value)


def section_for_column(
    ws_formula: Any,
    merged_by_cell: dict[tuple[int, int], dict[str, Any]],
    col: int,
) -> str | None:
    merged = merged_by_cell.get((SECTION_ROW, col))
    if merged:
        return clean_text(merged.get("value"))
    return clean_text(ws_formula.cell(SECTION_ROW, col).value)


def find_data_rows(ws_values: Any) -> list[int]:
    rows = []
    for row in range(1, ws_values.max_row + 1):
        value = ws_values.cell(row, 1).value
        if isinstance(value, (datetime, date)):
            rows.append(row)
    return rows


def row_role(row: int, col: int, data_rows: set[int]) -> str:
    if row == SECTION_ROW:
        return "section"
    if row == METRIC_NAME_ROW:
        return "metric_name" if col > 1 else "row_label"
    if row in METADATA_ROWS:
        return METADATA_ROWS[row] if col > 1 else "row_label"
    if row in data_rows:
        return "record_date" if col == 1 else "metric_value"
    if col == 1:
        return "row_label"
    return "extra_header"


def build_metric(
    ws_formula: Any,
    ws_values: Any,
    merged_by_cell: dict[tuple[int, int], dict[str, Any]],
    col: int,
    data_rows: list[int],
    first_data_row: int,
) -> dict[str, Any]:
    letter = get_column_letter(col)
    original_name = ws_formula.cell(METRIC_NAME_ROW, col).value
    display_name = metadata_value(ws_formula, ws_values, METRIC_NAME_ROW, col)
    metric_id = f"{letter.lower()}_{slugify(display_name)}"

    source_cell = (
        cell_payload(ws_formula, ws_values, 4, col)
        if cell_has_content(ws_formula, ws_values, 4, col)
        else None
    )
    source_link = source_cell.get("hyperlink") if source_cell else None

    extra_headers = []
    for row in range(6, first_data_row):
        if cell_has_content(ws_formula, ws_values, row, col):
            extra_headers.append(
                {
                    "row": row,
                    "row_label": jsonable(ws_formula.cell(row, 1).value),
                    "row_label_clean": clean_text(ws_formula.cell(row, 1).value),
                    "cell": cell_payload(ws_formula, ws_values, row, col),
                }
            )

    values_present = sum(
        1 for row in data_rows if cell_has_content(ws_formula, ws_values, row, col)
    )
    section = section_for_column(ws_formula, merged_by_cell, col)
    section_cell = None
    merged_section = merged_by_cell.get((SECTION_ROW, col))
    if merged_section:
        section_cell = {
            "cell": merged_section["top_left_cell"],
            "merged_range": merged_section["range"],
            "value": merged_section["value"],
            "value_type": merged_section["value_type"],
        }
    elif cell_has_content(ws_formula, ws_values, SECTION_ROW, col):
        section_cell = cell_payload(ws_formula, ws_values, SECTION_ROW, col)

    return {
        "id": metric_id,
        "column": letter,
        "column_index": col,
        "name": display_name or f"Unnamed metric {letter}",
        "name_original": jsonable(original_name),
        "is_unnamed": display_name is None,
        "section": section,
        "focus": metadata_value(ws_formula, ws_values, 3, col),
        "source": metadata_value(ws_formula, ws_values, 4, col),
        "source_link": source_link,
        "role": metadata_value(ws_formula, ws_values, 5, col),
        "hidden_column": column_hidden(ws_formula, col),
        "column_width": column_width(ws_formula, col),
        "values_present": values_present,
        "header_cells": {
            "section": section_cell,
            "name": cell_payload(ws_formula, ws_values, METRIC_NAME_ROW, col)
            if cell_has_content(ws_formula, ws_values, METRIC_NAME_ROW, col)
            else None,
            "focus": cell_payload(ws_formula, ws_values, 3, col)
            if cell_has_content(ws_formula, ws_values, 3, col)
            else None,
            "source": source_cell,
            "role": cell_payload(ws_formula, ws_values, 5, col)
            if cell_has_content(ws_formula, ws_values, 5, col)
            else None,
            "extras": extra_headers,
        },
    }


def convert_sheet(ws_formula: Any, ws_values: Any) -> dict[str, Any]:
    merged_ranges, merged_by_cell = build_merged_cell_map(ws_formula)
    data_rows = find_data_rows(ws_values)
    data_row_set = set(data_rows)
    first_data_row = min(data_rows) if data_rows else ws_formula.max_row + 1

    metrics = []
    spacer_columns = []

    for col in range(2, ws_formula.max_column + 1):
        has_metric_name = cell_has_meaningful_content(ws_formula, ws_values, METRIC_NAME_ROW, col)
        has_data = any(cell_has_content(ws_formula, ws_values, row, col) for row in data_rows)
        has_metadata = any(
            cell_has_meaningful_content(ws_formula, ws_values, row, col)
            for row in range(SECTION_ROW, first_data_row)
            if row != METRIC_NAME_ROW
        )

        if not has_metric_name and not has_data and not has_metadata:
            spacer_columns.append(
                {
                    "column": get_column_letter(col),
                    "column_index": col,
                    "hidden_column": column_hidden(ws_formula, col),
                    "column_width": column_width(ws_formula, col),
                }
            )
            continue

        metrics.append(
            build_metric(
                ws_formula,
                ws_values,
                merged_by_cell,
                col,
                data_rows,
                first_data_row,
            )
        )

    records = []
    observations = []
    for row in data_rows:
        record_date = jsonable(ws_values.cell(row, 1).value)
        values: dict[str, dict[str, Any]] = {}
        for metric in metrics:
            col = metric["column_index"]
            if not cell_has_content(ws_formula, ws_values, row, col):
                continue
            payload = cell_payload(ws_formula, ws_values, row, col)
            payload["metric_id"] = metric["id"]
            payload["metric_name"] = metric["name"]
            payload["date"] = record_date
            values[metric["id"]] = {
                key: value
                for key, value in payload.items()
                if key not in {"metric_id", "metric_name", "date"}
            }
            observations.append(payload)

        records.append(
            {
                "date": record_date,
                "row": row,
                "values": values,
            }
        )

    raw_cells = []
    for row in range(1, ws_formula.max_row + 1):
        for col in range(1, ws_formula.max_column + 1):
            if not cell_has_content(ws_formula, ws_values, row, col):
                continue
            payload = cell_payload(ws_formula, ws_values, row, col)
            payload["role"] = row_role(row, col, data_row_set)
            payload["hidden_column"] = column_hidden(ws_formula, col)
            merged = merged_by_cell.get((row, col))
            if merged:
                payload["merged_range"] = merged["range"]
            raw_cells.append(payload)

    hidden_columns = [
        {
            "column": get_column_letter(col),
            "column_index": col,
            "column_width": column_width(ws_formula, col),
        }
        for col in range(1, ws_formula.max_column + 1)
        if column_hidden(ws_formula, col)
    ]

    return {
        "name": ws_formula.title,
        "dimensions": ws_formula.calculate_dimension(),
        "max_row": ws_formula.max_row,
        "max_column": ws_formula.max_column,
        "header_model": {
            "section_row": SECTION_ROW,
            "metric_name_row": METRIC_NAME_ROW,
            "metadata_rows": METADATA_ROWS,
            "extra_header_rows": list(range(6, first_data_row)),
            "data_rows": data_rows,
        },
        "merged_ranges": merged_ranges,
        "hidden_columns": hidden_columns,
        "spacer_columns": spacer_columns,
        "metrics": metrics,
        "records": records,
        "observations": observations,
        "raw_non_empty_cells": raw_cells,
    }


def convert_workbook(input_path: Path, requested_sheet: str | None = None) -> dict[str, Any]:
    wb_formula = load_workbook(input_path, data_only=False)
    wb_values = load_workbook(input_path, data_only=True)

    if requested_sheet:
        sheet_names = [requested_sheet]
    else:
        sheet_names = wb_formula.sheetnames

    missing = [name for name in sheet_names if name not in wb_formula.sheetnames]
    if missing:
        raise ValueError(f"Sheet not found: {', '.join(missing)}")

    sheets = {}
    for sheet_name in sheet_names:
        sheets[sheet_name] = convert_sheet(wb_formula[sheet_name], wb_values[sheet_name])

    return {
        "format_version": "1.0",
        "source_file": input_path.name,
        "workbook": {
            "sheet_names": wb_formula.sheetnames,
            "active_sheet": wb_formula.active.title,
        },
        "sheets": sheets,
    }


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Convert Scoreboard Test.xlsx into normalized JSON."
    )
    parser.add_argument(
        "input",
        nargs="?",
        default=DEFAULT_INPUT_NAME,
        help="Path to the source .xlsx file. Defaults to Scoreboard Test.xlsx.",
    )
    parser.add_argument(
        "-o",
        "--output",
        default=None,
        help="Output JSON path. Defaults to output.json beside this script.",
    )
    parser.add_argument(
        "--sheet",
        default=None,
        help="Optional sheet name to convert. Defaults to all sheets.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    input_path = resolve_input_path(args.input)
    output_path = (
        Path(args.output).resolve()
        if args.output
        else Path(__file__).resolve().parent / "output.json"
    )

    result = convert_workbook(input_path, args.sheet)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(
        json.dumps(result, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    print(f"Wrote {output_path}")


if __name__ == "__main__":
    main()
