# Scoreboard XLSX to JSON

This folder contains the requested deliverables for converting `Scoreboard Test.xlsx` into usable JSON.

## Files

- `convert.py`: Python converter.
- `requirements.txt`: pinned Python dependencies.
- `output.json`: generated JSON output from the provided workbook.
- `README.md`: this explanation.

## How to Run

From this folder:

```powershell
python -m pip install -r requirements.txt
python convert.py
```

The script defaults to `../Scoreboard Test.xlsx` when run from this deliverables folder and writes `output.json` beside `convert.py`.

You can also pass paths explicitly:

```powershell
python convert.py "..\Scoreboard Test.xlsx" --output output.json
```

## JSON Shape

The output has three useful layers:

- `sheets.SCOREBOARD.metrics`: metric catalog, one item per metric column, including Excel column, normalized name, focus, source, role, hidden-column flag, section, and header cells.
- `sheets.SCOREBOARD.records`: one item per dated scoreboard row. Each record has a date and a `values` object keyed by metric id.
- `sheets.SCOREBOARD.raw_non_empty_cells`: audit trail of every non-empty cell, including formulas, cached values, row role, hidden-column flag, and merged range membership.

Small example:

```json
{
  "metrics": [
    {
      "id": "b_total_revenue_all_services",
      "column": "B",
      "name": "Total Revenue - All Services",
      "focus": "Financial",
      "source": "EMR",
      "role": "J"
    }
  ],
  "records": [
    {
      "date": "2026-02-16",
      "values": {
        "b_total_revenue_all_services": {
          "cell": "B8",
          "value": 40454.28,
          "value_type": "number"
        }
      }
    }
  ]
}
```

Metric ids start with the Excel column letter so duplicate labels like `PVA (4 wk avg)`, `Utilization`, and `Conversion` remain unique and stable.

## Messy Bits and Trade-Offs

- Merged cells: `AJ1:AP1` is preserved in `merged_ranges`; its value, `PHONE PERFORMANCE`, is also assigned as the `section` for metrics in that merged span.
- Spacer columns: blank separator columns are not treated as metrics, but their positions are listed in `spacer_columns`.
- Hidden columns: hidden metric columns are included, marked with `hidden_column: true`.
- Formulas: formulas are not recalculated in Python. The JSON stores the formula text and Excel's cached value. This preserves the workbook's truth, including the existing `#REF!` formula result.
- Headings: query fields collapse newlines and extra whitespace, while `header_cells` and `raw_non_empty_cells` preserve original cell values.
- Unnamed data columns: any column with data but no metric heading is retained with an `Unnamed metric <column>` name instead of being dropped.

## With Another Two Hours

I would add a JSON Schema, a small automated regression test against this workbook, optional Excel/LibreOffice recalculation before export, and stronger domain grouping based on visual blocks and clinic-service sections.
