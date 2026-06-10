from __future__ import annotations

import argparse
import json
from collections import Counter
from copy import copy
from pathlib import Path
from typing import Dict, Iterable, List, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, PieChart, Reference


def normalize_header(value: object) -> str:
    if value is None:
        return ""
    return " ".join(str(value).strip().lower().split())


def build_header_index(row: Iterable[object]) -> Dict[str, int]:
    return {normalize_header(cell): index for index, cell in enumerate(row)}


def detect_mapping_sheet(workbook) -> str:
    for sheet_name in workbook.sheetnames:
        ws = workbook[sheet_name]
        headers = [cell.value for cell in ws[1]]
        normalized = {normalize_header(cell) for cell in headers}
        if "activity no." in normalized and "roc industrial code" in normalized:
            return sheet_name
    raise ValueError("Unable to find mapping sheet with activity codes.")


def detect_data_sheet(workbook) -> str:
    candidates: List[Tuple[int, str]] = []
    required_headers = {
        "class",
        "company name",
        "company type",
        "activity code",
        "company domain",
        "company sector",
    }
    for sheet_name in workbook.sheetnames:
        ws = workbook[sheet_name]
        headers = [cell.value for cell in ws[1]]
        normalized = {normalize_header(cell) for cell in headers}
        if required_headers.issubset(normalized):
            candidates.append((ws.max_row, sheet_name))
    if not candidates:
        raise ValueError("Unable to find monthly MCA data sheet.")
    return max(candidates)[1]


def to_int(value: object) -> int | None:
    if value is None or value == "":
        return None
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return None


def build_activity_mapping(mapping_ws) -> Dict[int, Dict[str, str]]:
    headers = [cell.value for cell in mapping_ws[1]]
    index = build_header_index(headers)
    activity_idx = index["activity no."]
    # The provided MCA workbook stores domain and sector in columns D and E,
    # even though those header cells are blank in the mapping sheet.
    domain_idx = 3
    sector_idx = 4

    mapping: Dict[int, Dict[str, str]] = {}
    for row in mapping_ws.iter_rows(min_row=2, values_only=True):
        activity_code = to_int(row[activity_idx])
        if activity_code is None:
            continue
        mapping[activity_code] = {
            "domain": (row[domain_idx] or "").strip() if isinstance(row[domain_idx], str) else (row[domain_idx] or ""),
            "sector": (row[sector_idx] or "").strip() if isinstance(row[sector_idx], str) else (row[sector_idx] or ""),
        }
    return mapping


def copy_sheet_values(source_ws, target_ws) -> None:
    for row in source_ws.iter_rows():
        for cell in row:
            new_cell = target_ws.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                new_cell._style = copy(cell._style)
            if cell.number_format:
                new_cell.number_format = cell.number_format
            if cell.font:
                new_cell.font = copy(cell.font)
            if cell.fill:
                new_cell.fill = copy(cell.fill)
            if cell.border:
                new_cell.border = copy(cell.border)
            if cell.alignment:
                new_cell.alignment = copy(cell.alignment)
    for key, value in source_ws.column_dimensions.items():
        target_dimension = target_ws.column_dimensions[key]
        if value.width is not None:
            target_dimension.width = value.width
        target_dimension.hidden = value.hidden
        target_dimension.bestFit = value.bestFit


def populate_classification(data_ws, mapping: Dict[int, Dict[str, str]]) -> Dict[str, int]:
    headers = [cell.value for cell in data_ws[1]]
    index = build_header_index(headers)
    activity_idx = index["activity code"] + 1
    domain_idx = index["company domain"] + 1
    sector_idx = index["company sector"] + 1

    updated_rows = 0
    unmatched_rows = 0

    for row_num in range(2, data_ws.max_row + 1):
        activity_code = to_int(data_ws.cell(row=row_num, column=activity_idx).value)
        mapped_values = mapping.get(activity_code)
        if not mapped_values:
            unmatched_rows += 1
            data_ws.cell(row=row_num, column=domain_idx, value="Unmapped")
            data_ws.cell(row=row_num, column=sector_idx, value="Unmapped")
            continue

        data_ws.cell(row=row_num, column=domain_idx, value=mapped_values["domain"] or "Unmapped")
        data_ws.cell(row=row_num, column=sector_idx, value=mapped_values["sector"] or "Unmapped")
        updated_rows += 1

    return {"updated_rows": updated_rows, "unmatched_rows": unmatched_rows}


def counter_from_column(data_ws, column_name: str) -> Counter:
    headers = [cell.value for cell in data_ws[1]]
    index = build_header_index(headers)
    column_idx = index[column_name] + 1
    counts: Counter = Counter()
    for row_num in range(2, data_ws.max_row + 1):
        value = data_ws.cell(row=row_num, column=column_idx).value
        key = str(value).strip() if value not in (None, "") else "Blank"
        counts[key] += 1
    return counts


def write_counter_sheet(workbook: Workbook, title: str, counts: Counter, chart_type: str) -> None:
    ws = workbook.create_sheet(title=title)
    ws.append(["Category", "Count"])
    for category, count in counts.most_common():
        ws.append([category, count])

    if ws.max_row < 2:
        return

    data = Reference(ws, min_col=2, min_row=1, max_row=ws.max_row)
    labels = Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)

    if chart_type == "pie":
        chart = PieChart()
        chart.title = f"{title} Distribution"
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(labels)
    else:
        chart = BarChart()
        chart.title = f"{title} Distribution"
        chart.y_axis.title = "Count"
        chart.x_axis.title = title
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(labels)
        chart.height = 8
        chart.width = 18

    ws.add_chart(chart, "D2")


def create_summary_workbook(data_ws) -> Workbook:
    summary_wb = Workbook()
    summary_wb.remove(summary_wb.active)

    write_counter_sheet(summary_wb, "Class Summary", counter_from_column(data_ws, "class"), "pie")
    write_counter_sheet(summary_wb, "Type Summary", counter_from_column(data_ws, "company type"), "bar")
    write_counter_sheet(summary_wb, "Sector Summary", counter_from_column(data_ws, "company sector"), "bar")
    write_counter_sheet(summary_wb, "Domain Summary", counter_from_column(data_ws, "company domain"), "bar")

    return summary_wb


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Phase 1 MCA monthly data automation.")
    parser.add_argument("--input", required=True, help="Path to the source MCA Excel workbook.")
    parser.add_argument(
        "--output-dir",
        default="output",
        help="Directory where processed files should be written.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    input_path = Path(args.input).expanduser().resolve()
    output_dir = Path(args.output_dir).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    workbook = load_workbook(input_path)
    mapping_sheet_name = detect_mapping_sheet(workbook)
    data_sheet_name = detect_data_sheet(workbook)

    mapping_ws = workbook[mapping_sheet_name]
    data_ws = workbook[data_sheet_name]
    mapping = build_activity_mapping(mapping_ws)

    processed_wb = Workbook()
    processed_ws = processed_wb.active
    processed_ws.title = data_sheet_name
    copy_sheet_values(data_ws, processed_ws)

    stats = populate_classification(processed_ws, mapping)

    processed_path = output_dir / "mca_processed.xlsx"
    summary_path = output_dir / "mca_summary.xlsx"
    metadata_path = output_dir / "run_metadata.json"

    processed_wb.save(processed_path)
    summary_wb = create_summary_workbook(processed_ws)
    summary_wb.save(summary_path)

    metadata = {
        "input_file": str(input_path),
        "mapping_sheet": mapping_sheet_name,
        "data_sheet": data_sheet_name,
        "total_rows": max(processed_ws.max_row - 1, 0),
        "mapped_activity_codes": len(mapping),
        **stats,
        "output_files": {
            "processed_workbook": str(processed_path),
            "summary_workbook": str(summary_path),
        },
    }
    metadata_path.write_text(json.dumps(metadata, indent=2), encoding="utf-8")

    print(json.dumps(metadata, indent=2))


if __name__ == "__main__":
    main()
