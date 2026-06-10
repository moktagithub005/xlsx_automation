from __future__ import annotations

import json
import os
import sys
import time
from collections import Counter
from io import BytesIO
from pathlib import Path

from dotenv import load_dotenv
import streamlit as st
from openpyxl import Workbook, load_workbook

ROOT_DIR = Path(__file__).resolve().parent
SRC_DIR = ROOT_DIR / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

import mca_phase1 as phase1  # noqa: E401
import mca_phase2 as phase2  # noqa: E401


def prepare_output_dir(root: Path) -> Path:
    output_dir = root / "output" / f"streamlit_run_{int(time.time())}"
    output_dir.mkdir(parents=True, exist_ok=True)
    return output_dir


def save_paths_to_bytes(path: Path) -> bytes:
    return path.read_bytes()


def normalize_header(value: object) -> str:
    if value is None:
        return ""
    return " ".join(str(value).strip().lower().split())


def worksheet_to_records(ws):
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return [], []

    headers = [str(cell).strip() if cell is not None else "" for cell in rows[0]]
    records = []
    for row in rows[1:]:
        record = {headers[i]: row[i] if i < len(row) else "" for i in range(len(headers))}
        records.append(record)
    return headers, records


def find_header(headers, expected_name: str) -> str | None:
    normalized = {normalize_header(header): header for header in headers}
    return normalized.get(normalize_header(expected_name))


def counter_from_records(records, field_name: str) -> Counter:
    counts = Counter()
    for record in records:
        value = record.get(field_name, "")
        key = str(value).strip() or "Blank"
        counts[key] += 1
    return counts


def display_summary_counts(title: str, counts: Counter) -> None:
    if not counts:
        st.write(f"No {title} data found.")
        return

    st.subheader(title)
    summary_rows = [{"Category": key, "Count": value} for key, value in counts.most_common()]
    st.table(summary_rows[:20])


def run_phase1(input_path: Path, output_dir: Path) -> dict:
    workbook = load_workbook(input_path)
    mapping_sheet = phase1.detect_mapping_sheet(workbook)
    data_sheet = phase1.detect_data_sheet(workbook)
    mapping = phase1.build_activity_mapping(workbook[mapping_sheet])

    processed_wb = Workbook()
    processed_ws = processed_wb.active
    processed_ws.title = data_sheet
    phase1.copy_sheet_values(workbook[data_sheet], processed_ws)
    stats = phase1.populate_classification(processed_ws, mapping)

    processed_path = output_dir / "mca_processed.xlsx"
    summary_path = output_dir / "mca_summary.xlsx"
    metadata_path = output_dir / "run_metadata.json"

    processed_wb.save(processed_path)
    summary_wb = phase1.create_summary_workbook(processed_ws)
    summary_wb.save(summary_path)

    metadata = {
        "input_file": str(input_path),
        "mapping_sheet": mapping_sheet,
        "data_sheet": data_sheet,
        "total_rows": max(processed_ws.max_row - 1, 0),
        "mapped_activity_codes": len(mapping),
        **stats,
        "output_files": {
            "processed_workbook": str(processed_path),
            "summary_workbook": str(summary_path),
        },
    }
    metadata_path.write_text(json.dumps(metadata, indent=2), encoding="utf-8")
    headers, records = worksheet_to_records(processed_ws)
    return (
        metadata,
        {
            "processed_path": processed_path,
            "summary_path": summary_path,
            "metadata_path": metadata_path,
            "headers": headers,
            "records": records,
        },
    )


def run_phase2(
    input_path: Path,
    output_dir: Path,
    api_key: str,
    model: str,
    limit: int,
    start_row: int,
    review_threshold: float,
    request_delay: float,
    refresh_cache: bool,
) -> dict:
    workbook = load_workbook(input_path)
    mapping_sheet = phase1.detect_mapping_sheet(workbook)
    data_sheet = phase1.detect_data_sheet(workbook)
    mapping = phase1.build_activity_mapping(workbook[mapping_sheet])

    enriched_wb = Workbook()
    enriched_ws = enriched_wb.active
    enriched_ws.title = data_sheet
    phase1.copy_sheet_values(workbook[data_sheet], enriched_ws)
    phase1.populate_classification(enriched_ws, mapping)

    result = phase2.enrich_rows(
        ws=enriched_ws,
        api_key=api_key,
        model=model,
        start_row=start_row,
        limit=limit,
        threshold=review_threshold,
        delay_seconds=request_delay,
        output_dir=output_dir,
        refresh_cache=refresh_cache,
    )
    phase2.create_manual_review_sheet(enriched_wb, enriched_ws, result["flagged_rows"])

    enriched_path = output_dir / "mca_enriched_phase2.xlsx"
    metadata_path = output_dir / "phase2_metadata.json"
    enriched_wb.save(enriched_path)

    metadata = {
        "input_file": str(input_path),
        "mapping_sheet": mapping_sheet,
        "data_sheet": data_sheet,
        "model": model,
        "start_row": start_row,
        "limit": limit,
        "review_threshold": review_threshold,
        "processed_rows": result["processed_rows"],
        "flagged_rows": len(result["flagged_rows"]),
        "output_files": {
            "enriched_workbook": str(enriched_path),
            "search_cache": result["search_cache_path"],
            "enrichment_cache": result["enrichment_cache_path"],
        },
    }
    metadata_path.write_text(json.dumps(metadata, indent=2), encoding="utf-8")
    headers, records = worksheet_to_records(enriched_ws)
    return (
        metadata,
        {
            "enriched_path": enriched_path,
            "metadata_path": metadata_path,
            "headers": headers,
            "records": records,
        },
    )


def display_file_download(label: str, path: Path) -> None:
    if not path.exists():
        st.warning(f"File not generated: {path.name}")
        return

    file_bytes = save_paths_to_bytes(path)
    st.download_button(
        label=f"Download {label}",
        data=BytesIO(file_bytes),
        file_name=path.name,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        if path.suffix == ".xlsx"
        else "application/json",
    )


def main() -> None:
    st.set_page_config(page_title="MCA Automation", page_icon="📊", layout="wide")
    st.title("MCA Excel Automation")
    st.markdown(
        "Upload your MCA workbook and run the same Phase 1 / Phase 2 logic from the project code."
    )

    uploaded_file = st.file_uploader("Choose an XLSX file", type=["xlsx"])
    run_mode = st.radio(
        "Select run mode",
        ["Phase 1 only", "Phase 1 + Phase 2"],
        index=0,
    )

    phase2_section = None
    load_dotenv()
    api_key = os.environ.get("GROQ_API_KEY", "")
    if run_mode == "Phase 1 + Phase 2":
        with st.expander("Phase 2 settings"):
            api_key = st.text_input("Groq API key", value=api_key, type="password")
            model = st.text_input("Groq model", value="llama-3.1-8b-instant")
            limit = st.number_input("Rows to enrich", min_value=1, value=5)
            start_row = st.number_input("Start row", min_value=2, value=2)
            review_threshold = st.slider("Manual review threshold", min_value=0.0, max_value=1.0, value=0.75)
            request_delay = st.number_input("Request delay (seconds)", min_value=0.0, value=1.0)
            refresh_cache = st.checkbox("Refresh search/enrichment cache", value=False)
            phase2_section = {
                "model": model,
                "limit": limit,
                "start_row": start_row,
                "review_threshold": review_threshold,
                "request_delay": request_delay,
                "refresh_cache": refresh_cache,
            }

    if uploaded_file is None:
        st.info("Upload a workbook to begin.")
        return

    try:
        input_path = ROOT_DIR / "temp_uploaded_workbook.xlsx"
        input_path.write_bytes(uploaded_file.read())
    except Exception as exc:
        st.error(f"Unable to read uploaded file: {exc}")
        return

    output_dir = prepare_output_dir(ROOT_DIR)
    st.write(f"Output directory: `{output_dir}`")

    if st.button("Run automation"):
        try:
            with st.spinner("Running Phase 1..."):
                phase1_metadata, phase1_paths = run_phase1(input_path, output_dir)
            st.success("Phase 1 complete")
            st.subheader("Phase 1 results")
            st.json(phase1_metadata)
            display_file_download("Processed workbook", phase1_paths["processed_path"])
            display_file_download("Summary workbook", phase1_paths["summary_path"])
            display_file_download("Phase 1 metadata", phase1_paths["metadata_path"])

            headers = phase1_paths["headers"]
            records = phase1_paths["records"]
            if headers and records:
                st.markdown("### Processed company dataset preview")
                st.write(f"Total rows: {len(records)}")
                st.dataframe(records[:100])

                st.markdown("### Processed summary statistics")
                for field_label in ["class", "company type", "company sector", "company domain"]:
                    actual_header = find_header(headers, field_label)
                    if actual_header:
                        display_summary_counts(field_label.title(), counter_from_records(records, actual_header))

                company_header = find_header(headers, "company name")
                if company_header:
                    search_text = st.text_input("Search company name (processed)", value="")
                    matching_rows = [
                        r for r in records if search_text.lower() in str(r.get(company_header, "")).lower()
                    ] if search_text else records[:100]
                    st.subheader("Company detail explorer")
                    st.write(f"Showing {len(matching_rows[:100])} matching rows")
                    st.dataframe(matching_rows[:100])

            if run_mode == "Phase 1 + Phase 2":
                if not api_key:
                    st.warning("Enter a Groq API key to run Phase 2.")
                else:
                    with st.spinner("Running Phase 2 enrichment..."):
                        phase2_metadata, phase2_paths = run_phase2(
                            input_path=input_path,
                            output_dir=output_dir,
                            api_key=api_key,
                            model=phase2_section["model"],
                            limit=phase2_section["limit"],
                            start_row=phase2_section["start_row"],
                            review_threshold=phase2_section["review_threshold"],
                            request_delay=phase2_section["request_delay"],
                            refresh_cache=phase2_section["refresh_cache"],
                        )
                    st.success("Phase 2 complete")
                    st.subheader("Phase 2 results")
                    st.json(phase2_metadata)
                    display_file_download("Enriched workbook", phase2_paths["enriched_path"])
                    display_file_download("Phase 2 metadata", phase2_paths["metadata_path"])

                    enriched_headers = phase2_paths["headers"]
                    enriched_records = phase2_paths["records"]
                    if enriched_headers and enriched_records:
                        st.markdown("### Enriched company dataset preview")
                        st.write(f"Total enriched rows: {len(enriched_records)}")
                        st.dataframe(enriched_records[:100])

                        for field_label in ["company website", "company ceo", "email id", "linkedin"]:
                            actual_header = find_header(enriched_headers, field_label)
                            if actual_header:
                                display_summary_counts(field_label.title(), counter_from_records(enriched_records, actual_header))

                        if company_header:
                            search_text = st.text_input("Search company name (enriched)", value="")
                            matching_rows = [r for r in enriched_records if search_text.lower() in str(r.get(company_header, "")).lower()] if search_text else enriched_records[:100]
                            st.subheader("Enriched company detail explorer")
                            st.write(f"Showing {len(matching_rows[:100])} matching rows")
                            st.dataframe(matching_rows[:100])
        except Exception as exc:
            st.error(f"Automation failed: {exc}")


if __name__ == "__main__":
    main()
