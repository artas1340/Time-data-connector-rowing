"""Streamlit entry point for the rowing timing connector."""

import re
from collections import Counter
from zipfile import BadZipFile

import pandas as pd
import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException

from rowing_data import Source, build_report, format_time, select_category
from rowing_workbook import split_columns, workbook_bytes


EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def source(upload):
    return Source(upload.name, upload.getvalue()) if upload is not None else None


def preview(rows, include_rates=False):
    intervals = split_columns(rows, include_rates)
    records = []
    for row in rows:
        result, timing = row.result, row.timing
        distance = result.distance or (timing.distance if timing else None)
        pace = result.seconds * 500 / distance if result.seconds is not None and distance else None
        values = {
            "Club": result.club,
            "Athlete / Crew": result.name,
            "Birth year": result.year,
            "ČVS athlete ID": result.athlete_id,
            "Category": result.category,
            "Place": str(result.rank or "") if result.status == "Finished" else result.status,
            "Finish time": format_time(result.seconds),
            "Finish time (s)": result.seconds,
        }
        for marker, label, kind in intervals:
            split = timing.splits.get(marker) if timing and result.seconds is not None else None
            if kind == "rate":
                values[label] = split.rate if split else None
            else:
                values[label] = format_time(split.pace) if split else ""
        values["Avg. pace / 500 m"] = format_time(pace, 3)
        records.append(values)
    frame = pd.DataFrame(records)
    for _, label, kind in intervals:
        if kind == "rate":
            frame[label] = frame[label].astype("Int64")
    return frame


def main():
    st.set_page_config(page_title="Rowing Timing Data", layout="wide")
    st.title("Rowing Timing Data")
    st.write("Combine timing files and official results from one competition into a single Excel workbook.")

    with st.form("sources"):
        uploads = st.file_uploader("ErgoRace exports", type=["json", "txt", "csv"],
                                   accept_multiple_files=True,
                                   help="Choose ErgoRace JSON, Results TXT or Splits Data TXT for each heat.")
        left, right = st.columns(2)
        official = left.file_uploader("Official category results", type=["xlsx"], help="Optional")
        sportis = right.file_uploader("Sportis results", type=["xlsx"], help="Optional")
        registry = st.file_uploader("ČVS athlete registry", type=["csv"], help="Optional. Used for ID checks.")
        submitted = st.form_submit_button("Process files", type="primary")

    if submitted:
        st.session_state.pop("report", None)
        st.session_state.pop("category", None)
        if not (uploads or official or sportis):
            st.error("Choose at least one result file.")
        else:
            try:
                with st.spinner("Reading and comparing the source files…"):
                    st.session_state["report"] = build_report(
                        [source(upload) for upload in uploads], source(official), source(sportis), source(registry))
            except (ValueError, KeyError, TypeError, BadZipFile, InvalidFileException, OSError) as exc:
                st.error(f"Could not process these files. {exc}")

    report = st.session_state.get("report")
    if report is None:
        return
    categories = sorted({row.result.category or "Uncategorized" for row in report.rows})
    coverage = Counter((row.result.category or "Uncategorized") for row in report.rows
                       if row.timing and row.timing.splits)
    options = ["All categories", *categories] if len(categories) > 1 else categories
    default = coverage.most_common(1)[0][0] if coverage else options[0]
    category = st.selectbox("Category", options, index=options.index(default), key="category")
    rows = report.rows if category == "All categories" else select_category(report, category)
    finished = sum(row.result.status == "Finished" for row in rows)
    intervals = sum(len(row.timing.splits) for row in rows if row.timing)
    for column, label, value in zip(st.columns(3), ("Results", "Finished", "Recorded intervals"),
                                    (len(rows), finished, intervals), strict=True):
        column.metric(label, value)

    include_rates = False
    if intervals:
        include_rates = st.checkbox(
            "Include stroke rate after each split (spm)", value=True,
            help="Show strokes per minute next to each split pace in the preview and Excel. "
                 "For 100 m splits, each pair covers one 100 m interval.",
        )
        if include_rates and not any(split.rate is not None for row in rows if row.timing
                                     for split in row.timing.splits.values()):
            st.info("No stroke rates were recorded. The stroke rate columns will be blank.")

    results, checks = st.tabs(["Results", "Source checks"])
    with results:
        st.dataframe(preview(rows, include_rates), hide_index=True)
    with checks:
        if report.issues:
            st.warning(f"{len(report.issues)} import issues")
            st.dataframe(pd.DataFrame(report.issues, columns=["Source", "Issue"]), hide_index=True)
        st.dataframe(pd.DataFrame([
            {"Athlete / Crew": row.result.name, "Heat": row.timing.heat if row.timing else "",
             "Timing": "Matched" if row.timing else "No match", "Sportis": row.sportis_check,
             "ČVS registry": row.registry_check}
            for row in rows
        ]), hide_index=True)
    filename = re.sub(r"[^\w-]+", "-", category.lower()).strip("-") or "results"
    if include_rates:
        filename += "-spm"
    st.download_button("Download Excel", workbook_bytes(rows, report, category, include_rates),
                       f"rowing-{filename}.xlsx", EXCEL_MIME)


if __name__ == "__main__":
    main()
