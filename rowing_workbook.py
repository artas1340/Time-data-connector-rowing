"""Create the unified Excel export and its source audit."""

from io import BytesIO

import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell


def split_markers(rows):
    return sorted({marker for row in rows if row.timing for marker in row.timing.splits})


def split_columns(rows, include_rates):
    """Return each interval's pace and optional stroke rate in display order."""
    columns = []
    for marker in split_markers(rows):
        columns.append((marker, f"{marker:,} m", "time"))
        if include_rates:
            columns.append((marker, f"{marker:,} m (spm)", "rate"))
    return columns


def workbook_bytes(rows, report, category, include_rates=False):
    target = BytesIO()
    with xlsxwriter.Workbook(target, {"in_memory": True, "strings_to_formulas": False,
                                     "strings_to_urls": False}) as book:
        write_results(book, rows, category, include_rates)
        write_audit(book, rows, report)
    return target.getvalue()


def styles(book):
    base = {"font_name": "Calibri", "font_size": 11, "valign": "vcenter"}
    return {
        "title": book.add_format(base | {"bold": True, "font_size": 22, "font_color": "#153349"}),
        "body": book.add_format(base | {"font_color": "#2A4151"}),
        "time": book.add_format(base | {"num_format": "[m]:ss.000"}),
        "seconds": book.add_format(base | {"num_format": "0.000"}),
        "rate": book.add_format(base | {"num_format": "0", "font_color": "#155E65"}),
        "section": book.add_format(base | {"bold": True, "bg_color": "#DDF0EE", "font_color": "#153349"}),
    }


def setup_sheet(sheet):
    sheet.hide_gridlines(2)
    sheet.set_column(0, 0, 2)
    sheet.set_landscape()
    sheet.fit_to_pages(1, 0)
    sheet.set_default_row(17)


def write_results(book, rows, category, include_rates=False):
    sheet = book.add_worksheet("Results")
    fmt = styles(book)
    setup_sheet(sheet)
    intervals = split_columns(rows, include_rates)
    columns = ["Club", "Athlete / Crew", "Birth year", "ČVS athlete ID", "Category", "Place",
               "Finish time", "Finish time (s)"]
    headers = [{"header": label} for label in columns]
    headers.extend({"header": label, "format": fmt[kind]} for _, label, kind in intervals)
    headers.append({"header": "Avg. pace / 500 m", "format": fmt["time"]})
    pace_col = len(headers)
    headers[6]["format"] = fmt["time"]
    headers[7]["format"] = fmt["seconds"]
    sheet.merge_range(2, 1, 2, min(pace_col, 8), f"Results | {category}", fmt["title"])
    counted = sum(row.result.status == "Finished" for row in rows)
    sheet.merge_range(4, 1, 4, min(pace_col, 8),
                      f"{len(rows)} results · {counted} finished · {len(rows) - counted} other statuses", fmt["body"])
    sheet.merge_range(5, 1, 5, 8, "Category results", fmt["section"])
    if intervals:
        if len(intervals) > 1:
            label = "Pace / 500 m and stroke rate (spm)" if include_rates else "500 m pace by interval end distance"
            sheet.merge_range(5, 9, 5, pace_col - 1, label, fmt["section"])
        else:
            sheet.write(5, 9, "Split pace", fmt["section"])
    sheet.write(5, pace_col, "Full race", fmt["section"])
    for column, width in enumerate((11, 30, 12, 17, 15, 11, 16, 16), 1):
        sheet.set_column(column, column, width)
    for column, (_, _, kind) in enumerate(intervals, 9):
        sheet.set_column(column, column, 18 if kind == "rate" else 12)
    sheet.set_column(pace_col, pace_col, 19)
    sheet.add_table(6, 1, 6 + len(rows), pace_col, {"name": "RowingResults", "style": "Table Style Medium 2",
                                                   "columns": headers})
    sheet.freeze_panes(7, 3)
    sheet.repeat_rows(5, 6)
    for row_index, row in enumerate(rows, 7):
        result, timing = row.result, row.timing
        place = result.rank if result.status == "Finished" else result.status
        sheet.write_row(row_index, 1, [result.club, result.name, result.year, result.athlete_id,
                                       result.category, place])
        if result.seconds is None:
            continue
        sheet.write_number(row_index, 7, result.seconds / 86400, fmt["time"])
        finish_cell = xl_rowcol_to_cell(row_index, 7)
        sheet.write_formula(row_index, 8, f"={finish_cell}*86400", fmt["seconds"], result.seconds)
        for column, (marker, _, kind) in enumerate(intervals, 9):
            split = timing.splits.get(marker) if timing else None
            if split is None:
                continue
            value = split.rate if kind == "rate" else split.pace / 86400
            if value is not None:
                sheet.write_number(row_index, column, value, fmt[kind])
        distance = result.distance or (timing.distance if timing else None)
        if distance:
            sheet.write_formula(row_index, pace_col, f"={finish_cell}*500/{distance}", fmt["time"],
                                result.seconds * 500 / distance / 86400)


def write_audit(book, rows, report):
    sheet = book.add_worksheet("Sources & Checks")
    fmt = styles(book)
    setup_sheet(sheet)
    sheet.set_column(1, 1, 12)
    sheet.set_column(2, 2, 30)
    sheet.set_column(3, 10, 17)
    sheet.set_column(11, 12, 23)
    sheet.merge_range(2, 1, 2, 8, "Sources & Checks", fmt["title"])
    line = 4
    for name, kind in report.sources:
        sheet.merge_range(line, 1, line, 9, f"{kind} · {name}", fmt["body"])
        line += 1
    notes = [
        "Primary results come from the official workbook, then Sportis, then ErgoRace.",
        "With ErgoRace only, the Place column shows heat places. See Heat in the audit.",
        "A distance column shows the 500 m pace for the interval ending at that distance.",
        "Split difference equals the sum of interval times minus the timing finish.",
    ]
    for note in notes:
        sheet.merge_range(line, 1, line, 9, note, fmt["body"])
        line += 1
    line += 1
    headers = ["Club", "Athlete / Crew", "Place", "Heat", "Heat place", "Result time (s)", "Timing finish (s)",
               "Split total (s)", "Difference (s)", "Timing match", "Sportis check", "Registry check"]
    sheet.add_table(line, 1, line + len(rows), 12, {"name": "SourceChecks", "style": "Table Style Medium 2",
                    "columns": [{"header": header} for header in headers]})
    sheet.freeze_panes(line + 1, 3)
    for row_index, row in enumerate(rows, line + 1):
        result, timing = row.result, row.timing
        place = result.rank if result.status == "Finished" else result.status
        heat_place = (timing.rank if timing.status == "Finished" else timing.status) if timing else None
        total = round(sum(split.seconds for split in timing.splits.values()), 3) if timing and timing.splits else None
        timing_check = "Matched" if timing else "No match"
        sheet.write_row(row_index, 1, [result.club, result.name, place, timing.heat if timing else None, heat_place,
                                       result.seconds, timing.seconds if timing else None, total, None,
                                       timing_check, row.sportis_check, row.registry_check])
        if total is not None and timing.seconds is not None:
            total_cell = xl_rowcol_to_cell(row_index, 8)
            timing_cell = xl_rowcol_to_cell(row_index, 7)
            sheet.write_formula(row_index, 9, f"=ROUND({total_cell}-{timing_cell},3)", fmt["seconds"],
                                round(total - timing.seconds, 3))
    if report.issues:
        line += len(rows) + 3
        sheet.merge_range(line, 1, line, 9, "Import issues", fmt["section"])
        for row_index, (name, message) in enumerate(report.issues, line + 1):
            sheet.merge_range(row_index, 1, row_index, 12, f"{name} · {message}", fmt["body"])
