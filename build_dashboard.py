"""Build a standalone AUTO severity dashboard from a monthly Excel extract."""

import argparse
import bisect
import calendar
import html
import json
import math
import os
from pathlib import Path
import sys
import tempfile
import zipfile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException


TEMPLATE = Path(__file__).with_name("dashboard_template.html")
REQUIRED = (
    "SUBLN_CD", "AO_UNL_INC_AMT", "AO_UNL_PD_AMT", "RE_TRTY_YR",
    "OCC_YR", "CLM_STS", "AMTH", "AYR",
)
BAND_LIMITS = (250_000, 1_000_000, 5_000_000, 10_000_000, 25_000_000)

INPUT_FILE = r"T:\Home\act_dpt\COMMON\PRICING\_NON ZERO\non-zero 2026-11.xlsx"
INPUT_SHEET = "non-zero 2026-11"
OUTPUT_FILE = "output/auto_dashboard_2026-11.html"


def number(value, field, row):
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f"Row {row}: {field} must be a numeric value, got {value!r}.")
    result = float(value)
    if not math.isfinite(result):
        raise ValueError(f"Row {row}: {field} must be finite.")
    return result


def year(value, field, row):
    result = number(value, field, row)
    if not result.is_integer() or not 1800 <= result <= 2200:
        raise ValueError(f"Row {row}: {field} must be an integer year from 1800 to 2200.")
    return int(result)


def read_claims(path, sheet_name):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(f"Sheet {sheet_name!r} not found. Available sheets: {workbook.sheetnames}")
        rows = workbook[sheet_name].iter_rows(values_only=True)
        try:
            header = next(rows)
        except StopIteration:
            raise ValueError("The worksheet is empty.") from None
        columns = {}
        for field in REQUIRED:
            positions = [i for i, value in enumerate(header)
                         if isinstance(value, str) and value.strip().upper() == field]
            if len(positions) != 1:
                raise ValueError(f"Expected one {field} column; found {len(positions)}.")
            columns[field] = positions[0]

        periods = set()
        incurred = []
        paid = []
        auto_count = 0
        negative_incurred = 0
        negative_paid = 0
        for row_number, row in enumerate(rows, start=2):
            def cell(field):
                position = columns[field]
                return row[position] if position < len(row) else None

            subline = cell("SUBLN_CD")
            if not isinstance(subline, str) or subline.strip().upper() != "AUT":
                continue
            auto_count += 1
            accounting_year = year(cell("AYR"), "AYR", row_number)
            accounting_month = number(cell("AMTH"), "AMTH", row_number)
            if not accounting_month.is_integer() or not 1 <= accounting_month <= 12:
                raise ValueError(f"Row {row_number}: AMTH must be an integer from 1 to 12.")
            periods.add((accounting_year, int(accounting_month)))
            loss = number(cell("AO_UNL_INC_AMT"), "AO_UNL_INC_AMT", row_number)
            if loss < 0:
                negative_incurred += 1
            if loss > 0:
                incurred.append({"year": year(cell("RE_TRTY_YR"), "RE_TRTY_YR", row_number),
                                 "loss": loss})
            status = cell("CLM_STS")
            if not isinstance(status, str) or not status.strip():
                raise ValueError(f"Row {row_number}: CLM_STS is missing.")
            if status.strip().upper() == "C":
                paid_loss = number(cell("AO_UNL_PD_AMT"), "AO_UNL_PD_AMT", row_number)
                if paid_loss < 0:
                    negative_paid += 1
                if paid_loss > 0:
                    paid.append({"py": year(cell("RE_TRTY_YR"), "RE_TRTY_YR", row_number),
                                 "occ": year(cell("OCC_YR"), "OCC_YR", row_number),
                                 "loss": paid_loss})
        if not auto_count:
            raise ValueError("No rows with SUBLN_CD = AUT were found.")
        if len(periods) != 1:
            raise ValueError(f"Expected one accounting period among AUTO rows; found {sorted(periods)}.")
        if not incurred or not paid:
            raise ValueError("The dashboard requires both positive incurred and positive closed-paid claims.")
        if negative_incurred or negative_paid:
            print(f"Warning: excluded {negative_incurred} negative incurred and "
                  f"{negative_paid} negative closed-paid amounts.", file=sys.stderr)
        return incurred, paid, next(iter(periods))
    finally:
        workbook.close()


def quantile(values, p):
    index = (len(values) - 1) * p
    lower = math.floor(index)
    upper = math.ceil(index)
    return values[lower] + (values[upper] - values[lower]) * (index - lower)


def summarize(values):
    values = sorted(values)
    total = sum(values)
    bands = [0] * (len(BAND_LIMITS) + 1)
    for value in values:
        bands[bisect.bisect_left(BAND_LIMITS, value)] += 1
    return {
        "n": len(values), "total": total, "mean": total / len(values),
        "median": quantile(values, .5), "p25": quantile(values, .25),
        "p75": quantile(values, .75), "p90": quantile(values, .9),
        "top3": sum(values[-3:]) / total,
        "over5share": sum(v for v in values if v > 5_000_000) / total,
        "bands": bands,
    }


def viewpoint(name, claims, accounting_year):
    by_year = {}
    for claim in claims:
        by_year.setdefault(claim["year"], []).append(claim["loss"])
    annual = [dict(summarize(values), year=yr) for yr, values in sorted(by_year.items())]
    start = min(by_year)
    end = max(max(by_year), accounting_year)
    windows = []
    bounds = []
    first_end = ((start + 4) // 5) * 5
    last_end = ((max(by_year) + 4) // 5) * 5
    for cohort_end in range(first_end, last_end + 1, 5):
        for first in range(cohort_end - 4, cohort_end + 1):
            for last in range(first, cohort_end + 1):
                values = [value for yr in range(first, last + 1)
                          for value in by_year.get(yr, ())]
                if values:
                    windows.append(dict(summarize(values), **{"from": first, "to": last}))
                    bounds.append({"from": first, "to": last,
                                   "min": min(values), "max": max(values)})
    return ({"name": name, "count": len(claims), "start": start, "end": end,
             "annual": annual, "windows": windows}, bounds)


def json_for_script(value):
    return json.dumps(value, ensure_ascii=True, separators=(",", ":"), allow_nan=False).replace("<", "\\u003c")


def render_dashboard(source, sheet, incurred, paid, period):
    accounting_year, accounting_month = period
    incurred_view, incurred_bounds = viewpoint("Incurred severity | PY", incurred, accounting_year)
    paid_py, _ = viewpoint("Paid severity | PY",
                           [{"year": c["py"], "loss": c["loss"]} for c in paid], accounting_year)
    paid_occ, _ = viewpoint("Paid severity | OccurrenceYear",
                            [{"year": c["occ"], "loss": c["loss"]} for c in paid], accounting_year)
    data = {"incurred": incurred_view, "paidPY": paid_py, "paidOccurrence": paid_occ}
    replacements = {
        "__DASHBOARD_DATA__": json_for_script(data),
        "__INCURRED_BOX_DATA__": json_for_script(incurred_bounds),
        "__INCURRED_CLAIM_DATA__": json_for_script(sorted(incurred, key=lambda c: (c["year"], c["loss"]))),
        "__ACCOUNTING_PERIOD__": f"{calendar.month_name[accounting_month]} {accounting_year}",
        "__SOURCE_FILE__": html.escape(Path(source).name),
        "__SOURCE_SHEET__": html.escape(sheet),
    }
    text = TEMPLATE.read_text(encoding="utf-8")
    for marker, value in replacements.items():
        if text.count(marker) != 1:
            raise ValueError(f"Expected exactly one {marker} placeholder in the dashboard template.")
        text = text.replace(marker, value)
    return text


def write_output(path, content, force):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    if not force:
        try:
            handle = path.open("x", encoding="utf-8", newline="")
        except FileExistsError:
            raise FileExistsError(f"Output already exists: {path}. Use --force to replace it.") from None
        try:
            with handle:
                handle.write(content)
        except OSError:
            path.unlink()
            raise
        return
    temp_name = None
    try:
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", newline="",
                                         dir=path.parent, suffix=".tmp", delete=False) as handle:
            temp_name = handle.name
            handle.write(content)
        os.replace(temp_name, path)
        temp_name = None
    finally:
        if temp_name is not None:
            os.unlink(temp_name)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path, nargs="?", default=INPUT_FILE,
                        help=f"Monthly XLSX extract (default: {INPUT_FILE})")
    parser.add_argument("--sheet", required=False, default=INPUT_SHEET,
                        help=f"Exact worksheet name (default: {INPUT_SHEET})")
    parser.add_argument("--output", type=Path, default=OUTPUT_FILE,
                        help=f"HTML dashboard output path (default: {OUTPUT_FILE})")
    parser.add_argument("--force", action="store_true", help="Replace an existing output file")
    args = parser.parse_args(argv)
    if args.output.resolve() in {args.workbook.resolve(), TEMPLATE.resolve(), Path(__file__).resolve()}:
        parser.error("Output must not overwrite the workbook or project source.")
    if args.output.suffix.lower() not in {".html", ".htm"}:
        parser.error("Output must be an .html or .htm file.")
    try:
        incurred, paid, period = read_claims(args.workbook, args.sheet)
        output = render_dashboard(args.workbook, args.sheet, incurred, paid, period)
        write_output(args.output, output, args.force)
    except (OSError, ValueError, KeyError, zipfile.BadZipFile, InvalidFileException) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    print(f"Created {args.output} for {period[0]}-{period[1]:02d}: "
          f"{len(incurred)} positive-incurred and {len(paid)} closed positive-paid claims.")
    print("The HTML contains individual incurred amounts and policy years; restrict sharing.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
