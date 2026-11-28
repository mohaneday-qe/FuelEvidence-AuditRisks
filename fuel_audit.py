#!/usr/bin/env python3
"""Fuel Evidence Checks - a runnable version of the pseudocode in the report.

This script runs the checks from section 7 of the case study report
("How the system is built - pseudocode") on the real sample files.

It uses ONLY Python's standard library, so it runs on any computer that
has Python 3 installed. No extra packages are needed.

How to run it:
    1. Put this file and Distance_log_1.xlsx in the same folder.
    2. Open a terminal (Command Prompt on Windows) in that folder.
    3. Run:  python fuel_audit.py
    Or give the Excel file path:  python fuel_audit.py Distance_log_1.xlsx

What it checks (from the report):
    1. Read a new file - reads every row of the Excel distance log.
    2. Clean the data - normalises numbers and flags missing values.
    3. Confidence score - scores each row (see score_row below).
    4. Flag unusual records - odometer vs stated distance, repeated
       odometer intervals, missing dates, formulas that need checking.
    It also checks the PDF log splits and the 06/5/22 fuel split. The PDF
    log is a scanned file, so its values were read by hand from the
    scanned pages and are listed in PDF_SPLITS below.
"""

import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

# --- The PDF log splits, read by hand from the scanned pages. ---
# Each line: (date, total km, Alberta km, British Columbia km).
# A split is wrong when Alberta + British Columbia is not the total.
PDF_SPLITS = [
    ("25/2/22", 850, 450, 350),
    ("31/1/22", 850, 600, 200),
    ("01/6/22", 530, None, 80),   # Alberta split is missing
    ("06/5/22", 820, 600, 220),   # correct - the log adds up
]

# --- The 06/5/22 trip, for the fuel split example. ---
TRIP_TOTAL_KM = 820
TRIP_AB_KM = 600
TRIP_BC_KM = 220
TRIP_FUEL_LITRES = 500


def to_number(value):
    """Turn a cell value into a number. Returns None if it is not a number."""
    if value is None:
        return None
    text = str(value).strip().replace(",", "").replace(" ", "")
    if text == "":
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    return int(number) if number == int(number) else number


def read_excel(path):
    """Read the Excel distance log using only the standard library.

    An .xlsx file is a zip of XML files. We read the shared strings
    (the text values) and the first sheet (the rows and cells).
    Returns a list of rows. Each row is a dict with the column names.
    """
    with zipfile.ZipFile(path) as book:
        names = book.namelist()
        # Shared strings: the text values stored once and reused by cells.
        strings = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(book.read("xl/sharedStrings.xml"))
            ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            for item in root.findall("m:si", ns):
                text = "".join(node.text or "" for node in item.iter()
                               if node.tag.endswith("}t"))
                strings.append(text)
        # First sheet: the rows and cells.
        sheet_name = "xl/worksheets/sheet1.xml"
        root = ET.fromstring(book.read(sheet_name))
        ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        rows = []
        for row in root.findall(".//m:row", ns):
            cells = {}
            for cell in row.findall("m:c", ns):
                ref = cell.get("r")  # e.g. "A2"
                col = re.sub(r"\d", "", ref)
                cell_type = cell.get("t")
                formula = cell.find("m:f", ns)
                value = cell.find("m:v", ns)
                if cell_type == "s" and value is not None:
                    cells[col] = strings[int(value.text)]
                elif value is not None:
                    cells[col] = value.text
                elif formula is not None:
                    cells[col] = None
                else:
                    cells[col] = None
                # Keep the formula text so we can flag it.
                if formula is not None:
                    cells[col + "_formula"] = formula.text
            rows.append(cells)
    # First row is the header. Map the columns to names.
    header = rows[0]
    col_names = {}
    for col, name in header.items():
        if name:
            col_names[col] = str(name).strip()
    data = []
    for cells in rows[1:]:
        row = {}
        for col, name in col_names.items():
            row[name] = cells.get(col)
        # Keep any formula found in the End_Odometer column.
        if "D_formula" in cells:
            row["End_Odometer_formula"] = cells["D_formula"]
        data.append(row)
    return data


def score_row(row, odometer_km, stated_km):
    """Work out the confidence score for one trip-log row.

    The report's pseudocode uses six checks that add up to 100. Two of
    them (tax and vendor) apply to invoices, not to a trip log, so for a
    trip row we score only the checks that apply and show the score as
    a percentage of those checks.
    """
    points = 0
    possible = 0
    checks = []
    # 1. Text read clearly (35): all key fields are present.
    possible += 35
    complete = all(row.get(k) not in (None, "") for k in
                   ("Origin", "Destination", "Start_Odometer",
                    "End_Odometer", "Distance_km"))
    if complete:
        points += 35
        checks.append("text read clearly: yes (+35)")
    else:
        checks.append("text read clearly: no, a field is missing (+0)")
    # 2. Numbers agree (20): odometer distance equals stated distance.
    possible += 20
    if odometer_km is not None and stated_km is not None and odometer_km == stated_km:
        points += 20
        checks.append("numbers agree: yes (+20)")
    else:
        checks.append("numbers agree: no (+0)")
    # 3. Date makes sense (10): a date is present.
    possible += 10
    if row.get("Date") not in (None, ""):
        points += 10
        checks.append("date present: yes (+10)")
    else:
        checks.append("date present: no (+0)")
    score = round(points / possible * 100, 1) if possible else 0.0
    return score, points, possible, checks


def find_excel_file(given):
    """Find the Excel file. If the given name is not found, look for any
    .xlsx file in the same folder as this script (so the exact file name
    does not matter). Returns the path, or None if nothing is found."""
    if given and os.path.exists(given):
        return given
    folder = os.path.dirname(os.path.abspath(__file__))
    candidates = [f for f in os.listdir(folder)
                  if f.lower().endswith(".xlsx") and not f.startswith("~$")]
    if not candidates:
        return None
    # Prefer a file with "distance" in the name, else take the first one.
    for name in candidates:
        if "distance" in name.lower():
            return os.path.join(folder, name)
    return os.path.join(folder, candidates[0])


def main():
    given = sys.argv[1] if len(sys.argv) > 1 else "Distance_log_1.xlsx"
    path = find_excel_file(given)
    print("Fuel Evidence Checks - running the checks from the report")
    print("File:", path)
    print("=" * 70)

    # --- Step 1: read the file. ---
    if path is None:
        print("ERROR: could not find an Excel (.xlsx) file.")
        print("Put this script and Distance_log_1.xlsx in the same folder,")
        print("or run: python fuel_audit.py <path to the Excel file>")
        return
    try:
        rows = read_excel(path)
    except FileNotFoundError:
        print("ERROR: could not find", path)
        return
    print(f"Read {len(rows)} rows from the Excel distance log.")
    print()

    # --- Steps 2 and 4: clean the data and flag unusual records. ---
    seen_intervals = {}
    flags = []
    low_scores = []
    formula_rows = []
    missing_dates = 0
    print("Row-by-row checks:")
    print("-" * 70)
    for i, row in enumerate(rows, start=1):
        origin = (row.get("Origin") or "").strip()
        dest = (row.get("Destination") or "").strip()
        start = to_number(row.get("Start_Odometer"))
        end = to_number(row.get("End_Odometer"))
        stated = to_number(row.get("Distance_km"))
        date = (row.get("Date") or "").strip()
        label = f"{origin} to {dest}".strip(" to") or f"row {i}"

        odometer_km = None
        if start is not None and end is not None:
            odometer_km = end - start

        row_flags = []
        # Missing date.
        if not date:
            missing_dates += 1
            row_flags.append("missing date")
        # Odometer distance vs stated distance.
        if odometer_km is not None and stated is not None and odometer_km != stated:
            gap = stated - odometer_km
            row_flags.append(
                f"distance does not match: odometer {odometer_km} km, "
                f"stated {stated} km (gap {gap} km)")
        # Repeated odometer interval.
        if start is not None and end is not None:
            key = (start, end)
            if key in seen_intervals:
                row_flags.append(
                    f"possible repeated distance: same odometer interval "
                    f"as row {seen_intervals[key]}")
            else:
                seen_intervals[key] = i
        # Formula in the End_Odometer cell.
        if row.get("End_Odometer_formula"):
            formula_rows.append((i, row["End_Odometer_formula"]))
            row_flags.append(
                f"formula in End_Odometer: ={row['End_Odometer_formula']}")

        # --- Step 3: confidence score for this row. ---
        score, points, possible, _ = score_row(row, odometer_km, stated)
        if score < 70:
            low_scores.append((i, label, score))

        flag_text = "; ".join(row_flags) if row_flags else "OK"
        print(f"Row {i:>2}  {label:<32} score {score:>5}%  {flag_text}")
        if row_flags:
            flags.append((i, label, row_flags))

    print()
    print("=" * 70)
    print("SUMMARY")
    print("=" * 70)
    print(f"Rows checked: {len(rows)}")
    print(f"Rows with a flag: {len(flags)}")
    print(f"Rows with no date: {missing_dates}")
    print(f"Rows with a formula in End_Odometer: {len(formula_rows)}")
    for i, formula in formula_rows:
        print(f"    row {i}: ={formula}")
    print(f"Rows with a confidence score below 70%: {len(low_scores)}")
    for i, label, score in low_scores:
        print(f"    row {i} ({label}): {score}% - send to a person for review")

    # --- The PDF log splits (values read by hand from the scanned pages). ---
    print()
    print("PDF log - distance splits (values read from the scanned pages):")
    print("-" * 70)
    for date, total, ab, bc in PDF_SPLITS:
        if ab is None or bc is None:
            print(f"{date}: total {total} km, Alberta split is MISSING "
                  f"(British Columbia {bc} km) - FLAG: split does not add up")
        elif ab + bc == total:
            print(f"{date}: {ab} + {bc} = {total} km - adds up, OK")
        else:
            print(f"{date}: {ab} + {bc} = {ab + bc} km, but the total is "
                  f"{total} km (gap {total - (ab + bc)} km) - FLAG: split does not add up")

    # --- The 06/5/22 fuel split example. ---
    print()
    print("Fuel split example - the 06/5/22 trip (820 km, 500 L):")
    print("-" * 70)
    ab_share = TRIP_AB_KM / TRIP_TOTAL_KM * 100
    bc_share = TRIP_BC_KM / TRIP_TOTAL_KM * 100
    ab_litres = TRIP_FUEL_LITRES * TRIP_AB_KM / TRIP_TOTAL_KM
    bc_litres = TRIP_FUEL_LITRES * TRIP_BC_KM / TRIP_TOTAL_KM
    print(f"Alberta share: {TRIP_AB_KM} / {TRIP_TOTAL_KM} x 100 = {ab_share:.2f}%")
    print(f"British Columbia share: {TRIP_BC_KM} / {TRIP_TOTAL_KM} x 100 = {bc_share:.2f}%")
    print(f"Alberta fuel: 500 x {TRIP_AB_KM} / {TRIP_TOTAL_KM} = {ab_litres:.2f} L")
    print(f"British Columbia fuel: 500 x {TRIP_BC_KM} / {TRIP_TOTAL_KM} = {bc_litres:.2f} L")
    print(f"Check: {ab_litres:.2f} + {bc_litres:.2f} = {ab_litres + bc_litres:.2f} L")
    print()
    print("Done. A flag is not proof of an error or fraud.")
    print("It tells the auditor what to check next.")


if __name__ == "__main__":
    main()
