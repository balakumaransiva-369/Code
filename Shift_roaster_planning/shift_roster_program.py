import argparse
import calendar
import re
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


SHIFT_MAP = {
    "B": ("B Shift", "2:00 PM - 11:00 PM"),
    "C": ("C Shift", "4:00 PM - 1:00 AM"),
    "G": ("General Shift", "9:00 AM - 6:00 PM"),
    "OFF": ("Off", "-"),
    "L": ("Leave", "-"),
    "H": ("Holiday", "-"),
}

MASTER_COLUMNS = ["EID", "Name", "MS Days", "AS Days", "NS Days", "Mandatory Holiday", "# of DP"]
MONTHLY_COLUMNS = ["EID", "Name", "MS Days", "AS Days", "NS Days", "Mandatory Holiday", "# of DP"]


def parse_date(value, month_hint=None):
    if value is None or pd.isna(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if hasattr(value, "to_pydatetime"):
        try:
            return value.to_pydatetime().date()
        except (TypeError, ValueError):
            pass
    if hasattr(value, "year") and hasattr(value, "month") and hasattr(value, "day"):
        return value

    text = str(value).strip()
    if text.lower().startswith("unnamed:"):
        return None

    year = month_hint.year if month_hint else datetime.now().year
    month = month_hint.month if month_hint else None

    formats = (
        "%d-%b-%Y", "%d-%B-%Y", "%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y",
        "%d %b %Y", "%d-%b", "%d-%B", "%d %b", "%d %B",
    )
    for fmt in formats:
        try:
            parsed = datetime.strptime(text, fmt)
            if "%Y" not in fmt:
                parsed = parsed.replace(year=year)
                if "%m" not in fmt and month:
                    parsed = parsed.replace(month=month)
            return parsed.date()
        except ValueError:
            continue

    if month_hint and re.fullmatch(r"\d{1,2}", text):
        try:
            day = int(text)
            return month_hint.replace(day=day)
        except ValueError:
            return None
    return None


def create_sample_input(path: Path):
    wb = Workbook()
    master = wb.active
    master.title = "Employee_Master"

    headers = MASTER_COLUMNS
    master.append(headers)

    employees = []
    patterns = {}
    shift_cycle = ["B", "C", "G"]

    for index in range(1, 25):
        eid = f"EMP{index:03d}"
        name = f"Employee {index:02d}"
        ms_days = 8 + (index % 3)
        as_days = 8 + ((index + 1) % 3)
        ns_days = 7 + (index % 2)
        mandatory_holiday = 2
        duty_periods = 26
        employees.append([eid, name, ms_days, as_days, ns_days, mandatory_holiday, duty_periods])

        primary_shift = shift_cycle[(index - 1) % 3]
        monthly_pattern = []
        for day in range(1, 32):
            if day in (6, 13, 20, 27):
                code = "OFF"
            elif day == 25:
                code = "H"
            elif day == 18 and index % 6 == 0:
                code = "L"
            else:
                code = primary_shift
                if index > 8 and day % 9 == 0:
                    code = shift_cycle[(index + day) % 3]
            monthly_pattern.append(code)
        patterns[name] = monthly_pattern

    for row in employees:
        master.append(row)

    roster = wb.create_sheet("Shift_Roster")
    date_headers = ["Name"]
    dates = []
    for day in range(1, 32):
        dates.append(datetime(2026, 12, day).date())
        date_headers.append(dates[-1])
    roster.append(date_headers)

    for employee in employees:
        roster.append([employee[1], *patterns[employee[1]]])

    style_sheet(master)
    style_sheet(roster)

    for row in master.iter_rows():
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center")
    for row in roster.iter_rows():
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center")

    wb.save(path)


def style_sheet(ws):
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="B7B7B7")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(bottom=thin)
    ws.freeze_panes = "A2"
    for col_cells in ws.columns:
        length = max(len(str(cell.value or "")) for cell in col_cells)
        ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max(length + 2, 12), 28)


def normalize_header(value):
    return re.sub(r"[^a-z0-9]+", " ", str(value).strip().lower()).strip()


def find_sheet_with_headers(workbook, required_aliases):
    for ws in workbook.worksheets:
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20), values_only=True):
            normalized = {normalize_header(v) for v in row if v is not None}
            score = sum(1 for aliases in required_aliases if any(alias in normalized for alias in aliases))
            if score >= len(required_aliases):
                return ws, row
    return None, None


def infer_month_hint(workbook):
    hint = None
    for ws in workbook.worksheets:
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 10), values_only=True):
            for value in row:
                if isinstance(value, datetime):
                    return value.date().replace(day=1)
                if hasattr(value, "year") and hasattr(value, "month"):
                    return value.replace(day=1)
                text = str(value).strip()
                match = re.search(r"(?:^|\b)(\d{1,2})[- ]([A-Za-z]{3,9})(?:-(\d{4}))?", text)
                if match:
                    try:
                        year = int(match.group(3)) if match.group(3) else datetime.now().year
                        parsed = datetime.strptime(match.group(2)[:3].title(), "%b").replace(year=year)
                        return parsed.date().replace(day=1)
                    except ValueError:
                        pass
    return None


def build_master_dataframe(workbook):
    required_aliases = (
        {"eid", "employee id", "employee eid", "emp id", "empid"},
        {"name", "employee name", "employee"},
    )
    ws, header_row = find_sheet_with_headers(workbook, required_aliases)
    if ws is None:
        raise ValueError("Could not find Employee_Master. Required fields: EID and Name.")

    header_row_index = None
    header_values = None
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20), values_only=True), start=1):
        normalized = [normalize_header(v) for v in row]
        has_eid = any(alias in normalized for alias in ("eid", "employee id", "employee eid", "emp id", "empid"))
        has_name = any(alias in normalized for alias in ("name", "employee name", "employee"))
        if has_eid and has_name:
            header_row_index = i
            header_values = list(row)
            break
    if header_row_index is None:
        raise ValueError("Could not find the employee header row containing EID and Name.")

    records = []
    for row in ws.iter_rows(min_row=header_row_index + 1, values_only=True):
        if not any(v is not None and str(v).strip() for v in row):
            continue
        record = {}
        for header, value in zip(header_values, row):
            if header is not None:
                record[str(header).strip()] = value
        records.append(record)

    master_df = pd.DataFrame(records)
    master_df.columns = [str(c).strip() for c in master_df.columns]

    alias_map = {
        "eid": "EID", "employee id": "EID", "employee eid": "EID", "emp id": "EID", "empid": "EID",
        "name": "Name", "employee name": "Name", "employee": "Name",
        "ms days": "MS Days", "msday": "MS Days", "ms day": "MS Days",
        "as days": "AS Days", "asday": "AS Days", "as day": "AS Days",
        "ns days": "NS Days", "nsday": "NS Days", "ns day": "NS Days",
        "mandatory holiday": "Mandatory Holiday", "mandatory holidays": "Mandatory Holiday",
        "number of dp": "# of DP", "# of dp": "# of DP", "dp count": "# of DP", "dp": "# of DP",
    }
    renamed = {}
    for column in master_df.columns:
        normalized = normalize_header(column)
        renamed[column] = alias_map.get(normalized, column)
    master_df = master_df.rename(columns=renamed)

    for supervisor_alias in ("Supervisor", "Supervisor Name", "Supervisor_Name"):
        if supervisor_alias in master_df.columns:
            master_df = master_df.drop(columns=[supervisor_alias])
    master_df = master_df.drop(columns=[c for c in master_df.columns if normalize_header(c).startswith("supervisor")], errors="ignore")

    if "EID" not in master_df.columns or "Name" not in master_df.columns:
        raise ValueError("Employee data must contain EID and Name columns.")

    master_df = master_df[~master_df["Name"].isna()].copy()
    master_df["EID"] = master_df["EID"].astype("string")
    master_df["Name"] = master_df["Name"].astype("string").str.strip()
    for column in ("MS Days", "AS Days", "NS Days", "Mandatory Holiday", "# of DP"):
        if column not in master_df.columns:
            master_df[column] = 0
    master_df = master_df[["EID", "Name", "MS Days", "AS Days", "NS Days", "Mandatory Holiday", "# of DP"]]
    master_df = master_df.drop_duplicates(subset=["Name"])
    return master_df


def find_roster_sheet(workbook, month_hint):
    best = None
    best_score = -1
    for ws in workbook.worksheets:
        for row_index, row in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20), values_only=True), start=1):
            first = normalize_header(row[0]) if row and row[0] is not None else ""
            if first not in {"name", "names", "employee", "employee name", "eid", "employee id"}:
                continue
            date_count = sum(parse_date(v, month_hint) is not None for v in row[1:])
            score = date_count
            if score > best_score:
                best_score = score
                best = (ws, row_index, list(row))
    if best is None:
        raise ValueError("Could not find a Shift_Roster sheet with a Name/Names column and date headers.")
    return best


def process_input(input_path: Path, output_path: Path, month_hint=None):
    if not input_path.exists():
        raise FileNotFoundError(f"Input Excel file not found: {input_path}")

    workbook = load_workbook(input_path, data_only=True)
    master_df = build_master_dataframe(workbook)
    hint = month_hint or infer_month_hint(workbook)
    roster_sheet, header_row_index, header_values = find_roster_sheet(workbook, hint)

    normalized = []
    roster_errors = []
    master_names = set(master_df["Name"])

    date_columns = []
    for col_index, header in enumerate(header_values[1:], start=1):
        date_value = parse_date(header, hint)
        date_columns.append((col_index, date_value, str(header).strip()))

    for row in roster_sheet.iter_rows(min_row=header_row_index + 1, values_only=True):
        if not row or row[0] is None:
            continue
        name = str(row[0]).strip()
        if not name or name.lower() in {"name", "names", "nan", "thu", "fri", "sat", "sun", "mon", "tue", "wed"}:
            continue

        for col_index, date_value, original_header in date_columns:
            if date_value is None:
                continue
            value = row[col_index] if col_index < len(row) else None
            code = str(value).strip().upper() if value is not None and str(value).strip() else "OFF"
            code = re.sub(r"\s+", " ", code)
            code_aliases = {"B SHIFT": "B", "C SHIFT": "C", "GENERAL SHIFT": "G", "OFF": "OFF", "L": "L", "LEAVE": "L", "H": "H", "HOLIDAY": "H"}
            code = code_aliases.get(code, code)

            if code not in SHIFT_MAP:
                roster_errors.append({"Name": name, "Date": original_header, "Invalid Code": code})
                continue

            shift_name, shift_time = SHIFT_MAP[code]
            normalized.append({
                "Name": name,
                "Date": date_value,
                "Day": calendar.day_name[date_value.weekday()],
                "Shift Code": code,
                "Shift Type": shift_name,
                "Shift Time": shift_time,
            })

    detail_df = pd.DataFrame(normalized)
    if detail_df.empty:
        raise ValueError("No valid roster entries were found. Check date headers and shift codes (B, C, G, OFF, L, H).")

    detail_df = detail_df.merge(master_df[["EID", "Name"]], on="Name", how="left", validate="many_to_one")
    detail_df = detail_df[["EID", "Name", "Date", "Day", "Shift Code", "Shift Type", "Shift Time"]]
    missing_names = sorted(set(detail_df["Name"] if detail_df["EID"].isna().all() else detail_df.loc[detail_df["EID"].isna(), "Name"]))

    wb = Workbook()
    ws_master = wb.active
    ws_master.title = "Employee_Master"
    put_dataframe(ws_master, master_df)

    ws_roster = wb.create_sheet("Monthly_Roster")
    put_monthly_roster(ws_roster, detail_df)

    ws_detail = wb.create_sheet("Daily_Assignment")
    put_dataframe(ws_detail, detail_df)

    summary = detail_df.groupby(["Name", "Shift Type"], as_index=False).size().rename(columns={"size": "Count"})
    summary = summary.pivot(index="Name", columns="Shift Type", values="Count").fillna(0).reset_index()
    for col in ["B Shift", "C Shift", "General Shift", "Off", "Leave", "Holiday"]:
        if col not in summary.columns:
            summary[col] = 0
    summary = summary[["Name"] + [c for c in ["B Shift", "C Shift", "General Shift", "Off", "Leave", "Holiday"] if c in summary.columns]]
    ws_summary = wb.create_sheet("Shift_Summary")
    put_dataframe(ws_summary, summary)

    ws_validation = wb.create_sheet("Validation")
    validation_rows = []
    for name in sorted(detail_df["Name"].unique()):
        emp_rows = detail_df[detail_df["Name"] == name]
        validation_rows.append({
            "Name": name,
            "Valid Assignments": len(emp_rows),
            "Working Days": len(emp_rows[~emp_rows["Shift Code"].isin(["OFF", "L", "H"])]),
            "Off": len(emp_rows[emp_rows["Shift Code"] == "OFF"]),
            "Leave": len(emp_rows[emp_rows["Shift Code"] == "L"]),
            "Holiday": len(emp_rows[emp_rows["Shift Code"] == "H"]),
            "Missing in Master": "YES" if name not in master_names else "NO",
        })
    put_dataframe(ws_validation, pd.DataFrame(validation_rows))

    if roster_errors:
        put_dataframe(wb.create_sheet("Invalid Entries"), pd.DataFrame(roster_errors))

    wb.save(output_path)


def put_dataframe(ws, df):
    ws.append(list(df.columns))
    for row in df.itertuples(index=False, name=None):
        values = []
        for value in row:
            if hasattr(value, "date"):
                value = value.date() if hasattr(value, "tzinfo") else value
            values.append(value if not pd.isna(value) else "")
        ws.append(values)
    style_sheet(ws)
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center")


def put_monthly_roster(ws, detail_df):
    dates = sorted(detail_df["Date"].unique())
    headers = ["Name"] + [d.strftime("%d-%b") for d in dates]
    ws.append(headers)
    names = sorted(detail_df["Name"].unique())
    lookup = {(r["Name"], r["Date"]): r["Shift Code"] for r in detail_df.to_dict("records")}
    for name in names:
        ws.append([name] + [lookup.get((name, date), "") for date in dates])
    style_sheet(ws)
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(horizontal="center", vertical="center")


def main():
    parser = argparse.ArgumentParser(description="Create and process a shift roster Excel workbook.")
    parser.add_argument("--input", type=Path, help="Input Excel workbook")
    parser.add_argument("--output", type=Path, help="Output Excel workbook")
    parser.add_argument("--create-sample", action="store_true", help="Create a sample input workbook")
    parser.add_argument("--month", type=str, help="Roster month in YYYY-MM format, for example 2026-10")
    args = parser.parse_args()

    folder = Path(__file__).resolve().parent
    input_path = args.input or folder / "sample_input_shift_roster.xlsx"
    output_path = args.output or folder / "output_shift_roster.xlsx"

    if args.create_sample or not input_path.exists():
        create_sample_input(input_path)
        print(f"Created sample input: {input_path}")

    month_hint = None
    if args.month:
        try:
            month_hint = datetime.strptime(args.month, "%Y-%m").date()
        except ValueError:
            raise ValueError("--month must use YYYY-MM format, for example 2026-10")

    process_input(input_path, output_path, month_hint)
    print(f"Created output: {output_path}")


if __name__ == "__main__":
    main()
