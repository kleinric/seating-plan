from pprint import pprint
import argparse
import sys
import pandas as pd
import random
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter
from openpyxl.styles import Border, Side, PatternFill

# Define lab layouts and skip rows
labs = {
    "MSL004": {
        "layout": {row: [1]*10 for row in "ABCDEFGHIJ"},
        "skip_row": "J",
        "ip": "10.100.1.0/24"
    },
    "MSL005": {
        "layout": {row: [1]*10 for row in "ABCDEFGHIJ"},
        "skip_row": "J",
        "ip": "10.100.2.0/24"
    },
    "MSL006": {
        "layout": {row: [1]*10 for row in "ABCDEFGHIJ"},
        "skip_row": "J",
        "ip": "10.100.3.0/24"
    },
    "MSL008": {
        "layout": {
            "A": [1]*9,
            "B": [1]*9,
            "C": [1]*8,
            "D": [1]*8,
            "E": [1]*8,
            "F": [1]*8
        },
        "skip_row": "F",
        "ip": "10.100.4.0/24"
    },
    "MSL009": {
        "layout": {
            "A": [1]*9,
            "B": [1]*9,
            "C": [1]*8,
            "D": [1]*8,
            "E": [1]*8,
            "F": [1]*8
        },
        "skip_row": "F",
        "ip": "10.100.5.0/24"
    },
    "MSL110": {
        "layout": {
            "A": [1]*9,
            "B": [1]*9,
            "C": [1]*8,
            "D": [1]*8,
            "E": [1]*8,
            "F": [1]*8
        },
        "skip_row": "F",
        "ip": "10.100.6.0/24"
    },
    "MSL111": {
        "layout": {
            "A": [1]*9,
            "B": [1]*9,
            "C": [1]*8,
            "D": [1]*8,
            "E": [1]*8,
            "F": [1]*8
        },
        "skip_row": "F",
        "ip": "10.100.7.0/24"
    }
}

def allocate_seats(students_df, labs_available, seed=42):
    students = students_df[['ID', 'Name']].dropna().drop_duplicates()
    students.columns = ['StudentNumber', 'Name']
    students = students.sample(frac=1, random_state=seed).to_dict(orient='records')

    # Build seat lists across all selected labs: normal seats first, then skip_row seats
    normal_seats = []  # list of tuples (lab_name, row, seat_index)
    skip_seats = []    # same shape
    for lab_name, lab in labs_available.items():
        layout = lab['layout']
        skip_row = lab['skip_row']
        for row_name, seats in layout.items():
            for seat_index, available in enumerate(seats, start=1):
                if not available:
                    continue
                if row_name == skip_row:
                    skip_seats.append((lab_name, row_name, seat_index))
                else:
                    normal_seats.append((lab_name, row_name, seat_index))

    total_students = len(students)
    capacity_without_skip = len(normal_seats)
    capacity_with_skip = capacity_without_skip + len(skip_seats)

    # Warn if we need to use skip rows
    if total_students > capacity_without_skip:
        overflow = min(total_students - capacity_without_skip, len(skip_seats))
        # Count expected skip usage per lab based on fill order
        per_lab_skip_usage = {}
        for lab_name, row_name, seat_index in skip_seats[:overflow]:
            per_lab_skip_usage[lab_name] = per_lab_skip_usage.get(lab_name, 0) + 1
        if per_lab_skip_usage:
            details = ", ".join(f"{lab}: {count}" for lab, count in per_lab_skip_usage.items())
            print(f"WARNING: Not enough regular seats. Using skip_row seats in: {details}", file=sys.stderr)

    # Determine if even skip rows are insufficient
    insufficient_after_skip = total_students > capacity_with_skip

    # Fill seats: normal seats first, then skip seats
    seats_to_fill = normal_seats + skip_seats
    allocations = []
    assigned_count = min(total_students, len(seats_to_fill))
    for student_idx, seat in enumerate(seats_to_fill[:assigned_count]):
        student = students[student_idx]
        allocations.append({
            "StudentNumber": student['StudentNumber'],
            "Name": student['Name'],
            "Lab": seat[0],
            "Row": seat[1],
            "Seat": seat[2]
        })

    # Build unallocated list if any
    unallocated_students = []
    if assigned_count < total_students:
        for student in students[assigned_count:]:
            unallocated_students.append({
                "StudentNumber": student['StudentNumber'],
                "Name": student['Name']
            })

    return pd.DataFrame(allocations), pd.DataFrame(unallocated_students), insufficient_after_skip

def write_excel(df, output_file, labs_available, total_students_input, unallocated_df=None):
    def autosize_columns(ws, min_width=8, max_width=50, padding=2):
        if ws.max_column == 0:
            return
        for col_idx in range(1, ws.max_column + 1):
            column_letter = get_column_letter(col_idx)
            max_length = 0
            for row_idx in range(1, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                try:
                    cell_length = len(str(cell.value)) if cell.value is not None else 0
                except Exception:
                    cell_length = 0
                if cell_length > max_length:
                    max_length = cell_length
            width = max(min_width, min(max_length + padding, max_width))
            ws.column_dimensions[column_letter].width = width

    def apply_thin_borders(ws):
        thin_side = Side(style="thin")
        thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        if ws.max_row == 0 or ws.max_column == 0:
            return
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.border = thin_border

    # Output by student
    wb = Workbook()
    # Include unallocated students with Seat marked as "Unallocated"
    combined_for_students = df.copy()
    if unallocated_df is not None and not unallocated_df.empty:
        unalloc_for_students = unallocated_df.copy()
        unalloc_for_students["Lab"] = ""
        unalloc_for_students["Row"] = ""
        unalloc_for_students["Seat"] = "Unallocated"
        combined_for_students = pd.concat([combined_for_students, unalloc_for_students], ignore_index=True, sort=False)

    by_student_df = combined_for_students.sort_values("StudentNumber")
    by_student_df_no_names = by_student_df.drop(columns=["Name"])
    ws = wb.active
    ws.title = "ByStudent"
    for r in dataframe_to_rows(by_student_df_no_names, index=False, header=True):
        ws.append(r)
    # Highlight unallocated students in red
    try:
        header_cells = next(ws.iter_rows(min_row=1, max_row=1, values_only=False))
        header_index = {cell.value: idx + 1 for idx, cell in enumerate(header_cells)}
        seat_col = header_index.get("Seat")
        if seat_col is not None:
            red_fill = PatternFill(start_color="FFFF9999", end_color="FFFF9999", fill_type="solid")
            for row_idx in range(2, ws.max_row + 1):
                cell = ws.cell(row=row_idx, column=seat_col)
                if str(cell.value).strip().lower() == "unallocated":
                    for col_idx in range(1, ws.max_column + 1):
                        ws.cell(row=row_idx, column=col_idx).fill = red_fill
    except StopIteration:
        pass
    apply_thin_borders(ws)
    autosize_columns(ws)
    wb.save(output_file + "_by_student.xlsx")
    
    # Output by lab
    wb = Workbook()
    # Prepare summary sheet on default worksheet
    summary_ws = wb.active
    summary_ws.title = "Summary"

    grouped = df.groupby("Lab")

    # Compute totals and free seats per lab using the selected labs layout
    def total_seats_for_lab(lab_name: str) -> int:
        lab_info = labs_available.get(lab_name, None)
        if lab_info is None:
            return 0
        total = 0
        skip_row = lab_info.get("skip_row")
        for row_name, seats in lab_info.get("layout", {}).items():
            total += sum(1 for seat_available in seats if seat_available)
        return total

    total_assigned = len(df.index)
    total_available = sum(total_seats_for_lab(lab_name) for lab_name in labs_available.keys())
    percent_students_assigned = (total_assigned / total_students_input) if total_students_input > 0 else 0
    summary_ws.append(["Total Students", total_students_input])
    summary_ws.append(["Total Assigned Seats", total_assigned])
    summary_ws.append(["Percent Students Assigned", percent_students_assigned])
    # format the just-added percentage value and apply conditional fill if not 100%
    overall_percent_cell = summary_ws.cell(row=summary_ws.max_row, column=2)
    overall_percent_cell.number_format = '0.0%'
    if percent_students_assigned < 1.0:
        overall_percent_cell.fill = PatternFill(start_color="FFFF9999", end_color="FFFF9999", fill_type="solid")
    summary_ws.append(["Total Available Seats", total_available])
    percent_seats_used = (total_assigned / total_available) if total_available > 0 else 0
    summary_ws.append(["Percent Seats Used", percent_seats_used])
    # format the just-added percentage value and apply conditional fills
    seats_used_percent_cell = summary_ws.cell(row=summary_ws.max_row, column=2)
    seats_used_percent_cell.number_format = '0.0%'
    if percent_seats_used > 0.95:
        seats_used_percent_cell.fill = PatternFill(start_color="FFFF9999", end_color="FFFF9999", fill_type="solid")
    elif percent_seats_used > 0.90:
        seats_used_percent_cell.fill = PatternFill(start_color="FFFFFF99", end_color="FFFFFF99", fill_type="solid")
    summary_ws.append([])
    summary_ws.append(["Lab", "IP", "Total Seats", "Assigned Students", "Free Seats", "Percent Used"]) 

    # Ensure every selected lab appears in the summary, even if no students assigned
    for lab_name in labs_available.keys():
        assigned = len(grouped.get_group(lab_name)) if lab_name in grouped.groups else 0
        capacity = total_seats_for_lab(lab_name)
        free = max(capacity - assigned, 0)
        percent_used = (assigned / capacity) if capacity > 0 else 0
        ip_value = labs_available.get(lab_name, {}).get("ip", "")
        summary_ws.append([lab_name, ip_value, capacity, assigned, free, percent_used])
        # Format the just-added Percent Used cell as percentage with one decimal
        percent_cell = summary_ws.cell(row=summary_ws.max_row, column=6)
        percent_cell.number_format = '0.0%'

    # Add Moodle IP Restriction row with IP subnets for labs that have students allocated
    labs_with_students = grouped.groups.keys() if hasattr(grouped, 'groups') else set()
    ip_subnets = [labs_available.get(lab_name, {}).get("ip", "") for lab_name in labs_with_students]
    ip_subnets = [ip for ip in ip_subnets if ip]  # Filter out empty strings
    moodle_ip_restriction = ",".join(ip_subnets)
    summary_ws.append([])
    summary_ws.append(["Moodle IP Restriction:", moodle_ip_restriction])

    for lab, group in grouped:
        group = group.sort_values(["Row", "Seat"]).assign(Attendance="")
        ws = wb.create_sheet(title=lab)
        for r in dataframe_to_rows(group, index=False, header=True):
            ws.append(r)
        apply_thin_borders(ws)
        autosize_columns(ws)

    # Format summary sheet last
    apply_thin_borders(summary_ws)
    autosize_columns(summary_ws)

    # Optional: add Unallocated sheet if there are unallocated students
    if unallocated_df is not None and not unallocated_df.empty:
        ws_unalloc = wb.create_sheet(title="Unallocated")
        # Keep sorted by student number for readability
        for r in dataframe_to_rows(unallocated_df.sort_values(["StudentNumber"]), index=False, header=True):
            ws_unalloc.append(r)
        apply_thin_borders(ws_unalloc)
        autosize_columns(ws_unalloc)

    wb.save(output_file + "_by_lab.xlsx")

def main():
    parser = argparse.ArgumentParser(description="Generate a lab seating plan.")
    parser.add_argument("input_excel", default="students.xslx",help="Path to the Excel file with student data")
    parser.add_argument("output_excel", default="out/seating_plan", help="Path to save the output seating plan")
    parser.add_argument("--seed", type=int, default=-1, help="Random seed for reproducibility (default: 42)")
    group = parser.add_mutually_exclusive_group()
    group.add_argument("--use", dest="use", metavar="LIST_OR_all", help="Labs to use (comma-separated numbers like 4,5,6 or 'all')")
    group.add_argument("--dont-use", dest="dont_use", metavar="LIST", help="Labs not to use (comma-separated numbers like 4,5)")

    # Normalize custom single-dash flags to their double-dash counterparts
    def _normalize_flags(argv):
        normalized = []
        for token in argv:
            if token == '-use':
                normalized.append('--use')
            elif token == '-dont-use' or token == '-done-use':
                normalized.append('--dont-use')
            else:
                normalized.append(token)
        return normalized

    args = parser.parse_args(_normalize_flags(sys.argv[1:]))

    if args.seed == -1:
        args.seed = random.randint(0, 1000000)
        
    # Determine which labs to use
    def _code_to_lab_name(code):
        digits = ''.join(ch for ch in code if ch.isdigit())
        if not digits:
            return None
        return f"MSL{digits.zfill(3)}"

    all_lab_names = list(labs.keys())
    if args.use is None and args.dont_use is None:
        selected_lab_names = all_lab_names
    elif args.use is not None:
        if args.use.strip().lower() == 'all':
            selected_lab_names = all_lab_names
        else:
            requested = [s.strip() for s in args.use.split(',') if s.strip()]
            mapped = []
            for code in requested:
                name = _code_to_lab_name(code)
                if name is not None:
                    mapped.append(name)
            selected_lab_names = [name for name in mapped if name in labs]
    else:
        requested = [s.strip() for s in args.dont_use.split(',') if s.strip()]
        to_exclude = set()
        for code in requested:
            name = _code_to_lab_name(code)
            if name is not None:
                to_exclude.add(name)
        selected_lab_names = [name for name in all_lab_names if name not in to_exclude]

    labs_available = {name: labs[name] for name in selected_lab_names}

    students_df = pd.read_excel(args.input_excel)
    allocations_df, unallocated_df, insufficient_after_skip = allocate_seats(students_df, labs_available, seed=args.seed)
    total_students_input = students_df[['ID', 'Name']].dropna().drop_duplicates().shape[0]
    write_excel(allocations_df, args.output_excel, labs_available, total_students_input, unallocated_df)
    if insufficient_after_skip:
        cannot_seat = len(unallocated_df.index)
        raise RuntimeError(
            f"Insufficient capacity: {cannot_seat} student(s) could not be seated even when using skip rows. Files have been written with an 'Unallocated' sheet."
        )

if __name__ == "__main__":
    main()