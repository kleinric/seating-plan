## Seating Plan Generator

Generate Excel seating plans for multiple computer labs from a list of students. The script assigns students to seats, produces per-student and per-lab workbooks, and includes a summary of capacity and utilisation.

### What it does
- Randomly allocates students to available seats across selected labs
- Fills normal rows first, then uses each lab's configured skip_row only if needed
- If capacity is still insufficient, writes all outputs and also lists unallocated students, then exits with an error
- Produces two workbooks:
  - `seating_plan_by_student.xlsx`: one sheet with StudentNumber, Lab, Row, Seat
    - Unallocated students are included with Seat = "Unallocated" and highlighted red
  - `seating_plan_by_lab.xlsx`: multiple sheets
    - `Summary`: overall and per-lab metrics (see below)
    - One sheet per lab with ordered seating and an empty `Attendance` column
    - If present, an `Unallocated` sheet listing students who could not be seated
- Applies thin cell borders and autosizes columns; the Summary includes conditional highlighting

### How it works
- Input: an Excel file with at least columns `ID` and `Name` (e.g., `students.xlsx`). It is suitable to use an excel file downloaded from SIMS.
- Lab capacity: defined in `generate_seating_plan.py` under the `labs` dictionary with keys:
  - `layout`: rows and seat availability
  - `skip_row`: row to use only when overflow is required
  - `ip`: subnet string shown in the summary
- Allocation order: students are shuffled (with seedable randomness), normal seats filled first, then skip_row seats.
- Summary sheet contents:
  - Overall: Total Students, Total Assigned Seats, Percent Students Assigned, Total Available Seats, Percent Seats Used
  - Per-lab table: Lab, IP, Total Seats (incl. skip_row), Assigned Students, Free Seats, Percent Used
  - Highlighting: Percent Students Assigned < 100% = red; Percent Seats Used > 90% = yellow, > 95% = red

### Command line usage
```bash
python generate_seating_plan.py <input_excel> <output_prefix> [--seed N] [-use all | -use 4,5,6,108] [-dont-use 4,5]
```
- `<input_excel>`: path to the students file (e.g., `students.xlsx`)
- `<output_prefix>`: prefix for outputs (generates `<prefix>_by_student.xlsx` and `<prefix>_by_lab.xlsx`)
- `--seed N`: integer random seed; if omitted or set to -1, a random seed is chosen
- `-use all`: use all labs defined in the script (default when no flags are provided)
- `-use 4,5,6,108`: use only these labs (numbers map to names like `MSL004`, `MSL108`)
- `-dont-use 4,5`: exclude these labs, use the rest
- `-done-use` is accepted as an alias for `-dont-use`

Examples:
```bash
python generate_seating_plan.py students.xlsx out/seating_plan -use all
python generate_seating_plan.py students.xlsx out/seating_plan -use 4,5,6,108
python generate_seating_plan.py students.xlsx out/seating_plan -dont-use 4,5
```

### Setup
- With the provided Makefile:
```bash
make venv
make install
make run
```
- Or manually install `requirements.txt` in a virtualenv and run the command above.
