import io
import json
import re
import sqlite3
import time
from typing import Any, Dict, List, Optional, Tuple
import pandas as pd
from PIL import Image
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

DEFAULT_DB_PATH = "timetable_bookings.db"

TIME_SLOTS = [
    "8.30 am - 9.30 am",
    "9.30 am - 10.30 am",
    "10:30 am - 11:30 am",
    "11.30 am - 12.30 pm",
    "12.30 pm - 1.30 pm",
    "1.30 pm - 2.30 pm",
    "2.30 pm - 3.30 pm",
    "3.30 pm - 4.30 pm",
]

PERIOD_NUMS = [1, 2, "-", 3, 4, 5, 6, 7]


# ----------------------------------------------------
# 1. SQLITE BOOKING PERSISTENCE
# ----------------------------------------------------
def init_bookings_db(db_path: str = DEFAULT_DB_PATH) -> None:
    """Creates the booked_slots table if it doesn't exist."""
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS booked_slots (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            academic_year TEXT,
            program_div TEXT,
            day TEXT,
            time_slot TEXT,
            room_or_lab TEXT,
            slot_type TEXT,
            subject TEXT
        )
        """
    )
    conn.commit()
    conn.close()


def load_existing_bookings(
    db_path: str = DEFAULT_DB_PATH,
) -> Tuple[set, set, set]:
    """
    Loads all locked slots from SQLite and returns:
      (busy_rooms, busy_labs, busy_classes)
    """
    init_bookings_db(db_path)
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.execute(
        "SELECT day, time_slot, room_or_lab, slot_type, program_div FROM booked_slots"
    )
    rows = cur.fetchall()
    conn.close()

    busy_rooms, busy_labs, busy_classes = set(), set(), set()
    for day, slot, room, stype, prog in rows:
        busy_classes.add((day, slot, prog))
        if room:
            if stype == "Lab":
                busy_labs.add((day, slot, room))
            else:
                busy_rooms.add((day, slot, room))

    return busy_rooms, busy_labs, busy_classes


def save_bookings_to_sqlite(
    booking_records: List[Dict[str, Any]],
    db_path: str = DEFAULT_DB_PATH,
) -> int:
    """
    Saves confirmed booking records into SQLite so future batches avoid them.
    Each record: {academic_year, program_div, day, time_slot, room_or_lab, slot_type, subject}
    """
    if not booking_records:
        return 0
    init_bookings_db(db_path)
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.executemany(
        """
        INSERT INTO booked_slots
            (academic_year, program_div, day, time_slot, room_or_lab, slot_type, subject)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        [
            (
                str(r.get("academic_year", "2026-27")),
                str(r.get("program_div", "")),
                str(r.get("day", "")),
                str(r.get("time_slot", "")),
                str(r.get("room_or_lab", "")),
                str(r.get("slot_type", "Theory")),
                str(r.get("subject", "")),
            )
            for r in booking_records
        ],
    )
    conn.commit()
    count = cur.rowcount
    conn.close()
    return count


def get_all_bookings_df(db_path: str = DEFAULT_DB_PATH) -> pd.DataFrame:
    """Returns all locked room/lab bookings as a DataFrame."""
    init_bookings_db(db_path)
    conn = sqlite3.connect(db_path)
    df = pd.read_sql_query(
        """
        SELECT academic_year AS 'Academic Year',
               program_div AS 'Program / Div',
               day AS 'Day',
               time_slot AS 'Time Slot',
               room_or_lab AS 'Room / Lab',
               slot_type AS 'Type',
               subject AS 'Subject'
        FROM booked_slots
        ORDER BY program_div, day, time_slot
        """,
        conn,
    )
    conn.close()
    return df


def delete_program_bookings(
    program_div: str,
    db_path: str = DEFAULT_DB_PATH,
) -> int:
    """Deletes saved bookings for ONE specific course/semester."""
    init_bookings_db(db_path)
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.execute("DELETE FROM booked_slots WHERE program_div = ?", (program_div,))
    deleted = cur.rowcount
    conn.commit()
    conn.close()
    return deleted


def clear_all_bookings(db_path: str = DEFAULT_DB_PATH) -> None:
    """Wipes ALL saved timetable bookings (use at end of semester / academic year)."""
    init_bookings_db(db_path)
    conn = sqlite3.connect(db_path)
    cur = conn.cursor()
    cur.execute("DELETE FROM booked_slots")
    conn.commit()
    conn.close()


# ----------------------------------------------------
# 2. GEMINI VISION EXTRACTION
# ----------------------------------------------------
def _extract_json(raw_text: str) -> Dict[str, Any]:
    """Safely extracts JSON from Gemini Vision output."""
    text = raw_text.strip()
    text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s*```$", "", text)
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", text, flags=re.DOTALL)
        if match:
            return json.loads(match.group(0))
        raise ValueError("Could not parse structured JSON from curriculum image.")


def extract_curriculum_from_image(
    image_bytes: bytes,
    gemini_api_key: str,
) -> Dict[str, Any]:
    """
    Reads a Curriculum Structure image (e.g. DESPU Teaching Scheme) using Gemini Vision AI
    and extracts course codes, names, and weekly Theory/Tutorial/Practical hours.
    """
    if not gemini_api_key or not gemini_api_key.strip():
        raise ValueError("Gemini API Key is required to read the curriculum image.")

    img = Image.open(io.BytesIO(image_bytes)).convert("RGB")

    prompt = """You are an academic data extraction engine for DES Pune University.
Read this Curriculum Structure / Teaching Scheme image carefully.

Extract metadata and EVERY course row from the table.
For Teaching Scheme (Hours / Week):
- If a cell has "-" or is blank, use 0.
- For courses marked "OR" (electives under the same Sr. No.), group them and set Is Elective to true with a short slash-separated label (e.g., "Math / PP" or "Cloud / Data Sci.").

Return ONLY valid JSON matching this exact schema:
{
  "program": "MCA",
  "class_year": "First Year",
  "semester": "I",
  "academic_year": "2026-27",
  "courses": [
    {
      "Code": "SMCA511",
      "Course Name": "Programming Concepts using C",
      "Short Label": "Prog. C",
      "Category": "MJC",
      "Theory Hrs": 3,
      "Tutorial Hrs": 0,
      "Practical Hrs": 4,
      "Is Elective": false,
      "Credits": 5
    }
  ]
}
"""

    from google import genai

    client = genai.Client(api_key=gemini_api_key.strip())
    models_to_try = ["gemini-3.5-flash-lite", "gemini-2.5-flash"]
    raw_response_text = ""
    last_error = None

    for model_name in models_to_try:
        for attempt in range(3):
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=[prompt, img],
                )
                raw_response_text = response.text or ""
                last_error = None
                break
            except Exception as err:
                last_error = err
                err_str = str(err)
                if any(k in err_str for k in ("503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED")):
                    time.sleep(2 * (attempt + 1))
                    continue
                break
        if raw_response_text:
            break

    if not raw_response_text and last_error:
        raise last_error

    return _extract_json(raw_response_text)


# ----------------------------------------------------
# 3. CONFLICT-FREE MULTI-COURSE SCHEDULER
# ----------------------------------------------------
def generate_multi_course_timetables(
    courses_df: pd.DataFrame,
    days: Optional[List[str]] = None,
    batches: Optional[List[str]] = None,
    theory_rooms: Optional[List[str]] = None,
    lab_rooms: Optional[List[str]] = None,
    academic_year: str = "2026-27",
    use_existing_bookings: bool = True,
    db_path: str = DEFAULT_DB_PATH,
) -> Tuple[Dict[str, pd.DataFrame], List[Dict[str, Any]], List[str]]:
    """
    Generates conflict-free Monday-Saturday timetables for one or multiple programs/divisions.
    Expects a 'Program / Div' column (defaults to 'MCA Sem-I' if missing).

    Returns:
      - timetables_by_program: {program_div: formatted_df}
      - pending_bookings: list of slot dicts ready to save via save_bookings_to_sqlite()
      - unplaced_warnings: list of human-readable messages for any hours that couldn't fit
    """
    if days is None:
        days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
    if not batches:
        batches = ["B1", "B2", "B3"]
    if not theory_rooms:
        theory_rooms = ["501", "402"]
    if not lab_rooms:
        lab_rooms = ["206", "204", "301"]

    df_work = courses_df.copy()
    if "Program / Div" not in df_work.columns:
        df_work["Program / Div"] = "MCA / A Sem-I"

    if use_existing_bookings:
        busy_rooms, busy_labs, busy_classes = load_existing_bookings(db_path)
    else:
        busy_rooms, busy_labs, busy_classes = set(), set(), set()

    pending_bookings: List[Dict[str, Any]] = []
    unplaced_warnings: List[str] = []
    timetables_by_program: Dict[str, pd.DataFrame] = {}

    programs = [str(p).strip() for p in df_work["Program / Div"].dropna().unique() if str(p).strip()]

    lab_pairs = [(0, 1), (6, 7), (3, 4)]
    theory_slot_order = [3, 4, 5, 6, 7, 0, 1]

    for prog in programs:
        prog_courses = df_work[df_work["Program / Div"].astype(str).str.strip() == prog]
        grid = {day: ["" for _ in TIME_SLOTS] for day in days}
        for day in days:
            grid[day][2] = "Break"

        lab_courses = []
        theory_sessions = []

        for _, row in prog_courses.iterrows():
            label = str(row.get("Short Label") or row.get("Course Name") or "Course").strip()
            theory_hrs = int(row.get("Theory Hrs", 0) or 0)
            tut_hrs = int(row.get("Tutorial Hrs", 0) or 0)
            prac_hrs = int(row.get("Practical Hrs", 0) or 0)
            is_elec = bool(row.get("Is Elective", False))

            # Collect 2-hour lab blocks
            for _ in range(prac_hrs // 2):
                lab_courses.append(label)
            if prac_hrs % 2 == 1:
                theory_sessions.append((f"{label} (Lab 1 hr)", False, label))

            # Collect 1-hour theory & tutorial sessions
            if is_elec and "/" in label:
                parts = [p.strip() for p in label.split("/") if p.strip()]
                for _ in range(theory_hrs + tut_hrs):
                    theory_sessions.append((label, True, " / ".join(parts[:2])))
            else:
                for _ in range(theory_hrs + tut_hrs):
                    theory_sessions.append((label, False, label))

        # Build parallel lab batch tuples
        lab_blocks = []
        i = 0
        while i < len(lab_courses):
            c1 = lab_courses[i]
            if i + 1 < len(lab_courses) and len(batches) >= 3:
                c2 = lab_courses[i + 1]
                lab_blocks.append((c1, c2, f"{c1} ({batches[0]}/{batches[1]})", f"{c2} ({batches[2]})"))
                i += 2
            else:
                lab_blocks.append((c1, None, f"{c1} ({'/'.join(batches[:2])})", None))
                i += 1

        # 1. Place 2-hour lab blocks without lab or class conflicts
        for block in lab_blocks:
            c1, c2, lbl1, lbl2 = block
            placed = False
            for day in days:
                for s1, s2 in lab_pairs:
                    t1, t2 = TIME_SLOTS[s1], TIME_SLOTS[s2]
                    if grid[day][s1] != "" or grid[day][s2] != "":
                        continue
                    if (day, t1, prog) in busy_classes or (day, t2, prog) in busy_classes:
                        continue

                    # Find free lab(s) for both consecutive hours
                    free_labs = [
                        lr for lr in lab_rooms
                        if (day, t1, lr) not in busy_labs and (day, t2, lr) not in busy_labs
                    ]
                    needed = 2 if c2 else 1
                    if len(free_labs) >= needed:
                        r1 = free_labs[0]
                        if c2:
                            r2 = free_labs[1]
                            cell_text = f"{lbl1} {r1} / {lbl2} {r2}"
                        else:
                            cell_text = f"{lbl1} {r1}"

                        grid[day][s1] = cell_text
                        grid[day][s2] = cell_text

                        busy_classes.add((day, t1, prog))
                        busy_classes.add((day, t2, prog))
                        busy_labs.add((day, t1, r1))
                        busy_labs.add((day, t2, r1))

                        for t_val in (t1, t2):
                            pending_bookings.append({
                                "academic_year": academic_year,
                                "program_div": prog,
                                "day": day,
                                "time_slot": t_val,
                                "room_or_lab": r1,
                                "slot_type": "Lab",
                                "subject": c1,
                            })
                        if c2:
                            busy_labs.add((day, t1, r2))
                            busy_labs.add((day, t2, r2))
                            for t_val in (t1, t2):
                                pending_bookings.append({
                                    "academic_year": academic_year,
                                    "program_div": prog,
                                    "day": day,
                                    "time_slot": t_val,
                                    "room_or_lab": r2,
                                    "slot_type": "Lab",
                                    "subject": c2,
                                })
                        placed = True
                        break
                if placed:
                    break
            if not placed:
                unplaced_warnings.append(f"[{prog}] Could not place 2-hr Lab block: {lbl1}" + (f" / {lbl2}" if lbl2 else ""))

        # 2. Place 1-hour theory/tutorial sessions without room or class conflicts
        remaining = list(theory_sessions)
        for slot_idx in theory_slot_order:
            t_val = TIME_SLOTS[slot_idx]
            for day in days:
                if not remaining:
                    break
                if grid[day][slot_idx] != "":
                    continue
                if (day, t_val, prog) in busy_classes:
                    continue

                free_rooms = [rm for rm in theory_rooms if (day, t_val, rm) not in busy_rooms]
                if not free_rooms:
                    continue

                # Prefer a subject not already scheduled on the same day
                pick_idx = 0
                for idx, (cand_lbl, _, _) in enumerate(remaining):
                    if all(cand_lbl not in cell for cell in grid[day]):
                        pick_idx = idx
                        break

                lbl, is_elec, raw_name = remaining[pick_idx]
                if is_elec and "/" in raw_name:
                    parts = [p.strip() for p in raw_name.split("/") if p.strip()]
                    if len(free_rooms) >= 2:
                        r1, r2 = free_rooms[0], free_rooms[1]
                        grid[day][slot_idx] = f"{parts[0]} {r1} / {parts[1]} {r2}"
                        busy_rooms.add((day, t_val, r1))
                        busy_rooms.add((day, t_val, r2))
                        busy_classes.add((day, t_val, prog))
                        pending_bookings.append({
                            "academic_year": academic_year, "program_div": prog,
                            "day": day, "time_slot": t_val, "room_or_lab": r1,
                            "slot_type": "Theory", "subject": parts[0],
                        })
                        pending_bookings.append({
                            "academic_year": academic_year, "program_div": prog,
                            "day": day, "time_slot": t_val, "room_or_lab": r2,
                            "slot_type": "Theory", "subject": parts[1],
                        })
                        remaining.pop(pick_idx)
                    else:
                        continue
                else:
                    rm = free_rooms[0]
                    grid[day][slot_idx] = f"{lbl} ({rm})"
                    busy_rooms.add((day, t_val, rm))
                    busy_classes.add((day, t_val, prog))
                    pending_bookings.append({
                        "academic_year": academic_year, "program_div": prog,
                        "day": day, "time_slot": t_val, "room_or_lab": rm,
                        "slot_type": "Theory", "subject": lbl,
                    })
                    remaining.pop(pick_idx)

        for lbl, _, _ in remaining:
            unplaced_warnings.append(f"[{prog}] Could not place 1-hr Theory/Tut: {lbl}")

        df_prog = pd.DataFrame({"Period No.": PERIOD_NUMS, "Time": TIME_SLOTS})
        for day in days:
            df_prog[day] = grid[day]
        timetables_by_program[prog] = df_prog

    return timetables_by_program, pending_bookings, unplaced_warnings


def generate_weekly_timetable(
    courses_df: pd.DataFrame,
    days: Optional[List[str]] = None,
    batches: Optional[List[str]] = None,
    theory_rooms: Optional[List[str]] = None,
    lab_rooms: Optional[List[str]] = None,
    program_div: str = "MCA / A Sem-I",
    academic_year: str = "2026-27",
    use_existing_bookings: bool = True,
) -> pd.DataFrame:
    """Backward-compatible wrapper for single-course generation."""
    df_copy = courses_df.copy()
    if "Program / Div" not in df_copy.columns:
        df_copy["Program / Div"] = program_div
    tt_map, _, _ = generate_multi_course_timetables(
        courses_df=df_copy,
        days=days,
        batches=batches,
        theory_rooms=theory_rooms,
        lab_rooms=lab_rooms,
        academic_year=academic_year,
        use_existing_bookings=use_existing_bookings,
    )
    return next(iter(tt_map.values()))


# ----------------------------------------------------
# 4. DESPU ACAD/DI/19 EXCEL EXPORTERS
# ----------------------------------------------------
def _write_despu_sheet(
    ws,
    tt_df: pd.DataFrame,
    academic_year: str,
    program_div: str,
    classroom_lab: str,
    wef_date: str,
) -> None:
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    bold = Font(bold=True, size=10)
    header_font = Font(bold=True, size=12)
    break_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    head_fill = PatternFill(start_color="DCE9E1", end_color="DCE9E1", fill_type="solid")

    ws.merge_cells("A1:B1")
    ws["A1"] = f"Academic Year: {academic_year}"
    ws.merge_cells("C1:F1")
    ws["C1"] = "DES Pune University, Pune"
    ws.merge_cells("G1:H1")
    ws["G1"] = "D. I. No.: ACAD/DI/19"

    ws.merge_cells("A2:B2")
    ws["A2"] = f"Class & Div.: {program_div}"
    ws.merge_cells("C2:F2")
    ws["C2"] = "School of Science and Mathematics"
    ws.merge_cells("G2:H2")
    ws["G2"] = "Issue No. 01 Dtd. 15-12-2025"

    ws.merge_cells("A3:B3")
    ws["A3"] = f"w.e.f. {wef_date}"
    ws.merge_cells("C3:F3")
    ws["C3"] = "Class Time Table"
    ws.merge_cells("G3:H3")
    ws["G3"] = f"Classroom / Lab: {classroom_lab}"

    for r in range(1, 4):
        for c in range(1, 9):
            cell = ws.cell(row=r, column=c)
            cell.border = border
            cell.font = header_font if (r == 1 and c in range(3, 7)) else bold
            cell.alignment = center if c in range(3, 7) else left

    headers = list(tt_df.columns)
    for col_idx, col_name in enumerate(headers, start=1):
        cell = ws.cell(row=5, column=col_idx, value=col_name)
        cell.font = bold
        cell.fill = head_fill
        cell.alignment = center
        cell.border = border

    start_row = 6
    rows_list = list(tt_df.itertuples(index=False))
    for r_offset, row_vals in enumerate(rows_list):
        excel_r = start_row + r_offset
        is_break = str(row_vals[2]).strip().lower() == "break"

        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=excel_r, column=c_idx, value=val)
            cell.border = border
            cell.alignment = center
            if is_break:
                cell.font = bold
                cell.fill = break_fill

        if is_break:
            ws.merge_cells(start_row=excel_r, start_column=3, end_row=excel_r, end_column=len(headers))
            ws.cell(row=excel_r, column=3, value="Break").alignment = center

    # Vertically merge consecutive 2-hour practical cells in the same day column
    num_rows = len(rows_list)
    for c_idx in range(3, len(headers) + 1):  # Skip Period No. (1) and Time (2)
        r = 0
        while r < num_rows:
            val = str(rows_list[r][c_idx - 1] or "").strip()
            if val and val.lower() != "break":
                end_r = r
                while (
                    end_r + 1 < num_rows
                    and str(rows_list[end_r + 1][c_idx - 1] or "").strip() == val
                ):
                    end_r += 1
                if end_r > r:
                    ws.merge_cells(
                        start_row=start_row + r,
                        start_column=c_idx,
                        end_row=start_row + end_r,
                        end_column=c_idx,
                    )
                    merged_cell = ws.cell(row=start_row + r, column=c_idx)
                    merged_cell.alignment = center
                r = end_r + 1
            else:
                r += 1

    widths = [11, 20, 26, 26, 26, 26, 26, 26]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + i)].width = w
    for r in range(6, 6 + num_rows):
        ws.row_dimensions[r].height = 38


def export_despu_timetable_excel(
    tt_df: pd.DataFrame,
    academic_year: str = "2026-27",
    program_div: str = "MCA / A Sem-I",
    classroom_lab: str = "New Bld 501 / 206 / 204 / 301",
    wef_date: str = "01.07.2026",
) -> bytes:
    """Exports a single timetable DataFrame into a DESPU ACAD/DI/19 formatted Excel workbook."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Class Time Table"
    _write_despu_sheet(ws, tt_df, academic_year, program_div, classroom_lab, wef_date)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def export_multi_course_excel(
    timetables_by_program: Dict[str, pd.DataFrame],
    pending_bookings: Optional[List[Dict[str, Any]]] = None,
    academic_year: str = "2026-27",
    classroom_lab: str = "New Bld Rooms / Labs",
    wef_date: str = "01.07.2026",
) -> bytes:
    """Exports multiple course timetables into one workbook (1 tab per course + Master Occupancy)."""
    wb = Workbook()
    first = True
    for prog_name, tt_df in timetables_by_program.items():
        safe_title = re.sub(r"[\[\]:*?/\\]", "_", prog_name)[:31] or "Course"
        ws = wb.active if first else wb.create_sheet(title=safe_title)
        ws.title = safe_title
        first = False
        _write_despu_sheet(ws, tt_df, academic_year, prog_name, classroom_lab, wef_date)

    if pending_bookings:
        ws_m = wb.create_sheet(title="Master_Occupancy")
        cols = ["academic_year", "program_div", "day", "time_slot", "room_or_lab", "slot_type", "subject"]
        ws_m.append(["Academic Year", "Program / Div", "Day", "Time Slot", "Room / Lab", "Type", "Subject"])
        for b in pending_bookings:
            ws_m.append([b.get(c, "") for c in cols])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()