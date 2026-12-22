import io
import json
import re
import time
from typing import Any, Dict, List
import pandas as pd
from PIL import Image
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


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
        for _ in range(2):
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
                if "503" in str(err) or "UNAVAILABLE" in str(err):
                    time.sleep(2)
                    continue
                break
        if raw_response_text:
            break

    if not raw_response_text and last_error:
        raise last_error

    return _extract_json(raw_response_text)


def generate_weekly_timetable(
    courses_df: pd.DataFrame,
    days: List[str] = None,
    batches: List[str] = None,
    theory_rooms: List[str] = None,
    lab_rooms: List[str] = None,
) -> pd.DataFrame:
    """
    Generates a DESPU ACAD/DI/19-style Monday–Saturday timetable:
    - Practical hours -> 2-hour consecutive lab blocks across batches & labs.
    - Theory & Tutorial hours -> 1-hour slots spread evenly across days.
    - Electives -> parallel room notation (e.g., Math 402 / PP 501).
    - Break fixed at 10:30 am - 11:30 am.
    """
    if days is None:
        days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
    if batches is None or not batches:
        batches = ["B1", "B2", "B3"]
    if theory_rooms is None or not theory_rooms:
        theory_rooms = ["501", "402"]
    if lab_rooms is None or not lab_rooms:
        lab_rooms = ["206", "204", "301"]

    time_slots = [
        "8.30 am - 9.30 am",
        "9.30 am - 10.30 am",
        "10:30 am - 11:30 am",
        "11.30 am - 12.30 pm",
        "12.30 pm - 1.30 pm",
        "1.30 pm - 2.30 pm",
        "2.30 pm - 3.30 pm",
        "3.30 pm - 4.30 pm",
    ]

    grid = {day: ["" for _ in time_slots] for day in days}
    for day in days:
        grid[day][2] = "Break"

    lab_courses = []
    theory_sessions = []

    for _, row in courses_df.iterrows():
        label = str(row.get("Short Label") or row.get("Course Name") or "Course").strip()
        theory_hrs = int(row.get("Theory Hrs", 0) or 0)
        tut_hrs = int(row.get("Tutorial Hrs", 0) or 0)
        prac_hrs = int(row.get("Practical Hrs", 0) or 0)
        is_elec = bool(row.get("Is Elective", False))

        for _ in range(prac_hrs // 2):
            lab_courses.append(label)
        if prac_hrs % 2 == 1:
            theory_sessions.append(f"{label} (Lab 1 hr)")

        if is_elec and "/" in label:
            parts = [p.strip() for p in label.split("/") if p.strip()]
            formatted_elec = " / ".join(
                f"{p} {theory_rooms[i % len(theory_rooms)]}" for i, p in enumerate(parts[:2])
            )
            for _ in range(theory_hrs + tut_hrs):
                theory_sessions.append(formatted_elec)
        else:
            for _ in range(theory_hrs + tut_hrs):
                theory_sessions.append(label)

    lab_blocks = []
    i = 0
    while i < len(lab_courses):
        c1 = lab_courses[i]
        r1 = lab_rooms[0]
        r2 = lab_rooms[1 % len(lab_rooms)]
        if i + 1 < len(lab_courses) and len(batches) >= 3:
            c2 = lab_courses[i + 1]
            b1, b2, b3 = batches[0], batches[1], batches[2]
            lab_blocks.append(f"{c1} ({b1}) & {c1} ({b2}) {r1} / {c2} ({b3}) {r2}")
            i += 2
        else:
            lab_blocks.append(f"{c1} ({'/'.join(batches[:2])}) {r1}")
            i += 1

    lab_pairs = [(0, 1), (6, 7), (3, 4)]
    placed = 0
    for day in days:
        for s1, s2 in lab_pairs:
            if placed >= len(lab_blocks):
                break
            if grid[day][s1] == "" and grid[day][s2] == "":
                grid[day][s1] = lab_blocks[placed]
                grid[day][s2] = lab_blocks[placed]
                placed += 1
                break

    theory_slots = [3, 4, 5, 6, 7, 0, 1]
    remaining = list(theory_sessions)
    for slot_idx in theory_slots:
        for day in days:
            if not remaining:
                break
            if grid[day][slot_idx] == "":
                pick = 0
                for idx, cand in enumerate(remaining):
                    if cand not in grid[day]:
                        pick = idx
                        break
                grid[day][slot_idx] = remaining.pop(pick)

    df = pd.DataFrame({"Period No.": [1, 2, "-", 3, 4, 5, 6, 7], "Time": time_slots})
    for day in days:
        df[day] = grid[day]
    return df


def export_despu_timetable_excel(
    tt_df: pd.DataFrame,
    academic_year: str = "2026-27",
    program_div: str = "MCA / A Sem-I",
    classroom_lab: str = "New Bld 501 / 206 / 204 / 301",
    wef_date: str = "01.07.2026",
) -> bytes:
    """Exports the timetable DataFrame into a DESPU ACAD/DI/19 formatted Excel workbook."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Class Time Table"

    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    bold = Font(bold=True, size=10)
    header_font = Font(bold=True, size=12)
    break_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    head_fill = PatternFill(start_color="DCE9E1", end_color="DCE9E1", fill_type="solid")
    lab_fill = PatternFill(start_color="EEF6FF", end_color="EEF6FF", fill_type="solid")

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

    # Vertically merge consecutive identical 2-hour lab blocks (Day columns = 3..len(headers))
    for col_idx in range(3, len(headers) + 1):
        r = start_row
        end_row = start_row + len(rows_list) - 1
        while r < end_row:
            val_curr = str(ws.cell(row=r, column=col_idx).value or "").strip()
            val_next = str(ws.cell(row=r + 1, column=col_idx).value or "").strip()
            if val_curr and val_curr.lower() != "break" and val_curr == val_next:
                ws.merge_cells(start_row=r, start_column=col_idx, end_row=r + 1, end_column=col_idx)
                top_cell = ws.cell(row=r, column=col_idx)
                top_cell.alignment = center
                top_cell.fill = lab_fill
                r += 2
            else:
                r += 1

    # Wider columns and taller rows so nothing gets clipped
    widths = [11, 20, 30, 30, 30, 30, 30, 30]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + i)].width = w
    for r in range(6, 14):
        ws.row_dimensions[r].height = 48

    # Print cleanly on 1 Landscape A4 page
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()