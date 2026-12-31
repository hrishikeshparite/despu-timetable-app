import os
import re
import pandas as pd
import streamlit as st
import timetable_generator as tg

st.set_page_config(
    page_title="DESPU Timetable Portal",
    page_icon="📅",
    layout="wide",
)

SAVED_TIMETABLE_PATH = "published_timetable.xlsx"

CLASSROOM_OPTIONS = [
    "101", "102", "103", "104", "105", "106",
    "201", "202", "203", "204", "205", "206",
    "301", "302", "303", "304", "305", "306",
    "401", "402", "403", "404", "405", "406",
    "501", "502", "503", "504", "505", "506",
]

LAB_OPTIONS = [
    "202", "203", "204", "205", "206",
    "301", "302", "303", "304",
]


def _init_session_state() -> None:
    """Ensure required session keys always exist with safe defaults."""
    defaults = {
        "authenticated": False,
        "username": "",
        "assigned_course": "",
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def _logout() -> None:
    """Safely log out without clearing Streamlit's internal widget keys."""
    for key in [
        "authenticated",
        "username",
        "assigned_course",
        "courses_df",
        "generated_tt_map",
        "pending_tt_bookings",
        "tt_unplaced_warnings",
    ]:
        st.session_state.pop(key, None)
    st.session_state["authenticated"] = False
    st.rerun()


def render_merged_timetable_html(df: pd.DataFrame) -> None:
    """Renders the timetable DataFrame as an HTML table with vertically merged 2-hour practicals."""
    cols = list(df.columns)
    day_cols = cols[2:]  # Skip 'Period No.' and 'Time'
    n_rows = len(df)

    # Pre-calculate vertical rowspans for consecutive identical day cells
    skip = set()
    spans = {}
    for c_name in day_cols:
        r = 0
        while r < n_rows:
            val = str(df.iloc[r][c_name] if pd.notna(df.iloc[r][c_name]) else "").strip()
            if val and val.lower() != "break":
                end_r = r
                while (
                    end_r + 1 < n_rows
                    and str(df.iloc[end_r + 1][c_name] if pd.notna(df.iloc[end_r + 1][c_name]) else "").strip() == val
                ):
                    end_r += 1
                if end_r > r:
                    spans[(r, c_name)] = end_r - r + 1
                    for k in range(r + 1, end_r + 1):
                        skip.add((k, c_name))
                r = end_r + 1
            else:
                r += 1

    html = [
        '<div style="overflow-x:auto; margin-bottom:16px;">',
        '<table style="width:100%; border-collapse:collapse; font-size:13px; text-align:center; background:#ffffff; color:#0f172a;">',
        '<thead><tr>',
    ]
    for col in cols:
        html.append(
            f'<th style="border:1px solid #cbd5e1; background:#dce9e1; padding:8px; font-weight:700;">{col}</th>'
        )
    html.append('</tr></thead><tbody>')

    for r in range(n_rows):
        html.append('<tr>')
        period_val = df.iloc[r][cols[0]]
        time_val = df.iloc[r][cols[1]]
        is_break = str(df.iloc[r][day_cols[0]]).strip().lower() == "break"

        html.append(f'<td style="border:1px solid #cbd5e1; padding:8px; font-weight:600;">{period_val}</td>')
        html.append(f'<td style="border:1px solid #cbd5e1; padding:8px; white-space:nowrap;">{time_val}</td>')

        if is_break:
            html.append(
                f'<td colspan="{len(day_cols)}" style="border:1px solid #cbd5e1; padding:8px; '
                f'background:#f1f5f9; font-weight:700; letter-spacing:0.06em;">BREAK</td>'
            )
        else:
            for c_name in day_cols:
                if (r, c_name) in skip:
                    continue
                val = str(df.iloc[r][c_name] if pd.notna(df.iloc[r][c_name]) else "").strip()
                rowspan = spans.get((r, c_name), 1)
                rs_attr = f' rowspan="{rowspan}"' if rowspan > 1 else ""
                bg = "background:#f0fdf4;" if rowspan > 1 else ""
                html.append(
                    f'<td{rs_attr} style="border:1px solid #cbd5e1; padding:8px; vertical-align:middle; {bg}">{val}</td>'
                )
        html.append('</tr>')

    html.append('</tbody></table></div>')
    st.markdown("".join(html), unsafe_allow_html=True)


def render_login() -> None:
    st.title("📅 DESPU Timetable Portal")
    st.caption("Faculty Sign In")

    with st.form("login_form", clear_on_submit=False):
        username = st.text_input("Username", key="login_user").strip()
        password = st.text_input("Password", type="password", key="login_pass")
        submit = st.form_submit_button("Login", type="primary")

    if submit:
        faculty_cfg = st.secrets.get("faculty", {})
        if username in faculty_cfg and password == faculty_cfg[username].get("password"):
            st.session_state["authenticated"] = True
            st.session_state["username"] = username
            st.session_state["assigned_course"] = faculty_cfg[username].get("course", "")
            st.rerun()
        else:
            st.error("Invalid username or password.")


def render_dashboard() -> None:
    with st.sidebar:
        st.write(f"Logged in as: **{st.session_state['username']}**")
        if st.session_state.get("assigned_course"):
            st.caption(f"Course: **{st.session_state['assigned_course']}**")
        st.divider()
        if st.button("Logout", use_container_width=True, key="sidebar_logout_btn"):
            _logout()

    st.title("📅 DESPU Timetable Portal")

    tab_gen, tab_view = st.tabs(["⚙️ Generate Timetable", "📋 Published Timetable"])

    with tab_gen:
        st.markdown(
            "Upload **one or multiple Curriculum Structure / Teaching Scheme images** "
            "(to auto-extract with Gemini Vision) or an **Excel/CSV file** of courses, "
            "then generate, lock, and publish conflict-free **DESPU ACAD/DI/19** timetables."
        )

        # Show currently locked slots status
        existing_bookings_df = tg.get_all_bookings_df()
        locked_count = len(existing_bookings_df)
        locked_progs = (
            sorted(existing_bookings_df["Program / Div"].unique().tolist())
            if not existing_bookings_df.empty
            else []
        )
        if locked_count > 0:
            st.info(
                f"📌 **{locked_count} room/lab slots currently locked** across **{len(locked_progs)} course(s)**: "
                + ", ".join(locked_progs)
                + ". New timetables will automatically avoid these rooms & labs."
            )
        else:
            st.caption("No room/lab slots are currently locked in `timetable_bookings.db`.")

        with st.expander("🏫 Timetable Header & Shared Room/Lab Settings", expanded=True):
            c1, c2, c3 = st.columns(3)
            with c1:
                academic_year = st.text_input("Academic Year", value="2026-27", key="ay_input")
            with c2:
                default_div = st.text_input("Default Class & Div. (for CSV/Excel)", value="MCA / A Sem-I", key="div_input")
            with c3:
                wef_date = st.text_input("w.e.f. Date", value="01.07.2026", key="wef_input")

            r1, r2, r3 = st.columns(3)
            with r1:
                batches_str = st.text_input(
                    "Batches (comma-separated)", value="B1, B2, B3", key="batches_input"
                )
            with r2:
                theory_rooms = st.multiselect(
                    "Theory Rooms (select one or more)",
                    options=CLASSROOM_OPTIONS,
                    default=["501", "502", "401", "402"],
                    key="theory_rooms_multiselect",
                )
            with r3:
                lab_rooms = st.multiselect(
                    "Lab Rooms (select one or more)",
                    options=LAB_OPTIONS,
                    default=["206", "204", "301", "302"],
                    key="lab_rooms_multiselect",
                )

            # Auto-build Classroom / Lab Header Text from dropdown selections
            rooms_part = " / ".join(theory_rooms) if theory_rooms else "-"
            labs_part = " / ".join(lab_rooms) if lab_rooms else "-"
            auto_header_label = f"New Bld {rooms_part} / Labs {labs_part}"

            classroom_lab = st.text_input(
                "Classroom / Lab Label (Auto-updated Header Text)",
                value=auto_header_label,
                disabled=True,
                help="Updates automatically whenever you change Theory Rooms or Lab Rooms above.",
            )

            days = st.multiselect(
                "Working Days",
                ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"],
                default=["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"],
                key="days_multiselect",
            )

        st.divider()

        st.subheader("1️⃣ Upload Curriculum / Teaching Scheme (Batch Images or Excel/CSV)")
        uploaded_files = st.file_uploader(
            "Upload 1 or more Curriculum Images (PNG, JPG) or Excel/CSV files:",
            type=["png", "jpg", "jpeg", "csv", "xlsx"],
            accept_multiple_files=True,
            key="curriculum_batch_uploader",
        )

        if uploaded_files:
            img_files = [
                f for f in uploaded_files if f.name.split(".")[-1].lower() in ["png", "jpg", "jpeg"]
            ]
            data_files = [
                f for f in uploaded_files if f.name.split(".")[-1].lower() in ["csv", "xlsx"]
            ]

            col_ex1, col_ex2 = st.columns(2)

            if img_files:
                with col_ex1:
                    if st.button(
                        f"🔍 Extract Courses from {len(img_files)} Image(s) with Gemini Vision",
                        type="primary",
                        use_container_width=True,
                        key="extract_batch_btn",
                    ):
                        api_key = st.secrets.get("GEMINI_API_KEY", "")
                        if not api_key or api_key == "your-gemini-api-key-here":
                            st.error("Please add your real GEMINI_API_KEY in `.streamlit/secrets.toml`.")
                        else:
                            all_rows = []
                            errors = []
                            progress = st.progress(0, text="Starting curriculum extraction...")

                            for idx, up_file in enumerate(img_files):
                                progress.progress(
                                    idx / len(img_files),
                                    text=f"Extracting ({idx + 1}/{len(img_files)}): {up_file.name}...",
                                )
                                try:
                                    extracted = tg.extract_curriculum_from_image(
                                        up_file.getvalue(), api_key
                                    )
                                    prog_tag = (
                                        f"{extracted.get('program', 'Course')} "
                                        f"{extracted.get('class_year', '')} Sem-{extracted.get('semester', '')}"
                                    ).strip()
                                    if not prog_tag:
                                        prog_tag = up_file.name.rsplit(".", 1)[0]

                                    for c_row in extracted.get("courses", []):
                                        c_row["Program / Div"] = prog_tag
                                        all_rows.append(c_row)
                                except Exception as e:
                                    errors.append(f"{up_file.name}: {e}")

                            progress.progress(1.0, text="Extraction complete!")

                            if all_rows:
                                st.session_state["courses_df"] = pd.DataFrame(all_rows)
                                st.success(
                                    f"✅ Extracted {len(all_rows)} course rows from {len(img_files) - len(errors)} image(s)!"
                                )
                            if errors:
                                st.warning("Some images could not be extracted:\n- " + "\n- ".join(errors))

            if data_files:
                with col_ex2:
                    if st.button(
                        f"📂 Load Courses from {len(data_files)} Excel/CSV File(s)",
                        type="primary",
                        use_container_width=True,
                        key="load_files_btn",
                    ):
                        frames = []
                        for df_file in data_files:
                            try:
                                ext = df_file.name.split(".")[-1].lower()
                                df_in = (
                                    pd.read_csv(df_file)
                                    if ext == "csv"
                                    else pd.read_excel(df_file)
                                )
                                if "Program / Div" not in df_in.columns:
                                    df_in["Program / Div"] = default_div
                                frames.append(df_in)
                            except Exception as e:
                                st.error(f"Could not read {df_file.name}: {e}")
                        if frames:
                            st.session_state["courses_df"] = pd.concat(frames, ignore_index=True)
                            st.success(f"Loaded {len(st.session_state['courses_df'])} total course rows.")

        if "courses_df" in st.session_state and not st.session_state["courses_df"].empty:
            st.subheader("2️⃣ Review & Edit Extracted Courses")
            edited_courses = st.data_editor(
                st.session_state["courses_df"],
                num_rows="dynamic",
                use_container_width=True,
                key="courses_editor",
            )
            st.session_state["courses_df"] = edited_courses

            use_saved = st.checkbox(
                "Avoid rooms & labs already locked in database (`timetable_bookings.db`)",
                value=True,
                key="solo_use_saved_bookings",
            )

            if st.button(
                "⚡ Generate Conflict-Free Master Timetable",
                type="primary",
                use_container_width=True,
                key="generate_master_btn",
            ):
                with st.spinner("Building conflict-free timetables..."):
                    try:
                        batches = [b.strip() for b in batches_str.split(",") if b.strip()]

                        tt_map, pending_bookings, warnings = tg.generate_multi_course_timetables(
                            courses_df=edited_courses,
                            days=days,
                            batches=batches,
                            theory_rooms=theory_rooms,
                            lab_rooms=lab_rooms,
                            academic_year=academic_year,
                            use_existing_bookings=use_saved,
                        )
                        st.session_state["generated_tt_map"] = tt_map
                        st.session_state["pending_tt_bookings"] = pending_bookings
                        st.session_state["tt_unplaced_warnings"] = warnings
                        st.success(f"Generated conflict-free timetable(s) for {len(tt_map)} program(s)!")
                    except Exception as e:
                        st.error(f"Generation error: {e}")

        if "generated_tt_map" in st.session_state and st.session_state["generated_tt_map"]:
            st.divider()
            st.subheader("3️⃣ Preview Generated Timetables (DESPU — ACAD/DI/19)")

            tt_map = st.session_state["generated_tt_map"]
            pending_bookings = st.session_state.get("pending_tt_bookings", [])
            unplaced = st.session_state.get("tt_unplaced_warnings", [])

            if unplaced:
                st.warning(
                    f"⚠️ {len(unplaced)} session(s) could not be placed (not enough free rooms/labs/slots):\n"
                    + "\n".join(f"- {w}" for w in unplaced)
                )

            tt_tabs = st.tabs(list(tt_map.keys()))
            for tab, (prog_name, df_prog) in zip(tt_tabs, tt_map.items()):
                with tab:
                    render_merged_timetable_html(df_prog)

            excel_bytes = tg.export_multi_course_excel(
                timetables_by_program=tt_map,
                pending_bookings=pending_bookings,
                academic_year=academic_year,
                classroom_lab=classroom_lab,
                wef_date=wef_date,
            )

            col_pub, col_dl, col_lock = st.columns(3)
            with col_pub:
                if st.button(
                    "✅ Publish to All Faculty",
                    use_container_width=True,
                    key="publish_btn",
                ):
                    with pd.ExcelWriter(SAVED_TIMETABLE_PATH, engine="openpyxl") as writer:
                        for prog_name, df_prog in tt_map.items():
                            safe_sheet = re.sub(r"[\[\]:*?/\\]", "_", prog_name)[:31] or "Course"
                            df_prog.to_excel(writer, sheet_name=safe_sheet, index=False)
                    st.success("Published! All faculty can view it in the **Published Timetable** tab.")
            with col_dl:
                st.download_button(
                    label="📥 Download Master Excel (.xlsx)",
                    data=excel_bytes,
                    file_name="DESPU_Master_Timetable_ACAD_DI_19.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="download_master_btn",
                )
            with col_lock:
                if st.button(
                    "🔒 Lock & Save Bookings",
                    type="primary",
                    use_container_width=True,
                    key="lock_bookings_btn",
                ):
                    saved_n = tg.save_bookings_to_sqlite(pending_bookings)
                    st.success(
                        f"✅ Locked {saved_n} room/lab slots! Future batches will avoid these bookings."
                    )
                    st.rerun()

        st.divider()
        with st.expander("🗑️ Manage / Reset Saved Semester Bookings"):
            if not existing_bookings_df.empty:
                st.dataframe(existing_bookings_df, use_container_width=True, hide_index=True)
            else:
                st.caption("No saved bookings yet.")

            d_col1, d_col2 = st.columns(2)
            with d_col1:
                if locked_progs:
                    del_target = st.selectbox(
                        "Select one course to unlock/delete:",
                        locked_progs,
                        key="solo_sel_del_prog",
                    )
                    if st.button("Delete Selected Course", key="solo_btn_del_one_prog"):
                        deleted = tg.delete_program_bookings(del_target)
                        st.success(f"Removed {deleted} locked slots for '{del_target}'.")
                        st.rerun()
            with d_col2:
                confirm_wipe = st.checkbox(
                    "I confirm I want to clear ALL saved timetable bookings",
                    key="solo_chk_confirm_wipe",
                )
                if st.button(
                    "🗑️ Reset All Bookings (New Semester / Year)",
                    disabled=not confirm_wipe,
                    key="solo_btn_wipe_all",
                ):
                    tg.clear_all_bookings()
                    st.success("All saved bookings cleared. Ready for the new semester!")
                    st.rerun()

    with tab_view:
        st.subheader("Published Timetables")
        if os.path.exists(SAVED_TIMETABLE_PATH):
            all_sheets = pd.read_excel(SAVED_TIMETABLE_PATH, sheet_name=None)
            default_filter = st.session_state.get("assigned_course", "")
            search = st.text_input(
                "Filter by subject / faculty / room (optional)",
                value=default_filter,
                key="pub_search_input",
            )

            pub_tabs = st.tabs(list(all_sheets.keys()))
            for tab, (sheet_name, df_pub) in zip(pub_tabs, all_sheets.items()):
                with tab:
                    if search:
                        mask = df_pub.apply(
                            lambda row: row.astype(str).str.contains(search, case=False).any(),
                            axis=1,
                        )
                        df_display = df_pub[mask]
                    else:
                        df_display = df_pub
                    render_merged_timetable_html(df_display)

            with open(SAVED_TIMETABLE_PATH, "rb") as f:
                st.download_button(
                    label="📥 Download Published Timetable (.xlsx)",
                    data=f.read(),
                    file_name="DESPU_Published_Timetable.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="download_pub_btn",
                )
        else:
            st.info(
                "No timetable has been published yet. Go to the **Generate Timetable** tab to create and publish one."
            )


def main() -> None:
    _init_session_state()
    if not st.session_state["authenticated"]:
        render_login()
    else:
        render_dashboard()


if __name__ == "__main__":
    main()