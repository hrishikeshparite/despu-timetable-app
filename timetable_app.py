import os
import pandas as pd
import streamlit as st
import timetable_generator as tg

st.set_page_config(
    page_title="DESPU Timetable Portal",
    page_icon="📅",
    layout="wide",
)

SAVED_TIMETABLE_PATH = "published_timetable.xlsx"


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
    for key in ["authenticated", "username", "assigned_course", "courses_df", "draft_timetable"]:
        st.session_state.pop(key, None)
    st.session_state["authenticated"] = False
    st.rerun()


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
            "Upload a **Curriculum Structure / Teaching Scheme image** (to auto-extract with Gemini Vision) "
            "or an **Excel/CSV file** of courses, then generate and publish a DESPU ACAD/DI/19 timetable."
        )

        with st.expander("🏫 Timetable Header & Room Settings", expanded=True):
            c1, c2, c3, c4 = st.columns(4)
            with c1:
                academic_year = st.text_input("Academic Year", value="2026-27", key="ay_input")
            with c2:
                program_div = st.text_input("Class & Div.", value="MCA / A Sem-I", key="div_input")
            with c3:
                wef_date = st.text_input("w.e.f. Date", value="01.07.2026", key="wef_input")
            with c4:
                classroom_lab = st.text_input(
                    "Classroom / Lab Label",
                    value="New Bld 501 / 206 / 204 / 301",
                    key="room_label_input",
                )

            r1, r2, r3 = st.columns(3)
            with r1:
                batches_str = st.text_input(
                    "Batches (comma-separated)", value="B1, B2, B3", key="batches_input"
                )
            with r2:
                theory_rooms_str = st.text_input(
                    "Theory Rooms", value="501, 402", key="theory_rooms_input"
                )
            with r3:
                lab_rooms_str = st.text_input(
                    "Lab Rooms", value="206, 204, 301", key="lab_rooms_input"
                )

            days = st.multiselect(
                "Working Days",
                ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"],
                default=["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"],
                key="days_multiselect",
            )

        st.divider()

        uploaded_file = st.file_uploader(
            "Upload Curriculum / Teaching Scheme (PNG, JPG, CSV, or XLSX)",
            type=["png", "jpg", "jpeg", "csv", "xlsx"],
            key="curriculum_uploader",
        )

        if uploaded_file is not None:
            ext = uploaded_file.name.split(".")[-1].lower()
            if ext in ["png", "jpg", "jpeg"]:
                st.image(uploaded_file, caption="Uploaded Curriculum Image", width=450)
                if st.button(
                    "🔍 Extract Courses with Gemini Vision",
                    type="primary",
                    key="extract_btn",
                ):
                    api_key = st.secrets.get("GEMINI_API_KEY", "")
                    if not api_key or api_key == "your-gemini-api-key-here":
                        st.error("Please add your real GEMINI_API_KEY in `.streamlit/secrets.toml`.")
                    else:
                        with st.spinner("Reading curriculum image with Gemini Vision..."):
                            try:
                                extracted = tg.extract_curriculum_from_image(
                                    uploaded_file.getvalue(), api_key
                                )
                                courses = extracted.get("courses", [])
                                st.session_state["courses_df"] = pd.DataFrame(courses)
                                st.success(
                                    f"Extracted {len(courses)} courses! Review/edit below before generating."
                                )
                            except Exception as e:
                                st.error(f"Extraction failed: {e}")
            else:
                if st.button("📂 Load Courses from File", type="primary", key="load_file_btn"):
                    try:
                        df_in = (
                            pd.read_csv(uploaded_file)
                            if ext == "csv"
                            else pd.read_excel(uploaded_file)
                        )
                        st.session_state["courses_df"] = df_in
                        st.success(f"Loaded {len(df_in)} rows from {uploaded_file.name}.")
                    except Exception as e:
                        st.error(f"Could not read file: {e}")

        if "courses_df" in st.session_state and not st.session_state["courses_df"].empty:
            st.subheader("1️⃣ Review / Edit Extracted Courses")
            edited_courses = st.data_editor(
                st.session_state["courses_df"],
                num_rows="dynamic",
                use_container_width=True,
                key="courses_editor",
            )
            st.session_state["courses_df"] = edited_courses

            if st.button("⚡ Generate Weekly Timetable", type="primary", key="generate_btn"):
                with st.spinner("Building conflict-free timetable..."):
                    try:
                        batches = [b.strip() for b in batches_str.split(",") if b.strip()]
                        theory_rooms = [r.strip() for r in theory_rooms_str.split(",") if r.strip()]
                        lab_rooms = [r.strip() for r in lab_rooms_str.split(",") if r.strip()]

                        tt_df = tg.generate_weekly_timetable(
                            courses_df=edited_courses,
                            days=days,
                            batches=batches,
                            theory_rooms=theory_rooms,
                            lab_rooms=lab_rooms,
                        )
                        st.session_state["draft_timetable"] = tt_df
                        st.success("Timetable generated!")
                    except Exception as e:
                        st.error(f"Generation error: {e}")

        if "draft_timetable" in st.session_state:
            st.subheader("2️⃣ Preview Generated Timetable")
            df_draft = st.session_state["draft_timetable"]
            st.dataframe(df_draft, use_container_width=True)

            excel_bytes = tg.export_despu_timetable_excel(
                tt_df=df_draft,
                academic_year=academic_year,
                program_div=program_div,
                classroom_lab=classroom_lab,
                wef_date=wef_date,
            )

            col_pub, col_dl = st.columns(2)
            with col_pub:
                if st.button(
                    "✅ Publish to All Faculty",
                    type="primary",
                    use_container_width=True,
                    key="publish_btn",
                ):
                    df_draft.to_excel(SAVED_TIMETABLE_PATH, index=False)
                    st.success(
                        "Published! All faculty can now view it in the Published Timetable tab."
                    )
            with col_dl:
                st.download_button(
                    label="📥 Download DESPU ACAD/DI/19 Excel (.xlsx)",
                    data=excel_bytes,
                    file_name=f"{program_div.replace('/', '_').replace(' ', '_')}_Timetable.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="download_draft_btn",
                )

    with tab_view:
        st.subheader("Published Timetable")
        if os.path.exists(SAVED_TIMETABLE_PATH):
            df_pub = pd.read_excel(SAVED_TIMETABLE_PATH)

            default_filter = st.session_state.get("assigned_course", "")
            search = st.text_input(
                "Filter by subject / faculty / room (optional)",
                value=default_filter,
                key="pub_search_input",
            )
            if search:
                mask = df_pub.apply(
                    lambda row: row.astype(str).str.contains(search, case=False).any(), axis=1
                )
                df_display = df_pub[mask]
            else:
                df_display = df_pub

            st.dataframe(df_display, use_container_width=True)

            excel_pub_bytes = tg.export_despu_timetable_excel(tt_df=df_pub)
            st.download_button(
                label="📥 Download Published Timetable (.xlsx)",
                data=excel_pub_bytes,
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