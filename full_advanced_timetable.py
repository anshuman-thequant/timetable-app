# full_advanced_timetable_integrated.py
"""
Full Advanced Timetable Generator (Integrated)
- CSV upload or manual sidebar inputs
- All tabs: Admin, Generate, Student, Faculty, Chatbot, Advisor, Analytics, Heatmap, What-If, Export
"""

import io
import re
import streamlit as st
import pandas as pd
import numpy as np
from ortools.sat.python import cp_model
from fpdf import FPDF
import matplotlib.pyplot as plt
from io import BytesIO

st.set_page_config(page_title="Full Advanced Timetable", layout="wide")
st.title(" Full Advanced Timetable Generator — NEP 2020 Aligned")

# -----------------------
# Helper utilities
# -----------------------
def parse_csv_lines(text, min_cols=1):
    rows = []
    for i, line in enumerate(text.splitlines()):
        line = line.strip()
        if not line:
            continue
        parts = [p.strip() for p in line.split(",")]
        if len(parts) < min_cols:
            st.warning(f"Line {i+1} malformed: '{line}' (expected >= {min_cols} comma-separated fields)")
            continue
        rows.append(parts)
    return rows

def df_to_excel_bytes(df_dict):
    bio = BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        for name, df in df_dict.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)
    bio.seek(0)
    return bio

def df_to_pdf_bytes(df, title="Generated Timetable"):
    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Arial", "B", 14)
    pdf.cell(0, 10, title, ln=True, align="C")
    pdf.ln(4)
    cols = list(df.columns)
    if len(cols) == 0:
        pdf_bytes = pdf.output(dest="S").encode("latin1")
        return io.BytesIO(pdf_bytes)
    page_width = pdf.w - 2 * pdf.l_margin
    col_width = page_width / len(cols)
    row_height = pdf.font_size * 1.8
    pdf.set_font("Arial", "B", 10)
    for col in cols:
        pdf.cell(col_width, row_height, str(col)[:30], border=1)
    pdf.ln(row_height)
    pdf.set_font("Arial", size=9)
    for _, row in df.iterrows():
        for col in cols:
            text = str(row[col]) if pd.notnull(row[col]) else ""
            pdf.cell(col_width, row_height, text[:40], border=1)
        pdf.ln(row_height)
    pdf_bytes = pdf.output(dest="S").encode("latin1")
    return io.BytesIO(pdf_bytes)

def simple_forecast(series):
    y = np.array(series, dtype=float)
    if len(y) == 0:
        return None
    if len(y) == 1:
        return float(y[0])
    x = np.arange(len(y))
    coeffs = np.polyfit(x, y, 1)
    forecast = np.polyval(coeffs, len(y))
    return float(max(0, forecast))

def download_link_bytesio(bio, filename, label):
    st.download_button(label, data=bio, file_name=filename)

def normalize_course_code(s):
    return s.strip().upper()

# -----------------------
# Demo sidebar data
# -----------------------
demo_courses = (
    "CSE101,Dr. Rao,3,Classroom,AI|Programming\n"
    "MAT201,Dr. Roy,4,Classroom,Math|Theory\n"
    "ECO105,Dr. Das,2,Classroom,Economics\n"
    "PHY110,Dr. Sen,3,Lab,Physics|Lab\n"
    "DS210,Dr. Patel,3,Classroom,DataScience|AI\n"
)

demo_students = (
    "S101,CSE101|DS210,MAT201,AI\n"
    "S102,CSE101|PHY110,,DataScience\n"
    "S103,MAT201|DS210,ECO105,Math\n"
)

demo_faculty = (
    "Dr. Rao,Mon-9am|Mon-11am|Tue-9am|Wed-9am\n"
    "Dr. Roy,Mon-2pm|Tue-2pm|Wed-2pm\n"
    "Dr. Das,Mon-11am|Tue-11am\n"
    "Dr. Sen,Tue-9am|Tue-2pm|Wed-2pm\n"
    "Dr. Patel,Mon-9am|Wed-11am\n"
)

demo_rooms = "R101,Classroom\nR102,Classroom\nLab1,Lab\nLab2,Lab\nHall1,Classroom"
demo_slots = "Mon-9am\nMon-11am\nMon-2pm\nTue-9am\nTue-11am\nTue-2pm\nWed-9am\nWed-11am\nWed-2pm"
demo_hist = "CSE101: 40,45,50\nECO105: 10,12,9\nDS210: 15,18,24"

# -----------------------
# Sidebar inputs
# -----------------------
st.sidebar.header("Data Inputs")
courses_text = st.sidebar.text_area("Courses (Course,Faculty,Credits,RoomType,Tags)", demo_courses, height=180)
students_text = st.sidebar.text_area("Students (StudentID,CoreCourses|...,Electives|...,InterestTags)", demo_students, height=140)
faculty_text = st.sidebar.text_area("Faculty Avail (Faculty,Slot|Slot|...)", demo_faculty, height=160)
rooms_text = st.sidebar.text_area("Rooms (RoomName,Type)", demo_rooms, height=160)
slots_text = st.sidebar.text_area("Slots (one per line)", demo_slots, height=160)
hist_text = st.sidebar.text_area("Historic Enrollments (Course: n1,n2,...)", demo_hist, height=120)

# -----------------------
# CSV Uploads
# -----------------------
st.sidebar.markdown("**Or upload CSVs**")
uploaded_courses = st.sidebar.file_uploader("Courses CSV", type="csv")
uploaded_students = st.sidebar.file_uploader("Students CSV", type="csv")
# ---------------- Faculty Upload ----------------
uploaded_faculty = st.sidebar.file_uploader("Faculty CSV", type="csv")
if uploaded_faculty:
    df_faculty = pd.read_csv(uploaded_faculty)
    st.sidebar.write("Faculty Preview:", df_faculty.head())
else:
    # default fallback
    df_faculty = pd.DataFrame({
        "FacultyName": ["Dr. Rao", "Prof. Mehta", "Dr. Sen"],
        "AvailableSlots": [
            "Mon_9-10|Mon_10-11|Wed_2-3",
            "Tue_9-10|Thu_3-4",
            "Fri_11-12|Fri_12-1"
        ]
    })
    st.sidebar.write("Default Faculty Preview:", df_faculty.head())

# ---------------- Faculty Availability Map (GLOBAL) ----------------
availability_map = {}
for _, row in df_faculty.iterrows():
    name = row['FacultyName']
    slots_list = str(row['AvailableSlots']).split("|") if pd.notna(row['AvailableSlots']) else []
    availability_map[name] = [s.strip() for s in slots_list if s.strip()]

uploaded_rooms = st.sidebar.file_uploader("Rooms CSV", type="csv")
uploaded_slots = st.sidebar.file_uploader("Slots CSV", type="csv")

# ---------------- Historic Enrollment Upload ----------------
uploaded_hist = st.sidebar.file_uploader("Historic Enrollments CSV", type="csv")

hist_enroll = {}
if uploaded_hist:
    df_hist = pd.read_csv(uploaded_hist)
    st.sidebar.write("Historic Enrollment Preview:", df_hist.head())

    # Expect format: Course,Term1,Term2,...
    for _, row in df_hist.iterrows():
        course = row.iloc[0]
        vals = [int(x) for x in row.iloc[1:].dropna()]
        hist_enroll[course] = vals
else:
    hist_enroll = {}


# -----------------------
# Parse CSVs or sidebar data
# -----------------------
if uploaded_courses:
    df_courses = pd.read_csv(uploaded_courses)
else:
    rows = parse_csv_lines(courses_text, min_cols=4)
    df_courses = pd.DataFrame([{
        "Course": normalize_course_code(r[0]),
        "Faculty": r[1].strip(),
        "Credits": int(r[2]),
        "RoomType": r[3].strip(),
        "Tags": r[4] if len(r) > 4 else ""
    } for r in rows]) if rows else pd.DataFrame(columns=["Course","Faculty","Credits","RoomType","Tags"])

if uploaded_students:
    df_students = pd.read_csv(uploaded_students)
else:
    rows = parse_csv_lines(students_text, min_cols=1)
    students_list = []
    for r in rows:
        sid = r[0].strip()
        core = r[1].split("|") if len(r) > 1 and r[1].strip() else []
        electives = r[2].split("|") if len(r) > 2 and r[2].strip() else []
        interest = r[3] if len(r) > 3 else ""
        students_list.append({"StudentID": sid, "Core": [c.strip().upper() for c in core if c.strip()], 
                              "Electives": [e.strip().upper() for e in electives if e.strip()], 
                              "Interest": interest})
    df_students = pd.DataFrame(students_list) if students_list else pd.DataFrame(columns=["StudentID","Core","Electives","Interest"])

if uploaded_faculty:
    df_faculty = pd.read_csv(uploaded_faculty)
else:
    rows = parse_csv_lines(faculty_text, min_cols=2)
    availability_map = {}
    for r in rows:
        name = r[0].strip()
        av = r[1].split("|") if len(r) > 1 else []
        availability_map[name] = [s for s in [x.strip() for x in av] if s.strip()]
        
if uploaded_rooms:
    df_rooms = pd.read_csv(uploaded_rooms)
else:
    rows = parse_csv_lines(rooms_text, min_cols=2)
    df_rooms = pd.DataFrame([{"Room": r[0].strip(), "Type": r[1].strip()} for r in rows]) if rows else pd.DataFrame(columns=["Room","Type"])

if uploaded_slots:
    df_slots = pd.read_csv(uploaded_slots)
    slots = df_slots.iloc[:,0].dropna().tolist()
else:
    slots = [s.strip() for s in slots_text.splitlines() if s.strip()]

# Historic enrollments
hist_enroll = {}
for line in hist_text.splitlines():
    if ":" in line:
        course, nums = line.split(":",1)
        nums_list = [int(x.strip()) for x in nums.split(",") if x.strip().isdigit()]
        hist_enroll[normalize_course_code(course)] = nums_list

# -----------------------
# Session state placeholders
# -----------------------
if 'df_tt' not in st.session_state:
    st.session_state['df_tt'] = pd.DataFrame()
if 'meta' not in st.session_state:
    st.session_state['meta'] = {}

# -----------------------
# Tabs layout
# -----------------------
tabs = st.tabs(["Admin", "Generate", "Student", "Faculty", "Chatbot", "Advisor", "Analytics", "Heatmap", "What-If", "Export"])

# --- Admin tab ---
with tabs[0]:
    st.header("🏷 Admin - Quick data preview & edits")
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Courses")
        st.dataframe(df_courses)
    with c2:
        st.subheader("Rooms")
        st.dataframe(df_rooms)
    st.subheader("Students")
    st.dataframe(df_students)
    st.subheader("Faculty Availability")
    st.write(availability_map)

# ----------------------- #
# Generate Tab - Timetable
# ----------------------- #
with tabs[1]:
    st.header("⚡ Generate Clash-free Timetable")

    # Build faculty availability map
    availability_map = {}
    for _, row in df_faculty.iterrows():
        name = row['FacultyName']
        slots_list = str(row['AvailableSlots']).split("|") if pd.notna(row['AvailableSlots']) else []
        availability_map[name] = [s.strip() for s in slots_list if s.strip()]

    if st.button("Generate Timetable"):
        timetable = []
        used = set()        # (slot, room)
        taken_slots = set() # slots already assigned to a course

        for _, course in df_courses.iterrows():
            fac = course['Faculty']
            ctype = course['RoomType']

            # Candidate slots = faculty available slots
            cand_slots = availability_map.get(fac, slots)

            placed = False
            for slot in cand_slots:
                # Find rooms of correct type
                for _, room in df_rooms[df_rooms['Type'] == ctype].iterrows():
                    if slot not in taken_slots and (slot, room['Room']) not in used:
                        timetable.append({
                            "Course": course['Course'],
                            "Faculty": fac,
                            "Room": room['Room'],
                            "Slot": slot,
                            "Credits": course['Credits']
                        })
                        taken_slots.add(slot)
                        used.add((slot, room['Room']))
                        placed = True
                        break
                if placed:
                    break

        df_tt = pd.DataFrame(timetable)

        if df_tt.empty:
            st.error("Could not generate timetable. Check inputs and faculty availability.")
        else:
            st.success("Generated Timetable:")
            st.dataframe(df_tt)
            st.session_state['df_tt'] = df_tt

            # Debugging view (optional)
            with st.expander("📋 Faculty Availability Map"):
                st.json(availability_map)


# ----------------------- 
# Student Tab 
# -----------------------
with tabs[2]:
    st.header("👩‍🎓 Student Portal - Personalized Timetable")

    if st.session_state['df_tt'].empty:
        st.info("Generate timetable first in the Generate tab.")
    else:
        df_tt = st.session_state['df_tt']
        sid = st.selectbox("Select Student", df_students['StudentID'].tolist())
        student = df_students[df_students['StudentID'] == sid].iloc[0]

        student_courses = student['Core'] + student['Electives']
        # filter existing courses only
        student_courses = [c for c in student_courses if c in df_tt['Course'].tolist()]

        st.subheader(f"Timetable for {sid}")
        st.table(df_tt[df_tt['Course'].isin(student_courses)].reset_index(drop=True))

        # stress meter: credits
        credits = int(df_tt[df_tt['Course'].isin(student_courses)]['Credits'].sum()) if student_courses else 0
        st.metric("Estimated Credits (this timetable)", credits)
        st.progress(min(100, int((credits/24)*100)))  # 24 credit threshold example

# ----------------------- 
# Faculty Tab 
# -----------------------
with tabs[3]:
    st.header("👨‍🏫 Faculty Portal")

    if st.session_state['df_tt'].empty:
        st.info("Generate timetable first.")
    else:
        df_tt = st.session_state['df_tt']
        fac = st.selectbox("Select Faculty", df_courses['Faculty'].unique())
        st.subheader(f"Teaching schedule for {fac}")
        st.table(df_tt[df_tt['Faculty'] == fac].reset_index(drop=True))
        st.markdown("If faculty is unavailable for some slots, use the What-If tab to simulate absence and reschedule.")

# ----------------------- 
# Chatbot Tab 
# -----------------------
with tabs[4]:
    st.header("🤖 Chatbot Assistant (rule-based for demo)")
    st.markdown("Examples: Show timetable for CSE101, Free slots for Dr. Rao, Predict demand for DS210, Suggest electives for S101")
    
    q = st.text_input("Ask a question (NL):", key="chat_q")
    
    if st.button("Ask", key="chat_ask") and q.strip():
        qlow = q.lower()
        df_tt = st.session_state['df_tt']
        course_match = re.search(r'([a-zA-Z]{2,}\d{2,})', q)

        # Show timetable
        if "show timetable" in qlow:
            if course_match:
                course = course_match.group(1).upper()
                res = df_tt[df_tt['Course'] == course]
                if res.empty:
                    st.info(f"No timetable entry for {course}")
                else:
                    st.table(res)
            else:
                st.table(df_tt)

        # Free slots for faculty
        elif "free slots" in qlow:
            found = None
            for name in df_courses['Faculty'].unique():
                if name.lower() in qlow:
                    found = name
                    break
            if found:
                occ = df_tt[df_tt['Faculty'] == found]['Slot'].tolist()
                free = [s for s in slots if s not in occ]
                st.success(f"Free slots for {found}: {', '.join(free) if free else 'None'}")
            else:
                st.info("Couldn't detect faculty name; use exact faculty name.")

        # Predict demand
        elif "predict" in qlow and "demand" in qlow:
            if course_match:
                course = course_match.group(1).upper()
                series = hist_enroll.get(course)
                if series:
                    pred = simple_forecast(series)
                    st.write(f"Forecast next term enrollment for {course}: {pred:.1f}")
                    st.write("Historic:", series)
                else:
                    st.info("No historic data for that course in sidebar.")
            else:
                preds = {c: simple_forecast(v) for c, v in hist_enroll.items()}
                st.table(pd.DataFrame(list(preds.items()), columns=["Course","PredictedNext"]))

        # Suggest electives
        elif "suggest elective" in qlow or "recommend elective" in qlow:
            sid_match = re.search(r'(s\d{2,})', qlow)
            if sid_match:
                sidq = sid_match.group(1).upper()
                st.info("Use the Advisor tab for personalized elective suggestions. Quick suggestion below:")
                if sidq in df_students['StudentID'].tolist() and not df_tt.empty:
                    stud = df_students[df_students['StudentID'] == sidq].iloc[0]
                    core = stud['Core']
                    occupied = df_tt[df_tt['Course'].isin(core)]['Slot'].tolist()
                    candidates = [c for c in df_courses['Course'].tolist() if c not in core and c not in stud['Electives']]
                    sug = []
                    for c in candidates:
                        slot = df_tt[df_tt['Course'] == c]['Slot'].values
                        if slot.size == 0: continue
                        if slot[0] in occupied: continue
                        sug.append(c)
                    st.write("Quick suggestions:", sug if sug else "None")
                else:
                    st.info("Student or timetable not found.")
            else:
                st.info("Specify student (e.g., 'Suggest elective for S101').")
        else:
            st.info("Sorry — didn't understand. Try the example patterns.")

# ----------------------- 
# Advisor Tab - Smart elective recommender
# -----------------------
with tabs[5]:
    st.header("🧭 Smart Student Elective Recommender")
    st.markdown("Recommends electives that avoid timetable clash, keep workload balanced, and match student interest tags.")

    if st.session_state['df_tt'].empty:
        st.info("Generate timetable first.")
    else:
        df_tt = st.session_state['df_tt']
        sid = st.selectbox("Select student", df_students['StudentID'].tolist(), key="adv_sid")
        stud = df_students[df_students['StudentID'] == sid].iloc[0]

        st.write("Core courses:", stud['Core'])
        st.write("Already electives:", stud['Electives'])

        if st.button("Get recommendations", key="adv_rec"):
            core = stud['Core']
            occupied_slots = df_tt[df_tt['Course'].isin(core)]['Slot'].tolist()
            candidates = [c for c in df_courses['Course'].tolist() if c not in core and c not in stud['Electives']]

            suggestions = []
            reasons = []
            current_credits = int(df_tt[df_tt['Course'].isin(core)]['Credits'].sum()) if core else 0

            for c in candidates:
                row = df_courses[df_courses['Course'] == c].iloc[0]
                c_sched = df_tt[df_tt['Course'] == c]
                if c_sched.empty:
                    reasons.append((c, "Not scheduled in current timetable"))
                    continue
                c_slot = c_sched.iloc[0]['Slot']
                if c_slot in occupied_slots:
                    reasons.append((c, "Slot clash with core"))
                    continue
                c_credits = int(row['Credits'])
                if current_credits + c_credits > 22:
                    reasons.append((c, "Would overload credits"))
                    continue
                # interest tag match
                interest = stud['Interest']
                tags = row['Tags']
                score = 0
                if interest and tags:
                    for tag in interest.lower().split("|"):
                        if tag.strip() and tag.strip().lower() in tags.lower():
                            score += 1
                suggestions.append((c, score, c_slot, c_credits))

            suggestions = sorted(suggestions, key=lambda x: (-x[1], x[2]))

            if suggestions:
                st.success("Top elective suggestions (course, interestMatchScore, slot, credits)")
                st.table(pd.DataFrame(suggestions, columns=["Course","MatchScore","Slot","Credits"]))
            else:
                st.info("No recommendations available under current constraints.")
            if reasons:
                st.table(pd.DataFrame(reasons, columns=["Course","Reason"]))
# -----------------------
# Analytics Tab - forecasting and trends
# -----------------------
with tabs[6]:
    st.header("📈 Predictive Analytics & Trends")
    st.markdown("Simple demand forecasts from historic enrollments (sidebar).")

    if not hist_enroll:
        st.info("No historic enrollment data provided in sidebar.")
    else:
        preds = []
        for course, series in hist_enroll.items():
            pred = simple_forecast(series)
            preds.append({
                "Course": course,
                "Historic": series,
                "ForecastNext": round(pred,2) if pred is not None else None
            })
        df_pred = pd.DataFrame(preds)
        st.table(df_pred)

        # simple plot for each course
        sel_course = st.selectbox("Plot historic for", list(hist_enroll.keys()))
        if sel_course:
            vals = hist_enroll[sel_course]
            x = list(range(1, len(vals)+1))
            plt.figure(figsize=(6,3))
            plt.plot(x, vals, marker='o', label='Historic')
            if len(vals) >= 2:
                nxt = simple_forecast(vals)
                plt.scatter(len(vals)+1, nxt, color='red', label='Forecast')
            plt.title(f"Historic & Forecast - {sel_course}")
            plt.xlabel("Term (index)")
            plt.ylabel("Enrollment")
            plt.legend()
            st.pyplot(plt)

# -----------------------
# Heatmap Tab - resource utilization
# -----------------------
with tabs[7]:
    st.header("🔥 Heatmap - Room vs Slot Utilization")
    if st.session_state['df_tt'].empty:
        st.info("Generate timetable first.")
    else:
        df_tt = st.session_state['df_tt']
        rooms = df_rooms['Room'].tolist()
        heat = np.zeros((len(slots), len(rooms)), dtype=int)

        for _, row in df_tt.iterrows():
            if row['Slot'] in slots and row['Room'] in rooms:
                sidx = slots.index(row['Slot'])
                ridx = rooms.index(row['Room'])
                heat[sidx, ridx] += 1

        fig, ax = plt.subplots(figsize=(max(6, len(rooms)*1.2), max(4, len(slots)*0.6)))
        im = ax.imshow(heat, aspect='auto')

        ax.set_yticks(np.arange(len(slots)))
        ax.set_yticklabels(slots)
        ax.set_xticks(np.arange(len(rooms)))
        ax.set_xticklabels(rooms, rotation=45, ha='right')

        for i in range(len(slots)):
            for j in range(len(rooms)):
                ax.text(j, i, str(heat[i,j]), ha="center", va="center", fontsize=8)

        ax.set_title("Number of courses scheduled (Slot x Room)")
        st.pyplot(fig)
        st.markdown("Interpretation: High numbers indicate overloaded slots/rooms; use What-If to mitigate.")

# -----------------------
# What-if Tab - simulations
# -----------------------
with tabs[8]:
    st.header("🔬 What-If Simulator")
    st.markdown("Simulate scenarios: add students, remove room, faculty absence, increase elective demand. The system will attempt quick mitigation suggestions.")

    if st.session_state['df_tt'].empty:
        st.info("Generate timetable first.")
    else:
        df_tt = st.session_state['df_tt']
        sim_choice = st.selectbox("Scenario", [
            "Add extra students to a course",
            "Remove a room (room unavailable)",
            "Faculty absent (reschedule attempts)",
            "Increase demand for elective (capacity check)"
        ])

        # Add extra students
        if sim_choice == "Add extra students to a course":
            course = st.selectbox("Course", df_courses['Course'].tolist())
            add_n = st.number_input("Additional students", min_value=1, max_value=1000, value=25)
            assumed_capacity = st.number_input("Assumed room capacity", min_value=10, max_value=500, value=45)
            assigned = df_tt[df_tt['Course'] == course]
            base = hist_enroll.get(course, [30])[-1] if hist_enroll.get(course) else 30
            new_total = base + add_n
            st.write(f"Base: {base} → After addition: {new_total}")

            if assigned.empty:
                st.error("Course not scheduled.")
            else:
                assigned_room = assigned.iloc[0]['Room']
                if new_total <= assumed_capacity:
                    st.success("Capacity sufficient in assigned room.")
                else:
                    st.warning("Capacity exceeded. Suggested mitigation:")
                    slot = assigned.iloc[0]['Slot']
                    candidate_rooms = df_rooms[df_rooms['Type'] == df_courses[df_courses['Course']==course]['RoomType'].values[0]]['Room'].tolist()
                    taken = df_tt[df_tt['Slot'] == slot]['Room'].tolist()
                    free = [r for r in candidate_rooms if r not in taken]
                    if free:
                        st.write("Alternate rooms free at same slot:", free)
                    else:
                        st.write("No free room at same slot. Consider: split groups, add section, move to hall or online.")

        # Remove a room
        elif sim_choice == "Remove a room (room unavailable)":
            room = st.selectbox("Room to remove", df_rooms['Room'].tolist())
            affected = df_tt[df_tt['Room'] == room]
            if affected.empty:
                st.info("No courses affected.")
            else:
                st.warning("Affected courses:")
                st.table(affected)
                reassign, cannot = [], []
                for _, r in affected.iterrows():
                    course = r['Course']
                    slot = r['Slot']
                    ctype = df_courses[df_courses['Course'] == course]['RoomType'].values[0]
                    candidates = [x for x in df_rooms[df_rooms['Type'] == ctype]['Room'].tolist() if x != room]
                    taken = df_tt[df_tt['Slot'] == slot]['Room'].tolist()
                    free = [x for x in candidates if x not in taken]
                    if free:
                        reassign.append((course, slot, free[0]))
                    else:
                        cannot.append((course, slot))
                if reassign:
                    st.success("Immediate reassignments (same slot):")
                    st.table(pd.DataFrame(reassign, columns=["Course","Slot","SuggestedRoom"]))
                if cannot:
                    st.error("Cannot reassign at same slot for:")
                    st.table(pd.DataFrame(cannot, columns=["Course","Slot"]))
                    st.write("Recommend: reschedule some courses to other slots or split sections.")

        # Faculty absent
        elif sim_choice == "Faculty absent (reschedule attempts)":
            fac = st.selectbox("Faculty", df_courses['Faculty'].unique())
            days = st.number_input("Absent for how many days (approx affecting slots)", min_value=1, max_value=30, value=2)
            affected = df_tt[df_tt['Faculty'] == fac]
            if affected.empty:
                st.info("No scheduled courses for this faculty.")
            else:
                st.warning("Affected courses:")
                st.table(affected)
                suggestions, blocked = [], []
                for _, row in affected.iterrows():
                    course = row['Course']
                    room = row['Room']
                    taken_slots = df_tt[df_tt['Room'] == room]['Slot'].tolist()
                    candidate_slots = [s for s in slots if s not in taken_slots]
                    if candidate_slots:
                        suggestions.append((course, row['Slot'], candidate_slots[0], room))
                    else:
                        blocked.append((course, row['Slot']))
                if suggestions:
                    st.success("Possible moves (same room, different slot):")
                    st.table(pd.DataFrame(suggestions, columns=["Course","From","To","Room"]))
                if blocked:
                    st.error("Cannot move these with current room availability; need backup faculty or room changes.")
                    st.table(pd.DataFrame(blocked, columns=["Course","Slot"]))

        # Increase demand for elective
        elif sim_choice == "Increase demand for elective (capacity check)":
            elect = st.selectbox("Elective", df_courses['Course'].tolist())
            pct = st.slider("Increase percent", 0, 500, 50)
            base = hist_enroll.get(elect, [30])[-1] if hist_enroll.get(elect) else 30
            new = int(base * (1 + pct/100))
            assigned = df_tt[df_tt['Course'] == elect]
            assumed_capacity = st.number_input("Assumed room capacity", min_value=10, max_value=500, value=45, key="cap2")
            st.write(f"Base {base} -> After increase: {new}")
            if assigned.empty:
                st.error("Course not scheduled.")
            else:
                room = assigned.iloc[0]['Room']
                if new <= assumed_capacity:
                    st.success("Capacity OK.")
                else:
                    st.warning("Capacity exceeded. Mitigations: open new section, move to hall, online session, split lab groups.")

# -----------------------
# Export Tab
# -----------------------
with tabs[9]:
    st.header("📤 Export & Finalize")
    if st.session_state['df_tt'].empty:
        st.info("Generate timetable first.")
    else:
        df_tt = st.session_state['df_tt']
        st.subheader("Preview")
        st.dataframe(df_tt)
        st.markdown("Download options:")

        excel_bio = df_to_excel_bytes({"Timetable": df_tt, "Courses": df_courses, "Students": df_students})
        download_link_bytesio(excel_bio, "timetable_full.xlsx", "⬇ Download Excel (full workbook)")

        pdf_bio = df_to_pdf_bytes(df_tt, title="Generated Timetable (Hackathon Demo)")
        download_link_bytesio(pdf_bio, "timetable.pdf", "⬇ Download PDF")

        st.markdown("You can now present: Show Admin → Generate → Student/Faculty → Chatbot → Advisor → Heatmap → What-If → Export")
        st.markdown("---")
        st.caption("Single-file prototype by your assistant.")
