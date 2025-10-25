import streamlit as st
import pandas as pd
import random
from collections import defaultdict
import io
import base64

# Streamlit interface setup
st.set_page_config(page_title="Timetable Generator", layout="wide")
st.title("University Timetable Generator")
st.markdown("Upload Tables.xlsx to create a timetable.")

# File uploader
uploaded_file = st.file_uploader("Choose Tables.xlsx", type=["xlsx"])

# Utility functions
def clean_str(x):
    return "" if pd.isna(x) else str(x).strip()

def to_int(x, default=0):
    try:
        return int(x)
    except:
        return default

def match_room(ct, rt):
    c, r = (ct or "").lower(), (rt or "").lower()
    return c == r or ("lec" in c and "lec" in r) or ("lab" in c and "lab" in r) or ("project" in c and "project" in r) or "lec" in r

# Load and process Excel
def load_and_process(file):
    try:
        xls = pd.ExcelFile(file)
        sheets = {n.lower(): n for n in xls.sheet_names}
        req = {
            "crs": ["courses"],
            "inst": ["instructors", "instructor"],
            "rm": ["rooms"],
            "ts": ["timeslots", "time slots", "time_slots"],
            "sec": ["sections"],
            "cur": ["curriculum"]
        }
        data = {}
        for k, v in req.items():
            for s in v:
                if s in sheets:
                    data[k] = pd.read_excel(xls, sheets[s])
                    break
            else:
                raise RuntimeError(f"Missing sheet: {k}")

        # Courses
        crs = {clean_str(r.get("course_id", r.get("CourseID", r.iloc[0]))):
               {"type": clean_str(r.get("type", r.get("Type", ""))).lower()}
               for _, r in data["crs"].iterrows()}

        # Instructors
        inst = {clean_str(r.get("instructor_id", r.get("instructors_id", r.get("InstructorID", r.iloc[0])))):
                {"name": clean_str(r.get("name", r.get("Name", ""))),
                 "quals": set(clean_str(r.get("qualifications", "")).replace(";", ",").split(","))}
                for _, r in data["inst"].iterrows()}

        # Rooms
        rms = {clean_str(r.get("room_id", r.get("RoomID", r.iloc[0]))):
               {"type": clean_str(r.get("type", r.get("Type", ""))).lower(),
                "cap": to_int(r.get("capacity", 0))}
               for _, r in data["rm"].iterrows()}

        # Timeslots
        ts = []
        ts_info = {}
        for _, r in data["ts"].iterrows():
            tid = clean_str(r.get("time_slot_id", r.get("TimeSlotID", r.iloc[0])))
            ts.append(tid)
            ts_info[tid] = {
                "day": clean_str(r.get("day", "")),
                "start": clean_str(r.get("start_time", "")),
                "end": clean_str(r.get("end_time", ""))
            }

        # Sections
        secs = [{"id": clean_str(r.get("section_id", r.iloc[0])),
                 "year": to_int(r.get("year", 1)),
                 "num": to_int(r.get("student", r.get("students", 0)))}
                for _, r in data["sec"].iterrows()]

        # Curriculum
        cur = defaultdict(list)
        for _, r in data["cur"].iterrows():
            year = to_int(r.get("year", 1))
            cid = clean_str(r.get("course_id", r.get("CourseID", "")))
            if cid:
                cur[year].append(cid)

        return crs, inst, rms, ts, ts_info, secs, cur
    except Exception as e:
        raise RuntimeError(f"Failed to process Excel file: {str(e)}")

# Lecture class
class Lec:
    def __init__(self, cid, sid, yr, idx, num):
        self.cid = cid
        self.sid = sid
        self.yr = yr
        self.idx = idx
        self.num = num
        self.name = f"{cid}_{sid}_L{idx}"

# Build lectures and domains
def build_lecs(crs, inst, rms, ts, secs, cur):
    lecs = []
    doms = {}
    for s in secs:
        yr, num, sid = s["year"], s["num"], s["id"]
        for cid in cur.get(yr, []):
            ctype = crs.get(cid, {}).get("type", "")
            sess = 2 if "lec" in ctype else 1
            for i in range(sess):
                lec = Lec(cid, sid, yr, i, num)
                lecs.append(lec)
                dom = [(t, r, iid, cid in info["quals"])
                       for t in ts
                       for r, rinfo in rms.items()
                       if match_room(ctype, rinfo["type"]) and rinfo["cap"] >= num
                       for iid, info in inst.items()]
                doms[lec] = dom
    return lecs, doms

# Assign lectures
def assign_lecs(lecs, doms, inst, rms, ts):
    assigns = {}
    used_rt = set()
    used_it = set()
    for lec in sorted(lecs, key=lambda x: -x.num):
        dom = doms.get(lec, [])
        opts = [d for d in dom if d[3]] + [d for d in dom if not d[3]]
        pick = next((d for d in opts if (d[0], d[1]) not in used_rt and (d[0], d[2]) not in used_it), None)
        if not pick:
            pick = random.choice(dom) if dom else (random.choice(ts), random.choice(list(rms.keys())), random.choice(list(inst.keys())), False)
        assigns[lec] = pick
        used_rt.add((pick[0], pick[1]))
        used_it.add((pick[0], pick[2]))
    return assigns

# Generate CSV
def save_csv(assigns, ts_info, inst):
    rows = [
        {
            "Lec": lec.name,
            "Year": lec.yr,
            "Course": lec.cid,
            "Section": lec.sid,
            "Time": a[0],
            "Day": ts_info.get(a[0], {}).get("day", ""),
            "Start": ts_info.get(a[0], {}).get("start", ""),
            "End": ts_info.get(a[0], {}).get("end", ""),
            "Room": a[1],
            "InstID": a[2],
            "InstName": inst.get(a[2], {}).get("name", a[2]),
            "Qualified": bool(a[3])
        }
        for lec, a in assigns.items() if a
    ]
    return pd.DataFrame(rows)

# Process file and show results
if uploaded_file is not None:
    try:
        st.write("Processing file...")
        data = load_and_process(uploaded_file)
        crs, inst, rms, ts, ts_info, secs, cur = data
        st.success(f"Loaded: {len(crs)} courses, {len(inst)} instructors, {len(rms)} rooms, {len(ts)} timeslots, {len(secs)} sections")

        lecs, doms = build_lecs(crs, inst, rms, ts, secs, cur)
        st.write(f"Created {len(lecs)} lectures")

        assigns = assign_lecs(lecs, doms, inst, rms, ts)
        timetable_df = save_csv(assigns, ts_info, inst)

        st.write("Timetable:")
        st.dataframe(timetable_df, use_container_width=True)

        csv_buffer = io.StringIO()
        timetable_df.to_csv(csv_buffer, index=False)
        csv_data = csv_buffer.getvalue()
        b64 = base64.b64encode(csv_data.encode()).decode()
        href = f'<a href="data:file/csv;base64,{b64}" download="timetable_solution.csv">Download Timetable CSV</a>'
        st.markdown(href, unsafe_allow_html=True)

    except Exception as e:
        st.error(f"Error: {str(e)}")
else:
    st.info("Please upload Tables.xlsx to start.")

# CSS for styling
st.markdown("""
    <style>
    body {
        direction: ltr;
        text-align: left;
    }
    .stButton > button {
        background-color: #4CAF50;
        color: white;
        border-radius: 5px;
    }
    .stDataFrame {
        border: 1px solid #ddd;
        border-radius: 5px;
    }
    </style>
""", unsafe_allow_html=True)