"""Simple Student App: student info, project/OJT uploads, admin attendance. Run: streamlit run app.py"""
import hashlib, io, re
from datetime import date, datetime
from pathlib import Path
import pandas as pd
import streamlit as st

BASE = Path(__file__).parent
DB, UP = BASE / "data.xlsx", BASE / "uploads"
UP.mkdir(exist_ok=True)
ADMIN_USER, ADMIN_PASS = "admin", "admin123"   # change these
ALLOWED, MAX_MB = {".pdf", ".doc", ".docx", ".zip", ".png", ".jpg", ".pptx"}, 10
COLS = {"Students": ["RollNo", "Name", "Email", "Phone", "Course", "Username", "Password"],
        "Uploads": ["RollNo", "Type", "Title", "File", "Date"],
        "Attendance": ["Date", "RollNo", "Status"]}

st.set_page_config("Student App", "🎓", layout="wide")
st.markdown("<style>.stApp{background:#F3F5F9}.stButton>button{background:#2F5FD0;color:#fff;border:0;border-radius:8px}"
            "section[data-testid=stSidebar]{background:#0B1F3A}.stApp,.stApp p,.stApp label,.stApp span,.stApp li,.stApp h1,.stApp h2,.stApp h3,.stApp h4,[data-testid=stMarkdownContainer] *,[data-testid=stWidgetLabel] *{color:#0B1F3A}[data-baseweb=input],[data-baseweb=textarea],[data-baseweb=select]>div{background:#fff!important}[data-baseweb=input] input,[data-baseweb=textarea] textarea{background:#fff!important;color:#0B1F3A!important}.stButton>button *,.stFormSubmitButton>button *,.stDownloadButton>button *{color:#fff!important}section[data-testid=stSidebar] *{color:#fff!important}</style>",
            unsafe_allow_html=True)


def h(p): return hashlib.sha256(p.encode()).hexdigest()


def load(n):
    try:
        df = pd.read_excel(DB, sheet_name=n, dtype=str)
    except (FileNotFoundError, ValueError):
        df = pd.DataFrame(columns=COLS[n])
    return df.reindex(columns=COLS[n]).fillna("")


def save(n, df):
    sheets = {k: load(k) for k in COLS}
    sheets[n] = df
    with pd.ExcelWriter(DB, engine="openpyxl") as w:
        for k, d in sheets.items():
            d.to_excel(w, sheet_name=k, index=False)


def add(n, row):
    save(n, pd.concat([load(n), pd.DataFrame([row])], ignore_index=True))


def valid_info(name, email, phone, roll):
    e = []
    if not (name.strip() and roll.strip()): e.append("Name and roll number are required.")
    if not re.match(r"^[\w.+-]+@[\w-]+(\.[\w-]+)+$", email): e.append("Invalid email.")
    if not re.match(r"^\d{10}$", phone): e.append("Phone must be 10 digits.")
    return e


def login_screen():
    st.title("🎓 Student App")
    t1, t2 = st.tabs(["Login", "Student Sign Up"])
    with t1:
        role = st.radio("Login as", ["Student", "Admin"], horizontal=True)
        with st.form("login"):
            u, p = st.text_input("Username"), st.text_input("Password", type="password")
            if st.form_submit_button("Login"):
                if role == "Admin" and u == ADMIN_USER and p == ADMIN_PASS:
                    st.session_state.user = {"role": "Admin"}; st.rerun()
                s = load("Students")
                m = s[(s.Username.str.lower() == u.lower()) & (s.Password == h(p))]
                if role == "Student" and not m.empty:
                    st.session_state.user = {"role": "Student", "roll": m.iloc[0].RollNo}; st.rerun()
                st.error("Invalid credentials.")
        st.caption(f"Admin default: {ADMIN_USER} / {ADMIN_PASS}")
    with t2:
        with st.form("signup"):
            c1, c2 = st.columns(2)
            roll, name = c1.text_input("Roll No *"), c2.text_input("Full Name *")
            email, phone = c1.text_input("Email *"), c2.text_input("Phone (10 digits) *")
            course = c1.text_input("Course / Class")
            user, pw = c2.text_input("Username *"), c2.text_input("Password * (min 6)", type="password")
            if st.form_submit_button("Create Account"):
                s = load("Students")
                errs = valid_info(name, email, phone, roll)
                if not user.strip() or len(pw) < 6: errs.append("Username and a 6+ char password are required.")
                if roll.strip() in s.RollNo.values: errs.append("Roll number already registered.")
                if user.lower() in s.Username.str.lower().values or user.lower() == ADMIN_USER: errs.append("Username taken.")
                if errs:
                    for e in errs: st.error(e)
                else:
                    add("Students", dict(RollNo=roll.strip(), Name=name.strip(), Email=email, Phone=phone,
                                         Course=course, Username=user.strip(), Password=h(pw)))
                    st.success("Account created! Now log in.")


def save_file(f, roll):
    ext = Path(f.name).suffix.lower()
    if ext not in ALLOWED: return None, f"Allowed types: {', '.join(sorted(ALLOWED))}"
    if f.size > MAX_MB * 1024 * 1024: return None, f"Max size {MAX_MB} MB."
    name = f"{roll}_{datetime.now():%Y%m%d%H%M%S}_{re.sub(r'[^A-Za-z0-9._-]', '_', f.name)}"
    (UP / name).write_bytes(f.getbuffer())
    return name, ""


def dl(name, key):
    p = UP / name
    if p.is_file(): st.download_button("Download", p.read_bytes(), file_name=name, key=key)


def attendance_pct(att):
    return round((att.Status == "Present").mean() * 100, 1) if len(att) else 0.0


def student_app(roll):
    s = load("Students"); me = s[s.RollNo == roll].iloc[0]
    page = st.sidebar.radio("Menu", ["My Info", "Upload Work", "My Uploads", "My Attendance"])
    st.title(page)
    if page == "My Info":
        with st.form("info"):
            name, email = st.text_input("Name", me.Name), st.text_input("Email", me.Email)
            phone, course = st.text_input("Phone", me.Phone), st.text_input("Course", me.Course)
            if st.form_submit_button("Save"):
                errs = valid_info(name, email, phone, roll)
                if errs:
                    for e in errs: st.error(e)
                else:
                    s.loc[s.RollNo == roll, ["Name", "Email", "Phone", "Course"]] = [name, email, phone, course]
                    save("Students", s); st.success("Saved.")
    elif page == "Upload Work":
        with st.form("up"):
            typ = st.selectbox("Type", ["Project", "OJT Report"])
            title = st.text_input("Title *")
            f = st.file_uploader(f"File (max {MAX_MB} MB)")
            if st.form_submit_button("Upload"):
                if not title.strip() or not f: st.error("Title and file are required.")
                else:
                    fn, err = save_file(f, roll)
                    if err: st.error(err)
                    else:
                        add("Uploads", dict(RollNo=roll, Type=typ, Title=title.strip(), File=fn, Date=str(date.today())))
                        st.success("Uploaded.")
    elif page == "My Uploads":
        u = load("Uploads"); u = u[u.RollNo == roll]
        if u.empty: st.info("Nothing uploaded yet.")
        for i, r in u.iterrows():
            with st.expander(f"{r.Type}: {r.Title} ({r.Date})"):
                dl(r.File, f"d{i}")
    else:
        a = load("Attendance"); a = a[a.RollNo == roll].sort_values("Date", ascending=False)
        st.metric("Attendance %", f"{attendance_pct(a)}%")
        st.dataframe(a[["Date", "Status"]], use_container_width=True, hide_index=True)


def admin_app():
    page = st.sidebar.radio("Menu", ["Mark Attendance", "Students", "Uploads", "Attendance Report"])
    st.title(page)
    s = load("Students")
    if page == "Mark Attendance":
        d = st.date_input("Date", date.today())
        if s.empty: st.info("No students registered yet."); return
        a = load("Attendance"); ex = a[a.Date == str(d)].set_index("RollNo").Status.to_dict()
        if ex: st.info("Already marked for this date; saving will update it.")
        grid = pd.DataFrame({"RollNo": s.RollNo, "Name": s.Name, "Status": [ex.get(r, "Present") for r in s.RollNo]})
        ed = st.data_editor(grid, hide_index=True, use_container_width=True, disabled=["RollNo", "Name"], key=f"g{d}",
                            column_config={"Status": st.column_config.SelectboxColumn(options=["Present", "Absent"], required=True)})
        if st.button("Save Attendance"):
            a = a[~((a.Date == str(d)) & a.RollNo.isin(ed.RollNo))]
            new = pd.DataFrame({"Date": str(d), "RollNo": ed.RollNo, "Status": ed.Status})
            save("Attendance", pd.concat([a, new], ignore_index=True)); st.success("Attendance saved.")
    elif page == "Students":
        q = st.text_input("Search name / roll no")
        v = s[s.Name.str.contains(q, case=False) | s.RollNo.str.contains(q, case=False)] if q else s
        st.dataframe(v.drop(columns="Password"), use_container_width=True, hide_index=True)
    elif page == "Uploads":
        u = load("Uploads").merge(s[["RollNo", "Name"]], on="RollNo", how="left")
        typ = st.selectbox("Type", ["All", "Project", "OJT Report"])
        if typ != "All": u = u[u.Type == typ]
        if u.empty: st.info("No uploads.")
        for i, r in u.iterrows():
            with st.expander(f"{r.RollNo} {r.Name} - {r.Type}: {r.Title} ({r.Date})"):
                dl(r.File, f"a{i}")
    else:
        a = load("Attendance")
        rep = s[["RollNo", "Name"]].copy()
        for k in ("Present", "Absent"): rep[k] = rep.RollNo.map(a[a.Status == k].groupby("RollNo").size()).fillna(0).astype(int)
        rep["%"] = (rep.Present / (rep.Present + rep.Absent).replace(0, pd.NA) * 100).fillna(0).round(1)
        st.dataframe(rep, use_container_width=True, hide_index=True)
        buf = io.BytesIO(); rep.to_excel(buf, index=False)
        st.download_button("Download Excel", buf.getvalue(), file_name="attendance_report.xlsx")


u = st.session_state.get("user")
if not u:
    login_screen()
else:
    st.sidebar.write(f"Logged in as **{u['role']}**")
    if st.sidebar.button("Logout"):
        st.session_state.pop("user"); st.rerun()
    admin_app() if u["role"] == "Admin" else student_app(u["roll"])
