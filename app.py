"""Student App: info, project/OJT uploads, attendance, leave, holidays, announcements, reports.
Run: streamlit run app.py"""
import calendar, hashlib, io, re
from datetime import date, datetime
from pathlib import Path
import pandas as pd
import streamlit as st

BASE = Path(__file__).parent
DB, UP = BASE / "data.xlsx", BASE / "uploads"
UP.mkdir(exist_ok=True)
ADMIN_USER, ADMIN_PASS = "admin", "admin123"            # change these
ALLOWED, MAX_MB = {".pdf", ".doc", ".docx", ".zip", ".png", ".jpg", ".pptx"}, 10
CLASSES = ["BSc CS 1st Year", "BSc CS 2nd Year", "BSc CS 3rd Year"]   # edit to your classes
SECTIONS = ["A", "B", "C"]                                            # edit to your sections
LOW = 75                                                              # low-attendance % threshold
STAT = ["Present", "Absent", "Leave"]
COLS = {"Students": ["RollNo", "Name", "Email", "Phone", "Class", "Section", "Username", "Password"],
        "Uploads": ["ID", "RollNo", "Type", "Title", "File", "Date", "Remark", "Marks"],
        "Attendance": ["Date", "RollNo", "Status"],
        "Leaves": ["ID", "RollNo", "Start", "End", "Reason", "Status", "Remark", "Applied"],
        "Holidays": ["Date", "Name"],
        "Announcements": ["ID", "Date", "Title", "Message"]}

st.set_page_config("Student App", "🎓", layout="wide")
st.markdown("""<style>.stApp{background:#F3F5F9}.stButton>button{background:#2F5FD0;color:#fff;border:0;border-radius:8px}
section[data-testid=stSidebar]{background:#0B1F3A}
.stApp,.stApp p,.stApp label,.stApp span,.stApp li,.stApp h1,.stApp h2,.stApp h3,.stApp h4,
[data-testid=stMarkdownContainer] *,[data-testid=stWidgetLabel] *{color:#0B1F3A}
[data-baseweb=input],[data-baseweb=textarea],[data-baseweb=select]>div{background:#fff!important}
[data-baseweb=input] input,[data-baseweb=textarea] textarea{background:#fff!important;color:#0B1F3A!important}
.stButton>button *,.stFormSubmitButton>button *,.stDownloadButton>button *{color:#fff!important}
section[data-testid=stSidebar] *{color:#fff!important}</style>""", unsafe_allow_html=True)


# ---------- storage helpers ----------
def h(p): return hashlib.sha256(p.encode()).hexdigest()


def load(n):
    try:
        df = pd.read_excel(DB, sheet_name=n, dtype=str)
    except (FileNotFoundError, ValueError):
        df = pd.DataFrame(columns=COLS[n])
    if n == "Students" and "Course" in df.columns and "Class" not in df.columns:
        df = df.rename(columns={"Course": "Class"})          # upgrade older data.xlsx
    df = df.reindex(columns=COLS[n]).fillna("")
    if n == "Uploads":
        empty = df.ID == ""
        if empty.any():
            df.loc[empty, "ID"] = ["U%04d" % (i + 1) for i in df.index[empty]]
    return df


def save(n, df):
    sheets = {k: load(k) for k in COLS}
    sheets[n] = df
    with pd.ExcelWriter(DB, engine="openpyxl") as w:
        for k, d in sheets.items():
            d.to_excel(w, sheet_name=k, index=False)


def add(n, row): save(n, pd.concat([load(n), pd.DataFrame([row])], ignore_index=True))


def nid(prefix, df):
    nums = [int(x[len(prefix):]) for x in df.ID if x.startswith(prefix) and x[len(prefix):].isdigit()]
    return f"{prefix}{(max(nums) if nums else 0) + 1:04d}"


def flash(msg): st.session_state["_f"] = msg


def show_flash():
    if "_f" in st.session_state: st.success(st.session_state.pop("_f"))


def valid_info(name, email, phone, roll):
    e = []
    if not (name.strip() and roll.strip()): e.append("Name and roll number are required.")
    if not re.match(r"^[\w.+-]+@[\w-]+(\.[\w-]+)+$", email): e.append("Invalid email.")
    if not re.match(r"^\d{10}$", phone): e.append("Phone must be 10 digits.")
    return e


def sel(label, opts, cur, key):
    opts = list(opts)
    if cur and cur not in opts: opts.append(cur)
    return st.selectbox(label, opts, index=opts.index(cur) if cur in opts else 0, key=key)


def class_opts(): return sorted((set(CLASSES) | set(load("Students").Class)) - {""})
def sec_opts(): return sorted((set(SECTIONS) | set(load("Students").Section)) - {""})


def pick_cs(key, all_=False):
    c1, c2 = st.columns(2)
    pre = ["All"] if all_ else []
    return (c1.selectbox("Class", pre + class_opts(), key=key + "c"),
            c2.selectbox("Section", pre + sec_opts(), key=key + "s"))


def filt(df, c, s):
    if c != "All": df = df[df.Class == c]
    if s != "All": df = df[df.Section == s]
    return df


def blocked(d):
    """Reason attendance is not allowed on date d (Sunday / holiday), else ''."""
    if d.weekday() == 6: return "Sunday (weekly off)"
    hol = load("Holidays")
    m = hol[hol.Date == str(d)]
    return f"Holiday: {m.Name.iloc[0]}" if not m.empty else ""


def pct(att):
    """Attendance % = Present / (Present + Absent); approved-leave days are excused."""
    p, a = (att.Status == "Present").sum(), (att.Status == "Absent").sum()
    return (round(p / (p + a) * 100, 1) if p + a else 0.0), int(p + a)


def build_report(stu, att):
    r = stu[["RollNo", "Name", "Class", "Section"]].copy()
    for k in STAT:
        r[k] = r.RollNo.map(att[att.Status == k].groupby("RollNo").size()).fillna(0).astype(int)
    days = r.Present + r.Absent
    r["Attendance %"] = (r.Present / days.where(days > 0) * 100).round(1).fillna(0.0)
    r["Low Alert"] = ((days > 0) & (r["Attendance %"] < LOW)).map({True: "Yes", False: "No"})
    return r.reset_index(drop=True)


def red_rows(row):
    return ["background-color:#F8D7DA;color:#842029" if row["Low Alert"] == "Yes" else "" for _ in row]


def make_xlsx(rep):
    from openpyxl.styles import PatternFill
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        rep.to_excel(w, sheet_name="Report", index=False)
        ws = w.sheets["Report"]
        li = list(rep.columns).index("Low Alert")
        for row in ws.iter_rows(min_row=2):
            if row[li].value == "Yes":
                for c in row: c.fill = PatternFill("solid", fgColor="F8D7DA")
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = max(len(str(c.value or "")) for c in col) + 3
    return buf.getvalue()


def make_pdf(rep, title):
    from fpdf import FPDF
    cols = ["RollNo", "Name", "Class", "Section", "Present", "Absent", "Leave", "Attendance %", "Low Alert"]
    w = [22, 50, 45, 18, 20, 20, 18, 30, 22]
    t = lambda x: str(x).encode("latin-1", "replace").decode("latin-1")
    pdf = FPDF(orientation="L")
    pdf.add_page(); pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 10, t(title), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "B", 9)
    for c, wi in zip(cols, w): pdf.cell(wi, 8, c, border=1, align="C")
    pdf.ln(); pdf.set_font("Helvetica", "", 9)
    for _, r in rep.iterrows():
        pdf.set_text_color(200, 0, 0) if r["Low Alert"] == "Yes" else pdf.set_text_color(0, 0, 0)
        for c, wi in zip(cols, w): pdf.cell(wi, 7, t(r[c])[:28], border=1)
        pdf.ln()
    return bytes(pdf.output())


def save_file(f, roll):
    ext = Path(f.name).suffix.lower()
    if ext not in ALLOWED: return None, f"Allowed types: {', '.join(sorted(ALLOWED))}"
    if f.size > MAX_MB * 1024 * 1024: return None, f"Max size {MAX_MB} MB."
    name = f"{roll}_{datetime.now():%Y%m%d%H%M%S}_{re.sub(r'[^A-Za-z0-9._-]', '_', f.name)}"
    (UP / name).write_bytes(f.getbuffer())
    return name, ""


def dl(name, key):
    p = UP / name
    if p.is_file(): st.download_button("Download file", p.read_bytes(), file_name=name, key=key)
    else: st.caption("File not found.")


# ---------- login / sign up ----------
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
            cls, sec = c1.selectbox("Class *", class_opts()), c2.selectbox("Section *", sec_opts())
            user, pw = c1.text_input("Username *"), c2.text_input("Password * (min 6)", type="password")
            if st.form_submit_button("Create Account"):
                s = load("Students")
                errs = valid_info(name, email, phone, roll)
                if not user.strip() or len(pw) < 6: errs.append("Username and a 6+ char password are required.")
                if roll.strip() in s.RollNo.values: errs.append("Roll number already registered.")
                if user.lower() in s.Username.str.lower().values or user.lower() == ADMIN_USER: errs.append("Username taken.")
                if errs:
                    for e in errs: st.error(e)
                else:
                    add("Students", dict(RollNo=roll.strip(), Name=name.strip(), Email=email, Phone=phone, Class=cls,
                                         Section=sec, Username=user.strip(), Password=h(pw)))
                    st.success("Account created! Now log in.")


# ---------- student side ----------
def student_app(roll):
    s = load("Students"); me = s[s.RollNo == roll].iloc[0]
    page = st.sidebar.radio("Menu", ["Home", "My Info", "Upload Work", "My Uploads", "My Attendance", "Leave Request"])
    st.title(page); show_flash()
    if page == "Home":
        st.subheader("📢 Announcements")
        ann = load("Announcements").iloc[::-1].head(5)
        if ann.empty: st.info("No announcements.")
        for r in ann.itertuples(): st.info(f"**{r.Title}** ({r.Date})\n\n{r.Message}")
        a = load("Attendance"); a = a[a.RollNo == roll]
        p, n = pct(a)
        c = st.columns(3)
        c[0].metric("Attendance %", f"{p}%"); c[1].metric("Class", f"{me.Class} {me.Section}")
        lv = load("Leaves"); c[2].metric("Pending leaves", int(((lv.RollNo == roll) & (lv.Status == "Pending")).sum()))
        if n and p < LOW: st.error(f"⚠️ Your attendance is {p}%, below the required {LOW}%.")
    elif page == "My Info":
        with st.form("info"):
            name, email = st.text_input("Name", me.Name), st.text_input("Email", me.Email)
            phone = st.text_input("Phone", me.Phone)
            cls, sec = sel("Class", class_opts(), me.Class, "mi_c"), sel("Section", sec_opts(), me.Section, "mi_s")
            if st.form_submit_button("Save"):
                errs = valid_info(name, email, phone, roll)
                if errs:
                    for e in errs: st.error(e)
                else:
                    s.loc[s.RollNo == roll, ["Name", "Email", "Phone", "Class", "Section"]] = [name, email, phone, cls, sec]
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
                        add("Uploads", dict(ID=nid("U", load("Uploads")), RollNo=roll, Type=typ, Title=title.strip(),
                                            File=fn, Date=str(date.today()), Remark="", Marks=""))
                        st.success("Uploaded.")
    elif page == "My Uploads":
        u = load("Uploads"); u = u[u.RollNo == roll]
        if u.empty: st.info("Nothing uploaded yet.")
        for r in u.itertuples():
            with st.expander(f"{r.Type}: {r.Title} ({r.Date})  |  Marks: {r.Marks or 'Not graded'}"):
                st.write(f"**Admin remark:** {r.Remark or 'No remark yet.'}")
                dl(r.File, f"d{r.ID}")
    elif page == "My Attendance":
        a = load("Attendance"); a = a[a.RollNo == roll].sort_values("Date", ascending=False)
        p, n = pct(a)
        st.metric("Attendance %", f"{p}%")
        if n and p < LOW: st.error(f"Below the required {LOW}% attendance.")
        st.dataframe(a[["Date", "Status"]], use_container_width=True, hide_index=True)
    else:
        with st.form("leave"):
            c1, c2 = st.columns(2)
            d1, d2 = c1.date_input("From", date.today()), c2.date_input("To", date.today())
            reason = st.text_area("Reason *")
            if st.form_submit_button("Apply for Leave"):
                lv = load("Leaves")
                ov = lv[(lv.RollNo == roll) & (lv.Status != "Rejected") & (lv.Start <= str(d2)) & (lv.End >= str(d1))]
                if d2 < d1: st.error("'To' date cannot be before 'From' date.")
                elif not reason.strip(): st.error("Reason is required.")
                elif not ov.empty: st.error("You already have a leave request overlapping these dates.")
                else:
                    add("Leaves", dict(ID=nid("L", lv), RollNo=roll, Start=str(d1), End=str(d2), Reason=reason.strip(),
                                       Status="Pending", Remark="", Applied=str(date.today())))
                    flash("Leave request submitted."); st.rerun()
        lv = load("Leaves"); lv = lv[lv.RollNo == roll].iloc[::-1]
        st.subheader("My requests")
        if lv.empty: st.info("No requests yet.")
        else: st.dataframe(lv[["Start", "End", "Reason", "Status", "Remark", "Applied"]], use_container_width=True, hide_index=True)


# ---------- admin side ----------
def admin_app():
    page = st.sidebar.radio("Menu", ["Dashboard", "Mark Attendance", "Edit/Delete Attendance", "Students", "Uploads & Feedback",
                                     "Leave Requests", "Holidays", "Announcements", "Monthly Report"])
    st.title(page); show_flash()
    s, ver = load("Students"), st.session_state.setdefault("ver", 0)

    if page == "Dashboard":
        a = load("Attendance"); today = a[a.Date == str(date.today())]
        lv = load("Leaves"); rep = build_report(s, a)
        c = st.columns(5)
        c[0].metric("Students", len(s)); c[1].metric("Present today", int((today.Status == "Present").sum()))
        c[2].metric("Absent today", int((today.Status == "Absent").sum()))
        c[3].metric("Pending leaves", int((lv.Status == "Pending").sum()))
        c[4].metric(f"Below {LOW}%", int((rep["Low Alert"] == "Yes").sum()))
        why = blocked(date.today())
        if why: st.info(f"Today is a non-attendance day: {why}")
        if not s.empty: st.bar_chart(s.groupby(["Class", "Section"]).size().rename("Students").reset_index().assign(
            Group=lambda d: d.Class + " " + d.Section).set_index("Group")["Students"])
        low = rep[rep["Low Alert"] == "Yes"]
        if not low.empty:
            st.error("Students with low attendance"); st.dataframe(low.style.apply(red_rows, axis=1), hide_index=True, use_container_width=True)

    elif page == "Mark Attendance":
        c, sc = pick_cs("m"); d = st.date_input("Date", date.today(), key="md")
        why = blocked(d)
        if why: st.warning(f"Attendance cannot be marked: {why}."); return
        sub = filt(s, c, sc)
        if sub.empty: st.info("No students in this class/section."); return
        a = load("Attendance"); ex = a[a.Date == str(d)].set_index("RollNo").Status.to_dict()
        lv = load("Leaves"); lvs = set(lv[(lv.Status == "Approved") & (lv.Start <= str(d)) & (lv.End >= str(d))].RollNo)
        if any(r in ex for r in sub.RollNo): st.info("Already marked for this date; saving will update it.")
        if lvs & set(sub.RollNo): st.caption("Students with approved leave are pre-set to 'Leave'.")
        grid = pd.DataFrame({"RollNo": sub.RollNo, "Name": sub.Name,
                             "Status": [ex.get(r, "Leave" if r in lvs else "Present") for r in sub.RollNo]})
        ed = st.data_editor(grid, hide_index=True, use_container_width=True, disabled=["RollNo", "Name"], key=f"g{c}{sc}{d}{ver}",
                            column_config={"Status": st.column_config.SelectboxColumn(options=STAT, required=True)})
        if st.button("Save Attendance"):
            a = a[~((a.Date == str(d)) & a.RollNo.isin(ed.RollNo))]
            save("Attendance", pd.concat([a, pd.DataFrame({"Date": str(d), "RollNo": ed.RollNo, "Status": ed.Status})], ignore_index=True))
            st.success("Attendance saved.")

    elif page == "Edit/Delete Attendance":
        c, sc = pick_cs("e"); d = st.date_input("Date to correct", date.today(), key="ed")
        sub = filt(s, c, sc); a = load("Attendance")
        rec = a[(a.Date == str(d)) & a.RollNo.isin(sub.RollNo)]
        if rec.empty: st.info("No attendance recorded for this class/section/date. Use 'Mark Attendance'."); return
        grid = rec.merge(sub[["RollNo", "Name"]], on="RollNo")[["RollNo", "Name", "Status"]]
        grid["Delete"] = False
        ed = st.data_editor(grid, hide_index=True, use_container_width=True, disabled=["RollNo", "Name"], key=f"x{c}{sc}{d}{ver}",
                            column_config={"Status": st.column_config.SelectboxColumn(options=STAT, required=True),
                                           "Delete": st.column_config.CheckboxColumn("Delete record")})
        if st.button("Save Changes"):
            keep = ed[~ed.Delete]
            rest = a[~((a.Date == str(d)) & a.RollNo.isin(ed.RollNo))]
            save("Attendance", pd.concat([rest, pd.DataFrame({"Date": str(d), "RollNo": keep.RollNo, "Status": keep.Status})], ignore_index=True))
            st.session_state.ver = ver + 1; flash("Attendance updated."); st.rerun()
        st.divider()
        ok = st.checkbox("Yes, delete ALL attendance records for this class/section on this date")
        if st.button("Delete whole day") and ok:
            save("Attendance", a[~((a.Date == str(d)) & a.RollNo.isin(sub.RollNo))])
            st.session_state.ver = ver + 1; flash("Day's attendance deleted."); st.rerun()

    elif page == "Students":
        t1, t2 = st.tabs(["All Students", "Manage Student"])
        with t1:
            q = st.text_input("Search name / roll no")
            c, sc = pick_cs("sl", True)
            v = filt(s, c, sc)
            if q: v = v[v.Name.str.contains(q, case=False, regex=False) | v.RollNo.str.contains(q, case=False, regex=False)]
            st.caption(f"{len(v)} student(s)")
            st.dataframe(v.drop(columns="Password"), use_container_width=True, hide_index=True)
        with t2:
            if s.empty: st.info("No students."); return
            pick = st.selectbox("Student", s.RollNo + " - " + s.Name)
            roll = pick.split(" - ")[0]; me = s[s.RollNo == roll].iloc[0]
            st.subheader("Reset password")
            with st.form("rp"):
                npw = st.text_input("New password (min 6)", type="password")
                if st.form_submit_button("Reset Password"):
                    if len(npw) < 6: st.error("Password must be at least 6 characters.")
                    else:
                        s.loc[s.RollNo == roll, "Password"] = h(npw); save("Students", s); st.success("Password reset.")
            st.subheader("Change class / section")
            with st.form("cs"):
                c1, c2 = st.columns(2)
                nc, ns = sel("Class", class_opts(), me.Class, "cs_c"), sel("Section", sec_opts(), me.Section, "cs_s")
                if st.form_submit_button("Update"):
                    s.loc[s.RollNo == roll, ["Class", "Section"]] = [nc, ns]; save("Students", s); st.success("Updated.")
            st.subheader("Delete student")
            st.warning("Removes the student and all their attendance, uploads and leave records.")
            typed = st.text_input(f"Type the roll number ({roll}) to confirm")
            if st.button("Delete Student"):
                if typed.strip() != roll: st.error("Roll number does not match.")
                else:
                    up = load("Uploads")
                    for f in up[up.RollNo == roll].File: (UP / f).unlink(missing_ok=True)
                    for n in ("Attendance", "Uploads", "Leaves"):
                        d_ = load(n); save(n, d_[d_.RollNo != roll])
                    save("Students", s[s.RollNo != roll]); flash(f"Student {roll} deleted."); st.rerun()

    elif page == "Uploads & Feedback":
        u = load("Uploads").merge(s[["RollNo", "Name", "Class", "Section"]], on="RollNo", how="left").fillna("")
        c1, c2 = st.columns(2)
        typ, q = c1.selectbox("Type", ["All", "Project", "OJT Report"]), c2.text_input("Search roll no / name")
        if typ != "All": u = u[u.Type == typ]
        if q: u = u[u.RollNo.str.contains(q, case=False, regex=False) | u.Name.str.contains(q, case=False, regex=False)]
        if u.empty: st.info("No uploads found.")
        for r in u.itertuples():
            with st.expander(f"{r.RollNo} {r.Name} - {r.Type}: {r.Title} ({r.Date})  |  Marks: {r.Marks or '-'}"):
                dl(r.File, f"a{r.ID}")
                with st.form(f"fb{r.ID}"):
                    rem = st.text_area("Remark / feedback", r.Remark)
                    mk = st.text_input("Marks / grade (e.g. 85/100 or A)", r.Marks, max_chars=15)
                    if st.form_submit_button("Save Feedback"):
                        all_ = load("Uploads"); all_.loc[all_.ID == r.ID, ["Remark", "Marks"]] = [rem.strip(), mk.strip()]
                        save("Uploads", all_); flash("Feedback saved."); st.rerun()

    elif page == "Leave Requests":
        lv = load("Leaves").merge(s[["RollNo", "Name", "Class", "Section"]], on="RollNo", how="left").fillna("")
        stt = st.selectbox("Status", ["Pending", "Approved", "Rejected", "All"])
        v = lv if stt == "All" else lv[lv.Status == stt]
        if v.empty: st.info("No requests.")
        for r in v.iloc[::-1].itertuples():
            with st.expander(f"{r.ID} | {r.RollNo} {r.Name} | {r.Start} to {r.End} | {r.Status}"):
                st.write(f"**Class:** {r.Class} {r.Section}  \n**Reason:** {r.Reason}  \n**Applied:** {r.Applied}")
                rem = st.text_input("Admin remark", r.Remark, key=f"lr{r.ID}")
                b1, b2 = st.columns(2)
                for col, lab, new in ((b1, "Approve", "Approved"), (b2, "Reject", "Rejected")):
                    if col.button(lab, key=f"{lab}{r.ID}"):
                        all_ = load("Leaves"); all_.loc[all_.ID == r.ID, ["Status", "Remark"]] = [new, rem.strip()]
                        save("Leaves", all_); flash(f"{r.ID} {new.lower()}."); st.rerun()

    elif page == "Holidays":
        with st.form("hol"):
            c1, c2 = st.columns(2)
            hd, hn = c1.date_input("Holiday date", date.today()), c2.text_input("Holiday name *")
            if st.form_submit_button("Add Holiday"):
                hol = load("Holidays")
                if not hn.strip(): st.error("Name is required.")
                elif str(hd) in hol.Date.values: st.error("A holiday already exists on that date.")
                else: add("Holidays", dict(Date=str(hd), Name=hn.strip())); flash("Holiday added."); st.rerun()
        hol = load("Holidays").sort_values("Date")
        st.caption("Sundays are always blocked automatically.")
        st.dataframe(hol, use_container_width=True, hide_index=True)
        if not hol.empty:
            pick = st.selectbox("Remove holiday", hol.Date + " - " + hol.Name)
            if st.button("Remove"):
                save("Holidays", hol[(hol.Date + " - " + hol.Name) != pick]); flash("Holiday removed."); st.rerun()

    elif page == "Announcements":
        with st.form("ann"):
            title, msg = st.text_input("Title *"), st.text_area("Message *")
            if st.form_submit_button("Post Announcement"):
                if not (title.strip() and msg.strip()): st.error("Title and message are required.")
                else:
                    add("Announcements", dict(ID=nid("A", load("Announcements")), Date=str(date.today()), Title=title.strip(), Message=msg.strip()))
                    flash("Announcement posted."); st.rerun()
        for r in load("Announcements").iloc[::-1].itertuples():
            with st.expander(f"{r.Title} ({r.Date})"):
                st.write(r.Message)
                if st.button("Delete", key=f"da{r.ID}"):
                    an = load("Announcements"); save("Announcements", an[an.ID != r.ID]); flash("Deleted."); st.rerun()

    else:  # Monthly Report
        c, sc = pick_cs("r", True)
        m1, m2 = st.columns(2)
        mon = m1.selectbox("Month", range(1, 13), index=date.today().month - 1, format_func=lambda m: calendar.month_name[m])
        yr = int(m2.number_input("Year", 2000, 2100, date.today().year))
        a = load("Attendance"); a = a[a.Date.str.startswith(f"{yr}-{mon:02d}")]
        rep = build_report(filt(s, c, sc), a)
        st.caption(f"Red rows = below {LOW}% attendance. % = Present / (Present + Absent); approved leave is excused.")
        if rep.empty: st.info("No students for this filter."); return
        st.dataframe(rep.style.apply(red_rows, axis=1), use_container_width=True, hide_index=True)
        title = f"Attendance Report - {calendar.month_name[mon]} {yr} ({c} / {sc})"
        d1, d2 = st.columns(2)
        d1.download_button("Download Excel", make_xlsx(rep), file_name=f"attendance_{yr}_{mon:02d}.xlsx")
        try:
            d2.download_button("Download PDF", make_pdf(rep, title), file_name=f"attendance_{yr}_{mon:02d}.pdf")
        except ImportError:
            d2.info("For PDF run: pip install fpdf2")


u = st.session_state.get("user")
if not u:
    login_screen()
else:
    st.sidebar.write(f"Logged in as **{u['role']}**")
    if st.sidebar.button("Logout"):
        st.session_state.pop("user"); st.rerun()
    admin_app() if u["role"] == "Admin" else student_app(u["roll"])
