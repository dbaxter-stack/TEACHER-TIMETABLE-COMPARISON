import re
import io
import pandas as pd
import streamlit as st
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

st.set_page_config(page_title="Teacher Timetable Change Report", page_icon="📝", layout="centered")

st.title("Teacher Timetable Change Report")
st.caption("Upload OLD.csv and NEW.csv to generate a Word report with a teachers-only Table of Contents.")

def _str(x):
    import pandas as pd
    return "" if pd.isna(x) else str(x).strip()

def _int_safe(x, default=None):
    try:
        return int(x)
    except Exception:
        return default

def _period_key(period_code):
    if period_code is None:
        return 9999
    m = re.search(r"(\\d+)", str(period_code))
    return int(m.group(1)) if m else 9999

def _day_sort_val(x):
    return x if isinstance(x, int) else 9999

def insert_toc_only_heading2(paragraph):
    fld = OxmlElement('w:fldSimple')
    fld.set(qn('w:instr'), 'TOC \\o "2-2" \\h \\z \\u')
    paragraph._p.append(fld)
    r = OxmlElement('w:r')
    fld.append(r)
    t = OxmlElement('w:t')
    t.text = "Table of Contents (Right-click → Update Field in Word)"
    r.append(t)

def load_csv(file):
    df = pd.read_csv(file)
    needed = ["Teacher Code", "Class Code", "Day Number", "Period Code", "Space Code"]
    missing = [c for c in needed if c not in df.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    df = df[needed].copy()
    df["Teacher Code"] = df["Teacher Code"].apply(_str)
    df["Class Code"]   = df["Class Code"].apply(_str)
    df["Space Code"]   = df["Space Code"].apply(_str)
    df["Period Code"]  = df["Period Code"].apply(_str)
    df["Day Number"]   = df["Day Number"].apply(_int_safe)
    df = df[~df["Day Number"].isna()].copy()
    df["Day Number"] = df["Day Number"].astype(int)
    df = df.drop_duplicates()
    return df

def teacher_class_counts(old_df, new_df):
    old_counts = (old_df.groupby(["Teacher Code", "Class Code"]).size().reset_index(name="Old Periods"))
    new_counts = (new_df.groupby(["Teacher Code", "Class Code"]).size().reset_index(name="New Periods"))
    comp = pd.merge(old_counts, new_counts, on=["Teacher Code", "Class Code"], how="outer")
    comp["Old Periods"] = comp["Old Periods"].fillna(0).astype(int)
    comp["New Periods"] = comp["New Periods"].fillna(0).astype(int)
    comp["Change"] = comp["New Periods"] - comp["Old Periods"]
    return comp

def build_corrected_alignment(old_df, new_df):
    def slots_map(df):
        return (df.groupby(["Teacher Code", "Class Code"])
                  .apply(lambda g: [(int(r["Day Number"]), _str(r["Period Code"]), _str(r["Space Code"])) for _, r in g.iterrows()])
                  .to_dict())

    old_map = slots_map(old_df)
    new_map = slots_map(new_df)

    aligned_rows = []
    all_keys = set(old_map.keys()) | set(new_map.keys())

    for key in sorted(all_keys):
        teacher, cls = key
        old_slots = old_map.get(key, [])
        new_slots = new_map.get(key, [])

        old_by_dp = {}
        for d, p, r in old_slots:
            old_by_dp.setdefault((d, p), []).append((d, p, r))
        new_by_dp = {}
        for d, p, r in new_slots:
            new_by_dp.setdefault((d, p), []).append((d, p, r))

        matched_dp_keys = set(old_by_dp.keys()) & set(new_by_dp.keys())
        for dp in sorted(matched_dp_keys, key=lambda t: (t[0], _period_key(t[1]))):
            old_list = sorted(old_by_dp[dp], key=lambda s: s[2])
            new_list = sorted(new_by_dp[dp], key=lambda s: s[2])
            n = min(len(old_list), len(new_list))
            for i in range(n):
                (od, op, oroom) = old_list[i]
                (nd, np, nroom) = new_list[i]
                if oroom != nroom:
                    aligned_rows.append({
                        "Teacher Code": teacher, "Class Code": cls,
                        "Old Day": od, "Old Period": op, "Old Room": oroom,
                        "New Day": nd, "New Period": np, "New Room": nroom,
                        "Status": "Room changed"
                    })
            old_by_dp[dp] = old_list[n:]
            new_by_dp[dp] = new_list[n:]

        old_only = [slot for slots in old_by_dp.values() for slot in slots]
        new_only = [slot for slots in new_by_dp.values() for slot in slots]

        old_only = sorted(old_only, key=lambda s: (s[0], _period_key(s[1]), s[1]))
        new_only = sorted(new_only, key=lambda s: (s[0], _period_key(s[1]), s[1]))

        m = min(len(old_only), len(new_only))
        for i in range(m):
            (od, op, oroom) = old_only[i]
            (nd, np, nroom) = new_only[i]
            status = "Period moved"
            if oroom != nroom:
                status = "Period moved & Room changed"
            aligned_rows.append({
                "Teacher Code": teacher, "Class Code": cls,
                "Old Day": od, "Old Period": op, "Old Room": oroom,
                "New Day": nd, "New Period": np, "New Room": nroom,
                "Status": status
            })

        for (od, op, oroom) in old_only[m:]:
            aligned_rows.append({
                "Teacher Code": teacher, "Class Code": cls,
                "Old Day": od, "Old Period": op, "Old Room": oroom,
                "New Day": "Period removed", "New Period": "", "New Room": "",
                "Status": "Period removed"
            })

        for (nd, np, nroom) in new_only[m:]:
            aligned_rows.append({
                "Teacher Code": teacher, "Class Code": cls,
                "Old Day": "Period added", "Old Period": "", "Old Room": "",
                "New Day": nd, "New Period": np, "New Room": nroom,
                "Status": "Period added"
            })

    aligned = pd.DataFrame(aligned_rows)
    if not aligned.empty:
        aligned["_OldDaySort"] = aligned["Old Day"].apply(_day_sort_val)
        aligned["_NewDaySort"] = aligned["New Day"].apply(_day_sort_val)
        aligned = aligned.sort_values(by=["Teacher Code", "Class Code", "_OldDaySort", "Old Period", "_NewDaySort", "New Period"]) \
                         .drop(columns=["_OldDaySort", "_NewDaySort"]) \
                         .reset_index(drop=True)

    return aligned

def build_report(old_df, new_df):
    teacher_class_comp = teacher_class_counts(old_df, new_df)
    teachers_from_class_changes = set(teacher_class_comp[teacher_class_comp["Change"] != 0]["Teacher Code"].unique())
    aligned = build_corrected_alignment(old_df, new_df)
    teachers_from_moves = set(aligned["Teacher Code"].unique()) if not aligned.empty else set()
    teachers = sorted(teachers_from_class_changes | teachers_from_moves)

    def net_change_text_for_teacher(teacher):
        tdata = teacher_class_comp[teacher_class_comp["Teacher Code"] == teacher]
        total_change = int(tdata["Change"].sum()) if not tdata.empty else 0
        if total_change > 0:
            return f"+{total_change} periods — Teacher has MORE classes/periods."
        elif total_change < 0:
            return f"{total_change} periods — Teacher has FEWER classes/periods."
        else:
            return "0 periods — Teacher has the SAME number of classes/periods."

    def add_gains_losses_sections_h3(doc, teacher):
        tdata = teacher_class_comp[teacher_class_comp["Teacher Code"] == teacher]
        gains = tdata[tdata["Change"] > 0][["Class Code", "New Periods", "Change"]]
        losses = tdata[tdata["Change"] < 0][["Class Code", "Old Periods", "Change"]]

        doc.add_heading("New Classes (Gained):", level=3)
        if not gains.empty:
            for _, r in gains.sort_values(by=["Class Code"]).iterrows():
                doc.add_paragraph(f"{r['Class Code']} — {int(r['New Periods'])} periods (+{int(r['Change'])})", style="List Bullet")
        else:
            doc.add_paragraph("None", style="List Bullet")

        doc.add_heading("Old Classes (Lost):", level=3)
        if not losses.empty:
            for _, r in losses.sort_values(by=["Class Code"]).iterrows():
                doc.add_paragraph(f"{r['Class Code']} — {int(r['Old Periods'])} periods ({int(r['Change'])})", style="List Bullet")
        else:
            doc.add_paragraph("None", style="List Bullet")

    def add_detailed_changes_section_h3(doc, teacher):
        doc.add_heading("Detailed Period Changes:", level=3)
        if aligned.empty:
            doc.add_paragraph("No period moves/additions/removals.", style="List Bullet")
            return
        trows = aligned[aligned["Teacher Code"] == teacher]
        if trows.empty:
            doc.add_paragraph("No period moves/additions/removals.", style="List Bullet")
            return

        trows = trows.copy()
        trows["_old_day_sort"] = trows["Old Day"].apply(_day_sort_val)
        trows["_new_day_sort"] = trows["New Day"].apply(_day_sort_val)
        trows = trows.sort_values(by=["Class Code", "_old_day_sort", "Old Period", "_new_day_sort", "New Period"])

        for _, r in trows.iterrows():
            cls = r["Class Code"]
            status = str(r["Status"])

            if status == "Room changed":
                line = f"{cls} — Day {r['Old Day']} {r['Old Period']}: Room {r['Old Room']} → {r['New Room']}"
            elif status == "Period added":
                line = f"{cls} — ADDED: Day {r['New Day']} {r['New Period']} ({r['New Room']})"
            elif status == "Period removed":
                line = f"{cls} — REMOVED: Day {r['Old Day']} {r['Old Period']} ({r['Old Room']})"
            else:
                room_changed = "Room changed" in status
                if room_changed:
                    line = (f"{cls} — MOVED: Day {r['Old Day']} {r['Old Period']} ({r['Old Room']}) "
                            f"→ Day {r['New Day']} {r['New Period']} ({r['New Room']}) [room changed]")
                else:
                    line = (f"{cls} — MOVED: Day {r['Old Day']} {r['Old Period']} "
                            f"→ Day {r['New Day']} {r['New Period']}")
            doc.add_paragraph(line, style="List Bullet")

    # Build DOCX
    doc = Document()
    doc.add_heading("Teacher Timetable Change Report — Teachers-Only TOC", 0)
    doc.add_paragraph("Contents")
    insert_toc_only_heading2(doc.add_paragraph())

    for teacher in teachers:
        doc.add_heading(f"{teacher}", level=2)
        add_gains_losses_sections_h3(doc, teacher)
        doc.add_heading("Net Change:", level=3)
        doc.add_paragraph(net_change_text_for_teacher(teacher))
        add_detailed_changes_section_h3(doc, teacher)
        doc.add_paragraph("")

    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio

col1, col2 = st.columns(2)
with col1:
    old_file = st.file_uploader("Upload OLD.csv", type=["csv"], key="oldcsv")
with col2:
    new_file = st.file_uploader("Upload NEW.csv", type=["csv"], key="newcsv")

if old_file and new_file:
    try:
        old_df = load_csv(old_file)
        new_df = load_csv(new_file)
        st.success("Files loaded. Click **Generate Report** to create the Word document.")
        if st.button("Generate Report"):
            bio = build_report(old_df, new_df)
            st.download_button(
                label="Download Word Report",
                data=bio,
                file_name="teacher_timetable_change_report_TOC_teachers_only.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
    except Exception as e:
        st.error(f"Error: {e}")
else:
    st.info("Please upload both OLD.csv and NEW.csv to proceed.")
