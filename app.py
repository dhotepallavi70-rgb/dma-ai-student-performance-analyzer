import io
import zipfile
from datetime import datetime

import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st
from fpdf import FPDF

st.set_page_config(page_title="DMA AI Student Performance Analyzer", page_icon="🎓", layout="wide")

BRAND = "DMA AI Student Performance Analyzer"
CREATOR = "Created by Mrs. Pallavi Dhote"


def pdf_to_bytes(pdf: FPDF) -> bytes:
    """Convert FPDF output safely for Streamlit download buttons.
    PyFPDF returns a latin-1 string for dest="S", so bytes(str) causes
    "string argument without an encoding". This helper fixes that.
    """
    data = pdf.output(dest="S")
    if isinstance(data, bytes):
        return data
    if isinstance(data, bytearray):
        return bytes(data)
    return data.encode("latin-1", errors="replace")


def clean_pdf_text(value) -> str:
    """Make any text safe for default FPDF core fonts."""
    if value is None:
        return ""
    return str(value).encode("latin-1", "replace").decode("latin-1")

# -----------------------------
# Helper Functions
# -----------------------------

def normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df


def detect_subject_columns(df: pd.DataFrame):
    ignore = {"name", "student name", "roll no", "roll", "class", "grade", "section", "attendance", "remarks", "gender"}
    numeric_cols = []
    for col in df.columns:
        if col.lower().strip() not in ignore:
            converted = pd.to_numeric(df[col], errors="coerce")
            if converted.notna().sum() > 0:
                numeric_cols.append(col)
    return numeric_cols


def performance_level(avg):
    if avg >= 90:
        return "Outstanding"
    if avg >= 75:
        return "Very Good"
    if avg >= 60:
        return "Good"
    if avg >= 40:
        return "Needs Improvement"
    return "At Risk"


def grade_from_avg(avg):
    if avg >= 90: return "A+"
    if avg >= 80: return "A"
    if avg >= 70: return "B+"
    if avg >= 60: return "B"
    if avg >= 50: return "C"
    if avg >= 40: return "D"
    return "E"


def safe_name(row):
    for key in ["Student Name", "Name", "student name", "name"]:
        if key in row and pd.notna(row[key]):
            return str(row[key]).strip()
    return "Student"


def attendance_value(row):
    for key in ["Attendance", "attendance", "Attendance %", "attendance %"]:
        if key in row and pd.notna(row[key]):
            val = str(row[key]).replace("%", "").strip()
            try:
                return float(val)
            except Exception:
                return None
    return None


def generate_remark(name, avg, best_subject, weak_subject, att):
    level = performance_level(avg)
    if level in ["Outstanding", "Very Good"]:
        base = f"{name} has shown excellent academic progress and a positive attitude towards learning."
    elif level == "Good":
        base = f"{name} has shown steady academic progress and participates well in learning activities."
    elif level == "Needs Improvement":
        base = f"{name} is making efforts but needs more regular practice and guidance to improve academic performance."
    else:
        base = f"{name} requires focused academic support, regular revision, and close monitoring to improve performance."

    strength = f" The strongest performance is seen in {best_subject}." if best_subject else ""
    improve = f" More attention is needed in {weak_subject}." if weak_subject else ""
    attendance = " Regular attendance has supported learning." if att is not None and att >= 90 else " Better attendance and consistency will help improve learning outcomes." if att is not None else ""
    return base + strength + improve + attendance


def generate_parent_message(name, avg, weak_subject, att):
    level = performance_level(avg)
    if level in ["Outstanding", "Very Good"]:
        msg = f"Dear Parent, {name} is performing very well. Please continue encouraging regular study habits at home."
    elif level == "Good":
        msg = f"Dear Parent, {name} is doing well and can improve further with daily revision and homework completion."
    else:
        msg = f"Dear Parent, {name} needs extra support and regular study practice at home. Kindly monitor homework and revision."
    if weak_subject:
        msg += f" Please give special attention to {weak_subject}."
    if att is not None and att < 85:
        msg += " Regular attendance is also very important."
    return msg


def generate_action_plan(name, avg, weak_subject, att):
    tasks = []
    if weak_subject:
        tasks.append(f"Practice {weak_subject} for 20 minutes daily")
    if avg < 60:
        tasks.append("Complete daily homework with parent/teacher checking")
        tasks.append("Attend extra revision or doubt-solving sessions")
    elif avg < 75:
        tasks.append("Revise important concepts twice a week")
        tasks.append("Solve 5 extra questions daily")
    else:
        tasks.append("Continue regular revision and attempt advanced questions")
    if att is not None and att < 85:
        tasks.append("Improve attendance and classroom consistency")
    return "; ".join(tasks) + "."


def analyze_students(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    df = normalize_columns(df)
    warnings = []
    subject_cols = detect_subject_columns(df)
    if not subject_cols:
        raise ValueError("No subject marks columns found. Add columns like Maths, English, Science with numeric marks.")

    result = df.copy()
    for col in subject_cols:
        result[col] = pd.to_numeric(result[col], errors="coerce").fillna(0)

    result["Total"] = result[subject_cols].sum(axis=1)
    result["Average"] = result[subject_cols].mean(axis=1).round(2)
    result["Grade"] = result["Average"].apply(grade_from_avg)
    result["Performance Level"] = result["Average"].apply(performance_level)

    best_subjects = []
    weak_subjects = []
    for _, row in result.iterrows():
        best_subjects.append(row[subject_cols].idxmax())
        weak_subjects.append(row[subject_cols].idxmin())
    result["Strong Subject"] = best_subjects
    result["Focus Subject"] = weak_subjects

    remarks, parent_msgs, plans = [], [], []
    for _, row in result.iterrows():
        name = safe_name(row)
        avg = float(row["Average"])
        att = attendance_value(row)
        best = row["Strong Subject"]
        weak = row["Focus Subject"]
        remarks.append(generate_remark(name, avg, best, weak, att))
        parent_msgs.append(generate_parent_message(name, avg, weak, att))
        plans.append(generate_action_plan(name, avg, weak, att))

    result["AI Report Card Remark"] = remarks
    result["Parent Message"] = parent_msgs
    result["Improvement Action Plan"] = plans
    return result, subject_cols


def to_excel_bytes(df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="AI Reports")
        ws = writer.sheets["AI Reports"]
        for column_cells in ws.columns:
            max_len = max(len(str(cell.value)) if cell.value is not None else 0 for cell in column_cells)
            ws.column_dimensions[column_cells[0].column_letter].width = min(max(max_len + 2, 12), 45)
    return output.getvalue()


def get_row_value(row, possible_names, default=""):
    """Safely read a value from a student row using possible column names."""
    for key in possible_names:
        if key in row and pd.notna(row[key]):
            return str(row[key]).strip()
    return default


def student_profile(row):
    name = safe_name(row)
    class_name = get_row_value(row, ["Class", "class", "Grade", "grade"], "-")
    roll_no = get_row_value(row, ["Roll No", "Roll", "roll no", "roll"], "-")
    section = get_row_value(row, ["Section", "section"], "-")
    attendance = get_row_value(row, ["Attendance", "attendance", "Attendance %", "attendance %"], "-")
    return name, class_name, roll_no, section, attendance


def create_personalized_report_card(row: pd.Series, subject_cols: list[str], school_name="Dhotemaths Academy") -> bytes:
    """Create one personalized student report card PDF."""
    name, class_name, roll_no, section, attendance = student_profile(row)
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()

    # Header
    pdf.set_fill_color(35, 86, 160)
    pdf.rect(0, 0, 210, 28, "F")
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Arial", "B", 18)
    pdf.cell(0, 10, clean_pdf_text(school_name), ln=True, align="C")
    pdf.set_font("Arial", "", 11)
    pdf.cell(0, 7, "Personalized AI Report Card", ln=True, align="C")
    pdf.ln(14)

    # Student details box
    pdf.set_text_color(0, 0, 0)
    pdf.set_font("Arial", "B", 13)
    pdf.cell(0, 8, "Student Profile", ln=True)
    pdf.set_font("Arial", "", 11)
    pdf.set_fill_color(240, 245, 255)
    pdf.cell(95, 9, clean_pdf_text(f"Student Name: {name}"), border=1, fill=True)
    pdf.cell(95, 9, clean_pdf_text(f"Class: {class_name}   Section: {section}"), border=1, fill=True, ln=True)
    pdf.cell(95, 9, clean_pdf_text(f"Roll No: {roll_no}"), border=1, fill=True)
    pdf.cell(95, 9, clean_pdf_text(f"Attendance: {attendance}"), border=1, fill=True, ln=True)
    pdf.ln(5)

    # Performance summary
    pdf.set_font("Arial", "B", 13)
    pdf.cell(0, 8, "Performance Summary", ln=True)
    pdf.set_font("Arial", "B", 11)
    pdf.set_fill_color(230, 230, 230)
    pdf.cell(47.5, 9, "Total", border=1, align="C", fill=True)
    pdf.cell(47.5, 9, "Average", border=1, align="C", fill=True)
    pdf.cell(47.5, 9, "Grade", border=1, align="C", fill=True)
    pdf.cell(47.5, 9, "Level", border=1, align="C", fill=True, ln=True)
    pdf.set_font("Arial", "", 11)
    pdf.cell(47.5, 9, str(row.get("Total", "")), border=1, align="C")
    pdf.cell(47.5, 9, f"{row.get('Average', '')}%", border=1, align="C")
    pdf.cell(47.5, 9, str(row.get("Grade", "")), border=1, align="C")
    pdf.cell(47.5, 9, clean_pdf_text(row.get("Performance Level", "")), border=1, align="C", ln=True)
    pdf.ln(5)

    # Subject marks table
    pdf.set_font("Arial", "B", 13)
    pdf.cell(0, 8, "Subject-wise Marks", ln=True)
    pdf.set_font("Arial", "B", 11)
    pdf.set_fill_color(230, 230, 230)
    pdf.cell(100, 8, "Subject", border=1, fill=True)
    pdf.cell(45, 8, "Marks", border=1, align="C", fill=True)
    pdf.cell(45, 8, "Status", border=1, align="C", fill=True, ln=True)
    pdf.set_font("Arial", "", 11)
    for sub in subject_cols:
        mark = float(row.get(sub, 0))
        status = "Strong" if sub == row.get("Strong Subject", "") else "Focus" if sub == row.get("Focus Subject", "") else "Good"
        pdf.cell(100, 8, clean_pdf_text(sub), border=1)
        pdf.cell(45, 8, str(int(mark) if mark.is_integer() else mark), border=1, align="C")
        pdf.cell(45, 8, clean_pdf_text(status), border=1, align="C", ln=True)
    pdf.ln(5)

    # AI personalized sections
    sections = [
        ("Personalized Report Card Remark", row.get("AI Report Card Remark", "")),
        ("Strength", f"Best performance is observed in {row.get('Strong Subject', '')}."),
        ("Area for Improvement", f"More practice is required in {row.get('Focus Subject', '')}."),
        ("Personalized Improvement Plan", row.get("Improvement Action Plan", "")),
        ("Message for Parents", row.get("Parent Message", "")),
    ]
    for title, text in sections:
        pdf.set_font("Arial", "B", 12)
        pdf.set_fill_color(245, 248, 255)
        pdf.cell(0, 8, title, border=1, fill=True, ln=True)
        pdf.set_font("Arial", "", 11)
        safe_text = str(text).encode("latin-1", "replace").decode("latin-1")
        pdf.multi_cell(0, 7, safe_text, border=1)
        pdf.ln(3)

    # Signature area
    pdf.ln(6)
    pdf.set_font("Arial", "", 11)
    pdf.cell(95, 8, "Class Teacher Signature: __________________", ln=False)
    pdf.cell(95, 8, "Principal Signature: __________________", ln=True)
    pdf.ln(4)
    pdf.set_font("Arial", "I", 9)
    pdf.cell(0, 7, f"Generated on {datetime.now().strftime('%d-%m-%Y')} | {CREATOR}", ln=True, align="C")
    return pdf_to_bytes(pdf)


def create_all_report_cards_pdf(df: pd.DataFrame, subject_cols: list[str], school_name="Dhotemaths Academy") -> bytes:
    """Create one combined PDF containing personalized report cards for all students."""
    combined = FPDF()
    # Simpler combined generation to avoid external PDF merge dependency.
    combined.set_auto_page_break(auto=True, margin=12)
    for _, row in df.iterrows():
        name, class_name, roll_no, section, attendance = student_profile(row)
        combined.add_page()
        combined.set_fill_color(35, 86, 160)
        combined.rect(0, 0, 210, 28, "F")
        combined.set_text_color(255, 255, 255)
        combined.set_font("Arial", "B", 18)
        combined.cell(0, 10, clean_pdf_text(school_name), ln=True, align="C")
        combined.set_font("Arial", "", 11)
        combined.cell(0, 7, "Personalized AI Report Card", ln=True, align="C")
        combined.ln(14)
        combined.set_text_color(0, 0, 0)
        combined.set_font("Arial", "B", 13)
        combined.cell(0, 8, "Student Profile", ln=True)
        combined.set_font("Arial", "", 11)
        combined.set_fill_color(240, 245, 255)
        combined.cell(95, 9, clean_pdf_text(f"Student Name: {name}"), border=1, fill=True)
        combined.cell(95, 9, clean_pdf_text(f"Class: {class_name}   Section: {section}"), border=1, fill=True, ln=True)
        combined.cell(95, 9, clean_pdf_text(f"Roll No: {roll_no}"), border=1, fill=True)
        combined.cell(95, 9, clean_pdf_text(f"Attendance: {attendance}"), border=1, fill=True, ln=True)
        combined.ln(5)
        combined.set_font("Arial", "B", 13)
        combined.cell(0, 8, "Performance Summary", ln=True)
        combined.set_font("Arial", "B", 11)
        combined.set_fill_color(230, 230, 230)
        for h in ["Total", "Average", "Grade", "Level"]:
            combined.cell(47.5, 9, h, border=1, align="C", fill=True)
        combined.ln()
        combined.set_font("Arial", "", 11)
        for v in [row.get("Total", ""), f"{row.get('Average', '')}%", row.get("Grade", ""), row.get("Performance Level", "")]:
            combined.cell(47.5, 9, str(v), border=1, align="C")
        combined.ln(14)
        combined.set_font("Arial", "B", 13)
        combined.cell(0, 8, "Subject-wise Marks", ln=True)
        combined.set_font("Arial", "B", 11)
        combined.set_fill_color(230, 230, 230)
        combined.cell(100, 8, "Subject", border=1, fill=True)
        combined.cell(45, 8, "Marks", border=1, align="C", fill=True)
        combined.cell(45, 8, "Status", border=1, align="C", fill=True, ln=True)
        combined.set_font("Arial", "", 11)
        for sub in subject_cols:
            mark = float(row.get(sub, 0))
            status = "Strong" if sub == row.get("Strong Subject", "") else "Focus" if sub == row.get("Focus Subject", "") else "Good"
            combined.cell(100, 8, clean_pdf_text(sub), border=1)
            combined.cell(45, 8, str(int(mark) if mark.is_integer() else mark), border=1, align="C")
            combined.cell(45, 8, clean_pdf_text(status), border=1, align="C", ln=True)
        combined.ln(5)
        for title, text in [
            ("Personalized Report Card Remark", row.get("AI Report Card Remark", "")),
            ("Personalized Improvement Plan", row.get("Improvement Action Plan", "")),
            ("Message for Parents", row.get("Parent Message", "")),
        ]:
            combined.set_font("Arial", "B", 12)
            combined.set_fill_color(245, 248, 255)
            combined.cell(0, 8, title, border=1, fill=True, ln=True)
            combined.set_font("Arial", "", 11)
            safe_text = str(text).encode("latin-1", "replace").decode("latin-1")
            combined.multi_cell(0, 7, safe_text, border=1)
            combined.ln(3)
        combined.ln(6)
        combined.set_font("Arial", "", 11)
        combined.cell(95, 8, "Class Teacher Signature: __________________", ln=False)
        combined.cell(95, 8, "Principal Signature: __________________", ln=True)
        combined.ln(4)
        combined.set_font("Arial", "I", 9)
        combined.cell(0, 7, f"Generated on {datetime.now().strftime('%d-%m-%Y')} | {CREATOR}", ln=True, align="C")
    return pdf_to_bytes(combined)


def create_report_cards_zip(df: pd.DataFrame, subject_cols: list[str], school_name="Dhotemaths Academy") -> bytes:
    """Create a zip file with separate PDF report card for each student."""
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for i, (_, row) in enumerate(df.iterrows(), start=1):
            name = safe_name(row)
            filename_name = "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in name).strip("_") or f"student_{i}"
            pdf_bytes = create_personalized_report_card(row, subject_cols, school_name)
            zf.writestr(f"{i:02d}_{filename_name}_report_card.pdf", pdf_bytes)
    return zip_buffer.getvalue()


def sample_data():
    return pd.DataFrame({
        "Student Name": ["Rahul Patil", "Priya Sharma", "Aarav Deshmukh", "Sneha Jadhav", "Ishaan Kale"],
        "Class": ["5", "5", "5", "5", "5"],
        "Maths": [85, 62, 38, 91, 74],
        "Science": [78, 68, 42, 88, 70],
        "English": [90, 72, 45, 95, 65],
        "Attendance": [95, 88, 76, 98, 84],
    })

# -----------------------------
# UI
# -----------------------------

st.title("🎓 DMA AI Student Performance Analyzer")
st.caption("Upload one Excel/CSV file and automatically generate remarks, parent messages, action plans, class analytics, and personalized PDF report cards.")

with st.sidebar:
    st.header("Demo Steps")
    st.write("1. Upload Excel/CSV")
    st.write("2. Click Generate")
    st.write("3. Download Excel + personalized PDF report cards")
    st.divider()
    st.download_button(
        "⬇️ Download Sample CSV",
        data=sample_data().to_csv(index=False).encode("utf-8"),
        file_name="sample_student_marks.csv",
        mime="text/csv",
    )

uploaded = st.file_uploader("Upload marks file", type=["csv", "xlsx"])

if uploaded is None:
    st.info("For quick demo, use the sample data below or upload your own file.")
    df_input = sample_data()
else:
    if uploaded.name.lower().endswith(".csv"):
        df_input = pd.read_csv(uploaded)
    else:
        df_input = pd.read_excel(uploaded)

st.subheader("Input Data")
st.dataframe(df_input, use_container_width=True)

school_name = st.text_input("School/Academy Name for Report Card", value="Dhotemaths Academy")

if st.button("✨ Generate AI Reports", type="primary"):
    try:
        result, subject_cols = analyze_students(df_input)
        st.success("Reports generated successfully with minimal teacher input!")

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Students", len(result))
        c2.metric("Class Average", f"{result['Average'].mean():.2f}%")
        c3.metric("Highest Average", f"{result['Average'].max():.2f}%")
        c4.metric("At Risk Students", int((result["Performance Level"] == "At Risk").sum()))

        st.subheader("Class Analytics")
        col1, col2 = st.columns(2)
        name_col = "Student Name" if "Student Name" in result.columns else "Name" if "Name" in result.columns else None
        with col1:
            st.write("Top Performers")
            top_cols = ([name_col] if name_col else []) + ["Average", "Grade", "Performance Level"]
            st.dataframe(result.sort_values("Average", ascending=False).head(5)[top_cols], use_container_width=True)
        with col2:
            st.write("Students Needing Support")
            support_cols = ([name_col] if name_col else []) + ["Average", "Focus Subject", "Improvement Action Plan"]
            st.dataframe(result.sort_values("Average", ascending=True).head(5)[support_cols], use_container_width=True)

        st.subheader("Subject-wise Average")
        subject_avg = result[subject_cols].mean().sort_values(ascending=False)
        fig, ax = plt.subplots()
        ax.bar(subject_avg.index, subject_avg.values)
        ax.set_ylabel("Average Marks")
        ax.set_xlabel("Subjects")
        ax.set_title("Subject-wise Class Average")
        plt.xticks(rotation=25)
        st.pyplot(fig)

        st.subheader("Generated Student Reports")
        st.dataframe(result, use_container_width=True)

        st.subheader("Personalized PDF Report Cards")

        excel_bytes = to_excel_bytes(result)
        combined_pdf_bytes = create_all_report_cards_pdf(result, subject_cols, school_name)
        zip_pdf_bytes = create_report_cards_zip(result, subject_cols, school_name)

        d1, d2, d3 = st.columns(3)
        d1.download_button("⬇️ Download Full Excel Report", excel_bytes, "ai_student_reports.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        d2.download_button("⬇️ Download Combined PDF Report Cards", combined_pdf_bytes, "personalized_report_cards_all_students.pdf", mime="application/pdf")
        d3.download_button("⬇️ Download Separate PDF Report Cards ZIP", zip_pdf_bytes, "individual_student_report_cards.zip", mime="application/zip")

        st.write("Preview / download individual report cards:")
        for idx, row in result.iterrows():
            student_name = safe_name(row)
            single_pdf = create_personalized_report_card(row, subject_cols, school_name)
            st.download_button(
                f"Download {student_name}'s Report Card PDF",
                single_pdf,
                file_name=f"{student_name.replace(' ', '_')}_report_card.pdf",
                mime="application/pdf",
                key=f"single_pdf_{idx}",
            )

    except Exception as e:
        st.error(f"Error: {e}")
        st.warning("Required columns: Student Name/Name and subject marks columns like Maths, Science, English. Attendance is optional.")
