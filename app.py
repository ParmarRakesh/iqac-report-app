import streamlit as st
import pandas as pd
import re
from docx import Document
from io import BytesIO

st.set_page_config(page_title="IQAC Report Generator", layout="wide")

st.title("📄 IQAC Report Generator (Advanced)")

# =========================
# Upload files
# =========================
excel_file = st.file_uploader("Upload Excel File", type=["xlsx"])
template_file = st.file_uploader("Upload Word Template", type=["docx"])

# =========================
# Short name function
# =========================
def auto_short_name(subject):
    words = subject.replace(",", "").split()
    return "".join([w[0] for w in words[:3]]).upper()

# =========================
# Extract placeholders
# =========================
def extract_placeholders(doc):
    text = ""

    for p in doc.paragraphs:
        text += p.text + "\n"

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                text += cell.text + "\n"

    return set(re.findall(r"\{\{(.*?)\}\}", text))

# =========================
# Main Logic
# =========================
if excel_file and template_file:

    df = pd.read_excel(excel_file)

    # Clean data
    df.columns = df.columns.str.strip()
    df["Subject"] = df["Subject"].astype(str).str.strip()
    df["Batch"] = df["Batch"].astype(str).str.strip()
    df["Type"] = df["Type"].astype(str).str.strip().str.lower()
    df["Month"] = df["Month"].astype(str).str.strip()
    df["Count"] = pd.to_numeric(df["Count"], errors="coerce")

    # Month selection
    month = st.selectbox("📅 Select Month", df["Month"].unique())
    df = df[df["Month"] == month]

    doc = Document(template_file)

    placeholders = extract_placeholders(doc)

    st.subheader("🔍 Detected Placeholders")
    st.write(placeholders)

    # =========================
    # SUBJECT MAPPING UI
    # =========================
    st.subheader("🧠 Subject Mapping")

    subjects = df["Subject"].unique()
    mapping = {}

    col1, col2 = st.columns(2)

    with col1:
        st.write("Excel Subjects")

    with col2:
        st.write("Template Code")

    for sub in subjects:
        col1, col2 = st.columns(2)

        with col1:
            st.write(sub)

        with col2:
            default_code = auto_short_name(sub)
            mapping[sub] = st.text_input(
                f"Code for {sub}",
                value=default_code,
                key=sub
            )

    # =========================
    # BUILD DATA PREVIEW
    # =========================
    st.subheader("📊 Preview Data")

    preview_data = []

    for subject, group in df.groupby("Subject"):
        code = mapping[subject]

        lec = group[group["Type"] == "lecture"]["Count"].sum()
        lab = group[group["Type"] == "lab"]["Count"].sum()

        preview_data.append({
            "Subject": subject,
            "Code": code,
            "Lecture": lec,
            "Lab Total": lab,
            "Avg %": group["Avg %"].iloc[0]
        })

    preview_df = pd.DataFrame(preview_data)

    st.dataframe(preview_df, use_container_width=True)

    # =========================
    # GENERATE BUTTON
    # =========================
    if st.button("🚀 Generate Report"):

        data = {}

        # Detect subjects used in template
        subjects_in_template = set()
        for p in placeholders:
            parts = p.split("_")
            if len(parts) >= 2:
                subjects_in_template.add(parts[0])

        # Totals
        total_lectures = 0
        total_labs = 0

        for subject, group in df.groupby("Subject"):
            code = mapping[subject]

            if code in subjects_in_template:
                total_lectures += group[group["Type"] == "lecture"]["Count"].sum()
                total_labs += group[group["Type"] == "lab"]["Count"].sum()

        data["total_lectures"] = str(int(total_lectures))
        data["total_labs"] = str(int(total_labs))
        data["month"] = month

        # Subject data
        for subject, group in df.groupby("Subject"):
            code = mapping[subject]

            lec = group[group["Type"] == "lecture"]["Count"]
            data[f"{code}_lecture"] = str(int(lec.sum()) if not lec.empty else 0)

            lab = group[group["Type"] == "lab"]["Count"]
            data[f"{code}_lab_total"] = str(int(lab.sum()) if not lab.empty else 0)

            for _, row in group[group["Type"] == "lab"].iterrows():
                data[f"{code}_{row['Batch']}"] = str(row["Count"])

            data[f"{code}_avg"] = str(group["Avg %"].iloc[0]) + "%"

        # Replace placeholders
        def replace_text(p):
            for key, val in data.items():
                placeholder = f"{{{{{key}}}}}"
                if placeholder in p.text:
                    p.text = p.text.replace(placeholder, val)

        for p in doc.paragraphs:
            replace_text(p)

        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        replace_text(p)

        # Save file
        output = BytesIO()
        doc.save(output)
        output.seek(0)

        st.success("✅ Report Generated Successfully!")

        st.download_button(
            label="📥 Download Report",
            data=output,
            file_name=f"IQAC_Report_{month}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )