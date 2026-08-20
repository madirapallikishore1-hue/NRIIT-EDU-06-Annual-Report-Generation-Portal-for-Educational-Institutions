import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
from io import BytesIO

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle
)


# ============================================================
# PAGE CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="NRIIT-EDU-06",
    page_icon="🎓",
    layout="wide"
)


# ============================================================
# YELLOW THEME
# ============================================================

st.markdown("""
<style>

    /* ========================================================
       MAIN APPLICATION
       ======================================================== */

    .stApp {
        background-color: #FFFDE7;
    }

    .main {
        background-color: #FFFDE7;
    }

    /* ========================================================
       SIDEBAR
       ======================================================== */

    [data-testid="stSidebar"] {
        background-color: #FFF8C4;
        border-right: 2px solid #FBC02D;
    }

    [data-testid="stSidebar"] h1,
    [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3 {
        color: #6D4C00 !important;
    }

    [data-testid="stSidebar"] label {
        color: #5D4300 !important;
        font-weight: 600;
    }

    /* ========================================================
       HEADINGS
       ======================================================== */

    h1 {
        color: #6D4C00 !important;
        font-weight: 700 !important;
    }

    h2 {
        color: #8D6E00 !important;
        font-weight: 650 !important;
    }

    h3 {
        color: #9E7700 !important;
    }

    /* ========================================================
       CAPTION
       ======================================================== */

    .stCaption {
        color: #806A20 !important;
    }

    /* ========================================================
       METRIC CARDS
       ======================================================== */

    [data-testid="stMetric"] {
        background-color: #FFF8C4;
        border: 1px solid #FBC02D;
        border-radius: 14px;
        padding: 18px;
        box-shadow: 0 2px 6px rgba(109, 76, 0, 0.12);
    }

    [data-testid="stMetricLabel"] {
        color: #6D4C00 !important;
        font-weight: 600 !important;
    }

    [data-testid="stMetricValue"] {
        color: #8D6E00 !important;
        font-weight: 700 !important;
    }

    /* ========================================================
       BUTTONS
       ======================================================== */

    .stButton > button {
        background-color: #FBC02D;
        color: #3E3000;
        border: none;
        border-radius: 9px;
        padding: 9px 22px;
        font-weight: 700;
        transition: 0.3s;
    }

    .stButton > button:hover {
        background-color: #F9A825;
        color: #2E2200;
        border: none;
    }

    /* ========================================================
       DOWNLOAD BUTTONS
       ======================================================== */

    .stDownloadButton > button {
        background-color: #F9A825;
        color: #3E3000;
        border: none;
        border-radius: 9px;
        padding: 9px 20px;
        font-weight: 700;
    }

    .stDownloadButton > button:hover {
        background-color: #F57F17;
        color: white;
    }

    /* ========================================================
       TEXT INPUT
       ======================================================== */

    div[data-baseweb="input"] {
        border-radius: 8px;
    }

    div[data-baseweb="input"] > div {
        border-color: #FBC02D !important;
        background-color: #FFFDF2;
    }

    input {
        border-radius: 8px !important;
    }

    /* ========================================================
       SELECT BOX
       ======================================================== */

    div[data-baseweb="select"] > div {
        border-color: #FBC02D !important;
        border-radius: 8px !important;
        background-color: #FFFDF2;
    }

    /* ========================================================
       FILE UPLOADER
       ======================================================== */

    [data-testid="stFileUploader"] {
        background-color: #FFF9C4;
        border: 2px dashed #FBC02D;
        border-radius: 12px;
        padding: 12px;
    }

    /* ========================================================
       DATAFRAME
       ======================================================== */

    [data-testid="stDataFrame"] {
        border: 1px solid #FBC02D;
        border-radius: 10px;
    }

    /* ========================================================
       ALERT BOXES
       ======================================================== */

    [data-testid="stAlert"] {
        border-radius: 10px;
    }

    /* ========================================================
       RADIO BUTTONS
       ======================================================== */

    div[role="radiogroup"] label {
        color: #5D4300 !important;
    }

    /* ========================================================
       EXPANDERS
       ======================================================== */

    [data-testid="stExpander"] {
        border: 1px solid #FBC02D;
        border-radius: 10px;
        background-color: #FFFDE7;
    }

    /* ========================================================
       HORIZONTAL LINE
       ======================================================== */

    hr {
        border-color: #FBC02D;
    }

</style>
""", unsafe_allow_html=True)


# ============================================================
# LOGIN
# ============================================================

def login():

    st.title("🎓 NRIIT-EDU-06")
    st.subheader("Annual Report Generation Portal")

    with st.form("login"):

        username = st.text_input("Username")

        password = st.text_input(
            "Password",
            type="password"
        )

        if st.form_submit_button("Login"):

            if username == "admin" and password == "admin123":

                st.session_state.logged_in = True
                st.rerun()

            else:

                st.error(
                    "Invalid username or password."
                )


# ============================================================
# CLEAN DATA
# ============================================================

def clean_data(df):

    df = df.copy()

    df = df.dropna(how="all")

    df = df.dropna(axis=1, how="all")

    df.columns = (
        df.columns.astype(str)
        .str.strip()
        .str.replace(" ", "_", regex=False)
        .str.replace("-", "_", regex=False)
    )

    for c in df.select_dtypes(include="object").columns:

        df[c] = (
            df[c]
            .astype(str)
            .str.strip()
        )

    return df


# ============================================================
# READ CSV / EXCEL
# ============================================================

def read_file(file):

    try:

        name = file.name.lower()

        if name.endswith(".csv"):

            return pd.read_csv(file)

        if name.endswith((".xlsx", ".xls")):

            return pd.read_excel(file)

        st.error(
            "Upload a CSV or Excel file."
        )

    except Exception as e:

        st.error(
            f"File error: {e}"
        )

    return None


# ============================================================
# FIND COLUMN
# ============================================================

def find_column(df, names):

    norm = {
        str(c)
        .lower()
        .replace("_", "")
        .replace(" ", "")
        .replace("-", ""): c
        for c in df.columns
    }

    for name in names:

        key = (
            name
            .lower()
            .replace("_", "")
            .replace(" ", "")
            .replace("-", "")
        )

        if key in norm:

            return norm[key]

    return None


# ============================================================
# STUDENT ANALYSIS
# ============================================================

def student_analysis(df):

    st.header("👨‍🎓 Student Analysis")

    dept, marks, result = (
        find_column(df, x)
        for x in [
            ["Department", "Dept", "Branch"],
            ["Marks", "Score", "Total_Marks"],
            ["Result", "Status"]
        ]
    )

    a, b, c, d = st.columns(4)

    a.metric(
        "Total Students",
        len(df)
    )

    if marks:

        v = pd.to_numeric(
            df[marks],
            errors="coerce"
        )

        b.metric(
            "Average Marks",
            f"{v.mean():.2f}"
        )

        c.metric(
            "Highest Marks",
            f"{v.max():.2f}"
        )

    else:

        b.metric(
            "Average Marks",
            "N/A"
        )

        c.metric(
            "Highest Marks",
            "N/A"
        )

    if result:

        p = (
            df[result]
            .astype(str)
            .str.lower()
            .eq("pass")
            .sum()
        )

        d.metric(
            "Pass Percentage",
            f"{p / len(df) * 100:.2f}%"
            if len(df)
            else "0%"
        )

    if dept:

        counts = df[dept].value_counts()

        st.dataframe(
            counts.rename(
                "Students"
            ).to_frame(),
            use_container_width=True
        )

        fig, ax = plt.subplots()

        counts.plot(
            kind="bar",
            ax=ax
        )

        ax.set_title(
            "Department-wise Students"
        )

        ax.set_ylabel(
            "Students"
        )

        plt.xticks(
            rotation=45
        )

        plt.tight_layout()

        st.pyplot(fig)


# ============================================================
# DEPARTMENT ANALYSIS
# ============================================================

def department_analysis(df):

    st.header("🏫 Department Analysis")

    dept = find_column(
        df,
        ["Department", "Dept", "Branch"]
    )

    marks = find_column(
        df,
        ["Marks", "Score"]
    )

    result = find_column(
        df,
        ["Result", "Status"]
    )

    if not dept:

        st.warning(
            "Department / Branch column not found."
        )

        return

    s = (
        df.groupby(dept)
        .size()
        .rename("Students")
        .to_frame()
    )

    if marks:

        v = pd.to_numeric(
            df[marks],
            errors="coerce"
        )

        s["Average_Marks"] = (
            v.groupby(df[dept])
            .mean()
        )

    if result:

        passed = (
            df[result]
            .astype(str)
            .str.lower()
            .eq("pass")
        )

        s["Pass_Percentage"] = (
            passed.groupby(df[dept])
            .mean() * 100
        )

    st.dataframe(
        s.round(2),
        use_container_width=True
    )


# ============================================================
# ATTENDANCE ANALYSIS
# ============================================================

def attendance_analysis(df):

    st.header("📅 Attendance Analysis")

    att = find_column(
        df,
        [
            "Attendance",
            "Attendance_Percentage",
            "Attendance_%"
        ]
    )

    dept = find_column(
        df,
        [
            "Department",
            "Dept",
            "Branch"
        ]
    )

    if not att:

        st.warning(
            "Attendance column not found."
        )

        return

    v = pd.to_numeric(
        df[att],
        errors="coerce"
    )

    a, b, c = st.columns(3)

    a.metric(
        "Average Attendance",
        f"{v.mean():.2f}%"
    )

    b.metric(
        "Highest Attendance",
        f"{v.max():.2f}%"
    )

    c.metric(
        "Below 75%",
        int((v < 75).sum())
    )

    if dept:

        avg = (
            v.groupby(df[dept])
            .mean()
        )

        st.dataframe(
            avg.rename(
                "Average Attendance"
            ).to_frame().round(2),
            use_container_width=True
        )

        fig, ax = plt.subplots()

        avg.plot(
            kind="bar",
            ax=ax
        )

        ax.set_title(
            "Department-wise Attendance"
        )

        ax.set_ylabel(
            "Attendance %"
        )

        plt.xticks(
            rotation=45
        )

        plt.tight_layout()

        st.pyplot(fig)


# ============================================================
# RESULT ANALYSIS
# ============================================================

def result_analysis(df):

    st.header("📊 Result Analysis")

    result = find_column(
        df,
        ["Result", "Status"]
    )

    marks = find_column(
        df,
        ["Marks", "Score"]
    )

    if result:

        counts = (
            df[result]
            .astype(str)
            .str.title()
            .value_counts()
        )

        st.dataframe(
            counts.rename(
                "Students"
            ).to_frame(),
            use_container_width=True
        )

        fig, ax = plt.subplots()

        counts.plot(
            kind="pie",
            autopct="%1.1f%%",
            ax=ax
        )

        ax.set_ylabel("")

        ax.set_title(
            "Result Distribution"
        )

        st.pyplot(fig)

    if marks:

        v = pd.to_numeric(
            df[marks],
            errors="coerce"
        )

        st.dataframe(
            v.describe()
            .to_frame("Value")
            .round(2),
            use_container_width=True
        )


# ============================================================
# FACULTY ANALYSIS
# ============================================================

def faculty_analysis(df):

    st.header("👩‍🏫 Faculty Analysis")

    dept = find_column(
        df,
        ["Department", "Dept", "Branch"]
    )

    qual = find_column(
        df,
        ["Qualification", "Degree"]
    )

    exp = find_column(
        df,
        [
            "Experience",
            "Experience_Years"
        ]
    )

    st.metric(
        "Total Faculty Records",
        len(df)
    )

    if dept:

        st.dataframe(
            df[dept]
            .value_counts()
            .rename("Faculty")
            .to_frame(),
            use_container_width=True
        )

    if qual:

        st.dataframe(
            df[qual]
            .value_counts()
            .rename("Faculty")
            .to_frame(),
            use_container_width=True
        )

    if exp:

        v = pd.to_numeric(
            df[exp],
            errors="coerce"
        )

        st.metric(
            "Average Experience",
            f"{v.mean():.2f} Years"
        )


# ============================================================
# PLACEMENT ANALYSIS
# ============================================================

def placement_analysis(df):

    st.header("💼 Placement Analysis")

    placed = find_column(
        df,
        [
            "Placed",
            "Placement_Status"
        ]
    )

    package = find_column(
        df,
        [
            "Package",
            "Salary",
            "CTC"
        ]
    )

    company = find_column(
        df,
        [
            "Company",
            "Company_Name"
        ]
    )

    if placed:

        p = (
            df[placed]
            .astype(str)
            .str.lower()
            .isin(
                [
                    "yes",
                    "placed",
                    "true",
                    "1"
                ]
            )
        )

        st.metric(
            "Placement Percentage",
            f"{p.mean() * 100:.2f}%"
        )

    if package:

        v = pd.to_numeric(
            df[package],
            errors="coerce"
        )

        a, b = st.columns(2)

        a.metric(
            "Average Package",
            f"{v.mean():.2f}"
        )

        b.metric(
            "Highest Package",
            f"{v.max():.2f}"
        )

    if company:

        st.dataframe(
            df[company]
            .value_counts()
            .rename("Students")
            .to_frame(),
            use_container_width=True
        )


# ============================================================
# ADMISSION ANALYSIS
# ============================================================

def admission_analysis(df):

    st.header("📝 Admission Analysis")

    dept = find_column(
        df,
        [
            "Department",
            "Dept",
            "Branch"
        ]
    )

    status = find_column(
        df,
        [
            "Admission_Status",
            "Status"
        ]
    )

    st.metric(
        "Admission Records",
        len(df)
    )

    if dept:

        st.dataframe(
            df[dept]
            .value_counts()
            .rename("Admissions")
            .to_frame(),
            use_container_width=True
        )

    if status:

        st.dataframe(
            df[status]
            .value_counts()
            .rename("Students")
            .to_frame(),
            use_container_width=True
        )


# ============================================================
# INTERACTIVE CHARTS
# ============================================================

def interactive_charts(df):

    st.header("📈 Interactive Charts")

    nums = df.select_dtypes(
        include="number"
    ).columns.tolist()

    if not nums:

        st.warning(
            "No numeric columns found."
        )

        return

    selected = st.selectbox(
        "Select numeric column",
        nums
    )

    st.bar_chart(
        df[selected]
    )

    if len(nums) >= 2:

        x = st.selectbox(
            "X-axis",
            nums,
            key="x"
        )

        y = st.selectbox(
            "Y-axis",
            nums,
            key="y"
        )

        st.line_chart(
            df[[x, y]]
        )


# ============================================================
# CREATE PDF
# ============================================================

def create_pdf(df, year):

    out = BytesIO()

    doc = SimpleDocTemplate(
        out,
        pagesize=A4
    )

    styles = getSampleStyleSheet()

    # Yellow PDF colors
    styles["Title"].textColor = colors.HexColor("#6D4C00")
    styles["Heading2"].textColor = colors.HexColor("#8D6E00")

    story = []

    story += [

        Paragraph(
            f"NRIIT ANNUAL REPORT - {year}",
            styles["Title"]
        ),

        Spacer(1, 15),

        Paragraph(
            "Annual Report Generation Portal",
            styles["Heading2"]
        ),

        Spacer(1, 15),

        Paragraph(
            f"Total Records: {len(df)}",
            styles["Normal"]
        )
    ]

    marks = find_column(
        df,
        ["Marks", "Score"]
    )

    result = find_column(
        df,
        ["Result", "Status"]
    )

    att = find_column(
        df,
        [
            "Attendance",
            "Attendance_Percentage"
        ]
    )

    if marks:

        v = pd.to_numeric(
            df[marks],
            errors="coerce"
        )

        story.append(
            Paragraph(
                f"Average Marks: {v.mean():.2f}",
                styles["Normal"]
            )
        )

    if result:

        p = (
            df[result]
            .astype(str)
            .str.lower()
            .eq("pass")
            .sum()
        )

        pct = (
            p / len(df) * 100
            if len(df)
            else 0
        )

        story.append(
            Paragraph(
                f"Pass Percentage: {pct:.2f}%",
                styles["Normal"]
            )
        )

    if att:

        v = pd.to_numeric(
            df[att],
            errors="coerce"
        )

        story.append(
            Paragraph(
                f"Average Attendance: {v.mean():.2f}%",
                styles["Normal"]
            )
        )

    # First 25 records
    small = (
        df.head(25)
        .fillna("")
        .astype(str)
    )

    data = (
        [list(small.columns)]
        + small.values.tolist()
    )

    table = Table(
        data,
        repeatRows=1
    )

    table.setStyle(
        TableStyle(
            [

                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor("#FBC02D")
                ),

                (
                    "TEXTCOLOR",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor("#3E3000")
                ),

                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.5,
                    colors.HexColor("#D6A900")
                ),

                (
                    "FONTSIZE",
                    (0, 0),
                    (-1, -1),
                    7
                )
            ]
        )
    )

    story += [
        Spacer(1, 15),
        table
    ]

    doc.build(story)

    return out.getvalue()


# ============================================================
# CREATE EXCEL
# ============================================================

def create_excel(df):

    out = BytesIO()

    with pd.ExcelWriter(
        out,
        engine="openpyxl"
    ) as writer:

        df.to_excel(
            writer,
            index=False,
            sheet_name="Annual_Report"
        )

    return out.getvalue()


# ============================================================
# KPI DASHBOARD
# ============================================================

def kpi_dashboard(df, year):

    st.header("📊 KPI Dashboard")

    result = find_column(
        df,
        ["Result", "Status"]
    )

    marks = find_column(
        df,
        ["Marks", "Score"]
    )

    att = find_column(
        df,
        [
            "Attendance",
            "Attendance_Percentage"
        ]
    )

    a, b, c, d = st.columns(4)

    a.metric(
        "Total Records",
        len(df)
    )

    if result:

        p = (
            df[result]
            .astype(str)
            .str.lower()
            .eq("pass")
            .sum()
        )

        b.metric(
            "Pass Percentage",
            f"{p / len(df) * 100:.2f}%"
            if len(df)
            else "0%"
        )

    else:

        b.metric(
            "Pass Percentage",
            "N/A"
        )

    if marks:

        v = pd.to_numeric(
            df[marks],
            errors="coerce"
        )

        c.metric(
            "Average Marks",
            f"{v.mean():.2f}"
        )

    else:

        c.metric(
            "Average Marks",
            "N/A"
        )

    if att:

        v = pd.to_numeric(
            df[att],
            errors="coerce"
        )

        d.metric(
            "Average Attendance",
            f"{v.mean():.2f}%"
        )

    else:

        d.metric(
            "Attendance",
            "N/A"
        )

    st.subheader(
        "📄 Generate Annual Report"
    )

    a, b = st.columns(2)

    a.download_button(
        "⬇️ Download PDF",
        create_pdf(df, year),
        f"NRIIT_Annual_Report_{year}.pdf",
        "application/pdf"
    )

    b.download_button(
        "⬇️ Download Excel",
        create_excel(df),
        f"NRIIT_Annual_Report_{year}.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ============================================================
# SEARCH AND FILTERING
# ============================================================

def search_filter(df):

    st.header(
        "🔎 Search and Filtering"
    )

    q = st.text_input(
        "Search any value"
    )

    filtered = df

    if q:

        mask = (
            df.astype(str)
            .apply(
                lambda row:
                row.str.contains(
                    q,
                    case=False,
                    na=False
                ).any(),
                axis=1
            )
        )

        filtered = df[mask]

    st.write(
        f"Showing {len(filtered)} "
        f"of {len(df)} records"
    )

    st.dataframe(
        filtered,
        use_container_width=True,
        height=600
    )


# ============================================================
# DATA VALIDATION
# ============================================================

def validation(df):

    st.header(
        "✅ Data Validation"
    )

    missing = df.isnull().sum()

    missing = missing[
        missing > 0
    ]

    if len(missing):

        st.warning(
            "Missing values found."
        )

        st.dataframe(
            missing
            .rename("Missing Values")
            .to_frame()
        )

    else:

        st.success(
            "No missing values found."
        )

    dup = df.duplicated().sum()

    if dup:

        st.warning(
            f"{dup} duplicate records found."
        )

    else:

        st.success(
            "No duplicate records found."
        )

    id_col = find_column(
        df,
        [
            "Student_ID",
            "StudentID",
            "S.No",
            "Sl_No",
            "Serial_No"
        ]
    )

    if id_col:

        ids = pd.to_numeric(
            df[id_col],
            errors="coerce"
        )

        st.subheader(
            "🔢 Student ID Validation"
        )

        st.write(
            f"Minimum ID: {ids.min()}"
        )

        st.write(
            f"Maximum ID: {ids.max()}"
        )

        st.write(
            f"Total IDs: {ids.notna().sum()}"
        )


# ============================================================
# YEAR COMPARISON
# ============================================================

def year_comparison():

    st.header(
        "📊 Year-to-Year Comparison"
    )

    old = st.file_uploader(
        "Previous Academic Year",
        type=[
            "csv",
            "xlsx",
            "xls"
        ],
        key="old"
    )

    new = st.file_uploader(
        "Current Academic Year",
        type=[
            "csv",
            "xlsx",
            "xls"
        ],
        key="new"
    )

    if old and new:

        olddf = clean_data(
            read_file(old)
        )

        newdf = clean_data(
            read_file(new)
        )

        a, b, c = st.columns(3)

        a.metric(
            "Previous Year Students",
            len(olddf)
        )

        b.metric(
            "Current Year Students",
            len(newdf)
        )

        c.metric(
            "Change",
            len(newdf) - len(olddf)
        )

        st.bar_chart(
            pd.DataFrame(
                {
                    "Students": [
                        len(olddf),
                        len(newdf)
                    ]
                },
                index=[
                    "Previous Year",
                    "Current Year"
                ]
            )
        )


# ============================================================
# MAIN
# ============================================================

def main():

    if "logged_in" not in st.session_state:

        st.session_state.logged_in = False

    if not st.session_state.logged_in:

        login()

        return

    # ========================================================
    # SIDEBAR
    # ========================================================

    st.sidebar.title(
        "🎓 NRIIT-EDU-06"
    )

    year = st.sidebar.selectbox(
        "Academic Year",
        [
            "2025-2026",
            "2024-2025",
            "2023-2024",
            "2022-2023"
        ]
    )

    file = st.sidebar.file_uploader(
        "Upload CSV / Excel",
        type=[
            "csv",
            "xlsx",
            "xls"
        ]
    )

    menu = st.sidebar.radio(
        "Modules",
        [
            "KPI Dashboard",
            "Student Analysis",
            "Department Analysis",
            "Attendance Analysis",
            "Result Analysis",
            "Faculty Analysis",
            "Placement Analysis",
            "Admission Analysis",
            "Interactive Charts",
            "Search & Filtering",
            "Data Validation",
            "Year-to-Year Comparison"
        ]
    )

    if st.sidebar.button(
        "Logout"
    ):

        st.session_state.logged_in = False

        st.rerun()

    # ========================================================
    # MAIN TITLE
    # ========================================================

    st.title(
        "🎓 NRIIT Annual Report Generation Portal"
    )

    st.caption(
        f"Academic Year: {year}"
    )

    # ========================================================
    # YEAR COMPARISON
    # ========================================================

    if menu == "Year-to-Year Comparison":

        year_comparison()

        return

    # ========================================================
    # NO FILE
    # ========================================================

    if file is None:

        st.info(
            "Upload your CSV or Excel file from the sidebar."
        )

        return

    try:

        df = read_file(file)

        if df is None:

            return

        df = clean_data(df)

        if df.empty:

            st.error(
                "Uploaded file contains no usable data."
            )

            return

        functions = {

            "KPI Dashboard":
                lambda: kpi_dashboard(df, year),

            "Student Analysis":
                lambda: student_analysis(df),

            "Department Analysis":
                lambda: department_analysis(df),

            "Attendance Analysis":
                lambda: attendance_analysis(df),

            "Result Analysis":
                lambda: result_analysis(df),

            "Faculty Analysis":
                lambda: faculty_analysis(df),

            "Placement Analysis":
                lambda: placement_analysis(df),

            "Admission Analysis":
                lambda: admission_analysis(df),

            "Interactive Charts":
                lambda: interactive_charts(df),

            "Search & Filtering":
                lambda: search_filter(df),

            "Data Validation":
                lambda: validation(df)
        }

        functions[menu]()

    except Exception as e:

        st.error(
            "An error occurred while processing the data."
        )

        st.exception(e)


# ============================================================
# RUN APPLICATION
# ============================================================

if __name__ == "__main__":

    main()