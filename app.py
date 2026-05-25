import streamlit as st
import pandas as pd
import os
import json

from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import (
    SimpleDocTemplate,
    Table,
    TableStyle,
    Paragraph,
    Spacer
)

from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet

# ----------------------------------------------------------
# STREAMLIT CONFIG
# ----------------------------------------------------------

st.set_page_config(
    page_title="Admission Processing System",
    layout="wide"
)

# ----------------------------------------------------------
# FOLDERS
# ----------------------------------------------------------

MASTER_FOLDER = "master_data"
EXPORT_FOLDER = "exports"
SETTINGS_FILE = "settings.json"

MASTER_FILE = os.path.join(
    MASTER_FOLDER,
    "master_file.xlsx"
)

os.makedirs(MASTER_FOLDER, exist_ok=True)
os.makedirs(EXPORT_FOLDER, exist_ok=True)

# ----------------------------------------------------------
# USERS
# ----------------------------------------------------------

USERS = {
    "admin": {
        "password": "admin123",
        "role": "admin"
    },

    "coordinator": {
        "password": "course123",
        "role": "coordinator"
    }
}

# ----------------------------------------------------------
# SETTINGS
# ----------------------------------------------------------

DEFAULT_SETTINGS = {

    "master_upload_enabled": False,

    "master_print_enabled": False,

    "merit_enabled": False,

    "merit_list_no": 1,

    "merit_date": "",

    "instructions": """1. Admission is subject to verification of original documents.
2. Candidate must complete admission within prescribed dates.
3. College reserves the right to correct any inadvertent error in the list.""",

    "signatory_1": "Admission Committee",

    "signatory_2": "Vice Principal",

    "signatory_3": "Principal"
}

# ----------------------------------------------------------
# REQUIRED COLUMNS
# ----------------------------------------------------------

REQUIRED_COLUMNS = [
    "StudentRegistrationNo",
    "BasicCourseName",
    "CourseName",
    "StudentFullName LFM",
    "QualifyingExamStream",
    "StudentMobileNo",
    "Email",
    "CategoryType",
    "IsRegFeePaid",
    "Percentage",
    "MATHEMATICS _per"
]

# ----------------------------------------------------------
# SETTINGS FUNCTIONS
# ----------------------------------------------------------

def load_settings():

    if not os.path.exists(SETTINGS_FILE):

        save_settings(DEFAULT_SETTINGS)

        return DEFAULT_SETTINGS.copy()

    with open(SETTINGS_FILE, "r") as f:

        return json.load(f)


def save_settings(settings):

    with open(SETTINGS_FILE, "w") as f:

        json.dump(settings, f, indent=4)

# ----------------------------------------------------------
# LOGIN
# ----------------------------------------------------------

def login_section():

    st.sidebar.header("Login")

    username = st.sidebar.text_input("Username")

    password = st.sidebar.text_input(
        "Password",
        type="password"
    )

    if st.sidebar.button("Login"):

        if (
            username in USERS
            and USERS[username]["password"] == password
        ):

            st.session_state["logged_in"] = True

            st.session_state["username"] = username

            st.session_state["role"] = USERS[username]["role"]

            st.rerun()

        else:

            st.sidebar.error(
                "Invalid username or password"
            )

    if "logged_in" not in st.session_state:

        st.session_state["logged_in"] = False


def logout_section():

    if st.sidebar.button("Logout"):

        st.session_state.clear()

        st.rerun()

# ----------------------------------------------------------
# DATA FUNCTIONS
# ----------------------------------------------------------

def read_uploaded_file(uploaded_file):

    if uploaded_file.name.endswith(".xls"):

        tables = pd.read_html(uploaded_file, flavor="lxml")

        return tables[0]

    elif uploaded_file.name.endswith(".xlsx"):

        return pd.read_excel(uploaded_file)

    elif uploaded_file.name.endswith(".csv"):

        return pd.read_csv(uploaded_file)

    else:

        raise ValueError("Unsupported file format")


def normalize_data(df):

    df.columns = df.columns.astype(str).str.strip()

    for col in df.columns:

        if df[col].dtype == "object":

            df[col] = (
                df[col]
                .astype(str)
                .str.strip()
            )

    if "StudentRegistrationNo" in df.columns:

        df["StudentRegistrationNo"] = (
            df["StudentRegistrationNo"]
            .astype(str)
            .str.strip()
        )

    if "Percentage" in df.columns:

        df["Percentage"] = pd.to_numeric(
            df["Percentage"],
            errors="coerce"
        )

    if "MATHEMATICS _per" in df.columns:

        df["MATHEMATICS _per"] = pd.to_numeric(
            df["MATHEMATICS _per"],
            errors="coerce"
        )

    return df


def clean_columns(df):

    available_columns = [
        col
        for col in REQUIRED_COLUMNS
        if col in df.columns
    ]

    return df[available_columns].copy()


def detect_course(df):

    if "CourseName" not in df.columns:

        return ""

    if df.empty:

        return ""

    values = (
        df["CourseName"]
        .dropna()
        .astype(str)
        .str.strip()
    )

    values = values[values != ""]

    if values.empty:

        return ""

    return str(values.iloc[0]).upper()


def display_course_name(course_name):

    return str(course_name).title()


def is_bsc_it(course_name):

    course_name = str(course_name).upper()

    return (
        "BSC IT" in course_name
        or "B.SC. IT" in course_name
        or "INFORMATION TECHNOLOGY" in course_name
        or "BSC(IT)" in course_name
    )


def get_merit_basis(course_name):

    if is_bsc_it(course_name):

        return "MATHEMATICS _per"

    return "Percentage"


def validate_file(df):

    basic_required = [

        "StudentRegistrationNo",

        "BasicCourseName",

        "CourseName",

        "StudentFullName LFM",

        "QualifyingExamStream",

        "StudentMobileNo",

        "Email",

        "CategoryType",

        "IsRegFeePaid"
    ]

    missing = [
        col
        for col in basic_required
        if col not in df.columns
    ]

    if missing:

        st.error("Missing columns")

        st.write(missing)

        st.stop()

# ----------------------------------------------------------
# CATEGORY
# ----------------------------------------------------------

def standardize_category(value):

    value = str(value).strip().upper()

    if (
        "SINDHI" in value
        or "MINORITY" in value
    ):

        return "Sindhi Minority"

    return "Open"

# ----------------------------------------------------------
# SYSTEM COLUMNS
# ----------------------------------------------------------

def clean_merit_flag_column(df):

    if "MeritListFlag" not in df.columns:

        df["MeritListFlag"] = ""

    df["MeritListFlag"] = (

        df["MeritListFlag"]

        .fillna("")

        .astype(str)

        .replace(
            ["nan", "None", "NaN"],
            ""
        )

        .str.strip()
    )

    return df


def add_system_columns(df):

    if "CategoryType" in df.columns:

        df["CategoryStandard"] = (
            df["CategoryType"]
            .apply(standardize_category)
        )

    df = clean_merit_flag_column(df)

    if "AdmissionStatus" not in df.columns:

        df["AdmissionStatus"] = "Pending"

    return df

# ----------------------------------------------------------
# PDF FUNCTIONS
# ----------------------------------------------------------

def prepare_download_df(df, merit_basis):

    display_cols = [

        "StudentRegistrationNo",

        "StudentFullName LFM",

        "CourseName",

        "QualifyingExamStream",

        "CategoryStandard",

        merit_basis
    ]

    display_cols = [
        col
        for col in display_cols
        if col in df.columns
    ]

    out_df = df[display_cols].copy()

    out_df = out_df.reset_index(drop=True)

    out_df.insert(
        0,
        "Sr. No.",
        range(1, len(out_df) + 1)
    )

    return out_df


def add_page_number(canvas, doc):

    canvas.saveState()

    canvas.setFont("Helvetica", 8)

    canvas.drawRightString(
        landscape(A4)[0] - 30,
        15,
        f"Page {canvas.getPageNumber()}"
    )

    canvas.restoreState()


def export_pdf(
    df,
    title,
    filename,
    merit_basis,
    settings
):

    pdf_path = os.path.join(
        EXPORT_FOLDER,
        filename
    )

    doc = SimpleDocTemplate(
        pdf_path,
        pagesize=landscape(A4),
        rightMargin=18,
        leftMargin=18,
        topMargin=22,
        bottomMargin=30
    )

    styles = getSampleStyleSheet()

    elements = []

    elements.append(
        Paragraph(
            "R.D. & S.H. National College and S.W.A. Science College",
            styles["Title"]
        )
    )

    elements.append(
        Paragraph(
            title,
            styles["Heading2"]
        )
    )

    elements.append(
        Paragraph(
            f"Merit Basis: {merit_basis}",
            styles["Normal"]
        )
    )

    elements.append(Spacer(1, 10))

    pdf_df = prepare_download_df(
        df,
        merit_basis
    )

    pdf_df = pdf_df.fillna("")

    data = (
        [list(pdf_df.columns)]
        +
        pdf_df.astype(str).values.tolist()
    )

    table = Table(
        data,
        repeatRows=1
    )

    table.setStyle(TableStyle([

        ("BACKGROUND",
         (0, 0),
         (-1, 0),
         colors.lightgrey),

        ("GRID",
         (0, 0),
         (-1, -1),
         0.4,
         colors.grey),

        ("FONTNAME",
         (0, 0),
         (-1, 0),
         "Helvetica-Bold"),

        ("FONTNAME",
         (0, 1),
         (-1, -1),
         "Helvetica"),

        ("FONTSIZE",
         (0, 0),
         (-1, -1),
         8),

        ("ALIGN",
         (0, 0),
         (-1, -1),
         "CENTER")
    ]))

    elements.append(table)

    elements.append(Spacer(1, 16))

    if settings["instructions"].strip():

        elements.append(
            Paragraph(
                "<b>Instructions:</b>",
                styles["Heading3"]
            )
        )

        for line in settings["instructions"].split("\n"):

            if line.strip():

                elements.append(
                    Paragraph(
                        line.strip(),
                        styles["Normal"]
                    )
                )

    elements.append(Spacer(1, 30))

    sign_table = Table(
        [[
            settings["signatory_1"],
            settings["signatory_2"],
            settings["signatory_3"]
        ]],
        colWidths=[250, 250, 250]
    )

    sign_table.setStyle(TableStyle([

        ("ALIGN",
         (0, 0),
         (-1, -1),
         "CENTER"),

        ("FONTNAME",
         (0, 0),
         (-1, -1),
         "Helvetica-Bold"),

        ("TOPPADDING",
         (0, 0),
         (-1, -1),
         25)
    ]))

    elements.append(sign_table)

    doc.build(
        elements,
        onFirstPage=add_page_number,
        onLaterPages=add_page_number
    )

    return pdf_path

# ----------------------------------------------------------
# ADMIN PANEL
# ----------------------------------------------------------

def admin_panel(settings):

    st.header("Admin Panel")

    settings["master_upload_enabled"] = st.checkbox(
        "Enable Master Uploading",
        value=settings["master_upload_enabled"]
    )

    settings["master_print_enabled"] = st.checkbox(
        "Enable Master List Printing",
        value=settings["master_print_enabled"]
    )

    settings["merit_enabled"] = st.checkbox(
        "Enable Merit List Preparation",
        value=settings["merit_enabled"]
    )

    settings["merit_list_no"] = st.number_input(
        "Merit List Number",
        min_value=1,
        step=1,
        value=int(settings["merit_list_no"])
    )

    settings["merit_date"] = st.text_input(
        "Merit List Date",
        value=settings["merit_date"]
    )

    settings["instructions"] = st.text_area(
        "Instructions",
        value=settings["instructions"],
        height=150
    )

    settings["signatory_1"] = st.text_input(
        "Signatory 1",
        value=settings["signatory_1"]
    )

    settings["signatory_2"] = st.text_input(
        "Signatory 2",
        value=settings["signatory_2"]
    )

    settings["signatory_3"] = st.text_input(
        "Signatory 3",
        value=settings["signatory_3"]
    )

    if st.button("Save Settings"):

        save_settings(settings)

        st.success("Settings Saved")

# ----------------------------------------------------------
# COORDINATOR PANEL
# ----------------------------------------------------------

def coordinator_panel(settings):

    st.header("Coordinator Panel")

    if settings["master_upload_enabled"]:

        st.subheader("Upload Master Records")

        uploaded_file = st.file_uploader(
            "Upload Excel File",
            type=["xls", "xlsx", "csv"]
        )

        if uploaded_file is not None:

            raw_df = read_uploaded_file(uploaded_file)

            raw_df = normalize_data(raw_df)

            validate_file(raw_df)

            uploaded_df = clean_columns(raw_df)

            uploaded_df = normalize_data(uploaded_df)

            st.success("File Uploaded Successfully")

            st.dataframe(
                uploaded_df,
                use_container_width=True
            )

    else:

        st.warning(
            "Master Uploading Disabled by Admin"
        )

    st.divider()

    if settings["master_print_enabled"]:

        st.subheader("Master List Printing Enabled")

    else:

        st.warning(
            "Master List Printing Disabled by Admin"
        )

    st.divider()

    if settings["merit_enabled"]:

        st.subheader("Merit List Preparation Enabled")

    else:

        st.warning(
            "Merit List Preparation Disabled by Admin"
        )

# ----------------------------------------------------------
# MAIN
# ----------------------------------------------------------

st.markdown("""
<h1 style='text-align:center;color:darkblue;'>
R.D. & S.H. National College and S.W.A. Science College
</h1>

<h3 style='text-align:center;color:gray;'>
Admission Processing System
</h3>
""", unsafe_allow_html=True)

st.divider()

login_section()

if st.session_state.get("logged_in"):

    logout_section()

    settings = load_settings()

    st.sidebar.success(
        f"Logged in as {st.session_state['role'].title()}"
    )

    if st.session_state["role"] == "admin":

        admin_panel(settings)

    else:

        coordinator_panel(settings)

else:

    st.info("Please login from sidebar.")

st.divider()

st.markdown("""
<p style='text-align:center;color:gray;'>
Developed by:<br>
<b>Vipul Saluja</b><br>
Vice Principal and Head, Department of Computer Science
</p>
""", unsafe_allow_html=True)