from pathlib import Path
from datetime import date, datetime
from io import BytesIO
import os
import uuid

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# =========================================================
# STREAMLIT PAGE CONFIGURATION
# =========================================================

st.set_page_config(
    page_title="Shift Allowance Management",
    page_icon="💰",
    layout="wide",
    initial_sidebar_state="expanded",
)


# =========================================================
# FILE AND SHEET CONFIGURATION
# =========================================================

BASE_DIRECTORY = Path(__file__).resolve().parent

# The data directory can be changed without changing application logic.
# Local default: the folder containing app.py
# Generic/shared deployment: set ALLOWANCE_DATA_DIR to a persistent mounted folder.
DATA_DIRECTORY = Path(
    os.getenv("ALLOWANCE_DATA_DIR", str(BASE_DIRECTORY))
).expanduser().resolve()
DATA_DIRECTORY.mkdir(parents=True, exist_ok=True)

EXCEL_FILE = DATA_DIRECTORY / "allowance_backend.xlsx"

# Comma-separated employee IDs that may view reports and maintain master data.
_admin_ids_setting = st.secrets.get(
    "ALLOWANCE_ADMIN_IDS",
    os.getenv("ALLOWANCE_ADMIN_IDS", "100101"),
)
PRIVILEGED_EMPLOYEE_IDS = {
    value.strip()
    for value in str(_admin_ids_setting).split(",")
    if value.strip()
}

# Access-only Super Admin IDs. These intentionally do not need an Employee Master record.
_super_admin_setting = st.secrets.get("SUPER_ADMIN_IDS", "")
SUPER_ADMIN_IDS = {
    value.strip()
    for value in str(_super_admin_setting).split(",")
    if value.strip()
}

EMPLOYEE_SHEET = "Employees"
SHIFT_RATE_SHEET = "ShiftRates"
ALLOWANCE_SHEET = "AllowanceEntries"


# =========================================================
# COLUMN DEFINITIONS
# =========================================================

EMPLOYEE_COLUMNS = [
    "Associate ID",
    "Associate Name",
    "Email",
    "Manager Name",
    "Product",
    "Active",
]


SHIFT_RATE_COLUMNS = [
    "Shift",
    "Office Timing",
    "Allowance INR Per Day",
    "Active",
]


ALLOWANCE_COLUMNS = [
    "Entry ID",
    "Submitted Date",
    "Submitted By",
    "Associate ID",
    "Associate Name",
    "Email",
    "Manager Name",
    "Product",
    "Office Timing",
    "Shift",
    "From Date",
    "To Date",
    "Working Days",
    "Comments",
    "Final Allowance Days",
    "Shift Allowance INR Per Day",
    "Total Shift Allowance INR",
    "Status",
]


# =========================================================
# SAMPLE INITIAL DATA
# Replace or update this data from the Employee Master tab
# after the application starts.
# =========================================================

INITIAL_EMPLOYEES = [
    {
        "Associate ID": "100101",
        "Associate Name": "Ananya Rao",
        "Email": "ananya.rao@example.com",
        "Manager Name": "Vikram Shah",
        "Product": "Payments",
        "Active": "Yes",
    },
    {
        "Associate ID": "100102",
        "Associate Name": "Karthik Iyer",
        "Email": "karthik.iyer@example.com",
        "Manager Name": "Meera Nair",
        "Product": "Digital Banking",
        "Active": "Yes",
    },
    {
        "Associate ID": "100103",
        "Associate Name": "Priya Menon",
        "Email": "priya.menon@example.com",
        "Manager Name": "Vikram Shah",
        "Product": "Payments",
        "Active": "Yes",
    },
]


INITIAL_SHIFT_RATES = [
    {
        "Shift": "General Shift",
        "Office Timing": "9:00 AM - 6:00 PM",
        "Allowance INR Per Day": 0,
        "Active": "Yes",
    },
    {
        "Shift": "Second Shift",
        "Office Timing": "2:00 PM - 11:00 PM",
        "Allowance INR Per Day": 250,
        "Active": "Yes",
    },
    {
        "Shift": "Night Shift",
        "Office Timing": "9:00 PM - 6:00 AM",
        "Allowance INR Per Day": 500,
        "Active": "Yes",
    },
]


# =========================================================
# EXCEL BACKEND FUNCTIONS
# =========================================================

def create_excel_backend():
    """
    Create the Excel backend automatically when it does not exist.

    The workbook contains:
    1. Employees
    2. ShiftRates
    3. AllowanceEntries
    """

    if EXCEL_FILE.exists():
        return

    employee_df = pd.DataFrame(
        INITIAL_EMPLOYEES,
        columns=EMPLOYEE_COLUMNS,
    )

    shift_rate_df = pd.DataFrame(
        INITIAL_SHIFT_RATES,
        columns=SHIFT_RATE_COLUMNS,
    )

    allowance_df = pd.DataFrame(
        columns=ALLOWANCE_COLUMNS,
    )

    with pd.ExcelWriter(
        EXCEL_FILE,
        engine="openpyxl",
    ) as writer:

        employee_df.to_excel(
            writer,
            index=False,
            sheet_name=EMPLOYEE_SHEET,
        )

        shift_rate_df.to_excel(
            writer,
            index=False,
            sheet_name=SHIFT_RATE_SHEET,
        )

        allowance_df.to_excel(
            writer,
            index=False,
            sheet_name=ALLOWANCE_SHEET,
        )

    format_excel_workbook()


def format_excel_workbook():
    """
    Apply formatting to all Excel worksheets.
    """

    if not EXCEL_FILE.exists():
        return

    workbook = load_workbook(EXCEL_FILE)

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="1E3A8A",
    )

    header_font = Font(
        color="FFFFFF",
        bold=True,
    )

    for worksheet in workbook.worksheets:

        worksheet.freeze_panes = "A2"

        if worksheet.max_row >= 1:
            worksheet.auto_filter.ref = worksheet.dimensions

        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
            )

        for column_cells in worksheet.columns:

            maximum_length = 0
            column_number = column_cells[0].column
            column_letter = get_column_letter(column_number)

            for cell in column_cells:
                cell_value = "" if cell.value is None else str(cell.value)
                maximum_length = max(
                    maximum_length,
                    len(cell_value),
                )

            worksheet.column_dimensions[column_letter].width = min(
                maximum_length + 3,
                40,
            )

    workbook.save(EXCEL_FILE)


def read_sheet(sheet_name, dtype=None):
    """
    Read an Excel worksheet safely.
    """

    return pd.read_excel(
        EXCEL_FILE,
        sheet_name=sheet_name,
        dtype=dtype,
        engine="openpyxl",
    )


def write_sheet(sheet_name, dataframe):
    """
    Replace one worksheet while preserving the other worksheets.
    """

    with pd.ExcelWriter(
        EXCEL_FILE,
        engine="openpyxl",
        mode="a",
        if_sheet_exists="replace",
    ) as writer:

        dataframe.to_excel(
            writer,
            index=False,
            sheet_name=sheet_name,
        )

    format_excel_workbook()


def load_employees():
    """
    Load employee master.
    """

    employee_df = read_sheet(
        EMPLOYEE_SHEET,
        dtype={"Associate ID": str},
    )

    if "Associate ID" in employee_df.columns:
        employee_df["Associate ID"] = (
            employee_df["Associate ID"]
            .fillna("")
            .astype(str)
            .str.strip()
        )

    return employee_df



def append_employee(employee):
    """Append one validated employee to the Employee Master worksheet."""
    employee_df = load_employees()
    new_employee_df = pd.DataFrame([employee], columns=EMPLOYEE_COLUMNS)
    updated_df = pd.concat(
        [employee_df, new_employee_df],
        ignore_index=True,
    )
    write_sheet(EMPLOYEE_SHEET, updated_df[EMPLOYEE_COLUMNS])


def load_shift_rates():
    """
    Load shift master.
    """

    return read_sheet(
        SHIFT_RATE_SHEET,
    )


def load_allowance_entries():
    """
    Load saved allowance entries.
    """

    allowance_df = read_sheet(
        ALLOWANCE_SHEET,
        dtype={"Associate ID": str},
    )

    if "Associate ID" in allowance_df.columns:
        allowance_df["Associate ID"] = (
            allowance_df["Associate ID"]
            .fillna("")
            .astype(str)
            .str.strip()
        )

    return allowance_df


def append_allowance_entry(entry):
    """
    Append a validated allowance entry to the Excel backend.
    """

    allowance_df = load_allowance_entries()

    new_entry_df = pd.DataFrame(
        [entry],
        columns=ALLOWANCE_COLUMNS,
    )

    updated_df = pd.concat(
        [allowance_df, new_entry_df],
        ignore_index=True,
    )

    write_sheet(
        ALLOWANCE_SHEET,
        updated_df,
    )


def find_employees(search_text):
    """Find one active employee by exact Associate ID only."""
    search_value = str(search_text).strip()
    if not search_value:
        return pd.DataFrame(columns=EMPLOYEE_COLUMNS)
    employee_df = load_employees()
    if "Active" in employee_df.columns:
        employee_df = employee_df[
            employee_df["Active"].fillna("Yes").astype(str).str.strip().str.lower() == "yes"
        ].copy()
    ids = employee_df["Associate ID"].fillna("").astype(str).str.strip()
    return employee_df[ids == search_value].copy()

def duplicate_entry_exists(
    associate_id,
    from_date,
    to_date,
    shift,
):
    """
    Prevent the same employee, date range, and shift
    from being submitted more than once.
    """

    allowance_df = load_allowance_entries()

    if allowance_df.empty:
        return False

    required_columns = {
        "Associate ID",
        "From Date",
        "To Date",
        "Shift",
    }

    if not required_columns.issubset(allowance_df.columns):
        return False

    associate_id = str(associate_id).strip()
    from_date_text = str(from_date)
    to_date_text = str(to_date)
    shift_text = str(shift).strip()

    duplicates = allowance_df[
        (
            allowance_df["Associate ID"]
            .fillna("")
            .astype(str)
            .str.strip()
            == associate_id
        )
        & (
            allowance_df["From Date"]
            .fillna("")
            .astype(str)
            .str.strip()
            == from_date_text
        )
        & (
            allowance_df["To Date"]
            .fillna("")
            .astype(str)
            .str.strip()
            == to_date_text
        )
        & (
            allowance_df["Shift"]
            .fillna("")
            .astype(str)
            .str.strip()
            == shift_text
        )
    ]

    return not duplicates.empty


def calculate_weekdays(from_date, to_date):
    """
    Calculate Monday-to-Friday working days.

    This version does not exclude company holidays.
    """

    if from_date > to_date:
        return 0

    date_range = pd.date_range(
        start=from_date,
        end=to_date,
        freq="D",
    )

    weekday_count = sum(
        current_date.weekday() < 5
        for current_date in date_range
    )

    return weekday_count


def create_excel_download(dataframe, sheet_name):
    """
    Create an in-memory Excel file for downloading.
    """

    output = BytesIO()

    with pd.ExcelWriter(
        output,
        engine="openpyxl",
    ) as writer:

        dataframe.to_excel(
            writer,
            index=False,
            sheet_name=sheet_name,
        )

    output.seek(0)

    return output.getvalue()


# =========================================================
# INITIALIZE=========================================================

try:
    create_excel_backend()

except PermissionError:
    st.error(
        "The Excel backend is currently open. "
        "Close allowance_backend.xlsx and restart the application."
    )
    st.stop()

except Exception as error:
    st.error(
        f"Unable to initialize the Excel backend: {error}"
    )
    st.stop()


# =========================================================
# SESSION STATE
# =========================================================

if "selected_employee" not in st.session_state:
    st.session_state.selected_employee = None

if "searched_associate_id" not in st.session_state:
    st.session_state.searched_associate_id = ""

if "employee_search_results" not in st.session_state:
    st.session_state.employee_search_results = []

if "employee_not_found" not in st.session_state:
    st.session_state.employee_not_found = False

if "show_add_employee_form" not in st.session_state:
    st.session_state.show_add_employee_form = False

if "form_version" not in st.session_state:
    st.session_state.form_version = 0


def clear_allowance_form():
    """
    Clear the selected employee and create new form keys.
    """

    st.session_state.selected_employee = None
    st.session_state.searched_associate_id = ""
    st.session_state.employee_search_results = []
    st.session_state.employee_not_found = False
    st.session_state.show_add_employee_form = False
    st.session_state.form_version += 1


# =========================================================
# APPLICATION STYLING
# =========================================================

st.markdown(
    """
    <style>
        .block-container {
            padding-top: 2rem;
            padding-bottom: 3rem;
        }

        .application-header {
            background: linear-gradient(
                135deg,
                #172554,
                #1e40af
            );
            padding: 26px;
            border-radius: 16px;
            color: white;
            margin-bottom: 22px;
        }

        .application-title {
            font-size: 32px;
            font-weight: 700;
            margin-bottom: 4px;
        }

        .application-subtitle {
            font-size: 15px;
            color: #dbeafe;
        }

        .employee-card {
            background-color: #eff6ff;
            border: 1px solid #bfdbfe;
            border-radius: 14px;
            padding: 18px;
            margin-top: 12px;
            margin-bottom: 18px;
        }

        .total-card {
            background: linear-gradient(
                135deg,
                #ecfdf5,
                #dcfce7
            );
            border: 1px solid #86efac;
            border-radius: 14px;
            padding: 20px;
            margin-top: 14px;
            margin-bottom: 20px;
        }

        .total-label {
            font-size: 14px;
            color: #166534;
        }

        .total-amount {
            font-size: 34px;
            font-weight: 700;
            color: #15803d;
        }

        .total-formula {
            font-size: 13px;
            color: #166534;
        }
    </style>
    """,
    unsafe_allow_html=True,
)


# =========================================================
# APPLICATION HEADER
# =========================================================

st.markdown(
    """
    <div class="application-header">
        <div class="application-title">
            Shift Allowance Management
        </div>
        <div class="application-subtitle">
            Employee lookup, allowance entry, validation,
            calculation and Excel reporting
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)


# Access is based on the current Associate ID lookup.
current_lookup_id = str(st.session_state.searched_associate_id).strip()
is_super_admin = bool(current_lookup_id) and current_lookup_id in SUPER_ADMIN_IDS
is_privileged_user = is_super_admin or current_lookup_id in PRIVILEGED_EMPLOYEE_IDS

# =========================================================
# NAVIGATION TABS
# =========================================================

if is_privileged_user:
    entry_tab, report_tab, employee_tab, shift_tab = st.tabs(
        [
            "Allowance Entry",
            "Allowance Report",
            "Employee Master",
            "Shift Rate Master",
        ]
    )
else:
    (entry_tab,) = st.tabs(["Allowance Entry"])


# =========================================================
# TAB 1: ALLOWANCE ENTRY
# =========================================================

with entry_tab:

    st.subheader("Find Employee")

    search_column, button_column = st.columns(
        [4, 1],
        vertical_alignment="bottom",
    )

    with search_column:
        employee_search_input = st.text_input(
            "Associate ID",
            value=st.session_state.searched_associate_id,
            placeholder="Enter Associate ID",
            key=f"associate_search_{st.session_state.form_version}",
        )

    with button_column:
        search_clicked = st.button(
            "Search Employee",
            type="primary",
            use_container_width=True,
        )

    if search_clicked:
        entered_id = employee_search_input.strip()
        st.session_state.searched_associate_id = entered_id
        st.session_state.selected_employee = None
        st.session_state.employee_search_results = []
        st.session_state.employee_not_found = False
        st.session_state.show_add_employee_form = False

        if entered_id in SUPER_ADMIN_IDS:
            # Super Admin is an access-only ID. Do not search or add to Employee Master.
            st.rerun()
        else:
            employee_matches = find_employees(entered_id)
            st.session_state.employee_search_results = employee_matches.to_dict("records")
            st.session_state.employee_not_found = employee_matches.empty

            if employee_matches.empty:
                st.error("No active employee matched the Associate ID.")
            elif len(employee_matches) == 1:
                st.session_state.selected_employee = employee_matches.iloc[0].to_dict()
                st.rerun()
            else:
                st.info(
                    f"{len(employee_matches)} employees matched. Select the correct employee below."
                )

    if (
        st.session_state.employee_not_found
        and st.session_state.searched_associate_id
        and str(st.session_state.searched_associate_id).strip() not in SUPER_ADMIN_IDS
    ):
        missing_associate_id = str(
            st.session_state.searched_associate_id
        ).strip()

        if st.button(
            "Add New Employee",
            key=f"show_add_employee_{st.session_state.form_version}",
        ):
            st.session_state.show_add_employee_form = True

        if st.session_state.show_add_employee_form:
            st.subheader("Add New Employee")
            st.caption(
                "The employee will automatically be stored as Active = Yes "
                "in the Employee Master worksheet."
            )

            with st.form(
                key=f"add_employee_form_{st.session_state.form_version}"
            ):
                new_employee_column_1, new_employee_column_2 = st.columns(2)

                with new_employee_column_1:
                    st.text_input(
                        "Associate ID",
                        value=missing_associate_id,
                        disabled=True,
                    )
                    new_associate_name = st.text_input("Associate Name")
                    new_email = st.text_input("Email")

                with new_employee_column_2:
                    new_manager_name = st.text_input("Manager Name")
                    new_product = st.text_input("Product")

                add_employee_clicked = st.form_submit_button(
                    "Save New Employee",
                    type="primary",
                    use_container_width=True,
                )

            if add_employee_clicked:
                new_employee_errors = []

                if not new_associate_name.strip():
                    new_employee_errors.append("Associate Name is required.")
                if not new_email.strip():
                    new_employee_errors.append("Email is required.")
                elif (
                    "@" not in new_email
                    or "." not in new_email.split("@")[-1]
                ):
                    new_employee_errors.append("Enter a valid Email address.")
                if not new_manager_name.strip():
                    new_employee_errors.append("Manager Name is required.")
                if not new_product.strip():
                    new_employee_errors.append("Product is required.")

                existing_employee_df = load_employees()
                existing_ids = (
                    existing_employee_df["Associate ID"]
                    .fillna("")
                    .astype(str)
                    .str.strip()
                )
                if (existing_ids == missing_associate_id).any():
                    new_employee_errors.append(
                        "This Associate ID already exists in Employee Master."
                    )

                if new_employee_errors:
                    for new_employee_error in new_employee_errors:
                        st.error(new_employee_error)
                else:
                    new_employee = {
                        "Associate ID": missing_associate_id,
                        "Associate Name": new_associate_name.strip(),
                        "Email": new_email.strip(),
                        "Manager Name": new_manager_name.strip(),
                        "Product": new_product.strip(),
                        "Active": "Yes",
                    }
                    try:
                        append_employee(new_employee)
                        st.session_state.selected_employee = new_employee
                        st.session_state.employee_search_results = [new_employee]
                        st.session_state.employee_not_found = False
                        st.session_state.show_add_employee_form = False
                        st.success(
                            "New employee added successfully to Employee Master."
                        )
                        st.rerun()
                    except PermissionError:
                        st.error(
                            "allowance_backend.xlsx is currently open in Excel. "
                            "Close the workbook and try again."
                        )
                    except Exception as error:
                        st.error(f"Unable to add the employee: {error}")

    employee_search_results = st.session_state.employee_search_results

    if len(employee_search_results) > 1:
        employee_options = {
            (
                f"{row.get('Associate ID', '')} - "
                f"{row.get('Associate Name', '')}"
            ): row
            for row in employee_search_results
        }
        selected_employee_label = st.selectbox(
            "Matching Employees",
            options=list(employee_options.keys()),
            key=f"employee_match_{st.session_state.form_version}",
        )
        if st.button(
            "Use Selected Employee",
            use_container_width=False,
            key=f"use_employee_{st.session_state.form_version}",
        ):
            st.session_state.selected_employee = employee_options[selected_employee_label]
            st.success("Employee information loaded successfully.")

    selected_employee = st.session_state.selected_employee
    active_lookup_id = str(st.session_state.searched_associate_id).strip()
    active_super_admin = bool(active_lookup_id) and active_lookup_id in SUPER_ADMIN_IDS

    if selected_employee is None:
        if active_super_admin:
            st.success(
                "Super Admin access enabled. Administrative tabs are available above. "
                "This access ID is intentionally not stored in Employee Master."
            )
        else:
            st.info(
                "Enter an Associate ID and select Search Employee."
            )

    else:

        st.markdown(
            """
            <div class="employee-card">
                Employee information was retrieved from the
                Employees worksheet in the Excel backend.
            </div>
            """,
            unsafe_allow_html=True,
        )

        employee_column_1, employee_column_2 = st.columns(2)

        with employee_column_1:

            st.text_input(
                "Associate Name",
                value=str(
                    selected_employee.get(
                        "Associate Name",
                        "",
                    )
                ),
                disabled=True,
            )

            st.text_input(
                "Email",
                value=str(
                    selected_employee.get(
                        "Email",
                        "",
                    )
                ),
                disabled=True,
            )

        with employee_column_2:

            st.text_input(
                "Manager Name",
                value=str(
                    selected_employee.get(
                        "Manager Name",
                        "",
                    )
                ),
                disabled=True,
            )

            st.text_input(
                "Product",
                value=str(
                    selected_employee.get(
                        "Product",
                        "",
                    )
                ),
                disabled=True,
            )

        st.divider()
        st.subheader("Allowance Details")

        shift_rate_df = load_shift_rates()

        active_shift_df = shift_rate_df[
            shift_rate_df["Active"]
            .fillna("Yes")
            .astype(str)
            .str.strip()
            .str.lower()
            == "yes"
        ].copy()

        if active_shift_df.empty:

            st.error(
                "No active shifts are configured. "
                "Add an active shift in the Shift Rate Master tab."
            )

        else:

            shift_names = (
                active_shift_df["Shift"]
                .dropna()
                .astype(str)
                .tolist()
            )

            selected_shift = st.selectbox(
                "Shift (As per Infinite)",
                options=shift_names,
                key=f"shift_{st.session_state.form_version}",
            )

            selected_shift_row = active_shift_df[
                active_shift_df["Shift"] == selected_shift
            ].iloc[0]

            default_office_timing = str(
                selected_shift_row.get(
                    "Office Timing",
                    "",
                )
            )

            default_allowance_rate = float(
                selected_shift_row.get(
                    "Allowance INR Per Day",
                    0,
                )
            )

            date_column_1, date_column_2 = st.columns(2)

            with date_column_1:

                from_date = st.date_input(
                    "From Date",
                    value=date.today(),
                    key=f"from_date_{st.session_state.form_version}",
                )

            with date_column_2:

                to_date = st.date_input(
                    "To Date",
                    value=date.today(),
                    key=f"to_date_{st.session_state.form_version}",
                )

            calculated_working_days = calculate_weekdays(
                from_date,
                to_date,
            )

            input_column_1, input_column_2 = st.columns(2)

            with input_column_1:

                office_timing = st.text_input(
                    "Office Timing",
                    value=default_office_timing,
                    key=f"office_timing_{selected_shift}_{st.session_state.form_version}",
                )

                working_days = st.number_input(
                    "Working Days",
                    min_value=0,
                    max_value=366,
                    value=int(calculated_working_days),
                    step=1,
                    help=(
                        "The initial value calculates Monday-to-Friday "
                        "days. Adjust it for holidays or other exceptions."
                    ),
                    key=f"working_days_{st.session_state.form_version}",
                )

            with input_column_2:

                final_allowance_days = st.number_input(
                    "Final Allowance Days",
                    min_value=0,
                    max_value=366,
                    value=int(calculated_working_days),
                    step=1,
                    help=(
                        "Change this value when leave, holidays or "
                        "other exclusions apply."
                    ),
                    key=f"final_days_{st.session_state.form_version}",
                )

                allowance_rate = st.number_input(
                    "Shift Allowance (INR) / Day",
                    min_value=0.0,
                    value=float(default_allowance_rate),
                    step=50.0,
                    format="%.2f",
                    key=f"allowance_rate_{selected_shift}_{st.session_state.form_version}",
                )

            comments = st.text_area(
                "Comments",
                placeholder=(
                    "Enter leave, holiday, exception, adjustment "
                    "or approval information."
                ),
                key=f"comments_{st.session_state.form_version}",
            )

            total_allowance = (
                float(final_allowance_days)
                * float(allowance_rate)
            )

            st.markdown(
                f"""
                <div class="total-card">
                    <div class="total-label">
                        Total Shift Allowance
                    </div>
                    <div class="total-amount">
                        ₹{total_allowance:,.2f}
                    </div>
                    <div class="total-formula">
                        {final_allowance_days} allowance days ×
                        ₹{allowance_rate:,.2f} per day
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

            submitted_by = st.text_input(
                "Submitted By",
                placeholder="Enter submitter name or employee ID",
                key=f"submitted_by_{st.session_state.form_version}",
            )

            save_clicked = st.button(
                "Save Allowance Entry",
                type="primary",
                use_container_width=True,
            )

            if save_clicked:

                validation_errors = []

                associate_id = str(
                    selected_employee.get(
                        "Associate ID",
                        "",
                    )
                ).strip()

                if not office_timing.strip():
                    validation_errors.append(
                        "Office Timing is required."
                    )

                if from_date > to_date:
                    validation_errors.append(
                        "From Date cannot be later than To Date."
                    )

                calendar_days = (
                    to_date - from_date
                ).days + 1

                if working_days > calendar_days:
                    validation_errors.append(
                        "Working Days cannot exceed the selected "
                        "calendar period."
                    )

                if final_allowance_days > working_days:
                    validation_errors.append(
                        "Final Allowance Days cannot exceed Working Days."
                    )

                if final_allowance_days <= 0:
                    validation_errors.append(
                        "Final Allowance Days must be greater than zero."
                    )

                if allowance_rate < 0:
                    validation_errors.append(
                        "Allowance per day cannot be negative."
                    )

                if not submitted_by.strip():
                    validation_errors.append(
                        "Submitted By is required."
                    )

                if duplicate_entry_exists(
                    associate_id,
                    from_date,
                    to_date,
                    selected_shift,
                ):
                    validation_errors.append(
                        "A record already exists for this employee, "
                        "date range and shift."
                    )

                if validation_errors:

                    for validation_error in validation_errors:
                        st.error(validation_error)

                else:

                    allowance_entry = {
                        "Entry ID": str(uuid.uuid4())[:8].upper(),
                        "Submitted Date": datetime.now().strftime(
                            "%Y-%m-%d %H:%M:%S"
                        ),
                        "Submitted By": submitted_by.strip(),
                        "Associate ID": associate_id,
                        "Associate Name": str(
                            selected_employee.get(
                                "Associate Name",
                                "",
                            )
                        ),
                        "Email": str(
                            selected_employee.get(
                                "Email",
                                "",
                            )
                        ),
                        "Manager Name": str(
                            selected_employee.get(
                                "Manager Name",
                                "",
                            )
                        ),
                        "Product": str(
                            selected_employee.get(
                                "Product",
                                "",
                            )
                        ),
                        "Office Timing": office_timing.strip(),
                        "Shift": selected_shift,
                        "From Date": str(from_date),
                        "To Date": str(to_date),
                        "Working Days": int(working_days),
                        "Comments": comments.strip(),
                        "Final Allowance Days": int(
                            final_allowance_days
                        ),
                        "Shift Allowance INR Per Day": float(
                            allowance_rate
                        ),
                        "Total Shift Allowance INR": float(
                            total_allowance
                        ),
                        "Status": "Submitted",
                    }

                    try:

                        append_allowance_entry(
                            allowance_entry
                        )

                        st.success(
                            "Allowance entry saved successfully "
                            "to allowance_backend.xlsx."
                        )

                        st.balloons()

                    except PermissionError:

                        st.error(
                            "allowance_backend.xlsx is currently open "
                            "in Excel. Close the workbook and submit again."
                        )

                    except Exception as error:

                        st.error(
                            f"Unable to save the allowance entry: {error}"
                        )


if is_privileged_user:
    # =========================================================
    # TAB 2: ALLOWANCE REPORT
    # =========================================================

    with report_tab:

        st.subheader("Allowance Report")

        try:

            allowance_df = load_allowance_entries()

            if allowance_df.empty:

                st.info(
                    "No allowance entries have been submitted."
                )

            else:

                total_amount_series = pd.to_numeric(
                    allowance_df["Total Shift Allowance INR"],
                    errors="coerce",
                ).fillna(0)

                total_days_series = pd.to_numeric(
                    allowance_df["Final Allowance Days"],
                    errors="coerce",
                ).fillna(0)

                metric_column_1, metric_column_2, metric_column_3, metric_column_4 = (
                    st.columns(4)
                )

                with metric_column_1:
                    st.metric(
                        "Total Records",
                        len(allowance_df),
                    )

                with metric_column_2:
                    st.metric(
                        "Unique Employees",
                        allowance_df["Associate ID"]
                        .astype(str)
                        .nunique(),
                    )

                with metric_column_3:
                    st.metric(
                        "Total Allowance Days",
                        f"{int(total_days_series.sum()):,}",
                    )

                with metric_column_4:
                    st.metric(
                        "Total Allowance",
                        f"₹{total_amount_series.sum():,.2f}",
                    )

                st.divider()

                filter_column_1, filter_column_2, filter_column_3 = st.columns(3)

                with filter_column_1:

                    search_text = st.text_input(
                        "Search",
                        placeholder=(
                            "Associate ID, employee, manager or product"
                        ),
                    )

                with filter_column_2:

                    product_options = [
                        "All"
                    ] + sorted(
                        allowance_df["Product"]
                        .dropna()
                        .astype(str)
                        .unique()
                        .tolist()
                    )

                    selected_product = st.selectbox(
                        "Product",
                        options=product_options,
                    )

                with filter_column_3:

                    shift_options = [
                        "All"
                    ] + sorted(
                        allowance_df["Shift"]
                        .dropna()
                        .astype(str)
                        .unique()
                        .tolist()
                    )

                    selected_report_shift = st.selectbox(
                        "Shift",
                        options=shift_options,
                    )

                filtered_df = allowance_df.copy()

                if search_text.strip():

                    search_value = search_text.strip().lower()

                    search_columns = [
                        "Associate ID",
                        "Associate Name",
                        "Email",
                        "Manager Name",
                        "Product",
                        "Submitted By",
                    ]

                    search_mask = pd.Series(
                        False,
                        index=filtered_df.index,
                    )

                    for column in search_columns:

                        if column in filtered_df.columns:

                            search_mask = (
                                search_mask
                                | filtered_df[column]
                                .fillna("")
                                .astype(str)
                                .str.lower()
                                .str.contains(
                                    search_value,
                                    na=False,
                                    regex=False,
                                )
                            )

                    filtered_df = filtered_df[
                        search_mask
                    ]

                if selected_product != "All":

                    filtered_df = filtered_df[
                        filtered_df["Product"] == selected_product
                    ]

                if selected_report_shift != "All":

                    filtered_df = filtered_df[
                        filtered_df["Shift"] == selected_report_shift
                    ]

                st.write(
                    f"Showing **{len(filtered_df)}** record(s)"
                )

                st.dataframe(
                    filtered_df,
                    use_container_width=True,
                    hide_index=True,
                )

                report_download = create_excel_download(
                    filtered_df,
                    "AllowanceReport",
                )

                st.download_button(
                    label="Download Filtered Excel Report",
                    data=report_download,
                    file_name=(
                        "Shift_Allowance_Report_"
                        f"{date.today()}.xlsx"
                    ),
                    mime=(
                        "application/vnd.openxmlformats-officedocument."
                        "spreadsheetml.sheet"
                    ),
                )

        except PermissionError:

            st.error(
                "The Excel backend is open. Close it and refresh the page."
            )

        except Exception as error:

            st.error(
                f"Unable to load the allowance report: {error}"
            )


    # =========================================================
    # TAB 3: EMPLOYEE MASTER
    # =========================================================

    with employee_tab:

        st.subheader("Employee Master")

        st.caption(
            "Add, edit or deactivate employees. "
            "Changes are saved to the Employees worksheet."
        )

        try:

            employee_df = load_employees()

            edited_employee_df = st.data_editor(
                employee_df,
                use_container_width=True,
                hide_index=True,
                num_rows="dynamic",
                column_config={
                    "Associate ID": st.column_config.TextColumn(
                        "Associate ID",
                        required=True,
                    ),
                    "Associate Name": st.column_config.TextColumn(
                        "Associate Name",
                        required=True,
                    ),
                    "Email": st.column_config.TextColumn(
                        "Email",
                        required=True,
                    ),
                    "Manager Name": st.column_config.TextColumn(
                        "Manager Name",
                        required=True,
                    ),
                    "Product": st.column_config.TextColumn(
                        "Product",
                        required=True,
                    ),
                    "Active": st.column_config.SelectboxColumn(
                        "Active",
                        options=["Yes", "No"],
                        required=True,
                    ),
                },
                key="employee_master_editor",
            )

            if st.button(
                "Save Employee Master",
                type="primary",
            ):

                employee_errors = []

                for required_column in EMPLOYEE_COLUMNS:

                    if required_column not in edited_employee_df.columns:
                        employee_errors.append(
                            f"Missing column: {required_column}"
                        )

                if not employee_errors:

                    edited_employee_df["Associate ID"] = (
                        edited_employee_df["Associate ID"]
                        .fillna("")
                        .astype(str)
                        .str.strip()
                    )

                    blank_ids = (
                        edited_employee_df["Associate ID"] == ""
                    ).any()

                    duplicate_ids = (
                        edited_employee_df["Associate ID"]
                        .duplicated()
                        .any()
                    )

                    if blank_ids:
                        employee_errors.append(
                            "Associate ID cannot be blank."
                        )

                    if duplicate_ids:
                        employee_errors.append(
                            "Duplicate Associate IDs are not allowed."
                        )

                if employee_errors:

                    for employee_error in employee_errors:
                        st.error(employee_error)

                else:

                    try:

                        write_sheet(
                            EMPLOYEE_SHEET,
                            edited_employee_df[
                                EMPLOYEE_COLUMNS
                            ],
                        )

                        st.session_state.selected_employee = None

                        st.success(
                            "Employee Master saved successfully."
                        )

                        st.rerun()

                    except PermissionError:

                        st.error(
                            "Close allowance_backend.xlsx before saving."
                        )

        except Exception as error:

            st.error(
                f"Unable to load Employee Master: {error}"
            )


    # =========================================================
    # TAB 4: SHIFT RATE MASTER
    # =========================================================

    with shift_tab:

        st.subheader("Shift Rate Master")

        st.caption(
            "Maintain office timings and approved allowance rates. "
            "Changes are saved to the ShiftRates worksheet."
        )

        try:

            shift_rate_df = load_shift_rates()

            edited_shift_df = st.data_editor(
                shift_rate_df,
                use_container_width=True,
                hide_index=True,
                num_rows="dynamic",
                column_config={
                    "Shift": st.column_config.TextColumn(
                        "Shift",
                        required=True,
                    ),
                    "Office Timing": st.column_config.TextColumn(
                        "Office Timing",
                        required=True,
                    ),
                    "Allowance INR Per Day": st.column_config.NumberColumn(
                        "Allowance INR Per Day",
                        min_value=0.0,
                        step=50.0,
                        format="₹%.2f",
                        required=True,
                    ),
                    "Active": st.column_config.SelectboxColumn(
                        "Active",
                        options=["Yes", "No"],
                        required=True,
                    ),
                },
                key="shift_rate_editor",
            )

            if st.button(
                "Save Shift Rate Master",
                type="primary",
            ):

                shift_errors = []

                for required_column in SHIFT_RATE_COLUMNS:

                    if required_column not in edited_shift_df.columns:
                        shift_errors.append(
                            f"Missing column: {required_column}"
                        )

                if not shift_errors:

                    edited_shift_df["Shift"] = (
                        edited_shift_df["Shift"]
                        .fillna("")
                        .astype(str)
                        .str.strip()
                    )

                    blank_shifts = (
                        edited_shift_df["Shift"] == ""
                    ).any()

                    duplicate_shifts = (
                        edited_shift_df["Shift"]
                        .str.lower()
                        .duplicated()
                        .any()
                    )

                    invalid_rates = (
                        pd.to_numeric(
                            edited_shift_df[
                                "Allowance INR Per Day"
                            ],
                            errors="coerce",
                        )
                        .fillna(-1)
                        < 0
                    ).any()

                    if blank_shifts:
                        shift_errors.append(
                            "Shift name cannot be blank."
                        )

                    if duplicate_shifts:
                        shift_errors.append(
                            "Duplicate shift names are not allowed."
                        )

                    if invalid_rates:
                        shift_errors.append(
                            "Allowance rate must be zero or greater."
                        )

                if shift_errors:

                    for shift_error in shift_errors:
                        st.error(shift_error)

                else:

                    try:

                        write_sheet(
                            SHIFT_RATE_SHEET,
                            edited_shift_df[
                                SHIFT_RATE_COLUMNS
                            ],
                        )

                        st.success(
                            "Shift Rate Master saved successfully."
                        )

                        st.rerun()

                    except PermissionError:

                        st.error(
                            "Close allowance_backend.xlsx before saving."
                        )

        except Exception as error:

            st.error(
                f"Unable to load Shift Rate Master: {error}"
            )
