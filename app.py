from pathlib import Path
from datetime import date, datetime, timedelta
from io import BytesIO
import os
import uuid

import pandas as pd
import streamlit as st
from supabase import create_client
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# =========================================================
# STREAMLIT PAGE CONFIGURATION
# =========================================================

st.set_page_config(
    page_title="Allowance Management",
    page_icon="💰",
    layout="wide",
    initial_sidebar_state="expanded",
)


# =========================================================
# SUPABASE AND TABLE CONFIGURATION
# =========================================================
# SUPABASE_URL and SUPABASE_KEY must be configured in Streamlit Secrets.
# Data is stored persistently in Supabase; Excel is used only for downloads.
_admin_ids_setting = st.secrets.get(
    "ALLOWANCE_ADMIN_IDS",
    os.getenv("ALLOWANCE_ADMIN_IDS", "100101"),
)
PRIVILEGED_EMPLOYEE_IDS = {
    value.strip()
    for value in str(_admin_ids_setting).split(",")
    if value.strip()
}

# Access-only Super Admin IDs. Both secret names are supported.
_super_admin_setting = st.secrets.get(
    "SUPER_ADMIN_IDS",
    st.secrets.get("SUPER_ADMIN_ID", ""),
)
SUPER_ADMIN_IDS = {
    value.strip()
    for value in str(_super_admin_setting).split(",")
    if value.strip()
}

EMPLOYEE_SHEET = "Employees"
SHIFT_RATE_SHEET = "ShiftRates"
ALLOWANCE_SHEET = "AllowanceEntries"

EMPLOYEE_COLUMNS = [
    "Associate ID",
    "Associate Name",
    "Fiserv Emp ID",
    "Employee Business Title",
    "Fiserv BU Name",
    "Gender",
    "Email",
    "Manager Name",
    "Product",
    "Active",
]
SHIFT_RATE_COLUMNS = [
    "Shift", "Office Timing", "Allowance INR Per Day", "Active",
]
SHIFT_TIMING_TABLE = "shift_timing_rates"
SHIFT_TIMING_COLUMNS = ["Office Timing", "Allowance INR Per Day", "Active"]
ALLOWANCE_COLUMNS = [
    "Entry ID", "Submitted Date", "Submitted By", "Associate ID", "Associate Name",
    "Email", "Manager Name", "Product", "Project Name", "Clarity PR#/INC#/CHG",
    "Transportation", "Office Timing", "Shift", "Month", "From Date", "To Date",
    "Working Days", "Comments", "Final Allowance Days",
    "Shift Allowance INR Per Day", "Total Shift Allowance INR", "Status",
]

TABLE_CONFIG = {
    EMPLOYEE_SHEET: {
        "table": "employees",
        "key": "associate_id",
        "columns": {
            "Associate ID": "associate_id",
            "Associate Name": "associate_name",
            "Fiserv Emp ID": "fiserv_emp_id",
            "Employee Business Title": "employee_business_title",
            "Fiserv BU Name": "fiserv_bu_name",
            "Gender": "gender",
            "Email": "email",
            "Manager Name": "manager_name",
            "Product": "product",
            "Active": "active",
        },
    },
    SHIFT_RATE_SHEET: {
        "table": "shift_rates",
        "key": "shift",
        "columns": {
            "Shift": "shift", "Office Timing": "office_timing",
            "Allowance INR Per Day": "allowance_inr_per_day", "Active": "active",
        },
    },
    ALLOWANCE_SHEET: {
        "table": "allowance_entries",
        "key": "entry_id",
        "columns": {
            "Entry ID": "entry_id", "Submitted Date": "submitted_date",
            "Submitted By": "submitted_by", "Associate ID": "associate_id",
            "Associate Name": "associate_name", "Email": "email",
            "Manager Name": "manager_name", "Product": "product",
            "Project Name": "project_name",
            "Clarity PR#/INC#/CHG": "clarity_reference",
            "Transportation": "transportation",
            "Office Timing": "office_timing", "Shift": "shift", "Month": "month",
            "From Date": "from_date", "To Date": "to_date",
            "Working Days": "working_days", "Comments": "comments",
            "Final Allowance Days": "final_allowance_days",
            "Shift Allowance INR Per Day": "shift_allowance_inr_per_day",
            "Total Shift Allowance INR": "total_shift_allowance_inr", "Status": "status",
        },
    },
}

@st.cache_resource
def get_supabase_client():
    """Create one server-side Supabase client using Streamlit Secrets."""
    url = st.secrets.get("SUPABASE_URL", "")
    key = st.secrets.get("SUPABASE_KEY", "")
    if not url or not key:
        raise RuntimeError(
            "SUPABASE_URL and SUPABASE_KEY are required in Streamlit Secrets."
        )
    return create_client(url, key)


def _python_value(value):
    """Convert pandas/numpy values into JSON-safe Python values."""
    if pd.isna(value):
        return None
    if isinstance(value, (pd.Timestamp, datetime, date)):
        return value.isoformat()
    if hasattr(value, "item"):
        return value.item()
    return value


def _to_database_record(record, sheet_name):
    mapping = TABLE_CONFIG[sheet_name]["columns"]
    return {
        database_column: _python_value(record.get(display_column))
        for display_column, database_column in mapping.items()
    }


def read_sheet(sheet_name, dtype=None):
    """Read one Supabase table and return the existing display-column format."""
    config = TABLE_CONFIG[sheet_name]
    response = get_supabase_client().table(config["table"]).select("*").execute()
    rows = response.data or []
    reverse_mapping = {value: key for key, value in config["columns"].items()}
    display_rows = [
        {reverse_mapping[key]: value for key, value in row.items() if key in reverse_mapping}
        for row in rows
    ]
    dataframe = pd.DataFrame(display_rows, columns=list(config["columns"].keys()))
    if dtype:
        for column, requested_type in dtype.items():
            if column in dataframe.columns and requested_type is str:
                dataframe[column] = dataframe[column].fillna("").astype(str)
    return dataframe


def write_sheet(sheet_name, dataframe):
    """Synchronize a master-data editor with its Supabase table."""
    config = TABLE_CONFIG[sheet_name]
    table = get_supabase_client().table(config["table"])
    records = [
        _to_database_record(record, sheet_name)
        for record in dataframe.to_dict("records")
    ]
    existing = table.select(config["key"]).execute().data or []
    existing_keys = {str(row[config["key"]]) for row in existing}
    incoming_keys = {
        str(record[config["key"]]) for record in records
        if record.get(config["key"]) is not None
    }
    if records:
        table.upsert(records, on_conflict=config["key"]).execute()
    for removed_key in existing_keys - incoming_keys:
        table.delete().eq(config["key"], removed_key).execute()


def load_employees():
    employee_df = read_sheet(EMPLOYEE_SHEET, dtype={"Associate ID": str})
    employee_df["Associate ID"] = employee_df["Associate ID"].fillna("").astype(str).str.strip()
    return employee_df


def append_employee(employee):
    record = _to_database_record(employee, EMPLOYEE_SHEET)
    get_supabase_client().table("employees").insert(record).execute()


def load_shift_rates():
    return read_sheet(SHIFT_RATE_SHEET)


def load_shift_timing_rates():
    response = get_supabase_client().table(SHIFT_TIMING_TABLE).select(
        "office_timing,allowance_inr_per_day,active"
    ).order("office_timing").execute()
    return pd.DataFrame([{
        "Office Timing": row.get("office_timing", ""),
        "Allowance INR Per Day": row.get("allowance_inr_per_day", 0),
        "Active": row.get("active", "Yes"),
    } for row in (response.data or [])], columns=SHIFT_TIMING_COLUMNS)


def write_shift_timing_rates(dataframe):
    table = get_supabase_client().table(SHIFT_TIMING_TABLE)
    records = [{
        "office_timing": str(row.get("Office Timing", "")).strip(),
        "allowance_inr_per_day": float(row.get("Allowance INR Per Day", 0) or 0),
        "active": str(row.get("Active", "Yes")).strip() or "Yes",
    } for row in dataframe.to_dict("records") if str(row.get("Office Timing", "")).strip()]
    table.delete().neq("office_timing", "").execute()
    if records:
        table.insert(records).execute()


def load_allowance_entries():
    allowance_df = read_sheet(ALLOWANCE_SHEET, dtype={"Associate ID": str})
    if "Associate ID" in allowance_df.columns:
        allowance_df["Associate ID"] = allowance_df["Associate ID"].fillna("").astype(str).str.strip()
    return allowance_df


def append_allowance_entry(entry):
    record = _to_database_record(entry, ALLOWANCE_SHEET)
    get_supabase_client().table("allowance_entries").insert(record).execute()


def find_employees(search_text):
    """Find one active employee by exact Associate ID only."""
    search_value = str(search_text).strip()
    if not search_value:
        return pd.DataFrame(columns=EMPLOYEE_COLUMNS)
    employee_df = load_employees()
    employee_df = employee_df[
        employee_df["Active"].fillna("Yes").astype(str).str.strip().str.lower() == "yes"
    ].copy()
    ids = employee_df["Associate ID"].fillna("").astype(str).str.strip()
    return employee_df[ids == search_value].copy()


def duplicate_entry_exists(associate_id, from_date, to_date, shift):
    """Prevent duplicate employee/date-range/shift submissions."""
    response = (
        get_supabase_client().table("allowance_entries")
        .select("entry_id")
        .eq("associate_id", str(associate_id).strip())
        .eq("from_date", str(from_date))
        .eq("to_date", str(to_date))
        .eq("shift", str(shift).strip())
        .limit(1)
        .execute()
    )
    return bool(response.data)


def calculate_weekdays(from_date, to_date):
    """Calculate Monday-to-Friday working days without company holidays."""
    if from_date > to_date:
        return 0
    date_range = pd.date_range(start=from_date, end=to_date, freq="D")
    return sum(current_date.weekday() < 5 for current_date in date_range)


def create_excel_download(dataframe, sheet_name):
    """Create an in-memory Excel report for downloading."""
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        dataframe.to_excel(writer, index=False, sheet_name=sheet_name)
    output.seek(0)
    return output.getvalue()


def create_combined_excel_download(allowance_dataframe, employee_dataframe):
    """Create the requested Breeze India Additional Expense Tracker report."""
    allowance_export = allowance_dataframe.copy()
    employee_export = employee_dataframe.copy()

    for dataframe in (allowance_export, employee_export):
        dataframe["Associate ID"] = (
            dataframe["Associate ID"].fillna("").astype(str).str.strip()
        )

    # Employee Master fields are merged using Associate ID.
    employee_lookup = employee_export[
        [
            "Associate ID",
            "Fiserv Emp ID",
            "Employee Business Title",
            "Fiserv BU Name",
            "Manager Name",
        ]
    ].drop_duplicates(subset=["Associate ID"], keep="last")

    # Avoid a duplicate Manager Name column from the Allowance Report.
    allowance_export = allowance_export.drop(columns=["Manager Name"], errors="ignore")
    combined_dataframe = allowance_export.merge(
        employee_lookup,
        on="Associate ID",
        how="left",
    )

    from_dates = combined_dataframe["From Date"].fillna("").astype(str).str.strip()
    to_dates = combined_dataframe["To Date"].fillna("").astype(str).str.strip()
    combined_dataframe["Allowance Date"] = from_dates + " -> " + to_dates

    export_dataframe = combined_dataframe[
        [
            "Project Name",
            "Associate ID",
            "Fiserv Emp ID",
            "Associate Name",
            "Employee Business Title",
            "Fiserv BU Name",
            "Manager Name",
            "Allowance Date",
            "Month",
            "Shift",
            "Total Shift Allowance INR",
            "Clarity PR#/INC#/CHG",
            "Comments",
            "Submitted Date",
            "Submitted By",
        ]
    ].copy()

    export_dataframe.rename(
        columns={
            "Associate ID": "Infinite Emp#",
            "Associate Name": "Employee Name",
            "Manager Name": "Infinite Manager Name",
            "Shift": "Type of Expense",
            "Total Shift Allowance INR": "Total Amount",
            "Comments": "Remarks",
            "Submitted Date": "Date of Submission",
        },
        inplace=True,
    )
    export_dataframe.insert(0, "S.No", range(1, len(export_dataframe) + 1))

    sheet_name = "Breeze India Expense Tracker"
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        export_dataframe.to_excel(writer, index=False, sheet_name=sheet_name)
        worksheet = writer.book[sheet_name]
        header_fill = PatternFill(fill_type="solid", fgColor="ADD8E6")
        header_font = Font(bold=True, color="000000")
        header_alignment = Alignment(horizontal="center", vertical="center")

        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_alignment

        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        for column_cells in worksheet.columns:
            maximum_length = max(
                len(str(cell.value)) if cell.value is not None else 0
                for cell in column_cells
            )
            column_letter = get_column_letter(column_cells[0].column)
            worksheet.column_dimensions[column_letter].width = min(maximum_length + 2, 40)

        total_amount_column = export_dataframe.columns.get_loc("Total Amount") + 1
        for row_number in range(2, worksheet.max_row + 1):
            worksheet.cell(row=row_number, column=total_amount_column).number_format = '#,##0.00'

    output.seek(0)
    return output.getvalue()

# =========================================================
# INITIALIZE SUPABASE CONNECTION
# =========================================================
try:
    get_supabase_client().table("employees").select("associate_id").limit(1).execute()
except Exception as error:
    st.error(f"Unable to connect to the Supabase backend: {error}")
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
            Allowance Management
        </div>
        <div class="application-subtitle">
            Employee lookup, allowance entry, validation,
            calculation and Excel reporting
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)


# Access is based only on the current Associate ID lookup.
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

    with st.form(key="employee_search_form", clear_on_submit=False):
        search_column, button_column = st.columns(
            [4, 1],
            vertical_alignment="bottom",
        )

        with search_column:
            employee_search_input = st.text_input(
                "Associate ID",
                placeholder="Enter Associate ID",
                key="associate_search_input",
            )

        with button_column:
            search_clicked = st.form_submit_button(
                "Search Employee",
                type="primary",
                use_container_width=True,
            )

    if search_clicked:
        entered_id = employee_search_input.strip()
        # Reset the previous employee and all employee-dependent widgets first.
        st.session_state.selected_employee = None
        st.session_state.employee_search_results = []
        st.session_state.employee_not_found = False
        st.session_state.show_add_employee_form = False
        st.session_state.searched_associate_id = entered_id
        st.session_state.form_version += 1

        if entered_id in SUPER_ADMIN_IDS:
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
                "in the Employee Master."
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
                    new_fiserv_emp_id = st.text_input("Fiserv Emp ID")
                    new_employee_business_title = st.text_input(
                        "Employee Business Title"
                    )

                with new_employee_column_2:
                    new_fiserv_bu_name = st.text_input("Fiserv BU Name")
                    new_gender = st.selectbox(
                        "Gender",
                        options=["Male", "Female", "Other"],
                    )
                    new_email = st.text_input("Email")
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
                if not new_fiserv_emp_id.strip():
                    new_employee_errors.append("Fiserv Emp ID is required.")
                if not new_employee_business_title.strip():
                    new_employee_errors.append(
                        "Employee Business Title is required."
                    )
                if not new_fiserv_bu_name.strip():
                    new_employee_errors.append("Fiserv BU Name is required.")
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
                        "Fiserv Emp ID": new_fiserv_emp_id.strip(),
                        "Employee Business Title": new_employee_business_title.strip(),
                        "Fiserv BU Name": new_fiserv_bu_name.strip(),
                        "Gender": new_gender,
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
                persistent Employee Master.
            </div>
            """,
            unsafe_allow_html=True,
        )

        # Complete Employee Master details shown read-only after Search Employee.
        employee_column_1, employee_column_2 = st.columns(2)
        with employee_column_1:
            st.text_input("Associate ID", value=str(selected_employee.get("Associate ID", "")), disabled=True, key=f"display_associate_id_{st.session_state.form_version}")
            st.text_input("Associate Name", value=str(selected_employee.get("Associate Name", "")), disabled=True, key=f"display_associate_name_{st.session_state.form_version}")
            st.text_input("Fiserv Emp ID", value=str(selected_employee.get("Fiserv Emp ID", "")), disabled=True, key=f"display_fiserv_emp_id_{st.session_state.form_version}")
            st.text_input("Employee Business Title", value=str(selected_employee.get("Employee Business Title", "")), disabled=True, key=f"display_business_title_{st.session_state.form_version}")
            st.text_input("Active", value=str(selected_employee.get("Active", "")), disabled=True, key=f"display_active_{st.session_state.form_version}")
        with employee_column_2:
            st.text_input("Fiserv BU Name", value=str(selected_employee.get("Fiserv BU Name", "")), disabled=True, key=f"display_bu_name_{st.session_state.form_version}")
            st.text_input("Gender", value=str(selected_employee.get("Gender", "")), disabled=True, key=f"display_gender_{st.session_state.form_version}")
            st.text_input("Email", value=str(selected_employee.get("Email", "")), disabled=True, key=f"display_email_{st.session_state.form_version}")
            st.text_input("Manager Name", value=str(selected_employee.get("Manager Name", "")), disabled=True, key=f"display_manager_{st.session_state.form_version}")
            st.text_input("Product", value=str(selected_employee.get("Product", "")), disabled=True, key=f"display_product_{st.session_state.form_version}")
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

            is_shift_allowance = str(selected_shift).strip().lower() == "shift allowance"
            if is_shift_allowance:
                timing_df = load_shift_timing_rates()
                timing_df = timing_df[timing_df["Active"].fillna("Yes").astype(str).str.lower() == "yes"]
                if timing_df.empty:
                    st.error("Add active Shift Allowance Office Timing rates in Shift Rate Master.")
                    st.stop()
                office_timing = st.selectbox(
                    "Office Timing",
                    options=timing_df["Office Timing"].astype(str).tolist(),
                    key=f"shift_office_timing_{st.session_state.form_version}",
                )
                timing_row = timing_df[timing_df["Office Timing"] == office_timing].iloc[0]
                default_office_timing = office_timing
                default_allowance_rate = float(timing_row["Allowance INR Per Day"])
            is_weekend_allowance = (
                str(selected_shift).strip().lower() == "weekend allowance"
            )

            if is_weekend_allowance:
                # Weekend Allowance is intentionally separate from normal
                # weekday shifts. Only Saturday/Sunday options are offered.
                weekend_date_options = [
                    current_date.date()
                    for current_date in pd.date_range(
                        start=date.today(),
                        end=date.today() + timedelta(days=365),
                        freq="D",
                    )
                    if current_date.weekday() >= 5
                ]
                selected_weekend_dates = st.multiselect(
                    "Weekend Allowance Date(s)",
                    options=weekend_date_options,
                    format_func=lambda selected_date: selected_date.strftime(
                        "%A, %d %B %Y"
                    ),
                    help=(
                        "Only Saturdays and Sundays are available. "
                        "Future weekend dates up to one year can be selected."
                    ),
                    key=f"weekend_dates_{st.session_state.form_version}",
                )
                if selected_weekend_dates:
                    ordered_weekend_dates = sorted(selected_weekend_dates)
                    from_date = ordered_weekend_dates[0]
                    to_date = ordered_weekend_dates[-1]
                    calculated_working_days = len(ordered_weekend_dates)
                else:
                    from_date = date.today()
                    to_date = date.today()
                    calculated_working_days = 0

                input_column_1, input_column_2 = st.columns(2)
                with input_column_1:
                    if is_shift_allowance:
                        office_timing = default_office_timing
                    else:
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
                        disabled=True,
                        key=f"weekend_working_days_{len(selected_weekend_dates)}_{st.session_state.form_version}",
                    )
                with input_column_2:
                    final_allowance_days = st.number_input(
                        "Final Allowance Days",
                        min_value=0,
                        max_value=366,
                        value=int(calculated_working_days),
                        step=1,
                        disabled=True,
                        key=f"weekend_final_days_{len(selected_weekend_dates)}_{st.session_state.form_version}",
                    )
                    allowance_rate = st.number_input(
                        "Shift Allowance (INR) / Day",
                        min_value=0.0,
                        value=float(default_allowance_rate),
                        step=50.0,
                        format="%.2f",
                        key=f"allowance_rate_{selected_shift}_{st.session_state.form_version}",
                    )
            else:
                date_column_1, date_column_2 = st.columns(2)
                with date_column_1:
                    from_date = st.date_input(
                        "From Date",
                        value=date.today(),
                        max_value=date.today() + timedelta(days=365),
                        help="Future dates up to one year can be selected.",
                        key=f"from_date_{st.session_state.form_version}",
                    )
                with date_column_2:
                    to_date = st.date_input(
                        "To Date",
                        value=date.today(),
                        max_value=date.today() + timedelta(days=365),
                        help="Select a future end date up to one year ahead.",
                        key=f"to_date_{st.session_state.form_version}",
                    )
                calculated_working_days = calculate_weekdays(from_date, to_date)
                input_column_1, input_column_2 = st.columns(2)
                with input_column_1:
                    # Shift Allowance already renders the Office Timing dropdown above.
                    # Keep the existing text input for every other normal allowance type.
                    if not is_shift_allowance:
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
                        key=(
                            f"working_days_{from_date}_{to_date}_"
                            f"{st.session_state.form_version}"
                        ),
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
                        key=(
                            f"final_days_{from_date}_{to_date}_"
                            f"{st.session_state.form_version}"
                        ),
                    )
                    allowance_rate = st.number_input(
                        "Shift Allowance (INR) / Day",
                        min_value=0.0,
                        value=float(default_allowance_rate),
                        step=50.0,
                        format="%.2f",
                        disabled=is_shift_allowance,
                        key=f"allowance_rate_{selected_shift}_{default_office_timing}_{st.session_state.form_version}",
                    )
            additional_column_1, additional_column_2, additional_column_3 = st.columns(3)
            with additional_column_1:
                project_name = st.selectbox("Project Name", options=["Breeze-OPS", "Breeze-Non OPS"], key=f"project_name_{st.session_state.form_version}")
            with additional_column_2:
                clarity_reference = st.text_input("Clarity PR#/INC#/CHG", placeholder="Enter PR, INC or CHG reference", key=f"clarity_reference_{st.session_state.form_version}")
            with additional_column_3:
                transportation = st.selectbox("Transportation", options=["Yes", "No"], key=f"transportation_{st.session_state.form_version}")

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

                if not clarity_reference.strip():
                    validation_errors.append("Clarity PR#/INC#/CHG is required.")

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
                if is_weekend_allowance and not selected_weekend_dates:
                    validation_errors.append(
                        "Select at least one Saturday or Sunday for Weekend Allowance."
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
                        "Project Name": project_name,
                    "Clarity PR#/INC#/CHG": clarity_reference.strip(),
                    "Transportation": transportation,
                    "Office Timing": office_timing.strip(),
                        "Shift": selected_shift,
                        "Month": from_date.strftime("%B"),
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

        st.subheader("Breeze India - Additional Expence Tracker")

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

                filter_column_1, filter_column_2, filter_column_3, filter_column_4 = st.columns(4)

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

                with filter_column_4:
                    month_order = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]
                    available_months = set(allowance_df["Month"].dropna().astype(str).str.strip().tolist())
                    month_options = ["All"] + [month for month in month_order if month in available_months]
                    selected_month = st.selectbox("Month", options=month_options)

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

                if selected_month != "All":
                    filtered_df = filtered_df[
                        filtered_df["Month"].fillna("").astype(str).str.strip() == selected_month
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


                employee_master_for_export = load_employees()
                combined_report_download = create_combined_excel_download(
                    filtered_df,
                    employee_master_for_export,
                )

                st.download_button(
                    label="Download Breeze India - Additional Expence Tracker",
                    data=combined_report_download,
                    file_name=(
                        "Breeze India - Additional Expence Tracker - "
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
            "Changes are saved persistently to Supabase."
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
                    "Fiserv Emp ID": st.column_config.TextColumn(
                        "Fiserv Emp ID",
                    ),
                    "Employee Business Title": st.column_config.TextColumn(
                        "Employee Business Title",
                    ),
                    "Fiserv BU Name": st.column_config.TextColumn(
                        "Fiserv BU Name",
                    ),
                    "Gender": st.column_config.SelectboxColumn(
                        "Gender",
                        options=["Male", "Female", "Other"],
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
            "Changes are saved persistently to Supabase."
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

        st.divider()
        st.subheader("Shift Allowance Office Timing Rates")
        st.caption("Maintain one daily allowance rate for each Office Timing.")
        try:
            timing_df = load_shift_timing_rates()
            edited_timing_df = st.data_editor(
                timing_df, use_container_width=True, hide_index=True,
                num_rows="dynamic",
                column_config={
                    "Office Timing": st.column_config.TextColumn("Office Timing", required=True),
                    "Allowance INR Per Day": st.column_config.NumberColumn(
                        "Allowance INR Per Day", min_value=0.0, step=50.0,
                        format="₹%.2f", required=True
                    ),
                    "Active": st.column_config.SelectboxColumn(
                        "Active", options=["Yes", "No"], required=True
                    ),
                }, key="shift_timing_rate_editor"
            )
            if st.button("Save Shift Allowance Timing Rates", type="primary"):
                names = edited_timing_df["Office Timing"].fillna("").astype(str).str.strip()
                errors = []
                if (names == "").any(): errors.append("Office Timing cannot be blank.")
                if names.str.lower().duplicated().any(): errors.append("Duplicate Office Timings are not allowed.")
                rates = pd.to_numeric(edited_timing_df["Allowance INR Per Day"], errors="coerce")
                if rates.isna().any() or (rates < 0).any(): errors.append("Rates must be zero or greater.")
                if errors:
                    for error in errors: st.error(error)
                else:
                    write_shift_timing_rates(edited_timing_df[SHIFT_TIMING_COLUMNS])
                    st.success("Shift Allowance Office Timing rates saved successfully.")
                    st.rerun()
        except Exception as error:
            st.error(f"Unable to load Shift Allowance Office Timing rates: {error}")
