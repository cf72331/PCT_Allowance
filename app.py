from pathlib import Path
from datetime import date, datetime
from io import BytesIO
import uuid

import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Shift Allowance Management",
    page_icon="💰",
    layout="wide",
)

BASE_DIR = Path(__file__).resolve().parent
EXCEL_FILE = BASE_DIR / "allowance_backend.xlsx"

EMPLOYEE_SHEET = "Employees"
SHIFT_SHEET = "ShiftRates"
ALLOWANCE_SHEET = "AllowanceEntries"

EMPLOYEE_COLUMNS = [
    "Associate ID", "Associate Name", "Email",
    "Manager Name", "Product", "Active"
]

SHIFT_COLUMNS = [
    "Shift", "Office Timing", "Allowance INR Per Day", "Active"
]

ALLOWANCE_COLUMNS = [
    "Entry ID", "Submitted Date", "Submitted By",
    "Associate ID", "Associate Name", "Email",
    "Manager Name", "Product", "Office Timing", "Shift",
    "From Date", "To Date", "Working Days", "Comments",
    "Final Allowance Days", "Shift Allowance INR Per Day",
    "Total Shift Allowance INR", "Status"
]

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
]

INITIAL_SHIFTS = [
    {
        "Shift": "General Shift",
        "Office Timing": "9:00 AM - 6:00 PM",
        "Allowance INR Per Day": 0.0,
        "Active": "Yes",
    },
    {
        "Shift": "Second Shift",
        "Office Timing": "2:00 PM - 11:00 PM",
        "Allowance INR Per Day": 250.0,
        "Active": "Yes",
    },
    {
        "Shift": "Night Shift",
        "Office Timing": "9:00 PM - 6:00 AM",
        "Allowance INR Per Day": 500.0,
        "Active": "Yes",
    },
]


def create_backend():
    if EXCEL_FILE.exists():
        return

    employees = pd.DataFrame(INITIAL_EMPLOYEES, columns=EMPLOYEE_COLUMNS)
    shifts = pd.DataFrame(INITIAL_SHIFTS, columns=SHIFT_COLUMNS)
    entries = pd.DataFrame(columns=ALLOWANCE_COLUMNS)

    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        employees.to_excel(writer, sheet_name=EMPLOYEE_SHEET, index=False)
        shifts.to_excel(writer, sheet_name=SHIFT_SHEET, index=False)
        entries.to_excel(writer, sheet_name=ALLOWANCE_SHEET, index=False)


def read_sheet(sheet_name, dtype=None):
    return pd.read_excel(
        EXCEL_FILE,
        sheet_name=sheet_name,
        dtype=dtype,
        engine="openpyxl",
    )


def replace_sheet(sheet_name, dataframe):
    with pd.ExcelWriter(
        EXCEL_FILE,
        engine="openpyxl",
        mode="a",
        if_sheet_exists="replace",
    ) as writer:
        dataframe.to_excel(writer, sheet_name=sheet_name, index=False)


def load_employees():
    df = read_sheet(EMPLOYEE_SHEET, dtype={"Associate ID": str})
    df["Associate ID"] = df["Associate ID"].fillna("").astype(str).str.strip()
    return df


def load_shifts():
    return read_sheet(SHIFT_SHEET)


def load_entries():
    df = read_sheet(ALLOWANCE_SHEET, dtype={"Associate ID": str})
    if "Associate ID" in df.columns:
        df["Associate ID"] = df["Associate ID"].fillna("").astype(str).str.strip()
    return df


def find_employee(associate_id):
    value = str(associate_id).strip()
    if not value:
        return None

    df = load_employees()
    match = df[df["Associate ID"] == value]

    if "Active" in match.columns:
        match = match[
            match["Active"].fillna("Yes").astype(str).str.strip().str.lower() == "yes"
        ]

    if match.empty:
        return None
    return match.iloc[0].to_dict()


def calculate_weekdays(from_date, to_date):
    if from_date > to_date:
        return 0
    dates = pd.date_range(start=from_date, end=to_date, freq="D")
    return sum(item.weekday() < 5 for item in dates)


def duplicate_exists(associate_id, from_date, to_date, shift):
    df = load_entries()
    if df.empty:
        return False

    duplicate = df[
        (df["Associate ID"].astype(str).str.strip() == str(associate_id).strip())
        & (df["From Date"].astype(str).str.strip() == str(from_date))
        & (df["To Date"].astype(str).str.strip() == str(to_date))
        & (df["Shift"].astype(str).str.strip() == str(shift).strip())
    ]
    return not duplicate.empty


def save_entry(entry):
    current = load_entries()
    updated = pd.concat(
        [current, pd.DataFrame([entry], columns=ALLOWANCE_COLUMNS)],
        ignore_index=True,
    )
    replace_sheet(ALLOWANCE_SHEET, updated)


def excel_download(dataframe, sheet_name):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        dataframe.to_excel(writer, sheet_name=sheet_name, index=False)
    output.seek(0)
    return output.getvalue()


try:
    create_backend()
except Exception as error:
    st.error(f"Unable to initialize Excel backend: {error}")
    st.stop()

if "selected_employee" not in st.session_state:
    st.session_state.selected_employee = None

st.title("💰 Shift Allowance Management")
st.caption("Employee lookup, allowance calculation, Excel storage and reporting")

entry_tab, report_tab, employee_tab, shift_tab = st.tabs(
    ["Allowance Entry", "Allowance Report", "Employee Master", "Shift Rate Master"]
)

with entry_tab:
    st.subheader("Find Employee")
    search_col, button_col = st.columns([4, 1], vertical_alignment="bottom")

    with search_col:
        associate_id_input = st.text_input(
            "Associate ID",
            placeholder="Enter Associate ID, for example 100101",
        )

    with button_col:
        search_clicked = st.button(
            "Search Employee",
            type="primary",
            width="stretch",
        )

    if search_clicked:
        employee = find_employee(associate_id_input)
        if employee is None:
            st.session_state.selected_employee = None
            st.error("Associate ID was not found or the employee is inactive.")
        else:
            st.session_state.selected_employee = employee
            st.success("Employee details loaded successfully.")

    employee = st.session_state.selected_employee

    if employee is None:
        st.info("Search for an employee to begin allowance entry.")
    else:
        left, right = st.columns(2)
        with left:
            st.text_input("Associate Name", value=str(employee.get("Associate Name", "")), disabled=True)
            st.text_input("Email", value=str(employee.get("Email", "")), disabled=True)
        with right:
            st.text_input("Manager Name", value=str(employee.get("Manager Name", "")), disabled=True)
            st.text_input("Product", value=str(employee.get("Product", "")), disabled=True)

        st.divider()
        st.subheader("Allowance Details")

        shifts = load_shifts()
        active_shifts = shifts[
            shifts["Active"].fillna("Yes").astype(str).str.strip().str.lower() == "yes"
        ].copy()

        if active_shifts.empty:
            st.error("No active shifts are configured in Shift Rate Master.")
        else:
            shift_names = active_shifts["Shift"].dropna().astype(str).tolist()
            selected_shift = st.selectbox("Shift (As per Infinite)", shift_names)
            shift_row = active_shifts[active_shifts["Shift"] == selected_shift].iloc[0]

            default_timing = str(shift_row.get("Office Timing", ""))
            default_rate = float(shift_row.get("Allowance INR Per Day", 0) or 0)

            date_col1, date_col2 = st.columns(2)
            with date_col1:
                from_date = st.date_input("From Date", value=date.today())
            with date_col2:
                to_date = st.date_input("To Date", value=date.today())

            calculated_days = calculate_weekdays(from_date, to_date)

            form_col1, form_col2 = st.columns(2)
            with form_col1:
                office_timing = st.text_input("Office Timing", value=default_timing)
                working_days = st.number_input(
                    "Working Days",
                    min_value=0,
                    max_value=366,
                    value=int(calculated_days),
                    step=1,
                )
            with form_col2:
                final_days = st.number_input(
                    "Final Allowance Days",
                    min_value=0,
                    max_value=366,
                    value=int(calculated_days),
                    step=1,
                )
                allowance_rate = st.number_input(
                    "Shift Allowance (INR) / Day",
                    min_value=0.0,
                    value=default_rate,
                    step=50.0,
                    format="%.2f",
                )

            comments = st.text_area("Comments")
            submitted_by = st.text_input("Submitted By")
            total = float(final_days) * float(allowance_rate)
            st.metric("Total Shift Allowance (INR)", f"₹{total:,.2f}")

            save_clicked = st.button(
                "Save Allowance Entry",
                type="primary",
                width="stretch",
            )

            if save_clicked:
                errors = []
                calendar_days = (to_date - from_date).days + 1

                if not office_timing.strip():
                    errors.append("Office Timing is required.")
                if from_date > to_date:
                    errors.append("From Date cannot be later than To Date.")
                if working_days > calendar_days:
                    errors.append("Working Days cannot exceed the selected calendar period.")
                if final_days > working_days:
                    errors.append("Final Allowance Days cannot exceed Working Days.")
                if final_days <= 0:
                    errors.append("Final Allowance Days must be greater than zero.")
                if not submitted_by.strip():
                    errors.append("Submitted By is required.")
                if duplicate_exists(
                    employee["Associate ID"], from_date, to_date, selected_shift
                ):
                    errors.append("A duplicate entry exists for this employee, date range and shift.")

                if errors:
                    for error in errors:
                        st.error(error)
                else:
                    entry = {
                        "Entry ID": str(uuid.uuid4())[:8].upper(),
                        "Submitted Date": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        "Submitted By": submitted_by.strip(),
                        "Associate ID": str(employee.get("Associate ID", "")),
                        "Associate Name": str(employee.get("Associate Name", "")),
                        "Email": str(employee.get("Email", "")),
                        "Manager Name": str(employee.get("Manager Name", "")),
                        "Product": str(employee.get("Product", "")),
                        "Office Timing": office_timing.strip(),
                        "Shift": selected_shift,
                        "From Date": str(from_date),
                        "To Date": str(to_date),
                        "Working Days": int(working_days),
                        "Comments": comments.strip(),
                        "Final Allowance Days": int(final_days),
                        "Shift Allowance INR Per Day": float(allowance_rate),
                        "Total Shift Allowance INR": total,
                        "Status": "Submitted",
                    }
                    try:
                        save_entry(entry)
                        st.success("Allowance entry saved successfully.")
                    except PermissionError:
                        st.error("Close allowance_backend.xlsx and submit again.")
                    except Exception as error:
                        st.error(f"Unable to save entry: {error}")

with report_tab:
    st.subheader("Allowance Report")
    entries = load_entries()

    if entries.empty:
        st.info("No allowance entries are available.")
    else:
        amount = pd.to_numeric(
            entries["Total Shift Allowance INR"], errors="coerce"
        ).fillna(0)

        m1, m2, m3 = st.columns(3)
        m1.metric("Records", len(entries))
        m2.metric("Employees", entries["Associate ID"].astype(str).nunique())
        m3.metric("Total Allowance", f"₹{amount.sum():,.2f}")

        search = st.text_input("Search Report")
        filtered = entries.copy()

        if search.strip():
            value = search.strip().lower()
            columns = [
                "Associate ID", "Associate Name", "Email",
                "Manager Name", "Product", "Shift", "Submitted By"
            ]
            mask = pd.Series(False, index=filtered.index)
            for column in columns:
                mask = mask | filtered[column].fillna("").astype(str).str.lower().str.contains(
                    value, regex=False
                )
            filtered = filtered[mask]

        st.dataframe(filtered, width="stretch", hide_index=True)
        st.download_button(
            "Download Excel Report",
            data=excel_download(filtered, "AllowanceReport"),
            file_name=f"Shift_Allowance_Report_{date.today()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

with employee_tab:
    st.subheader("Employee Master")
    employees = load_employees()

    edited_employees = st.data_editor(
        employees,
        width="stretch",
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "Active": st.column_config.SelectboxColumn(
                "Active", options=["Yes", "No"], required=True
            )
        },
    )

    if st.button("Save Employee Master", type="primary"):
        edited_employees["Associate ID"] = (
            edited_employees["Associate ID"].fillna("").astype(str).str.strip()
        )

        if (edited_employees["Associate ID"] == "").any():
            st.error("Associate ID cannot be blank.")
        elif edited_employees["Associate ID"].duplicated().any():
            st.error("Duplicate Associate IDs are not allowed.")
        else:
            try:
                replace_sheet(EMPLOYEE_SHEET, edited_employees[EMPLOYEE_COLUMNS])
                st.session_state.selected_employee = None
                st.success("Employee Master saved successfully.")
                st.rerun()
            except PermissionError:
                st.error("Close allowance_backend.xlsx and save again.")

with shift_tab:
    st.subheader("Shift Rate Master")
    shifts = load_shifts()

    edited_shifts = st.data_editor(
        shifts,
        width="stretch",
        hide_index=True,
        num_rows="dynamic",
        column_config={
            "Allowance INR Per Day": st.column_config.NumberColumn(
                "Allowance INR Per Day",
                min_value=0.0,
                step=50.0,
                format="₹%.2f",
                required=True,
            ),
            "Active": st.column_config.SelectboxColumn(
                "Active", options=["Yes", "No"], required=True
            ),
        },
    )

    if st.button("Save Shift Rate Master", type="primary"):
        edited_shifts["Shift"] = edited_shifts["Shift"].fillna("").astype(str).str.strip()
        rates = pd.to_numeric(
            edited_shifts["Allowance INR Per Day"], errors="coerce"
        )

        if (edited_shifts["Shift"] == "").any():
            st.error("Shift name cannot be blank.")
        elif edited_shifts["Shift"].str.lower().duplicated().any():
            st.error("Duplicate shift names are not allowed.")
        elif rates.isna().any() or (rates < 0).any():
            st.error("Allowance rate must be a valid value of zero or greater.")
        else:
            try:
                replace_sheet(SHIFT_SHEET, edited_shifts[SHIFT_COLUMNS])
                st.success("Shift Rate Master saved successfully.")
                st.rerun()
            except PermissionError:
                st.error("Close allowance_backend.xlsx and save again.")

st.divider()
st.warning(
    "Important: Excel storage is suitable for local testing. On Streamlit Community Cloud, "
    "local file changes are not guaranteed to persist after an app restart or redeployment. "
    "Use SharePoint, Azure SQL, PostgreSQL or another shared database for production data."
)
