
import os
import zipfile
from pathlib import Path
from datetime import datetime

import pandas as pd
import streamlit as st
import pyperclip

from playwright.sync_api import sync_playwright

from openpyxl import load_workbook
from openpyxl.styles import (
    Font,
    PatternFill,
    Alignment,
    Border,
    Side
)
from openpyxl.utils import get_column_letter


# ==================================================
# STREAMLIT CONFIGURATION
# ==================================================

st.set_page_config(
    page_title="SAP Sales Register Agent",
    layout="wide"
)

st.title("SAP Sales Register Agent")


# ==================================================
# SAP CONFIGURATION
# ==================================================

SAP_URL = (
    "https://vhntqws3wd01.sap.ntfholding.com:44380/"
    "sap/bc/ui2/flp?sap-client=100&sap-language=EN"
)

SAP_ORIGIN = (
    "https://vhntqws3wd01.sap.ntfholding.com:44380"
)

SAP_USER = "IT_20240"


# ==================================================
# CUSTOMER CODES
# ==================================================

CUSTOMERS = [
    "1300000003", "1100000076", "1100000077",
    "1100000083", "1100000448", "1300000006",
    "1300000007", "1300000034", "1300000012",
    "1300000005", "1100000026", "1100000041",
    "1100000087", "1100000550", "1300000013",
    "1100000008", "1100000027", "1100000018",
    "1100000098", "1100000103", "1100000023",
    "1100000072", "1100000090", "1300000001",
    "1100000025", "1300000004", "1300000032",
    "1000001577"
]


# ==================================================
# CUSTOMER SHORT NAME MAPPING
# ==================================================

CUSTOMER_SHORT_NAMES = {

    "1000001577": "Zen",
    "1100000448": "CNH",
    "1100000008": "JCB",
    "1100000018": "JBM",
    "1100000023": "SDF",
    "1100000025": "GEHC",
    "1100000026": "JCB",
    "1100000027": "JCB",
    "1100000041": "JCB",
    "1100000072": "TML",
    "1100000076": "CNH",
    "1100000077": "CNH",
    "1100000083": "CNH",
    "1100000087": "JCB",
    "1100000090": "MTO",
    "1100000098": "JBM",
    "1100000103": "JBM",
    "1100000550": "JCB",
    "1300000001": "Hispacold",
    "1300000003": "AL",
    "1300000004": "SAF",
    "1300000005": "CNH",
    "1300000006": "CNH",
    "1300000007": "CNH",
    "1300000012": "CNH",
    "1300000013": "JCB",
    "1300000032": "SAF",
    "1300000034": "CNH"
}


# ==================================================
# TOOLING SHORT NAME ORDER
# ==================================================

TOOLING_NAMES = [
    "JCB",
    "JBM",
    "SDF",
    "Zen",
    "CNH",
    "AL"
]


# ==================================================
# BASIC AMOUNT EXCLUDED BILLING TYPES
# ==================================================

EXCLUDED_BASIC_BILLING_TYPES = [
    "S1",
    "ZFOC",
    "ZVRI"
]


# ==================================================
# DOWNLOAD FOLDER
# ==================================================

def get_download_folder():

    home = Path.home()

    if os.name == "nt":

        try:

            import winreg

            key_path = (
                r"Software\Microsoft\Windows\CurrentVersion"
                r"\Explorer\User Shell Folders"
            )

            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                key_path
            ) as key:

                value, _ = winreg.QueryValueEx(
                    key,
                    "{374DE290-123F-4565-9164-39C4925E467B}"
                )

            folder = Path(
                os.path.expandvars(value)
            ).expanduser()

            if folder.is_dir():
                return folder

        except (OSError, ImportError):
            pass

    for folder in [
        home / "Downloads",
        home / "OneDrive" / "Downloads"
    ]:

        if folder.is_dir():
            return folder

    folder = home / "Downloads"

    folder.mkdir(
        parents=True,
        exist_ok=True
    )

    return folder


# ==================================================
# XLSX VALIDATION
# ==================================================

def validate_xlsx(file_path):

    if not file_path.is_file():
        return False, "File does not exist."

    if file_path.stat().st_size == 0:
        return False, "File is empty."

    if not zipfile.is_zipfile(file_path):
        return False, "File is not a valid XLSX workbook."

    try:

        with zipfile.ZipFile(file_path, "r") as workbook:

            contents = workbook.namelist()

            if (
                "xl/workbook.xml" not in contents
                or "[Content_Types].xml" not in contents
            ):

                return False, "XLSX structure is incomplete."

            bad_entry = workbook.testzip()

            if bad_entry:
                return False, f"Corrupted entry: {bad_entry}"

        return True, "Valid XLSX workbook."

    except (OSError, zipfile.BadZipFile) as error:

        return False, str(error)


# ==================================================
# SAVE SAP DOWNLOAD
# ==================================================

def save_download(download, download_dir, file_name):

    preferred_path = (
        download_dir / f"{file_name}.xlsx"
    )

    try:

        download.save_as(
            str(preferred_path)
        )

        return preferred_path

    except PermissionError:

        timestamp = datetime.now().strftime("%H%M%S")

        alternate_path = (
            download_dir /
            f"{file_name}_{timestamp}.xlsx"
        )

        download.save_as(
            str(alternate_path)
        )

        return alternate_path


# ==================================================
# OPEN EXCEL FILE
# ==================================================

def open_excel_file(file_path):

    if os.name != "nt":

        raise OSError(
            "Automatic opening is supported on Windows only."
        )

    if not file_path.is_file():

        raise FileNotFoundError(
            str(file_path)
        )

    os.startfile(str(file_path))


# ==================================================
# CLEAN COLUMN NAMES
# ==================================================

def clean_column_names(df):

    df.columns = (
        df.columns.astype(str)
        .str.replace("\u00a0", " ", regex=False)
        .str.strip()
    )

    return df


# ==================================================
# FIND SOURCE COLUMN
# ==================================================

def find_column(df, possible_names, required=True):

    normalized = {
        str(column).strip().casefold(): column
        for column in df.columns
    }

    for name in possible_names:

        match = normalized.get(
            name.strip().casefold()
        )

        if match is not None:
            return match

    if required:

        raise ValueError(
            f"Required column not found.\n"
            f"Expected one of: {possible_names}\n"
            f"Available columns: {df.columns.tolist()}"
        )

    return None


# ==================================================
# CLEAN CUSTOMER CODE
# ==================================================

def clean_customer_code(series):

    return (
        series.astype("string")
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
    )


# ==================================================
# CONVERT AMOUNT TO NUMBER
# ==================================================

def clean_amount(series):

    return pd.to_numeric(
        series.astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("₹", "", regex=False)
        .str.strip(),
        errors="coerce"
    ).fillna(0)


# ==================================================
# CREATE BLANK ROW
# ==================================================

def create_blank_row(columns):

    return {
        column: None
        for column in columns
    }


# ==================================================
# SORT AND SEPARATE SHORT NAME GROUPS
# ==================================================

def sort_customer_groups(result):

    result = result.sort_values(
        by=["Short Name", "Customer"],
        key=lambda col: (
            col.astype(str)
            .str.strip()
            .str.casefold()
        ),
        kind="stable"
    ).reset_index(drop=True)

    customer_rows = []

    previous_short_name = None

    for _, row in result.iterrows():

        current_short_name = (
            str(row["Short Name"]).strip()
        )

        if (
            previous_short_name is not None
            and current_short_name != previous_short_name
        ):

            customer_rows.append(
                create_blank_row(result.columns)
            )

        customer_rows.append(row.to_dict())

        previous_short_name = current_short_name

    return pd.DataFrame(
        customer_rows,
        columns=result.columns
    )

# ==================================================
# CREATE ONE CUSTOMER + TOOLING SUMMARY
# ==================================================

def create_amount_summary(
    working,
    amount_column,
    fy_name,
    month_order
):

    # ==============================================
    # ALL CUSTOMER CODES
    # ==============================================

    all_customers = pd.DataFrame({
        "Customer": CUSTOMERS
    })

    all_customers["Customer"] = (
        all_customers["Customer"].astype(str)
    )

    # ==============================================
    # CUSTOMER DETAILS
    # ==============================================

    customer_details = (
        working.sort_values("Billing Date")
        .groupby("Customer", as_index=False)
        .agg(
            Name=("Name", "first"),
            **{
                "Short Name": ("Short Name", "first"),
                "Location": ("Location", "first")
            }
        )
    )

    # ==============================================
    # MONTHLY CUSTOMER SALES
    # ==============================================

    monthly = working.groupby(
        ["Customer", "Month"],
        as_index=False
    )[amount_column].sum()

    monthly = monthly.rename(
        columns={
            amount_column: "Amount"
        }
    )

    # ==============================================
    # CUSTOMER PIVOT
    # ==============================================

    if monthly.empty:

        pivot = pd.DataFrame(
            columns=["Customer"] + month_order
        )

    else:

        pivot = monthly.pivot(
            index="Customer",
            columns="Month",
            values="Amount"
        ).fillna(0)

        pivot.columns.name = None

        pivot = pivot.reindex(
            columns=month_order,
            fill_value=0
        ).reset_index()

    # ==============================================
    # MERGE CUSTOMER DETAILS
    # ==============================================

    result = all_customers.merge(
        customer_details,
        on="Customer",
        how="left"
    )

    result = result.merge(
        pivot,
        on="Customer",
        how="left"
    )

    # ==============================================
    # FILL CUSTOMER DETAILS
    # ==============================================

    result["Name"] = result["Name"].fillna("")

    result["Short Name"] = (
        result["Customer"]
        .map(CUSTOMER_SHORT_NAMES)
        .fillna("")
    )

    result["Location"] = (
        result["Location"].fillna("")
    )

    # ==============================================
    # FILL ZERO SALES
    # ==============================================

    for month in month_order:

        result[month] = result[month].fillna(0)

    # ==============================================
    # FINANCIAL YEAR TOTAL
    # ==============================================

    result[fy_name] = (
        result[month_order].sum(axis=1)
    )

    # ==============================================
    # CONVERT INTO LAKHS
    # ==============================================

    amount_columns = [fy_name] + month_order

    result[amount_columns] = (
        result[amount_columns] / 100000
    ).round(2)

    # ==============================================
    # FINAL CUSTOMER COLUMN ORDER
    # ==============================================

    result = result[
        [
            "Customer",
            "Name",
            "Short Name",
            "Location",
            fy_name
        ] + month_order
    ]

    result = sort_customer_groups(result)

    # ==================================================
    # TOOLING SALES SUMMARY
    # ONLY MATERIAL STARTING WITH MOL-
    # ==================================================

    tooling_data = working[
        working["Material"]
        .str.upper()
        .str.startswith("MOL-", na=False)
    ].copy()

    # ==============================================
    # FILTER TOOLING SHORT NAMES
    # ==============================================

    tooling_data = tooling_data[
        tooling_data["Short Name"].isin(
            TOOLING_NAMES
        )
    ].copy()

    # ==============================================
    # TOOLING MONTHLY SALES
    # ==============================================

    tooling_monthly = (
        tooling_data.groupby(
            ["Short Name", "Month"],
            as_index=False
        )[amount_column]
        .sum()
        .rename(
            columns={
                "Short Name": "Tooling",
                amount_column: "Amount"
            }
        )
    )

    # ==============================================
    # TOOLING PIVOT
    # ==============================================

    if tooling_monthly.empty:

        tooling_result = pd.DataFrame({
            "Tooling": TOOLING_NAMES
        })

        for month in month_order:

            tooling_result[month] = 0.0

    else:

        tooling_pivot = tooling_monthly.pivot(
            index="Tooling",
            columns="Month",
            values="Amount"
        ).fillna(0)

        tooling_pivot.columns.name = None

        tooling_pivot = tooling_pivot.reindex(
            index=TOOLING_NAMES,
            columns=month_order,
            fill_value=0
        )

        tooling_result = (
            tooling_pivot.reset_index()
        )

    # ==============================================
    # TOOLING FINANCIAL YEAR TOTAL
    # ==============================================

    tooling_result[fy_name] = (
        tooling_result[month_order].sum(axis=1)
    )

    # ==============================================
    # CONVERT TOOLING AMOUNT INTO LAKHS
    # ==============================================

    tooling_result[amount_columns] = (
        tooling_result[amount_columns] / 100000
    ).round(2)

    tooling_result = tooling_result[
        ["Tooling", fy_name] + month_order
    ]

    return result, tooling_result


# ==================================================
# CREATE BOTH SALES SUMMARIES
# ==================================================

def create_sales_summary(source_file, output_folder):

    # ==============================================
    # READ SAP EXCEL
    # ==============================================

    df = pd.read_excel(source_file)

    df = clean_column_names(df)

    st.write(
        "Source Excel columns:",
        df.columns.tolist()
    )

    # ==============================================
    # REMOVE UNWANTED COMPANY CODES
    # ==============================================

    company_code_col = find_column(
        df,
        ["Company Code", "Company code", "CoCd"]
    )

    excluded_company_codes = [
        "6000",
        "8000",
        "8100"
    ]

    df[company_code_col] = (
        df[company_code_col]
        .astype("string")
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
    )

    original_count = len(df)

    df = df[
        ~df[company_code_col].isin(
            excluded_company_codes
        )
    ].copy()

    removed_count = original_count - len(df)

    st.success(
        f"Company Code filtering completed. "
        f"{removed_count} rows removed."
    )

    st.write(
        "Remaining Company Codes:",
        sorted(
            df[company_code_col]
            .dropna()
            .unique()
            .tolist()
        )
    )

    # ==============================================
    # SAVE FILTERED SALES REGISTER
    # ==============================================

    filtered_file = (
        source_file.parent /
        f"Filtered_{source_file.name}"
    )

    df.to_excel(
        filtered_file,
        index=False
    )

    st.success(
        f"Filtered Sales Register saved: "
        f"{filtered_file.name}"
    )

    # ==============================================
    # FIND SOURCE COLUMNS
    # ==============================================

    customer_col = find_column(
        df,
        [
            "Bill to Code",
            "Bill To Code",
            "Bill-to Code",
            "Customer",
            "Customer Code"
        ]
    )

    name_col = find_column(
        df,
        [
            "Ship to Party Name",
            "Ship-To Party Name",
            "Ship To Party Name",
            "Customer Name",
            "Name"
        ]
    )

    location_col = find_column(
        df,
        [
            "Ship to Party City",
            "Ship-To Party City",
            "Ship To City",
            "Ship to City",
            "Location"
        ]
    )

    date_col = find_column(
        df,
        [
            "Billing Date",
            "Billing date"
        ]
    )

    amount_col = find_column(
        df,
        [
            "Total Amt.",
            "Total Amt",
            "Invoice Total Amount",
            "Invoice Total",
            "Total Amount"
        ]
    )

    basic_amount_col = find_column(
        df,
        [
            "Basic Amount",
            "Basic Amt.",
            "Basic Amt"
        ]
    )

    material_col = find_column(
        df,
        [
            "Material",
            "Material Code",
            "Material Number"
        ]
    )

    # BILLING TYPE COLUMN
    billing_type_col = find_column(
        df,
        [
            "Billing Type",
            "Billing type",
            "Bill Type"
        ]
    )

    # ==============================================
    # PREPARE WORKING DATA
    # ==============================================

    working = df[
        [
            customer_col,
            name_col,
            location_col,
            date_col,
            amount_col,
            basic_amount_col,
            material_col,
            billing_type_col
        ]
    ].copy()

    working.columns = [
        "Customer",
        "Name",
        "Location",
        "Billing Date",
        "Amount",
        "Basic Amount",
        "Material",
        "Billing Type"
    ]

    # ==============================================
    # CLEAN CUSTOMER CODE
    # ==============================================

    working["Customer"] = clean_customer_code(
        working["Customer"]
    )

    # ==============================================
    # CLEAN TEXT COLUMNS
    # ==============================================

    for col in [
        "Name",
        "Location",
        "Material",
        "Billing Type"
    ]:

        working[col] = (
            working[col]
            .astype("string")
            .str.strip()
        )

    # ==============================================
    # CLEAN BILLING DATE
    # ==============================================

    working["Billing Date"] = pd.to_datetime(
        working["Billing Date"],
        errors="coerce",
        dayfirst=False
    )

    # ==============================================
    # CLEAN BOTH AMOUNT COLUMNS
    # ==============================================

    working["Amount"] = clean_amount(
        working["Amount"]
    )

    working["Basic Amount"] = clean_amount(
        working["Basic Amount"]
    )

    # ==============================================
    # REMOVE INVALID CUSTOMER / DATE
    # ==============================================

    working = working.dropna(
        subset=[
            "Customer",
            "Billing Date"
        ]
    ).copy()

    working = working[
        working["Customer"].ne("")
    ].copy()

    # ==============================================
    # CUSTOMER SHORT NAME MAPPING
    # ==============================================

    working["Short Name"] = (
        working["Customer"]
        .map(CUSTOMER_SHORT_NAMES)
        .fillna("")
    )

    # ==============================================
    # FINANCIAL YEAR
    # ==============================================

    today = datetime.today()

    fy_start = (
        today.year if today.month >= 4
        else today.year - 1
    )

    fy_end = fy_start + 1

    fy_name = (
        f"FY{str(fy_start)[-2:]}-"
        f"{str(fy_end)[-2:]}"
    )

    fy_start_date = pd.Timestamp(
        year=fy_start,
        month=4,
        day=1
    )

    current_month_start = pd.Timestamp(
        year=today.year,
        month=today.month,
        day=1
    )

    next_month_start = (
        current_month_start +
        pd.DateOffset(months=1)
    )

    # ==============================================
    # FILTER CURRENT FINANCIAL YEAR
    # ==============================================

    working = working[
        (
            working["Billing Date"] >=
            fy_start_date
        )
        &
        (
            working["Billing Date"] <
            next_month_start
        )
    ].copy()

    # ==============================================
    # MONTH ORDER
    # ==============================================

    month_order = []

    month_cursor = fy_start_date

    while month_cursor < next_month_start:

        month_order.append(
            month_cursor.strftime("%b-%y")
        )

        month_cursor += pd.DateOffset(
            months=1
        )

    working["Month"] = (
        working["Billing Date"]
        .dt.strftime("%b-%y")
    )

    # ==================================================
    # TOTAL AMOUNT SUMMARY
    # ALL BILLING TYPES INCLUDED
    # ==================================================

    st.info(
        "Calculating Total Amount summary..."
    )

    result, tooling_result = create_amount_summary(
        working=working,
        amount_column="Amount",
        fy_name=fy_name,
        month_order=month_order
    )

    # ==================================================
    # BASIC AMOUNT SUMMARY
    # EXCLUDE S1, ZFOC, ZVRI
    # ==================================================

    st.info(
        "Filtering Billing Types for Basic Amount..."
    )

    basic_working = working[
        ~working["Billing Type"]
        .str.upper()
        .str.strip()
        .isin(EXCLUDED_BASIC_BILLING_TYPES)
    ].copy()

    removed_billing_rows = (
        len(working) - len(basic_working)
    )

    st.success(
        f"Basic Amount Billing Type filter completed. "
        f"{removed_billing_rows} rows removed "
        f"(S1, ZFOC, ZVRI)."
    )

    basic_result, basic_tooling_result = (
        create_amount_summary(
            working=basic_working,
            amount_column="Basic Amount",
            fy_name=fy_name,
            month_order=month_order
        )
    )

    # ==============================================
    # STREAMLIT PREVIEW
    # ==============================================

    st.subheader(
        "Total Amount - Customer Sales Summary"
    )

    st.dataframe(
        result,
        use_container_width=True
    )

    st.subheader(
        "Total Amount - Tooling Sales Summary"
    )

    st.dataframe(
        tooling_result,
        use_container_width=True
    )

    st.divider()

    st.subheader(
        "Basic Amount - Customer Sales Summary"
    )

    st.dataframe(
        basic_result,
        use_container_width=True
    )

    st.subheader(
        "Basic Amount - Tooling Sales Summary"
    )

    st.dataframe(
        basic_tooling_result,
        use_container_width=True
    )

    # ==============================================
    # OUTPUT FILE
    # ==============================================

    date_label = datetime.now().strftime(
        "%d-%m-%Y"
    )

    output_file = (
        output_folder /
        f"Updated_Sales_Register_{date_label}.xlsx"
    )

    return (
        result,
        basic_result,
        tooling_result,
        basic_tooling_result,
        fy_name,
        month_order,
        output_file
    )


# ==================================================
# SAVE BOTH SUMMARY REPORTS TO EXCEL
# ==================================================

def save_summary_excel(
    result,
    basic_result,
    tooling_result,
    basic_tooling_result,
    fy_name,
    month_order,
    output_file
):

    try:

        with pd.ExcelWriter(
            output_file,
            engine="openpyxl"
        ) as writer:

            result.to_excel(
                writer,
                sheet_name="Sales Summary",
                index=False
            )

            basic_result.to_excel(
                writer,
                sheet_name="Basic Amount Summary",
                index=False
            )

    except PermissionError:

        timestamp = datetime.now().strftime("%H%M%S")

        output_file = (
            output_file.parent /
            f"Updated_Sales_Register_"
            f"{datetime.now().strftime('%d-%m-%Y')}_"
            f"{timestamp}.xlsx"
        )

        with pd.ExcelWriter(
            output_file,
            engine="openpyxl"
        ) as writer:

            result.to_excel(
                writer,
                sheet_name="Sales Summary",
                index=False
            )

            basic_result.to_excel(
                writer,
                sheet_name="Basic Amount Summary",
                index=False
            )

    # ==================================================
    # LOAD WORKBOOK
    # ==================================================

    workbook = load_workbook(output_file)

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="1F4E78"
    )

    tooling_fill = PatternFill(
        fill_type="solid",
        fgColor="548235"
    )

    white_font = Font(
        bold=True,
        color="FFFFFF"
    )

    center_alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    thin_border = Border(
        bottom=Side(
            style="thin",
            color="D9E2F3"
        )
    )

    # ==================================================
    # FORMAT BOTH SHEETS
    # ==================================================

    reports = [
        ("Sales Summary", result, tooling_result),
        (
            "Basic Amount Summary",
            basic_result,
            basic_tooling_result
        )
    ]

    for sheet_name, customer_data, tooling_data in reports:

        sheet = workbook[sheet_name]

        # CUSTOMER HEADER
        for cell in sheet[1]:

            cell.font = white_font
            cell.fill = header_fill
            cell.alignment = center_alignment

        sheet.row_dimensions[1].height = 25

        # CUSTOMER NUMBER FORMATTING
        for row in range(2, sheet.max_row + 1):

            for col in range(5, sheet.max_column + 1):

                cell = sheet.cell(
                    row=row,
                    column=col
                )

                cell.number_format = "0.00"
                cell.alignment = center_alignment
                cell.border = thin_border

        # TOOLING TABLE POSITION
        tooling_title_row = sheet.max_row + 3
        tooling_header_row = tooling_title_row + 1

        # TOOLING TITLE
        sheet.cell(
            row=tooling_title_row,
            column=1,
            value="TOOLING SALES SUMMARY"
        )

        sheet.cell(
            row=tooling_title_row,
            column=1
        ).font = Font(
            bold=True,
            size=14,
            color="548235"
        )

        # TOOLING HEADERS
        tooling_headers = (
            ["Tooling", fy_name] + month_order
        )

        for col_index, header in enumerate(
            tooling_headers,
            start=1
        ):

            cell = sheet.cell(
                row=tooling_header_row,
                column=col_index,
                value=header
            )

            cell.font = white_font
            cell.fill = tooling_fill
            cell.alignment = center_alignment

        # TOOLING DATA
        for row_index, row_data in enumerate(
            tooling_data.itertuples(
                index=False,
                name=None
            ),
            start=tooling_header_row + 1
        ):

            for col_index, value in enumerate(
                row_data,
                start=1
            ):

                cell = sheet.cell(
                    row=row_index,
                    column=col_index,
                    value=value
                )

                if col_index >= 2:

                    cell.number_format = "0.00"
                    cell.alignment = center_alignment

                cell.border = thin_border

        tooling_last_row = (
            tooling_header_row + len(tooling_data)
        )

        # COLUMN WIDTHS
        widths = {
            "A": 18,
            "B": 38,
            "C": 18,
            "D": 24
        }

        for column, width in widths.items():

            sheet.column_dimensions[column].width = width

        for column_index in range(
            5,
            len(customer_data.columns) + 1
        ):

            letter = get_column_letter(column_index)

            sheet.column_dimensions[letter].width = 14

        # FREEZE PANES
        sheet.freeze_panes = "E2"

        # CUSTOMER FILTER
        sheet.auto_filter.ref = (
            f"A1:{get_column_letter(len(customer_data.columns))}"
            f"{len(customer_data) + 1}"
        )

        # TOOLING ROW HEIGHT
        for row in range(
            tooling_header_row,
            tooling_last_row + 1
        ):

            sheet.row_dimensions[row].height = 21

    # ==================================================
    # SAVE WORKBOOK
    # ==================================================

    workbook.save(output_file)

    workbook.close()

    return output_file

# ==================================================
# SAP PASSWORD
# ==================================================

password = st.text_input(
    "SAP Password",
    type="password",
    placeholder="Enter your SAP password"
)


# ==================================================
# START PROCESS
# ==================================================

if st.button("Start Process", type="primary"):

    if not password:

        st.error("Please enter your SAP password.")
        st.stop()

    if os.name != "nt":

        st.error(
            "This automation is configured for Windows."
        )

        st.stop()

    download_dir = get_download_folder()

    download_dir.mkdir(
        parents=True,
        exist_ok=True
    )

    today_label = datetime.now().strftime(
        "%d-%m-%Y"
    )

    file_name = (
        f"Sales_Register_{today_label}"
    )

    browser = None

    try:

        # ==========================================
        # OPEN SAP BROWSER
        # ==========================================

        st.info("Opening SAP...")

        with sync_playwright() as p:

            browser = p.chromium.launch(
                channel="chrome",
                headless=False
            )

            context = browser.new_context(
                ignore_https_errors=True,
                accept_downloads=True
            )

            context.grant_permissions(
                [
                    "clipboard-read",
                    "clipboard-write"
                ],
                origin=SAP_ORIGIN
            )

            page = context.new_page()

            # ======================================
            # SAP LOGIN
            # ======================================

            page.goto(
                SAP_URL,
                wait_until="domcontentloaded",
                timeout=120000
            )

            st.info("Logging into SAP...")

            page.get_by_role(
                "textbox",
                name="User"
            ).fill(SAP_USER)

            page.get_by_role(
                "textbox",
                name="Password"
            ).fill(password)

            page.get_by_role(
                "button",
                name="Log On"
            ).click()

            page.wait_for_timeout(5000)

            # ======================================
            # SESSION POPUP
            # ======================================

            try:

                page.locator(
                    "#DELETE_SESSIONS-inner"
                ).wait_for(
                    state="visible",
                    timeout=5000
                )

                page.locator(
                    "#CLIENT_LABEL"
                ).click()

                page.locator(
                    "#CONTINUE_LINK"
                ).click()

                page.wait_for_timeout(3000)

            except Exception:
                pass

            # ======================================
            # OPEN SALES REGISTER
            # ======================================

            st.info("Opening Sales Register...")

            page.get_by_role(
                "button",
                name="Open Search"
            ).click()

            page.get_by_role(
                "searchbox",
                name="Search"
            ).fill("Sales Register")

            page.keyboard.press("Enter")

            page.get_by_label(
                "Sales Register Tile",
                exact=True
            ).click()

            page.wait_for_timeout(10000)

            # ======================================
            # SALES REGISTER FRAME
            # ======================================

            frame = page.frame_locator(
                'iframe[name="application-FioriApplication-ZSD_SALESREG_V1-iframe"]'
            )

            # ======================================
            # SELECT LAYOUT
            # ======================================

            st.info(
                "Selecting Sales Register Layout..."
            )

            layout_field = frame.locator(
                '[id="M0:46:::18:34"]'
            )

            layout_field.wait_for(
                state="visible",
                timeout=30000
            )

            layout_field.click()

            layout_field.fill("/RAJAT JAIN")

            layout_field.press("Tab")

            page.wait_for_timeout(2000)

            # ======================================
            # SELECT PAYER
            # ======================================

            frame.locator(
                '[id="M0:46:::8:78"]'
            ).click()

            page.wait_for_timeout(2000)

            # ======================================
            # CUSTOMER LIST
            # ======================================

            customers_text = "\r\n".join(
                CUSTOMERS
            )

            pyperclip.copy(
                customers_text
            )

            frame.locator(
                '[id="M1:48::btn[24]"]'
            ).click()

            page.wait_for_timeout(2000)

            frame.locator(
                '[id="M1:48::btn[8]"]'
            ).click()

            page.wait_for_timeout(3000)

            # ======================================
            # EXECUTE REPORT
            # ======================================

            st.info(
                "Executing Sales Register report..."
            )

            frame.get_by_role(
                "button",
                name="Execute  Emphasized"
            ).click(force=True)

            page.wait_for_timeout(15000)

            # ======================================
            # MAIN SALES REGISTER GRID
            # ======================================

            grid = frame.locator(
                "#C108-content"
            )

            grid.wait_for(
                state="visible",
                timeout=60000
            )


            # ==========================================
            # SAP SALES REGISTER: SELECT LAYOUT
            # ==========================================

            st.info("Opening SAP Menu...")

            # STEP 1: CLICK SAP MENU

            menu_button = frame.locator(
                '[id="cua2sapmenu_btn"]'
            )

            menu_button.wait_for(
                state="visible",
                timeout=30000
            )

            menu_button.click(force=True)

            page.wait_for_timeout(1500)

            st.success("SAP Menu opened.")

            # STEP 2: CLICK SETTINGS

            settings_option = frame.get_by_text(
                "Settings",
                exact=True
            ).last

            settings_option.wait_for(
                state="visible",
                timeout=30000
            )

            settings_option.click(force=True)

            page.wait_for_timeout(1000)

            # STEP 3: CLICK LAYOUT

            layout_option = frame.get_by_text(
                "Layout",
                exact=True
            ).last

            layout_option.wait_for(
                state="visible",
                timeout=30000
            )

            layout_option.click(force=True)

            page.wait_for_timeout(1000)

            # STEP 4: CLICK CHOOSE...

            choose_option = frame.get_by_text(
                "Choose...",
                exact=True
            ).last

            choose_option.wait_for(
                state="visible",
                timeout=30000
            )

            choose_option.click(force=True)

            page.wait_for_timeout(2000)

            st.success("Layout selection window opened.")

            # ==========================================
            # CLICK /RAJATJAIN SAP LAYOUT
            # DYNAMIC POSITION-INDEPENDENT SELECTOR
            # ==========================================

            print("Finding /RAJATJAIN layout...")

            layout_field = frame.locator(
                'span.lsField__input[ct="CBS"]'
            ).filter(
                has_text="/RAJATJAIN"
            )

            # Wait until layout becomes visible
            layout_field.first.wait_for(
                state="visible",
                timeout=30000
            )

            # Identify exact matching element
            layout_field = layout_field.filter(
                has=frame.locator(
                    'text=/^\\/RAJATJAIN$/'
                )
            ).first

            print(
                "Matching layout count:",
                layout_field.count()
            )

            # Scroll element into view
            layout_field.scroll_into_view_if_needed()

            # Double-click layout
            layout_field.dblclick(
                force=True,
                timeout=30000
            )

            print("/RAJATJAIN double-clicked successfully!")

            page.wait_for_timeout(3000)

            # ==========================================
            # RIGHT CLICK ON SALES REGISTER REPORT
            # ==========================================

            print("Waiting for Sales Register report screen...")

            main_container = frame.locator(
                "#M0\\:46"
            )

            main_container.wait_for(
                state="visible",
                timeout=60000
            )

            main_container.click(button="right")

            print("Sales Register report right-clicked!")

            # ==========================================
            # CLICK SPREADSHEET OPTION
            # ==========================================

            print("Waiting for Spreadsheet option...")

            spreadsheet_option = frame.get_by_text(
                "Spreadsheet...",
                exact=True
            ).last

            spreadsheet_option.wait_for(
                state="visible",
                timeout=30000
            )

            spreadsheet_option.click()

            print("Spreadsheet option clicked successfully!")

            frame.get_by_role(
                "textbox",
                name="File name"
            ).fill(file_name)

            page.wait_for_timeout(1000)

            frame.get_by_role(
                "button",
                name="Export to..."
            ).click()

            # ======================================
            # DOWNLOAD SAP FILE
            # ======================================

            st.info(
                "Waiting for SAP Excel download..."
            )

            with page.expect_download(
                timeout=60000
            ) as download_info:

                frame.get_by_role(
                    "button",
                    name="OK"
                ).click()

            download = download_info.value

            download_error = download.failure()

            if download_error:

                raise RuntimeError(
                    f"SAP download failed: {download_error}"
                )

            # ======================================
            # SAVE DOWNLOAD
            # ======================================

            found_file = save_download(
                download,
                download_dir,
                file_name
            )

            if not found_file.is_file():

                raise FileNotFoundError(
                    str(found_file)
                )

            st.success(
                "SAP report downloaded successfully."
            )

            st.write(
                "Downloaded file:",
                found_file.name
            )

            # ======================================
            # VALIDATE SOURCE FILE
            # ======================================

            valid, message = validate_xlsx(
                found_file
            )

            if not valid:

                raise RuntimeError(message)

            st.success(message)

            # ======================================
            # CREATE BOTH REPORTS
            # ======================================

            st.info(
                "Creating Total Amount and Basic Amount reports..."
            )

            (
                result,
                basic_result,
                tooling_result,
                basic_tooling_result,
                fy_name,
                month_order,
                output_file
            ) = create_sales_summary(
                found_file,
                download_dir
            )

            # ======================================
            # SAVE BOTH REPORTS
            # ======================================

            st.info(
                "Saving both summary reports to Excel..."
            )

            output_file = save_summary_excel(
                result,
                basic_result,
                tooling_result,
                basic_tooling_result,
                fy_name,
                month_order,
                output_file
            )

            # ======================================
            # VALIDATE OUTPUT
            # ======================================

            valid, message = validate_xlsx(
                output_file
            )

            if not valid:

                raise RuntimeError(message)

            st.success(
                "Both summary reports created successfully."
            )

            st.write(
                "Output filename:",
                output_file.name
            )

            st.write(
                "Output location:",
                str(output_file)
            )

            # ======================================
            # OPEN EXCEL
            # ======================================

            try:

                open_excel_file(
                    output_file
                )

                st.success(
                    "Updated Sales Register opened in Excel."
                )

            except OSError as open_error:

                st.warning(
                    f"Could not open Excel automatically: {open_error}"
                )

            # ======================================
            # DOWNLOAD BUTTON
            # ======================================

            st.download_button(
                label="Download Updated Sales Register",
                data=output_file.read_bytes(),
                file_name=output_file.name,
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                key="download_updated_sales_register"
            )

            st.success(
                "Process completed successfully!"
            )

    except Exception as error:

        st.error(
            f"Process failed: {error}"
        )

        st.exception(error)

    finally:

        if browser is not None:

            try:

                browser.close()

            except Exception:
                pass
