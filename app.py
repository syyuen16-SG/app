# This app prepares a current-month CIP schedule from three transaction files.
import io
from datetime import date
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# Set a wide layout and gentle blue colours.
st.set_page_config(page_title="CIP Monthly Schedule Data Cleansing Project", layout="wide")
st.markdown("""<style>.stApp{background:#f1f8ff;color:#18344b}h1,h2,h3,p,label{color:#18344b!important}div[data-testid='stMetric']{background:#e3f1fb;padding:12px;border-radius:12px}button{border-radius:9px!important}</style>""", unsafe_allow_html=True)
st.title("CIP Monthly Schedule Data Cleansing Project")
st.write("Upload the three current-month source files. The HQ report is a layout reference only, never a source of transactions.")

# Define the exact columns needed in each output worksheet.
cip_columns = ["Period", "Vendor Name", "Vendor Number", "PO #", "New Project Code", "Project Name", "Requestor", "Employee Number", "Quantity Received", "Item Description", "MPR Date", "Month in Service", "Inv#", "Activity Type", "Beginning Balance (S)", "Additions ($)", "Transfer to Capex ($)", "Accruals ($)", "Cost Adjust ($)", "Ending Balance ($)"]
hq_columns = ["Co", "CC", "Project", "PO #", "Description", "Amount", "Major Category", "Period", "Inv # and Requestor", "Comments", "New Project Code to use", "MPR Date", "Project Name", "Month in Service"]

# Read an uploaded CSV or Excel file with friendly error handling.
def read_uploaded_file(uploaded_file, sheet_name):
    try:
        if uploaded_file.name.lower().endswith(".csv"):
            data = pd.read_csv(uploaded_file, dtype=str)
        else:
            data = pd.read_excel(uploaded_file, sheet_name=sheet_name, dtype=str, engine="openpyxl")
        data.columns = data.columns.astype(str).str.strip()
        data = data.dropna(how="all")
        return data
    except Exception as error:
        st.error("This file could not be read. Please check its format. Details: " + str(error))
        return None

# Display one upload control, its size and a small preview.
def upload_source(label, key):
    st.subheader(label)
    uploaded_file = st.file_uploader("Choose an Excel or CSV file", type=["xlsx", "csv"], key=key)
    if uploaded_file is None:
        st.info("Please upload " + label + " to continue.")
        return None
    sheet_name = 0
    if uploaded_file.name.lower().endswith(".xlsx"):
        try:
            excel_file = pd.ExcelFile(uploaded_file, engine="openpyxl")
            sheet_name = st.selectbox("Worksheet for " + label, excel_file.sheet_names, key=key + "sheet")
        except Exception:
            st.error("This workbook could not be opened. Please check the file.")
            return None
    uploaded_file.seek(0)
    data = read_uploaded_file(uploaded_file, sheet_name)
    if data is not None:
        left_column, right_column = st.columns(2)
        left_column.metric("Rows", len(data))
        right_column.metric("Columns", len(data.columns))
        st.dataframe(data.head(10), use_container_width=True)
    return data

# Let the user choose the reporting month and upload the source files.
reporting_date = st.date_input("Reporting month (choose any date in the month)", value=date.today())
reporting_period = reporting_date.strftime("%b-%Y")
file_one = upload_source("File 1: GL Analysis Report", "gl")
file_two = upload_source("File 2: Invoice Listing", "invoice")
file_three = upload_source("File 3: PO Receipt Listing", "receipt")
st.info("File 4 (HQ Report) is not uploaded or merged. The final HQ worksheet uses its 14-column layout.")

# Clean identifiers without changing missing values into the word 'nan'.
def clean_text(value):
    if pd.isna(value):
        return ""
    return str(value).strip()

# Find all rows that match a specified purchase order.
def find_po_matches(data, column_name, purchase_order):
    matches = []
    for row_number, row in data.iterrows():
        candidate = clean_text(row[column_name]).upper()
        if candidate == purchase_order.upper():
            matches.append(row)
    return matches

# Make a styled Excel workbook containing the two requested schedules.
def create_workbook(cip_records, hq_records):
    workbook = Workbook()
    cip_sheet = workbook.active
    cip_sheet.title = "CIP Schedule"
    hq_sheet = workbook.create_sheet("HQ Report")
    worksheet_details = [(cip_sheet, cip_columns, cip_records), (hq_sheet, hq_columns, hq_records)]
    for worksheet, headers, records in worksheet_details:
        worksheet.append(headers)
        for record in records:
            values = []
            for header in headers:
                values.append(record.get(header, ""))
            worksheet.append(values)
        # Add the Excel ending-balance formula for each CIP row.
        if worksheet.title == "CIP Schedule":
            for excel_row_number in range(2, worksheet.max_row + 1):
                ending_balance_cell = "T" + str(excel_row_number)
                start_cell = "O" + str(excel_row_number)
                finish_cell = "S" + str(excel_row_number)
                worksheet[ending_balance_cell] = "=SUM(" + start_cell + ":" + finish_cell + ")"
                worksheet[ending_balance_cell].number_format = '#,##0.00;[Red](#,##0.00)'
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        for cell in worksheet[1]:
            cell.fill = PatternFill("solid", fgColor="D6EAF8")
            cell.font = Font(bold=True, color="18344B")
            cell.alignment = Alignment(wrap_text=True)
        for column_number, header in enumerate(headers, 1):
            worksheet.column_dimensions[get_column_letter(column_number)].width = min(36, max(16, len(header) + 3))
        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, float):
                    cell.number_format = '#,##0.00;[Red](#,##0.00)'
    output_buffer = io.BytesIO()
    workbook.save(output_buffer)
    return output_buffer.getvalue()

# Process transactions only when the user clicks the button.
if st.button("Cleanse, consolidate and generate schedules", type="primary"):
    if file_one is None or file_two is None or file_three is None:
        st.error("Please upload Files 1, 2 and 3 before generating the schedule.")
    else:
        required_one = ["Tx Date", "Vendor", "Vendor Number", "PO #", "Entity", "Department", "Project Code", "Requestor", "Employee Number", "Quantity", "Account", "Doc Type", "Dr amount - Cr Amount", "Invoice Receipt No"]
        required_two = ["Order number", "Invoice number", "Item Description"]
        required_three = ["PO #", "Invoice Receipt No", "Packing Slip No."]
        missing_columns = []
        for name in required_one:
            if name not in file_one.columns:
                missing_columns.append("File 1: " + name)
        for name in required_two:
            if name not in file_two.columns:
                missing_columns.append("File 2: " + name)
        for name in required_three:
            if name not in file_three.columns:
                missing_columns.append("File 3: " + name)
        if len(missing_columns) > 0:
            st.error("These columns are missing. Please check your uploaded files: " + ", ".join(missing_columns))
        else:
            transaction_dates = pd.to_datetime(file_one["Tx Date"], errors="coerce")
            selected_rows = file_one.loc[(transaction_dates.dt.month == reporting_date.month) & (transaction_dates.dt.year == reporting_date.year)]
            cip_records = []
            hq_records = []
            warnings = []
            for row_number, gl_row in selected_rows.iterrows():
                purchase_order = clean_text(gl_row["PO #"])
                receipt_matches = find_po_matches(file_three, "PO #", purchase_order)
                invoice_matches = find_po_matches(file_two, "Order number", purchase_order)
                invoice_number = ""
                item_description = ""
                if len(invoice_matches) == 1:
                    invoice_number = clean_text(invoice_matches[0]["Invoice number"])
                    item_description = clean_text(invoice_matches[0]["Item Description"])
                else:
                    warnings.append("PO " + purchase_order + ": expected one invoice match; found " + str(len(invoice_matches)))
                if len(receipt_matches) != 1:
                    warnings.append("PO " + purchase_order + ": expected one receipt match; found " + str(len(receipt_matches)))
                if len(receipt_matches) == 1:
                    receipt_number = clean_text(receipt_matches[0]["Invoice Receipt No"])
                    gl_receipt = clean_text(gl_row["Invoice Receipt No"])
                    if receipt_number != gl_receipt:
                        warnings.append("PO " + purchase_order + ": GL and receipt references differ")
                amount_text = clean_text(gl_row["Dr amount - Cr Amount"]).replace(",", "")
                try:
                    amount = float(amount_text)
                except ValueError:
                    warnings.append("PO " + purchase_order + ": invalid financial amount")
                    continue
                document_type = clean_text(gl_row["Doc Type"]).lower()
                additions = 0.0
                accruals = 0.0
                activity_type = "Unclassified"
                if document_type == "cost management":
                    additions = amount
                    activity_type = "Addition"
                elif document_type == "spreadsheet":
                    accruals = amount
                    activity_type = "Accrual"
                else:
                    warnings.append("PO " + purchase_order + ": Doc Type needs review (expected Cost Management or Spreadsheet)")
                record = {}
                for header in cip_columns:
                    record[header] = ""
                record["Period"] = reporting_period
                record["Vendor Name"] = clean_text(gl_row["Vendor"])
                record["Vendor Number"] = clean_text(gl_row["Vendor Number"])
                record["PO #"] = purchase_order
                record["Requestor"] = clean_text(gl_row["Requestor"])
                record["Employee Number"] = clean_text(gl_row["Employee Number"])
                record["Quantity Received"] = clean_text(gl_row["Quantity"])
                record["Item Description"] = item_description
                record["Inv#"] = invoice_number
                record["Activity Type"] = activity_type
                record["Additions ($)"] = additions if activity_type == "Addition" else ""
                record["Accruals ($)"] = accruals if activity_type == "Accrual" else ""
                # Show the ending balance in the preview using the current financial movements.
                record["Ending Balance ($)"] = additions + accruals
                cip_records.append(record)
                hq_record = {}
                for header in hq_columns:
                    hq_record[header] = ""
                hq_record["Co"] = clean_text(gl_row["Entity"])
                hq_record["CC"] = clean_text(gl_row["Department"])
                hq_record["Project"] = clean_text(gl_row["Project Code"])
                hq_record["PO #"] = purchase_order
                hq_record["Description"] = item_description
                hq_record["Amount"] = amount
                hq_record["Period"] = reporting_period
                if clean_text(gl_row["Account"]) == "54025":
                    hq_record["Major Category"] = "Equipment"
                else:
                    warnings.append("PO " + purchase_order + ": GL account is not 54025")
                combined_parts = []
                vendor_name = clean_text(gl_row["Vendor"])
                requestor_name = clean_text(gl_row["Requestor"])
                if vendor_name:
                    combined_parts.append(vendor_name)
                if invoice_number:
                    combined_parts.append("Inv#" + invoice_number)
                if purchase_order:
                    combined_parts.append("PO#" + purchase_order)
                hq_record["Inv # and Requestor"] = " ".join(combined_parts)
                if requestor_name:
                    hq_record["Inv # and Requestor"] += "-" + requestor_name
                hq_records.append(hq_record)
            st.success("Processed " + str(len(cip_records)) + " current-month GL transactions.")
            if len(warnings) > 0:
                st.warning("Please review these matching or accounting issues before using the report.")
                st.dataframe(pd.DataFrame({"Issue": warnings}), use_container_width=True)
            st.subheader("CIP Schedule preview")
            st.dataframe(pd.DataFrame(cip_records, columns=cip_columns), use_container_width=True)
            st.subheader("HQ Report preview")
            st.dataframe(pd.DataFrame(hq_records, columns=hq_columns), use_container_width=True)
            if len(cip_records) == 0:
                st.info("No transactions were found for the selected month. Choose the correct reporting month.")
            elif len(warnings) > 0:
                st.info("Download is paused because there are unresolved matching or accounting warnings.")
            else:
                excel_bytes = create_workbook(cip_records, hq_records)
                st.download_button("Download " + reporting_period + " CIP Schedule.xlsx", data=excel_bytes, file_name=reporting_period + " CIP Schedule.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
