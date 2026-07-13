import openpyxl
import os
import glob
from fuzzywuzzy import fuzz
import pandas as pd
import shutil
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from PyPDF2 import PdfMerger
from datetime import datetime, timedelta
import openpyxl, os, glob
# import fitz  # PyMuPDF

class MappingExcel:
    def __init__(self, input_file, output_file):
        self.input_file = input_file
        self.output_file = output_file

    def find_pdfs_by_keywords(self, folder, keywords):
        """
        Find all PDF files in a folder and subfolders where file names contain any of the given keywords.
        """
        matching_pdfs = []
        for root, _, files in os.walk(folder):
            for file in files:
                if file.endswith(".pdf") and any(keyword in file for keyword in keywords):
                    matching_pdfs.append(os.path.join(root, file))
        return matching_pdfs

    def combine_pdfs(self,pdf_paths, output_file):
        """
        Combine a list of PDF files into a single PDF.
        """
        merger = PdfMerger()
        for pdf_path in pdf_paths:
            merger.append(pdf_path)
        merger.write(output_file)
        merger.close()
        print(f"Combined PDF saved as: {output_file}")

    def Mapping_Bank_Account(self):

        input_file = r'C:\Users\ngyyang\Desktop\ExcelCombination\Test.xlsx'
        input_file2 = r'C:\Users\ngyyang\Desktop\ExcelCombination\PymtID.xlsx'

        # Load the workbooks
        wb1 = openpyxl.load_workbook(input_file)  # wb1 with 'Reference(Invoice No)', 'Amount', etc.
        wb2 = openpyxl.load_workbook(input_file2)  # wb2 with 'BENEFICIARY NAME', 'SAP ID', etc.

        # Load the sheets (assuming data is in the active sheet of both workbooks)
        sheet1 = wb1.active
        sheet2 = wb2['pymtCS6@coscon.com(3812810205)']  # Use the existing sheet's name

        # # Columns to extract from wb1
        # columns_wb1 = ['Reference(Invoice No)', 'Amount', 'Business Date', 'Correspond Vendor']

        columns_wb1 = [cell.value for cell in sheet1[1]]  # Extract first row as headers

        # Columns to extract from wb2
        columns_wb2 = ['BENEFICIARY NAME', 'BENEFICIARY ACCOUNT NO', 'PIC-EMAIL', 'SWIFT CODE', 'SAP ID']

        # Function to get column data by header name
        def get_column_data(sheet, header_name):
            column_data = []
            header_row = sheet[1]  # Assuming headers are in the first row

            # Find the column index based on header name
            column_index = None
            for idx, cell in enumerate(header_row, 1):
                if cell.value == header_name:
                    column_index = idx
                    break
            
            if column_index:
                # Extract the data in the column, skipping the header
                for row in sheet.iter_rows(min_col=column_index, max_col=column_index, min_row=2):
                    column_data.append(row[0].value)
            
            return column_data

        # Extract data from wb1
        data_wb1 = {}
        for col in columns_wb1:
            data_wb1[col] = get_column_data(sheet1, col)

        # Extract data from wb2
        data_wb2 = {}
        for col in columns_wb2:
            data_wb2[col] = get_column_data(sheet2, col)

        # Create a new workbook to store the extracted and matched data
        new_wb = openpyxl.Workbook()
        new_sheet = new_wb.active
        new_sheet.title = "Matched Data"

        # Write headers for wb1 (columns_wb1) and wb2 (columns_wb2)
        col_start = 1
        for col in columns_wb1:
            new_sheet.cell(row=1, column=col_start, value=col)
            col_start += 1

        for col in columns_wb2:
            new_sheet.cell(row=1, column=col_start, value=col)
            col_start += 1

        # Find matching rows between 'Correspond Vendor' in wb1 and 'BENEFICIARY NAME' in wb2
        matched_data = []
        for i, vendor in enumerate(data_wb1['Correspond Vendor']):
            # if vendor in data_wb2['SAP ID']:  # Matching based on 'Correspond Vendor' in wb1 and 'BENEFICIARY NAME' in wb2
                # Get the matching row data from wb1
            wb1_row_data = [data_wb1[col][i] for col in columns_wb1]
            
            # Get the matching row data from wb2 (find corresponding index in wb2)
            if vendor in data_wb2['SAP ID']:
                matched_index = data_wb2['SAP ID'].index(vendor)
                wb2_row_data = [data_wb2[col][matched_index] for col in columns_wb2]
            else:
                # If no match, fill with empty strings or None
                wb2_row_data = ['' for _ in columns_wb2]  # Or use [None for _ in columns_wb2]
            
            # Combine both rows (from wb1 and wb2)
            matched_data.append(wb1_row_data + wb2_row_data)

        # Write the matched data to the new workbook
        row_start = 2  # Start writing data from row 2 (after headers)
        for row in matched_data:
            new_sheet.append(row)

        # Save the new workbook with matched data
        new_wb.save('matched_data2.xlsx')

        print("Matched data has been written to 'matched_data2.xlsx'.")

    def Mapping_SourceFile(self):

        # Step 1: Read the Reference(Invoice No) from matched_data2.xlsx
        matched_data_file = 'matched_data2.xlsx'

        # Load the workbook
        wb_matched = openpyxl.load_workbook(matched_data_file)

        # Access the active sheet
        sheet_matched = wb_matched['Matched Data']

        # Get the column index for 'Reference(Invoice No)'
        header_row = sheet_matched[1]  # Assuming headers are in the first row
        reference_invoice_col_idx = None
        amount_col_idx = None
        correspond_vendor_idx = None

        # Find the column index for 'Reference(Invoice No)'
        for idx, cell in enumerate(header_row, 1):
            if cell.value == 'Reference(Invoice No)':
                reference_invoice_col_idx = idx
                break

        # Find the column index for 'Amount'
        for idx, cell in enumerate(header_row, 1):
            if cell.value == 'Amount':
                amount_col_idx = idx
                break

        # Find the column index for 'Correspond Vendor'
        for idx, cell in enumerate(header_row, 1):
            if cell.value == 'Correspond Vendor':
                correspond_vendor_idx = idx
                break

        # Step 2: Clean up the 'Reference(Invoice No)' values by stripping leading/trailing spaces
        for row in sheet_matched.iter_rows(min_row=2, min_col=reference_invoice_col_idx, max_col=reference_invoice_col_idx):
            invoice_value = row[0].value
            if isinstance(invoice_value, str):
                # Remove leading/trailing spaces
                cleaned_value = invoice_value.strip()
                # Update the cell with the cleaned value
                row[0].value = cleaned_value

        # Save the cleaned workbook
        wb_matched.save('matched_data2.xlsx')

        print("Cleansed excel file")

        # Step 3: Retrieve the cleaned 'Reference(Invoice No)' values again
        reference_values = []
        for row in sheet_matched.iter_rows(min_row=2, min_col=reference_invoice_col_idx, max_col=reference_invoice_col_idx):
            reference_values.append(row[0].value)

        # Add a new column "Source File" in the matched_data2.xlsx if it doesn't already exist
        source_file_col_idx = None
        for idx, cell in enumerate(header_row, 1):
            if cell.value == 'Source File':
                source_file_col_idx = idx
                break

        # If "Source File" column does not exist, create it
        if source_file_col_idx is None:
            source_file_col_idx = len(header_row) + 1
            sheet_matched.cell(row=1, column=source_file_col_idx, value="Source File")

        # Step 2: Search the folders for Excel files
        folder1 = r'C:\Payment Voucher\COS'
        folder2 = r'C:\Payment Voucher\CSE'

        # Use glob to search for all Excel files in the folders
        files_to_search = glob.glob(os.path.join(folder1, '*.xlsx')) + glob.glob(os.path.join(folder2, '*.xlsx'))

        def search_reference_in_file(file_path, reference_values):
            print("reference_values", reference_values)
            try:
                wb = openpyxl.load_workbook(file_path)

                for sheet in wb.sheetnames:
                    sheet_data = wb[sheet]
                    header_row = sheet_data[1]
                    reference_column_idx = None
                    for idx, cell in enumerate(header_row, 1):
                        if cell.value == 'INVOICE NUM':
                            reference_column_idx = idx
                            break

                    if reference_column_idx:
                        for row in sheet_data.iter_rows(min_row=2, min_col=reference_column_idx, max_col=reference_column_idx):
                            invoice_value = str(row[0].value).strip()
                            for ref_value in reference_values:
                                if str(ref_value).strip() == invoice_value:
                                    print("Matched invoice value")
                                    return True, invoice_value
            except Exception as e:
                print(f"Error searching in file {file_path}: {e}")
            
            return False, None

        # Get SAP ID column index
        sap_id_col_idx = None
        for idx, cell in enumerate(header_row, 1):
            if cell.value == 'Customer/Vendor(SAP ID)':
                sap_id_col_idx = idx
                break

        # Safety check
        if sap_id_col_idx is None:
            raise ValueError("SAP ID column not found!")

        # Step 4: Search through all Excel files and update matched_data with file path
        for idx, reference_value in enumerate(reference_values, start=2):
            found = False

            # Get SAP ID for this row
            sap_id = sheet_matched.cell(row=idx, column=sap_id_col_idx).value
            sap_id = str(sap_id).strip() if sap_id else ""

            # Determine which folder to search based on SAP ID
            if sap_id == '9999200000':
                search_files = glob.glob(os.path.join(folder1, '*.xlsx'))  # COS
            elif sap_id == '9999SG4400':
                search_files = glob.glob(os.path.join(folder2, '*.xlsx'))  # CSE
            else:
                continue  # Skip if SAP ID doesn't match

            for file_path in search_files:
                is_match, matched_invoice = search_reference_in_file(file_path, [reference_value])
                if is_match:
                    file_name = os.path.basename(file_path)
                    file_name = os.path.splitext(file_name)[0]
                    sheet_matched.cell(row=idx, column=source_file_col_idx, value=file_name)
                    found = True
                    break

        # Step 5: Save the updated workbook with the "Source File" column filled
        wb_matched.save('matched_data2.xlsx')


    

    def Mapping_PaymentVoucher(self):

        df = pd.read_excel('matched_data2.xlsx', dtype={'BENEFICIARY ACCOUNT NO': str}, engine='openpyxl')

        # Filter out rows where 'Source File' is empty or NaN
        df = df[df['Source File'].notna()]
        df = df[df['BENEFICIARY NAME'].notna()]

        df = df.groupby(['Reference(Invoice No)'], as_index=False).agg({
                'Amount': 'sum',
                'Business Date': 'first',                # Optional: Add if you need another column from the original DataFrame          
                'Correspond Vendor': 'first',
                'BENEFICIARY NAME': 'first',
                'Currency': 'first',
                'BENEFICIARY ACCOUNT NO': 'first',
                'PIC-EMAIL': 'first',
                'SWIFT CODE': 'first',
                'SAP ID': 'first',
                'Source File': lambda x: ' / '.join(sorted(set(str(v) for v in x if pd.notna(v))))
                })
        df['BENEFICIARY ACCOUNT NO'] = df['BENEFICIARY ACCOUNT NO'].astype(str)
        # df['BENEFICIARY ACCOUNT NO'] = df['BENEFICIARY ACCOUNT NO'].apply(lambda x: x.split('.')[0] if isinstance(x, str) and x.endswith('.0') else x)
        # print(df['BENEFICIARY ACCOUNT NO'])
        grouped = df.groupby('BENEFICIARY ACCOUNT NO')

        for value, group in grouped:
            # print(str(group['BENEFICIARY ACCOUNT NO'].iloc[0]))
            # self.combine_pdfs(pdf_paths, output_file)
            beneficiary_name = group['BENEFICIARY NAME'].iloc[0]
            currency = group['Currency'].iloc[0]
            beneficiary_accountno = str(group['BENEFICIARY ACCOUNT NO'].iloc[0])
            swift_code = group['SWIFT CODE'].iloc[0]
            email = group['PIC-EMAIL'].iloc[0]
            total_amount = group['Amount'].sum()  
            total_amount = round(total_amount, 2)
            current_date = pd.to_datetime(datetime.now().date())
            # current_date = "2025-04-16"

            # Add commas for thousands separator

            formatted_amount = "{:.2f}".format(total_amount)

            formatted_total = f"{total_amount:,.2f}"

            total_amount_string = str(formatted_total)        

            starting_row = 14

            if beneficiary_name.strip().lower() == "westports malaysia sdn bhd":
                # Split rows into AP and CP groups
                ap_group = group[group["Source File"].str.contains("AP", case=False, na=False)]
                cp_group = group[group["Source File"].str.contains("CP", case=False, na=False)]

                for subtype, subgroup in [("AP", ap_group), ("CP", cp_group)]:
                    if subgroup.empty:
                        continue  # skip if no rows for this subtype

                    # Use BK template for Westport
                    source_file = r"C:\Payment Voucher\Payment Voucher Sample.xlsx"

                    # Calculate total for this subgroup
                    total_amount_sub = round(subgroup["Amount"].sum(), 2)
                    total_amount_string_sub = f"{total_amount_sub:,.2f}"

                    # Make file name specific for AP/CP
                    file_path = f"{beneficiary_name} - {currency} {total_amount_string_sub}.xlsx"
                    destination_file = os.path.join(destination_directory, file_path)

                    if not os.path.isfile(destination_file):
                        shutil.copy(source_file, destination_file)
                        print(f"File copied and renamed to: {destination_file}")
                    else:
                        print("File already exists.")

                    # Open workbook
                    wb = load_workbook(destination_file)
                    ws = wb.active

                    # Prepare subgroup data
                    columns_to_display = ['Business Date','Reference(Invoice No)','Source File','Amount']
                    subgroup = subgroup[columns_to_display]
                    new_data_length = len(subgroup)
                    data_rows = dataframe_to_rows(subgroup, index=False, header=False)

                    # Insert rows
                    for row_idx, row in enumerate(data_rows, start=starting_row):
                        ws.cell(row=row_idx, column=1, value=row_idx - starting_row + 1)
                        for col_idx, value in enumerate(row, start=2):
                            ws.cell(row=row_idx, column=col_idx, value=value)

                    new_amount_row = new_data_length + 15
                    total_amount_sub = round(subgroup["Amount"].sum(), 2)

                    # Fill in metadata
                    ws.cell(row=5, column=3, value=beneficiary_name)
                    if starting_row + new_data_length < 146:
                        ws.cell(row=146, column=5, value=total_amount_sub)
                    else:
                        ws.cell(row=new_amount_row, column=5, value=total_amount_sub)
                    ws.cell(row=6, column=3, value=swift_code)
                    ws.cell(row=7, column=3, value=beneficiary_accountno)
                    ws.cell(row=8, column=3, value=email)
                    ws.cell(row=9, column=3, value=current_date)

                    wb.save(destination_file)

            else:

                source_file = r"C:\Payment Voucher\Payment Voucher SampleBK.xlsx"  # Change to your source file path
                destination_directory = r"C:\Users\ngyyang\Desktop\ExcelCombination"  # Change to your destination directory
                file_path = beneficiary_name + " - " + currency + " " + total_amount_string + '.xlsx'
                destination_file = os.path.join(destination_directory, file_path)

                if not os.path.isfile(destination_file):
                    # Copy the source file to the destination with the new name
                    shutil.copy(source_file, destination_file)
                    print(f"File copied and renamed to: {destination_file}")
                else:
                    print("File already exists.")
                wb = load_workbook(destination_file)
                ws = wb.active  # Use the active sheet, or specify a sheet name: wb['SheetName']

                columns_to_display = ['Business Date','Reference(Invoice No)','Source File','Amount']
                group = group[columns_to_display]

                # Get the length of the data frame
                new_data_length = len(group)

                # Convert the DataFrame to rows, excluding the header
                data_rows = dataframe_to_rows(group, index=False, header=False)

                # Insert the data starting from the specified row
                for row_idx, row in enumerate(data_rows, start=starting_row):
                    ws.cell(row=row_idx, column=1, value=row_idx - starting_row + 1)  # Auto-index starts from 1
                    for col_idx, value in enumerate(row, start=2):  # Start inserting data in the second column
                        ws.cell(row=row_idx, column=col_idx, value=value)

                new_amount_row = new_data_length + 15

                # Set additional values in specific rows and columns
                ws.cell(row=5, column=3, value=beneficiary_name)
                if starting_row + new_data_length < 146:
                    ws.cell(row=146, column=5, value=total_amount)
                else:
                    ws.cell(row=new_amount_row, column=5, value=total_amount)
                ws.cell(row=6, column=3, value=swift_code)
                ws.cell(row=7, column=3, value=beneficiary_accountno)
                ws.cell(row=8, column=3, value=email)
                ws.cell(row=9, column=3, value=current_date)

                # Save the modified Excel file
                wb.save(file_path)    

if __name__ == '__main__':
# Instantiate the class and sanitize the customer list
    mapping = MappingExcel('RAW_DATA/','Batch6.csv')
    mapping.Mapping_Bank_Account()
    mapping.Mapping_SourceFile()
    mapping.Mapping_PaymentVoucher()