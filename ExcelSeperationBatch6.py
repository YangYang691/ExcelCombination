import pandas as pd
import os
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.styles import Font
import shutil

class ExcelSeperation6:
    def __init__(self, input_file, output_file):
        self.input_file = input_file
        self.output_file = output_file

    def insert_multiple_columns_from_df_to_xlsx(self, source_df, column_mapping, target_xlsx_file, indication):
        source_existing_file = r'C:\Payment Voucher\Invoice Template.xlsx'
        
        # Check if the target Excel file exists
        if not os.path.exists(target_xlsx_file):
            # If the file does not exist, copy the source existing file and rename it
            if not os.path.exists(source_existing_file):
                raise FileNotFoundError(f"The source existing file {source_existing_file} does not exist.")
            
            shutil.copy(source_existing_file, target_xlsx_file)
            print(f"The file {target_xlsx_file} did not exist. Copied from {source_existing_file}.")
        
        # Load the existing Excel file into a DataFrame
        target_df = pd.read_excel(target_xlsx_file, engine='openpyxl')

        # Check if all target columns in the column_mapping are in the target DataFrame
        missing_columns = [col for col in column_mapping.values() if col not in target_df.columns]
        if missing_columns:
            print(f"Warning: The following columns are missing in the target Excel file: {missing_columns}")
            # Optionally add missing columns to the DataFrame with NA values
            for col in missing_columns:
                target_df[col] = pd.NA

        # Update the target DataFrame with data from the source DataFrame
        for source_col, target_col_name in column_mapping.items():
            if source_col not in source_df.columns:
                raise ValueError(f"Source column '{source_col}' not found in the DataFrame.")

            if target_col_name in target_df.columns:
                # Insert data into the target DataFrame
                target_df[target_col_name] = source_df[source_col]
            else:
                raise ValueError(f"Target column '{target_col_name}' not found in the target Excel file.")

        target_df['Invoice Type'] = 'V'
        target_df['Registration Type'] = 'NORMAL'
        target_df['Tax Calc. Method'] = 'BT'
        target_df['The Responsibility Department'] = 'ACS'
        target_df['Remark'] = 'Upload Template'
        target_df['Standing Book No'] = '1'

        current_date = pd.to_datetime(datetime.now().date())
        current_date_str = current_date.strftime('%Y-%m-%d')
        target_df['Receive Date'] = current_date_str


        Ending = 'END'
        new_row = pd.DataFrame([[Ending] + [None] * (target_df.shape[1] - 1)], columns=target_df.columns)
        target_df = pd.concat([target_df, new_row], ignore_index=True)

        # Save the updated DataFrame to the Excel file
        with pd.ExcelWriter(target_xlsx_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            target_df.to_excel(writer, sheet_name='Invoice Template', index=False)

        print(f"Data inserted into {target_xlsx_file}.")

    def insert_multiple_columns_from_df_to_csv(self, source_df, column_mapping, target_csv_file, indication):

        source_existing_file = r'C:\Payment Voucher\Invoice Template.csv'
        # Check if the target CSV file exists
        if not os.path.exists(target_csv_file):
            # If the file does not exist, copy the source existing file and rename it
            if not os.path.exists(source_existing_file):
                raise FileNotFoundError(f"The source existing file {source_existing_file} does not exist.")
            
            shutil.copy(source_existing_file, target_csv_file)
            print(f"The file {target_csv_file} did not exist. Copied from {source_existing_file}.")
        
        # Load the existing CSV file into a DataFrame
        target_df = pd.read_csv(target_csv_file)

        # Check if all target columns in the column_mapping are in the target DataFrame
        missing_columns = [col for col in column_mapping.values() if col not in target_df.columns]
        if missing_columns:
            print(f"Warning: The following columns are missing in the target CSV file: {missing_columns}")
            # Optionally add missing columns to the DataFrame with NA values
            for col in missing_columns:
                target_df[col] = pd.NA

        # Update the target DataFrame with data from the source DataFrame
        for source_col, target_col_name in column_mapping.items():
            if source_col not in source_df.columns:
                raise ValueError(f"Source column '{source_col}' not found in the DataFrame.")

            if target_col_name in target_df.columns:
                # Insert data into the target DataFrame
                target_df[target_col_name] = source_df[source_col]
            else:
                raise ValueError(f"Target column '{target_col_name}' not found in the target CSV file.")
        target_df['Invoice Type'] = 'V'
        target_df['Registration Type'] = 'NORMAL'
        target_df['Tax Calc. Method'] = 'BT'
        target_df['The Responsibility Department'] = 'ACS'
        target_df['Remark'] = 'Upload Template'
        target_df['Standing Book No'] = '1'

        current_date = pd.to_datetime(datetime.now().date())
        current_date = current_date + timedelta(days=2)
        current_date_str = current_date.strftime('%Y-%m-%d')
        target_df['Receive Date'] = current_date_str

        Ending = 'END'   
        new_row = pd.DataFrame([[Ending] + [None] * (target_df.shape[1] - 1)], columns=target_df.columns)
        target_df = pd.concat([target_df, new_row], ignore_index=True)
            

        # Save the updated DataFrame to the CSV file
        target_df.to_csv(target_csv_file, index=False, encoding='utf-8')

        print(f"Data inserted into {target_csv_file}.")
    def seperateexcel(self):
        # Example usage
        indication = None
        target_excel_file = self.output_file

        # Define the column to filter on and the filtering criteria
        date_column = 'Date of Inv upload to CBS\n(edit order bill) ' # Name of the date column in your Excel files
        # filter_date = pd.to_datetime('2024-07-26')  # Define the date to filter by

        # current_date = '2024-12-18'
        # current_date = pd.to_datetime(current_date)

        current_date = pd.to_datetime(datetime.now().date())
        monday = current_date - timedelta(days=2)
        tuesday = current_date - timedelta(days=1)

        dfs = []
        dxs = []

        input_folder = r'C:\Payment Voucher\RAW DATA'

        # Loop through all files in the directory
        for filename in os.listdir(input_folder):
            if filename.endswith('.xlsx'):
                file_path = os.path.join(input_folder, filename)
                # Read the Excel file into a DataFrame
                df = pd.read_excel(file_path)
                
                # Check if the date column exists in the DataFrame
                if date_column in df.columns:
                    # Convert the date column to datetime if it's not already
                    df[date_column] = pd.to_datetime(df[date_column], errors='coerce')

                    # Filter rows based on the date range
                    filtered_df = df[(df[date_column] >= monday) & (df[date_column] <= tuesday)]
                    df_in_set = filtered_df[filtered_df['Facility'] == 'PKG']

                    # Exclude rows where the "Company" column contains the words "IBU PEJABAT"
                    filtered_df = df_in_set[~df_in_set['Company'].str.contains("IBU PEJABAT", na=False)]

                    result_df = filtered_df.groupby('Reference(Invoice No)', as_index=False).agg({
                    'Amount': 'sum',
                    'Correspond Vendor': 'first',  # or use 'last', 'mode', etc., based on your needs
                    'Customer/Vendor(SAP ID)': 'first',                # Optional: Add if you need another column from the original DataFrame
                    'Reference(Invoice No)': 'first',
                    'Currency': 'first',
                    'Date of Inv upload to CBS\n(edit order bill) ': 'first',
                    'Business Date': 'first',
                    })

                    # Append the filtered DataFrame to the list
                    dfs.append(result_df)
                else:
                    print(f"Date column '{date_column}' not found in {filename}")

        # Concatenate all DataFrames into a single DataFrame
        combined_df = pd.concat(dfs, ignore_index=True)

        print(combined_df)

        # Write the combined DataFrame to a new Excel file
        combined_df.to_excel(self.output_file, index=False)
        target_excel_file = r'C:\Users\ngyyang\Desktop\ExcelCombination\Batch1.xlsx'

        # Starting Mapping Process For COS

        input_path = 'C:\\Payment Voucher\\COS\\'
        for filename in os.listdir(input_path):
            if filename.endswith('.XLS'):
                file_path = os.path.join(input_path, filename)
                # Read the Excel file into a DataFrame
                df = pd.read_excel(file_path, engine='xlrd')
                
                merged_df = pd.merge(combined_df,df, left_on='Reference(Invoice No)', right_on='INVOICE NUM', how='inner')

                columns_to_display = ['Correspond Vendor','Reference(Invoice No)','Currency','Amount','Business Date']

                result_df = merged_df[columns_to_display]

                dxs.append(result_df)

        # Starting Mapping Process For CSE
        input_path = 'C:\\Payment Voucher\\CSE\\'
        for filename in os.listdir(input_path):
            if filename.endswith('.XLS'):
                file_path = os.path.join(input_path, filename)
                # Read the Excel file into a DataFrame
                df = pd.read_excel(file_path, engine='xlrd')
                
                merged_df1 = pd.merge(combined_df,df, left_on='Reference(Invoice No)', right_on='INVOICE NUM', how='inner')

                columns_to_display = ['Correspond Vendor','Reference(Invoice No)','Currency','Amount','Business Date',]

                result_df1 = merged_df1[columns_to_display]

                dxs.append(result_df1)

        result = pd.concat(dxs, ignore_index=True)

        column_mapping = {
                'Correspond Vendor': 'Vendor(SAP ID)',
                'Reference(Invoice No)': 'Invoice No',
                'Currency': 'Currency',
                'Amount': 'total Std Currency amount',
                'Business Date': 'Issue Date',
            }

        # Check if there is no matching
        if result.empty:
            print("There is no data")
        else:
            # self.insert_multiple_columns_from_df_to_csv(result, target_excel_file)
            self.insert_multiple_columns_from_df_to_xlsx(result, column_mapping, target_excel_file, indication)
       
if __name__ == '__main__':
# Instantiate the class and sanitize the customer list
    seperatiion = ExcelSeperation6('RAW_DATA/', 'Output.csv')
    seperatiion.seperateexcel()
