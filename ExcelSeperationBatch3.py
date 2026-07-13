import pandas as pd
import os
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.styles import Font
import shutil

class ExcelSeperation3:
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
        """
        Inserts multiple columns from a DataFrame into specific columns of an existing CSV file.
        If the target CSV file does not exist, it copies from an existing source file and renames it.

        :param source_df: Source DataFrame containing the data.
        :param column_mapping: A dictionary mapping source DataFrame columns to target CSV columns.
                                Example: {'source_col1': 'target_col1', 'source_col2': 'target_col2'}
        :param target_csv_file: Path to the target CSV file.
        :param source_existing_file: Path to the source file to copy if the target file does not exist.
        """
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
        df_source = pd.read_csv(self.input_file)  # Replace with your source DataFrame

        # Define the column to filter on and the filtering criteria
        date_column = 'R3 Payment Terms'  # Name of the date column in your Excel files
        # filter_date = pd.to_datetime('2024-07-26')  # Define the date to filter by

        dfs = []

        current_date = pd.to_datetime(datetime.now().date())
        # current_date = '2024-11-15'
        # current_date = pd.to_datetime(current_date)
        thirteen_days_later = current_date + timedelta(days=13)
        nineteen_days_later = current_date + timedelta(days=19)

        df_source[date_column] = pd.to_datetime(df_source[date_column], errors='coerce')

        smallest_date = df_source[date_column].min()

        # Filter rows based on the date range
        filtered_df = df_source[(df_source[date_column] >= thirteen_days_later) & (df_source[date_column] <= nineteen_days_later)]
        print(filtered_df.columns)
        # result_df = filtered_df.groupby('Reference(Invoice No)',as_index=False)['Amount'].sum()
        result_df = filtered_df.groupby('Reference(Invoice No)', as_index=False).agg({
        'Amount': 'sum',
        'Correspond Vendor': 'first',  # or use 'last', 'mode', etc., based on your needs
        'Customer/Vendor(SAP ID)': 'first',                # Optional: Add if you need another column from the original DataFrame
        'Biz Reference Code': 'first',
        'Currency': 'first',
        'Date of Inv upload to CBS\n(edit order bill) ': 'first',
        'Business Date': 'first',
        })

        print(result_df)

        # Filter rows based Wesport
        
      # Filter result_df to get rows where 'Correspond Vendor' is '2000A07488'
        df_in_set = result_df[result_df['Correspond Vendor'] == '2000A07488']

        # Further filter df_in_set for 'Customer/Vendor(SAP ID)' equals '9999SG4400'
        df_in_set1 = df_in_set[df_in_set['Customer/Vendor(SAP ID)'] == '9999SG4400']

        # Further filter df_in_set for 'Customer/Vendor(SAP ID)' equals '9999200000'
        df_in_set2 = df_in_set[df_in_set['Customer/Vendor(SAP ID)'] == '9999200000']

        # Check if the DataFrames are not empty and assign to specific variables
        df_cse = df_in_set1 if not df_in_set1.empty else pd.DataFrame()
        df_cos = df_in_set2 if not df_in_set2.empty else pd.DataFrame()

        df_cse.replace('', pd.NA, inplace=True)
        df_cos  .replace('', pd.NA, inplace=True)

        df_cse = df_cse.dropna(how='all')
        df_cos = df_cos.dropna(how='all')
        print("df_in_set:")
        print(df_in_set)
        print("\ndf_in_set1 (df_cse):")
        print(df_cse)
        print("\ndf_in_set2 (df_cos):")
        print(df_cos)

        df_not_in_set = result_df[~result_df['Correspond Vendor'].isin(['2000A07488'])]

        if df_not_in_set.shape[0] != 0:
            # df_in_set1 = df_not_in_set[df_not_in_set['Customer/Vendor(SAP ID)'].isin(['9999SG4400'])]
            # if df_in_set1.shape[0] != 0:
            indication = 'CSE'
            dfs.append(df_not_in_set)

            combined_df = pd.concat(dfs, ignore_index=True)

            # Mapping of source columns to target Excel columns
            column_mapping = {
                'Correspond Vendor': 'Vendor(SAP ID)',
                'Reference(Invoice No)': 'Invoice No',
                'Currency': 'Currency',
                'Amount': 'total Std Currency amount',
                'Business Date': 'Issue Date',
            }
            target_excel_file = self.output_file  # Replace with your target Excel file

            self.insert_multiple_columns_from_df_to_xlsx(combined_df, column_mapping, target_excel_file, indication)

        # Mapping of source columns to target Excel columns
        column_mapping = {
            'Correspond Vendor': 'Vendor(SAP ID)',
            'Reference(Invoice No)': 'Invoice No',
            'Currency': 'Currency',
            'Amount': 'total Std Currency amount',
            'Business Date': 'Issue Date',
        }

        indication = None

        if df_cse.shape[0] != 0:
            target_excel_file = r'Batch4 - Westport CSE.xlsx'
            self.insert_multiple_columns_from_df_to_xlsx(df_cse, column_mapping, target_excel_file, indication)

        if df_cos.shape[0] != 0:
            target_excel_file = r'Batch4 - Westport COS.xlsx'
            self.insert_multiple_columns_from_df_to_xlsx(df_cos, column_mapping, target_excel_file, indication)

if __name__ == '__main__':
# Instantiate the class and sanitize the customer list
    seperatiion = ExcelSeperation3('RAW_DATA/', 'Output.csv')
    seperatiion.seperateexcel()
