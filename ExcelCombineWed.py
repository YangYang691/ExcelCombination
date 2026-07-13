import pandas as pd
import os
from datetime import datetime, timedelta
from openpyxl import load_workbook

class ExcelCombinationWed:
    def __init__(self, input_file, output_file):
        self.input_file = input_file
        self.output_file = output_file

    def combinedataexcel(self):

        # Directory containing the Excel files

        # Define the column to filter on and the filtering criteria
        date_column = 'Date of Inv upload to CBS\n(edit order bill) '  # Name of the date column in your Excel files

        # Calculate the date range
        current_date = pd.to_datetime(datetime.now().date())
        # current_date = '2024-12-11'
        # current_date = pd.to_datetime(current_date)
        two_days_ago = current_date - pd.Timedelta(days=8)

        print(current_date)
        print(two_days_ago)

        file_path1 = r'C:\Payment Voucher\RAW DATA\COS - 未解决报账事项.xlsx'
        file_path2 = r'C:\Payment Voucher\RAW DATA\CSE - 未解决报账事项.xlsx'
        # file_path1 = r'C:\Payment Voucher\RAW DATA\2510 - Disbursement(CSE).xlsx'
        # file_path2 = r'C:\Payment Voucher\RAW DATA\2510 - Disbursement(COS).xlsx'

        # List to store DataFrames
        dfs = []
        print(self.input_file)

        df_sheet1 = pd.read_excel(file_path1, sheet_name='马来-中集未审核使费', dtype={'Reference(Invoice No)': str})
        df_sheet2 = pd.read_excel(file_path1, sheet_name='马来-中集未审核使费 (USD)', dtype={'Reference(Invoice No)': str})
        
        df_sheet3 = pd.read_excel(file_path2, sheet_name='马来-东南亚区域未审核使费', dtype={'Reference(Invoice No)': str})
        df_sheet4 = pd.read_excel(file_path2, sheet_name='马来-东南亚区域未审核使费 (USD)', dtype={'Reference(Invoice No)': str})
        # df_sheet2 = pd.read_excel(file_path2, sheet_name='AR(MYR)', dtype={'Reference(Invoice No)': str})
        # df_sheet1 = pd.read_excel(file_path1, sheet_name='AR(MYR)', dtype={'Reference(Invoice No)': str})

        dfs.append(df_sheet1)

        # Process Sheet2
        dfs.append(df_sheet2)

        dfs.append(df_sheet3)
        # Process Sheet4
        dfs.append(df_sheet4)

        # Concatenate all DataFrames into a single DataFrame
        combined_df = pd.concat(dfs, ignore_index=True)

        # Write the combined DataFrame to a new Excel file

        combined_df['Reference(Invoice No)'] = combined_df['Reference(Invoice No)'].astype(str)

        # combined_df.to_csv(self.output_file, index=False)

        combined_df.to_excel('Test.xlsx', index=False)

        print(f"Filtered data from all files has been combined into Test.xlsx")

if __name__ == '__main__':
# Instantiate the class and sanitize the customer list
    combination = ExcelCombinationWed(r'C:\Users\ngyyang\Desktop\ExcelCombination\Output.csv', 'Output.csv')
    combination.combinedataexcel()
