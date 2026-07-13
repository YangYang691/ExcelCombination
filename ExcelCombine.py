import pandas as pd
import os
from datetime import datetime, timedelta
from openpyxl import load_workbook

class ExcelCombination:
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
        two_days_ago = current_date - pd.Timedelta(days=5)

        print(current_date)
        print(two_days_ago)

        file_path1 = r'C:\Payment Voucher\RAW DATA\COS - 未解决报账事项.xlsx'
        file_path2 = r'C:\Payment Voucher\RAW DATA\CSE - 未解决报账事项.xlsx'

        # List to store DataFrames
        dfs = []
        print(self.input_file)

        df_sheet1 = pd.read_excel(file_path1, sheet_name='马来-中集未审核使费', dtype={'Reference(Invoice No)': str})
        df_sheet2 = pd.read_excel(file_path1, sheet_name='马来-中集未审核使费 (USD)', dtype={'Reference(Invoice No)': str})
        df_sheet3 = pd.read_excel(file_path2, sheet_name='马来-东南亚区域未审核使费', dtype={'Reference(Invoice No)': str})
        df_sheet4 = pd.read_excel(file_path2, sheet_name='马来-东南亚区域未审核使费 (USD)', dtype={'Reference(Invoice No)': str})

        # Process Sheet1
        if date_column in df_sheet1.columns:
            df_sheet1[date_column] = pd.to_datetime(df_sheet1[date_column], errors='coerce')
            filtered_df_sheet1 = df_sheet1[(df_sheet1[date_column] >= two_days_ago) & (df_sheet1[date_column] <= current_date)]
            print(filtered_df_sheet1)
            df_in_set1 = filtered_df_sheet1[filtered_df_sheet1['Facility'] == 'PKG']

            print(df_in_set1)

            exclude_company_patterns = "IBU PEJABAT|CLMY-KUL-COSCO SHIPPING LINES \(MALAYSIA\) SDN\. BHD"
            exclude_biz_ref_patterns = "CSEACC|COSACC"  # Words to exclude

            filtered_df_sheet1 = df_in_set1[
                ~df_in_set1['Company'].str.contains(exclude_company_patterns, na=False, regex=True) &
                (df_in_set1['JO'] != 'PENDING') &
                ~df_in_set1['Biz Reference Code'].str.contains(exclude_biz_ref_patterns, na=False, regex=True)
            ]

            print(filtered_df_sheet1)
            dfs.append(filtered_df_sheet1)
        else:
            print(f"Date column '{date_column}' not found in Sheet1 of {filename}")

        # Process Sheet2
        if date_column in df_sheet2.columns:
            df_sheet2[date_column] = pd.to_datetime(df_sheet2[date_column], errors='coerce')
            filtered_df_sheet2 = df_sheet2[(df_sheet2[date_column] >= two_days_ago) & (df_sheet2[date_column] <= current_date)]
            df_in_set2 = filtered_df_sheet2[filtered_df_sheet2['Facility'] == 'PKG']

            filtered_df_sheet2 = df_in_set2[
                ~df_in_set2['Company'].str.contains(exclude_company_patterns, na=False, regex=True) &
                (df_in_set2['JO'] != 'PENDING') &
                ~df_in_set2['Biz Reference Code'].str.contains(exclude_biz_ref_patterns, na=False, regex=True)
            ]
            dfs.append(filtered_df_sheet2)

        # Process Sheet3
        if date_column in df_sheet3.columns:
            df_sheet3[date_column] = pd.to_datetime(df_sheet3[date_column], errors='coerce')
            filtered_df_sheet3 = df_sheet3[(df_sheet3[date_column] >= two_days_ago) & (df_sheet3[date_column] <= current_date)]
            df_in_set3 = filtered_df_sheet3[filtered_df_sheet3['Facility'] == 'PKG']

            exclude_company_patterns = "IBU PEJABAT|CLMY-KUL-COSCO SHIPPING LINES \(MALAYSIA\) SDN\. BHD"
            exclude_biz_ref_patterns = "CSEACC|COSACC"  # Words to exclude

            filtered_df_sheet3 = df_in_set3[
                ~df_in_set3['Company'].str.contains(exclude_company_patterns, na=False, regex=True) &
                (df_in_set3['JO'] != 'PENDING') &
                ~df_in_set3['Biz Reference Code'].str.contains(exclude_biz_ref_patterns, na=False, regex=True)
            ]
            dfs.append(filtered_df_sheet3)
        else:
            print(f"Date column '{date_column}' not found in Sheet1 of {filename}")

        # Process Sheet4
        if date_column in df_sheet4.columns:
            df_sheet4[date_column] = pd.to_datetime(df_sheet4[date_column], errors='coerce')
            filtered_df_sheet4 = df_sheet4[(df_sheet4[date_column] >= two_days_ago) & (df_sheet4[date_column] <= current_date)]
            # df_in_set4 = filtered_df_sheet4[filtered_df_sheet4['Facility'] == 'PKG']

            # filtered_df_sheet4 = df_in_set4[
            #     ~df_in_set4['Company'].str.contains(exclude_company_patterns, na=False, regex=True) &
            #     (df_in_set4['JO'] != 'PENDING') &
            #     ~df_in_set4['Biz Reference Code'].str.contains(exclude_biz_ref_patterns, na=False, regex=True)
            # ]
            dfs.append(filtered_df_sheet4)

        # Concatenate all DataFrames into a single DataFrame
        combined_df = pd.concat(dfs, ignore_index=True)

        # Write the combined DataFrame to a new Excel file

        combined_df['Reference(Invoice No)'] = combined_df['Reference(Invoice No)'].astype(str)

        combined_df.to_csv(self.output_file, index=False)

        print(f"Filtered data from all files has been combined into {self.output_file}")

if __name__ == '__main__':
# Instantiate the class and sanitize the customer list
    combination = ExcelCombination(r'C:\Users\ngyyang\Desktop\ExcelCombination\Output.csv', 'Output.csv')
    combination.combinedataexcel()
