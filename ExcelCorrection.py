import pandas as pd
import os
from datetime import datetime, timedelta
from openpyxl import load_workbook, utils
import openpyxl

class ExcelCorrection:
    def __init__(self, input_file, output_file):
        self.input_file = input_file
        self.output_file = output_file
    
    @staticmethod
    def get_match_dict(ws)->dict:
        match_dict = {}
        for row in ws.iter_rows():
            if not row[1].value:
                continue
            try:
                match_dict[row[1].value.strip()] = row[2].value
            except IndexError:
                print("The row is too short, length:{}".format(len(row)))
                continue

        return match_dict

    def combinedataexcel_by_openpyxl(self):
        for filename in os.listdir(self.input_file):
            if filename.endswith('.xlsx'):
                file_path = os.path.join(self.input_file, filename)
                wb = load_workbook(file_path)
                print(file_path)
                if "马来-中集未审核使费" not in wb or "CREDIT TERM" not in wb:
                    if "马来-东南亚区域未审核使费" not in wb or "CREDIT TERM" not in wb:
                        raise RuntimeError("Excel inputed doesn't have 马来-中集未审核使费 or CREDIT TERM")

                if "马来-中集未审核使费" in wb:
                    not_audit_fee_ws = wb["马来-中集未审核使费"]
                else:
                    not_audit_fee_ws = wb["马来-东南亚区域未审核使费"]
                credit_term_ws = wb["CREDIT TERM"]
                match_dict = self.get_match_dict(credit_term_ws)
                sheet_data = not_audit_fee_ws.iter_rows()
                # Don't need title to match number
                next(sheet_data)
                for row in sheet_data:
                    if not row[utils.column_index_from_string("AK")-1].value:
                        continue
                    company = row[utils.column_index_from_string("AK")-1].value.strip()
                    row[utils.column_index_from_string("AP")-1].value = match_dict.get(company, 45)
                wb.save(file_path)
                wb.close()

if __name__ == '__main__':
# Instantiate the class and sanitize the customer list
    # combination = ExcelCombination(r'C:\Users\ngyyang\Desktop\ExcelCombination\Output.csv', 'Output.csv')
    ec = ExcelCorrection("C:\\Payment Voucher\\RAW DATA\\COS - 未解决报账事项.xlsx", 
    "C:\\Payment Voucher\\RAW DATA\\result.xlsx")
    ec.combinedataexcel_by_openpyxl()
