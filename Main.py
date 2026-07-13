import os
from datetime import datetime
import xlwt

from ExcelCombine import ExcelCombination
from ExcelSeperationBatch1 import ExcelSeperation
from ExcelSeperationBatch2 import ExcelSeperation2
from ExcelSeperationBatch3 import ExcelSeperation3
from ExcelSeperationBatch4 import ExcelSeperation4
from ExcelSeperationBatch5 import ExcelSeperation5
from ExcelSeperationBatch6 import ExcelSeperation6
from ExcelCorrection import ExcelCorrection
from MappingBank import MappingExcel
from ExcelCombineWed import ExcelCombinationWed

ExcelFolder = r'C:\Payment Voucher\RAW DATA'
OutputFile = r'C:\Payment Voucher\Test.csv'
PaymentID = r'X:\KUL\Finance Department\Internal File\FAD\BANK\PAYMENT APPLICATION-DINGTALK\PymtID.xlsx'

def process_files():

        combination = ExcelCombinationWed(ExcelFolder, OutputFile)
        combination.combinedataexcel()

        mapping = MappingExcel(ExcelFolder,'Batch6.csv')
        mapping.Mapping_Bank_Account()  
        mapping.Mapping_SourceFile()


if __name__ == "__main__":
    process_files()
