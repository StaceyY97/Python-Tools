# -*- coding: utf-8 -*-
"""
Created on Mon Nov 20 10:50:10 2023

@author: QianYang
"""

import FunctionTools
file_path_1,file_path_2 = FunctionTools.getFileLoc()

import TCBasic
TCB_ORI = TCBasic.TCBasic(file_path_1,"V1.0","","") 
inputOB = TCBasic.TCBasic(file_path_2,"V1.0","","") 

for row_input in inputOB.f_TC.iter_rows(min_row=2):
    if row_input[15].value is None:
#         print(row_input[1].value + str(row_input[1].row))
#         break
        for row in TCB_ORI.f_TC.iter_rows(min_row=2):
            if row_input[inputOB.hd["rule oid"]].value == row[inputOB.hd["rule oid"]].value:
                rowNumber = row_input[inputOB.hd["rule oid"]].row
                clean = ""
                dirty = ""
                if row[15] is not None :
                    clean =  row[15].value
                if row[20] is not None and row_input[20].value is None:
                    dirty = row[20].value
                FunctionTools.InputCellValue(inputOB, row_input[inputOB.hd["rule oid"]].value, clean, dirty)
inputOB.WS_TC.save(file_path_2)
inputOB.WS_TC.close()
