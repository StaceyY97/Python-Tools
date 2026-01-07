# -*- coding: utf-8 -*-
"""
Created on Mon Oct 30 14:58:51 2023

@author: QianYang
"""

import FunctionTools
file_path_1,file_path_2 = FunctionTools.getFileLoc()

import TCBasic
TCB = TCBasic.TCBasic(file_path_1,"V1.0",file_path_2,"Items") 

value_dirty = ""
value_clean = ""
Input_List = []
for row_grid in TCB.f_TC.iter_rows(min_row=2, values_only=True):
    #get the rows that of Range Check type
    if str(row_grid[TCB.hd["Type Class"]]) !="" and str(row_grid[TCB.hd["Type Class"]]) =="Range Check":
        rangeInter = FunctionTools.GetInternal(row_grid[TCB.hd["details"]],"Range")
        ru_detail = str(rangeInter).split(",")
        if len(ru_detail) == 3:
            value_header = FunctionTools.TCValue_Header(ru_detail[0], row_grid[TCB.hd["Sub - Item Name (Sub - Data Point)"]], 
                                                    TCB,row_grid[TCB.hd["Form"]])
            list_dirty = FunctionTools.RGTCValue_Dirty(ru_detail)
            list_clean = FunctionTools.RGTCValue_Clean(ru_detail)
            if str(value_headelr) != "" and len(list_dirty) != 0 and len(list_clean) != 0:
                value_dirty = FunctionTools.ValueCombin(value_header, value_header, list_dirty,"Range")
                value_clean = FunctionTools.ValueCombin(value_header, value_header, list_clean,"Range")
                combin_list = [row_grid[TCB.hd["rule oid"]],value_clean,value_dirty]
                Input_List.append(combin_list)
                    
            
                                
    #get the rows that of rules contains datediff            
    # elif FunctionTools.checkDatedDiff(str(row_grid[TCB.hd["details"]])):
    #     withInter = FunctionTools.GetInternal(row_grid[TCB.hd["details"]],"Within")
    #     ru_detail = str(withInter).split(",")
    #     if len(ru_detail) == 3 and ru_detail[2] == '"D"':
    #         value_header_proir = FunctionTools.TCValue_Header(ru_detail[1], row_grid[TCB.hd["Sub - Item Name (Sub - Data Point)"]], 
    #                                                 TCB, row_grid[TCB.hd["Form"]])
    #         value_header_later = FunctionTools.TCValue_Header(ru_detail[0], row_grid[TCB.hd["Sub - Item Name (Sub - Data Point)"]], 
    #                                                 TCB,row_grid[TCB.hd["Form"]])
    #         list_clean,list_dirty = FunctionTools.DFTCValue(row_grid[TCB.hd["details"]], ru_detail)
    #         value_clean = FunctionTools.ValueCombin(value_header_proir, value_header_later, list_clean,"Range")
    #         value_dirty = FunctionTools.ValueCombin(value_header_proir, value_header_later, list_dirty,"Range")
    #         combin_list = [row_grid[TCB.hd["rule oid"]],value_clean,value_dirty]
    #         Input_List.append(combin_list)
    #         break;
                

for input_item in Input_List:
    FunctionTools.InputCellValue(TCB, input_item[0],input_item[1],input_item[2])
FunctionTools.InputSequnceVisit(TCB)
TCB.WS_TC.save(file_path_1)
TCB.WS_TC.close()
