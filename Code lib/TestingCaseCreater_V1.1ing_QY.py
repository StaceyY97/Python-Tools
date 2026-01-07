# -*- coding: utf-8 -*-
"""
Created on Fri Oct 20 15:22:36 2023

@author: QianYang
"""
#load filepath by select
import tkinter as tk
from tkinter import filedialog

root = tk.Tk()
root.attributes('-topmost', 1)
root.withdraw()

file_path_MT = filedialog.askopenfilename(title="Please select the Metadata file")

#导入基本TC
import TCBasic
TCBasics = TCBasic.TCBasic(file_path_MT,"new")
                 
#打开Item表单，进行填充grid form caption 操作
import openpyxl
WS_Mt = openpyxl.load_workbook(file_path_MT)
f_item = WS_Mt["Items"]
header = [cell.value for cell in f_item[1]]

#将grid form 第一列变量设置为一个单独列表，减少迭代次数
grid_line = []
for row_grid in f_item.iter_rows(min_row=2, values_only=True):
    row_grid = dict(zip(header,row_grid))
    if str(row_grid["Col"]) =="1":
        grid_line.append(row_grid)

#从第一列变量的单独列表中找出目标表单的变量        
def getSingleFormCaption(inputList, formName):
    TPT_TEST = []
    for row in inputList:
        if row["Form Name"] == str(formName):
            TPT_TEST.append(row["Item Caption"])
    return TPT_TEST

#通过 Item OID 去填充Unique form 的 caption
def LoadCaption_Unique(inputOB, OID, rep_Cap):
    for index, row_tc in inputOB.TC.iterrows():
        if str(row_tc[inputOB.TC_Header[32]]) != "" and str(row_tc[inputOB.TC_Header[32]]) == "unique":
            if str(row_tc[inputOB.TC_Header[31]]) != "":
                if str(row_tc[inputOB.TC_Header[31]]) == str(OID):
                    inputOB.TC.at[index, inputOB.TC_Header[5]] = str(rep_Cap)
 
#通过顺序填充去填充Cross form 的 caption        
def LoadCaption_Cross(inputList,inputOB,formName, VB): 
   for index, row_tc in inputOB.TC.iterrows():
       if str(row_tc[inputOB.TC_Header[32]]) != "" and str(row_tc[inputOB.TC_Header[32]]) == "cross":
           if str(row_tc[inputOB.TC_Header[2]]) != "" and str(row_tc[inputOB.TC_Header[3]]) != "":
               if str(row_tc[inputOB.TC_Header[2]]) == str(formName) and str(row_tc[inputOB.TC_Header[3]]) == str(VB):
                   for i in range(0, max(inputList)):
                      inputOB.TC.at[index, inputOB.TC_Header[5]] = str(inputList[i]) 
                      return False
                      break
       else:
           return True

for row_1 in f_item.iter_rows(min_row = 2,values_only=True):
    row_data1 = dict(zip(header,row_1))
    if str(row_data1["Row"]) != "" and str(row_data1["Col"]) != "" and int(row_data1["Row"]) > 0 and  int(row_data1["Col"]) >1:
        Grid_List = getSingleFormCaption(grid_line,row_data1["Form Name"])
        fuc_statu = LoadCaption_Cross(Grid_List,TCBasics,row_data1["Form Name"],row_data1["CDASH Variable"])
        if fuc_statu:
            for row_2 in grid_line:
                if row_data1["Form Name"] == row_2["Form Name"]:
                    if row_2["Row"] == row_data1["Row"]:
                        LoadCaption_Unique(TCBasics,row_data1["OID"],row_2["Item Caption"])
                        
                        
            