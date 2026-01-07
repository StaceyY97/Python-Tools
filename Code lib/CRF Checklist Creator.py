# -*- coding: utf-8 -*-
"""
Created on Mon Dec  4 11:08:12 2023

@author: QianYang
"""

# import sys
# sys.path.append('C:\\Users\QianYang\Desktop\TATO-CAR-1004_UAT Documents V1.0_20230704\CF-370\Combin')

import CheckListProce
import re
CRF_List = ["aCRF File","blank CRF File"]
CRF_File_Path = {}
for CRF in CRF_List:
    CRF_File_Path[CRF] =  CheckListProce.getFileLoc(CRF)

file_path_Metadata= CheckListProce.getFileLoc("Metadata File")
meta_form = CheckListProce.GetWorksheetName(file_path_Metadata[0], "Forms")
#get all the form name from matadata file
Form_List = []
for cell in meta_form["C"]:
    if cell.row > 1:
        Form_List.append(cell.value)
      
#get all the page dictionary
page_List = []
for key,value in CRF_File_Path.items():
    path = value[0]
    dic = CheckListProce.CheckListCreator(key,path,Form_List)
    page_List.append(dic)

export_path=file_path_Metadata[0].replace(re.search("Metadata(.*?).xlsx",file_path_Metadata[0]).group().strip("\""),"")

if len(page_List) == 2:
    i = 0
    CheckListProce.OutFile(export_path, "CheckList", page_List[i], CRF_List[i],page_List[i+1], CRF_List[i+1])

    



