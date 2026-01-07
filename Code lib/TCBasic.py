# -*- coding: utf-8 -*-
"""
Created on Fri Oct 20 15:31:32 2023

@author: QianYang
"""
class TCBasic:
    
    def __init__(self,input_file_path1,sheet_name_1,input_file_path2,sheet_name_2):
        import openpyxl
        
        if input_file_path1 != "":
            self.WS_TC = openpyxl.load_workbook(input_file_path1)
            self.f_TC = self.WS_TC[sheet_name_1]
            header_row = self.f_TC[1]
            header = [cell for cell in header_row]
            self.hd = {cell.value: index for index, cell in enumerate(header)}
        
        if input_file_path2 != "":
            self.WS_MET = openpyxl.load_workbook(input_file_path2)
            self.f_MET = self.WS_MET[sheet_name_2]
            header_row_2 = self.f_MET[1]
            header_2 = [cell for cell in header_row_2]
            self.hd_MET = {cell.value: index for index, cell in enumerate(header_2)}
        # WS_MT = openpyxl.load_workbook(input_file_path2)
        # self.f_item = WS_MT[sheet_name2]
        # header2 = [cell.value for cell in self.f_item[1]]
        # self.header_dict = {cell.value: index for index, cell in enumerate(header2)}


#         #将grid form 第一列变量设置为一个单独列表，减少迭代次数
#         self.grid_line = []
#         for row_grid in f_item.iter_rows(min_row=2, values_only=True):
#             row_grid = dict(zip(header,row_grid))
#             if str(row_grid["Col"]) =="1":
#                 self.grid_line.append(row_grid)

#         #从第一列变量的单独列表中找出目标表单的变量        
# def getSingleFormCaption(self, inputList,formName):
#     TPT_TEST = []
#     for row in inputList:
#         if row["Form Name"] == str(formName):
#             TPT_TEST.append(row["Item Caption"])
#     return TPT_TEST

#         #通过 Item OID 去填充Unique form 的 caption
#         def LoadCaption_Unique(inputOB, OID, rep_Cap):
#             for index, row_tc in inputOB.TC.iterrows():
#                 if str(row_tc[inputOB.TC_Header[32]]) != "" and str(row_tc[inputOB.TC_Header[32]]) == "unique":
#                     if str(row_tc[inputOB.TC_Header[31]]) != "":
#                         if str(row_tc[inputOB.TC_Header[31]]) == str(OID):
#                             inputOB.TC.at[index, inputOB.TC_Header[5]] = str(rep_Cap)
         
#         #通过顺序填充去填充Cross form 的 caption        
        # def LoadCaption_Cross(inputList,inputOB,formName, VB): 
        #     for index, row_tc in inputOB.TC.iterrows():
        #         if str(row_tc[inputOB.TC_Header[32]]) != "" and str(row_tc[inputOB.TC_Header[32]]) == "cross":
        #             if str(row_tc[inputOB.TC_Header[2]]) != "" and str(row_tc[inputOB.TC_Header[3]]) != "":
        #                 if str(row_tc[inputOB.TC_Header[2]]) == str(formName) and str(row_tc[inputOB.TC_Header[3]]) == str(VB):
        #                     for i in range(0, max(inputList)):
        #                       inputOB.TC.at[index, inputOB.TC_Header[5]] = str(inputList[i]) 
        #                       return False
        #                       break
        #         else:
        #             return True

#         for row_1 in f_item.iter_rows(min_row = 2,values_only=True):
#             row_data1 = dict(zip(header,row_1))
#             if str(row_data1["Row"]) != "" and str(row_data1["Col"]) != "" and int(row_data1["Row"]) > 0 and  int(row_data1["Col"]) >1:
#                 Grid_List = getSingleFormCaption(grid_line,row_data1["Form Name"])
#                 fuc_statu = LoadCaption_Cross(Grid_List,TCBasics,row_data1["Form Name"],row_data1["CDASH Variable"])
#                 if fuc_statu:
#                     for row_2 in grid_line:
#                         if row_data1["Form Name"] == row_2["Form Name"]:
#                             if row_2["Row"] == row_data1["Row"]:
#                                 LoadCaption_Unique(TCBasics,row_data1["OID"],row_2["Item Caption"])
        
                      
#         import pandas as pd
        
#         # f_codelist=pd.read_excel(MTFilePath,sheet_name="Codelist")
#         # f_related=pd.read_excel(MTFilePath,sheet_name="RelatedFormSettings")
        
#         f_unique=pd.read_excel(file_path_MT,sheet_name="UniqueFormCheckList")
#         f_cross=pd.read_excel(file_path_MT,sheet_name="CrossFormCheckList")
#         f_automation=pd.read_excel(file_path_MT,sheet_name="AutomationEvents")
#         s_visit=pd.concat([f_unique["Visit/Form"],f_cross["Visit Name"],f_automation["Visit Name"]],axis=0).reset_index(drop=True)
#         s_form=pd.concat([f_unique["Unique Form"],f_cross["Form Name"],f_automation["Form Name"]],axis=0).reset_index(drop=True)
#         s_variable=pd.concat([f_unique["Variable"],f_cross["Variable"]],axis=0).reset_index(drop=True)
#         s_question=pd.concat([f_unique["Question"],f_cross["Question"]],axis=0).reset_index(drop=True)
#         s_tip=pd.concat([f_unique["Rule Tip"],f_cross["Rule Tip"]],axis=0).reset_index(drop=True)
#         s_class=pd.concat([f_unique["Type class"],f_cross["Type class"],f_automation["Type"]],axis=0).reset_index(drop=True)
#         s_details=pd.concat([f_unique["Details"],f_cross["Details"],f_automation["Details"]],axis=0).reset_index(drop=True)
#         s_status=pd.concat([f_unique["Edit Check Status"],f_cross["Edit Check Status"],f_automation["Status"]],axis=0).reset_index(drop=True)
#         s_rule=pd.concat([f_unique["OID "],f_cross["OID "],f_automation["OID "]],axis=0).reset_index(drop=True)
#         s_itemoid=pd.concat([f_unique["Item OID"],f_cross["Item OID"]],axis=0).reset_index(drop=True)
#         # s_itemtype=pd.concat([f_unique["Type"],f_cross["Type"]],axis=0).reset_index(drop=True)
#         s_caption=pd.concat([f_unique["Caption"],f_cross["Caption"]],axis=0).reset_index(drop=True)                    

#         self.TC_Header={0:"#",1:"Visit # (Tab)",2:"Form",3:"Variable",4:"Item Name (Data Point)",5:"Sub - Item Name (Sub - Data Point)",6:"logic",7:"Query Text",
#                    8:"Type Class",9:"Edit Check Status",10:"Comment",11:"Condition (Standard, Tested, New,Tip Update)",12:"Referenced study ID and check #",
#                    13:"Test Study ID",14:"Test Subject(All visits have been tested)",15:"Test Value",16:"Query Fired(Yes, No, Enable, Disable, user-defined)",
#                    17:"P/F_clean",18:"Test Study ID",19:"Test Subject(All visits have been tested)",20:"Test Value",
#                    21:"Query Fired(Yes, No, Enable, Disable, user-defined)",22:"P/F",23:"Tested by/Date",24:"Retest Subject/Visit/Form",25:"Retest Value",
#                    26:"Query Fired(Yes, No)",27:"P/F",28:"Retested By/Date",29:"details",30:"Comment",31:"Item OID",32:"EC Type"} 
#         self.TC=pd.DataFrame(index=None,columns=list(self.TC_Header.values()))
#         self.TC[self.TC_Header[1]]=s_visit
#         self.TC[self.TC_Header[2]]=s_form
#         self.TC[self.TC_Header[3]]=s_variable
#         self.TC[self.TC_Header[4]]=s_question
#         self.TC[self.TC_Header[7]]=s_tip
#         self.TC[self.TC_Header[8]]=s_class
#         self.TC[self.TC_Header[9]]=s_status
#         self.TC[self.TC_Header[5]]=s_caption
#         # f[self.TC_Header[-6]]=s_caption
#         # f[self.TC_Header[-5]]=s_itemtype
#         self.TC[self.TC_Header[29]]=s_details
#         self.TC[self.TC_Header[30]]=s_rule
#         self.TC[self.TC_Header[31]]=s_itemoid
#         self.TC[self.TC_Header[11]].fillna(value=situation,inplace=True)
        
#         self.TC.loc[0:len(f_unique),"EC Type"]="unique"
#         self.TC.loc[len(f_unique):(len(f_unique)+len(f_cross)),"EC Type"]="cross"
                    

                
        

