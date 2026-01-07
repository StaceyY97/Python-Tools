# -*- coding: utf-8 -*-
"""
Created on Fri Oct 20 15:31:32 2023

@author: QianYang
"""
class TCBasic:
    
    def __init__(self,ECFilePath):
        import pandas as pd
        Sheet_Unique = pd.read_excel(ECFilePath,sheet_name="UniqueFormCheckList")
        Sheet_Cross = pd.read_excel(ECFilePath,sheet_name="CrossFormCheckList")
        Sheet_Show = pd.read_excel(ECFilePath,sheet_name="AutomationEvents")
        header = Sheet_Show.iloc[1]
        Sheet_Show.columns=header
        Sheet_Show = Sheet_Show[1:]
        Sheet_Show.reset_index(drop=True,inplace=True)   
        
        ECvisit=pd.concat([Sheet_Unique["Visit/Form"],Sheet_Cross["Visit Name"],Sheet_Show["Visit Name"]]).reset_index(drop=True)
        ECForm=pd.concat([Sheet_Unique["Unique Form"],Sheet_Cross["FormName"],Sheet_Show["Form Name"]]).reset_index(drop=True)
        ECvariable=pd.concat([Sheet_Unique["Variable"],Sheet_Cross["Variable"]]).reset_index(drop=True)
        ECQuestion=pd.concat([Sheet_Unique["Question"],Sheet_Cross["Question"]]).reset_index(drop=True)
        ECCaption=pd.concat([Sheet_Unique["Caption"],Sheet_Cross["Caption"]]).reset_index(drop=True)
        ECTips=pd.concat([Sheet_Unique["Rule Tip"],Sheet_Cross["Rule Tip"]]).reset_index(drop=True)
        ECTyps=pd.concat([Sheet_Unique["Type class"],Sheet_Cross["Type class"],Sheet_Show["Type"]]).reset_index(drop=True)
        ECStatus=pd.concat([Sheet_Unique["Edit Check Status"],Sheet_Cross["Edit Check Status"],Sheet_Show["Status"]]).reset_index(drop=True)
        ECRule=pd.concat([Sheet_Unique["Details"],Sheet_Cross["Details"],Sheet_Show["Details"]]).reset_index(drop=True)
        
        self.TC_Header={0:"#",1:"Visit # (Tab)",2:"Form",3:"Variable",4:"Item Name (Data Point)",5:"Sub - Item Name (Sub - Data Point)",6:"logic",7:"Query Text",
                   8:"Type Class",9:"Edit Check Status",10:"Comment",11:"Condition (Standard, Tested, New,Tip Update)",12:"Referenced study ID and check #",
                   13:"Test Study ID",14:"Test Subject(All visits have been tested)",15:"Test Value",16:"Query Fired(Yes, No, Enable, Disable, user-defined)",
                   17:"P/F_clean",18:"Test Study ID",19:"Test Subject(All visits have been tested)",20:"Test Value",
                   21:"Query Fired(Yes, No, Enable, Disable, user-defined)",22:"P/F",23:"Tested by/Date",24:"Retest Subject/Visit/Form",25:"Retest Value",
                   26:"Query Fired(Yes, No)",27:"P/F",28:"Retested By/Date",29:"details",30:"Comment"} 
        self.TC=pd.DataFrame(index=None,columns=list(self.TC_Header.values()))
        self.TC[self.TC_Header[1]]=ECvisit
        self.TC[self.TC_Header[2]]=ECForm
        self.TC[self.TC_Header[3]]=ECvariable
        self.TC[self.TC_Header[4]]=ECQuestion
        self.TC[self.TC_Header[5]]=ECCaption
        self.TC[self.TC_Header[7]]=ECTips
        self.TC[self.TC_Header[8]]=ECTyps
        self.TC[self.TC_Header[9]]=ECStatus
        self.TC[self.TC_Header[29]]=ECRule

