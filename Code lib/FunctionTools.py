# -*- coding: utf-8 -*-
"""
Created on Tue Oct 31 09:22:48 2023

@author: QianYang
"""
#all import outside the function

import openpyxl
import pandas as pd
import pdfplumber
import openpyxl.styles as styles
from openpyxl.utils.dataframe import dataframe_to_rows
import tkinter as tk
from tkinter import filedialog

#01 -get any file location that selected
def getFileLoc(*files):
    root = tk.Tk()
    root.attributes('-topmost', 1)
    root.withdraw()
    file_paths = []
    for file in files:
        file_path = filedialog.askopenfilename(title=file)
        file_paths.append(file_path)        
    return tuple(file_paths)

def GetWorksheetName(workbook_path, worksheet_name):
    workbook = openpyxl.load_workbook(workbook_path)    
    worksheet = None
    for sheet in workbook.worksheets:
        if sheet.title == worksheet_name:
            worksheet = sheet
            break
    return worksheet

def getFormName(trigger_input, page_text, lable):
    output = None
    text = page_text
    lines = text.splitlines()
    trigger = 0
    for line in lines:
        if trigger_input :
            if lable == line:
                trigger = 1
                continue
            if trigger == 1:
                trigger = 2
                continue
            if trigger == 2:
                output = line.strip()
                break
        else:
            if lable in line:
                key, value = line.split(lable)
                output = key.strip()
                break
    return output

def getPageRange(trigger_input, pages, Lable_begin,listForm, lable):
    trigger = False
    output = []
    for page in pages:
        if Lable_begin in page.extract_text():
            formName = getFormName(trigger_input, page.extract_text(), lable)
            # get the first page number, and then to the next page derrectly
            if listForm == formName and not trigger:
                firstPage = str(page.page_number)
                trigger = True
                continue
            # when first page got, entered by trigger, and once last page valued,will find the next first page for the following pages
            if listForm != formName and trigger:
                lastPage = str(page.page_number-1)
                trigger = False
                # once last page valued, the first page must valued
                if firstPage == lastPage:
                    output.append(firstPage) 
                else:
                    output.append(firstPage + " - " + lastPage)
    return output

def CheckListCreator(crfType, acrf_path, Form_List):
    #"Protocol #" can be the unique icon to make the table pages and form pages apart,and "Site ID Subject ID" can be the trigger to get form name line
    Lable_begin = "Protocol #"
    lable_formName = "dataset ="
    lable_subj = "Site ID Subject ID"
    acrf=pdfplumber.open(acrf_path)
    # initail a dic to collect everty form name and pages
    Page_Dic = {}
    # branch
    if "blank" in crfType:
        trigger = True
        for form in Form_List:
                pageRange = getPageRange(trigger, acrf.pages, Lable_begin, form, lable_subj)
                Page_Dic[form] = ", ".join(pageRange)  
    else:
        trigger = False
        for form in Form_List:
                pageRange = getPageRange(trigger, acrf.pages, Lable_begin, form, lable_formName)
                Page_Dic[form] = ", ".join(pageRange)  
    return Page_Dic

def OutFile(folder_path, outName, *args):
    out_path = folder_path + outName + '.xlsx'
    with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
        workbook = writer.book
        sheets = []
        font = styles.Font(name='Arial', size=11)
        for i in range(len(args)//2):
            input_Dic = args[2*i]
            sheetName = args[2*i+1]
            dict_list = [f"{key}\n{value}" for key, value in input_Dic.items()]
            df = pd.DataFrame(dict_list, columns=['CRF page*'])
            if i == 0:
                df['Dataset' + "\n" + '(Question, OID, Name, Datatype, Code list, SAS Field)'], df['Codelist' + "\n" 
                    + '(Datatype, Label, Code, Referenced Variable)'], df['Variable Name' + "\n" 
                    + '(Label, Datatype, Length, Format)'], df['Result'],df['Initial'] = None, None, None, None, None
            else:
                df['Dataset' + "\n" + '(Question, OID, Name, Datatype, Code list, SAS Field)'], df['Codelist' + "\n" 
                    + '(Datatype, Label, Code, Referenced Variable)'], df['Variable Name' + "\n" 
                    + '(Label, Datatype, Length, Format)'], df['Spelling check'], df['Result'],df['Initial'] = None, None, None, None, None, None
            sheet = workbook.create_sheet(title=sheetName)
            sheets.append(sheet)
            for row in dataframe_to_rows(df, index=False, header=True):
                sheet.append(row)        
            for col in sheet.columns:
                for cell in col:
                    cell.font = font
        for sheet in sheets:
            workbook.active = workbook.index(sheet)
               
                
def ModifyVisit(visit_ori,form):
    if(str(visit_ori)!="" and str(form)!=""):
        list_visit = visit_ori.split(",")
        visit_out = ""
        if len(list_visit) > 0:
            for v_int in list_visit:
                try:
                    v_out = v_int[0:len(v_int)-len(form)-1]
                    visit_out = visit_out + v_out
                except Exception as e:
                    print(f"Error occures : {e}")
                    pass
        else:
            visit_out = visit_ori[0:len(visit_ori)-len(form)-1]
        if str(visit_out) != "":return visit_out
    else:pass

def InputSequnceVisit(inputOB):
    row_num = 0
    for row_input in inputOB.f_TC.iter_rows(min_row=2):
        if str(row_input[inputOB.hd["Variable"]].value) != "":
            row_num = row_input[1].row
            inputOB.f_TC[f'A{row_num}'].value = str(row_num-1)
            if "/" in row_input[inputOB.hd["Visit # (Tab)"]].value:
                visit = ModifyVisit(row_input[inputOB.hd["Visit # (Tab)"]].value,row_input[inputOB.hd["Form"]].value)
                inputOB.f_TC[f'b{row_num}'].value = visit

#get isrange internal part of a rule
def GetInternal(inputRule,key):
    import re
    if str(inputRule) != "":
        if key == "Range":
            match = re.search(r'\?(.*):\w+', inputRule)
            if match != None: mid = match.group(1)
            result = mid[len("isRange")+1:-1]
            return result
        elif key == "Within":
            match = re.search(r'\?(.*):\w+', inputRule)
            if match != None: mid = match.group(1)
            result = mid[len("dateDiff")+1:-1]
            return result
        elif key == "Other":
            match = re.search(r'\((.*?)\)', inputRule)
            if match != None: return match.group(1)
        
#split rule field location items from first part of isrange rule    
def GetOID(inputString):
    if str(inputString) != "":
        inputString = inputString.replace("$","")
        sort_key =  inputString.split(".")
        if len(sort_key) > 0:
            return sort_key
        else:
            print("-----------------------sort format is invalid------------------")
    else:
        print("---------------inputString is empty------------------")

#get the object caption by field variable which included in the rule
def GetByOID(inputOB,inputForm,inputOID):
    caption = ""
    for row_tc in inputOB.f_MET.iter_rows(min_row=2, values_only=True):
        if  row_tc[inputOB.hd_MET["Form Name"]] == inputForm :
            if row_tc[inputOB.hd_MET["CDASH Variable"]] == inputOID:
                caption = row_tc[inputOB.hd_MET["Item Caption"]]
                break
            else:
                pass
        else:
            pass
    if str(caption) !="" :return caption
    else:print("-------caption of : " + str(inputOID) + "in the " + str(inputForm) + "can't be found in metadata for OID path -------")

#create the field part of a test value, apply to clean and dirty
def TCValue_Header(inputList, QSheader,inputOB,inputForm):
    if str(inputList)!="":
        if "(" in str(inputList):
            checksource = GetInternal(inputList,"Other")
        else:
            checksource = inputList
        if checksource == "$*.*.*":
            header = QSheader
            return header
        else:
            so_list=GetOID(checksource)
            if len(so_list) == 3:                
                if str(so_list[1]) == "*":
                    if str(so_list[2]) != "*":
                        header =  GetByOID(inputOB,inputForm,str(so_list[2]))               
                else:
                    header =  GetByOID(inputOB,str(so_list[1]),str(so_list[2])) 
                try:
                    return header
                except Exception as e:
                    print(f"Error occures : {e}")
                    pass
                    
#create dirty test value
def RGTCValue_Dirty(inputList):
    dirty = ["low","upper"]
    if int(inputList[1]) != "":
        dirty[0] = str(int(inputList[1])-1)
    if int(inputList[2]) != "":
        dirty[1] = str(int(inputList[2])+1)
    if str(dirty[0]) != "low":return dirty
    else:print( "------------------sort value isn't valid, the inter conner text is: " + inputList[1] + inputList[2] + "------------------------")

#create clean test value
def RGTCValue_Clean(inputList):    
    clean = ["low","middle","upper"]
    if int(inputList[1]) != "":
        clean[0] = str(int(inputList[1]))
        clean[1] = str(int(inputList[1])+1)
    if int(inputList[2]) != "":
        clean[2] = str(int(inputList[2]))
    if str(clean[0]) != "low":return clean
    else:print( "------------------sort value isn't valid, the inter conner text is: " + inputList[1] + inputList[2] + "------------------------")
    
#check and select rule that contains datediff part
def checkDatedDiff(inputString):
    import re
    trigger = False
    if inputString != "":
        match = re.findall(r'dateDiff' , inputString)
        count = len(match)
        if count == 1:
            trigger = True
        else:
            pass
    else:
        trigger = False
    return trigger 

#get compare lable and timewindow part of a rule
def getSource(inputString):
    compLable = ""
    timWind = ""
    import re
    if inputString != "":
        match = re.search(r'dateDiff\(.*\)([>=<]+)(\d+)', inputString)
        compLable = match[1]
        timWind = match[2]
        return compLable,timWind
    else:
        pass

#set date/time zero
def GetDatTimZero(trigger):
    from dateutil.relativedelta import relativedelta
    from datetime import datetime
    today = datetime.today()
    dateZero = today.replace(day=1) - relativedelta(months=1)
    if trigger == "D":
        Zero = dateZero.date()
        return Zero
    else:
        Zero = dateZero.replace(hour=1, minute=0)
        return Zero

#calculate test value by compLble 
def DiffValue(compLable,trigger,zero):
    testValue = []
    rate = 0
    action = ["subtract","add"]
    if compLable == "=":
        value_clean_1 = zero
        value_dirty_1 = DatTimCalculate(trigger,zero,action[0])
        value_dirty_2 = DatTimCalculate(trigger,zero,action[1])
        testValue += [value_clean_1,value_dirty_1,value_dirty_2]
        rate = 1
    elif compLable == ">":
        value_clean_1 = DatTimCalculate(trigger, zero, action[0])
        value_clean_2 = DatTimCalculate(trigger, value_clean_1, action[0])
        value_dirty_1 = zero
        value_dirty_2 = DatTimCalculate(trigger,zero,action[1])
        testValue += [value_clean_1,value_clean_2,value_dirty_1,value_dirty_2]
        rate = 2
    elif compLable == "<":
        value_clean_1 = DatTimCalculate(trigger, zero, action[1])
        value_clean_2 = DatTimCalculate(trigger, value_clean_1, action[1])
        value_dirty_1 = zero
        value_dirty_2 = DatTimCalculate(trigger,zero,action[0])
        testValue += [value_clean_1,value_clean_2,value_dirty_1,value_dirty_2]
        rate = 2
    elif compLable == ">=":
        value_clean_1 = zero
        value_clean_2 = DatTimCalculate(trigger, zero, action[0])
        value_dirty_1 = DatTimCalculate(trigger,zero,action[1])
        value_dirty_2 = DatTimCalculate(trigger,value_dirty_1,action[1])
        testValue += [value_clean_1,value_clean_2,value_dirty_1,value_dirty_2]
        rate = 2
    elif compLable == "<=":
        value_clean_1 = zero
        value_clean_2 = DatTimCalculate(trigger, zero, action[1])
        value_dirty_1 = DatTimCalculate(trigger,zero,action[0])
        value_dirty_2 = DatTimCalculate(trigger,value_dirty_1,action[0])
        testValue += [value_clean_1,value_clean_2,value_dirty_1,value_dirty_2]
        rate = 2
    return testValue,rate

#Date time calculate by trigger
def DatTimCalculate(trigger,zero,action):
    value = ""
    from datetime import timedelta
    if action == "subtract":
        if trigger == "D":
            value =  zero - timedelta(days=1)
        elif trigger == "H":
            value =  zero - timedelta(hour=1)
        elif trigger == "m":
            value =  zero - timedelta(minute=1)
    elif action == "add":
       if trigger == "D":
           value =  zero - timedelta(days=1)
       elif trigger == "H":
           value =  zero - timedelta(hour=1)
       elif trigger == "m":
           value =  zero - timedelta(minute=1)
    if value != "": return value
            
#creat dateDiff type rule clean TC value after header part 
def DFTCValue(wholeRule, internalList):
    clean = []
    dirty = []
    compLable,timWind = getSource(wholeRule)
    Zero = GetDatTimZero(internalList[2])
    if str(compLable) != "" and str(timWind) !="" and str(Zero) != "":
        testValue_Combin,rate = DiffValue(compLable,internalList[2],Zero)
        if rate != 0:
            clean.append(Zero)
            dirty.append(Zero)
            i = 0 
            while i <= rate-1:
                clean.append(testValue_Combin[i])
                i += 1
            j = rate 
            while j <= len(testValue_Combin)-1:
                dirty.append(testValue_Combin[j])
                j += 1
    if len(clean) != 0 and len(dirty) != 0:
        return clean,dirty
    else:
        pass
    return clean,dirty

#combin header and clean dirty value
def ValueCombin(header_1,header_2,value_result,typeclass):
    if typeclass == "Range":
        i = 1
        value = header_1 + ": " + str(value_result[0]) + "\n"
        for i in range(1,len(value_result)):
            value += header_1 + ": " + str(value_result[i]) +"\n" 
            i += 1
        return value
    if typeclass == "DateDiff":
        i=1
        value = header_1 + ": " + str(value_result[0]) + "\n"
        for i in range(1,len(value_result)):
            if i < len(value_result):
                value += header_2 + ": " + str(value_result[i]) + "\n" + "\n" + header_1 + ": " + str(value_result[0]) + "\n"
                i += 1
            else:
                value = header_2 + ": " + str(value_result[i])
        return value

#set combined test value into testing case     
def InputCellValue(inputOB, OID,cleanValue,dirtyValue):
    row_num = 0
    for row_input in inputOB.f_TC.iter_rows(min_row=2):
        if str(row_input[inputOB.hd["rule oid"]].value) == str(OID):           
            row_num = row_input[1].row
            break
        else:
            continue
    if cleanValue != "":
        inputOB.f_TC[f'P{row_num}'].value = cleanValue
    if dirtyValue != "":
        inputOB.f_TC[f'U{row_num}'].value = dirtyValue

    
    