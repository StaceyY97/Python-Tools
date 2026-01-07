# import TCTools_Rave as tool
import openpyxl
import os
from openpyxl.utils import get_column_letter 
import openpyxl.utils
import pandas as pd 

xls_ECSpec = "C:/Users/QianYang/Desktop/Temporory/Test_Aug2024/CRN00808-22_Edit Check Specifications_V1.1 Draft_31Jul2024.xlsx"
xls_TC = "C:/Users/QianYang/Desktop/Temporory/Test_Aug2024/CRN00808-22_Testing Case_V1.0_09Aug2024.xlsx"


class basical_form_ALS():
    def __init__(self):        
        xls_ALS = "C:/Users/QianYang/Desktop/Temporory/Test_Aug2024/CRN00808-22_CRN00808-22_-_Draft_-_2nd_Go-live.xlsx"

        #定义表格索引字母
        self.checkstep = {'CheckName': 'A', 'StepOrdinal': 'B', 'CheckFunction': 'C', 'StaticValue': 'D', 'DataFormat': 'E', 
                                'VariableOID': 'F', 'FolderOID': 'G', 'FormOID': 'H', 'FieldOID': 'I', 'RecordPosition': 'J', 
                                'CustomFunction': 'K', 'LogicalRecordPosition': 'L', 'Scope': 'M', 'OrderBy': 'N', 
                                'FormRepeatNumber': 'O', 'FolderRepeatNumber': 'P', 'CheckFunction_ValCol': 'Q'}
        self.field = {'FormOID': 'A', 'FieldOID': 'B', 'Ordinal': 'C', 'DraftFieldNumber': 'D', 'DraftFieldName':
                                        'E', 'DraftFieldActive': 'F', 'VariableOID': 'G', 'DataFormat': 'H', 'DataDictionaryName': 
                                        'I', 'UnitDictionaryName': 'J', 'CodingDictionary': 'K', 'ControlType': 'L', 
                                        'AcceptableFileExtensions': 'M', 'IndentLevel': 'N', 'PreText': 'O', 'FixedUnit': 'P',
                                        'HeaderText': 'Q', 'HelpText': 'R', 'SourceDocument': 'S', 'IsLog': 'T', 'DefaultValue':
                                            'U', 'SASLabel': 'V', 'SASFormat': 'W', 'EproFormat': 'X', 'IsRequired': 'Y',
                                            'QueryFutureDate': 'Z', 'IsVisible': 'AA', 'IsTranslationRequired': 'AB', 'AnalyteName': 
                                            'AC', 'IsClinicalSignificance': 'AD', 'QueryNonConformance': 'AE', 'OtherVisits': 'AF', 
                                            'CanSetRecordDate': 'AG', 'CanSetDataPageDate': 'AH', 'CanSetInstanceDate': 'AI', 
                                            'CanSetSubjectDate': 'AJ', 'DoesNotBreakSignature': 'AK', 'LowerRange': 'AL', 
                                            'UpperRange': 'AM', 'NCLowerRange': 'AN', 'NCUpperRange': 'AO', 'ViewRestrictions': 
                                            'AP', 'EntryRestrictions': 'AQ', 'ReviewGroups': 'AR', 'IsVisualVerify': 'AS', 
                                            'FDownloadedFromObjectId': 'AT', 'FSourceObjectId': 'AU', 'VDownloadedFromObjectId':
                                                'AV', 'VSourceObjectId': 'AW', 'FSourceUrlId': 'AX', 'VSourceUrlId': 'AY'}
        self.dic = {'DataDictionaryName': 'A', 'CodedData': 'B', 'Ordinal': 'C', 'UserDataString': 'D', 'Specify': 'E'}
        #定义逻辑符分类
        self.checkFucs_calculate = {'IsEqualTo':'is',"IsNotEqualTo": "is not","IsNotEmpty": "is not empty","IsEmpty": "is empty"}
        self.contraLogic = {"IsNotEmpty" : "IsEmpty", "IsEmpty" : "IsNotEmpty"}
        self.checkbox = {'1':"checked",'0':'unchecked'}
        # {'IsEqualTo':'selected', 'IsLessThan':'<','IsGreaterThan':">",
        #                        "IsGreaterThanOrEqualTo":">=","IsNotEqualTo": "not selected","IsEmpty":"= [Blank]","AddYear":"+","IsLessThanOrEqualTo":"<="}
        self.checkFucs_logic = ['And', 'Or', 'IsPresent', 'CustomFunction',"Contains","AddYear",'TimeSpan', 'DaySpan', 'StartsWith', 'Not']

        #导入各个表格
        self.wb = openpyxl.load_workbook(xls_ALS)
        self.checkStep_ws = self.wb["CheckSteps"]
        self.fields_ws = self.wb["Fields"]
        self.dic_ws = self.wb["DataDictionaryEntries"]
        self.folder_ws = self.wb["Folders"]
        self.form_ws = self.wb["Forms"]

        #生成各类对象实例
        def get_dic():
            related_dic_all = []
            for k in range(2,self.dic_ws.max_row+1):
                dic_to_add = self.dic_ws[self.dic["DataDictionaryName"]+str(k)].value
                if dic_to_add != "" and dic_to_add not in related_dic_all:
                    related_dic_all.append(dic_to_add)

            matched_dic = {}
            for related_dic in related_dic_all:
                found_count = 0
                for k in range(2,self.dic_ws.max_row+1):
                    if self.dic_ws[self.dic["DataDictionaryName"]+str(k)].value == related_dic:
                        found_count = 1
                        matchValue = [self.dic_ws[self.dic["CodedData"]+str(k)].value, self.dic_ws[self.dic["UserDataString"]+str(k)].value]
                        if related_dic in matched_dic:
                            matched_dic[related_dic][matchValue[0]] = matchValue[1]
                        else:
                                internal_dic = {}
                                internal_dic = {matchValue[0]:matchValue[1]}
                                matched_dic[related_dic] = internal_dic
                    else:
                        if found_count == 1:
                            found_count = 2
                    if found_count == 2 :
                        break
            return matched_dic
        def get_folder():
            folder_all = {}
            for i in range(2,self.folder_ws.max_row+1):
                key = self.folder_ws['A'+str(i)].value
                value = self.folder_ws['C'+str(i)].value
                folder_all[key] = value
            return folder_all
        def get_form():
            form_all = {}
            for i in range(2,self.form_ws.max_row+1):
                key = self.form_ws['A'+str(i)].value
                value = self.form_ws['C'+str(i)].value
                form_all[key] = value
            return form_all
        def get_field():
            field_all = {}
            for i in range(2,self.fields_ws.max_row+1):
                field_index_key = f"{self.field["FieldOID"]}{str(i)}"
                key = self.fields_ws[field_index_key].value
                value = [self.fields_ws[self.field["FormOID"]+str(i)].value,self.fields_ws[self.field["PreText"]+str(i)].value]
                if key not in field_all:
                    internal_dic = {}
                    internal_dic = {value[0]:value[1]}
                    field_all[key] = internal_dic
                else:
                    field_all[key][value[0]] = value[1]
            return field_all
        def get_all_checks():
            checks = {}
            for i in range(2,self.checkStep_ws.max_row+1):
                currentName = self.checkStep_ws[self.checkstep["CheckName"]+str(i)].value
                if currentName not in checks:
                    enter_count = 1
                    checks[currentName] = [i,enter_count]
                else:            
                    enter_count += 1
                    checks[currentName][1] = enter_count
            return checks
        self.dictionary = get_dic()
        self.folders = get_folder()
        self.forms = get_form()
        self.field_match = get_field()
        self.checks = get_all_checks()

    def getAnotherFromDic(self,dic,value):
        for key in dic:
            if dic[key] != value:
                return dic[key]
        return None

    def get_pretext(self,Page_OID,Field_OID,coded_value):
        matched_text,field_pretext,matched_text_contre = "","",""
        for i in range(2,self.fields_ws.max_row):
            form_index = f'{self.field['FormOID']}{str(i)}'
            field_index = f'{self.field['FieldOID']}{str(i)}'
            if self.fields_ws[form_index].value == Page_OID:
                if self.fields_ws[field_index].value == Field_OID:
                        field_pretext = self.field_match[Field_OID][Page_OID]
                        #get dic value
                        dic_name = self.fields_ws[self.field['DataDictionaryName'] + str(i)].value
                        ControlType = self.fields_ws[self.field['ControlType'] + str(i)].value
                        break
        if field_pretext !="":
            if coded_value is not None and coded_value != '':
                if ControlType == "CheckBox":
                    if coded_value in self.checkbox:
                        matched_text = self.checkbox[coded_value]
                        matched_text_contre = self.getAnotherFromDic(self.checkbox,matched_text)
                else:
                    matched_dic = self.dictionary[dic_name]
                    matched_text = matched_dic[coded_value]
                    matched_text_contre = self.getAnotherFromDic(matched_dic,matched_text)
            else:
                if ControlType == "DateTime":
                    matched_text,matched_text_contre = "",""
                else:
                    return None
        if field_pretext != "":
            return field_pretext,matched_text,matched_text_contre
        else:
            return None

    def get_tc_value(self,Field_OID,Page_OID,FolderOID,coded_value,checkFunc):            
            clean_data,dirty_data = "",""
            logic_control,folder= "",""
            if checkFunc in self.checkFucs_calculate:
                logic = self.checkFucs_calculate[checkFunc]
                if checkFunc in self.contraLogic:
                    logic_control = self.checkFucs_calculate[self.contraLogic[checkFunc]]
                match = self.get_pretext(Page_OID,Field_OID,coded_value)
                if match != None:
                    field_pretext,matched_text,matched_text_contre = match[0],match[1],match[2]
                    if FolderOID is not None and FolderOID != "":
                        visit = self.folders[FolderOID]
                        folder = f'{visit} visit:'
                    if logic_control != "":
                        logic_verse = logic_control
                    else:
                        logic_verse = logic

                    clean_data = f'{folder}{field_pretext} {logic} {matched_text}'                    
                    dirty_data = f'{folder}{field_pretext} {logic_verse} {matched_text_contre}'                    
            return dirty_data,clean_data

basical = basical_form_ALS()
checkStep_ws = basical.checkStep_ws
checkstep = basical.checkstep
checks = basical.checks

check_for_TC = {}
for check in checks:
    Field_OID,Page_OID,FolderOID,coded_value,checkFunc = "","","","",""
    # dataFormat = checkStep_ws[checkstep["DataFormat"]+str(checks[check][0])].value
    # if checks[check][1] == 3:
    start = checks[check][0]
    end = checks[check][0]+checks[check][1]
    for i in range(checks[check][0],checks[check][0]+checks[check][1]):
        if checkStep_ws[checkstep["VariableOID"]+str(i)].value is not None:
            Field_OID = checkStep_ws[checkstep["FieldOID"]+str(i)].value
            Page_OID = checkStep_ws[checkstep["FormOID"]+str(i)].value
            FolderOID = checkStep_ws[checkstep["FolderOID"]+str(i)].value
            coded_value = checkStep_ws[checkstep["StaticValue"]+str(i+1)].value
            if coded_value is None:                
                checkFunc = checkStep_ws[checkstep["CheckFunction"]+str(i+1)].value
            else:
                checkFunc = checkStep_ws[checkstep["CheckFunction"]+str(i+2)].value
            dirty_data,clean_data = basical.get_tc_value(Field_OID,Page_OID,FolderOID,coded_value,checkFunc)
            if dirty_data != "" and clean_data != "":
                if check not in check_for_TC:
                    check_for_TC[check] = [clean_data,dirty_data]
                else:
                    relation = checkStep_ws[checkstep["CheckFunction"]+str(end-1)].value
                    if relation == "And":
                        middle = "\n"
                    elif relation == "Or":
                        middle = "\n""\n"
                    else:
                        middle =  " Error " + relation                        
                    check_for_TC[check][0] = check_for_TC[check][0] + middle + clean_data
                    check_for_TC[check][1] = check_for_TC[check][1] + middle + dirty_data
# for key in check_for_TC:
#     print(f"{key}:\n{check_for_TC[key][0]}\n----------------------\n{check_for_TC[key][1]}")

TC_wb = openpyxl.load_workbook(xls_ECSpec)
ws_dyn = TC_wb["Dynamic Edits"]
ws_ec = TC_wb["Edit Check"]

for i in range(2,ws_dyn.max_row+1):
    EC_name = ws_dyn['F'+str(i)].value
    if EC_name in check_for_TC:
        ws_dyn['N'+str(i)].value = check_for_TC[EC_name][0]
        ws_dyn['P'+str(i)].value = check_for_TC[EC_name][1]

for i in range(2,ws_ec.max_row+1):
    if ws_ec['F'+str(i)].value in check_for_TC:
        ws_ec['Q'+str(i)].value = check_for_TC[ws_ec['F'+str(i)].value][1]
        ws_ec['S'+str(i)].value = check_for_TC[ws_ec['F'+str(i)].value][0]

TC_wb.save(xls_ECSpec)
