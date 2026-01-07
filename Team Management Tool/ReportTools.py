from openpyxl import load_workbook 
from datetime import datetime 
import openpyxl
from openpyxl.styles import Alignment,PatternFill,Border,Side
import random
from openpyxl.utils import get_column_letter  

#public vars
color_fills = {  
    "粉红": {"start_color": "FFC0CB", "end_color": "FFC0CB", "fill_type": "solid"},
    "猩红": {"start_color": "DC143C", "end_color": "DC143C", "fill_type": "solid"},
    "脸红的淡紫色": {"start_color": "FFF0F5", "end_color": "FFF0F5", "fill_type": "solid"},
    "苍白的紫罗兰红色": {"start_color": "DB7093", "end_color": "DB7093", "fill_type": "solid"},
    "热情的粉红": {"start_color": "FF69B4", "end_color": "FF69B4", "fill_type": "solid"},
    "深粉色": {"start_color": "FF1493", "end_color": "FF1493", "fill_type": "solid"},
    "适中的紫罗兰红色": {"start_color": "C71585", "end_color": "C71585", "fill_type": "solid"},
    "兰花的紫色": {"start_color": "DA70D6", "end_color": "DA70D6", "fill_type": "solid"},
    "蓟": {"start_color": "D8BFD8", "end_color": "D8BFD8", "fill_type": "solid"},
    "李子": {"start_color": "DDA0DD", "end_color": "DDA0DD", "fill_type": "solid"},
    "紫罗兰": {"start_color": "EE82EE", "end_color": "EE82EE", "fill_type": "solid"},
    "洋红": {"start_color": "FF00FF", "end_color": "FF00FF", "fill_type": "solid"},
    "灯笼海棠(紫红色)": {"start_color": "FF00FF", "end_color": "FF00FF", "fill_type": "solid"},
    "深洋红色": {"start_color": "8B008B", "end_color": "8B008B", "fill_type": "solid"},
    "紫色": {"start_color": "800080", "end_color": "800080", "fill_type": "solid"},
    "适中的兰花紫": {"start_color": "BA55D3", "end_color": "BA55D3", "fill_type": "solid"},
    "深紫罗兰色": {"start_color": "9400D3", "end_color": "9400D3", "fill_type": "solid"},
    "深兰花紫": {"start_color": "9932CC", "end_color": "9932CC", "fill_type": "solid"},
    "靛青": {"start_color": "4B0082", "end_color": "4B0082", "fill_type": "solid"},
    "深紫罗兰的蓝色": {"start_color": "8A2BE2", "end_color": "8A2BE2", "fill_type": "solid"},
    "适中的紫色": {"start_color": "9370DB", "end_color": "9370DB", "fill_type": "solid"},
    "适中的板岩暗蓝灰色": {"start_color": "7B68EE", "end_color": "7B68EE", "fill_type": "solid"},
    "板岩暗蓝灰色": {"start_color": "6A5ACD", "end_color": "6A5ACD", "fill_type": "solid"},
    "深岩暗蓝灰色": {"start_color": "483D8B", "end_color": "483D8B", "fill_type": "solid"},
    "熏衣草花的淡紫色": {"start_color": "E6E6FA", "end_color": "E6E6FA", "fill_type": "solid"},
    "幽灵的白色": {"start_color": "F8F8FF", "end_color": "F8F8FF", "fill_type": "solid"},
    "纯蓝": {"start_color": "0000FF", "end_color": "0000FF", "fill_type": "solid"},
    "适中的蓝色": {"start_color": "0000CD", "end_color": "0000CD", "fill_type": "solid"},
    "午夜的蓝色": {"start_color": "191970", "end_color": "191970", "fill_type": "solid"},
    "深蓝色": {"start_color": "00008B", "end_color": "00008B", "fill_type": "solid"},
    "海军蓝": {"start_color": "000080", "end_color": "000080", "fill_type": "solid"},
    "皇家蓝": {"start_color": "4169E1", "end_color": "4169E1", "fill_type": "solid"},
    "矢车菊的蓝色": {"start_color": "6495ED", "end_color": "6495ED", "fill_type": "solid"},
    "淡钢蓝": {"start_color": "B0C4DE", "end_color": "B0C4DE", "fill_type": "solid"},
    "浅石板灰": {"start_color": "778899", "end_color": "778899", "fill_type": "solid"},
    "石板灰": {"start_color": "708090", "end_color": "708090", "fill_type": "solid"},
    "道奇蓝": {"start_color": "1E90FF", "end_color": "1E90FF", "fill_type": "solid"},
    "爱丽丝蓝": {"start_color": "F0F8FF", "end_color": "F0F8FF", "fill_type": "solid"},
    "钢蓝": {"start_color": "4682B4", "end_color": "4682B4", "fill_type": "solid"},
    "淡蓝色": {"start_color": "87CEFA", "end_color": "87CEFA", "fill_type": "solid"},
    "天蓝色": {"start_color": "87CEEB", "end_color": "87CEEB", "fill_type": "solid"},
    "深天蓝": {"start_color": "00BFFF", "end_color": "00BFFF", "fill_type": "solid"},
    "淡蓝": {"start_color": "ADD8E6", "end_color": "ADD8E6", "fill_type": "solid"},
    "火药蓝": {"start_color": "B0E0E6", "end_color": "B0E0E6", "fill_type": "solid"},
    "军校蓝": {"start_color": "5F9EA0", "end_color": "5F9EA0", "fill_type": "solid"},
    "蔚蓝色": {"start_color": "F0FFFF", "end_color": "F0FFFF", "fill_type": "solid"},
    "淡青色": {"start_color": "E1FFFF", "end_color": "E1FFFF", "fill_type": "solid"},
    "苍白的绿宝石": {"start_color": "AFEEEE", "end_color": "AFEEEE", "fill_type": "solid"},
    "青色": {"start_color": "00FFFF", "end_color": "00FFFF", "fill_type": "solid"},
    "水绿色": {"start_color": "D4F2E7", "end_color": "D4F2E7", "fill_type": "solid"},
    "深绿宝石": {"start_color": "00CED1", "end_color": "00CED1", "fill_type": "solid"},
    "深石板灰": {"start_color": "2F4F4F", "end_color": "2F4F4F", "fill_type": "solid"},
    "深青色": {"start_color": "008B8B", "end_color": "008B8B", "fill_type": "solid"},
    "水鸭色": {"start_color": "008080", "end_color": "008080", "fill_type": "solid"},
    "适中的绿宝石": {"start_color": "48D1CC", "end_color": "48D1CC", "fill_type": "solid"},
    "浅海洋绿": {"start_color": "20B2AA", "end_color": "20B2AA", "fill_type": "solid"},
    "绿宝石": {"start_color": "40E0D0", "end_color": "40E0D0", "fill_type": "solid"},
    "绿玉\碧绿色": {"start_color": "7FFFAA", "end_color": "7FFFAA", "fill_type": "solid"},
    "适中的碧绿色": {"start_color": "00FA9A", "end_color": "00FA9A", "fill_type": "solid"},
    "适中的春天的绿色": {"start_color": "00FF7F", "end_color": "00FF7F", "fill_type": "solid"},
    "薄荷奶油": {"start_color": "F5FFFA", "end_color": "F5FFFA", "fill_type": "solid"},
    "春天的绿色": {"start_color": "3CB371", "end_color": "3CB371", "fill_type": "solid"},
    "海洋绿": {"start_color": "2E8B57", "end_color": "2E8B57", "fill_type": "solid"},
    "蜂蜜": {"start_color": "F0FFF0", "end_color": "F0FFF0", "fill_type": "solid"},
    "淡绿色": {"start_color": "90EE90", "end_color": "90EE90", "fill_type": "solid"},
    "苍白的绿色": {"start_color": "98FB98", "end_color": "98FB98", "fill_type": "solid"},
    "深海洋绿": {"start_color": "8FBC8F", "end_color": "8FBC8F", "fill_type": "solid"},
    "酸橙绿": {"start_color": "32CD32", "end_color": "32CD32", "fill_type": "solid"},
    "酸橙色": {"start_color": "00FF00", "end_color": "00FF00", "fill_type": "solid"},
    "森林绿": {"start_color": "228B22", "end_color": "228B22", "fill_type": "solid"},
    "纯绿": {"start_color": "008000", "end_color": "008000", "fill_type": "solid"},
    "深绿色": {"start_color": "006400", "end_color": "006400", "fill_type": "solid"},
    "查特酒绿": {"start_color": "7FFF00", "end_color": "7FFF00", "fill_type": "solid"},
    "草坪绿": {"start_color": "7CFC00", "end_color": "7CFC00", "fill_type": "solid"},
    "绿黄色": {"start_color": "ADFF2F", "end_color": "ADFF2F", "fill_type": "solid"},
    "橄榄土褐色": {"start_color": "556B2F", "end_color": "556B2F", "fill_type": "solid"},
    "米色(浅褐色)": {"start_color": "F5F5DC", "end_color": "F5F5DC", "fill_type": "solid"},
    "浅秋麒麟黄": {"start_color": "FAFAD2", "end_color": "FAFAD2", "fill_type": "solid"},
    "象牙": {"start_color": "FFFFF0", "end_color": "FFFFF0", "fill_type": "solid"},
    "浅黄色": {"start_color": "FFFFE0", "end_color": "FFFFE0", "fill_type": "solid"},
    "纯黄": {"start_color": "FFFF00", "end_color": "FFFF00", "fill_type": "solid"},
    "橄榄": {"start_color": "808000", "end_color": "808000", "fill_type": "solid"},
    "深卡其布": {"start_color": "BDB76B", "end_color": "BDB76B", "fill_type": "solid"},
    "柠檬薄纱": {"start_color": "FFFACD", "end_color": "FFFACD", "fill_type": "solid"},
    "灰秋麒麟": {"start_color": "EEE8AA", "end_color": "EEE8AA", "fill_type": "solid"},
    "卡其布": {"start_color": "F0E68C", "end_color": "F0E68C", "fill_type": "solid"},
    "金": {"start_color": "FFD700", "end_color": "FFD700", "fill_type": "solid"},
    "玉米色": {"start_color": "FFF8DC", "end_color": "FFF8DC", "fill_type": "solid"},
    "秋麒麟": {"start_color": "DAA520", "end_color": "DAA520", "fill_type": "solid"},
    "花的白色": {"start_color": "FFFAF0", "end_color": "FFFAF0", "fill_type": "solid"},
    "老饰带": {"start_color": "FDF5E6", "end_color": "FDF5E6", "fill_type": "solid"},
    "小麦色": {"start_color": "F5DEB3", "end_color": "F5DEB3", "fill_type": "solid"},
    "鹿皮鞋": {"start_color": "FFE4B5", "end_color": "FFE4B5", "fill_type": "solid"},
    "橙色": {"start_color": "FFA500", "end_color": "FFA500", "fill_type": "solid"},
    "番木瓜": {"start_color": "FFEFD5", "end_color": "FFEFD5", "fill_type": "solid"},
    "漂白的杏仁": {"start_color": "FFEBCD", "end_color": "FFEBCD", "fill_type": "solid"},
    "纳瓦霍白": {"start_color": "FFDEAD", "end_color": "FFDEAD", "fill_type": "solid"},
    "古代的白色": {"start_color": "FAEBD7", "end_color": "FAEBD7", "fill_type": "solid"},
    "晒黑": {"start_color": "D2B48C", "end_color": "D2B48C", "fill_type": "solid"},
    "结实的树": {"start_color": "DEB887", "end_color": "DEB887", "fill_type": "solid"},
    "(浓汤)乳脂,番茄等": {"start_color": "FFE4C4", "end_color": "FFE4C4", "fill_type": "solid"},
    "深橙色": {"start_color": "FF8C00", "end_color": "FF8C00", "fill_type": "solid"},
    "亚麻布": {"start_color": "FAF0E6", "end_color": "FAF0E6", "fill_type": "solid"},
    "秘鲁": {"start_color": "CD853F", "end_color": "CD853F", "fill_type": "solid"},
    "桃色": {"start_color": "FFDAB9", "end_color": "FFDAB9", "fill_type": "solid"},
    "沙棕色": {"start_color": "F4A460", "end_color": "F4A460", "fill_type": "solid"},
    "巧克力": {"start_color": "D2691E", "end_color": "D2691E", "fill_type": "solid"},
    "马鞍棕色": {"start_color": "8B4513", "end_color": "8B4513", "fill_type": "solid"},
    "海贝壳": {"start_color": "FFF5EE", "end_color": "FFF5EE", "fill_type": "solid"},
    "黄土赭色": {"start_color": "A0522D", "end_color": "A0522D", "fill_type": "solid"},
    "浅鲜肉(鲑鱼)色": {"start_color": "FFA07A", "end_color": "FFA07A", "fill_type": "solid"},
    "珊瑚": {"start_color": "FF7F50", "end_color": "FF7F50", "fill_type": "solid"},
    "橙红色": {"start_color": "FF4500", "end_color": "FF4500", "fill_type": "solid"},
    "深鲜肉(鲑鱼)色": {"start_color": "E9967A", "end_color": "E9967A", "fill_type": "solid"},
    "番茄": {"start_color": "FF6347", "end_color": "FF6347", "fill_type": "solid"},
    "薄雾玫瑰": {"start_color": "FFE4E1", "end_color": "FFE4E1", "fill_type": "solid"},
    "鲜肉(鲑鱼)色": {"start_color": "FA8072", "end_color": "FA8072", "fill_type": "solid"},
    "雪": {"start_color": "FFFAFA", "end_color": "FFFAFA", "fill_type": "solid"},
    "淡珊瑚色": {"start_color": "F08080", "end_color": "F08080", "fill_type": "solid"},
    "玫瑰棕色": {"start_color": "BC8F8F", "end_color": "BC8F8F", "fill_type": "solid"},
    "印度红": {"start_color": "CD5C5C", "end_color": "CD5C5C", "fill_type": "solid"},
    "纯红": {"start_color": "FF0000", "end_color": "FF0000", "fill_type": "solid"},
    "棕色": {"start_color": "A52A2A", "end_color": "A52A2A", "fill_type": "solid"},
    "耐火砖": {"start_color": "B22222", "end_color": "B22222", "fill_type": "solid"},
    "深红色": {"start_color": "8B0000", "end_color": "8B0000", "fill_type": "solid"},
    "栗色": {"start_color": "800000", "end_color": "800000", "fill_type": "solid"},
    "纯白": {"start_color": "FFFFFF", "end_color": "FFFFFF", "fill_type": "solid"},
    "白烟": {"start_color": "F5F5F5", "end_color": "F5F5F5", "fill_type": "solid"},
    "亮灰色": {"start_color": "DCDCDC", "end_color": "DCDCDC", "fill_type": "solid"},
    "浅灰色": {"start_color": "D3D3D3", "end_color": "D3D3D3", "fill_type": "solid"},
    "银白色": {"start_color": "C0C0C0", "end_color": "C0C0C0", "fill_type": "solid"},
    "深灰色": {"start_color": "A9A9A9", "end_color": "A9A9A9", "fill_type": "solid"},
    "灰色": {"start_color": "808080", "end_color": "808080", "fill_type": "solid"},
    "暗淡的灰色": {"start_color": "696969", "end_color": "696969", "fill_type": "solid"},
    "纯黑": {"start_color": "000000", "end_color": "000000", "fill_type": "solid"}       
}  

fill_weekend = color_fills["浅灰色"]
fill_4 = PatternFill(**fill_weekend)
fill_white = color_fills["纯白"]
fill_cancell = PatternFill(**fill_weekend)

person_list = []
file_path= "C:/Users/QianYang/Desktop/Temporory/Team management/人员项目情况 - 副本.xlsx" 
wb = load_workbook(file_path)

#funcs
def match_person_task(date,person,task,end_trigger):
    #define start date and whole month days
    global start_date_todate
    start_date_todate = datetime.strptime(date, '%Y-%m-%d')

    global month_day
    month_day = int(days_in_month(int(start_date_todate.year),int(start_date_todate.month))) 

    #get current work sheet 
    form_name = get_month_toStr(str(date))
    get_sheet_by_name(form_name,start_date_todate)

    #match person and task
    #add new row if no task for the person        
    # do_fill_and_merge(False)
    do_match(person,task,end_trigger)
    do_fill_and_merge(True)
    wb.save(file_path)
    print("Worksheet saved")

def get_list(type): 
    try: 
        wb = load_workbook(file_path) 
        ws_basical = wb.worksheets[0] 

        project_List =[]
        if type=="成员":
            i = 0
        else:
            i = 1
        for row in ws_basical.iter_rows(min_row=2, values_only=False):  
            cell_value = row[i].value
            if cell_value is not None and cell_value != "":  
                project_List.append(cell_value) 
        return project_List
    except Exception as error:
        print(f"An error occurred in get_list: {error}") 
        return []

def get_person_list(isInitail):
    return_list = []
    if isInitail:
        tempWS = wb.worksheets[0]
        for row in tempWS.iter_rows(min_row=2, values_only=False):  
            cell_value = row[0].value
            if cell_value is not None and cell_value != "":  
                return_list.append(cell_value)
    else:
        if ws:
            for row in ws.iter_rows(min_row=3, values_only=False):  
                cell_value = row[0].value
                if cell_value is not None:  
                    return_list.append(cell_value)
                else:
                    return_list.append("")
            copy = ""
            for i in range(0,len(return_list)-1):
                if return_list[i] != "":
                    copy = return_list[i]
                else:
                    if copy!="":
                        return_list[i] = copy
    return return_list

def get_month_toStr(inputDate):
    split_list  = inputDate.split("-")
    if len(split_list) == 3 :
        return split_list[1]

def days_in_month(year, month):  
    month_days = [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]    
    if month == 2 and (year % 4 == 0 and (year % 100 != 0 or year % 400 == 0)):  
        return 29        
    return month_days[month - 1] 

def get_sheet_by_name(name,date):
    global person_list
    global ws
    try:
        ws = wb[name]
        if ws:
            person_list = get_person_list(False)
    except KeyError:
        ws = wb.create_sheet(title = name)
        person_list = get_person_list(True)
        # manage_format()
        ws["A1"].value = "人员"
        ws["B1"].value = str(date.year)+"年"+str(date.month)+"月"

        for day in range(1,month_day+1):
            end_col_letter = openpyxl.utils.get_column_letter(day+1)
            index = f"{end_col_letter}2"
            ws[index].value = str(day)
            tempDT = datetime(2024,date.month,day)
            if tempDT.weekday()>4:
                ws[index].fill = fill_4

        input_person_list(True)       
    return ws

def manage_format():
    #fill color
    fill_params_1 = color_fills["淡蓝色"]  
    fill_1 = PatternFill(**fill_params_1)   
    ws["A1"].fill = fill_1 
    ws["B1"].fill = fill_1 

    #set to center
    center_alignment = Alignment(horizontal='center', vertical='center')  
    #set border
    thin_border = Side(border_style="thin")  
    border = Border(top=thin_border, left=thin_border, right=thin_border, bottom=thin_border) 
    end_col_letter = openpyxl.utils.get_column_letter(month_day+1) 
    end_row_number = len(person_list)+2
    for row in ws.iter_rows(min_row=ws["A1"].row, max_row=ws[end_col_letter+str(end_row_number)].row,  
                            min_col=ws["A1"].column, max_col=ws[end_col_letter+str(end_row_number)].column):  
        for cell in row:  
            cell.border = border  
            cell.alignment = center_alignment

    #set width
    for col in range(1, month_day+2):              
        col_letter = openpyxl.utils.get_column_letter(col)   
        if col == 1:
            ws.column_dimensions[col_letter].width = 13
        else:
            ws.column_dimensions[col_letter].width = 5.43
    #merge cells
    ws.merge_cells('A1:A2')
    merge_range_1 = f"B1:{end_col_letter}1"
    ws.merge_cells(merge_range_1)

    wb.save(file_path)

def do_match(person,task, end_trigger):   
    do_fill_and_merge(False)
    current_day = start_date_todate.day
    updated_col = openpyxl.utils.get_column_letter(current_day+1)
    for i in range(3,ws.max_row):
        found = False        
        #找到人员所在行
        if ws["A"+str(i)].value == person:
            if ws["B"+str(i)].value == "INITIAL":
                ws["B"+str(i)].value = ""
                ws[updated_col+str(i)].value = task
                found = True
            else:
                for j in range(2,month_day+2):
                    col_latter = openpyxl.utils.get_column_letter(j) 
                    #找任务所在列（包括开始日期信息）
                    if ws[col_latter+str(i)].value == task:
                        found = True
                        #更新开始日期（如需要）,或者填入结束日期
                        if ws[col_latter+'2'].value != str(current_day):
                            if not end_trigger:
                                should_merge = find_and_unmerge(updated_col+str(i),True)
                                ws[updated_col+str(i)].value = task
                                if should_merge != "":
                                    fill = get_rand_fill()
                                    ws[updated_col+str(i)].fill = fill
                                    single_merge = f"{updated_col}{str(i)}:{should_merge}"
                                    ws.merge_cells(single_merge)

                            else:
                                should_merge =find_and_unmerge(updated_col+str(i),False)
                                ws[updated_col+str(i)].value = task
                                if should_merge == updated_col+str(i) or should_merge == "":
                                    fill = get_rand_fill()
                                    ws[col_latter+str(i)].fill = fill
                                    single_merge = f"{col_latter}{str(i)}:{updated_col}{str(i)}"
                                    ws.merge_cells(single_merge)
                                break
            if found:
                break
    if not found:
        #更新人员列表
        index_first = person_list.index(person)
        person_list.insert(index_first+1,person)
        #insert
        first_row,last_row = get_last(person)
        ws.insert_rows(last_row+1)
        update_row = last_row+1
        ws['A'+str(update_row)].value = person
        ws['B'+str(update_row)].value = ""
        ws[updated_col+str(update_row)].value = task
        wb.save(file_path)
    manage_format()        
        
def get_last(person):
    find_equal = True
    for i in range(3,ws.max_row):
        if find_equal:
            if ws["A"+str(i)].value == person:
                first_row = i
                find_equal = False
        else:
            if ws["A"+str(i)].value != person:
                last_row = i-1
                return first_row,last_row
            
def input_end_date(file_path,end_date,person,task):
    end_date_todate = datetime.strptime(end_date, '%Y-%m-%d')
    do_match(person,task,end_date_todate)
    wb.save(file_path)
    print("End date enterd")

def do_fill_and_merge(domerge):
    if domerge:
        start_person = ws["A3"].value
        next_start_index = 3
        for i in range(3,len(person_list)+2):
            if ws["A"+str(i)].value != start_person:
                if next_start_index != i-1:
                    merge_range = f'A{str(next_start_index)}:A{str(i-1)}'
                    ws.merge_cells(merge_range)
                next_start_index = i
                start_person = ws["A"+str(i)].value
        manage_format()
    else:
        for merged_range in list(ws.merged_cells): 
            range_manage =  merged_range.coord
            if range_manage.startswith("A"):
                ws.unmerge_cells(range_manage)
        input_person_list(domerge)
    wb.save(file_path)
    print("fill saved")

def get_rand_fill():
    keys = list(color_fills.keys())  
    random_index = random.randint(0, len(keys) - 1)  
    random_key = keys[random_index]  
    fill_value = color_fills[random_key]
    fill = PatternFill(**fill_value)
    return fill
    
def input_person_list(initial):
    for i in range(3,len(person_list)+3):
            ws["A"+str(i)].value = person_list[i-3]
            if initial:
                ws["B"+str(i)].value = "INITIAL"

def find_and_unmerge(cell_index,is_start):
    should_merge = ""
    for merged_range in list(ws.merged_cells): 
            cell_to_check = ws[cell_index]
            col_number = cell_to_check.column
            row_number = cell_to_check.row             
            min_col = merged_range.min_col  
            min_row = merged_range.min_row  
            max_col = merged_range.max_col  
            max_row = merged_range.max_row
            fill_params_1 = color_fills["纯白"]  
            fill_1 = PatternFill(**fill_params_1) 
            if min_row == max_row == row_number:
                range_manage = merged_range.coord
                start_index = range_manage[0:2]
                end_index = range_manage[-2:]
                ws.unmerge_cells(range_manage)
                if is_start:
                    if col_number < max_col:
                        ws[end_index].value = ws[start_index].value
                        should_merge = end_index
                    else:
                        should_merge = "1"
                        print("please re-enter end date")
                    ws[start_index].value = ""
                    ws[start_index].fill = fill_1
                else:
                    if col_number <= min_col:
                        print("please re-enter start date")
                    else:
                        should_merge = cell_index
                break
    wb.save(file_path)
    return should_merge

  
    

