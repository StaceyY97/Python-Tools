from openpyxl.styles import Alignment, Font
import tkinter as tk
from tkinter import filedialog
from openpyxl import load_workbook  

def CombineCells(ws):
    if ws.max_row < 2:
        return
    
    # 预先缓存字体对象
    red_font = Font(color="FF0000")
    
    startKey = "|".join(str(ws.cell(row=2, column=1).value or "") for col in range(1, 5))
    merge_start = 2
    merge_End = 2
    
    # 预先读取第一行的数据作为缓存
    prev_row_data = [ws.cell(row=2, column=col).value for col in range(1, ws.max_column + 1)]
    
    for row_num in range(3, ws.max_row + 1):
        current_key = "|".join(str(ws.cell(row=row_num, column=1).value or "") for col in range(1, 5))
        current_row_data = [ws.cell(row=row_num, column=col).value for col in range(1, ws.max_column + 1)]
        
        if current_key == startKey:
            merge_End = row_num
            # 增量比较：只在键相同时比较数据
            for col in range(1, ws.max_column + 1):
                if current_row_data[col-1] != prev_row_data[col-1]:
                    # 发现不一致，标记为红色
                    for r in range(merge_start, merge_End + 1):
                        ws.cell(row=r, column=col).font = red_font
        else:
            # 处理前一个分组
            if merge_End > merge_start:
                processRemainingColumns(merge_start, merge_End, ws)
            
            startKey = current_key
            merge_start = row_num
            merge_End = row_num
            prev_row_data = current_row_data
    
    # 处理最后一个分组
    if merge_End > merge_start:
        processRemainingColumns(merge_start, merge_End, ws)

def processRemainingColumns(merge_start, merge_End, ws):
    """处理剩余的列合并"""
    for col in range(1, ws.max_column + 1):
        cell = ws.cell(row=merge_start, column=col)
        # 如果单元格已经有红色字体，说明之前已经标记为不一致，跳过合并
        if hasattr(cell, 'font') and getattr(cell.font, 'color', None) == 'FF0000':
            continue
            
        # 检查是否所有单元格值相等
        first_value = cell.value
        all_equal = True
        
        for row in range(merge_start + 1, merge_End + 1):
            if ws.cell(row=row, column=col).value != first_value:
                all_equal = False
                break
        
        if all_equal:
            ws.merge_cells(start_row=merge_start, start_column=col, end_row=merge_End, end_column=col)
            merged_cell = ws.cell(row=merge_start, column=col)
            merged_cell.alignment = Alignment(vertical='center', horizontal='left')

def getFileLoc(*files):
    root = tk.Tk()
    root.attributes('-topmost', 1)
    root.withdraw()
    file_paths = []
    for file in files:
        file_path = filedialog.askopenfilename(title=file)
        file_paths.append(file_path)
    return tuple(file_paths)

QR_List = ["Result"]
QR_File_Path = getFileLoc(*QR_List)

wb = load_workbook(QR_File_Path[0])  
ws = wb["Detailed_Differences"]
CombineCells(ws)
wb.save(QR_File_Path[0])