import tkinter as tk
from tkinter import filedialog
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, Border, Side
from openpyxl import load_workbook  
import time

def getFileLoc(*files):
    root = tk.Tk()
    root.attributes('-topmost', 1)
    root.withdraw()
    file_paths = []
    for file in files:
        file_path = filedialog.askopenfilename(title=file)
        file_paths.append(file_path)
    return tuple(file_paths)

def CombineCells(ws):
    if ws.max_row < 2:
        return
    Cols = list(range(1,7))+list(range(11,13))
    for row in ws.iter_rows(min_row=3, max_row=ws.max_row):
        change_type = row[ws.max_column -1].value
        if change_type == "Before_Modified":
            merge_start = row[0].row
            merge_End = merge_start+1
            for Col in Cols:
                ws.merge_cells(start_row=merge_start, start_column=Col, end_row=merge_End, end_column=Col)
                merged_cell = ws.cell(row=merge_start, column=Col)
                merged_cell.alignment = Alignment(vertical='center', horizontal='left')
                # 获取要合并区域的所有单元格值
            cell_values = []
            for Col in range(1, ws.max_column + 1):
                if Col in Cols:
                    continue
                cell_values = [ws.cell(row=merge_start, column=Col).value,ws.cell(row=merge_End, column=Col).value]    
                if all(value == cell_values[0] for value in cell_values):
                    # 所有值相等，进行合并
                    ws.merge_cells(start_row=merge_start, start_column=Col, end_row=merge_End, end_column=Col)
                    merged_cell = ws.cell(row=merge_start, column=Col)
                    merged_cell.alignment = Alignment(vertical='center', horizontal='left')
                else:
                    # 值不相等，将所有单元格字体设置为红色
                    for row in range(merge_start, merge_End + 1):
                        cell = ws.cell(row=row, column=Col)
                        cell.font = Font(color="FF0000")  # 红色
                        
QR_List = ["Result"]
QR_File_Path = getFileLoc(*QR_List)

wb = load_workbook(QR_File_Path[0])  
ws = wb["Detailed_Differences"]

start_time = time.time()
CombineCells(ws)
wb.save(QR_File_Path[0])
end_time = time.time()

print(f"合并单元格完成，耗时 {(end_time - start_time/60):.2f} 分")



